/**
 * Call/SQL sweep orchestrator (REQ-CODE-4, REQ-CODE-8). Walks the
 * (uncommented) source once, maintaining the procedure stack and `With`
 * receiver stack, and dispatches every per-line scanner: raise-events,
 * call-sites, Me/Forms control refs, SQL wrappers, statement/qualified calls,
 * `Set x = New …` late-instantiation, `DoCmd.Open*`, and TempVars.
 */
import {
  PROC_RE,
  PROCEDURE_END_RE,
  PRIMITIVE_TYPES,
  CALL_KEYWORD_BLACKLIST,
  RUNTIME_RECEIVER_BLACKLIST,
  isVbaKeyword,
} from './constants';
import { isRuntimeObject } from './runtime-objects';
import { maskStringContent } from './text-utils';
import { ProcInfo, VbaClassifier, VbaExtractorContext } from './context';
import { defineRule, runRules, VbaExtractionRule } from './rules';
import {
  scanRaiseEvents,
  scanCallSites,
  splitSingleLineIfClauses,
  detectStatementCall,
  emitStatementCallEdge,
  detectQualifiedStatementCall,
  emitQualifiedStatementCallEdge,
  normalizeWithReceiver,
  detectWithMemberCall,
  scanMemberAccess,
  singleLineIfCondition,
  undeclaredReceiverKind,
} from './calls';
import { scanMeControlReferences, scanFormsBang } from './controls';
import { scanModuleVariableReferences } from './module-vars';
import {
  scanDoCmdOpenCalls,
  scanDoCmdOpenQuery,
  scanDoCmdObjectCalls,
  scanDoCmdCloseCalls,
} from './docmd';
import { sweepTempVars } from './tempvars';
import { scanSqlInLine, trackSqlVariableAssignment } from './sql-wrapper';
import { emitVbaFilesystemStatementReference } from './filesystem-statements';

/**
 * Issue #46: `Set <var> = New <Type>[.<Inner>]` late-instantiation.
 * Groups: (1) variable name, (2) outer type, (3) optional inner type.
 * Operates on the MASKED line so `Set x = New Foo` inside a string literal
 * never matches.
 */
const SET_NEW_RE =
  /\bSet\s+(\p{L}[\p{L}\p{N}_]*)\s*=\s*New\s+(\p{L}[\p{L}\p{N}_]*)(?:\.(\p{L}[\p{L}\p{N}_]*))?/iu;

/**
 * Factory-return inference: `Set <var> = <Factory>(...)` or `Set <var> =
 * <Factory>` where <Factory> is a bare same-file function. Groups: (1)
 * variable, (2) factory name. The trailing `(?:\(|$)` requires the factory
 * name to be followed by `(` or end-of-expression, so a qualified
 * `Set x = obj.Member` (the `.` breaks the match) and the `New` form
 * (`New Foo` — `New` is followed by a space + type, not `(`/end) never match.
 * Runs on the MASKED line so a string literal never triggers it.
 */
const SET_CALL_RE =
  /\bSet\s+(\p{L}[\p{L}\p{N}_]*)\s*=\s*(\p{L}[\p{L}\p{N}_]*)\s*(?:\(|$)/iu;

/**
 * Issue #345: `Set <var> = [<Module>.]<Factory>[(...)]` — the right-hand
 * side of any `Set` (groups: (1) variable, (2) the rest of the statement).
 * A factory this file does not define types an `Object` / `Variant`
 * variable through the resolver; any other `Set` clears that binding.
 */
const SET_ANY_RE = /\bSet\s+(\p{L}[\p{L}\p{N}_]*)\s*=\s*(.*)$/iu;
const SET_FACTORY_RHS_RE =
  /^(?:(\p{L}[\p{L}\p{N}_]*)\s*\.\s*)?(\p{L}[\p{L}\p{N}_]*)\s*(?:\(|$)/iu;

/** Issue #345: `With .Hijo[.Nieto]` — a subject relative to the enclosing one. */
const WITH_RELATIVE_CHAIN_RE = /^(?:\.(?:\[[^\]]+\]|\p{L}[\p{L}\p{N}_]*))+$/u;
/** Issue #345: `With a.Hijo[.Nieto]` written as nothing but the chain. */
const WITH_FULL_CHAIN_RE =
  /^(?:\[[^\]]+\]|\p{L}[\p{L}\p{N}_]*)(?:\.(?:\[[^\]]+\]|\p{L}[\p{L}\p{N}_]*))+$/u;

/**
 * Issue #345: record (or clear) the factory binding a `Set` statement makes.
 * Only an `Object` / `Variant` local is bound, and only to a factory this
 * file does not define (a same-file one is the `set-call` rule's), written
 * bare or qualified by a module name this file does not declare.
 */
function trackFactoryBinding(ctx: VbaExtractorContext, proc: ProcInfo, scanLine: string): void {
  const m = SET_ANY_RE.exec(scanLine);
  if (!m) return;
  const varName = m[1] ?? '';
  const procKey = String(proc.startLine);
  ctx.setFactoryBinding(procKey, varName, undefined);
  const rhs = SET_FACTORY_RHS_RE.exec((m[2] ?? '').trim());
  if (!rhs) return;
  const module = rhs[1];
  const factory = rhs[2] ?? '';
  if (!factory || /^(?:new|nothing|me)$/i.test(factory) || (module && /^new$/i.test(module))) return;
  const entry = ctx.lookupLocalVarType(varName);
  if (!entry || entry.qualified || entry.isArray) return;
  const outer = entry.outer.toLowerCase();
  if (outer !== 'object' && outer !== 'variant') return;
  if (module) {
    if (undeclaredReceiverKind(ctx, proc, module) !== 'global') return;
  } else if (
    ctx.hasSameFileProc(factory) ||
    ctx.lookupLocalVarType(factory) ||
    ctx.isProcLocalName(procKey, factory) ||
    isRuntimeObject(factory) ||
    RUNTIME_RECEIVER_BLACKLIST.has(factory) ||
    CALL_KEYWORD_BLACKLIST.has(factory)
  ) {
    return;
  }
  ctx.setFactoryBinding(procKey, varName, { factory, ...(module ? { module } : {}) });
}

/** Issue #43: track the receiver for `With <expr>` / `End With` blocks. */
const WITH_START_RE = /^\s*With\b\s+(.+?)\s*$/iu;
const WITH_END_RE = /^\s*End\s+With\b/iu;

/**
 * Issue #153: the declarative rule table for the calls/SQL concern.
 *
 * Of the call-sweep's full machinery, only the per-line *patterns*
 * fit the declarative shape. The procedural scanners
 * (`scanRaiseEvents`, `scanCallSites`, `scanMeControlReferences`,
 * `scanSqlInLine`, `scanDoCmdOpenCalls`, `scanDoCmdOpenQuery`,
 * `scanDoCmdObjectCalls`, `scanDoCmdCloseCalls`,
 * `scanFormsBang`, `sweepTempVars`, statement/qualified call
 * detection) walk the masked line scanning for call shapes that
 * don't reduce to a single regex — they stay inside the factory's
 * `classifyLine` (acknowledged in the Issue #153 spec: "The
 * inter-line state machines (procedure stack, with stack,
 * sqlVariables) NEED a class, not a pure rule.").
 *
 * Four rules, all driven by the masked line (the call site / Set
 * patterns must not match inside string literals):
 *
 *  - `set-new`    — `Set <var> = New <Type>[.<Inner>]`; registers the
 *                   receiver in `localVarTypeMap` and emits a
 *                   `vba-set-new` `references` edge.
 *  - `set-call`   — `Set <var> = <Factory>(...)`; types the receiver
 *                   from a same-file function's project-class return
 *                   type so a later `x.Method` resolves to the
 *                   factory's class. Emits a `vba-factory-return`
 *                   `references` edge.
 *  - `with-start` — `With <receiver>`; normalizes the receiver and
 *                   pushes it onto `ctx.vbaWithStack` (replaces the
 *                   pre-#153 per-factory closure variable).
 *  - `with-end`   — `End With`; pops the matching `ctx.vbaWithStack`
 *                   entry.
 *
 * The `set-new` rule's emit function is a "pure" (match, ctx, line)
 * consumer — it reads/writes only `ctx` and the unmasked/ masked
 * line, with no closure references. Same for the other three.
 */
export const RULES: readonly VbaExtractionRule<unknown>[] = [
  defineRule({
    id: 'set-new',
    description:
      'Match `Set <var> = New <Type>[.<Inner>]` (masked line, inside-procedure); register the receiver in `localVarTypeMap` and emit a `vba-set-new` `references` edge to the outer type.',
    pattern: SET_NEW_RE,
    scan: 'masked',
    requires: 'inside-procedure',
    emit: (m, ctx, _line, lineNum) => {
      const varName = m[1] ?? '';
      const outerType = m[2] ?? '';
      const innerType = m[3] ?? '';
      if (!varName || !outerType) return null;
      // Skip primitives defensively — consistent with the Dim sweep guard.
      if (PRIMITIVE_TYPES.has(outerType.toLowerCase())) return null;
      // Issue #205: write to the current procedure's bucket so a
      // `Set x = New Foo` inside `Sub Bar` does not silently
      // overwrite a `Dim x As Whatever` declaration in `Sub Baz`
      // (or a module-level `Dim x As ModuleThing`). `currentProcKey`
      // is maintained by the enum/const classifier, the sole writer of
      // the shared scope stack during the main walk.
      ctx.setLocalVarTypeInScope(ctx.currentProcKey, varName, {
        outer: outerType,
        // Mirror `Dim x As Foo.Bar`: qualified `Set rs = New
        // DAO.Recordset` registers `qualified: true` so the PR #61
        // gate keeps downstream `rs.Method` calls silent.
        qualified: !!innerType,
        assignedWithSet: true,
        variableName: varName,
      });
      ctx.emitReference(outerType, lineNum, 0, 'vba-set-new');
      return { varName, outerType };
    },
  }),
  defineRule({
    id: 'set-call',
    description:
      'Match `Set <var> = <Factory>(...)` (masked line, inside-procedure); type the receiver from a same-file function\'s project-class return type (looked up in `ctx.functionReturnTypes`) so a later `x.Method` resolves to the factory\'s class. Yields to an explicit `Dim x As <ProjectClass>` — the declaration is the authoritative type.',
    pattern: SET_CALL_RE,
    scan: 'masked',
    requires: 'inside-procedure',
    emit: (m, ctx, _line, lineNum) => {
      const varName = m[1] ?? '';
      const factory = (m[2] ?? '').toLowerCase();
      const retType = factory ? ctx.functionReturnTypes.get(factory) : undefined;
      if (!varName || !retType) return null;
      // Issue #205: the existing-key check uses the two-tier
      // lookup (current proc → module) so a `Set x = Factory()`
      // inside `Sub Bar` correctly yields to a `Dim x As Class`
      // declared in `Sub Bar` (proc bucket) AND to a module-level
      // `Dim x As ModuleClass` (module bucket). A proc-local
      // `Dim x As Class` declared in `Sub Baz` (a different
      // procedure) does NOT suppress this `set-call`.
      const existing = ctx.lookupLocalVarType(varName);
      const existingIsProjectClass =
        !!existing &&
        !existing.qualified &&
        !PRIMITIVE_TYPES.has(existing.outer.toLowerCase());
      if (existingIsProjectClass) return null;
      ctx.setLocalVarTypeInScope(ctx.currentProcKey, varName, {
        outer: retType,
        qualified: false,
        assignedWithSet: true,
        variableName: varName,
      });
      ctx.emitReference(retType, lineNum, 0, 'vba-factory-return');
      return { varName, retType };
    },
  }),
  defineRule({
    id: 'with-start',
    description:
      'Match `With <receiver>` (masked line, inside-procedure); normalize the receiver expression and push it onto `ctx.vbaWithStack` so a subsequent `.Member` statement-form call routes through the With-member path.',
    pattern: WITH_START_RE,
    scan: 'masked',
    requires: 'inside-procedure',
    emit: (m, ctx) => {
      const receiver = normalizeWithReceiver(m[1] ?? '');
      // Issue #334: always push a frame so `End With` pops the frame it
      // opened. A receiver that cannot be named (`With .Hijo`, a runtime
      // object) pushes the empty string, which reads as "no receiver": its
      // `.Member` lines must not be attributed to the enclosing `With`.
      // A dotted receiver (`With a.Hijo`) is not the type of `a` either:
      // keep the whole chain so it never resolves as a typed local.
      const chain = /^(?:\[[^\]]+\]|\p{L}[\p{L}\p{N}_]*)(?:\.(?:\[[^\]]+\]|\p{L}[\p{L}\p{N}_]*))+/u.exec(
        (m[1] ?? '').trim(),
      );
      // `With Me.Field` reads a member of the current class: when `Field` is
      // a module-level variable, its declared type is the With subject.
      const meField = /^Me\s*\.\s*(?:\[([^\]]+)\]|(\p{L}[\p{L}\p{N}_]*))\s*$/iu.exec(
        (m[1] ?? '').trim(),
      );
      // Issue #345: the parallel chain stack keeps what the member-access
      // scan can still type: `Me.Prop`, and `.Hijo` composed onto the
      // enclosing subject. See `ctx.vbaWithChainStack`.
      const raw = (m[1] ?? '').trim();
      const enclosingChain = ctx.vbaWithChainStack[ctx.vbaWithChainStack.length - 1] ?? '';
      if (meField) {
        const field = meField[1] ?? meField[2] ?? '';
        const subject = ctx.lookupModuleVarType(field) ? field : '';
        ctx.vbaWithStack.push(subject);
        ctx.vbaWithChainStack.push(subject || `Me.${meField[1] ? `[${field}]` : field}`);
        return subject ? { receiver: subject } : null;
      }
      const legacy = receiver ? (chain ? chain[0] : receiver) : '';
      ctx.vbaWithStack.push(legacy);
      if (WITH_RELATIVE_CHAIN_RE.test(raw)) {
        ctx.vbaWithChainStack.push(enclosingChain ? `${enclosingChain}${raw}` : '');
      } else if (chain) {
        ctx.vbaWithChainStack.push(WITH_FULL_CHAIN_RE.test(raw) ? chain[0] : '');
      } else {
        ctx.vbaWithChainStack.push(legacy);
      }
      if (!receiver) return null;
      return { receiver };
    },
  }),
  defineRule({
    id: 'with-end',
    description:
      'Match `End With` (inside-procedure); pop the matching entry from `ctx.vbaWithStack`.',
    pattern: WITH_END_RE,
    scan: 'masked',
    requires: 'inside-procedure',
    terminal: true,
    emit: (_m, ctx) => {
      ctx.vbaWithStack.pop();
      ctx.vbaWithChainStack.pop();
      return { kind: 'with-end' as const };
    },
  }),
];

/**
 * A colon-separated single-line procedure (`Sub Foo(): Bar 1: End Sub`)
 * carries its body on the declaration line. Split everything after the first
 * `:` into statement clauses so the per-line scanners see the body instead of
 * the `Sub Foo()` signature. `scanLine` must already be string-masked.
 *
 * Issue #265: extracted from the classifier body so it can be applied to both
 * masks (spaces for the column-sensitive scanners, `_` for the statement-call
 * detectors) without duplicating the split.
 */
function splitProcStartBodyClauses(scanLine: string): string[] {
  const colon = scanLine.indexOf(':');
  if (colon < 0) return [];
  return scanLine
    .slice(colon + 1)
    .split(':')
    .map((clause) => clause.trim())
    .filter(
      (clause) =>
        clause.length > 0 && !/^End\s+(?:Sub|Function|Property)\b/i.test(clause),
    );
}

/**
 * Issue #83: factory for the calls/SQL classifier. The factory takes the
 * pre-split `lines` array (so `trackSqlVariableAssignment` can do its
 * multi-line look-ahead for `&`-accumulate semantics) and closes over the
 * per-file state the legacy `sweepCallsAndSql` declared locally.
 *
 * Issue #153: the per-line pattern matching has been extracted into
 * the `RULES` table. The factory body is now a thin shell that
 * dispatches `RULES` and runs the procedural scanners (call sites,
 * raise events, SQL, DoCmd, TempVars, etc.) that don't reduce to a
 * single regex.
 */
export function createCallsAndSqlClassifier(
  lines: readonly string[],
): VbaClassifier {
  const procedureStartLines = new Set<number>();
  const sqlTargetsThisFile = new Set<string>();
  // Walk the source once, emitting call edges and SQL edges per line and
  // tracking the current procedure stack.
  const stack: ProcInfo[] = [];
  const moduleSqlVariables = new Map<string, string>();
  const sqlVariables = new Map<string, string>();
  // C2 fix: track each procedure's `endLine` (the line containing the
  // matching `End Sub`/`End Function`/`End Property`) keyed by its
  // `startLine`. After the loop, we update every function node's
  // `endLine` so `codegraph_explore` returns the full body span —
  // not just the signature line.
  const procEndLines = new Map<number, number>();

  const cls: VbaClassifier = {
    name: 'callsAndSql',
    count: 0,
    classifyLine(line, i, ctx) {
      const lineNum = i + 1;

      const procStart = PROC_RE.exec(line);
      if (procStart) {
        // SQL variables are procedure-scoped, with module assignments as a
        // fallback. Seed a fresh procedure bucket so common names such as
        // `strSQL` cannot leak from the preceding procedure.
        sqlVariables.clear();
        for (const [name, value] of moduleSqlVariables) {
          sqlVariables.set(name, value);
        }
        const name = procStart[3] ?? '';
        const bucket = ctx.localProcs.get(name);
        if (bucket) {
          // Fix 1: select the ProcInfo whose startLine matches the current
          // line, not always bucket[0]. When Property Get/Let/Set share a
          // name, all three exist in the bucket; pushing bucket[0] every time
          // meant Let/Set bodies erroneously attributed to the Get's ProcInfo.
          const proc = bucket.find((p) => p.startLine === lineNum) ?? bucket[0];
          if (proc) stack.push(proc);
        }
        procedureStartLines.add(lineNum);
        // FALL THROUGH — on a proc-start line the legacy sweep ALSO ran
        // the masked-line / with-receiver / call-scan / SQL-scan body.
        // A `return` here would silently drop the first body line of every
        // procedure (a real bug — `Sub Foo()\n  Bar 1\n` would never see
        // the `Bar 1` call).
      }
      // This is deliberately independent of the proc-start branch: a
      // colon-separated single-line procedure contains both markers.
      // Keep the frame alive until after scanners process its body.
      const endsProcedure = PROCEDURE_END_RE.test(line) && stack.length > 0;

      // Fix 2 (Issue #2): mask string-literal content before call scanning so
      // patterns like `modHelper.BuildQuery(` inside a string argument are not
      // mistakenly treated as call sites.  SQL scanning still uses the original
      // line because SQL lives INSIDE string literals.
      const callScanLine = maskStringContent(line);
      // Issue #265: the statement-form detectors run on a SECOND mask that
      // fills string literals with `_` instead of spaces. The two lines are
      // character-for-character the same length and differ only inside
      // literals, but the space mask reduces `MsgBox "x"` to `MsgBox` plus
      // trailing blanks — indistinguishable from a bare identifier read, and
      // therefore from a possible `Const` read. The `_` mask keeps the
      // argument list visible so the detector can tell a syntactically
      // unambiguous call from an ambiguous bare identifier, while still
      // hiding every literal's contents from the parser.
      const stmtScanLine = maskStringContent(line, '_');
      const procStartBodyClauses = procStart
        ? splitProcStartBodyClauses(callScanLine)
        : null;
      const stmtProcStartBodyClauses = procStart
        ? splitProcStartBodyClauses(stmtScanLine)
        : null;

      // Issue #153: dispatch the declarative RULES table on the
      // masked line. The four per-line patterns (set-new, set-call,
      // with-start, with-end) all need the masked line because their
      // match shapes (`Set`, `With`) are noise inside string
      // literals. The dispatcher walks `RULES` and calls each rule's
      // `emit` when its `pattern.exec` matches. Each rule's
      // `requires` precondition is honoured here — `inside-procedure`
      // rules only fire when the call-sweep's per-instance proc stack
      // is non-empty (matching the legacy cascade's `if (stack.length
      // > 0)` gate).
      this.count += runRules(RULES, ctx, line, callScanLine, lineNum, {
        'inside-procedure': stack.length > 0,
      });
      if (stack.length > 0) {
        for (const scanLine of procStartBodyClauses ?? splitSingleLineIfClauses(callScanLine)) {
          trackFactoryBinding(ctx, stack[stack.length - 1]!, scanLine);
        }
      }

      // Don't scan call sites on the line that declares the procedure — it
      // would match the proc name itself in `Sub Outer()`.
      if (stack.length > 0) {
        const currentProc = stack[stack.length - 1]!;
        const scanLines = procStartBodyClauses ?? [callScanLine];
        for (const scanLine of scanLines) {
          scanRaiseEvents(ctx, scanLine, currentProc, lineNum);
          scanCallSites(ctx, scanLine, currentProc, lineNum);
        }
      }

      // Hueco 1: capture `Me.<Control>` references. Only inside procedures
      // because `Me` is only meaningful inside a form's class module.
      //
      // Issue #251: the module-level variable read/write scan rides the
      // same masked line and the same "inside a procedure body" gate. It
      // must not run on the signature line of a procedure — the empty
      // `procStartBodyClauses` array supplies that, exactly as it does for
      // the control scan.
      if (stack.length > 0) {
        const scanLines = procStartBodyClauses ?? [callScanLine];
        for (const scanLine of scanLines) {
          scanMeControlReferences(ctx, scanLine, stack[stack.length - 1]!, lineNum);
          scanModuleVariableReferences(ctx, scanLine, stack[stack.length - 1]!, lineNum);
        }
      }

      // SQL wrappers — only inside a procedure.  Use the ORIGINAL line — SQL is
      // inside string literals, so the masked line would strip the SQL content.
      if (stack.length > 0) {
        trackSqlVariableAssignment(lines as string[], i, sqlVariables);
        // Issue #253: the calling procedure is passed so a wrapper handed a
        // bare saved-query name can emit `procedure -> query`, the hop that
        // makes `procedure -> query -> table` traversable end to end.
        scanSqlInLine(
          ctx,
          line,
          lineNum,
          sqlTargetsThisFile,
          sqlVariables,
          stack[stack.length - 1]!,
        );
      } else {
        // Preserve file/module-level assignments for use as the fallback in
        // every procedure without mixing one procedure's locals into another.
        trackSqlVariableAssignment(lines as string[], i, moduleSqlVariables);
      }

      // H1 fix: detect statement-form Sub calls (no parens, no `Call` keyword).
      // Issue #45: split single-line `If … Then <body>` clauses first so the
      // actual call after `Then`/`Else`/`:` is not shadowed by the leading
      // keyword.
      if (stack.length > 0 && (!procedureStartLines.has(lineNum) || procStartBodyClauses?.length)) {
        // Note: `Set x = New ...` and `Set x = <Factory>(...)` are now
        // dispatched by the RULES table above. The factory body below
        // focuses on the procedural call-site scans that don't
        // reduce to a single regex.
        // Issue #265: the statement/qualified/`With` detectors read the `_`
        // mask so an argument list made only of string literals stays visible.
        const clauseLines =
          stmtProcStartBodyClauses ?? splitSingleLineIfClauses(stmtScanLine);
        // Issue #334: the receiver a `.Member` access on this line belongs
        // to. On a `With .Hijo` line the rule above has already pushed the
        // new frame, but `.Hijo` itself reads the ENCLOSING subject.
        // Issue #345: read from the chain stack, which agrees with
        // `vbaWithStack` except where only a chain can type the subject.
        const memberWithReceiver = WITH_START_RE.test(stmtScanLine)
          ? ctx.vbaWithChainStack[ctx.vbaWithChainStack.length - 2]
          : ctx.vbaWithChainStack[ctx.vbaWithChainStack.length - 1];
        // Issue #334: `splitSingleLineIfClauses` keeps only the body of a
        // single-line `If … Then …`; its condition is still a read.
        const ifCondition = stmtProcStartBodyClauses
          ? null
          : singleLineIfCondition(stmtScanLine);
        if (ifCondition) {
          // The condition text starts at the line's first non-blank.
          const conditionColumn = stmtScanLine.length - stmtScanLine.trimStart().length;
          scanMemberAccess(
            ctx,
            ifCondition,
            stack[stack.length - 1]!,
            lineNum,
            memberWithReceiver,
            conditionColumn,
          );
        }
            for (const clauseLine of clauseLines) {
              const caller = stack[stack.length - 1]!;
              // Issue #262: intrinsic filesystem STATEMENTS have reserved grammar,
              // not user-call grammar. Claim their exact shapes before the generic
              // statement-call detector can bind Kill/Open/Close to project code.
              if (
                emitVbaFilesystemStatementReference(
                  ctx,
                  caller,
                  clauseLine,
                  lineNum,
                )
              ) {
                continue;
              }

              const stmtCall = detectStatementCall(clauseLine);
          if (stmtCall) {
            // Returns true when a same-file calls edge was emitted; false
            // when the call was silenced (blacklist / runtime receiver /
            // unresolvable same-file target).
            const emitted = emitStatementCallEdge(ctx, caller, stmtCall.name, lineNum);
            // Round-3 (issue #108): if the statement-form Sub call did
            // NOT resolve, surface it as an unresolved reference. The
            // const-first disambiguation rule (FR-3.1) keeps ambiguous
            // bare-identifier reads out of the call bucket — a lone
            // `HayErrorEnRiesgo` is equally a `Const` read, so it stays
            // `unqualified-ident`.
            //
            // Issue #265: the two shapes that CANNOT be a Const read —
            // `Call Escribir` (the keyword is only valid on a procedure)
            // and `Escribir 1, 2` (a constant takes no argument list) —
            // are syntactically unambiguous calls and carry the canonical
            // `calls` kind instead, the same literal a resolved call edge
            // uses. The row itself is unchanged in every other respect, so
            // the two kinds only trade rows between them.
            if (!emitted && stmtCall.name !== caller.name && !isVbaKeyword(stmtCall.name)) {
              ctx.unresolvedReferences.push({
                fromNodeId: ctx.findOrCreateFunctionNodeId(caller),
                referenceName: stmtCall.name,
                referenceKind: stmtCall.unambiguous ? 'calls' : 'unqualified-ident',
                line: lineNum,
                column: 0,
                filePath: ctx.filePath,
                language: 'vba',
                metadata: { synthesizedBy: 'vba-statement-call-unresolved' },
              });
            }
          }

          // Fix 7 + Fix 2 + Issue #40: qualified statement-form calls
          // (`Receiver.Member args`) — the dominant cross-object call shape.
          const qualStmt = detectQualifiedStatementCall(clauseLine);
          if (qualStmt) {
            const caller = stack[stack.length - 1]!;
            if (ctx.shouldProcessQualifiedCall(qualStmt.receiver)) {
              // Returns true when a `calls` edge was emitted to a synthetic
              // stub node; false when the receiver is not eligible
              // (primitive / DAO-qualified / runtime). Round-3 (issue
              // #108): when the synthetic-stub path skips, the parent
              // caller still needs to see an `unresolved_refs` row so the
              // SQL filter `WHERE reference_kind = 'qualified-call'`
              // surfaces these from `(caller, qualified, line)` tuples the
              // resolver couldn't bind.
              emitQualifiedStatementCallEdge(
                ctx,
                caller,
                qualStmt.receiver,
                qualStmt.member,
                lineNum,
              );
            }
          }

          const withReceiver = ctx.vbaWithStack[ctx.vbaWithStack.length - 1];
          if (withReceiver) {
            const withCall = detectWithMemberCall(clauseLine);
            if (withCall && ctx.isLocalProjectClassVar(withReceiver)) {
              const caller = stack[stack.length - 1]!;
              emitQualifiedStatementCallEdge(ctx, caller, withReceiver, withCall.member, lineNum);
            } else if (withCall) {
              // Round-3 (FR-2.5): `.Member` inside a `With` block where the
              // receiver is NOT a project-class local (e.g. a runtime /
              // DAO-qualified `With rs` where `rs` is `DAO.Recordset`).
              // surface the call as `member-with` so the SQL filter can
              // detect these by shape.
              const caller = stack[stack.length - 1]!;
              ctx.unresolvedReferences.push({
                fromNodeId: ctx.findOrCreateFunctionNodeId(caller),
                referenceName: `${withReceiver}.${withCall.member}`,
                referenceKind: 'member-with',
                line: lineNum,
                column: 0,
                filePath: ctx.filePath,
                language: 'vba',
                metadata: { synthesizedBy: 'vba-with-member-unresolved' },
              });
            }
          }

          // Issue #334: member reads/writes (`obj.Prop`, `.Prop`, `Me.Prop`)
          // anywhere in the clause. Runs last so the call detectors' dedupe
          // keys suppress a duplicate of a call they already emitted.
          scanMemberAccess(ctx, clauseLine, stack[stack.length - 1]!, lineNum, memberWithReceiver);
        }

        // B4 (hueco 6): `DoCmd.OpenForm "FormName"` modelling — the literal
        // form name lives INSIDE a string literal, so scan the ORIGINAL
        // (unmasked) line. The receiver is the same proc-stack frame.
        const caller2 = stack[stack.length - 1]!;
        // Issue #48: shared OpenForm/OpenReport dispatch; OpenQuery emits an
        // `UnresolvedReference` and stays separate.
        scanDoCmdOpenCalls(ctx, line, callScanLine, caller2, lineNum);
        scanDoCmdOpenQuery(ctx, line, callScanLine, caller2, lineNum);
        // Issue #254: every remaining DoCmd verb that names an Access object
        // in a positional argument (RunMacro, TransferSpreadsheet, OutputTo,
        // ...). One table-driven dispatch; emits references only, never nodes.
        scanDoCmdObjectCalls(ctx, line, callScanLine, caller2, lineNum);
        // Issue #246: `DoCmd.Close acForm|acReport, "X"` closes the lifecycle
        // loop `opens-form` opens — a `references` edge to the SAME stub.
        scanDoCmdCloseCalls(ctx, line, callScanLine, caller2, lineNum);
        // Issue #44: cross-form bang references (`Forms!X` / `Forms("X")!Y`) —
        // scan the unmasked line (form name lives in a string literal in the
        // paren form).
        scanFormsBang(ctx, line, callScanLine, caller2, lineNum);

        // Issue #50: cross-form TempVars key accesses. Bang form scans the
        // masked line, paren + Add forms scan the original.
        sweepTempVars(ctx, callScanLine, line, lineNum, caller2);
      }

      if (endsProcedure) {
        const ending = stack.pop()!;
        procEndLines.set(ending.startLine, lineNum);
        sqlVariables.clear();
        for (const [name, value] of moduleSqlVariables) {
          sqlVariables.set(name, value);
        }
      }
    },
    finalize(ctx) {
      // Apply endLine to every emitted function node keyed by its startLine.
      // Functions without a recorded endLine (e.g. malformed VBA without an
      // `End`) keep their `endLine = startLine` from sweepProcedures —
      // which is the correct "single line" representation.
      for (const n of ctx.nodes) {
        if (n.kind !== 'function') continue;
        const end = procEndLines.get(n.startLine);
        if (end !== undefined) n.endLine = end;
      }
    },
  };

  return cls;
}
