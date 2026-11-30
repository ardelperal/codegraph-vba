/**
 * Call-site detection (REQ-CODE-4): paren-form calls (`CALL_RE`),
 * statement-form calls (`Foo arg` / `Call Foo`), qualified statement calls
 * (`Receiver.Member args`), `RaiseEvent`, and the `With` receiver/member
 * helpers. Emits same-file `calls` edges and heuristic cross-module
 * `calls` edges to synthetic stubs (`vba-name-resolution`).
 */
import { generateNodeId } from '../tree-sitter-helpers';
import {
  PRIMITIVE_TYPES,
  CALL_KEYWORD_BLACKLIST,
  RUNTIME_RECEIVER_BLACKLIST,
} from './constants';
import { isRuntimeObject } from './runtime-objects';
import { VbaExtractorContext, ProcInfo } from './context';

/**
 * Call-site regex — captures either `Name(...)` (same-file candidate) or
 * `Receiver.Member(...)` (qualified). The receiver AND member alternatives
 * accept BOTH the bare form (`Foo`) and the VBA bracketed form (`[Foo Bar]`)
 * — bracketed captures win when present; brackets are stripped by the regex
 * itself. Issue #54 added the bracketed alternative so
 * `[FUNCIONES UTILES].FormatearFecha(fecha)` is no longer silently dropped.
 */
const CALL_RE =
  /(?<![\w.])(?:\[([^\]]+)\]|(\p{L}[\p{L}\p{N}_]*))(?:\.(?:\[([^\]]+)\]|(\p{L}[\p{L}\p{N}_]*)))?\s*\(/gu;

/**
 * The `callDedupe` key for one call/member-access edge. Every emitter in this
 * file builds its key here so a paren call, a statement call and a member
 * read of the same `qualified` target on the same line share one key. A
 * `get` read has no suffix (it IS a call of the getter or method); `let` and
 * `set` writes are told apart so a read and a write on one line both land.
 */
export function callDedupeKey(
  callerName: string,
  qualified: string,
  lineNum: number,
  access?: MemberAccessKind,
): string {
  const suffix = access === 'let' || access === 'set' ? `:${access}` : '';
  return `${callerName}->${qualified}@${lineNum}${suffix}`;
}

/**
 * Issue #334: whether a procedure with `accessor` (`metadata.accessor`:
 * undefined for a Sub/Function, else `get`/`let`/`set`) satisfies a member
 * access of kind `access`. `get` accepts a `Property Get` or a plain
 * Sub/Function; `let`/`set` accept only their own accessor; no access (an
 * ordinary call) accepts everything. Shared by the same-file `Me` path and
 * the post-extraction stub resolver.
 */
export function accessorMatches(access: unknown, accessor: unknown): boolean {
  if (access === 'get') return accessor === undefined || accessor === 'get';
  if (access === 'let' || access === 'set') return accessor === access;
  return true;
}

const RAISE_EVENT_RE = /\bRaiseEvent\s+(\p{L}[\p{L}\p{N}_]*)\b/giu;

export function scanRaiseEvents(
  ctx: VbaExtractorContext,
  line: string,
  from: ProcInfo,
  lineNum: number,
): void {
  RAISE_EVENT_RE.lastIndex = 0;
  let m: RegExpExecArray | null;
  while ((m = RAISE_EVENT_RE.exec(line)) !== null) {
    const eventName = m[1] ?? '';
    const eventNode = ctx.localEvents.get(eventName.toLowerCase());
    if (!eventNode) continue;
    // Issue #152: bump the per-event fanout counter BEFORE pushing the
    // edge. The orchestrator's `applyRaiseFanoutGate` reads this map to
    // decide which event nodes to flag `metadata.highFanout: true` and
    // which `raises-event` edges to drop. Counting in the same walk is
    // free — one Map.get / Map.set per raise site.
    ctx.raiseEventCounts.set(
      eventNode.id,
      (ctx.raiseEventCounts.get(eventNode.id) ?? 0) + 1,
    );
    ctx.edges.push({
      source: ctx.findOrCreateFunctionNodeId(from),
      target: eventNode.id,
      kind: 'raises-event',
      provenance: 'parser',
      metadata: { eventName },
      line: lineNum,
      column: m.index,
    });
  }
}

export function scanCallSites(
  ctx: VbaExtractorContext,
  line: string,
  from: ProcInfo,
  lineNum: number,
): void {
  const arrayAssignment = /^\s*(\p{L}[\p{L}\p{N}_]*)\s*=\s*Array\s*\(/iu.exec(line);
  if (arrayAssignment?.[1]) {
    // Issue #205: scope the `isArray` mutation to the current proc
    // bucket so a `x = Array(...)` inside `Sub Foo` does not flip
    // the `isArray` flag on a `Dim x As String` declared in
    // `Sub Bar` (or at module level).
    const existing = ctx.lookupLocalVarType(arrayAssignment[1]);
    if (existing) existing.isArray = true;
  }
  CALL_RE.lastIndex = 0;
  let m: RegExpExecArray | null;
  while ((m = CALL_RE.exec(line)) !== null) {
    // Issue #54: CALL_RE groups (1)/(2) are alternative captures for the
    // receiver position, (3)/(4) for the member position. The bracketed
    // alternative wins when present; the captured value is already
    // unwrapped by the regex.
    const receiver = m[1] ?? m[2] ?? '';
    const member = m[3] ?? m[4] ?? '';
    if (!receiver) continue;
    if (!member && ctx.lookupLocalVarType(receiver)?.isArray) continue;
    // Issue #190: procedure-scoped param-array recognition. A
    // `ByRef name() As Type` (or `ByVal name() As Type`) on this
    // procedure's signature makes `name` an array for the duration of
    // the body. The check is on the CURRENT procedure's
    // `arrayParameters` set, not on the file-global `localVarTypeMap`,
    // so a same-named parameter on a different procedure cannot suppress
    // a genuine missing-call elsewhere in the file.
    if (
      !member &&
      from.arrayParameters !== undefined &&
      from.arrayParameters.includes(receiver.toLowerCase())
    ) {
      continue;
    }
    // Skip VBA control-flow keywords.
    if (CALL_KEYWORD_BLACKLIST.has(receiver)) continue;
    if (member && CALL_KEYWORD_BLACKLIST.has(member)) continue;
    // Skip Access runtime objects — `Me`, `DoCmd`, `Application`, etc.
    // These calls are real but the targets are NOT user code; emitting
    // synthetic function nodes for them pollutes the graph (audit W4).
    if (RUNTIME_RECEIVER_BLACKLIST.has(receiver)) continue;
    if (member && RUNTIME_RECEIVER_BLACKLIST.has(member)) continue;
    // Skip the receiver when it equals the containing procedure (self-call).
    if (receiver === from.name && !member) continue;

    const col = m.index;

    if (!member) {
      // Bare `Name(...)` — same-file resolution.
      const localFuncNode = ctx.findFunctionNodeByName(receiver);
      if (!localFuncNode) {
        // Round-3 (FR-2.1, issue #108): the call-sweep path used to
        // silent-skip here, leaving the paren-form unresolvable call
        // invisible in `unresolved_refs`. Surface it as canonical `'calls'`
        // so consumers use the same kind as resolved call edges.
        ctx.unresolvedReferences.push({
          fromNodeId: ctx.findOrCreateFunctionNodeId(from),
          referenceName: receiver,
          referenceKind: 'calls',
          line: lineNum,
          column: col,
          filePath: ctx.filePath,
          language: 'vba',
          metadata: { synthesizedBy: 'vba-paren-call-unresolved' },
        });
        continue;
      }
      ctx.edges.push({
        source: ctx.findOrCreateFunctionNodeId(from),
        target: localFuncNode.id,
        kind: 'calls',
        line: lineNum,
        column: col,
      });
    } else {
      // Qualified `Receiver.Member(...)` — synthesize the call target only
      // for project-class local variables or undeclared module candidates.
      if (!ctx.shouldProcessQualifiedCall(receiver)) {
        // Round-3 (FR-2.2): receiver is a declared primitive or
        // runtime-blacklisted. Surface the qualified call as
        // `'qualified-call'` so the SQL filter still sees these from
        // `(caller, qualified, line)` tuples the resolver can't bind.
        ctx.unresolvedReferences.push({
          fromNodeId: ctx.findOrCreateFunctionNodeId(from),
          referenceName: `${receiver}.${member}`,
          referenceKind: 'qualified-call',
          line: lineNum,
          column: col,
          filePath: ctx.filePath,
          language: 'vba',
          metadata: { synthesizedBy: 'vba-qualified-call-unresolved' },
        });
        continue;
      }
      // #12a: `receiverType` resolves to the real class name when
      // `receiver` is a declared project-class local var; otherwise it's the
      // raw `receiver` text unchanged (e.g. `.bas`-qualified module calls).
      //
      // Antigravity audit Task 3 (refined gate): if `receiver` is a
      // file-local variable declared as a PRIMITIVE, skip emission — the
      // stub `<receiver>.<member>` would be dead-end graph pollution no
      // resolver could ever repoint. Cross-module qualified calls like
      // `modUtils.Foo(1)` are unaffected (`modUtils` is not a local var).
      // Issue #205: lookup is two-tier (current proc → module) so the
      // primitive-gate fires on the type declared IN this procedure,
      // not the type declared in whichever procedure happened to write
      // to `localVarTypeMap` last.
      const recvEntry = ctx.lookupLocalVarType(receiver);
      if (recvEntry && PRIMITIVE_TYPES.has(recvEntry.outer.toLowerCase())) {
        // Match the round-3 surfaced row so the SQL filter has the
        // receiver/member string even when the stub emission was
        // suppressed.
        ctx.unresolvedReferences.push({
          fromNodeId: ctx.findOrCreateFunctionNodeId(from),
          referenceName: `${receiver}.${member}`,
          referenceKind: 'qualified-call',
          line: lineNum,
          column: col,
          filePath: ctx.filePath,
          language: 'vba',
          metadata: { synthesizedBy: 'vba-qualified-call-unresolved' },
        });
        continue;
      }
      const typedByProc = undeclaredReceiverKind(ctx, from, receiver);
      const receiverType =
        typedByProc && typeof typedByProc === 'object'
          ? typedByProc.type
          : ctx.resolveReceiverType(receiver);
      // Issue #245: a call whose RESOLVED receiver type is a VBA/Access
      // runtime object (`Dim c As New Collection` → `Collection.Add`,
      // `VBA.DoEvents`, `fso.FileExists`) can never name user code. The
      // resolver already declines to repoint these edges
      // (`repointDecision: 'declined-runtime'`), but the stub NODE was
      // created anyway and leaked into symbol search and node counts.
      // Gate BEFORE `generateNodeId` so no node and no `calls` edge is
      // born. Nothing else changes: this branch never pushed an
      // `UnresolvedReference`, so `unresolvedByKind` is untouched.
      if (isRuntimeObject(receiverType)) continue;
      const qualified = `${receiverType}.${member}`;
      // Avoid emitting duplicate edges for the same call (within a line).
      const dedupeKey = callDedupeKey(from.name, qualified, lineNum);
      if (ctx.callDedupe.has(dedupeKey)) continue;
      ctx.callDedupe.add(dedupeKey);

      const synthId = generateNodeId(
        ctx.filePath,
        'function',
        qualified,
        lineNum,
      );
      // Only add the synthetic function node once per (file, qualified, line).
      if (!ctx.synthFunctionNodeIds.has(synthId)) {
        ctx.synthFunctionNodeIds.add(synthId);
        ctx.nodes.push({
          id: synthId,
          kind: 'function',
          name: qualified,
          qualifiedName: qualified,
          filePath: ctx.filePath,
          language: 'vba',
          startLine: lineNum,
          endLine: lineNum,
          startColumn: col,
          endColumn: col + qualified.length,
          visibility: 'public',
          // #12a: tag the stub so the post-extraction resolver (#12b)
          // can find and repoint it. Issue #345: a receiver this file never
          // declares may be a Public variable of a standard module.
          metadata: { stub: true, ...(typedByProc === 'global' ? { undeclaredReceiver: true } : {}) },
          updatedAt: Date.now(),
        });
      }
      ctx.edges.push({
        source: ctx.findOrCreateFunctionNodeId(from),
        target: synthId,
        kind: 'calls',
        provenance: 'heuristic',
        metadata: {
          synthesizedBy: 'vba-name-resolution',
          stub: true,
          receiverType,
          member,
        },
        line: lineNum,
        column: col,
      });
    }
  }
}

/**
 * Issue #45: split a single-line VBA `If <cond> Then <body>` into one or
 * more statement-clause fragments the statement-call detectors can process
 * (`If x Then Foo Else Bar`, colon-separated `If x Then DoA: DoB`). When the
 * line is not a single-line `If … Then` shape, returns `[<line>]` so
 * block-form `If` still works through the per-line scan. `GoTo`/`Exit`/
 * `Resume` clauses are filtered out. `line` is the string-literal-masked
 * scan line, which makes global `:`/`Else` splitting safe.
 */
export function splitSingleLineIfClauses(line: string): string[] {
  const trimmed = line.trimStart();
  if (!trimmed) return [];
  // Match `If <cond> Then <body>` with a non-greedy condition. Requiring
  // at least one whitespace character after `Then` ensures the block
  // form `If x Then` (with the body on subsequent lines) is left alone.
  const ifThenRe = /^If\s[\s\S]+?\bThen\b\s+/i;
  const m = ifThenRe.exec(trimmed);
  if (!m) {
    // Not a single-line `If … Then` — preserve the original line.
    return [line];
  }
  const body = trimmed.slice(m[0].length);
  // Split on top-level `Else` (case-insensitive; word-bounded).
  const elseClauses = body.split(/\s+Else\s+/i);
  const clauses: string[] = [];
  for (const elseClause of elseClauses) {
    // Split each Else-clause on `:` for multi-statement single-line
    // `If` bodies. VBA expressions never contain `:`, so a global
    // split is correct on a masked line.
    const subStatements = elseClause.split(':');
    for (const sub of subStatements) {
      const t = sub.trim();
      if (!t) continue;
      // Defense in depth: GoTo / Exit / Resume are VBA control-flow
      // statements, not Sub calls — drop them before they reach the
      // statement-call detectors.
      if (/^(?:GoTo|Exit|Resume)\b/i.test(t)) continue;
      clauses.push(t);
    }
  }
  return clauses;
}

/**
 * Issue #265: the outcome of `detectStatementCall`.
 *
 * `unambiguous` records whether the *syntax* of the statement can only be a
 * procedure call:
 *
 *  - `Call MySub`   — the `Call` keyword is only valid on a procedure.
 *  - `MySub 1, 2`   — a constant cannot take an argument list.
 *  - `MySub`        — AMBIGUOUS: a bare identifier is equally a `Const` read.
 *
 * The call sweep uses this to pick the unresolved-reference kind: `calls` for
 * the two unambiguous shapes, `unqualified-ident` for the bare read (the
 * bucket the const-first disambiguation rule of issue #108 / FR-3.1 needs).
 */
export interface StatementCall {
  /** The called procedure name (the leading identifier). */
  name: string;
  /** True when the `Call` keyword or an argument list rules out a Const read. */
  unambiguous: boolean;
}

/**
 * H1: detect a statement-form Sub call (`MySub`, `MySub arg1, x`,
 * `Call MySub arg1`). Returns the called proc name plus its syntactic
 * unambiguity (issue #265), or null for declarations, assignments,
 * comments, keyword lines, and the paren form (handled by CALL_RE).
 */
export function detectStatementCall(line: string): StatementCall | null {
  let trimmed = line.trimStart();
  if (!trimmed) return null;
  // Strip `Call ` keyword if present — same call shape after. Issue #265:
  // remember that it was there; `Call X` cannot be a Const read.
  const hasCallKeyword = /^Call\s/i.test(trimmed);
  if (hasCallKeyword) {
    trimmed = trimmed.replace(/^Call\s+/i, '');
  }
  // Skip comment lines.
  if (trimmed.startsWith("'") || trimmed.startsWith('Rem ')) return null;
  // Skip declarations: Dim/Private/Public/Static/Global/Const/ReDim.
  if (/^(Dim|Private|Public|Static|Global|Const|ReDim)\s/i.test(trimmed)) return null;
  // Extract the leading identifier.
  const m = /^(\p{L}[\p{L}\p{N}_]*)/u.exec(trimmed);
  if (!m) return null;
  const procName = m[1] ?? '';
  const rest = trimmed.slice(procName.length);
  // `MySub(...)` is parens-form and already handled by CALL_RE.
  if (rest.startsWith('(')) return null;
  // Bare `MySub` is a valid no-argument statement-form Sub call.
  if (rest.length === 0) return { name: procName, unambiguous: hasCallKeyword };
  const nextCh = trimmed.charAt(procName.length);
  if (nextCh !== ' ' && nextCh !== '\t') return null;
  const args = rest.trimStart();
  // Skip leading-identifier assignments (`X = ...`). Do not reject `=` inside
  // argument expressions because named arguments use `:=` and comparisons can
  // appear in expressions.
  if (args.startsWith('=')) return null;
  // Issue #265: `args` is measured AFTER trimming, so `MySub   ` (trailing
  // whitespace only) stays the ambiguous bare-identifier shape.
  return { name: procName, unambiguous: hasCallKeyword || args.length > 0 };
}

/**
 * H1: emit a same-file `calls` edge for a statement-form Sub call to the
 * already-emitted function node named `procName`. Returns `true` when a
 * `calls` edge was pushed, `false` when the call was silenced
 * (blacklist / runtime / self-call / unresolvable). Round-3 (issue
 * #108) needs that boolean so the call sweep can fall through to push
 * an `unqualified-ident` unresolved reference.
 */
export function emitStatementCallEdge(
  ctx: VbaExtractorContext,
  caller: ProcInfo,
  procName: string,
  lineNum: number,
): boolean {
  if (procName === caller.name) return false; // skip self-call
  if (CALL_KEYWORD_BLACKLIST.has(procName)) return false;
  if (RUNTIME_RECEIVER_BLACKLIST.has(procName)) return false;
  const target = ctx.findFunctionNodeByName(procName);
  if (!target) return false;
  ctx.edges.push({
    source: ctx.findOrCreateFunctionNodeId(caller),
    target: target.id,
    kind: 'calls',
    line: lineNum,
    column: 0,
  });
  return true;
}

/**
 * Fix 7: detect a qualified statement-form call — `Receiver.Member <args>`
 * where `Receiver.Member` is NOT followed by `(`. Distinct from the paren
 * form (handled by CALL_RE). Property assignments and blacklisted
 * receivers/members are excluded. Returns `{receiver, member}` or null.
 */
export function detectQualifiedStatementCall(
  line: string,
): { receiver: string; member: string } | null {
  let trimmed = line.trimStart();
  if (!trimmed) return null;
  // Strip `Call` keyword — same call shape after it.
  if (/^Call\s/i.test(trimmed)) trimmed = trimmed.replace(/^Call\s+/i, '');
  // Skip comment lines.
  if (trimmed.startsWith("'") || /^Rem(\s|$)/i.test(trimmed)) return null;
  // Skip declarations.
  if (/^(Dim|Private|Public|Static|Global|Const|ReDim)\s/i.test(trimmed)) return null;
  // Issue #54: the receiver alternative accepts BOTH the bare form
  // (`Foo`) and the VBA bracketed form (`[Foo Bar]`). Same for the member.
  const receiverM = /^(?:\[([^\]]+)\]|(\p{L}[\p{L}\p{N}_]*))/u.exec(trimmed);
  if (!receiverM) return null;
  const receiver = receiverM[1] ?? receiverM[2] ?? '';
  const rest = trimmed.slice(receiverM[0].length);
  // Must have a dot separator.
  if (!rest.startsWith('.')) return null;
  // Extract member identifier.
  const memberRest = rest.slice(1); // skip the dot
  const memberM = /^(?:\[([^\]]+)\]|(\p{L}[\p{L}\p{N}_]*))/u.exec(memberRest);
  if (!memberM) return null;
  const member = memberM[1] ?? memberM[2] ?? '';
  const afterMember = memberRest.slice(memberM[0].length);
  // Must NOT be followed by `(` — the paren form is handled by CALL_RE.
  if (afterMember.startsWith('(')) return null;
  // Must be followed by space/tab (args present) OR end of line (no args).
  if (afterMember.length > 0) {
    const ch = afterMember.charAt(0);
    if (ch !== ' ' && ch !== '\t') return null;
    // Skip property assignments: `Receiver.Prop = value`.
    const argsText = afterMember.trimStart();
    if (argsText.startsWith('=')) return null;
  }
  // Respect the keyword and runtime blacklists.
  if (CALL_KEYWORD_BLACKLIST.has(receiver)) return null;
  if (RUNTIME_RECEIVER_BLACKLIST.has(receiver)) return null;
  if (CALL_KEYWORD_BLACKLIST.has(member)) return null;
  if (RUNTIME_RECEIVER_BLACKLIST.has(member)) return null;
  return { receiver, member };
}

/**
 * Fix 7: emit a heuristic `calls` edge for a qualified statement-form call.
 * Same shape as the qualified-paren path in `scanCallSites` — reuses the
 * same `callDedupe` / `synthFunctionNodeIds` sets so a paren and non-paren
 * form on the same line don't create duplicate edges.
 */
export function emitQualifiedStatementCallEdge(
  ctx: VbaExtractorContext,
  caller: ProcInfo,
  receiver: string,
  member: string,
  lineNum: number,
): void {
  // Eligibility is checked before this call. Project-class local receivers
  // resolve to their class name; undeclared receivers stay as raw module-name
  // candidates (issue #345: or a same-file typed getter's return type).
  const typedByProc = undeclaredReceiverKind(ctx, caller, receiver);
  const receiverType =
    typedByProc && typeof typedByProc === 'object'
      ? typedByProc.type
      : ctx.resolveReceiverType(receiver);
  // Issue #245 — same runtime-object node gate as the paren-form path in
  // `scanCallSites`. Statement-form `Call VBA.DoEvents` / `col.Add x` must
  // not synthesize a stub node either. No `UnresolvedReference` was emitted
  // on this path before, and none is emitted now.
  if (isRuntimeObject(receiverType)) return;
  const qualified = `${receiverType}.${member}`;
  const dedupeKey = callDedupeKey(caller.name, qualified, lineNum);
  if (ctx.callDedupe.has(dedupeKey)) return;
  ctx.callDedupe.add(dedupeKey);

  const synthId = generateNodeId(ctx.filePath, 'function', qualified, lineNum);
  if (!ctx.synthFunctionNodeIds.has(synthId)) {
    ctx.synthFunctionNodeIds.add(synthId);
    ctx.nodes.push({
      id: synthId,
      kind: 'function',
      name: qualified,
      qualifiedName: qualified,
      filePath: ctx.filePath,
      language: 'vba',
      startLine: lineNum,
      endLine: lineNum,
      startColumn: 0,
      endColumn: qualified.length,
      visibility: 'public',
      metadata: { stub: true, ...(typedByProc === 'global' ? { undeclaredReceiver: true } : {}) },
      updatedAt: Date.now(),
    });
  }
  ctx.edges.push({
    source: ctx.findOrCreateFunctionNodeId(caller),
    target: synthId,
    kind: 'calls',
    provenance: 'heuristic',
    metadata: {
      synthesizedBy: 'vba-name-resolution',
      stub: true,
      receiverType,
      member,
    },
    line: lineNum,
    column: 0,
  });
}

/**
 * Issue #43: normalize the receiver of a `With <expr>` block to a bare
 * identifier, or null when it is a keyword / runtime object / unparseable.
 */
export function normalizeWithReceiver(expr: string): string | null {
  let receiver = expr.trim();
  if (!receiver) return null;
  if (/^Call\s/i.test(receiver)) receiver = receiver.replace(/^Call\s+/i, '').trimStart();
  if (receiver.startsWith('[')) {
    const m = /^\[([^\]]+)\]/u.exec(receiver);
    if (!m) return null;
    receiver = m[1] ?? '';
  } else {
    const m = /^(\p{L}[\p{L}\p{N}_]*)/u.exec(receiver);
    if (!m) return null;
    receiver = m[1] ?? '';
  }
  if (!receiver) return null;
  if (CALL_KEYWORD_BLACKLIST.has(receiver)) return null;
  if (RUNTIME_RECEIVER_BLACKLIST.has(receiver)) return null;
  return receiver;
}

/**
 * Issue #43: detect a `.Member` call inside a `With` block (leading-dot
 * member reference that is a call, not a property assignment).
 */
export function detectWithMemberCall(line: string): { member: string } | null {
  let trimmed = line.trimStart();
  if (!trimmed) return null;
  if (/^Call\s/i.test(trimmed)) trimmed = trimmed.replace(/^Call\s+/i, '').trimStart();
  if (trimmed.startsWith("'") || /^Rem(\s|$)/i.test(trimmed)) return null;
  if (!trimmed.startsWith('.')) return null;
  const memberRest = trimmed.slice(1);
  const memberM = /^(\p{L}[\p{L}\p{N}_]*)/u.exec(memberRest);
  if (!memberM) return null;
  const member = memberM[1] ?? '';
  const afterMember = memberRest.slice(member.length);
  if (afterMember.length > 0) {
    const ch = afterMember.charAt(0);
    if (ch !== '(' && ch !== ' ' && ch !== '\t') return null;
    const argsText = afterMember.trimStart();
    if (argsText.startsWith('=')) return null;
  }
  if (CALL_KEYWORD_BLACKLIST.has(member)) return null;
  if (RUNTIME_RECEIVER_BLACKLIST.has(member)) return null;
  return { member };
}

/** Issue #334: how a member access touches the property it names. */
export type MemberAccessKind = 'get' | 'let' | 'set';

/**
 * Issue #334: `recv.Member` where `recv` starts a chain — not preceded by an
 * identifier character, `.`, `]` or `!`. Groups (1)/(2) receiver, (3)/(4)
 * member. Only the FIRST segment of a chain matches: after `a.Hijo` the
 * scan resumes on `.IDCalc`, whose `.` blocks a new receiver match.
 */
const MEMBER_ACCESS_RE =
  /(?<![\p{L}\p{N}_.\]!])(?:\[([^\]]+)\]|(\p{L}[\p{L}\p{N}_]*))\.(?:\[([^\]]+)\]|(\p{L}[\p{L}\p{N}_]*))/gu;

/**
 * Issue #334: a receiver-less `.Member` inside a `With` block — the `.` is
 * not preceded by an identifier character, `)`, `]`, `.` or `!`.
 */
const WITH_MEMBER_ACCESS_RE =
  /(?<![\p{L}\p{N}_)\].!])\.(?:\[([^\]]+)\]|(\p{L}[\p{L}\p{N}_]*))/gu;

/**
 * Issue #334: the condition of a single-line `If <cond> Then <body>`, as the
 * text `If <cond> Then`. `splitSingleLineIfClauses` keeps only the body, so
 * the call sweep scans the condition for member reads separately. Returns
 * null when `line` is not a single-line `If`.
 */
export function singleLineIfCondition(line: string): string | null {
  const m = /^If\s[\s\S]+?\bThen\b(?=\s+\S)/i.exec(line.trimStart());
  return m ? m[0] : null;
}

/**
 * Issue #334: classify one member access inside a statement clause. A write
 * is the clause's assignment target: `recv.Prop = v` / `Let recv.Prop = v`
 * (`let`), a `For recv.Prop = a To b` loop counter (`let`) or
 * `Set recv.Prop = o` (`set`). Everything else — the right-hand
 * side, an argument, a condition, a concatenation, the first segment of a
 * longer chain (`a.Hijo.X = 1` reads `Hijo`) — is a read (`get`).
 */
function classifyMemberAccess(clause: string, start: number, end: number): MemberAccessKind {
  if (!/^\s*=(?![=<>])/.test(clause.slice(end))) return 'get';
  const prefix = clause.slice(0, start).trim();
  if (prefix === '' || /^(?:Let|For)$/i.test(prefix)) return 'let';
  if (/^Set$/i.test(prefix)) return 'set';
  return 'get';
}

/**
 * Issue #334: pick this file's own accessor for `Me.<member>`. `get` takes a
 * `Property Get` or a plain Sub/Function; `let`/`set` only their accessor.
 */
function findSameFileAccessor(
  ctx: VbaExtractorContext,
  member: string,
  access: MemberAccessKind,
): ProcInfo | undefined {
  let bucket = ctx.localProcs.get(member);
  if (!bucket) {
    const lower = member.toLowerCase();
    for (const [name, procs] of ctx.localProcs) {
      if (name.toLowerCase() === lower) {
        bucket = procs;
        break;
      }
    }
  }
  if (!bucket) return undefined;
  return bucket.find((proc) => {
    const node = ctx.functionNodeByStartLine.get(proc.startLine);
    const accessor = (node?.metadata as Record<string, unknown> | undefined)?.accessor;
    return accessorMatches(access, accessor);
  });
}

/**
 * Issue #345: one segment of a member chain. `args` is true when the segment
 * is followed by an argument list (`a.Items(1).X`): it can only be a hop
 * through a getter or function that takes parameters.
 */
interface ChainSegment {
  name: string;
  args: boolean;
}

/**
 * Issue #345: what a receiver expression is typed by, as far as this file
 * can tell.
 *
 *  - `type`    — a project-class type known here (a typed local, parameter,
 *                field, `Me.Field`, a same-file getter's return type);
 *  - `global`  — a name this file does not declare: the resolver types it
 *                when exactly one standard module declares a `Public`
 *                variable of that name with a project-class type;
 *  - `factory` — an `Object` / `Variant` local last `Set` from a factory
 *                this file does not define: the resolver types it by the
 *                factory's declared return type.
 *
 * `hops` are the chain segments between the head and the accessed member;
 * the resolver walks them through each type's getters and public fields.
 */
interface ReceiverHead {
  kind: 'type' | 'global' | 'factory';
  /** The type (`type`), the variable (`global`) or the factory name (`factory`). */
  name: string;
  /** The standard module a `factory` was qualified with (`Module.Factory`). */
  module?: string;
  hops: ChainSegment[];
}

const CHAIN_SEGMENT_RE = /\[([^\]]+)\]|(\p{L}[\p{L}\p{N}_]*)/uy;

/** Index of the `)` closing the `(` at `open`, or -1. */
function closingParen(text: string, open: number): number {
  let depth = 0;
  for (let i = open; i < text.length; i++) {
    const ch = text[i];
    if (ch === '(') depth++;
    else if (ch === ')') {
      depth--;
      if (depth === 0) return i;
    }
  }
  return -1;
}

/**
 * Issue #345: the chain segments written right after `pos` in `stmt`
 * (`.Hijo.IDCalc`, `(1).X`). Sets `prev.args` when an argument list follows
 * the segment before. Each returned entry carries the offset its name ends at.
 */
function readChainContinuation(
  stmt: string,
  pos: number,
  prev: ChainSegment,
): Array<ChainSegment & { end: number }> {
  const out: Array<ChainSegment & { end: number }> = [];
  let last: ChainSegment = prev;
  for (;;) {
    if (stmt[pos] === '(') {
      const close = closingParen(stmt, pos);
      if (close < 0) break;
      last.args = true;
      pos = close + 1;
    }
    if (stmt[pos] !== '.') break;
    CHAIN_SEGMENT_RE.lastIndex = pos + 1;
    const m = CHAIN_SEGMENT_RE.exec(stmt);
    if (!m) break;
    const seg = { name: m[1] ?? m[2] ?? '', args: false, end: pos + 1 + m[0].length };
    if (!seg.name) break;
    out.push(seg);
    last = seg;
    pos = seg.end;
  }
  return out;
}

/** Issue #345: split a `With` chain subject (`a.Hijo`, `Me.[X Y]`) into segments. */
function splitChainText(text: string): ChainSegment[] {
  const out: ChainSegment[] = [];
  const re = /\[([^\]]+)\]|(\p{L}[\p{L}\p{N}_]*)/gu;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) out.push({ name: m[1] ?? m[2] ?? '', args: false });
  return out;
}

/**
 * Issue #345: classify a bare receiver name this file does not type as a
 * local: `'global'` when it may be a Public variable of another module, a
 * `{ type }` when it is a same-file getter with a project-class return type,
 * or `null` when it is declared here, shadowed by a parameter or body `Dim`,
 * a runtime object, a keyword or any other same-file procedure.
 */
export function undeclaredReceiverKind(
  ctx: VbaExtractorContext,
  from: ProcInfo,
  receiver: string,
): 'global' | { type: string } | null {
  const name = receiver.replace(/^\[|\]$/g, '');
  if (!name || /^me$/i.test(name)) return null;
  if (ctx.lookupLocalVarType(name)) return null;
  if (ctx.isProcLocalName(String(from.startLine), name)) return null;
  if (
    isRuntimeObject(name) ||
    RUNTIME_RECEIVER_BLACKLIST.has(name) ||
    CALL_KEYWORD_BLACKLIST.has(name)
  ) {
    return null;
  }
  if (ctx.hasSameFileProc(name)) {
    const type = ctx.sameFileReturnType(name);
    return type ? { type } : null;
  }
  return ctx.optionExplicit ? 'global' : null;
}

/**
 * Issue #345: type the receiver expression `segs` (the chain written before
 * the accessed member). Returns null when nothing types it (fail closed).
 */
function resolveReceiverHead(
  ctx: VbaExtractorContext,
  from: ProcInfo,
  segs: ChainSegment[],
): ReceiverHead | null {
  const head = segs[0];
  if (!head || head.args) return null;
  const rest = segs.slice(1);
  if (/^me$/i.test(head.name)) {
    if (!/\.(?:cls|frm)$/i.test(ctx.filePath)) return null;
    const first = rest[0];
    if (!first) return null;
    const field = first.args ? undefined : ctx.lookupModuleVarType(first.name);
    if (field) return { kind: 'type', name: field.outer, hops: rest.slice(1) };
    const ret = ctx.sameFileReturnType(first.name);
    return ret ? { kind: 'type', name: ret, hops: rest.slice(1) } : null;
  }
  if (ctx.isLocalProjectClassVar(head.name)) {
    return { kind: 'type', name: ctx.resolveReceiverType(head.name), hops: rest };
  }
  const declared = ctx.lookupLocalVarType(head.name);
  if (declared) {
    const outer = declared.outer.toLowerCase();
    if (declared.qualified || declared.isArray || (outer !== 'object' && outer !== 'variant')) {
      return null;
    }
    const binding = ctx.lookupFactoryBinding(String(from.startLine), head.name);
    if (!binding) return null;
    return {
      kind: 'factory',
      name: binding.factory,
      ...(binding.module ? { module: binding.module } : {}),
      hops: rest,
    };
  }
  const kind = undeclaredReceiverKind(ctx, from, head.name);
  if (kind === null) return null;
  if (kind === 'global') {
    return { kind: 'global', name: head.name.replace(/^\[|\]$/g, ''), hops: rest };
  }
  return { kind: 'type', name: kind.type, hops: rest };
}

/**
 * Issue #334: link a member of THIS file's own class/form straight to its
 * same-file accessor (`Me.Prop`; issue #345: also a receiver-less getter
 * used as a chain head, `Hijo.IDCalc`).
 */
function emitSameFileAccessorEdge(
  ctx: VbaExtractorContext,
  from: ProcInfo,
  member: string,
  access: MemberAccessKind,
  lineNum: number,
  col: number,
  receiverType: string,
): void {
  const proc = findSameFileAccessor(ctx, member, access);
  if (!proc) return;
  const sourceId = ctx.findOrCreateFunctionNodeId(from);
  const targetId = ctx.findOrCreateFunctionNodeId(proc);
  if (sourceId === targetId) return;
  const dedupeKey = callDedupeKey(from.name, proc.qualifiedName, lineNum, access);
  if (ctx.callDedupe.has(dedupeKey)) return;
  ctx.callDedupe.add(dedupeKey);
  ctx.edges.push({
    source: sourceId,
    target: targetId,
    kind: 'calls',
    provenance: 'heuristic',
    metadata: {
      synthesizedBy: 'vba-member-access',
      receiverType,
      member: proc.name,
      access,
    },
    line: lineNum,
    column: col,
  });
}

/**
 * Issue #334: emit one member-access edge. Typed project-class receivers get
 * a per-access stub `${type}.${member}` that the post-extraction resolver
 * narrows by accessor (and removes when nothing matches). `Me` in a class or
 * form module links straight to the same-file accessor.
 *
 * Issue #345: `receiver` is the whole chain written before `member`. A
 * receiver that is not a plain typed local is typed by `resolveReceiverHead`;
 * the stub then carries the head and the hops (`receiverHead`,
 * `receiverModule`, `receiverChain`) for the resolver to walk. A plain typed
 * local keeps the #334 stub exactly.
 */
function emitMemberAccess(
  ctx: VbaExtractorContext,
  from: ProcInfo,
  receiver: ChainSegment[],
  member: string,
  access: MemberAccessKind,
  lineNum: number,
  col: number,
): void {
  const only = receiver.length === 1 ? receiver[0]! : undefined;
  if (only && /^me$/i.test(only.name)) {
    if (!/\.(?:cls|frm)$/i.test(ctx.filePath)) return;
    emitSameFileAccessorEdge(
      ctx, from, member, access, lineNum, col,
      ctx.classNamePrefix ?? ctx.moduleName ?? only.name,
    );
    return;
  }

  const head: ReceiverHead | null =
    only && !only.args && ctx.isLocalProjectClassVar(only.name)
      ? { kind: 'type', name: ctx.resolveReceiverType(only.name), hops: [] }
      : resolveReceiverHead(ctx, from, receiver);
  if (!head) return;
  if (head.kind === 'type' && isRuntimeObject(head.name)) return;
  // Same member blacklist as the call scans (`rs.Fields(...)`).
  if (head.kind !== 'type' && RUNTIME_RECEIVER_BLACKLIST.has(member)) return;
  const hops = head.hops.map((h) => (h.args ? `${h.name}()` : h.name));
  const receiverType = head.name;
  const qualified = [receiverType, ...hops, member].join('.');
  const dedupeKey = callDedupeKey(from.name, qualified, lineNum, access);
  if (ctx.callDedupe.has(dedupeKey)) return;
  ctx.callDedupe.add(dedupeKey);

  // Issue #345: what the resolver needs beyond `${type}.${member}`. Empty for
  // a typed receiver with no hops, so that stub is the #334 stub unchanged.
  const typing: Record<string, unknown> = {
    ...(head.kind !== 'type' ? { receiverHead: head.kind } : {}),
    ...(head.module ? { receiverModule: head.module } : {}),
    ...(hops.length > 0 ? { receiverChain: hops } : {}),
  };

  const synthId = generateNodeId(ctx.filePath, 'function', `${qualified}#${access}`, lineNum);
  if (!ctx.synthFunctionNodeIds.has(synthId)) {
    ctx.synthFunctionNodeIds.add(synthId);
    ctx.nodes.push({
      id: synthId,
      kind: 'function',
      name: qualified,
      qualifiedName: qualified,
      filePath: ctx.filePath,
      language: 'vba',
      startLine: lineNum,
      endLine: lineNum,
      startColumn: col,
      endColumn: col + qualified.length,
      visibility: 'public',
      metadata: { stub: true, access, ...typing },
      updatedAt: Date.now(),
    });
  }
  ctx.edges.push({
    source: ctx.findOrCreateFunctionNodeId(from),
    target: synthId,
    kind: 'calls',
    provenance: 'heuristic',
    metadata: {
      synthesizedBy: 'vba-member-access',
      stub: true,
      receiverType,
      member,
      access,
      ...typing,
    },
    line: lineNum,
    column: col,
  });
}

/**
 * Issue #345: the members after the first one in a chain. `prefix` is the
 * chain already emitted (receiver plus first member); each `rest` segment is
 * accessed on everything before it. Only the last segment can be a write.
 */
function emitChainMembers(
  ctx: VbaExtractorContext,
  from: ProcInfo,
  stmt: string,
  chainStart: number,
  prefix: ChainSegment[],
  rest: Array<ChainSegment & { end: number }>,
  lineNum: number,
  col: number,
): void {
  const receiver = [...prefix];
  for (const seg of rest) {
    if (CALL_KEYWORD_BLACKLIST.has(seg.name)) return;
    const access = classifyMemberAccess(stmt, chainStart, seg.end);
    emitMemberAccess(ctx, from, receiver.slice(), seg.name, access, lineNum, col);
    receiver.push({ name: seg.name, args: seg.args });
  }
}

/**
 * Issue #334: member access (`obj.Prop`, `.Prop` inside `With`, `Me.Prop`,
 * the first segment of `obj.Prop.Sub`) anywhere in one statement clause.
 * Runs AFTER the statement/qualified/`With` call detectors so their
 * `callDedupe` keys suppress a second edge for a call they already emitted.
 * `clause` is string-masked and comment-free. `withReceiver` is the active
 * `With` subject for receiver-less `.Member` (empty/undefined: none); since
 * issue #345 it may be a chain (`a.Hijo`, `Me.Prop`).
 * `baseColumn` is where `clause` starts on its line: edge columns are
 * `baseColumn` plus the offset inside `clause`, never the offset inside a
 * `:`-split sub-statement.
 *
 * Issue #345: every later segment of a chain is a member access too, on the
 * chain before it (`a.Hijo.IDCalc` reads `Hijo` on `a` and `IDCalc` on
 * `a.Hijo`); `emitMemberAccess` types that receiver or drops it.
 */
export function scanMemberAccess(
  ctx: VbaExtractorContext,
  clause: string,
  from: ProcInfo,
  lineNum: number,
  withReceiver: string | undefined,
  baseColumn = 0,
): void {
  const withChain = withReceiver ? splitChainText(withReceiver) : [];
  // `:=` is a named argument, every other `:` separates statements.
  let stmtOffset = 0;
  for (const stmt of clause.split(/:(?!=)/)) {
    const stmtColumn = baseColumn + stmtOffset;
    stmtOffset += stmt.length + 1;
    if (!stmt.trim()) continue;
    MEMBER_ACCESS_RE.lastIndex = 0;
    let m: RegExpExecArray | null;
    while ((m = MEMBER_ACCESS_RE.exec(stmt)) !== null) {
      const receiver = m[1] ?? m[2] ?? '';
      const member = m[3] ?? m[4] ?? '';
      if (!receiver || !member) continue;
      if (CALL_KEYWORD_BLACKLIST.has(member)) continue;
      const end = m.index + m[0].length;
      const access = classifyMemberAccess(stmt, m.index, end);
      const col = stmtColumn + m.index;
      const head: ChainSegment = { name: receiver, args: false };
      const first: ChainSegment = { name: member, args: false };
      const rest = readChainContinuation(stmt, end, first);
      emitMemberAccess(ctx, from, [head], member, access, lineNum, col);
      // Issue #345: a receiver-less same-file getter used as a chain head
      // (`Hijo.IDCalc`) is itself read.
      const selfTyped = undeclaredReceiverKind(ctx, from, receiver);
      if (selfTyped && typeof selfTyped === 'object') {
        emitSameFileAccessorEdge(
          ctx, from, receiver, 'get', lineNum, col,
          ctx.classNamePrefix ?? ctx.moduleName ?? receiver,
        );
      }
      emitChainMembers(ctx, from, stmt, m.index, [head, first], rest, lineNum, col);
    }
    if (withChain.length === 0) continue;
    WITH_MEMBER_ACCESS_RE.lastIndex = 0;
    while ((m = WITH_MEMBER_ACCESS_RE.exec(stmt)) !== null) {
      const member = m[1] ?? m[2] ?? '';
      if (!member || CALL_KEYWORD_BLACKLIST.has(member)) continue;
      const end = m.index + m[0].length;
      const access = classifyMemberAccess(stmt, m.index, end);
      const col = stmtColumn + m.index;
      const first: ChainSegment = { name: member, args: false };
      const rest = readChainContinuation(stmt, end, first);
      emitMemberAccess(ctx, from, withChain, member, access, lineNum, col);
      emitChainMembers(ctx, from, stmt, m.index, [...withChain, first], rest, lineNum, col);
    }
  }
}
