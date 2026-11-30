/**
 * VbaExtractorContext — the shared state + shared helpers threaded through
 * every VBA extraction pass.
 *
 * It owns the node/edge/reference accumulators, the per-file lookup maps
 * (`localProcs`, `functionNodeByName`, `localVarTypeMap`, `localConstants`,
 * `localEvents`), the lazily-created module/class node, and the de-dup caches.
 * The per-concern sweeps under `src/extraction/vba/*` are free functions that
 * take a `VbaExtractorContext` and read/write this shared state; the handful
 * of helpers that more than one sweep needs (`emitReference`,
 * `pushContainsFromModule`, `findOrCreateFunctionNodeId`, the qualified-call
 * gates, and the per-scope Const lookup) live here as methods.
 */
import {
  Node,
  Edge,
  ExtractionError,
  UnresolvedReference,
} from '../../types';
import { generateNodeId } from '../tree-sitter-helpers';
import {
  buildExternalBackendNode,
  EXTERNAL_BACKEND_SYNTHESIZED_BY,
} from '../sql-table-scan';
import { PRIMITIVE_TYPES } from './constants';
import type { CompiledSqlWrappers } from './sql-wrapper';
import type { CompiledErrorChannel } from './error-channel';

export interface ProcInfo {
  name: string;
  qualifiedName: string;
  kind: 'sub' | 'function' | 'property';
  visibility: 'public' | 'private' | 'protected' | 'internal';
  startLine: number;
  /**
   * Issue #190: lowercase parameter names declared as arrays on this
   * procedure's signature (e.g. `ByRef logs() As String` or
   * `ByVal p_Logs() As Long`). Used by the call-site scan to suppress
   * `name(index)` accesses INSIDE this procedure body — the receiver
   * is a known array bound at the parameter boundary, not an
   * unresolved function call.
   *
   * Scoped to this procedure on purpose: a `logs` parameter on one Sub
   * does NOT make `logs` an array inside another Sub, and a module-level
   * `Dim logs As String` (not an array) must not be polluted by a
   * different procedure's `ByRef logs()` declaration.
   */
  arrayParameters?: string[];
}

/**
 * Issue #259: how one procedure handles errors, recorded as
 * `metadata.errorPolicy` on its `function` node.
 *
 * This is the whole of task E2 in `docs/vba-error-handling-plan.md`: the plan
 * deliberately adds NO node kind and NO edge kind for error handling (§4),
 * because 96.5% of the corpus's line labels are the same label (`errores`)
 * doing the same job — one bit of information, which belongs in a field.
 * Everything below is therefore metadata on a node that already exists.
 */
export interface VbaErrorPolicy {
  /**
   * `'handler'`     — the procedure runs at least one `On Error GoTo <label>`.
   * `'resume-next'` — only `On Error Resume Next`; every error is swallowed.
   * `'none'`        — no `On Error` statement at all (§3.1's defect class).
   *
   * A `GoTo <label>` that is NOT an `On Error GoTo` never reaches this field:
   * a label nobody targets with `On Error` is control flow, not a handler.
   */
  protection: 'handler' | 'resume-next' | 'none';
  /** The `On Error GoTo` target as written — `'errores'` in ~98% of cases. */
  handlerLabel: string | null;
  /** First line of the handler body: the line AFTER the label definition. */
  handlerStartLine: number | null;
  /** The procedure's terminating `End Sub` / `End Function` / `End Property`. */
  handlerEndLine: number | null;
  /**
   * Issue #260 (task E3): what the handler body does.
   *
   * `'channel'` — writes the error message into `m_Error` / `p_Error` /
   * `g_Error` / `Me.Error` and returns normally, which is how ~71% of this
   * corpus propagates errors. `'display'` — `MsgBox` / `Debug.Print`, i.e.
   * the error surfaces to a human here. `'reraise'` — `Err.Raise`, the only
   * shape that uses VBA's own mechanism to propagate. `'mixed'` — more than
   * one of those. `'unknown'` — a handler with no recognised signal.
   *
   * `null` means the procedure has no handler to describe at all
   * (`protection` is `'resume-next'` or `'none'`), which is deliberately a
   * different answer from `'unknown'`.
   */
  behavior: 'channel' | 'display' | 'reraise' | 'mixed' | 'unknown' | null;
  /** `On Error GoTo <label>` sites; `> 1` means the procedure swaps handlers. */
  handlerCount: number;
  /** An `On Error Resume Next` never closed by `On Error GoTo 0` / `-1`. */
  resumeNextOpen: boolean;
  /**
   * Executable statements in the procedure body. Blank/comment-only lines,
   * declarations, labels, and the procedure declaration/end markers do not
   * contribute; colon-separated statements contribute individually.
   */
  executableStatementCount: number;
  /**
   * An `On Error GoTo <label>` whose `<label>` this procedure never defines —
   * a handler that can never run. Resolved per PROCEDURE, not per module: a
   * label defined in a sibling procedure is out of scope and still dangling.
   * No procedure in the measured corpus has one.
   */
  danglingTarget: string | null;
}

/**
 * Issue #260: the three independent things a handler body can do, collected
 * per line and OR-ed over the handler region at the procedure's end.
 *
 * Independent on purpose: `behavior` is `mixed` when more than one of them
 * fired, so a body that both records the error and shows it must not have a
 * winner picked for it by evaluation order. This mirrors the `signals` object
 * in `scripts/vba-coverage-probe.mjs`, which is the instrument the corpus
 * census was measured with.
 */
export interface VbaErrorHandlerSignals {
  /** A write to a configured error-channel variable (`p_Error = "…"`). */
  channel: boolean;
  /** A call that shows the error to a human (`MsgBox`, `Debug.Print`). */
  display: boolean;
  /** `Err.Raise` — the frame re-throws instead of recording. */
  reraise: boolean;
}

/**
 * Issue #259: the mutable accumulator the error-policy classifier keeps while
 * one procedure body is open. Folded into a {@link VbaErrorPolicy} at the
 * procedure's end boundary; never surfaced to consumers.
 */
export interface VbaErrorPolicyState {
  /** The procedure's declaration line — the `functionNodeByStartLine` key. */
  startLine: number;
  protection: VbaErrorPolicy['protection'];
  /** lowercased `On Error GoTo` target → the label as first written. */
  targets: Map<string, string>;
  /** lowercased line-label definition → the line it is defined on. */
  definedLabels: Map<string, number>;
  handlerCount: number;
  /** Exact executable-statement count accumulated while this body is open. */
  executableStatementCount: number;
  /**
   * The LAST `On Error Resume Next` (`opens: true`) or `On Error GoTo 0|-1`
   * (`opens: false`) seen, by source position. Position-ordered rather than
   * counted so two of them on one colon-separated line resolve in source
   * order regardless of which rule in the table fires first.
   */
  lastScopeEvent: { line: number; column: number; opens: boolean } | null;
  /** lowercased label whose definition opened the handler region. */
  openedTarget: string | null;
  handlerStartLine: number | null;
  /**
   * Issue #260: `ctx.edges.length` / `ctx.unresolvedReferences.length` at the
   * moment this procedure body opened. Everything emitted from inside the
   * body sits at or after these marks, so the end-of-procedure pass that
   * stamps `metadata.inErrorHandler` scans only this procedure's own rows
   * instead of re-walking the whole file once per procedure.
   */
  edgeMark: number;
  refMark: number;
  /**
   * Issue #260: sparse per-line handler signals for THIS procedure body,
   * keyed by 1-based line. Only lines that fired at least one signal get an
   * entry. Collected for the whole body and filtered to the handler region at
   * close, because the region's first line is only known for certain once the
   * body has been fully read (a label defined BEFORE the `On Error GoTo` that
   * targets it is resolved retroactively).
   */
  signalsByLine: Map<number, VbaErrorHandlerSignals>;
  /**
   * Issue #260: signals from the text AFTER a label definition on the label's
   * OWN line, keyed by that line. VBA allows `errores: MsgBox "x"`, and only
   * the trailing statement belongs to the handler — the label itself does
   * not. Kept apart from {@link signalsByLine} (which holds the whole line)
   * so the region's first line contributes only its trailing statement,
   * exactly as the probe's `handlerLines[0] = first.rest` does.
   */
  labelRestSignals: Map<number, VbaErrorHandlerSignals>;
  /**
   * Issue #263 (task E6): every line-label DEFINITION in this body, in source
   * order, with the name exactly as written and its source position.
   *
   * Additive to {@link definedLabels}, which the region resolver reads and
   * which deliberately stores only `key → line`: the `label` node needs the
   * original casing for its `name` and its position for `startColumn`, and
   * duplicating those onto the existing map would change a structure three
   * older code paths already depend on. One entry per DISTINCT label — a
   * repeated definition is illegal VBA, and the first one wins here exactly
   * as it does in `definedLabels`.
   */
  labelDefs: VbaLabelSite[];
  /**
   * Issue #263: every `On Error GoTo <label>` STATEMENT in this body, in
   * source order — not a set of targets. 47 procedures in the reference
   * corpus issue more than one, and each is its own routing decision with its
   * own line, so each emits its own `handles-error` edge.
   *
   * Numeric targets (`On Error GoTo 0` / `-1`, and the VBA line-number form)
   * never reach here: the first two are resets owned by another rule, and a
   * line number is not a label this extractor can ever define a node for.
   */
  onErrorSites: VbaLabelSite[];
  /**
   * Issue #263: every plain `GoTo <label>` jump in this body — an
   * `On Error GoTo` is excluded, since that is a routing decision, not a
   * jump. Emitted as a generic `references` edge tagged `vba-goto`.
   */
  gotoSites: VbaLabelSite[];
}

/**
 * Issue #263: one occurrence of a line label — a definition (`errores:`) or a
 * mention (`On Error GoTo errores`, `GoTo salir`) — with the name both
 * lowercased for matching and preserved as written for display.
 */
export interface VbaLabelSite {
  /** Lowercased name; the key `targets` / `definedLabels` are keyed by. */
  key: string;
  /** The label exactly as written at THIS site. */
  name: string;
  /** 1-based source line. */
  line: number;
  /** 0-based column of the match that produced this site. */
  column: number;
}

/**
 * Issue #83: the per-concern classifier shape. The single walker in
 * `vba-extractor.ts` calls `classifyLine(line, index, ctx)` once per
 * pre-split line, in a stable order across all six concerns. No internal
 * `.split('\n')` — the split happens once in the walker.
 */
export interface VbaClassifier {
  /** Stable, human-readable name for logs/metrics. */
  readonly name: string;
  /**
   * Number of top-level symbols this classifier emitted. Read by the
   * orchestrator to compute `hasAnySymbols` (skip module-node creation
   * for files with NO symbols per REQ-CODE-10).
   */
  count: number;
  /** Classify one pre-split line. May mutate `ctx` and bump `count`. */
  classifyLine(line: string, index: number, ctx: VbaExtractorContext): void;
  /**
   * Optional end-of-file hook. Used by the calls-and-sql classifier to
   * flush `procEndLines` → function node `endLine`.
   */
  finalize?(ctx: VbaExtractorContext): void;
}

export class VbaExtractorContext {
  public filePath: string;
  public nodes: Node[] = [];
  public edges: Edge[] = [];
  public errors: ExtractionError[] = [];
  public unresolvedReferences: UnresolvedReference[] = [];
  public moduleOrClassNode: Node | null = null;

  /**
   * Issue #251: the module/class name this file's symbols belong to —
   * the resolved `Attribute VB_Name`, or the file basename when the
   * attribute is absent. It is the SAME string the module/class node is
   * later created with (`createModuleOrClassNode`), but it is resolved
   * BEFORE the walk so a classifier can compose a `<Module>.<name>`
   * qualifiedName while the module node itself does not exist yet.
   *
   * `classNamePrefix` right below cannot serve that purpose: it is
   * deliberately `null` for `.bas` modules so procedure qualifiedNames
   * keep their bare-name shape. Module-level variables want the module
   * prefix in BOTH file kinds, so they read this field instead.
   */
  public moduleName: string | null = null;

  /**
   * Issue #251: module-level variables declared in THIS file, keyed by
   * the lowercase variable name. Populated by the dims classifier at the
   * moment it emits the `variable` node, so membership means exactly
   * "this name is a module-level variable of this module and has a node
   * in the graph".
   *
   * This is the ONLY gate the read/write reference scan consults. It is
   * deliberately NOT `localVarTypeMap.get('module')`: that map also holds
   * bookkeeping entries the sweeps write for type-tracking purposes, and
   * scanning identifiers against anything broader than "names we emitted
   * a node for" is how a reference sweep turns into thousands of false
   * positives.
   */
  public moduleVariables = new Map<string, { name: string; nodeId: string }>();

  /**
   * Issue #251: for each procedure (keyed by its `startLine` as a string,
   * the same key `currentVarTypeProcKey` uses), the lowercase names that
   * procedure declares itself — its parameters and every `Dim` / `Static`
   * / `Private` declaration in its body.
   *
   * The module-level variable read/write scan consults this to honour the
   * issue #205 scoping rule: a procedure that declares its own `codigo`
   * must not report a read of the module-level `codigo`. `localVarTypeMap`
   * cannot answer that question on its own — its bare-`Dim` path skips the
   * write when an outer declaration of the same name already resolves, and
   * it never sees parameters at all — so both would read as unshadowed.
   */
  public procLocalNames = new Map<string, Set<string>>();

  /**
   * Issue #345: whether the file declares `Option Explicit`. Only then is a
   * name the file never declares known not to be an implicit local, so only
   * then is it offered to the resolver as a possible Public variable of a
   * standard module (`receiverHead: 'global'`).
   */
  public optionExplicit = false;

  /**
   * Class-name prefix for `qualifiedName` composition.
   *
   * B3 (hueco 5): for `.cls` files every function node's `qualifiedName`
   * is composed as `${className}.${procName}` (e.g. `Form_TestForm.Form_Load`)
   * so cross-class callers can disambiguate which form each `Form_Load`
   * belongs to. For `.bas` files this is `null` — module-scoped procs keep
   * their bare-name `qualifiedName`. Resolved once per `extract()` from
   * `isCls` + `vbName`; `sweepProcedures` reads it.
   */
  public classNamePrefix: string | null = null;

  /**
   * Map of procedure name (within this file) → list of ProcInfo. The list
   * (rather than a single value) is needed because VBA allows multiple
   * Property accessors with the same name: `Property Get Foo`, `Property
   * Let Foo`, and `Property Set Foo` all share the name `Foo`.
   */
  public localProcs = new Map<string, ProcInfo[]>();

  /**
   * Issue #83: flat list of every `ProcInfo` produced by the procedures
   * classifier, in declaration order. Mirrors the array the legacy
   * `sweepProcedures` returned; the orchestrator reads it after the single
   * walker pass to (a) decide `hasAnySymbols`, and (b) check for a
   * `New` initializer to set `hasClassInitializer` on the class node.
   */
  public procedures: ProcInfo[] = [];

  /**
   * Cache: procedure name → first matching function node emitted for that
   * name (audit S2 — O(1) same-file call resolution).
   */
  public functionNodeByName = new Map<string, Node>();

  /**
   * Cache: startLine → function node emitted for that line. When Property
   * Get/Let/Set share a name, we find the SPECIFIC accessor's node by its
   * declaration line (Fix 1).
   */
  public functionNodeByStartLine = new Map<number, Node>();

  /** Edges whose source needs to be set to the module/class id once it exists. */
  public pendingModuleOrClassSource: Edge[] = [];

  /** Cache so we don't re-emit the same proc function node per call site. */
  public procNodeIdCache = new Map<string, string>();
  public callDedupe = new Set<string>();
  public synthFunctionNodeIds = new Set<string>();

  /**
   * B4 (hueco 6) extended by Issue #48: cache of stub node ids we've already
   * emitted for a given (method, target name) pair in this file. Keyed by
   * `${cacheKey}:${lowerName}` so the OpenForm and OpenReport de-dup buckets
   * stay disjoint.
   */
  public opensStubIdsByKey = new Map<string, string>();

  public synthClassNodeIds = new Set<string>();

  /**
   * Issue #50: TempVars placeholder-node de-dup cache. Keys are the
   * deterministic node ids produced by `emitTempVarReference` — those ids
   * intentionally use a synthetic `synthetic:tempvar/<key>` path so the SAME
   * key referenced from Form_A.cls AND Form_B.cls collapses to ONE node.
   */
  public synthTempVarNodeIds = new Set<string>();

  /**
   * Issue #256: external-backend (`IN "<path>"`) node de-dup cache. Same
   * rationale as `synthTempVarNodeIds`: the ids are keyed on the
   * normalized backend path via a synthetic file path, so the SAME
   * `.accdb` referenced from N modules collapses to ONE node.
   */
  public synthExternalBackendNodeIds = new Set<string>();

  /**
   * Issue #205: `variableName.toLowerCase()` → declared type info,
   * **scoped per procedure**. The outer key is `'module'` for module-
   * level `Dim`s, or the procedure's `startLine` (stringified) for
   * proc-local `Dim`s — mirroring `localConstants` directly above and
   * `ProcInfo.arrayParameters` (`context.ts:42`).
   *
   * The pre-#205 shape was a flat `Map<string, …>` keyed on the bare
   * name, so the last `Dim` in a file silently won for the whole file
   * and qualified calls (`item.Method`) resolved to whichever
   * procedure declared `item` most recently — even when the call site
   * was in a different procedure that had its OWN `Dim item As
   * <OtherType>`. Worse, a module-level `Dim` was overwritten by the
   * first proc-local `Dim` of the same name and never re-asserted, so
   * a different procedure without its own local `Dim` would resolve
   * `item.Method` to the wrong class with no diagnostic.
   *
   * Built by the dims classifier (which tracks the current scope via
   * `currentVarTypeProcKey`); consulted by the unified qualified-call
   * gate (`shouldProcessQualifiedCall`, `isLocalProjectClassVar`,
   * `resolveReceiverType`) so declared project-class locals emit
   * edges, declared primitive/external locals stay silent, and
   * undeclared receivers remain module-name candidates for the
   * resolver (Fix 2 / Issue #2). The proc bucket is consulted first
   * and the `'module'` bucket is the fallback — same two-tier lookup
   * `resolveLocalConst` performs.
   */
  public localVarTypeMap: Map<'module' | string, Map<string, {
    outer: string;
    qualified: boolean;
    withEvents?: boolean;
    variableName?: string;
    assignedWithSet?: boolean;
    isArray?: boolean;
  }>> = new Map();

  /**
   * Issue #205: the current scope the dims classifier writes to. Set
   * to `'module'` when no procedure is open, otherwise the top of the
   * dims classifier's per-instance proc stack (the startLine of the
   * procedure whose `End Sub`/`End Function`/`End Property` has not
   * been seen yet). The dims classifier updates this on every
   * `PROC_RE` / `PROCEDURE_END_RE` boundary so the bucket the call
   * sweep later consults (via the per-proc-then-module lookup) lines
   * up with the procedure the call site is inside.
   */
  public currentVarTypeProcKey: 'module' | string = 'module';

  /**
   * Issue #52: Const resolution buckets, scoped per procedure. Key is
   * `'module'` for module-level Consts, or the procedure's `startLine`
   * (stringified) for proc-local Consts. Each bucket maps the lowercase
   * constant name to its simple-literal value (used by `DoCmd.OpenForm` /
   * `OpenReport` / `OpenQuery` argument resolution via `resolveLocalConst`).
   */
  public localConstants: Map<'module' | string, Map<string, string>> = new Map();

  /**
   * Issue #52: the current Const-lookup scope. `'module'` when no procedure
   * is open, otherwise the top-of-stack proc's `startLine` as a string. Both
   * `sweepEnumsAndConsts` and `sweepCallsAndSql` keep this in sync with their
   * per-line stack walk.
   */
  public currentProcKey: 'module' | string = 'module';

  /**
   * Issue #52: per-extraction proc-stack shared between `sweepEnumsAndConsts`
   * and `sweepCallsAndSql`. Each sweep clears it at the start so the file's
   * mid-proc structural state never leaks across sweeps. Holds the `startLine`
   * of every procedure whose `End` marker the sweep has not yet seen.
   */
  public procStack: number[] = [];

  /**
   * Issue #153: per-extraction state for the events/types/declares
   * classifier's `Type <Name> ... End Type` block tracking. The
   * `currentTypeBlock` is set when a `type-start` rule fires and
   * cleared when the matching `type-end` rule fires. Lives on `ctx`
   * (instead of the factory's closure) so the declarative RULES
   * table's `emit` functions can read/write it without taking a
   * closure-captured mutable reference. `null` means "outside any
   * type block right now". Reset implicitly per-extraction (a fresh
   * `VbaExtractorContext` is constructed every `extract()` call).
   */
  public vbaDeclTypeBlock: { id: string; name: string } | null = null;

  /**
   * Issue #153: per-extraction state for the enum/consts classifier's
   * `Enum <Name> ... End Enum` block tracking. Same shape and
   * rationale as `vbaDeclTypeBlock`: lives on `ctx` so the
   * declarative RULES table's `emit` functions can read/write it
   * without taking a closure-captured mutable reference.
   * `null` means "outside any enum block right now".
   */
  public vbaEnumBlock: { id: string; name: string } | null = null;

  /**
   * Issue #259: per-extraction state for the error-policy classifier
   * (`src/extraction/vba/errors.ts`). Non-null exactly while a procedure
   * body is open; the classifier folds it into the `errorPolicy` metadata
   * object on that procedure's `function` node when the body closes.
   *
   * Same rationale as `vbaEnumBlock` / `vbaDeclTypeBlock`: the declarative
   * RULES table's `emit` functions need somewhere to accumulate inter-line
   * state, and `ctx` is the only thing they are handed.
   */
  public vbaErrorPolicy: VbaErrorPolicyState | null = null;

  /**
   * Issue #153: per-extraction state for the calls/SQL classifier's
   * `With <receiver> ... End With` block tracking. The with-receiver
   * stack mirrors the textual nesting of `With` blocks inside a
   * procedure body — the top of the stack is the active receiver
   * for `.Member` and `.Member(args)` statement-form calls. Reset
   * implicitly per-extraction (a fresh `VbaExtractorContext` is
   * constructed every `extract()` call). Replaces the per-factory
   * closure variable that lived in `sweepCallsAndSql` before the
   * Issue #153 RULES-table refactor.
   */
  public vbaWithStack: string[] = [];

  /**
   * Issue #345: the receiver CHAIN of each open `With` block, parallel to
   * `vbaWithStack` (pushed and popped by the same rules). It differs only
   * where `vbaWithStack` holds the empty string because the subject is not a
   * typed local: `With Me.Prop` keeps `Me.Prop`, and `With .Hijo` inside
   * `With a` keeps `a.Hijo`. Only the member-access scan reads it, so the
   * `member-with` unresolved rows and the statement-call paths that read
   * `vbaWithStack` are unchanged.
   */
  public vbaWithChainStack: string[] = [];

  /**
   * Issue #345: `Set x = [Module.]Factory(...)` where `Factory` is not in
   * this file and `x` is declared `Object` / `Variant`. The factory's return
   * type is only known to the resolver, so the member-access scan stamps the
   * factory on the stub and the resolver types it. Keyed like
   * `localVarTypeMap` (procedure `startLine`), then lowercase variable name.
   * Any other `Set x = ...` on the variable clears its binding.
   */
  public factoryVarBindings = new Map<string, Map<string, { factory: string; module?: string }>>();

  /** Local event name (lowercase) → event node for `RaiseEvent` edge emission. */
  public localEvents = new Map<string, Node>();

  /**
   * Issue #152: per-event counter for `RaiseEvent <EventName>` sites. Keyed
   * by event node id (so two different events that share a name across
   * files don't collide — the gate is per-file). The count is incremented
   * in `scanRaiseEvents` BEFORE the edge is pushed, so the count equals
   * the number of raise sites regardless of the gate decision downstream.
   * The orchestrator's fanout-gate pass reads this map to decide which
   * event nodes to flag `metadata.highFanout: true` and which `raises-event`
   * edges to drop.
   */
  public raiseEventCounts = new Map<string, number>();

  /**
   * Same-file function/property return types, keyed by lowercase proc name →
   * declared return type. ONLY non-primitive (project-class) return types are
   * stored. Populated by `sweepProcedures` (which runs before the call sweep);
   * consumed by the call sweep's `Set x = Factory(...)` handling to type the
   * assigned local var so a later `x.Method` qualified call resolves to the
   * factory's class instead of a dead-end `x.Method` stub. Cross-file
   * factories are not covered here (no return type is visible at extraction
   * time) — that stays the resolver's frontier.
   */
  public functionReturnTypes = new Map<string, string>();

  /**
   * Issue #156: per-stage timings, lazily allocated ONLY when
   * `CODEGRAPH_VBA_TIMING=1|2` is set. The default path (env var unset)
   * keeps this `null` so `recordStage` is a single null-check and we
   * pay zero Map-allocation cost in the hot path. Stage names are
   * dot-separated: `preprocess.stripVbaComments`,
   * `preprocess.cc.lexer+parser`, `walk.procedures`, `walk.main`,
   * `classifier.<name>`. Counters are in milliseconds (float).
   */
  public timings: Map<string, number> | null = null;

  /**
   * Issue #156: how many times each classifier's `classifyLine` was
   * invoked. Only allocated together with `timings` so the default path
   * pays no cost.
   */
  public classifierInvokeCounts: Map<string, number> | null = null;

  /**
   * Issue #244: the SQL execution-site matcher, compiled ONCE per extractor
   * instance from `codegraph.json` → `vba.sqlWrappers` and parked here.
   * `scanSqlInLine` runs on every line of every VBA file, so the two
   * stateful `/g` RegExps it holds must outlive the line loop — building
   * them per line (the pre-#244 shape) burned a RegExp compile per line for
   * no behavioural gain.
   *
   * `null` means "nobody supplied options" (tests, out-of-repo callers);
   * `sql-wrapper.ts` then falls back to its module-level default set, which
   * is compiled once as well. The type is imported TYPE-ONLY on purpose:
   * `sql-wrapper.ts` imports this module, so a value import here would close
   * a runtime require cycle.
   */
  public sqlWrappers: CompiledSqlWrappers | null = null;

  /**
   * Issue #261: the error channel — the module-level variable names this
   * project propagates error messages through — compiled ONCE per extractor
   * instance from `codegraph.json` → `vba.errorChannel` and parked here.
   *
   * Two hot paths read it: `module-vars.ts` tests every identifier that is
   * already a module-level variable of this file (flagging the reference
   * `errorChannel: true`), and `errors.ts` tests every statement of every
   * procedure body for a channel WRITE. Neither may rebuild the `Set` and the
   * RegExps it holds inside the line loop.
   *
   * `null` means "nobody supplied options" (tests, out-of-repo callers);
   * `error-channel.ts` then falls back to its memoised default channel, which
   * is the same four names. The type is imported TYPE-ONLY on purpose, exactly
   * as {@link sqlWrappers} is: `error-channel.ts` is a leaf and a value import
   * here would be the start of a runtime cycle.
   */
  public errorChannel: CompiledErrorChannel | null = null;

  constructor(filePath: string) {
    this.filePath = filePath;
  }

  /**
   * Issue #156: ensure the timings Maps exist. Called once per
   * `extract()` by the orchestrator right after it reads the env var.
   * No-op when already allocated.
   */
  public ensureTimings(): void {
    if (this.timings === null) {
      this.timings = new Map<string, number>();
      this.classifierInvokeCounts = new Map<string, number>();
    }
  }

  /**
   * Issue #260: is `lineNum` inside the error handler of the procedure that
   * is open right now?
   *
   * The lower bound is the open procedure's `handlerStartLine` — the line
   * AFTER the handler label, which is the same boundary published on the
   * node's `errorPolicy`. The upper bound is implicit and is the reason this
   * reads live state rather than a stored range: `vbaErrorPolicy` is cleared
   * at the procedure's `End Sub` / `End Function` / `End Property`, so the
   * next procedure starts with a fresh accumulator and can never inherit the
   * previous one's region. That is the off-by-one guard, by construction.
   *
   * Returns `false` outside any procedure, and inside a procedure whose
   * handler region has not opened yet (no `On Error GoTo`, or a label nobody
   * targets — which is control flow, not a handler).
   */
  public inErrorHandler(lineNum: number): boolean {
    const state = this.vbaErrorPolicy;
    if (state === null || state.handlerStartLine === null) return false;
    return lineNum >= state.handlerStartLine;
  }

  /**
   * Issue #156: add `ms` to the stage named `name`. No-op when
   * `timings` is null (default path).
   */
  public recordStage(name: string, ms: number): void {
    if (this.timings === null) return;
    this.timings.set(name, (this.timings.get(name) ?? 0) + ms);
  }

  /**
   * Emit a `contains` edge from the (lazily-created) module/class node to
   * `targetId`. Mirrors the pending-source pattern the procedure and
   * implements sweeps use: the module node doesn't exist yet, so the edge's
   * source is rewritten once `extract()` creates it.
   */
  public pushContainsFromModule(targetId: string): void {
    if (this.moduleOrClassNode) {
      this.edges.push({
        source: this.moduleOrClassNode.id,
        target: targetId,
        kind: 'contains',
      });
      return;
    }
    const edge: Edge = { source: '', target: targetId, kind: 'contains' };
    this.edges.push(edge);
    this.pendingModuleOrClassSource.push(edge);
  }

  /**
   * Fix 2 (Issue #2): return true iff `receiverName` is a file-local variable
   * (appears in `localVarTypeMap`) whose declared type is a SIMPLE (non-
   * qualified, non-primitive) identifier — a candidate project-defined class.
   * Qualified types (e.g. `DAO.Recordset`) and primitives (`String`, `Long`)
   * return false so runtime/DAO calls are suppressed. Brackets are stripped
   * from the lookup key defensively (Issue #54).
   *
   * Issue #205: the lookup is two-tier — the current procedure's bucket is
   * consulted first, then the `'module'` bucket — so a proc-local
   * `Dim x As Producto` in `Sub Foo` does NOT make `x` a project class
   * in `Sub Bar` (where `Dim x As Variant` is the only declaration, or
   * `x` is undeclared). Without the per-proc scoping, the last `Dim` in
   * the file would silently win and the wrong class would propagate
   * into `x.Method` qualified-call stub edges.
   */
  public isLocalProjectClassVar(receiverName: string): boolean {
    // Issue #54: strip a single leading `[` and/or trailing `]` if present.
    const key = receiverName.replace(/^\[|\]$/g, '').toLowerCase();
    const entry = this.lookupLocalVarType(key);
    if (!entry) return false; // not declared in this file → silent
    if (entry.qualified) return false; // DAO.Recordset etc. → silent
    if (PRIMITIVE_TYPES.has(entry.outer.toLowerCase())) return false;
    return true;
  }

  /**
   * Qualified-call eligibility is intentionally shared by paren-form
   * (`Receiver.Member(...)`) and statement-form (`Receiver.Member args`) scans:
   * project-class locals are processed after type resolution, declared
   * primitive/external locals are silent, and undeclared receivers remain
   * candidate module names.
   *
   * Issue #205: the underlying `localVarTypeMap` lookup is two-tier
   * (current proc → module) so the eligibility check inherits the
   * same scoping discipline.
   */
  public shouldProcessQualifiedCall(receiverName: string): boolean {
    if (this.isLocalProjectClassVar(receiverName)) return true;
    const key = receiverName.replace(/^\[|\]$/g, '').toLowerCase();
    return !this.lookupLocalVarType(key);
  }

  /**
   * #12a: resolve the "receiver type" used to build a qualified call-stub's
   * name/qualifiedName. When `receiverName` is a file-local variable typed
   * as a candidate project class (`isLocalProjectClassVar`), returns the
   * RESOLVED CLASS NAME from `localVarTypeMap` (e.g. `m_NCOp As NCOperaciones`
   * → `'NCOperaciones'`) so the stub matches the real `.cls` method's
   * `${className}.${proc}` shape. Otherwise returns `receiverName` unchanged
   * (the `.bas`-qualified module call case).
   *
   * Issue #205: lookup is two-tier (current proc → module) so the
   * resolved class name matches the procedure the call site is inside.
   */
  public resolveReceiverType(receiverName: string): string {
    if (this.isLocalProjectClassVar(receiverName)) {
      const key = receiverName.replace(/^\[|\]$/g, '').toLowerCase();
      const entry = this.lookupLocalVarType(key);
      if (entry) return entry.outer;
    }
    return receiverName;
  }

  public findOrCreateFunctionNodeId(proc: ProcInfo): string {
    // Fix 1: key the cache by `name:startLine` so Property Get/Let/Set
    // accessors with the same name each resolve to their own node.
    const cacheKey = `${proc.name}:${proc.startLine}`;
    const cached = this.procNodeIdCache.get(cacheKey);
    if (cached) return cached;
    // Prefer the startLine-indexed lookup (O(1), correct for all three
    // Property accessors). Fall back to the name-indexed cache for procs
    // whose startLine wasn't recorded (should not happen in practice).
    const fn =
      this.functionNodeByStartLine.get(proc.startLine) ??
      this.findFunctionNodeByName(proc.name);
    if (fn) {
      this.procNodeIdCache.set(cacheKey, fn.id);
      return fn.id;
    }
    // Fallback: synthesize a node id matching generateNodeId's input shape.
    const id = generateNodeId(this.filePath, 'function', proc.name, proc.startLine);
    this.procNodeIdCache.set(cacheKey, id);
    return id;
  }

  public findFunctionNodeByName(name: string): Node | undefined {
    // O(1) via the cache populated as function nodes are emitted in
    // `sweepProcedures` (audit S2 — replaced an O(n) linear scan per call site).
    return this.functionNodeByName.get(name);
  }

  /**
   * Issue #152: apply the per-file `RaiseEvent` fanout gate. For every
   * event whose `raiseEventCounts` value exceeds `maxFanout`:
   *   1. Stamp the event node's `metadata.highFanout = true` and
   *      `metadata.raiseCount = <count>` so consumers (codegraph_explore,
   *      vba-event-tracer) can recognize a high-fanout event.
   *   2. Drop every `raises-event` edge targeting that event id from
   *      `edges`. The event node itself stays — declaration site, handler
   *      linkage via `subscribes-event`, and metadata are all preserved.
   *
   * Events with `<= maxFanout` raise sites are untouched (no flag, edges
   * stay). When `maxFanout` is undefined, the gate is disabled and the
   * method is a no-op. Mirrors the upstream `EVENT_FANOUT_CAP` discipline
   * in `src/resolution/callback-synthesizer.ts:43` (this side suppresses
   * the producer side, the upstream side suppresses the synthesized
   * cross-file dispatcher/handler edges).
   *
   * Returns the number of `raises-event` edges dropped (zero when the
   * gate is disabled or no event exceeds the cap — useful for tests).
   */
  public applyRaiseFanoutGate(maxFanout: number | undefined): number {
    if (maxFanout === undefined) return 0;
    if (maxFanout < 0) return 0;

    // 1. Build the set of event node ids that exceed the cap.
    const overThreshold = new Set<string>();
    for (const [eventId, count] of this.raiseEventCounts) {
      if (count > maxFanout) overThreshold.add(eventId);
    }
    if (overThreshold.size === 0) return 0;

    // 2. Stamp the metadata on the event nodes.
    for (const eventId of overThreshold) {
      const eventNode = this.nodes.find(
        (n) => n.id === eventId && n.kind === 'event',
      );
      if (!eventNode) continue;
      const md = (eventNode.metadata ?? {}) as Record<string, unknown>;
      md.highFanout = true;
      md.raiseCount = this.raiseEventCounts.get(eventId) ?? 0;
      eventNode.metadata = md;
    }

    // 3. Drop every `raises-event` edge targeting an over-threshold event.
    // Re-build the edges array so the dropped edges vanish without
    // disturbing the other edges' order. `edges.length` is the only
    // property kept; this matches how every other sweep mutates `edges`
    // (push-only, never splice).
    const before = this.edges.length;
    const kept: Edge[] = [];
    for (const e of this.edges) {
      if (e.kind === 'raises-event' && overThreshold.has(e.target)) continue;
      kept.push(e);
    }
    this.edges.length = 0;
    for (const e of kept) this.edges.push(e);
    return before - kept.length;
  }

  /**
   * Create — once per file, per name — the synthetic `class` node that stands
   * in for a type this file names but does not declare, and return its id.
   *
   * The id is keyed on (filePath, 'class', name) WITHOUT a line number so the
   * same type named on N lines produces ONE node, and
   * `resolveVbaReferenceStubs` can later repoint every edge pointing at it onto
   * the real declaration and delete the stub.
   *
   * Factored out of `emitReference` (issue #257) so a caller that needs a
   * different EDGE kind onto the same stub — `emitTypeOf` below — cannot drift
   * from the id formula the resolver depends on.
   */
  private ensureSynthTypeNode(
    targetName: string,
    lineNum: number,
    column: number,
  ): string {
    const targetId = generateNodeId(
      this.filePath,
      'class', // placeholder kind; cross-file resolution will re-type at lookup
      targetName,
      0,        // stable — line-independent
    );
    if (!this.synthClassNodeIds.has(targetId)) {
      this.synthClassNodeIds.add(targetId);
      this.nodes.push({
        id: targetId,
        kind: 'class',
        name: targetName,
        qualifiedName: targetName,
        filePath: this.filePath,
        language: 'vba',
        startLine: lineNum,
        endLine: lineNum,
        startColumn: column,
        endColumn: column + targetName.length,
        updatedAt: Date.now(),
      });
    }
    return targetId;
  }

  /**
   * Issue #257: emit a `type_of` edge from an arbitrary node — a `parameter`,
   * today — to the synthetic node standing in for its declared type.
   *
   * Deliberately NOT `emitReference`: that helper always sources the edge from
   * the file's module/class node, which is the right answer for "this module
   * mentions type X" but the wrong one for "this parameter IS an X". Both
   * share the stub, so a parameter typed `As Cliente` and a `Dim c As Cliente`
   * in the same file converge on ONE node and `resolveVbaReferenceStubs`
   * repoints their edges together.
   *
   * The caller owns the primitive gate — see `emitParameterNodes`.
   */
  public emitTypeOf(
    sourceNodeId: string,
    targetName: string,
    lineNum: number,
    column: number,
    synthesizedBy: string,
  ): void {
    if (!sourceNodeId || !targetName) return;
    const targetId = this.ensureSynthTypeNode(targetName, lineNum, column);
    this.edges.push({
      source: sourceNodeId,
      target: targetId,
      kind: 'type_of',
      provenance: 'heuristic',
      metadata: { synthesizedBy },
      line: lineNum,
      column,
    });
  }

  /**
   * Emit a `references` edge from the file's module/class node to a synthetic
   * node named `targetName`. Used by Dim, WithEvents, Set-New, and SQL sweeps.
   * Fix 5: the synthetic node id is keyed on (filePath, kind, name) WITHOUT
   * lineNum so the same type/table referenced on N lines produces ONE node.
   *
   * `access` (optional): when a caller can classify the reference as a data
   * read or write — SQL table references derive it from the statement verb —
   * it is stamped onto `edge.metadata.access` so consumers can answer "who
   * WRITES table X" vs "who READS table X". Mirrors the read/write tagging the
   * TempVars sweep already emits (`emitTempVarReference`). Omitted for
   * structural references (Dim/WithEvents/Set-New) where the direction is not
   * meaningful.
   *
   * `extras` (optional): additional metadata fields to merge into the
   * emitted edge's `metadata` object. Used by the WithEvents sweep to
   * stamp `variableName` (issue #150) so the post-extraction
   * event-handler synthesis pass can find the `m_<var>_<event>`
   * handler Sub even after `resolveVbaReferenceStubs` CASCADE-deletes
   * the companion `subscribes-event` edge along with the synthetic
   * class stub. Fields here are merged AFTER the standard
   * `{ synthesizedBy [, access] }` shape, so callers can override
   * (rarely useful) but not accidentally drop the stamp.
   */
  public emitReference(
    targetName: string,
    lineNum: number,
    column: number,
    synthesizedBy: string,
    access?: 'read' | 'write',
    extras?: Record<string, unknown>,
  ): void {
    if (!targetName) return;
    const targetId = this.ensureSynthTypeNode(targetName, lineNum, column);
    const metadata: Record<string, unknown> = access
      ? { synthesizedBy, access, ...(extras ?? {}) }
      : { synthesizedBy, ...(extras ?? {}) };
    const edge: Edge = {
      source: '', // rewritten after module node exists
      target: targetId,
      kind: 'references',
      provenance: 'heuristic',
      metadata,
      line: lineNum,
      column,
    };
    this.edges.push(edge);
    this.pendingModuleOrClassSource.push(edge);
  }

  /**
   * Issue #256: emit a `references` edge from the file's module/class node
   * to the external database file an Access `IN "<path>"` clause points at.
   *
   * The target is a `file`-kind node built by `buildExternalBackendNode`,
   * keyed on the NORMALIZED path, so the same backend named from several
   * modules — or from a saved query — converges on ONE node. The edge
   * carries only `synthesizedBy`; the `external` / `backendPath` facts
   * live on the node, which is the thing they describe.
   *
   * `backendPath` must already be normalized (the caller gets it from
   * `scanSqlExternalBackends`). An empty path is a no-op.
   */
  public emitExternalBackendReference(
    backendPath: string,
    lineNum: number,
    column: number,
  ): void {
    if (!backendPath) return;
    const node = buildExternalBackendNode(backendPath);
    if (!this.synthExternalBackendNodeIds.has(node.id)) {
      this.synthExternalBackendNodeIds.add(node.id);
      this.nodes.push(node);
    }
    const edge: Edge = {
      source: '', // rewritten after module node exists
      target: node.id,
      kind: 'references',
      provenance: 'heuristic',
      metadata: { synthesizedBy: EXTERNAL_BACKEND_SYNTHESIZED_BY },
      line: lineNum,
      column,
    };
    this.edges.push(edge);
    this.pendingModuleOrClassSource.push(edge);
  }

  /**
   * Issue #52: shared lookup helper for `scanDoCmdOpenCalls` and
   * `scanDoCmdOpenQuery`. The current scope is the procedure whose
   * `startLine` is on top of `procStack` (or `'module'` when empty).
   * Per-proc bucket first; module bucket is the fallback.
   */
  public resolveLocalConst(name: string): string | undefined {
    const lower = name.toLowerCase();
    const procBucket = this.localConstants.get(this.currentProcKey);
    if (procBucket) {
      const v = procBucket.get(lower);
      if (v !== undefined) return v;
    }
    const moduleBucket = this.localConstants.get('module');
    return moduleBucket?.get(lower);
  }

  /**
   * Issue #52: shared writer. `scopeKey` is `'module'` or the procedure's
   * startLine-as-string. Creates the bucket lazily. Returns the bucket the
   * value was written to (mostly useful for tests).
   */
  public setLocalConstInScope(
    scopeKey: 'module' | string,
    name: string,
    value: string,
  ): Map<string, string> {
    let bucket = this.localConstants.get(scopeKey);
    if (!bucket) {
      bucket = new Map<string, string>();
      this.localConstants.set(scopeKey, bucket);
    }
    bucket.set(name.toLowerCase(), value);
    return bucket;
  }

  /**
   * Issue #205: shared lookup helper for the procedure-scoped
   * `localVarTypeMap`. The current scope is the procedure whose
   * `startLine` is on top of the dims classifier's proc stack, kept in
   * sync via `currentVarTypeProcKey` (or `'module'` when no procedure
   * is open). Per-proc bucket first; the `'module'` bucket is the
   * fallback — mirrors `resolveLocalConst` and the `arrayParameters`
   * rationale spelled out at `calls.ts:86-90` ("a same-named
   * parameter on a different procedure cannot suppress a genuine
   * missing-call elsewhere in the file").
   *
   * `name` is normalized to lowercase so the dim sweep's
   * `varName.toLowerCase()` key matches the call sweep's
   * `receiverName.toLowerCase()` key.
   */
  public lookupLocalVarType(name: string): {
    outer: string;
    qualified: boolean;
    withEvents?: boolean;
    variableName?: string;
    assignedWithSet?: boolean;
    isArray?: boolean;
  } | undefined {
    const lower = name.toLowerCase();
    const procBucket = this.localVarTypeMap.get(this.currentVarTypeProcKey);
    if (procBucket) {
      const v = procBucket.get(lower);
      if (v !== undefined) return v;
    }
    const moduleBucket = this.localVarTypeMap.get('module');
    return moduleBucket?.get(lower);
  }

  /**
   * Issue #345: true when the procedure `procKey` declares `name` itself (a
   * parameter, typed or not, or a body `Dim`). Such a name never means a
   * module-level variable of another file.
   */
  public isProcLocalName(procKey: string, name: string): boolean {
    return this.procLocalNames.get(procKey)?.has(name.toLowerCase()) ?? false;
  }

  /**
   * Issue #345: the project-class type a same-file `Function` or
   * `Property Get` named `name` declares as its return type, or undefined
   * when there is no such procedure, it returns a primitive / qualified
   * type, or its same-named procedures disagree.
   */
  public sameFileReturnType(name: string): string | undefined {
    const lower = name.replace(/^\[|\]$/g, '').toLowerCase();
    let found: string | undefined;
    for (const [procName, procs] of this.localProcs) {
      if (procName.toLowerCase() !== lower) continue;
      for (const proc of procs) {
        const meta = this.functionNodeByStartLine.get(proc.startLine)?.metadata as
          | Record<string, unknown>
          | undefined;
        if (!meta || (meta.accessor !== undefined && meta.accessor !== 'get')) continue;
        if (meta.accessor === undefined && meta.procKind !== 'function') continue;
        const ret = meta.returnType;
        if (typeof ret !== 'string' || !ret || PRIMITIVE_TYPES.has(ret.toLowerCase())) return undefined;
        if (found !== undefined && found.toLowerCase() !== ret.toLowerCase()) return undefined;
        found = ret;
      }
    }
    return found;
  }

  /** Issue #345: whether this file declares a procedure named `name` (any kind). */
  public hasSameFileProc(name: string): boolean {
    const lower = name.replace(/^\[|\]$/g, '').toLowerCase();
    for (const procName of this.localProcs.keys()) {
      if (procName.toLowerCase() === lower) return true;
    }
    return false;
  }

  /** Issue #345: the factory binding of `name` in procedure `procKey`, if any. */
  public lookupFactoryBinding(procKey: string, name: string): { factory: string; module?: string } | undefined {
    return this.factoryVarBindings.get(procKey)?.get(name.toLowerCase());
  }

  /** Issue #345: set (or, with `binding` undefined, clear) a factory binding. */
  public setFactoryBinding(
    procKey: string,
    name: string,
    binding: { factory: string; module?: string } | undefined,
  ): void {
    let bucket = this.factoryVarBindings.get(procKey);
    if (!binding) {
      bucket?.delete(name.toLowerCase());
      return;
    }
    if (!bucket) {
      bucket = new Map();
      this.factoryVarBindings.set(procKey, bucket);
    }
    bucket.set(name.toLowerCase(), binding);
  }

  /**
   * Issue #334: the module-level (`'module'` bucket) declaration of `name`,
   * ignoring procedure locals. `With Me.Field` names the class member, so a
   * local of the same name must not be consulted to decide eligibility.
   */
  public lookupModuleVarType(name: string): { outer: string; qualified: boolean } | undefined {
    const entry = this.localVarTypeMap.get('module')?.get(name.toLowerCase());
    if (!entry || entry.qualified || PRIMITIVE_TYPES.has(entry.outer.toLowerCase())) return undefined;
    return entry;
  }

  /**
   * Issue #205: shared writer for the procedure-scoped
   * `localVarTypeMap`. `scopeKey` is `'module'` for module-level
   * `Dim`s, or the procedure's `startLine` (stringified) for
   * proc-local `Dim`s — the same shape the dims classifier uses for
   * `currentVarTypeProcKey`. Creates the bucket lazily. Returns the
   * bucket the entry was written to (mostly useful for tests).
   */
  /**
   * Issue #251: record `name` as declared by the procedure `procKey`
   * (`'module'` is accepted and simply ignored — a module-level
   * declaration shadows nothing). Creates the bucket lazily.
   */
  public declareProcLocalName(procKey: 'module' | string, name: string): void {
    if (procKey === 'module' || !name) return;
    let bucket = this.procLocalNames.get(procKey);
    if (!bucket) {
      bucket = new Set<string>();
      this.procLocalNames.set(procKey, bucket);
    }
    bucket.add(name.toLowerCase());
  }

  public setLocalVarTypeInScope(
    scopeKey: 'module' | string,
    name: string,
    entry: {
      outer: string;
      qualified: boolean;
      withEvents?: boolean;
      variableName?: string;
      assignedWithSet?: boolean;
      isArray?: boolean;
    },
  ): Map<string, {
    outer: string;
    qualified: boolean;
    withEvents?: boolean;
    variableName?: string;
    assignedWithSet?: boolean;
    isArray?: boolean;
  }> {
    let bucket = this.localVarTypeMap.get(scopeKey);
    if (!bucket) {
      bucket = new Map();
      this.localVarTypeMap.set(scopeKey, bucket);
    }
    bucket.set(name.toLowerCase(), entry);
    return bucket;
  }
}
