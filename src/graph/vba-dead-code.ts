/**
 * The VBA / Access layer of the dead code report (issue #344).
 *
 * `buildDeadCodeReport` (`./dead-code.ts`) starts from "no incoming edge", and
 * on an Access front that fact is true of much live code. Access runs code
 * that nothing in the source calls:
 *
 * - an **event procedure** runs because a form, report or control names it.
 *   The index records that as an `event-handler` edge running FROM the
 *   procedure TO the control or layout, so the procedure itself has no
 *   incoming edge. A `<Control>_<Event>` / `Form_<Event>` / `Report_<Event>`
 *   procedure in a form or report module is an event procedure even when the
 *   layout was not exported, and so are `Class_Initialize` /
 *   `Class_Terminate` and a `WithEvents` variable's `<var>_<Event>` handler;
 * - a function named by a **design expression** (`OnClick ="=F()"`) is stored
 *   the same way, an outgoing `event-handler` edge tagged
 *   `vba-expression-handler` or `vba-expression-udf`. (A function a
 *   `ControlSource` or a SQL `RecordSource` calls gets an INCOMING `references`
 *   edge, `vba-expression-udf` / `vba-sql-udf`, so it is never a candidate);
 * - an **`Implements` member** (`IShape_Draw`) runs through the interface, and
 *   the interface class's own members are dispatched to, never called;
 * - a **Dysflow test-harness module** (`Test_*.bas`, `TestHelper.bas`) is test
 *   code, run by the harness;
 * - only procedures are asked about: a module, class, label or parameter node
 *   is structure, not something anyone deletes as dead code.
 *
 * VBA records no export marker, so the upstream "exported" rules cannot run
 * for it and would otherwise drop every VBA candidate. Instead a `Public`
 * procedure in a standard module, which a macro, another database or
 * `Application.Run` may call from outside, is kept apart in the report's
 * "public, possibly external" bucket rather than silently dropped.
 *
 * The upstream last word, "its file writes the name twice", is read the VBA
 * way ({@link vbaMentionCount}): case-insensitively, with comments blanked,
 * and skipping the procedure's own body, where a Function assigns its return
 * value through its own name and its error handler names it. Without that,
 * nearly every VBA Function would count as used by itself. And it reads every
 * VBA file, not only the files the index says depend on this one: every
 * module shares one namespace, and a member called through an object the
 * resolver could not type (`m_ObjEntorno.ColTipoDocumentos`) leaves no edge
 * that would make the caller's file a dependent. One mention anywhere outside
 * the body and comments is a use; a VBA file that cannot be read drops the
 * row, as an unreadable declaring file does upstream.
 *
 * Read-only and query-time, like the rest of the report.
 */

import path from 'path';
import type CodeGraph from '../index';
import type { Node } from '../types';
import { parseEventHandlerName, parseFormLevelEventHandlerName } from '../extraction/vba/text-utils';

/** How many VBA candidates each VBA-only rule removed. Additive to {@link DeadCodeExclusions}. */
export interface VbaDeadCodeExclusions {
  /** Not a procedure: a module, class, interface, enum or other structure node. */
  nonProcedure: number;
  /** An event procedure: wired by an `event-handler` edge or named like one in its module. */
  eventHandlers: number;
  /** Named by a form or report design expression (`vba-expression-handler`, `vba-expression-udf`). */
  expressionCalled: number;
  /** An `Implements` member (`<Interface>_<Member>`), or a member of an implemented interface. */
  implementsMembers: number;
}

/** Why a VBA candidate is not dead code. `tests` is counted in the upstream `tests` bucket. */
export type VbaExclusionReason = keyof VbaDeadCodeExclusions | 'tests';

export function emptyVbaExclusions(): VbaDeadCodeExclusions {
  return { nonProcedure: 0, eventHandlers: 0, expressionCalled: 0, implementsMembers: 0 };
}

/** Synthesizers whose outgoing `event-handler` edge means "a design expression calls this". */
const EXPRESSION_SYNTHESIZERS: ReadonlySet<string> = new Set([
  'vba-expression-handler',
  'vba-expression-udf',
]);

/** Class-module events VBA itself raises. */
const CLASS_EVENT_NAMES: ReadonlySet<string> = new Set(['class_initialize', 'class_terminate']);

/** `WithEvents <var>` in a class module's declarations. */
const WITHEVENTS_VAR_RE = /^\s*(?:(?:Dim|Private|Public|Global|Static)\s+)?WithEvents\s+(\p{L}[\p{L}\p{N}_]*)/imu;

/**
 * A Dysflow test-harness module: `Test_*.bas` and the harness's helpers
 * (`TestHelper.bas`, `TestUtils.bas`). Matched on the standard module's file
 * name: the prefix `test`, in any case (VBA names are case-insensitive), then
 * `_` or an upper-case letter. The letter after the prefix is the one part
 * read with its case: it is the word boundary of a camel-case name, and
 * without it `Testamento.bas` / `testamento.bas` would be test code.
 */
export function isVbaTestModulePath(filePath: string): boolean {
  const base = path.basename(filePath.replace(/\\/g, '/'));
  if (!/\.bas$/i.test(base) || base.slice(0, 4).toLowerCase() !== 'test') return false;
  const next = base.charAt(4);
  return next === '_' || (next !== next.toLowerCase() && next === next.toUpperCase());
}

/** A standard module (`.bas`), whose `Public` procedures are reachable from outside the project. */
export function isVbaStandardModulePath(filePath: string): boolean {
  return /\.bas$/i.test(filePath);
}

/** A form or report code-behind module, by file name or by the qualified name its VB_Name gives. */
function isCodeBehind(node: Node): boolean {
  const base = path.basename(node.filePath.replace(/\\/g, '/')).toLowerCase();
  if (!base.endsWith('.cls')) return false;
  if (base.startsWith('form_') || base.startsWith('report_')) return true;
  const owner = node.qualifiedName.split('.')[0]?.toLowerCase() ?? '';
  return owner.startsWith('form_') || owner.startsWith('report_');
}

function isClassModule(node: Node): boolean {
  return /\.cls$/i.test(node.filePath);
}

/**
 * The VBA candidates that are not dead code, and why. Batched: one edge query
 * for every procedure, one node-kind scan for the `Implements` stubs, and one
 * read per class module that a `<var>_<Event>` shaped name needs.
 */
export function classifyVbaCandidates(
  cg: CodeGraph,
  nodes: readonly Node[],
  readSource: ((filePath: string) => string | null) | null
): Map<string, VbaExclusionReason> {
  const out = new Map<string, VbaExclusionReason>();
  const procedures: Node[] = [];
  for (const node of nodes) {
    if (node.language !== 'vba') continue;
    if (node.kind !== 'function') out.set(node.id, 'nonProcedure');
    else if (isVbaTestModulePath(node.filePath)) out.set(node.id, 'tests');
    else procedures.push(node);
  }
  if (procedures.length === 0) return out;

  // Outgoing `event-handler` edges: the procedure is what a control, a layout
  // or a design expression runs.
  const wired = new Map<string, VbaExclusionReason>();
  for (const edge of cg.getOutgoingEdgesFrom(procedures.map((node) => node.id), ['event-handler'])) {
    const by = String(edge.metadata?.synthesizedBy ?? '');
    const reason: VbaExclusionReason = EXPRESSION_SYNTHESIZERS.has(by) ? 'expressionCalled' : 'eventHandlers';
    // An event wiring outranks an expression wiring when a procedure has both.
    if (wired.get(edge.source) !== 'eventHandlers') wired.set(edge.source, reason);
  }

  // `Implements X` leaves an `interface` node named X in the implementing
  // class's own file.
  const implementedIn = new Map<string, Set<string>>();
  const implemented = new Set<string>();
  for (const stub of cg.getNodesByKind('interface')) {
    if (stub.language !== 'vba') continue;
    const name = stub.name.toLowerCase();
    implemented.add(name);
    const bucket = implementedIn.get(stub.filePath) ?? new Set<string>();
    bucket.add(name);
    implementedIn.set(stub.filePath, bucket);
  }

  const withEventsCache = new Map<string, Set<string>>();
  const withEventsIn = (filePath: string): Set<string> => {
    let vars = withEventsCache.get(filePath);
    if (!vars) {
      vars = new Set<string>();
      const source = readSource?.(filePath) ?? null;
      if (source !== null) {
        const re = new RegExp(WITHEVENTS_VAR_RE.source, 'gimu');
        for (const match of source.matchAll(re)) if (match[1]) vars.add(match[1].toLowerCase());
      }
      withEventsCache.set(filePath, vars);
    }
    return vars;
  };

  for (const node of procedures) {
    const wiredBy = wired.get(node.id);
    if (wiredBy) {
      out.set(node.id, wiredBy);
      continue;
    }
    const lower = node.name.toLowerCase();
    if (isCodeBehind(node) && (parseEventHandlerName(node.name) || parseFormLevelEventHandlerName(node.name))) {
      out.set(node.id, 'eventHandlers');
      continue;
    }
    if (!isClassModule(node)) continue;
    if (CLASS_EVENT_NAMES.has(lower)) {
      out.set(node.id, 'eventHandlers');
      continue;
    }
    const owner = node.qualifiedName.split('.')[0]?.toLowerCase() ?? '';
    const interfaces = implementedIn.get(node.filePath);
    if (interfaces && [...interfaces].some((name) => lower.startsWith(`${name}_`))) {
      out.set(node.id, 'implementsMembers');
      continue;
    }
    // A member of a class some other class implements: dispatched through it.
    if (owner && implemented.has(owner) && node.qualifiedName.includes('.')) {
      out.set(node.id, 'implementsMembers');
      continue;
    }
    const last = lower.lastIndexOf('_');
    if (last > 0 && withEventsIn(node.filePath).has(lower.slice(0, last))) {
      out.set(node.id, 'eventHandlers');
    }
  }
  return out;
}

/**
 * A VBA file's text prepared for the mention rule: lower-cased (VBA names are
 * case-insensitive), comments blanked, and where each line starts.
 */
export interface VbaMentionText {
  text: string;
  lineStarts: number[];
}

/**
 * Blank every comment: from an apostrophe outside a string literal to the end
 * of the line, and a `Rem` statement at the start of a line. A comment is not
 * a call, and on VBA commented-out code and "see X" notes are everywhere.
 * Strings are kept: `Application.Run "Name"` is a call by name.
 */
export function prepareVbaMentionText(source: string, filePath = ''): VbaMentionText {
  let lines = source.toLowerCase().split('\n');
  // A `.form.txt` / `.report.txt` ends its layout at `CodeBehindForm`; what
  // follows is a copy of the `.cls` module, which is read on its own (with its
  // own procedure bodies skipped), so the copy would only re-count them.
  if (/\.(?:form|report)\.txt$/i.test(filePath)) {
    const cut = lines.findIndex((line) => /^\s*codebehindform\s*$/.test(line));
    if (cut >= 0) lines = [...lines.slice(0, cut), ...lines.slice(cut).map((line) => ' '.repeat(line.length))];
  }
  const lineStarts: number[] = [];
  let offset = 0;
  const out: string[] = [];
  for (const line of lines) {
    lineStarts.push(offset);
    let code = line;
    if (/^\s*rem(?:\s|$)/.test(line)) code = '';
    else {
      let quoted = false;
      for (let i = 0; i < line.length; i++) {
        const char = line[i];
        if (char === '"') quoted = !quoted;
        else if (char === "'" && !quoted) {
          code = line.slice(0, i);
          break;
        }
      }
    }
    // Same length, so offsets and line numbers still line up.
    const padded = code.padEnd(line.length, ' ');
    out.push(padded);
    offset += padded.length + 1;
  }
  return { text: out.join('\n'), lineStarts };
}

/**
 * Mentions of a VBA procedure's `name` (lower-cased) outside comments and
 * outside its own body (`startLine`..`endLine`, 1-based, inclusive) when
 * `own` is set. Its own body is where a Function assigns its return value
 * (`F = x`) and names itself in its error message; neither is a use.
 */
export function vbaMentionCount(
  prepared: VbaMentionText,
  name: string,
  own: { startLine: number; endLine: number } | null,
  count: (text: string, name: string, stopAt: number) => number,
  stopAt: number
): number {
  if (!own) return count(prepared.text, name, stopAt);
  const from = prepared.lineStarts[own.startLine - 1] ?? prepared.text.length;
  const to = prepared.lineStarts[own.endLine] ?? prepared.text.length;
  const before = count(prepared.text.slice(0, from), name, stopAt);
  if (before >= stopAt) return before;
  return before + count(prepared.text.slice(to), name, stopAt - before);
}

/** A VBA procedure that goes to the "public, possibly external" bucket instead of the list. */
export function isVbaPublicStandardProcedure(node: Node): boolean {
  // Anything not declared `Private` is Public in a standard module, including
  // a procedure written with no access modifier at all (VBA's default). The
  // extractor records that as 'public' already; a node with no recorded
  // visibility is read the same way rather than claimed dead.
  return node.language === 'vba' && node.visibility !== 'private' && isVbaStandardModulePath(node.filePath);
}
