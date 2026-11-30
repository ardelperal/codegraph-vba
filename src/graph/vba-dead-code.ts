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
 * way ({@link VbaMentionIndex}): case-insensitively, with comments blanked
 * (continued ` _` comment lines and `: Rem` included), and skipping the
 * procedure's own body, where a Function assigns its return value through its
 * own name and its error handler names it. Without that, nearly every VBA
 * Function would count as used by itself. And it reads every VBA file, not
 * only the files the index says depend on this one: every module shares one
 * namespace, and a member called through an object the resolver could not
 * type (`m_ObjEntorno.ColTipoDocumentos`) leaves no edge that would make the
 * caller's file a dependent. One mention anywhere outside the body and
 * comments is a use. The corpus is read once per report, with a budget of its
 * own, never through the capped reader the upstream rows share.
 *
 * When a VBA file cannot be read: a row DECLARED in it is dropped and counted
 * as unreadable (nothing can be said about it, as upstream does for an
 * unreadable declaring file); every other row stays listed; and the file is
 * reported, with the reason, in `DeadCodeReport.vba.unreadableFiles`, which
 * the CLI prints as a warning, because a call in it would not be seen.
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

const isUpper = (char: string): boolean => char !== '' && char !== char.toLowerCase() && char === char.toUpperCase();
const isLower = (char: string): boolean => char !== '' && char !== char.toUpperCase() && char === char.toLowerCase();

/**
 * A Dysflow test-harness module, by the standard module's file name. The
 * convention, as the AGEDYS corpus writes it, is `Test_<Subject>.bas` for the
 * suites and `TestHelper.bas` for their helper. So: the prefix `test` in any
 * case (VBA names are case-insensitive), then either `_`, or a camel-case
 * word boundary, an upper-case letter followed by a lower-case one
 * (`TestHelper`, `TESTHelper`, `testHelper`). The boundary is the one part
 * read with its case: without it `Testamento.bas` and `TESTAMENTO.bas` would
 * be test code. A bare `Test.bas` is not a harness name the corpus uses.
 */
export function isVbaTestModulePath(filePath: string): boolean {
  const base = path.basename(filePath.replace(/\\/g, '/'));
  if (!/\.bas$/i.test(base) || base.slice(0, 4).toLowerCase() !== 'test') return false;
  const next = base.charAt(4);
  return next === '_' || (isUpper(next) && isLower(base.charAt(5)));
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
 * The VBA candidates that are not dead code, and why. Batched, and read from
 * the graph only (no source): one edge query for every procedure, one
 * node-kind scan for the `Implements` stubs, and one node query for the
 * `WithEvents` variables (the extractor's `variable` nodes carry
 * `metadata.isWithEvents`) of the class modules a `<var>_<Event>` shaped name
 * needs. So a handler is recognised even when its file cannot be read.
 */
export function classifyVbaCandidates(cg: CodeGraph, nodes: readonly Node[]): Map<string, VbaExclusionReason> {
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

  // `WithEvents` variables per class module, from the graph.
  const classFiles = [
    ...new Set(procedures.filter((node) => isClassModule(node) && node.name.includes('_')).map((n) => n.filePath)),
  ];
  const withEvents = new Map<string, Set<string>>();
  for (const variable of classFiles.length > 0 ? cg.getNodesInFiles(classFiles) : []) {
    if (variable.kind !== 'variable' || variable.metadata?.isWithEvents !== true) continue;
    const bucket = withEvents.get(variable.filePath) ?? new Set<string>();
    bucket.add(variable.name.toLowerCase());
    withEvents.set(variable.filePath, bucket);
  }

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
    if (last > 0 && withEvents.get(node.filePath)?.has(lower.slice(0, last))) {
      out.set(node.id, 'eventHandlers');
    }
  }
  return out;
}

/**
 * Blank every VBA comment in `lines`, keeping each line's length so line
 * numbers still line up. A comment starts at an apostrophe outside a string
 * literal, at `Rem` opening a line, or at `Rem` after a `:` statement
 * separator; and a comment whose line ends in ` _` continues onto the next
 * line, which is then comment too. Strings are kept: `Application.Run "Name"`
 * is a call by name. A comment is not a call, and on VBA commented-out code
 * and "see X" notes are everywhere.
 */
export function blankVbaComments(lines: readonly string[]): string[] {
  const out: string[] = [];
  let continued = false;
  for (const line of lines) {
    let start = -1;
    if (continued) start = 0;
    else if (/^\s*rem(?:\s|$)/i.test(line)) start = 0;
    else {
      let quoted = false;
      for (let i = 0; i < line.length && start < 0; i++) {
        const char = line[i];
        if (char === '"') quoted = !quoted;
        else if (quoted) continue;
        else if (char === "'") start = i;
        else if (char === ':') {
          const rem = /^(\s*)rem(?:\s|$)/i.exec(line.slice(i + 1));
          if (rem) start = i + 1 + rem[1]!.length;
        }
      }
    }
    if (start < 0) {
      out.push(line);
      continued = false;
      continue;
    }
    out.push(line.slice(0, start).padEnd(line.length, ' '));
    // ` _` at the end of the comment (a `\r` aside) carries it onto the next line.
    continued = /(?:^|[ \t])_[ \t]*\r?$/.test(line.slice(start));
  }
  return out;
}

/** An identifier as the mention rule reads one, the same characters `mentionCount` treats as part of a name. */
const IDENTIFIER_RE = /[\p{L}\p{N}_$]+/gu;

/** Why a VBA file is missing from the mention corpus. */
export interface VbaUnreadableFile {
  filePath: string;
  reason: string;
}

/** One file read for the mention corpus: its text, or why there is none. */
export type VbaSourceRead = { text: string } | { reason: string };

/** A VBA file of the corpus: its prepared lines (lower-cased, comments blanked) and its identifier counts. */
interface VbaCorpusFile {
  lines: string[];
  counts: Map<string, number>;
}

/**
 * The text the VBA mention rule reads, built ONCE per report: every VBA file,
 * lower-cased, comments blanked ({@link blankVbaComments}), tokenised into an
 * identifier → occurrence count map, plus the corpus-wide total per
 * identifier. A row's question is then a couple of map lookups and a scan of
 * its own body, not a pass over the project per row.
 *
 * A `.form.txt` / `.report.txt` ends its layout at `CodeBehindForm`, and what
 * follows is a copy of the `.cls` module. When that `.cls` is in the corpus
 * (same `VB_Name`, or the same base name) the copy is blanked, as it would
 * only count the module a second time, own bodies included. When there is no
 * such `.cls` the copy is the only text of the module, and it is read.
 */
export class VbaMentionIndex {
  private readonly files = new Map<string, VbaCorpusFile | null>();
  private readonly totals = new Map<string, number>();
  private readonly corpus: ReadonlySet<string>;
  readonly unreadable = new Map<string, string>();

  constructor(files: readonly string[], private readonly read: (filePath: string) => VbaSourceRead) {
    this.corpus = new Set(files);
    const raw = new Map<string, string>();
    for (const file of this.corpus) {
      const result = read(file);
      if ('text' in result) raw.set(file, result.text);
      else {
        this.unreadable.set(file, result.reason);
        this.files.set(file, null);
      }
    }
    const modules = new Set<string>();
    for (const [file, text] of raw) {
      if (/\.cls$/i.test(file)) modules.add((vbName(text) ?? baseName(file, /\.cls$/i)).toLowerCase());
    }
    for (const [file, text] of raw) {
      const prepared = prepareFile(file, text, modules);
      this.files.set(file, prepared);
      for (const [token, count] of prepared.counts) this.totals.set(token, (this.totals.get(token) ?? 0) + count);
    }
  }

  /** A file outside the corpus (a dependent in another language), read once on demand. */
  private file(filePath: string): VbaCorpusFile | null {
    if (!this.files.has(filePath)) {
      const result = this.read(filePath);
      if ('text' in result) this.files.set(filePath, prepareFile(filePath, result.text, new Set()));
      else {
        this.unreadable.set(filePath, result.reason);
        this.files.set(filePath, null);
      }
    }
    return this.files.get(filePath) ?? null;
  }

  /**
   * What the mention rule concludes for one VBA procedure:
   *
   * - `unreadable` — its own file is not in the index's text, so nothing can
   *   be said about it;
   * - `used` — its name (case-insensitive) appears outside comments and
   *   outside its own body (`startLine`..`endLine`) in any corpus file, or in
   *   one of `dependents` outside the corpus. Its own body is where a Function
   *   assigns its return value through its own name and its error handler
   *   names it; neither is a use, and nor is its declaration line;
   * - `dead` — nowhere else. A corpus file that could not be read is in
   *   {@link unreadable}, for the report's warning, and does not change this.
   */
  outcome(node: Node, dependents: readonly string[]): 'used' | 'unreadable' | 'dead' {
    const own = this.file(node.filePath);
    if (own === null) return 'unreadable';
    const name = node.name.toLowerCase();
    let count = this.totals.get(name) ?? 0;
    for (const file of new Set([node.filePath, ...dependents])) {
      if (this.corpus.has(file)) continue;
      count += this.file(file)?.counts.get(name) ?? 0;
    }
    const last = Math.min(node.endLine, own.lines.length);
    for (let line = Math.max(1, node.startLine); line <= last; line++) {
      for (const token of own.lines[line - 1]!.match(IDENTIFIER_RE) ?? []) if (token === name) count -= 1;
    }
    return count >= 1 ? 'used' : 'dead';
  }
}

function prepareFile(filePath: string, text: string, modules: ReadonlySet<string>): VbaCorpusFile {
  let lines = text.toLowerCase().split('\n');
  if (/\.(?:form|report)\.txt$/i.test(filePath)) {
    const cut = lines.findIndex((line) => /^\s*codebehindform\s*$/.test(line));
    if (cut >= 0) {
      const name = vbName(lines.slice(cut).join('\n')) ?? baseName(filePath, /\.(?:form|report)\.txt$/i);
      if (modules.has(name.toLowerCase())) {
        lines = [...lines.slice(0, cut), ...lines.slice(cut).map((line) => ' '.repeat(line.length))];
      }
    }
  }
  lines = blankVbaComments(lines);
  const counts = new Map<string, number>();
  for (const line of lines) {
    for (const token of line.match(IDENTIFIER_RE) ?? []) counts.set(token, (counts.get(token) ?? 0) + 1);
  }
  return { lines, counts };
}

function vbName(text: string): string | null {
  return /^\s*Attribute\s+VB_Name\s*=\s*"([^"]+)"/im.exec(text)?.[1] ?? null;
}

function baseName(filePath: string, ext: RegExp): string {
  return path.basename(filePath.replace(/\\/g, '/')).replace(ext, '');
}

/** A VBA procedure that goes to the "public, possibly external" bucket instead of the list. */
export function isVbaPublicStandardProcedure(node: Node): boolean {
  // Anything not declared `Private` is Public in a standard module, including
  // a procedure written with no access modifier at all (VBA's default). The
  // extractor records that as 'public' already; a node with no recorded
  // visibility is read the same way rather than claimed dead.
  return node.language === 'vba' && node.visibility !== 'private' && isVbaStandardModulePath(node.filePath);
}
