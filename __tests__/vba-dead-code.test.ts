/**
 * Dead code report on an Access front (issue #344).
 *
 * The fixture (`fixtures/vba-dead-code/`) holds one procedure for each thing
 * Access runs without a call in the source, and the report must leave every
 * one of them off both lists:
 *
 * - form and control event procedures (`Form_Load`, `cmdSave_Click`, and
 *   `txtGhost_AfterUpdate` on a control the layout does not declare);
 * - the class events `Class_Initialize` and a `WithEvents` handler;
 * - a function an `OnClick ="=OpenOrders()"` expression calls, and the ones a
 *   `ControlSource` expression and a `RecordSource` SQL call;
 * - an `Implements` member (`IShape_Draw`) and the interface's own member;
 * - a Dysflow `Test_*.bas` module, helpers included;
 * - non-procedure nodes (the module, the classes, labels, parameters).
 *
 * And it must still say something: `TrulyDead` (private, nothing calls it),
 * `SelfNamed` (a Function only its own body names, as VBA returns a value) and
 * `SelfCommented` (only a comment names it) are the rows the list carries, and
 * `Entry` / `Runner` (public in a standard module) go to the separate
 * "public, possibly external" bucket. `RunByName`, named only in an
 * `Application.Run` string, stays off: a string can be a call.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { spawnSync } from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import CodeGraph from '../src/index';
import { buildDeadCodeReport, type DeadCodeReport } from '../src/graph/dead-code';
import { isVbaTestModulePath } from '../src/graph/vba-dead-code';

const FIXTURE = path.join(__dirname, 'fixtures', 'vba-dead-code');
const BIN = path.resolve(__dirname, '../dist/bin/codegraph.js');

/**
 * The CLI tests run the built binary. Skipped, with the reason printed, when
 * dist is missing or older than the sources it is built from.
 */
function distProblem(): string | null {
  const built = [BIN, path.resolve(__dirname, '../dist/graph/dead-code.js'), path.resolve(__dirname, '../dist/graph/vba-dead-code.js')];
  const missing = built.find((file) => !fs.existsSync(file));
  if (missing) return `${missing} is missing; run \`npm run build\` first`;
  const graphDir = path.resolve(__dirname, '../src/graph');
  const sources = [
    ...fs.readdirSync(graphDir).filter((f) => f.endsWith('.ts')).map((f) => path.join(graphDir, f)),
    path.resolve(__dirname, '../src/bin/codegraph.ts'),
  ];
  const newestSource = Math.max(...sources.map((file) => fs.statSync(file).mtimeMs));
  const oldestBuilt = Math.min(...built.map((file) => fs.statSync(file).mtimeMs));
  if (oldestBuilt < newestSource) return 'dist is older than src/graph or src/bin/codegraph.ts; run `npm run build` first';
  return null;
}
const DIST_PROBLEM = distProblem();
if (DIST_PROBLEM) console.warn(`vba-dead-code CLI tests: skipped — ${DIST_PROBLEM}.`);
const itCli = it.skipIf(DIST_PROBLEM !== null);

/** Live code Access runs without a call in the source: never on either list. */
const LIVE = [
  'Form_Orders.Form_Load',
  'Form_Orders.cmdSave_Click',
  'Form_Orders.txtGhost_AfterUpdate',
  'Circle.Class_Initialize',
  'Circle.m_btn_Click',
  'Circle.IShape_Draw',
  'IShape.Draw',
  'OpenOrders',
  'CalcTotal',
  'CustomerLabel',
  'UsedHelper',
  'Test_Entry',
  'ArrangeHelper',
  'UnusedTestHelper',
];

let root = '';
let cg: CodeGraph;
let report: DeadCodeReport;

const listed = (r: DeadCodeReport): string[] => r.entries.map((e) => e.node.qualifiedName);
const publicListed = (r: DeadCodeReport): string[] => r.vba.publicEntries.map((e) => e.node.qualifiedName);

beforeAll(async () => {
  root = fs.mkdtempSync(path.join(os.tmpdir(), 'cg-vba-dead-code-'));
  fs.cpSync(FIXTURE, root, { recursive: true });
  cg = CodeGraph.initSync(root);
  await cg.indexAll();
  report = buildDeadCodeReport(cg, { limit: 100 });
});

afterAll(() => {
  cg?.destroy();
  if (root) fs.rmSync(root, { recursive: true, force: true });
});

describe('VBA dead code report (#344)', () => {
  it('lists the truly dead private procedures, and nothing else', () => {
    expect([...listed(report)].sort()).toEqual(['SelfCommented', 'SelfNamed', 'TrulyDead']);
    expect(report.total).toBe(3);
    for (const entry of report.entries) expect(entry.node.kind).toBe('function');
  });

  it('does not count a procedure writing its own name, or a comment naming it, as a use', () => {
    // `SelfNamed = ...` is how a VBA Function returns; its error message names
    // it too. Neither is a call, and neither is a comment.
    expect(listed(report)).toContain('SelfNamed');
    expect(listed(report)).toContain('SelfCommented');
    // A string naming it elsewhere still counts: `Application.Run "RunByName"`.
    expect(listed(report)).not.toContain('RunByName');
  });

  it('counts a late-bound call from a file that is not a dependent as a use', () => {
    // `anything.LateBalance` in ModMain: no edge, and ModMain never names Ledger.
    expect(listed(report)).not.toContain('Ledger.LateBalance');
  });

  it('puts a public standard-module procedure nothing calls in the "public, possibly external" bucket', () => {
    expect([...publicListed(report)].sort()).toEqual(['Entry', 'Implicita', 'Runner']);
    expect(report.vba.publicTotal).toBe(3);
    expect(listed(report)).not.toContain('Entry');
  });

  it('treats a standard-module procedure with no access modifier as public (VBA default)', () => {
    expect(publicListed(report)).toContain('Implicita');
    expect(listed(report)).not.toContain('Implicita');
  });

  it('keeps the VBA rows when a VBA file cannot be read, and names the file', () => {
    const blind = buildDeadCodeReport(cg, {
      limit: 100,
      readSource: (file) => (file === 'Ledger.cls' ? null : fs.readFileSync(path.join(root, file), 'utf8')),
    });
    expect([...listed(blind)].sort()).toEqual(['SelfCommented', 'SelfNamed', 'TrulyDead']);
    expect([...publicListed(blind)].sort()).toEqual(['Entry', 'Implicita', 'Runner']);
    expect(blind.vba.unreadableFiles).toEqual(['Ledger.cls']);
    // Its own rows cannot be checked at all: dropped, and counted, as upstream does.
    expect(blind.excluded.unreadable).toBe(1);
    expect(report.vba.unreadableFiles).toEqual([]);
  });

  it('counts the VBA rows the mention rule removed', () => {
    // RunByName (Application.Run string) and Ledger.LateBalance (late-bound).
    expect(report.vba.mentioned).toBe(2);
    expect(report.excluded.mentioned).toBe(2);
  });

  it('leaves event procedures, expression/SQL-called functions, Implements members and test code off both lists', () => {
    const everything = [...listed(report), ...publicListed(report)];
    for (const name of LIVE) expect(everything, name).not.toContain(name);
  });

  it('counts every VBA exclusion', () => {
    expect(report.vba.excluded).toEqual({
      // IShape (class) only: the module nodes are not a default kind.
      nonProcedure: 1,
      // Form_Load, cmdSave_Click, txtGhost_AfterUpdate, Class_Initialize, m_btn_Click.
      eventHandlers: 5,
      // OpenOrders, wired by `OnClick ="=OpenOrders()"`.
      expressionCalled: 1,
      // IShape_Draw and IShape.Draw.
      implementsMembers: 2,
    });
    // Test_Entry and UnusedTestHelper: Dysflow harness code is test code.
    expect(report.excluded.tests).toBe(2);
    // VBA records no export marker, but that no longer hides every VBA candidate.
    expect(report.excluded.exportsUnknown).toBe(0);
  });

  it('asks only about procedures, whatever kinds are requested', () => {
    const structural = buildDeadCodeReport(cg, { kinds: ['class', 'module', 'interface'] });
    expect(structural.entries).toEqual([]);
    expect(structural.vba.publicEntries).toEqual([]);
    expect(structural.vba.excluded.nonProcedure).toBeGreaterThanOrEqual(2);
  });

  it('includes test code when asked, as upstream does', () => {
    const withTests = buildDeadCodeReport(cg, { includeTests: true, limit: 100 });
    expect(withTests.excluded.tests).toBe(0);
    // Nothing reaches the harness module, so its rows are islands instead.
    expect(withTests.excluded.unreachableFile).toBeGreaterThanOrEqual(2);
  });

  it('recognises Dysflow harness modules by name', () => {
    expect(isVbaTestModulePath('modules/Test_AltaConID.bas')).toBe(true);
    expect(isVbaTestModulePath('modules/TestHelper.bas')).toBe(true);
    expect(isVbaTestModulePath('modules/Testamento.bas')).toBe(false);
    // The prefix is case-insensitive in both shapes; the camel-case shape
    // still needs an upper-case letter after it, or `testamento` would match.
    expect(isVbaTestModulePath('modules/test_alta.bas')).toBe(true);
    expect(isVbaTestModulePath('modules/TEST_ALTA.bas')).toBe(true);
    expect(isVbaTestModulePath('modules/testHelper.bas')).toBe(true);
    expect(isVbaTestModulePath('modules/TESTHelper.bas')).toBe(true);
    expect(isVbaTestModulePath('modules/testamento.bas')).toBe(false);
    expect(isVbaTestModulePath('classes/Test_Clase.cls')).toBe(false);
  });

  itCli('`codegraph-vba dead-code --json -p` prints the report and both buckets', () => {
    const run = spawnSync(process.execPath, [BIN, 'dead-code', '--json', '-p', root], { encoding: 'utf-8' });
    expect(run.status).toBe(0);
    const parsed = JSON.parse(run.stdout) as {
      total: number;
      entries: Array<{ qualifiedName: string; kind: string; filePath: string; line: number }>;
      publicPossiblyExternal: { total: number; entries: Array<{ qualifiedName: string }> };
      excluded: Record<string, number>;
      vbaExcluded: Record<string, number>;
      unreadableVbaFiles: string[];
    };
    expect(parsed.unreadableVbaFiles).toEqual([]);
    expect(parsed.total).toBe(3);
    expect(parsed.entries).toContainEqual(
      expect.objectContaining({ qualifiedName: 'TrulyDead', kind: 'function', filePath: 'ModMain.bas' })
    );
    expect(parsed.publicPossiblyExternal.total).toBe(3);
    expect(parsed.publicPossiblyExternal.entries.map((e) => e.qualifiedName).sort()).toEqual(['Entry', 'Implicita', 'Runner']);
    expect(parsed.vbaExcluded.eventHandlers).toBe(5);
    expect(parsed.excluded.tests).toBe(2);
  });

  itCli('`codegraph-vba dead-code` prints both buckets and the exclusion sentence as text', () => {
    const run = spawnSync(process.execPath, [BIN, 'dead-code', root], {
      encoding: 'utf-8',
      env: { ...process.env, NO_COLOR: '1' },
    });
    expect(run.status).toBe(0);
    expect(run.stdout).toContain('Dead code: 3 symbols');
    expect(run.stdout).toMatch(/ModMain\.bas:\d+\s+TrulyDead/);
    expect(run.stdout).toContain('Public, possibly external: 3');
    expect(run.stdout).toMatch(/ModMain\.bas:\d+\s+Entry/);
    expect(run.stdout).toContain('5 event procedures');
    // The mention rule reads the VBA way on VBA rows, and the sentence says so.
    expect(run.stdout).toContain('2 named again outside comments and their own body in a VBA file');
    expect(run.stdout).not.toContain('Warning:');
  });

  itCli('warns, in text and JSON, about a VBA file it could not read, and still lists the rows', () => {
    const copy = fs.mkdtempSync(path.join(os.tmpdir(), 'cg-vba-dead-code-blind-'));
    try {
      fs.cpSync(root, copy, { recursive: true });
      // The index still names Ledger.cls; the file is gone from disk.
      fs.rmSync(path.join(copy, 'Ledger.cls'));
      const json = spawnSync(process.execPath, [BIN, 'dead-code', '--json', '-p', copy], { encoding: 'utf-8' });
      expect(json.status).toBe(0);
      const parsed = JSON.parse(json.stdout) as { total: number; unreadableVbaFiles: string[] };
      expect(parsed.unreadableVbaFiles).toEqual(['Ledger.cls']);
      expect(parsed.total).toBe(3);
      const text = spawnSync(process.execPath, [BIN, 'dead-code', '-p', copy], {
        encoding: 'utf-8',
        env: { ...process.env, NO_COLOR: '1' },
      });
      expect(text.status).toBe(0);
      expect(text.stdout).toContain('Dead code: 3 symbols');
      expect(text.stdout).toContain('Warning: 1 VBA file could not be read (Ledger.cls)');
    } finally {
      spawnSync(process.execPath, [BIN, 'daemon', 'stop', '--path', copy], { encoding: 'utf-8' });
      fs.rmSync(copy, { recursive: true, force: true });
    }
  });

  itCli('refuses a --limit that is not a whole number of 1 or more', () => {
    for (const bad of ['0', '-3', 'abc', '2.5']) {
      const run = spawnSync(process.execPath, [BIN, 'dead-code', '--limit', bad, '-p', root], { encoding: 'utf-8' });
      expect(run.status, bad).toBe(1);
      expect(run.stderr, bad).toContain(`--limit must be a whole number of 1 or more (got "${bad}")`);
      expect(run.stdout, bad).toBe('');
    }
    const ok = spawnSync(process.execPath, [BIN, 'dead-code', '--limit', '1', '--json', '-p', root], { encoding: 'utf-8' });
    expect(ok.status).toBe(0);
    expect((JSON.parse(ok.stdout) as { entries: unknown[] }).entries).toHaveLength(1);
    const help = spawnSync(process.execPath, [BIN, 'dead-code', '--help'], { encoding: 'utf-8' });
    expect(help.stdout).toContain('whole number, 1 or more');
  });
});
