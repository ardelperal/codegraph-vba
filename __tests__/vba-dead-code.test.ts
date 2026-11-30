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
 * And it must still say something. The dead list carries `TrulyDead`
 * (private, nothing calls it), `SelfNamed` (a Function only its own body
 * names, as VBA returns a value), `SelfCommented` (only a comment names it),
 * `ContinuedTarget` (named only on the second line of a comment continued
 * with ` _`) and `RemTarget` (named only after `: Rem`). The "public, possibly
 * external" list carries `Entry`, `Runner` and `Implicita` (public in a
 * standard module; `Implicita` has no access modifier, which VBA makes
 * Public). `RunByName` (an `Application.Run` string), `Ledger.LateBalance`
 * (late-bound) and `OrphanTarget` (called from the code of a `.form.txt` that
 * has no `.cls`) stay off: each is named somewhere it can be called from.
 */
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { spawnSync } from 'child_process';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import CodeGraph from '../src/index';
import { buildDeadCodeReport, MAX_CORROBORATION_FILES, type DeadCodeReport } from '../src/graph/dead-code';
import { blankVbaComments, isVbaTestModulePath } from '../src/graph/vba-dead-code';

const FIXTURE = path.join(__dirname, 'fixtures', 'vba-dead-code');
const REPO = path.resolve(__dirname, '..');
const BIN = path.join(REPO, 'dist/bin/codegraph.js');

/** Newest mtime of the `.ts` files under `dir`. */
function newestTs(dir: string): number {
  let newest = 0;
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) newest = Math.max(newest, newestTs(full));
    else if (entry.name.endsWith('.ts')) newest = Math.max(newest, fs.statSync(full).mtimeMs);
  }
  return newest;
}

/**
 * The CLI tests run the built binary (the TypeScript entry cannot run under
 * tsx: web-tree-sitter's module shape breaks there). They need a dist at
 * least as new as `src/graph`, `src/extraction` and `src/bin/codegraph.ts`.
 * Locally a missing or stale dist skips them, with the reason printed; in CI
 * (`CI` set) it fails them instead, so the proof is never silently absent.
 */
function distProblem(): string | null {
  const built = [BIN, path.join(REPO, 'dist/graph/dead-code.js'), path.join(REPO, 'dist/graph/vba-dead-code.js')];
  const missing = built.find((file) => !fs.existsSync(file));
  if (missing) return `${missing} is missing; run \`npm run build\` first`;
  const newestSource = Math.max(
    newestTs(path.join(REPO, 'src/graph')),
    newestTs(path.join(REPO, 'src/extraction')),
    fs.statSync(path.join(REPO, 'src/bin/codegraph.ts')).mtimeMs
  );
  const oldestBuilt = Math.min(...built.map((file) => fs.statSync(file).mtimeMs));
  if (oldestBuilt < newestSource) {
    return 'dist is older than src/graph, src/extraction or src/bin/codegraph.ts; run `npm run build` first';
  }
  return null;
}
const DIST_PROBLEM = distProblem();
const IN_CI = !!process.env.CI;
if (DIST_PROBLEM && !IN_CI) console.warn(`vba-dead-code CLI tests: skipped - ${DIST_PROBLEM}.`);
/** A CLI test: skipped locally without a fresh dist, failed in CI. */
const itCli = (name: string, body: () => void): void => {
  if (DIST_PROBLEM && IN_CI) {
    it(name, () => {
      throw new Error(`CLI test cannot run in CI: ${DIST_PROBLEM}`);
    });
  } else {
    it.skipIf(DIST_PROBLEM !== null)(name, body);
  }
};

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

const DEAD = ['ContinuedTarget', 'RemTarget', 'SelfCommented', 'SelfNamed', 'TrulyDead'];
const PUBLIC = ['Entry', 'Implicita', 'Runner'];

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
    expect([...listed(report)].sort()).toEqual(DEAD);
    expect(report.total).toBe(DEAD.length);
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

  it('treats a comment continued with " _" and a `: Rem` comment as comments', () => {
    expect(listed(report)).toContain('ContinuedTarget');
    expect(listed(report)).toContain('RemTarget');
  });

  it('reads the code of a .form.txt that has no .cls of its own as mention text', () => {
    // Form_Orphan.form.txt's CodeBehindForm section is the only copy of that
    // module: its call to OrphanTarget is a use.
    expect([...listed(report), ...publicListed(report)]).not.toContain('OrphanTarget');
  });

  it('counts a late-bound call from a file that is not a dependent as a use', () => {
    // `anything.LateBalance` in ModMain: no edge, and ModMain never names Ledger.
    expect(listed(report)).not.toContain('Ledger.LateBalance');
  });

  it('puts a public standard-module procedure nothing calls in the "public, possibly external" bucket', () => {
    expect([...publicListed(report)].sort()).toEqual(PUBLIC);
    expect(report.vba.publicTotal).toBe(PUBLIC.length);
    expect(listed(report)).not.toContain('Entry');
  });

  it('treats a standard-module procedure with no access modifier as public (VBA default)', () => {
    expect(publicListed(report)).toContain('Implicita');
    expect(listed(report)).not.toContain('Implicita');
  });

  it('drops only the rows declared in an unreadable VBA file, keeps the rest, and reports the file', () => {
    const blind = buildDeadCodeReport(cg, {
      limit: 100,
      readSource: (file) => (file === 'Ledger.cls' ? null : fs.readFileSync(path.join(root, file), 'utf8')),
    });
    expect([...listed(blind)].sort()).toEqual(DEAD);
    expect([...publicListed(blind)].sort()).toEqual(PUBLIC);
    expect(blind.vba.unreadableFiles).toEqual([{ filePath: 'Ledger.cls', reason: 'could not be read' }]);
    // Its own row (Ledger.LateBalance) cannot be checked at all: dropped, and
    // counted, as upstream does for an unreadable declaring file.
    expect(blind.excluded.unreadable).toBe(1);
    expect(report.vba.unreadableFiles).toEqual([]);
  });

  it('finds a WithEvents handler from the graph, without reading source', () => {
    const noSource = buildDeadCodeReport(cg, { limit: 100, readSource: null });
    expect(noSource.corroborated).toBe(false);
    expect(listed(noSource)).not.toContain('Circle.m_btn_Click');
    expect(noSource.vba.excluded.eventHandlers).toBe(5);
  });

  it('counts the VBA rows the mention rule removed', () => {
    // RunByName (Application.Run string), Ledger.LateBalance (late-bound) and
    // OrphanTarget (called from the orphan form's code).
    expect(report.vba.mentioned).toBe(3);
    expect(report.excluded.mentioned).toBe(3);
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

  it('recognises Dysflow harness modules by name (AGEDYS: Test_*.bas, TestHelper.bas)', () => {
    expect(isVbaTestModulePath('modules/Test_AltaConID.bas')).toBe(true);
    expect(isVbaTestModulePath('modules/TestHelper.bas')).toBe(true);
    // The prefix is case-insensitive. After it comes `_`, or a camel-case
    // boundary: an upper-case letter followed by a lower-case one.
    expect(isVbaTestModulePath('modules/test_alta.bas')).toBe(true);
    expect(isVbaTestModulePath('modules/TEST_ALTA.bas')).toBe(true);
    expect(isVbaTestModulePath('modules/testHelper.bas')).toBe(true);
    expect(isVbaTestModulePath('modules/TESTHelper.bas')).toBe(true);
    expect(isVbaTestModulePath('modules/Testamento.bas')).toBe(false);
    expect(isVbaTestModulePath('modules/testamento.bas')).toBe(false);
    expect(isVbaTestModulePath('modules/TESTAMENTO.bas')).toBe(false);
    expect(isVbaTestModulePath('modules/Test.bas')).toBe(false);
    expect(isVbaTestModulePath('classes/Test_Clase.cls')).toBe(false);
  });

  it('blanks VBA comments, following " _" continuation and `: Rem`', () => {
    expect(
      blankVbaComments([
        "x = 1 ' note _",
        'still the note',
        'y = 2',
        'z = 3: Rem a remark',
        'Rem whole line',
        'Fail:',
        'msg = "it\'s: Rem not a comment"',
        "' not continued _x",
        'w = 4',
      ]).map((line) => line.trimEnd())
    ).toEqual(['x = 1', '', 'y = 2', 'z = 3:', '', 'Fail:', 'msg = "it\'s: Rem not a comment"', '', 'w = 4']);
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
      unreadableVbaFiles: Array<{ filePath: string; reason: string }>;
    };
    expect(parsed.unreadableVbaFiles).toEqual([]);
    expect(parsed.total).toBe(DEAD.length);
    expect(parsed.entries).toContainEqual(
      expect.objectContaining({ qualifiedName: 'TrulyDead', kind: 'function', filePath: 'ModMain.bas' })
    );
    expect(parsed.publicPossiblyExternal.total).toBe(PUBLIC.length);
    expect(parsed.publicPossiblyExternal.entries.map((e) => e.qualifiedName).sort()).toEqual(PUBLIC);
    expect(parsed.vbaExcluded.eventHandlers).toBe(5);
    expect(parsed.excluded.tests).toBe(2);
  });

  itCli('`codegraph-vba dead-code` prints both buckets and the exclusion sentence as text', () => {
    const run = spawnSync(process.execPath, [BIN, 'dead-code', root], {
      encoding: 'utf-8',
      env: { ...process.env, NO_COLOR: '1' },
    });
    expect(run.status).toBe(0);
    expect(run.stdout).toContain(`Dead code: ${DEAD.length} symbols`);
    expect(run.stdout).toMatch(/ModMain\.bas:\d+\s+TrulyDead/);
    expect(run.stdout).toContain(`Public, possibly external: ${PUBLIC.length}`);
    expect(run.stdout).toMatch(/ModMain\.bas:\d+\s+Entry/);
    expect(run.stdout).toContain('5 event procedures');
    // The mention rule reads the VBA way on VBA rows, and the sentence says so.
    expect(run.stdout).toContain('3 named again outside comments and their own body in a VBA file');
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
      const parsed = JSON.parse(json.stdout) as {
        total: number;
        unreadableVbaFiles: Array<{ filePath: string; reason: string }>;
      };
      expect(parsed.unreadableVbaFiles).toEqual([{ filePath: 'Ledger.cls', reason: 'missing or unreadable' }]);
      expect(parsed.total).toBe(DEAD.length);
      const text = spawnSync(process.execPath, [BIN, 'dead-code', '-p', copy], {
        encoding: 'utf-8',
        env: { ...process.env, NO_COLOR: '1' },
      });
      expect(text.status).toBe(0);
      expect(text.stdout).toContain(`Dead code: ${DEAD.length} symbols`);
      expect(text.stdout).toContain('Warning: 1 VBA file could not be read (Ledger.cls: missing or unreadable)');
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

describe('VBA dead code on a project with more VBA files than the shared read cap', () => {
  const MODULES = MAX_CORROBORATION_FILES + 50;
  let bigRoot = '';
  let big: CodeGraph;

  beforeAll(async () => {
    bigRoot = fs.mkdtempSync(path.join(os.tmpdir(), 'cg-vba-dead-code-big-'));
    const calls: string[] = [];
    for (let i = 0; i < MODULES; i++) {
      fs.writeFileSync(
        path.join(bigRoot, `Mod${i}.bas`),
        `Attribute VB_Name = "Mod${i}"\r\nOption Explicit\r\n\r\nPublic Sub Use${i}()\r\n    Debug.Print ${i}\r\nEnd Sub\r\n\r\nPrivate Sub Dead${i}()\r\n    Debug.Print ${i}\r\nEnd Sub\r\n`
      );
      calls.push(`    Use${i}`);
    }
    fs.writeFileSync(
      path.join(bigRoot, 'Hub.bas'),
      `Attribute VB_Name = "Hub"\r\nOption Explicit\r\n\r\nPublic Sub Hub()\r\n${calls.join('\r\n')}\r\nEnd Sub\r\n`
    );
    // A non-VBA row, read through the shared reader after every VBA file.
    fs.mkdirSync(path.join(bigRoot, 'src'));
    fs.writeFileSync(path.join(bigRoot, 'src/a.ts'), 'export function used(): number {\n  return 1;\n}\n\nfunction deadTs(): number {\n  return 2;\n}\n');
    fs.writeFileSync(path.join(bigRoot, 'src/b.ts'), "import { used } from './a';\n\nexport const x = used();\n");
    big = CodeGraph.initSync(bigRoot);
    await big.indexAll();
  }, 300_000);

  afterAll(() => {
    big?.destroy();
    if (bigRoot) fs.rmSync(bigRoot, { recursive: true, force: true });
  });

  it('drops no row and warns about no file: the VBA corpus has its own budget', () => {
    const r = buildDeadCodeReport(big, { limit: 5000 });
    expect(r.vba.unreadableFiles).toEqual([]);
    expect(r.excluded.unreadable).toBe(0);
    const names = new Set(listed(r));
    for (let i = 0; i < MODULES; i++) expect(names.has(`Dead${i}`), `Dead${i}`).toBe(true);
    expect(names.has('deadTs')).toBe(true);
    expect(r.total).toBe(MODULES + 1);
    // Every Use<N> is called by Hub; Hub itself sits in a file nothing reaches.
    expect(publicListed(r)).toEqual([]);
  }, 120_000);
});
