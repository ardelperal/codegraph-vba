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
    expect([...publicListed(report)].sort()).toEqual(['Entry', 'Runner']);
    expect(report.vba.publicTotal).toBe(2);
    expect(listed(report)).not.toContain('Entry');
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
    expect(isVbaTestModulePath('classes/Test_Clase.cls')).toBe(false);
  });

  it('`codegraph-vba dead-code --json -p` prints the report and both buckets', () => {
    const run = spawnSync(process.execPath, [BIN, 'dead-code', '--json', '-p', root], { encoding: 'utf-8' });
    expect(run.stderr).toBe('');
    expect(run.status).toBe(0);
    const parsed = JSON.parse(run.stdout) as {
      total: number;
      entries: Array<{ qualifiedName: string; kind: string; filePath: string; line: number }>;
      publicPossiblyExternal: { total: number; entries: Array<{ qualifiedName: string }> };
      excluded: Record<string, number>;
      vbaExcluded: Record<string, number>;
    };
    expect(parsed.total).toBe(3);
    expect(parsed.entries).toContainEqual(
      expect.objectContaining({ qualifiedName: 'TrulyDead', kind: 'function', filePath: 'ModMain.bas' })
    );
    expect(parsed.publicPossiblyExternal.total).toBe(2);
    expect(parsed.publicPossiblyExternal.entries.map((e) => e.qualifiedName).sort()).toEqual(['Entry', 'Runner']);
    expect(parsed.vbaExcluded.eventHandlers).toBe(5);
    expect(parsed.excluded.tests).toBe(2);
  });

  it('`codegraph-vba dead-code` prints both buckets and the exclusion sentence as text', () => {
    const run = spawnSync(process.execPath, [BIN, 'dead-code', root], {
      encoding: 'utf-8',
      env: { ...process.env, NO_COLOR: '1' },
    });
    expect(run.status).toBe(0);
    expect(run.stdout).toContain('Dead code: 3 symbols');
    expect(run.stdout).toMatch(/ModMain\.bas:\d+\s+TrulyDead/);
    expect(run.stdout).toContain('Public, possibly external: 2');
    expect(run.stdout).toMatch(/ModMain\.bas:\d+\s+Entry/);
    expect(run.stdout).toContain('5 event procedures');
  });
});
