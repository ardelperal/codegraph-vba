/**
 * Regression guard for the upstream v1.6.5 sync (odd/tasks/upstream-sync-v1.6.5.md, T3).
 *
 * A form's `[Event Procedure]` wiring is stored as an `event-handler` edge
 * from the code-behind Sub (`Form_X.cls`) to a node of the SIBLING layout
 * file (`Form_X.form.txt`): a `form-instance-control` for a control handler,
 * the `form-layout` for a form-level lifecycle handler. The `.cls` is indexed
 * first, so it emits a stub with the target's deterministic id; the layout
 * file later overwrites that stub (`INSERT OR REPLACE`), and the overwrite's
 * delete CASCADES to the edge unless the edge is re-attached.
 *
 * Upstream's store worker (fresh full index, dist build only) stored bundles
 * without that re-attach, so on the AGEDYS corpus 382 of 431 event-handler
 * edges vanished. Both the worker path and the in-process path must keep them.
 */
import { describe, it, expect, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { spawnSync } from 'child_process';
import { CodeGraph, DatabaseConnection, getDatabasePath } from '../src';

const tempDirs: string[] = [];
afterEach(() => {
  while (tempDirs.length > 0) {
    fs.rmSync(tempDirs.pop()!, { recursive: true, force: true, maxRetries: 3, retryDelay: 100 });
  }
});

const FORM_TXT = [
  'Version =21',
  'VersionRequired =20',
  'Begin Form',
  '    OnLoad ="[Event Procedure]"',
  '    Begin CommandButton',
  '        Name ="cmdGuardar"',
  '        OnClick ="[Event Procedure]"',
  '    End',
  'End',
  '',
].join('\n');

const FORM_CLS = [
  'VERSION 1.0 CLASS',
  'BEGIN',
  "  MultiUse = -1  'True",
  'END',
  'Attribute VB_Name = "Form_Pedido"',
  'Option Compare Database',
  'Option Explicit',
  'Private Sub Form_Load()',
  'End Sub',
  'Private Sub cmdGuardar_Click()',
  'End Sub',
  '',
].join('\n');

function writeFormProject(): string {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'cg-sync-form-'));
  tempDirs.push(dir);
  const forms = path.join(dir, 'src', 'forms');
  fs.mkdirSync(forms, { recursive: true });
  fs.writeFileSync(path.join(forms, 'Form_Pedido.cls'), FORM_CLS);
  fs.writeFileSync(path.join(forms, 'Form_Pedido.form.txt'), FORM_TXT);
  return dir;
}

interface HandlerRow { source: string; targetKind: string; targetName: string; targetFile: string }

function eventHandlerEdges(dir: string): HandlerRow[] {
  const conn = DatabaseConnection.open(getDatabasePath(dir));
  try {
    return conn.getDb().prepare(`
      SELECT s.qualified_name AS source, t.kind AS targetKind, t.name AS targetName, t.file_path AS targetFile
      FROM edges e JOIN nodes s ON s.id = e.source JOIN nodes t ON t.id = e.target
      WHERE e.kind = 'event-handler'
      ORDER BY s.qualified_name
    `).all() as unknown as HandlerRow[];
  } finally {
    conn.close();
  }
}

// SQL ORDER BY is binary: 'F' sorts before 'c'.
const EXPECTED: HandlerRow[] = [
  { source: 'Form_Pedido.Form_Load', targetKind: 'form-layout', targetName: 'Form_Pedido', targetFile: 'src/forms/Form_Pedido.form.txt' },
  { source: 'Form_Pedido.cmdGuardar_Click', targetKind: 'form-instance-control', targetName: 'cmdGuardar', targetFile: 'src/forms/Form_Pedido.form.txt' },
];

describe('[Event Procedure] wiring survives the store path', () => {
  it('in-process indexAll keeps the control and the form-level event-handler edges', async () => {
    const dir = writeFormProject();
    const cg = await CodeGraph.init(dir, { index: false });
    try {
      await cg.indexAll();
    } finally {
      cg.close();
    }
    expect(eventHandlerEdges(dir)).toEqual(EXPECTED);
  });

  // The store worker only exists in the built dist.
  const cli = path.resolve(__dirname, '..', 'dist', 'bin', 'codegraph.js');
  it.runIf(fs.existsSync(cli))('the store worker (fresh full index) keeps them too', () => {
    const dir = writeFormProject();
    const result = spawnSync(process.execPath, [cli, 'init', '-y', dir], {
      cwd: dir,
      encoding: 'utf8',
      env: { ...process.env, CODEGRAPH_NO_DAEMON: '1', CODEGRAPH_NO_UPDATE_CHECK: '1', DO_NOT_TRACK: '1' },
    });
    expect(result.status, result.stderr).toBe(0);
    expect(eventHandlerEdges(dir)).toEqual(EXPECTED);
  }, 120_000);
});

/**
 * The other AGEDYS difference against v3.0.0: v3.0.0 ran upstream's JSX
 * child-render synthesizer over VBA files, so a string such as
 * `"<NPEDIDO>" & x & "</NPEDIDO>"` read as a JSX tag and produced a bogus
 * `calls` edge (synthesizedBy 'jsx-render') to a class property named
 * `NPEDIDO`. Upstream v1.6.5 gates that pass to the JS family; pin it.
 */
describe('JSX render synthesis never reads VBA text as a tag', () => {
  it('a VBA string holding `<Name>` does not call the property Name', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'cg-sync-jsx-'));
    tempDirs.push(dir);
    fs.mkdirSync(path.join(dir, 'src'), { recursive: true });
    fs.writeFileSync(path.join(dir, 'src', 'Pedido.cls'), [
      'VERSION 1.0 CLASS', 'BEGIN', "  MultiUse = -1  'True", 'END',
      'Attribute VB_Name = "Pedido"',
      'Option Explicit',
      'Public Property Get NPEDIDO() As String',
      '    NPEDIDO = "1"',
      'End Property',
      '',
    ].join('\n'));
    fs.writeFileSync(path.join(dir, 'src', 'modArbol.bas'), [
      'Attribute VB_Name = "modArbol"',
      'Option Explicit',
      'Public Function ClaveNodo(ByVal valor As String) As String',
      '    ClaveNodo = "<NPEDIDO>" & valor & "</NPEDIDO>"',
      'End Function',
      '',
    ].join('\n'));
    const cg = await CodeGraph.init(dir, { index: false });
    try {
      await cg.indexAll();
    } finally {
      cg.close();
    }
    const conn = DatabaseConnection.open(getDatabasePath(dir));
    try {
      const rows = conn.getDb().prepare(`
        SELECT e.metadata AS metadata FROM edges e
        JOIN nodes s ON s.id = e.source JOIN nodes t ON t.id = e.target
        WHERE s.name = 'ClaveNodo' AND t.name = 'NPEDIDO'
      `).all();
      expect(rows).toEqual([]);
    } finally {
      conn.close();
    }
  });
});
