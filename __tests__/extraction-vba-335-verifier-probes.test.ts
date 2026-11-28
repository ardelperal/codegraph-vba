/**
 * Issue #335 — verifier probes. Each block pins one blocker the independent
 * verifier found on the first #335 implementation:
 *  - B1 (S2): a table reached through `(` is accepted only when that group is
 *    a join, so a dynamic `INSERT INTO " & t & " (a, b)` column list never
 *    becomes a fake table;
 *  - B2 (S4): a `\"` escape inside a `.form.txt` property value does not make
 *    a later `'` read as a VBA comment;
 *  - B3 (S4): nothing after the `CodeBehindForm` marker reaches the graph from
 *    the layout (that code is owned by the sibling `.cls`);
 *  - F1 (S3): `""` is decoded once, so a call written inside a SQL string
 *    literal is never proposed as a UDF;
 *  - F2 (S3): Jet/Access SQL data type names (`Text ( 255 )`) are not calls.
 * Fixtures go through the real index pipeline.
 */
import { afterEach, describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { CodeGraph } from '../src';
import type { Node } from '../src/types';
import { scanUdfCallNames } from '../src/extraction/vba/expression-udf-scan';

const open: Array<{ cg: CodeGraph; dir: string }> = [];

afterEach(async () => {
  while (open.length) {
    const { cg, dir } = open.pop()!;
    await cg.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

async function indexProject(files: Record<string, string>): Promise<CodeGraph> {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'vba-335-probe-'));
  for (const [name, content] of Object.entries(files)) {
    const full = path.join(dir, name);
    fs.mkdirSync(path.dirname(full), { recursive: true });
    fs.writeFileSync(full, content);
  }
  const cg = await CodeGraph.init(dir, { index: false });
  open.push({ cg, dir });
  await cg.indexAll();
  return cg;
}

function classNames(cg: CodeGraph): string[] {
  return cg.getNodesByKind('class').map((n) => n.name).sort();
}

function named(cg: CodeGraph, name: string, kind: Node['kind']): Node {
  const hit = cg
    .searchNodes(name, { kinds: [kind] })
    .find((h) => h.node.name === name);
  expect(hit, `${kind} ${name}`).toBeDefined();
  return hit!.node;
}

function targetsOf(cg: CodeGraph, node: Node): string[] {
  return cg
    .getOutgoingEdges(node.id)
    .filter((e) => e.kind === 'references')
    .map((e) => cg.getNode(e.target)?.name ?? '')
    .sort();
}

function formWith(controls: string, codeBehind = ''): string {
  return [
    'Version =20',
    'VersionRequired =20',
    'Begin Form',
    '    Begin',
    '        Begin Section',
    '            Name ="Detalle"',
    controls,
    '        End',
    '    End',
    'End',
    codeBehind,
  ].join('\r\n');
}

describe('issue #335 B1: a table reached through `(` must be a join', () => {
  it('dynamic INSERT column lists and a `FROM " & t & " (g)` tail create no table', async () => {
    const cg = await indexProject({
      'modDyn.bas': [
        'Attribute VB_Name = "modDyn"',
        'Option Explicit',
        '',
        'Public Sub Insertar(ByVal strT As String)',
        '    Dim strSQL As String',
        '    strSQL = "INSERT INTO " & strT & " (a, b) VALUES (1, 2)"',
        '    CurrentDb.Execute strSQL',
        '    DoCmd.RunSQL "INSERT INTO " & strT & " (e, f) SELECT x FROM TbSrc3"',
        '    Forms!F!Cbo.RowSource = "SELECT x FROM " & strT & " (g)"',
        'End Sub',
        '',
      ].join('\r\n'),
    });
    const classes = classNames(cg);
    expect(classes).not.toContain('a');
    expect(classes).not.toContain('b');
    expect(classes).not.toContain('e');
    expect(classes).not.toContain('f');
    expect(classes).not.toContain('g');
    expect(classes).toContain('TbSrc3');
  });
});

describe('issue #335 B2: `\\"` inside a property value is not a comment boundary', () => {
  it("a RowSource with \\\"D'Angelo\\\" still binds its table", async () => {
    const cg = await indexProject({
      'Form_FormPers.form.txt': formWith(
        [
          '            Begin ComboBox',
          '                Name ="ComboPers"',
          '                RowSourceType ="Table/Query"',
          '                RowSource ="SELECT TbPers.Id FROM TbPers WHERE TbPers.Tipo=\\"D\'Angelo\\";"',
          '            End',
        ].join('\r\n'),
      ),
    });
    const combo = named(cg, 'ComboPers', 'form-instance-control');
    expect(targetsOf(cg, combo)).toEqual(['TbPers']);
  });
});

describe('issue #335 B3: CodeBehindForm content never reaches the graph from the layout', () => {
  it('tables and UDF calls in the CodeBehindForm section produce no node or edge', async () => {
    const codeBehind = [
      'CodeBehindForm',
      'Attribute VB_GlobalNameSpace = False',
      'Attribute VB_Creatable = True',
      'Attribute VB_PredeclaredId = True',
      'Attribute VB_Exposed = False',
      'Option Compare Database',
      '',
      'Private Sub Form_Load()',
      '    RowSource = "SELECT a " & _',
      '        "FROM TbCbf3"',
      '    RecordSource = "SELECT MiFunc(ID) FROM TbX"',
      '    OnClick ="=Nz(MiFunc(3),0)"',
      '    Me.RowSource = "SELECT * FROM TbCbf"',
      'End Sub',
      '',
    ].join('\r\n');
    const cg = await indexProject({
      'Form_FormCbf.form.txt': formWith(
        [
          '            Begin CommandButton',
          '                Name ="BotonCbf"',
          '            End',
        ].join('\r\n'),
        codeBehind,
      ),
      'Modulo.bas': [
        'Attribute VB_Name = "Modulo"',
        'Public Function MiFunc(ByVal x As Variant) As Long',
        '    MiFunc = 1',
        'End Function',
        '',
      ].join('\r\n'),
    });
    const classes = classNames(cg);
    expect(classes).not.toContain('TbCbf3');
    expect(classes).not.toContain('TbCbf');
    expect(classes).not.toContain('TbX');
    const fn = named(cg, 'MiFunc', 'function');
    const fromLayout = [
      ...cg.getIncomingEdges(fn.id).map((e) => cg.getNode(e.source)),
      ...cg.getOutgoingEdges(fn.id).map((e) => cg.getNode(e.target)),
    ].filter((n) => n && /\.form\.txt$/i.test(n.filePath));
    expect(fromLayout).toEqual([]);
  });
});

describe('issue #335 F1: `""` is decoded once', () => {
  it('a call written inside a SQL string literal gets no UDF edge', async () => {
    const cg = await indexProject({
      'Form_FormStr.form.txt': formWith(
        [
          '            Begin ComboBox',
          '                Name ="ComboStr"',
          '                RowSourceType ="Table/Query"',
          '                RowSource ="SELECT TbR.x FROM TbR WHERE TbR.n=\\"a\\"\\"StrOnly(3)\\""',
          '            End',
        ].join('\r\n'),
      ),
      'Modulo.bas': [
        'Attribute VB_Name = "Modulo"',
        'Public Function StrOnly(ByVal x As Variant) As Long',
        '    StrOnly = 1',
        'End Function',
        '',
      ].join('\r\n'),
    });
    const fn = named(cg, 'StrOnly', 'function');
    expect(cg.getIncomingEdges(fn.id).filter((e) => e.kind !== 'contains')).toEqual([]);
    const combo = named(cg, 'ComboStr', 'form-instance-control');
    expect(targetsOf(cg, combo)).toEqual(['TbR']);
  });
});

describe('issue #335 F2: SQL data type names are not calls', () => {
  it('`PARAMETERS [p] Text ( 255 )` gives no edge to a user function named Text', async () => {
    const cg = await indexProject({
      'src/queries/qryParam.sql':
        'PARAMETERS [p] Text ( 255 ); SELECT TbQ.x FROM TbQ WHERE TbQ.y=[p];\n',
      'src/queries/queries.json': JSON.stringify({ queries: [{ name: 'qryParam' }] }),
      'src/modules/Modulo.bas': [
        'Attribute VB_Name = "Modulo"',
        'Public Function Text(ByVal x As Variant) As String',
        '    Text = ""',
        'End Function',
        '',
      ].join('\r\n'),
    });
    const fn = named(cg, 'Text', 'function');
    expect(cg.getIncomingEdges(fn.id).filter((e) => e.kind !== 'contains')).toEqual([]);
    const query = named(cg, 'qryParam', 'query');
    expect(targetsOf(cg, query)).toEqual(['TbQ']);
  });

  it('the scanner proposes no data type name in SQL DDL/PARAMETERS', () => {
    expect(scanUdfCallNames('PARAMETERS [p] Text ( 255 ); SELECT x FROM T')).toEqual([]);
    expect(
      scanUdfCallNames('CREATE TABLE T (a Decimal(18,2), b VarChar(10), c Numeric(5))'),
    ).toEqual([]);
    // A real UDF next to a type name is still proposed.
    expect(
      scanUdfCallNames('PARAMETERS [p] Text (255); SELECT MiFunc(x) FROM T'),
    ).toEqual(['MiFunc']);
  });
});
