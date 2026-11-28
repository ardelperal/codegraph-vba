/**
 * Issue #335 G3 — user-defined VBA functions called from design expressions
 * and SQL. A public function used only from a `.form.txt` expression or a
 * saved query must not look dead: the control/layout (or the query) gets an
 * edge to the user procedure. Built-ins (`Nz`, `IIf`, `Count`, …) never get
 * one, and an ambiguous name (defined in 2+ modules) fails closed.
 * Fixtures go through the real index pipeline.
 */
import { afterEach, describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { CodeGraph } from '../src';
import type { Edge, Node } from '../src/types';

const open: Array<{ cg: CodeGraph; dir: string }> = [];

afterEach(async () => {
  while (open.length) {
    const { cg, dir } = open.pop()!;
    await cg.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

async function indexProject(files: Record<string, string>): Promise<CodeGraph> {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'vba-form-udf-'));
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

function named(cg: CodeGraph, name: string, kind: Node['kind']): Node {
  const hit = cg
    .searchNodes(name, { kinds: [kind] })
    .find((h) => h.node.name === name);
  expect(hit, `${kind} ${name}`).toBeDefined();
  return hit!.node;
}

function functionsNamed(cg: CodeGraph, name: string): Node[] {
  return cg.getNodesByKind('function').filter((n) => n.name === name);
}

/** Every edge that touches a node named `name` (any kind). */
function edgesTouching(cg: CodeGraph, name: string): Edge[] {
  const out: Edge[] = [];
  for (const hit of cg.searchNodes(name)) {
    if (hit.node.name !== name) continue;
    out.push(...cg.getIncomingEdges(hit.node.id), ...cg.getOutgoingEdges(hit.node.id));
  }
  return out;
}

const MODULE = `Attribute VB_Name = "Modulo"
Option Compare Database

Public Function MiFunc(ByVal x As Variant) As Long
    MiFunc = 1
End Function
`;

// Fixture 5 (issue #335): nested event expression, `=` ControlSource and a
// RowSource SQL calling MiFunc; plus a combined `& "x"` DefaultValue, a
// ValidationRule and a RecordSource SQL.
const UDF_FORM = `Version =20
VersionRequired =20
Begin Form
    RecordSource ="SELECT TbDatos.ID, TbDatos.Campo FROM TbDatos WHERE MiFunc(TbDatos.ID) > 0"
    Begin
        Begin Section
            Name ="Detalle"
            Begin CommandButton
                Name ="BotonCalc"
                OnClick ="=Nz(MiFunc(1),0)"
            End
            Begin TextBox
                Name ="TextoCalc"
                ControlSource ="=MiFunc([Campo])"
                DefaultValue ="=MiFunc(0) & \\"x\\""
                ValidationRule =">MiFunc(0)"
            End
            Begin ComboBox
                Name ="ComboCalc"
                RowSourceType ="Table/Query"
                RowSource ="SELECT TbDatos.ID, MiFunc(ID) FROM TbDatos;"
            End
        End
    End
End
`;

describe('issue #335 G3: UDF calls from form expressions and SQL', () => {
  it('links the nested OnClick expression to the module function (event-handler, handler -> control)', async () => {
    const cg = await indexProject({ 'Form_FormUdf.form.txt': UDF_FORM, 'Modulo.bas': MODULE });
    const fn = named(cg, 'MiFunc', 'function');
    const button = named(cg, 'BotonCalc', 'form-instance-control');
    const handlers = cg
      .getIncomingEdges(button.id)
      .filter((e) => e.kind === 'event-handler');
    expect(handlers).toHaveLength(1);
    expect(handlers[0]).toEqual(expect.objectContaining({
      source: fn.id,
      provenance: 'heuristic',
      metadata: expect.objectContaining({
        synthesizedBy: 'vba-expression-udf',
        eventName: 'Click',
        property: 'OnClick',
      }),
    }));
  });

  it('reports a nested-expression handler with behavior-evidence scope "expression"', async () => {
    const cg = await indexProject({ 'Form_FormUdf.form.txt': UDF_FORM, 'Modulo.bas': MODULE });
    const evidence = cg.getBehaviorEvidence({ name: 'BotonCalc', layout: 'Form_FormUdf' });
    expect(evidence.context.handlers).toEqual([
      expect.objectContaining({ handler: 'MiFunc', scope: 'expression', wiredBy: 'vba-expression-udf' }),
    ]);
  });

  it('links ControlSource, DefaultValue and ValidationRule expressions to the module function', async () => {
    const cg = await indexProject({ 'Form_FormUdf.form.txt': UDF_FORM, 'Modulo.bas': MODULE });
    const fn = named(cg, 'MiFunc', 'function');
    const textbox = named(cg, 'TextoCalc', 'form-instance-control');
    const props = cg
      .getOutgoingEdges(textbox.id)
      .filter((e) => e.target === fn.id)
      .map((e) => {
        expect(e.kind).toBe('references');
        expect(e.metadata?.synthesizedBy).toBe('vba-expression-udf');
        return e.metadata?.property;
      })
      .sort();
    expect(props).toEqual(['ControlSource', 'DefaultValue', 'ValidationRule']);
  });

  it('links RowSource and RecordSource SQL UDF calls and keeps the table edges', async () => {
    const cg = await indexProject({ 'Form_FormUdf.form.txt': UDF_FORM, 'Modulo.bas': MODULE });
    const fn = named(cg, 'MiFunc', 'function');
    const combo = named(cg, 'ComboCalc', 'form-instance-control');
    const layout = named(cg, 'Form_FormUdf', 'form-layout');

    const fromCombo = cg.getOutgoingEdges(combo.id);
    expect(fromCombo.filter((e) => e.target === fn.id)).toEqual([
      expect.objectContaining({
        kind: 'references',
        metadata: expect.objectContaining({ synthesizedBy: 'vba-sql-udf', property: 'RowSource' }),
      }),
    ]);
    const comboTables = fromCombo
      .filter((e) => e.metadata?.synthesizedBy === 'vba-row-source')
      .map((e) => cg.getNode(e.target)?.name);
    expect(comboTables).toEqual(['TbDatos']);

    expect(cg.getOutgoingEdges(layout.id).filter((e) => e.target === fn.id)).toEqual([
      expect.objectContaining({
        kind: 'references',
        metadata: expect.objectContaining({ synthesizedBy: 'vba-sql-udf', property: 'RecordSource' }),
      }),
    ]);

    // Data/SQL edges make the function's callers visible; the event edge keeps
    // the handler -> control direction, like the whole-value handler.
    const callers = cg.getCallers(fn.id).map(({ node }) => node.name).sort();
    expect(callers).toEqual(['ComboCalc', 'Form_FormUdf', 'TextoCalc']);
  });

  it('gives built-ins (Nz) no node and no edge', async () => {
    const cg = await indexProject({ 'Form_FormUdf.form.txt': UDF_FORM, 'Modulo.bas': MODULE });
    expect(cg.searchNodes('Nz').filter((h) => h.node.name === 'Nz')).toEqual([]);
    expect(edgesTouching(cg, 'Nz')).toEqual([]);
  });

  it('links a UDF called from a saved query', async () => {
    const cg = await indexProject({
      'src/queries/qryCalc.sql': 'SELECT TbDatos.ID, MiFunc(TbDatos.ID) AS Calc, Count(*) AS N FROM TbDatos GROUP BY TbDatos.ID;\n',
      'src/queries/queries.json': JSON.stringify({ queries: [{ name: 'qryCalc' }] }),
      'src/modules/Modulo.bas': MODULE,
    });
    const fn = named(cg, 'MiFunc', 'function');
    const query = named(cg, 'qryCalc', 'query');
    const out = cg.getOutgoingEdges(query.id);
    expect(out.filter((e) => e.target === fn.id)).toEqual([
      expect.objectContaining({
        kind: 'references',
        metadata: expect.objectContaining({ synthesizedBy: 'vba-sql-udf' }),
      }),
    ]);
    // The table edge is unchanged and no edge goes to the `Count` aggregate.
    expect(out.filter((e) => e.metadata?.synthesizedBy === 'sql-query-table').map((e) => cg.getNode(e.target)?.name))
      .toEqual(['TbDatos']);
    expect(edgesTouching(cg, 'Count')).toEqual([]);
  });

  it('never treats a SQL data type as a call in a saved query that does not open with a SQL keyword', async () => {
    // Jet wants PARAMETERS first; this shape opens with `(` so the keyword
    // auto-detection would miss it. A saved query is always SQL, so the
    // `Text(255)` data type must not bind to the user function `Text`.
    const cg = await indexProject({
      'src/queries/qryUnion.sql':
        '(SELECT TbA.Id FROM TbA UNION SELECT TbB.Id FROM TbB)\r\nPARAMETERS [pNombre] Text(255);\r\n',
      'src/queries/queries.json': JSON.stringify({ queries: [{ name: 'qryUnion' }] }),
      'src/modules/Modulo.bas': `Attribute VB_Name = "Modulo"
Option Compare Database

Public Function Text(ByVal x As Variant) As String
    Text = "t"
End Function
`,
    });
    const fn = named(cg, 'Text', 'function');
    const query = named(cg, 'qryUnion', 'query');
    expect(cg.getOutgoingEdges(query.id).filter((e) => e.target === fn.id)).toEqual([]);
    expect(cg.getCallers(fn.id)).toEqual([]);
  });

  it('gives a Value List RowSource no UDF reference', async () => {
    const cg = await indexProject({
      'Form_FormUdf.form.txt': `Version =20
Begin Form
    Begin
        Begin Section
            Name ="Detalle"
            Begin ComboBox
                Name ="ComboLista"
                RowSourceType ="Value List"
                RowSource ="MiFunc(1);2;3"
            End
        End
    End
End
`,
      'Modulo.bas': MODULE,
    });
    const fn = named(cg, 'MiFunc', 'function');
    const combo = named(cg, 'ComboLista', 'form-instance-control');
    const comboEdges = [...cg.getIncomingEdges(combo.id), ...cg.getOutgoingEdges(combo.id)];
    expect(comboEdges.filter((e) => e.metadata?.synthesizedBy === 'vba-sql-udf')).toEqual([]);
    expect(comboEdges.filter((e) => e.source === fn.id || e.target === fn.id)).toEqual([]);
    expect(cg.getCallers(fn.id)).toEqual([]);
  });

  it('does not index the CodeBehindReport section of a .report.txt', async () => {
    const cg = await indexProject({
      'Report_RepUdf.report.txt': `Version =20
VersionRequired =20
Begin Report
    Begin
        Begin Section
            Name ="Detalle"
            Begin TextBox
                Name ="TextoRep"
                ControlSource ="Campo"
            End
        End
    End
End
CodeBehindReport
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub Report_Open(Cancel As Integer)
    Me.RecordSource = "SELECT * FROM TbRep"
    Me!TextoRep.ControlSource = "=MiFunc(1)"
End Sub
    RecordSource ="SELECT * FROM TbRep"
    ControlSource ="=MiFunc(1)"
    OnFormat ="=MiFunc(1)"
`,
      'Modulo.bas': MODULE,
    });
    named(cg, 'Report_RepUdf', 'report-layout');
    named(cg, 'TextoRep', 'form-instance-control');
    expect(cg.searchNodes('TbRep').filter((h) => h.node.name === 'TbRep')).toEqual([]);
    const fn = named(cg, 'MiFunc', 'function');
    const fromReport = [...cg.getIncomingEdges(fn.id), ...cg.getOutgoingEdges(fn.id)].filter((e) => {
      const other = cg.getNode(e.source === fn.id ? e.target : e.source);
      return other?.filePath.endsWith('.report.txt');
    });
    expect(fromReport).toEqual([]);
  });

  it('links a public function of the form own .cls', async () => {
    const cg = await indexProject({
      'Form_FormUdf.form.txt': `Version =20
Begin Form
    Begin
        Begin Section
            Name ="Detalle"
            Begin TextBox
                Name ="TextoPropia"
                ControlSource ="=Propia([Campo]) & \\"x\\""
            End
        End
    End
End
`,
      'Form_FormUdf.cls': `VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FormUdf"
Option Compare Database

Public Function Propia(ByVal x As Variant) As String
    Propia = "a"
End Function
`,
    });
    const fn = named(cg, 'Propia', 'function');
    const textbox = named(cg, 'TextoPropia', 'form-instance-control');
    expect(cg.getOutgoingEdges(textbox.id).filter((e) => e.target === fn.id)).toHaveLength(1);
  });

  it('fails closed when the name is defined in two modules', async () => {
    const cg = await indexProject({
      'Form_FormUdf.form.txt': UDF_FORM,
      'Modulo.bas': MODULE,
      'Otro.bas': MODULE.replace('"Modulo"', '"Otro"'),
    });
    const fns = functionsNamed(cg, 'MiFunc');
    expect(fns).toHaveLength(2);
    for (const fn of fns) {
      const formEdges = [...cg.getIncomingEdges(fn.id), ...cg.getOutgoingEdges(fn.id)]
        .filter((e) => ['vba-expression-udf', 'vba-sql-udf'].includes(String(e.metadata?.synthesizedBy)));
      expect(formEdges).toEqual([]);
    }
  });

  it('ignores names in string literals, [Field] brackets and Forms! references', async () => {
    const cg = await indexProject({
      'Form_FormUdf.form.txt': `Version =20
Begin Form
    Begin
        Begin Section
            Name ="Detalle"
            Begin TextBox
                Name ="TextoLiteral"
                ControlSource ="=\\"MiFunc(1)\\" & [MiFunc(2)] & Forms!FormX!MiFunc & Me.MiFunc(3)"
            End
        End
    End
End
`,
      'Modulo.bas': MODULE,
    });
    const fn = named(cg, 'MiFunc', 'function');
    expect(cg.getCallers(fn.id)).toEqual([]);
  });

  it('produces no edge for a built-in-only expression even when no UDF exists', async () => {
    const cg = await indexProject({
      'Form_FormUdf.form.txt': `Version =20
Begin Form
    Begin
        Begin Section
            Name ="Detalle"
            Begin TextBox
                Name ="TextoBuiltin"
                ControlSource ="=IIf(Nz([Campo],0)>0,Format(Date(),\\"yyyy\\"),DLookup(\\"X\\",\\"T\\"))"
                OnClick ="=Nz(Len([Campo]),0)"
            End
        End
    End
End
`,
      'Modulo.bas': MODULE,
    });
    const textbox = named(cg, 'TextoBuiltin', 'form-instance-control');
    const synth = [...cg.getIncomingEdges(textbox.id), ...cg.getOutgoingEdges(textbox.id)]
      .filter((e) => e.kind !== 'contains');
    expect(synth).toEqual([]);
    for (const builtin of ['IIf', 'Nz', 'Format', 'Date', 'DLookup', 'Len']) {
      expect(cg.searchNodes(builtin).filter((h) => h.node.name === builtin)).toEqual([]);
    }
  });

  it('recreates the UDF edges after the module is modified, deleted and restored', async () => {
    const cg = await indexProject({ 'Form_FormUdf.form.txt': UDF_FORM, 'Modulo.bas': MODULE });
    const dir = open[open.length - 1]!.dir;
    const modulePath = path.join(dir, 'Modulo.bas');
    const udfEdges = () => {
      const button = named(cg, 'BotonCalc', 'form-instance-control');
      const textbox = named(cg, 'TextoCalc', 'form-instance-control');
      return [
        ...cg.getIncomingEdges(button.id).filter((e) => e.metadata?.synthesizedBy === 'vba-expression-udf'),
        ...cg.getOutgoingEdges(textbox.id).filter((e) => e.metadata?.synthesizedBy === 'vba-expression-udf'),
      ].length;
    };
    expect(udfEdges()).toBe(4);
    fs.writeFileSync(modulePath, MODULE.replace('MiFunc = 1', "MiFunc = 2 ' changed"));
    await cg.sync();
    expect(udfEdges()).toBe(4);
    fs.rmSync(modulePath);
    await cg.sync();
    expect(udfEdges()).toBe(0);
    fs.writeFileSync(modulePath, MODULE);
    await cg.sync();
    expect(udfEdges()).toBe(4);
  });

  it('keeps the whole-value =Func() handler edge unchanged', async () => {
    const cg = await indexProject({
      'Form_FormUdf.form.txt': `Version =20
Begin Form
    Begin
        Begin Section
            Name ="Detalle"
            Begin CommandButton
                Name ="BotonDirecto"
                OnClick ="=MiFunc(1)"
            End
        End
    End
End
`,
      'Modulo.bas': MODULE,
    });
    const fn = named(cg, 'MiFunc', 'function');
    const button = named(cg, 'BotonDirecto', 'form-instance-control');
    expect(cg.getIncomingEdges(button.id).filter((e) => e.kind !== 'contains')).toEqual([
      expect.objectContaining({
        source: fn.id,
        kind: 'event-handler',
        metadata: expect.objectContaining({ synthesizedBy: 'vba-expression-handler', eventName: 'Click' }),
      }),
    ]);
  });
});
