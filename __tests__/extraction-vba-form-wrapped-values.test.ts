/**
 * Issue #335 G1 — SaveAsText wraps long `.form.txt` property values in
 * quoted continuation chunks on the following lines. Every chunk must be
 * joined to its property value (plain concatenation, no separator) and the
 * SaveAsText escapes (`\015\012`, `\"`, any `\ooo`) decoded before any
 * downstream scan. Fixtures go through the real index pipeline.
 */
import { afterEach, describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { CodeGraph } from '../src';

const open: Array<{ cg: CodeGraph; dir: string }> = [];

afterEach(async () => {
  while (open.length) {
    const { cg, dir } = open.pop()!;
    await cg.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

async function indexProject(files: Record<string, string>): Promise<CodeGraph> {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'vba-form-wrapped-'));
  for (const [name, content] of Object.entries(files)) {
    fs.writeFileSync(path.join(dir, name), content);
  }
  const cg = await CodeGraph.init(dir, { index: false });
  open.push({ cg, dir });
  await cg.indexAll();
  return cg;
}

function control(cg: CodeGraph, name: string) {
  const hit = cg
    .searchNodes(name, { kinds: ['form-instance-control'], languages: ['vba'] })
    .find((h) => h.node.name === name);
  expect(hit, `control ${name}`).toBeDefined();
  return hit!.node;
}

/** Table names the control reads through a RowSource binding, with edge lines. */
function rowSourceTables(cg: CodeGraph, controlName: string): Map<string, number | undefined> {
  const out = new Map<string, number | undefined>();
  for (const { node, edge } of cg.getCallees(control(cg, controlName).id)) {
    if (edge.kind === 'references' && edge.metadata?.synthesizedBy === 'vba-row-source') {
      out.set(node.name, edge.line);
    }
  }
  return out;
}

/** Callers of a table node (by name) that come from `.form.txt` files. */
function formCallersOf(cg: CodeGraph, table: string): string[] {
  const names: string[] = [];
  for (const hit of cg.searchNodes(table, { languages: ['vba'] })) {
    if (hit.node.name !== table) continue;
    for (const { node } of cg.getCallers(hit.node.id)) {
      if (node.filePath.endsWith('.form.txt')) names.push(node.name);
    }
  }
  return names;
}

// Fixture 1 (issue #335): RowSource wrapped in 4 chunks. `TbExpedientes` is
// split across the chunk-1/2 boundary (`TbExped` + `ientes`), `TbAplicaciones`
// only appears in chunk 2 and `TbProyectos` only in chunk 3.
const WRAPPED_FORM = `Version =20
VersionRequired =20
Begin Form
    RecordSourceQualifier ="dbo"
    Begin
        Begin Section
            Name ="Detalle"
            Begin ComboBox
                Name ="ComboExpediente"
                RowSourceType ="Table/Query"
                RowSource ="SELECT TbExpedientes.Expediente, TbExpedientes.TITULOEXP FROM TbExped"
                    "ientes INNER JOIN TbAplicaciones ON TbExpedientes.IdApp = TbAplicaciones.IdA"
                    "pp INNER JOIN TbProyectos ON TbExpedientes.IdExpediente = TbProyectos.IDExpe"
                    "diente ORDER BY TbExpedientes.Expediente; "
                ColumnCount =2
            End
            Begin ListBox
                Name ="ListaDetalle"
                RowSourceType ="Table/Query"
                RowSource ="SELECT TbFacturasDetalle.Id FROM TbFacturasDetalle; "
            End
        End
    End
End
`;

// Fixture 3 (issue #335): the same SQL with `\\015\\012` (CRLF) escapes in
// place of the separating spaces.
const ESCAPED_FORM = `Version =20
Begin Form
    Begin
        Begin Section
            Name ="Detalle"
            Begin ComboBox
                Name ="ComboEscapado"
                RowSourceType ="Table/Query"
                RowSource ="SELECT TbExpedientes.Expediente, TbExpedientes.TITULOEXP\\015\\012FROM TbExped"
                    "ientes\\015\\012INNER JOIN TbAplicaciones ON TbExpedientes.IdApp = TbAplicaciones.IdA"
                    "pp\\015\\012INNER JOIN TbProyectos ON TbExpedientes.IdExpediente = TbProyectos.IDExpe"
                    "diente\\015\\012ORDER BY TbExpedientes.Expediente;\\015\\012"
            End
        End
    End
End
`;

describe('issue #335 G1: wrapped .form.txt property values', () => {
  it('joins all RowSource chunks so split and later-chunk tables get an edge from the control', async () => {
    const cg = await indexProject({ 'Form_FormBusqueda.form.txt': WRAPPED_FORM });
    const tables = rowSourceTables(cg, 'ComboExpediente');
    expect([...tables.keys()].sort()).toEqual(['TbAplicaciones', 'TbExpedientes', 'TbProyectos']);
    // No phantom table from the truncated first chunk.
    expect(tables.has('TbExped')).toBe(false);
    // The edge line stays on the property's first line (`RowSource =` at :11).
    for (const line of tables.values()) expect(line).toBe(11);
    expect(formCallersOf(cg, 'TbProyectos')).toContain('ComboExpediente');
    expect(formCallersOf(cg, 'TbExpedientes')).toContain('ComboExpediente');
  });

  it('keeps the edge of a short single-line RowSource (control case)', async () => {
    const cg = await indexProject({ 'Form_FormBusqueda.form.txt': WRAPPED_FORM });
    const tables = rowSourceTables(cg, 'ListaDetalle');
    expect([...tables.entries()]).toEqual([['TbFacturasDetalle', 20]]);
  });

  it('decodes \\015\\012 escapes so the same SQL gives identical edges', async () => {
    const cg = await indexProject({ 'Form_FormEscapado.form.txt': ESCAPED_FORM });
    const tables = rowSourceTables(cg, 'ComboEscapado');
    expect([...tables.keys()].sort()).toEqual(['TbAplicaciones', 'TbExpedientes', 'TbProyectos']);
  });

  it('decodes \\" escapes and joins chunks of every property (ControlSource)', async () => {
    const cg = await indexProject({
      'Form_FormTotales.form.txt': `Version =20
Begin Form
    RecordSource ="TbFacturas"
    Begin
        Begin Section
            Name ="Detalle"
            Begin TextBox
                Name ="TextoTotal"
                ControlSource ="=\\"Total: \\" & [Importe] & \\" (\\" & [Mon"
                    "eda] & \\")\\""
            End
            Begin ComboBox
                Name ="ComboFiltro"
                RowSourceType ="Table/Query"
                RowSource ="SELECT TbClientes.Id FROM TbClientes WHERE TbClientes.Tipo = \\"A\\" "
                    "ORDER BY TbClientes.Id;"
            End
        End
    End
End
`,
    });
    const textbox = control(cg, 'TextoTotal');
    expect(textbox.metadata?.controlSource).toBe('="Total: " & [Importe] & " (" & [Moneda] & ")"');
    expect([...rowSourceTables(cg, 'ComboFiltro').keys()]).toEqual(['TbClientes']);
  });

  it('decodes an escaped backslash before octal escapes (a path is not mangled)', async () => {
    const cg = await indexProject({
      'Form_FormRuta.form.txt': `Version =20
Begin Form
    Begin
        Begin Section
            Name ="Detalle"
            Begin TextBox
                Name ="TextoRuta"
                ControlSource ="=\\"C:\\\\100Datos\\\\\\015x\\""
            End
        End
    End
End
`,
    });
    // `\\100` is an escaped backslash followed by the digits 100, never the
    // octal escape `\100` ("@"); `\015` after it is still a CR.
    expect(control(cg, 'TextoRuta').metadata?.controlSource).toBe('="C:\\100Datos\\\rx"');
  });

  it('keeps [Event Procedure] wiring to the .cls handler unchanged', async () => {
    const cg = await indexProject({
      'Form_FormEventos.form.txt': `Version =20
Begin Form
    Begin
        Begin Section
            Name ="Detalle"
            Begin CommandButton
                Name ="BotonBuscar"
                Caption ="Buscar expedientes por c"
                    "\\363digo"
                OnClick ="[Event Procedure]"
            End
        End
    End
End
`,
      'Form_FormEventos.cls': `VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FormEventos"
Option Compare Database

Private Sub BotonBuscar_Click()
    MsgBox "x"
End Sub
`,
    });
    const button = control(cg, 'BotonBuscar');
    const handlers = cg
      .getIncomingEdges(button.id)
      .filter((edge) => edge.kind === 'event-handler');
    expect(handlers).toHaveLength(1);
    const handler = cg
      .searchNodes('BotonBuscar_Click', { languages: ['vba'] })
      .find((h) => h.node.name === 'BotonBuscar_Click')?.node;
    expect(handler?.filePath.endsWith('.cls')).toBe(true);
    expect(handlers[0]!.source).toBe(handler!.id);
  });

  it('does not index CodeBehindForm code from the .form.txt (only the .cls node)', async () => {
    const cg = await indexProject({
      'Form_FormFoo.form.txt': `Version =20
Begin Form
    Begin
        Begin Section
            Name ="Detalle"
            Begin TextBox
                Name ="TextoFoo"
                RowSource ="SELECT TbFoo.Id FROM TbF"
                    "oo;"
            End
        End
    End
End
CodeBehindForm
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Public Function Foo() As Long
    Foo = 1
End Function
`,
      'Form_FormFoo.cls': `VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FormFoo"
Option Compare Database

Public Function Foo() As Long
    Foo = 1
End Function
`,
    });
    const hits = cg
      .searchNodes('Foo', { languages: ['vba'] })
      .filter((h) => h.node.name === 'Foo');
    expect(hits.map((h) => path.basename(h.node.filePath))).toEqual(['Form_FormFoo.cls']);
    expect([...rowSourceTables(cg, 'TextoFoo').keys()]).toEqual(['TbFoo']);
  });
});
