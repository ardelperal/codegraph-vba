/**
 * Issue #334: member access on VBA objects must produce caller edges.
 *
 *  - G1: a `Property Get` read through `obj.Prop`, `.Prop` inside `With`,
 *        `Me.Prop` or `obj.Prop.Sub`, wherever the read appears.
 *  - G2: member calls resolve to the receiver's class (`Dim x As [New] C`,
 *        `ByRef p As C`, the `With` subject) and never to a different class
 *        that merely shares the member name.
 *  - G3: `Property Let` / `Property Set` writes produce an edge whose
 *        `metadata.access` tells them apart from reads.
 *
 * Every test indexes its own temp project through the real pipeline.
 */
import { describe, it, expect, afterEach } from 'vitest';
import * as fs from 'fs';
import * as path from 'path';
import * as os from 'os';
import { CodeGraph, DatabaseConnection, getDatabasePath } from '../src';
import type { Edge, Node } from '../src/types';

const CLS_HEADER = ['VERSION 1.0 CLASS', 'BEGIN', "  MultiUse = -1  'True", 'END'];

const openProjects: Array<{ cg: CodeGraph; dir: string }> = [];

afterEach(async () => {
  while (openProjects.length > 0) {
    const { cg, dir } = openProjects.pop()!;
    try {
      await cg.close();
    } catch {
      // ignore close errors
    }
    if (fs.existsSync(dir)) fs.rmSync(dir, { recursive: true, force: true });
  }
});

function cls(name: string, body: string[]): string {
  return [...CLS_HEADER, `Attribute VB_Name = "${name}"`, 'Option Explicit', ...body, ''].join('\n');
}

async function buildProject(files: Record<string, string>): Promise<CodeGraph> {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'vba-member-access-'));
  for (const [rel, src] of Object.entries(files)) {
    const full = path.join(dir, rel);
    fs.mkdirSync(path.dirname(full), { recursive: true });
    fs.writeFileSync(full, src);
  }
  const cg = await CodeGraph.init(dir, { index: false });
  openProjects.push({ cg, dir });
  await cg.indexAll();
  return cg;
}

/** The real (non-stub) function node with `qualifiedName`, optionally a given accessor. */
function fn(cg: CodeGraph, qualifiedName: string, accessor?: string): Node {
  const name = qualifiedName.split('.').pop()!;
  const hits = cg
    .searchNodes(name, { languages: ['vba'], kinds: ['function'], limit: 100 })
    .map((r) => r.node)
    .filter(
      (n) =>
        n.qualifiedName === qualifiedName &&
        !(n.metadata as Record<string, unknown> | undefined)?.stub &&
        (accessor === undefined ||
          (n.metadata as Record<string, unknown> | undefined)?.accessor === accessor),
    );
  expect(hits, `node ${qualifiedName}${accessor ? ` (${accessor})` : ''}`).toHaveLength(1);
  return hits[0]!;
}

function callerNames(cg: CodeGraph, target: Node): string[] {
  return [...new Set(cg.getCallers(target.id, 1).map((c) => c.node.name))].sort();
}

function edgesInto(cg: CodeGraph, target: Node): Edge[] {
  return cg.getIncomingEdges(target.id).filter((e) => e.kind === 'calls');
}

const ANEXO = cls('Anexo', [
  'Private m_Nombre As String',
  'Public Property Get IDCalc() As String',
  '    IDCalc = "1"',
  'End Property',
  'Public Property Get Nombre() As String',
  '    Nombre = m_Nombre',
  'End Property',
  'Public Property Let Nombre(ByVal v As String)',
  '    m_Nombre = v',
  'End Property',
  'Public Property Get Hijo() As Otra',
  'End Property',
  'Public Property Set Hijo(ByVal o As Otra)',
  'End Property',
  'Public Function Registrar() As String',
  'End Function',
  'Public Sub Interno()',
  '    Debug.Print Me.IDCalc',
  'End Sub',
]);

const OTRA = cls('Otra', [
  'Public Function Registrar() As String',
  'End Function',
  'Public Property Get IDCalc() As String',
  'End Property',
]);

const OPS = cls('Ops', [
  'Public Sub ConWith(ByRef a As Anexo)',
  '    With a',
  '        Dim s As String',
  '        s = .IDCalc',
  '        .Nombre = s',
  '        .Registrar',
  '    End With',
  'End Sub',
  'Public Sub Explicito()',
  '    Dim a As New Anexo',
  '    If a.IDCalc <> "" Then Debug.Print a.IDCalc',
  'End Sub',
  'Public Sub Comentado()',
  "'    x = a.IDCalc",
  'End Sub',
  'Public Sub EnArgumento(ByVal a As Anexo)',
  '    MsgBox "id: " & a.IDCalc, vbInformation',
  'End Sub',
  'Public Sub EnCadena(ByVal a As Anexo)',
  '    MsgBox "a.IDCalc no es una lectura"',
  'End Sub',
  'Public Sub Escribe(ByVal a As Anexo, ByVal o As Otra)',
  '    a.Nombre = "x"',
  '    Set a.Hijo = o',
  'End Sub',
  'Public Sub Encadenado(ByVal a As Anexo)',
  '    Debug.Print a.Hijo.IDCalc',
  'End Sub',
  'Public Sub LlamaOtra()',
  '    Dim o As Otra',
  '    Set o = New Otra',
  '    o.Registrar',
  'End Sub',
  'Public Sub SinTipo()',
  '    Dim a',
  '    a.Registrar',
  '    With a',
  '        .Registrar',
  '    End With',
  'End Sub',
  'Public Sub WithAnidado(ByVal a As Anexo)',
  '    With a',
  '        With .Hijo',
  '            .Registrar',
  '        End With',
  '        .Registrar',
  '    End With',
  'End Sub',
]);

const FILES = {
  'src/classes/Anexo.cls': ANEXO,
  'src/classes/Otra.cls': OTRA,
  'src/classes/Ops.cls': OPS,
};

describe('VBA member access edges (#334)', () => {
  it('G1: Property Get reads through member access have callers, commented code and strings do not', async () => {
    const cg = await buildProject(FILES);
    const idCalc = fn(cg, 'Anexo.IDCalc');
    expect(callerNames(cg, idCalc)).toEqual(['ConWith', 'EnArgumento', 'Explicito', 'Interno']);
    for (const e of edgesInto(cg, idCalc)) {
      expect((e.metadata as Record<string, unknown>).access).toBe('get');
    }
  });

  it('G1: obj.Prop.Sub reads the first property, not the member of the next segment', async () => {
    const cg = await buildProject(FILES);
    const hijoGet = fn(cg, 'Anexo.Hijo', 'get');
    expect(callerNames(cg, hijoGet)).toContain('Encadenado');
    // `a.Hijo.IDCalc` reads Otra.IDCalc (issue #345 types the hop through
    // `Property Get Hijo() As Otra`): it must not be linked to Anexo.IDCalc.
    expect(callerNames(cg, fn(cg, 'Otra.IDCalc'))).toContain('Encadenado');
    expect(callerNames(cg, fn(cg, 'Anexo.IDCalc'))).not.toContain('Encadenado');
  });

  it('G2: member calls resolve to the receiver class, never to another class sharing the name', async () => {
    const cg = await buildProject(FILES);
    expect(callerNames(cg, fn(cg, 'Anexo.Registrar'))).toEqual(['ConWith', 'WithAnidado']);
    // Issue #345: `.Registrar` inside `With .Hijo` (in `With a`) is Otra's,
    // typed through `Property Get Hijo() As Otra`.
    expect(callerNames(cg, fn(cg, 'Otra.Registrar'))).toEqual(['LlamaOtra', 'WithAnidado']);
  });

  it('G2: an untyped receiver is never joined to a class by name; it stays a failed unresolved reference', async () => {
    const cg = await buildProject(FILES);
    expect(callerNames(cg, fn(cg, 'Anexo.Registrar'))).not.toContain('SinTipo');
    expect(callerNames(cg, fn(cg, 'Otra.Registrar'))).not.toContain('SinTipo');
    const sinTipo = cg
      .searchNodes('SinTipo', { languages: ['vba'], kinds: ['function'] })
      .find((r) => r.node.name === 'SinTipo')!.node;
    // No edge to any Registrar definition...
    const targets = cg
      .getOutgoingEdges(sinTipo.id)
      .map((e) => e.target)
      .filter((t) => t === fn(cg, 'Anexo.Registrar').id || t === fn(cg, 'Otra.Registrar').id);
    expect(targets).toEqual([]);
    // ...and the `With` member stays a failed (name-only) unresolved
    // reference. The statement form `a.Registrar` on a declared Variant is
    // silenced before reference emission (pre-existing primitive gate).
    const db = DatabaseConnection.open(getDatabasePath(openProjects[openProjects.length - 1]!.dir));
    const rows = db
      .getDb()
      .prepare(
        `SELECT reference_name, reference_kind, status FROM unresolved_refs
         WHERE from_node_id = ? ORDER BY line`,
      )
      .all(sinTipo.id) as Array<Record<string, string>>;
    db.close();
    expect(rows).toEqual([
      { reference_name: 'a.Registrar', reference_kind: 'member-with', status: 'failed' },
    ]);
  });

  it('G3: Property Let and Property Set writes get their own access kind', async () => {
    const cg = await buildProject(FILES);
    const nombreLet = fn(cg, 'Anexo.Nombre', 'let');
    expect(callerNames(cg, nombreLet)).toEqual(['ConWith', 'Escribe']);
    for (const e of edgesInto(cg, nombreLet)) {
      expect((e.metadata as Record<string, unknown>).access).toBe('let');
    }
    // A write never lands on the Get accessor.
    expect(callerNames(cg, fn(cg, 'Anexo.Nombre', 'get'))).toEqual([]);

    const hijoSet = fn(cg, 'Anexo.Hijo', 'set');
    expect(callerNames(cg, hijoSet)).toEqual(['Escribe']);
    expect((edgesInto(cg, hijoSet)[0]!.metadata as Record<string, unknown>).access).toBe('set');
  });

  it('G1/G3: `With Me.Field` uses the type of a module-level field', async () => {
    const cg = await buildProject({
      ...FILES,
      'src/classes/AnexoOperaciones.cls': cls('AnexoOperaciones', [
        'Public Anexo As Anexo',
        'Public Function Registrar() As String',
        '    With Me.Anexo',
        '        .Nombre = .IDCalc',
        '    End With',
        'End Function',
      ]),
    });
    const idCalc = fn(cg, 'Anexo.IDCalc');
    expect(callerNames(cg, idCalc)).toContain('Registrar');
    const nombreLet = fn(cg, 'Anexo.Nombre', 'let');
    expect(callerNames(cg, nombreLet)).toContain('Registrar');
  });

  it('member access to a public field or unknown member leaves no stub node behind', async () => {
    const cg = await buildProject({
      'src/classes/Campo.cls': cls('Campo', ['Public Valor As Long']),
      'src/classes/Usa.cls': cls('Usa', [
        'Public Sub Lee(ByVal c As Campo)',
        '    c.Valor = c.Valor + 1',
        'End Sub',
      ]),
    });
    const stubs = cg
      .searchNodes('Valor', { languages: ['vba'], kinds: ['function'], limit: 50 })
      .map((r) => r.node)
      .filter((n) => n.qualifiedName === 'Campo.Valor');
    expect(stubs).toEqual([]);
  });
});

describe('VBA member access edges (#334) — review follow-ups', () => {
  const IDX = cls('Contador', [
    'Public Property Get Idx() As Long', 'End Property',
    'Public Property Let Idx(ByVal v As Long)', 'End Property',
  ]);

  it('a `For` loop counter that is a member access is a let write', async () => {
    const cg = await buildProject({
      'src/classes/Contador.cls': IDX,
      'src/modules/Bucle.bas': [
        'Attribute VB_Name = "Bucle"', 'Option Explicit',
        'Public Sub Explicito(ByVal a As Contador)', '    For a.Idx = 1 To 3', '    Next', 'End Sub',
        'Public Sub ConWith(ByVal a As Contador)', '    With a', '        For .Idx = 1 To 3', '        Next', '    End With', 'End Sub',
        '',
      ].join('\n'),
    });
    expect(callerNames(cg, fn(cg, 'Contador.Idx', 'let'))).toEqual(['ConWith', 'Explicito']);
    expect(callerNames(cg, fn(cg, 'Contador.Idx', 'get'))).toEqual([]);
  });

  it('the column of a member access after a `:` is relative to the line', async () => {
    const line = '    a.Idx = 1: Debug.Print a.Idx';
    const cg = await buildProject({
      'src/classes/Contador.cls': IDX,
      'src/modules/Dos.bas': [
        'Attribute VB_Name = "Dos"', 'Option Explicit',
        'Public Sub Dos(ByVal a As Contador)', line, 'End Sub',
        'Public Sub Cond(ByVal a As Contador)', '    If a.Idx > 0 Then Debug.Print 1', 'End Sub',
        '',
      ].join('\n'),
    });
    const getCols = edgesInto(cg, fn(cg, 'Contador.Idx', 'get')).map((e) => e.column).sort();
    expect(getCols).toEqual([line.lastIndexOf('a.Idx'), '    If a.Idx'.indexOf('a.Idx')].sort());
    expect(edgesInto(cg, fn(cg, 'Contador.Idx', 'let')).map((e) => e.column)).toEqual([4]);
  });

  it('a typed method call used as a statement and as a read on different lines yields one edge row', async () => {
    const cg = await buildProject({
      'src/classes/Otra.cls': OTRA,
      'src/modules/Usa.bas': [
        'Attribute VB_Name = "Usa"', 'Option Explicit',
        'Public Sub DosLineas()', '    Dim o As New Otra', '    Dim x As String',
        '    o.Registrar', '    x = o.Registrar', 'End Sub',
        'Public Sub UnaLinea()', '    Dim o As New Otra', '    Dim x As String',
        '    x = o.Registrar()', 'End Sub',
        '',
      ].join('\n'),
    });
    const registrar = fn(cg, 'Otra.Registrar');
    const rows = edgesInto(cg, registrar);
    const bySource = (name: string) => {
      const src = cg
        .searchNodes(name, { languages: ['vba'], kinds: ['function'] })
        .find((r) => r.node.name === name)!.node;
      return rows.filter((e) => e.source === src.id);
    };
    expect(bySource('DosLineas')).toHaveLength(1);
    const una = bySource('UnaLinea');
    expect(una).toHaveLength(1);
    expect((una[0]!.metadata as Record<string, unknown> | undefined)?.stub).not.toBe(true);
  });
});

describe('VBA member access edges (#334) — statement shapes', () => {
  const VAL = cls('Clase3', [
    'Public Property Get Valor() As String', 'End Property',
    'Public Property Let Valor(ByVal v As String)', 'End Property',
  ]);
  const MOD = ['Attribute VB_Name = "Mod5"', 'Option Explicit',
    'Public Sub Foo(p As String)', 'End Sub',
    'Public Sub Cmp(ByVal a As Clase3)', '    If a.Valor = "1" Then', '    End If', 'End Sub',
    'Public Sub Asg(ByVal a As Clase3)', '    Dim x As String', '    x = a.Valor', 'End Sub',
    'Public Sub Named(ByVal a As Clase3)', '    Foo p:=a.Valor', 'End Sub',
    'Public Sub Cont(ByVal a As Clase3)', '    Dim x As String', '    x = _', '        a.Valor', 'End Sub',
    'Public Sub Brk(ByVal a As Clase3)', '    Debug.Print [a].Valor', 'End Sub',
    'Public Sub Cmt(ByVal a As Clase3)', "    Debug.Print 1 ' a.Valor", 'End Sub',
    'Public Sub MeBas()', '    Debug.Print Me.Valor', 'End Sub',
    'Public Sub NoLeak()', '    Debug.Print a.Valor', 'End Sub',
    'Public Sub IfElse(ByVal a As Clase3, ByVal b As Boolean)', '    If b Then a.Valor = "1" Else a.Valor = "2"', 'End Sub',
    'Public Sub Lbl(ByVal a As Clase3)', 'lbl: a.Valor = "x"', 'End Sub',
    'Public Sub LetKw(ByVal a As Clase3)', '    Let a.Valor = "x"', 'End Sub',
    'Public Sub CaseColon(ByVal a As Clase3)', '    Select Case a.Valor', '        Case "x": a.Valor = "y"', '    End Select', 'End Sub',
    '',
  ].join('\n');

  it('reads in conditions/RHS/named args/continuations are get; writes are let; comments, Me in .bas and undeclared receivers give nothing', async () => {
    const cg = await buildProject({ 'src/classes/Clase3.cls': VAL, 'src/modules/Mod5.bas': MOD });
    expect(callerNames(cg, fn(cg, 'Clase3.Valor', 'get'))).toEqual(['Asg', 'Brk', 'CaseColon', 'Cmp', 'Cont', 'Named']);
    expect(callerNames(cg, fn(cg, 'Clase3.Valor', 'let'))).toEqual(['CaseColon', 'IfElse', 'Lbl', 'LetKw']);
  });
});
