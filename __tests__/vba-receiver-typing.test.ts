/**
 * Issue #345: VBA receiver typing, ported from upstream's VB.NET receiver
 * logic (`src/resolution/vbnet-receivers.ts`): a typed receiver's member is
 * that type's member or nothing of the project's, link by link.
 *
 *  - typed function return values (`Set x = Factory()` across files);
 *  - typed module-level variables and class fields as receivers
 *    (`gObj.Member` from another file, `m_Obj.Member`, `Me.m_Obj.Member`);
 *  - a chain's hop typed by a `Property Get` / `Function` return type or a
 *    public field (`a.Hijo.IDCalc` -> `Otra.IDCalc`), `With` subjects included;
 *  - `For Each`: VBA collections carry no element type, so the loop variable
 *    is typed only by its own declaration (no guess);
 *  - fail closed: an unknown or ambiguous receiver type links nothing.
 *
 * Every test indexes its own temp project through the real pipeline.
 */
import { describe, it, expect, afterEach } from 'vitest';
import * as fs from 'fs';
import * as path from 'path';
import * as os from 'os';
import { CodeGraph } from '../src';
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

function bas(name: string, body: string[]): string {
  return [`Attribute VB_Name = "${name}"`, 'Option Explicit', ...body, ''].join('\n');
}

async function buildProject(files: Record<string, string>): Promise<CodeGraph> {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'vba-receiver-typing-'));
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

/** Distinct caller names of `target`, optionally only callers declared in `file` (a path suffix). */
function callerNames(cg: CodeGraph, target: Node, file?: string): string[] {
  return [
    ...new Set(
      cg
        .getCallers(target.id, 1)
        .filter((c) => file === undefined || c.node.filePath.replace(/\\/g, '/').endsWith(file))
        .map((c) => c.node.name),
    ),
  ].sort();
}

function edgesInto(cg: CodeGraph, target: Node): Edge[] {
  return cg.getIncomingEdges(target.id).filter((e) => e.kind === 'calls');
}

/** Every VBA function node still flagged as a synthetic stub. */
function stubNames(cg: CodeGraph, member: string): string[] {
  return cg
    .searchNodes(member, { languages: ['vba'], kinds: ['function'], limit: 200 })
    .map((r) => r.node)
    .filter((n) => (n.metadata as Record<string, unknown> | undefined)?.stub === true)
    .map((n) => n.qualifiedName)
    .sort();
}

const OTRA = cls('Otra', [
  'Public Function Registrar() As String',
  'End Function',
  'Public Property Get IDCalc() As String',
  'End Property',
  'Public Property Let Nombre(ByVal v As String)',
  'End Property',
]);

const ANEXO = cls('Anexo', [
  'Public Campo As Otra',
  'Private m_Obj As Otra',
  'Public Property Get IDCalc() As String',
  'End Property',
  'Public Function Registrar() As String',
  'End Function',
  'Public Property Get Hijo() As Otra',
  'End Property',
  'Public Property Get Texto() As String',
  'End Property',
  'Public Property Get Generico() As Object',
  'End Property',
  'Public Sub UsaCampoPrivado()',
  '    Debug.Print m_Obj.IDCalc',
  'End Sub',
  'Public Sub UsaMeCampo()',
  '    Debug.Print Me.Campo.IDCalc',
  'End Sub',
  'Public Sub UsaMeHijo()',
  '    Debug.Print Me.Hijo.IDCalc',
  'End Sub',
  'Public Sub UsaHijoSinMe()',
  '    Debug.Print Hijo.IDCalc',
  'End Sub',
]);

describe('VBA receiver typing (#345) — typed function return values', () => {
  const FABRICA = bas('Fabrica', [
    'Public Function NuevaOtra() As Otra',
    'End Function',
    'Public Function NuevoTexto() As String',
    'End Function',
  ]);

  it('`Set x = Factory()` across files types `x` by the factory\'s declared return type', async () => {
    const cg = await buildProject({
      'src/classes/Otra.cls': OTRA,
      'src/classes/Anexo.cls': ANEXO,
      'src/modules/Fabrica.bas': FABRICA,
      'src/modules/Usa.bas': bas('Usa', [
        'Public Sub Bare()',
        '    Dim x As Object',
        '    Set x = NuevaOtra()',
        '    x.Registrar',
        '    Debug.Print x.IDCalc',
        'End Sub',
        'Public Sub Calificada()',
        '    Dim x As Variant',
        '    Set x = Fabrica.NuevaOtra',
        '    x.Nombre = "n"',
        'End Sub',
      ]),
    });
    expect(callerNames(cg, fn(cg, 'Otra.Registrar'), 'Usa.bas')).toEqual(['Bare']);
    expect(callerNames(cg, fn(cg, 'Otra.IDCalc'), 'Usa.bas')).toEqual(['Bare']);
    expect(callerNames(cg, fn(cg, 'Otra.Nombre', 'let'), 'Usa.bas')).toEqual(['Calificada']);
    // The same-named members of another class are never linked.
    expect(callerNames(cg, fn(cg, 'Anexo.Registrar'), 'Usa.bas')).toEqual([]);
    expect(callerNames(cg, fn(cg, 'Anexo.IDCalc'), 'Usa.bas')).toEqual([]);
  });

  it('fails closed: a primitive return, an ambiguous factory or a reassignment links nothing', async () => {
    const cg = await buildProject({
      'src/classes/Otra.cls': OTRA,
      'src/classes/Anexo.cls': ANEXO,
      'src/modules/Fabrica.bas': FABRICA,
      'src/modules/Fabrica2.bas': bas('Fabrica2', ['Public Function Doble() As Otra', 'End Function']),
      'src/modules/Fabrica3.bas': bas('Fabrica3', ['Public Function Doble() As Anexo', 'End Function']),
      'src/modules/Usa.bas': bas('Usa', [
        'Public Sub Primitiva()',
        '    Dim x As Variant',
        '    Set x = NuevoTexto()',
        '    x.Registrar',
        'End Sub',
        'Public Sub Ambigua()',
        '    Dim x As Object',
        '    Set x = Doble()',
        '    x.Registrar',
        'End Sub',
        'Public Sub Reasignada(ByVal y As Object)',
        '    Dim x As Object',
        '    Set x = NuevaOtra()',
        '    Set x = y',
        '    x.Registrar',
        'End Sub',
      ]),
    });
    expect(callerNames(cg, fn(cg, 'Otra.Registrar'), 'Usa.bas')).toEqual([]);
    expect(callerNames(cg, fn(cg, 'Anexo.Registrar'), 'Usa.bas')).toEqual([]);
    expect(stubNames(cg, 'Registrar')).toEqual([]);
  });

  it('PRESERVE: a same-file factory still types its receiver (existing set-call rule)', async () => {
    const cg = await buildProject({
      'src/classes/Otra.cls': OTRA,
      'src/modules/Usa.bas': bas('Usa', [
        'Private Function Local() As Otra',
        'End Function',
        'Public Sub F()',
        '    Dim x As Object',
        '    Set x = Local()',
        '    x.Registrar',
        'End Sub',
      ]),
    });
    expect(callerNames(cg, fn(cg, 'Otra.Registrar'), 'Usa.bas')).toEqual(['F']);
  });
});

describe('VBA receiver typing (#345) — typed module-level variables and class fields', () => {
  const GLOBALES = bas('VariablesGlobales', [
    'Public gOtra As Otra',
    'Public gNueva As New Otra',
    'Public gTexto As String',
    'Private gPrivada As Otra',
  ]);

  it('a Public variable of a standard module types its receiver in every other file', async () => {
    const cg = await buildProject({
      'src/classes/Otra.cls': OTRA,
      'src/classes/Anexo.cls': ANEXO,
      'src/modules/VariablesGlobales.bas': GLOBALES,
      'src/modules/Usa.bas': bas('Usa', [
        'Public Sub Lee()',
        '    Debug.Print gOtra.IDCalc',
        'End Sub',
        'Public Sub Llama()',
        '    gNueva.Registrar',
        '    Call gOtra.Registrar()',
        'End Sub',
        'Public Sub Escribe()',
        '    gOtra.Nombre = "x"',
        'End Sub',
      ]),
    });
    expect(callerNames(cg, fn(cg, 'Otra.IDCalc'), 'Usa.bas')).toEqual(['Lee']);
    expect(callerNames(cg, fn(cg, 'Otra.Registrar'), 'Usa.bas')).toEqual(['Llama']);
    expect(callerNames(cg, fn(cg, 'Otra.Nombre', 'let'), 'Usa.bas')).toEqual(['Escribe']);
    expect(callerNames(cg, fn(cg, 'Anexo.IDCalc'), 'Usa.bas')).not.toContain('Lee');
    const llama = edgesInto(cg, fn(cg, 'Otra.Registrar'));
    expect(llama).toHaveLength(1);
    expect((llama[0]!.metadata as Record<string, unknown>).stub).toBe(false);
  });

  it('fails closed: a private, primitive, shadowed, ambiguous or class-field name types nothing', async () => {
    const cg = await buildProject({
      'src/classes/Otra.cls': OTRA,
      'src/classes/Anexo.cls': ANEXO,
      'src/modules/VariablesGlobales.bas': GLOBALES,
      'src/modules/Dup1.bas': bas('Dup1', ['Public gDoble As Otra']),
      'src/modules/Dup2.bas': bas('Dup2', ['Public gDoble As Anexo']),
      'src/modules/Usa.bas': bas('Usa', [
        'Public Sub Privada()',
        '    Debug.Print gPrivada.IDCalc',
        'End Sub',
        'Public Sub Primitiva()',
        '    Debug.Print gTexto.IDCalc',
        'End Sub',
        'Public Sub Sombra(gOtra)',
        '    Debug.Print gOtra.IDCalc',
        'End Sub',
        'Public Sub Ambigua()',
        '    Debug.Print gDoble.IDCalc',
        '    gDoble.Registrar',
        'End Sub',
        'Public Sub CampoDeClase()',
        '    Debug.Print Campo.IDCalc',
        'End Sub',
      ]),
    });
    expect(callerNames(cg, fn(cg, 'Otra.IDCalc'), 'Usa.bas')).toEqual([]);
    expect(callerNames(cg, fn(cg, 'Anexo.IDCalc'), 'Usa.bas')).toEqual([]);
    expect(callerNames(cg, fn(cg, 'Otra.Registrar'), 'Usa.bas')).toEqual([]);
    expect(callerNames(cg, fn(cg, 'Anexo.Registrar'), 'Usa.bas')).toEqual([]);
    // Member reads on names that type nothing leave no stub behind.
    expect(stubNames(cg, 'IDCalc')).toEqual([]);
  });

  it('fails closed without `Option Explicit`: an undeclared name may be an implicit local', async () => {
    const cg = await buildProject({
      'src/classes/Otra.cls': OTRA,
      'src/modules/VariablesGlobales.bas': GLOBALES,
      'src/modules/Usa.bas': ['Attribute VB_Name = "Usa"', 'Public Sub Lee()', '    Debug.Print gOtra.IDCalc', '    gOtra.Registrar', 'End Sub', ''].join('\n'),
    });
    expect(callerNames(cg, fn(cg, 'Otra.IDCalc'), 'Usa.bas')).toEqual([]);
    expect(callerNames(cg, fn(cg, 'Otra.Registrar'), 'Usa.bas')).toEqual([]);
  });

  it('`m_Obj.Member` and `Me.m_Obj.Member` use the field\'s declared type', async () => {
    const cg = await buildProject({ 'src/classes/Otra.cls': OTRA, 'src/classes/Anexo.cls': ANEXO });
    const callers = callerNames(cg, fn(cg, 'Otra.IDCalc'));
    expect(callers).toContain('UsaCampoPrivado');
    expect(callers).toContain('UsaMeCampo');
    expect(callerNames(cg, fn(cg, 'Anexo.IDCalc'))).toEqual([]);
  });
});

describe('VBA receiver typing (#345) — chain hops', () => {
  const OPS = bas('Ops', [
    'Public Sub Encadenado(ByVal a As Anexo)',
    '    Debug.Print a.Hijo.IDCalc',
    'End Sub',
    'Public Sub PorCampo(ByVal a As Anexo)',
    '    a.Campo.Registrar',
    'End Sub',
    'Public Sub EscribeCadena(ByVal a As Anexo)',
    '    a.Hijo.Nombre = "x"',
    'End Sub',
    'Public Sub ConWith(ByVal a As Anexo)',
    '    With a.Hijo',
    '        Debug.Print .IDCalc',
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
    'Public Sub SinTipo(ByVal a As Anexo)',
    '    Debug.Print a.Texto.IDCalc',
    '    Debug.Print a.Generico.IDCalc',
    '    Debug.Print a.NoExiste.IDCalc',
    'End Sub',
    'Public Sub Variante(ByVal v As Variant)',
    '    Debug.Print v.Hijo.IDCalc',
    'End Sub',
  ]);

  it('a hop through a Property Get or a public field types the next member', async () => {
    const cg = await buildProject({
      'src/classes/Otra.cls': OTRA,
      'src/classes/Anexo.cls': ANEXO,
      'src/modules/Ops.bas': OPS,
    });
    expect(callerNames(cg, fn(cg, 'Otra.IDCalc'))).toEqual(
      ['ConWith', 'Encadenado', 'UsaHijoSinMe', 'UsaMeCampo', 'UsaMeHijo', 'UsaCampoPrivado'].sort(),
    );
    expect(callerNames(cg, fn(cg, 'Otra.Registrar'))).toEqual(['PorCampo', 'WithAnidado']);
    expect(callerNames(cg, fn(cg, 'Otra.Nombre', 'let'))).toEqual(['EscribeCadena']);
    // The first hop keeps its own get edge.
    expect(callerNames(cg, fn(cg, 'Anexo.Hijo'))).toEqual(
      ['ConWith', 'Encadenado', 'EscribeCadena', 'UsaHijoSinMe', 'UsaMeHijo', 'WithAnidado'].sort(),
    );
    const viaHop = edgesInto(cg, fn(cg, 'Otra.IDCalc')).find(
      (e) => (e.metadata as Record<string, unknown>).receiverType === 'Anexo',
    )!;
    expect((viaHop.metadata as Record<string, unknown>).access).toBe('get');
    expect((viaHop.metadata as Record<string, unknown>).receiverChain).toEqual(['Hijo']);
    expect((viaHop.metadata as Record<string, unknown>).resolvedReceiverType).toBe('Otra');
  });

  it('fails closed: a primitive, Object, unknown or untyped hop links nothing to a same-named member', async () => {
    const cg = await buildProject({
      'src/classes/Otra.cls': OTRA,
      'src/classes/Anexo.cls': ANEXO,
      'src/modules/Ops.bas': OPS,
    });
    expect(callerNames(cg, fn(cg, 'Otra.IDCalc'))).not.toContain('SinTipo');
    expect(callerNames(cg, fn(cg, 'Anexo.IDCalc'))).toEqual([]);
    expect(callerNames(cg, fn(cg, 'Otra.IDCalc'))).not.toContain('Variante');
    expect(callerNames(cg, fn(cg, 'Anexo.Registrar'))).toEqual(['WithAnidado']);
    expect(stubNames(cg, 'IDCalc')).toEqual([]);
  });

  it('a hop whose member is declared by two same-named classes stays unresolved', async () => {
    const cg = await buildProject({
      'src/classes/Otra.cls': OTRA,
      'src/classes/Otra2.cls': cls('Otra', ['Public Property Get IDCalc() As String', 'End Property']),
      'src/classes/Anexo.cls': ANEXO,
      'src/modules/Ops.bas': OPS,
    });
    const otras = cg
      .searchNodes('IDCalc', { languages: ['vba'], kinds: ['function'], limit: 50 })
      .map((r) => r.node)
      .filter((n) => n.qualifiedName === 'Otra.IDCalc' && !(n.metadata as Record<string, unknown>)?.stub);
    expect(otras).toHaveLength(2);
    for (const o of otras) expect(callerNames(cg, o)).not.toContain('Encadenado');
  });
});

describe('VBA receiver typing (#345) — For Each', () => {
  it('a loop variable is typed only by its own declaration, never guessed from the collection', async () => {
    const cg = await buildProject({
      'src/classes/Otra.cls': OTRA,
      'src/classes/Anexo.cls': ANEXO,
      'src/modules/Bucle.bas': bas('Bucle', [
        'Public Sub Tipada(ByVal col As Collection)',
        '    Dim x As Otra',
        '    For Each x In col',
        '        x.Registrar',
        '    Next',
        'End Sub',
        'Public Sub SinTipo(ByVal col As Collection)',
        '    Dim x As Variant',
        '    For Each x In col',
        '        x.Registrar',
        '        Debug.Print x.IDCalc',
        '    Next',
        'End Sub',
      ]),
    });
    expect(callerNames(cg, fn(cg, 'Otra.Registrar'))).toEqual(['Tipada']);
    expect(callerNames(cg, fn(cg, 'Anexo.Registrar'))).toEqual([]);
    expect(callerNames(cg, fn(cg, 'Otra.IDCalc'))).not.toContain('SinTipo');
    expect(callerNames(cg, fn(cg, 'Anexo.IDCalc'))).toEqual([]);
  });
});
