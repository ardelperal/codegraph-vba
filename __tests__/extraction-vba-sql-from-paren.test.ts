/**
 * Issue #335 G2 — a table right after `FROM (` / `JOIN (` must get an edge on
 * every SQL path that delegates to the shared `scanSqlTables` scanner.
 *
 * Access writes nested joins as `FROM ((A INNER JOIN B ON …) INNER JOIN C ON …)`,
 * so the first table of almost every multi-join query sits after one or more
 * `(`. These tests drive the real index pipeline (temp project + CodeGraph
 * index) and assert an edge to A, B and C on all three SQL paths:
 *   - SQL inside a VBA string literal (`CurrentDb.OpenRecordset("…")` in a .bas);
 *   - a Dysflow saved query (`queries/<Name>.sql` + sibling `queries.json`);
 *   - a `.form.txt` control RowSource (wrapped over quoted chunks) and the
 *     form RecordSource.
 */
import { describe, it, expect, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { CodeGraph } from '../src';

const NESTED_JOIN_SQL =
  'SELECT * FROM ((TbA INNER JOIN TbB ON TbA.x = TbB.x) INNER JOIN TbC ON TbB.y = TbC.y)';

let tmpDir = '';

afterEach(() => {
  if (tmpDir && fs.existsSync(tmpDir)) {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
  tmpDir = '';
});

/**
 * Names of the tables that `references` edges tagged `synthesizedBy` point at,
 * where the edge source lives in `sourceFile` (the module or procedure that
 * holds the SQL, or the saved query node).
 */
function referencedTables(cg: CodeGraph, sourceFile: string, synthesizedBy: string): string[] {
  const names = new Set<string>();
  for (const table of cg.getNodesByKind('class')) {
    for (const e of cg.getIncomingEdges(table.id)) {
      if (e.kind !== 'references') continue;
      if ((e.metadata as Record<string, unknown> | undefined)?.synthesizedBy !== synthesizedBy) continue;
      const src = cg.getNode(e.source);
      if (src && path.basename(src.filePath) === sourceFile) names.add(table.name);
    }
  }
  return [...names].sort();
}

describe('issue #335 G2 — `FROM ((A …) …)` tables reach the graph end to end', () => {
  it('SQL in a VBA string literal: the module references A, B and C', async () => {
    tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'cg-vba-from-paren-'));
    fs.writeFileSync(
      path.join(tmpDir, 'modDatos.bas'),
      [
        'Attribute VB_Name = "modDatos"',
        'Option Explicit',
        '',
        'Public Sub Cargar()',
        '    Dim rs As Object',
        `    Set rs = CurrentDb.OpenRecordset("${NESTED_JOIN_SQL}")`,
        'End Sub',
        '',
      ].join('\r\n'),
    );

    const cg = CodeGraph.initSync(tmpDir);
    try {
      await cg.indexAll();
      expect(referencedTables(cg, 'modDatos.bas', 'vba-sql-table')).toEqual([
        'TbA',
        'TbB',
        'TbC',
      ]);
    } finally {
      await cg.close();
    }
  }, 60_000);

  it('saved query (.sql + queries.json): the query node references A, B and C', async () => {
    tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'cg-sql-from-paren-'));
    const queriesDir = path.join(tmpDir, 'queries');
    fs.mkdirSync(queriesDir, { recursive: true });
    fs.writeFileSync(
      path.join(queriesDir, 'ConsultaAnidada.sql'),
      `${NESTED_JOIN_SQL};\n`,
    );
    fs.writeFileSync(
      path.join(queriesDir, 'queries.json'),
      '[{ "name": "ConsultaAnidada", "file": "queries/ConsultaAnidada.sql" }]\n',
    );

    const cg = CodeGraph.initSync(tmpDir);
    try {
      await cg.indexAll();
      const query = cg
        .getNodesByKind('query')
        .find((n) => n.name === 'ConsultaAnidada');
      expect(query).toBeDefined();
      const targets = cg
        .getOutgoingEdges(query!.id)
        .filter((e) => e.kind === 'references')
        .map((e) => cg.getNode(e.target)?.name)
        .sort();
      expect(targets).toEqual(['TbA', 'TbB', 'TbC']);
      expect(referencedTables(cg, 'ConsultaAnidada.sql', 'sql-query-table')).toEqual([
        'TbA',
        'TbB',
        'TbC',
      ]);
    } finally {
      await cg.close();
    }
  }, 60_000);

  it('.form.txt: a wrapped RowSource and the RecordSource reference every table after `(`', async () => {
    tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'cg-form-from-paren-'));
    // The RowSource is wrapped over 3 quoted chunks and `TbNP` is split across
    // the chunk-1/2 boundary (`TbN` + `P`), the consumer's real shape.
    fs.writeFileSync(
      path.join(tmpDir, 'Form_FormParen.form.txt'),
      [
        'Version =20',
        'VersionRequired =20',
        'Begin Form',
        `    RecordSource ="${NESTED_JOIN_SQL}"`,
        '    Begin',
        '        Begin Section',
        '            Name ="Detalle"',
        '            Begin ComboBox',
        '                Name ="ComboParen"',
        '                RowSourceType ="Table/Query"',
        '                RowSource ="SELECT TbP.Id FROM (TbFP INNER JOIN TbN"',
        '                    "P ON TbFP.N = TbNP.N) INNER JOIN TbP ON TbN"',
        '                    "P.C = TbP.C;"',
        '            End',
        '        End',
        '    End',
        'End',
        '',
      ].join('\r\n'),
    );

    const cg = CodeGraph.initSync(tmpDir);
    try {
      await cg.indexAll();
      const tablesFrom = (name: string, kind: 'form-instance-control' | 'form-layout', by: string) => {
        const node = cg.getNodesByKind(kind).find((n) => n.name === name);
        expect(node, `${kind} ${name}`).toBeDefined();
        return cg
          .getOutgoingEdges(node!.id)
          .filter((e) => e.kind === 'references' && e.metadata?.synthesizedBy === by)
          .map((e) => cg.getNode(e.target)?.name)
          .sort();
      };
      expect(tablesFrom('ComboParen', 'form-instance-control', 'vba-row-source')).toEqual([
        'TbFP',
        'TbNP',
        'TbP',
      ]);
      expect(tablesFrom('Form_FormParen', 'form-layout', 'vba-record-source')).toEqual([
        'TbA',
        'TbB',
        'TbC',
      ]);
    } finally {
      await cg.close();
    }
  }, 60_000);
});
