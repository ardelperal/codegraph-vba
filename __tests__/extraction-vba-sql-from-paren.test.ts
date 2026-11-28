/**
 * Issue #335 G2 — a table right after `FROM (` / `JOIN (` must get an edge on
 * every SQL path that delegates to the shared `scanSqlTables` scanner.
 *
 * Access writes nested joins as `FROM ((A INNER JOIN B ON …) INNER JOIN C ON …)`,
 * so the first table of almost every multi-join query sits after one or more
 * `(`. These tests drive the real index pipeline (temp project + CodeGraph
 * index) and assert an edge to A, B and C on:
 *   - SQL inside a VBA string literal (`CurrentDb.OpenRecordset("…")` in a .bas);
 *   - a Dysflow saved query (`queries/<Name>.sql` + sibling `queries.json`).
 *
 * The `.form.txt` RowSource/RecordSource path uses the same scanner and is
 * covered by the form tests of issue #335 G1.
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
      cg.close();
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
      cg.close();
    }
  }, 60_000);
});
