/**
 * Guards for the upstream v1.6.5 sync (odd/tasks/upstream-sync-v1.6.5.md, T2).
 *
 * (a) Schema numbering: upstream owns migrations 9-16; the fork's two columns
 *     (`nodes.metadata`, `unresolved_refs.metadata`) moved to 17 and 18. A
 *     fresh database, a database the fork migrated under its OLD numbering
 *     (9 = nodes.metadata, 10 = unresolved_refs.metadata) and an upstream
 *     database at 16 must all end with the union of both schemas.
 * (b) Metadata survives upstream's bulk store path: the VBA routing reads
 *     `nodes.metadata`, `edges.metadata` and `unresolved_refs.metadata`.
 * (c) Kind tables: the fork's VBA kinds are appended after upstream's, so the
 *     native kernel's indexes keep their meaning.
 */
import { describe, it, expect, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { spawnSync } from 'child_process';
import { CodeGraph, DatabaseConnection, getDatabasePath } from '../src';
import { QueryBuilder } from '../src/db/queries';
import { CURRENT_SCHEMA_VERSION, getCurrentVersion, getMigrationHistory, runMigrations } from '../src/db/migrations';
import { NODE_KINDS, EDGE_KINDS } from '../src/types';
import type { SqliteDatabase } from '../src/db/sqlite-adapter';

const tempDirs: string[] = [];
const openGraphs: CodeGraph[] = [];

afterEach(() => {
  while (openGraphs.length > 0) {
    try { openGraphs.pop()!.close(); } catch { /* best effort */ }
  }
  while (tempDirs.length > 0) {
    fs.rmSync(tempDirs.pop()!, { recursive: true, force: true, maxRetries: 3, retryDelay: 100 });
  }
});

function tempDir(prefix: string): string {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), prefix));
  tempDirs.push(dir);
  return dir;
}

function columns(db: SqliteDatabase, table: string): string[] {
  return (db.prepare(`PRAGMA table_info(${table})`).all() as Array<{ name: string }>).map((c) => c.name);
}

function schemaObject(db: SqliteDatabase, type: 'table' | 'index', name: string): { sql: string | null } | undefined {
  return db.prepare('SELECT sql FROM sqlite_master WHERE type = ? AND name = ?').get(type, name) as
    | { sql: string | null }
    | undefined;
}

/** Every structural effect of upstream 9-16 plus the fork's 17/18 columns. */
function expectUnionSchema(db: SqliteDatabase): void {
  expect(columns(db, 'nodes')).toContain('metadata');
  expect(columns(db, 'unresolved_refs')).toEqual(expect.arrayContaining(['metadata', 'name_tail']));
  expect(columns(db, 'files')).toContain('generated');
  expect(schemaObject(db, 'table', 'synthesis_inputs')).toBeDefined();
  for (const index of [
    'idx_files_generated',
    'idx_edges_synthesis_site',
    'idx_unresolved_failed_import_tail',
    'idx_unresolved_failed_import_name',
    'idx_unresolved_failed_module_name',
    'idx_unresolved_failed_module_member',
  ]) {
    expect(schemaObject(db, 'index', index), index).toBeDefined();
  }
  // Upstream 10 widened idx_nodes_kind.
  expect(schemaObject(db, 'index', 'idx_nodes_kind')?.sql ?? '').toMatch(/file_path/);
}

/**
 * Turn a current-schema database into what the fork's v3.0.0 schema.sql
 * created: no `files.generated` (+ its index), the old one-column
 * `idx_nodes_kind`, none of upstream's failed-ref / synthesis indexes, no
 * `synthesis_inputs`, and a version table that stops at the fork's 10.
 * (Derived from the diff between the fork's schema.sql at the
 * `pre-upstream-sync-v1.6.5` tag and the merged one.)
 */
function downgradeToForkV10(db: SqliteDatabase): void {
  db.exec(`
    DROP INDEX IF EXISTS idx_files_generated;
    ALTER TABLE files DROP COLUMN generated;
    DROP INDEX IF EXISTS idx_nodes_kind;
    CREATE INDEX idx_nodes_kind ON nodes(kind);
    DROP INDEX IF EXISTS idx_unresolved_failed_import_tail;
    DROP INDEX IF EXISTS idx_unresolved_failed_import_name;
    DROP INDEX IF EXISTS idx_unresolved_failed_module_name;
    DROP INDEX IF EXISTS idx_unresolved_failed_module_member;
    DROP INDEX IF EXISTS idx_edges_synthesis_site;
    DROP TABLE IF EXISTS synthesis_inputs;
    DELETE FROM schema_versions;
  `);
  db.prepare('INSERT INTO schema_versions (version, applied_at, description) VALUES (?, ?, ?)')
    .run(10, Date.now(), 'Initial schema includes all migrations');
}

function insertVbaNodeWithMetadata(db: SqliteDatabase): void {
  new QueryBuilder(db).insertNode({
    id: 'vba:stub', kind: 'function', name: 'Cliente.Nombre', qualifiedName: 'Cliente.Nombre',
    filePath: 'Ops.cls', language: 'vba', startLine: 3, endLine: 3, startColumn: 0, endColumn: 1,
    metadata: { stub: true, access: 'get' }, updatedAt: 1,
  });
}

describe('schema migrations after the v1.6.5 sync (risk a)', () => {
  it('puts the fork columns at 17 and 18, above upstream 16', () => {
    expect(CURRENT_SCHEMA_VERSION).toBe(18);
  });

  it('a fresh database has the union and records the current version', () => {
    const conn = DatabaseConnection.initialize(path.join(tempDir('cg-sync-fresh-'), 'codegraph.db'));
    try {
      const db = conn.getDb();
      expectUnionSchema(db);
      expect(getCurrentVersion(db)).toBe(CURRENT_SCHEMA_VERSION);
    } finally {
      conn.close();
    }
  });

  it('a database the fork migrated to its old v10 gains every upstream 9-16 effect and keeps its metadata', () => {
    const conn = DatabaseConnection.initialize(path.join(tempDir('cg-sync-fork10-'), 'codegraph.db'));
    try {
      const db = conn.getDb();
      downgradeToForkV10(db);
      insertVbaNodeWithMetadata(db);
      expect(columns(db, 'files')).not.toContain('generated');
      expect(schemaObject(db, 'table', 'synthesis_inputs')).toBeUndefined();
      expect(getCurrentVersion(db)).toBe(10);

      runMigrations(db, 10);

      expectUnionSchema(db);
      expect(getCurrentVersion(db)).toBe(CURRENT_SCHEMA_VERSION);
      expect(getMigrationHistory(db).map((m) => m.version)).toEqual([10, 11, 12, 13, 14, 15, 16, 17, 18]);
      const row = db.prepare('SELECT metadata FROM nodes WHERE id = ?').get('vba:stub') as { metadata: string };
      expect(JSON.parse(row.metadata)).toEqual({ stub: true, access: 'get' });
      // Running the chain again is a no-op (idempotent reconciliation).
      runMigrations(db, 10);
      expect(getCurrentVersion(db)).toBe(CURRENT_SCHEMA_VERSION);
      expectUnionSchema(db);
    } finally {
      conn.close();
    }
  });

  it('a database at the fork\'s old v9 (nodes.metadata only) also ends with the union', () => {
    const conn = DatabaseConnection.initialize(path.join(tempDir('cg-sync-fork9-'), 'codegraph.db'));
    try {
      const db = conn.getDb();
      downgradeToForkV10(db);
      db.exec('ALTER TABLE unresolved_refs DROP COLUMN metadata; DELETE FROM schema_versions;');
      db.prepare('INSERT INTO schema_versions (version, applied_at, description) VALUES (?, ?, ?)')
        .run(9, Date.now(), 'Add nodes.metadata (fork numbering)');

      runMigrations(db, 9);

      expectUnionSchema(db);
      expect(getCurrentVersion(db)).toBe(CURRENT_SCHEMA_VERSION);
    } finally {
      conn.close();
    }
  });

  it('an upstream database at 16 gains the fork columns from 17 and 18', () => {
    const conn = DatabaseConnection.initialize(path.join(tempDir('cg-sync-up16-'), 'codegraph.db'));
    try {
      const db = conn.getDb();
      db.exec('ALTER TABLE nodes DROP COLUMN metadata; ALTER TABLE unresolved_refs DROP COLUMN metadata; DELETE FROM schema_versions;');
      db.prepare('INSERT INTO schema_versions (version, applied_at, description) VALUES (?, ?, ?)')
        .run(16, Date.now(), 'upstream v1.6.5');

      runMigrations(db, 16);

      expectUnionSchema(db);
      expect(getMigrationHistory(db).map((m) => m.version)).toEqual([16, 17, 18]);
    } finally {
      conn.close();
    }
  });

  it('reopening an old fork v10 database through DatabaseConnection.open migrates it', () => {
    const dbPath = path.join(tempDir('cg-sync-reopen-'), 'codegraph.db');
    const created = DatabaseConnection.initialize(dbPath);
    downgradeToForkV10(created.getDb());
    created.close();

    const reopened = DatabaseConnection.open(dbPath);
    try {
      expectUnionSchema(reopened.getDb());
      expect(getCurrentVersion(reopened.getDb())).toBe(CURRENT_SCHEMA_VERSION);
    } finally {
      reopened.close();
    }
  });
});

describe('metadata through the bulk store path (risk b)', () => {
  it('storeFileBundle keeps nodes.metadata, edges.metadata and unresolved_refs.metadata', () => {
    const conn = DatabaseConnection.initialize(path.join(tempDir('cg-sync-bundle-'), 'codegraph.db'));
    try {
      const q = new QueryBuilder(conn.getDb());
      const node = (id: string, name: string, metadata?: Record<string, unknown>) => ({
        id, kind: 'function' as const, name, qualifiedName: name, filePath: 'Ops.cls', language: 'vba' as const,
        startLine: 1, endLine: 2, startColumn: 0, endColumn: 1, updatedAt: 1, ...(metadata ? { metadata } : {}),
      });
      q.storeFileBundle({
        nodes: [node('vba:caller', 'Ejecutar'), node('vba:stub', 'Cliente.Nombre', { stub: true, access: 'get' })],
        edges: [{
          source: 'vba:caller', target: 'vba:stub', kind: 'calls', provenance: 'heuristic', line: 2, column: 4,
          metadata: { synthesizedBy: 'vba-member-access', stub: true, access: 'get' },
        }],
        refs: [{
          fromNodeId: 'vba:caller', referenceName: 'm_Contador', referenceKind: 'property-set', line: 2, column: 4,
          filePath: 'Ops.cls', language: 'vba', metadata: { synthesizedBy: 'vba-module-var', access: 'write' },
        }],
        file: { path: 'Ops.cls', contentHash: 'h', language: 'vba', size: 1, modifiedAt: 1, indexedAt: 1, nodeCount: 2 },
      });

      expect(q.getNodeById('vba:stub')?.metadata).toEqual({ stub: true, access: 'get' });
      const edge = q.getOutgoingEdges('vba:caller').find((e) => e.target === 'vba:stub');
      expect(edge?.metadata).toMatchObject({ synthesizedBy: 'vba-member-access', access: 'get' });
      const refs = q.getUnresolvedReferencesBatchAfter(0, 10);
      expect(refs).toHaveLength(1);
      expect(refs[0]!.metadata).toEqual({ synthesizedBy: 'vba-module-var', access: 'write' });
      expect(refs[0]!.rowId).toBeTypeOf('number');
    } finally {
      conn.close();
    }
  });
});

const CLS_HEADER = ['VERSION 1.0 CLASS', 'BEGIN', "  MultiUse = -1  'True", 'END'];

/** One class with a Property Get and a Sub; one module calling both and using a module variable. */
const VBA_PROJECT: Record<string, string> = {
  'src/classes/Cliente.cls': [
    ...CLS_HEADER,
    'Attribute VB_Name = "Cliente"',
    'Option Explicit',
    'Public Property Get Nombre() As String',
    '    Nombre = "x"',
    'End Property',
    'Public Sub Guardar()',
    'End Sub',
    '',
  ].join('\n'),
  'src/modules/modMain.bas': [
    'Attribute VB_Name = "modMain"',
    'Option Explicit',
    'Private m_Contador As Long',
    'Public Sub Ejecutar()',
    '    Dim c As New Cliente',
    '    c.Guardar',
    '    Debug.Print c.Nombre',
    '    m_Contador = 1',
    'End Sub',
    'Public Function Leer() As Long',
    '    Leer = m_Contador',
    'End Function',
    '',
  ].join('\n'),
};

function writeVbaProject(): string {
  const dir = tempDir('cg-sync-vba-');
  for (const [rel, src] of Object.entries(VBA_PROJECT)) {
    const full = path.join(dir, rel);
    fs.mkdirSync(path.dirname(full), { recursive: true });
    fs.writeFileSync(full, src);
  }
  return dir;
}

interface EdgeRow { kind: string; source_name: string; target_name: string; target_qn: string; metadata: string | null }

function vbaEdges(dbPath: string): EdgeRow[] {
  const conn = DatabaseConnection.open(dbPath);
  try {
    return conn.getDb().prepare(`
      SELECT e.kind AS kind, s.name AS source_name, t.name AS target_name, t.qualified_name AS target_qn, e.metadata AS metadata
      FROM edges e JOIN nodes s ON s.id = e.source JOIN nodes t ON t.id = e.target
      WHERE s.language = 'vba'
    `).all() as unknown as EdgeRow[];
  } finally {
    conn.close();
  }
}

function meta(row: EdgeRow | undefined): Record<string, unknown> {
  return row?.metadata ? JSON.parse(row.metadata) as Record<string, unknown> : {};
}

/** The VBA routing facts the sync must keep, whichever thread resolved them. */
function expectVbaRouting(rows: EdgeRow[]): void {
  // Member call `c.Guardar` lands on the real class method.
  const guardar = rows.find((r) => r.kind === 'calls' && r.source_name === 'Ejecutar' && r.target_qn === 'Cliente.Guardar');
  expect(guardar, 'Ejecutar -> Cliente.Guardar').toBeDefined();
  // Property Get read `c.Nombre` keeps its accessor on the edge.
  const nombre = rows.find((r) => r.kind === 'calls' && r.source_name === 'Ejecutar' && r.target_qn === 'Cliente.Nombre');
  expect(nombre, 'Ejecutar -> Cliente.Nombre').toBeDefined();
  expect(meta(nombre)).toMatchObject({ synthesizedBy: 'vba-member-access', access: 'get' });
  // Module-variable refs travel through unresolved_refs.metadata to the edge.
  const write = rows.find((r) => r.source_name === 'Ejecutar' && r.target_name === 'm_Contador');
  expect(meta(write)).toMatchObject({ synthesizedBy: 'vba-module-var', access: 'write' });
  const read = rows.find((r) => r.source_name === 'Leer' && r.target_name === 'm_Contador');
  expect(meta(read)).toMatchObject({ synthesizedBy: 'vba-module-var', access: 'read' });
}

describe('VBA routing metadata end to end (risks b, e)', () => {
  it('indexAll keeps synthesizedBy/access on VBA edges', async () => {
    const dir = writeVbaProject();
    const cg = await CodeGraph.init(dir, { index: false });
    openGraphs.push(cg);
    await cg.indexAll();
    cg.close();
    openGraphs.pop();
    expectVbaRouting(vbaEdges(getDatabasePath(dir)));
  });

  it('a sync that touches a VBA file keeps them (synthesis refresh must not own VBA provenance tags)', async () => {
    const dir = writeVbaProject();
    const cg = await CodeGraph.init(dir, { index: false });
    openGraphs.push(cg);
    await cg.indexAll();
    const modMain = path.join(dir, 'src/modules/modMain.bas');
    fs.writeFileSync(modMain, VBA_PROJECT['src/modules/modMain.bas']!.replace('Option Explicit', "Option Explicit\n' touched"));
    await cg.sync();
    cg.close();
    openGraphs.pop();
    expectVbaRouting(vbaEdges(getDatabasePath(dir)));
  });

  // The store worker and the resolver pool only exist in the built dist.
  const cli = path.resolve(__dirname, '..', 'dist', 'bin', 'codegraph.js');
  it.runIf(fs.existsSync(cli))('the same facts hold through the store worker and the resolver pool', () => {
    const dir = writeVbaProject();
    const result = spawnSync(process.execPath, [cli, 'init', '-y', dir], {
      cwd: dir,
      encoding: 'utf8',
      env: {
        ...process.env,
        CODEGRAPH_NO_DAEMON: '1',
        CODEGRAPH_NO_UPDATE_CHECK: '1',
        DO_NOT_TRACK: '1',
        CODEGRAPH_PARALLEL_RESOLVE_MIN: '0',
        CODEGRAPH_RESOLVE_WORKERS: '2',
      },
    });
    expect(result.status, result.stderr).toBe(0);
    expectVbaRouting(vbaEdges(getDatabasePath(dir)));
  }, 120_000);
});

describe('kind tables (risk c)', () => {
  it('appends the VBA node kinds after upstream\'s 23, in upstream order', () => {
    expect(NODE_KINDS.slice(0, 23)).toEqual([
      'file', 'module', 'class', 'struct', 'interface', 'trait', 'protocol', 'function', 'method',
      'property', 'field', 'variable', 'constant', 'enum', 'enum_member', 'type_alias', 'namespace',
      'parameter', 'import', 'export', 'route', 'component', 'union',
    ]);
    expect(NODE_KINDS.slice(23)).toEqual([
      'event', 'type', 'type_member', 'declare', 'query', 'form-layout', 'form-instance-control', 'report-layout', 'label',
    ]);
  });

  it('appends the VBA edge kinds after upstream\'s 13, in upstream order', () => {
    expect(EDGE_KINDS.slice(0, 13)).toEqual([
      'contains', 'calls', 'imports', 'exports', 'extends', 'implements', 'references', 'type_of',
      'returns', 'instantiates', 'overrides', 'decorates', 'navigates',
    ]);
    expect(EDGE_KINDS.slice(13)).toEqual([
      'event-handler', 'opens-form', 'opens-report', 'raises-event', 'subscribes-event', 'type-member', 'handles-error',
    ]);
  });
});
