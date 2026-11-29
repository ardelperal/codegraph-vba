/**
 * Upstream sync v1.6.5 (#331): a database written by fork v3.0.0 uses the
 * fork's old migration numbering (9 = nodes.metadata, 10 =
 * unresolved_refs.metadata) where upstream uses 9/10 for other changes.
 * Opening it with the merged code must reach the current schema with every
 * upstream 9/10 effect, keep the fork metadata, and be idempotent.
 */
import { describe, it, expect, afterEach } from 'vitest';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { DatabaseSync } from 'node:sqlite';
import { CodeGraph } from '../src';

const dirs: string[] = [];
afterEach(() => {
  for (const d of dirs.splice(0)) fs.rmSync(d, { recursive: true, force: true });
});

const cols = (db: DatabaseSync, table: string): string[] =>
  (db.prepare(`PRAGMA table_info(${table})`).all() as Array<{ name: string }>).map((c) => c.name);

const schema = (db: DatabaseSync): string =>
  JSON.stringify(db.prepare('SELECT type, name, sql FROM sqlite_master ORDER BY name').all());

describe('fork v3.0.0 database (old 9/10 numbering) opened by the merged code', () => {
  it('reaches the current schema with upstream 9/10 effects, keeps metadata, and is idempotent', () => {
    const root = fs.mkdtempSync(path.join(os.tmpdir(), 'cg-forkmig-'));
    dirs.push(root);
    fs.mkdirSync(path.join(root, 'src'));
    fs.writeFileSync(
      path.join(root, 'src', 'M.bas'),
      'Attribute VB_Name = "M"\r\nPublic Sub A()\r\n  B\r\nEnd Sub\r\nPublic Sub B()\r\nEnd Sub\r\n',
    );
    CodeGraph.initSync(root).close();
    const file = path.join(root, '.codegraph', 'codegraph.db');

    // Rewind the database to what fork v3.0.0 wrote: no upstream 9/10
    // effects, fork metadata present, schema version 10 (fork numbering).
    let db = new DatabaseSync(file);
    db.exec(`
      DROP INDEX IF EXISTS idx_files_generated;
      ALTER TABLE files DROP COLUMN generated;
      DROP TABLE synthesis_inputs;
      INSERT OR REPLACE INTO nodes(id, kind, name, qualified_name, file_path, language,
        start_line, end_line, start_column, end_column, metadata, updated_at)
        VALUES('probe', 'function', 'P', 'P', 'src/M.bas', 'vba', 1, 1, 0, 0, '{"k":1}', 0);
      DELETE FROM schema_versions;
      INSERT INTO schema_versions(version, applied_at, description)
        VALUES (1, 0, 'initial'), (10, 0, 'fork unresolved_refs.metadata');
    `);
    db.close();

    CodeGraph.openSync(root).close();

    db = new DatabaseSync(file);
    expect((db.prepare('SELECT MAX(version) AS v FROM schema_versions').get() as { v: number }).v).toBe(18);
    expect(cols(db, 'files')).toContain('generated');
    expect(cols(db, 'nodes')).toContain('metadata');
    expect(cols(db, 'unresolved_refs')).toContain('metadata');
    expect(db.prepare("SELECT 1 FROM sqlite_master WHERE name = 'synthesis_inputs'").get()).toBeTruthy();
    expect((db.prepare("SELECT metadata FROM nodes WHERE id = 'probe'").get() as { metadata: string }).metadata).toBe(
      '{"k":1}',
    );
    const snapshot = schema(db);
    db.close();

    CodeGraph.openSync(root).close();
    db = new DatabaseSync(file);
    expect(schema(db)).toBe(snapshot);
    db.close();
  });
});
