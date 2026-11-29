/**
 * Which edges the whole-graph synthesis passes own (see synthesis-stage.ts).
 * A leaf module (no imports) so both the stage and QueryBuilder can use it.
 */

/**
 * VBA fork: the `synthesizedBy` tags the VBA extractor and VBA resolver passes
 * stamp on edges (`vba-*`, the SQL / ERD table tags). They record provenance,
 * not ownership by the whole-graph synthesis passes (SYNTH_PASSES never emit
 * them), so a synthesis refresh must neither hide nor delete them — doing so
 * wiped every VBA member-access / module-variable / event-handler edge in the
 * project on the first sync that touched a VBA file.
 */
export function vbaForkSynthesizedSql(alias = ''): string {
  const col = `${alias}metadata`;
  const tag = `CASE WHEN json_valid(${col}) THEN json_extract(${col}, '$.synthesizedBy') END`;
  return `(${tag} GLOB 'vba-*' OR ${tag} IN ('sql-query-table', 'access-erd-table'))`;
}

/**
 * An edge the synthesis passes own. `alias` qualifies the column (`'e.'`).
 * The leading term is idx_edges_synthesis_site's own WHERE, kept as a
 * top-level conjunct so the partial index still applies.
 */
export function synthesizedEdgeSql(alias = ''): string {
  const col = `${alias}metadata`;
  return `CASE WHEN json_valid(${col}) THEN json_extract(${col}, '$.synthesizedBy') END IS NOT NULL AND NOT ${vbaForkSynthesizedSql(alias)}`;
}
