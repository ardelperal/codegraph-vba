/**
 * Project-scoped configuration: a committed `codegraph.json` at the project
 * root that a team shares through version control.
 *
 * Today it carries one thing — `extensions`, an opt-in map from a custom file
 * extension to one of CodeGraph's supported languages. The built-in
 * extension → language table (`EXTENSION_MAP` in `extraction/grammars.ts`) is
 * otherwise hardcoded, so a codebase that uses a non-standard extension for a
 * supported language (e.g. `.dota_lua` for Lua) sees those files silently
 * skipped. This lets the project map them once, in a version-controlled file:
 *
 *   {
 *     "extensions": {
 *       ".dota_lua": "lua",
 *       ".tpl": "php"
 *     }
 *   }
 *
 * User mappings merge on TOP of the built-ins and win on conflict, so a project
 * can also re-point a built-in extension (e.g. force `.h` → `cpp`). Absent or
 * malformed config is the zero-config default — no overrides, no error. Invalid
 * individual entries are warned-and-skipped (never fatal): an unparseable
 * project file must not break indexing.
 */
import * as fs from 'fs';
import * as path from 'path';
import { Language } from './types';
import { isLanguageSupported } from './extraction/grammars';
import { ERROR_CHANNEL_ENTRY_RE } from './extraction/vba/error-channel';
import { logWarn } from './errors';
import { codeGraphDirName } from './directory';

/** Filename of the project-scoped config, resolved relative to the project root. */
export const PROJECT_CONFIG_FILENAME = 'codegraph.json';

export interface ProjectConfig {
  /** Map of custom file extension (`.foo`) to a supported language id. */
  extensions?: Record<string, string>;
  /**
   * Gitignore-style patterns naming gitignored directories whose embedded git
   * repositories should be indexed anyway — the explicit opt-in to override
   * `.gitignore` for nested-repo discovery (#622, #699). Absent/empty (the
   * default) means `.gitignore` is fully respected: gitignored embedded repos
   * are never discovered or indexed (#970, #976).
   */
  includeIgnored?: string[];
  /**
   * Gitignore-style patterns for paths to keep OUT of the index — even when
   * they are git-TRACKED, which `.gitignore` cannot do (#999). The escape hatch
   * for a committed vendor/theme/SDK directory (e.g. a checked-in Metronic theme
   * under `static/`) that bloats the graph and slows indexing but isn't really
   * your code. Matched against project-root-relative paths, so a directory like
   * `"static/"`, a double-star vendor glob, or `"assets/theme"` all work.
   * Absent/empty (the default) excludes nothing beyond the built-in defaults
   * and your `.gitignore`.
   */
  exclude?: string[];
  vba?: {
    targets?: Record<string, boolean>;
    /**
     * Per-file fanout cap for `RaiseEvent <EventName>` edges (#152). When
     * a single event (by name) is raised from more than this many sites
     * in one file, the event node is flagged `metadata.highFanout: true`
     * and ALL `raises-event` edges to it are dropped — the gate suppresses
     * graph noise from events with generic names (`Change`, `Click`,
     * `AfterUpdate`, …) that would otherwise produce hundreds of edges per
     * file. Defaults to 50 when unset; the event node itself (declaration
     * site, handler linkage via `subscribes-event`) is preserved.
     */
    maxRaiseFanout?: number;
    /**
     * Run the Dysflow-specific extractors (form/report SaveAsText, test
     * manifests, test sequences) on top of the base VBA extractor. Set to
     * `false` to opt out — useful for projects that carry legacy
     * `.form.txt`/`.report.txt` files (or test-manifest JSON from a
     * different system) and want them tracked as just a `file` node
     * instead of being expanded into the graph (issue #154). Defaults to
     * `true`.
     */
    dysflowExport?: boolean;
    /**
     * Extra receiver names that execute SQL, so table references inside the
     * SQL they run are still found (#244). Two entry forms are accepted:
     *
     *   - a bare identifier fragment — `"getdb"` reaches `getdb()`,
     *     `getdbHPS()` and `getdbExpedientes()`;
     *   - an explicit `receiver.method` pair — `"cnn.Execute"`.
     *
     * Raw regular expressions are deliberately NOT accepted: these patterns
     * run against every line of every VBA file, where a user-supplied regex
     * is a catastrophic-backtracking hazard. Entries EXTEND the built-in
     * list (`db`, `getdb`, `CurrentDb`, `DBEngine`, the DAO `QueryDef`
     * receivers, `DoCmd.RunSQL` and the ADO pair) — they never replace it.
     * A non-array value, or an entry that is not one of the two forms,
     * warns and is ignored.
     */
    sqlWrappers?: string[];
    /**
     * Issue #261 — extra module-level variable names this project uses as its
     * error channel: the field a failing procedure writes and its caller
     * reads, which is how an error message actually travels in an Access
     * codebase of this shape (VBA's own mechanism unwinds one frame and is
     * used for that, not for the message).
     *
     * Bare VBA identifiers only, matched as WHOLE names — `"lastFailure"`
     * flags `lastFailure` and never `lastFailureCount`. Raw regular
     * expressions are deliberately NOT accepted, for the same reason
     * `sqlWrappers` refuses them: these names are tested against every
     * identifier of every line of every VBA file. Entries EXTEND the built-in
     * list (`m_Error`, `p_Error`, `g_Error`, `Error`) — they never replace
     * it. A non-array value, or a non-identifier entry, warns and is ignored.
     */
    errorChannel?: string[];
  };
  /**
   * Gitignore-style patterns for first-party source to force INTO the index even
   * when `.gitignore` would drop it — the general whitelist `includeIgnored`
   * never was (that one only revives *embedded git repos* inside ignored dirs).
   * The case this exists for: a project under a second VCS (SVN, Perforce, …)
   * deliberately `.gitignore`s its own real source so it never lands in Git, yet
   * that source must still be indexed. Matched against project-root-relative
   * paths, so `"Tools/"`, a recursive `"Tools/**"` glob, or `"Local/typescript"`
   * all work.
   * Built-in default-ignored dirs (`node_modules`, `dist`, …), `.git`, and
   * CodeGraph's own data dir are never resurfaced; an explicit `exclude` still
   * wins. Absent/empty (the default) forces nothing in.
   */
  include?: string[];
  /**
   * Gitignore-style patterns for paths that should still be INDEXED and
   * findable, but must not outrank first-party code in search ranking (#982).
   *
   * The ranking counterpart to `exclude`: `exclude` is a recall lever (the
   * content leaves the index entirely), this is a relevance lever (the content
   * stays, it just stops winning). It generalizes the built-in
   * example/sample/fixture/benchmark de-prioritization to trees only the
   * project knows about — an `optional-skills/` or `scripts/` directory whose
   * helpers share generic symbol names with real code. Matched against
   * project-root-relative paths, so `"optional-skills/"`, a recursive glob, or
   * `"tools/gen"` all work. Absent/empty (the default) de-prioritizes nothing
   * beyond the built-ins.
   */
  deprioritize?: string[];
  /**
   * The folder a PHP site's web server serves, which `$_SERVER['DOCUMENT_ROOT']`
   * holds at run time (#3298): `"public"`, `"web"`, `"htdocs"`, or `"."` for the
   * project root. Relative to the project root. With it set, an include built
   * from it, like `require $_SERVER['DOCUMENT_ROOT'] . '/inc/header.php'`, links
   * to `public/inc/header.php`. Absent (the default), the folder is the one the
   * project's own includes settle on (resolution/php-web-root.ts), and an
   * include they don't settle links nothing: the server configuration that
   * names the folder isn't in the project, and a guess would link the wrong
   * file wherever two folders hold one of the same name.
   */
  webRoot?: string;
}

/**
 * Parsed, validated view of the `vba` block. Named (rather than repeated
 * inline at each of its five use sites) so adding a knob — `sqlWrappers` in
 * #244 — is one edit instead of five that can silently drift apart.
 */
export interface VbaConfig {
  targets?: Record<string, boolean>;
  maxRaiseFanout?: number;
  dysflowExport?: boolean;
  sqlWrappers?: string[];
  errorChannel?: string[];
}

/** Parsed, validated view of a project's `codegraph.json`. */
interface ParsedConfig {
  extensions: Record<string, Language>;
  includeIgnored: string[];
  exclude: string[];
  vba?: VbaConfig;
  deprioritize: string[];
  include: string[];
  /** Project-root-relative, `/`-separated, no trailing `/`; '' is the project root. Null when unset or invalid. */
  webRoot: string | null;
}

interface CacheEntry {
  mtimeMs: number;
  localMtimeMs: number;
  config: ParsedConfig;
}

/**
 * Cache keyed by project root. The loader is called once per indexing/scan/sync
 * operation (and per watch event), so the mtime guard keeps repeat calls to one
 * `stat` while a single `codegraph.json` is in force. Keying by root keeps two
 * projects in the same process (the daemon / multi-project MCP server) isolated.
 */
const cache = new Map<string, CacheEntry>();

/** Shared frozen empties so the no-config path allocates nothing. */
const EMPTY_EXTENSIONS: Record<string, Language> = Object.freeze({});
const EMPTY_CONFIG: ParsedConfig = Object.freeze({
  extensions: EMPTY_EXTENSIONS,
  includeIgnored: Object.freeze([]) as unknown as string[],
  exclude: Object.freeze([]) as unknown as string[],
  vba: undefined,
  include: Object.freeze([]) as unknown as string[],
  deprioritize: Object.freeze([]) as unknown as string[],
  webRoot: null,
});

/**
 * Normalize a user-provided extension key to the `.ext` lowercase form used by
 * the built-in map. Returns null for keys that can never match a real file
 * extension (so the caller warns and skips):
 *   - empty / just "."
 *   - multi-part (".d.ts") — language detection keys off the FINAL extension
 *     only (`lastIndexOf('.')`), so a multi-dot key would never be consulted.
 *   - anything containing a path separator.
 */
function normalizeExtKey(raw: string): string | null {
  if (typeof raw !== 'string') return null;
  let ext = raw.trim().toLowerCase();
  if (!ext) return null;
  if (!ext.startsWith('.')) ext = '.' + ext;
  const body = ext.slice(1);
  if (!body) return null;
  if (body.includes('.') || body.includes('/') || body.includes('\\')) return null;
  return ext;
}

/**
 * Read + JSON-parse a `codegraph.json` once and return its validated view.
 * Every failure mode degrades to the zero-config default — a missing file, bad
 * JSON, or a typo'd value never throws.
 */
function parseConfig(file: string): ParsedConfig {
  let raw: string;
  try {
    raw = fs.readFileSync(file, 'utf-8');
  } catch {
    return EMPTY_CONFIG;
  }

  let parsed: unknown;
  try {
    parsed = JSON.parse(raw);
  } catch (err) {
    logWarn(`Ignoring ${PROJECT_CONFIG_FILENAME}: not valid JSON`, {
      file,
      error: err instanceof Error ? err.message : String(err),
    });
    return EMPTY_CONFIG;
  }

  if (!parsed || typeof parsed !== 'object') return EMPTY_CONFIG;

  const extensions = extractExtensions(parsed, file);
  const includeIgnored = extractIncludeIgnored(parsed, file);
  const exclude = extractExclude(parsed, file);
  const vba = extractVbaTargets(parsed, file);
  const include = extractInclude(parsed, file);
  const deprioritize = extractPatternList(parsed, file, 'deprioritize');
  const webRoot = extractWebRoot(parsed, file);
  if (
    extensions === EMPTY_EXTENSIONS &&
    includeIgnored.length === 0 &&
    exclude.length === 0 &&
    include.length === 0 &&
    deprioritize.length === 0 &&
    webRoot === null &&
    vba === undefined
  ) {
    return EMPTY_CONFIG;
  }
  return {
    extensions,
    includeIgnored,
    exclude,
    include,
    deprioritize,
    webRoot,
    ...(vba !== undefined ? { vba } : {}),
  };
}

/**
 * Validate `webRoot`: a folder inside the project, written relative to its
 * root (`"public"`, `"./web/"`, `"site\\htdocs"`, `"."`). Returned with `/`
 * separators and no `./` or trailing `/`; the project root is ''. A non-string,
 * an empty string, an absolute path (the server's own path, like
 * `/var/www/html`, which says nothing about where the folder sits in the
 * project) or one that leaves the project warns and counts as unset; never
 * throws.
 */
function extractWebRoot(parsed: object, file: string): string | null {
  const raw = (parsed as ProjectConfig).webRoot;
  if (raw === undefined) return null;
  const hint = 'must be a folder relative to the project root, like "public", or "." for the root itself';
  if (typeof raw !== 'string' || !raw.trim()) {
    logWarn(`Ignoring "webRoot" in ${PROJECT_CONFIG_FILENAME}: it ${hint}`, { file });
    return null;
  }
  const slashed = raw.trim().replace(/\\/g, '/');
  if (slashed.startsWith('/') || /^[A-Za-z]:/.test(slashed)) {
    logWarn(`Ignoring "webRoot" in ${PROJECT_CONFIG_FILENAME}: "${raw}" is an absolute path; it ${hint}`, { file });
    return null;
  }
  const normalized = path.posix.normalize(slashed).replace(/\/+$/, '');
  if (normalized === '..' || normalized.startsWith('../')) {
    logWarn(`Ignoring "webRoot" in ${PROJECT_CONFIG_FILENAME}: "${raw}" is outside the project; it ${hint}`, { file });
    return null;
  }
  return normalized === '.' ? '' : normalized;
}

/**
 * Validate the `extensions` map. Every failure mode degrades to "no overrides
 * from this entry" — a bad value or a typo'd language never throws.
 */
function extractExtensions(parsed: object, file: string): Record<string, Language> {
  const exts = (parsed as ProjectConfig).extensions;
  if (!exts || typeof exts !== 'object' || Array.isArray(exts)) return EMPTY_EXTENSIONS;

  const out: Record<string, Language> = {};
  for (const [rawKey, rawVal] of Object.entries(exts)) {
    const key = normalizeExtKey(rawKey);
    if (!key) {
      logWarn(`Ignoring extension mapping in ${PROJECT_CONFIG_FILENAME}: "${rawKey}" is not a valid file extension`, { file });
      continue;
    }
    if (typeof rawVal !== 'string' || !isLanguageSupported(rawVal as Language)) {
      logWarn(`Ignoring extension "${rawKey}" in ${PROJECT_CONFIG_FILENAME}: "${String(rawVal)}" is not a supported language`, { file });
      continue;
    }
    out[key] = rawVal as Language;
  }

  return Object.keys(out).length > 0 ? out : EMPTY_EXTENSIONS;
}

/**
 * Validate the `includeIgnored` patterns: an array of non-empty gitignore-style
 * strings. A non-array value or a non-string/blank entry warns-and-skips; never
 * throws. Patterns are kept verbatim (trimmed) so they match exactly as a
 * `.gitignore` line would.
 */
function extractIncludeIgnored(parsed: object, file: string): string[] {
  const raw = (parsed as ProjectConfig).includeIgnored;
  if (raw === undefined) return [];
  if (!Array.isArray(raw)) {
    logWarn(`Ignoring "includeIgnored" in ${PROJECT_CONFIG_FILENAME}: must be an array of gitignore-style patterns`, { file });
    return [];
  }

  const out: string[] = [];
  for (const entry of raw) {
    if (typeof entry !== 'string' || !entry.trim()) {
      logWarn(`Ignoring an "includeIgnored" entry in ${PROJECT_CONFIG_FILENAME}: every pattern must be a non-empty string`, { file });
      continue;
    }
    out.push(entry.trim());
  }
  return out;
}

/**
 * Validate a gitignore-style pattern list under `key`. A non-array value or a
 * non-string/blank entry warns-and-skips; never throws. Patterns are kept
 * verbatim (trimmed) so they match exactly as a `.gitignore` line would.
 */
function extractPatternList(parsed: object, file: string, key: 'deprioritize'): string[] {
  const raw = (parsed as ProjectConfig)[key];
  if (raw === undefined) return [];
  if (!Array.isArray(raw)) {
    logWarn(`Ignoring "${key}" in ${PROJECT_CONFIG_FILENAME}: must be an array of gitignore-style patterns`, { file });
    return [];
  }
  const out: string[] = [];
  for (const entry of raw) {
    if (typeof entry !== 'string' || !entry.trim()) {
      logWarn(`Ignoring a "${key}" entry in ${PROJECT_CONFIG_FILENAME}: every pattern must be a non-empty string`, { file });
      continue;
    }
    out.push(entry.trim());
  }
  return out;
}

/**
 * Validate the `exclude` patterns: an array of non-empty gitignore-style
 * strings naming paths to keep out of the index even when git-tracked (#999). A
 * non-array value or a non-string/blank entry warns-and-skips; never throws.
 * Patterns are kept verbatim (trimmed) so they match exactly as a `.gitignore`
 * line would, against project-root-relative paths.
 */
function extractExclude(parsed: object, file: string): string[] {
  const raw = (parsed as ProjectConfig).exclude;
  if (raw === undefined) return [];
  if (!Array.isArray(raw)) {
    logWarn(`Ignoring "exclude" in ${PROJECT_CONFIG_FILENAME}: must be an array of gitignore-style patterns`, { file });
    return [];
  }

  const out: string[] = [];
  for (const entry of raw) {
    if (typeof entry !== 'string' || !entry.trim()) {
      logWarn(`Ignoring an "exclude" entry in ${PROJECT_CONFIG_FILENAME}: every pattern must be a non-empty string`, { file });
      continue;
    }
    out.push(entry.trim());
  }
  return out;
}

/**
 * The ONLY two shapes a `vba.sqlWrappers` entry may take (#244): a bare
 * identifier fragment (`getdb`) or a `receiver.method` pair (`cnn.Execute`).
 * Anything else — a raw regex above all — is rejected at load time, so the
 * per-line scanner never sees a pattern it did not build itself.
 */
const SQL_WRAPPER_ENTRY_RE = /^\p{L}[\p{L}\p{N}_]*(?:\.\p{L}[\p{L}\p{N}_]*)?$/u;

function extractVbaTargets(parsed: object, file: string): VbaConfig | undefined {
  const vba = (parsed as any).vba;
  if (vba === undefined) return undefined;
  if (!vba || typeof vba !== 'object' || Array.isArray(vba)) {
    logWarn(`Ignoring "vba" in ${PROJECT_CONFIG_FILENAME}: must be an object`, { file });
    return undefined;
  }

  const out: VbaConfig = {};

  const targets = vba.targets;
  if (targets !== undefined) {
    if (!targets || typeof targets !== 'object' || Array.isArray(targets)) {
      logWarn(`Ignoring "vba.targets" in ${PROJECT_CONFIG_FILENAME}: must be an object`, { file });
    } else {
      const targetsOut: Record<string, boolean> = {};
      for (const [rawKey, rawVal] of Object.entries(targets)) {
        if (typeof rawVal !== 'boolean') {
          logWarn(`Ignoring invalid target "${rawKey}" in ${PROJECT_CONFIG_FILENAME}: value must be a boolean`, { file });
          continue;
        }
        targetsOut[rawKey] = rawVal;
      }
      out.targets = targetsOut;
    }
  }

  const maxFanout = vba.maxRaiseFanout;
  if (maxFanout !== undefined) {
    if (typeof maxFanout !== 'number' || !Number.isFinite(maxFanout) || maxFanout < 0) {
      logWarn(`Ignoring "vba.maxRaiseFanout" in ${PROJECT_CONFIG_FILENAME}: value must be a non-negative number`, { file });
    } else {
      out.maxRaiseFanout = Math.floor(maxFanout);
    }
  }

  // Issue #154 — Dysflow export opt-out. Boolean; anything else warns-and-skips
  // so a typo'd value silently falls back to the default rather than
  // breaking the index.
  const dysflowExport = vba.dysflowExport;
  if (dysflowExport !== undefined) {
    if (typeof dysflowExport !== 'boolean') {
      logWarn(`Ignoring "vba.dysflowExport" in ${PROJECT_CONFIG_FILENAME}: value must be a boolean`, { file });
    } else {
      out.dysflowExport = dysflowExport;
    }
  }

  // Issue #244 — extra SQL execution-site receivers. Same warn-and-ignore
  // shape as `maxRaiseFanout`: a wrong type never throws, it just leaves the
  // built-in wrapper list in force.
  const sqlWrappers = vba.sqlWrappers;
  if (sqlWrappers !== undefined) {
    if (!Array.isArray(sqlWrappers)) {
      logWarn(`Ignoring "vba.sqlWrappers" in ${PROJECT_CONFIG_FILENAME}: value must be an array of strings`, { file });
    } else {
      const wrappersOut: string[] = [];
      for (const raw of sqlWrappers) {
        const entry = typeof raw === 'string' ? raw.trim() : '';
        if (!entry || !SQL_WRAPPER_ENTRY_RE.test(entry)) {
          logWarn(`Ignoring an invalid "vba.sqlWrappers" entry in ${PROJECT_CONFIG_FILENAME}: every entry must be an identifier prefix ("getdb") or a "receiver.method" pair ("cnn.Execute")`, { file });
          continue;
        }
        wrappersOut.push(entry);
      }
      if (wrappersOut.length > 0) out.sqlWrappers = wrappersOut;
    }
  }

  // Issue #261 — extra error-channel variable names. Same warn-and-ignore
  // shape as `sqlWrappers`, and the same "no user regex" rule: an entry is a
  // bare VBA identifier, tested as a whole name against every identifier of
  // every line. A wrong type never throws, it just leaves the built-in
  // channel list in force.
  const errorChannel = vba.errorChannel;
  if (errorChannel !== undefined) {
    if (!Array.isArray(errorChannel)) {
      logWarn(`Ignoring "vba.errorChannel" in ${PROJECT_CONFIG_FILENAME}: value must be an array of strings`, { file });
    } else {
      const channelOut: string[] = [];
      for (const raw of errorChannel) {
        const entry = typeof raw === 'string' ? raw.trim() : '';
        if (!entry || !ERROR_CHANNEL_ENTRY_RE.test(entry)) {
          logWarn(`Ignoring an invalid "vba.errorChannel" entry in ${PROJECT_CONFIG_FILENAME}: every entry must be a bare variable name ("m_Error")`, { file });
          continue;
        }
        channelOut.push(entry);
      }
      if (channelOut.length > 0) out.errorChannel = channelOut;
    }
  }

  return out.targets !== undefined
    || out.maxRaiseFanout !== undefined
    || out.dysflowExport !== undefined
    || out.sqlWrappers !== undefined
    || out.errorChannel !== undefined
    ? out
    : undefined;
}

/**
 * Validate the `include` patterns: an array of non-empty gitignore-style strings
 * naming first-party source to force INTO the index despite `.gitignore` — the
 * whitelist for SVN/Perforce-only source a project gitignores out of Git (the
 * general case `includeIgnored` never covered). A non-array value or a
 * non-string/blank entry warns-and-skips; never throws. Patterns are kept
 * verbatim (trimmed) so they match exactly as a `.gitignore` line would, against
 * project-root-relative paths.
 */
function extractInclude(parsed: object, file: string): string[] {
  const raw = (parsed as ProjectConfig).include;
  if (raw === undefined) return [];
  if (!Array.isArray(raw)) {
    logWarn(`Ignoring "include" in ${PROJECT_CONFIG_FILENAME}: must be an array of gitignore-style patterns`, { file });
    return [];
  }

  const out: string[] = [];
  for (const entry of raw) {
    if (typeof entry !== 'string' || !entry.trim()) {
      logWarn(`Ignoring an "include" entry in ${PROJECT_CONFIG_FILENAME}: every pattern must be a non-empty string`, { file });
      continue;
    }
    out.push(entry.trim());
  }
  return out;
}

/**
 * Load the parsed `codegraph.json` for a project, mtime-cached. A missing or
 * malformed file yields the zero-config default. One `stat` (and at most one
 * read/parse) while a single config file is in force, shared across every field.
 */
function loadParsedConfig(rootDir: string): ParsedConfig {
  const file = path.join(rootDir, PROJECT_CONFIG_FILENAME);
  const localFile = path.join(rootDir, codeGraphDirName(), 'config.json');

  let fileMtimeMs = 0;
  let localMtimeMs = 0;
  try {
    fileMtimeMs = fs.statSync(file).mtimeMs;
  } catch {
    // No config file
  }
  try {
    localMtimeMs = fs.statSync(localFile).mtimeMs;
  } catch {
    // No local config file
  }

  if (fileMtimeMs === 0 && localMtimeMs === 0) {
    cache.delete(rootDir);
    return EMPTY_CONFIG;
  }

  const entry = cache.get(rootDir);
  if (entry && entry.mtimeMs === fileMtimeMs && entry.localMtimeMs === localMtimeMs) {
    return entry.config;
  }

  const fileConfig = fileMtimeMs > 0 ? parseConfig(file) : EMPTY_CONFIG;
  const localConfig = localMtimeMs > 0 ? parseConfig(localFile) : EMPTY_CONFIG;

  // Merge the configs (root codegraph.json overrides local config.json)
  const extensions = { ...localConfig.extensions, ...fileConfig.extensions };
  const includeIgnored = [...new Set([...localConfig.includeIgnored, ...fileConfig.includeIgnored])];
  const exclude = [...new Set([...localConfig.exclude, ...fileConfig.exclude])];
  const include = [...new Set([...localConfig.include, ...fileConfig.include])];

  let vba: VbaConfig | undefined;
  const mergedTargets = localConfig.vba?.targets || fileConfig.vba?.targets
    ? {
        ...localConfig.vba?.targets,
        ...fileConfig.vba?.targets,
      }
    : undefined;
  // The root codegraph.json wins over the local config.json for the boolean
  // toggles (matches the project-wide pattern in this loader — fileConfig
  // always overrides localConfig). Undefined when neither side sets it; the
  // consumer's default kicks in.
  const mergedMaxRaiseFanout = fileConfig.vba?.maxRaiseFanout !== undefined
    ? fileConfig.vba?.maxRaiseFanout
    : localConfig.vba?.maxRaiseFanout;
  const mergedDysflowExport = fileConfig.vba?.dysflowExport !== undefined
    ? fileConfig.vba?.dysflowExport
    : localConfig.vba?.dysflowExport;
  // `sqlWrappers` is a list, so both sides UNION (the pattern `includeIgnored`
  // / `exclude` already use) rather than one overriding the other — a local
  // config naming one project accessor must not erase the committed list.
  const mergedSqlWrappers = localConfig.vba?.sqlWrappers || fileConfig.vba?.sqlWrappers
    ? [...new Set([
        ...(localConfig.vba?.sqlWrappers ?? []),
        ...(fileConfig.vba?.sqlWrappers ?? []),
      ])]
    : undefined;
  // `errorChannel` is a list too, so it UNIONs on the same grounds (#261).
  const mergedErrorChannel = localConfig.vba?.errorChannel || fileConfig.vba?.errorChannel
    ? [...new Set([
        ...(localConfig.vba?.errorChannel ?? []),
        ...(fileConfig.vba?.errorChannel ?? []),
      ])]
    : undefined;
  if (
    mergedTargets
    || mergedMaxRaiseFanout !== undefined
    || mergedDysflowExport !== undefined
    || mergedSqlWrappers !== undefined
    || mergedErrorChannel !== undefined
  ) {
    vba = {};
    if (mergedTargets) vba.targets = mergedTargets;
    if (mergedMaxRaiseFanout !== undefined) vba.maxRaiseFanout = mergedMaxRaiseFanout;
    if (mergedDysflowExport !== undefined) vba.dysflowExport = mergedDysflowExport;
    if (mergedSqlWrappers !== undefined) vba.sqlWrappers = mergedSqlWrappers;
    if (mergedErrorChannel !== undefined) vba.errorChannel = mergedErrorChannel;
  }

  // Upstream v1.6.5 keys, merged the way this loader merges the rest: lists
  // union, a scalar from the root codegraph.json wins over the local one.
  const deprioritize = [...new Set([...localConfig.deprioritize, ...fileConfig.deprioritize])];
  const webRoot = fileConfig.webRoot ?? localConfig.webRoot;

  const config: ParsedConfig = {
    extensions,
    includeIgnored,
    exclude,
    include,
    deprioritize,
    webRoot,
    vba,
  };

  cache.set(rootDir, { mtimeMs: fileMtimeMs, localMtimeMs, config });
  return config;
}

export function loadVbaConfig(rootDir: string): VbaConfig {
  return loadParsedConfig(rootDir).vba || {};
}

/**
 * Load the validated `vba.dysflowExport` flag for a project, mtime-cached
 * (issue #154). Returns `true` when the flag is absent — the default keeps
 * the legacy Dysflow-specific extractors running so existing users see no
 * behavioral change. `false` opts out, so `.form.txt`/`.report.txt`/test
 * manifest/sequence files are tracked as just a `file` node.
 */
export function loadDysflowExportConfig(rootDir: string): boolean {
  const v = loadParsedConfig(rootDir).vba?.dysflowExport;
  return v === undefined ? true : v;
}

/**
 * Load the validated extension overrides for a project, mtime-cached.
 *
 * Returns a map of `.ext` → supported language id. The result merges on top of
 * the built-in extension map at the point of use (see `detectLanguage` /
 * `isSourceFile`), with these user mappings taking precedence. Returns an empty
 * map when there is no `codegraph.json` (the zero-config default).
 */
export function loadExtensionOverrides(rootDir: string): Record<string, Language> {
  return loadParsedConfig(rootDir).extensions;
}

/**
 * Load the validated `includeIgnored` patterns for a project, mtime-cached.
 *
 * These name gitignored directories whose embedded git repositories should be
 * indexed despite `.gitignore` (#622, #699). An empty result — the zero-config
 * default — means `.gitignore` is fully respected: gitignored embedded repos
 * are never discovered or indexed (#970, #976).
 */
export function loadIncludeIgnoredPatterns(rootDir: string): string[] {
  return loadParsedConfig(rootDir).includeIgnored;
}

/**
 * Load the validated `exclude` patterns for a project, mtime-cached.
 *
 * These name paths to keep OUT of the index even when git-tracked — the escape
 * hatch for a committed vendor/theme/SDK directory `.gitignore` can't drop
 * (#999). An empty result — the zero-config default — excludes nothing beyond
 * the built-in defaults and the project's `.gitignore`.
 */
export function loadExcludePatterns(rootDir: string): string[] {
  return loadParsedConfig(rootDir).exclude;
}

/**
 * Load the validated `deprioritize` patterns for a project, mtime-cached.
 *
 * These name indexed paths that must not outrank first-party code (#982) — the
 * ranking counterpart to `exclude`. An empty result — the zero-config default —
 * de-prioritizes nothing beyond the built-in example/fixture/benchmark dirs.
 */
export function loadDeprioritizePatterns(rootDir: string): string[] {
  return loadParsedConfig(rootDir).deprioritize;
}

/**
 * Load the validated `include` patterns for a project, mtime-cached.
 *
 * These name first-party source to force INTO the index even when `.gitignore`
 * would drop it — the whitelist for SVN/Perforce-only source a project
 * gitignores out of Git. An empty result — the zero-config default — forces
 * nothing in. Built-in default-ignored dirs, `.git`, and CodeGraph's data dir
 * are never resurfaced, and an explicit `exclude` still wins.
 */
export function loadIncludePatterns(rootDir: string): string[] {
  return loadParsedConfig(rootDir).include;
}

/**
 * Load the project's validated `webRoot`, mtime-cached: the folder PHP's
 * `$_SERVER['DOCUMENT_ROOT']` names, relative to the project root with `/`
 * separators ('' for the root itself), or null when `codegraph.json` sets none
 * (the zero-config default, under which the folder is inferred from the
 * project's includes where they settle it; see resolution/php-web-root.ts).
 */
export function loadWebRoot(rootDir: string): string | null {
  return loadParsedConfig(rootDir).webRoot;
}

/** Test/maintenance hook: forget cached config (e.g. after rewriting it in a test). */
export function clearProjectConfigCache(): void {
  cache.clear();
}

/**
 * Add gitignore-style patterns to a project's `codegraph.json` `includeIgnored`
 * list, creating the file if absent and preserving every other key. Used by the
 * CLI to opt a "super-repo of gitignored child repos" (#1156) into the index on
 * the user's say-so. Returns the count of patterns actually ADDED (ones already
 * present are skipped, so a re-run is idempotent).
 *
 * A plain-JSON round-trip: a `codegraph.json` carrying comments (not valid JSON)
 * already fails to load with a warning, so rather than silently clobber such a
 * file this throws when an existing config won't parse — the caller falls back
 * to printing the manual snippet. Invalidates the config cache so a subsequent
 * index in the same process sees the new patterns.
 */
export function addIncludeIgnoredPatterns(rootDir: string, patterns: string[]): number {
  const file = path.join(rootDir, PROJECT_CONFIG_FILENAME);
  let config: Record<string, unknown> = {};
  let raw: string | null = null;
  try {
    raw = fs.readFileSync(file, 'utf-8');
  } catch {
    raw = null; // missing file — create a fresh one below
  }
  if (raw !== null) {
    let parsed: unknown;
    try {
      parsed = JSON.parse(raw);
    } catch {
      throw new Error(`${PROJECT_CONFIG_FILENAME} is not valid JSON — fix it by hand, then re-run.`);
    }
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
      config = parsed as Record<string, unknown>;
    }
  }

  const existing = Array.isArray(config.includeIgnored)
    ? (config.includeIgnored as unknown[]).filter((p): p is string => typeof p === 'string')
    : [];
  const merged = [...existing];
  const seen = new Set(existing);
  let added = 0;
  for (const p of patterns) {
    if (seen.has(p)) continue;
    seen.add(p);
    merged.push(p);
    added++;
  }
  config.includeIgnored = merged;
  fs.writeFileSync(file, JSON.stringify(config, null, 2) + '\n');
  clearProjectConfigCache();
  return added;
}
