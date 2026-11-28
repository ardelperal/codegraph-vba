/**
 * Issue #335 G3 — find candidate user-defined function calls inside an
 * Access design expression (`=Nz(MiFunc(1),0)`, `>MiFunc(0)`) or a SQL
 * statement (`SELECT MiFunc(ID) FROM T`).
 *
 * Leaf module shared by the `.form.txt` extractor and the saved-query
 * extractor. It only proposes names; the resolver binds each one to a
 * unique user-defined procedure or to nothing (fail closed). Filtering
 * built-ins here keeps `Nz` / `Count` out of `unresolved_refs` entirely.
 *
 * Never a call:
 *  - text inside string literals (`"…"`, `'…'`, doubled-quote escapes);
 *  - text inside `[…]` brackets (field / object names);
 *  - a member access (`Me.F(…)`, `Forms!X!Y(…)`): the token after `.`/`!`;
 *  - a table position (`INSERT INTO T (a, b)`, `FROM T (…)`);
 *  - SQL keywords, SQL aggregates and VBA/Access built-in functions;
 *  - in SQL only, Jet/Access data type names (`PARAMETERS [p] Text (255)`,
 *    `CREATE TABLE T (a Decimal(18,2))`): the `(` holds a size, not args.
 * An expression with unbalanced parentheses outside literals is malformed
 * and yields nothing.
 */
import { isVbaStdlibFunction } from './stdlib-functions';

/** SQL aggregates and Access expression/domain built-ins not in the VBA stdlib list. */
const EXPRESSION_BUILTINS: ReadonlySet<string> = new Set([
  'count', 'sum', 'avg', 'max', 'min', 'first', 'last', 'stdev', 'stdevp', 'var', 'varp',
  'dlookup', 'dcount', 'dsum', 'davg', 'dmax', 'dmin', 'dfirst', 'dlast',
  'dstdev', 'dstdevp', 'dvar', 'dvarp',
  'switch', 'choose', 'partition', 'eval', 'cvar', 'ccur', 'cdec', 'hex', 'oct',
  'str', 'iserror', 'ucase$', 'lcase$', 'trim$', 'left$', 'right$', 'mid$',
]);

/** SQL / VBA operator keywords that can precede `(` without being a call. */
const KEYWORDS: ReadonlySet<string> = new Set([
  'select', 'from', 'where', 'join', 'inner', 'left', 'right', 'outer', 'on',
  'in', 'and', 'or', 'not', 'xor', 'eqv', 'imp', 'mod', 'like', 'is', 'between',
  'exists', 'as', 'by', 'group', 'order', 'having', 'union', 'all', 'any',
  'some', 'distinct', 'distinctrow', 'top', 'into', 'values', 'set', 'update',
  'insert', 'delete', 'table', 'transform', 'pivot', 'parameters', 'with',
  'asc', 'desc', 'null', 'true', 'false',
]);

/** A token right after one of these names a table, never a function. */
const TABLE_POSITION: ReadonlySet<string> = new Set([
  'from', 'join', 'into', 'update', 'table',
]);

/**
 * Issue #335 (F2): Jet/Access SQL data type names and their synonyms. In a
 * SQL text a `(` after one of these is a size/precision, never a call.
 */
const SQL_DATA_TYPES: ReadonlySet<string> = new Set([
  'text', 'char', 'character', 'varchar', 'nchar', 'nvarchar',
  'alphanumeric', 'memo', 'longtext', 'longchar', 'ntext',
  'decimal', 'dec', 'numeric', 'currency', 'money',
  'byte', 'tinyint', 'short', 'smallint', 'integer1', 'integer2', 'integer4',
  'long', 'int', 'integer', 'single', 'real', 'float', 'float4', 'float8',
  'double', 'ieeesingle', 'ieeedouble', 'datetime', 'timestamp',
  'binary', 'varbinary', 'longbinary', 'oleobject',
  'bit', 'logical', 'logical1', 'yesno', 'boolean',
  'counter', 'autoincrement', 'guid', 'uniqueidentifier',
]);

/** A text that opens with a SQL statement keyword is scanned as SQL. */
const SQL_LEAD_RE =
  /^\s*(?:SELECT|PARAMETERS|WITH|UPDATE|INSERT|DELETE|TRANSFORM|CREATE|ALTER|DROP)\b/i;

const IDENT_RE = /[\p{L}_][\p{L}\p{N}_]*/uy;

export function isExpressionBuiltin(name: string): boolean {
  const lower = name.toLowerCase();
  return isVbaStdlibFunction(lower) || EXPRESSION_BUILTINS.has(lower);
}

/**
 * Distinct candidate UDF names called in `text`, in first-seen order
 * (case-insensitive de-dup, original spelling kept).
 *
 * `options.sql` says whether `text` is SQL (data type names are then not
 * calls). When omitted, a text that opens with a SQL statement keyword
 * (`SELECT`, `PARAMETERS`, `CREATE`, …) is treated as SQL.
 */
export function scanUdfCallNames(
  text: string,
  options: { sql?: boolean } = {},
): string[] {
  const sql = options.sql ?? SQL_LEAD_RE.test(text);
  const names: string[] = [];
  const seen = new Set<string>();
  let prevSignificant = '';
  let prevWord = '';
  let depth = 0;
  let i = 0;
  while (i < text.length) {
    const ch = text[i]!;
    if (ch === '"' || ch === "'") {
      let j = i + 1;
      while (j < text.length) {
        if (text[j] === ch) {
          if (text[j + 1] === ch) { j += 2; continue; }
          break;
        }
        j++;
      }
      i = j + 1;
      prevSignificant = ch;
      prevWord = '';
      continue;
    }
    if (ch === '[') {
      const close = text.indexOf(']', i + 1);
      i = close < 0 ? text.length : close + 1;
      prevSignificant = ']';
      prevWord = '';
      continue;
    }
    IDENT_RE.lastIndex = i;
    const ident = IDENT_RE.exec(text);
    if (ident) {
      const word = ident[0];
      const lower = word.toLowerCase();
      let k = i + word.length;
      while (k < text.length && /\s/.test(text[k]!)) k++;
      const isCall =
        text[k] === '(' &&
        prevSignificant !== '.' &&
        prevSignificant !== '!' &&
        !TABLE_POSITION.has(prevWord) &&
        !KEYWORDS.has(lower) &&
        !(sql && SQL_DATA_TYPES.has(lower)) &&
        !isExpressionBuiltin(word);
      if (isCall && !seen.has(lower)) {
        seen.add(lower);
        names.push(word);
      }
      prevWord = lower;
      prevSignificant = 'a';
      i += word.length;
      continue;
    }
    if (ch === '(') depth++;
    if (ch === ')' && --depth < 0) return [];
    if (!/\s/.test(ch)) {
      prevSignificant = ch;
      prevWord = '';
    }
    i++;
  }
  return depth === 0 ? names : [];
}
