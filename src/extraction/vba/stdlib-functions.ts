/**
 * Canonical VBA and Access built-in functions that never resolve to project
 * code. Leaf module: `src/extraction` must not import from `src/resolution`,
 * so the list lives on the extraction side and
 * `src/resolution/vba-runtime-objects.ts` re-exports it (same split as
 * `runtime-objects.ts`, issue #245). Entries are lowercased.
 */
export const VBA_STDLIB_FUNCTIONS: ReadonlySet<string> = new Set([
  'cstr', 'cint', 'clng', 'cdbl', 'csng', 'cbyte', 'cbool', 'cdate', 'cverr',
  'isnull', 'isempty', 'isnumeric', 'isdate', 'isarray', 'isobject', 'ismissing',
  'typename', 'vartype', 'len', 'lenb', 'instr', 'instrb', 'instrrev', 'lcase',
  'ucase', 'left', 'leftb', 'right', 'rightb', 'mid', 'midb', 'replace', 'trim',
  'ltrim', 'rtrim', 'space', 'string', 'strconv', 'asc', 'ascb', 'ascw', 'chr',
  'chrb', 'chrw', 'format', 'format$', 'array', 'lbound', 'ubound', 'split',
  'join', 'filter', 'abs', 'int', 'fix', 'round', 'sgn', 'sqr', 'val', 'now',
  'date', 'time', 'dateadd', 'datediff', 'datepart', 'dateserial', 'datevalue',
  'timeserial', 'timevalue', 'year', 'month', 'day', 'hour', 'minute', 'second',
  'weekday', 'weekdayname', 'monthname', 'timer', 'msgbox', 'inputbox', 'shell',
  'environ', 'command', 'createobject', 'getobject', 'rgb', 'qbcolor', 'doevents',
  'nz', 'iif', 'fv', 'pv', 'pmt', 'rate', 'npv', 'irr', 'sln', 'syd', 'ddb', 'mirr',
]);

export function isVbaStdlibFunction(name: string | null | undefined): boolean {
  return !!name && VBA_STDLIB_FUNCTIONS.has(name.trim().toLowerCase());
}
