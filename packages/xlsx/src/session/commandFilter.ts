import type { XlsxCellRead } from '../edits';
import type { CellPoint, WorkbookHandle } from '../wasm/loader';
import { WorkbookCommandRefusal } from './commandProtocol';

export const WORKBOOK_FILTER_OPERATORS = [
  'equals', 'notEquals', 'contains', 'notContains', 'beginsWith', 'endsWith', 'greaterThan', 'lessThan',
] as const;
export type WorkbookFilterOperator = typeof WORKBOOK_FILTER_OPERATORS[number];

/** What one column of a filter keeps: listed display texts ('' is blank), a fill colour, or a condition. */
export type WorkbookFilterCriterion =
  | { column: number; kind: 'values'; values: readonly string[] }
  | { column: number; kind: 'color'; /** `none` keeps cells without a fill. */ color: string }
  | { column: number; kind: 'condition'; operator: WorkbookFilterOperator; value: string };

/** A fill colour as the engine reports it, or `none` for cells without one. */
export const WORKBOOK_FILL_KEY = /^(none|#[0-9a-f]{6}([0-9a-f]{2})?)$/i;

/** Whether a cell's displayed fill is the one a colour key names. */
export function fillMatches(fill: string | null | undefined, key: string): boolean {
  return key.toLowerCase() === 'none' ? !fill : Boolean(fill) && opaque(fill!) === opaque(key);
}

const opaque = (color: string) => color.toLowerCase().replace(/^(#[0-9a-f]{6})ff$/, '$1');

export function validWorkbookFilterCriteria(criteria: unknown): criteria is WorkbookFilterCriterion[] {
  if (!Array.isArray(criteria)) return false;
  const columns = new Set<number>();
  return criteria.every((entry) => {
    if (!entry || typeof entry !== 'object') return false;
    const { column, kind, values, color, operator, value } = entry as Record<string, unknown>;
    if (!Number.isInteger(column) || (column as number) < 0 || columns.has(column as number)) return false;
    columns.add(column as number);
    if (kind === 'values') return Array.isArray(values) && values.every((text) => typeof text === 'string');
    if (kind === 'color') return typeof color === 'string' && WORKBOOK_FILL_KEY.test(color);
    return kind === 'condition' && typeof value === 'string' &&
      (WORKBOOK_FILTER_OPERATORS as readonly unknown[]).includes(operator);
  });
}

const numeric = (text: string) => text.trim() === '' ? NaN : Number(text);

/** Whether a cell passes `criterion`; text compares without case, numbers as numbers when both sides are. */
export function filterMatches(
  cell: Pick<XlsxCellRead, 'displayText' | 'value'>, fill: string | null, criterion: WorkbookFilterCriterion
): boolean {
  if (criterion.kind === 'values') return criterion.values.includes(cell.displayText);
  if (criterion.kind === 'color') return fillMatches(fill, criterion.color);
  const text = cell.displayText.toLowerCase();
  const wanted = criterion.value.toLowerCase();
  const wantedNumber = numeric(criterion.value);
  const number = cell.value.kind === 'number' ? cell.value.value : NaN;
  const bothNumbers = !Number.isNaN(number) && !Number.isNaN(wantedNumber);
  switch (criterion.operator) {
    case 'equals': return bothNumbers ? number === wantedNumber : text === wanted;
    case 'notEquals': return bothNumbers ? number !== wantedNumber : text !== wanted;
    case 'contains': return text.includes(wanted);
    case 'notContains': return !text.includes(wanted);
    case 'beginsWith': return text.startsWith(wanted);
    case 'endsWith': return text.endsWith(wanted);
    case 'greaterThan': return bothNumbers ? number > wantedNumber : text !== '' && text.localeCompare(wanted, 'en') > 0;
    case 'lessThan': return bothNumbers ? number < wantedNumber : text !== '' && text.localeCompare(wanted, 'en') < 0;
  }
}

/** Whether each row under a filter's header is hidden; all shown when the engine cannot tell. */
export function hiddenBodyRows(handle: WorkbookHandle, sheet: number, first: number, last: number): boolean[] {
  const layout = handle.sheetLayout?.(sheet, { rows: `${first + 1}:${last + 1}` });
  const hidden = new Array<boolean>(last - first + 1).fill(false);
  if (layout?.ok) for (const row of layout.rows) if (row.index >= first && row.index <= last) hidden[row.index - first] = row.hidden;
  return hidden;
}

/**
 * Ops that show the rows under a header passing every criterion and hide the
 * rest. Empty when the rows already show that way.
 */
export function filterRangeOps(
  handle: WorkbookHandle,
  target: { sheet: number; start: CellPoint; end: CellPoint },
  criteria: readonly WorkbookFilterCriterion[]
): unknown[] {
  const { sheet, start, end } = target;
  if (criteria.some(({ column }) => column < start.col || column > end.col)) throw new WorkbookCommandRefusal('invalid-command');
  if (end.row <= start.row) return [];
  const first = start.row + 1;
  const count = end.row - first + 1;
  const keep = new Array<boolean>(count).fill(true);
  for (const criterion of criteria) {
    const letter = handle.cell(sheet, first, criterion.column).a1.replace(/\d+$/, '');
    const a1 = `${letter}${first + 1}:${letter}${end.row + 1}`;
    const read = handle.readCells({ ranges: [{ sheetId: handle.sheetInfo().sheetIds[sheet], range: { kind: 'a1', a1 } }] });
    if (!read.ok) throw new WorkbookCommandRefusal('unsupported');
    const fills = criterion.kind === 'color' ? handle.displayedFills(sheet, a1) : null;
    const listed = criterion.kind === 'values' ? new Set(criterion.values) : null;
    read.ranges[0].cells.forEach(([cell], row) => {
      if (!(listed ? listed.has(cell.displayText) : filterMatches(cell, fills?.[row] ?? null, criterion))) keep[row] = false;
    });
  }
  const hidden = hiddenBodyRows(handle, sheet, first, end.row);
  const ops: unknown[] = [];
  for (let row = 0; row < count; row++) {
    if (hidden[row] === keep[row]) ops.push({ type: 'setRowVisibility', sheet, row: first + row, hidden: !keep[row] });
  }
  return ops;
}
