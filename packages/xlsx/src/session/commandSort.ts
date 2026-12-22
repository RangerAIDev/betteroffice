import type { XlsxCellValue } from '../edits';
import { translateFormulasOn, type CellPoint, type WorkbookHandle } from '../wasm/loader';
import { hiddenBodyRows } from './commandFilter';
import { WorkbookCommandRefusal } from './commandProtocol';

export type WorkbookSortOrder = 'asc' | 'desc';
/** A value order, or the fill colour whose rows go first. */
export type WorkbookSortKey = WorkbookSortOrder | { color: string };

const KIND_RANK = { number: 0, text: 1, bool: 2, error: 3 };

function compare(a: XlsxCellValue, b: XlsxCellValue): number {
  if (a.kind === 'empty' || b.kind === 'empty') return a.kind === b.kind ? 0 : a.kind === 'empty' ? 1 : -1;
  if (a.kind !== b.kind) return KIND_RANK[a.kind] - KIND_RANK[b.kind];
  if (a.kind === 'number' && b.kind === 'number') return a.value - b.value;
  return String(a.value).toLowerCase().localeCompare(String(b.value).toLowerCase(), 'en');
}

/**
 * Source row of each destination row when `values` is sorted; blanks stay
 * last in either order and equal rows keep their order.
 */
export function sortedRowOrder(values: readonly XlsxCellValue[], order: WorkbookSortOrder): number[] {
  return values.map((_, index) => index).sort((a, b) => {
    const result = compare(values[a], values[b]);
    if (!result) return a - b;
    return values[a].kind === 'empty' || values[b].kind === 'empty' || order === 'asc' ? result : -result;
  });
}

/** Source row of each destination row when rows showing `color` go first; other rows keep their order. */
export function colorRowOrder(fills: readonly (string | null)[], color: string): number[] {
  const wanted = color.toLowerCase();
  const first = (index: number) => fills[index]?.toLowerCase() === wanted ? 0 : 1;
  return fills.map((_, index) => index).sort((a, b) => first(a) - first(b) || a - b);
}

/**
 * Ops that sort the rows under a header by one column, moving each row's
 * values, formulas and formats together; hidden rows stay where they are.
 * Empty when the rows are already sorted.
 */
export function sortRangeOps(
  handle: WorkbookHandle,
  target: { sheet: number; start: CellPoint; end: CellPoint },
  column: number, key: WorkbookSortKey
): unknown[] {
  const { sheet, start, end } = target;
  if (column < start.col || column > end.col) throw new WorkbookCommandRefusal('invalid-command');
  if (end.row <= start.row) return [];
  const body = { start: { row: start.row + 1, col: start.col }, end };
  const a1 = `${handle.cell(sheet, body.start.row, body.start.col).a1}:${handle.cell(sheet, end.row, end.col).a1}`;
  if (handle.mergedRanges(sheet, a1).length) throw new WorkbookCommandRefusal('unsupported');
  const read = handle.readCells({ ranges: [{ sheetId: handle.sheetInfo().sheetIds[sheet], range: { kind: 'a1', a1 } }] });
  if (!read.ok) throw new WorkbookCommandRefusal('unsupported');
  const rows = read.ranges[0].cells;
  const letter = handle.cell(sheet, body.start.row, column).a1.replace(/\d+$/, '');
  const hidden = hiddenBodyRows(handle, sheet, body.start.row, end.row);
  const shown = rows.map((_, index) => index).filter((index) => !hidden[index]);
  const fills = typeof key === 'string' ? []
    : handle.displayedFills(sheet, `${letter}${body.start.row + 1}:${letter}${end.row + 1}`);
  const order = typeof key === 'string'
    ? sortedRowOrder(shown.map((index) => rows[index][column - start.col].value), key)
    : colorRowOrder(shown.map((index) => fills[index]), key.color);
  const sources = rows.map((_, index) => index);
  order.forEach((source, dest) => { sources[shown[dest]] = shown[source]; });
  if (sources.every((source, dest) => source === dest)) return [];

  const columns = end.col - start.col + 1;
  const moves: { formula: string; from: CellPoint; to: CellPoint }[] = [];
  const ops: { type: 'setCell'; sheet: number; at: CellPoint; cell: { value: XlsxCellValue; formula: string | null } }[] = [];
  const formulaOps: number[] = [];
  sources.forEach((source, dest) => {
    if (source === dest) return;
    for (let col = 0; col < columns; col++) {
      const cell = rows[source][col];
      const at = { row: body.start.row + dest, col: start.col + col };
      if (cell.formula) {
        moves.push({ formula: cell.formula, from: { row: body.start.row + source, col: at.col }, to: at });
        formulaOps.push(ops.length);
      }
      ops.push({ type: 'setCell', sheet, at, cell: { value: cell.value, formula: cell.formula ?? null } });
    }
  });
  translateFormulasOn(handle, moves).forEach((moved, index) => {
    if (!moved.ok) throw new WorkbookCommandRefusal('unsupported');
    ops[formulaOps[index]].cell.formula = moved.formula;
  });

  const captured = handle.captureFormat(sheet, a1);
  const reorder = <T>(items: readonly T[]): T[] =>
    sources.flatMap((source) => items.slice(source * columns, (source + 1) * columns));
  return [...ops, { type: 'applyRangeFormat', sheet, range: body, format: {
    ...captured,
    formats: reorder(captured.formats),
    ...(captured.sourceStyles && { sourceStyles: reorder(captured.sourceStyles) }),
    ...(captured.sourceFormats && { sourceFormats: reorder(captured.sourceFormats) }),
  } }];
}
