import { beforeAll, describe, expect, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import * as wasm from '../wasm/loader';
import type { WorkbookCommand } from './commandProtocol';
import type { WorkbookSession } from './client';
import { filterMatches, type WorkbookFilterCriterion } from './commandFilter';
import { colorRowOrder, sortedRowOrder } from './commandSort';
import { createTestWorkbookSession } from './testHelpers';

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const text = (ref: string, value: string, style = 0) => `<c r="${ref}" s="${style}" t="inlineStr"><is><t>${value}</t></is></c>`;
const number = (ref: string, value: number) => `<c r="${ref}"><v>${value}</v></c>`;

const STYLES = `<styleSheet ${NS}><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf fontId="1" applyFont="1"/></cellXfs></styleSheet>`;
const COLOR_STYLES = STYLES
  .replace('<fills count="2">', '<fills count="3">')
  .replace('</fills>', '<fill><patternFill patternType="solid"><fgColor rgb="FFD7F2E3"/></patternFill></fill></fills>')
  .replace('<xf fontId="1" applyFont="1"/>', '<xf fontId="1" fillId="2" applyFont="1" applyFill="1"/>')
  .replace('</styleSheet>', '<dxfs count="1"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFFF3CD"/><bgColor rgb="FFFFF3CD"/></patternFill></fill></dxf></dxfs></styleSheet>');

async function workbook(sheet: string, styles = STYLES): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  zip.file('xl/workbook.xml', `<workbook ${NS} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  zip.file('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  zip.file('xl/styles.xml', styles);
  zip.file('xl/worksheets/sheet1.xml', sheet);
  return zip.generateAsync({ type: 'uint8array' });
}

const SHEET = `<worksheet ${NS}><sheetData>` +
  `<row r="1">${text('A1', 'Name')}${text('B1', 'Qty')}${text('C1', 'Double')}</row>` +
  `<row r="2">${text('A2', 'pear')}${number('B2', 30)}<c r="C2"><f>B2*2</f><v>60</v></c></row>` +
  `<row r="3">${text('A3', 'Apple', 1)}${number('B3', 10)}<c r="C3"><f>B3*2</f><v>20</v></c></row>` +
  `<row r="4">${text('A4', 'fig')}<c r="C4"><f>B4*2</f><v>0</v></c></row>` +
  `<row r="5">${text('A5', 'banana')}${number('B5', 20)}<c r="C5"><f>B5*2</f><v>40</v></c></row>` +
  `</sheetData><autoFilter ref="A1:C5"/></worksheet>`;

function command(session: WorkbookSession, seq: number, kind: WorkbookCommand['kind'], payload: unknown): WorkbookCommand {
  return { ...session.commandIdentity, seq, basis: session.confirmedBasis, kind, payload } as WorkbookCommand;
}

const target = { sheetId: 'sheet:0', range: { kind: 'a1' as const, a1: 'A1:C5' } };
const sort = (session: WorkbookSession, seq: number, column: number, key: 'asc' | 'desc' | { color: string }, range = target) =>
  session.submit(command(session, seq, 'applyOps', {
    toolbar: { id: 'sort', args: typeof key === 'string' ? { column, order: key } : { column, ...key }, target: range }, selection: range,
  }));

const filter = (session: WorkbookSession, seq: number, criteria: WorkbookFilterCriterion[], range = target) =>
  session.submit(command(session, seq, 'applyOps', {
    toolbar: { id: 'filter', args: { criteria }, target: range }, selection: range,
  }));
const hiddenRows = async (session: WorkbookSession) =>
  (await session.call.readSheetLayout({ sheetId: 'sheet:0', rows: '1:5' })).rows.filter((row) => row.hidden).map((row) => row.index);

async function saved(session: WorkbookSession) {
  const handle = wasm.openWorkbook(await session.save());
  try {
    return {
      names: handle.rangeCells(0, 'A1:A5').map(([cell]) => cell.input),
      quantities: handle.rangeCells(0, 'B1:B5').map(([cell]) => cell.input),
      doubles: handle.rangeCells(0, 'C1:C5').map(([cell]) => cell.input),
      bold: handle.rangeCells(0, 'A2:A5').map((_, row) => handle.selectionFormatting(0, `A${row + 2}`).bold === true),
      filter: handle.sheetInfo().autoFilter,
    };
  } finally { handle.dispose(); }
}

beforeAll(async () => {
  await wasm.initWasm(await readFile(new URL('../wasm/generated/xlsx_wasm_bg.wasm', import.meta.url)));
});

describe('sort command', () => {
  test('orders numbers, text, booleans and errors with blanks last either way', () => {
    const values = [
      { kind: 'text', value: 'b' }, { kind: 'empty' }, { kind: 'number', value: 2 }, { kind: 'bool', value: true },
      { kind: 'text', value: 'A' }, { kind: 'number', value: 1 }, { kind: 'text', value: 'a' },
    ] as const;
    expect(sortedRowOrder(values, 'asc')).toEqual([5, 2, 4, 6, 0, 3, 1]);
    expect(sortedRowOrder(values, 'desc')).toEqual([3, 0, 4, 6, 2, 5, 1]);
  });

  test('sorts rows under the header with their formulas and formats as one undo step', async () => {
    const session = await createTestWorkbookSession(await workbook(SHEET));
    try {
      expect(await sort(session, 1, 0, 'asc')).toMatchObject({ status: 'applied', committed: true });
      expect(await saved(session)).toEqual({
        names: ['Name', 'Apple', 'banana', 'fig', 'pear'],
        quantities: ['Qty', '10', '20', '', '30'],
        doubles: ['Double', '=B2*2', '=B3*2', '=B4*2', '=B5*2'],
        bold: [true, false, false, false],
        filter: 'A1:C5',
      });

      expect(await sort(session, 2, 1, 'desc')).toMatchObject({ status: 'applied', committed: true });
      expect(await saved(session)).toMatchObject({
        names: ['Name', 'pear', 'banana', 'Apple', 'fig'],
        quantities: ['Qty', '30', '20', '10', ''],
        bold: [false, false, true, false],
      });

      expect(await session.submit(command(session, 3, 'undo', { args: [] }))).toMatchObject({ status: 'applied' });
      expect(await saved(session)).toMatchObject({ names: ['Name', 'Apple', 'banana', 'fig', 'pear'] });
    } finally { await session.dispose(); }
  });

  test('leaves sorted rows untouched', async () => {
    const session = await createTestWorkbookSession(await workbook(SHEET));
    try {
      const before = await session.save();
      await sort(session, 1, 1, 'asc');
      expect(await sort(session, 2, 1, 'asc')).toMatchObject({ committed: false });
      expect(await session.save()).not.toEqual(before);
    } finally { await session.dispose(); }
  });

  test('puts the rows showing a colour first, by conditional format or own fill', async () => {
    expect(colorRowOrder(['#aa0000', null, '#00AA00', '#aa0000', '#00aa00'], '#00aa00')).toEqual([2, 4, 0, 1, 3]);
    expect(colorRowOrder(['#aa0000', null, '#00AA00', null], 'none')).toEqual([1, 3, 0, 2]);
    expect(colorRowOrder(['#aa0000', '#00aa00', '#00aa0080'], '#00AA00FF')).toEqual([1, 0, 2]);
    const rules = '<conditionalFormatting sqref="A2:C5"><cfRule type="expression" priority="1" dxfId="0"><formula>$B2&gt;15</formula></cfRule></conditionalFormatting>';
    const session = await createTestWorkbookSession(await workbook(SHEET.replace('</worksheet>', `${rules}</worksheet>`), COLOR_STYLES));
    try {
      expect((await session.call.displayedFills(0, 'A2:A5')).fills).toEqual(['#fff3cd', '#d7f2e3', null, '#fff3cd']);
      expect(await sort(session, 1, 0, { color: '#FFF3CD' })).toMatchObject({ status: 'applied', committed: true });
      expect((await saved(session)).names).toEqual(['Name', 'pear', 'banana', 'Apple', 'fig']);
      expect((await session.call.displayedFills(0, 'A2:A5')).fills).toEqual(['#fff3cd', '#fff3cd', '#d7f2e3', null]);
      expect(await sort(session, 2, 0, { color: '#d7f2e3' })).toMatchObject({ status: 'applied', committed: true });
      expect((await saved(session)).names).toEqual(['Name', 'Apple', 'pear', 'banana', 'fig']);
      expect(await sort(session, 3, 0, { color: '#123456' })).toMatchObject({ committed: false });
      expect(await sort(session, 4, 0, { color: 'red' })).toMatchObject({ status: 'refused', reason: 'invalid-command' });
    } finally { await session.dispose(); }
  });

  test('matches cells by value list, colour and condition', () => {
    const cell = (displayText: string, value: number | null = null) =>
      ({ displayText, value: value === null ? { kind: 'text' as const, value: displayText } : { kind: 'number' as const, value } });
    expect(filterMatches(cell('Pear'), null, { column: 0, kind: 'values', values: ['Pear', ''] })).toBe(true);
    expect(filterMatches(cell('pear'), null, { column: 0, kind: 'values', values: ['Pear'] })).toBe(false);
    expect(filterMatches(cell('x'), '#FFF3CD', { column: 0, kind: 'color', color: '#fff3cd' })).toBe(true);
    expect(filterMatches(cell('x'), null, { column: 0, kind: 'color', color: '#fff3cd' })).toBe(false);
    expect(filterMatches(cell('x'), null, { column: 0, kind: 'color', color: 'none' })).toBe(true);
    expect(filterMatches(cell('x'), '#fff3cd', { column: 0, kind: 'color', color: 'none' })).toBe(false);
    const condition = (operator: 'equals' | 'contains' | 'beginsWith' | 'greaterThan' | 'lessThan' | 'notContains', value: string) =>
      ({ column: 0, kind: 'condition' as const, operator, value });
    expect(filterMatches(cell('30.0', 30), null, condition('equals', '30'))).toBe(true);
    expect(filterMatches(cell('Banana'), null, condition('contains', 'NAN'))).toBe(true);
    expect(filterMatches(cell('Banana'), null, condition('notContains', 'nan'))).toBe(false);
    expect(filterMatches(cell('Banana'), null, condition('beginsWith', 'ba'))).toBe(true);
    expect(filterMatches(cell('9', 9), null, condition('greaterThan', '10'))).toBe(false);
    expect(filterMatches(cell('9', 9), null, condition('lessThan', '10'))).toBe(true);
  });

  test('hides the rows that fail the criteria, as one undo step, and sorts only the rows left showing', async () => {
    const session = await createTestWorkbookSession(await workbook(SHEET));
    try {
      expect(await filter(session, 1, [{ column: 0, kind: 'values', values: ['pear', 'fig', 'banana'] }]))
        .toMatchObject({ status: 'applied', committed: true });
      expect(await hiddenRows(session)).toEqual([2]);
      expect(await filter(session, 2, [
        { column: 0, kind: 'values', values: ['pear', 'fig', 'banana'] },
        { column: 1, kind: 'condition', operator: 'greaterThan', value: '15' },
      ])).toMatchObject({ status: 'applied', committed: true });
      expect(await hiddenRows(session)).toEqual([2, 3]);
      expect(await filter(session, 3, [
        { column: 0, kind: 'values', values: ['pear', 'fig', 'banana'] },
        { column: 1, kind: 'condition', operator: 'greaterThan', value: '15' },
      ])).toMatchObject({ committed: false });

      expect(await sort(session, 4, 0, 'asc')).toMatchObject({ status: 'applied', committed: true });
      expect((await saved(session)).names).toEqual(['Name', 'banana', 'Apple', 'fig', 'pear']);
      expect(await hiddenRows(session)).toEqual([2, 3]);

      expect(await filter(session, 5, [])).toMatchObject({ status: 'applied', committed: true });
      expect(await hiddenRows(session)).toEqual([]);
      expect(await session.submit(command(session, 6, 'undo', { args: [] }))).toMatchObject({ committed: true });
      expect(await hiddenRows(session)).toEqual([2, 3]);
    } finally { await session.dispose(); }
  });

  test('refuses filter criteria outside the range or malformed', async () => {
    const session = await createTestWorkbookSession(await workbook(SHEET));
    try {
      expect(await filter(session, 1, [{ column: 7, kind: 'values', values: [] }])).toMatchObject({ status: 'refused', reason: 'invalid-command' });
      expect(await filter(session, 2, [{ column: 0, kind: 'color', color: 'red' }])).toMatchObject({ status: 'refused', reason: 'invalid-command' });
      expect(await filter(session, 3, [{ column: 0, kind: 'values', values: [] }, { column: 0, kind: 'values', values: [] }]))
        .toMatchObject({ status: 'refused', reason: 'invalid-command' });
      expect(await hiddenRows(session)).toEqual([]);
    } finally { await session.dispose(); }
  });

  test('refuses a range that is not the sheet\'s filter', async () => {
    const session = await createTestWorkbookSession(await workbook(SHEET));
    const plain = await createTestWorkbookSession(await workbook(SHEET.replace('<autoFilter ref="A1:C5"/>', '')));
    try {
      const before = await session.save();
      const part = { ...target, range: { kind: 'a1' as const, a1: 'A1:C4' } };
      expect(await sort(session, 1, 0, 'asc', part)).toMatchObject({ status: 'refused', reason: 'stale-target', committed: false });
      expect(await session.save()).toEqual(before);
      expect(await sort(plain, 1, 0, 'asc')).toMatchObject({ status: 'refused', reason: 'stale-target', committed: false });
      const missing = { ...target, sheetId: 'sheet:9' };
      expect(await sort(session, 2, 0, 'asc', missing)).toMatchObject({ status: 'refused', reason: 'target-sheet-missing' });
    } finally { await session.dispose(); await plain.dispose(); }
  });

  test('sorts under a merged header and refuses a merge that reaches into the rows', async () => {
    const merge = (ref: string) => SHEET.replace('</worksheet>', `<mergeCells count="1"><mergeCell ref="${ref}"/></mergeCells></worksheet>`);
    const header = await createTestWorkbookSession(await workbook(merge('B1:C1')));
    const straddling = await createTestWorkbookSession(await workbook(merge('A1:A2')));
    try {
      expect(await sort(header, 1, 0, 'asc')).toMatchObject({ status: 'applied', committed: true });
      expect((await saved(header)).names).toEqual(['Name', 'Apple', 'banana', 'fig', 'pear']);
      expect(await sort(straddling, 1, 1, 'asc')).toMatchObject({ status: 'refused', reason: 'unsupported', committed: false });
    } finally { await header.dispose(); await straddling.dispose(); }
  });

  test('refuses a column outside the range, bad args and merged rows', async () => {
    const merged = SHEET.replace('</worksheet>', '<mergeCells count="1"><mergeCell ref="A3:B3"/></mergeCells></worksheet>');
    const session = await createTestWorkbookSession(await workbook(merged));
    try {
      const before = await session.save();
      expect(await sort(session, 1, 0, 'asc')).toMatchObject({ status: 'refused', reason: 'unsupported', committed: false });
      expect(await sort(session, 2, 3, 'asc')).toMatchObject({ status: 'refused', reason: 'invalid-command' });
      expect(await sort(session, 3, 0, 'up' as 'asc')).toMatchObject({ status: 'refused', reason: 'invalid-command' });
      expect(await session.save()).toEqual(before);
    } finally { await session.dispose(); }
  });
});
