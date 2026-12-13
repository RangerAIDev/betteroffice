import { beforeAll, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type DocxEditResult, type DocxEditStep, type YrsSession } from './index';

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
});

const OFFICE = 'application/vnd.openxmlformats-officedocument';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${REL}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"`;
const NUMBERING = `<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;

const paragraph = (id: string, text: string) => `<w:p w14:paraId="${id}"><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = (text: string) => `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;

function fixture(body: string, numbering?: string): Uint8Array {
  const parts: PartsMap = new Map();
  const set = (name: string, content: string) => parts.set(name, toBytes(content));
  set('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${OFFICE}.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${OFFICE}.wordprocessingml.styles+xml"/>${numbering ? `<Override PartName="/word/numbering.xml" ContentType="${OFFICE}.wordprocessingml.numbering+xml"/>` : ''}</Types>`);
  set('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  set('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/>${numbering ? `<Relationship Id="rId2" Type="${REL}/numbering" Target="numbering.xml"/>` : ''}</Relationships>`);
  set('word/styles.xml', `<w:styles ${NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`);
  set('word/document.xml', `<w:document ${NS}><w:body>${body}<w:sectPr/></w:body></w:document>`);
  if (numbering) set('word/numbering.xml', numbering);
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

let clientId = 88100;

async function open(bytes: Uint8Array): Promise<YrsSession> {
  const session = await createYrsSession({ clientId: clientId++ });
  session.openDocx(bytes, true);
  return session;
}

function apply(session: YrsSession, steps: DocxEditStep[]): Extract<DocxEditResult, { ok: true }> {
  const read = session.readParagraphs({ view: 'accepted' });
  if (!read.ok) throw new Error(read.failure.message);
  const result = session.applyEdits({ expectVersion: read.version, source: 'agent', steps });
  if (!result.ok) throw new Error(`${result.failure.code}: ${result.failure.message}`);
  return result;
}

async function saved(session: YrsSession): Promise<Record<string, string>> {
  const { bytes } = await saveYrsDocx(session);
  const parts = unzipContainer(bytes);
  return Object.fromEntries(
    Object.entries(parts).map(([name, part]) => [name, new TextDecoder().decode(part as Uint8Array)])
  );
}

it('saves an inserted table with its cell text and header row', async () => {
  const session = await open(fixture(`${paragraph('00000001', 'Intro')}${paragraph('00000002', 'After')}`));
  const result = apply(session, [{
    op: 'insertTable',
    target: { story: 'body', paraId: '00000001' },
    at: 'end',
    header: true,
    rows: [[{ text: 'Item' }, { text: 'Qty' }], [{ text: 'Pump' }, { runs: [{ text: '2', marks: { italic: true } }] }]],
  }]);
  const cells = result.receipts[0]!.table!.cells;
  expect(cells.map(row => row.length)).toEqual([2, 2]);
  const cell = session.readParagraphs({ story: cells[1]![0]!.story, view: 'accepted' });
  expect(cell.ok && cell.paragraphs.map(entry => [entry.paraId, entry.text])).toEqual([[cells[1]![0]!.paraId, 'Pump']]);

  const xml = (await saved(session))['word/document.xml']!;
  expect(xml.match(/<w:tbl>/g)).toHaveLength(1);
  expect(xml.indexOf('Intro')).toBeLessThan(xml.indexOf('<w:tbl>'));
  expect(xml.indexOf('</w:tbl>')).toBeLessThan(xml.indexOf('After'));
  expect(xml).toContain('<w:tblHeader');
  expect(xml.match(/<w:tc>/g)).toHaveLength(4);
  for (const text of ['Item', 'Qty', 'Pump', '2']) expect(xml).toContain(`>${text}</w:t>`);
});

it('saves list items with numbering definitions in a document that had none', async () => {
  const session = await open(fixture(paragraph('00000001', 'Lists')));
  apply(session, [{
    op: 'insertParagraphs',
    target: { story: 'body', paraId: '00000001' },
    at: 'end',
    paragraphs: [
      { text: 'First', list: { kind: 'number' } },
      { text: 'Nested', list: { kind: 'number', level: 1 } },
      { text: 'Dot', list: { kind: 'bullet' } },
    ],
  }]);
  const read = session.readParagraphs({ view: 'accepted' });
  if (!read.ok) throw new Error('read failed');
  const [number, nested, bullet] = read.paragraphs.slice(1).map(entry => entry.list!);
  expect([number!.level, nested!.level, bullet!.level]).toEqual([0, 1, 0]);
  expect(nested!.numId).toBe(number!.numId);
  expect(bullet!.numId).toBe(String(Number(number!.numId) + 1));

  const parts = await saved(session);
  const xml = parts['word/document.xml']!;
  expect(xml.match(/<w:numPr>/g)).toHaveLength(3);
  expect(xml).toContain(`<w:numId w:val="${bullet!.numId}"/>`);
  const numbering = parts['word/numbering.xml']!;
  expect(numbering).toContain(`<w:num w:numId="${number!.numId}">`);
  expect(numbering).toContain(`<w:num w:numId="${bullet!.numId}">`);
  expect(numbering).toContain('<w:numFmt w:val="bullet"/>');
  expect(numbering).toMatch(/<w:lvl w:ilvl="1">.*?<w:ind w:left="1440" w:hanging="360"\/>/);
  expect(parts['[Content_Types].xml']).toContain('PartName="/word/numbering.xml"');
  expect(parts['word/_rels/document.xml.rels']).toContain('Target="numbering.xml"');

  const reopened = await open(new Uint8Array((await saveYrsDocx(session)).bytes));
  const lists = reopened.readParagraphs({ view: 'accepted' });
  expect(lists.ok && lists.paragraphs.slice(1).map(entry => entry.list?.marker)).toEqual(['1.', '1.', '•']);
});

it('appends list definitions to an existing numbering part', async () => {
  const session = await open(fixture(paragraph('00000001', 'Lists'), NUMBERING));
  apply(session, [{
    op: 'insertParagraphs',
    target: { story: 'body', paraId: '00000001' },
    at: 'end',
    paragraphs: [{ text: 'New', list: { kind: 'number' } }],
  }]);
  const read = session.readParagraphs({ view: 'accepted' });
  const numId = read.ok ? read.paragraphs[1]!.list!.numId : '';
  expect(Number(numId)).toBeGreaterThan(1);
  const parts = await saved(session);
  expect(parts['word/document.xml']).toContain(`<w:numId w:val="${numId}"/>`);
  const numbering = parts['word/numbering.xml']!;
  expect(numbering).toContain('<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>');
  expect(numbering).toContain(`<w:num w:numId="${numId}"><w:abstractNumId w:val="1"/></w:num>`);
  expect(numbering.indexOf('w:abstractNumId="1"')).toBeLessThan(numbering.indexOf('<w:num '));
});

it('deletes the tables inside a deleted span and the table beside a paragraph', async () => {
  const body = `${paragraph('00000001', 'Heading')}${paragraph('00000002', 'First')}${table('inside')}${paragraph('00000003', 'Last')}${table('after')}${paragraph('00000004', 'Next')}`;
  const session = await open(fixture(body));
  const result = apply(session, [{ op: 'deleteParagraphs', story: 'body', firstParaId: '00000002', lastParaId: '00000003' }]);
  expect(result.receipts[0]!.removedStories).toHaveLength(1);
  let xml = (await saved(session))['word/document.xml']!;
  expect(xml).not.toContain('inside');
  expect(xml.match(/<w:tbl>/g)).toHaveLength(1);

  apply(session, [{ op: 'deleteTable', target: { story: 'body', paraId: '00000004' }, at: 'start' }]);
  xml = (await saved(session))['word/document.xml']!;
  expect(xml).not.toContain('<w:tbl>');
  expect(xml).toContain('Heading');
  expect(xml).toContain('Next');
});

it('adds list definitions to a numbering part outside the body folder', async () => {
  const parts: PartsMap = new Map(Object.entries(unzipContainer(fixture(paragraph('00000001', 'Lists'), NUMBERING))) as [string, Uint8Array][]);
  const text = (name: string) => new TextDecoder().decode(parts.get(name));
  parts.set('lists/numbering.xml', parts.get('word/numbering.xml')!);
  parts.delete('word/numbering.xml');
  parts.set('word/_rels/document.xml.rels', toBytes(text('word/_rels/document.xml.rels').replace(`Type="${REL}/numbering" Target="numbering.xml"`, `Type = '${REL}/numbering' Target = '../lists/numbering.xml'`)));
  parts.set('[Content_Types].xml', toBytes(text('[Content_Types].xml').replace('/word/numbering.xml', '/lists/numbering.xml')));
  const session = await open(new Uint8Array(rezipPartsToArrayBuffer(parts)));
  apply(session, [{
    op: 'insertParagraphs',
    target: { story: 'body', paraId: '00000001' },
    at: 'end',
    paragraphs: [{ text: 'New', list: { kind: 'bullet' } }],
  }]);
  const read = session.readParagraphs({ view: 'accepted' });
  const numId = read.ok ? read.paragraphs[1]!.list!.numId : '';
  const files = await saved(session);
  expect(Object.keys(files).filter(name => name.endsWith('numbering.xml'))).toEqual(['lists/numbering.xml']);
  expect(files['lists/numbering.xml']).toContain('<w:num w:numId="1">');
  expect(files['lists/numbering.xml']).toContain(`<w:num w:numId="${numId}">`);
});
