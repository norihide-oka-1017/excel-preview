import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import JSZip from 'jszip';
import { OoxmlWorkbook } from '../parser';

const dataDirectory = path.resolve(__dirname, '../../tests/data');

test('parses every supplied workbook', async () => {
  const files = readdirSync(dataDirectory).filter((file) => file.endsWith('.xlsx'));
  assert.equal(files.length, 3);

  for (const file of files) {
    const book = await OoxmlWorkbook.open(readFileSync(path.join(dataDirectory, file)));
    assert.ok(book.sheets.length > 0, file);
    assert.equal(book.getThemeColors().length, 12);
    for (let index = 0; index < book.sheets.length; index += 1) {
      const sheet = await book.loadSheet(index);
      assert.ok(sheet.rowCount > 0, `${file}: ${sheet.name}`);
      assert.ok(sheet.colCount > 0, `${file}: ${sheet.name}`);
      assert.ok(sheet.cells.length > 0, `${file}: ${sheet.name}`);
      assert.ok(sheet.rows.length === sheet.rowCount);
      assert.ok(sheet.cols.length === sheet.colCount);
    }
  }
});

test('preserves rich text, merges, fills, and borders', async () => {
  const book = await OoxmlWorkbook.open(readFileSync(path.join(dataDirectory, 'Webアプリケーションフレームワーク比較.xlsx')));
  const sheet = await book.loadSheet(0);
  assert.equal(sheet.mergedRanges.length, 3);
  assert.equal(sheet.cells.filter((cell) => cell.richText).length, 7);
  assert.equal(sheet.cells.filter((cell) => cell.fill).length, 18);
  assert.equal(
    sheet.cells.filter((cell) =>
      cell.border?.top || cell.border?.right || cell.border?.bottom || cell.border?.left,
    ).length,
    90,
  );

  const richCell = sheet.cells.find((cell) => cell.row === 6 && cell.col === 4);
  assert.ok(richCell?.richText);
  assert.equal(richCell.richText[0].text, 'TypeScriptによるフルスタックフレームワーク。\n');
  assert.equal(richCell.richText[1].bold, true);
  assert.equal(richCell.richText[1].size, 10);
  assert.deepEqual(richCell.richText[1].color, { theme: 1 });
});

test('preserves hidden and outline metadata', async () => {
  const source = new JSZip();
  source.file('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="metadata" sheetId="1" r:id="rId1"/></sheets></workbook>');
  source.file('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"/></Relationships>');
  source.file('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><outlinePr summaryBelow="0" summaryRight="0"/></sheetPr><dimension ref="A1:B2"/><cols><col min="2" max="2" hidden="1" outlineLevel="2"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2" hidden="1" outlineLevel="1"><c r="B2"><v>2</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells></worksheet>');
  const book = await OoxmlWorkbook.open(await source.generateAsync({ type: 'nodebuffer' }));
  const sheet = await book.loadSheet(0);
  assert.ok(sheet.rows.some((row) => row.hidden && row.outlineLevel > 0));
  assert.ok(sheet.cols.some((col) => col.hidden && col.outlineLevel > 0));
  assert.ok(sheet.mergedRanges.length > 0);
  assert.equal(sheet.summaryBelow, false);
  assert.equal(sheet.summaryRight, false);
});

test('uses sparse worksheet dimensions without creating empty cells', async () => {
  const book = await OoxmlWorkbook.open(readFileSync(path.join(dataDirectory, 'Webアプリケーションフレームワーク比較.xlsx')));
  const sheet = await book.loadSheet(0);
  assert.equal(sheet.rows.length, sheet.rowCount);
  assert.equal(sheet.cols.length, sheet.colCount);
  assert.ok(sheet.cells.length > 0);
});

test('preserves style-only cells', async () => {
  const book = await OoxmlWorkbook.open(readFileSync(path.join(dataDirectory, 'Webアプリケーションフレームワーク比較.xlsx')));
  const sheet = await book.loadSheet(0);
  assert.ok(sheet.cells.some((cell) => cell.fill));
});
