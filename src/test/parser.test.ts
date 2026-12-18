import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';
import test from 'node:test';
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
  const book = await OoxmlWorkbook.open(readFileSync(path.join(dataDirectory, 'Webアプリケーションフレームワーク比較.xlsx')));
  const sheet = await book.loadSheet(0);
  assert.ok(sheet.rows.some((row) => row.hidden && row.outlineLevel > 0));
  assert.ok(sheet.cols.some((col) => col.hidden && col.outlineLevel > 0));
  assert.ok(sheet.mergedRanges.length > 0);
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
