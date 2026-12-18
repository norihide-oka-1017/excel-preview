import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import ExcelJS from 'exceljs';
import { parseWorkbook } from '../parser';

const dataDirectory = path.resolve(__dirname, '../../tests/data');

test('parses every supplied workbook', async () => {
  const files = readdirSync(dataDirectory).filter((file) => file.endsWith('.xlsx'));
  assert.equal(files.length, 3);

  for (const file of files) {
    const model = await parseWorkbook(readFileSync(path.join(dataDirectory, file)));
    assert.ok(model.sheets.length > 0, file);
    assert.equal(model.themeColors.length, 12);
    for (const sheet of model.sheets) {
      assert.ok(sheet.rowCount > 0, `${file}: ${sheet.name}`);
      assert.ok(sheet.colCount > 0, `${file}: ${sheet.name}`);
      assert.ok(sheet.cells.length > 0, `${file}: ${sheet.name}`);
      assert.ok(sheet.rows.length === sheet.rowCount);
      assert.ok(sheet.cols.length === sheet.colCount);
    }
  }
});

test('preserves rich text, merges, fills, and borders', async () => {
  const model = await parseWorkbook(
    readFileSync(path.join(dataDirectory, 'Webアプリケーションフレームワーク比較.xlsx')),
  );
  const sheet = model.sheets[0];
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
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('metadata');
  worksheet.getRow(2).hidden = true;
  worksheet.getRow(2).outlineLevel = 1;
  worksheet.getColumn(2).hidden = true;
  worksheet.getColumn(2).outlineLevel = 2;
  worksheet.getCell(1, 1).value = 'visible';
  worksheet.getCell(2, 2).value = 'hidden';
  worksheet.mergeCells('A1:B1');

  const buffer = await workbook.xlsx.writeBuffer();
  const model = await parseWorkbook(
    Buffer.from(buffer as unknown as Uint8Array),
  );
  const sheet = model.sheets[0];
  assert.equal(sheet.rows[1].hidden, true);
  assert.equal(sheet.rows[1].outlineLevel, 1);
  assert.equal(sheet.cols[1].hidden, true);
  assert.equal(sheet.cols[1].outlineLevel, 2);
  assert.deepEqual(sheet.mergedRanges[0], {
    startRow: 1,
    startCol: 1,
    endRow: 1,
    endCol: 2,
  });
});

test('uses sparse worksheet dimensions without creating empty cells', async () => {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('sparse');
  worksheet.getCell(250, 100).value = 'last';

  const buffer = await workbook.xlsx.writeBuffer();
  const model = await parseWorkbook(
    Buffer.from(buffer as unknown as Uint8Array),
  );
  const sheet = model.sheets[0];
  assert.equal(sheet.rowCount, 250);
  assert.equal(sheet.colCount, 100);
  assert.equal(sheet.rows.length, 250);
  assert.equal(sheet.cols.length, 100);
  assert.equal(sheet.cells.length, 1);
  assert.equal(sheet.cells[0].row, 250);
  assert.equal(sheet.cells[0].col, 100);
  assert.equal(sheet.cells[0].value, 'last');
});

test('preserves style-only cells', async () => {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('style');
  worksheet.getCell(1, 1).fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFFF0000' },
  };

  const buffer = await workbook.xlsx.writeBuffer();
  const model = await parseWorkbook(
    Buffer.from(buffer as unknown as Uint8Array),
  );
  const cell = model.sheets[0].cells.find((item) => item.row === 1 && item.col === 1);
  assert.deepEqual(cell?.fill, { argb: 'FFFF0000' });
});
