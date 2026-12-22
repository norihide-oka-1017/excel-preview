import test from 'node:test';
import assert from 'node:assert/strict';
import { readdir } from 'node:fs/promises';
import { join } from 'node:path';
import { WorkbookReader } from '../parser';

test('legacy BIFF keeps text and fill colors aligned with the matching XLSX cells', async () => {
  const dataDir = join(process.cwd(), 'tests', 'data');
  const files = await readdir(dataDir);
  const stem = 'CCLT_Salesforce導入プロジェクト_設計_画面定義書_20220427_01';
  const xlsx = await WorkbookReader.open(join(dataDir, `${stem}.xlsx`));
  const xls = await WorkbookReader.open(join(dataDir, `${stem}.xls`));
  try {
    const xlsxSheet = await xlsx.loadSheet(xlsx.model.sheets.findIndex(s => s.name === '画面項目一覧'));
    const xlsSheet = await xls.loadSheet(xls.model.sheets.findIndex(s => s.name === '画面項目一覧'));
    const expected = new Map(xlsxSheet.cells.map(cell => [`${cell.row}:${cell.col}`, cell]));
    const differences: string[] = [];
    for (const cell of xlsSheet.cells) {
      const reference = expected.get(`${cell.row}:${cell.col}`);
      if (!reference || (!reference.text && !cell.text)) continue;
      const expectedText = reference.runs?.find(run => run.text)?.color ?? '#000000';
      const actualText = cell.runs?.find(run => run.text)?.color ?? '#000000';
      const expectedFill = reference.fill ?? '#FFFFFF';
      const actualFill = cell.fill ?? '#FFFFFF';
      if (expectedText.toUpperCase() !== actualText.toUpperCase() || expectedFill.toUpperCase() !== actualFill.toUpperCase()) {
        differences.push(`R${cell.row + 1}C${cell.col + 1}: text ${actualText} != ${expectedText}, fill ${actualFill} != ${expectedFill}`);
      }
    }
    assert.deepEqual(differences, [], differences.slice(0, 20).join('\n'));
  } finally {
    xlsx.dispose();
    xls.dispose();
  }
});
