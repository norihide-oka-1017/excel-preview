import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import {
  BorderEdge,
  ColorValue,
  RichTextRun,
  SheetModel,
  WorkbookModel,
} from './model';

const MAX_ROWS = 65_536;
const MAX_COLUMNS = 256;
const DEFAULT_THEME_COLORS = [
  'FFFFFFFF',
  'FF000000',
  'FFEEECE1',
  'FF1F497D',
  'FF4F81BD',
  'FFC0504D',
  'FF9BBB59',
  'FF8064A2',
  'FF4BACC6',
  'FFF79646',
  'FF0000FF',
  'FF800080',
];

type ExcelColor = Partial<ExcelJS.Color> & {
  indexed?: number;
  tint?: number;
};

type RichTextFont = Partial<ExcelJS.Font>;

type ExcelRowInternal = ExcelJS.Row & {
  _cells: Array<ExcelJS.Cell | undefined>;
};

function colorToModel(color?: ExcelColor): ColorValue | undefined {
  if (!color) {
    return undefined;
  }

  const result: ColorValue = {};
  if (typeof color.argb === 'string') {
    result.argb = color.argb;
  }
  if (typeof color.theme === 'number') {
    result.theme = color.theme;
  }
  if (typeof color.indexed === 'number') {
    result.indexed = color.indexed;
  }
  if (typeof color.tint === 'number') {
    result.tint = color.tint;
  }
  return Object.keys(result).length > 0 ? result : undefined;
}

function fontToModel(font?: RichTextFont): Omit<RichTextRun, 'text'> | undefined {
  if (!font) {
    return undefined;
  }
  return {
    bold: font.bold,
    italic: font.italic,
    underline: font.underline === true || typeof font.underline === 'string',
    strike: font.strike,
    size: font.size,
    color: colorToModel(font.color as ExcelColor | undefined),
  };
}

function richTextToModel(value: ExcelJS.CellRichTextValue): RichTextRun[] {
  return value.richText.map((run) => ({
    text: run.text,
    ...fontToModel(run.font),
  }));
}

function getDisplayValue(cell: ExcelJS.Cell): string | undefined {
  const value = cell.value;
  if (value === null || value === undefined) {
    return undefined;
  }
  if (typeof value === 'string') {
    return value;
  }
  if (typeof value === 'object' && 'formula' in value) {
    const result = value.result;
    if (result === undefined || result === null) {
      return undefined;
    }
    if (typeof result === 'object' && 'error' in result) {
      return String(result.error);
    }
    return cell.text;
  }
  if (typeof value === 'object' && 'error' in value) {
    return String(value.error);
  }
  if (typeof value === 'object' && 'text' in value && 'hyperlink' in value) {
    return value.text;
  }
  return cell.text;
}

function borderEdge(edge?: Partial<ExcelJS.Border>): BorderEdge | undefined {
  if (!edge?.style) {
    return undefined;
  }
  return {
    style: edge.style,
    color: colorToModel(edge.color as ExcelColor | undefined),
  };
}

function parseMergedRange(reference: string): SheetModel['mergedRanges'][number] | undefined {
  const match = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec(reference);
  if (!match) {
    return undefined;
  }
  return {
    startRow: Number(match[2]),
    startCol: columnNumber(match[1]),
    endRow: Number(match[4]),
    endCol: columnNumber(match[3]),
  };
}

function columnNumber(letters: string): number {
  let value = 0;
  for (const letter of letters.toUpperCase()) {
    value = value * 26 + letter.charCodeAt(0) - 64;
  }
  return value;
}

function getThemeColors(themeXml?: string): string[] {
  if (!themeXml) {
    return DEFAULT_THEME_COLORS;
  }
  const schemeMatch = /<a:clrScheme\b[^>]*>([\s\S]*?)<\/a:clrScheme>/i.exec(themeXml);
  if (!schemeMatch) {
    return DEFAULT_THEME_COLORS;
  }
  const entries = [
    'lt1',
    'dk1',
    'lt2',
    'dk2',
    'accent1',
    'accent2',
    'accent3',
    'accent4',
    'accent5',
    'accent6',
    'hlink',
    'folHlink',
  ];
  const colors = entries.map((name) => {
    const child = new RegExp(`<a:${name}\\b[^>]*>([\\s\\S]*?)<\\/a:${name}>`, 'i').exec(
      schemeMatch[1],
    );
    if (!child) {
      return undefined;
    }
    const srgb = /<a:srgbClr\b[^>]*\bval=["']([0-9A-F]{6})["']/i.exec(child[1]);
    if (srgb) {
      return `FF${srgb[1].toUpperCase()}`;
    }
    const sys = /<a:sysClr\b[^>]*\blastClr=["']([0-9A-F]{6})["']/i.exec(child[1]);
    return sys ? `FF${sys[1].toUpperCase()}` : undefined;
  });
  return colors.map((color, index) => color ?? DEFAULT_THEME_COLORS[index]);
}

function parseMergedRanges(worksheet: ExcelJS.Worksheet): SheetModel['mergedRanges'] {
  const ranges: SheetModel['mergedRanges'] = [];
  for (const reference of worksheet.model.merges ?? []) {
    const parsed = parseMergedRange(reference);
    if (parsed) {
      ranges.push(parsed);
    }
  }
  return ranges;
}

function parseCell(
  cell: ExcelJS.Cell,
  warnings: string[],
  rowNumber: number,
  colNumber: number,
): SheetModel['cells'][number] | undefined {
  const value = cell.value;
  let displayValue: string | undefined;
  let richText: RichTextRun[] | undefined;
  if (
    typeof value === 'object' &&
    value !== null &&
    'richText' in value
  ) {
    richText = richTextToModel(value as ExcelJS.CellRichTextValue);
  } else {
    displayValue = getDisplayValue(cell);
  }

  const fill =
    cell.fill?.type === 'pattern' ? cell.fill.fgColor : undefined;
  if (cell.fill?.type === 'gradient') {
    warnings.push(`Cell ${cell.address}: gradient fills are not supported.`);
  }
  const border = cell.border;
  const top = borderEdge(border?.top);
  const right = borderEdge(border?.right);
  const bottom = borderEdge(border?.bottom);
  const left = borderEdge(border?.left);
  const borderModel =
    top || right || bottom || left
      ? { top, right, bottom, left }
      : undefined;
  const font = cell.font;
  const model = {
    row: rowNumber,
    col: colNumber,
    value: displayValue,
    richText,
    fill: colorToModel(fill as ExcelColor | undefined),
    border: borderModel,
    horizontal: cell.alignment?.horizontal,
    vertical: cell.alignment?.vertical,
    wrapText: cell.alignment?.wrapText,
    font: fontToModel(font),
  };

  if (
    displayValue !== undefined ||
    richText !== undefined ||
    model.fill ||
    model.border?.top ||
    model.border?.right ||
    model.border?.bottom ||
    model.border?.left ||
    model.font ||
    model.horizontal ||
    model.vertical ||
    model.wrapText
  ) {
    return model;
  }
  return undefined;
}

function parseSheet(
  worksheet: ExcelJS.Worksheet,
  warnings: string[],
): SheetModel {
  const rowCount = worksheet.rowCount;
  const colCount = worksheet.columnCount;
  if (rowCount > MAX_ROWS || colCount > MAX_COLUMNS) {
    throw new Error(
      `Worksheet "${worksheet.name}" exceeds the supported limit of ${MAX_ROWS} rows x ${MAX_COLUMNS} columns.`,
    );
  }

  const rows = Array.from({ length: rowCount }, (_, offset) => {
    const index = offset + 1;
    const row = worksheet.getRow(index);
    return {
      index,
      height: row.height ?? worksheet.properties.defaultRowHeight ?? 15,
      hidden: row.hidden,
      outlineLevel: row.outlineLevel ?? 0,
    };
  });

  const cols = Array.from({ length: colCount }, (_, offset) => {
    const index = offset + 1;
    const col = worksheet.getColumn(index);
    return {
      index,
      width: col.width ?? worksheet.properties.defaultColWidth ?? 10,
      hidden: col.hidden,
      outlineLevel: col.outlineLevel ?? 0,
    };
  });

  const cells: SheetModel['cells'] = [];
  worksheet.eachRow({ includeEmpty: true }, (row, rowNumber) => {
    // ExcelJS' includeEmpty iteration calls getCell() for every column.
    // Iterate its sparse cell array directly to avoid address decoding.
    const rowCells = (row as ExcelRowInternal)._cells;
    for (let index = 0; index < rowCells.length; index += 1) {
      const cell = rowCells[index];
      if (cell) {
        const model = parseCell(cell, warnings, rowNumber, index + 1);
        if (model) {
          cells.push(model);
        }
      }
    }
  });

  const outline = worksheet.properties.outlineProperties;
  return {
    name: worksheet.name,
    rowCount,
    colCount,
    rows,
    cols,
    cells,
    mergedRanges: parseMergedRanges(worksheet),
    summaryBelow: outline?.summaryBelow !== false,
    summaryRight: outline?.summaryRight !== false,
    warnings,
  };
}

export async function parseWorkbook(buffer: Buffer): Promise<WorkbookModel> {
  const workbook = new ExcelJS.Workbook();
  const excelBuffer = Buffer.from(buffer) as unknown as Parameters<
    typeof workbook.xlsx.load
  >[0];
  const [zip] = await Promise.all([
    JSZip.loadAsync(buffer),
    workbook.xlsx.load(excelBuffer),
  ]);
  const themeEntry = zip.file('xl/theme/theme1.xml');
  const themeXml = themeEntry ? await themeEntry.async('text') : undefined;
  const themeColors = getThemeColors(themeXml);
  const warnings: string[] = [];

  const sheets = workbook.worksheets.map((worksheet) => {
    const sheetWarnings: string[] = [];
    const sheet = parseSheet(worksheet, sheetWarnings);
    if (sheetWarnings.length > 0) {
      warnings.push(...sheetWarnings.map((warning) => `${sheet.name}: ${warning}`));
    }
    return sheet;
  });

  return {
    sheets,
    activeSheet: workbook.views?.[0]?.activeTab ?? 0,
    warnings,
    themeColors,
  } as WorkbookModel & { themeColors: string[] };
}
