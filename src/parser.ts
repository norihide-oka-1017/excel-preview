import JSZip from 'jszip';
import { BorderEdge, ColorValue, RichTextRun, SheetModel, WorkbookModel } from './model';

const MAX_ROWS = 65_536;
const MAX_COLUMNS = 256;
const DEFAULT_THEME_COLORS = ['FFFFFFFF','FF000000','FFEEECE1','FF1F497D','FF4F81BD','FFC0504D','FF9BBB59','FF8064A2','FF4BACC6','FFF79646','FF0000FF','FF800080'];
const xmlEntities: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
type XmlNode = { name: string; attrs: Record<string, string>; children: XmlNode[]; text: string };
type SheetInfo = { name: string; id: string; path: string; state?: string };
type Style = { font?: SheetModel['cells'][number]['font']; fill?: ColorValue; border?: SheetModel['cells'][number]['border']; horizontal?: string; vertical?: string; wrapText?: boolean; numFmt?: string };

function parseXml(xml: string): XmlNode {
  // XML 1.0 normalizes CRLF and bare CR line endings to LF before parsing.
  xml = xml.replace(/\r\n?/g, '\n');
  const root: XmlNode = { name: '', attrs: {}, children: [], text: '' };
  const stack = [root];
  const tokens = xml.match(/<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<![^>]*>|<[^>]+>|[^<]+/g) ?? [];
  for (const token of tokens) {
    if (token.startsWith('<?') || token.startsWith('<!--') || token.startsWith('<!')) continue;
    if (token.startsWith('</')) { if (stack.length > 1) stack.pop(); continue; }
    if (token.startsWith('<')) {
      const name = /^<\s*([^\s/>]+)/.exec(token)?.[1];
      if (!name) continue;
      const attrs: Record<string, string> = {};
      const body = token.slice(name.length + 1, token.length - (token.endsWith('/>') ? 2 : 1));
      const attrRegex = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
      let match: RegExpExecArray | null;
      while ((match = attrRegex.exec(body))) attrs[match[1]] = decodeXml(match[2] ?? match[3] ?? '');
      const node: XmlNode = { name, attrs, children: [], text: '' };
      stack[stack.length - 1].children.push(node);
      if (!token.endsWith('/>')) stack.push(node);
    } else stack[stack.length - 1].text += decodeXml(token);
  }
  return root;
}

function decodeXml(value: string): string {
  return value.replace(/&(#x[\da-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (entity, key: string) => {
    if (key[0] !== '#') return xmlEntities[key.toLowerCase()] ?? entity;
    const number = key[1].toLowerCase() === 'x' ? parseInt(key.slice(2), 16) : parseInt(key.slice(1), 10);
    return Number.isFinite(number) ? String.fromCodePoint(number) : entity;
  });
}
const children = (node: XmlNode | undefined, local: string): XmlNode[] => node?.children.filter((item) => item.name.split(':').pop() === local) ?? [];
const child = (node: XmlNode | undefined, local: string): XmlNode | undefined => children(node, local)[0];
const attr = (node: XmlNode | undefined, key: string, fallback = ''): string => node?.attrs[key] ?? fallback;
const numberAttr = (node: XmlNode | undefined, key: string, fallback: number): number => Number(attr(node, key, String(fallback))) || fallback;
const boolAttr = (node: XmlNode | undefined, key: string): boolean => ['1', 'true'].includes(attr(node, key).toLowerCase());
const allText = (node: XmlNode | undefined): string => node ? node.text + node.children.map(allText).join('') : '';

function resolvePath(base: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = `${base}/${target}`.split('/');
  const result: string[] = [];
  for (const part of parts) { if (!part || part === '.') continue; if (part === '..') result.pop(); else result.push(part); }
  return result.join('/');
}
function color(node?: XmlNode): ColorValue | undefined {
  if (!node) return undefined;
  const result: ColorValue = {};
  if (node.attrs.rgb) result.argb = node.attrs.rgb.length === 6 ? `FF${node.attrs.rgb}` : node.attrs.rgb;
  if (node.attrs.theme !== undefined) result.theme = Number(node.attrs.theme);
  if (node.attrs.indexed !== undefined) result.indexed = Number(node.attrs.indexed);
  if (node.attrs.tint !== undefined) result.tint = Number(node.attrs.tint);
  return Object.keys(result).length ? result : undefined;
}
function fontModel(node?: XmlNode): SheetModel['cells'][number]['font'] {
  if (!node) return undefined;
  const underline = child(node, 'u');
  return { bold: !!child(node, 'b'), italic: !!child(node, 'i'), underline: !!underline && attr(underline, 'val', 'single') !== 'none', strike: !!child(node, 'strike'), size: Number(attr(child(node, 'sz'), 'val')) || undefined, color: color(child(node, 'color')) };
}
function edge(node?: XmlNode): BorderEdge | undefined {
  if (!node || !node.attrs.style) return undefined;
  return { style: node.attrs.style, color: color(child(node, 'color')) };
}
function themeColors(xml?: string): string[] {
  if (!xml) return DEFAULT_THEME_COLORS;
  const scheme = child(child(parseXml(xml), 'theme'), 'clrScheme');
  const keys = ['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'];
  return keys.map((key, i) => {
    const item = child(scheme, key); const rgb = child(item, 'srgbClr')?.attrs.val ?? child(item, 'sysClr')?.attrs.lastClr;
    return rgb ? `FF${rgb.toUpperCase()}` : DEFAULT_THEME_COLORS[i];
  });
}
function parseStyles(xml?: string): Style[] {
  if (!xml) return [{}];
  const root = parseXml(xml); const styleRoot = child(root, 'styleSheet');
  const fonts = children(child(styleRoot, 'fonts'), 'font').map(fontModel);
  const fills = children(child(styleRoot, 'fills'), 'fill').map((fill) => color(child(child(fill, 'patternFill'), 'fgColor')));
  const borders = children(child(styleRoot, 'borders'), 'border').map((border) => ({ top: edge(child(border, 'top')), right: edge(child(border, 'right')), bottom: edge(child(border, 'bottom')), left: edge(child(border, 'left')) }));
  const customFormats = new Map(children(child(styleRoot, 'numFmts'), 'numFmt').map((item) => [Number(item.attrs.numFmtId), item.attrs.formatCode]));
  const builtInFormats: Record<number, string> = { 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 14: 'mm-dd-yy', 49: '@' };
  return children(child(styleRoot, 'cellXfs'), 'xf').map((xf) => {
    const alignment = child(xf, 'alignment');
    const formatId = Number(attr(xf, 'numFmtId', '0'));
    return { font: fonts[Number(attr(xf, 'fontId', '0'))], fill: fills[Number(attr(xf, 'fillId', '0'))], border: borders[Number(attr(xf, 'borderId', '0'))], horizontal: alignment?.attrs.horizontal, vertical: alignment?.attrs.vertical, wrapText: alignment ? boolAttr(alignment, 'wrapText') : undefined, numFmt: customFormats.get(formatId) ?? builtInFormats[formatId] };
  });
}
function formatNumber(value: string, format?: string): string {
  if (!format) return value;
  const n = Number(value); if (!Number.isFinite(n)) return value;
  if (/^[m/d/\-]+$/i.test(format) && format.toLowerCase().includes('d')) {
    const date = new Date(Date.UTC(1899, 11, 30) + Math.floor(n) * 86_400_000);
    const month = date.getUTCMonth() + 1; const day = date.getUTCDate(); const year = date.getUTCFullYear();
    if (/yyyy/i.test(format)) return `${String(month).padStart(2, '0')}/${String(day).padStart(2, '0')}/${year}`;
    return `${String(month).padStart(2, '0')}/${String(day).padStart(2, '0')}/${String(year % 100).padStart(2, '0')}`;
  }
  if (/^\[h+\]$/i.test(format)) return String(Math.round(n * 24));
  if (format.includes('%')) { const decimals = (format.split(';')[0].split('.')[1] ?? '').replace(/[^0#]/g, '').length; return `${(n * 100).toFixed(Math.min(decimals, 10))}%`; }
  if (/^\[?h+\]?(:mm(:ss)?)?$/i.test(format)) { const total = Math.round(n * 86400); return `${Math.floor(total / 3600)}:${String(Math.floor(total / 60) % 60).padStart(2, '0')}${format.toLowerCase().includes(':ss') ? `:${String(total % 60).padStart(2, '0')}` : ''}`; }
  const decimal = /\.([0#]+)/.exec(format)?.[1];
  if (decimal) { const min = (decimal.match(/0/g) ?? []).length; const max = decimal.length; return n.toLocaleString('en-US', { minimumFractionDigits: min, maximumFractionDigits: max }); }
  if (format.includes(',')) return Math.round(n).toLocaleString('en-US');
  return /^0+$/.test(format) ? String(Math.trunc(n)).padStart(format.length, '0') : value;
}
function columnNumber(letters: string): number { let n = 0; for (const letter of letters) n = n * 26 + letter.toUpperCase().charCodeAt(0) - 64; return n; }
function cellAddress(value: string): { row: number; col: number } | undefined { const m = /^([A-Z]+)(\d+)$/i.exec(value); return m ? { row: Number(m[2]), col: columnNumber(m[1]) } : undefined; }

export class OoxmlWorkbook {
  private readonly cache = new Map<string, SheetModel>();
  private readonly inFlight = new Map<string, Promise<SheetModel>>();
  private constructor(private readonly zip: JSZip, readonly sheets: SheetInfo[], readonly activeSheet: number, private readonly theme: string[], private readonly styles: Style[], private readonly shared: XmlNode[]) {}
  static async open(buffer: Buffer | Uint8Array): Promise<OoxmlWorkbook> {
    let zip: JSZip;
    try { zip = await JSZip.loadAsync(buffer); } catch { throw new Error('The file is not a valid OOXML ZIP archive.'); }
    const read = async (path: string, required = false) => { const entry = zip.file(path); if (!entry) { if (required) throw new Error(`Required OOXML entry is missing: ${path}`); return undefined; } return entry.async('text'); };
    const workbookXml = await read('xl/workbook.xml', true); const relsXml = await read('xl/_rels/workbook.xml.rels', true);
    const workbook = child(parseXml(workbookXml!), 'workbook'); const rels = child(parseXml(relsXml!), 'Relationships');
    const targets = new Map(children(rels, 'Relationship').map((rel) => [attr(rel, 'Id'), resolvePath('xl', attr(rel, 'Target'))]));
    const sheetNodes = children(child(workbook, 'sheets'), 'sheet');
    const sheets = sheetNodes.map((item) => { const id = attr(item, 'r:id') || attr(item, 'id'); const path = targets.get(id); if (!path) throw new Error(`Cannot resolve worksheet relationship for "${attr(item, 'name')}".`); return { name: attr(item, 'name'), id: attr(item, 'sheetId'), path, state: item.attrs.state }; });
    const activeTab = Number(attr(child(child(workbook, 'bookViews'), 'workbookView'), 'activeTab', '0'));
    const [stylesXml, stringsXml, themeXml] = await Promise.all([read('xl/styles.xml'), read('xl/sharedStrings.xml'), read('xl/theme/theme1.xml')]);
    return new OoxmlWorkbook(zip, sheets, Math.min(Math.max(activeTab, 0), Math.max(0, sheets.length - 1)), themeColors(themeXml), parseStyles(stylesXml), stringsXml ? children(child(parseXml(stringsXml), 'sst'), 'si') : []);
  }
  async loadSheet(index: number): Promise<SheetModel> {
    const info = this.sheets[index]; if (!info) throw new Error(`Unknown worksheet index: ${index}`);
    const cached = this.cache.get(info.id); if (cached) return cached;
    const pending = this.inFlight.get(info.id); if (pending) return pending;
    const entry = this.zip.file(info.path); if (!entry) throw new Error(`Worksheet "${info.name}" XML is missing.`);
    const task = (async () => {
      const sheet = this.parseSheet(parseXml(await entry.async('text')), info.name);
      this.cache.set(info.id, sheet);
      if (this.cache.size > 8) this.cache.delete(this.cache.keys().next().value!);
      return sheet;
    })();
    this.inFlight.set(info.id, task);
    try { return await task; } finally { this.inFlight.delete(info.id); }
  }
  getThemeColors(): string[] { return this.theme; }
  private parseSheet(document: XmlNode, name: string): SheetModel {
    const root = child(document, 'worksheet'); const warnings: string[] = [];
    const dimension = /([A-Z]+)(\d+):([A-Z]+)(\d+)/i.exec(attr(child(root, 'dimension'), 'ref'));
    let rowCount = dimension ? Number(dimension[4]) : 0; let colCount = dimension ? columnNumber(dimension[3]) : 0;
    const cols: SheetModel['cols'] = []; const defaultWidth = Number(attr(child(root, 'sheetFormatPr'), 'defaultColWidth', '10')) || 10;
    for (const item of children(child(root, 'cols'), 'col')) for (let i = Number(item.attrs.min); i <= Number(item.attrs.max); i++) cols[i - 1] = { index: i, width: Number(attr(item, 'width', String(defaultWidth))), hidden: boolAttr(item, 'hidden'), outlineLevel: Number(attr(item, 'outlineLevel', '0')) };
    const rows: SheetModel['rows'] = []; const cells: SheetModel['cells'] = []; const sheetData = child(root, 'sheetData');
    for (const rowNode of children(sheetData, 'row')) {
      const rowIndex = Number(attr(rowNode, 'r')); if (!rowIndex) continue;
      rowCount = Math.max(rowCount, rowIndex);
      rows[rowIndex - 1] = { index: rowIndex, height: Number(attr(rowNode, 'ht', attr(child(root, 'sheetFormatPr'), 'defaultRowHeight', '15'))), hidden: boolAttr(rowNode, 'hidden'), outlineLevel: Number(attr(rowNode, 'outlineLevel', '0')) };
      for (const cellNode of children(rowNode, 'c')) {
        const address = cellAddress(attr(cellNode, 'r')); if (!address) continue;
        rowCount = Math.max(rowCount, address.row); colCount = Math.max(colCount, address.col);
        const style = this.styles[Number(attr(cellNode, 's', '0'))] ?? {};
        const type = attr(cellNode, 't'); const valueNode = child(cellNode, 'v'); const formula = child(cellNode, 'f');
        let value: string | undefined; let richText: RichTextRun[] | undefined;
        if (type === 's') { const shared = this.shared[Number(valueNode?.text)]; value = shared ? allText(child(shared, 't')) || children(shared, 'r').map((run) => allText(child(run, 't'))).join('') : undefined; if (shared && children(shared, 'r').length) richText = this.parseRichRuns(shared); }
        else if (type === 'inlineStr') { const inline = child(cellNode, 'is'); value = allText(inline ? child(inline, 't') : undefined) || (inline ? children(inline, 'r').map((run) => allText(child(run, 't'))).join('') : ''); if (inline && children(inline, 'r').length) richText = this.parseRichRuns(inline); }
        else if (type === 'e') value = valueNode?.text;
        else if (valueNode && valueNode.text !== '') value = type === 'str' ? valueNode.text : formatNumber(valueNode.text, style.numFmt);
        if (formula && value === undefined) warnings.push(`Cell ${attr(cellNode, 'r')}: formula has no cached result.`);
        const model = { row: address.row, col: address.col, value, richText, ...style };
        if (value !== undefined || richText || style.fill || style.font || style.border?.top || style.border?.right || style.border?.bottom || style.border?.left || style.horizontal || style.vertical || style.wrapText) cells.push(model);
      }
    }
    for (const item of children(child(root, 'mergeCells'), 'mergeCell')) {
      const match = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec(attr(item, 'ref'));
      if (match) {
        rowCount = Math.max(rowCount, Number(match[4]));
        colCount = Math.max(colCount, columnNumber(match[3]));
      }
    }
    if (rowCount > MAX_ROWS || colCount > MAX_COLUMNS) throw new Error(`Worksheet "${name}" exceeds the supported limit of ${MAX_ROWS} rows x ${MAX_COLUMNS} columns.`);
    const finalRows = Array.from({ length: rowCount }, (_, i) => rows[i] ?? { index: i + 1, height: 15, hidden: false, outlineLevel: 0 });
    const finalCols = Array.from({ length: colCount }, (_, i) => cols[i] ?? { index: i + 1, width: defaultWidth, hidden: false, outlineLevel: 0 });
    const mergedRanges = children(child(root, 'mergeCells'), 'mergeCell').flatMap((item) => { const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec(attr(item, 'ref')); return m ? [{ startRow: Number(m[2]), startCol: columnNumber(m[1]), endRow: Number(m[4]), endCol: columnNumber(m[3]) }] : []; });
    const outline = child(child(root, 'sheetPr'), 'outlinePr');
    return { name, rowCount, colCount, rows: finalRows, cols: finalCols, cells, mergedRanges, summaryBelow: !outline || !['0','false'].includes(attr(outline, 'summaryBelow', '1')), summaryRight: !outline || !['0','false'].includes(attr(outline, 'summaryRight', '1')), warnings };
  }
  private parseRichRuns(container: XmlNode): RichTextRun[] { return children(container, 'r').map((run) => ({ text: allText(child(run, 't')), ...fontModel(child(run, 'rPr') ?? undefined) })); }
}

export type WorkbookIndex = { sheets: Array<{ id: string; name: string; state?: string }>; activeSheet: number; warnings: string[]; themeColors: string[] };
export async function parseWorkbook(buffer: Buffer): Promise<WorkbookModel> {
  const book = await OoxmlWorkbook.open(buffer); const sheet = await book.loadSheet(book.activeSheet);
  return { sheets: [sheet], activeSheet: 0, warnings: [], themeColors: book.getThemeColors() };
}
