import * as yauzl from 'yauzl';
import { SaxesParser } from 'saxes';
import { createReadStream, promises as fs } from 'node:fs';
import { Readable } from 'node:stream';
import { createInflateRaw } from 'node:zlib';
import { CellBorderSide, CellModel, DimensionModel, MergeModel, RichTextRun, SheetInfo, SheetModel, WorkbookModel, MAX_COLS, MAX_ROWS } from './model';

const NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
type XmlNode = { name: string; attrs: Record<string, string>; text: string; children: XmlNode[] };

function xmlTree(input: AsyncIterable<Uint8Array>): Promise<XmlNode> {
  return new Promise((resolve, reject) => {
    const parser = new SaxesParser({ xmlns: true });
    const stack: XmlNode[] = [];
    let root: XmlNode | undefined;
    parser.on('opentag', tag => {
      const name = tag.local;
      const attrs: Record<string, string> = {};
      for (const [key, value] of Object.entries(tag.attributes)) attrs[key.split(':').pop()!] = typeof value === 'string' ? value : value.value;
      const node: XmlNode = { name, attrs, text: '', children: [] };
      if (stack.length) stack[stack.length - 1].children.push(node); else root = node;
      stack.push(node);
    });
    parser.on('text', value => { if (stack.length) stack[stack.length - 1].text += value; });
    parser.on('cdata', value => { if (stack.length) stack[stack.length - 1].text += value; });
    parser.on('closetag', () => { stack.pop(); });
    let settled = false;
    parser.on('end', () => { if (!settled) { settled = true; if (!root) reject(new Error('XML document is empty.')); else resolve(root); } });
    parser.on('error', error => { if (!settled) { settled = true; reject(error); } });
    void (async () => {
      try {
        const decoder = new TextDecoder();
        for await (const chunk of input) parser.write(decoder.decode(chunk, { stream: true }));
        parser.write(decoder.decode());
        parser.close();
      } catch (e) { if (!settled) { settled = true; reject(e); } }
    })();
  });
}

function descendants(node: XmlNode, name: string): XmlNode[] {
  const result: XmlNode[] = [];
  for (const child of node.children) { if (child.name === name) result.push(child); result.push(...descendants(child, name)); }
  return result;
}
function child(node: XmlNode, name: string): XmlNode | undefined { return node.children.find(c => c.name === name); }
function attr(node: XmlNode | undefined, key: string, fallback = ''): string { return node?.attrs[key] ?? fallback; }
function bool(value: string): boolean { return value === '1' || value === 'true'; }

function openZip(uriPath: string): Promise<yauzl.ZipFile> {
  return new Promise((resolve, reject) => yauzl.open(uriPath, { lazyEntries: true, autoClose: false, decodeStrings: true, validateEntrySizes: true }, (err, zip) => err || !zip ? reject(err ?? new Error('Unable to open workbook.')) : resolve(zip)));
}
type EntryIndex = Map<string,yauzl.Entry>;
function scanEntries(zip:yauzl.ZipFile):Promise<EntryIndex> {
  return new Promise((resolve,reject)=>{
    const index:EntryIndex=new Map();
    const onEntry=(entry:yauzl.Entry)=>{index.set(entry.fileName,entry);zip.readEntry();};
    const onError=(error:Error)=>{zip.removeListener('entry',onEntry);reject(error);};
    zip.once('end',()=>{zip.removeListener('entry',onEntry);zip.removeListener('error',onError);resolve(index);});
    zip.on('entry',onEntry);zip.once('error',onError);zip.readEntry();
  });
}
async function inflateEntry(path:string,entry:yauzl.Entry):Promise<XmlNode> {
  const handle=await fs.open(path,'r');
  try {
    const header=Buffer.alloc(30);await handle.read(header,0,30,entry.relativeOffsetOfLocalHeader);
    if(header.readUInt32LE(0)!==0x04034b50)throw new Error(`Invalid local ZIP header for ${entry.fileName}`);
    const offset=entry.relativeOffsetOfLocalHeader+30+header.readUInt16LE(26)+header.readUInt16LE(28);
    if(entry.compressedSize===0)return xmlTree(Readable.toWeb(Readable.from([])) as AsyncIterable<Uint8Array>);
    const raw=createReadStream(path,{start:offset,end:offset+entry.compressedSize-1});
    const stream=entry.compressionMethod===0?raw:entry.compressionMethod===8?raw.pipe(createInflateRaw()):undefined;
    if(!stream)throw new Error(`Unsupported ZIP compression method ${entry.compressionMethod} in ${entry.fileName}`);
    return await xmlTree(Readable.toWeb(stream) as AsyncIterable<Uint8Array>);
  } finally { await handle.close(); }
}
async function parseEntries(path:string,index:EntryIndex,names:string[],required:string[]=[]):Promise<Map<string,XmlNode>> {
  const result=new Map<string,XmlNode>();
  for(const name of names){const entry=index.get(name);if(!entry){if(required.includes(name))throw new Error(`Workbook entry not found: ${name}`);continue;}result.set(name,await inflateEntry(path,entry));}
  return result;
}
function resolvePart(source: string, target: string): string {
  const base = source.split('/').slice(0, -1);
  for (const piece of target.replace(/\\/g, '/').split('/')) {
    if (piece === '..') base.pop(); else if (piece && piece !== '.') base.push(piece);
  }
  return base.join('/');
}
function colNumber(ref: string): number {
  const letters = /^([A-Z]+)/i.exec(ref)?.[1]?.toUpperCase(); if (!letters) return 0;
  let n = 0; for (const ch of letters) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1;
}
function cellCoord(ref: string): { row: number; col: number } {
  const m = /^([A-Z]+)(\d+)$/i.exec(ref);
  if (!m) throw new Error(`Invalid cell reference: ${ref}`);
  return { row: Number(m[2]) - 1, col: colNumber(m[1]) };
}
function parseColor(node?: XmlNode): string | undefined {
  if (!node) return undefined;
  const rgb = attr(node, 'rgb'); if (rgb) return `#${rgb.slice(-6)}`;
  const indexed = Number(attr(node, 'indexed', '-1'));
  const palette = ['#000000','#FFFFFF','#FF0000','#00FF00','#0000FF','#FFFF00','#FF00FF','#00FFFF','#000000','#FFFFFF','#FF0000','#00FF00','#0000FF','#FFFF00','#FF00FF','#00FFFF','#800000','#008000','#000080','#808000','#800080','#008080','#C0C0C0','#808080','#9999FF','#993366','#FFFFCC','#CCFFFF','#660066','#FF8080','#0066CC','#CCCCFF','#000080','#FF00FF','#FFFF00','#00FFFF','#800080','#800000','#008080','#0000FF','#00CCFF','#CCFFFF','#CCFFCC','#FFFF99','#99CCFF','#FF99CC','#CC99FF','#FFCC99','#3366FF','#33CCCC','#99CC00','#FFCC00','#FF9900','#FF6600','#666699','#969696','#003366','#339966','#003300','#333300','#993300','#993366','#333399','#333333'];
  if (indexed >= 0 && indexed < palette.length) return palette[indexed];
  const theme = Number(attr(node, 'theme', '-1'));
  const themes = ['#FFFFFF','#000000','#E7E6E6','#44546A','#4472C4','#ED7D31','#A5A5A5','#FFC000','#5B9BD5','#70AD47','#0563C1','#954F72'];
  if (theme < 0) return undefined;
  if(theme>=themes.length)return undefined;
  const tint = Number(attr(node, 'tint', '0'));
  if (!tint) return themes[theme];
  const hex = themes[theme].slice(1); const rgbc = [0,2,4].map(i => parseInt(hex.slice(i,i+2),16));
  const adjusted = rgbc.map(c => Math.round(tint < 0 ? c * (1 + tint) : c * (1 - tint) + 255 * tint));
  return `#${adjusted.map(c => Math.max(0,Math.min(255,c)).toString(16).padStart(2,'0')).join('')}`;
}
function richRuns(node: XmlNode): RichTextRun[] {
  return node.children.filter(c => c.name === 'r').map(run => {
    const props = child(run, 'rPr'); const font = child(props ?? { name:'',attrs:{},text:'',children:[] }, 'rFont');
    const size = Number(attr(child(props ?? {name:'',attrs:{},text:'',children:[]}, 'sz'), 'val'));
    return { text: child(run,'t')?.text ?? '', color: parseColor(child(props ?? {name:'',attrs:{},text:'',children:[]},'color')),
      bold: props?.children.some(x => x.name === 'b' && attr(x,'val','1')!=='0'), italic: props?.children.some(x => x.name === 'i' && attr(x,'val','1')!=='0'),
      underline: props?.children.some(x => x.name === 'u' && attr(x,'val','single')!=='none'), strike: props?.children.some(x => x.name === 'strike' && attr(x,'val','1')!=='0'),
      fontSize: size || undefined, fontName: font ? attr(font,'val') : undefined };
  });
}
function sharedStringRuns(node:XmlNode):RichTextRun[] {
  const runs=richRuns(node);
  if(runs.length)return runs;
  const text=textNode(node);
  return text?[{text}]:[];
}
function textNode(node: XmlNode): string {
  // Shared strings may contain phonetic guide text (`rPh/t`). It is metadata
  // for ruby annotations and must not be appended to the visible cell value.
  const collect=(current:XmlNode):string=>{
    if(current.name==='rPh'||current.name==='phoneticPr')return '';
    if(current.name==='t')return current.text;
    return current.children.map(collect).join('');
  };
  return collect(node);
}

interface StyleDef { fillId: number; borderId: number; fontId: number; numFmtId:number; alignment: Record<string,string>; }
interface Styles { xfs: StyleDef[]; fills: (string | undefined)[]; borders: Record<string, CellBorderSide>[]; fonts: Array<Partial<RichTextRun>>; numFmts:Map<number,string>; }
function parseStyles(root?: XmlNode): Styles {
  const numFmts=new Map<number,string>([[0,'General'],[1,'0'],[2,'0.00'],[3,'#,##0'],[4,'#,##0.00'],[9,'0%'],[10,'0.00%'],[14,'m/d/yy'],[15,'d-mmm-yy'],[16,'d-mmm'],[17,'mmm-yy'],[18,'h:mm AM/PM'],[19,'h:mm:ss AM/PM'],[20,'h:mm'],[21,'h:mm:ss'],[22,'m/d/yy h:mm']]);
  if (!root) return { xfs: [], fills: [], borders: [], fonts: [], numFmts };
  const fills = (child(root,'fills')?.children ?? []).filter(n=>n.name==='fill').map(n=>{const pattern=child(n,'patternFill');if(!pattern||attr(pattern,'patternType','solid')==='none')return undefined;return parseColor(child(pattern,'fgColor'))??parseColor(child(pattern,'bgColor'));});
  const fonts = (child(root,'fonts')?.children ?? []).filter(n=>n.name==='font').map(n=>({bold:!!child(n,'b'),italic:!!child(n,'i'),underline:!!child(n,'u'),strike:!!child(n,'strike'),fontSize:Number(attr(child(n,'sz'),'val'))||undefined,fontName:attr(child(n,'name'),'val')||undefined,color:parseColor(child(n,'color'))}));
  const borders = (child(root,'borders')?.children ?? []).filter(n=>n.name==='border').map(n=>{
    const out: Record<string,CellBorderSide> = {};
    for(const side of ['top','right','bottom','left']) { const x=child(n,side); if(x && (x.attrs.style || child(x,'color'))) out[side]={style:attr(x,'style'),color:parseColor(child(x,'color'))}; }
    return out;
  });
  for(const n of child(root,'numFmts')?.children??[])if(n.name==='numFmt')numFmts.set(Number(attr(n,'numFmtId')),attr(n,'formatCode'));
  const xfs = (child(root,'cellXfs')?.children ?? []).filter(n=>n.name==='xf').map(n=>({fillId:Number(attr(n,'fillId','0')),borderId:Number(attr(n,'borderId','0')),fontId:Number(attr(n,'fontId','0')),numFmtId:Number(attr(n,'numFmtId','0')),alignment:child(n,'alignment')?.attrs ?? {}}));
  return { xfs, fills, borders, fonts, numFmts };
}
function formatNumber(value:string,formatCode:string|undefined):string {
  const number=Number(value);if(!Number.isFinite(number)||!formatCode)return value;
  const section=formatCode.split(';')[0].replace(/\\./g,'').replace(/"[^"]*"/g,'').replace(/\[[^\]]*\]/g,'');
  const decimals=section.includes('.')?(section.split('.')[1].match(/[0#?]+/)?.[0].length??0):0;
  if(section.includes('%'))return `${(number*100).toFixed(Math.min(decimals,10))}%`;
  if(/[ymd]/i.test(section)&&number>=0&&number<2958466){const date=new Date(Date.UTC(1899,11,30)+number*86400000);if(/[hs]/i.test(section))return date.toISOString().replace('T',' ').slice(0,19);return `${date.getUTCFullYear()}-${String(date.getUTCMonth()+1).padStart(2,'0')}-${String(date.getUTCDate()).padStart(2,'0')}`;}
  return number.toLocaleString('en-US',{minimumFractionDigits:decimals,maximumFractionDigits:decimals,useGrouping:section.includes(',')});
}
function parseSheet(root: XmlNode, name: string, shared: string[], sharedRuns:RichTextRun[][], styles: Styles, warnings: string[]): SheetModel {
  const sheetData = child(root,'sheetData'); const cells: CellModel[]=[]; const rowMeta: DimensionModel[]=[]; const colMeta: DimensionModel[]=[];
  const format=child(root,'sheetFormatPr');
  const defaultRowHeight=Number(attr(format,'defaultRowHeight','15'))*4/3;
  const baseColWidth=Number(attr(format,'defaultColWidth','8.43'));
  const defaultColWidth=baseColWidth*7+5;
  const rowNodes = sheetData?.children.filter(n=>n.name==='row') ?? [];
  for(const r of rowNodes) {
    const row = Number(attr(r,'r','1')) - 1;
    if(row<0||row>=MAX_ROWS)continue;
    const rowStyleIndex=Number(attr(r,'s','0'));const rowStyle=styles.xfs[rowStyleIndex];
    rowMeta.push({index:row,size:Number(attr(r,'ht',attr(format,'defaultRowHeight','15')))*4/3,hidden:bool(attr(r,'hidden')),outline:Number(attr(r,'outlineLevel','0')),style:rowStyleIndex||undefined,fill:styles.fills[rowStyle?.fillId??0],borders:styles.borders[rowStyle?.borderId??0]});
    for(const c of r.children.filter(n=>n.name==='c')) {
      const coord=cellCoord(attr(c,'r')); const styleIndex=Number(attr(c,'s','0')); const style=styles.xfs[styleIndex];
      if(coord.row>=MAX_ROWS||coord.col>=MAX_COLS)continue;
      const type=attr(c,'t'); let value=''; let runs:RichTextRun[]|undefined;
      if(type==='inlineStr') { const is=child(c,'is'); runs=is?richRuns(is):[]; value=runs.length?runs.map(x=>x.text).join(''):is?textNode(is):''; }
      else { const v=child(c,'v'); value=v?.text ?? ''; if(type==='s' && value) {const stringIndex=Number(value);value=shared[stringIndex] ?? '';runs=sharedRuns[stringIndex]?.map(run=>({...run}))} else if(type==='b') value=value==='1'?'TRUE':'FALSE'; else if(type!=='str'&&type!=='e'&&value) value=formatNumber(value,styles.numFmts.get(style?.numFmtId??0)); }
      value=value.replace(/^[ \t\r\n　]+|[ \t\r\n　]+$/g,'');
      if(runs) {
        runs=runs.map(x=>({...x}));
        const first=runs.findIndex(x=>x.text.length>0);let last=-1;for(let i=runs.length-1;i>=0;i--)if(runs[i].text.length){last=i;break;}
        if(first>=0){runs[first].text=runs[first].text.replace(/^[ \t\r\n　]+/g,'');runs[last].text=runs[last].text.replace(/[ \t\r\n　]+$/g,'');}
        runs=runs.filter(x=>x.text.length>0);if(!runs.length)runs=undefined;
      }
      if(value && style?.fontId) { const font=styles.fonts[style.fontId]; if(font && !runs) runs=[{text:value,...font}]; }
      const fill=styles.fills[style?.fillId ?? 0]; const borders=styles.borders[style?.borderId ?? 0];
      const alignment=style?.alignment ?? {};
      if(value || styleIndex!==0) cells.push({ ...coord, text:value, runs, style:styleIndex, fill, borders, horizontal:alignment.horizontal, vertical:alignment.vertical, wrap:bool(alignment.wrapText ?? '0'), shrinkToFit:bool(alignment.shrinkToFit??'0') });
    }
  }
  const cols=child(root,'cols')?.children.filter(n=>n.name==='col') ?? [];
  for(const c of cols) { const from=Number(attr(c,'min','1'))-1,to=Math.min(MAX_COLS-1,Number(attr(c,'max',attr(c,'min','1')))-1); for(let i=Math.max(0,from);i<=to;i++) colMeta.push({index:i,size:Number(attr(c,'width','8.43'))*7+5,hidden:bool(attr(c,'hidden')),outline:Number(attr(c,'outlineLevel','0'))}); }
  const merges:MergeModel[]=[];
  for(const m of descendants(root,'mergeCell')) { const [a,b]=attr(m,'ref').split(':'); if(!a||!b) continue; const start=cellCoord(a),end=cellCoord(b); if(end.row>=MAX_ROWS||end.col>=MAX_COLS)continue; merges.push({startRow:start.row,startCol:start.col,endRow:end.row,endCol:end.col}); }
  const maxRow=Math.max(-1,...cells.map(x=>x.row),...merges.map(x=>x.endRow));
  const maxCol=Math.max(-1,...cells.map(x=>x.col),...merges.map(x=>x.endCol));
  const summaryBelow=attr(child(root,'sheetPr')&&child(child(root,'sheetPr')!,'outlinePr'),'summaryBelow','1')!=='0';
  const summaryRight=attr(child(root,'sheetPr')&&child(child(root,'sheetPr')!,'outlinePr'),'summaryRight','1')!=='0';
  if(maxRow+1>MAX_ROWS||maxCol+1>MAX_COLS) throw new Error(`Sheet “${name}” exceeds the supported range (${MAX_ROWS} rows × ${MAX_COLS} columns). Used range is ${maxRow+1} rows × ${maxCol+1} columns.`);
  return {name,rows:maxRow+1,cols:maxCol+1,cells,rowMeta,colMeta,merges,summaryBelow,summaryRight,warnings,defaultRowHeight,defaultColWidth};
}

export class WorkbookReader {
  private zip?: yauzl.ZipFile;
  private entryIndex:EntryIndex=new Map();
  private shared: string[]=[];
  private sharedRuns:RichTextRun[][]=[];
  private styles: Styles={xfs:[],fills:[],borders:[],fonts:[],numFmts:new Map()};
  private readonly cache=new Map<number,SheetModel>();
  readonly warnings:string[]=[];
  private constructor(private readonly uriPath:string,private readonly workbook:WorkbookModel){}

  static async open(uriPath:string):Promise<WorkbookReader> {
    const zip=await openZip(uriPath);
    try {
      const entryIndex=await scanEntries(zip);
      const common=await parseEntries(uriPath,entryIndex,['xl/workbook.xml','xl/_rels/workbook.xml.rels','xl/styles.xml','xl/sharedStrings.xml'],['xl/workbook.xml','xl/_rels/workbook.xml.rels']);
      const wb=common.get('xl/workbook.xml'); const relRoot=common.get('xl/_rels/workbook.xml.rels');
      const rels=new Map<string,string>();
      for(const rel of descendants(relRoot!,'Relationship')) { if(attr(rel,'TargetMode')==='External') continue; rels.set(attr(rel,'Id'),resolvePart('xl/workbook.xml',attr(rel,'Target'))); }
      const sheets:SheetInfo[]=[]; const sheetNodes=descendants(wb!,'sheet');
      for(const sh of sheetNodes) { const id=sh.attrs['r:id'] ?? sh.attrs.id; const target=rels.get(id); if(!target) continue; sheets.push({name:attr(sh,'name','Sheet'),path:target,state:attr(sh,'state','visible')}); }
      if(!sheets.length) throw new Error('Workbook contains no readable worksheets.');
      const activeId=Number(attr(descendants(wb!,'workbookView')[0],'activeTab','0'));
      const reader=new WorkbookReader(uriPath,{sheets,activeSheet:activeId<sheets.length?activeId:0,warnings:[]}); reader.zip=zip;reader.entryIndex=entryIndex;
      const stylesRoot=common.get('xl/styles.xml'); reader.styles=parseStyles(stylesRoot);
      const stringsRoot=common.get('xl/sharedStrings.xml');
      if(stringsRoot) for(const si of stringsRoot.children.filter(x=>x.name==='si')) {reader.shared.push(textNode(si));reader.sharedRuns.push(sharedStringRuns(si));}
      return reader;
    } catch(e) { zip.close(); throw e; }
  }
  get model():WorkbookModel{return this.workbook;}
  async loadSheet(index:number):Promise<SheetModel> {
    const cached=this.cache.get(index); if(cached) return cached;
    const sheet=this.workbook.sheets[index]; if(!sheet) throw new Error(`Unknown sheet index: ${index}`);
    if(!this.zip) throw new Error('Workbook is closed.');
    const parts=await parseEntries(this.uriPath,this.entryIndex,[sheet.path],[sheet.path]);
    const root=parts.get(sheet.path);
    const model=parseSheet(root!,sheet.name,this.shared,this.sharedRuns,this.styles,this.warnings);
    this.cache.set(index,model); while(this.cache.size>4) this.cache.delete(this.cache.keys().next().value!);
    return model;
  }
  dispose():void { this.zip?.close(); this.zip=undefined; this.cache.clear(); this.shared=[]; }
}
