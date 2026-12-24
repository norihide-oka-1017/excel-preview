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
function applyDefaultRunColor(runs:RichTextRun[]|undefined,color:string|undefined):RichTextRun[]|undefined {
  if(!runs||!color)return runs;
  return runs.map(run=>({...run,color:run.color??color}));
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
      if(value && style?.fontId) { const font=styles.fonts[style.fontId]; if(font){if(!runs)runs=[{text:value,...font}];else runs=applyDefaultRunColor(runs,font.color);} }
      const fill=styles.fills[style?.fillId ?? 0]; const borders=styles.borders[style?.borderId ?? 0];
      const alignment=style?.alignment ?? {};
      if(value || styleIndex!==0) cells.push({ ...coord, text:value, runs, style:styleIndex, fill, borders, horizontal:alignment.horizontal, vertical:alignment.vertical, wrap:bool(alignment.wrapText ?? '0'), shrinkToFit:bool(alignment.shrinkToFit??'0') });
    }
  }
  const cols=child(root,'cols')?.children.filter(n=>n.name==='col') ?? [];
  for(const c of cols) { const from=Number(attr(c,'min','1'))-1,to=Math.min(MAX_COLS-1,Number(attr(c,'max',attr(c,'min','1')))-1); for(let i=Math.max(0,from);i<=to;i++) colMeta.push({index:i,size:Number(attr(c,'width','8.43'))*7+5,hidden:bool(attr(c,'hidden')),outline:Number(attr(c,'outlineLevel','0'))}); }
  const merges:MergeModel[]=[];
  for(const m of descendants(root,'mergeCell')) { const [a,b]=attr(m,'ref').split(':'); if(!a||!b) continue; const start=cellCoord(a),end=cellCoord(b); if(end.row>=MAX_ROWS||end.col>=MAX_COLS)continue; merges.push({startRow:start.row,startCol:start.col,endRow:end.row,endCol:end.col}); }
  // Avoid spreading large worksheet arrays into Math.max arguments.
  let maxRow=-1,maxCol=-1;
  for(const cell of cells) { if(cell.row>maxRow)maxRow=cell.row; if(cell.col>maxCol)maxCol=cell.col; }
  for(const merge of merges) { if(merge.endRow>maxRow)maxRow=merge.endRow; if(merge.endCol>maxCol)maxCol=merge.endCol; }
  const summaryBelow=attr(child(root,'sheetPr')&&child(child(root,'sheetPr')!,'outlinePr'),'summaryBelow','1')!=='0';
  const summaryRight=attr(child(root,'sheetPr')&&child(child(root,'sheetPr')!,'outlinePr'),'summaryRight','1')!=='0';
  if(maxRow+1>MAX_ROWS||maxCol+1>MAX_COLS) throw new Error(`Sheet  E{name} Eexceeds the supported range (${MAX_ROWS} rows ÁE${MAX_COLS} columns). Used range is ${maxRow+1} rows ÁE${maxCol+1} columns.`);
  return {name,rows:maxRow+1,cols:maxCol+1,cells,rowMeta,colMeta,merges,summaryBelow,summaryRight,warnings,defaultRowHeight,defaultColWidth};
}

export class WorkbookReader {
  private zip?: yauzl.ZipFile;
  private entryIndex:EntryIndex=new Map();
  private shared: string[]=[];
  private sharedRuns:RichTextRun[][]=[];
  private styles: Styles={xfs:[],fills:[],borders:[],fonts:[],numFmts:new Map()};
  private readonly cache=new Map<number,SheetModel>();
  legacySheets?:SheetModel[];
  readonly warnings:string[]=[];
  private constructor(private readonly uriPath:string,private readonly workbook:WorkbookModel){}
  static fromLegacy(path:string,workbook:WorkbookModel):WorkbookReader{return new WorkbookReader(path,workbook);}

  static async open(uriPath:string):Promise<WorkbookReader> {
    const signature=Buffer.alloc(8);const file=await fs.open(uriPath,'r');try{await file.read(signature,0,8,0);}finally{await file.close();}
    if(signature.equals(Buffer.from('d0cf11e0a1b11ae1','hex')))return openLegacyWorkbook(uriPath);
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
    if(this.legacySheets)return this.legacySheets[index];
    if(!this.zip) throw new Error('Workbook is closed.');
    const parts=await parseEntries(this.uriPath,this.entryIndex,[sheet.path],[sheet.path]);
    const root=parts.get(sheet.path);
    const model=parseSheet(root!,sheet.name,this.shared,this.sharedRuns,this.styles,this.warnings);
    this.cache.set(index,model); while(this.cache.size>4) this.cache.delete(this.cache.keys().next().value!);
    return model;
  }
  dispose():void { this.zip?.close(); this.zip=undefined; this.cache.clear(); this.shared=[]; }
}

type BiffRecord={id:number;data:Buffer};
type BiffSheet={name:string;offset:number;state:number;type:number};
function compoundStreams(buffer:Buffer):Map<string,Buffer>{
  if(buffer.length<512||!buffer.subarray(0,8).equals(Buffer.from('d0cf11e0a1b11ae1','hex')))throw new Error('Invalid OLE Compound File header.');
  const sectorSize=1<<buffer.readUInt16LE(30),miniSectorSize=1<<buffer.readUInt16LE(32);if(sectorSize<512||sectorSize>4096)throw new Error('Unsupported OLE sector size.');
  const sector=(id:number)=>{const offset=(id+1)*sectorSize;if(offset<sectorSize||offset+sectorSize>buffer.length)throw new Error('Invalid OLE sector chain.');return buffer.subarray(offset,offset+sectorSize);};
  const FREE=0xffffffff,END=0xfffffffe,FAT=0xfffffffd,DIF=0xfffffffc;const fat:number[]=[];let difat:number[]=[];
  for(let i=0;i<109;i++){const x=buffer.readUInt32LE(76+i*4);if(x!==FREE)difat.push(x);}
  let next=buffer.readUInt32LE(68),difCount=buffer.readUInt32LE(72);for(let i=0;i<difCount;i++){const block=sector(next);for(let p=0;p<sectorSize-4;p+=4){const x=block.readUInt32LE(p);if(x!==FREE)difat.push(x);}next=block.readUInt32LE(sectorSize-4);}
  for(const id of difat.slice(0,buffer.readUInt32LE(44))){const block=sector(id);for(let p=0;p<sectorSize;p+=4)fat.push(block.readUInt32LE(p));}
  const readChain=(start:number,table:number[],limit=buffer.length):Buffer=>{const parts:Buffer[]=[];let id=start,total=0;const seen=new Set<number>();while(id!==END&&id!==FREE){if(id>=table.length||seen.has(id)||parts.length>buffer.length/sectorSize)throw new Error('Invalid or cyclic OLE stream chain.');seen.add(id);const part=sector(id);parts.push(part);total+=part.length;if(total>limit+sectorSize)throw new Error('OLE stream exceeds its declared size.');id=table[id];}return Buffer.concat(parts,total);};
  const directory=readChain(buffer.readUInt32LE(48),fat);const entries:Array<{name:string;type:number;start:number;size:number}>=[];
  for(let p=0;p+128<=directory.length;p+=128){const n=directory.readUInt16LE(p+64);if(n<2)continue;const name=directory.subarray(p,p+n-2).toString('utf16le');entries.push({name,type:directory[p+66],start:directory.readUInt32LE(p+116),size:Number(directory.readBigUInt64LE(p+120))});}
  const root=entries[0];const miniFat:Buffer=buffer.readUInt32LE(60)===END?Buffer.alloc(0):readChain(buffer.readUInt32LE(60),fat,buffer.readUInt32LE(64)*sectorSize);const miniTable:number[]=[];for(let p=0;p+4<=miniFat.length;p+=4)miniTable.push(miniFat.readUInt32LE(p));
  const miniStream=root&&root.size?readChain(root.start,fat,root.size).subarray(0,root.size):Buffer.alloc(0);const result=new Map<string,Buffer>();
  for(const e of entries){if(e.type!==2||!e.size)continue;const chain=e.size<buffer.readUInt32LE(56)?(()=>{const parts:Buffer[]=[];let id=e.start;const seen=new Set<number>();while(id!==END&&id!==FREE){if(id>=miniTable.length||seen.has(id))throw new Error('Invalid OLE mini stream chain.');seen.add(id);const off=id*miniSectorSize;parts.push(miniStream.subarray(off,off+miniSectorSize));id=miniTable[id];}return Buffer.concat(parts);})():readChain(e.start,fat,e.size);result.set(e.name,chain.subarray(0,e.size));}
  void FAT;void DIF;return result;
}
function records(buffer:Buffer,start=0,end=buffer.length):BiffRecord[]{const out:BiffRecord[]=[];for(let p=start;p+4<=end;){const id=buffer.readUInt16LE(p),n=buffer.readUInt16LE(p+2);if(p+4+n>end)break;out.push({id,data:buffer.subarray(p+4,p+4+n)});p+=4+n;if(id===0x000a)break;}return out;}
function biffString(b:Buffer,p:number,chars:number,flags:number):{text:string;next:number}{const wide=!!(flags&1),rich=!!(flags&8),ext=!!(flags&4);let runs=0,extLen=0;if(rich){runs=b.readUInt16LE(p);p+=2;}if(ext){extLen=b.readUInt32LE(p);p+=4;}const byteLen=chars*(wide?2:1);let text=b.subarray(p,p+byteLen).toString(wide?'utf16le':'latin1');p+=byteLen+runs*4+extLen;return{text,next:p};}
function parseBiffString(data:Buffer):string{if(data.length<3)return '';const chars=data.readUInt16LE(0),flags=data[2];try{return biffString(data,3,chars,flags).text;}catch{return '';}}
const BIFF_DEFAULT_COLORS=['#000000','#FFFFFF','#FF0000','#00FF00','#0000FF','#FFFF00','#FF00FF','#00FFFF','#800000','#008000','#000080','#808000','#800080','#008080','#C0C0C0','#808080','#9999FF','#993366','#FFFFCC','#CCFFFF','#660066','#FF8080','#0066CC','#CCCCFF','#000080','#FF00FF','#FFFF00','#00FFFF','#800080','#800000','#008080','#0000FF','#00CCFF','#CCFFFF','#CCFFCC','#FFFF99','#99CCFF','#FF99CC','#CC99FF','#FFCC99','#3366FF','#33CCCC','#99CC00','#FFCC00','#FF9900','#FF6600','#666699','#969696','#003366','#339966','#003300','#333300','#993300','#993366','#333399','#333333'];
function biffColor(index:number,palette:string[]=BIFF_DEFAULT_COLORS):string|undefined{if(index===0x40||index===0x7f)return '#000000';if(index===0x41)return '#FFFFFF';return palette[index&0x7f];}
function biffFontColor(index:number,palette:string[]):string|undefined{if(index===0x7fff||index===9||index===10)return '#000000';return biffColor(index,palette);}
function biffBorderStyle(code:number):string|undefined{return [undefined,'thin','medium','dashed','dotted','thick','double','hair','mediumDashed','dashDot','mediumDashDot','dashDotDot','mediumDashDotDot','slantDashDot'][code];}
type BiffXf={font:number;fmt:number;align:number;fill:number;border:number;border2:number;fillColor:number;fillBackground:number;pattern:number;borderColors:number[]};
function biffBorders(f:BiffXf|undefined,palette:string[]):CellModel['borders']{if(!f)return undefined;const b1=f.border??0,edgeBits=[b1&15,(b1>>4)&15,(b1>>8)&15,(b1>>12)&15];const borders:NonNullable<CellModel['borders']>={};for(let i=0;i<4;i++){const kind=biffBorderStyle(edgeBits[i]);if(kind)borders[['left','right','top','bottom'][i] as 'left'|'right'|'top'|'bottom']={style:kind,color:biffColor(f.borderColors[i],palette)};}return Object.keys(borders).length?borders:undefined;}
function addBiffCell(cells:CellModel[],row:number,col:number,style:number,text:string,xfs:BiffXf[],fonts:Array<Partial<RichTextRun>>,palette:string[]):void{const f=xfs[style],font=fonts[f?.font??0],borders=biffBorders(f,palette);const fill=f?.pattern?biffColor(f.fillColor,palette):undefined;cells.push({row,col,text,style,runs:text&&font?[{text,...font}]:undefined,horizontal:['general','left','center','right','fill','justify','centerContinuous','distributed'][f?.align&7],vertical:['top','center','bottom','justify','distributed'][(f?.align>>4)&7],wrap:!!(f?.align&8),fill,borders});}
function isBiffDateFormat(fmt:number,formats:Map<number,string>):boolean{
  // BIFF built-in date/time format IDs (including locale-dependent variants).
  if([14,15,16,17,18,19,20,21,22,27,28,29,30,31,32,33,34,35,36,45,46,47,50,51,52,53,54,55,56,57,58].includes(fmt))return true;
  const code=formats.get(fmt);if(!code)return false;
  // Ignore quoted literals, escaped characters, and color/condition/locale brackets.
  const normalized=code.replace(/"(?:[^"]|"")*"/g,'').replace(/\\./g,'').replace(/\[[^\]]*\]/g,'').toLowerCase();
  return /[yd]/.test(normalized)||(/m/.test(normalized)&&(/[hs]/.test(normalized)||/[\\/.-]/.test(normalized)));
}
function biffFormat(value:number,fmt:number,formats:Map<number,string>):string{
  if(fmt===9)return `${value*100}%`;if(fmt===10)return `${(value*100).toFixed(2)}%`;
  if(isBiffDateFormat(fmt,formats)&&Number.isFinite(value)&&value>=0&&value<2958466){const date=new Date(Date.UTC(1899,11,30)+value*86400000);if(!Number.isFinite(date.getTime()))return String(value);const code=formats.get(fmt)??'';const time=/[hs]/i.test(code)||[18,19,20,21,22,45,46,47].includes(fmt);return time?date.toISOString().replace('T',' ').slice(0,19):`${date.getUTCFullYear()}-${String(date.getUTCMonth()+1).padStart(2,'0')}-${String(date.getUTCDate()).padStart(2,'0')}`;}
  if(fmt===1)return String(Math.trunc(value));if(fmt===2)return value.toFixed(2);if(fmt===3)return Math.trunc(value).toLocaleString('en-US');if(fmt===4)return value.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});return String(value);
}
async function openLegacyWorkbook(uriPath:string):Promise<WorkbookReader>{
  const data=await fs.readFile(uriPath),streams=compoundStreams(data),wb=streams.get('Workbook')??streams.get('Book');if(!wb)throw new Error('OLE file does not contain an Excel Workbook stream.');const rec=records(wb),sheets:BiffSheet[]=[];let sst:string[]=[];const formats=new Map<number,string>();let xf:BiffXf[]=[];let fonts:Array<Partial<RichTextRun>>=[],palette:string[]=[...BIFF_DEFAULT_COLORS];
  for(const r of rec)if(r.id===0x0092&&r.data.length>=2){const d=r.data,count=d.readUInt16LE(0),custom:string[]=[];for(let c=0;c<count&&2+c*4+3<d.length;c++){const p=2+c*4;custom.push(`#${[d[p],d[p+1],d[p+2]].map(v=>v.toString(16).padStart(2,'0')).join('').toUpperCase()}`);}palette=BIFF_DEFAULT_COLORS.slice(0,8).concat(custom);}
  for(let i=0;i<rec.length;i++){const r=rec[i],d=r.data;if(r.id===0x0085&&d.length>=8){const n=d[6],flag=d[7];let name='Sheet';try{name=biffString(d,8,n,flag&1?1:0).text;}catch{}sheets.push({name,offset:d.readUInt32LE(0),state:d[4],type:d[5]});}else if(r.id===0x00fc){const unique=d.readUInt32LE(4),arr:string[]=[];let p=8;for(let si=0;si<unique&&si<100000&&p+3<=d.length;si++){try{const n=d.readUInt16LE(p),flags=d[p+2],v=biffString(d,p+3,n,flags);arr.push(v.text);p=v.next;}catch{break;}}sst=arr;}
    else if(r.id===0x041e&&d.length>=3)formats.set(d.readUInt16LE(0),parseBiffString(d.subarray(2)));
    else if(r.id===0x0031&&d.length>=16){if(fonts.length===4)fonts.push({fontName:'Arial',fontSize:10,color:'#000000'});const height=d.readUInt16LE(0),options=d.readUInt16LE(2),color=d.readUInt16LE(4),underline=d[10],nameLen=d[14],nameFlags=d[15];let name='Arial';try{name=biffString(d,16,nameLen,nameFlags).text||name;}catch{}fonts.push({bold:(options&0x01)!==0,italic:(options&0x02)!==0,strike:(options&0x08)!==0,underline:underline!==0,fontSize:height/20||undefined,fontName:name,color:biffFontColor(color,palette)});}
    else if(r.id===0x0092&&d.length>=2){const count=d.readUInt16LE(0),custom:string[]=[];for(let c=0;c<count&&2+c*4+3<d.length;c++){const p=2+c*4;custom.push(`#${[d[p],d[p+1],d[p+2]].map(v=>v.toString(16).padStart(2,'0')).join('').toUpperCase()}`);}palette=BIFF_DEFAULT_COLORS.slice(0,8).concat(custom);}
    else if(r.id===0x00e0&&d.length>=20){const border1=d.readUInt32LE(10),border2=d.readUInt32LE(14),fillBits=d.readUInt16LE(18);xf.push({font:d.readUInt16LE(0),fmt:d.readUInt16LE(2),align:d.readUInt16LE(6),fill:d.readUInt16LE(14),border:border1,border2,fillColor:fillBits&0x7f,fillBackground:(fillBits>>7)&0x7f,pattern:(border2>>>26)&0x3f,borderColors:[(border1>>>16)&0x7f,(border1>>>23)&0x7f,(border2>>>0)&0x7f,(border2>>>7)&0x7f]});}
  }
  if(!sheets.length)throw new Error('Workbook contains no readable worksheets.');const reader=WorkbookReader.fromLegacy(uriPath,{sheets:sheets.map(s=>({name:s.name,path:String(s.offset),state:s.state===0?'visible':s.state===1?'hidden':'veryHidden'})),activeSheet:0,warnings:[]});reader.legacySheets=[];
  const formatsById=new Map<number,string>();for(const [id,format]of formats)formatsById.set(id,format);
  for(const info of sheets){const rs=records(wb,info.offset),cells:CellModel[]=[],rowMeta:DimensionModel[]=[],colMeta:DimensionModel[]=[],merges:MergeModel[]=[];let maxRow=-1,maxCol=-1,defaultRowHeight=20,defaultColWidth=64;const rows=new Map<number,DimensionModel>();
    let declaredRows=0,declaredCols=0;
    for(let i=0;i<rs.length;i++){const r=rs[i],d=r.data;if(r.id===0x0200&&d.length>=10){declaredRows=Math.min(MAX_ROWS,d.readUInt32LE(0));declaredCols=Math.min(MAX_COLS,d.readUInt16LE(8));}
      else if(r.id===0x0208&&d.length>=16){const row=d.readUInt16LE(0),flags=d.readUInt16LE(12),rowStyle=d.readUInt16LE(14)&0x0fff;if(row<MAX_ROWS){rows.set(row,{index:row,size:(d.readUInt16LE(6)||300)/20*4/3,hidden:!!(flags&0x20),outline:flags&7,style:rowStyle||undefined,fill:xf[rowStyle]?.pattern?biffColor(xf[rowStyle].fillColor,palette):undefined,borders:biffBorders(xf[rowStyle],palette)});}}
      else if(r.id===0x007d&&d.length>=12){const a=d.readUInt16LE(0),z=d.readUInt16LE(2),width=d.readUInt16LE(4)*7/256+5,flags=d.readUInt16LE(8);for(let c=a;c<=z&&c<MAX_COLS;c++)colMeta.push({index:c,size:width,hidden:!!(flags&1),outline:(flags>>8)&7,style:d.readUInt16LE(10)||undefined,fill:xf[d.readUInt16LE(10)]?.pattern?biffColor(xf[d.readUInt16LE(10)].fillColor,palette):undefined,borders:biffBorders(xf[d.readUInt16LE(10)],palette)});}
      else if(r.id===0x00e5&&d.length>=2){const n=d.readUInt16LE(0);for(let j=0;j<n&&d.length>=2+(j+1)*8;j++){const p=2+j*8,sr=d.readUInt16LE(p),er=d.readUInt16LE(p+2),sc=d.readUInt16LE(p+4),ec=d.readUInt16LE(p+6);if(er<MAX_ROWS&&ec<MAX_COLS)merges.push({startRow:sr,startCol:sc,endRow:er,endCol:ec});}}
      else if(r.id===0x00bd&&d.length>=12){const row=d.readUInt16LE(0),firstCol=d.readUInt16LE(2),lastCol=d.readUInt16LE(d.length-2);if(row>=MAX_ROWS||firstCol>=MAX_COLS||lastCol<firstCol||lastCol>=MAX_COLS)continue;const cellCount=lastCol-firstCol+1;if(d.length!==6+cellCount*6)continue;for(let p=4,col=firstCol;col<=lastCol;p+=6,col++){const style=d.readUInt16LE(p),rk=d.readUInt32LE(p+2);let value:number;if(rk&2)value=rk>>2;else{const tmp=Buffer.alloc(8);tmp.writeUInt32LE(rk&0xfffffffc,4);value=tmp.readDoubleLE(0);}if(rk&1)value/=100;const fmt=xf[style]?.fmt??0;addBiffCell(cells,row,col,style,fmt===0?String(value):biffFormat(value,fmt,formatsById),xf,fonts,palette);}maxRow=Math.max(maxRow,row);maxCol=Math.max(maxCol,lastCol);continue;}else if([0x0201,0x00be,0x0204,0x00fd,0x0203,0x027e,0x0006].includes(r.id)&&d.length>=6){const row=d.readUInt16LE(0),col=d.readUInt16LE(2),style=d.readUInt16LE(4);if(row>=MAX_ROWS||col>=MAX_COLS)continue;if(r.id===0x00be&&d.length>=8){const last=d.readUInt16LE(d.length-2);for(let p=4,c=col;c<=last&&p+2<d.length-2;c++,p+=2)addBiffCell(cells,row,c,d.readUInt16LE(p),'' ,xf,fonts,palette);maxRow=Math.max(maxRow,row);maxCol=Math.max(maxCol,last);continue;}if(r.id===0x0201){addBiffCell(cells,row,col,style,'',xf,fonts,palette);maxRow=Math.max(maxRow,row);maxCol=Math.max(maxCol,col);continue;}let text='';if(r.id===0x00fd&&d.length>=10)text=sst[d.readUInt32LE(6)]??'';else if(r.id===0x0204&&d.length>=9){const n=d[6],flag=d[7];try{text=biffString(d,8,n,flag&1?1:0).text;}catch{}}else if(r.id===0x0203&&d.length>=14)text=biffFormat(d.readDoubleLE(6),xf[style]?.fmt??0,formatsById);else if(r.id===0x027e&&d.length>=10){const rk=d.readUInt32LE(6),fmt=xf[style]?.fmt??0;let v:number;if(rk&2)v=(rk>>2)<<0;else{const tmp=Buffer.alloc(8);tmp.writeUInt32LE(rk&0xfffffffc,4);v=tmp.readDoubleLE(0);}if(rk&1)v/=100;text=fmt===0?String(v):biffFormat(v,fmt,formatsById);}else if(r.id===0x0006&&d.length>=14){const v=d.readDoubleLE(6);text=biffFormat(v,xf[style]?.fmt??0,formatsById);}else if(r.id===0x00bd&&d.length>=6){const last=d.readUInt16LE(4);for(let p=6,c=col;c<=last&&p+2<=d.length;c++,p+=6){const ix=d.readUInt16LE(p),v=d.readDoubleLE(p+2);addBiffCell(cells,row,c,ix,biffFormat(v,xf[ix]?.fmt??0,formatsById),xf,fonts,palette);}maxRow=Math.max(maxRow,row);maxCol=Math.max(maxCol,last);continue;}
        addBiffCell(cells,row,col,style,text,xf,fonts,palette);maxRow=Math.max(maxRow,row);maxCol=Math.max(maxCol,col);
      }
    }
    rowMeta.push(...rows.values());maxRow=Math.max(maxRow,...merges.map(m=>m.endRow),declaredRows-1);maxCol=Math.max(maxCol,...merges.map(m=>m.endCol),declaredCols-1);reader.legacySheets.push({name:info.name,rows:maxRow+1,cols:maxCol+1,cells,rowMeta,colMeta,merges,summaryBelow:true,summaryRight:true,warnings:['Legacy .xls preview supports core BIFF8 cells and basic formatting.'],defaultRowHeight,defaultColWidth});
  }
  return reader;
}
