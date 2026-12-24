import { CellModel, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, DimensionModel, MergeModel, SheetModel, WorkbookModel } from './model';

declare function acquireVsCodeApi():{postMessage(message:unknown):void;};
const vscode=acquireVsCodeApi();
const canvas=document.querySelector<HTMLCanvasElement>('#sheet')!;
const sheetSpace=document.querySelector<HTMLElement>('#sheetSpace')!;
const context=canvas.getContext('2d')!;
const tabs=document.querySelector<HTMLElement>('#tabs')!;
const loading=document.querySelector<HTMLElement>('#loading')!;
const errorBox=document.querySelector<HTMLElement>('#error')!;
const status=document.querySelector<HTMLElement>('#status')!;
const hiddenButton=document.querySelector<HTMLButtonElement>('#toggleHidden')!;
const gridlinesToggle=document.querySelector<HTMLInputElement>('#toggleGridlines')!;
const virtualScrollToggle=document.querySelector<HTMLInputElement>('#toggleVirtualScroll')!;
const viewport=document.querySelector<HTMLElement>('#viewport')!;
let workbook:WorkbookModel|undefined;
let sheet:SheetModel|undefined;
let cellsByRow:CellModel[][]=[];
let textColsByRow:number[][]=[];
let activeIndex=0;
let showHidden=false;
let showGridlines=false;
let virtualScroll=false;
const collapsedRows=new Set<number>(); const collapsedCols=new Set<number>();
const HEADER=20,ROW_GUTTER=38,OUTLINE=18, PADDING=4;
const TEXT_Y_OFFSET=6;

function setLoading(value:boolean):void { loading.hidden=!value; }
function setError(message:string):void { errorBox.textContent=message;errorBox.hidden=false; }
function indexMeta(items:DimensionModel[]):Map<number,DimensionModel>{return new Map(items.map(x=>[x.index,x]));}
function sizeFor(index:number,meta:Map<number,DimensionModel>,defaultSize:number):number { const item=meta.get(index);return item?item.size:defaultSize; }
function isHidden(index:number,meta:Map<number,DimensionModel>):boolean { return !showHidden&&!!meta.get(index)?.hidden; }
function outlineHidden(index:number,meta:Map<number,DimensionModel>,collapsed:Set<number>,summaryAtStart:boolean):boolean {
  for(const group of collapsed){ const depth=meta.get(group)?.outline??0;const after=index>group||(summaryAtStart&&index===group);if(after&&depth&&meta.get(index)?.outline&&meta.get(index)!.outline>=depth)return true; }
  return false;
}
function positions(count:number,meta:Map<number,DimensionModel>,defaultSize:number,collapsed:Set<number>,summaryAtStart=false):{start:number[];visible:boolean[]} {
  const start=new Array<number>(count+1);const visible=new Array<boolean>(count);let cursor=0;
  for(let i=0;i<count;i++){
    start[i]=cursor;
    const hidden=isHidden(i,meta)||outlineHidden(i,meta,collapsed,summaryAtStart);visible[i]=!hidden;
    if(!hidden)cursor+=sizeFor(i,meta,defaultSize);
  }
  start[count]=cursor;return{start,visible};
}
function boundsForMerge(row:number,col:number,merges:MergeModel[]):MergeModel|undefined {return merges.find(m=>row>=m.startRow&&row<=m.endRow&&col>=m.startCol&&col<=m.endCol);}
function displayIndex(index:number,positions:number[],visible:boolean[]):number { if(visible[index])return positions[index];let next=index+1;while(next<visible.length&&!visible[next])next++;return positions[next]; }
function drawBorder(x:number,y:number,w:number,h:number,side:string,style:string,color:string):void {
  const widths:Record<string,number>={hair:0.5,thin:1,medium:2,thick:3,double:3,dashed:1,dotted:1,dashDot:1};
  context.strokeStyle=color||'#000000';context.lineWidth=widths[style]??1;
  if(style==='dashed')context.setLineDash([4,3]);else if(style==='dotted')context.setLineDash([1,2]);else context.setLineDash([]);
  context.beginPath();
  if(side==='top'){context.moveTo(x,y);context.lineTo(x+w,y);}if(side==='bottom'){context.moveTo(x,y+h);context.lineTo(x+w,y+h);}
  if(side==='left'){context.moveTo(x,y);context.lineTo(x,y+h);}if(side==='right'){context.moveTo(x+w,y);context.lineTo(x+w,y+h);}
  if(style==='double'&&(side==='top'||side==='bottom')){const yy=side==='top'?y+3:y+h-3;context.moveTo(x,yy);context.lineTo(x+w,yy);}
  if(style==='double'&&(side==='left'||side==='right')){const xx=side==='left'?x+3:x+w-3;context.moveTo(xx,y);context.lineTo(xx,y+h);}
  context.stroke();context.setLineDash([]);
}
function fontString(run:CellModel['runs'] extends Array<infer U>|undefined?U:never,boldDefault=false,defaultSize=11):string {
  const r=run as {bold?:boolean;italic?:boolean;fontSize?:number;fontName?:string}|undefined;
  // Canvas CSS font sizes use CSS pixels. Excel stores font sizes in points.
  const px=((r?.fontSize??defaultSize)*96)/72;
  return `${r?.italic?'italic ':''}${r?.bold??boldDefault?'bold ':''}${px}px ${JSON.stringify(r?.fontName??'Arial')}`;
}
function drawRuns(runs:NonNullable<CellModel['runs']>,x:number,y:number,available:number,align:string,clipLeft:number,clipRight:number,clipTop:number,clipBottom:number,defaultSize=11):void {
  const total=runs.reduce((n,r)=>{context.font=fontString(r,false,defaultSize);return n+context.measureText(r.text).width;},0);
  // For right aligned runs, x is the right edge. Move left after each run.
  let cursor=align==='right'?x:align==='center'?x+(available-total)/2:x;
  context.save();context.beginPath();context.rect(clipLeft,clipTop,Math.max(0,clipRight-clipLeft),Math.max(0,clipBottom-clipTop));context.clip();context.textBaseline='alphabetic';
  for(const run of runs){context.font=fontString(run,false,defaultSize);context.fillStyle=run.color??'#000000';context.textAlign=align==='right'?'right':'left';context.fillText(run.text,cursor,y);const width=context.measureText(run.text).width;
    if(run.underline||run.strike){const left=align==='right'?cursor-width:cursor;const metrics=context.measureText('Mg');context.beginPath();context.lineWidth=1;if(run.underline){context.moveTo(left,y+Math.max(1,metrics.actualBoundingBoxDescent*.35));context.lineTo(left+width,y+Math.max(1,metrics.actualBoundingBoxDescent*.35));}if(run.strike){const strikeY=y-metrics.actualBoundingBoxAscent*.35;context.moveTo(left,strikeY);context.lineTo(left+width,strikeY);}context.strokeStyle=run.color??'#000000';context.stroke();}cursor+=align==='right'?-width:width;}
  context.restore();
}
function drawRichRuns(runs:NonNullable<CellModel['runs']>,x:number,y:number,clipLeft:number,clipRight:number,clipTop:number,clipBottom:number,defaultSize=11):void {
  context.save();context.beginPath();context.rect(clipLeft,clipTop,Math.max(0,clipRight-clipLeft),Math.max(0,clipBottom-clipTop));context.clip();context.textAlign='left';context.textBaseline='alphabetic';
  let cursor=x;
  for(const run of runs){context.font=fontString(run,false,defaultSize);context.fillStyle=run.color??'#000000';context.fillText(run.text,cursor,y);const width=context.measureText(run.text).width;const metrics=context.measureText('Mg');
    if(run.underline||run.strike){context.beginPath();context.lineWidth=1;context.strokeStyle=run.color??'#000000';if(run.underline){const underlineY=y+Math.max(1,metrics.actualBoundingBoxDescent*.35);context.moveTo(cursor,underlineY);context.lineTo(cursor+width,underlineY);}if(run.strike){const strikeY=y-metrics.actualBoundingBoxAscent*.35;context.moveTo(cursor,strikeY);context.lineTo(cursor+width,strikeY);}context.stroke();}
    cursor+=width;
  }
  context.restore();
}
function drawWrappedRuns(runs:NonNullable<CellModel['runs']>,x:number,y:number,clipLeft:number,clipRight:number,clipTop:number,clipBottom:number,defaultSize:number):void {
  context.save();context.beginPath();context.rect(clipLeft,clipTop,Math.max(0,clipRight-clipLeft),Math.max(0,clipBottom-clipTop));context.clip();context.textAlign='left';context.textBaseline='alphabetic';
  for(const run of runs){
    context.font=fontString(run,false,defaultSize);context.fillStyle=run.color??'#000000';context.fillText(run.text,x,y);
    const width=context.measureText(run.text).width,metrics=context.measureText('Mg');
    if(run.underline||run.strike){context.beginPath();context.lineWidth=1;context.strokeStyle=run.color??'#000000';if(run.underline){const yy=y+Math.max(1,metrics.actualBoundingBoxDescent*.35);context.moveTo(x,yy);context.lineTo(x+width,yy);}if(run.strike){const yy=y-metrics.actualBoundingBoxAscent*.35;context.moveTo(x,yy);context.lineTo(x+width,yy);}context.stroke();}
    x+=width;
  }
  context.restore();
}
function drawText(cell:CellModel,x:number,y:number,w:number,h:number,col:number,row:number,colPos:{start:number[];visible:boolean[]},rowPos:{start:number[];visible:boolean[]},originY:number):void {
  if(!cell.text)return;
  const merge=boundsForMerge(row,col,sheet!.merges);const endCol=merge?.endCol??col;const endRow=merge?.endRow??row;
  const right=colPos.start[endCol+1]+OUTLINE+ROW_GUTTER;const bottom=rowPos.start[endRow+1]+HEADER-originY;
  const direction=cell.horizontal??'general';const align=direction==='right'?'right':direction==='center'||direction==='centerContinuous'?'center':'left';
  const runs=cell.runs?.length?cell.runs:[{text:cell.text}];
  const paddingLeft=x+PADDING,paddingRight=x+w-PADDING;
  let clipLeft=paddingLeft,clipRight=paddingRight;
  if(!cell.wrap){
    if(align==='left'&&!cell.shrinkToFit) {let c=sheet!.cols;const textCols=textColsByRow[row]??[];let low=0,high=textCols.length;while(low<high){const mid=(low+high)>>>1;if(textCols[mid]<col+1)low=mid+1;else high=mid;}for(let i=low;i<textCols.length;i++){const candidate=textCols[i];if(candidate>=sheet!.cols)break;if(colPos.visible[candidate]){c=candidate;break;}}clipRight=c<sheet!.cols?colPos.start[c]+OUTLINE+ROW_GUTTER:Math.max(right,canvas.width);}
    else if(align==='right') {let c=-1;const textCols=textColsByRow[row]??[];let low=0,high=textCols.length;while(low<high){const mid=(low+high)>>>1;if(textCols[mid]<col)low=mid+1;else high=mid;}for(let i=low-1;i>=0;i--){const candidate=textCols[i];if(colPos.visible[candidate]){c=candidate;break;}}clipLeft=Math.max(0,c>=0?colPos.start[c+1]+OUTLINE+ROW_GUTTER:clipLeft);}
  }
  const defaultSize=11;context.font=fontString(runs[0],false,defaultSize);
  const metrics=context.measureText('Hg');
  const ascent=metrics.actualBoundingBoxAscent||12,descent=metrics.actualBoundingBoxDescent||3;
  const textHeight=ascent+descent;
  const vertical=cell.vertical??'bottom';
  const lineHeight=Math.max(14,Math.ceil(textHeight+2));
  let baseline=y+(h-textHeight)/2+ascent+TEXT_Y_OFFSET;
  if(vertical==='top')baseline=y+PADDING+ascent+TEXT_Y_OFFSET;
  else if(vertical==='bottom')baseline=y+h-PADDING-descent+TEXT_Y_OFFSET;
  if(cell.wrap){
    context.save();context.beginPath();context.rect(x,y,w,h);context.clip();
    let lineRuns:typeof runs=[];let lineWidth=0;let yy=y+PADDING+ascent+TEXT_Y_OFFSET;
    const flush=()=>{if(lineRuns.length)drawWrappedRuns(lineRuns,paddingLeft,yy,paddingLeft,paddingRight,y,y+h,defaultSize);lineRuns=[];lineWidth=0;};
    for(const run of runs){
      context.font=fontString(run,false,defaultSize);
      for(const char of Array.from(run.text)){
        if((char==='\n'||char==='\r')){flush();yy+=lineHeight;continue;}
        const charWidth=context.measureText(char).width;
        if(lineWidth>0&&lineWidth+charWidth>w-2*PADDING){flush();yy+=lineHeight;}
        lineRuns.push({...run,text:char});lineWidth+=charWidth;
      }
    }
    flush();context.restore();
  }
  else if(align==='left')drawRichRuns(runs,paddingLeft,baseline,clipLeft,clipRight,y,y+h,defaultSize);
  else if(align==='right')drawRuns(runs,paddingRight,baseline,0,align,clipLeft,canvas.width,y,y+h,defaultSize);
  else {
    // Centered text may extend into adjacent empty cells, like spreadsheet apps do.
    // Stop at the nearest occupied cell on either side, or at the merged range edges.
    let centerClipLeft=merge?x:0,centerClipRight=merge?x+w:canvas.width;
    if(!merge){
      const textCols=textColsByRow[row]??[];
      for(let i=0;i<textCols.length;i++){
        const candidate=textCols[i];
        if(candidate<col&&colPos.visible[candidate])centerClipLeft=Math.max(centerClipLeft,colPos.start[candidate+1]+OUTLINE+ROW_GUTTER);
        else if(candidate>col&&colPos.visible[candidate]){centerClipRight=colPos.start[candidate]+OUTLINE+ROW_GUTTER;break;}
      }
    }
    drawRuns(runs,paddingLeft,baseline,Math.max(0,paddingRight-paddingLeft),align,centerClipLeft,centerClipRight,y,y+h,defaultSize);
  }
}
function drawOutline(meta:Map<number,DimensionModel>,count:number,pos:{start:number[];visible:boolean[]},axis:'row'|'col'):void {
  const groups=new Map<string,{first:number;last:number;level:number}>();
  for(let i=0;i<count;i++){const level=meta.get(i)?.outline??0;if(!level)continue;const key=`${level}:${i}`;void key;let first=i,last=i;while(first>0&&(meta.get(first-1)?.outline??0)>=level)first--;while(last+1<count&&(meta.get(last+1)?.outline??0)>=level)last++;groups.set(`${level}:${first}:${last}`,{first,last,level});}
  const ordered=[...groups.values()].sort((a,b)=>a.level-b.level||a.first-b.first);
  for(const g of ordered){const isCollapsed=(axis==='row'?collapsedRows:collapsedCols).has(g.first);context.strokeStyle='#777';context.lineWidth=1;
    if(axis==='row'){const x=OUTLINE/2;const y1=HEADER+pos.start[g.first],y2=HEADER+pos.start[g.last+1];context.beginPath();context.moveTo(x,y1);context.lineTo(x,y2);context.stroke();const by=HEADER+(sheet!.summaryBelow?pos.start[g.last+1]:pos.start[g.first]);context.fillStyle='#fff';context.fillRect(x-6,by-6,12,12);context.strokeRect(x-6,by-6,12,12);context.fillStyle='#333';context.font='10px sans-serif';context.textAlign='center';context.textBaseline='middle';context.fillText(isCollapsed?'+':'−',x,by);}
    else {const y=HEADER/2;const x1=OUTLINE+ROW_GUTTER+pos.start[g.first],x2=OUTLINE+ROW_GUTTER+pos.start[g.last+1];context.beginPath();context.moveTo(x1,y);context.lineTo(x2,y);context.stroke();const bx=OUTLINE+ROW_GUTTER+(sheet!.summaryRight?pos.start[g.last+1]:pos.start[g.first]);context.fillStyle='#fff';context.fillRect(bx-6,y-6,12,12);context.strokeRect(bx-6,y-6,12,12);context.fillStyle='#333';context.font='10px sans-serif';context.textAlign='center';context.textBaseline='middle';context.fillText(isCollapsed?'+':'−',bx,y);}
  }
}
function lowerBound(values:number[],target:number):number {
  let low=0,high=values.length-1;
  while(low<high){const mid=(low+high)>>>1;if(values[mid]<=target)low=mid+1;else high=mid;}
  return Math.max(0,low-1);
}
function render():void {
  if(!sheet)return;
  const rows=indexMeta(sheet.rowMeta),cols=indexMeta(sheet.colMeta);
  const rp=positions(sheet.rows,rows,sheet.defaultRowHeight||DEFAULT_ROW_HEIGHT,collapsedRows,!sheet.summaryBelow),cp=positions(sheet.cols,cols,sheet.defaultColWidth||DEFAULT_COL_WIDTH,collapsedCols,!sheet.summaryRight);
  const visibleCells=sheet.cells;
  let width=OUTLINE+ROW_GUTTER+cp.start[sheet.cols];
  const viewportHeight=Math.max(1,viewport.clientHeight),scrollTop=viewport.scrollTop;
  const firstRow=virtualScroll&&sheet.rows?lowerBound(rp.start,Math.max(0,scrollTop-HEADER)):0;
  const lastRow=virtualScroll&&sheet.rows?Math.min(sheet.rows,lowerBound(rp.start,Math.max(0,scrollTop+viewportHeight-HEADER))+1):sheet.rows;
  const overscan=30,drawFirst=virtualScroll?Math.max(0,firstRow-overscan):0,drawLast=virtualScroll?Math.min(sheet.rows,lastRow+overscan):sheet.rows;
  // Keep the absolutely positioned canvas at the viewport origin while its parent scrolls.
  const originY=virtualScroll?scrollTop:0,height=virtualScroll?viewportHeight:HEADER+rp.start[sheet.rows];
  for(const cell of visibleCells){if(cell.wrap||cell.shrinkToFit||!cell.text)continue;const runs=cell.runs?.length?cell.runs:[{text:cell.text}];const textWidth=runs.reduce((total,run)=>{context.font=fontString(run);return total+context.measureText(run.text).width;},0);const merge=boundsForMerge(cell.row,cell.col,sheet.merges);const start=OUTLINE+ROW_GUTTER+cp.start[cell.col];if(merge){const end=OUTLINE+ROW_GUTTER+cp.start[merge.endCol+1];width=Math.max(width,Math.min(start+textWidth+2*PADDING,end));continue;}let c=cell.col+1;while(c<sheet.cols){if(!cp.visible[c]){c++;continue;}if((cellsByRow[cell.row]??[]).some(v=>v.col===c&&v.text))break;c++;}const end=c<sheet.cols?OUTLINE+ROW_GUTTER+cp.start[c]:Number.POSITIVE_INFINITY;width=Math.max(width,Math.min(start+textWidth+2*PADDING,end));}
  sheetSpace.style.height=`${Math.max(HEADER+viewportHeight,HEADER+rp.start[sheet.rows])}px`;
  sheetSpace.style.width=`${Math.ceil(width)}px`;
  canvas.style.top=`${virtualScroll?scrollTop:0}px`;
  const dpr=Math.max(1,Math.min(3,window.devicePixelRatio||1));
  const pixelWidth=Math.ceil(width*dpr),pixelHeight=Math.ceil(height*dpr);
  if(pixelWidth>32767||pixelHeight>32767){setError(`Canvasのサイズがブラウザーの上限を超えています（${pixelWidth} × ${pixelHeight}px）。仮想スクロールをONにすると表示できます。`);return;}
  if(errorBox.textContent.startsWith('Canvasのサイズが'))errorBox.hidden=true;
  canvas.width=pixelWidth;canvas.height=pixelHeight;canvas.style.width=`${Math.ceil(width)}px`;canvas.style.height=`${Math.ceil(height)}px`;context.setTransform(dpr,0,0,dpr,0,0);
  context.fillStyle='#FFFFFF';context.fillRect(0,0,width,height);
  context.font='11px Arial';context.textAlign='center';context.textBaseline='middle';context.fillStyle='#555';
  context.fillText('☰',ROW_GUTTER/2,HEADER/2);
  for(let c=0;c<sheet.cols;c++)if(cp.visible[c]){const x=OUTLINE+ROW_GUTTER+cp.start[c],w=cp.start[c+1]-cp.start[c];context.fillStyle='#F3F3F3';context.fillRect(x,0,w,HEADER);context.strokeStyle='#D0D0D0';context.strokeRect(x+.5,.5,w,HEADER-.5);context.fillStyle='#555';let n=c+1,label='';while(n){const rem=(n-1)%26;label=String.fromCharCode(65+rem)+label;n=Math.floor((n-1)/26);}context.fillText(label,x+w/2,HEADER/2);}
  for(let r=drawFirst;r<drawLast;r++)if(rp.visible[r]){const y=HEADER+rp.start[r]-originY,h=rp.start[r+1]-rp.start[r];context.fillStyle='#F3F3F3';context.fillRect(OUTLINE,y,ROW_GUTTER,h);context.strokeStyle='#D0D0D0';context.strokeRect(OUTLINE+.5,y+.5,ROW_GUTTER-1,h);context.fillStyle='#555';context.fillText(String(r+1),OUTLINE+ROW_GUTTER/2,y+h/2);}
  const cells=new Map<string,CellModel>();for(const cell of visibleCells)cells.set(`${cell.row}:${cell.col}`,cell);
  const mergeStarts=new Map<string,MergeModel>();for(const merge of sheet.merges)mergeStarts.set(`${merge.startRow}:${merge.startCol}`,merge);
  const rowMeta=indexMeta(sheet.rowMeta);
  const textCells:{cell:CellModel;x:number;y:number;w:number;h:number;col:number;row:number}[]=[];
  // Batch adjacent fills and borders with identical appearance into one canvas path.
  const fillRuns=new Map<string,{x:number;y:number;w:number;h:number}[]>();
  const borderRuns=new Map<string,{x:number;y:number;w:number;h:number;side:string;style:string;color:string}[]>();
  for(let r=drawFirst;r<drawLast;r++)if(rp.visible[r]){
    const rowCells=cellsByRow[r]??[];
    const colsToDraw=new Set(rowCells.filter(cell=>!boundsForMerge(cell.row,cell.col,sheet!.merges)).map(cell=>cell.col));
    const rowStyle=rowMeta.get(r);
    if(rowStyle?.fill||rowStyle?.borders&&Object.keys(rowStyle.borders).length)for(let c=0;c<sheet.cols;c++)if(cp.visible[c])colsToDraw.add(c);
    for(const merge of sheet.merges)if(merge.startRow===r&&cp.visible[merge.startCol])colsToDraw.add(merge.startCol);
    for(const c of colsToDraw){if(!cp.visible[c])continue;
      const merge=mergeStarts.get(`${r}:${c}`);const cell=cells.get(`${r}:${c}`);const endRow=merge?.endRow??r,endCol=merge?.endCol??c;
      if(merge&&(!rp.visible[endRow]||!cp.visible[endCol]))continue;
      const x=OUTLINE+ROW_GUTTER+cp.start[c],y=HEADER+rp.start[r]-originY,w=cp.start[endCol+1]-cp.start[c],h=rp.start[endRow+1]-rp.start[r];
      const fill=cell?.fill??rowStyle?.fill;
      if(fill){const key=`${fill}|${y}|${h}`;const list=fillRuns.get(key)??[];list.push({x,y,w,h});fillRuns.set(key,list);}
      if(showGridlines){context.strokeStyle='#E5E5E5';context.lineWidth=.6;context.strokeRect(x,y,w,h);}
      if(merge){
        const drawEdge=(edgeRow:number,edgeCol:number,side:'top'|'right'|'bottom'|'left')=>{
          const edgeCell=cells.get(`${edgeRow}:${edgeCol}`);
          const border=edgeCell?.borders?.[side]??rowMeta.get(edgeRow)?.borders?.[side];
          if(!border?.style)return;
          const edgeX=OUTLINE+ROW_GUTTER+cp.start[edgeCol],edgeY=HEADER+rp.start[edgeRow]-originY;
          const edgeW=cp.start[edgeCol+1]-cp.start[edgeCol],edgeH=rp.start[edgeRow+1]-rp.start[edgeRow];
          drawBorder(edgeX,edgeY,edgeW,edgeH,side,border.style,border.color??'#000000');
        };
        for(let edgeCol=merge.startCol;edgeCol<=merge.endCol;edgeCol++){
          drawEdge(merge.startRow,edgeCol,'top');
          drawEdge(merge.endRow,edgeCol,'bottom');
        }
        for(let edgeRow=merge.startRow;edgeRow<=merge.endRow;edgeRow++){
          drawEdge(edgeRow,merge.startCol,'left');
          drawEdge(edgeRow,merge.endCol,'right');
        }
      }else{
        const borders={...rowStyle?.borders,...cell?.borders};
        for(const [side,border] of Object.entries(borders))if(border?.style){const color=border.color??'#000000';const key=`${side}|${border.style}|${color}|${side==='top'||side==='bottom'?y:h}`;const list=borderRuns.get(key)??[];list.push({x,y,w,h,side,style:border.style,color});borderRuns.set(key,list);}
      }
      if(cell?.text)textCells.push({cell,x,y,w,h,col:c,row:r});
    }
  }
  for(const [key,rects] of fillRuns){context.fillStyle=key.slice(0,key.indexOf('|'));context.beginPath();for(const rect of rects)context.rect(rect.x,rect.y,rect.w,rect.h);context.fill();}
  for(const rects of borderRuns.values()){
    const first=rects[0];context.strokeStyle=first.color;context.lineWidth=({thin:1,medium:2,thick:3,hair:0.5}[first.style]??1);context.setLineDash(first.style==='dashed'?[4,3]:first.style==='dotted'?[1,2]:[]);context.beginPath();
    for(const rect of rects){if(rect.side==='top'){context.moveTo(rect.x,rect.y);context.lineTo(rect.x+rect.w,rect.y);}else if(rect.side==='bottom'){context.moveTo(rect.x,rect.y+rect.h);context.lineTo(rect.x+rect.w,rect.y+rect.h);}else if(rect.side==='left'){context.moveTo(rect.x,rect.y);context.lineTo(rect.x,rect.y+rect.h);}else{context.moveTo(rect.x+rect.w,rect.y);context.lineTo(rect.x+rect.w,rect.y+rect.h);}}
    context.stroke();context.setLineDash([]);
  }
  for(const item of textCells)drawText(item.cell,item.x,item.y,item.w,item.h,item.col,item.row,cp,rp,originY);
  // Row outline geometry spans the whole sheet, so only its visible portion belongs on this canvas.
  const rowOutlinePos={start:rp.start.map(value=>value-scrollTop+HEADER),visible:rp.visible};
  drawOutline(rows,sheet.rows,rowOutlinePos,'row');drawOutline(cols,sheet.cols,cp,'col');
  // Redraw opaque headers on top of cells that cross the header area while scrolling.
  context.fillStyle='#F3F3F3';context.fillRect(0,0,width,HEADER);context.fillRect(OUTLINE,0,ROW_GUTTER,height);
  context.strokeStyle='#D0D0D0';context.lineWidth=1;
  context.beginPath();context.moveTo(0,HEADER+.5);context.lineTo(width,HEADER+.5);context.moveTo(OUTLINE+ROW_GUTTER+.5,0);context.lineTo(OUTLINE+ROW_GUTTER+.5,height);context.stroke();
  context.font='11px Arial';context.textAlign='center';context.textBaseline='middle';context.fillStyle='#555';
  for(let c=0;c<sheet.cols;c++)if(cp.visible[c]){const x=OUTLINE+ROW_GUTTER+cp.start[c],w=cp.start[c+1]-cp.start[c];context.fillStyle='#F3F3F3';context.fillRect(x,0,w,HEADER);context.strokeStyle='#D0D0D0';context.strokeRect(x+.5,.5,w,HEADER-.5);context.fillStyle='#555';let n=c+1,label='';while(n){const rem=(n-1)%26;label=String.fromCharCode(65+rem)+label;n=Math.floor((n-1)/26);}context.fillText(label,x+w/2,HEADER/2);}
  for(let r=drawFirst;r<drawLast;r++)if(rp.visible[r]){const y=HEADER+rp.start[r]-originY,h=rp.start[r+1]-rp.start[r];context.fillStyle='#F3F3F3';context.fillRect(OUTLINE,y,ROW_GUTTER,h);context.strokeStyle='#D0D0D0';context.strokeRect(OUTLINE+.5,y+.5,ROW_GUTTER-1,h);context.fillStyle='#555';context.fillText(String(r+1),OUTLINE+ROW_GUTTER/2,y+h/2);}
  status.textContent=`${sheet.rows} rows × ${sheet.cols} columns`;
}
function renderTabs():void {
  if(!workbook)return;tabs.replaceChildren();
  workbook.sheets.forEach((item,index)=>{const button=document.createElement('button');button.type='button';button.className='tab';button.textContent=item.name;button.setAttribute('role','tab');button.setAttribute('aria-selected',String(index===activeIndex));button.disabled=item.state==='hidden';button.addEventListener('click',()=>{activeIndex=index;setLoading(true);errorBox.hidden=true;vscode.postMessage({type:'selectSheet',index});renderTabs();});tabs.append(button);});
}
hiddenButton.addEventListener('click',()=>{showHidden=!showHidden;hiddenButton.setAttribute('aria-pressed',String(showHidden));hiddenButton.textContent=showHidden?'Hide hidden rows and columns':'Show hidden rows and columns';render();});
gridlinesToggle.addEventListener('change',()=>{showGridlines=gridlinesToggle.checked;render();});
virtualScrollToggle.addEventListener('change',()=>{virtualScroll=virtualScrollToggle.checked;viewport.scrollTop=0;render();});
let renderFrame=0;
viewport.addEventListener('scroll',()=>{if(renderFrame)return;renderFrame=requestAnimationFrame(()=>{renderFrame=0;render();});},{passive:true});
viewport.addEventListener('wheel',event=>{
  if(!virtualScroll||!sheet||event.deltaY===0)return;
  const rows=indexMeta(sheet.rowMeta),rp=positions(sheet.rows,rows,sheet.defaultRowHeight||DEFAULT_ROW_HEIGHT,collapsedRows,!sheet.summaryBelow);
  const first=lowerBound(rp.start,Math.max(0,viewport.scrollTop-HEADER));
  const steps=Math.max(1,Math.ceil(Math.abs(event.deltaY)/40)),direction=Math.sign(event.deltaY);
  const next=Math.max(0,Math.min(sheet.rows-1,first+direction*steps));
  const target=HEADER+rp.start[next];
  if(target!==viewport.scrollTop){event.preventDefault();viewport.scrollTop=target;}
},{passive:false});
canvas.addEventListener('click',event=>{
  if(!sheet)return;const rect=canvas.getBoundingClientRect();const x=event.clientX-rect.left,y=event.clientY-rect.top;const rows=indexMeta(sheet.rowMeta),cols=indexMeta(sheet.colMeta);
  const rp=positions(sheet.rows,rows,sheet.defaultRowHeight||DEFAULT_ROW_HEIGHT,collapsedRows,!sheet.summaryBelow),cp=positions(sheet.cols,cols,sheet.defaultColWidth||DEFAULT_COL_WIDTH,collapsedCols,!sheet.summaryRight);
  if(x<OUTLINE&&y>=HEADER){for(const item of sheet.rowMeta){if(!item.outline)continue;const first=item.index;const last=(()=>{let n=first;while(n+1<sheet.rows&&(rows.get(n+1)?.outline??0)>=item.outline)n++;return n;})();const by=sheet.summaryBelow?HEADER+rp.start[last+1]:HEADER+rp.start[first];if(Math.abs(y-by)<10){collapsedRows.has(first)?collapsedRows.delete(first):collapsedRows.add(first);render();return;}}}
  if(x>=OUTLINE+ROW_GUTTER&&y<HEADER){for(const item of sheet.colMeta){if(!item.outline)continue;const first=item.index;const last=(()=>{let n=first;while(n+1<sheet.cols&&(cols.get(n+1)?.outline??0)>=item.outline)n++;return n;})();const bx=OUTLINE+ROW_GUTTER+(sheet.summaryRight?cp.start[last+1]:cp.start[first]);if(Math.abs(x-bx)<10){collapsedCols.has(first)?collapsedCols.delete(first):collapsedCols.add(first);render();return;}}}
});
window.addEventListener('message',event=>{
  const message=event.data;
  if(message.type==='loading')setLoading(Boolean(message.loading));
  else if(message.type==='workbook'){workbook=message.workbook as WorkbookModel;activeIndex=workbook.activeSheet;renderTabs();}
  else if(message.type==='sheet'){viewport.scrollTop=0;sheet=message.sheet as SheetModel;cellsByRow=Array.from({length:sheet.rows},()=>[]);textColsByRow=Array.from({length:sheet.rows},()=>[]);for(const cell of sheet.cells){cellsByRow[cell.row]?.push(cell);if(cell.text)textColsByRow[cell.row]?.push(cell.col);}for(const columns of textColsByRow)columns.sort((a,b)=>a-b);activeIndex=message.index;collapsedRows.clear();collapsedCols.clear();errorBox.hidden=true;renderTabs();render();}
  else if(message.type==='error'){errorBox.textContent=String(message.message);errorBox.hidden=false;}
});
window.addEventListener('resize',()=>{if(renderFrame)cancelAnimationFrame(renderFrame);renderFrame=0;render();});
setLoading(true);vscode.postMessage({type:'ready'});
