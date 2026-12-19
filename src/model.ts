export interface RichTextRun {
  text: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontSize?: number;
  fontName?: string;
}

export interface CellBorderSide { style?: string; color?: string }
export interface CellModel {
  row: number; col: number; text: string; runs?: RichTextRun[]; style: number;
  fill?: string; borders?: Partial<Record<'top'|'right'|'bottom'|'left', CellBorderSide>>;
  horizontal?: string; vertical?: string; wrap?: boolean; shrinkToFit?:boolean;
}
export interface DimensionModel { index: number; size: number; hidden: boolean; outline: number; style?:number; fill?:string; borders?:Partial<Record<'top'|'right'|'bottom'|'left',CellBorderSide>>; }
export interface MergeModel { startRow: number; startCol: number; endRow: number; endCol: number; }
export interface SheetInfo { name: string; path: string; state: string; }
export interface SheetModel {
  name: string; rows: number; cols: number; cells: CellModel[];
  rowMeta: DimensionModel[]; colMeta: DimensionModel[]; merges: MergeModel[];
  summaryBelow: boolean; summaryRight: boolean; warnings: string[]; defaultRowHeight:number; defaultColWidth:number;
}
export interface WorkbookModel { sheets: SheetInfo[]; activeSheet: number; warnings: string[]; }

export const MAX_ROWS = 65_536;
export const MAX_COLS = 256;
export const DEFAULT_ROW_HEIGHT = 20;
export const DEFAULT_COL_WIDTH = 64;
