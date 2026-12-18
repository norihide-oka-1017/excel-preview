export type ColorValue = {
  argb?: string;
  theme?: number;
  indexed?: number;
  tint?: number;
};

export type RichTextRun = {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  size?: number;
  color?: ColorValue;
};

export type BorderEdge = {
  style?: string;
  color?: ColorValue;
};

export type CellModel = {
  row: number;
  col: number;
  value?: string;
  richText?: RichTextRun[];
  fill?: ColorValue;
  border?: {
    top?: BorderEdge;
    right?: BorderEdge;
    bottom?: BorderEdge;
    left?: BorderEdge;
  };
  horizontal?: string;
  vertical?: string;
  wrapText?: boolean;
  font?: {
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    strike?: boolean;
    size?: number;
    color?: ColorValue;
  };
};

export type RowModel = {
  index: number;
  height: number;
  hidden: boolean;
  outlineLevel: number;
};

export type ColumnModel = {
  index: number;
  width: number;
  hidden: boolean;
  outlineLevel: number;
};

export type MergedRange = {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
};

export type SheetModel = {
  name: string;
  rowCount: number;
  colCount: number;
  rows: RowModel[];
  cols: ColumnModel[];
  cells: CellModel[];
  mergedRanges: MergedRange[];
  summaryBelow: boolean;
  summaryRight: boolean;
  warnings: string[];
};

export type WorkbookModel = {
  sheets: SheetModel[];
  activeSheet: number;
  warnings: string[];
  themeColors: string[];
};

export type WorkbookIndex = {
  sheets: Array<{ id: string; name: string; state?: string }>;
  activeSheet: number;
  warnings: string[];
  themeColors: string[];
};
