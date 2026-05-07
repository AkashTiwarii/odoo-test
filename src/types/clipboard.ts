import { SquishedContent } from "../plugins/core/squisher";
import { CellValue } from "./cells";
import { ConditionalFormat } from "./conditional_formatting";
import { DataValidationRule } from "./data_validation";
import { Format } from "./format";
import { AllowedImageMimeTypes, Image } from "./image";
import { Border, HeaderIndex, Maybe, Merge, Style, UID, Zone } from "./misc";
import { RangeData } from "./range";
import { CoreTableType, TableConfig } from "./table";

export enum ClipboardMIMEType {
  PlainText = "text/plain",
  Html = "text/html",
  Image = "image",
}

export type OSClipboardContent = {
  [key in (typeof AllowedImageMimeTypes)[number]]?: Blob;
} & {
  [ClipboardMIMEType.PlainText]?: string;
  [ClipboardMIMEType.Html]?: string;
};

export interface SpreadsheetClipboardData extends MinimalClipboardData {
  version?: string;
  clipboardId?: string;
}

export type ParsedOSClipboardContent = {
  text?: string;
  data?: SpreadsheetClipboardData;
  imageBlob?: Blob;
};

export type ParsedOsClipboardContentWithImageData = ParsedOSClipboardContent & {
  imageData?: Image;
};

export interface ClipboardOptions {
  isCutOperation: boolean;
  pasteOption?: ClipboardPasteOptions;
  selectTarget?: boolean;
  originSheetId?: UID;
  originZones?: Zone[];
}
export type ClipboardPasteOptions = "onlyFormat" | "asValue";
export type ClipboardCopyOptions = "copyPaste" | "shiftCells";
export type ClipboardOperation = "CUT" | "COPY";

export type ClipboardCellData = {
  sheetId: UID;
  zones: Zone[];
  rowsIndexes: HeaderIndex[];
  columnsIndexes: HeaderIndex[];
  clippedZones: Zone[];
};

export type ClipboardFigureData = {
  sheetId: UID;
  figureId: UID;
};

export type ClipboardData = ClipboardCellData | ClipboardFigureData;

export type ClipboardPasteTarget = {
  sheetId: UID;
  zones: Zone[];
  figureId?: UID;
};

export type MinimalClipboardData = {
  sheetId?: UID;
  figureId?: UID;
  [key: string]: unknown;
};

// ---------------------------------------------------------------------------
// Compact (serialized) clipboard data types
// ---------------------------------------------------------------------------

export type ClipboardCF = { rules: ConditionalFormat[] } | undefined;
export type ClipboardDV = { rule: Maybe<DataValidationRule> } | undefined;

export interface ClipboardTableStyle {
  style?: Style;
  border?: Border;
}

export interface ClipboardCopiedTable {
  range: RangeData;
  config: TableConfig;
  type: CoreTableType;
}

export interface ClipboardTableCell {
  style?: ClipboardTableStyle;
  table?: ClipboardCopiedTable;
  isWholeTableCopied?: boolean;
}

export type ClipboardTable = ClipboardTableCell | null;

export type SparseCellHandlerData =
  | Border
  | null
  | Maybe<Merge>
  | ClipboardCF
  | ClipboardDV
  | ClipboardTable;

export type CompactEvaluatedCell = {
  value?: CellValue;
  format?: Format;
};

export type CompactClipboardCell = {
  content: SquishedContent;
  evaluatedCell: CompactEvaluatedCell;
  styleIdx?: number;
  formatIdx?: number;
};

export type CompactSparse2DArray<T extends SparseCellHandlerData> = {
  rows: number;
  cols: number;
  items: { r: number; c: number; v: T }[];
};

export type CompactCellHandlerData = {
  cells: (CompactClipboardCell | null)[][];
  styleTable: Style[];
  formatTable: Format[];
};
