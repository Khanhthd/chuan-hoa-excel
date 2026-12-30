export type RawCell = string | number | boolean | Date | null | undefined;
export type CellValue = string | number | boolean | null;
export type DataType = "text" | "number" | "date" | "boolean";
export type TextCase = "keep" | "upper" | "title";
export type NumberFormat = "auto" | "vi" | "intl";

export interface ColumnConfig {
  key: string;
  originalName: string;
  displayName: string;
  dataType: DataType;
  position: number;
  included: boolean;
  textCase: TextCase;
  numberFormat: NumberFormat;
  /** Bravo dictionary field; `fieldConfirmed` is false while it is only a proposal. */
  fieldId?: string | null;
  fieldConfirmed?: boolean;
}

/** First header row (0-based) and how many rows the header takes. */
export interface HeaderShape {
  index: number;
  count: 1 | 2;
}

export interface RawSheet {
  name: string;
  rows: RawCell[][];
}

export interface ParsedWorkbook {
  sheets: RawSheet[];
  fileName: string;
  isSample?: boolean;
}

export interface TableData {
  columns: ColumnConfig[];
  rows: RawCell[][];
  /** Last header row (0-based); data starts on the next one. */
  headerRowIndex: number;
  bravo: boolean;
}

export interface CleaningOptions {
  trimWhitespace: boolean;
  normalizeUnicode: boolean;
  dropEmptyRows: boolean;
  dropEmptyColumns: boolean;
  removeDuplicates: boolean;
  /** Bravo totals and footers: "ask" until the user decides. */
  suspectRows: "ask" | "drop" | "keep";
}

export interface CleanedRow {
  rowNumber: number;
  data: Record<string, CellValue>;
}

export interface DataIssue {
  rowNumber: number;
  columnKey: string;
  originalValue: string | null;
  reason: string;
}

export interface CleaningSummary {
  rowsIn: number;
  rowsKept: number;
  duplicatesRemoved: number;
  emptyRowsRemoved: number;
  emptyColumnsRemoved: number;
  valuesChanged: number;
  issues: number;
  warnings: string[];
  /** Rows that do not look like voucher lines, and how many of them were removed. */
  suspectRows?: number;
  suspectRowsRemoved?: number;
  amounts?: AmountCheck;
  /** Cells changed to the standard code of a catalog, and distinct codes no catalog entry covers. */
  codesTranslated?: number;
  unknownCodes?: number;
}

/** A code that stays as it is in the file because its catalog has no valid entry for it. */
export interface UnknownCode {
  catalogId: string;
  catalogName: string;
  columnKey: string;
  code: string;
  /** Name next to the code in the file, offered when the code is added to the catalog. */
  name: string | null;
  /** The code is listed, but not valid on the voucher date. */
  expired: boolean;
  count: number;
  firstRow: number;
}

/** Money in the source file against money kept, for the column mapped to "Số tiền hạch toán". */
export interface AmountCheck {
  source: number;
  kept: number;
  removedSuspect: number;
  removedDuplicate: number;
  unreadable: number;
  balanced: boolean;
}

export interface CleanedTable {
  columns: ColumnConfig[];
  rows: CleanedRow[];
  issues: DataIssue[];
  summary: CleaningSummary;
  suspectRowNumbers: number[];
  unknownCodes: UnknownCode[];
}

export const DEFAULT_CLEANING_OPTIONS: CleaningOptions = {
  trimWhitespace: true,
  normalizeUnicode: true,
  dropEmptyRows: true,
  dropEmptyColumns: true,
  removeDuplicates: true,
  suspectRows: "ask",
};
