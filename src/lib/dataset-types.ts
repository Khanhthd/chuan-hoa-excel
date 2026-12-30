import type {
  CellValue,
  CleaningOptions,
  CleaningSummary,
  DataIssue,
  DataType,
} from "./excel-types";

export interface DatasetRecord {
  id: string;
  name: string;
  sourceFileName: string;
  sheetName: string;
  rowCount: number;
  cleaningSummary: CleaningSummary;
  cleaningOptions: CleaningOptions;
  createdAt: string;
}

export interface DatasetColumnRecord {
  key: string;
  originalName: string;
  displayName: string;
  dataType: DataType;
  position: number;
  fieldId: string | null;
}

export interface DatasetDetail {
  dataset: DatasetRecord;
  columns: DatasetColumnRecord[];
}

export interface DatasetRowRecord {
  rowNumber: number;
  data: Record<string, CellValue>;
}

export interface DatasetRowsPage {
  rows: DatasetRowRecord[];
  total: number;
}

export interface DatasetIssuesPage {
  issues: DataIssue[];
  total: number;
}

export interface NumberStatistic {
  key: string;
  displayName: string;
  sum: number | null;
  average: number | null;
  min: number | null;
  max: number | null;
}

export interface MissingStatistic {
  key: string;
  displayName: string;
  missingPercent: number;
}

export interface DatasetStatistics {
  totalRows: number;
  numbers: NumberStatistic[];
  missing: MissingStatistic[];
}

export type ReportMeasure = "count" | "sum" | "avg";
export type DateGrain = "day" | "month" | "quarter" | "year";
export type ChartType = "bar" | "line" | "table";

export interface ReportConfig {
  groupKey: string;
  measure: ReportMeasure;
  valueKey: string | null;
  dateGrain: DateGrain;
  chartType: ChartType;
  startDate: string;
  endDate: string;
  topN: number;
}

export interface ReportResultRow {
  groupValue: string;
  measureValue: number | null;
}

export interface SavedReportRecord {
  id: string;
  datasetId: string;
  name: string;
  config: ReportConfig;
  createdAt: string;
}
