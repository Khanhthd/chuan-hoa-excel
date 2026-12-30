import { createTable, defaultOptions } from "./cleaning";
import type {
  CleaningOptions,
  ColumnConfig,
  HeaderShape,
  ParsedWorkbook,
  TableData,
} from "./excel-types";

export interface WorkflowState {
  workbook: ParsedWorkbook;
  sheetName: string;
  table: TableData;
  columns: ColumnConfig[];
  options: CleaningOptions;
  datasetName: string;
}

let currentWorkflow: WorkflowState | null = null;

export function startWorkflow(
  workbook: ParsedWorkbook,
  sheetName: string,
  header?: HeaderShape,
): WorkflowState {
  const sheet = workbook.sheets.find((item) => item.name === sheetName);
  if (!sheet) throw new Error("Không tìm thấy trang tính đã chọn.");
  const table = createTable(sheet, header);
  currentWorkflow = {
    workbook,
    sheetName,
    table,
    columns: table.columns,
    options: defaultOptions(table),
    datasetName: workbook.fileName.replace(/\.[^.]+$/, "") || "Bộ dữ liệu mới",
  };
  return currentWorkflow;
}

export function getWorkflow(): WorkflowState | null {
  return currentWorkflow;
}

export function updateWorkflow(patch: Partial<WorkflowState>): WorkflowState | null {
  if (!currentWorkflow) return null;
  currentWorkflow = { ...currentWorkflow, ...patch };
  return currentWorkflow;
}

export function clearWorkflow(): void {
  currentWorkflow = null;
}
