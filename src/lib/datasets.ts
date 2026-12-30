import { computeReport, computeStatistics, selectRows } from "./analysis";
import { database, newId, now, storageError, type StoredContent } from "./db";
import type {
  DatasetDetail,
  DatasetIssuesPage,
  DatasetRecord,
  DatasetRowsPage,
  DatasetStatistics,
  ReportConfig,
  ReportResultRow,
  SavedReportRecord,
} from "./dataset-types";
import type { CleanedTable, CleaningOptions } from "./excel-types";

const NEWEST_FIRST = (a: { createdAt: string }, b: { createdAt: string }) =>
  b.createdAt.localeCompare(a.createdAt);

/** Rows never change once saved, so the open dataset is read from disk once. */
let opened: { id: string; content: Promise<StoredContent> } | null = null;

export function forgetOpenedDataset(): void {
  opened = null;
}

function readContent(id: string): Promise<StoredContent> {
  if (opened?.id !== id) {
    const content = database()
      .then((db) => db.get("contents", id))
      .then((value) => {
        if (!value) throw new Error("Bộ dữ liệu này không còn trên máy.");
        return value;
      });
    opened = { id, content };
    content.catch(() => {
      if (opened?.content === content) opened = null;
    });
  }
  return opened.content;
}

async function readColumns(id: string) {
  const dataset = await (await database()).get("datasets", id);
  if (!dataset) throw new Error("Bộ dữ liệu này không còn trên máy.");
  return dataset.columns;
}

export async function listDatasets(): Promise<DatasetRecord[]> {
  return (await (await database()).getAll("datasets")).sort(NEWEST_FIRST);
}

/** One transaction, so a dataset is either saved whole or not at all. */
export async function saveDataset(input: {
  name: string;
  sourceFileName: string;
  sheetName: string;
  cleaned: CleanedTable;
  options: CleaningOptions;
}): Promise<string> {
  const { cleaned } = input;
  const id = newId();
  // One line per code, not per cell: a missing code can sit in thousands of rows.
  const codeIssues = cleaned.unknownCodes.map((item) => ({
    rowNumber: item.firstRow,
    columnKey: item.columnKey,
    originalValue: item.code,
    reason: `${item.expired ? "Mã không còn hiệu lực" : "Mã chưa có"} trong danh mục ${item.catalogName}, gặp ở ${item.count} dòng`,
  }));
  try {
    const tx = (await database()).transaction(["datasets", "contents", "meta"], "readwrite");
    await Promise.all([
      tx.objectStore("datasets").add({
        id,
        name: input.name,
        sourceFileName: input.sourceFileName,
        sheetName: input.sheetName,
        rowCount: cleaned.rows.length,
        cleaningSummary: cleaned.summary,
        cleaningOptions: input.options,
        createdAt: now(),
        columns: cleaned.columns.map((column) => ({
          key: column.key,
          originalName: column.originalName,
          displayName: column.displayName.trim(),
          dataType: column.dataType,
          position: column.position,
          fieldId: column.fieldConfirmed ? (column.fieldId ?? null) : null,
        })),
      }),
      tx.objectStore("contents").add({
        datasetId: id,
        rows: cleaned.rows,
        issues: [...cleaned.issues, ...codeIssues].sort((a, b) => a.rowNumber - b.rowNumber),
      }),
      tx.objectStore("meta").put(now(), "changedAt"),
      tx.done,
    ]);
  } catch (error) {
    throw storageError(error, "Không lưu được bộ dữ liệu");
  }
  return id;
}

export async function deleteDataset(id: string): Promise<void> {
  const tx = (await database()).transaction(
    ["datasets", "contents", "reports", "meta"],
    "readwrite",
  );
  const reports = tx.objectStore("reports");
  for (const key of await reports.index("datasetId").getAllKeys(id)) void reports.delete(key);
  void tx.objectStore("datasets").delete(id);
  void tx.objectStore("contents").delete(id);
  void tx.objectStore("meta").put(now(), "changedAt");
  await tx.done;
  if (opened?.id === id) opened = null;
}

export async function getDatasetDetail(id: string): Promise<DatasetDetail | null> {
  const stored = await (await database()).get("datasets", id);
  if (!stored) return null;
  const { columns, ...dataset } = stored;
  return { dataset, columns };
}

export async function getAllRows(id: string) {
  return (await readContent(id)).rows;
}

export async function getDatasetRows(query: {
  datasetId: string;
  page: number;
  pageSize: number;
  search: string;
  sortKey: string | null;
  sortDir: "asc" | "desc";
}): Promise<DatasetRowsPage> {
  const rows = selectRows(await getAllRows(query.datasetId), query);
  const from = (query.page - 1) * query.pageSize;
  return { rows: rows.slice(from, from + query.pageSize), total: rows.length };
}

export async function getDatasetIssues(query: {
  datasetId: string;
  page: number;
  pageSize: number;
}): Promise<DatasetIssuesPage> {
  const { issues } = await readContent(query.datasetId);
  const from = (query.page - 1) * query.pageSize;
  return { issues: issues.slice(from, from + query.pageSize), total: issues.length };
}

export async function getDatasetStatistics(id: string): Promise<DatasetStatistics> {
  return computeStatistics(await getAllRows(id), await readColumns(id));
}

export async function runDatasetReport(
  id: string,
  config: ReportConfig,
): Promise<ReportResultRow[]> {
  return computeReport(await getAllRows(id), await readColumns(id), config);
}

export async function listSavedReports(datasetId: string): Promise<SavedReportRecord[]> {
  const db = await database();
  return (await db.getAllFromIndex("reports", "datasetId", datasetId)).sort(NEWEST_FIRST);
}

export async function saveReport(
  datasetId: string,
  name: string,
  config: ReportConfig,
): Promise<string> {
  const id = newId();
  const tx = (await database()).transaction(["reports", "meta"], "readwrite");
  void tx.objectStore("reports").add({ id, datasetId, name, config, createdAt: now() });
  void tx.objectStore("meta").put(now(), "changedAt");
  await tx.done;
  return id;
}

export async function deleteSavedReport(id: string): Promise<void> {
  const tx = (await database()).transaction(["reports", "meta"], "readwrite");
  void tx.objectStore("reports").delete(id);
  void tx.objectStore("meta").put(now(), "changedAt");
  await tx.done;
}
