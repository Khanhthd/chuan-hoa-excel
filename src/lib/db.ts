import { openDB, type DBSchema, type IDBPDatabase } from "idb";
import type { CatalogItemRecord, CatalogRecord } from "./catalog";
import type {
  DatasetColumnRecord,
  DatasetRecord,
  DatasetRowRecord,
  SavedReportRecord,
} from "./dataset-types";
import type { DataIssue } from "./excel-types";

export type StoredDataset = DatasetRecord & { columns: DatasetColumnRecord[] };
export interface StoredContent {
  datasetId: string;
  rows: DatasetRowRecord[];
  issues: DataIssue[];
}
export type StoredCatalog = Omit<CatalogRecord, "activeItems">;
export type StoredItem = CatalogItemRecord & { catalogId: string };
export interface StoredChange {
  id: number;
  itemId: string;
  before: CatalogItemRecord | null;
  after: CatalogItemRecord;
  changedAt: string;
}

export interface AppSchema extends DBSchema {
  datasets: { key: string; value: StoredDataset };
  contents: { key: string; value: StoredContent };
  reports: { key: string; value: SavedReportRecord; indexes: { datasetId: string } };
  catalogs: { key: string; value: StoredCatalog };
  items: { key: string; value: StoredItem; indexes: { catalogId: string } };
  history: { key: number; value: StoredChange; indexes: { itemId: string } };
  meta: { key: "changedAt" | "backedUpAt"; value: string };
}

/** Everything a backup holds, parents before children. */
export const DATA_STORES = [
  "datasets",
  "contents",
  "reports",
  "catalogs",
  "items",
  "history",
] as const;
export type DataStore = (typeof DATA_STORES)[number];

let connection: Promise<IDBPDatabase<AppSchema>> | null = null;

/** Every Pages site of one GitHub account shares browser storage, so the name must be specific. */
export function database(): Promise<IDBPDatabase<AppSchema>> {
  connection ??= openDB<AppSchema>("chuan-hoa-excel", 1, {
    upgrade(db) {
      db.createObjectStore("datasets", { keyPath: "id" });
      db.createObjectStore("contents", { keyPath: "datasetId" });
      db.createObjectStore("reports", { keyPath: "id" }).createIndex("datasetId", "datasetId");
      db.createObjectStore("catalogs", { keyPath: "id" });
      db.createObjectStore("items", { keyPath: "id" }).createIndex("catalogId", "catalogId");
      db.createObjectStore("history", { keyPath: "id" }).createIndex("itemId", "itemId");
      db.createObjectStore("meta");
    },
    // A newer version of the app in another tab waits until this connection is closed.
    blocking: (_current, _blocked, event) => {
      (event.target as IDBDatabase).close();
      connection = null;
    },
    terminated: () => {
      connection = null;
    },
  }).catch((error: unknown) => {
    connection = null;
    throw new Error(
      "Trình duyệt không cho lưu dữ liệu trên máy này. Hãy tắt chế độ ẩn danh rồi thử lại.",
      { cause: error },
    );
  });
  return connection;
}

export function storageError(error: unknown, fallback: string): Error {
  if (error instanceof DOMException)
    return new Error(
      error.name === "QuotaExceededError"
        ? "Trình duyệt hết chỗ lưu. Hãy xoá bớt bộ dữ liệu cũ hoặc giải phóng ổ đĩa rồi thử lại."
        : `${fallback}: ${error.message}`,
      { cause: error },
    );
  return error instanceof Error ? error : new Error(fallback);
}

/** Ids and timestamps that also work when the page is opened without HTTPS. */
export function newId(): string {
  const bytes = crypto.getRandomValues(new Uint8Array(16));
  return Array.from(bytes, (byte) => byte.toString(16).padStart(2, "0")).join("");
}

export const now = () => new Date().toISOString();
