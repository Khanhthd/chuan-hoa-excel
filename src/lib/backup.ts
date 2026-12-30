import { z } from "zod";
import { DATA_STORES, database, now, storageError, type AppSchema, type DataStore } from "./db";
import { forgetOpenedDataset } from "./datasets";

const FORMAT = "chuan-hoa-excel";
const VERSION = 1;
const DAMAGED = "Tệp sao lưu bị hỏng hoặc thiếu dữ liệu. Chưa thay đổi gì trên máy.";

const text = z.string();
const cell = z.union([z.string(), z.number(), z.boolean(), z.null()]);
const status = z.enum(["active", "retired"]);
const day = z.string().regex(/^\d{4}-\d{2}-\d{2}$/);
const item = z.looseObject({
  id: text,
  sourceCode: text.min(1),
  targetCode: text.min(1),
  targetName: text.nullable(),
  validFrom: day,
  validTo: day.nullable(),
  status,
});
/** Checks what the screens rely on, and keeps the rest as it is. */
const records: Record<DataStore, z.ZodType> = {
  datasets: z.looseObject({
    id: text,
    name: text,
    sourceFileName: text,
    sheetName: text,
    rowCount: z.number(),
    createdAt: text,
    cleaningSummary: z.looseObject({ issues: z.number() }),
    cleaningOptions: z.looseObject({}),
    columns: z.array(
      z.looseObject({
        key: text,
        displayName: text,
        dataType: z.enum(["text", "number", "date", "boolean"]),
      }),
    ),
  }),
  contents: z.object({
    datasetId: text,
    rows: z.array(z.object({ rowNumber: z.number(), data: z.record(text, cell) })),
    issues: z.array(
      z.object({
        rowNumber: z.number(),
        columnKey: text,
        originalValue: text.nullable(),
        reason: text,
      }),
    ),
  }),
  reports: z.object({
    id: text,
    datasetId: text,
    name: text,
    createdAt: text,
    config: z.object({
      groupKey: text,
      measure: z.enum(["count", "sum", "avg"]),
      valueKey: text.nullable(),
      dateGrain: z.enum(["day", "month", "quarter", "year"]),
      chartType: z.enum(["bar", "line", "table"]),
      startDate: text,
      endDate: text,
      topN: z.number(),
    }),
  }),
  catalogs: z.object({ id: text, name: text, fieldIds: z.array(text), status }),
  items: item.extend({ catalogId: text }),
  history: z.object({
    id: z.number(),
    itemId: text,
    before: item.nullable(),
    after: item,
    changedAt: text,
  }),
};

export type BackupCounts = { datasets: number; catalogs: number; items: number };
export interface BackupFile extends BackupCounts {
  createdAt: string;
  lines: Array<{ store: DataStore; value: unknown }>;
}
export interface BackupState extends BackupCounts {
  backedUpAt: string | null;
  /** Something was saved or changed after the last backup. */
  outdated: boolean;
}

export async function getBackupState(): Promise<BackupState> {
  const tx = (await database()).transaction(["datasets", "catalogs", "items", "meta"]);
  const meta = tx.objectStore("meta");
  const [datasets, catalogs, items, changedAt, backedUpAt] = await Promise.all([
    tx.objectStore("datasets").count(),
    tx.objectStore("catalogs").count(),
    tx.objectStore("items").count(),
    meta.get("changedAt"),
    meta.get("backedUpAt"),
  ]);
  return {
    datasets,
    catalogs,
    items,
    backedUpAt: backedUpAt ?? null,
    outdated: Boolean(changedAt) && changedAt! > (backedUpAt ?? ""),
  };
}

/** One JSON record per line, so a large backup never has to fit in a single string. */
export async function createBackup(): Promise<{ blob: Blob; createdAt: string }> {
  const createdAt = now();
  const parts = [`${JSON.stringify({ format: FORMAT, version: VERSION, createdAt })}\n`];
  const tx = (await database()).transaction(DATA_STORES);
  let count = 0;
  for (const store of DATA_STORES)
    for (let cursor = await tx.objectStore(store).openCursor(); cursor;) {
      parts.push(`${JSON.stringify({ store, value: cursor.value })}\n`);
      count += 1;
      cursor = await cursor.continue();
    }
  await tx.done;
  parts.push(`${JSON.stringify({ end: count })}\n`);
  const packed = new Blob(parts).stream().pipeThrough(new CompressionStream("gzip"));
  return { blob: await new Response(packed).blob(), createdAt };
}

export async function markBackedUp(createdAt: string): Promise<void> {
  await (await database()).put("meta", createdAt, "backedUpAt");
}

async function* readLines(file: Blob): AsyncGenerator<string> {
  const reader = file
    .stream()
    .pipeThrough(new DecompressionStream("gzip"))
    .pipeThrough(new TextDecoderStream())
    .getReader();
  let pending: string[] = [];
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    const pieces = value.split("\n");
    pending.push(pieces[0]!);
    for (const piece of pieces.slice(1)) {
      yield pending.join("");
      pending = [piece];
    }
  }
  const last = pending.join("");
  if (last) yield last;
}

/** Reads and checks the whole file before anything on this computer changes. */
export async function readBackup(file: Blob): Promise<BackupFile> {
  const lines: BackupFile["lines"] = [];
  let createdAt = "";
  let complete = false;
  try {
    for await (const line of readLines(file)) {
      const record = JSON.parse(line) as Record<string, unknown>;
      if (!createdAt) {
        if (record["format"] !== FORMAT) break;
        if (record["version"] !== VERSION)
          throw new RangeError("Tệp này được tạo từ phiên bản khác của ứng dụng.");
        createdAt = z.iso.datetime().parse(record["createdAt"]);
      } else if ("end" in record) {
        complete = record["end"] === lines.length;
      } else {
        const store = z.enum(DATA_STORES).parse(record["store"]);
        lines.push({ store, value: records[store].parse(record["value"]) });
        complete = false;
      }
    }
  } catch (error) {
    if (error instanceof RangeError) throw error;
    throw new Error(createdAt ? DAMAGED : "Đây không phải tệp sao lưu của ứng dụng này.", {
      cause: error,
    });
  }
  if (!createdAt) throw new Error("Đây không phải tệp sao lưu của ứng dụng này.");
  const idsOf = (store: DataStore, key: string) =>
    new Set(
      lines.flatMap((line) =>
        line.store === store ? [(line.value as Record<string, unknown>)[key]] : [],
      ),
    );
  const datasets = idsOf("datasets", "id");
  const contents = idsOf("contents", "datasetId");
  if (!complete || datasets.size !== contents.size || [...datasets].some((id) => !contents.has(id)))
    throw new Error(DAMAGED);
  return {
    createdAt,
    lines,
    datasets: datasets.size,
    catalogs: idsOf("catalogs", "id").size,
    items: idsOf("items", "id").size,
  };
}

/** Replaces everything in one transaction: if any record fails, the current data stays. */
export async function restoreBackup(backup: BackupFile): Promise<void> {
  try {
    const tx = (await database()).transaction([...DATA_STORES, "meta"], "readwrite");
    const writes: Promise<unknown>[] = DATA_STORES.map((store) => tx.objectStore(store).clear());
    for (const { store, value } of backup.lines)
      writes.push(tx.objectStore(store).add(value as AppSchema[DataStore]["value"] as never));
    writes.push(
      tx.objectStore("meta").put(backup.createdAt, "changedAt"),
      tx.objectStore("meta").put(backup.createdAt, "backedUpAt"),
      tx.done,
    );
    await Promise.all(writes);
  } catch (error) {
    throw storageError(error, "Không khôi phục được dữ liệu");
  }
  forgetOpenedDataset();
}

/** Asks the browser not to clear this data by itself when the disk runs low. */
export async function keepStorage(): Promise<boolean> {
  try {
    return (await navigator.storage?.persist?.()) ?? false;
  } catch {
    return false;
  }
}
