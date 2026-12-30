import "fake-indexeddb/auto";
import { beforeEach, describe, expect, it } from "vitest";
import {
  createBackup,
  getBackupState,
  markBackedUp,
  readBackup,
  restoreBackup,
} from "@/lib/backup";
import { ALWAYS_FROM } from "@/lib/catalog";
import {
  getCatalogLookups,
  importCatalogItems,
  listCatalogItemHistory,
  listCatalogItems,
  listCatalogs,
  saveCatalog,
  saveCatalogItem,
} from "@/lib/catalogs";
import { cleanTable, createTable } from "@/lib/cleaning";
import {
  deleteDataset,
  getDatasetDetail,
  getDatasetIssues,
  getDatasetRows,
  getDatasetStatistics,
  listDatasets,
  listSavedReports,
  runDatasetReport,
  saveDataset,
  saveReport,
} from "@/lib/datasets";
import { DATA_STORES, database } from "@/lib/db";
import type { ReportConfig } from "@/lib/dataset-types";
import { DEFAULT_CLEANING_OPTIONS, type RawCell } from "@/lib/excel-types";

const HEADER = ["Khách hàng", "Ngày", "Tiền"];
const ROWS: RawCell[][] = [
  ["An", "15/01/2026", 0.1],
  ["Bình", "20/02/2026", 1234567.5],
  ["An", "05/04/2026", 0.2],
  [null, null, null, "x"],
  ["Ánh", "06/04/2026", "không rõ"],
];

async function save(name = "Bán hàng") {
  const table = createTable(
    { name: "S", rows: [[...HEADER, "Ghi chú"], ...ROWS] },
    { index: 0, count: 1 },
  );
  const columns = table.columns.map((column, index) => ({
    ...column,
    dataType: (["text", "date", "number", "text"] as const)[index]!,
  }));
  return saveDataset({
    name,
    sourceFileName: "a.xlsx",
    sheetName: "S",
    cleaned: cleanTable(table, columns, DEFAULT_CLEANING_OPTIONS),
    options: DEFAULT_CLEANING_OPTIONS,
  });
}

const query = { page: 1, pageSize: 50, search: "", sortKey: null, sortDir: "asc" as const };
const entry = (sourceCode: string, targetCode = sourceCode, validTo: string | null = null) => ({
  sourceCode,
  targetCode,
  targetName: null,
  validFrom: ALWAYS_FROM,
  validTo,
});

beforeEach(async () => {
  const tx = (await database()).transaction([...DATA_STORES, "meta"], "readwrite");
  await Promise.all([...DATA_STORES.map((s) => tx.objectStore(s).clear()), tx.done]);
});

describe("bộ dữ liệu trên máy", () => {
  it("lưu, tìm, sắp xếp và xoá", async () => {
    const id = await save();
    const { columns } = (await getDatasetDetail(id))!;
    const [name, date, amount] = columns.map((column) => column.key) as [string, string, string];
    const rows = async (patch: object) =>
      (await getDatasetRows({ ...query, datasetId: id, ...patch })).rows.map((r) => r.rowNumber);

    expect(await rows({})).toEqual([2, 3, 4, 5, 6]);
    expect(await rows({ page: 2, pageSize: 2 })).toEqual([4, 5]);
    expect(await rows({ search: "an" })).toEqual([2, 4]);
    expect(await rows({ search: "20/02/2026" })).toEqual([3]);
    expect(await rows({ search: "1.234.567,5" })).toEqual([3]);
    expect(await rows({ sortKey: amount, sortDir: "desc" })).toEqual([3, 4, 2, 5, 6]);
    expect(await rows({ sortKey: amount })).toEqual([2, 4, 3, 5, 6]);
    expect(await rows({ sortKey: date, sortDir: "desc" })).toEqual([6, 4, 3, 2, 5]);
    expect((await rows({ sortKey: name })).at(-1)).toBe(5);
    expect(await getDatasetIssues({ datasetId: id, page: 1, pageSize: 50 })).toMatchObject({
      total: 1,
      issues: [{ rowNumber: 6, originalValue: "không rõ" }],
    });

    await deleteDataset(id);
    expect(await listDatasets()).toEqual([]);
    await expect(getDatasetRows({ ...query, datasetId: id })).rejects.toThrow("không còn");
  });

  it("tính thống kê và báo cáo trên mọi dòng, cộng tiền không sai số", async () => {
    const id = await save();
    const { columns } = (await getDatasetDetail(id))!;
    const [name, date, amount] = columns.map((column) => column.key) as [string, string, string];
    const statistics = await getDatasetStatistics(id);
    expect(statistics.numbers[0]).toMatchObject({ sum: 1234567.8, min: 0.1, max: 1234567.5 });
    expect(statistics.missing.map((item) => item.missingPercent)).toEqual([20, 20, 40, 80]);

    const config: ReportConfig = {
      groupKey: name,
      measure: "sum",
      valueKey: amount,
      dateGrain: "month",
      chartType: "bar",
      startDate: "",
      endDate: "",
      topN: 10,
    };
    expect(await runDatasetReport(id, config)).toEqual([
      { groupValue: "Bình", measureValue: 1234567.5 },
      { groupValue: "An", measureValue: 0.3 },
      { groupValue: "(Trống)", measureValue: null },
      { groupValue: "Ánh", measureValue: null },
    ]);
    const byDate = { ...config, groupKey: date, measure: "count" as const };
    expect(await runDatasetReport(id, { ...byDate, dateGrain: "quarter" })).toEqual(
      expect.arrayContaining([
        { groupValue: "2026-Q1", measureValue: 2 },
        { groupValue: "2026-Q2", measureValue: 2 },
        { groupValue: "(Trống)", measureValue: 1 },
      ]),
    );
    expect(
      await runDatasetReport(id, { ...byDate, startDate: "2026-02-20", endDate: "2026-04-05" }),
    ).toEqual([
      { groupValue: "2026-02", measureValue: 1 },
      { groupValue: "2026-04", measureValue: 1 },
    ]);
  });
});

describe("danh mục trên máy", () => {
  it("chặn mã trùng thời gian hiệu lực và không ghi gì khi một mã trong tệp sai", async () => {
    const id = await saveCatalog({
      id: null,
      name: "Tài khoản",
      fieldIds: ["F007"],
      status: "active",
    });
    await expect(
      saveCatalog({ id: null, name: "Khác", fieldIds: ["F007"], status: "active" }),
    ).rejects.toThrow("Tài khoản");
    await saveCatalogItem({
      id: null,
      catalogId: id,
      status: "active",
      entry: entry("111", "111", "2026-06-20"),
    });
    const later = { ...entry(" 111"), validFrom: "2026-06-20" };
    await expect(importCatalogItems(id, [entry("222"), later])).rejects.toThrow("trùng thời gian");
    expect((await listCatalogs())[0]).toMatchObject({ activeItems: 1 });

    expect(await importCatalogItems(id, [entry("222"), entry("111", "1111")])).toBe(2);
    const { items } = await listCatalogItems({ ...query, catalogId: id });
    expect(items.map((item) => [item.sourceCode, item.targetCode, item.validTo])).toEqual([
      ["111", "1111", null],
      ["222", "222", null],
    ]);
    const history = await listCatalogItemHistory(items[0]!.id);
    expect(history.map((item) => item.before?.targetCode)).toEqual(["111", undefined]);
    expect((await getCatalogLookups())[0]!.entries).toHaveLength(2);
  });
});

describe("sao lưu", () => {
  it("khôi phục đúng mọi dữ liệu và thay dữ liệu đang có", async () => {
    const id = await save();
    const catalogId = await saveCatalog({
      id: null,
      name: "Kho",
      fieldIds: ["F038"],
      status: "active",
    });
    await importCatalogItems(catalogId, [entry("K1")]);
    await saveReport(id, "Báo cáo", {
      groupKey: "col_1",
      measure: "count",
      valueKey: null,
      dateGrain: "month",
      chartType: "bar",
      startDate: "",
      endDate: "",
      topN: 10,
    });
    const dump = async () => {
      const db = await database();
      return Promise.all(DATA_STORES.map((store) => db.getAll(store)));
    };
    const before = await dump();
    const { blob, createdAt } = await createBackup();
    expect((await getBackupState()).outdated).toBe(true);
    await markBackedUp(createdAt);
    expect((await getBackupState()).outdated).toBe(false);

    await deleteDataset(id);
    await save("Khác");
    const file = await readBackup(blob);
    expect(file).toMatchObject({ datasets: 1, catalogs: 1, items: 1 });
    await restoreBackup(file);
    expect(await dump()).toEqual(before);
    expect(await listSavedReports(id)).toHaveLength(1);
    expect((await getBackupState()).outdated).toBe(false);
  });

  it("từ chối tệp lạ, tệp cụt và tệp thiếu dòng", async () => {
    await save();
    const { blob } = await createBackup();
    const pack = (text: string) =>
      new Response(new Blob([text]).stream().pipeThrough(new CompressionStream("gzip"))).blob();
    const text = await new Response(
      blob.stream().pipeThrough(new DecompressionStream("gzip")),
    ).text();
    const lines = text.trimEnd().split("\n");
    await expect(readBackup(new Blob(["abc"]))).rejects.toThrow("không phải tệp sao lưu");
    await expect(readBackup(await pack('{"a":1}\n'))).rejects.toThrow("không phải tệp sao lưu");
    await expect(readBackup(blob.slice(0, blob.size - 20))).rejects.toThrow("bị hỏng");
    await expect(readBackup(await pack(lines.slice(0, -1).join("\n")))).rejects.toThrow("bị hỏng");
    await expect(
      readBackup(await pack([lines[0], lines[1], lines.at(-1)].join("\n"))),
    ).rejects.toThrow("bị hỏng");
    expect(await listDatasets()).toHaveLength(1);
  });
});
