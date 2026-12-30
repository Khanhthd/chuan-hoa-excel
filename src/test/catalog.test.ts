import { describe, expect, it } from "vitest";
import {
  ALWAYS_FROM,
  CATALOG_PRESETS,
  createTranslator,
  overlappingCodes,
  type CatalogEntry,
  type CatalogLookup,
} from "@/lib/catalog";
import { exportCatalog, readCatalogSheet } from "@/lib/catalog-import";
import { cleanTable, defaultOptions } from "@/lib/cleaning";
import { parseWorkbook } from "@/lib/excel";
import type { ColumnConfig, RawCell, TableData } from "@/lib/excel-types";

const entry = (
  sourceCode: string,
  targetCode = sourceCode,
  validFrom = ALWAYS_FROM,
  validTo: string | null = null,
): CatalogEntry => ({ sourceCode, targetCode, targetName: null, validFrom, validTo });

const FIELDS = ["F001", "F002", "F003", "F007", "F008", "F006", "F034", "F035"];
function tableOf(rows: RawCell[][], confirmed = true): TableData {
  const columns = FIELDS.map((fieldId, position): ColumnConfig => ({
    key: `col_${position}`,
    originalName: fieldId,
    displayName: fieldId,
    dataType: fieldId === "F006" ? "number" : fieldId === "F002" ? "date" : "text",
    position,
    included: true,
    textCase: "keep",
    numberFormat: "auto",
    fieldId,
    fieldConfirmed: confirmed,
  }));
  return { columns, rows, headerRowIndex: 7, bravo: true };
}
const day = (month: number) => new Date(Date.UTC(2026, month - 1, 15));
const clean = (table: TableData, catalogs: CatalogLookup[]) =>
  cleanTable(table, table.columns, { ...defaultOptions(table), suspectRows: "drop" }, catalogs);

describe("Quy đổi mã", () => {
  it("đổi mã nguồn, giữ mã chuẩn, bỏ qua khác biệt chữ hoa và khoảng trắng", () => {
    const translate = createTranslator([entry("kh-01", "KH001")]);
    expect(translate(" KH-01 ", "2026-06-01")).toEqual({ status: "known", code: "KH001" });
    expect(translate("kh001", "2026-06-01")).toEqual({ status: "known", code: "KH001" });
    expect(translate("KH002", "2026-06-01")).toEqual({ status: "unknown" });
  });

  it("chọn mã theo ngày hiệu lực, tính cả hai ngày đầu cuối", () => {
    const translate = createTranslator([
      entry("K1", "A", "2026-01-01", "2026-05-31"),
      entry("K1", "B", "2026-06-01", "2026-06-30"),
    ]);
    expect(translate("K1", "2026-05-31")).toEqual({ status: "known", code: "A" });
    expect(translate("K1", "2026-06-01")).toEqual({ status: "known", code: "B" });
    expect(translate("K1", "2026-07-01")).toEqual({ status: "expired" });
  });

  it("phát hiện hiệu lực chồng lấn", () => {
    expect(
      overlappingCodes([
        entry("a", "x", "2026-01-01", "2026-06-01"),
        entry("A", "y", "2026-06-01"),
      ]),
    ).toEqual(["a"]);
    expect(
      overlappingCodes([
        entry("a", "x", "2026-01-01", "2026-05-31"),
        entry("A", "y", "2026-06-01"),
      ]),
    ).toEqual([]);
  });

  it("mỗi trường chỉ thuộc một danh mục gợi ý", () => {
    const ids = CATALOG_PRESETS.flatMap((preset) => preset.fieldIds);
    expect(new Set(ids).size).toBe(ids.length);
  });
});

describe("Chuẩn hoá theo danh mục", () => {
  const rows: RawCell[][] = [
    [null, null, null, null, null, 300, null, null],
    ["PC", day(6), "1", "1111", "0331", 100, "vt9", "Phân bón"],
    ["PC", day(7), "2", "1111", "0331", 200, "VT9", "Phân bón"],
  ];
  const accounts: CatalogLookup = {
    id: "tk",
    name: "Tài khoản",
    fieldIds: ["F007", "F008"],
    entries: [entry("1111", "111101"), entry("0331", "331", ALWAYS_FROM, "2026-06-30")],
  };
  const items: CatalogLookup = {
    id: "vt",
    name: "Vật tư",
    fieldIds: ["F034"],
    entries: [entry("VT1")],
  };

  it("đổi mã theo ngày chứng từ và gom mã chưa có", () => {
    const result = clean(tableOf(rows), [accounts, items]);
    expect(result.rows.map((row) => [row.data["col_3"], row.data["col_4"]])).toEqual([
      ["111101", "331"],
      ["111101", "0331"],
    ]);
    expect(result.summary.codesTranslated).toBe(3);
    expect(
      result.unknownCodes.map(({ code, expired, count, firstRow, name }) => [
        code,
        expired,
        count,
        firstRow,
        name,
      ]),
    ).toEqual([
      ["vt9", false, 2, 10, "Phân bón"],
      ["0331", true, 1, 11, null],
    ]);
    expect(result.summary.amounts?.kept).toBe(300);
  });

  it("không đụng tới dữ liệu khi trường chưa xác nhận hoặc danh mục trống", () => {
    expect(clean(tableOf(rows, false), [accounts]).rows[0]!.data["col_3"]).toBe("1111");
    const result = clean(tableOf(rows), [{ ...items, entries: [] }]);
    expect(result.unknownCodes).toEqual([]);
    expect(result.summary.codesTranslated).toBeUndefined();
  });
});

describe("Nhập danh mục từ Excel", () => {
  it("đọc danh sách Mã, Tên và giữ số 0 đầu", () => {
    const { entries, errors } = readCatalogSheet({
      name: "s",
      rows: [
        ["DANH MỤC KHO"],
        [],
        ["STT", "Mã", "Tên"],
        [1, "0012", "Kho A"],
        [],
        [2, " K2 ", null],
      ],
    });
    expect(errors).toEqual([]);
    expect(entries).toEqual([{ ...entry("0012"), targetName: "Kho A" }, entry("K2")]);
  });

  it("xuất rồi nhập lại cho cùng kết quả", () => {
    const original = [
      { ...entry("001", "K1", "2026-01-01", "2026-06-30"), targetName: "Kho 1" },
      entry("002"),
    ];
    const { sheets } = parseWorkbook(exportCatalog(original, "Kho"), "kho.xlsx");
    expect(readCatalogSheet(sheets[0]!)).toEqual({ entries: original, errors: [] });
  });

  it("báo dòng lỗi và mã lặp", () => {
    const { errors } = readCatalogSheet({
      name: "s",
      rows: [
        ["Mã trong tệp", "Mã chuẩn", "Hiệu lực từ", "Hiệu lực đến"],
        ["a", null],
        ["b", "B", "31/02/2026"],
        ["c", "C", "02/01/2026", "01/01/2026"],
        ["d", "D"],
        ["D", "E"],
      ],
    });
    expect(errors).toHaveLength(4);
    expect(errors[0]).toContain("Dòng 2");
    expect(errors[3]).toContain("d");
  });

  it("từ chối tệp không có cột mã", () => {
    expect(readCatalogSheet({ name: "s", rows: [["Tên"], ["x"]] }).errors).toHaveLength(1);
  });
});
