import { describe, expect, it } from "vitest";
import { ALWAYS_FROM, type CatalogLookup } from "@/lib/catalog";
import { detectCatalogs, detectedEntries } from "@/lib/catalog-detect";
import { cleanTable, defaultOptions } from "@/lib/cleaning";
import type { ColumnConfig, RawCell, TableData } from "@/lib/excel-types";

const FIELDS = ["F002", "F003", "F007", "F008", "F006", "F013", "F014"];
const day = new Date(Date.UTC(2026, 5, 15));
const row = (no: number, debit: RawCell, credit: RawCell, code: RawCell, name: RawCell) => [
  day,
  `CT${no}`,
  debit,
  credit,
  no,
  code,
  name,
];
const ROWS: RawCell[][] = [
  row(1, 112101, "0331", "KH-01", "Công ty A"),
  row(2, "112101", "331", "KH-01", "Công ty A"),
  row(3, "112101", "331", "kh-01 ", "Cty A"),
  row(4, "112101", "331", "KH01", "Công ty A"),
  row(5, "642", null, "KH09", "công ty  a"),
  row(6, "642", null, "KH02", "Công ty B"),
  [null, null, null, null, 21, "999", "Tổng cộng"],
];

function detect(catalogs: CatalogLookup[] = [], unconfirmed: string[] = []) {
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
    fieldConfirmed: !unconfirmed.includes(fieldId),
  }));
  const table: TableData = { columns, rows: ROWS, headerRowIndex: 0, bravo: true };
  return detectCatalogs(cleanTable(table, columns, defaultOptions(table), catalogs), catalogs);
}

describe("Tự nhận diện danh mục", () => {
  it("lấy mã từ mọi cột cùng danh mục", () => {
    const [accounts] = detect();
    expect(accounts).toMatchObject({ name: "Tài khoản", catalogId: null });
    expect(accounts!.codes.map((item) => [item.code, item.count])).toEqual([
      ["112101", 4],
      ["331", 3],
      ["642", 2],
      ["0331", 1],
    ]);
    expect(accounts!.merges).toEqual([{ code: "0331", into: "331", reason: "code", name: null }]);
  });

  it("bỏ dòng tổng, chọn tên gặp nhiều nhất và báo mã nghi trùng theo mã hoặc theo tên", () => {
    const objects = detect().find((item) => item.name === "Đối tượng")!;
    expect(objects.codes.map((item) => item.code)).toEqual(["KH-01", "KH01", "KH09", "KH02"]);
    expect(objects.codes[0]).toEqual({
      code: "KH-01",
      name: "Công ty A",
      otherNames: ["Cty A"],
      count: 3,
    });
    expect(objects.merges.map(({ code, into, reason }) => [code, into, reason])).toEqual([
      ["KH01", "KH-01", "code"],
      ["KH09", "KH-01", "name"],
    ]);
  });

  it("chỉ gộp mã được đánh dấu", () => {
    const objects = detect().find((item) => item.name === "Đối tượng")!;
    const targets = (merged: string[]) =>
      detectedEntries(objects, new Set(merged)).map((item) => [item.sourceCode, item.targetCode]);
    expect(targets([]).every(([source, target]) => source === target)).toBe(true);
    expect(targets(["KH01"])).toContainEqual(["KH01", "KH-01"]);
    expect(targets(["KH01"])).toContainEqual(["KH09", "KH09"]);
  });

  it("bỏ qua cột chưa xác nhận và danh mục đã có mã, điền vào danh mục còn trống", () => {
    expect(detect([], ["F013"]).map((item) => item.name)).toEqual(["Tài khoản"]);
    const lookup = (entries: CatalogLookup["entries"]): CatalogLookup => ({
      id: "x",
      name: "TK riêng",
      fieldIds: ["F007", "F008"],
      entries,
    });
    expect(detect([lookup([])])[0]).toMatchObject({ name: "TK riêng", catalogId: "x" });
    const filled = lookup([
      {
        sourceCode: "331",
        targetCode: "331",
        targetName: null,
        validFrom: ALWAYS_FROM,
        validTo: null,
      },
    ]);
    expect(detect([filled]).map((item) => item.name)).toEqual(["Đối tượng"]);
  });
});
