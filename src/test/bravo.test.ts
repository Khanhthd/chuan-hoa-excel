import { describe, expect, it } from "vitest";
import * as XLSX from "xlsx";
import {
  BRAVO_FIELDS,
  bravoField,
  detectBravoHeader,
  matchBravoFields,
  readHeaderNames,
} from "@/lib/bravo";
import { cleanTable, createTable, defaultOptions } from "@/lib/cleaning";
import { createSampleWorkbook, parseWorkbook } from "@/lib/excel";
import type { ColumnConfig, RawCell, RawSheet, TableData } from "@/lib/excel-types";
// Header rows as listed in sheet 01_Schema_Nguon of the Bravo specification.
import headers from "./fixtures/bravo-headers.json";

type Profile = keyof typeof headers;

function sheetOf(profile: Profile, rows: RawCell[][] = [], titleRows = 6): RawSheet {
  const columns = headers[profile];
  const single = columns.every((column) => !column[1]);
  const cell = (text: string | undefined) => text?.replace(/_x000D_ ?/g, "_x000D_\n") || null;
  return {
    name: profile,
    rows: [
      ...Array.from({ length: titleRows }, (_, index): RawCell[] =>
        index === 0 ? ["CÔNG TY A"] : index === 3 ? ["BẢNG KÊ CHỨNG TỪ"] : [],
      ),
      columns.map((column) => cell(column[0])),
      ...(single ? [] : [columns.map((column) => cell(column[1]))]),
      ...rows,
    ],
  };
}

function rowFor(
  table: TableData | { columns: ColumnConfig[] },
  values: Record<string, RawCell>,
): RawCell[] {
  return table.columns.map((column) => (column.fieldId ? (values[column.fieldId] ?? null) : null));
}

const FULL: Profile[] = [
  "BRAVO10_3006/Bảng kê chứng từ",
  "BRAVO10_TB_BD/Bảng kê chứng từ",
  "BRAVO10_THAG2/Bảng kê chứng từ",
];
const day = new Date(Date.UTC(2026, 5, 30));

function voucher(overrides: Record<string, RawCell> = {}): Record<string, RawCell> {
  return {
    F001: "PC",
    F002: day,
    F003: "PC26/06-001",
    F007: 112101,
    F008: "0331",
    F006: 1_500_000_000,
    F068: "L1",
    ...overrides,
  };
}

describe("Từ điển Bravo", () => {
  it("có đủ 74 trường, không trùng tiêu đề", () => {
    expect(BRAVO_FIELDS).toHaveLength(74);
    expect(new Set(BRAVO_FIELDS.map((field) => field.header)).size).toBe(74);
  });

  it.each(FULL)("nhận dạng tiêu đề 2 dòng của %s", (profile) => {
    const sheet = sheetOf(profile);
    expect(detectBravoHeader(sheet)).toEqual({ index: 6, count: 2 });
    const table = createTable(sheet);
    expect(table.bravo).toBe(true);
    expect(
      table.columns.filter((column) => !column.fieldId).map((column) => column.originalName),
    ).toEqual([]);
    const ids = table.columns.map((column) => column.fieldId);
    expect(new Set(ids).size).toBe(ids.length);
  });

  it("tự ghép cột rõ nghĩa ở mọi vị trí, cột có hậu tố số phải chờ xác nhận", () => {
    const pending = (profile: Profile) =>
      createTable(sheetOf(profile))
        .columns.filter((column) => !column.fieldConfirmed)
        .map((column) => column.originalName);
    expect(pending("BRAVO10_3006/Bảng kê chứng từ")).toEqual([]);
    expect(pending("BRAVO10_THAG2/Bảng kê chứng từ")).toEqual([
      "Mã ĐT bù trừ | Nợ2",
      "Mã ĐT bù trừ | Có3",
      "Tên ĐT bù trừ | Nợ4",
      "Tên ĐT bù trừ | Có5",
      "Loại chứng từ | Tên6",
      "Mã sản phẩm BT | Nợ7",
      "Mã sản phẩm BT | Có8",
      "Đơn vị | Mã9",
      "Đơn vị | Tên10",
    ]);
    const column = createTable(sheetOf("BRAVO10_THAG2/Bảng kê chứng từ")).columns.find(
      (item) => item.originalName === "Mã ĐT bù trừ | Nợ2",
    );
    expect(column).toMatchObject({
      fieldId: "F015",
      fieldConfirmed: false,
      displayName: "Mã ĐT bù trừ | Nợ2",
    });
  });

  it("chỉ đề xuất, không tự chốt tài khoản của Bravo 8", () => {
    const table = createTable(sheetOf("BRAVO8_THAG1/AG1"));
    expect(table.bravo).toBe(true);
    expect(table.headerRowIndex).toBe(7);
    const accounts = table.columns.filter(
      (column) => column.fieldId === "F007" || column.fieldId === "F008",
    );
    expect(
      accounts.map((column) => [
        column.originalName,
        column.fieldId,
        column.fieldConfirmed,
        column.dataType,
      ]),
    ).toEqual([
      ["Tk", "F007", false, "text"],
      ["Tk | Tk3", "F008", false, "text"],
    ]);
    expect(table.columns.every((column) => !column.originalName.includes("x000D"))).toBe(true);
  });

  it("nhận dạng trang có tiêu đề 1 dòng", () => {
    expect(detectBravoHeader(sheetOf("BRAVO8_THAG1/Trang_tính3", [], 0))).toEqual({
      index: 0,
      count: 1,
    });
  });

  it("không lấy dòng trống hay dòng tiêu đề thứ hai làm dữ liệu", () => {
    const twoRows = [...FULL, "BRAVO8_THAG1/AG1"] as Profile[];
    for (const profile of twoRows)
      expect(detectBravoHeader(sheetOf(profile)), profile).toEqual({ index: 6, count: 2 });
  });

  it("không nhận nhầm bảng khác là Bravo", () => {
    const sheet = createSampleWorkbook().sheets[0]!;
    expect(detectBravoHeader(sheet)).toBeNull();
    expect(createTable(sheet).bravo).toBe(false);
  });

  it("đọc lại tên trường chuẩn trong tệp do app xuất ra", () => {
    const matches = matchBravoFields(BRAVO_FIELDS.map((field) => field.name));
    expect(matches.map((match) => match?.fieldId)).toEqual(BRAVO_FIELDS.map((field) => field.id));
    expect(matches.every((match) => match?.certain)).toBe(true);
  });

  it("ghép tên nhóm với ô bên dưới khi ô nhóm bị gộp", () => {
    const sheet = {
      name: "S",
      rows: [
        ["Tài khoản", null, "Tiền"],
        ["Nợ", "Có", null],
      ],
    };
    expect(readHeaderNames(sheet, { index: 0, count: 2 })).toEqual([
      "Tài khoản | Nợ",
      "Tài khoản | Có",
      "Tiền",
    ]);
  });
});

describe("Dòng dữ liệu Bravo", () => {
  const profile = "BRAVO10_3006/Bảng kê chứng từ" as const;
  const shape = createTable(sheetOf(profile));
  const make = (rows: Array<Record<string, RawCell>>) =>
    createTable(
      sheetOf(
        profile,
        rows.map((row) => rowFor(shape, row)),
      ),
    );

  it("giữ tài khoản ở dạng văn bản, kể cả khi Excel lưu là số", () => {
    const table = make([voucher()]);
    const [row] = cleanTable(table, table.columns, defaultOptions(table)).rows;
    const value = (id: string) =>
      row?.data[table.columns.find((column) => column.fieldId === id)!.key];
    expect([value("F007"), value("F008"), value("F006"), value("F002")]).toEqual([
      "112101",
      "0331",
      1_500_000_000,
      "2026-06-30",
    ]);
    expect(row?.rowNumber).toBe(9);
  });

  it("đánh dấu dòng tổng theo ngày, chỉ bỏ khi người dùng chọn, và đối chiếu tổng tiền", () => {
    const table = make([
      { F002: day, F006: 300 },
      voucher({ F006: 100 }),
      voucher({ F006: 200, F068: "L2" }),
      { F004: "Người lập biểu" },
    ]);
    const options = defaultOptions(table);
    const asked = cleanTable(table, table.columns, options);
    expect(asked.suspectRowNumbers).toEqual([9, 12]);
    expect(asked.rows).toHaveLength(4);
    const dropped = cleanTable(table, table.columns, { ...options, suspectRows: "drop" });
    expect(dropped.rows.map((row) => row.rowNumber)).toEqual([10, 11]);
    expect(dropped.summary.amounts).toEqual({
      source: 600,
      kept: 300,
      removedSuspect: 300,
      removedDuplicate: 0,
      unreadable: 0,
      balanced: true,
    });
  });

  it("không coi chứng từ thiếu diễn giải là dòng tổng", () => {
    const table = make([voucher({ F003: null, F001: null })]);
    expect(cleanTable(table, table.columns, defaultOptions(table)).suspectRowNumbers).toEqual([]);
  });

  it("báo dòng nghi trùng nhưng không xoá", () => {
    const table = make([voucher(), voucher({ F004: "sửa diễn giải" }), voucher({ F068: "L2" })]);
    const cleaned = cleanTable(table, table.columns, defaultOptions(table));
    expect(cleaned.rows).toHaveLength(3);
    expect(cleaned.summary.warnings).toEqual(["Có 1 dòng nghi trùng, chưa xoá: dòng 10."]);
  });

  it("báo tổng tiền chưa khớp khi có ô tiền không đọc được", () => {
    const table = make([voucher(), voucher({ F006: "abc", F068: "L2" })]);
    expect(cleanTable(table, table.columns, defaultOptions(table)).summary.amounts).toMatchObject({
      unreadable: 1,
      balanced: false,
    });
  });

  it("đọc tệp Excel thật có ô gộp và giữ giờ tạo phiếu", () => {
    const names = headers["BRAVO10_TB_BD/Bảng kê chứng từ"];
    const position = (id: string) =>
      createTable(sheetOf("BRAVO10_TB_BD/Bảng kê chứng từ")).columns.findIndex(
        (column) => column.fieldId === id,
      );
    const data: RawCell[] = names.map(() => null);
    data[position("F003")] = "VTB01/26-006";
    data[position("F006")] = 98000;
    data[position("F007")] = "112101";
    data[position("F008")] = "138812";
    const ws = XLSX.utils.aoa_to_sheet([
      ...Array.from({ length: 6 }, () => []),
      names.map((name) => name[0] || null),
      names.map((name) => (name[0] === name[1] ? null : name[1])),
      data,
    ]);
    const created = XLSX.utils.encode_cell({ r: 8, c: position("F069") });
    ws[created] = { t: "n", v: 46026 + 8.5 / 24, z: "dd/mm/yyyy hh:mm" };
    ws["!merges"] = [{ s: { r: 6, c: 0 }, e: { r: 6, c: 1 } }];
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, ws, "Bảng kê chứng từ");
    const table = createTable(
      parseWorkbook(XLSX.write(book, { type: "array", bookType: "xlsx" }) as ArrayBuffer, "a.xlsx")
        .sheets[0]!,
    );
    const [row] = cleanTable(table, table.columns, defaultOptions(table)).rows;
    expect(table.columns.filter((column) => !column.fieldId)).toEqual([]);
    expect(row?.data[table.columns[position("F069")]!.key]).toBe("2026-01-04 08:30:00");
    expect(bravoField("F069")?.dataType).toBe("text");
  });
});
