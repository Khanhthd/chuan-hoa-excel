import * as XLSX from "xlsx";
import { describe, expect, it } from "vitest";
import {
  analyseNumberColumn,
  cleanTable,
  createTable,
  detectHeaderRow,
  inferColumnType,
  excelSerialToISO,
  parseDateValue,
  parseNumberValue,
} from "@/lib/cleaning";
import { createSampleWorkbook, exportRowsToXlsx, parseWorkbook } from "@/lib/excel";
import { DEFAULT_CLEANING_OPTIONS, type RawCell } from "@/lib/excel-types";

const sheetOf = (rows: RawCell[][]) => ({ name: "S", rows });
const options = { ...DEFAULT_CLEANING_OPTIONS };

describe("Chuẩn hoá số", () => {
  it("đọc số Việt Nam, quốc tế, tiền tệ, phần trăm và số âm", () => {
    expect(parseNumberValue("1.234.567,89", "vi")).toBe(1234567.89);
    expect(parseNumberValue("1,234,567.89", "intl")).toBe(1234567.89);
    expect(parseNumberValue("1.500.000 đ", "vi")).toBe(1500000);
    expect(parseNumberValue("12,5%", "vi")).toBe(0.125);
    expect(parseNumberValue("(500)", "vi")).toBe(-500);
  });

  it("mặc định hiểu 1.234 là hàng nghìn và cảnh báo khi mơ hồ", () => {
    expect(analyseNumberColumn(["1.234", "2.345"])).toEqual({ format: "vi", ambiguous: true });
    expect(parseNumberValue("1.234", "vi")).toBe(1234);
    expect(parseNumberValue("1.234", "intl")).toBe(1.234);
  });
});

describe("Chuẩn hoá ngày", () => {
  it("đọc ngày Việt Nam, ISO, gạch ngang và serial Excel", () => {
    expect(parseDateValue("01/02/2024")).toBe("2024-02-01");
    expect(parseDateValue("04-03-2024")).toBe("2024-03-04");
    expect(parseDateValue("2024-03-04")).toBe("2024-03-04");
    expect(parseDateValue(45292)).toBe("2024-01-01");
    expect(excelSerialToISO(45292)).toBe("2024-01-01");
  });

  it("không lệch ngày với Date ở UTC", () => {
    expect(parseDateValue(new Date(Date.UTC(2024, 1, 29)))).toBe("2024-02-29");
    expect(parseDateValue("31/02/2024")).toBeNull();
  });
});

describe("Bảo toàn mã và nhận diện bảng", () => {
  it("giữ số điện thoại, mã có số 0 đầu và định danh dài ở dạng văn bản", () => {
    const table = createTable(
      sheetOf([
        ["Mã", "Điện thoại", "Định danh"],
        ["00123", "0901234567", "123456789012345"],
      ]),
    );
    expect(table.columns.map((column) => column.dataType)).toEqual(["text", "text", "text"]);
    const cleaned = cleanTable(table, table.columns, options);
    expect(cleaned.rows[0]?.data).toEqual({
      col_1: "00123",
      col_2: "0901234567",
      col_3: "123456789012345",
    });
  });

  it("tìm dòng tiêu đề dưới dòng tiêu đề lớn", () => {
    const rows = [
      ["BÁO CÁO TỔNG HỢP", null, null],
      [],
      ["Mã", "Tên", "Số lượng"],
      ["A", "Nước", "2"],
    ];
    expect(detectHeaderRow(rows)).toBe(2);
    const table = createTable(sheetOf(rows));
    expect(table.columns.map((column) => column.originalName)).toEqual(["Mã", "Tên", "Số lượng"]);
    expect(table.rows).toHaveLength(1);
  });

  it("loại dòng trùng lặp và dòng trống", () => {
    const table = createTable(
      sheetOf([
        ["Mã", "Tên"],
        ["A", "  Nước  "],
        ["A", "Nước"],
        [null, null],
      ]),
    );
    const cleaned = cleanTable(table, table.columns, options);
    expect(cleaned.summary.rowsIn).toBe(3);
    expect(cleaned.summary.rowsKept).toBe(1);
    expect(cleaned.summary.duplicatesRemoved).toBe(1);
    expect(cleaned.summary.emptyRowsRemoved).toBe(1);
  });

  it("ghi nhận lỗi thay vì làm mất giá trị không chuyển được", () => {
    const table = createTable(
      sheetOf([
        ["Ngày", "Số"],
        ["31/02/2024", "không rõ"],
      ]),
    );
    const columns = table.columns.map((column) => ({
      ...column,
      dataType: column.key === "col_1" ? ("date" as const) : ("number" as const),
    }));
    const cleaned = cleanTable(table, columns, options);
    expect(cleaned.rows[0]?.data).toEqual({ col_1: null, col_2: null });
    expect(cleaned.issues).toHaveLength(2);
    expect(cleaned.issues[0]?.rowNumber).toBe(2);
    expect(cleaned.issues[0]?.originalValue).toBe("31/02/2024");
  });
});

describe("Các trường hợp dễ đọc sai", () => {
  it("không coi số thập phân, số tiền lớn và ngày gạch ngang là mã", () => {
    expect(inferColumnType([0.5, 0.75])).toBe("number");
    expect(inferColumnType(["0.75", "-0.5"])).toBe("number");
    expect(inferColumnType([1500000000, 2])).toBe("number");
    expect(inferColumnType(["1.500.000.000", "2.000.000"])).toBe("number");
    expect(inferColumnType(["01-02-2024", "15-02-2024"])).toBe("date");
    expect(inferColumnType(["0901.234.567", "0912 345 678"])).toBe("text");
    expect(inferColumnType(["0312345678", "3600123456"])).toBe("text");
    expect(inferColumnType([0, 1, 1])).toBe("number");
  });

  it("đọc đúng từng số khi một cột trộn hai kiểu viết", () => {
    expect(parseNumberValue("1,234,567.89", "vi")).toBe(1234567.89);
    expect(parseNumberValue("1.500.000 đ", "intl")).toBe(1500000);
    expect(parseNumberValue("0.125", "vi")).toBe(0.125);
    expect(parseNumberValue("1,234", "vi")).toBe(1.234);
    expect(parseNumberValue("1.23.4")).toBeNull();
    expect(parseNumberValue("12345678901234567")).toBeNull();
  });

  it("không đọc năm hay số nhỏ thành ngày", () => {
    expect(parseDateValue(2024)).toBeNull();
    expect(parseDateValue("01/02/24")).toBe("2024-02-01");
    expect(parseDateValue("01/02/2024 10:30")).toBe("2024-02-01");
  });

  it("không xoá nhầm hai dòng có giá trị lỗi khác nhau", () => {
    const table = createTable(
      sheetOf([
        ["Mã", "Số"],
        ["A", "không rõ"],
        ["A", "n/a"],
      ]),
    );
    const columns = table.columns.map((column) =>
      column.key === "col_2" ? { ...column, dataType: "number" as const } : column,
    );
    const cleaned = cleanTable(table, columns, options);
    expect(cleaned.rows).toHaveLength(2);
    expect(cleaned.issues.map((issue) => issue.rowNumber)).toEqual([2, 3]);
  });

  it("chọn dòng tiêu đề khi có ô tiêu đề trống", () => {
    expect(detectHeaderRow([["BÁO CÁO"], ["Mã", "Tên", null, "Số"], ["A", "B", "C", "2"]])).toBe(1);
  });
});

describe("Đọc tệp", () => {
  it("giữ đúng ngày của ô ngày Excel và số dòng trong tệp", () => {
    const sheet: XLSX.WorkSheet = {
      "!ref": "A1:B4",
      A3: { t: "s", v: "Ngày" },
      B3: { t: "s", v: "Số" },
      A4: { t: "n", v: 45292, z: "dd/mm/yyyy" },
      B4: { t: "n", v: 5 },
    };
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, sheet, "S");
    const parsed = parseWorkbook(
      XLSX.write(book, { type: "array", bookType: "xlsx" }) as ArrayBuffer,
      "a.xlsx",
    );
    const table = createTable(parsed.sheets[0]!);
    expect(table.columns[0]?.dataType).toBe("date");
    expect(cleanTable(table, table.columns, options).rows[0]).toEqual({
      rowNumber: 4,
      data: { col_1: "2024-01-01", col_2: 5 },
    });
  });

  it("giữ số 0 đầu và ngày dd/mm trong CSV", () => {
    const bytes = new TextEncoder().encode("Mã;Ngày;Tên\n00123;01/02/2024;Đỗ Văn Ổn\n");
    const buffer = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer;
    const table = createTable(parseWorkbook(buffer, "a.csv").sheets[0]!);
    expect(cleanTable(table, table.columns, options).rows[0]?.data).toEqual({
      col_1: "00123",
      col_2: "2024-02-01",
      col_3: "Đỗ Văn Ổn",
    });
  });

  it("báo lỗi rõ ràng với tệp trống và tệp không hỗ trợ", () => {
    expect(() => parseWorkbook(new ArrayBuffer(0), "a.xlsx")).toThrow("Tệp trống");
    expect(() => parseWorkbook(new ArrayBuffer(4), "a.pdf")).toThrow("Chỉ hỗ trợ");
  });

  it("chuẩn hoá dữ liệu mẫu", () => {
    const table = createTable(createSampleWorkbook().sheets[0]!);
    expect(table.columns.map((column) => column.dataType)).toEqual([
      "text",
      "text",
      "text",
      "date",
      "number",
      "number",
      "boolean",
      "text",
    ]);
    const cleaned = cleanTable(table, table.columns, options);
    expect(cleaned.rows.map((row) => row.data["col_5"])).toEqual([
      1500000,
      1234567.89,
      -500,
      null,
      1234,
    ]);
    expect(cleaned.rows.map((row) => row.data["col_4"])).toEqual([
      "2024-02-01",
      "2024-02-03",
      "2024-01-01",
      null,
      "2024-03-04",
    ]);
    expect(cleaned.issues.map((issue) => issue.columnKey)).toEqual(["col_4", "col_5"]);
  });

  it("xuất ra Excel rồi đọc lại không đổi dữ liệu", () => {
    const table = createTable(createSampleWorkbook().sheets[0]!);
    const first = cleanTable(table, table.columns, options);
    const file = exportRowsToXlsx(
      first.columns,
      first.rows.map((row) => row.data),
      "Tháng 01/02: [mẫu]",
    );
    const again = createTable(parseWorkbook(file, "xuat.xlsx").sheets[0]!);
    expect(cleanTable(again, again.columns, options).rows.map((row) => row.data)).toEqual(
      first.rows.map((row) => row.data),
    );
  });
});
