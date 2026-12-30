import * as XLSX from "xlsx";
import type { CellValue, DataType, ParsedWorkbook, RawCell, RawSheet } from "./excel-types";

export const MAX_FILE_BYTES = 10 * 1024 * 1024;
export const MAX_DATA_ROWS = 20_000;

function isBlank(cell: RawCell): boolean {
  return cell === null || cell === undefined || String(cell).trim() === "";
}

function readCell(cell: XLSX.CellObject, date1904: boolean): RawCell {
  if (cell.t === "z") return null;
  if (cell.t === "e") return cell.w ?? "#LỖI";
  if (
    cell.t === "n" &&
    typeof cell.v === "number" &&
    typeof cell.z === "string" &&
    XLSX.SSF.is_date(cell.z)
  ) {
    // Built in UTC on purpose: SheetJS's own cellDates option builds local dates, which move
    // back one day in Vietnam when they are read as UTC.
    const serial = cell.v + (date1904 ? 1462 : 0);
    if (serial >= 61) return new Date(Date.UTC(1899, 11, 30) + Math.round(serial * 86_400) * 1000);
    return cell.w ?? cell.v; // time of day only
  }
  return cell.v as RawCell;
}

/** Row 0 is always Excel row 1, so row numbers shown to the user match the file. */
function readSheet(sheet: XLSX.WorkSheet, date1904: boolean): RawCell[][] {
  const rows: RawCell[][] = [];
  for (const address of Object.keys(sheet)) {
    if (address.startsWith("!")) continue;
    const value = readCell(sheet[address] as XLSX.CellObject, date1904);
    if (isBlank(value)) continue;
    const { r, c } = XLSX.utils.decode_cell(address);
    while (rows.length <= r) rows.push([]);
    const row = rows[r]!;
    while (row.length <= c) row.push(null);
    row[c] = value;
  }
  return rows;
}

function decodeCsv(buffer: ArrayBuffer): string {
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(buffer);
  } catch {
    return new TextDecoder("windows-1258").decode(buffer);
  }
}

export class WorkbookError extends Error {}

export function parseWorkbook(buffer: ArrayBuffer, fileName: string): ParsedWorkbook {
  const extension = fileName.toLowerCase().split(".").pop() ?? "";
  if (!["xlsx", "xls", "csv"].includes(extension)) {
    throw new WorkbookError("Chỉ hỗ trợ tệp .xlsx, .xls hoặc .csv.");
  }
  if (buffer.byteLength === 0) throw new WorkbookError("Tệp trống, không có dữ liệu.");
  if (buffer.byteLength > MAX_FILE_BYTES)
    throw new WorkbookError("Tệp lớn hơn 10 MB. Hãy tách nhỏ tệp rồi thử lại.");
  let workbook: XLSX.WorkBook;
  try {
    // raw keeps CSV text as written; otherwise SheetJS drops leading zeros and reads dates as mm/dd.
    workbook =
      extension === "csv"
        ? XLSX.read(decodeCsv(buffer), { type: "string", raw: true })
        : XLSX.read(buffer, { type: "array", cellNF: true });
  } catch {
    throw new WorkbookError(
      "Không đọc được tệp. Hãy kiểm tra tệp có bị hỏng hoặc được bảo vệ bằng mật khẩu không.",
    );
  }
  const date1904 = workbook.Workbook?.WBProps?.date1904 === true;
  const sheets = workbook.SheetNames.map((name): RawSheet => ({
    name: extension === "csv" ? "CSV" : name,
    rows: workbook.Sheets[name] ? readSheet(workbook.Sheets[name], date1904) : [],
  })).filter((sheet) => sheet.rows.length > 0);
  if (!sheets.length) throw new WorkbookError("Tệp không có dữ liệu để chuẩn hoá.");
  return { sheets, fileName };
}

export function createSampleWorkbook(): ParsedWorkbook {
  const rows: RawCell[][] = [
    ["BẢNG THEO DÕI ĐƠN HÀNG — DỮ LIỆU MẪU", null, null, null, null, null, null, null],
    [null, null, null, null, null, null, null, null],
    [
      "Mã đơn",
      "Khách hàng",
      "Số điện thoại",
      "Ngày đặt",
      "Doanh thu",
      "Tỷ lệ",
      "Đã duyệt",
      "Ghi chú",
    ],
    [
      "  DH001  ",
      "  nguyễn   văn a ",
      "0901234567",
      "01/02/2024",
      "1.500.000 đ",
      "12,5%",
      "Đúng",
      "  khách   quen  ",
    ],
    ["DH002", "TRẦN THỊ B", "+84912223333", "2024-02-03", "1,234,567.89", "7,25%", "Sai", null],
    ["DH003", "Lê C", "0912345678", "45292", "(500)", "0,5", "Đúng", "cần kiểm tra"],
    [
      "DH001",
      "nguyễn văn a ",
      "0901234567",
      "01/02/2024",
      "1.500.000 đ",
      "12,5%",
      "Đúng",
      "khách quen",
    ],
    [null, null, null, null, null, null, null, null],
    ["DH004", "Phạm D", "0933555777", "31/02/2024", "không rõ", "12,5%", "Đúng", null],
    ["DH005", "Vũ E", "0944666888", "04-03-2024", "1.234", "12,5%", "Sai", "số lượng có dấu chấm"],
  ];
  return { sheets: [{ name: "Dữ liệu mẫu", rows }], fileName: "du-lieu-mau.xlsx", isSample: true };
}

/** Dates and numbers are written as real Excel cells, so the exported file can be sorted and summed. */
export function exportRowsToXlsx(
  columns: Array<{ key: string; displayName: string; dataType: DataType }>,
  rows: Array<Record<string, CellValue>>,
  sheetName: string,
): ArrayBuffer {
  const body = rows.map((row) =>
    columns.map((column): XLSX.CellObject | null => {
      const value = row[column.key];
      if (value === null || value === undefined) return null;
      if (column.dataType === "date" && typeof value === "string") {
        return {
          t: "n",
          v: Math.round(Date.parse(`${value}T00:00:00Z`) / 86_400_000) + 25_569,
          z: "dd/mm/yyyy",
        };
      }
      if (typeof value === "number") return { t: "n", v: value };
      if (typeof value === "boolean") return { t: "s", v: value ? "Đúng" : "Sai" };
      return { t: "s", v: value };
    }),
  );
  const worksheet = XLSX.utils.aoa_to_sheet([columns.map((column) => column.displayName), ...body]);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(
    workbook,
    worksheet,
    sheetName
      .replace(/[\\/?*[\]:]/g, " ")
      .slice(0, 31)
      .trim() || "Dữ liệu",
  );
  return XLSX.write(workbook, { bookType: "xlsx", type: "array" }) as ArrayBuffer;
}
