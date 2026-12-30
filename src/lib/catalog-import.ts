import { normaliseHeader } from "./bravo";
import { ALWAYS_FROM, overlappingCodes, type CatalogEntry } from "./catalog";
import { parseDateValue } from "./cleaning";
import { exportRowsToXlsx } from "./excel";
import type { RawCell, RawSheet } from "./excel-types";

export const MAX_IMPORT_ROWS = 5000;

const COLUMNS = {
  sourceCode: ["mã trong tệp", "mã nguồn", "mã cũ", "source_code"],
  targetCode: ["mã chuẩn", "mã đích", "mã mới", "target_code", "mã"],
  targetName: ["tên", "tên chuẩn", "tên danh mục", "target_name", "diễn giải"],
  validFrom: ["hiệu lực từ", "từ ngày", "valid_from"],
  validTo: ["hiệu lực đến", "đến ngày", "valid_to"],
};
type ColumnName = keyof typeof COLUMNS;

const TEMPLATE = [
  { key: "sourceCode", displayName: "Mã trong tệp", dataType: "text" as const },
  { key: "targetCode", displayName: "Mã chuẩn", dataType: "text" as const },
  { key: "targetName", displayName: "Tên", dataType: "text" as const },
  { key: "validFrom", displayName: "Hiệu lực từ", dataType: "date" as const },
  { key: "validTo", displayName: "Hiệu lực đến", dataType: "date" as const },
];

/** An empty list gives the blank template; the same file can be edited and imported again. */
export function exportCatalog(entries: CatalogEntry[], name: string): ArrayBuffer {
  return exportRowsToXlsx(
    TEMPLATE,
    entries.map((entry) => ({
      ...entry,
      validFrom: entry.validFrom === ALWAYS_FROM ? null : entry.validFrom,
    })),
    name,
  );
}

function text(value: RawCell): string {
  if (value === null || value === undefined) return "";
  return String(value).normalize("NFC").trim();
}

/** Accepts the template, or a plain "Mã, Tên" list where every code is already standard. */
export function readCatalogSheet(sheet: RawSheet): { entries: CatalogEntry[]; errors: string[] } {
  let positions: Partial<Record<ColumnName, number>> = {};
  const headerIndex = sheet.rows.slice(0, 20).findIndex((row) => {
    const names = Array.from(row, (cell) => normaliseHeader(text(cell)));
    positions = {};
    for (const key of Object.keys(COLUMNS) as ColumnName[]) {
      const position = names.findIndex((name) => COLUMNS[key].includes(name));
      if (position >= 0) positions[key] = position;
    }
    return positions.targetCode !== undefined;
  });
  if (headerIndex < 0)
    return { entries: [], errors: ["Không thấy cột “Mã chuẩn” hoặc “Mã” trong 20 dòng đầu."] };

  const entries: CatalogEntry[] = [];
  const errors: string[] = [];
  for (const [index, row] of sheet.rows.entries()) {
    if (index <= headerIndex) continue;
    const read = (key: ColumnName): RawCell => {
      const position = positions[key];
      return position === undefined ? null : row[position];
    };
    if ((Object.keys(COLUMNS) as ColumnName[]).every((key) => !text(read(key)))) continue;
    const line = `Dòng ${index + 1}`;
    const targetCode = text(read("targetCode"));
    if (!targetCode) {
      errors.push(`${line}: thiếu mã chuẩn.`);
      continue;
    }
    const readDate = (key: "validFrom" | "validTo") =>
      text(read(key)) ? parseDateValue(read(key)) : undefined;
    const validFrom = readDate("validFrom");
    const validTo = readDate("validTo");
    if (validFrom === null || validTo === null) {
      errors.push(`${line}: ngày hiệu lực không đọc được.`);
      continue;
    }
    const entry: CatalogEntry = {
      sourceCode: text(read("sourceCode")) || targetCode,
      targetCode,
      targetName: text(read("targetName")) || null,
      validFrom: validFrom ?? ALWAYS_FROM,
      validTo: validTo ?? null,
    };
    if (entry.validTo && entry.validTo < entry.validFrom)
      errors.push(`${line}: ngày hết hiệu lực trước ngày bắt đầu.`);
    else entries.push(entry);
  }
  const repeated = overlappingCodes(entries);
  if (repeated.length)
    errors.push(
      `Mã xuất hiện nhiều lần trong cùng thời gian hiệu lực: ${repeated.slice(0, 10).join(", ")}${repeated.length > 10 ? "…" : ""}.`,
    );
  if (!entries.length && !errors.length) errors.push("Tệp không có mã nào.");
  if (entries.length > MAX_IMPORT_ROWS)
    errors.push(`Tệp có hơn ${MAX_IMPORT_ROWS.toLocaleString("vi-VN")} mã. Hãy tách nhỏ tệp.`);
  return { entries, errors };
}
