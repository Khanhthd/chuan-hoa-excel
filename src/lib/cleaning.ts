import {
  bravoField,
  classifyBravoRow,
  detectBravoHeader,
  isBravoCodeHeader,
  matchBravoFields,
  readHeaderNames,
} from "./bravo";
import {
  NAME_FIELD,
  codeKey,
  createTranslator,
  type CatalogLookup,
  type Translate,
} from "./catalog";
import { DEFAULT_CLEANING_OPTIONS } from "./excel-types";
import type {
  AmountCheck,
  CellValue,
  CleanedRow,
  CleanedTable,
  CleaningOptions,
  ColumnConfig,
  DataIssue,
  DataType,
  HeaderShape,
  NumberFormat,
  RawCell,
  RawSheet,
  TableData,
  UnknownCode,
  TextCase,
} from "./excel-types";

const DMY_PATTERN = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4}|\d{2})(?:[ T]+\d{1,2}:\d{2}.*)?$/;
const YMD_PATTERN = /^(\d{4})[/.-](\d{1,2})[/.-](\d{1,2})(?:[ T]+\d{1,2}:\d{2}.*)?$/;
// Serial numbers outside this range (1927-2173) are far more likely to be plain numbers than dates.
const MIN_DATE_SERIAL = 10_000;
const MAX_DATE_SERIAL = 100_000;
/** Share of non-empty values that must convert before a column is given a stricter type than text. */
const TYPE_THRESHOLD = 0.8;

export function isEmptyCell(value: RawCell | CellValue): boolean {
  return (
    value === null || value === undefined || (typeof value === "string" && value.trim() === "")
  );
}

function textValue(value: RawCell): string {
  if (value instanceof Date) {
    const time = Number.isNaN(value.getTime()) ? "" : value.toISOString().slice(11, 19);
    return `${dateToISO(value) ?? ""}${time && time !== "00:00:00" ? ` ${time}` : ""}`;
  }
  if (value === null || value === undefined) return "";
  return String(value);
}

export function normaliseText(value: RawCell, options: CleaningOptions): string {
  // Postgres jsonb rejects NUL, and other control characters are never meaningful in a cell.
  // eslint-disable-next-line no-control-regex
  let text = textValue(value).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "");
  if (options.normalizeUnicode) text = text.normalize("NFC");
  if (options.trimWhitespace) text = text.replace(/\s+/gu, " ").trim();
  return text;
}

export function applyTextCase(value: string, textCase: TextCase): string {
  if (textCase === "upper") return value.toLocaleUpperCase("vi-VN");
  if (textCase === "title") {
    return value
      .toLocaleLowerCase("vi-VN")
      .replace(
        /(^|\s)([\p{L}\p{N}])/gu,
        (_, prefix: string, letter: string) => `${prefix}${letter.toLocaleUpperCase("vi-VN")}`,
      );
  }
  return value;
}

/**
 * Codes that lose information when read as a number: leading zeros and phone numbers.
 * Decimals such as "0.75" and dates such as "01-02-2024" are not identifiers.
 */
export function isProtectedIdentifier(value: RawCell): boolean {
  if (typeof value !== "string") return false;
  const text = value.trim();
  if (/^[-(]?0+[.,]\d+\)?$/.test(text) || DMY_PATTERN.test(text)) return false;
  if (!/^[+(\d][\d\s().-]*$/.test(text)) return false;
  const compact = text.replace(/[\s().-]/g, "");
  return /^0\d+$/.test(compact) || /^\+\d{8,}$/.test(compact);
}

/** Ten or more ungrouped digits: tax codes, ID cards, barcodes, but also large plain amounts. */
function isLongDigitString(value: RawCell): boolean {
  if (typeof value === "number") return Number.isInteger(value) && Math.abs(value) >= 1e12;
  return typeof value === "string" && /^\d{10,}$/.test(value.trim());
}

function dateToISO(value: Date): string | null {
  if (Number.isNaN(value.getTime())) return null;
  const year = value.getUTCFullYear();
  const month = value.getUTCMonth() + 1;
  const day = value.getUTCDate();
  return `${String(year).padStart(4, "0")}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
}

function validISODate(year: number, month: number, day: number): string | null {
  if (month < 1 || month > 12 || day < 1 || day > 31) return null;
  const date = new Date(Date.UTC(year, month - 1, day));
  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() !== month - 1 ||
    date.getUTCDate() !== day
  )
    return null;
  return `${String(year).padStart(4, "0")}-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
}

export function excelSerialToISO(serial: number): string | null {
  if (!Number.isFinite(serial) || serial < 1) return null;
  const wholeDays = Math.floor(serial);
  // Excel's fictitious 1900-02-29 is mapped to 1900-02-28, as SheetJS does.
  const daysFromEpoch = wholeDays - 1;
  const date = new Date(Date.UTC(1899, 11, 31) + daysFromEpoch * 86400000);
  return dateToISO(date);
}

export function parseDateValue(value: RawCell): string | null {
  if (value instanceof Date) return dateToISO(value);
  if (typeof value === "number") return dateSerialToISO(value);
  if (typeof value !== "string") return null;
  const text = value.trim();
  const ymd = YMD_PATTERN.exec(text);
  if (ymd) return validISODate(Number(ymd[1]), Number(ymd[2]), Number(ymd[3]));
  const dmy = DMY_PATTERN.exec(text);
  if (dmy) {
    const rawYear = Number(dmy[3]);
    const year = dmy[3]?.length === 2 ? rawYear + (rawYear < 70 ? 2000 : 1900) : rawYear;
    return validISODate(year, Number(dmy[2]), Number(dmy[1]));
  }
  if (/^\d{5}(?:\.\d+)?$/.test(text)) return dateSerialToISO(Number(text));
  return null;
}

function dateSerialToISO(serial: number): string | null {
  return serial >= MIN_DATE_SERIAL && serial <= MAX_DATE_SERIAL ? excelSerialToISO(serial) : null;
}

export function parseBooleanValue(value: RawCell): boolean | null {
  if (typeof value === "boolean") return value;
  if (typeof value === "number") {
    if (value === 1) return true;
    if (value === 0) return false;
    return null;
  }
  if (typeof value !== "string") return null;
  const text = value.trim().toLocaleLowerCase("vi-VN");
  if (["true", "đúng", "yes", "y", "1"].includes(text)) return true;
  if (["false", "sai", "no", "n", "0"].includes(text)) return false;
  return null;
}

interface NumberParts {
  digits: string;
  negative: boolean;
  percent: boolean;
}

function splitNumber(value: string): NumberParts | null {
  let text = value
    .trim()
    .toLocaleLowerCase("vi-VN")
    .replace(/[\u2212\u2013]/g, "-");
  text = text.replace(/vnđ|vnd|đồng|đ|₫|usd|eur|\$|€|£/gu, "").replace(/\s/gu, "");
  const percent = text.endsWith("%");
  if (percent) text = text.slice(0, -1);
  let negative = false;
  if (/^\(.*\)$/.test(text)) {
    negative = true;
    text = text.slice(1, -1);
  }
  if (/^[+-]/.test(text)) {
    negative = negative || text.startsWith("-");
    text = text.slice(1);
  }
  return /^\d[\d.,]*$/.test(text) ? { digits: text, negative, percent } : null;
}

type Notation = "plain" | "vi" | "intl" | "ambiguous-dot" | "ambiguous-comma" | "invalid";

/** What a single value proves about its separators, without looking at the rest of the column. */
function readNotation(digits: string): Notation {
  if (/^\d+$/.test(digits)) return "plain";
  // "0.125" cannot be a thousands group; "1.234" can be either.
  if (/^[1-9]\d{0,2}\.\d{3}$/.test(digits)) return "ambiguous-dot";
  if (/^[1-9]\d{0,2},\d{3}$/.test(digits)) return "ambiguous-comma";
  if (/^\d{1,3}(?:\.\d{3})+(?:,\d+)?$/.test(digits) && !/^0+\.\d+$/.test(digits)) return "vi";
  if (/^\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(digits) && !/^0+,\d+$/.test(digits)) return "intl";
  if (/^\d+,\d+$/.test(digits)) return "vi";
  if (/^\d+\.\d+$/.test(digits)) return "intl";
  return "invalid";
}

/** "vi": 1.234.567,89. "intl": 1,234,567.89. */
export function analyseNumberColumn(values: RawCell[]): {
  format: Exclude<NumberFormat, "auto">;
  ambiguous: boolean;
} {
  const counts = { vi: 0, intl: 0, "ambiguous-dot": 0, "ambiguous-comma": 0 };
  for (const value of values) {
    if (typeof value !== "string" || isProtectedIdentifier(value)) continue;
    const parts = splitNumber(value);
    if (!parts) continue;
    const notation = readNotation(parts.digits);
    if (notation !== "plain" && notation !== "invalid") counts[notation] += 1;
  }
  const unclear = counts["ambiguous-dot"] + counts["ambiguous-comma"];
  const conflicting = counts.vi > 0 && counts.intl > 0;
  if (counts.vi || counts.intl) {
    return {
      format: counts.vi >= counts.intl ? "vi" : "intl",
      ambiguous: unclear > 0 && conflicting,
    };
  }
  // No proof either way: the separator that is present is read as a thousands separator.
  return {
    format: counts["ambiguous-comma"] > counts["ambiguous-dot"] ? "intl" : "vi",
    ambiguous: unclear > 0,
  };
}

/** Values that are clear on their own are read as written; `format` only settles "1.234" and "1,234". */
export function parseNumberValue(value: RawCell, format: NumberFormat = "auto"): number | null {
  if (typeof value === "number") return Number.isFinite(value) ? value : null;
  if (typeof value !== "string") return null;
  const parts = splitNumber(value);
  if (!parts) return null;
  let notation = readNotation(parts.digits);
  if (notation === "invalid") return null;
  if (notation === "ambiguous-dot" || notation === "ambiguous-comma") {
    notation = format === "auto" ? (notation === "ambiguous-dot" ? "vi" : "intl") : format;
  }
  let digits = parts.digits;
  if (notation === "vi") digits = digits.replace(/\./g, "").replace(",", ".");
  if (notation === "intl") digits = digits.replace(/,/g, "");
  // Beyond 15 significant digits a JavaScript number no longer holds the value exactly.
  if (digits.replace(".", "").replace(/^0+/, "").length > 15) return null;
  let result = Number(digits);
  if (parts.percent) result = Number((result / 100).toPrecision(15));
  return parts.negative && result !== 0 ? -result : result;
}

export function inferColumnType(values: RawCell[]): DataType {
  const nonEmpty = values.filter((value) => !isEmptyCell(value));
  if (!nonEmpty.length) return "text";
  if (nonEmpty.some(isProtectedIdentifier) || nonEmpty.every(isLongDigitString)) return "text";
  const enough = (matches: (value: RawCell) => boolean) =>
    nonEmpty.filter(matches).length >= nonEmpty.length * TYPE_THRESHOLD;
  // A column holding only 0 and 1 is more often a quantity than a yes/no answer.
  if (
    nonEmpty.every((value) => parseBooleanValue(value) !== null) &&
    nonEmpty.some((value) => !/^[01]$/.test(String(value).trim()))
  )
    return "boolean";
  const looksLikeDates = nonEmpty.some(
    (value) =>
      value instanceof Date ||
      (typeof value === "string" && parseDateValue(value) !== null && /[/.-]/.test(value)),
  );
  if (looksLikeDates && enough((value) => parseDateValue(value) !== null)) return "date";
  if (enough((value) => parseNumberValue(value) !== null)) return "number";
  return "text";
}

/** The first mostly-text row that is nearly as wide as the table; title rows above are narrower. */
export function detectHeaderRow(rows: RawCell[][]): number {
  const candidates = rows.slice(0, 30).map((row, index) => {
    const filled = row.filter((value) => !isEmptyCell(value));
    return {
      index,
      filled: filled.length,
      text: filled.filter(
        (value) =>
          typeof value === "string" &&
          parseNumberValue(value) === null &&
          parseDateValue(value) === null,
      ).length,
    };
  });
  const widest = Math.max(0, ...candidates.map((candidate) => candidate.filled));
  if (!widest) return 0;
  const wide = candidates.filter((candidate) => candidate.filled >= widest * 0.7);
  return (
    (wide.find((candidate) => candidate.text >= candidate.filled * 0.7) ?? wide[0])?.index ?? 0
  );
}

export function detectHeader(sheet: RawSheet): HeaderShape {
  return detectBravoHeader(sheet) ?? { index: detectHeaderRow(sheet.rows), count: 1 };
}

export function createTable(sheet: RawSheet, shape: HeaderShape = detectHeader(sheet)): TableData {
  const { rows } = sheet;
  const headerRowIndex = Math.max(0, Math.min(shape.index + shape.count, rows.length) - 1);
  const dataRows = rows.slice(headerRowIndex + 1);
  const width = rows.reduce((max, row) => Math.max(max, row.length), 1);
  const headers = readHeaderNames(sheet, shape);
  const matches = matchBravoFields(headers);
  const bravo =
    matches.filter(Boolean).length >= 15 && matches.some((match) => match?.fieldId === "F006");
  const usedNames = new Map<string, number>();
  const columns: ColumnConfig[] = Array.from({ length: width }, (_, position) => {
    const baseName =
      (headers[position] ?? "").normalize("NFC").replace(/\s+/g, " ").trim() ||
      `Cột ${position + 1}`;
    const count = (usedNames.get(baseName) ?? 0) + 1;
    usedNames.set(baseName, count);
    const name = count > 1 ? `${baseName} (${count})` : baseName;
    const match = bravo ? matches[position] : null;
    const field = bravoField(match?.fieldId);
    const inferred = () => inferColumnType(dataRows.map((row) => row[position]));
    return {
      key: `col_${position + 1}`,
      originalName: name,
      // A proposal keeps the original header until someone confirms it.
      displayName: field && match?.certain ? field.name : name,
      dataType: field?.dataType ?? (bravo && isBravoCodeHeader(name) ? "text" : inferred()),
      position,
      included: true,
      textCase: "keep" as TextCase,
      numberFormat: "auto" as NumberFormat,
      ...(bravo ? { fieldId: match?.fieldId ?? null, fieldConfirmed: match?.certain ?? true } : {}),
    };
  });
  return { columns, rows: dataRows, headerRowIndex, bravo };
}

/** Voucher lines may repeat legitimately, so repeats are pointed out instead of removed. */
export function defaultOptions(table: TableData): CleaningOptions {
  return { ...DEFAULT_CLEANING_OPTIONS, removeDuplicates: !table.bravo };
}

function originalValue(value: RawCell): string | null {
  if (value === null || value === undefined) return null;
  return textValue(value);
}

function changed(raw: RawCell, value: CellValue): boolean {
  const before = raw instanceof Date ? textValue(raw) : (raw ?? null);
  return JSON.stringify(before) !== JSON.stringify(value);
}

function convertValue(
  raw: RawCell,
  column: ColumnConfig,
  options: CleaningOptions,
  resolvedNumberFormat: Exclude<NumberFormat, "auto">,
): { value: CellValue; reason?: string } {
  if (isEmptyCell(raw)) return { value: null };
  if (column.dataType === "text") {
    return { value: applyTextCase(normaliseText(raw, options), column.textCase) };
  }
  if (column.dataType === "number") {
    if (isProtectedIdentifier(raw))
      return { value: null, reason: "Giống mã hoặc số điện thoại, không chuyển thành số" };
    const value = parseNumberValue(raw, resolvedNumberFormat);
    return value === null
      ? { value: null, reason: "Không thể chuyển giá trị thành số" }
      : { value };
  }
  if (column.dataType === "date") {
    const value = parseDateValue(raw);
    return value === null
      ? { value: null, reason: "Không thể chuyển giá trị thành ngày (dd/mm/yyyy)" }
      : { value };
  }
  const value = parseBooleanValue(raw);
  return value === null
    ? { value: null, reason: "Không thể chuyển giá trị thành đúng/sai" }
    : { value };
}

/** Voucher type, number, date and line code; the whole row when the file has no line code. */
function repeatKey(row: RawCell[], columns: ColumnConfig[]): string {
  const read = (id: string) => {
    const column = columns.find((item) => item.fieldId === id);
    return column ? textValue(row[column.position]).trim() : "";
  };
  if (!read("F068")) return JSON.stringify(row.map(textValue));
  return JSON.stringify(["F001", "F003", "F002", "F068"].map(read));
}

/** Only confirmed fields use a catalog: a proposed one could translate codes of another list. */
function columnLookups(columns: ColumnConfig[], catalogs: CatalogLookup[]) {
  const result = new Map<
    string,
    { catalog: CatalogLookup; translate: Translate; nameColumn: ColumnConfig | undefined }
  >();
  for (const catalog of catalogs) {
    if (!catalog.entries.length) continue;
    const translate = createTranslator(catalog.entries);
    for (const column of columns) {
      if (column.dataType !== "text" || !column.fieldConfirmed || !column.fieldId) continue;
      if (!catalog.fieldIds.includes(column.fieldId)) continue;
      const nameField = NAME_FIELD[column.fieldId];
      const nameColumn = nameField
        ? columns.find((item) => item.fieldId === nameField && item.fieldConfirmed)
        : undefined;
      result.set(column.key, { catalog, translate, nameColumn });
    }
  }
  return result;
}

export function cleanTable(
  table: TableData,
  columns: ColumnConfig[],
  options: CleaningOptions,
  catalogs: CatalogLookup[] = [],
): CleanedTable {
  const included = columns
    .filter((column) => column.included)
    .sort((a, b) => a.position - b.position);
  const numberFormats = new Map<string, Exclude<NumberFormat, "auto">>();
  const warnings: string[] = [];
  for (const column of included) {
    if (column.dataType !== "number") continue;
    const analysis = analyseNumberColumn(table.rows.map((row) => row[column.position]));
    const format = column.numberFormat === "auto" ? analysis.format : column.numberFormat;
    numberFormats.set(column.key, format);
    if (column.numberFormat === "auto" && analysis.ambiguous) {
      warnings.push(
        `Cột “${column.displayName}” có số chưa rõ dấu phân cách, đang đọc ${format === "vi" ? "“1.234” là một nghìn hai trăm ba mươi tư" : "“1,234” là một nghìn hai trăm ba mươi tư"}. Bạn có thể đổi cách đọc số cho cột này.`,
      );
    }
  }
  const nonEmptyColumns = included.filter((column) => {
    if (!options.dropEmptyColumns) return true;
    return table.rows.some((row) => !isEmptyCell(row[column.position]));
  });
  const emptyColumnsRemoved = included.length - nonEmptyColumns.length;
  const lookups = columnLookups(nonEmptyColumns, catalogs);
  const dateColumn = columns.find((column) => column.fieldId === "F002");
  const today = new Date().toISOString().slice(0, 10);
  const unknownCodes = new Map<string, UnknownCode>();
  let codesTranslated = 0;
  const rows: CleanedRow[] = [];
  const issues: DataIssue[] = [];
  let valuesChanged = 0;
  let emptyRowsRemoved = 0;
  let duplicatesRemoved = 0;
  const seen = new Set<string>();
  const suspectRowNumbers: number[] = [];
  let suspectRowsRemoved = 0;
  const repeats = new Set<string>();
  const repeatedRows: number[] = [];
  const amountColumn = table.bravo
    ? columns.find((column) => column.fieldId === "F006")
    : undefined;
  const amounts = { source: 0, removedSuspect: 0, removedDuplicate: 0, unreadable: 0 };
  for (const [index, rawRow] of table.rows.entries()) {
    // Row numbers are the ones shown in Excel, so an issue can be found in the source file.
    const rowNumber = table.headerRowIndex + index + 2;
    // Read straight from the source cell, independently of the cleaned value it is checked against.
    const rawAmount = amountColumn ? rawRow[amountColumn.position] : null;
    const amount = amountColumn
      ? parseNumberValue(rawAmount, numberFormats.get(amountColumn.key) ?? "vi")
      : null;
    amounts.source += amount ?? 0;
    if (amount === null && !isEmptyCell(rawAmount)) amounts.unreadable += 1;
    if (table.bravo && classifyBravoRow(rawRow, columns)) {
      suspectRowNumbers.push(rowNumber);
      if (options.suspectRows === "drop") {
        suspectRowsRemoved += 1;
        amounts.removedSuspect += amount ?? 0;
        continue;
      }
    }
    const data: Record<string, CellValue> = {};
    const rowIssues: DataIssue[] = [];
    let changedCount = 0;
    for (const column of nonEmptyColumns) {
      const raw = rawRow[column.position];
      const converted = convertValue(raw, column, options, numberFormats.get(column.key) ?? "vi");
      data[column.key] = converted.value;
      if (converted.reason) {
        rowIssues.push({
          rowNumber,
          columnKey: column.key,
          originalValue: originalValue(raw),
          reason: converted.reason,
        });
      }
      if (changed(raw, converted.value)) changedCount += 1;
    }
    if (
      options.dropEmptyRows &&
      rowIssues.length === 0 &&
      Object.values(data).every((value) => isEmptyCell(value))
    ) {
      emptyRowsRemoved += 1;
      continue;
    }
    if (options.removeDuplicates) {
      // Failed values are stored as null, so compare their originals: "n/a" and "31/02" are not duplicates.
      const signature = JSON.stringify([
        nonEmptyColumns.map((column) => data[column.key] ?? null),
        rowIssues.map((issue) => [issue.columnKey, issue.originalValue]),
      ]);
      if (seen.has(signature)) {
        duplicatesRemoved += 1;
        amounts.removedDuplicate += amount ?? 0;
        continue;
      }
      seen.add(signature);
    }
    if (table.bravo) {
      const key = repeatKey(rawRow, columns);
      if (repeats.has(key)) repeatedRows.push(rowNumber);
      repeats.add(key);
    }
    // After duplicates and totals are gone, so counts only cover rows that are kept.
    const date =
      (lookups.size && dateColumn && parseDateValue(rawRow[dateColumn.position])) || today;
    for (const [key, { catalog, translate, nameColumn }] of lookups) {
      const code = data[key];
      if (typeof code !== "string" || !code) continue;
      const result = translate(code, date);
      if (result.status === "known") {
        if (result.code !== code) codesTranslated += 1;
        data[key] = result.code;
        continue;
      }
      const id = JSON.stringify([key, result.status, codeKey(code)]);
      const known = unknownCodes.get(id);
      if (known) known.count += 1;
      else
        unknownCodes.set(id, {
          catalogId: catalog.id,
          catalogName: catalog.name,
          columnKey: key,
          code,
          name: nameColumn ? textValue(rawRow[nameColumn.position]).trim() || null : null,
          expired: result.status === "expired",
          count: 1,
          firstRow: rowNumber,
        });
    }
    rows.push({ rowNumber, data });
    for (const issue of rowIssues) issues.push(issue);
    valuesChanged += changedCount;
  }
  if (repeatedRows.length) {
    warnings.push(
      `Có ${repeatedRows.length} dòng nghi trùng, chưa xoá: dòng ${repeatedRows.slice(0, 10).join(", ")}${repeatedRows.length > 10 ? "…" : ""}.`,
    );
  }
  let amountCheck: AmountCheck | undefined;
  if (
    amountColumn &&
    nonEmptyColumns.includes(amountColumn) &&
    amountColumn.dataType === "number"
  ) {
    const kept = rows.reduce((sum, row) => sum + Number(row.data[amountColumn.key] ?? 0), 0);
    const difference = amounts.source - kept - amounts.removedSuspect - amounts.removedDuplicate;
    amountCheck = {
      ...amounts,
      kept,
      balanced: Math.abs(difference) < 0.01 && !amounts.unreadable,
    };
  }
  const summary = {
    rowsIn: table.rows.length,
    rowsKept: rows.length,
    duplicatesRemoved,
    emptyRowsRemoved,
    emptyColumnsRemoved,
    valuesChanged,
    issues: issues.length,
    warnings,
    ...(table.bravo ? { suspectRows: suspectRowNumbers.length, suspectRowsRemoved } : {}),
    ...(amountCheck ? { amounts: amountCheck } : {}),
    ...(lookups.size ? { codesTranslated, unknownCodes: unknownCodes.size } : {}),
  };
  return {
    columns: nonEmptyColumns,
    rows,
    issues,
    summary,
    suspectRowNumbers,
    unknownCodes: [...unknownCodes.values()],
  };
}
