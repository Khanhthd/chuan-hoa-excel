import type {
  DatasetColumnRecord,
  DatasetRowRecord,
  DatasetStatistics,
  DateGrain,
  ReportConfig,
  ReportResultRow,
} from "./dataset-types";
import type { CellValue } from "./excel-types";
import { sumDecimals } from "./decimal";

const EMPTY = "(Trống)";
const collator = new Intl.Collator("vi", { numeric: false });

/** Cells are searched as stored, so turn the way a value is displayed into the way it is stored. */
function searchTerms(search: string): string[] {
  const text = search.normalize("NFC").trim().toLowerCase();
  const date = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(text);
  if (date) return [text, `${date[3]}-${date[2]!.padStart(2, "0")}-${date[1]!.padStart(2, "0")}`];
  if (/^-?\d{1,3}(\.\d{3})*(,\d+)?$/.test(text))
    return [text, text.replace(/\./g, "").replace(",", ".")];
  return [text];
}

function compareCells(a: CellValue, b: CellValue): number {
  if (typeof a === "number" && typeof b === "number") return a - b;
  return collator.compare(String(a), String(b));
}

export function selectRows(
  rows: DatasetRowRecord[],
  query: { search: string; sortKey: string | null; sortDir: "asc" | "desc" },
): DatasetRowRecord[] {
  const terms = searchTerms(query.search);
  const found = terms[0]
    ? rows.filter((row) =>
        Object.values(row.data).some((value) => {
          if (value === null) return false;
          const text = String(value).normalize("NFC").toLowerCase();
          return terms.some((term) => text.includes(term));
        }),
      )
    : [...rows];
  const { sortKey } = query;
  const direction = query.sortDir === "asc" ? 1 : -1;
  return found.sort((a, b) => {
    const left = sortKey === null ? null : (a.data[sortKey] ?? null);
    const right = sortKey === null ? null : (b.data[sortKey] ?? null);
    if (sortKey === null) return (a.rowNumber - b.rowNumber) * direction;
    // Empty cells stay at the end in both directions.
    if (left === null || right === null)
      return Number(left === null) - Number(right === null) || a.rowNumber - b.rowNumber;
    return compareCells(left, right) * direction || a.rowNumber - b.rowNumber;
  });
}

function numbersOf(rows: DatasetRowRecord[], key: string): number[] {
  return rows.flatMap((row) => {
    const value = row.data[key];
    return typeof value === "number" ? [value] : [];
  });
}

export function computeStatistics(
  rows: DatasetRowRecord[],
  columns: DatasetColumnRecord[],
): DatasetStatistics {
  return {
    totalRows: rows.length,
    numbers: columns
      .filter((column) => column.dataType === "number")
      .map(({ key, displayName }) => {
        const values = numbersOf(rows, key);
        const sum = values.length ? sumDecimals(values) : null;
        return {
          key,
          displayName,
          sum,
          average: sum === null ? null : sum / values.length,
          min: values.length ? values.reduce((a, b) => Math.min(a, b)) : null,
          max: values.length ? values.reduce((a, b) => Math.max(a, b)) : null,
        };
      }),
    missing: columns.map(({ key, displayName }) => {
      const missing = rows.filter((row) => (row.data[key] ?? null) === null).length;
      return {
        key,
        displayName,
        missingPercent: rows.length ? Math.round((missing * 10000) / rows.length) / 100 : 0,
      };
    }),
  };
}

function period(date: string, grain: DateGrain): string {
  if (grain === "day") return date.slice(0, 10);
  if (grain === "month") return date.slice(0, 7);
  if (grain === "year") return date.slice(0, 4);
  return `${date.slice(0, 4)}-Q${Math.ceil(Number(date.slice(5, 7)) / 3)}`;
}

/** Largest groups first; groups without a value last. */
export function computeReport(
  rows: DatasetRowRecord[],
  columns: DatasetColumnRecord[],
  config: ReportConfig,
): ReportResultRow[] {
  const typeOf = (key: string | null) => columns.find((column) => column.key === key)?.dataType;
  const groupType = typeOf(config.groupKey);
  if (groupType !== "text" && groupType !== "date")
    throw new Error("Cột nhóm phải là văn bản hoặc ngày");
  if (config.measure !== "count" && typeOf(config.valueKey) !== "number")
    throw new Error("Cột giá trị phải là số");
  const isDate = groupType === "date";
  const groups = new Map<string, DatasetRowRecord[]>();
  for (const row of rows) {
    const value = row.data[config.groupKey] ?? "";
    const text = String(value);
    if (isDate && (config.startDate || config.endDate)) {
      const day = text.slice(0, 10);
      if (!day) continue;
      if (config.startDate && day < config.startDate) continue;
      if (config.endDate && day > config.endDate) continue;
    }
    const group = text === "" ? EMPTY : isDate ? period(text, config.dateGrain) : text;
    const list = groups.get(group);
    if (list) list.push(row);
    else groups.set(group, [row]);
  }
  return [...groups]
    .map(([groupValue, members]) => {
      if (config.measure === "count") return { groupValue, measureValue: members.length };
      const values = numbersOf(members, config.valueKey!);
      if (!values.length) return { groupValue, measureValue: null };
      const sum = sumDecimals(values);
      return { groupValue, measureValue: config.measure === "sum" ? sum : sum / values.length };
    })
    .sort((a, b) =>
      a.measureValue === null || b.measureValue === null
        ? Number(a.measureValue === null) - Number(b.measureValue === null)
        : b.measureValue - a.measureValue,
    )
    .slice(0, config.topN);
}
