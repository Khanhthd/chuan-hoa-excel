import type { CellValue, DataType } from "./excel-types";

export const DATA_TYPE_LABELS: Record<DataType, string> = {
  text: "Văn bản",
  number: "Số",
  date: "Ngày",
  boolean: "Đúng/sai",
};

export function formatNumber(value: number | null | undefined, maximumFractionDigits = 2): string {
  if (value === null || value === undefined || !Number.isFinite(value)) return "—";
  return new Intl.NumberFormat("vi-VN", { maximumFractionDigits }).format(value);
}

export function formatDate(value: string | null | undefined): string {
  if (!value) return "—";
  const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(value);
  return match ? `${match[3]}/${match[2]}/${match[1]}` : value;
}

export function formatCell(value: CellValue | undefined, dataType: DataType): string {
  if (value === null || value === undefined || value === "") return "—";
  if (dataType === "number" && typeof value === "number") return formatNumber(value, 6);
  if (dataType === "date" && typeof value === "string") return formatDate(value);
  if (dataType === "boolean" && typeof value === "boolean") return value ? "Đúng" : "Sai";
  return String(value);
}

export function formatDateTime(value: string): string {
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return value;
  return new Intl.DateTimeFormat("vi-VN", { dateStyle: "short", timeStyle: "short" }).format(date);
}
