import { formatDate } from "./format";

export interface CatalogRecord {
  id: string;
  name: string;
  fieldIds: string[];
  status: "active" | "retired";
  activeItems: number;
}

export interface CatalogEntry {
  sourceCode: string;
  targetCode: string;
  targetName: string | null;
  validFrom: string;
  validTo: string | null;
}

export interface CatalogItemRecord extends CatalogEntry {
  id: string;
  status: "active" | "retired";
}

/** An active catalog with the entries needed to standardise a file. */
export interface CatalogLookup {
  id: string;
  name: string;
  fieldIds: string[];
  entries: CatalogEntry[];
}

/** The date Bravo's design uses for "valid since the beginning". */
export const ALWAYS_FROM = "1900-01-01";

/** Fields of the Bravo dictionary that hold codes from the same list. */
export const CATALOG_PRESETS: Array<{ name: string; fieldIds: string[] }> = [
  { name: "Tài khoản", fieldIds: ["F007", "F008"] },
  { name: "Đối tượng", fieldIds: ["F011", "F013", "F015", "F016"] },
  { name: "Bộ phận", fieldIds: ["F019"] },
  { name: "Khoản mục phí", fieldIds: ["F021"] },
  { name: "Công đoạn", fieldIds: ["F023"] },
  { name: "Dự án, công trình, sản phẩm", fieldIds: ["F024", "F054", "F055"] },
  { name: "Vật tư", fieldIds: ["F034"] },
  { name: "Kho", fieldIds: ["F038", "F039"] },
  { name: "Đơn vị", fieldIds: ["F065"] },
  { name: "Ngân hàng", fieldIds: ["F061"] },
  { name: "Khoản mục dòng tiền", fieldIds: ["F063"] },
  { name: "Loại chứng từ", fieldIds: ["F001"] },
];

/** Field that carries the name of the code held by another field. */
export const NAME_FIELD: Record<string, string> = {
  F011: "F012",
  F013: "F014",
  F015: "F017",
  F016: "F018",
  F021: "F022",
  F024: "F025",
  F034: "F035",
  F061: "F062",
  F065: "F066",
};

/** Codes are equal when they differ only in case, outer spaces or Unicode form. */
export function codeKey(code: string): string {
  return code.normalize("NFC").trim().toUpperCase();
}

function validOn(entry: CatalogEntry, date: string): boolean {
  return entry.validFrom <= date && (entry.validTo === null || date <= entry.validTo);
}

export type Translation =
  { status: "known"; code: string } | { status: "unknown" } | { status: "expired" };

export type Translate = (code: string, date: string) => Translation;

/**
 * A code is known when it is listed as a source code, or already is one of the standard codes.
 * Validity is checked on the voucher date.
 */
export function createTranslator(entries: CatalogEntry[]): Translate {
  const sources = new Map<string, CatalogEntry[]>();
  const targets = new Map<string, CatalogEntry[]>();
  const add = (map: Map<string, CatalogEntry[]>, key: string, entry: CatalogEntry) => {
    const list = map.get(key);
    if (list) list.push(entry);
    else map.set(key, [entry]);
  };
  for (const entry of entries) {
    add(sources, codeKey(entry.sourceCode), entry);
    add(targets, codeKey(entry.targetCode), entry);
  }
  return (code, date) => {
    const key = codeKey(code);
    const listed = sources.get(key) ?? targets.get(key);
    if (!listed) return { status: "unknown" };
    const match =
      sources.get(key)?.find((entry) => validOn(entry, date)) ??
      targets.get(key)?.find((entry) => validOn(entry, date));
    return match ? { status: "known", code: match.targetCode } : { status: "expired" };
  };
}

/** Two entries of one code may not be valid on the same day. Returns the codes that break this. */
export function overlappingCodes(entries: CatalogEntry[]): string[] {
  const byCode = new Map<string, CatalogEntry[]>();
  for (const entry of entries) {
    const key = codeKey(entry.sourceCode);
    byCode.set(key, [...(byCode.get(key) ?? []), entry]);
  }
  const result: string[] = [];
  for (const list of byCode.values()) {
    const sorted = [...list].sort((a, b) => a.validFrom.localeCompare(b.validFrom));
    const overlap = sorted.some((entry, index) => {
      const next = sorted[index + 1];
      return next !== undefined && (entry.validTo === null || next.validFrom <= entry.validTo);
    });
    if (overlap) result.push(sorted[0]!.sourceCode);
  }
  return result;
}

export function validityText(item: { validFrom: string; validTo: string | null }): string {
  const from = item.validFrom === ALWAYS_FROM ? "" : `từ ${formatDate(item.validFrom)}`;
  const to = item.validTo ? `đến ${formatDate(item.validTo)}` : "";
  const text = [from, to].filter(Boolean).join(" ");
  return text ? text.charAt(0).toUpperCase() + text.slice(1) : "Luôn hiệu lực";
}
