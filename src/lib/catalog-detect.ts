import {
  ALWAYS_FROM,
  CATALOG_PRESETS,
  NAME_FIELD,
  codeKey,
  type CatalogEntry,
  type CatalogLookup,
} from "./catalog";
import type { CleanedTable, ColumnConfig } from "./excel-types";

export interface DetectedCode {
  code: string;
  /** The name seen most often next to the code. */
  name: string | null;
  otherNames: string[];
  count: number;
}

/** Two codes that may stand for the same thing. Never merged unless the user says so. */
export interface PossibleMerge {
  code: string;
  into: string;
  reason: "code" | "name";
  name: string | null;
}

export interface DetectedCatalog {
  name: string;
  /** An active catalog that is still empty is filled instead of creating another one. */
  catalogId: string | null;
  fieldIds: string[];
  codes: DetectedCode[];
  merges: PossibleMerge[];
}

class Counter {
  private readonly counts = new Map<string, number>();
  add(value: string) {
    this.counts.set(value, (this.counts.get(value) ?? 0) + 1);
  }
  /** Most frequent first; ties keep the order of the file. */
  ranked(): string[] {
    return [...this.counts].sort((a, b) => b[1] - a[1]).map(([value]) => value);
  }
}

/** Equal for codes that differ only in punctuation, spaces or leading zeros: "KH-01" and "KH01". */
function looseCode(code: string): string {
  return codeKey(code)
    .replace(/[^\p{L}\p{N}]/gu, "")
    .replace(/^0+(?=.)/, "");
}

function looseName(name: string): string {
  return name.normalize("NFC").toLowerCase().replace(/\s+/g, " ").trim();
}

function findMerges(codes: DetectedCode[]): PossibleMerge[] {
  const merges: PossibleMerge[] = [];
  const compare = (reason: PossibleMerge["reason"], keyOf: (item: DetectedCode) => string) => {
    const merged = new Set(merges.map((item) => item.code));
    const first = new Map<string, DetectedCode>();
    // Codes are sorted by use, so the first one of a group is the one used most.
    for (const item of codes) {
      const key = merged.has(item.code) ? "" : keyOf(item);
      if (!key) continue;
      const main = first.get(key);
      if (main) merges.push({ code: item.code, into: main.code, reason, name: item.name });
      else first.set(key, item);
    }
  };
  compare("code", (item) => looseCode(item.code));
  compare("name", (item) => looseName(item.name ?? ""));
  return merges;
}

function collectCodes(
  cleaned: CleanedTable,
  pairs: Array<{ code: ColumnConfig; name: ColumnConfig | undefined }>,
): DetectedCode[] {
  const totals = new Set(cleaned.suspectRowNumbers);
  const found = new Map<string, { spellings: Counter; names: Counter; count: number }>();
  for (const row of cleaned.rows) {
    if (totals.has(row.rowNumber)) continue;
    for (const pair of pairs) {
      const code = row.data[pair.code.key];
      if (typeof code !== "string" || !code.trim()) continue;
      const key = codeKey(code);
      let item = found.get(key);
      if (!item) {
        item = { spellings: new Counter(), names: new Counter(), count: 0 };
        found.set(key, item);
      }
      item.count += 1;
      item.spellings.add(code.trim());
      const name = pair.name ? row.data[pair.name.key] : null;
      if (typeof name === "string" && name.trim()) item.names.add(name.trim());
    }
  }
  return [...found.values()]
    .sort((a, b) => b.count - a.count)
    .map(({ spellings, names, count }) => {
      const [name = null, ...otherNames] = names.ranked();
      return { code: spellings.ranked()[0]!, name, otherNames, count };
    });
}

/**
 * Finds the code lists inside a Bravo file for which there is no catalog yet. Like translation, it
 * only trusts columns whose dictionary field the user or an exact header has confirmed.
 */
export function detectCatalogs(
  cleaned: CleanedTable,
  catalogs: CatalogLookup[],
): DetectedCatalog[] {
  const columnOf = (fieldId: string | undefined) =>
    cleaned.columns.find(
      (column) =>
        column.fieldId === fieldId &&
        fieldId !== undefined &&
        column.fieldConfirmed &&
        column.dataType === "text",
    );
  return CATALOG_PRESETS.flatMap((preset) => {
    const users = catalogs.filter((catalog) =>
      catalog.fieldIds.some((id) => preset.fieldIds.includes(id)),
    );
    const empty = users.find((catalog) => !catalog.entries.length);
    const fieldIds = empty
      ? empty.fieldIds
      : preset.fieldIds.filter((id) => !users.some((catalog) => catalog.fieldIds.includes(id)));
    const pairs = fieldIds.flatMap((id) => {
      const code = columnOf(id);
      return code ? [{ code, name: columnOf(NAME_FIELD[id]) }] : [];
    });
    const codes = collectCodes(cleaned, pairs);
    if (!codes.length) return [];
    return [
      {
        name: empty?.name ?? preset.name,
        catalogId: empty?.id ?? null,
        fieldIds,
        codes,
        merges: findMerges(codes),
      },
    ];
  }).filter(
    // One empty catalog can cover the fields of two presets.
    (item, index, all) =>
      item.catalogId === null ||
      all.findIndex((other) => other.catalogId === item.catalogId) === index,
  );
}

export function detectedEntries(catalog: DetectedCatalog, merged: Set<string>): CatalogEntry[] {
  const names = new Map(catalog.codes.map((item) => [item.code, item.name]));
  const targets = new Map(
    catalog.merges.filter((item) => merged.has(item.code)).map((item) => [item.code, item.into]),
  );
  return catalog.codes.map(({ code }) => {
    let target = code;
    // A code can be merged by name into one that is itself merged by spelling.
    for (let next = targets.get(target); next !== undefined; next = targets.get(target))
      target = next;
    return {
      sourceCode: code,
      targetCode: target,
      targetName: names.get(target) ?? null,
      validFrom: ALWAYS_FROM,
      validTo: null,
    };
  });
}
