import {
  codeKey,
  overlappingCodes,
  type CatalogEntry,
  type CatalogItemRecord,
  type CatalogLookup,
  type CatalogRecord,
} from "./catalog";
import { database, newId, now, type StoredCatalog, type StoredItem } from "./db";

const byText = new Intl.Collator("vi").compare;

function withoutCatalog({ catalogId: _catalogId, ...item }: StoredItem): CatalogItemRecord {
  return item;
}

function tidy(entry: CatalogEntry): CatalogEntry {
  const text = (value: string) => value.normalize("NFC").trim();
  const result = {
    sourceCode: text(entry.sourceCode),
    targetCode: text(entry.targetCode),
    targetName: text(entry.targetName ?? "") || null,
    validFrom: entry.validFrom,
    validTo: entry.validTo,
  };
  if (!result.sourceCode || !result.targetCode) throw new Error("Mã không được để trống.");
  if (result.validTo && result.validTo < result.validFrom)
    throw new Error("Ngày hết hiệu lực phải sau ngày bắt đầu.");
  return result;
}

export async function listCatalogs(): Promise<CatalogRecord[]> {
  const tx = (await database()).transaction(["catalogs", "items"]);
  const [catalogs, items] = await Promise.all([
    tx.objectStore("catalogs").getAll(),
    tx.objectStore("items").getAll(),
  ]);
  const counts = new Map<string, number>();
  for (const item of items)
    if (item.status === "active") counts.set(item.catalogId, (counts.get(item.catalogId) ?? 0) + 1);
  return catalogs
    .map((catalog) => ({ ...catalog, activeItems: counts.get(catalog.id) ?? 0 }))
    .sort((a, b) => byText(a.name, b.name));
}

export async function saveCatalog(
  input: Omit<StoredCatalog, "id"> & { id: string | null },
): Promise<string> {
  const catalog: StoredCatalog = {
    id: input.id ?? newId(),
    name: input.name.normalize("NFC").trim(),
    fieldIds: input.fieldIds,
    status: input.status,
  };
  const tx = (await database()).transaction(["catalogs", "meta"], "readwrite");
  const others = (await tx.objectStore("catalogs").getAll()).filter(
    (item) => item.id !== catalog.id,
  );
  if (others.some((item) => item.name === catalog.name))
    throw new Error("Đã có danh mục cùng tên.");
  const clash = others.find(
    (item) =>
      catalog.status === "active" &&
      item.status === "active" &&
      item.fieldIds.some((field) => catalog.fieldIds.includes(field)),
  );
  if (clash) throw new Error(`Có trường đã dùng danh mục “${clash.name}”.`);
  void tx.objectStore("catalogs").put(catalog);
  void tx.objectStore("meta").put(now(), "changedAt");
  await tx.done;
  return catalog.id;
}

export async function listCatalogItems(query: {
  catalogId: string;
  search: string;
  page: number;
  pageSize: number;
}): Promise<{ items: CatalogItemRecord[]; total: number }> {
  const search = query.search.normalize("NFC").trim().toLowerCase();
  const items = (await (await database()).getAllFromIndex("items", "catalogId", query.catalogId))
    .filter(
      (item) =>
        !search ||
        [item.sourceCode, item.targetCode, item.targetName ?? ""].some((text) =>
          text.toLowerCase().includes(search),
        ),
    )
    .sort(
      (a, b) =>
        a.status.localeCompare(b.status) ||
        byText(a.sourceCode, b.sourceCode) ||
        a.validFrom.localeCompare(b.validFrom),
    );
  const from = (query.page - 1) * query.pageSize;
  return {
    items: items.slice(from, from + query.pageSize).map(withoutCatalog),
    total: items.length,
  };
}

/** Checks the whole catalog after the change, then writes the changed items and their history. */
async function writeItems(
  catalogId: string,
  plan: (current: StoredItem[]) => StoredItem[],
): Promise<void> {
  const tx = (await database()).transaction(["items", "history", "meta"], "readwrite");
  const store = tx.objectStore("items");
  const before = new Map(
    (await store.index("catalogId").getAll(catalogId)).map((item) => [item.id, item]),
  );
  const changed = plan([...before.values()]).filter(
    (item) => JSON.stringify(item) !== JSON.stringify(before.get(item.id)),
  );
  const after = new Map(before);
  for (const item of changed) after.set(item.id, item);

  const starts = new Set<string>();
  for (const item of after.values()) {
    const start = `${codeKey(item.sourceCode)}\n${item.validFrom}`;
    if (starts.has(start))
      throw new Error(
        `Mã ${item.sourceCode} đã có với cùng ngày bắt đầu hiệu lực. Hãy sửa hoặc dùng lại mã đó.`,
      );
    starts.add(start);
  }
  const [overlap] = overlappingCodes(
    [...after.values()].filter((item) => item.status === "active"),
  );
  if (overlap) throw new Error(`Mã ${overlap} đã có và trùng thời gian hiệu lực.`);

  const history = tx.objectStore("history");
  let id = (await history.openKeyCursor(null, "prev"))?.key ?? 0;
  const changedAt = now();
  for (const item of changed) {
    const old = before.get(item.id);
    void store.put(item);
    void history.add({
      id: ++id,
      itemId: item.id,
      before: old ? withoutCatalog(old) : null,
      after: withoutCatalog(item),
      changedAt,
    });
  }
  void tx.objectStore("meta").put(changedAt, "changedAt");
  await tx.done;
}

export async function saveCatalogItem(input: {
  id: string | null;
  catalogId: string;
  status: CatalogItemRecord["status"];
  entry: CatalogEntry;
}): Promise<void> {
  const { catalogId, status } = input;
  const entry = tidy(input.entry);
  await writeItems(catalogId, () => [{ ...entry, id: input.id ?? newId(), status, catalogId }]);
}

/** Codes already listed with the same start date are updated, the others are added. */
export async function importCatalogItems(
  catalogId: string,
  entries: CatalogEntry[],
): Promise<number> {
  const clean = entries.map(tidy);
  await writeItems(catalogId, (current) => {
    const keyOf = (entry: CatalogEntry) => `${codeKey(entry.sourceCode)}\n${entry.validFrom}`;
    const ids = new Map(current.map((item) => [keyOf(item), item.id]));
    return clean.map((entry) => ({
      ...entry,
      id: ids.get(keyOf(entry)) ?? newId(),
      status: "active",
      catalogId,
    }));
  });
  return clean.length;
}

export async function getCatalogLookups(): Promise<CatalogLookup[]> {
  const tx = (await database()).transaction(["catalogs", "items"]);
  const [catalogs, items] = await Promise.all([
    tx.objectStore("catalogs").getAll(),
    tx.objectStore("items").getAll(),
  ]);
  const lookups = new Map(
    catalogs
      .filter((catalog) => catalog.status === "active")
      .sort((a, b) => byText(a.name, b.name))
      .map(({ id, name, fieldIds }) => [id, { id, name, fieldIds, entries: [] as CatalogEntry[] }]),
  );
  for (const { sourceCode, targetCode, targetName, validFrom, validTo, ...item } of items)
    if (item.status === "active")
      lookups
        .get(item.catalogId)
        ?.entries.push({ sourceCode, targetCode, targetName, validFrom, validTo });
  return [...lookups.values()];
}

export async function listCatalogItemHistory(itemId: string) {
  const changes = await (await database()).getAllFromIndex("history", "itemId", itemId);
  return changes.sort((a, b) => b.id - a.id).slice(0, 50);
}

/** Creates a catalog together with its codes, or fills an empty one: both or neither. */
export async function createCatalogWithItems(
  catalog: { id: string | null; name: string; fieldIds: string[] },
  entries: CatalogEntry[],
): Promise<void> {
  if (catalog.id) {
    await importCatalogItems(catalog.id, entries);
    return;
  }
  // A retired catalog keeps its name, so the new one gets a number.
  const names = new Set((await listCatalogs()).map((item) => item.name));
  let name = catalog.name;
  for (let index = 2; names.has(name); index += 1) name = `${catalog.name} ${index}`;
  const id = await saveCatalog({ id: null, name, fieldIds: catalog.fieldIds, status: "active" });
  try {
    await importCatalogItems(id, entries);
  } catch (error) {
    await (await database()).delete("catalogs", id);
    throw error;
  }
}
