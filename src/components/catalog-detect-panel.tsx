import { useMemo, useState } from "react";
import { Loader2, WandSparkles } from "lucide-react";
import { toast } from "sonner";
import { Button } from "@/components/ui/button";
import { Checkbox } from "@/components/ui/checkbox";
import { Label } from "@/components/ui/label";
import { useRefreshCatalogs } from "@/hooks/use-refresh-catalogs";
import { bravoField } from "@/lib/bravo";
import { CATALOG_PRESETS, type CatalogLookup } from "@/lib/catalog";
import { detectCatalogs, detectedEntries, type DetectedCatalog } from "@/lib/catalog-detect";
import { createCatalogWithItems } from "@/lib/catalogs";
import type { CleanedTable } from "@/lib/excel-types";
import { formatNumber } from "@/lib/format";

const SHOWN = 20;
const CODE_FIELDS = new Set(CATALOG_PRESETS.flatMap((preset) => preset.fieldIds));

function toggled(set: Set<string>, key: string, on: boolean): Set<string> {
  const next = new Set(set);
  if (on) next.add(key);
  else next.delete(key);
  return next;
}

export function CatalogDetectPanel({
  cleaned,
  catalogs,
  disabled,
}: {
  cleaned: CleanedTable;
  catalogs: CatalogLookup[];
  disabled: boolean;
}) {
  const refresh = useRefreshCatalogs();
  const [skipped, setSkipped] = useState(new Set<string>());
  const [merged, setMerged] = useState(new Set<string>());
  const [busy, setBusy] = useState(false);
  const detected = useMemo(() => detectCatalogs(cleaned, catalogs), [cleaned, catalogs]);
  const chosen = detected.filter((catalog) => !skipped.has(catalog.name));
  const codeCount = chosen.reduce((sum, catalog) => sum + catalog.codes.length, 0);
  const pending = cleaned.columns.filter(
    (column) => column.fieldId && !column.fieldConfirmed && CODE_FIELDS.has(column.fieldId),
  ).length;
  const mergeKey = (catalog: DetectedCatalog, code: string) => `${catalog.name}|${code}`;

  async function create() {
    setBusy(true);
    let done = 0;
    try {
      for (const catalog of chosen) {
        const merges = catalog.merges
          .map((item) => item.code)
          .filter((code) => merged.has(mergeKey(catalog, code)));
        await createCatalogWithItems(
          { id: catalog.catalogId, name: catalog.name, fieldIds: catalog.fieldIds },
          detectedEntries(catalog, new Set(merges)),
        );
        done += 1;
      }
      toast.success(`Đã tạo ${formatNumber(done)} danh mục với ${formatNumber(codeCount)} mã`);
    } catch (error) {
      const reason = error instanceof Error ? error.message : "Lỗi không xác định";
      toast.error(`Đã tạo ${done}/${chosen.length} danh mục. ${reason}`);
    } finally {
      await refresh();
      setBusy(false);
    }
  }

  if (!detected.length) return null;
  return (
    <section
      className="space-y-4 rounded-lg border bg-card p-4 text-sm"
      aria-label="Danh mục nhận diện từ tệp"
    >
      <div className="flex flex-wrap items-start justify-between gap-3">
        <div className="max-w-3xl space-y-1">
          <h2 className="font-semibold">
            Nhận diện được {formatNumber(detected.length)} danh mục trong tệp
          </h2>
          <p className="text-muted-foreground">
            Mã và tên lấy từ tệp này, chưa đối chiếu với danh mục gốc trong Bravo. Sau khi tạo, bạn
            sửa được ở trang Danh mục.
          </p>
          {pending > 0 && (
            <p>Còn {formatNumber(pending)} cột mã chưa xác nhận trường nên chưa được nhận diện.</p>
          )}
        </div>
        <Button disabled={disabled || busy || !chosen.length} onClick={() => void create()}>
          {busy ? <Loader2 className="animate-spin" /> : <WandSparkles />}
          Tạo {formatNumber(chosen.length)} danh mục, {formatNumber(codeCount)} mã
        </Button>
      </div>
      {detected.map((catalog) => {
        const conflicts = catalog.codes.filter((item) => item.otherNames.length > 0);
        const id = `detect-${catalog.fieldIds[0]}`;
        return (
          <div key={catalog.name} className="space-y-2 border-t pt-3">
            <div className="flex items-center gap-2">
              <Checkbox
                id={id}
                checked={!skipped.has(catalog.name)}
                onCheckedChange={(on) => setSkipped(toggled(skipped, catalog.name, on !== true))}
              />
              <Label htmlFor={id}>
                {catalog.name}: {formatNumber(catalog.codes.length)} mã
              </Label>
            </div>
            <details className="pl-6">
              <summary className="cursor-pointer text-muted-foreground">
                Xem mã, lấy từ{" "}
                {catalog.fieldIds.map((field) => bravoField(field)?.name ?? field).join(", ")}
              </summary>
              <div className="mt-2 overflow-x-auto">
                <table className="w-full min-w-[420px]">
                  <thead className="text-left text-xs text-muted-foreground">
                    <tr>
                      <th className="py-1 pr-3 font-medium">Mã</th>
                      <th className="py-1 pr-3 font-medium">Tên</th>
                      <th className="py-1 text-right font-medium">Số ô</th>
                    </tr>
                  </thead>
                  <tbody>
                    {catalog.codes.slice(0, SHOWN).map((item) => (
                      <tr key={item.code} className="border-t">
                        <td className="py-1 pr-3">{item.code}</td>
                        <td className="py-1 pr-3">{item.name}</td>
                        <td className="py-1 text-right tabular-nums">{formatNumber(item.count)}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              {catalog.codes.length > SHOWN && (
                <p className="mt-1 text-muted-foreground">
                  Còn {formatNumber(catalog.codes.length - SHOWN)} mã nữa.
                </p>
              )}
            </details>
            {catalog.merges.length > 0 && (
              <details className="pl-6">
                <summary className="cursor-pointer font-medium">
                  {formatNumber(catalog.merges.length)} mã có thể trùng, đánh dấu nếu muốn gộp
                </summary>
                <ul className="mt-2 max-h-72 space-y-2 overflow-y-auto">
                  {catalog.merges.map((item, index) => {
                    const key = mergeKey(catalog, item.code);
                    return (
                      <li key={key} className="flex items-start gap-2">
                        <Checkbox
                          id={`${id}-merge-${index}`}
                          checked={merged.has(key)}
                          onCheckedChange={(on) => setMerged(toggled(merged, key, on === true))}
                        />
                        <Label
                          htmlFor={`${id}-merge-${index}`}
                          className="font-normal leading-normal"
                        >
                          Đổi <strong>{item.code}</strong> thành <strong>{item.into}</strong>
                          {item.reason === "code"
                            ? " (mã gần giống nhau)"
                            : ` (cùng tên “${item.name}”)`}
                        </Label>
                      </li>
                    );
                  })}
                </ul>
              </details>
            )}
            {conflicts.length > 0 && (
              <details className="pl-6">
                <summary className="cursor-pointer font-medium">
                  {formatNumber(conflicts.length)} mã có nhiều tên, app lấy tên gặp nhiều nhất
                </summary>
                <ul className="mt-2 max-h-72 space-y-1 overflow-y-auto">
                  {conflicts.slice(0, SHOWN).map((item) => (
                    <li key={item.code}>
                      <strong>{item.code}</strong>: lấy “{item.name}”, bỏ{" "}
                      {item.otherNames.map((name) => `“${name}”`).join(", ")}
                    </li>
                  ))}
                  {conflicts.length > SHOWN && (
                    <li className="text-muted-foreground">
                      Còn {formatNumber(conflicts.length - SHOWN)} mã nữa.
                    </li>
                  )}
                </ul>
              </details>
            )}
          </div>
        );
      })}
    </section>
  );
}
