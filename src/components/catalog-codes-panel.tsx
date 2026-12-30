import { useState } from "react";
import { useQueryClient } from "@tanstack/react-query";
import { Link } from "@tanstack/react-router";
import { toast } from "sonner";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { ALWAYS_FROM, codeKey } from "@/lib/catalog";
import { importCatalogItems } from "@/lib/catalogs";
import type { CleanedTable, UnknownCode } from "@/lib/excel-types";
import { formatNumber } from "@/lib/format";

const SHOWN = 20;

/** The same code can be missing from several columns that share a catalog, such as debit and credit. */
function groupCodes(codes: UnknownCode[]): UnknownCode[] {
  const groups = new Map<string, UnknownCode>();
  for (const item of codes) {
    const key = JSON.stringify([item.catalogId, item.expired, codeKey(item.code)]);
    const group = groups.get(key);
    groups.set(
      key,
      group
        ? {
            ...group,
            name: group.name ?? item.name,
            count: group.count + item.count,
            firstRow: Math.min(group.firstRow, item.firstRow),
          }
        : item,
    );
  }
  return [...groups.values()];
}

export function CatalogCodesPanel({
  cleaned,
  catalogCount,
}: {
  cleaned: CleanedTable;
  catalogCount: number;
}) {
  const queryClient = useQueryClient();
  const [targets, setTargets] = useState<Record<string, string>>({});
  const [busy, setBusy] = useState(false);
  const codes = groupCodes(cleaned.unknownCodes);
  const catalogs = [...new Map(codes.map((item) => [item.catalogId, item.catalogName]))];
  const idOf = (item: UnknownCode) => `${item.catalogId}|${codeKey(item.code)}`;

  async function add(items: UnknownCode[]) {
    setBusy(true);
    try {
      await importCatalogItems(
        items[0]!.catalogId,
        items.slice(0, 5000).map((item) => {
          const target = targets[idOf(item)]?.trim() || item.code;
          return {
            sourceCode: item.code,
            targetCode: target,
            // The name in the file belongs to the file's code, not to another standard code.
            targetName: codeKey(target) === codeKey(item.code) ? item.name : null,
            validFrom: ALWAYS_FROM,
            validTo: null,
          };
        }),
      );
      await queryClient.invalidateQueries({ queryKey: ["catalog-lookups"] });
      await queryClient.invalidateQueries({ queryKey: ["catalogs"] });
      toast.success(`Đã thêm ${formatNumber(items.length)} mã vào ${items[0]!.catalogName}`);
    } catch (error) {
      toast.error(error instanceof Error ? error.message : "Không thêm được mã");
    } finally {
      setBusy(false);
    }
  }

  return (
    <section className="space-y-4 rounded-lg border bg-card p-4 text-sm" aria-label="Danh mục mã">
      <div className="flex flex-wrap items-center gap-x-4 gap-y-2">
        <h2 className="font-semibold">Danh mục mã</h2>
        {catalogCount === 0 ? (
          <p className="text-muted-foreground">
            Chưa có danh mục nào có mã, nên mã trong tệp được giữ nguyên.
          </p>
        ) : (
          <p>
            {formatNumber(cleaned.summary.codesTranslated ?? 0)} ô được đổi sang mã chuẩn
            {codes.length > 0 && (
              <strong className="font-semibold">
                , {formatNumber(codes.length)} mã cần xem lại
              </strong>
            )}
          </p>
        )}
        <Link to="/danh-muc" className="text-primary hover:underline">
          Mở danh mục
        </Link>
      </div>
      {codes.length > 0 && (
        <p className="text-muted-foreground">
          Các mã này vẫn được lưu nguyên và ghi vào danh sách lỗi dữ liệu.
        </p>
      )}
      {catalogs.map(([id, name]) => {
        const items = codes.filter((item) => item.catalogId === id);
        const missing = items.filter((item) => !item.expired);
        return (
          <div key={id} className="space-y-2 border-t pt-4">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h3 className="font-medium">
                {name}: {formatNumber(items.length)} mã
              </h3>
              {missing.length > 0 && (
                <Button
                  size="sm"
                  variant="outline"
                  disabled={busy}
                  onClick={() => void add(missing)}
                >
                  Thêm cả {formatNumber(missing.length)} mã
                </Button>
              )}
            </div>
            <div className="overflow-x-auto">
              <table className="w-full min-w-[620px]">
                <thead className="text-left text-xs text-muted-foreground">
                  <tr>
                    <th className="py-1 pr-3 font-medium">Mã trong tệp</th>
                    <th className="py-1 pr-3 font-medium">Tên trong tệp</th>
                    <th className="py-1 pr-3 text-right font-medium">Số ô</th>
                    <th className="py-1 pr-3 text-right font-medium">Dòng đầu tiên</th>
                    <th className="py-1 pr-3 font-medium">Mã chuẩn</th>
                    <th />
                  </tr>
                </thead>
                <tbody>
                  {items.slice(0, SHOWN).map((item) => (
                    <tr key={`${idOf(item)}|${item.expired}`} className="border-t">
                      <td className="py-1.5 pr-3">{item.code}</td>
                      <td className="max-w-60 truncate py-1.5 pr-3">{item.name}</td>
                      <td className="py-1.5 pr-3 text-right tabular-nums">
                        {formatNumber(item.count)}
                      </td>
                      <td className="py-1.5 pr-3 text-right tabular-nums">{item.firstRow}</td>
                      {item.expired ? (
                        <td colSpan={2} className="py-1.5 text-muted-foreground">
                          Không còn hiệu lực vào ngày chứng từ
                        </td>
                      ) : (
                        <>
                          <td className="py-1.5 pr-3">
                            <Input
                              className="h-8 w-40"
                              maxLength={200}
                              value={targets[idOf(item)] ?? item.code}
                              aria-label={`Mã chuẩn của ${item.code}`}
                              onChange={(event) =>
                                setTargets({ ...targets, [idOf(item)]: event.target.value })
                              }
                            />
                          </td>
                          <td className="py-1.5 text-right">
                            <Button
                              size="sm"
                              variant="ghost"
                              disabled={busy}
                              aria-label={`Thêm mã ${item.code}`}
                              onClick={() => void add([item])}
                            >
                              Thêm
                            </Button>
                          </td>
                        </>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            {items.length > SHOWN && (
              <p className="text-muted-foreground">
                Còn {formatNumber(items.length - SHOWN)} mã nữa.
              </p>
            )}
          </div>
        );
      })}
    </section>
  );
}
