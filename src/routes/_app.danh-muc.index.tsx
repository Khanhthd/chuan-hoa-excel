import { useState } from "react";
import { useQuery } from "@tanstack/react-query";
import { createFileRoute, Link, useNavigate } from "@tanstack/react-router";
import { Plus } from "lucide-react";
import { toast } from "sonner";
import { CatalogDialog } from "@/components/catalog-dialogs";
import { useRefreshCatalogs } from "@/hooks/use-refresh-catalogs";
import { ErrorNotice, LoadingRows } from "@/components/query-state";
import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { bravoField } from "@/lib/bravo";
import { CATALOG_PRESETS } from "@/lib/catalog";
import { listCatalogs, saveCatalog } from "@/lib/catalogs";
import { formatNumber } from "@/lib/format";

export const Route = createFileRoute("/_app/danh-muc/")({
  head: () => ({ meta: [{ title: "Danh mục | Chuẩn hoá Excel" }] }),
  component: CatalogsPage,
});

function CatalogsPage() {
  const navigate = useNavigate();
  const refresh = useRefreshCatalogs();
  const query = useQuery({ queryKey: ["catalogs"], queryFn: () => listCatalogs() });
  const [busy, setBusy] = useState(false);
  const catalogs = query.data ?? [];
  const usedFields = catalogs.flatMap((item) => (item.status === "active" ? item.fieldIds : []));
  const presets = CATALOG_PRESETS.filter(
    (preset) =>
      !preset.fieldIds.some((id) => usedFields.includes(id)) &&
      !catalogs.some((item) => item.name === preset.name),
  );
  const open = (id: string) => void navigate({ to: "/danh-muc/$id", params: { id } });

  async function addPreset(preset: (typeof CATALOG_PRESETS)[number]) {
    setBusy(true);
    try {
      const id = await saveCatalog({ ...preset, id: null, status: "active" });
      await refresh();
      open(id);
    } catch (error) {
      toast.error(error instanceof Error ? error.message : "Không tạo được danh mục");
    } finally {
      setBusy(false);
    }
  }

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <h1 className="text-xl font-semibold">Danh mục</h1>
        <CatalogDialog onSaved={open}>
          <Button>
            <Plus />
            Thêm danh mục
          </Button>
        </CatalogDialog>
      </div>
      {query.isPending && <LoadingRows />}
      {query.error && <ErrorNotice error={query.error} retry={() => void query.refetch()} />}
      {catalogs.length > 0 && (
        <div className="overflow-x-auto rounded-lg border bg-card">
          <table className="w-full min-w-[560px] text-sm">
            <thead className="border-b bg-muted text-left text-xs text-muted-foreground">
              <tr>
                <th className="px-3 py-2 font-medium">Tên</th>
                <th className="px-3 py-2 font-medium">Dùng cho trường</th>
                <th className="px-3 py-2 text-right font-medium">Số mã đang dùng</th>
              </tr>
            </thead>
            <tbody>
              {catalogs.map((catalog) => (
                <tr key={catalog.id} className="border-b last:border-0 hover:bg-muted/50">
                  <td className="px-3 py-2 font-medium">
                    <Link
                      to="/danh-muc/$id"
                      params={{ id: catalog.id }}
                      className="text-primary hover:underline"
                    >
                      {catalog.name}
                    </Link>
                    {catalog.status === "retired" && (
                      <Badge variant="outline" className="ml-2">
                        Ngừng dùng
                      </Badge>
                    )}
                  </td>
                  <td className="px-3 py-2 text-muted-foreground">
                    {catalog.fieldIds.map((id) => bravoField(id)?.name ?? id).join(", ")}
                  </td>
                  <td className="px-3 py-2 text-right tabular-nums">
                    {formatNumber(catalog.activeItems)}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      {query.data && presets.length > 0 && (
        <section className="space-y-3 rounded-lg border bg-card p-4">
          <div>
            <h2 className="font-semibold">Danh mục gợi ý cho Bravo</h2>
            <p className="mt-1 text-sm text-muted-foreground">
              Khi bạn tải tệp Bravo lên, app tự nhận diện mã và tên để tạo các danh mục này. Bạn
              cũng có thể chọn một danh mục dưới đây rồi nhập mã từ Excel. Khi chuẩn hoá, mã trong
              tệp sẽ được đổi sang mã chuẩn.
            </p>
          </div>
          <div className="flex flex-wrap gap-2">
            {presets.map((preset) => (
              <Button
                key={preset.name}
                size="sm"
                variant="outline"
                disabled={busy}
                onClick={() => void addPreset(preset)}
              >
                <Plus />
                {preset.name}
              </Button>
            ))}
          </div>
        </section>
      )}
    </div>
  );
}
