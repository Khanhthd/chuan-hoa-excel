import { useRef, useState } from "react";
import { keepPreviousData, useQuery } from "@tanstack/react-query";
import { createFileRoute, Link } from "@tanstack/react-router";
import { ArrowLeft, Download, Pencil, Plus, Upload } from "lucide-react";
import { toast } from "sonner";
import { CatalogDialog, CatalogItemDialog } from "@/components/catalog-dialogs";
import { useRefreshCatalogs } from "@/hooks/use-refresh-catalogs";
import { ErrorNotice, LoadingRows, Pager } from "@/components/query-state";
import { Alert, AlertDescription, AlertTitle } from "@/components/ui/alert";
import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { bravoField } from "@/lib/bravo";
import { validityText, type CatalogItemRecord } from "@/lib/catalog";
import { exportCatalog, readCatalogSheet } from "@/lib/catalog-import";
import {
  getCatalogLookups,
  importCatalogItems,
  listCatalogItems,
  listCatalogs,
  saveCatalog,
  saveCatalogItem,
} from "@/lib/catalogs";
import { parseWorkbook } from "@/lib/excel";
import { formatNumber } from "@/lib/format";
import { cn } from "@/lib/utils";

export const Route = createFileRoute("/_app/danh-muc/$id")({
  head: () => ({ meta: [{ title: "Danh mục | Chuẩn hoá Excel" }] }),
  component: CatalogPage,
});

const PAGE_SIZE = 50;

function CatalogPage() {
  const { id } = Route.useParams();
  const refresh = useRefreshCatalogs();
  const fileInput = useRef<HTMLInputElement>(null);
  const [draft, setDraft] = useState("");
  const [search, setSearch] = useState("");
  const [page, setPage] = useState(1);
  const [busy, setBusy] = useState(false);
  const [importErrors, setImportErrors] = useState<string[]>([]);
  const catalogs = useQuery({ queryKey: ["catalogs"], queryFn: () => listCatalogs() });
  const catalog = catalogs.data?.find((item) => item.id === id);
  const items = useQuery({
    queryKey: ["catalog-items", id, search, page],
    queryFn: () => listCatalogItems({ catalogId: id, search, page, pageSize: PAGE_SIZE }),
    enabled: Boolean(catalog),
    placeholderData: keepPreviousData,
  });

  async function run(action: () => Promise<string>) {
    setBusy(true);
    try {
      const done = await action();
      await refresh();
      toast.success(done);
    } catch (error) {
      toast.error(error instanceof Error ? error.message : "Không thực hiện được");
    } finally {
      setBusy(false);
    }
  }

  async function importFile(file: File) {
    setImportErrors([]);
    let parsed: ReturnType<typeof readCatalogSheet>;
    try {
      const { sheets } = parseWorkbook(await file.arrayBuffer(), file.name);
      parsed = readCatalogSheet(sheets[0]!);
    } catch (error) {
      setImportErrors([error instanceof Error ? error.message : "Không đọc được tệp."]);
      return;
    }
    if (parsed.errors.length) {
      setImportErrors(parsed.errors);
      return;
    }
    await run(async () => {
      const saved = await importCatalogItems(id, parsed.entries);
      return `Đã nhập ${formatNumber(saved)} mã`;
    });
  }

  async function download() {
    try {
      const lookup = (await getCatalogLookups()).find((item) => item.id === id);
      const name = catalog?.name ?? "Danh mục";
      const url = URL.createObjectURL(new Blob([exportCatalog(lookup?.entries ?? [], name)]));
      const link = document.createElement("a");
      link.href = url;
      link.download = `${name}.xlsx`;
      link.click();
      URL.revokeObjectURL(url);
    } catch (error) {
      toast.error(error instanceof Error ? error.message : "Không tải được danh mục");
    }
  }

  function toggleItem({ id: itemId, status, ...entry }: CatalogItemRecord) {
    const next = status === "active" ? "retired" : "active";
    void run(async () => {
      await saveCatalogItem({ id: itemId, catalogId: id, status: next, entry });
      return next === "retired"
        ? `Đã ngừng dùng mã ${entry.sourceCode}`
        : `Đã dùng lại mã ${entry.sourceCode}`;
    });
  }

  if (catalogs.isPending) return <LoadingRows />;
  if (catalogs.error)
    return <ErrorNotice error={catalogs.error} retry={() => void catalogs.refetch()} />;
  if (!catalog)
    return (
      <div className="rounded-lg border bg-card px-4 py-12 text-center">
        <p className="font-medium">Không tìm thấy danh mục</p>
        <Button asChild variant="outline" className="mt-4">
          <Link to="/danh-muc">Về danh sách danh mục</Link>
        </Button>
      </div>
    );
  const retired = catalog.status === "retired";

  return (
    <div className="space-y-4">
      <Link
        to="/danh-muc"
        className="inline-flex items-center gap-1 text-sm text-muted-foreground hover:text-foreground"
      >
        <ArrowLeft className="size-4" />
        Danh mục
      </Link>
      <div className="flex flex-wrap items-start justify-between gap-3">
        <div>
          <h1 className="flex items-center gap-2 text-xl font-semibold">
            {catalog.name}
            {retired && <Badge variant="outline">Ngừng dùng</Badge>}
          </h1>
          <p className="mt-1 text-sm text-muted-foreground">
            Dùng cho {catalog.fieldIds.map((field) => bravoField(field)?.name ?? field).join(", ")}
          </p>
        </div>
        <div className="flex flex-wrap gap-2">
          <Button
            variant="ghost"
            disabled={busy}
            onClick={() =>
              void run(async () => {
                await saveCatalog({
                  id,
                  name: catalog.name,
                  fieldIds: catalog.fieldIds,
                  status: retired ? "active" : "retired",
                });
                return retired ? "Đã dùng lại danh mục" : "Đã ngừng dùng danh mục";
              })
            }
          >
            {retired ? "Dùng lại" : "Ngừng dùng"}
          </Button>
          <CatalogDialog catalog={catalog}>
            <Button variant="outline">
              <Pencil />
              Sửa danh mục
            </Button>
          </CatalogDialog>
          <Button variant="outline" onClick={() => void download()}>
            <Download />
            {catalog.activeItems ? "Xuất Excel" : "Tải tệp mẫu"}
          </Button>
          <Button variant="outline" disabled={busy} onClick={() => fileInput.current?.click()}>
            <Upload />
            Nhập từ Excel
          </Button>
          <input
            ref={fileInput}
            type="file"
            hidden
            accept=".xlsx,.xls,.csv"
            aria-label="Tệp danh mục"
            onChange={(event) => {
              const file = event.target.files?.[0];
              event.target.value = "";
              if (file) void importFile(file);
            }}
          />
          <CatalogItemDialog catalogId={id}>
            <Button>
              <Plus />
              Thêm mã
            </Button>
          </CatalogItemDialog>
        </div>
      </div>

      {importErrors.length > 0 && (
        <Alert variant="destructive">
          <AlertTitle>Chưa nhập mã nào từ tệp</AlertTitle>
          <AlertDescription>
            {importErrors.slice(0, 10).map((error) => (
              <p key={error}>{error}</p>
            ))}
            {importErrors.length > 10 && <p>Còn {importErrors.length - 10} lỗi nữa.</p>}
          </AlertDescription>
        </Alert>
      )}

      <form
        className="flex max-w-md gap-2"
        onSubmit={(event) => {
          event.preventDefault();
          setPage(1);
          setSearch(draft);
        }}
      >
        <Input
          value={draft}
          maxLength={200}
          placeholder="Tìm mã hoặc tên"
          aria-label="Tìm mã hoặc tên"
          onChange={(event) => setDraft(event.target.value)}
        />
        <Button type="submit" variant="outline">
          Tìm
        </Button>
      </form>

      {items.isPending && <LoadingRows />}
      {items.error && <ErrorNotice error={items.error} retry={() => void items.refetch()} />}
      {items.data?.total === 0 && (
        <p className="rounded-lg border bg-card p-6 text-sm text-muted-foreground">
          {search
            ? "Không có mã nào khớp."
            : "Danh mục chưa có mã. Nhập từ Excel với hai cột Mã và Tên, hoặc thêm từng mã."}
        </p>
      )}
      {items.data && items.data.total > 0 && (
        <>
          <div className="overflow-x-auto rounded-lg border bg-card">
            <table className="w-full min-w-[720px] text-sm">
              <thead className="border-b bg-muted text-left text-xs text-muted-foreground">
                <tr>
                  <th className="px-3 py-2 font-medium">Mã trong tệp</th>
                  <th className="px-3 py-2 font-medium">Mã chuẩn</th>
                  <th className="px-3 py-2 font-medium">Tên</th>
                  <th className="px-3 py-2 font-medium">Hiệu lực</th>
                  <th className="w-44" />
                </tr>
              </thead>
              <tbody>
                {items.data.items.map((item) => (
                  <tr key={item.id} className="border-b last:border-0">
                    <td
                      className={cn(
                        "px-3 py-2",
                        item.status === "retired" && "text-muted-foreground line-through",
                      )}
                    >
                      {item.sourceCode}
                    </td>
                    <td className="px-3 py-2 font-medium">{item.targetCode}</td>
                    <td className="max-w-80 truncate px-3 py-2">{item.targetName}</td>
                    <td className="px-3 py-2 text-muted-foreground">
                      {item.status === "retired" ? "Ngừng dùng" : validityText(item)}
                    </td>
                    <td className="whitespace-nowrap px-3 py-1 text-right">
                      <CatalogItemDialog catalogId={id} item={item}>
                        <Button size="sm" variant="ghost" aria-label={`Sửa mã ${item.sourceCode}`}>
                          Sửa
                        </Button>
                      </CatalogItemDialog>
                      <Button
                        size="sm"
                        variant="ghost"
                        disabled={busy}
                        onClick={() => toggleItem(item)}
                      >
                        {item.status === "active" ? "Ngừng dùng" : "Dùng lại"}
                      </Button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <Pager page={page} pageSize={PAGE_SIZE} total={items.data.total} onChange={setPage} />
        </>
      )}
    </div>
  );
}
