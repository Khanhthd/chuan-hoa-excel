import { useState } from "react";
import { keepPreviousData, useQuery } from "@tanstack/react-query";
import { createFileRoute, Link, useNavigate } from "@tanstack/react-router";
import { ArrowDown, ArrowLeft, ArrowUp, Download, Loader2 } from "lucide-react";
import { toast } from "sonner";
import { DeleteDatasetButton } from "@/components/dataset-actions";
import { DatasetReport } from "@/components/dataset-report";
import { ErrorNotice, LoadingRows, Pager } from "@/components/query-state";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Tabs, TabsContent, TabsList, TabsTrigger } from "@/components/ui/tabs";
import type { DatasetColumnRecord, DatasetDetail } from "@/lib/dataset-types";
import { getAllRows, getDatasetDetail, getDatasetIssues, getDatasetRows } from "@/lib/datasets";
import { exportRowsToXlsx } from "@/lib/excel";
import { formatCell, formatDateTime, formatNumber } from "@/lib/format";
import { cn } from "@/lib/utils";

export const Route = createFileRoute("/_app/bo-du-lieu/$id")({
  head: () => ({ meta: [{ title: "Chi tiết bộ dữ liệu | Chuẩn hoá Excel" }] }),
  component: DatasetPage,
});

const PAGE_SIZE = 50;

async function exportDataset({ dataset, columns }: DatasetDetail) {
  const rows = (await getAllRows(dataset.id)).map((row) => row.data);
  const url = URL.createObjectURL(
    new Blob([exportRowsToXlsx(columns, rows, dataset.name)], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    }),
  );
  const link = document.createElement("a");
  link.href = url;
  link.download = `${dataset.name.replace(/[\\/:*?"<>|]/g, " ").trim() || "du-lieu"}-chuan-hoa.xlsx`;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function DatasetPage() {
  const { id } = Route.useParams();
  const navigate = useNavigate();
  const [exporting, setExporting] = useState(false);
  const query = useQuery({
    queryKey: ["datasets", id],
    queryFn: () => getDatasetDetail(id),
  });

  if (query.isPending) return <LoadingRows />;
  if (query.error) return <ErrorNotice error={query.error} retry={() => void query.refetch()} />;
  const detail = query.data;
  if (!detail) {
    return (
      <div className="rounded-lg border bg-card px-4 py-12 text-center">
        <p className="font-medium">Không tìm thấy bộ dữ liệu</p>
        <Button asChild variant="outline" className="mt-4">
          <Link to="/bo-du-lieu">Về danh sách</Link>
        </Button>
      </div>
    );
  }
  const { dataset, columns } = detail;

  async function download() {
    setExporting(true);
    try {
      await exportDataset(detail!);
    } catch (error) {
      toast.error(error instanceof Error ? error.message : "Không xuất được tệp");
    } finally {
      setExporting(false);
    }
  }

  return (
    <div className="space-y-5">
      <Link
        to="/bo-du-lieu"
        className="inline-flex items-center gap-1 text-sm text-muted-foreground hover:text-foreground"
      >
        <ArrowLeft className="size-4" />
        Bộ dữ liệu
      </Link>
      <div className="flex flex-wrap items-start gap-3">
        <div className="min-w-0 flex-1">
          <div className="flex flex-wrap items-center gap-2">
            <h1 className="break-words text-xl font-semibold">{dataset.name}</h1>
          </div>
          <p className="mt-1 text-sm text-muted-foreground">
            {dataset.sourceFileName}, trang {dataset.sheetName}, tạo lúc{" "}
            {formatDateTime(dataset.createdAt)}
          </p>
        </div>
        <Button variant="outline" onClick={() => void download()} disabled={exporting}>
          {exporting ? <Loader2 className="animate-spin" /> : <Download />}Xuất Excel
        </Button>
        <DeleteDatasetButton
          id={dataset.id}
          name={dataset.name}
          onDeleted={() => void navigate({ to: "/bo-du-lieu" })}
        />
      </div>
      <Tabs defaultValue="data">
        <TabsList className="h-auto max-w-full flex-wrap justify-start">
          <TabsTrigger value="data">Dữ liệu</TabsTrigger>
          <TabsTrigger value="issues">
            Lỗi dữ liệu (
            {formatNumber(
              dataset.cleaningSummary.issues + (dataset.cleaningSummary.unknownCodes ?? 0),
            )}
            )
          </TabsTrigger>
          <TabsTrigger value="report">Báo cáo</TabsTrigger>
        </TabsList>
        <TabsContent value="data">
          <RowsTab id={id} columns={columns} />
        </TabsContent>
        <TabsContent value="issues">
          <IssuesTab id={id} columns={columns} />
        </TabsContent>
        <TabsContent value="report">
          <DatasetReport datasetId={id} columns={columns} />
        </TabsContent>
      </Tabs>
    </div>
  );
}

function RowsTab({ id, columns }: { id: string; columns: DatasetColumnRecord[] }) {
  const [page, setPage] = useState(1);
  const [draft, setDraft] = useState("");
  const [search, setSearch] = useState("");
  const [sort, setSort] = useState<{ key: string | null; dir: "asc" | "desc" }>({
    key: null,
    dir: "asc",
  });
  const query = useQuery({
    queryKey: ["datasets", id, "rows", page, search, sort],
    queryFn: () =>
      getDatasetRows({
        datasetId: id,
        page,
        pageSize: PAGE_SIZE,
        search,
        sortKey: sort.key,
        sortDir: sort.dir,
      }),
    placeholderData: keepPreviousData,
  });

  function toggleSort(key: string) {
    setPage(1);
    setSort((current) =>
      current.key !== key
        ? { key, dir: "asc" }
        : current.dir === "asc"
          ? { key, dir: "desc" }
          : { key: null, dir: "asc" },
    );
  }

  return (
    <div className="space-y-3">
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
          placeholder="Tìm trong mọi cột"
          aria-label="Tìm trong mọi cột"
          onChange={(event) => setDraft(event.target.value)}
        />
        <Button type="submit" variant="outline">
          Tìm
        </Button>
      </form>
      {query.isPending && <LoadingRows />}
      {query.error && <ErrorNotice error={query.error} retry={() => void query.refetch()} />}
      {query.data && query.data.total === 0 && (
        <p className="rounded-lg border bg-card p-6 text-sm text-muted-foreground">
          Không có dòng nào khớp.
        </p>
      )}
      {query.data && query.data.total > 0 && (
        <>
          <div
            className={cn(
              "max-h-[65vh] overflow-auto rounded-lg border bg-card",
              query.isPlaceholderData && "opacity-60",
            )}
          >
            <table className="w-full text-sm">
              <thead className="sticky top-0 bg-muted text-left text-xs text-muted-foreground">
                <tr>
                  <th className="whitespace-nowrap px-3 py-2 text-right font-medium">Dòng Excel</th>
                  {columns.map((column) => (
                    <th
                      key={column.key}
                      aria-sort={
                        sort.key === column.key
                          ? sort.dir === "asc"
                            ? "ascending"
                            : "descending"
                          : "none"
                      }
                      className={cn(
                        "whitespace-nowrap px-3 py-2 font-medium",
                        column.dataType === "number" && "text-right",
                      )}
                    >
                      <button
                        type="button"
                        className="inline-flex items-center gap-1 hover:text-foreground"
                        onClick={() => toggleSort(column.key)}
                      >
                        {column.displayName}
                        {sort.key === column.key &&
                          (sort.dir === "asc" ? (
                            <ArrowUp className="size-3" />
                          ) : (
                            <ArrowDown className="size-3" />
                          ))}
                      </button>
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {query.data.rows.map((row) => (
                  <tr key={row.rowNumber} className="border-t">
                    <td className="px-3 py-1.5 text-right text-xs tabular-nums text-muted-foreground">
                      {row.rowNumber}
                    </td>
                    {columns.map((column) => {
                      const text = formatCell(row.data[column.key], column.dataType);
                      return (
                        <td
                          key={column.key}
                          title={text}
                          className={cn(
                            "max-w-72 truncate whitespace-nowrap px-3 py-1.5",
                            column.dataType === "number" && "text-right tabular-nums",
                          )}
                        >
                          {text}
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className="flex flex-wrap items-center justify-between gap-2">
            <p className="text-sm text-muted-foreground">{formatNumber(query.data.total)} dòng</p>
            <Pager page={page} pageSize={PAGE_SIZE} total={query.data.total} onChange={setPage} />
          </div>
        </>
      )}
    </div>
  );
}

function IssuesTab({ id, columns }: { id: string; columns: DatasetColumnRecord[] }) {
  const [page, setPage] = useState(1);
  const query = useQuery({
    queryKey: ["datasets", id, "issues", page],
    queryFn: () => getDatasetIssues({ datasetId: id, page, pageSize: PAGE_SIZE }),
    placeholderData: keepPreviousData,
  });
  if (query.isPending) return <LoadingRows />;
  if (query.error) return <ErrorNotice error={query.error} retry={() => void query.refetch()} />;
  if (query.data.total === 0)
    return (
      <p className="rounded-lg border bg-card p-6 text-sm text-muted-foreground">
        Không có ô nào bị lỗi khi chuẩn hoá.
      </p>
    );
  return (
    <div className="space-y-3">
      <p className="text-sm text-muted-foreground">
        Các ô này được để trống trong bộ dữ liệu. Sửa trong tệp gốc theo số dòng rồi tải lên lại nếu
        cần.
      </p>
      <div className="overflow-x-auto rounded-lg border bg-card">
        <table className="w-full min-w-[560px] text-sm">
          <thead className="bg-muted text-left text-xs text-muted-foreground">
            <tr>
              <th className="px-3 py-2 text-right font-medium">Dòng Excel</th>
              <th className="px-3 py-2 font-medium">Cột</th>
              <th className="px-3 py-2 font-medium">Giá trị gốc</th>
              <th className="px-3 py-2 font-medium">Lý do</th>
            </tr>
          </thead>
          <tbody>
            {query.data.issues.map((issue, index) => (
              <tr key={index} className="border-t">
                <td className="px-3 py-1.5 text-right tabular-nums">{issue.rowNumber}</td>
                <td className="px-3 py-1.5">
                  {columns.find((column) => column.key === issue.columnKey)?.displayName ??
                    issue.columnKey}
                </td>
                <td className="max-w-72 truncate px-3 py-1.5" title={issue.originalValue ?? ""}>
                  {issue.originalValue}
                </td>
                <td className="px-3 py-1.5 text-muted-foreground">{issue.reason}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <Pager page={page} pageSize={PAGE_SIZE} total={query.data.total} onChange={setPage} />
    </div>
  );
}
