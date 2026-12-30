import { useQuery } from "@tanstack/react-query";
import { createFileRoute, Link } from "@tanstack/react-router";
import { DeleteDatasetButton } from "@/components/dataset-actions";
import { ErrorNotice, LoadingRows } from "@/components/query-state";
import { Button } from "@/components/ui/button";
import { listDatasets } from "@/lib/datasets";
import { formatDateTime, formatNumber } from "@/lib/format";

export const Route = createFileRoute("/_app/bo-du-lieu/")({
  head: () => ({ meta: [{ title: "Bộ dữ liệu | Chuẩn hoá Excel" }] }),
  component: DatasetsPage,
});

function DatasetsPage() {
  const query = useQuery({ queryKey: ["datasets"], queryFn: () => listDatasets() });
  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <h1 className="text-xl font-semibold">Bộ dữ liệu</h1>
        <Button asChild>
          <Link to="/tai-len">Tải tệp mới</Link>
        </Button>
      </div>
      {query.isPending && <LoadingRows />}
      {query.error && <ErrorNotice error={query.error} retry={() => void query.refetch()} />}
      {query.data?.length === 0 && (
        <div className="rounded-lg border bg-card px-4 py-12 text-center">
          <p className="font-medium">Chưa có bộ dữ liệu nào</p>
          <p className="mt-1 text-sm text-muted-foreground">
            Tải một tệp Excel lên, chuẩn hoá rồi lưu. Bộ dữ liệu sẽ hiện ở đây.
          </p>
        </div>
      )}
      {query.data && query.data.length > 0 && (
        <div className="overflow-x-auto rounded-lg border bg-card">
          <table className="w-full min-w-[640px] text-sm">
            <thead className="border-b bg-muted text-left text-xs text-muted-foreground">
              <tr>
                <th className="px-3 py-2 font-medium">Tên</th>
                <th className="px-3 py-2 font-medium">Tệp nguồn</th>
                <th className="px-3 py-2 text-right font-medium">Số dòng</th>
                <th className="px-3 py-2 font-medium">Ngày tạo</th>
                <th className="w-12" />
              </tr>
            </thead>
            <tbody>
              {query.data.map((dataset) => (
                <tr key={dataset.id} className="border-b last:border-0 hover:bg-muted/50">
                  <td className="max-w-72 truncate px-3 py-2 font-medium">
                    <Link
                      to="/bo-du-lieu/$id"
                      params={{ id: dataset.id }}
                      className="text-primary hover:underline"
                    >
                      {dataset.name}
                    </Link>
                  </td>
                  <td className="max-w-60 truncate px-3 py-2 text-muted-foreground">
                    {dataset.sourceFileName}
                  </td>
                  <td className="px-3 py-2 text-right tabular-nums">
                    {formatNumber(dataset.rowCount)}
                  </td>
                  <td className="whitespace-nowrap px-3 py-2 tabular-nums text-muted-foreground">
                    {formatDateTime(dataset.createdAt)}
                  </td>
                  <td className="px-2 py-1 text-right">
                    <DeleteDatasetButton id={dataset.id} name={dataset.name} />
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}
