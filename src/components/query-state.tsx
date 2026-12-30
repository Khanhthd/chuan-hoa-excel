import { Alert, AlertDescription, AlertTitle } from "@/components/ui/alert";
import { Button } from "@/components/ui/button";
import { Skeleton } from "@/components/ui/skeleton";

export function LoadingRows() {
  return (
    <div className="space-y-2" role="status" aria-label="Đang tải">
      {Array.from({ length: 5 }, (_, index) => (
        <Skeleton key={index} className="h-9 w-full" />
      ))}
    </div>
  );
}

export function ErrorNotice({ error, retry }: { error: Error; retry: () => void }) {
  return (
    <Alert variant="destructive">
      <AlertTitle>Không tải được dữ liệu</AlertTitle>
      <AlertDescription className="space-y-2">
        <p>{error.message}</p>
        <Button size="sm" variant="outline" onClick={retry}>
          Thử lại
        </Button>
      </AlertDescription>
    </Alert>
  );
}

export function Pager({
  page,
  pageSize,
  total,
  onChange,
}: {
  page: number;
  pageSize: number;
  total: number;
  onChange: (page: number) => void;
}) {
  const pages = Math.max(1, Math.ceil(total / pageSize));
  return (
    <div className="flex items-center justify-end gap-3 text-sm text-muted-foreground">
      <span className="tabular-nums">
        Trang {page}/{pages}
      </span>
      <Button size="sm" variant="outline" disabled={page <= 1} onClick={() => onChange(page - 1)}>
        Trước
      </Button>
      <Button
        size="sm"
        variant="outline"
        disabled={page >= pages}
        onClick={() => onChange(page + 1)}
      >
        Sau
      </Button>
    </div>
  );
}
