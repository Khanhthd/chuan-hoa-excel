import { useRef, useState } from "react";
import { useQuery, useQueryClient } from "@tanstack/react-query";
import { createFileRoute } from "@tanstack/react-router";
import { Download, Loader2, Upload } from "lucide-react";
import { toast } from "sonner";
import { ErrorNotice, LoadingRows } from "@/components/query-state";
import {
  AlertDialog,
  AlertDialogAction,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogHeader,
  AlertDialogTitle,
} from "@/components/ui/alert-dialog";
import { Button } from "@/components/ui/button";
import {
  createBackup,
  getBackupState,
  keepStorage,
  markBackedUp,
  readBackup,
  restoreBackup,
  type BackupCounts,
  type BackupFile,
} from "@/lib/backup";
import { formatDateTime, formatNumber } from "@/lib/format";

export const Route = createFileRoute("/_app/sao-luu")({
  head: () => ({ meta: [{ title: "Sao lưu | Chuẩn hoá Excel" }] }),
  component: BackupPage,
});

function describe({ datasets, catalogs, items }: BackupCounts): string {
  return `${formatNumber(datasets)} bộ dữ liệu, ${formatNumber(catalogs)} danh mục với ${formatNumber(items)} mã`;
}

function BackupPage() {
  const queryClient = useQueryClient();
  const input = useRef<HTMLInputElement>(null);
  const [busy, setBusy] = useState(false);
  const [found, setFound] = useState<BackupFile | null>(null);
  const query = useQuery({ queryKey: ["datasets", "backup"], queryFn: () => getBackupState() });

  async function run(action: () => Promise<void>) {
    setBusy(true);
    try {
      await action();
    } catch (error) {
      toast.error(error instanceof Error ? error.message : "Không thực hiện được");
    } finally {
      setBusy(false);
    }
  }

  const download = () =>
    run(async () => {
      const { blob, createdAt } = await createBackup();
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = `sao-luu-chuan-hoa-excel-${createdAt.slice(0, 19).replace(/[:T]/g, "-")}.jsonl.gz`;
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      await markBackedUp(createdAt);
      void keepStorage();
      await queryClient.invalidateQueries();
      toast.success("Đã tạo tệp sao lưu trong thư mục Tải xuống");
    });

  const restore = (backup: BackupFile) =>
    run(async () => {
      await restoreBackup(backup);
      setFound(null);
      await queryClient.invalidateQueries();
      toast.success("Đã khôi phục dữ liệu từ tệp sao lưu");
    });

  if (query.isPending) return <LoadingRows />;
  if (query.error) return <ErrorNotice error={query.error} retry={() => void query.refetch()} />;
  const state = query.data;

  return (
    <div className="max-w-3xl space-y-6">
      <div className="space-y-1">
        <h1 className="text-xl font-semibold">Sao lưu</h1>
        <p className="text-sm text-muted-foreground">
          Dữ liệu chỉ nằm trong trình duyệt này, không gửi đi đâu. Nếu bạn xoá dữ liệu duyệt web
          hoặc đổi máy, chỉ tệp sao lưu mới lấy lại được.
        </p>
      </div>
      <section className="space-y-3 rounded-lg border bg-card p-4">
        <h2 className="font-semibold">Tạo bản sao lưu</h2>
        <p className="text-sm">Đang có {describe(state)}.</p>
        <p className="text-sm text-muted-foreground">
          {state.backedUpAt
            ? `Lần sao lưu gần nhất: ${formatDateTime(state.backedUpAt)}.`
            : "Chưa sao lưu lần nào."}
          {state.backedUpAt && state.outdated && " Từ đó đến nay đã có thay đổi."}
        </p>
        <Button disabled={busy} onClick={() => void download()}>
          {busy ? <Loader2 className="animate-spin" /> : <Download />}
          Tải tệp sao lưu
        </Button>
      </section>
      <section className="space-y-3 rounded-lg border bg-card p-4">
        <h2 className="font-semibold">Khôi phục</h2>
        <p className="text-sm text-muted-foreground">
          Dữ liệu trong tệp sao lưu sẽ thay toàn bộ dữ liệu đang có trong trình duyệt này.
        </p>
        <Button variant="outline" disabled={busy} onClick={() => input.current?.click()}>
          <Upload />
          Chọn tệp sao lưu
        </Button>
        <input
          ref={input}
          type="file"
          hidden
          accept=".gz"
          aria-label="Tệp sao lưu"
          onChange={(event) => {
            const file = event.target.files?.[0];
            event.target.value = "";
            if (file) void run(async () => setFound(await readBackup(file)));
          }}
        />
      </section>
      <AlertDialog open={found !== null} onOpenChange={(open) => !open && setFound(null)}>
        <AlertDialogContent>
          <AlertDialogHeader>
            <AlertDialogTitle>Thay toàn bộ dữ liệu đang có?</AlertDialogTitle>
            <AlertDialogDescription>
              Tệp tạo lúc {found && formatDateTime(found.createdAt)} có {found && describe(found)}.
              Trình duyệt đang có {describe(state)} và sẽ bị thay hết.
              {state.outdated && " Dữ liệu đang có chưa được sao lưu."}
            </AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel>Giữ dữ liệu đang có</AlertDialogCancel>
            <AlertDialogAction onClick={() => found && void restore(found)}>
              Khôi phục
            </AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>
    </div>
  );
}
