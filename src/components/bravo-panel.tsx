import { CircleCheck, TriangleAlert } from "lucide-react";
import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { Label } from "@/components/ui/label";
import { Switch } from "@/components/ui/switch";
import type { CleanedTable, CleaningOptions, ColumnConfig } from "@/lib/excel-types";
import { formatNumber } from "@/lib/format";

interface Props {
  columns: ColumnConfig[];
  cleaned: CleanedTable;
  suspectRows: CleaningOptions["suspectRows"];
  onSuspectRows: (value: "drop" | "keep") => void;
  onConfirmAll: () => void;
  onlyPending: boolean;
  onOnlyPending: (value: boolean) => void;
  acceptMismatch: boolean;
  onAcceptMismatch: (value: boolean) => void;
}

export function BravoPanel(props: Props) {
  const { columns, cleaned, suspectRows } = props;
  const { amounts } = cleaned.summary;
  const matched = columns.filter((column) => column.fieldId && column.fieldConfirmed).length;
  const pending = columns.filter((column) => column.fieldId && !column.fieldConfirmed).length;
  const suspects = cleaned.suspectRowNumbers;

  return (
    <section className="space-y-4 rounded-lg border bg-card p-4 text-sm" aria-label="Quy tắc Bravo">
      <div className="flex flex-wrap items-center gap-x-4 gap-y-2">
        <Badge>Bảng kê chứng từ Bravo</Badge>
        <p>
          {matched}/{columns.length} cột đã ghép với từ điển trường
          {pending > 0 && <strong className="font-semibold">, {pending} cột cần xác nhận</strong>}
        </p>
        {pending > 0 && (
          <>
            <Button size="sm" variant="outline" onClick={props.onConfirmAll}>
              Xác nhận tất cả đề xuất
            </Button>
            <div className="flex items-center gap-2">
              <Switch
                id="only-pending"
                checked={props.onlyPending}
                onCheckedChange={props.onOnlyPending}
              />
              <Label htmlFor="only-pending" className="font-normal">
                Chỉ hiện cột cần xác nhận
              </Label>
            </div>
          </>
        )}
      </div>
      {pending > 0 && (
        <p className="text-muted-foreground">
          Cột chưa xác nhận vẫn được lưu, nhưng giữ tên gốc trong tệp.
        </p>
      )}

      {suspects.length > 0 && (
        <div className="space-y-2 border-t pt-4">
          <p>
            <strong className="font-semibold">
              {formatNumber(suspects.length)} dòng giống dòng tổng hoặc ghi chú
            </strong>{" "}
            (không có số chứng từ và tài khoản): dòng {suspects.slice(0, 10).join(", ")}
            {suspects.length > 10 ? "…" : ""}. Giữ dòng tổng sẽ làm báo cáo cộng tiền hai lần.
          </p>
          <div className="flex flex-wrap gap-2">
            <Button
              size="sm"
              variant={suspectRows === "drop" ? "default" : "outline"}
              aria-pressed={suspectRows === "drop"}
              onClick={() => props.onSuspectRows("drop")}
            >
              Bỏ các dòng này
            </Button>
            <Button
              size="sm"
              variant={suspectRows === "keep" ? "default" : "outline"}
              aria-pressed={suspectRows === "keep"}
              onClick={() => props.onSuspectRows("keep")}
            >
              Giữ lại
            </Button>
          </div>
        </div>
      )}

      {amounts && !(suspects.length > 0 && suspectRows === "ask") && (
        <div className="space-y-2 border-t pt-4">
          <p className="flex items-center gap-2 font-semibold">
            {amounts.balanced ? (
              <CircleCheck className="size-4 text-primary" />
            ) : (
              <TriangleAlert className="size-4 text-destructive" />
            )}
            {amounts.balanced ? "Tổng tiền khớp với tệp gốc" : "Tổng tiền chưa khớp với tệp gốc"}
          </p>
          <dl className="grid grid-cols-2 gap-x-6 gap-y-2 sm:grid-cols-4">
            {[
              ["Trong tệp", amounts.source],
              ["Giữ lại", amounts.kept],
              ["Dòng tổng đã bỏ", amounts.removedSuspect],
              ["Dòng trùng đã bỏ", amounts.removedDuplicate],
            ].map(([label, value]) => (
              <div key={label}>
                <dt className="text-xs text-muted-foreground">{label}</dt>
                <dd className="tabular-nums">{formatNumber(value as number)}</dd>
              </div>
            ))}
          </dl>
          {!amounts.balanced && (
            <div className="flex items-center gap-2">
              <Switch
                id="accept-mismatch"
                checked={props.acceptMismatch}
                onCheckedChange={props.onAcceptMismatch}
              />
              <Label htmlFor="accept-mismatch" className="font-normal">
                {formatNumber(amounts.unreadable)} ô tiền không đọc được. Tôi đã kiểm tra và vẫn
                muốn lưu.
              </Label>
            </div>
          )}
        </div>
      )}
    </section>
  );
}
