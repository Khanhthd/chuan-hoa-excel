import { useMemo, useRef, useState, type DragEvent } from "react";
import { createFileRoute, useNavigate } from "@tanstack/react-router";
import { ArrowRight, FileUp, FlaskConical, Loader2 } from "lucide-react";
import { Stepper } from "@/components/stepper";
import { Alert, AlertDescription } from "@/components/ui/alert";
import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { Label } from "@/components/ui/label";
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select";
import { createTable, detectHeader, parseDateValue } from "@/lib/cleaning";
import {
  createSampleWorkbook,
  MAX_DATA_ROWS,
  MAX_FILE_BYTES,
  parseWorkbook,
  WorkbookError,
} from "@/lib/excel";
import type { HeaderShape, ParsedWorkbook, RawCell } from "@/lib/excel-types";
import { formatDate, formatNumber } from "@/lib/format";
import { cn } from "@/lib/utils";
import { startWorkflow } from "@/lib/workflow-store";

export const Route = createFileRoute("/_app/tai-len")({
  head: () => ({ meta: [{ title: "Tải lên | Chuẩn hoá Excel" }] }),
  component: UploadPage,
});

function showRaw(value: RawCell): string {
  if (value === null || value === undefined) return "";
  if (value instanceof Date) return formatDate(parseDateValue(value));
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return String(value);
}

function UploadPage() {
  const navigate = useNavigate();
  const inputRef = useRef<HTMLInputElement>(null);
  const [workbook, setWorkbook] = useState<ParsedWorkbook | null>(null);
  const [sheetName, setSheetName] = useState("");
  const [header, setHeader] = useState<HeaderShape>({ index: 0, count: 1 });
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const [dragging, setDragging] = useState(false);

  const sheet = useMemo(
    () => workbook?.sheets.find((item) => item.name === sheetName) ?? { name: "", rows: [] },
    [workbook, sheetName],
  );
  const { rows } = sheet;
  const isBravo = useMemo(() => createTable(sheet, header).bravo, [sheet, header]);
  const lastHeaderRow = header.index + header.count - 1;
  const preview = rows.slice(0, lastHeaderRow + 21);
  const width = preview.reduce((max, row) => Math.max(max, row.length), 0);
  const dataRows = Math.max(0, rows.length - lastHeaderRow - 1);
  const problem = !workbook
    ? ""
    : dataRows === 0
      ? "Không có dòng dữ liệu nào bên dưới dòng tiêu đề đã chọn."
      : dataRows > MAX_DATA_ROWS
        ? `Trang tính có ${formatNumber(dataRows)} dòng, vượt giới hạn ${formatNumber(MAX_DATA_ROWS)} dòng. Hãy tách nhỏ tệp.`
        : "";

  function selectSheet(book: ParsedWorkbook, name: string) {
    setSheetName(name);
    const next = book.sheets.find((item) => item.name === name);
    if (next) setHeader(detectHeader(next));
  }

  function open(book: ParsedWorkbook) {
    setError("");
    setWorkbook(book);
    selectSheet(book, book.sheets[0]?.name ?? "");
  }

  async function readFile(file: File | undefined) {
    if (!file) return;
    setError("");
    setWorkbook(null);
    if (file.size > MAX_FILE_BYTES) {
      setError("Tệp lớn hơn 10 MB. Hãy tách nhỏ tệp rồi thử lại.");
      return;
    }
    setBusy(true);
    try {
      open(parseWorkbook(await file.arrayBuffer(), file.name));
    } catch (cause) {
      setError(
        cause instanceof WorkbookError
          ? cause.message
          : "Không đọc được tệp. Hãy thử lưu lại tệp bằng Excel rồi tải lên lần nữa.",
      );
    } finally {
      setBusy(false);
      if (inputRef.current) inputRef.current.value = "";
    }
  }

  function drop(event: DragEvent) {
    event.preventDefault();
    setDragging(false);
    void readFile(event.dataTransfer.files[0]);
  }

  async function next() {
    if (!workbook) return;
    startWorkflow(workbook, sheetName, header);
    await navigate({ to: "/chuan-hoa" });
  }

  return (
    <div className="space-y-6">
      <Stepper current="upload" />
      <div
        onDragOver={(event) => {
          event.preventDefault();
          setDragging(true);
        }}
        onDragLeave={() => setDragging(false)}
        onDrop={drop}
        className={cn(
          "flex flex-col items-center gap-3 rounded-xl border-2 border-dashed bg-card px-4 text-center transition-colors",
          workbook ? "py-5" : "py-14",
          dragging && "border-primary bg-primary/5",
        )}
      >
        {busy ? (
          <Loader2 className="size-7 animate-spin text-primary" />
        ) : (
          <FileUp className="size-7 text-primary" />
        )}
        <div>
          <h1 className="font-semibold">
            {workbook ? workbook.fileName : "Kéo thả tệp Excel vào đây"}
          </h1>
          <p className="mt-1 text-sm text-muted-foreground">
            .xlsx, .xls hoặc .csv, tối đa 10 MB và {formatNumber(MAX_DATA_ROWS)} dòng
          </p>
        </div>
        {workbook?.isSample && <Badge variant="secondary">Dữ liệu mẫu</Badge>}
        <div className="flex flex-wrap justify-center gap-2">
          <Button
            onClick={() => inputRef.current?.click()}
            disabled={busy}
            variant={workbook ? "outline" : "default"}
          >
            {workbook ? "Chọn tệp khác" : "Chọn tệp"}
          </Button>
          {!workbook && (
            <Button variant="outline" onClick={() => open(createSampleWorkbook())} disabled={busy}>
              <FlaskConical />
              Dùng dữ liệu mẫu
            </Button>
          )}
        </div>
        <input
          ref={inputRef}
          type="file"
          accept=".xlsx,.xls,.csv"
          className="hidden"
          aria-label="Chọn tệp Excel"
          onChange={(event) => void readFile(event.target.files?.[0])}
        />
      </div>

      {error && (
        <Alert variant="destructive">
          <AlertDescription>{error}</AlertDescription>
        </Alert>
      )}

      {workbook && (
        <section className="space-y-4">
          <div className="flex flex-wrap items-end gap-4">
            {workbook.sheets.length > 1 && (
              <div className="w-60 space-y-1.5">
                <Label htmlFor="sheet">Trang tính</Label>
                <Select value={sheetName} onValueChange={(name) => selectSheet(workbook, name)}>
                  <SelectTrigger id="sheet">
                    <SelectValue />
                  </SelectTrigger>
                  <SelectContent>
                    {workbook.sheets.map((sheet) => (
                      <SelectItem key={sheet.name} value={sheet.name}>
                        {sheet.name}
                      </SelectItem>
                    ))}
                  </SelectContent>
                </Select>
              </div>
            )}
            <div className="w-40 space-y-1.5">
              <Label htmlFor="header">Dòng tiêu đề</Label>
              <Select
                value={String(header.index)}
                onValueChange={(value) => setHeader({ ...header, index: Number(value) })}
              >
                <SelectTrigger id="header">
                  <SelectValue />
                </SelectTrigger>
                <SelectContent>
                  {rows.slice(0, 30).map((_, index) => (
                    <SelectItem key={index} value={String(index)}>
                      Dòng {index + 1}
                    </SelectItem>
                  ))}
                </SelectContent>
              </Select>
            </div>
            <div className="w-40 space-y-1.5">
              <Label htmlFor="header-count">Số dòng tiêu đề</Label>
              <Select
                value={String(header.count)}
                onValueChange={(value) => setHeader({ ...header, count: value === "2" ? 2 : 1 })}
              >
                <SelectTrigger id="header-count">
                  <SelectValue />
                </SelectTrigger>
                <SelectContent>
                  <SelectItem value="1">1 dòng</SelectItem>
                  <SelectItem value="2">2 dòng</SelectItem>
                </SelectContent>
              </Select>
            </div>
            {isBravo && <Badge className="mb-2">Bảng kê chứng từ Bravo</Badge>}
            <p className="pb-2 text-sm text-muted-foreground">
              {formatNumber(dataRows)} dòng dữ liệu
            </p>
            <Button className="ml-auto" onClick={() => void next()} disabled={Boolean(problem)}>
              Tiếp tục
              <ArrowRight />
            </Button>
          </div>
          {problem && (
            <Alert variant="destructive">
              <AlertDescription>{problem}</AlertDescription>
            </Alert>
          )}
          <div className="max-h-[60vh] overflow-auto rounded-lg border bg-card">
            <table className="w-full border-collapse text-sm">
              <tbody>
                {preview.map((row, index) => (
                  <tr
                    key={index}
                    className={cn(
                      "border-b last:border-0",
                      index >= header.index &&
                        index <= lastHeaderRow &&
                        "bg-primary/10 font-semibold",
                      index < header.index && "text-muted-foreground",
                    )}
                  >
                    <td className="sticky left-0 w-12 border-r bg-muted px-2 py-1.5 text-right text-xs tabular-nums text-muted-foreground">
                      {index + 1}
                    </td>
                    {Array.from({ length: width }, (_, column) => (
                      <td
                        key={column}
                        className={cn(
                          "max-w-64 truncate whitespace-nowrap px-3 py-1.5",
                          typeof row[column] === "number" && "text-right tabular-nums",
                        )}
                      >
                        {showRaw(row[column])}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <p className="text-xs text-muted-foreground">
            Xem trước 20 dòng dữ liệu đầu tiên. Dòng tô màu là dòng tiêu đề, số bên trái là số dòng
            trong Excel.
          </p>
        </section>
      )}
    </div>
  );
}
