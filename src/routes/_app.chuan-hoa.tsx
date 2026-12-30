import { useDeferredValue, useMemo, useState } from "react";
import { useQuery, useQueryClient } from "@tanstack/react-query";
import { createFileRoute, redirect, useNavigate } from "@tanstack/react-router";
import { ArrowLeft, Save, TriangleAlert } from "lucide-react";
import { toast } from "sonner";
import { BravoPanel } from "@/components/bravo-panel";
import { CatalogCodesPanel } from "@/components/catalog-codes-panel";
import { CatalogDetectPanel } from "@/components/catalog-detect-panel";
import { ErrorNotice } from "@/components/query-state";
import { Stepper } from "@/components/stepper";
import { Alert, AlertDescription, AlertTitle } from "@/components/ui/alert";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select";
import { Switch } from "@/components/ui/switch";
import { Tabs, TabsContent, TabsList, TabsTrigger } from "@/components/ui/tabs";
import { BRAVO_FIELDS, bravoField } from "@/lib/bravo";
import { keepStorage } from "@/lib/backup";
import { getCatalogLookups } from "@/lib/catalogs";
import { cleanTable, parseDateValue } from "@/lib/cleaning";
import { saveDataset } from "@/lib/datasets";
import type {
  CleaningOptions,
  ColumnConfig,
  DataType,
  NumberFormat,
  RawCell,
  TextCase,
} from "@/lib/excel-types";
import { DATA_TYPE_LABELS, formatCell, formatDate, formatNumber } from "@/lib/format";
import { cn } from "@/lib/utils";
import {
  clearWorkflow,
  getWorkflow,
  updateWorkflow,
  type WorkflowState,
} from "@/lib/workflow-store";

export const Route = createFileRoute("/_app/chuan-hoa")({
  head: () => ({ meta: [{ title: "Chuẩn hoá | Chuẩn hoá Excel" }] }),
  // The opened file only lives in memory, so a reload starts again from the upload step.
  beforeLoad: () => {
    if (!getWorkflow()) throw redirect({ to: "/tai-len" });
  },
  component: () => {
    const workflow = getWorkflow();
    return workflow ? <CleanPage initial={workflow} /> : null;
  },
});

type ToggleKey = Exclude<keyof CleaningOptions, "suspectRows">;

const OPTION_LABELS: Array<{ key: ToggleKey; label: string }> = [
  { key: "trimWhitespace", label: "Xoá khoảng trắng thừa" },
  { key: "normalizeUnicode", label: "Chuẩn hoá dấu tiếng Việt (Unicode)" },
  { key: "dropEmptyRows", label: "Bỏ dòng trống" },
  { key: "dropEmptyColumns", label: "Bỏ cột trống" },
  { key: "removeDuplicates", label: "Bỏ dòng trùng hoàn toàn" },
];

const PREVIEW_ROWS = 20;

function rawText(value: RawCell): string {
  if (value instanceof Date) {
    const time = value.toISOString().slice(11, 19);
    return `${formatDate(parseDateValue(value))}${time === "00:00:00" ? "" : ` ${time}`}`;
  }
  return value === null || value === undefined ? "" : String(value);
}

function CleanPage({ initial }: { initial: WorkflowState }) {
  const navigate = useNavigate();
  const queryClient = useQueryClient();
  const { table, workbook, sheetName } = initial;
  const [columns, setColumns] = useState(initial.columns);
  const [options, setOptions] = useState(initial.options);
  const [name, setName] = useState(initial.datasetName);
  const [saving, setSaving] = useState(false);
  const [failure, setFailure] = useState("");

  const [onlyPending, setOnlyPending] = useState(false);
  const [acceptMismatch, setAcceptMismatch] = useState(false);

  const lookups = useQuery({
    queryKey: ["catalog-lookups"],
    queryFn: () => getCatalogLookups(),
    enabled: table.bravo,
  });
  const catalogs = lookups.data;

  const deferredColumns = useDeferredValue(columns);
  const deferredOptions = useDeferredValue(options);
  const cleaned = useMemo(
    () => cleanTable(table, deferredColumns, deferredOptions, catalogs),
    [table, deferredColumns, deferredOptions, catalogs],
  );
  // The checks below describe the previous choice until the table has been cleaned again.
  const recalculating = deferredColumns !== columns || deferredOptions !== options;
  const issueCounts = useMemo(() => {
    const counts = new Map<string, number>();
    for (const issue of cleaned.issues)
      counts.set(issue.columnKey, (counts.get(issue.columnKey) ?? 0) + 1);
    return counts;
  }, [cleaned]);
  const summary = cleaned.summary;

  function changeColumn(key: string, patch: Partial<ColumnConfig>) {
    const next = columns.map((column) => (column.key === key ? { ...column, ...patch } : column));
    setColumns(next);
    updateWorkflow({ columns: next });
  }

  /** Choosing a dictionary field is a confirmation; it also brings the field's name and type. */
  function changeField(column: ColumnConfig, fieldId: string | null) {
    const field = bravoField(fieldId);
    changeColumn(column.key, {
      fieldId: field?.id ?? null,
      fieldConfirmed: true,
      displayName: field?.name ?? column.originalName,
      ...(field ? { dataType: field.dataType } : {}),
    });
  }

  function confirmAllFields() {
    const next = columns.map((column) => {
      const field = bravoField(column.fieldId);
      return field && !column.fieldConfirmed
        ? { ...column, fieldConfirmed: true, displayName: field.name, dataType: field.dataType }
        : column;
    });
    setColumns(next);
    updateWorkflow({ columns: next });
    setOnlyPending(false);
  }

  function changeOption(patch: Partial<CleaningOptions>) {
    const next = { ...options, ...patch };
    setOptions(next);
    updateWorkflow({ options: next });
  }

  async function save() {
    setFailure("");
    setSaving(true);
    try {
      const id = await saveDataset({
        name: name.trim(),
        sourceFileName: workbook.fileName,
        sheetName,
        cleaned: cleanTable(table, columns, options, catalogs),
        options,
      });
      void keepStorage();
      await queryClient.invalidateQueries({ queryKey: ["datasets"] });
      toast.success("Đã lưu bộ dữ liệu");
      await navigate({ to: "/bo-du-lieu/$id", params: { id } });
      clearWorkflow();
    } catch (error) {
      setFailure(error instanceof Error ? error.message : "Lỗi không xác định");
    } finally {
      setSaving(false);
    }
  }

  const missingName = columns.some((column) => column.included && !column.displayName.trim());
  const fieldIds = columns
    .filter((column) => column.included && column.fieldId && column.fieldConfirmed)
    .map((column) => column.fieldId);
  const repeatedField = bravoField(fieldIds.find((id, index) => fieldIds.indexOf(id) !== index));
  const isPending = (column: ColumnConfig) => Boolean(column.fieldId) && !column.fieldConfirmed;
  const visibleColumns =
    onlyPending && columns.some(isPending) ? columns.filter(isPending) : columns;
  const blocked = !name.trim()
    ? "Hãy đặt tên bộ dữ liệu."
    : table.bravo && !catalogs
      ? lookups.isError
        ? "Chưa tải được danh mục, nên chưa đổi được mã."
        : "Đang tải danh mục."
      : missingName
        ? "Có cột chưa đặt tên."
        : !cleaned.columns.length
          ? "Hãy chọn ít nhất một cột."
          : !cleaned.rows.length
            ? "Không còn dòng nào sau khi chuẩn hoá."
            : repeatedField
              ? `Trường “${repeatedField.name}” đang ghép với nhiều cột.`
              : cleaned.suspectRowNumbers.length > 0 && options.suspectRows === "ask"
                ? "Hãy chọn bỏ hay giữ các dòng tổng."
                : summary.amounts && !summary.amounts.balanced && !acceptMismatch
                  ? "Tổng tiền chưa khớp với tệp gốc."
                  : "";

  return (
    <div className="space-y-6">
      <Stepper current={saving ? "save" : "clean"} />

      <div className="flex flex-wrap items-end gap-3">
        <div className="min-w-60 flex-1 space-y-1.5 sm:max-w-md">
          <Label htmlFor="dataset-name">Tên bộ dữ liệu</Label>
          <Input
            id="dataset-name"
            value={name}
            maxLength={200}
            disabled={saving}
            onChange={(event) => {
              setName(event.target.value);
              updateWorkflow({ datasetName: event.target.value });
            }}
          />
        </div>
        <div className="ml-auto flex gap-2">
          <Button
            variant="outline"
            disabled={saving}
            onClick={() => void navigate({ to: "/tai-len" })}
          >
            <ArrowLeft />
            Chọn lại tệp
          </Button>
          <Button
            disabled={saving || recalculating || Boolean(blocked)}
            onClick={() => void save()}
          >
            <Save />
            Lưu {formatNumber(summary.rowsKept)} dòng
          </Button>
        </div>
      </div>
      {blocked && <p className="text-sm text-destructive">{blocked}</p>}
      {failure && (
        <Alert variant="destructive">
          <AlertTitle>Lưu không thành công</AlertTitle>
          <AlertDescription className="space-y-2">
            <p>{failure}</p>
            <p>Dữ liệu đang mở vẫn còn nguyên, bạn có thể bấm Lưu lại.</p>
          </AlertDescription>
        </Alert>
      )}

      <dl className="grid grid-cols-2 gap-px overflow-hidden rounded-lg border bg-border sm:grid-cols-3 lg:grid-cols-6">
        {[
          ["Dòng ban đầu", summary.rowsIn],
          ["Dòng giữ lại", summary.rowsKept],
          ["Dòng trùng đã bỏ", summary.duplicatesRemoved],
          ["Dòng trống đã bỏ", summary.emptyRowsRemoved],
          ["Ô đã thay đổi", summary.valuesChanged],
          ["Ô không đọc được", summary.issues],
        ].map(([label, value]) => (
          <div key={label} className="bg-card px-4 py-3">
            <dt className="text-xs text-muted-foreground">{label}</dt>
            <dd className="mt-1 text-lg font-semibold">{formatNumber(value as number)}</dd>
          </div>
        ))}
      </dl>

      {summary.warnings.length > 0 && (
        <Alert>
          <TriangleAlert className="size-4" />
          <AlertDescription>
            {summary.warnings.map((warning) => (
              <p key={warning}>{warning}</p>
            ))}
          </AlertDescription>
        </Alert>
      )}

      <fieldset disabled={saving} className="min-w-0 space-y-6">
        {table.bravo && (
          <BravoPanel
            columns={columns}
            cleaned={cleaned}
            suspectRows={options.suspectRows}
            onSuspectRows={(suspectRows) => changeOption({ suspectRows })}
            onConfirmAll={confirmAllFields}
            onlyPending={onlyPending}
            onOnlyPending={setOnlyPending}
            acceptMismatch={acceptMismatch}
            onAcceptMismatch={setAcceptMismatch}
          />
        )}
        {lookups.error && (
          <ErrorNotice error={lookups.error} retry={() => void lookups.refetch()} />
        )}
        {catalogs && (
          <CatalogDetectPanel
            cleaned={cleaned}
            catalogs={catalogs}
            disabled={recalculating || lookups.isFetching}
          />
        )}
        {catalogs && (
          <CatalogCodesPanel
            cleaned={cleaned}
            catalogCount={catalogs.filter((catalog) => catalog.entries.length > 0).length}
          />
        )}
        <section className="flex flex-wrap gap-x-6 gap-y-3 rounded-lg border bg-card p-4">
          {OPTION_LABELS.map(({ key, label }) => (
            <div key={key} className="flex items-center gap-2">
              <Switch
                id={key}
                checked={options[key]}
                onCheckedChange={(value) => changeOption({ [key]: value })}
              />
              <Label htmlFor={key} className="font-normal">
                {label}
              </Label>
            </div>
          ))}
        </section>

        <section className="overflow-x-auto rounded-lg border bg-card">
          <table className="w-full min-w-[860px] text-sm">
            <thead className="border-b bg-muted text-left text-xs text-muted-foreground">
              <tr>
                <th className="px-3 py-2 font-medium">Dùng</th>
                <th className="px-3 py-2 font-medium">Tên gốc</th>
                {table.bravo && <th className="px-3 py-2 font-medium">Trường chuẩn Bravo</th>}
                <th className="px-3 py-2 font-medium">Tên hiển thị</th>
                <th className="px-3 py-2 font-medium">Kiểu dữ liệu</th>
                <th className="px-3 py-2 font-medium">Cách xử lý</th>
                <th className="px-3 py-2 text-right font-medium">Ô không đọc được</th>
              </tr>
            </thead>
            <tbody>
              {visibleColumns.map((column) => (
                <tr
                  key={column.key}
                  className={cn("border-b last:border-0", !column.included && "opacity-50")}
                >
                  <td className="px-3 py-2">
                    <Switch
                      checked={column.included}
                      aria-label={`Dùng cột ${column.originalName}`}
                      onCheckedChange={(included) => changeColumn(column.key, { included })}
                    />
                  </td>
                  <td className="max-w-56 truncate px-3 py-2" title={column.originalName}>
                    {column.originalName}
                  </td>
                  {table.bravo && (
                    <td className="px-3 py-2">
                      <div className="flex items-center gap-2">
                        <select
                          className={cn(
                            "h-8 w-56 rounded-md border border-input bg-card px-2",
                            isPending(column) && "border-dashed border-foreground",
                          )}
                          value={column.fieldId ?? ""}
                          aria-label={`Trường chuẩn của ${column.originalName}`}
                          onChange={(event) => changeField(column, event.target.value || null)}
                        >
                          <option value="">Không ghép</option>
                          {BRAVO_FIELDS.map((field) => (
                            <option key={field.id} value={field.id}>
                              {field.id} {field.name}
                            </option>
                          ))}
                        </select>
                        {isPending(column) && (
                          <Button
                            size="sm"
                            variant="outline"
                            aria-label={`Xác nhận trường của ${column.originalName}`}
                            onClick={() => changeField(column, column.fieldId ?? null)}
                          >
                            Xác nhận
                          </Button>
                        )}
                      </div>
                    </td>
                  )}
                  <td className="px-3 py-2">
                    <Input
                      className="h-8 min-w-40"
                      value={column.displayName}
                      maxLength={500}
                      aria-label={`Tên hiển thị của ${column.originalName}`}
                      onChange={(event) =>
                        changeColumn(column.key, { displayName: event.target.value })
                      }
                    />
                  </td>
                  <td className="px-3 py-2">
                    <Select
                      value={column.dataType}
                      onValueChange={(value) =>
                        changeColumn(column.key, { dataType: value as DataType })
                      }
                    >
                      <SelectTrigger
                        className="h-8 w-32"
                        aria-label={`Kiểu dữ liệu của ${column.originalName}`}
                      >
                        <SelectValue />
                      </SelectTrigger>
                      <SelectContent>
                        {Object.entries(DATA_TYPE_LABELS).map(([value, label]) => (
                          <SelectItem key={value} value={value}>
                            {label}
                          </SelectItem>
                        ))}
                      </SelectContent>
                    </Select>
                  </td>
                  <td className="px-3 py-2">
                    {column.dataType === "text" && (
                      <Select
                        value={column.textCase}
                        onValueChange={(value) =>
                          changeColumn(column.key, { textCase: value as TextCase })
                        }
                      >
                        <SelectTrigger
                          className="h-8 w-52"
                          aria-label={`Kiểu chữ của ${column.originalName}`}
                        >
                          <SelectValue />
                        </SelectTrigger>
                        <SelectContent>
                          <SelectItem value="keep">Giữ nguyên</SelectItem>
                          <SelectItem value="upper">CHỮ HOA</SelectItem>
                          <SelectItem value="title">Viết Hoa Đầu Từ</SelectItem>
                        </SelectContent>
                      </Select>
                    )}
                    {column.dataType === "number" && (
                      <Select
                        value={column.numberFormat}
                        onValueChange={(value) =>
                          changeColumn(column.key, { numberFormat: value as NumberFormat })
                        }
                      >
                        <SelectTrigger
                          className="h-8 w-52"
                          aria-label={`Cách đọc số của ${column.originalName}`}
                        >
                          <SelectValue />
                        </SelectTrigger>
                        <SelectContent>
                          <SelectItem value="auto">Tự nhận dạng</SelectItem>
                          <SelectItem value="vi">Việt Nam (1.234,5)</SelectItem>
                          <SelectItem value="intl">Quốc tế (1,234.5)</SelectItem>
                        </SelectContent>
                      </Select>
                    )}
                    {column.dataType === "date" && (
                      <span className="text-muted-foreground">Đọc theo ngày/tháng/năm</span>
                    )}
                  </td>
                  <td
                    className={cn(
                      "px-3 py-2 text-right tabular-nums",
                      issueCounts.has(column.key)
                        ? "font-semibold text-destructive"
                        : "text-muted-foreground",
                    )}
                  >
                    {formatNumber(issueCounts.get(column.key) ?? 0)}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </section>
      </fieldset>

      <Tabs defaultValue="after">
        <TabsList className="h-auto max-w-full flex-wrap justify-start">
          <TabsTrigger value="after">Sau chuẩn hoá</TabsTrigger>
          <TabsTrigger value="before">Trước chuẩn hoá</TabsTrigger>
          <TabsTrigger value="issues">
            Ô không đọc được ({formatNumber(summary.issues)})
          </TabsTrigger>
        </TabsList>
        <TabsContent value="after">
          <PreviewTable
            headers={cleaned.columns.map((column) => ({
              label: column.displayName,
              right: column.dataType === "number",
            }))}
            rows={cleaned.rows.slice(0, PREVIEW_ROWS).map((row) => ({
              number: row.rowNumber,
              cells: cleaned.columns.map((column) =>
                formatCell(row.data[column.key], column.dataType),
              ),
            }))}
          />
        </TabsContent>
        <TabsContent value="before">
          <PreviewTable
            headers={cleaned.columns.map((column) => ({
              label: column.originalName,
              right: false,
            }))}
            rows={table.rows.slice(0, PREVIEW_ROWS).map((row, index) => ({
              number: table.headerRowIndex + index + 2,
              cells: cleaned.columns.map((column) => rawText(row[column.position])),
            }))}
          />
        </TabsContent>
        <TabsContent value="issues">
          {cleaned.issues.length === 0 ? (
            <p className="rounded-lg border bg-card p-6 text-sm text-muted-foreground">
              Mọi ô đều đọc được.
            </p>
          ) : (
            <PreviewTable
              headers={["Cột", "Giá trị gốc", "Lý do"].map((label) => ({ label, right: false }))}
              rows={cleaned.issues.slice(0, 100).map((issue) => ({
                number: issue.rowNumber,
                cells: [
                  columns.find((column) => column.key === issue.columnKey)?.displayName ??
                    issue.columnKey,
                  issue.originalValue ?? "",
                  issue.reason,
                ],
              }))}
            />
          )}
        </TabsContent>
      </Tabs>
    </div>
  );
}

function PreviewTable({
  headers,
  rows,
}: {
  headers: Array<{ label: string; right: boolean }>;
  rows: Array<{ number: number; cells: string[] }>;
}) {
  return (
    <div className="max-h-[60vh] overflow-auto rounded-lg border bg-card">
      <table className="w-full text-sm">
        <thead className="sticky top-0 bg-muted text-left text-xs text-muted-foreground">
          <tr>
            <th className="w-20 whitespace-nowrap px-3 py-2 text-right font-medium">Dòng Excel</th>
            {headers.map((header, index) => (
              <th
                key={index}
                className={cn(
                  "whitespace-nowrap px-3 py-2 font-medium",
                  header.right && "text-right",
                )}
              >
                {header.label}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {rows.map((row, index) => (
            <tr key={index} className="border-t">
              <td className="px-3 py-1.5 text-right text-xs tabular-nums text-muted-foreground">
                {row.number}
              </td>
              {row.cells.map((cell, column) => (
                <td
                  key={column}
                  className={cn(
                    "max-w-72 truncate whitespace-pre px-3 py-1.5",
                    headers[column]?.right && "text-right tabular-nums",
                  )}
                  title={cell}
                >
                  {cell}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
