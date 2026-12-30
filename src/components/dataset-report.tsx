import { useMemo, useState } from "react";
import { keepPreviousData, useQuery, useQueryClient } from "@tanstack/react-query";
import { Save, Trash2 } from "lucide-react";
import {
  Bar,
  BarChart,
  CartesianGrid,
  Line,
  LineChart,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from "recharts";
import { toast } from "sonner";
import { ErrorNotice, LoadingRows } from "@/components/query-state";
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
import type {
  ChartType,
  DatasetColumnRecord,
  DateGrain,
  ReportConfig,
  ReportMeasure,
  ReportResultRow,
} from "@/lib/dataset-types";
import {
  deleteSavedReport,
  getDatasetStatistics,
  listSavedReports,
  runDatasetReport,
  saveReport,
} from "@/lib/datasets";
import { bravoField } from "@/lib/bravo";
import { formatDate, formatNumber } from "@/lib/format";

const MEASURES: Record<ReportMeasure, string> = {
  count: "Đếm số dòng",
  sum: "Tổng",
  avg: "Trung bình",
};
const GRAINS: Record<DateGrain, string> = {
  day: "Ngày",
  month: "Tháng",
  quarter: "Quý",
  year: "Năm",
};
const CHARTS: Record<ChartType, string> = { bar: "Cột", line: "Đường", table: "Bảng" };
const AMOUNT_NAME = bravoField("F006")?.name;
const MAX_GROUPS = 100;

function defaultConfig(columns: DatasetColumnRecord[]): ReportConfig | null {
  const group =
    columns.find((column) => column.dataType === "date") ??
    columns.find((column) => column.dataType === "text");
  if (!group) return null;
  // Bravo files list the exchange rate before the amount, and a sum of rates means nothing.
  const value =
    columns.find((column) => column.dataType === "number" && column.displayName === AMOUNT_NAME) ??
    columns.find((column) => column.dataType === "number");
  return {
    groupKey: group.key,
    measure: value ? "sum" : "count",
    valueKey: value?.key ?? null,
    dateGrain: "month",
    chartType: "bar",
    startDate: "",
    endDate: "",
    topN: group.dataType === "date" ? MAX_GROUPS : 10,
  };
}

/** Reports return 2024-03 or 2024-Q1; show 03/2024 and Q1/2024. */
function groupLabel(value: string, isDate: boolean): string {
  if (!isDate) return value;
  const period = /^(\d{4})-(Q\d|\d{2})$/.exec(value);
  return period ? `${period[2]}/${period[1]}` : formatDate(value);
}

/** Rows without a date come back as "(Trống)" and go after every period. */
function comparePeriods(a: string, b: string): number {
  return Number(!/^\d/.test(a)) - Number(!/^\d/.test(b)) || a.localeCompare(b);
}

const compact = new Intl.NumberFormat("vi-VN", { notation: "compact", maximumFractionDigits: 1 });

export function DatasetReport({
  datasetId,
  columns,
}: {
  datasetId: string;
  columns: DatasetColumnRecord[];
}) {
  const statistics = useQuery({
    queryKey: ["datasets", datasetId, "statistics"],
    queryFn: () => getDatasetStatistics(datasetId),
  });
  const initial = useMemo(() => defaultConfig(columns), [columns]);

  if (statistics.isPending) return <LoadingRows />;
  if (statistics.error)
    return <ErrorNotice error={statistics.error} retry={() => void statistics.refetch()} />;
  const { totalRows, numbers, missing } = statistics.data;

  return (
    <div className="space-y-6">
      <p className="text-sm">
        Tổng số dòng: <strong>{formatNumber(totalRows)}</strong>
      </p>
      <div className="grid gap-6 lg:grid-cols-3">
        <section className="min-w-0 space-y-2 lg:col-span-2">
          <h2 className="font-semibold">Cột số</h2>
          {numbers.length === 0 ? (
            <p className="rounded-lg border bg-card p-4 text-sm text-muted-foreground">
              Bộ dữ liệu không có cột số.
            </p>
          ) : (
            <div className="overflow-x-auto rounded-lg border bg-card">
              <table className="w-full text-sm">
                <thead className="bg-muted text-xs text-muted-foreground">
                  <tr>
                    <th className="px-3 py-2 text-left font-medium">Cột</th>
                    {["Tổng", "Trung bình", "Nhỏ nhất", "Lớn nhất"].map((label) => (
                      <th key={label} className="px-3 py-2 text-right font-medium">
                        {label}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {numbers.map((item) => (
                    <tr key={item.key} className="border-t">
                      <td className="px-3 py-1.5">{item.displayName}</td>
                      {[item.sum, item.average, item.min, item.max].map((value, index) => (
                        <td key={index} className="px-3 py-1.5 text-right tabular-nums">
                          {formatNumber(value, 4)}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </section>
        <section className="min-w-0 space-y-2">
          <h2 className="font-semibold">Tỷ lệ ô trống</h2>
          <ul className="max-h-80 space-y-2.5 overflow-auto rounded-lg border bg-card p-4 text-sm">
            {missing.map((item) => (
              <li key={item.key}>
                <div className="flex justify-between gap-3">
                  <span className="truncate">{item.displayName}</span>
                  <span className="tabular-nums">{formatNumber(item.missingPercent)}%</span>
                </div>
                <div className="mt-1 h-1.5 rounded-full bg-muted">
                  <div
                    className="h-full rounded-full bg-[var(--chart-1)]"
                    style={{ width: `${item.missingPercent}%` }}
                  />
                </div>
              </li>
            ))}
          </ul>
        </section>
      </div>
      {initial ? (
        <ReportBuilder datasetId={datasetId} columns={columns} initial={initial} />
      ) : (
        <p className="text-sm text-muted-foreground">
          Cần ít nhất một cột văn bản hoặc ngày để vẽ biểu đồ.
        </p>
      )}
    </div>
  );
}

function ReportBuilder({
  datasetId,
  columns,
  initial,
}: {
  datasetId: string;
  columns: DatasetColumnRecord[];
  initial: ReportConfig;
}) {
  const queryClient = useQueryClient();
  const [config, setConfig] = useState(initial);
  const [name, setName] = useState("");
  const [openedId, setOpenedId] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);

  const groupColumns = columns.filter(
    (column) => column.dataType === "text" || column.dataType === "date",
  );
  const numberColumns = columns.filter((column) => column.dataType === "number");
  const group = columns.find((column) => column.key === config.groupKey);
  const isDate = group?.dataType === "date";
  const valueName = columns.find((column) => column.key === config.valueKey)?.displayName ?? "";
  const measureName =
    config.measure === "count" ? "Số dòng" : `${MEASURES[config.measure]} ${valueName}`;

  const report = useQuery({
    queryKey: ["datasets", datasetId, "report", config],
    queryFn: () => runDatasetReport(datasetId, config),
    placeholderData: keepPreviousData,
  });
  const savedKey = ["datasets", datasetId, "saved-reports"];
  const saved = useQuery({
    queryKey: savedKey,
    queryFn: () => listSavedReports(datasetId),
  });

  // Reports come with the largest groups first; periods read better in time order.
  const data = useMemo(() => {
    const rows = report.data ?? [];
    const ordered = isDate
      ? [...rows].sort((a, b) => comparePeriods(a.groupValue, b.groupValue))
      : rows;
    return ordered.map((row) => ({ ...row, label: groupLabel(row.groupValue, isDate) }));
  }, [report.data, isDate]);

  function change(patch: Partial<ReportConfig>) {
    setOpenedId(null);
    setConfig((current) => ({ ...current, ...patch }));
  }

  function changeGroup(key: string) {
    const date = columns.find((column) => column.key === key)?.dataType === "date";
    change({ groupKey: key, topN: date ? MAX_GROUPS : 10, startDate: "", endDate: "" });
  }

  async function save() {
    setBusy(true);
    try {
      const id = await saveReport(datasetId, name.trim(), config);
      setName("");
      setOpenedId(id);
      toast.success("Đã lưu báo cáo");
      await queryClient.invalidateQueries({ queryKey: ["datasets"] });
    } catch (error) {
      toast.error(error instanceof Error ? error.message : "Không lưu được báo cáo");
    } finally {
      setBusy(false);
    }
  }

  async function remove(reportId: string) {
    try {
      await deleteSavedReport(reportId);
      if (openedId === reportId) setOpenedId(null);
      await queryClient.invalidateQueries({ queryKey: ["datasets"] });
    } catch (error) {
      toast.error(error instanceof Error ? error.message : "Không xoá được báo cáo");
    }
  }

  return (
    <section className="space-y-4">
      <h2 className="font-semibold">Biểu đồ</h2>
      {saved.data && saved.data.length > 0 && (
        <div className="flex flex-wrap items-center gap-2">
          <span className="text-sm text-muted-foreground">Đã lưu:</span>
          {saved.data.map((item) => (
            <span key={item.id} className="inline-flex items-center">
              <Button
                size="sm"
                variant={openedId === item.id ? "default" : "outline"}
                className="rounded-r-none"
                onClick={() => {
                  setConfig(item.config);
                  setOpenedId(item.id);
                }}
              >
                {item.name}
              </Button>
              <Button
                size="sm"
                variant="outline"
                className="rounded-l-none border-l-0 px-2"
                aria-label={`Xoá báo cáo ${item.name}`}
                onClick={() => void remove(item.id)}
              >
                <Trash2 />
              </Button>
            </span>
          ))}
        </div>
      )}
      <div className="grid gap-3 rounded-lg border bg-card p-4 sm:grid-cols-2 lg:grid-cols-4">
        <Choice
          id="group"
          label="Nhóm theo"
          value={config.groupKey}
          onChange={changeGroup}
          items={groupColumns.map((column) => [column.key, column.displayName])}
        />
        {isDate && (
          <Choice
            id="grain"
            label="Gộp theo"
            value={config.dateGrain}
            onChange={(value) => change({ dateGrain: value as DateGrain })}
            items={Object.entries(GRAINS)}
          />
        )}
        <Choice
          id="measure"
          label="Phép tính"
          value={config.measure}
          onChange={(value) =>
            change({
              measure: value as ReportMeasure,
              valueKey:
                value === "count"
                  ? config.valueKey
                  : (config.valueKey ?? numberColumns[0]?.key ?? null),
            })
          }
          items={Object.entries(MEASURES).filter(
            ([key]) => key === "count" || numberColumns.length > 0,
          )}
        />
        {config.measure !== "count" && (
          <Choice
            id="value"
            label="Cột giá trị"
            value={config.valueKey ?? ""}
            onChange={(value) => change({ valueKey: value })}
            items={numberColumns.map((column) => [column.key, column.displayName])}
          />
        )}
        <Choice
          id="chart"
          label="Kiểu hiển thị"
          value={config.chartType}
          onChange={(value) => change({ chartType: value as ChartType })}
          items={Object.entries(CHARTS)}
        />
        {isDate ? (
          <>
            <div className="space-y-1.5">
              <Label htmlFor="from">Từ ngày</Label>
              <Input
                id="from"
                type="date"
                value={config.startDate}
                onChange={(event) => change({ startDate: event.target.value })}
              />
            </div>
            <div className="space-y-1.5">
              <Label htmlFor="to">Đến ngày</Label>
              <Input
                id="to"
                type="date"
                value={config.endDate}
                onChange={(event) => change({ endDate: event.target.value })}
              />
            </div>
          </>
        ) : (
          <Choice
            id="top"
            label="Số nhóm lớn nhất"
            value={String(config.topN)}
            onChange={(value) => change({ topN: Number(value) })}
            items={["5", "10", "20", "50", "100"].map((value) => [value, value])}
          />
        )}
      </div>

      {report.isPending && <LoadingRows />}
      {report.error && <ErrorNotice error={report.error} retry={() => void report.refetch()} />}
      {report.data &&
        !report.error &&
        (data.length === 0 ? (
          <p className="rounded-lg border bg-card p-6 text-sm text-muted-foreground">
            Không có dữ liệu trong khoảng đã chọn.
          </p>
        ) : (
          <div className="space-y-4 rounded-lg border bg-card p-4">
            <h3 className="text-sm font-medium">
              {measureName} theo {group?.displayName}
            </h3>
            {config.chartType !== "table" && (
              <ReportChart
                data={data}
                type={config.chartType}
                horizontal={!isDate}
                measureName={measureName}
              />
            )}
            {data.length >= config.topN && (
              <p className="text-xs text-muted-foreground">
                Chỉ hiện {config.topN} nhóm có giá trị lớn nhất.
              </p>
            )}
            <div className="max-h-80 overflow-auto">
              <table className="w-full text-sm">
                <thead className="sticky top-0 bg-muted text-xs text-muted-foreground">
                  <tr>
                    <th className="px-3 py-2 text-left font-medium">{group?.displayName}</th>
                    <th className="px-3 py-2 text-right font-medium">{measureName}</th>
                  </tr>
                </thead>
                <tbody>
                  {data.map((row) => (
                    <tr key={row.groupValue} className="border-t">
                      <td className="px-3 py-1.5">{row.label}</td>
                      <td className="px-3 py-1.5 text-right tabular-nums">
                        {formatNumber(row.measureValue)}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        ))}

      <form
        className="flex max-w-md gap-2"
        onSubmit={(event) => {
          event.preventDefault();
          void save();
        }}
      >
        <Input
          value={name}
          maxLength={200}
          placeholder="Tên báo cáo"
          aria-label="Tên báo cáo"
          onChange={(event) => setName(event.target.value)}
        />
        <Button type="submit" variant="outline" disabled={busy || !name.trim()}>
          <Save />
          Lưu báo cáo
        </Button>
      </form>
    </section>
  );
}

function ReportChart({
  data,
  type,
  horizontal,
  measureName,
}: {
  data: Array<ReportResultRow & { label: string }>;
  type: "bar" | "line";
  horizontal: boolean;
  measureName: string;
}) {
  const tick = { fill: "var(--muted-foreground)", fontSize: 12 };
  const tooltip = (
    <Tooltip
      formatter={(value) => [formatNumber(Number(value)), measureName]}
      cursor={type === "bar" ? { fill: "var(--muted)" } : { stroke: "var(--border)" }}
      contentStyle={{
        background: "var(--popover)",
        border: "1px solid var(--border)",
        borderRadius: 8,
        fontSize: 13,
      }}
      labelStyle={{ color: "var(--foreground)" }}
      itemStyle={{ color: "var(--foreground)" }}
    />
  );
  if (type === "line") {
    return (
      <ResponsiveContainer width="100%" height={320}>
        <LineChart data={data} margin={{ top: 8, right: 16, left: 8, bottom: 0 }}>
          <CartesianGrid stroke="var(--border)" vertical={false} />
          <XAxis
            dataKey="label"
            tick={tick}
            tickLine={false}
            axisLine={{ stroke: "var(--border)" }}
            minTickGap={16}
          />
          <YAxis
            tick={tick}
            tickLine={false}
            axisLine={false}
            width={72}
            tickFormatter={(value: number) => compact.format(value)}
          />
          {tooltip}
          <Line
            dataKey="measureValue"
            stroke="var(--chart-1)"
            strokeWidth={2}
            dot={
              data.length <= 40
                ? { r: 4, fill: "var(--chart-1)", stroke: "var(--card)", strokeWidth: 2 }
                : false
            }
            activeDot={{ r: 5 }}
            isAnimationActive={false}
          />
        </LineChart>
      </ResponsiveContainer>
    );
  }
  if (horizontal) {
    return (
      <ResponsiveContainer width="100%" height={Math.max(160, data.length * 32 + 40)}>
        <BarChart data={data} layout="vertical" margin={{ top: 0, right: 24, left: 8, bottom: 0 }}>
          <CartesianGrid stroke="var(--border)" horizontal={false} />
          <XAxis
            type="number"
            tick={tick}
            tickLine={false}
            axisLine={false}
            tickFormatter={(value: number) => compact.format(value)}
          />
          <YAxis
            type="category"
            dataKey="label"
            tick={tick}
            tickLine={false}
            axisLine={{ stroke: "var(--border)" }}
            width={140}
            interval={0}
            tickFormatter={(value: string) =>
              value.length > 20 ? `${value.slice(0, 19)}…` : value
            }
          />
          {tooltip}
          <Bar
            dataKey="measureValue"
            fill="var(--chart-1)"
            radius={[0, 4, 4, 0]}
            maxBarSize={20}
            isAnimationActive={false}
          />
        </BarChart>
      </ResponsiveContainer>
    );
  }
  return (
    <ResponsiveContainer width="100%" height={320}>
      <BarChart data={data} margin={{ top: 8, right: 16, left: 8, bottom: 0 }}>
        <CartesianGrid stroke="var(--border)" vertical={false} />
        <XAxis
          dataKey="label"
          tick={tick}
          tickLine={false}
          axisLine={{ stroke: "var(--border)" }}
          minTickGap={8}
        />
        <YAxis
          tick={tick}
          tickLine={false}
          axisLine={false}
          width={72}
          tickFormatter={(value: number) => compact.format(value)}
        />
        {tooltip}
        <Bar
          dataKey="measureValue"
          fill="var(--chart-1)"
          radius={[4, 4, 0, 0]}
          maxBarSize={36}
          isAnimationActive={false}
        />
      </BarChart>
    </ResponsiveContainer>
  );
}

function Choice({
  id,
  label,
  value,
  onChange,
  items,
}: {
  id: string;
  label: string;
  value: string;
  onChange: (value: string) => void;
  items: Array<[string, string]>;
}) {
  return (
    <div className="space-y-1.5">
      <Label htmlFor={id}>{label}</Label>
      <Select value={value} onValueChange={onChange}>
        <SelectTrigger id={id}>
          <SelectValue />
        </SelectTrigger>
        <SelectContent>
          {items.map(([key, text]) => (
            <SelectItem key={key} value={key}>
              {text}
            </SelectItem>
          ))}
        </SelectContent>
      </Select>
    </div>
  );
}
