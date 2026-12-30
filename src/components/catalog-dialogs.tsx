import { useState, type FormEvent, type ReactNode } from "react";
import { useQuery } from "@tanstack/react-query";
import { toast } from "sonner";
import { Button } from "@/components/ui/button";
import { Checkbox } from "@/components/ui/checkbox";
import {
  Dialog,
  DialogContent,
  DialogFooter,
  DialogHeader,
  DialogTitle,
  DialogTrigger,
} from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { BRAVO_FIELDS } from "@/lib/bravo";
import { useRefreshCatalogs } from "@/hooks/use-refresh-catalogs";
import {
  ALWAYS_FROM,
  validityText,
  type CatalogItemRecord,
  type CatalogRecord,
} from "@/lib/catalog";
import { listCatalogItemHistory, saveCatalog, saveCatalogItem } from "@/lib/catalogs";
import { formatDateTime } from "@/lib/format";

function message(error: unknown): string {
  return error instanceof Error ? error.message : "Không lưu được";
}

export function CatalogDialog({
  catalog,
  children,
  onSaved,
}: {
  catalog?: CatalogRecord;
  children: ReactNode;
  onSaved?: (id: string) => void;
}) {
  const refresh = useRefreshCatalogs();
  const [open, setOpen] = useState(false);
  const [busy, setBusy] = useState(false);
  const [name, setName] = useState("");
  const [fieldIds, setFieldIds] = useState<string[]>([]);

  async function submit(event: FormEvent) {
    event.preventDefault();
    setBusy(true);
    try {
      const id = await saveCatalog({
        id: catalog?.id ?? null,
        name,
        fieldIds,
        status: catalog?.status ?? "active",
      });
      await refresh();
      setOpen(false);
      onSaved?.(id);
    } catch (error) {
      toast.error(message(error));
    } finally {
      setBusy(false);
    }
  }

  return (
    <Dialog
      open={open}
      onOpenChange={(next) => {
        setOpen(next);
        if (next) {
          setName(catalog?.name ?? "");
          setFieldIds(catalog?.fieldIds ?? []);
        }
      }}
    >
      <DialogTrigger asChild>{children}</DialogTrigger>
      <DialogContent aria-describedby={undefined}>
        <DialogHeader>
          <DialogTitle>{catalog ? "Sửa danh mục" : "Thêm danh mục"}</DialogTitle>
        </DialogHeader>
        <form className="space-y-4" onSubmit={(event) => void submit(event)}>
          <div className="space-y-1.5">
            <Label htmlFor="catalog-name">Tên danh mục</Label>
            <Input
              id="catalog-name"
              required
              maxLength={200}
              value={name}
              onChange={(event) => setName(event.target.value)}
            />
          </div>
          <fieldset className="space-y-1.5">
            <legend className="text-sm font-medium">Dùng cho trường</legend>
            <div className="max-h-64 space-y-2 overflow-y-auto rounded-md border p-3">
              {BRAVO_FIELDS.filter((field) => field.dataType === "text").map((field) => (
                <div key={field.id} className="flex items-center gap-2">
                  <Checkbox
                    id={`field-${field.id}`}
                    checked={fieldIds.includes(field.id)}
                    onCheckedChange={(checked) =>
                      setFieldIds(
                        checked
                          ? [...fieldIds, field.id].sort()
                          : fieldIds.filter((id) => id !== field.id),
                      )
                    }
                  />
                  <Label htmlFor={`field-${field.id}`} className="font-normal">
                    {field.id} {field.name}
                  </Label>
                </div>
              ))}
            </div>
          </fieldset>
          <DialogFooter>
            <Button type="submit" disabled={busy || !name.trim() || !fieldIds.length}>
              Lưu
            </Button>
          </DialogFooter>
        </form>
      </DialogContent>
    </Dialog>
  );
}

const EMPTY = { sourceCode: "", targetCode: "", targetName: "", validFrom: "", validTo: "" };

export function CatalogItemDialog({
  catalogId,
  item,
  children,
}: {
  catalogId: string;
  item?: CatalogItemRecord;
  children: ReactNode;
}) {
  const refresh = useRefreshCatalogs();
  const [open, setOpen] = useState(false);
  const [busy, setBusy] = useState(false);
  const [form, setForm] = useState(EMPTY);
  const history = useQuery({
    queryKey: ["catalog-history", item?.id],
    queryFn: () => listCatalogItemHistory(item!.id),
    enabled: open && Boolean(item),
  });
  const wrongDates = Boolean(form.validTo && form.validTo < form.validFrom);

  async function submit(event: FormEvent) {
    event.preventDefault();
    setBusy(true);
    try {
      await saveCatalogItem({
        id: item?.id ?? null,
        catalogId,
        status: item?.status ?? "active",
        entry: {
          sourceCode: form.sourceCode.trim() || form.targetCode,
          targetCode: form.targetCode,
          targetName: form.targetName.trim() || null,
          validFrom: form.validFrom || ALWAYS_FROM,
          validTo: form.validTo || null,
        },
      });
      await refresh();
      setOpen(false);
    } catch (error) {
      toast.error(message(error));
    } finally {
      setBusy(false);
    }
  }

  const field = (key: keyof typeof EMPTY, label: string, props: object = {}) => (
    <div className="space-y-1.5">
      <Label htmlFor={`item-${key}`}>{label}</Label>
      <Input
        id={`item-${key}`}
        value={form[key]}
        maxLength={key === "targetName" ? 500 : 200}
        onChange={(event) => setForm({ ...form, [key]: event.target.value })}
        {...props}
      />
    </div>
  );

  return (
    <Dialog
      open={open}
      onOpenChange={(next) => {
        setOpen(next);
        if (next)
          setForm(
            item
              ? {
                  sourceCode: item.sourceCode,
                  targetCode: item.targetCode,
                  targetName: item.targetName ?? "",
                  validFrom: item.validFrom === ALWAYS_FROM ? "" : item.validFrom,
                  validTo: item.validTo ?? "",
                }
              : EMPTY,
          );
      }}
    >
      <DialogTrigger asChild>{children}</DialogTrigger>
      <DialogContent aria-describedby={undefined} className="max-h-[90vh] overflow-y-auto">
        <DialogHeader>
          <DialogTitle>{item ? `Sửa mã ${item.sourceCode}` : "Thêm mã"}</DialogTitle>
        </DialogHeader>
        <form className="space-y-4" onSubmit={(event) => void submit(event)}>
          <div className="grid gap-4 sm:grid-cols-2">
            {field("targetCode", "Mã chuẩn", { required: true })}
            {field("sourceCode", "Mã trong tệp", { placeholder: "Bỏ trống nếu giống mã chuẩn" })}
          </div>
          {field("targetName", "Tên")}
          <div className="grid gap-4 sm:grid-cols-2">
            {field("validFrom", "Hiệu lực từ", { type: "date" })}
            {field("validTo", "Hiệu lực đến", { type: "date" })}
          </div>
          {wrongDates && (
            <p className="text-sm text-destructive">Ngày hết hiệu lực phải sau ngày bắt đầu.</p>
          )}
          <DialogFooter>
            <Button type="submit" disabled={busy || wrongDates || !form.targetCode.trim()}>
              Lưu
            </Button>
          </DialogFooter>
        </form>
        {item && (
          <section className="space-y-2 border-t pt-4 text-sm">
            <h3 className="font-medium">Lịch sử thay đổi</h3>
            {history.error && <p className="text-destructive">{history.error.message}</p>}
            <ul className="space-y-2">
              {history.data?.map(({ id, before, after, changedAt }) => (
                <li key={id}>
                  <span className="text-muted-foreground">{formatDateTime(changedAt)}: </span>
                  {!before
                    ? "Thêm mã"
                    : before.status !== after.status
                      ? after.status === "retired"
                        ? "Ngừng dùng"
                        : "Dùng lại"
                      : "Sửa"}
                  , {after.sourceCode} → {after.targetCode}
                  {after.targetName ? ` (${after.targetName})` : ""}, {validityText(after)}
                </li>
              ))}
            </ul>
          </section>
        )}
      </DialogContent>
    </Dialog>
  );
}
