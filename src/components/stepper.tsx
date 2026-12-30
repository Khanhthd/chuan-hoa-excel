import { Check } from "lucide-react";
import { cn } from "@/lib/utils";

const steps = [
  { key: "upload", label: "Tải lên" },
  { key: "clean", label: "Chuẩn hoá" },
  { key: "save", label: "Lưu" },
];

export function Stepper({ current }: { current: "upload" | "clean" | "save" }) {
  const currentIndex = steps.findIndex((step) => step.key === current);
  return (
    <ol className="flex w-full items-center" aria-label="Các bước chuẩn hoá">
      {steps.map((step, index) => {
        const complete = index < currentIndex;
        const active = index === currentIndex;
        return (
          <li
            key={step.key}
            className={cn("flex items-center", index < steps.length - 1 && "flex-1")}
          >
            <div className="flex items-center gap-2">
              <span
                className={cn(
                  "flex size-7 shrink-0 items-center justify-center rounded-full border text-xs font-semibold",
                  complete && "border-primary bg-primary text-primary-foreground",
                  active && "border-primary bg-primary/10 text-primary",
                  !complete && !active && "border-border bg-background text-muted-foreground",
                )}
              >
                {complete ? <Check className="size-4" /> : index + 1}
              </span>
              <span
                className={cn(
                  "text-sm font-medium",
                  active ? "text-foreground" : "text-muted-foreground",
                )}
              >
                {step.label}
              </span>
            </div>
            {index < steps.length - 1 && (
              <span className={cn("mx-3 h-px flex-1", complete ? "bg-primary" : "bg-border")} />
            )}
          </li>
        );
      })}
    </ol>
  );
}
