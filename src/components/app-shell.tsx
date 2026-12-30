import type { ReactNode } from "react";
import { BookOpen, DatabaseBackup, FileSpreadsheet, FolderOpen, Upload } from "lucide-react";
import { Link, useRouterState } from "@tanstack/react-router";
import { useQuery } from "@tanstack/react-query";
import { getBackupState } from "@/lib/backup";
import { cn } from "@/lib/utils";

const navigation = [
  { to: "/tai-len" as const, label: "Tải lên", icon: Upload },
  { to: "/bo-du-lieu" as const, label: "Bộ dữ liệu", icon: FolderOpen },
  { to: "/danh-muc" as const, label: "Danh mục", icon: BookOpen },
  { to: "/sao-luu" as const, label: "Sao lưu", icon: DatabaseBackup },
];

export function AppShell({ children }: { children: ReactNode }) {
  const pathname = useRouterState({ select: (state) => state.location.pathname });
  const backup = useQuery({ queryKey: ["datasets", "backup"], queryFn: () => getBackupState() });

  return (
    <div className="min-h-screen bg-background">
      <header className="sticky top-0 z-30 border-b bg-card/95 backdrop-blur">
        <div className="mx-auto flex max-w-[1600px] flex-wrap items-center gap-x-6 gap-y-3 px-4 py-3 sm:px-6 lg:px-8">
          <Link
            to="/tai-len"
            className="flex items-center gap-2.5 font-semibold tracking-tight text-foreground"
          >
            <span className="flex size-9 items-center justify-center rounded-lg bg-primary text-primary-foreground">
              <FileSpreadsheet className="size-5" />
            </span>
            <span>Chuẩn hoá Excel</span>
          </Link>
          <nav className="flex w-full flex-wrap gap-1 sm:w-auto" aria-label="Điều hướng chính">
            {navigation.map((item) => {
              const Icon = item.icon;
              const active =
                pathname === item.to ||
                pathname.startsWith(`${item.to}/`) ||
                (item.to === "/tai-len" && pathname === "/chuan-hoa");
              return (
                <Link
                  key={item.to}
                  to={item.to}
                  className={cn(
                    "flex items-center gap-2 rounded-md px-3 py-2 text-sm font-medium transition-colors",
                    active
                      ? "bg-primary/10 text-primary"
                      : "text-muted-foreground hover:bg-accent hover:text-foreground",
                  )}
                >
                  <Icon className="size-4" />
                  {item.label}
                  {item.to === "/sao-luu" && backup.data?.outdated && (
                    <span
                      role="img"
                      className="size-2 rounded-full bg-destructive"
                      aria-label="Có thay đổi chưa sao lưu"
                      title="Có thay đổi chưa sao lưu"
                    />
                  )}
                </Link>
              );
            })}
          </nav>
        </div>
      </header>
      <main className="mx-auto max-w-[1600px] px-4 py-6 sm:px-6 lg:px-8">{children}</main>
    </div>
  );
}
