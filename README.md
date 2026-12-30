# Chuẩn hoá Excel

Ứng dụng web làm sạch bảng Excel (có sẵn quy tắc cho "Bảng kê chứng từ" của Bravo), đổi mã theo danh mục, xem báo cáo và xuất lại Excel.

## Dữ liệu nằm ở đâu

- Mọi xử lý chạy trong trình duyệt. Ứng dụng không có máy chủ và không gửi dữ liệu đi đâu; chính sách nội dung (CSP) của trang chỉ cho kết nối về chính trang web này.
- Bộ dữ liệu, danh mục và báo cáo được lưu trong IndexedDB của trình duyệt đang dùng. Trình duyệt hoặc máy khác mở cùng địa chỉ sẽ thấy ứng dụng trống.
- Xoá dữ liệu duyệt web là mất hết. Vào trang **Sao lưu** để tải tệp sao lưu và khôi phục khi cần.
- Repo này công khai: không đưa tệp kế toán thật hoặc tệp sao lưu vào đây.
- Các trang GitHub Pages khác của cùng tài khoản GitHub dùng chung vùng lưu trữ của trình duyệt, nên chỉ đăng ở đó những trang bạn tin cậy.

## Đưa lên GitHub Pages

1. Repo phải công khai (gói Free).
2. **Settings > Pages > Build and deployment > Source**: chọn **GitHub Actions**.
3. Mỗi lần đẩy lên `main`, quy trình trong `.github/workflows/pages.yml` kiểm thử rồi đăng trang.

## Phát triển

Cần [Bun](https://bun.sh).

```sh
bun install
bun run dev        # chạy thử
bun run test       # kiểm thử
bun run build      # tạo thư mục dist
```

| Phần                        | Tệp                                                                      |
| --------------------------- | ------------------------------------------------------------------------ |
| Đọc và làm sạch bảng        | `src/lib/excel.ts`, `src/lib/cleaning.ts`, `src/lib/bravo.ts`            |
| Danh mục mã                 | `src/lib/catalog.ts`, `src/lib/catalogs.ts`, `src/lib/catalog-import.ts` |
| Lưu trên máy, sao lưu       | `src/lib/db.ts`, `src/lib/datasets.ts`, `src/lib/backup.ts`              |
| Tìm kiếm, thống kê, báo cáo | `src/lib/analysis.ts`, `src/lib/decimal.ts`                              |
