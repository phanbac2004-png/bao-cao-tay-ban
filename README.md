# Báo Cáo Tẩy Bẩn — bản Vercel + Supabase

Bản chạy song song với bản Google Apps Script (`H:\Web_tay_ban`). **Dùng chung 1 code**: máy chủ Vercel chạy
nguyên bản các file `.gs`, giao diện là đúng `Index.html / CSS.html / JavaScript.html / Realtime.html`.

## Cách hoạt động
| Bản Google | Bản Vercel |
|---|---|
| Google Sheets (database) | Supabase Postgres — bảng `app_sheets`, `app_rows`, `app_props` (`db/schema.sql`) |
| `google.script.run` | `POST /api/rpc {fn, args}` (`server/client-shim.js` thay thế trong trình duyệt) |
| Apps Script chạy `.gs` | `server/runtime.js` chạy `.gs` trong Node, giả lập SpreadsheetApp; dữ liệu giữ trong bộ nhớ, mỗi lệnh chỉ tải phần thay đổi (cột `rev`) |
| LockService | `pg_advisory_xact_lock` — lệnh ghi giữ khoá cả lệnh |
| Xuất Excel/PDF qua Google | `server/exporters.js` (SheetJS / pdfmake) |
| Đồng bộ Plan (Drive convert) | Trình duyệt đọc sheet "Plan" bằng SheetJS, chỉ gửi các cột cần |

Chỉ các hàm giao diện gọi (`server/rpc-allow.json`) mới gọi được từ trình duyệt — các hàm quản trị chạy tay
(`resetDataForTrialRun`, `repairReportColumns…`) không gọi được từ web.

## Lệnh
```
npm run build      # chép .gs + dựng public/*.html từ H:\Web_tay_ban (sửa tính năng ở bản Google rồi build lại)
npm run dev        # chạy thử http://localhost:3000 (có DATABASE_URL thì dùng Supabase, không thì kho tạm)
npm test           # test đường chạy Vercel (2 máy chủ song song, xuất file, đồng bộ Plan…)
npm run setup-db   # tạo bảng trên Supabase (1 lần)
npm run import -- <file.json> --replace   # nạp dữ liệu xuất từ bản Google (hàm exportDbForMigration)
npm run backup     # sao lưu Supabase về thư mục backups/ (gói Free không tự sao lưu)
```
Biến môi trường (`.env.local`, không đưa lên mạng): `DATABASE_URL` (Supabase Transaction pooler, cổng 6543),
`VERCEL_TOKEN`. Trên Vercel cần biến `DATABASE_URL`.

Toàn bộ test cũ của bản Google chạy được trên lớp chuyển đổi này: trong thư mục test cũ đặt `ADAPTER=1`
(mỗi lệnh lưu rồi tải lại toàn bộ từ kho để bắt lỗi lưu trữ).
