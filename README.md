# EXCEL AUTO — Tự động hóa danh sách lớp & điểm rèn luyện

Web **Node.js** giúp làm Excel danh sách lớp nhanh hơn: nạp **file khuôn mẫu có sẵn của bạn**
(mặc định là file lớp **CT2903** — `drl (1).xlsx` trên Google Drive của bạn), sửa điểm trực tiếp
trên web, **thêm cột**, **đổi tiêu đề cột** (ví dụ “Điểm rèn luyện” → “Điểm rèn luyện HK1”),
rồi bấm **Xuất Excel** để nhận lại file **`.xlsx` đúng định dạng khuôn gốc**.

![Style: poster pixel đen–cam trên nền giấy kem](docs/DESIGN.md)

## Chạy thử

```bash
npm install
npm start          # http://localhost:3000
npm test           # 6 test tự động: xuất→đọc lại, thêm cột, đổi tiêu đề, API
```

Yêu cầu Node.js ≥ 18. Không cần build bước nào (HTML/CSS/JS thuần + Express + ExcelJS).

## Luồng sử dụng

1. **Nạp khuôn** — mở web là đã có sẵn mẫu CT2903 (32 sinh viên).
   Muốn dùng khuôn của riêng bạn: bấm **“Tải khuôn .xlsx của bạn”** hoặc **kéo-thả file `.xlsx`** vào trang.
   Server tự dò hàng tiêu đề cột và tự trích quốc hiệu / tiêu đề / lớp / năm học ở các hàng phía trên.
2. **Sửa dữ liệu** — bấm thẳng vào ô để sửa. Ô Mã SV trùng/rỗng, điểm ngoài thang 0–100,
   thiếu họ tên sẽ được **cảnh báo và tô đỏ** (vẫn xuất file được).
3. **Thêm cột** — bấm **“＋ Thêm cột”** (trên thanh công cụ, ở đầu bảng, hoặc nút “＋ Cột” cuối mỗi dòng):
   nhập tên cột, chọn kiểu (văn bản / điểm / số / ngày sinh / Nam–Nữ / mã), vị trí chèn,
   độ rộng, căn lề, giá trị mặc định cho mọi dòng, và tùy chọn đóng khung đậm như cột Điểm.
4. **Đổi tiêu đề cột** — bấm vào **tên cột ngay trên đầu bảng** và gõ tên mới.
   Dùng `◀ ▶` để chuyển cột, `☆ Khung đậm` để bật/tắt khung đậm kiểu cột Điểm, `✕` để xóa cột.
5. **Thêm/xóa/nhân bản dòng**, **sắp xếp theo điểm giảm dần** (tự đánh lại Stt),
   **tìm sinh viên** theo tên/mã SV, **Hoàn tác (Ctrl+Z)**.
6. **Xuất Excel** — đặt tên file rồi bấm **XUẤT FILE EXCEL**. File tải về giữ nguyên:
   quốc hiệu 2 bên, tiêu đề “DANH SÁCH ĐIỂM RÈN LUYỆN”, dòng LỚP, NĂM HỌC,
   font Times New Roman cho khối tiêu đề và Arial cho dữ liệu,
   border mảnh cho cột thường và **border đậm (medium) cho cột Điểm**, các cột mới thêm,
   in ấn A4 vừa trang. Nháp tự lưu trên trình duyệt nên F5 không mất bài đang sửa.

## Khuôn mẫu được giữ khi xuất file

Trích chính xác từ file gốc `drl (1).xlsx` (sheet `CT2903`, bản sao lưu tại
`samples/drl-CT2903-mau-goc.xlsx` và tải trực tiếp tại `/samples/drl-CT2903-mau-goc.xlsx`):

| Hàng | Nội dung | Định dạng gốc |
|---|---|---|
| 1–2 | Trường (trái, merge `B:D`) · Cộng hoà XHCN Việt Nam (phải, merge `E:K`) | Times New Roman 11–12, đậm bên phải |
| 3 | PHÒNG ĐÀO TẠO – QLSV | Times New Roman 12 đậm |
| 4 | DANH SÁCH ĐIỂM RÈN LUYỆN (merge toàn bề ngang bảng) | Times New Roman 16 đậm |
| 5–6 | LỚP: CT2903 · NĂM HỌC 2026-2027 | Times New Roman 13 đậm |
| 7 | (trống) | |
| 8 | Stt · Mã SV · Lớp · Họ và · Tên · Ngày sinh · GT · Điểm rèn luyện | Times New Roman 12 đậm, border mảnh; cột Điểm border medium |
| 9… | 32 sinh viên | Arial 10, border mảnh; cột Điểm border medium |
| Cuối | Hàng trống + 2 hàng merge trống (vùng ký) | Như bản gốc |

Độ rộng cột gốc được giữ nguyên: A 6 · B 14,71 · C 9,86 · D 20,14 · E 9 · F 13,29 · G 6,29 · H 22
(cột phụ I/J/K của khối quốc hiệu: 15,14 / 10,43 / 8,71). Khi thêm cột, tiêu đề và khối quốc hiệu
tự mở rộng theo bề ngang bảng mới.

## API

| Endpoint | Mô tả |
|---|---|
| `GET /api/template` | State mẫu CT2903 (JSON) để web nạp sẵn |
| `GET /api/sample.xlsx` | File `.xlsx` mẫu đúng khuôn (tải về dùng luôn) |
| `POST /api/import` | `multipart/form-data` field `file` (.xlsx ≤ 5MB) → `{ ok, state }` |
| `POST /api/export` | JSON `{ state, fileName }` → file `.xlsx` đúng định dạng khuôn |
| `GET /api/health` | Kiểm tra máy chủ sống |

## Cấu trúc mã nguồn

```
server.js              Express: static web + API import/export/mẫu
src/excel.js           Lõi ExcelJS: dựng .xlsx đúng khuôn (buildWorkbook),
                       đọc .xlsx về state (parseWorkbook — tự dò header/meta),
                       chuẩn hóa & khóa dữ liệu (sanitizeState)
src/template.js        State mẫu CT2903
src/template-data.json Dữ liệu 32 sinh viên trích nguyên văn từ file gốc
public/index.html      Giao diện
public/css/style.css   Hệ thiết kế poster pixel đen–cam (xem docs/DESIGN.md)
public/js/app.js       Editor bảng: sửa ô, thêm/đổi/xóa cột, dòng, sắp xếp, undo, nháp
samples/               File mẫu gốc drl (1).xlsx — khuôn tham chiếu
test/excel.test.js     Test vòng tròn xuất→đọc lại + API (node --test)
docs/DESIGN.md         Nghiên cứu style poster → mapping sang UX/UI web
```

## Lưu ý

- File tải lên phải có **hàng tiêu đề cột** chứa các nhãn quen thuộc
  (Stt, Mã SV, Lớp, Họ và, Tên, Ngày sinh, GT, Điểm rèn luyện…). File bảng thô
  (header ở hàng 1) cũng được nhận — web tự gắn khuôn quốc hiệu/tiêu đề CT2903 cho đẹp.
- “Điểm rèn luyện” được lưu dạng **số**; Mã SV lưu dạng **text** (không mất số 0 đầu);
  Ngày sinh lưu dạng chuỗi `dd/mm/yyyy` — y như file gốc.
- Giới hạn: tối đa 50 cột, 5.000 dòng, file tải lên ≤ 5MB, mỗi ô ≤ 1.000 ký tự.
