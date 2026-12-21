# Nghiên cứu Style Poster → UX/UI Web “Excel Auto”

Nguồn tham chiếu: poster **“ДЕТСКИЙ МАСТЕР КЛАСС В BROSKO”** (pixel-art, KIBER ONE) do người dùng tải lên.

## 1. Phân tích poster gốc

| Yếu tố | Quan sát trên poster | Giá trị trích xuất |
|---|---|---|
| Bảng màu | Giấy kem ấm + mực đen tuyền + **cam tín hiệu** duy nhất cho con trỏ pixel & bàn tay pixel | `#F6F0E4` nền · `#141310` mực · `#FF6A00` cam |
| Lưới graph-paper | Khung lưới đen mảnh bị **cắt ở mép trên và mép dưới** poster | Viền lưới 54px, xuất hiện ở đầu/cuối trang web |
| Typography | Sans đậm, cực lớn, hoa, leading chặt; vài chữ bị **pixel hoá** (MAСТER) | Be Vietnam Pro 900 (chữ Việt) + Press Start 2P (chỉ La-tinh/số) |
| Nhãn đảo ngược | “В BROSKO”, “в программе Animaker” = chữ kem trên **khối đen** | Chip đen cho nhãn trạng thái/nhãn mục |
| Phần tử pixel | Chuột pixel cam viền đen, đồng hồ cát pixel đen góc dưới-trái, bàn tay pixel cam bị cắt ở góc dưới-phải | SVG pixel trang trí góc hero & footer |
| Đường nối đứt nét | Nét đứt đen nối ngày → logo → tiêu đề chương trình | SVG dashed-path giữa các khối hero; viền dashed ở bước 1→2→3 |
| Ngày tháng | “21 /06” số nghiêng cực lớn | Khối số liệu thống kê khổ lớn, nghiêng nhẹ ở nhãn |
| Bố cục | Rất nhiều khoảng trắng, phần tử **chạm/cắt mép**, tương phản mạnh, không bo góc | Neo-brutalism: góc vuông, viền 2–3px, bóng cứng |

## 2. Mapping sang giao diện web

```
Poster                                    →  Web Excel Auto
─────────────────────────────────────────────────────────────────────────
Nền giấy kem + lưới cắt mép            →  body #F6F0E4, .graph-strip
                                          trên (sticky bar) & dưới trang
Chữ đen trên khối đen (đảo ngược)       →  .chip-black, thead bảng (đen),
                                          nút Xuất chính (đen), số thứ tự bước
Cam #FF6A00 (con trỏ, bàn tay)          →  nút “Thêm cột”/Xuất Excel, ô đang
                                          sửa có viền cam đứt nét, thống kê
                                          “Điểm trung bình”, hover hàng bảng
Chữ pixel “MAСТER”                      →  Press Start 2P cho nhãn La-tinh:
                                          “EXCEL·AUTO”, “/ EDITOR”,
                                          “NEW COLUMN”, số bước 01 02 03
Sans siêu đậm hoa                     →  Hero “DANH SÁCH LỚP”, tiêu đề
                                          workspace, header cột (hoa)
Đường đứt nét connecting                  →  hero-path SVG + mũi nối đứt
                                          nét giữa 3 bước sử dụng
Con trỏ / đồng hồ cát pixel (SVG tự vẽ)  →  trang trí hero, ẩn trên mobile
Bóng & góc                              →  không bo góc; box-shadow cứng
                                          4–8px; nút “ấn lún” khi active
```

## 3. Quyết định UX quan trọng

- **Hero nén — công cụ lên trước:** poster là quảng cáo (một việc duy nhất);
  web là công cụ sửa bảng. Hero chỉ ~1 màn hình đầu, ngay dưới là thống kê +
  bàn làm việc. Nút **Xuất Excel** luôn thấy được (topbar sticky + cuối workspace).
- **Bảng là giao diện chính:** header bảng nền đen chữ kem (đảo ngược như poster),
  đường viền dưới cam 4px, cột Điểm có **khung cam** hai mép như khung medium trong Excel.
  Sửa ô tại chỗ không mở modal; thêm cột mới mở modal lớn kiểu thẻ poster.
- **Chữ tiếng Việt không dùng font pixel:** Press Start 2P không hỗ trợ dấu tiếng Việt,
  nên chỉ dùng cho nhãn La-tinh/số; toàn bộ tiếng Việt dùng Be Vietnam Pro 800/900
  để giữ đúng tinh thần poster mà vẫn đọc được dấu.
- **Trạng thái bằng màu cam + đậm:** cảnh báo dữ liệu dùng nền cam nhạt + viền đen,
  giống cách poster dùng cam để đánh dấu thông tin duy nhất cần chú ý.
- **Responsive:** lưới thống kê 4→2 cột, 3 bước xếp dọc (bỏ mũi nối đứt),
  bảng cuộn ngang với header dính, nút Xuất Excel thành nút toàn chiều rộng trên mobile.
- **Giảm chuyển động:** tôn trọng `prefers-reduced-motion` — tắt transition trang.
