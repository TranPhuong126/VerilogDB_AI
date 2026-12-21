# Biên bản tự kiểm tra trước khi push

Ngày kiểm tra: 22/12/2026. Đối tượng: `bao-cao-thiet-ke-luan-ly-so.docx` và `.pdf`.

## 1. Định dạng

| Hạng mục | Yêu cầu | Kết quả |
| --- | --- | --- |
| Khổ giấy | A4 dọc 210 x 297 mm | Đạt |
| Lề trái / phải / trên / dưới | 3,0 / 2,0 / 2,0 / 2,0 cm | Đạt |
| Font chính | Times New Roman 13-14 pt | Đạt (13 pt) |
| Bảng / chú thích | 10-11 pt | Đạt (10 - 10,5 pt) |
| Code, URL | Consolas 9,5 - 10 pt | Đạt (9,5 pt) |
| Giãn dòng | 1,35 - 1,5 | Đạt (1,35) |
| Căn đoạn | Justify thân bài; trái cho bảng/code/URL; giữa cho bìa, hình, caption | Đạt |
| Trang bìa | Ẩn header/footer, không đánh số (Different First Page) | Đạt |
| Số trang | Căn giữa dưới; chỉ hiển thị từ trang 2 | Đạt |
| Style Word gốc | Heading 1/2/3, Caption | Đạt |

## 2. Số trang và danh mục

- Số trang PDF: **30** (khoảng mục tiêu 20-30).
- Mục lục: dùng trường `TOC \o "1-3" \h \z \u`, có dấu chấm dẫn và số trang thật do Word cập nhật.
- Danh mục hình: `TOC \h \z \c "Figure"` - 10 hình, số trang khớp vị trí thực tế trong PDF (ví dụ Hình 2.1 ở trang 10, Hình 2.3 ở trang 12).
- Danh mục bảng: `TOC \h \z \c "Table"` - 18 bảng, số trang khớp (Bảng 0.1 trang 1, Bảng 5.3 trang 25, Bảng 6.1 trang 27).
- Danh mục chữ viết tắt: 33 mục, xếp theo A-Z.
- Caption bảng đặt trên bảng, caption hình đặt dưới hình; mọi hình và bảng đều có câu dẫn trong đoạn văn trước đó.
- Bảng dùng fixed column width, Repeat Header Rows và cantSplit.

## 3. Nội dung và trung thực số liệu

- 6 chương theo đúng cấu trúc yêu cầu; Chương 6 tách riêng (a) Kết luận và (b) Đề xuất/lộ trình.
- Có Bảng 0.1 với 6 thành viên theo đúng thứ tự yêu cầu.
- Số liệu công bố trong README.md được ghi riêng với số liệu tự đo; các mâu thuẫn giữa các nguồn được liệt kê trong Bảng 5.3.
- Bộ unittest tự chạy: `Ran 76 tests in 39.926s`, `failures=1`, `skipped=2` (73 test đạt). Lỗi duy nhất do thiếu `iverilog`/`vvp` trên máy đo, được ghi rõ trong Chương 4 và 5.
- Không có ký tự Markdown/LaTeX thô, không có tiếng lóng, không có lỗi render sơ đồ (các sơ đồ được vẽ lại bằng matplotlib).
- Ảnh chụp giao diện lấy từ `index.html` chạy qua HTTP server cục bộ; báo cáo ghi rõ không có backend chạy kèm.

## 4. Vệ sinh repository

- Ảnh, script và tài liệu nằm gọn trong `report/`.
- Không commit `node_modules`, `__pycache__`, tệp `.env` hay token; đã thêm `.gitignore` ở gốc repo.
- Chỉ commit các tệp `.docx`, `.pdf`, `README.md`, `KIEM_TRA.md`, `assets/*.png` và `scripts/*.py|ps1`.

## 5. Cần bổ sung thủ công

1. Xác nhận lại tên giảng viên hướng dẫn (hiện ghi TS. Trần Thị Điểm, trích từ báo cáo giữa kỳ CSE3036).
2. Điền mã sinh viên của 5 thành viên còn lại vào Bảng 0.1.
3. Nếu giảng viên yêu cầu cỡ chữ 14 pt thay vì 13 pt, đổi `BODY_SIZE` trong `scripts/docxkit.py` thành 14 và chạy lại quy trình; số trang sẽ tăng, cần cắt bớt một số đoạn để trở lại khoảng 20-30 trang.
