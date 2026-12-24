# Biên bản tự kiểm tra trước khi push (bản viết lại theo Canva)

Ngày kiểm tra: 24/12/2026. Đối tượng: `bao-cao-thiet-ke-luan-ly-so.docx` và `.pdf`.

## 1. Định dạng

| Hạng mục | Yêu cầu | Kết quả |
| --- | --- | --- |
| Khổ giấy | A4 dọc 210 x 297 mm | Đạt |
| Lề trái / phải / trên / dưới | 3,0 / 2,0 / 2,0 / 2,0 cm | Đạt |
| Font chính | Times New Roman 13–14 pt | Đạt (13 pt) |
| Bảng / chú thích | 10–11 pt | Đạt (9,3–10,5 pt cho bảng dài, 10,5 pt caption) |
| Code, URL | Consolas 9,5–10 pt | Đạt (9,5 pt) |
| Giãn dòng | 1,35–1,5 | Đạt (1,35) |
| Căn đoạn | Justify thân bài; trái cho bảng/code/URL; giữa cho bìa, hình, caption | Đạt |
| Trang bìa | Ẩn header/footer, không đánh số (Different First Page) | Đạt |
| Số trang | Căn giữa dưới; hiển thị từ trang 2 | Đạt |
| Style Word gốc | Heading 1/2/3, Caption | Đạt |

## 2. Cấu trúc và danh mục

- Bám sát **7 mục của slide Canva**: Mục 01 đến Mục 07, trong đó Mục 07 tách rõ (a) Kết luận và (b) Đề xuất/lộ trình, kèm tài liệu tham khảo và ba phụ lục.
- Số trang PDF: **27** (khoảng mục tiêu 20–30).
- Mục lục: trường `TOC \o "1-3" \h \z \u`, dấu chấm dẫn và số trang thật; đối chiếu khớp vị trí thực tế (Mục 01 → 6, Mục 02 → 9, Mục 03 → 11, Mục 04 → 13, Mục 05 → 17, Mục 06 → 20, Mục 07 → 23).
- Danh mục hình: `TOC \h \z \c "Figure"` - 13 hình.
- Danh mục bảng: `TOC \h \z \c "Table"` - 20 bảng.
- Danh mục chữ viết tắt: 32 mục theo A-Z.
- Caption bảng đặt trên, caption hình đặt dưới; mọi hình/bảng đều có câu dẫn trong đoạn văn.
- Bảng dùng chiều rộng cột cố định, Repeat Header Rows và cantSplit.

## 3. Nguồn số liệu

- Ưu tiên số liệu mới từ slide nhóm Canva: 9/9 Pass@1, 72,01 → 27,22 s/mạch (2,65×), 39–46 tok/s trên RTX 6000 Ada, 80,8% → 99,5% token, 4.656 SFT / 76 Held-out / 464 hash chặn, PPA bốn mạch, ba cấu hình triển khai, năm chế độ testbench và ba ca lỗi tiêu biểu.
- Bảng 5.4 đối chiếu công khai với số liệu cũ hơn trong README.md, reports/00 và phép tự đo (162 tệp, 23.881 dòng Python, 76 unittest với 1 lỗi do thiếu iverilog).
- Ghi nhận đóng góp: mã nguồn lõi - Nguyễn Lâm Giang; nâng cấp lên 14B - Nguyễn Trung Nam.
- Không còn ký tự Markdown/LaTeX thô, không lỗi render sơ đồ; ảnh chụp giao diện lấy trực tiếp từ `index.html`.

## 4. Vệ sinh repository

- Chỉ nằm trong `report/`: DOCX, PDF, README.md, KIEM_TRA.md, `assets/*.png`, `scripts/*.py|ps1`.
- Không commit `node_modules`, `__pycache__`, `.env`, token hay tệp tạm; có `.gitignore` ở gốc repo.

## 5. Cần bổ sung thủ công

1. Xác nhận tên giảng viên hướng dẫn (TS. Trần Thị Điểm, trích từ báo cáo giữa kỳ).
2. Điền mã sinh viên của 5 thành viên còn lại vào Bảng 0.1.
