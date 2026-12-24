# Báo cáo cuối kỳ - Thiết kế luận lý số (CSE3036)

Bản viết lại theo đúng **7 mục của slide nhóm trên Canva**, lấy số liệu mới từ slide làm nguồn chính và đối chiếu với mã nguồn repo nguồn.

## Nguồn chính

- Slide nhóm: "Hệ thống tự động sinh & kiểm chứng mạch số (Spec-to-RTL) - Nền tảng VerilogDB-AI", 11 trang: https://www.canva.com/design/DAHeYi5T2wE/CIKskc2O32kioJOhi_JdQA/view
- Repo nguồn: https://github.com/trnam41/VerilogDB-AI, nhánh `14b-vllm-camunda`, commit `6f754165f2e259d3edb8da9af6d7369784f178cc`
- Đóng góp ghi nhận: mã nguồn lõi - Nguyễn Lâm Giang; nâng cấp lên 14B - Nguyễn Trung Nam.

Cấu trúc 7 mục: (01) Tổng quan đề tài; (02) Thành phần chính của mô hình; (03) Phân tích các tầng chức năng; (04) Tương tác giữa các tầng; (05) Tổng hợp đo hiệu năng; (06) Kiến trúc Testbench; (07) Kiểm thử, chống rò rỉ & phân tích lỗi; Kết luận và Đề xuất.

## Tệp đầu ra

| Tệp | Mô tả |
| --- | --- |
| `bao-cao-thiet-ke-luan-ly-so.docx` | Bản Word, 27 trang, A4 dọc, TOC/LOF/LOT tự động |
| `bao-cao-thiet-ke-luan-ly-so.pdf` | Bản PDF đối chiếu, xuất từ bản Word sau khi cập nhật field |
| `assets/` | Ảnh chụp giao diện, biểu trưng VJU và 11 sơ đồ/biểu đồ tự vẽ |
| `scripts/` | Script tạo hình, tạo DOCX, cập nhật field/export PDF và kiểm tra |
| `KIEM_TRA.md` | Biên bản tự kiểm tra trước khi push |

## Tái lập

```powershell
python report/scripts/make_figures.py
python report/scripts/make_document.py
powershell -ExecutionPolicy Bypass -File report\scripts\finalize.ps1
powershell -ExecutionPolicy Bypass -File report\scripts\export_final.ps1
python report/scripts/verify.py
```

`finalize.ps1` cập nhật TOC/LOF/LOT và lưu DOCX; `export_final.ps1` mở lại DOCX ở chế độ read-only để xuất PDF (tách hai bước để tránh Word treo khi vừa cập nhật field vừa xuất PDF).

## Nội dung cần xác nhận thủ công

- Tên giảng viên hướng dẫn (TS. Trần Thị Điểm) lấy từ báo cáo giữa kỳ CSE3036.
- Mã sinh viên của 5 thành viên còn lại để `...` trong Bảng 0.1.
- Bảng 5.4 đối chiếu số liệu slide Canva (mới) với README.md (cũ); nếu giảng viên yêu cầu chỉ dùng một nguồn, điều chỉnh tại `scripts/make_document.py`.
