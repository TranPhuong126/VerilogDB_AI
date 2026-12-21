# Báo cáo cuối kỳ - Thiết kế luận lý số (CSE3036)

Thư mục này chứa báo cáo cuối kỳ môn **Thiết kế luận lý số**, Trường Đại học Việt Nhật - ĐHQGHN, năm học 2026. Đề tài: phân tích, triển khai và đánh giá hệ thống **VerilogDB-AI** trên nhánh `14b-vllm-camunda`.

## Tệp đầu ra

| Tệp | Mô tả |
| --- | --- |
| `bao-cao-thiet-ke-luan-ly-so.docx` | Bản Word, 30 trang, A4 dọc, có TOC/LOF/LOT tự động |
| `bao-cao-thiet-ke-luan-ly-so.pdf` | Bản PDF đối chiếu, xuất từ bản Word sau khi cập nhật field |
| `assets/` | Ảnh chụp giao diện, biểu trưng VJU và các sơ đồ tự vẽ |
| `scripts/` | Script tạo hình, tạo DOCX, cập nhật field/export PDF và kiểm tra |
| `KIEM_TRA.md` | Biên bản tự kiểm tra trước khi push |

## Nguồn dữ liệu

- Repo nguồn: https://github.com/trnam41/VerilogDB-AI
- Nhánh: `14b-vllm-camunda`
- Commit khảo sát: `6f754165f2e259d3edb8da9af6d7369784f178cc`
- repo đích: https://github.com/TranPhuong126/VerilogDB_AI

Mọi số liệu trong báo cáo đều được gắn nguồn: README.md, các tệp JSON trong `training/artifacts/` và `knowledge_base/`, hoặc phép tự đo được mô tả trong Phụ lục A. Các giá trị không có trong repo được ghi là "không có" thay vì ước lượng.

## Tái lập

```powershell
# 1. Tao cac hinh (can matplotlib)
python report/scripts/make_figures.py

# 2. Tao DOCX (can python-docx >= 1.2)
python report/scripts/make_document.py

# 3. Cap nhat TOC/LOF/LOT va xuat PDF (can Microsoft Word)
powershell -ExecutionPolicy Bypass -File report\scripts\finalize.ps1
powershell -ExecutionPolicy Bypass -File report\scripts\export_final.ps1

# 4. Kiem tra
python report/scripts/verify.py
```

Lưu ý: `finalize.ps1` cập nhật field và lưu DOCX; `export_final.ps1` mở lại DOCX ở chế độ read-only để xuất PDF. Tách hai bước vì Word có thể treo nếu cập nhật field và xuất PDF trong cùng một phiên làm việc.

## Trang bìa và thông tin cần bổ sung

- Tên giảng viên hướng dẫn (TS. Trần Thị Điểm) được lấy từ báo cáo giữa kỳ CSE3036 của nhóm; cần xác nhận lại trước khi nộp.
- Mã sinh viên của 5 thành viên chưa được cung cấp, để ký hiệu `...` trong Bảng 0.1.
- Phân công trong Bảng 0.1 là phân công trình bày chương, không khẳng định đóng góp mã nguồn.
