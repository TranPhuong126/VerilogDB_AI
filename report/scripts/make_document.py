# -*- coding: utf-8 -*-
"""Tao bao-cao-thiet-ke-luan-ly-so.docx theo 7 muc cua slide nhom (Canva).

Nguon chinh: Slide nhom 'He thong tu dong sinh & kiem chung mach so (Spec-to-RTL)'
https://www.canva.com/design/DAHeYi5T2wE/CIKskc2O32kioJOhi_JdQA/view
Nguon doi chieu: github.com/trnam41/VerilogDB-AI, nhanh 14b-vllm-camunda,
commit 6f754165f2e259d3edb8da9af6d7369784f178cc.
Dong gop: ma nguon loi - Nguyen Lam Giang; nang cap len 14B - Nguyen Trung Nam.
Chay: python report/scripts/make_document.py
"""
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docxkit import (setup_document, para, heading, pagebreak, add_toc_field,
                     Counter, code, figure, table, note,
                     set_run_font, _set_cell_text)
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
A = os.path.join(ROOT, "assets")
OUT = os.path.join(ROOT, "bao-cao-thiet-ke-luan-ly-so.docx")

doc = setup_document()
C = Counter()
L = WD_ALIGN_PARAGRAPH.LEFT
CT = WD_ALIGN_PARAGRAPH.CENTER
J = WD_ALIGN_PARAGRAPH.JUSTIFY


def P(text, **kw):
    return para(doc, text, **kw)


def H(text, level=1, new_page=False):
    return heading(doc, text, level=level, new_page=new_page)


def T(headers, rows, widths, title, aligns=None, size=10):
    return table(doc, C, headers, rows, widths, title, aligns=aligns, size=size)


def F(name, text, width=13.8):
    return figure(doc, C, os.path.join(A, name), text, width_cm=width)


def CODE(lines):
    return code(doc, lines)


# ============================================================ TRANG BIA
p = doc.add_paragraph()
p.alignment = CT
p.paragraph_format.space_before = Pt(8)
p.paragraph_format.space_after = Pt(8)
p.add_run().add_picture(os.path.join(A, "vju_logo.png"), width=Cm(3.0))

for line, sz in (("ĐẠI HỌC QUỐC GIA HÀ NỘI", 14),
                 ("TRƯỜNG ĐẠI HỌC VIỆT NHẬT", 15),
                 ("KHOA CÔNG NGHỆ VÀ KỸ THUẬT TIÊN TIẾN", 13)):
    q = doc.add_paragraph()
    q.alignment = CT
    q.paragraph_format.space_after = Pt(3)
    set_run_font(q.add_run(line), size=sz, bold=True)

q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_before = Pt(16)
q.paragraph_format.space_after = Pt(6)
set_run_font(q.add_run("BÁO CÁO CUỐI KỲ"), size=20, bold=True)
q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_after = Pt(4)
set_run_font(q.add_run("HỌC PHẦN: THIẾT KẾ LUẬN LÝ SỐ"), size=14, bold=True)
q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_after = Pt(14)
set_run_font(q.add_run("Mã học phần: CSE3036  |  Năm học 2026"), size=13)

q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_after = Pt(4)
set_run_font(q.add_run("HỆ THỐNG TỰ ĐỘNG SINH & KIỂM CHỨNG MẠCH SỐ"), size=13.5, bold=True)
q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_after = Pt(4)
set_run_font(q.add_run("(SPEC-TO-RTL) — NỀN TẢNG VERILOGDB-AI"), size=13.5, bold=True)
q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_after = Pt(12)
set_run_font(q.add_run("Qwen2.5-Coder-14B, RAG và vòng phản hồi EDA"), size=12, italic=True)

T(["STT", "Họ và tên", "Mã sinh viên", "Phân công trình bày (7 mục)"],
  [["1", "Nguyễn Trung Nam", "...", "Mục 01; nâng cấp hệ thống lên 14B"],
   ["2", "Nguyễn Lâm Giang", "...", "Mục 02–03; tác giả mã nguồn lõi"],
   ["3", "Trần Thu Phương", "24110261", "Mục 04; tương tác tầng và giao diện"],
   ["4", "Mỗ Bùi Hải Yến", "...", "Mục 05; tổng hợp đo hiệu năng"],
   ["5", "Đỗ Thị Phương Linh", "...", "Mục 06; kiến trúc testbench"],
   ["6", "Đào Ngọc Bích", "...", "Mục 07; kiểm thử, lỗi và kết luận"]],
  [1.2, 4.3, 3.0, 7.5], "Danh sách thành viên và phân công")

q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_before = Pt(10)
set_run_font(q.add_run("Giảng viên hướng dẫn: TS. Trần Thị Điểm"), size=13)
q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_before = Pt(20)
set_run_font(q.add_run("Hà Nội, tháng 12 năm 2026"), size=13)

# ============================================================ FRONT MATTER
pagebreak(doc)
H("Mục lục", 1)
add_toc_field(doc, "toc")
P("Mục lục được tạo bằng trường TOC của Microsoft Word, có dấu chấm dẫn và số trang thật. "
  "Sau khi chỉnh sửa, chọn toàn bộ mục lục rồi bấm F9 để cập nhật.", size=11, indent=False, align=L)

pagebreak(doc)
H("Danh mục hình", 1)
add_toc_field(doc, "lof")

H("Danh mục bảng", 1)
add_toc_field(doc, "lot")

H("Danh mục chữ viết tắt", 1)
t = doc.add_table(rows=1, cols=2)
t.style = "Table Grid"
t.autofit = False
t.columns[0].width = Cm(3.4)
t.columns[1].width = Cm(12.6)
for i, h in enumerate(["Chữ viết tắt", "Diễn giải"]):
    _set_cell_text(t.rows[0].cells[i], h, size=10.5, bold=True)
for abbr, meaning in [
    ("AI", "Artificial Intelligence - trí tuệ nhân tạo"),
    ("ALU", "Arithmetic Logic Unit - đơn vị số học luận lý"),
    ("AST", "Abstract Syntax Tree - cây cú pháp trừu tượng"),
    ("BCD", "Binary-Coded Decimal - mã thập phân nhị phân"),
    ("BDF", "Block Diagram/Schematic File - sơ đồ khối Quartus"),
    ("BPMN", "Business Process Model and Notation - mô hình quy trình"),
    ("BSF", "Block Symbol File - ký hiệu khối Quartus"),
    ("EDA", "Electronic Design Automation - tự động hóa thiết kế điện tử"),
    ("E2E", "End-to-End - kiểm chứng toàn luồng"),
    ("FF", "Flip-Flop - phần tử lưu trữ 1 bit"),
    ("FSM", "Finite State Machine - máy trạng thái hữu hạn"),
    ("FPGA", "Field-Programmable Gate Array - mảng cổng lập trình được"),
    ("Fmax", "Maximum Frequency - tần số làm việc tối đa"),
    ("GGUF", "GPT-Generated Unified Format - định dạng mô hình lượng hóa"),
    ("GPU", "Graphics Processing Unit - đơn vị xử lý đồ họa"),
    ("LE", "Logic Element - phần tử luận lý trong FPGA Cyclone II"),
    ("LoRA", "Low-Rank Adaptation - tinh chỉnh tham số thấp hạng"),
    ("LLM", "Large Language Model - mô hình ngôn ngữ lớn"),
    ("NLL", "Negative Log-Likelihood - log-khả năng âm"),
    ("ORPO", "Odds Ratio Preference Optimization - tối ưu ưu tiên tỉ lệ odds"),
    ("PPA", "Power, Performance, Area - công suất, hiệu năng, diện tích"),
    ("RAG", "Retrieval-Augmented Generation - sinh có truy xuất tri thức"),
    ("RTL", "Register Transfer Level - mức chuyển thanh ghi"),
    ("SFT", "Supervised Fine-Tuning - tinh chỉnh có giám sát"),
    ("SVD", "Singular Value Decomposition - phân rã giá trị kỳ dị"),
    ("TB", "Testbench - băng thử nghiệm mô phỏng"),
    ("UART", "Universal Asynchronous Receiver-Transmitter - thu phát nối tiếp"),
    ("VCD", "Value Change Dump - tệp dạng sóng mô phỏng"),
    ("VerilogDB", "Kho thiết kế Verilog đã kiểm chứng EDA"),
    ("vLLM", "Máy chủ suy luận mô hình ngôn ngữ lớn"),
    ("VWF", "Vector Waveform File - tệp dạng sóng Quartus"),
    ("Zeebe", "Công cụ điều phối quy trình của Camunda 8"),
]:
    cells = t.add_row().cells
    _set_cell_text(cells[0], abbr, size=10.5, bold=True)
    _set_cell_text(cells[1], meaning, size=10.5)

# ============================================================ MUC 01
pagebreak(doc)
C.set_chapter(1)
H("Mục 01. Tổng quan đề tài", 1)
H("1.1. Bài toán và mục tiêu", 2)
P("Thiết kế mạch số truyền thống đòi hỏi kỹ sư viết mã mô tả phần cứng ở mức chuyển thanh ghi "
  "(RTL) và tự xây dựng băng thử nghiệm tương ứng. Công việc này chậm và dễ làm lệch thời điểm "
  "giữa đặc tả với tín hiệu thực tế. Các mô hình ngôn ngữ lớn tổng quát khi được dùng trực tiếp "
  "cho bài toán này thường tạo ra SystemVerilog mang tính ảo giác, sai đúng một chu kỳ của máy "
  "trạng thái hữu hạn, và quan trọng hơn là không tự kiểm chứng được kết quả do chính mình sinh ra. "
  "Ba vấn đề trên là điểm xuất phát của đề tài được trình bày trong slide nhóm.")
P("Mục tiêu của hệ thống là thiết lập một chu trình khép kín: từ đặc tả bằng tiếng Việt hoặc tiếng "
  "Anh, sinh mã RTL Verilog-2001 tổng hợp được, mô phỏng bằng Icarus Verilog, tự động sửa lỗi "
  "tối đa ba lượt và xuất hoàn chỉnh dự án Altera Quartus II. Trọng tài của chu trình này không "
  "phải là mô hình ngôn ngữ mà là công cụ EDA độc lập, nhằm bảo đảm mọi kết quả PASS đều có bằng "
  "chứng mô phỏng.")
P("Phạm vi hỗ trợ được công bố trong slide nhóm gồm bốn nhóm mạch: tổ hợp (ALU, BCD, Barrel "
  "Shifter), tuần tự (Counter, FIFO), máy trạng thái hữu hạn (phát hiện chuỗi 1011, máy bán nước, "
  "đèn giao thông, khóa số) và giao thức (Shift-Add, UART 8N1). Mọi yêu cầu ngoài miền mạch số, "
  "như mạch Analog hay PHY, bị bộ lọc Domain Guard chặn ngay từ bước đầu. Bảng 1.1 tóm tắt bài "
  "toán, mục tiêu và giới hạn miền theo đúng cấu trúc trình bày của nhóm.")

T(["Thành tố", "Nội dung theo slide nhóm"],
  [["Vấn đề", "Viết RTL và testbench thủ công chậm, dễ lệch chu kỳ; LLM gốc hay ảo giác SystemVerilog, sai một chu kỳ FSM; không tự kiểm chứng kết quả của chính mình"],
   ["Mục tiêu", "Chu trình khép kín: đặc tả tiếng Việt/Anh sang RTL Verilog-2001, mô phỏng iverilog, tự sửa không quá 3 lượt, xuất dự án Quartus II"],
   ["Phạm vi hỗ trợ", "Tổ hợp: ALU, BCD, Barrel Shifter; Tuần tự: Counter, FIFO; FSM: 1011, Vending, Traffic Light, Lock; Giao thức: Shift-Add, UART 8N1"],
   ["Giới hạn miền", "Domain Guard tự động chặn yêu cầu Analog / PHY ngoài mạch số"]],
  [3.0, 13.0], "Bài toán, mục tiêu và phạm vi của hệ thống",
  aligns=[L, L])

H("1.2. Nguồn gốc mã nguồn và cấu trúc repo", 2)
P("Hệ thống được xây dựng trên repo github.com/trnam41/VerilogDB-AI, nhánh 14b-vllm-camunda, "
  "tại commit 6f754165f2e259d3edb8da9af6d7369784f178cc. Theo thông tin phân công của nhóm, "
  "mã nguồn lõi do Nguyễn Lâm Giang xây dựng và Nguyễn Trung Nam thực hiện nâng cấp lên phiên "
  "bản 14B. Các kết quả đo mới nhất được nhóm trình bày trong bộ slide Canva và được dùng làm "
  "nguồn chính cho báo cáo này; số liệu trong README.md và các tệp JSON của repo được giữ lại để "
  "đối chiếu ở Mục 05.")
P("Việc khảo sát cấu trúc mã nguồn giúp xác định mọi nhận định trong báo cáo đều có điểm tựa "
  "hiện thực. Hình 1.1 khái quát các nhóm thư mục và số lượng tệp tự đo được trên bản clone, "
  "không tính thư mục .git.")

F("fig_structure.png", "Cấu trúc repo nguồn theo nhóm thành phần (tổng 162 tệp, tự đo từ bản clone)", 13.8)

P("Bảng 1.2 liệt kê số tệp theo phần mở rộng. Đây là phép đo trực tiếp, không phải ước lượng. "
  "Mã Python chiếm 50 tệp, phản ánh đúng bản chất của dự án là một hệ thống tác tử sinh và kiểm "
  "chứng mã, trong khi số tệp Verilog tĩnh chỉ là 10 (ba module mẫu, ba testbench tương ứng và "
  "bốn testbench benchmark).")

T(["Phần mở rộng", "Số tệp", "Vai trò"],
  [[".py", "50", "Lõi tác tử, worker Camunda, pipeline huấn luyện và benchmark"],
   [".md", "27", "README, tài liệu hướng dẫn, báo cáo chuyên sâu, đề benchmark"],
   [".txt", "17", "14 đặc tả đầu vào trong specs/ và 3 tệp requirements"],
   [".jsonl", "16", "Dữ liệu huấn luyện và bản ghi flywheel"],
   [".pdf", "10", "8 báo cáo chuyên sâu trong reports/ và 2 tài liệu trong docs/"],
   [".v", "10", "3 module RTL mẫu, 3 testbench tương ứng, 4 testbench benchmark"],
   [".json", "9", "VerilogDB, reflection DB, thống kê và artifact huấn luyện"],
   [".png", "2", "Sơ đồ kiến trúc và biểu trưng VJU dùng trong giao diện"],
   ["Khác", "21", "4 .sh, 2 .cmd, 1 .bpmn, 1 .html, 1 .yml, 1 .sdc, 1 .gguf, 1 .bin, 7 tệp không phần mở rộng"]],
  [3.0, 2.0, 11.0], "Thống kê tệp trong repo theo phần mở rộng (tự đo)",
  aligns=[L, CT, L])

P("Về khối lượng mã, phép đo trực tiếp cho 23.881 dòng Python, 2.272 dòng Markdown, 1.181 dòng "
  "HTML và 677 dòng Verilog. Thư mục quartus/ chỉ chứa .gitkeep vì dự án Quartus được sinh lúc "
  "chạy; repo cũng không chứa tệp frontend React hay log runtime.")

H("1.3. Cấu trúc báo cáo", 2)
P("Báo cáo đi theo đúng bố cục bảy mục của slide nhóm. Mục 01 nêu bài toán và phạm vi; Mục 02 "
  "trình bày tám thành phần chính chia làm hai nhóm; Mục 03 phân tích kiến trúc bảy tầng chức "
  "năng; Mục 04 làm rõ tương tác giữa các tầng, quy trình năm bước và giao diện; Mục 05 tổng hợp "
  "đo hiệu năng độ chính xác, tốc độ và tài nguyên FPGA; Mục 06 phân tích kiến trúc testbench kèm "
  "một ví dụ luận lý số cụ thể; Mục 07 báo cáo kiểm thử, chống rò rỉ, ca lỗi tiêu biểu, sau đó "
  "tách riêng kết luận và đề xuất, kèm tài liệu tham khảo cùng phụ lục lệnh chạy nhanh.")

# ============================================================ MUC 02
pagebreak(doc)
C.set_chapter(2)
H("Mục 02. Thành phần chính của mô hình", 1)
P("Hệ thống gồm tám thành phần được nhóm thành hai nhóm: lõi trí tuệ nhân tạo và tri thức, cùng "
  "lớp xác thực EDA và hạ tầng điều phối. Hình 2.1 thể hiện cách phân nhóm này; các nhãn trong "
  "hình được lấy sát từ slide nhóm, còn tên tệp và định danh được đối chiếu với mã nguồn.")

F("fig_components.png", "Tám thành phần chính: lõi AI và tri thức, xác thực EDA và hạ tầng", 13.8)

H("2.1. Lõi AI và tri thức", 2)
P("Bảng 2.1 trình bày bốn thành phần của nhóm lõi AI kèm tác dụng và lý do lựa chọn theo slide "
  "nhóm. Điểm đáng chú ý là hai adapter LoRA cùng dùng chung một mô hình nền 14B, cho phép tách "
  "vai trò sinh RTL và sửa lỗi mà không tăng đáng kể bộ nhớ GPU.")

T(["Thành phần", "Tác dụng", "Lý do lựa chọn"],
  [["Qwen2.5-Coder-14B-Instruct", "Sinh RTL và hợp đồng JSON", "Mã nguồn mở, vừa một GPU 48 GB ở BF16, hiểu tốt tiếng Việt và tiếng Anh"],
   ["LoRA kb4_orpo (Sinh RTL)", "Sinh Verilog-2001 đúng cổng, reset và chu kỳ", "Học từ cặp PASS/FAIL của mô phỏng bằng ORPO, không cần reference model trong VRAM"],
   ["LoRA kb3_lora_repair", "Đọc log iverilog/linter để vá lỗi cục bộ", "Dùng chung mô hình nền, không tăng VRAM, chuyên sâu gỡ lỗi"],
   ["vLLM + RAG VerilogDB (539 module)", "Suy luận Multi-LoRA và truy hồi mẫu chuẩn", "Đạt 39–46 token/s; mẫu đã kiểm chứng giúp giảm ảo giác rõ rệt"]],
  [4.0, 5.4, 6.6], "Các thành phần lõi AI và tri thức",
  aligns=[L, L, L], size=9.5)

P("Trong mã nguồn, hai adapter được đăng ký trên máy chủ vLLM với tên rtl và repair thông qua "
  "lab_training/serve_lab_vllm.sh, mô hình nền là Qwen/Qwen2.5-Coder-14B-Instruct, cổng mặc "
  "định 18080, max-model-len 6144 và bật prefix caching. Khi lập hợp đồng JSON, serve_lab_api.py "
  "chuyển về mô hình nền và đặt scale của adapter bằng 0 để tránh làm sai cấu trúc dữ liệu. Con "
  "số 539 module RAG trong slide nhóm phản ánh tập mẫu đã kiểm chứng đang được truy hồi; trong "
  "kho tệp tĩnh của repo, knowledge_base/hardware_db.json ghi 3.708 đến 3.711 mục tổng thể, "
  "hai phạm vi khác nhau sẽ được làm rõ lại ở Mục 05.")

H("2.2. Xác thực EDA và hạ tầng", 2)
P("Bảng 2.2 liệt kê bốn thành phần còn lại. Nếu nhóm lõi AI quyết định nội dung cần sinh, thì "
  "nhóm xác thực EDA mới là bên đưa ra phán quyết cuối cùng về tính đúng đắn của mạch.")

T(["Thành phần", "Tác dụng", "Lý do lựa chọn"],
  [["Deterministic & Python Ref Oracle", "Tự sinh vector kiểm thử và đáp án toán học", "Khắc phục lỗi LLM tự viết testbench sai; mở rộng chấm chuẩn cho mạch lạ"],
   ["Verilog Linter + Icarus Verilog", "Bắt latch ẩn và cú pháp SystemVerilog, mô phỏng vvp đúng/sai", "Trọng tài độc lập, mã nguồn mở, chạy trên Windows, Linux và Docker"],
   ["Quartus II 13.0sp1 + Yosys/netlistsvg", "Tổng hợp FPGA Cyclone II (LE, FF, Fmax) và vẽ sơ đồ cổng", "Xuất sẵn .qpf, .qsf, .bsf, .bdf; Yosys vẽ SVG ngay trên Web"],
   ["Camunda 8 / Embedded BPMN + FastAPI", "Điều phối quy trình năm bước và giao diện Web", "Chạy linh hoạt từ GPU Lab, máy cá nhân đến Web SaaS miễn phí"]],
  [4.4, 5.2, 6.4], "Các thành phần xác thực EDA và hạ tầng",
  aligns=[L, L, L], size=9.5)

P("Cơ chế dự phòng được cài đặt trong camunda_web/app.py: nếu không kết nối được Zeebe tại "
  "localhost:26500 hoặc thiếu pyzeebe, hệ thống tự chuyển sang Embedded BPMN Engine với cùng "
  "năm bước xử lý. Nhờ đó, toàn bộ chu trình có thể chạy trên máy cá nhân mà không cần Docker.")

# ============================================================ MUC 03
pagebreak(doc)
C.set_chapter(3)
H("Mục 03. Phân tích các tầng chức năng", 1)
H("3.1. Kiến trúc bảy tầng", 2)
P("Slide nhóm mô tả hệ thống như một chồng bảy tầng chức năng, từ giao diện ở trên cùng đến "
  "phản xạ và tổng hợp ở dưới cùng. Hình 3.1 dựng lại chồng tầng này; Bảng 3.1 nêu chi tiết "
  "nhiệm vụ từng tầng và đối chiếu với tệp hiện thực trong repo.")

F("fig_7layers.png", "Kiến trúc bảy tầng chức năng theo slide nhóm", 13.8)

T(["Tầng", "Nhiệm vụ theo slide nhóm", "Đối chiếu mã nguồn"],
  [["1 · Giao diện", "Web UI và CLI nhập đặc tả, chọn backend, tải gói .zip", "camunda_web/static/index.html, TaoMach.cmd, agent/run_spec2rtl.py"],
   ["2 · Điều phối BPMN", "Chạy 5 bước, quản lý job, giới hạn tải, ẩn API key", "camunda_web/spec2rtl_process.bpmn, app.py, worker.py"],
   ["3 · Đặc tả & Oracle", "Domain Guard, hợp đồng JSON, Deterministic và Python Ref", "agent/design.py, design_contract.py, python_ref_oracle.py"],
   ["4 · Tri thức RAG", "Truy hồi 2–3 mẫu gần nhất từ 539 module, ẩn danh tên mẫu", "agent/knowledge_matcher.py, knowledge_base/hardware_db.json"],
   ["5 · Sinh mô hình", "Qwen 14B + Multi-LoRA (kb4_orpo, kb3_lora_repair)", "agent/local_api.py, model_flow.py, serve_lab_vllm.sh"],
   ["6 · Kiểm chứng EDA", "Linter tĩnh, sinh testbench, mô phỏng iverilog/vvp", "agent/verilog_linter.py, simulator.py, lab_training/eda_verifier.py"],
   ["7 · Phản xạ & Tổng hợp", "Sửa lỗi không quá 3 lượt, Quartus PPA, SVG/FSM và VCD", "agent/flywheel.py, synthesis_profiler.py, bdf_generator.py, vwf_generator.py"]],
  [2.8, 7.2, 6.0], "Bảy tầng chức năng và tệp hiện thực tương ứng",
  aligns=[L, L, L], size=9.3)

H("3.2. Phân tích vai trò từng tầng", 2)
P("Tầng 1 là điểm tiếp xúc với người dùng. Giao diện web nhận đặc tả tiếng Việt hoặc tiếng Anh, "
  "có sáu nút preset, cho phép tải tệp .pdf hoặc .docx, chọn backend và tải về gói .zip gồm RTL, "
  "testbench, sơ đồ và dạng sóng. CLI TaoMach.cmd và agent/run_spec2rtl.py phục vụ luồng không "
  "dùng trình duyệt. Việc tách giao diện khỏi lõi giúp cùng một contract được dùng cho cả hai "
  "đường vào.")
P("Tầng 2 quản lý vòng đời job và lớp an toàn. camunda_web/spec2rtl_process.bpmn định nghĩa "
  "process spec2rtl_process với năm service task; worker.py đăng ký các task type tương ứng và "
  "giới hạn số job đồng thời. Khóa API được giữ trong bộ nhớ tạm _TRANSIENT_SECRETS, không ghi "
  "ra đĩa hay Elasticsearch, đáp ứng yêu cầu ẩn API key nêu trong slide.")
P("Tầng 3 là nơi cố định ý định thiết kế trước khi mô hình nhìn thấy prompt. Domain Guard chặn "
  "yêu cầu ngoài mạch số; sau đó hợp đồng JSON và bộ vector kiểm thử được lập từ Deterministic "
  "Oracle hoặc Python Ref Oracle. Đây là biện pháp trực tiếp đối phó với việc LLM tự viết "
  "testbench sai, một trong ba vấn đề đã nêu ở Mục 01.")
P("Tầng 4 thực hiện truy hồi có kiểm soát. Theo slide nhóm, hệ thống lấy hai đến ba mẫu gần nhất "
  "trong kho 539 module đã kiểm chứng rồi ẩn danh tên mẫu trước khi đưa vào prompt. Cách làm này "
  "vừa phát huy tri thức từ thiết kế cũ, vừa tránh để mô hình sao chép máy móc tên module hoặc "
  "bị lệch sang một mẫu không liên quan. Bộ lọc cấu trúc trong agent/knowledge_matcher.py bổ "
  "sung đối chiếu loại mạch, cạnh xung nhịp và kiểu reset.")
P("Tầng 5 đến Tầng 7 tạo thành vòng lặp sinh - kiểm chứng - sửa. Tầng 5 gọi mô hình 14B với "
  "adapter phù hợp; Tầng 6 dùng linter và Icarus Verilog làm trọng tài; Tầng 7 nếu có lỗi thì "
  "đưa log ngược vào prompt sửa không quá ba lượt, còn nếu đạt thì tổng hợp Quartus, đo LE, FF, "
  "Fmax và sinh sơ đồ SVG, FSM cùng dạng sóng VCD. Hình 3.2 bổ sung góc nhìn dữ liệu của toàn "
  "chu trình, bao gồm cả bước Data Flywheel nạp mẫu đã kiểm chứng trở lại kho RAG.")

F("fig_pipeline.png", "Luồng dữ liệu tổng thể từ đặc tả đến dự án Quartus và data flywheel", 13.8)

P("Cần phân biệt hai cách nhìn không mâu thuẫn: slide nhóm gom quy trình thành bảy tầng chức "
  "năng để phân tích kiến trúc, trong khi luồng thực thi được chia thành năm bước BPMN để điều "
  "phối. Bảy tầng là phân lớp tĩnh, còn năm bước là trình tự chạy động sẽ được trình bày ở Mục 04.")

# ============================================================ MUC 04
pagebreak(doc)
C.set_chapter(4)
H("Mục 04. Tương tác giữa các tầng", 1)
H("4.1. Quy trình năm bước và vòng phản xạ", 2)
P("Slide nhóm mô tả luồng chạy gồm năm bước: Spec, Guard & Oracle; RAG + 14B RTL; Linter & Mô "
  "phỏng; Reflection Repair; Sơ đồ, Wave & Quartus. Nếu mô phỏng PASS, hệ thống đi thẳng tới "
  "bước năm; nếu FAIL và chưa vượt ba lượt, vòng phản xạ quay lại bước ba để kiểm chứng lại. "
  "Hình 4.1 dựng lại luồng này với đúng điều kiện chuyển trong tệp BPMN.")

F("fig_bpmn.png", "Quy trình năm bước trong Camunda 8 và vòng Reflection Repair tối đa ba lượt", 13.8)

P("Bảng 4.1 đối chiếu năm bước của slide với tên service task, zeebe task type và hàm xử lý "
  "trong camunda_web/worker.py. Biến process gồm job_id, prompt, rejected, passed và "
  "retry_count; gateway Domain Guard kiểm tra rejected, gateway SimResult kiểm tra điều kiện "
  "passed = false và retry_count nhỏ hơn 3.")

T(["Bước theo slide", "Service task BPMN", "Task type", "Hàm xử lý"],
  [["1 · Spec, Guard & Oracle", "Analyze Spec & Domain Guard", "spec-analyzer", "handle_spec_analyzer"],
   ["2 · RAG + 14B RTL", "RAG + Generate Verilog & TB", "verilog-generator", "handle_verilog_generator"],
   ["3 · Linter & Mô phỏng", "AST Linter & EDA Simulation", "eda-verifier", "handle_eda_verifier"],
   ["4 · Reflection Repair", "Reflection Loop Auto-Repair", "reflection-repair", "handle_reflection_repair"],
   ["5 · Sơ đồ, Wave & Quartus", "Generate Logic SVG, FSM & BDF", "diagram-generator", "handle_diagram_generator"]],
  [4.0, 4.5, 3.5, 4.0], "Ánh xạ giữa năm bước, service task và worker",
  aligns=[L, L, L, L], size=9.5)

H("4.2. Ba nguyên tắc thiết kế", 2)
P("Slide nhóm nêu ba nguyên tắc chi phối cách các tầng tương tác. Bảng 4.2 giữ nguyên ba "
  "nguyên tắc này và gắn với cơ chế hiện thực tương ứng trong mã nguồn.")

T(["Nguyên tắc", "Nội dung", "Hiện thực trong repo"],
  [["1 · Hợp đồng cố định", "Ca kiểm thử được khóa từ Bước 1, mô hình không sửa được testbench", "agent/design_contract.py lập contract trước khi gọi sinh RTL"],
   ["2 · Trọng tài độc lập", "Chỉ iverilog quyết định PASS/FAIL với log ca sai có cấu trúc", "agent/simulator.py, chuẩn log SPEC2RTL_PASS / SPEC2RTL_FAIL"],
   ["3 · Tách rời backend", "Giao tiếp chuẩn OpenAI API, đổi mượt vLLM / Local / Cloud", "worker.py: resolve_backend() với payload /v1/chat/completions"]],
  [3.4, 7.2, 5.4], "Ba nguyên tắc tương tác giữa các tầng",
  aligns=[L, L, L], size=9.8)

H("4.3. Tách rời backend suy luận", 2)
P("Hàm resolve_backend() trong worker.py chọn backend theo thứ tự ưu tiên máy chủ GPU vLLM từ xa, "
  "mô hình GGUF cục bộ, sau đó đến cloud API. Hình 4.2 tóm tắt ba nhánh cùng thông số đặc trưng. "
  "Việc dùng chung giao thức tương thích OpenAI giúp việc đổi backend không đòi hỏi thay đổi "
  "prompt hay hợp đồng kiểm thử.")

F("fig_backend.png", "Cơ chế phân giải backend và ba nhánh vLLM, GGUF, cloud API", 13.8)

P("Bảng 4.3 ghi các nhà cung cấp cloud được cấu hình sẵn trong worker.py. Nhiệt độ suy luận được "
  "điều chỉnh theo mục đích: 0,0 cho lập hợp đồng và sinh RTL lần đầu, 0,25 cho lượt sửa thứ "
  "nhất, 0,45 cho các lượt sửa tiếp theo; timeout lần lượt 420 giây (vLLM), 600 giây (GGUF) và "
  "180 giây (cloud).")

T(["Provider", "Base URL", "Mô hình mặc định"],
  [["gemini", "https://generativelanguage.googleapis.com/v1beta/openai", "gemini-3.5-flash-lite"],
   ["groq", "https://api.groq.com/openai/v1", "llama-3.3-70b-versatile"],
   ["openrouter", "https://openrouter.ai/api/v1", "qwen/qwen-2.5-coder-32b-instruct:free"],
   ["deepseek", "https://api.deepseek.com/v1", "deepseek-chat"],
   ["openai", "https://api.openai.com/v1", "gpt-4o-mini"],
   ["custom", "Do người dùng nhập", "gpt-4o-mini"]],
  [2.2, 8.0, 5.8], "Các backend cloud tương thích OpenAI API",
  aligns=[L, L, L], size=9.5)

H("4.4. Giao diện người dùng thực tế", 2)
P("Giao diện được phục vụ từ một tệp HTML duy nhất camunda_web/static/index.html với 1.181 "
  "dòng, không có dự án React hay TypeScript. Hình 4.3 ghi lại trạng thái ban đầu khi mở giao "
  "diện: tiêu đề 'Spec2RTL 14B x Camunda 8', hai badge kiểm tra BPMN và AI, sáu nút preset, "
  "combobox AI Backend, thanh tiến trình năm bước và hai vùng xem kết quả.")

F("ui_default.png", "Giao diện Spec2RTL 14B x Camunda 8 ở trạng thái ban đầu", 13.8)

P("Hình 4.4 ghi lại trạng thái sau khi chọn preset 'Máy bán nước (FSM)'; prompt được điền sẵn "
  "mô tả FSM ba trạng thái S0, S5, S10 với giá 15k. Ảnh được chụp khi render tĩnh qua máy chủ "
  "HTTP cục bộ, không có backend chạy kèm, nên vùng kết quả chưa hiển thị RTL hay dạng sóng.")

F("ui_vending.png", "Giao diện sau khi chọn preset máy bán nước FSM", 13.8)

P("Bảng 4.4 liệt kê các endpoint do camunda_web/app.py định nghĩa, phản ánh đúng luồng tương "
  "tác giữa Tầng 1 và Tầng 2.")

T(["Method", "Endpoint", "Chức năng"],
  [["GET", "/", "Trả về index.html với Cache-Control: no-store"],
   ["GET", "/api/health", "Trạng thái engine, vLLM, GGUF, cloud và công cụ EDA"],
   ["GET", "/api/jobs", "Danh sách job gần đây"],
   ["POST", "/api/upload-spec", "Đọc tệp .pdf, .docx hoặc text, tối đa 10 MB"],
   ["POST", "/api/generate", "Tạo job và chạy Camunda hoặc embedded BPMN"],
   ["GET", "/api/status/{job_id}", "Tiến độ và artifact của từng bước"],
   ["GET", "/api/download/{job_id}/{kind}", "Tải verilog, testbench, svg, bdf, vcd hoặc gói zip"]],
  [2.0, 6.0, 8.0], "Endpoint HTTP của ứng dụng FastAPI",
  aligns=[CT, L, L], size=9.8)

# ============================================================ MUC 05
pagebreak(doc)
C.set_chapter(5)
H("Mục 05. Tổng hợp đo hiệu năng", 1)
P("Số liệu trong mục này lấy từ slide nhóm Canva làm nguồn chính, vì slide được lập từ phiên "
  "bản chạy trên máy chủ của nhóm và phản ánh kết quả mới hơn README.md. Các giá trị cũ hơn "
  "trong repo được gộp trong Bảng 5.4 để đối chiếu, nhằm bảo đảm tính minh bạch khi hai nguồn "
  "khác nhau.")

H("5.1. Độ chính xác và tốc độ", 2)
P("Ba chỉ số nổi bật trên slide nhóm là 9/9 Pass@1 trên bộ mạch chuẩn (100%), tăng tốc 2,65 lần "
  "từ 72,01 xuống 27,22 giây mỗi mạch, và thông lượng 39–46 token/giây trên RTX 6000 Ada. "
  "Bảng 5.1 liệt kê đầy đủ các hạng mục so sánh trước và sau tinh chỉnh; Hình 5.1 biểu diễn "
  "trực quan cùng bộ số liệu này.")

T(["Hạng mục", "Trước", "Sau"],
  [["14B GPU Lab, bộ Oracle chuẩn", "7/8 (Strict 4/8, 72,01 s)", "9/9 (27,22 s/mạch)"],
   ["Tinh chỉnh LoRA 7B (113 test): độ chính xác token", "80,8%", "99,5%"],
   ["Tinh chỉnh LoRA 7B (113 test): NLL", "0,618", "0,039"],
   ["Đóng góp RAG + LoRA (6 mạch unseen)", "Base+RAG 2/6 (33,3%)", "LoRA+RAG 5/6 (83,3%)"]],
  [7.4, 4.3, 4.3], "Kết quả độ chính xác và tốc độ theo slide nhóm",
  aligns=[L, L, L], size=9.8)

F("fig_perf_canva.png", "So sánh độ chính xác và thời gian suy luận theo số liệu slide nhóm", 13.8)

P("Ngoài bộ mạch có Oracle chuẩn, slide nhóm còn đo mạch lạ ngoài bộ Oracle theo chế độ "
  "python_ref, không dùng testbench bên ngoài: đạt 3/4 (75%) với thời gian trung bình 38,54 giây "
  "mỗi mạch. Con số này quan trọng vì phản ánh năng lực xử lý thiết kế chưa từng có trong hợp "
  "đồng cố định. Đối chiếu với tệp training/artifacts/metrics.json trong repo, độ chính xác token "
  "tăng từ 0,8078 lên 0,9950 và NLL giảm từ 0,6182 xuống 0,0394, hoàn toàn nhất quán với hàng "
  "LoRA 7B trong Bảng 5.1. Hình 5.2 thể hiện riêng hai nhóm độ chính xác token này.")

F("fig_perf2.png", "Độ chính xác token trước và sau tinh chỉnh (training/artifacts/metrics.json)", 13.8)

H("5.2. Tài nguyên FPGA", 2)
P("Bảng 5.2 ghi kết quả tổng hợp trên Quartus II 13.0sp1, họ Cyclone II. Hai mạch tổ hợp dùng "
  "12 và 17 phần tử logic mà không cần thanh ghi; hai mạch FSM dùng 4 và 17 LE kèm 4 và 6 FF, "
  "với tần số tối đa và slacks dương. Hình 5.3 biểu diễn số LE và FF để dễ so sánh.")

T(["Mạch", "Loại", "LE", "FF", "Fmax · Slack"],
  [["dem_bit1_8bit", "Tổ hợp", "12", "0", "—"],
   ["alu_4bit", "Tổ hợp", "17", "0", "—"],
   ["phat_hien_1011", "FSM", "4", "4", "938,09 MHz · +0,215 ns"],
   ["may_ban_nuoc", "FSM", "17", "6", "300,75 MHz · +0,215 ns"]],
  [4.0, 2.4, 1.6, 1.6, 6.4], "Tài nguyên FPGA theo slide nhóm (Cyclone II, Quartus II 13.0sp1)",
  aligns=[L, CT, CT, CT, L], size=9.8)

F("fig_ppa.png", "So sánh tài nguyên LE và FF của bốn mạch tổng hợp được", 13.8)

P("Chú thích của slide nhóm ghi rõ LE là phần tử logic và FF là thanh ghi. Các giá trị này được "
  "trích từ bước tổng hợp cuối của pipeline, sau khi mô phỏng đạt; repo hiện không lưu tệp "
  ".qpf hoặc .qsf tĩnh vì dự án được sinh lúc chạy.")

H("5.3. Triển khai trên ba môi trường", 2)
P("Bảng 5.3 tổng hợp ba cấu hình triển khai được nêu ở slide nhóm, từ GPU Lab hiệu năng cao đến "
  "gói miễn phí chạy trên nền tảng SaaS. Sự chênh lệch thông lượng giữa vLLM trên RTX 6000 Ada "
  "và GGUF lượng hóa bốn bit trên 4 GB VRAM cho thấy lựa chọn backend ảnh hưởng trực tiếp tới "
  "thời gian thiết kế một mạch.")

T(["Môi trường", "Thông số đo được", "Ghi chú"],
  [["GPU Lab vLLM 14B", "39–46 tok/s, khoảng 27 s/mạch", "RTX 6000 Ada 48 GB"],
   ["Local GGUF Q4_K_M", "Khoảng 5,5 tok/s", "Chạy offline với 4 GB VRAM"],
   ["Render Free SaaS + Cloud API", "13,23 s (bit_counter), 512 MB RAM", "0 USD mỗi tháng"]],
  [4.8, 6.0, 5.2], "Ba cấu hình triển khai theo slide nhóm",
  aligns=[L, L, L], size=9.8)

H("5.4. Đối chiếu với tài liệu trong repo và phép tự đo", 2)
P("Bảng 5.4 ghi nhận các bộ số liệu khác nhau cùng tồn tại ở các thời điểm khác nhau. Bản Canva "
  "được ưu tiên vì là kết quả đo mới trên máy chủ của nhóm; các con số trong README.md và "
  "báo cáo chuyên sâu được giữ lại như cơ sở đối chiếu để người đọc không nhầm lẫn khi xem xét "
  "với mã nguồn cũ.")

T(["Nguồn", "Giá trị tiêu biểu", "Ghi chú"],
  [["Slide nhóm (Canva)", "9/9 Pass@1; 27,22 s/mạch; 39–46 tok/s; RAG 539 module", "Số liệu mới, máy chủ nhóm"],
   ["README.md", "76 mạch: FuncPass@1 55,38% lên 78,46%; 10 mạch: 6/10 lên 8/10; 13,2 s/mạch", "Tài liệu tổng hợp trước đó"],
   ["reports/00_Master...md", "RAG 539 module; vòng sửa lỗi 92,0% và 98,7%", "Khớp con số 539 với slide"],
   ["Tự đo trên bản clone", "162 tệp; 23.881 dòng Python; 76 unittest, 1 lỗi, 2 bỏ qua", "Lỗi do thiếu iverilog trên máy đo"]],
  [4.0, 7.4, 4.6], "Đối chiếu nguồn số liệu giữa slide nhóm và repo",
  aligns=[L, L, L], size=9.3)

P("Phép chạy bộ kiểm thử đơn vị trên máy báo cáo cho kết quả 'Ran 76 tests in 39,926s', với một "
  "lỗi tại test_setup_eda_path_discovers_iverilog do không có iverilog và vvp trong PATH, hai "
  "test bị bỏ qua. Đây là lỗi môi trường chứ không phải lỗi của thuật toán sinh RTL; slide nhóm "
  "ghi 76/76 unit và regression tests đạt trong khoảng mười giây trên máy có đầy đủ công cụ EDA.")

# ============================================================ MUC 06
pagebreak(doc)
C.set_chapter(6)
H("Mục 06. Kiến trúc Testbench", 1)
H("6.1. Năm chế độ testbench", 2)
P("Testbench là trọng tài xác định PASS hoặc FAIL, vì vậy hệ thống không phó thác việc viết "
  "testbench cho cùng một lời gọi sinh RTL. Slide nhóm liệt kê năm chế độ testbench; Bảng 6.1 "
  "trình bày đúng năm chế độ kèm mục đích sử dụng.")

T(["Chế độ", "Nguồn ca kiểm thử", "Mục đích"],
  [["supplied", "Người dùng cấp qua --tb hoặc giao diện", "Kiểm chứng theo băng thử độc lập bên ngoài"],
   ["contract_vectors", "Deterministic Oracle", "So sánh đáp án toán học cố định từng chu kỳ"],
   ["python_ref", "Mô hình tham chiếu Python", "Chấm điểm mạch lạ không có hợp đồng cố định"],
   ["python_handshake_tb", "Mô hình bắt tay", "Kiểm tra tín hiệu start/done của mạch đa chu kỳ"],
   ["smoke_vectors", "Vector dự phòng", "Chống treo và nhiễu X/Z cho mạch chu kỳ dài, có cảnh báo"]],
  [3.4, 5.4, 7.2], "Năm chế độ testbench theo slide nhóm",
  aligns=[L, L, L], size=9.8)

H("6.2. Năm cơ chế phát hiện lỗi", 2)
P("Để tránh tình huống testbench báo PASS giả tạo, slide nhóm nêu năm cơ chế phát hiện lỗi. "
  "Bảng 6.2 gom các cơ chế này cùng tín hiệu hoặc quy tắc tương ứng trong mã nguồn, còn Hình 6.1 "
  "tóm tắt vòng kiểm chứng kép giữa contract và RTL.")

T(["Cơ chế", "Cách phát hiện", "Biểu hiện trong mã"],
  [["So sánh không đồng nhất", "Dùng so sánh !== để bắt cả giá trị X và Z, không chỉ 0/1", "Thông báo Output contains undefined or floating (X/Z) bits"],
   ["Kiểm tra hai thời điểm", "So sánh trước cạnh và sau cạnh lên xung nhịp", "Biến before/after trong testbench tự sinh"],
   ["Đầu dò reset", "Đảo reset giữa hai cạnh xung nhịp, bắt reset bất đồng bộ trái đặc tả", "Ca kiểm thử reset trong design_contract.py"],
   ["Chuẩn log", "Ghi kết quả có cấu trúc để worker đọc và đưa vào prompt sửa", "SPEC2RTL_PASS / SPEC2RTL_FAIL case=N"],
   ["Dạng sóng", "Tự ghi tệp VCD phục vụ xem dạng sóng và xuất VWF", "$dumpfile(\"....vcd\"), vwf_generator.py"]],
  [3.2, 7.0, 5.8], "Năm cơ chế phát hiện lỗi của testbench",
  aligns=[L, L, L], size=9.3)

F("fig_verification.png", "Vòng kiểm chứng kép giữa contract, Oracle, mô phỏng và Reflection Repair", 13.8)

H("6.3. Ví dụ luận lý số: FSM máy bán nước", 2)
P("Mẫu FSM được dùng xuyên suốt slide và repo là máy bán nước ba trạng thái S0 (0k), S5 (5k) và "
  "S10 (10k), giá 15k. Đầu vào coin 2'b01 tương ứng 5k, 2'b10 tương ứng 10k; reset đồng bộ "
  "rst = 1 đưa trạng thái về S0 và xóa dispense, change. Hình 6.2 vẽ sơ đồ chuyển trạng thái "
  "theo đúng mẫu golden vdb_core_vending_15k trong knowledge_base/hardware_db.json và kiểm thử "
  "trong agent/test_camunda_web.py.")

F("fig_fsm.png", "Sơ đồ trạng thái FSM máy bán nước 15k với ba trạng thái", 13.4)

T(["Trạng thái hiện tại", "coin", "Trạng thái kế", "dispense", "change"],
  [["S0 (0k)", "2'b01 (5k)", "S5", "0", "0"],
   ["S0 (0k)", "2'b10 (10k)", "S10", "0", "0"],
   ["S5 (5k)", "2'b01 (5k)", "S10", "0", "0"],
   ["S5 (5k)", "2'b10 (10k)", "S0", "1", "0"],
   ["S10 (10k)", "2'b01 (5k)", "S0", "1", "0"],
   ["S10 (10k)", "2'b10 (10k)", "S0", "1", "1"]],
  [3.6, 3.4, 3.0, 3.0, 3.0], "Bảng chuyển trạng thái của FSM máy bán nước",
  aligns=[L, L, CT, CT, CT])

P("Ngoài FSM, thư mục src/ còn chứa uart_tx_8bit (FSM bốn trạng thái S_IDLE, S_START, S_DATA, "
  "S_STOP, khung 8-N-1, reset bất đồng bộ), button_debouncer và bcd_to_7seg_anode. Đoạn mã dưới "
  "đây trích phần khai báo trạng thái và thân case của uart_tx_8bit, minh họa cách một mạch tuần "
  "tự được mô tả ở mức RTL Verilog-2001.")

CODE(["localparam S_IDLE  = 2'b00;  localparam S_START = 2'b01;",
      "localparam S_DATA  = 2'b10;  localparam S_STOP  = 2'b11;",
      "always @(posedge clk or posedge rst) begin",
      "    if (rst) begin state <= S_IDLE; tx_serial <= 1'b1; tx_busy <= 1'b0; end",
      "    else case (state)",
      "        S_IDLE:  if (tx_start) begin data_buf <= tx_data; state <= S_START; end",
      "        S_START: begin tx_serial <= 1'b0; state <= S_DATA; end",
      "        S_DATA:  begin tx_serial <= data_buf[bit_idx]; ... end",
      "        S_STOP:  begin tx_serial <= 1'b1; state <= S_IDLE; end",
      "        default: state <= S_IDLE;",
      "    endcase",
      "end"])

H("6.4. Mô phỏng và tổng hợp", 2)
P("Icarus Verilog được gọi với cờ -g2005 để khớp chuẩn Verilog-2001; khi không có Icarus, "
  "agent/simulator.py chuyển sang ModelSim. Testbench mẫu dùng watchdog 100 micro giây và in "
  "[HARNESS WATCHDOG TIMEOUT] nếu vượt ngưỡng. Các lệnh tiêu biểu được nêu trong Phụ lục A.")

CODE(["iverilog -g2005 -s <ten_testbench> -o sim.vvp <rtl.v> <tb.v>",
      "vvp sim.vvp",
      "",
      "# Phuong an thay the",
      "vlog <rtl.v> <tb.v>",
      'vsim -c work.<ten_testbench> -do "run -all; quit -f"'])

# ============================================================ MUC 07
pagebreak(doc)
C.set_chapter(7)
H("Mục 07. Kiểm thử, chống rò rỉ & phân tích lỗi; Kết luận", 1)
H("7.1. Kết quả kiểm thử và chống rò rỉ", 2)
P("Slide nhóm ghi nhận bốn con số cốt lõi về quy mô kiểm thử: 4.656 mẫu SFT, 76 mạch giữ riêng "
  "(Held-out) và 464 mã băm bị chặn để chống rò rỉ dữ liệu giữa tập huấn luyện và tập đánh giá. "
  "Bộ unit và regression đạt 76/76 trong khoảng mười giây; kiểm chứng toàn luồng (E2E) đạt 4/5 "
  "kịch bản và biên dịch Quartus thành công. Các giá trị này nhất quán với "
  "lab_training/prepared/dataset_summary.json trong repo, nơi ghi sft_all_train = 4656, "
  "benchmark_heldout = 76 và blocked_leakage_hashes = 464.")

T(["Chỉ số", "Giá trị", "Nguồn đối chiếu"],
  [["Mẫu SFT", "4.656", "lab_training/prepared/dataset_summary.json"],
   ["Mạch Held-out", "76", "dataset_summary.json, benchmark_heldout"],
   ["Mã băm bị chặn", "464", "dataset_summary.json, blocked_leakage_hashes"],
   ["Unit và regression", "76/76 đạt trong khoảng 10 giây", "Slide nhóm (máy đủ công cụ EDA)"],
   ["E2E", "4/5 kịch bản đạt, biên dịch Quartus thành công", "Slide nhóm"]],
  [4.4, 6.6, 5.0], "Kết quả kiểm thử và chống rò rỉ",
  aligns=[L, L, L], size=9.8)

H("7.2. Ca lỗi tiêu biểu và hướng khắc phục", 2)
P("Bảng 7.2 trích ba ca lỗi tiêu biểu trình bày trên slide nhóm. Điểm chung của ba ca là lỗi "
  "không nằm ở cú pháp Verilog mà nằm ở sự lệch giữa diễn giải đặc tả, mô hình tham chiếu và "
  "mẫu truy hồi; vì vậy việc chỉ dựa vào biên dịch sạch là chưa đủ.")

T(["Ca lỗi", "Nguyên nhân", "Hướng khắc phục"],
  [["pulse_detector (case=3)", "Lệch thời điểm xuất xung giữa Python Ref và RTL", "Bổ sung Oracle cho họ mạch phát hiện cạnh và xung"],
   ["dem_async_rstn", "Nhầm reset bất đồng bộ mức thấp", "Bổ sung dữ liệu huấn luyện reset bất đồng bộ"],
   ["vending_machine (bản cũ)", "Regex đọc sai giá 15k thành 2 và mẫu RAG thiếu case(state)", "Đã sửa regex và nâng cấp mẫu FSM ba trạng thái"]],
  [4.0, 6.0, 6.0], "Ba ca lỗi tiêu biểu theo slide nhóm",
  aligns=[L, L, L], size=9.5)

P("Trong repo, hướng khắc phục của ca vending_machine được phản ánh tại "
  "agent/design_contract.py với nhánh trích mệnh giá và price từ prompt, cùng mẫu golden "
  "vdb_core_vending_15k được nâng cấp trong knowledge_base/hardware_db.json; kiểm thử "
  "test_mermaid_fsm_golden_vending_and_ternary_lock xác nhận các cạnh S0 sang S5, S0 sang S10 "
  "và các cạnh phát dispense. Đây là ví dụ cụ thể cho thấy vòng phản xạ và dữ liệu huấn luyện "
  "được cập nhật cùng nhau như thế nào.")

H("7.3. (a) Kết luận", 2)
P("Hệ thống VerilogDB-AI trên nhánh 14b-vllm-camunda giải quyết được ba vấn đề đặt ra ở Mục 01. "
  "Quy trình viết RTL và testbench thủ công được thay bằng chu trình khép kín từ đặc tả tự nhiên "
  "đến dự án Quartus II. Ảo giác của mô hình ngôn ngữ được kiềm chế bằng hợp đồng cố định, RAG "
  "từ các mẫu đã kiểm chứng và hai adapter LoRA tách vai trò sinh mã cùng sửa lỗi. Việc tự kiểm "
  "chứng kết quả được giao cho trọng tài độc lập Icarus Verilog, với năm cơ chế phát hiện lỗi "
  "và vòng Reflection Repair tối đa ba lượt.")
P("Số liệu mới nhất trên máy chủ của nhóm cho thấy 9/9 mạch chuẩn đạt Pass@1, thời gian giảm "
  "từ 72,01 xuống 27,22 giây mỗi mạch (2,65 lần) và thông lượng đạt 39–46 token/giây; các mạch "
  "tổ hợp và FSM sau tổng hợp tiêu thụ từ 4 đến 17 LE với slack thời gian dương. Những kết quả "
  "này được bảo đảm bởi 4.656 mẫu SFT, 76 mạch giữ riêng và 464 mã băm chặn rò rỉ.")
P("Về phương diện thiết kế luận lý số, hệ thống xử lý được cả mạch tổ hợp lẫn mạch tuần tự, "
  "kiểm soát đúng cạnh xung nhịp, kiểu reset và từng chu kỳ của máy trạng thái hữu hạn. Kiến "
  "trúc bảy tầng cùng ba nguyên tắc hợp đồng cố định, trọng tài độc lập và tách rời backend tạo "
  "thành một nền tảng có thể vận hành linh hoạt từ GPU Lab, máy cá nhân đến dịch vụ SaaS.")

H("7.4. (b) Đề xuất giải pháp và lộ trình phát triển", 2)
P("Đề xuất tiếp theo nhằm củng cố độ tin cậy và tính tái lập của hệ thống. Bảng 7.3 nêu bốn "
  "việc có thể kiểm chứng trực tiếp; đây là đề xuất của nhóm, không phải nội dung đã hiện thực "
  "trong repo.")

T(["Giai đoạn", "Hành động đề xuất", "Tiêu chí kiểm chứng"],
  [["1 · Đồng bộ tài liệu", "Cập nhật README.md và báo cáo chuyên sâu theo số liệu mới từ slide nhóm", "Mọi con số có nguồn và thời điểm đo rõ ràng"],
   ["2 · Lưu artifact đo", "Cho script benchmark ghi JSON kết quả kèm cấu hình GPU, seed và phiên bản mô hình", "Tái lập được biểu đồ 9/9 và 27,22 s/mạch"],
   ["3 · Chuẩn hóa môi trường", "Đóng gói iverilog, yosys, netlistsvg bằng Docker; kiểm tra PATH lúc khởi động", "Bộ 76 unit test đạt trên máy mới không cần cài thủ công"],
   ["4 · Mở rộng Oracle", "Bổ sung Oracle cho họ phát hiện cạnh/xung và reset bất đồng bộ mức thấp", "Các ca pulse_detector và dem_async_rstn không tái diễn"]],
  [3.4, 7.0, 5.6], "Lộ trình phát triển đề xuất",
  aligns=[L, L, L], size=9.5)

H("7.5. Tài liệu tham khảo", 2)
refs = [
    "[1] Slide nhóm: Hệ thống tự động sinh & kiểm chứng mạch số (Spec-to-RTL) - Nền tảng VerilogDB-AI, 11 trang, Canva: https://www.canva.com/design/DAHeYi5T2wE/CIKskc2O32kioJOhi_JdQA/view",
    "[2] VerilogDB-AI Repository. README.md - kiến trúc, thông số mô hình và hướng dẫn cài đặt. github.com/trnam41/VerilogDB-AI, nhánh 14b-vllm-camunda.",
    "[3] VerilogDB-AI Repository. README_PROMPT.md - quy chuẩn viết prompt thiết kế mạch số không mơ hồ, không xung đột.",
    "[4] VerilogDB-AI Repository. camunda_web/spec2rtl_process.bpmn, app.py, worker.py - điều phối năm bước và phân giải backend.",
    "[5] VerilogDB-AI Repository. camunda_web/static/index.html - giao diện web Spec2RTL 14B x Camunda 8.",
    "[6] VerilogDB-AI Repository. lab_training/serve_lab_vllm.sh, serve_lab_api.py, 06_bench_speed_accuracy.py, 07_bench_vllm_bestofn.py - máy chủ vLLM và benchmark.",
    "[7] VerilogDB-AI Repository. lab_training/prepared/dataset_summary.json, training/artifacts/metrics.json, knowledge_base/hardware_db.json - dữ liệu và số liệu huấn luyện.",
    "[8] VerilogDB-AI Repository. agent/design_contract.py, design.py, model_flow.py, simulator.py, verilog_linter.py - hợp đồng, Oracle và kiểm chứng EDA.",
    "[9] VerilogDB-AI Repository. reports/00_Master_Spec2RTL_Synthesis_Report.md và reports/06_VeriPrefer...md - báo cáo chuyên sâu.",
    "[10] IEEE Standard for Verilog Hardware Description Language, IEEE Std 1364-2001.",
    "[11] Camunda 8 Documentation - Zeebe workers và BPMN service tasks.",
    "[12] vLLM Documentation - OpenAI-compatible server, LoRA adapters và prefix caching.",
]
for r in refs:
    q = doc.add_paragraph()
    q.alignment = J
    q.paragraph_format.left_indent = Cm(0.8)
    q.paragraph_format.first_line_indent = Cm(-0.8)
    q.paragraph_format.space_after = Pt(4)
    q.paragraph_format.line_spacing = 1.3
    set_run_font(q.add_run(r), size=12)

H("7.6. Phụ lục A. Lệnh chạy nhanh", 2)
P("Các lệnh dưới đây trích từ README.md và các script của repo, dùng để tái lập khảo sát và "
  "chạy pipeline.")

CODE(["# 1. Clone va kiem tra nguon",
      "git clone --branch 14b-vllm-camunda https://github.com/trnam41/VerilogDB-AI",
      "git log -1 --format=\"%H %s\"",
      "",
      "# 2. Cai dat va chay unit test",
      "pip install -r requirements.txt",
      "python -m unittest discover -s agent -p \"test_*.py\"",
      "",
      "# 3. Sinh mach tu dong",
      'python agent/run_spec2rtl.py design --mode qwen-rag \\',
      '  --prompt "Thiet ke module dem_len_xuong_4bit tai canh len clk 50 MHz, ..."',
      "python agent/run_spec2rtl.py design --plan-only --prompt \"...\"",
      "python agent/run_spec2rtl.py design --tb sim/tb_uart_tx_8bit.v --tb-top tb_uart_tx_8bit",
      "",
      "# 4. Web UI va may chu vLLM",
      "cd camunda_web && python app.py",
      "cd .. && bash lab_training/serve_lab_vllm.sh",
      "",
      "# 5. Mo phong va tai lap du lieu",
      "iverilog -g2005 -s tb_uart_tx_8bit -o sim.vvp src/uart_tx_8bit.v sim/tb_uart_tx_8bit.v",
      "vvp sim.vvp",
      "python training/curate_verilogdb.py",
      "python training/train_semantic_rag.py",
      'python training/eval_generation.py --rag'])

H("7.7. Phụ lục B. Danh mục tệp then chốt", 2)
P("Bảng 7.4 là bản đồ các tệp được trích dẫn nhiều nhất, giúp đối chiếu nhanh từng nhận định "
  "trong báo cáo với mã nguồn.")

T(["Đường dẫn", "Vai trò"],
  [["README.md", "Kiến trúc, thông số và hướng dẫn cài đặt"],
   ["agent/run_spec2rtl.py", "Điểm vào CLI"],
   ["agent/design_contract.py", "Hợp đồng, Deterministic và Python Ref Oracle"],
   ["agent/knowledge_matcher.py", "Truy hồi RAG SVD-96 và lọc cấu trúc"],
   ["agent/model_flow.py, local_api.py", "Sinh RTL và quản lý payload suy luận"],
   ["agent/simulator.py, verilog_linter.py", "Mô phỏng Icarus/ModelSim và linter tĩnh"],
   ["camunda_web/spec2rtl_process.bpmn", "Quy trình năm bước trong Camunda 8"],
   ["camunda_web/worker.py, app.py", "Worker, backend resolution và API FastAPI"],
   ["camunda_web/static/index.html", "Giao diện web, 1.181 dòng"],
   ["lab_training/serve_lab_vllm.sh", "Máy chủ vLLM 14B với LoRA rtl và repair"],
   ["lab_training/prepared/dataset_summary.json", "4.656 SFT, 76 Held-out, 464 hash chặn"],
   ["knowledge_base/hardware_db.json", "Mẫu golden vdb_core_vending_15k"],
   ["src/uart_tx_8bit.v", "FSM bốn trạng thái, khung UART 8-N-1"],
   ["sim/tb_uart_tx_8bit.v", "Testbench có watchdog 100 micro giây"]],
  [7.4, 8.6], "Danh mục tệp then chốt được trích dẫn",
  aligns=[L, L], size=9.5)

H("7.8. Phụ lục C. Ghi chú hoàn thiện", 2)
P("Tên giảng viên hướng dẫn TS. Trần Thị Điểm được lấy từ báo cáo giữa kỳ CSE3036 của nhóm và "
  "cần xác nhận lại trước khi nộp. Mã sinh viên của năm thành viên chưa được cung cấp nên để ký "
  "hiệu ba dấu chấm trong Bảng 0.1; riêng mã của Trần Thu Phương lấy từ báo cáo giữa kỳ. Bảng "
  "0.1 ghi nhận đóng góp mã nguồn lõi của Nguyễn Lâm Giang và nâng cấp lên 14B của Nguyễn Trung "
  "Nam, còn các mục phân công tương ứng với bảy nội dung trình bày của slide nhóm.")
P("Số liệu hiệu năng mới nhất lấy từ slide nhóm Canva vì được đo trên máy chủ của nhóm; số liệu "
  "cũ hơn trong README.md được đối chiếu riêng tại Bảng 5.4. Hai ảnh chụp giao diện được lấy từ "
  "index.html chạy trên máy chủ HTTP cục bộ, không có job thật chạy kèm; các sơ đồ còn lại được "
  "vẽ lại từ nội dung slide và mã nguồn để bảo đảm không có lỗi chồng chữ.")

doc.save(OUT)
print("SAVED:", OUT)
print("Figures:", C.fig, "Tables:", C.tab)
