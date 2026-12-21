# -*- coding: utf-8 -*-
"""Tao bao-cao-thiet-ke-luan-ly-so.docx tu cac du lieu that cua repo nguon.
Nguon: github.com/trnam41/VerilogDB-AI, nhanh 14b-vllm-camunda,
commit 6f754165f2e259d3edb8da9af6d7369784f178cc.
Chay: python report/scripts/make_document.py
"""
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docxkit import (setup_document, para, heading, pagebreak, add_toc_field,
                     Counter, caption, code, figure, table, note,
                     set_run_font, add_field, BODY_FONT, CODE_SIZE, CAPTION_SIZE)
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


def T(headers, rows, widths, title, aligns=None, size=10.5):
    return table(doc, C, headers, rows, widths, title, aligns=aligns, size=size)


def F(name, text, width=13.8):
    return figure(doc, C, os.path.join(A, name), text, width_cm=width)


def CODE(lines):
    return code(doc, lines)


# ============================================================ TRANG BIA
p = doc.add_paragraph()
p.alignment = CT
p.paragraph_format.space_before = Pt(10)
p.paragraph_format.space_after = Pt(10)
p.add_run().add_picture(os.path.join(A, "vju_logo.png"), width=Cm(3.2))

for line, sz in (("ĐẠI HỌC QUỐC GIA HÀ NỘI", 14),
                 ("TRƯỜNG ĐẠI HỌC VIỆT NHẬT", 15),
                 ("KHOA CÔNG NGHỆ VÀ KỸ THUẬT TIÊN TIẾN", 13)):
    q = doc.add_paragraph()
    q.alignment = CT
    q.paragraph_format.space_after = Pt(3)
    set_run_font(q.add_run(line), size=sz, bold=True)

q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_before = Pt(20)
q.paragraph_format.space_after = Pt(6)
set_run_font(q.add_run("BÁO CÁO CUỐI KỲ"), size=20, bold=True)
q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_after = Pt(4)
set_run_font(q.add_run("HỌC PHẦN: THIẾT KẾ LUẬN LÝ SỐ"), size=14, bold=True)
q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_after = Pt(16)
set_run_font(q.add_run("Mã học phần: CSE3036  |  Năm học 2026"), size=13)

q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_after = Pt(10)
set_run_font(q.add_run("ĐỀ TÀI: PHÂN TÍCH, TRIỂN KHAI VÀ ĐÁNH GIÁ HỆ THỐNG"), size=13, bold=True)
q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_after = Pt(4)
set_run_font(q.add_run("VERILOGDB-AI TRÊN NHÁNH 14B-VLLM-CAMUNDA"), size=13, bold=True)
q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_after = Pt(14)
set_run_font(q.add_run("Hướng dẫn từ đặc tả tiếng Việt đến RTL Verilog-2001, mô phỏng EDA và giao diện điều phối"), size=11, italic=True)

T(["STT", "Họ và tên", "Mã sinh viên", "Phân công trình bày trong báo cáo"],
  [["1", "Nguyễn Trung Nam", "...", "Chương 1; chủ trì kỹ thuật, repo nguồn"],
   ["2", "Nguyễn Lâm Giang", "...", "Chương 2; kiến trúc vLLM và Camunda"],
   ["3", "Trần Thu Phương", "24110261", "Chương 3; luận lý số và mô hình Verilog"],
   ["4", "Mỗ Bùi Hải Yến", "...", "Chương 4; vận hành, nhật ký lỗi, giao diện"],
   ["5", "Đỗ Thị Phương Linh", "...", "Chương 5; kiểm thử và hiệu năng"],
   ["6", "Đào Ngọc Bích", "...", "Chương 6; kết luận, phụ lục, trình bày"]],
  [1.2, 4.3, 3.0, 7.5], "Danh sách thành viên và phân công")

q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_before = Pt(12)
set_run_font(q.add_run("Giảng viên hướng dẫn: TS. Trần Thị Điểm"), size=13)
q = doc.add_paragraph()
q.alignment = CT
q.paragraph_format.space_before = Pt(24)
set_run_font(q.add_run("Hà Nội, tháng 12 năm 2026"), size=13)

# ============================================================ FRONT MATTER
pagebreak(doc)
H("Mục lục", 1)
add_toc_field(doc, "toc")
P("Mục lục được tạo bằng trường TOC của Microsoft Word với dấu chấm dẫn và số trang thật. "
  "Để cập nhật sau khi chỉnh sửa, chọn toàn bộ mục lục rồi bấm F9 hoặc dùng lệnh Update Field.",
  size=11, indent=False, align=L)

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
    c = t.rows[0].cells[i]
    c.text = ""
    set_run_font(c.paragraphs[0].add_run(h), size=10.5, bold=True)
from docxkit import _set_cell_text
for abbr, meaning in [
    ("AI", "Artificial Intelligence - trí tuệ nhân tạo"),
    ("ALU", "Arithmetic Logic Unit - đơn vị số học luận lý"),
    ("AST", "Abstract Syntax Tree - cây cú pháp trừu tượng"),
    ("BDF", "Block Diagram/Schematic File - tệp sơ đồ khối Quartus"),
    ("BPMN", "Business Process Model and Notation - ký hiệu mô hình quy trình"),
    ("BSF", "Block Symbol File - tệp ký hiệu khối Quartus"),
    ("EDA", "Electronic Design Automation - tự động hóa thiết kế điện tử"),
    ("FF", "Flip-Flop - flip-flop, phần tử lưu trữ 1 bit"),
    ("FSM", "Finite State Machine - máy trạng thái hữu hạn"),
    ("FPGA", "Field-Programmable Gate Array - mảng cổng lập trình được"),
    ("GGUF", "GPT-Generated Unified Format - định dạng mô hình lượng hóa"),
    ("GPU", "Graphics Processing Unit - đơn vị xử lý đồ họa"),
    ("I2C", "Inter-Integrated Circuit - bus nối tiếp hai dây"),
    ("LE", "Logic Element - phần tử luận lý trong FPGA Cyclone"),
    ("LoRA", "Low-Rank Adaptation - phương pháp tinh chỉnh tham số thấp hạng"),
    ("LLM", "Large Language Model - mô hình ngôn ngữ lớn"),
    ("NLL", "Negative Log-Likelihood - log-khả năng âm"),
    ("ORPO", "Odds Ratio Preference Optimization - tối ưu ưu tiên tỉ lệ odds"),
    ("PPA", "Power, Performance, Area - công suất, hiệu năng, diện tích"),
    ("RAG", "Retrieval-Augmented Generation - sinh nội dung có truy xuất kho tri thức"),
    ("RTL", "Register Transfer Level - mức chuyển thanh ghi"),
    ("SFT", "Supervised Fine-Tuning - tinh chỉnh có giám sát"),
    ("SPI", "Serial Peripheral Interface - bus nối tiếp đồng bộ"),
    ("STA", "Static Timing Analysis - phân tích thời gian tĩnh"),
    ("SVD", "Singular Value Decomposition - phân rã giá trị kỳ dị"),
    ("TB", "Testbench - băng thử nghiệm mô phỏng"),
    ("UART", "Universal Asynchronous Receiver-Transmitter - thu phát nối tiếp không đồng bộ"),
    ("VCD", "Value Change Dump - tệp dạng sóng mô phỏng"),
    ("VerilogDB", "Kho thiết kế Verilog đã kiểm chứng EDA của dự án"),
    ("vLLM", "Very Large Language Model - máy chủ suy luận mô hình ngôn ngữ"),
    ("VWF", "Vector Waveform File - tệp dạng sóng kiểm chứng Quartus"),
    ("Zeebe", "Công cụ điều phối quy trình của Camunda 8"),
]:
    cells = t.add_row().cells
    _set_cell_text(cells[0], abbr, size=10.5, bold=True)
    _set_cell_text(cells[1], meaning, size=10.5)

# ============================================================ CHUONG 1
pagebreak(doc)
C.set_chapter(1)
H("Chương 1. Tổng quan bài toán và phạm vi hệ thống", 1)
H("1.1. Bối cảnh và động lực", 2)
P("Thiết kế mạch số truyền thống đòi hỏi kỹ sư chuyển một đặc tả ngôn ngữ tự nhiên sang mô tả "
  "phần cứng ở mức chuyển thanh ghi (RTL), sau đó kiểm chứng bằng mô phỏng và tổng hợp trên FPGA. "
  "Các bước này lặp lại nhiều lần và dễ phát sinh sai lệch giữa ý định thiết kế với tín hiệu thực tế "
  "trên phần cứng. Những năm gần đây, mô hình ngôn ngữ lớn được huấn luyện trên mã phần cứng đã được "
  "ứng dụng để sinh Verilog trực tiếp từ mô tả bằng văn bản, tiêu biểu là các hướng nghiên cứu "
  "VerilogEval và RTLCoder. Tuy nhiên, việc sinh được mã đúng cú pháp chưa đủ: mã đó còn phải vượt "
  "qua kiểm chứng chức năng từng chu kỳ và tổng hợp được trên công cụ EDA.")
P("VerilogDB-AI được xây dựng như một hệ thống tác tử khép kín giải quyết khoảng cách đó. Theo "
  "README.md của repo nguồn, hệ thống nhận yêu cầu bằng tiếng Việt hoặc tiếng Anh, lập hợp đồng "
  "kiểm thử, sinh mã Verilog-2001 tổng hợp được, mô phỏng đối chiếu, sửa lỗi tự động rồi xuất dự án "
  "Altera Quartus II đầy đủ (.qpf, .qsf, .sdc, .bsf, .bdf, .vwf, .sof). Nhánh 14b-vllm-camunda là "
  "biến thể tập trung vào suy luận 14B qua máy chủ vLLM và điều phối quy trình bằng Camunda 8, "
  "kèm giao diện web để người dùng thao tác mà không cần gõ lệnh.")
P("Báo cáo này không thiết kế lại thuật toán của hệ thống. Nhiệm vụ của báo cáo là khảo sát trung "
  "thực cấu trúc mã nguồn, làm rõ luồng dữ liệu giữa các thành phần, giải thích các quyết định luận "
  "lý số thể hiện trong mô hình Verilog, và đánh giá hệ thống bằng cả số liệu đã được ghi trong repo "
  "lẫn số liệu tự đo trên môi trường báo cáo. Mọi con số được gắn với nguồn cụ thể; những giá trị "
  "không có trong repo được ghi nhận là không có thay vì ước lượng.")

H("1.2. Mục tiêu và phạm vi nghiên cứu", 2)
P("Mục tiêu tổng quát là làm rõ cách một tác tử AI chuyển đặc tả tự nhiên thành thiết kế luận lý số "
  "được kiểm chứng, đồng thời đánh giá mức độ hoàn thiện của việc triển khai trên nhánh đã chọn. "
  "Bốn câu hỏi cụ thể được đặt ra: (1) hệ thống tổ chức các bước xử lý và dữ liệu trung gian như thế "
  "nào; (2) luồng vLLM và Camunda phối hợp ra sao và cơ chế dự phòng nào được dùng khi backend không "
  "sẵn sàng; (3) các khái niệm luận lý số - tổ hợp, tuần tự, tín hiệu, trạng thái - được biểu diễn "
  "và kiểm chứng trong mã Verilog như thế nào; (4) kết quả kiểm thử được ghi nhận ở mức nào và còn "
  "những rủi ro gì khi triển khai thực tế.")
P("Phạm vi của báo cáo giới hạn ở những gì tồn tại trong repo tại commit "
  "6f754165f2e259d3edb8da9af6d7369784f178cc. Báo cáo không chạy lại toàn bộ quy trình huấn luyện "
  "14B hay các benchmark GPU vì những artifact kết quả tương ứng không được lưu trong repo. Khi "
  "tham chiếu kết quả, báo cáo phân biệt rõ ba loại nguồn: giá trị ghi trong README.md và các báo "
  "cáo chuyên sâu, giá trị trong tệp JSON đo được lưu cùng repo, và giá trị tự đo trực tiếp trong "
  "khuôn khổ báo cáo.")

H("1.3. Cấu trúc repo và thống kê thành phần", 2)
P("Việc nắm rõ cây thư mục là tiền đề để hiểu luồng xử lý. Hình 1.1 khái quát các nhóm thành phần "
  "chính và số lượng tệp tương ứng, được đếm trực tiếp từ bản clone của repo nguồn.")

F("fig_structure.png", "Cấu trúc nhóm thành phần trong repo nguồn (tổng số 162 tệp, không tính thư mục .git)", 13.8)

P("Bảng 1.1 liệt kê số lượng tệp theo phần mở rộng. Đây là số liệu tự đo bằng cách duyệt toàn bộ "
  "cây thư mục, không phải ước lượng. Tổng cộng 162 tệp, trong đó mã Python chiếm 50 tệp và là "
  "thành phần lớn nhất; tệp Verilog chỉ có 10, phản ánh đúng vai trò của repo là hệ thống sinh mã "
  "chứ không phải kho chứa nhiều thiết kế tĩnh.")

T(["Phần mở rộng", "Số tệp", "Vai trò chính trong hệ thống"],
  [[".py", "50", "Lõi tác tử, worker Camunda, pipeline huấn luyện và benchmark"],
   [".md", "27", "README, tài liệu hướng dẫn, báo cáo chuyên sâu, đề benchmark"],
   [".txt", "17", "14 đặc tả đầu vào trong specs/ và 3 tệp requirements"],
   [".jsonl", "16", "Dữ liệu huấn luyện và dữ liệu và bản ghi flywheel"],
   [".pdf", "10", "8 báo cáo chuyên sâu trong reports/ và 2 tài liệu trong docs/"],
   [".v", "10", "3 module RTL mẫu, 3 testbench tương ứng, 4 testbench benchmark"],
   [".json", "9", "VerilogDB, reflection DB, thống kê và artifact huấn luyện"],
   [".png", "2", "Sơ đồ kiến trúc và biểu trưng VJU dùng trong giao diện"],
   ["Khác", "21", "4 .sh, 2 .cmd, 1 .bpmn, 1 .html, 1 .yml, 1 .sdc, 1 .gguf, 1 .bin, 7 tệp không phần mở rộng"]],
  [3.0, 2.0, 11.0], "Thống kê tệp trong repo theo phần mở rộng (tự đo từ bản clone)",
  aligns=[L, CT, L])

P("Về khối lượng mã, số dòng tự đo được là 23.881 dòng Python, 2.272 dòng Markdown, 1.181 dòng "
  "HTML và 677 dòng Verilog. Con số này chỉ phản ánh quy mô tĩnh của repo; hiệu năng suy luận và "
  "độ chính xác sinh mạch được trình bày riêng ở Chương 5.")

P("Phạm vi thiết kế được tác giả hệ thống công bố trong README.md gồm bốn cấp. Bảng 1.2 tóm tắt "
  "các cấp này kèm trạng thái hỗ trợ; đây là thông tin mô tả trong repo, không phải kết quả đo của "
  "báo cáo.")

T(["Cấp", "Họ mạch tiêu biểu", "Trạng thái ghi trong README.md"],
  [["Cấp 1 - Tối ưu", "Cổng logic, MUX, decoder, ALU, popcount, bộ đếm, Gray, PWM", "Ổn định với Oracle tổ hợp/tuần tự tự động"],
   ["Cấp 2 - Trung bình", "FSM 3-8 trạng thái, FIFO đồng bộ, khóa số, phát hiện chuỗi 1011", "Chạy qua Oracle FSM hoặc dự phòng smoke vectors"],
   ["Cấp 3 - Giao thức", "UART 8-N-1, SPI, debouncer, bộ chia tần lớn", "Hỗ trợ trực tiếp hoặc dùng testbench riêng"],
   ["Cấp 4 - Ngoài phạm vi", "FIFO bất đồng bộ, RISC-V pipeline, DMA, SoC", "Không hỗ trợ trực tiếp, cần tách module"]],
  [2.8, 7.2, 6.0], "Phạm vi hỗ trợ thiết kế theo bốn cấp độ",
  aligns=[L, L, L])

H("1.4. Đóng góp của báo cáo", 2)
P("Thứ nhất, báo cáo cung cấp một bản đồ có kiểm chứng về repo nguồn: từng thư mục được xác định "
  "vai trò, số tệp được đếm trực tiếp và các tệp cấu hình then chốt được chỉ ra bằng đường dẫn cụ "
  "thể. Thứ hai, báo cáo dựng lại luồng điều phối Camunda và luồng suy luận vLLM dưới dạng sơ đồ "
  "dễ đọc, đồng thời đối chiếu với mã nguồn để tránh mô tả suy diễn. Thứ ba, báo cáo phân tích một "
  "trường hợp luận lý số cụ thể - máy bán nước 15k với FSM ba trạng thái - và giải thích cách Oracle "
  "kiểm chứng từng chu kỳ hoạt động. Thứ tư, báo cáo tự chạy bộ kiểm thử đơn vị và đo cấu trúc repo, "
  "từ đó chỉ ra sự khác biệt giữa số liệu công bố và kết quả đo tại máy báo cáo.")
P("Cuối cùng, báo cáo liệt kê rõ những nội dung không có trong repo để tránh hiểu nhầm: không có "
  "tệp frontend React hay trang đăng nhập, không có tệp log runtime, không có tệp kết quả benchmark "
  "GPU, và thư mục quartus/ chỉ chứa .gitkeep. Việc ghi nhận các giá trị 'không có' cũng là một "
  "phần của kết quả kiểm chứng.")

H("1.5. Cấu trúc báo cáo", 2)
P("Ngoài phần mở đầu và các danh mục, báo cáo gồm sáu chương. Chương 2 trình bày kiến trúc hệ "
  "thống và luồng vLLM/Camunda/giao diện. Chương 3 phân tích mô hình luận lý số và mã Verilog. "
  "Chương 4 mô tả cài đặt, vận hành, nhật ký lỗi và ảnh chụp giao diện. Chương 5 đánh giá kiểm thử "
  "và hiệu năng kèm các hạn chế. Chương 6 tách riêng phần kết luận và phần đề xuất, kèm tài liệu "
  "tham khảo và phụ lục lệnh chạy nhanh.")

# ============================================================ CHUONG 2
pagebreak(doc)
C.set_chapter(2)
H("Chương 2. Kiến trúc hệ thống, luồng vLLM, Camunda và giao diện người dùng", 1)
H("2.1. Kiến trúc tổng thể", 2)
P("Hệ thống được tổ chức thành bảy giai đoạn nối tiếp, với hai vòng phản hồi: vòng sửa lỗi giữa "
  "giai đoạn mô phỏng và giai đoạn sinh RTL, và vòng nạp dữ liệu từ data flywheel trở lại kho RAG. "
  "Hình 2.1 dựng lại luồng này từ mermaid trong README.md và các tên tệp thực tế trong thư mục "
  "agent/; toàn bộ nhãn trong hình đều trùng với tên module hoặc tên tệp có trong repo.")

F("fig_pipeline.png", "Luồng xử lý Spec2RTL bảy giai đoạn với vòng sửa lỗi và data flywheel", 13.8)

P("Bảng 2.1 đối chiếu từng giai đoạn với tệp hiện thực. Cột 'Tệp hiện thực' được lấy trực tiếp từ "
  "cây thư mục; những giai đoạn do worker Camunda đảm nhận được ghi chú riêng ở Chương 2.3.")

T(["Giai đoạn", "Chức năng", "Tệp hiện thực trong repo"],
  [["1. Lập hợp đồng", "Tách cổng, độ rộng bus, ranh giới I/O; lập contract JSON", "agent/design.py, agent/design_contract.py"],
   ["2. Truy xuất RAG", "Khớp ngữ nghĩa song ngữ SVD-96 và lọc cấu trúc", "agent/knowledge_matcher.py, agent/trained_examples.py"],
   ["3. Sinh RTL", "Gọi mô hình 14B/7B qua llama-server hoặc vLLM", "agent/model_flow.py, agent/local_api.py"],
   ["4. Kiểm tra tĩnh", "Linter Verilog-2001, chặn latch, chuẩn hóa cú pháp", "agent/verilog_linter.py, agent/simulator.py"],
   ["5. Mô phỏng/sửa lỗi", "So sánh output với Oracle, phản hồi lỗi vào prompt sửa", "agent/model_flow.py, knowledge_base/reflection_db.json"],
   ["6. Tổng hợp", "Đo LE/FF/Pin, xuất BSF/BDF/VWF, TimeQuest STA", "agent/synthesis_profiler.py, agent/bdf_generator.py, agent/vwf_generator.py"],
   ["7. Flywheel", "Thu mẫu đạt và cặp lỗi-sửa nạp lại VerilogDB", "agent/flywheel.py, knowledge_base/hardware_db.json"]],
  [2.8, 7.2, 6.0], "Các giai đoạn xử lý và tệp hiện thực tương ứng",
  aligns=[L, L, L])

H("2.2. Điều phối quy trình bằng Camunda 8", 2)
P("Repo chứa một tệp BPMN duy nhất, camunda_web/spec2rtl_process.bpmn, với process id "
  "spec2rtl_process và tên 'Spec2RTL Prompt to Verilog & Diagram'. Tệp được Camunda Modeler 5.54.0 "
  "xuất cho nền tảng phiên bản 8.4.0. Quy trình bắt đầu bằng sự kiện Prompt Submitted, đi qua năm "
  "service task, hai gateway quyết định và hai sự kiện kết thúc. Hình 2.2 biểu diễn luồng này kèm "
  "điều kiện chuyển như trong tệp BPMN.")

F("fig_bpmn.png", "Quy trình BPMN spec2rtl_process với các worker và vòng retry tối đa ba lần", 13.8)

P("Mỗi service task có một zeebe task type do worker.py đăng ký. Bảng 2.2 liệt kê năm task, tên "
  "task type và hàm xử lý tương ứng theo mã nguồn. Các tên này là định danh chính xác trong tệp "
  "BPMN và trong worker, không phải tên diễn giải lại.")

T(["Service task trong BPMN", "Zeebe task type", "Hàm xử lý trong worker.py"],
  [["Analyze Spec & Domain Guard", "spec-analyzer", "handle_spec_analyzer"],
   ["RAG + Generate Verilog & TB", "verilog-generator", "handle_verilog_generator"],
   ["AST Linter & EDA Simulation", "eda-verifier", "handle_eda_verifier"],
   ["Reflection Loop Auto-Repair", "reflection-repair", "handle_reflection_repair"],
   ["Generate Logic SVG, FSM & BDF", "diagram-generator", "handle_diagram_generator"]],
  [6.0, 4.0, 6.0], "Ánh xạ giữa service task BPMN và worker xử lý",
  aligns=[L, L, L])

P("Gateway Domain Guard kiểm tra biến rejected; nếu đúng, quy trình đi tới EndEvent_Rejected. "
  "Gateway SimResult dùng điều kiện 'passed = false and retry_count < 3' để quay lại bước sửa lỗi. "
  "Khi chạy chế độ embedded - dùng khi không có pyzeebe hoặc không bật Docker - hàm "
  "run_embedded_workflow() trong worker.py lặp lại đúng năm bước và dùng vòng while với điều kiện "
  "passed hoặc retry_count >= 3. Biến process được app.py khởi tạo gồm job_id, prompt, rejected, "
  "passed và retry_count.")
P("Thông tin nhạy cảm được xử lý qua cơ chế bộ nhớ tạm _TRANSIENT_SECRETS với hai hàm "
  "set_transient_job_config và pop_transient_job_config; mã ghi chú rõ ràng rằng dữ liệu này không "
  "ghi ra đĩa hay Elasticsearch. Đây là điểm đáng chú ý khi đánh giá rủi ro bảo mật ở Chương 5.")

H("2.3. Luồng suy luận vLLM và cơ chế dự phòng backend", 2)
P("Hàm resolve_backend() trong camunda_web/worker.py chọn backend theo thứ tự ưu tiên: máy chủ "
  "GPU vLLM từ xa, mô hình GGUF cục bộ, cuối cùng là cloud API. Hình 2.3 tóm tắt ba nhánh và các "
  "thông số đặc trưng. Việc ưu tiên vLLM giúp giữ toàn bộ dữ liệu thiết kế trên máy chủ Lab, trong "
  "khi hai nhánh còn lại đóng vai trò dự phòng khi không có GPU hoặc không có mạng nội bộ.")

F("fig_backend.png", "Cơ chế phân giải backend suy luận và ba nhánh triển khai", 13.8)

P("Máy chủ vLLM được khởi chạy bằng lab_training/serve_lab_vllm.sh với mô hình nền "
  "Qwen/Qwen2.5-Coder-14B-Instruct, cổng mặc định 18080, dtype bfloat16, max-model-len 6144 "
  "và prefix caching. Hai adapter LoRA được đăng ký với tên rtl và repair, cho phép cùng một máy "
  "chủ phục vụ cả sinh RTL lẫn sửa lỗi mà không cần tải lại mô hình. scripts serve_lab_api.py cung "
  "cấp một máy chủ thay thế dùng thư viện chuẩn Python, mặc định cổng 8080 và bổ sung endpoint "
  "GET /health cùng /v1/models.")
P("Bảng 2.3 liệt kê các nhà cung cấp cloud được mã hóa trong worker.py cùng endpoint và tên mô hình "
  "mặc định. Đây là cấu hình có thật trong repo; người dùng có thể chọn trên giao diện hoặc đặt "
  "biến môi trường tương ứng.")

T(["Provider", "Base URL", "Mô hình mặc định", "Biến API key"],
  [["gemini", "https://generativelanguage.googleapis.com/v1beta/openai", "gemini-3.5-flash-lite", "GEMINI_API_KEY / GOOGLE_API_KEY"],
   ["groq", "https://api.groq.com/openai/v1", "llama-3.3-70b-versatile", "GROQ_API_KEY"],
   ["openrouter", "https://openrouter.ai/api/v1", "qwen/qwen-2.5-coder-32b-instruct:free", "OPENROUTER_API_KEY"],
   ["deepseek", "https://api.deepseek.com/v1", "deepseek-chat", "DEEPSEEK_API_KEY"],
   ["openai", "https://api.openai.com/v1", "gpt-4o-mini", "OPENAI_API_KEY"],
   ["custom", "Do người dùng nhập (api_base_url)", "gpt-4o-mini", "LLM_API_KEY / OPENAI_API_KEY"]],
  [2.0, 6.2, 4.4, 3.4], "Các nhà cung cấp cloud API được cấu hình trong worker.py",
  aligns=[L, L, L, L], size=9.5)

P("Tham số sinh được điều chỉnh theo mục đích. Bảng 2.4 ghi các giá trị trích từ worker.py và "
  "agent/local_api.py. Đáng chú ý, tham số nhiệt độ bằng 0 được dùng cho bước lập hợp đồng và sinh "
  "RTL ban đầu nhằm tính lặp; ở vòng sửa lỗi, nhiệt độ tăng dần lên 0,25 rồi 0,45 để đa dạng hóa "
  "đề xuất sửa.")

T(["Tình huống", "temperature", "max_tokens", "Ghi chú"],
  [["Lập contract / sinh RTL ban đầu", "0,0", "1400 (JSON) / 3072 (RTL)", "Bắt buộc định dạng JSON khi lập contract"],
   ["Sửa lỗi lần 1", "0,25", "3072", "adapter_scale = 0,5"],
   ["Sửa lỗi lần 2 và 3", "0,45", "3072", "adapter_scale = 0,0"],
   ["Máy chủ vLLM qua serve_lab_api.py", "0,0 hoặc do client", "2048 (mặc định)", "top_p = 0,92; repeat_penalty khi > 1"],
   ["Benchmark Best-of-N", "0,55 (n - 1 mẫu)", "900", "So sánh với greedy temperature = 0"]],
  [5.2, 2.6, 3.8, 4.4], "Tham số suy luận theo từng tình huống",
  aligns=[L, CT, L, L], size=10)

P("Đoạn mã dưới đây là cấu trúc payload được worker.py gửi tới endpoint tương thích OpenAI. Việc "
  "đưa hệ prompt riêng và kiểm soát lora giúp tách bạch vai trò của từng adapter mà vẫn dùng chung "
  "một giao thức.")

CODE(["payload = {",
      "    \"model\": chosen_model,",
      "    \"messages\": [",
      "        {\"role\": \"system\", \"content\": instructions},",
      "        {\"role\": \"user\", \"content\": prompt},",
      "    ],",
      "    \"temperature\": float(temperature),",
      "    \"max_tokens\": 1400 if json_output else 3072,",
      "}",
      "if temperature > 0:",
      "    payload[\"repeat_penalty\"] = 1.08",
      "if json_output:",
      "    payload[\"response_format\"] = {\"type\": \"json_object\"}"])

P("Xử lý lỗi được cài đặt khá chi tiết: timeout 420 giây cho vLLM từ xa, 600 giây cho GGUF cục bộ "
  "và 180 giây cho cloud API; HTTPError được đọc 800 byte đầu của thân phản hồi để tạo thông báo "
  "có ngữ cảnh; finish_reason = length sinh lỗi OutputLimitError. Riêng cloud API có cơ chế gửi lại "
  "khi gặp HTTP 400 do tham số response_format không được hỗ trợ.")

H("2.4. Giao diện người dùng web", 2)
P("Giao diện là một tệp HTML đơn camunda_web/static/index.html gồm 1.181 dòng, được phục vụ bởi "
  "FastAPI qua route GET /. Đây là điểm cần nhấn mạnh vì repo không chứa dự án React, Next.js hay "
  "bất kỳ tệp .tsx nào. Giao diện dùng Tailwind CDN, Mermaid 11 và highlight.js 11.9.0; dạng sóng "
  "được vẽ bằng SVG thuần trong JavaScript. Hình 2.4 là ảnh chụp trạng thái ban đầu khi mở giao "
  "diện, với các nhãn tiếng Việt nhìn thấy trực tiếp trong mã HTML.")

F("ui_default.png", "Giao diện Spec2RTL 14B x Camunda 8 ở trạng thái ban đầu (chụp từ index.html)", 13.8)

P("Phần đầu trang gồm biểu trưng VJU, tiêu đề 'Spec2RTL 14B x Camunda 8', hai badge trạng thái "
  "'Đang kiểm tra BPMN...' và 'Đang kiểm tra AI...', cùng nút 'TẢI YÊU CẦU'. Khu vực nhập liệu có "
  "nhãn 'Đặc tả mạch số (Prompt tiếng Việt / tiếng Anh)' và sáu nút preset: counter 4-bit, "
  "ALU 4-bit (8-op), Đèn giao thông (FSM), Máy bán nước (FSM), FIFO 8x8 và BCD → Excess-3. Combobox "
  "'AI Backend' có bốn lựa chọn từ tự động đến local offline GGUF, với URL mặc định "
  "http://127.0.0.1:18080.")
P("Thanh tiến trình 'BPMN Pipeline Progress' hiển thị năm bước ứng với năm service task đã nêu ở "
  "Bảng 2.2. Kết quả được chia thành hai cột: cột trái là các tab 'Sơ đồ logic (SVG)', 'Sơ đồ khối', "
  "'Sơ đồ FSM' và 'Waveform'; cột phải là các tab 'Verilog RTL', 'TestBench', 'Log Mô Phỏng' kèm "
  "badge PASS/FAIL và thông số LE, FF, Pins. Các nút tải về gồm .v, .svg, .bdf, .vcd và Tải toàn bộ "
  "(.zip).")
P("Bảng 2.5 liệt kê các endpoint do app.py định nghĩa. Đây là toàn bộ bề mặt API mà giao diện có thể "
  "sử dụng; repo có thêm một số endpoint khác trong serve_lab_api.py phục vụ riêng máy chủ Lab.")

T(["Method", "Endpoint", "Chức năng chính"],
  [["GET", "/", "Trả về index.html với Cache-Control: no-store"],
   ["GET", "/api/health", "Trạng thái engine, vLLM, GGUF, cloud và công cụ EDA"],
   ["GET", "/api/jobs", "Danh sách các job gần đây"],
   ["POST", "/api/upload-spec", "Đọc tệp .pdf, .docx hoặc text, giới hạn 10 MB"],
   ["POST", "/api/generate", "Tạo job và chạy quy trình Camunda hoặc embedded"],
   ["GET", "/api/status/{job_id}", "Tiến độ và artifact của từng bước"],
   ["GET", "/api/download/{job_id}/{kind}", "Tải verilog, testbench, svg, bdf, vcd hoặc zip"]],
  [2.0, 6.0, 8.0], "Các endpoint HTTP của ứng dụng FastAPI",
  aligns=[CT, L, L], size=10)

H("2.5. Đầu ra và tích hợp công cụ EDA", 2)
P("Sau khi mô phỏng đạt, hệ thống gọi export_quartus() để tạo dự án trong thư mục "
  "model_runs/design-.../quartus. Thư mục quartus/ trong repo chỉ có .gitkeep vì các tệp dự án "
  "được sinh lúc chạy. Sơ đồ logic được tạo bằng yosys và netlistsvg với chuỗi lệnh "
  "read_verilog; hierarchy; proc; opt; fsm; opt; memory; opt; techmap; abc -g AND,OR,XOR,NAND,NOR,XNOR; "
  "write_json, giới hạn tối đa 200 gate cell. PortAuditor đối soát tính nhất quán giữa đặc tả, "
  "RTL, biểu tượng BSF và sơ đồ BDF.")
P("Như vậy, thiết kế luận lý số không dừng ở việc sinh văn bản Verilog. Mỗi đầu ra trung gian đều "
  "có một bước kiểm chứng tương ứng, và các tệp đầu cuối được liên kết với nhau bằng tên module "
  "và danh sách cổng. Đây là nội dung được phân tích sâu hơn ở Chương 3.")

# ============================================================ CHUONG 3
pagebreak(doc)
C.set_chapter(3)
H("Chương 3. Phân tích luận lý số và mô hình Verilog", 1)
H("3.1. Mạch tổ hợp và mạch tuần tự trong hệ thống", 2)
P("VerilogDB-AI sinh mã theo chuẩn IEEE 1364-2001, tức Verilog-2001, để đảm bảo tương thích với "
  "Altera Quartus II 13.0sp1. Trong mô hình luận lý số, hai họ mạch được phân biệt bằng sự phụ thuộc "
  "vào thời gian: mạch tổ hợp có output chỉ phụ thuộc vào input hiện tại, trong khi mạch tuần tự có "
  "output phụ thuộc cả vào trạng thái đã lưu tại các cạnh xung nhịp. Hệ thống xử lý hai họ này bằng "
  "hai chiến lược lập Oracle khác nhau, được phản ánh trong agent/design_contract.py.")
P("Với mạch tổ hợp, contract được biểu diễn bằng các vector đầu vào và giá trị đầu ra tương ứng, "
  "sau đó so sánh trực tiếp sau một khoảng lan truyền mô phỏng. Với mạch tuần tự, contract mô tả "
  "chuỗi giá trị theo từng chu kỳ; mỗi chu kỳ gồm giá trị đặt tại cạnh dương của clk và giá trị "
  "quan sát được. Cách tiếp cận này tránh sai lầm thường gặp là chỉ kiểm tra output ở thời điểm cuối "
  "mô phỏng mà bỏ qua hành vi trung gian.")

H("3.2. Tín hiệu, xung nhịp và reset", 2)
P("Ba module RTL mẫu nằm trong thư mục src/ minh họa đủ ba dạng: một mạch tuần tự có FSM, một mạch "
  "tuần tự không FSM và một mạch tổ hợp. Bảng 3.1 liệt kê cổng và bản chất của từng module theo "
  "đúng khai báo trong tệp .v.")

T(["Module", "Loại mạch", "Cổng chính", "Đặc điểm luận lý"],
  [["uart_tx_8bit", "Tuần tự, FSM 4 trạng thái", "clk, rst, tx_data[7:0], tx_start, tx_serial, tx_busy", "Reset bất đồng bộ; khung 8-N-1; bit_idx đánh số bit dữ liệu"],
   ["button_debouncer", "Tuần tự, không FSM", "clk, rst, btn_in, btn_clean, btn_pressed_pulse", "Đảo trạng thái đầu ra; tệp mẫu hiện không dùng btn_in"],
   ["bcd_to_7seg_anode", "Tổ hợp", "bcd[3:0], seg[6:0]", "always @(*); seg = 1'b1 << bcd (giải mã one-hot)"]],
  [3.2, 3.4, 5.4, 4.0], "Ba module RTL mẫu trong thư mục src/",
  aligns=[L, L, L, L], size=9.8)

P("Trong uart_tx_8bit, tín hiệu rst có ưu tiên cao nhất vì nằm trong nhạy cảm của always @(posedge "
  "clk or posedge rst). Khi rst = 1, mạch đưa state về S_IDLE, tx_serial về 1, tx_busy về 0 và xóa "
  "bộ đệm. Đoạn mã dưới đây trích nguyên văn phần khai báo trạng thái và thân case của module này.")

CODE(["localparam S_IDLE  = 2'b00;",
      "localparam S_START = 2'b01;",
      "localparam S_DATA  = 2'b10;",
      "localparam S_STOP  = 2'b11;",
      "",
      "reg [1:0] state;",
      "reg [2:0] bit_idx;",
      "reg [7:0] data_buf;",
      "",
      "always @(posedge clk or posedge rst) begin",
      "    if (rst) begin",
      "        state     <= S_IDLE; tx_serial <= 1'b1;",
      "        tx_busy   <= 1'b0;   bit_idx   <= 3'd0;",
      "        data_buf  <= 8'd0;",
      "    end else begin",
      "        case (state)",
      "            S_IDLE:  if (tx_start) begin",
      "                         data_buf <= tx_data; state <= S_START;",
      "                         tx_busy  <= 1'b1;",
      "                     end",
      "            S_START: begin tx_serial <= 1'b0; state <= S_DATA; end",
      "            S_DATA:  begin tx_serial <= data_buf[bit_idx]; ... end",
      "            S_STOP:  begin tx_serial <= 1'b1; state <= S_IDLE; end",
      "            default: state <= S_IDLE;",
      "        endcase",
      "    end",
      "end"])

P("Cần lưu ý một điểm minh họa cho tầm quan trọng của kiểm chứng chức năng: tệp src/button_debouncer.v "
  "trong repo có câu lệnh đảo trạng thái nhưng không tham chiếu tới btn_in. Tài liệu "
  "docs/Kich_Ban_Slide_Bao_Cao.md đã dùng chính ca này để chỉ ra rằng một testbench chỉ kiểm tra "
  "tín hiệu không có giá trị X/Z có thể báo PASS 100% giả tạo. Đây là lý do hệ thống bổ sung cơ chế "
  "contract vector và smoke vectors dự phòng.")

H("3.3. Máy trạng thái hữu hạn máy bán nước 15k", 2)
P("Mẫu FSM được dùng xuyên suốt repo có mã định danh vdb_core_vending_15k trong "
  "knowledge_base/hardware_db.json, với module_name là vending_machine_15k và category là Control / "
  "FSM. Đây là thiết kế golden được RAG truy xuất và cũng là đối tượng của các kiểm thử trong "
  "agent/test_camunda_web.py và agent/test_scenario_suite.py. Hình 3.1 vẽ lại các cạnh chuyển "
  "trạng thái theo đúng mô tả trong các tệp đó.")

F("fig_fsm.png", "Sơ đồ trạng thái của máy bán nước 15k với ba trạng thái S0, S5 và S10", 13.4)

P("Bảng 3.2 trình bày bảng chuyển trạng thái tương ứng. Mệnh giá coin 2'b01 tương ứng 5k và 2'b10 "
  "tương ứng 10k; tổng số tiền vượt giá 15k thì xuất change = 1. Reset đồng bộ rst = 1 đưa mạch về "
  "S0 và xóa hai đầu ra dispense, change.")

T(["Trạng thái hiện tại", "Điều kiện coin", "Trạng thái kế", "dispense", "change"],
  [["S0 (0k)", "2'b01 (5k)", "S5", "0", "0"],
   ["S0 (0k)", "2'b10 (10k)", "S10", "0", "0"],
   ["S5 (5k)", "2'b01 (5k)", "S10", "0", "0"],
   ["S5 (5k)", "2'b10 (10k)", "S0", "1", "0"],
   ["S10 (10k)", "2'b01 (5k)", "S0", "1", "0"],
   ["S10 (10k)", "2'b10 (10k)", "S0", "1", "1"]],
  [3.4, 3.4, 3.0, 3.1, 3.1], "Bảng chuyển trạng thái của FSM máy bán nước 15k",
  aligns=[L, L, CT, CT, CT])

P("Điều đáng chú ý là agent/design_contract.py có nhánh 'Vending Machine FSM pattern' tự động trích "
  "mệnh giá và giá bán từ prompt, rồi dựng lại các ca kiểm thử và sinh behavior dạng localparam + reg "
  "state + case (state). Nhờ đó, cùng một mẫu có thể đáp ứng cả biến thể giá 25k và biến thể bỏ cổng "
  "change, như các kiểm thử trong agent/test_scenario_suite.py đã thể hiện.")

H("3.4. Oracle và kiểm chứng từng chu kỳ", 2)
P("Oracle trong hệ thống là một mô hình tham chiếu viết bằng Python, được lập trước khi sinh RTL. "
  "Hàm reconcile_sequential_oracle() trong agent/design_contract.py tạo ra các vector mô tả giá "
  "trị input/output theo từng chu kỳ; ngoài ra còn có smoke vectors dự phòng chống treo và chống "
  "bit X/Z cho mạch chu kỳ dài. Hình 3.2 tóm tắt vòng kiểm chứng kép giữa contract và RTL.")

F("fig_verification.png", "Vòng kiểm chứng kép giữa contract, Oracle, mô phỏng EDA và sửa lỗi", 13.8)

P("Khi mô phỏng thất bại, log được cắt bớt rồi đưa ngược vào prompt sửa. Hai mẫu prompt trích từ "
  "worker.py được thể hiện dưới đây; chúng cho thấy hệ thống không chỉ yêu cầu 'sửa lại' mà còn "
  "đưa cả mã hiện tại và đoạn log liên quan để mô hình có đủ ngữ cảnh.")

CODE(['"...\\nPrevious attempt failed with:\\n" + sim_log[-1500:] + diagnosis',
      '+ "\\nRewrite the complete Verilog-2001 module cleanly from scratch ..."',
      '',
      '"\\nRepair this RTL:\\n" + cur_rtl[:12000]',
      '+ "\\nVerification feedback:\\n" + sim_log[-3000:] + ...',
      '+ "\\nReturn the complete corrected Verilog-2001 module."'])

H("3.5. Mô phỏng và tổng hợp", 2)
P("Luồng mô phỏng được hiện thực trong agent/model_flow.py và agent/simulator.py. Lệnh Icarus được "
  "gọi với cờ -g2005 để khớp chuẩn Verilog-2001; nếu Icarus không có, hệ thống chuyển sang ModelSim "
  "với vlog và vsim. Các testbench mẫu dùng watchdog 100 micro giây và in thông báo "
  "[HARNESS WATCHDOG TIMEOUT] nếu mô phỏng vượt quá giới hạn an toàn.")

CODE(["iverilog -g2005 -s <ten_testbench> -o sim.vvp <rtl.v> <tb.v>",
      "vvp sim.vvp",
      "",
      "# Nguon thay the (ModelSim)",
      "vlog <rtl.v> <tb.v>",
      'vsim -c work.<ten_testbench> -do "run -all; quit -f"'])

P("Sau mô phỏng, kết quả VCD được dùng để sinh Waveform.vwf và sơ đồ BDF. agent/port_auditor.py "
  "đối chiếu danh sách cổng giữa spec, RTL, BSF và BDF nhằm ngăn trường hợp chân bị treo - chính là "
  "lỗi phantom pin đã được nêu trong slide của repo. agent/synthesis_profiler.py trích số LE, FF và "
  "Pin từ bản summary của quartus_map để phục vụ đánh giá PPA.")

# ============================================================ CHUONG 4
pagebreak(doc)
C.set_chapter(4)
H("Chương 4. Cài đặt, vận hành, nhật ký lỗi và ảnh chụp giao diện thực tế", 1)
H("4.1. Yêu cầu môi trường", 2)
P("README.md và camunda_web/start_web.ps1 nêu rõ các thành phần cần có. Bảng 4.1 gom các yêu cầu "
  "này thành bảng kiểm tra trước khi vận hành. Các đường dẫn trong bảng được giữ nguyên như trong "
  "repo để tránh sai lệch khi đối chiếu.")

T(["Thành phần", "Yêu cầu ghi trong repo", "Ghi chú"],
  [["Python", "3.10 trở lên", "Suy luận dùng thư viện chuẩn; huấn luyện cần requirements.txt"],
   ["Icarus Verilog", "iverilog, vvp trong PATH hoặc ../.eda-tools/mingw64/bin", "Dùng cờ -g2005"],
   ["ModelSim (tuỳ chọn)", "vlog.exe, vsim.exe", "Phương án thay thế khi không có Icarus"],
   ["Quartus II", "13.0sp1; Cyclone II EP2C35F672C6", "Đường dẫn mẫu D:/altera/*/quartus/bin64/quartus_map.exe"],
   ["Mô hình GGUF", "D:\\verilogDB\\models\\ hoặc %LOCALAPPDATA%\\TKLLS\\models\\", "Qwen2.5-Coder-14B hoặc 7B Q4_K_M"],
   ["Máy chủ suy luận", "llama-server.exe hoặc vLLM (serve_lab_vllm.sh)", "Cổng 18080 cho vLLM Lab"],
   ["Camunda", "Docker compose: Zeebe 26500, Operate 8080, Elasticsearch 9200", "Có chế độ embedded nếu thiếu pyzeebe"]],
  [3.2, 7.4, 5.4], "Bảng kiểm tra môi trường trước khi vận hành",
  aligns=[L, L, L], size=9.8)

H("4.2. Cài đặt và khởi chạy", 2)
P("Quy trình ngắn nhất gồm ba việc: cài gói Python, khởi động dịch vụ web và chọn backend. Các "
  "lệnh dưới đây được trích từ README.md, camunda_web/start_web.sh và lab_training/README_LAB.md.")

CODE(["pip install -r requirements.txt",
      "",
      "# Khoi dong giao dien web (port 8000)",
      "cd camunda_web",
      "python app.py",
      "",
      "# Hoac dung script co san",
      ".\\start_web.bat        # Windows",
      "./start_web.sh         # Linux",
      "",
      "# May chu vLLM Lab (port 18080, model 14B + LoRA rtl/repair)",
      "bash lab_training/serve_lab_vllm.sh",
      "",
      "# CLI khong dung giao dien",
      'python agent/run_spec2rtl.py design --mode qwen-rag \\',
      '  --prompt "Tao module dem_len_xuong_4bit tai canh len clk 50 MHz, ..."'])

P("Khi dùng CLI, ba tùy chọn hữu ích là --plan-only để dừng sau khi lập contract, "
  "--tb <file.v> --tb-top <ten_tb> để dùng testbench độc lập và --project-only để chỉ xuất dự án "
  "Quartus sau khi mô phỏng đạt. Giao diện web cho phép tải tệp đặc tả .pdf hoặc .docx, với giới hạn "
  "10 MB và chiều dài prompt tối đa 15.000 ký tự.")

H("4.3. Thao tác trên giao diện", 2)
P("Trình tự thao tác quan sát được từ index.html gồm: nhập hoặc chọn một preset, chọn AI Backend, "
  "nếu cần thì mở drawer Custom Testbench để tải tệp .v, sau đó bấm RUN. Thanh tiến trình chuyển "
  "qua năm bước và vùng kết quả cập nhật RTL, testbench và log. Hình 4.1 ghi lại trạng thái sau khi "
  "chọn preset 'Máy bán nước (FSM)'; prompt đã được điền sẵn 474 ký tự, còn vùng kết quả vẫn trống "
  "vì ảnh được chụp ở chế độ render tĩnh, không có backend chạy kèm.")

F("ui_vending.png", "Giao diện sau khi chọn preset máy bán nước FSM (ảnh chụp thực tế từ index.html)", 13.8)

P("Các nhãn trạng thái và cảnh báo trong giao diện đều có nguồn trong mã: 'Domain Guard từ chối (...)' "
  "khi đặc tả ngoài phạm vi, 'Lỗi thực thi: ...' khi có ngoại lệ, 'Cảnh báo kiểm thử: ...' khi "
  "dùng smoke vectors. Với mạch không có case(state), giao diện hiển thị 'Mạch này không sử dụng "
  "cấu trúc FSM (case state).' Đây là các chuỗi đối chiếu trực tiếp được với mã nguồn.")

H("4.4. Nhật ký lỗi và thông báo hệ thống", 2)
P("Repo không lưu tệp log runtime; các thông báo lỗi nằm rải rác trong source và tài liệu. Bảng 4.2 "
  "liệt kê các chuỗi lỗi có thật kèm tệp chứa chúng. Việc gom các thông báo này giúp người vận hành "
  "biết nguyên nhân và bước xử lý tương ứng khi giao diện báo lỗi.")

T(["Thông báo trong mã", "Nguồn", "Ngữ cảnh"],
  [["Không kết nối được GPU server ...", "camunda_web/worker.py", "URLError khi thăm dò vLLM"],
   ["Thiếu Cloud API Key. Hãy nhập API Key ...", "camunda_web/worker.py", "Không có backend nào khả dụng"],
   ["llama-server chưa sẵn được sau 240 giây.", "camunda_web/worker.py", "Khởi tạo GGUF cục bộ quá thời hạn"],
   ["File rỗng, không có nội dung. / File quá lớn (tối đa 10 MB).", "camunda_web/app.py", "Upload đặc tả"],
   ["Camunda Zeebe chưa sẵn sàng trên localhost:26500 ...", "camunda_web/app.py", "Chuyển sang Embedded BPMN"],
   ["Yosys not found on PATH. / netlistsvg not found on PATH.", "camunda_web/diagram_gen.py", "Sinh sơ đồ logic"],
   ["[HARNESS WATCHDOG TIMEOUT] Simulation exceeded safety limit (100 us)!", "sim/tb_*.v", "Mô phỏng vượt ngưỡng an toàn"],
   ["[LOI] Khong the cap nhat chi muc Semantic RAG!", "CapNhatTriThuc.cmd", "Cập nhật kho tri thức"]],
  [7.0, 4.0, 5.0], "Các thông báo lỗi có trong repo và vị trí tương ứng",
  aligns=[L, L, L], size=9.5)

P("Trên máy thực hiện báo cáo, khi chạy bộ unittest đã xuất hiện lỗi "
  "'Expected iverilog on machine' với từ điển công cụ cho thấy yosys, iverilog, vvp và netlistsvg "
  "đều là None; đây là lỗi thiếu công cụ EDA chứ không phải lỗi thuật toán. Đây cũng là minh chứng "
  "cụ thể cho khuyến nghị kiểm tra môi trường ở Bảng 4.1 trước khi vận hành.")

H("4.5. Ghi chú về ảnh chụp và phạm vi quan sát", 2)
P("Hai ảnh chụp trong báo cáo được lấy bằng cách mở trực tiếp tệp index.html từ repo qua một máy "
  "chủ HTTP cục bộ, ở độ phân giải gốc 1200 pixel chiều ngang. Ảnh phản ánh đúng bố cục, nhãn và "
  "trạng thái ban đầu của giao diện; không có job thật nào được chạy vì máy báo cáo không có GPU "
  "Lab, không có model GGUF và không có cổng vLLM 18080. Báo cáo vì thế không trình bày kết quả "
  "mô phỏng giả định từ giao diện.")

# ============================================================ CHUONG 5
pagebreak(doc)
C.set_chapter(5)
H("Chương 5. Kiểm thử, đánh giá hiệu năng, hạn chế và rủi ro", 1)
H("5.1. Phương pháp đánh giá", 2)
P("Đánh giá được chia làm hai lớp. Lớp thứ nhất là tập hợp số liệu đã được tác giả hệ thống ghi "
  "trong README.md, metrics.json, dataset_summary.json và các báo cáo chuyên sâu trong reports/. "
  "Lớp thứ hai là số liệu báo cáo tự đo trên bản clone: đếm tệp, đếm dòng và chạy bộ kiểm thử đơn "
  "vị bằng lệnh python -m unittest discover -s agent -p \"test_*.py\". Việc tách hai lớp này giúp "
  "người đọc phân biệt giữa kết quả công bố và kết quả kiểm chứng độc lập.")
P("Cần nhấn mạnh rằng báo cáo không tự chạy lại benchmark 14B trên GPU vì repo không lưu các tệp "
  "kết quả đó; các script lab_training/06_bench_speed_accuracy.py và 07_bench_vllm_bestofn.py chỉ "
  "ghi kết quả ra ~/vlgdb/outputs/ khi được chạy. Do đó mọi con số hiệu năng trong phần tiếp theo "
  "đều được gắn nguồn rõ ràng.")

H("5.2. Kết quả ghi trong kho repo", 2)
P("Bảng 5.1 trích các hàng kết quả trong mục 'Kết Quả Kiểm Nghiệm Thực Tế' của README.md. Đây là "
  "giá trị do tác giả hệ thống công bố, không phải kết quả tự đo của báo cáo.")

T(["Hạng mục", "Giá trị ghi trong README.md"],
  [["14B, 76 mạch giữ riêng", "Compile/Lint/CleanFmt 100% (76/76); FuncPass@1 55,38% (36/65) lên 78,46% (51/65); OverallPass 80,26%"],
   ["14B, 10 mạch Cấp 1-3", "Pass@1 6/10 (60%); Pass@3 vòng kín 8/10 (80%); 13,2 giây mỗi mạch, 22,56 tok/s"],
   ["7B, tập tham số giữ riêng", "Độ chính xác token 99,50%; NLL 0,618 xuống 0,039; 7.753 token, 2.662 ứng viên"],
   ["7B, tập Teacher giữ riêng", "95,68%; NLL 0,237 xuống 0,174; 4.170 token, 25 mạch"],
   ["Sinh mạch lần đầu, 6 đề", "Base 2/6 (33,3%); Adapter LoRA + RAG 5/6 (83,3%)"],
   ["Bộ test hồi quy", "53/53 unit tests PASS (theo README.md)"],
   ["Quartus dem_bit1_8bit", "PASS lượt 1; 12 LEs, 0 FFs, 12 Pins"],
   ["Quartus máy bán nước / uart", "PASS end-to-end ở 50 MHz, xuất .qpf, .bsf, .bdf, .vwf"]],
  [4.6, 11.4], "Kết quả kiểm nghiệm được ghi trong README.md (nhánh 14b-vllm-camunda)",
  aligns=[L, L], size=9.8)

P("Ngoài bảng trên, training/artifacts/metrics.json lưu các giá trị đo được khi huấn luyện 7B: "
  "candidate_accuracy tăng từ 0,8078 lên 0,9950 và conditional_nll giảm từ 0,6182 xuống 0,0394; "
  "trên tập Teacher, độ chính xác tăng từ 0,9307 lên 0,9568. knowledge_base/verilogdb_stats.json "
  "ghi total_verified_entries = 3.708, trong đó 1.691 thiết kế tuần tự và 2.015 thiết kế tổ hợp.")

H("5.3. Kết quả tự đo trên bản clone", 2)
P("Bảng 5.2 là các giá trị báo cáo trực tiếp đo được. Đây là lớp dữ liệu có thể tái lập bằng các "
  "lệnh trong Phụ lục A.")

T(["Hạng mục đo", "Giá trị tự đo", "Cách đo"],
  [["Commit nguồn", "6f754165f2e259d3edb8da9af6d7369784f178cc", "git log -1 trên nhánh 14b-vllm-camunda"],
   ["Tổng số tệp", "162 (không tính .git)", "Duyệt cây thư mục bằng os.walk"],
   ["Số tệp Python / Verilog", "50 / 10", "Đếm theo phần mở rộng"],
   ["Số dòng Python / Verilog", "23.881 / 677", "Đếm dòng từng tệp"],
   ["Số tệp Markdown / HTML", "27 / 1.181 dòng HTML", "Đếm theo phần mở rộng và số dòng"],
   ["Kết quả unittest", "Ran 76 tests in 39,926s; failures=1, skipped=2", "python -m unittest discover -s agent"],
   ["Lỗi đơn vị gặp phải", "test_setup_eda_path_discovers_iverilog", "Thiếu iverilog/vvp trên máy báo cáo"]],
  [4.6, 6.4, 5.0], "Kết quả báo cáo tự đo trực tiếp từ repo nguồn",
  aligns=[L, L, L], size=9.8)

P("Bảy mươi ba test chạy thành công trong tổng số 76 test được phát hiện; một test thất bại do "
  "môi trường và hai test bị bỏ qua. Con số 76 định nghĩa test này lớn hơn con số 53 được ghi trong "
  "README.md, một điểm sẽ được phân tích ở Bảng 5.3.")

H("5.4. Biểu diễn so sánh", 2)
P("Hình 5.1 ghép ba bộ tỉ lệ từ README.md để thấy xu hướng chung: sau khi áp dụng RAG, adapter và "
  "vòng kiểm chứng kín, tỉ lệ đạt tăng ở cả ba nhóm đánh giá. Các con số được ghi trực tiếp trên "
  "cột để người đọc đối chiếu với Bảng 5.1.")

F("fig_perf1.png", "So sánh tỉ lệ đạt trước và sau khi áp dụng RAG, adapter hoặc vòng lặp kín", 13.4)

P("Hình 5.2 thể hiện kết quả huấn luyện mô hình 7B lấy từ metrics.json. Giá trị 'trước' được tính "
  "từ candidate_accuracy và distilled_val candidate accuracy trong tệp JSON; đây là phép chuyển "
  "tỷ lệ sang phần trăm, không phải số liệu mới.")

F("fig_perf2.png", "Độ chính xác token trước và sau tinh chỉnh (nguồn training/artifacts/metrics.json)", 13.4)

H("5.5. Mâu thuẫn số liệu và mức độ tin cậy", 2)
P("Khi đối chiếu các tệp trong cùng một repo, tồn tại một số nhóm số liệu không đồng nhất. Bảng 5.3 "
  "liệt kê các trường hợp rõ ràng nhất. Báo cáo không hiệu chỉnh các giá trị này mà ghi nhận chúng "
  "như một hạn chế về tính nhất quán của tài liệu.")

T(["Nội dung", "Nguồn 1", "Nguồn 2", "Nhận xét"],
  [["Số unit test", "53/53 PASS (README.md)", "76 test, 1 fail, 2 skip (tự đo)", "README có thể cũ hơn mã nguồn"],
   ["Quy mô tập 7B", "3.651 thiết kế (README.md)", "408 train / 113 test (metrics.json)", "Khác định nghĩa tập đếm"],
   ["Số mẫu RAG", "3.711 thiết kế (README.md)", "3.708 (verilogdb_stats.json); 539 (reports/00)", "Ba nguồn ba giá trị"],
   ["Vòng sửa lỗi", "86,4% (reports/06)", "92,0% vòng 1 (reports/00)", "Cùng chủ đề nhưng khác phạm vi"],
   ["Số mẫu Repair SFT", "130 (README.md)", "21 (dataset_summary.json)", "Có thể là các giai đoạn khác nhau"],
   ["Số cặp ORPO", "109 cặp (README.md)", "1.200 prompts (dataset_summary.json)", "Đơn vị prompts và pairs khác nhau"],
   ["Cổng vLLM", "18080 (serve_lab_vllm.sh)", "8080 (07_bench_vllm_bestofn.py)", "Script benchmark cần --url tương ứng"]],
  [3.4, 4.4, 4.6, 3.6], "Các điểm số liệu chưa thống nhất trong repo",
  aligns=[L, L, L, L], size=9.2)

H("5.6. Hạn chế và rủi ro", 2)
P("Thứ nhất, rủi ro lớn nhất về mặt đo lường là thiếu artifact kết quả. Các script benchmark tồn "
  "tại nhưng không có tệp JSON đầu ra được lưu trong repo, nên không thể kiểm chứng độc lập các con "
  "số 55,38%, 78,46% hay 22,56 tok/s. Thứ hai, sự mâu thuẫn giữa README.md và các tệp cấu hình cho "
  "thấy tài liệu chưa được đồng bộ sau các cập nhật nhánh; người dùng cần đọc cả mã nguồn trước khi "
  "tin vào một con số.")
P("Thứ ba, phạm vi thiết kế bị giới hạn ở một module đơn và tối đa 64 cổng I/O, bus 256 bit, nên "
  "các hệ thống lớn phải được tách module trước khi đưa vào pipeline. Thứ tư, chất lượng sinh RTL "
  "phụ thuộc mạnh vào chất lượng prompt; README_PROMPT.md đã liệt kê sáu lỗi kinh điển cần tránh và "
  "slide của repo ghi nhận khoảng 62% bài rơi vào giới hạn của template cứng.")
P("Thứ năm, rủi ro vận hành nằm ở sự phụ thuộc vào nhiều công cụ ngoài (iverilog, yosys, netlistsvg, "
  "Quartus, llama-server, Zeebe). Lỗi unittest tự đo ở Bảng 5.2 minh họa rõ rủi ro này. Thứ sáu, "
  "các khóa API cloud được nhập qua giao diện hoặc biến môi trường; repo đã có cơ chế không ghi "
  "transient secrets ra đĩa, nhưng người vận hành vẫn cần tránh commit các tệp .env thực tế.")
P("Cuối cùng, ảnh chụp giao diện chỉ phản ánh phần nhìn của ứng dụng. Do không có backend chạy kèm "
  "trong môi trường báo cáo, báo cáo không đưa ra nhận định về thời gian phản hồi thực tế của nút "
  "RUN hay độ chính xác của các badge trạng thái.")

# ============================================================ CHUONG 6
pagebreak(doc)
C.set_chapter(6)
H("Chương 6. Kết luận, đề xuất và tài liệu tham khảo", 1)
H("6.1. Kết luận", 2)
P("VerilogDB-AI trên nhánh 14b-vllm-camunda là một hệ thống hoàn chỉnh về mặt kiến trúc: từ đặc tả "
  "ngôn ngữ tự nhiên, hệ thống lập hợp đồng kiểm thử, truy xuất kho tri thức song ngữ, sinh Verilog-2001 "
  "qua mô hình 14B hoặc 7B, mô phỏng đối chiếu với Oracle, sửa lỗi có phản hồi và xuất dự án Quartus "
  "kèm sơ đồ, dạng sóng và báo cáo tài nguyên. Điểm mạnh của thiết kế nằm ở vòng kiểm chứng kép và "
  "cơ chế dự phòng ba tầng của backend suy luận, giúp hệ thống vẫn vận hành được trong nhiều môi "
  "trường khác nhau.")
P("Về mặt điều phối, quy trình BPMN với năm service task và vòng retry tối đa ba lần được hiện thực "
  "đồng thời ở hai chế độ: Camunda 8 Zeebe và embedded engine. Giao diện web tuy chỉ là một tệp HTML "
  "đơn nhưng đã bao phủ đầy đủ thao tác nhập đặc tả, chọn backend, theo dõi tiến trình năm bước và "
  "tải artifact. Các nhãn giao diện, endpoint và thông báo lỗi đều đối chiếu được trực tiếp với mã "
  "nguồn, nên không có nội dung nào trong báo cáo là suy diễn từ hình ảnh.")
P("Về mặt luận lý số, mẫu FSM máy bán nước 15k và module uart_tx_8bit cho thấy hệ thống xử lý đúng "
  "các khái niệm cốt lõi: trạng thái, cạnh xung nhịp, reset có ưu tiên, đường dẫn dữ liệu và kiểm "
  "chứng từng chu kỳ. Việc có cả testbench theo dõi giá trị X/Z lẫn watchdog thời gian phản ánh sự "
  "thận trọng đối với các lỗi thường gặp khi sinh mạch tự động.")
P("Tuy nhiên, đánh giá hiệu năng còn bị hạn chế vì thiếu artifact đo được và có sự không nhất quán "
  "giữa các nguồn tài liệu trong cùng repo. Kết quả tự đo của báo cáo - 162 tệp, 23.881 dòng Python "
  "và bộ 76 unittest với một lỗi do thiếu công cụ EDA - phản ánh đúng trạng thái của bản clone tại "
  "thời điểm khảo sát. Vì vậy, kết luận được rút ra là hệ thống đã đạt mức hoàn thiện cao về kiến "
  "trúc và quy trình, nhưng cần bổ sung đo lường độc lập và đồng bộ tài liệu trước khi dùng làm "
  "căn cứ đánh giá định lượng.")

H("6.2. Đề xuất giải pháp và lộ trình phát triển", 2)
P("Phần này là đề xuất của nhóm, không phải nội dung có sẵn trong repo. Lộ trình gồm bốn giai đoạn, "
  "ưu tiên các việc có thể kiểm chứng được ngay. Bảng 6.1 nêu hành động và tiêu chí đạt tương ứng.")

T(["Giai đoạn", "Hành động đề xuất", "Tiêu chí kiểm chứng"],
  [["Giai đoạn 1 - Ổn định tài liệu", "Đồng bộ README.md với metrics.json, dataset_summary.json và số unit test hiện tại; ghi rõ phiên bản công cụ", "Mọi con số trong README đều có tệp nguồn; chạy unittest lại cho kết quả khớp"],
   ["Giai đoạn 2 - Lưu artifact đo", "Cho script 05/06/07 ghi kết quả vào reports/ hoặc thư mục được commit; kèm seed và cấu hình máy", "Có tệp JSON đầu ra để tái lập biểu đồ hiệu năng"],
   ["Giai đoạn 3 - Chuẩn hóa môi trường", "Đóng gói iverilog, yosys, netlistsvg bằng Docker image; tự kiểm tra PATH lúc khởi động", "Lỗi 'tool not found' biến mất khi chạy bộ test"],
   ["Giai đoạn 4 - Mở rộng kiểm chứng", "Thêm testbench tĩnh cho FSM vending; bổ sung assert giá trị từng chu kỳ thay vì chỉ kiểm tra X/Z", "Test dùng được với iverilog -g2005 không cần mô hình GGUF"]],
  [3.4, 7.0, 5.6], "Lộ trình phát triển đề xuất cho bốn giai đoạn tiếp theo",
  aligns=[L, L, L], size=9.5)

P("Ngoài bốn giai đoạn trên, nhóm đề xuất chuẩn hóa cổng vLLM về một giá trị duy nhất trong tài liệu "
  "và script, đồng thời bổ sung phần ghi chú phiên bản mô hình trong mỗi artifact. Với giao diện, có "
  "thể tách tệp HTML đơn thành các module nhỏ hơn mà vẫn giữ nguyên nhãn và luồng năm bước hiện tại, "
  "nhằm thuận tiện bảo trì khi thêm backend mới.")

H("6.3. Tài liệu tham khảo", 2)
refs = [
    "[1] VerilogDB-AI Repository. README.md - kiến trúc hệ thống, thông số mô hình, kết quả kiểm nghiệm và cấu trúc thư mục. github.com/trnam41/VerilogDB-AI, nhánh 14b-vllm-camunda.",
    "[2] VerilogDB-AI Repository. README_PROMPT.md - quy chuẩn viết prompt thiết kế mạch số không mơ hồ, không xung đột.",
    "[3] VerilogDB-AI Repository. camunda_web/spec2rtl_process.bpmn - định nghĩa process spec2rtl_process với năm service task và hai gateway.",
    "[4] VerilogDB-AI Repository. camunda_web/worker.py và camunda_web/app.py - điều phối worker, phân giải backend và các endpoint FastAPI.",
    "[5] VerilogDB-AI Repository. camunda_web/static/index.html - giao diện web Spec2RTL 14B x Camunda 8.",
    "[6] VerilogDB-AI Repository. lab_training/serve_lab_vllm.sh và serve_lab_api.py - cấu hình máy chủ vLLM và máy chủ API thay thế.",
    "[7] VerilogDB-AI Repository. knowledge_base/hardware_db.json, verilogdb_stats.json và training/artifacts/metrics.json - kho thiết kế và số liệu huấn luyện.",
    "[8] VerilogDB-AI Repository. agent/design_contract.py, model_flow.py, simulator.py - Oracle, luồng sinh RTL và mô phỏng EDA.",
    "[9] VerilogDB-AI Repository. reports/00_Master_Spec2RTL_Synthesis_Report.md và reports/06_VeriPrefer_...md - báo cáo chuyên sâu về tổng hợp và sửa lỗi.",
    "[10] VerilogDB-AI Repository. docs/Kich_Ban_Slide_Bao_Cao.md và docs/HUONG_DAN_DEPLOY_HF_SAAS.md - kịch bản trình bày và hướng dẫn triển khai.",
    "[11] IEEE Standard for Verilog Hardware Description Language, IEEE Std 1364-2001.",
    "[12] Camunda. Camunda 8 Documentation - Zeebe workers, BPMN service tasks và Operate.",
    "[13] vLLM. Documentation - OpenAI-compatible server, LoRA adapters và prefix caching.",
]
for r in refs:
    p = doc.add_paragraph()
    p.alignment = J
    p.paragraph_format.left_indent = Cm(0.8)
    p.paragraph_format.first_line_indent = Cm(-0.8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.3
    set_run_font(p.add_run(r), size=12)

H("6.4. Phụ lục A. Các lệnh chạy nhanh", 2)
P("Phụ lục này gom các lệnh đã xuất hiện trong báo cáo để người đọc có thể tái lập nhanh. Tất cả "
  "lệnh đều lấy từ README.md hoặc các script trong repo; không có lệnh nào được bịa thêm.")

CODE(["# 1. Clone nguon va kiem tra nhanh",
      "git clone --branch 14b-vllm-camunda https://github.com/trnam41/VerilogDB-AI",
      "cd VerilogDB-AI",
      "git log -1 --format=\"%H %s\"",
      "",
      "# 2. Cai dat va chay unit test",
      "pip install -r requirements.txt",
      "python -m unittest discover -s agent -p \"test_*.py\"",
      "",
      "# 3. Sinh mach tu dong bang CLI",
      'python agent/run_spec2rtl.py design --mode qwen-rag \\',
      '  --prompt "Thiet ke module dem_len_xuong_4bit tai canh len clk 50 MHz, ..."',
      "python agent/run_spec2rtl.py design --plan-only --prompt \"...\"",
      "python agent/run_spec2rtl.py design --tb sim/tb_uart_tx_8bit.v --tb-top tb_uart_tx_8bit",
      "",
      "# 4. Khoi dong giao dien va dich vu suy luan",
      "cd camunda_web && python app.py",
      "cd .. && bash lab_training/serve_lab_vllm.sh",
      "",
      "# 5. Mo phong thu cong",
      "iverilog -g2005 -s tb_uart_tx_8bit -o sim.vvp src/uart_tx_8bit.v sim/tb_uart_tx_8bit.v",
      "vvp sim.vvp",
      "",
      "# 6. Tai lap pipeline du lieu",
      "python training/curate_verilogdb.py",
      "python training/build_corpus.py",
      "python training/train_semantic_rag.py",
      'python training/eval_generation.py --rag'])

H("6.5. Phụ lục B. Danh mục tệp then chốt", 2)
P("Bảng 6.2 là bản đồ ngắn gọn các tệp được trích dẫn nhiều nhất trong báo cáo, kèm vai trò. Việc "
  "có đường dẫn cụ thể giúp người đọc kiểm chứng từng nhận định.")

T(["Đường dẫn", "Vai trò trong báo cáo"],
  [["README.md", "Kiến trúc, thông số mô hình, kết quả công bố, hướng dẫn cài đặt"],
   ["agent/run_spec2rtl.py", "Điểm vào CLI của pipeline"],
   ["agent/design_contract.py", "Lập contract và Oracle tuần tự, FSM"],
   ["agent/model_flow.py", "RAG, sinh RTL, mô phỏng và kiểm chứng"],
   ["agent/local_api.py", "Quản lý llama-server và payload OpenAI-compatible"],
   ["camunda_web/spec2rtl_process.bpmn", "Quy trình Camunda 8 với năm service task"],
   ["camunda_web/worker.py", "Worker, backend resolution và xử lý lỗi"],
   ["camunda_web/app.py", "Ứng dụng FastAPI và các endpoint"],
   ["camunda_web/static/index.html", "Giao diện web, 1.181 dòng"],
   ["lab_training/serve_lab_vllm.sh", "Khởi chạy vLLM 14B với adapter rtl và repair"],
   ["training/artifacts/metrics.json", "Số liệu huấn luyện 7B"],
   ["knowledge_base/hardware_db.json", "Mẫu FSM vending golden dùng cho RAG"],
   ["src/uart_tx_8bit.v", "Module tuần tự có FSM bốn trạng thái"],
   ["sim/tb_uart_tx_8bit.v", "Testbench có watchdog 100 micro giây"]],
  [7.0, 9.0], "Danh mục tệp then chốt được trích dẫn trong báo cáo",
  aligns=[L, L], size=9.8)

H("6.6. Phụ lục C. Ghi chú hoàn thiện", 2)
P("Mã sinh viên của năm thành viên chưa được cung cấp nên để ký hiệu ba dấu chấm trong Bảng 0.1; "
  "riêng mã của Trần Thu Phương được lấy từ báo cáo giữa kỳ CSE3036. Tên giảng viên hướng dẫn "
  "TS. Trần Thị Điểm cũng được lấy từ nguồn này và cần được xác nhận lại trước khi nộp chính thức. "
  "Phân công trong Bảng 0.1 là phân công trình bày các chương của báo cáo, không phải khẳng định "
  "đóng góp mã nguồn của từng thành viên.")
P("Hai ảnh chụp giao diện được lấy từ tệp index.html chạy trên máy chủ HTTP cục bộ; không có job "
  "thật nào được chạy vì máy báo cáo không có GPU Lab, mô hình GGUF hay cổng vLLM 18080. Các sơ đồ "
  "còn lại được vẽ lại từ nội dung repo bằng công cụ matplotlib, nhằm tránh lỗi chồng chữ có trong "
  "một số sơ đồ gốc. Mọi số liệu trong báo cáo đều có nguồn được nêu ngay tại đoạn hoặc bảng tương ứng.")

doc.save(OUT)
print("SAVED:", OUT)
print("Figures:", C.fig, "Tables:", C.tab)
