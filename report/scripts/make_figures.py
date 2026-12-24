# -*- coding: utf-8 -*-
"""Tao cac hinh minh hoa PNG do phan giai cao cho bao cao cuoi ky.
Moi hinh duoc ve lai tu cac file that trong repo nguon (khong dung anh co loi render).
Chay: python report/scripts/make_figures.py
"""
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch, Circle
from matplotlib import font_manager as fm

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(os.path.dirname(HERE), "assets")
os.makedirs(ASSETS, exist_ok=True)

FONT_PATH = r"C:\Windows\Fonts\times.ttf"
if os.path.exists(FONT_PATH):
    fm.fontManager.addfont(FONT_PATH)
    plt.rcParams["font.family"] = fm.FontProperties(fname=FONT_PATH).get_name()
else:
    plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["font.size"] = 12
plt.rcParams["axes.unicode_minus"] = False

NAVY = "#163A63"
BLUE = "#2E6CA4"
LIGHT = "#EAF2FB"
GREEN = "#2E7D5B"
ORANGE = "#B5651D"
RED = "#A33A36"
GREY = "#5A6672"


def newFig(w=13.0, h=5.2):
    fig, ax = plt.subplots(figsize=(w, h), dpi=220)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")
    fig.subplots_adjust(left=0.01, right=0.99, top=0.97, bottom=0.03)
    return fig, ax


def box(ax, x, y, w, h, text, fc=LIGHT, ec=BLUE, fs=11, bold=False, lw=1.6, rounded=2.0):
    p = FancyBboxPatch((x, y), w, h,
                       boxstyle="round,pad=0.4,rounding_size=%s" % rounded,
                       linewidth=lw, edgecolor=ec, facecolor=fc, zorder=2)
    ax.add_patch(p)
    ax.text(x + w / 2, y + h / 2, text, ha="center", va="center",
            fontsize=fs, color="#16233A", fontweight="bold" if bold else "normal", zorder=3,
            linespacing=1.35)
    return p


def arrow(ax, x1, y1, x2, y2, color=BLUE, rad=0.0, lw=1.8, ls="-", head=14):
    a = FancyArrowPatch((x1, y1), (x2, y2), arrowstyle="-|>", mutation_scale=head,
                        connectionstyle="arc3,rad=%s" % rad, linewidth=lw,
                        color=color, linestyle=ls, zorder=1)
    ax.add_patch(a)
    return a


def label(ax, x, y, text, color=GREY, fs=10, ha="center", va="center", style="normal"):
    ax.text(x, y, text, ha=ha, va=va, fontsize=fs, color=color,
            fontstyle=style, zorder=4, linespacing=1.25)


def save(fig, name):
    path = os.path.join(ASSETS, name)
    fig.savefig(path, dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("OK", name)


# ----------------------------------------------------------------图 1: pipeline
def fig_pipeline():
    fig, ax = newFig(13.2, 5.4)
    label(ax, 50, 96, "Luong Spec2RTL: tu dac ta ngon ngữ tu nhien den du an Quartus II", NAVY, 15, style="normal")
    ax.text(50, 89, "Mac dinh toan trinh: agent/run_spec2rtl.py | Tu tim cong cu EDA: agent/eda_finder.py | Chuan IEEE 1364-2001",
            ha="center", va="center", fontsize=10, color=GREY)
    xs = [1.5, 15.7, 29.9, 44.1, 58.3, 72.5, 86.7]
    w = 11.8
    stages = [
        ("1. Lap hop dong\nva Oracle", "design.py\ndesign_contract.py", "#DCE9F7", BLUE),
        ("2. RAG song ngu\nSVD-96", "knowledge_matcher.py\ntrained_examples.py", "#E4E0F7", "#5B4FA0"),
        ("3. Sinh RTL\nQwen 14B/7B", "model_flow.py\nlocal_api.py", "#FBE6D8", ORANGE),
        ("4. Linter va\nmo phong EDA", "verilog_linter.py\nsimulator.py", "#F7F0D8", "#9A7B12"),
        ("5. Sua loi vong khep kin\n+ Reflection DB", "reflection_db.json\nmodel_flow.py", "#F8DCE0", RED),
        ("6. Tong hop\nQuartus II", "synthesis_profiler.py\nbdf/vwf_generator.py", "#DDF1E4", GREEN),
        ("7. Data Flywheel\n(naload lai VerilogDB)", "flywheel.py\nhardware_db.json", "#E6E8EB", GREY),
    ]
    for i, (title, code, fc, ec) in enumerate(stages):
        x = xs[i]
        box(ax, x, 45, w, 30, "", fc=fc, ec=ec, lw=1.8)
        ax.text(x + w / 2, 65, title, ha="center", va="center", fontsize=10.5,
                color="#16233A", fontweight="bold", zorder=3, linespacing=1.25)
        ax.text(x + w / 2, 52, code, ha="center", va="center", fontsize=9.2,
                color="#33445C", zorder=3, linespacing=1.3)
        if i < 6:
            arrow(ax, x + w + 0.3, 60, xs[i + 1] - 0.6, 60, color=BLUE, head=12)
    arrow(ax, 92.6, 44, 36.0, 44, color=RED, rad=-0.18, lw=1.7)
    label(ax, 62, 19, "Loi cu phap / logic: quay lai buoc 3-5, toi da 3 lan", RED, 10.5)
    arrow(ax, 6.0, 44, 6.0, 37, color=GREEN, lw=1.4)
    label(ax, 22, 37, "Dau ra: .v, .vcd, .bsf, .bdf, .vwf, .qpf, .qsf, .sdc", GREEN, 10.5)
    arrow(ax, 93.0, 44, 95.5, 35, color=GREY, lw=1.4)
    label(ax, 72, 30, "Flywheel: mau pass va cap sua loi duoc nap lai vao kho RAG", GREY, 9.8)
    fig.patch.set_facecolor("white")
    save(fig, "fig_pipeline.png")


# ----------------------------------------------------------------图 2: BPMN
def fig_bpmn():
    fig, ax = newFig(13.2, 6.0)
    label(ax, 50, 96, "Luong dieu phoi Camunda 8: process spec2rtl_process", NAVY, 15)
    label(ax, 50, 89, "BPMN: camunda_web/spec2rtl_process.bpmn | Worker: camunda_web/worker.py | Embedded: run_embedded_workflow()", GREY, 9.5)
    # start
    box(ax, 1.5, 69, 11, 11, "Prompt\nsubmitted", fc="#E8F2E8", ec=GREEN, fs=10.5, bold=True)
    arrow(ax, 12.8, 74.5, 16.2, 74.5)
    box(ax, 16.5, 65, 18, 19, "1. Analyze Spec\n& Domain Guard\n(spec-analyzer)", fc=LIGHT, ec=BLUE, fs=10.2, bold=True)
    # gateway diamond
    diamond = FancyBboxPatch((39, 66.5), 9, 16, boxstyle="round,pad=0.3,rounding_size=3",
                             linewidth=1.7, edgecolor=ORANGE, facecolor="#FFF2DC", zorder=2)
    diamond.set_transform(ax.transData)
    ax.add_patch(diamond)
    ax.text(43.5, 74.5, "Valid\nspec?", ha="center", va="center", fontsize=10, color="#6B4A13", zorder=3)
    arrow(ax, 34.8, 74.5, 38.5, 74.5)
    arrow(ax, 48.2, 74.5, 52.0, 74.5, color=GREEN)
    label(ax, 52, 85, "rejected = true", GREEN, 8.8)
    box(ax, 53, 66, 14, 17, "Rejected\n(Out of scope)", fc="#F7E3E3", ec=RED, fs=10, bold=True)
    arrow(ax, 34.5, 68, 22.0, 58, color=RED, rad=0.24, lw=1.5)
    label(ax, 26, 54, "Domain Guard tu choi", RED, 9)
    # second row
    arrow(ax, 67.5, 74.5, 73, 74.5, color=GREY, lw=1.2)
    label(ax, 79, 74.5, "Mac dinh: Flow_Guard_Valid", GREY, 9)
    box(ax, 16.5, 38, 18, 19, "2. RAG + Generate\nVerilog & TB\n(verilog-generator)", fc="#E4E0F7", ec="#5B4FA0", fs=10.2, bold=True)
    arrow(ax, 43.5, 66.5, 43.5, 48, color=BLUE)
    arrow(ax, 43.5, 48, 34.8, 48, color=BLUE)
    box(ax, 16.5, 10, 18, 19, "3. AST Linter &\nEDA Simulation\n(eda-verifier)", fc="#F7F0D8", ec="#9A7B12", fs=10.2, bold=True)
    arrow(ax, 25.5, 37.5, 25.5, 29.5, color=BLUE)
    box(ax, 43, 10, 19, 19, "4. Reflection\nLoop Auto-Repair\n(reflection-repair)", fc="#F8DCE0", ec=RED, fs=10.2, bold=True)
    arrow(ax, 34.8, 19.5, 42.5, 19.5, color=RED)
    label(ax, 38.5, 23, "fail & retry < 3", RED, 8.8)
    arrow(ax, 52.5, 29.5, 52.5, 37, color=BLUE)
    arrow(ax, 52.5, 37, 34.8, 48, color=BLUE, rad=0.35)
    label(ax, 60, 36, "quay lai kiem chung", BLUE, 8.8)
    box(ax, 70, 10, 19, 19, "5. Generate SVG,\nFSM & BDF\n(diagram-generator)", fc="#DDF1E4", ec=GREEN, fs=10.2, bold=True)
    arrow(ax, 62.2, 19.5, 69.5, 19.5, color=GREEN)
    arrow(ax, 79.5, 29.5, 79.5, 55, color=GREEN)
    box(ax, 70, 55, 19, 12, "Completed", fc="#E8F2E8", ec=GREEN, fs=11, bold=True)
    label(ax, 79.5, 5, "Bien trinh: job_id, prompt, rejected, passed, retry_count", GREY, 9.5)
    save(fig, "fig_bpmn.png")


# ----------------------------------------------------------------图 3: backend
def fig_backend():
    fig, ax = newFig(13.0, 5.6)
    label(ax, 50, 95, "Co che phan giai backend suy luan (worker.py: resolve_backend)", NAVY, 15)
    box(ax, 40, 78, 20, 11, "Yeu cau sinh RTL\nGenerateRequest", fc="#E8EDF5", ec=NAVY, fs=11, bold=True)
    arrow(ax, 50, 77.5, 50, 69)
    box(ax, 38, 56, 24, 12, "resolve_backend()\nauto | remote_vllm | local_gguf | cloud_api", fc=LIGHT, ec=BLUE, fs=10, bold=True)
    # three branches
    data = [
        (1.5, "1. GPU Server vLLM\nhttp://127.0.0.1:18080\n/v1/chat/completions\nmodel: rtl | repair | base", "#DCE9F7", BLUE),
        (35.0, "2. Local GGUF\nllama-server loopback\nalias: tklls-qwen\ntimeout 600 s", "#E4E0F7", "#5B4FA0"),
        (68.5, "3. Cloud API (6 provider)\nGemini / Groq / OpenRouter\nDeepSeek / OpenAI / custom\ntimeout 180 s", "#FBE6D8", ORANGE),
    ]
    for x, text, fc, ec in data:
        box(ax, x, 24, 29, 24, text, fc=fc, ec=ec, fs=9.8, bold=True)
    arrow(ax, 43, 55, 16, 49, color=BLUE)
    arrow(ax, 50, 55, 50, 49, color="#5B4FA0")
    arrow(ax, 57, 55, 83, 49, color=ORANGE)
    label(ax, 16, 20, "Temperatures: planning 0.0; repair 0.25 / 0.45", BLUE, 9.2)
    label(ax, 50, 20, "max_tokens: 1400 (JSON) / 3072 (RTL)", "#5B4FA0", 9.2)
    label(ax, 83, 20, "Retry: bo response_format neu HTTP 400", ORANGE, 9.2)
    box(ax, 30, 3, 40, 10, "Ket qua: RTL Verilog-2001 + Testbench + Log mo phong", fc="#EAF5EC", ec=GREEN, fs=10.5, bold=True)
    arrow(ax, 16, 23, 40, 14, color=GREEN, lw=1.4)
    arrow(ax, 50, 23, 50, 14, color=GREEN, lw=1.4)
    arrow(ax, 83, 23, 60, 14, color=GREEN, lw=1.4)
    save(fig, "fig_backend.png")


# ----------------------------------------------------------------图 4: FSM
def fig_fsm():
    fig, ax = newFig(12.0, 6.4)
    label(ax, 50, 96, "May trang thai huu han: may ban nuoc 15k (3 trang thai)", NAVY, 15)
    label(ax, 50, 89, "Nguon: knowledge_base/hardware_db.json (vdb_core_vending_15k) va agent/test_camunda_web.py", GREY, 9.5)
    centers = [(17, 58), (50, 58), (83, 58)]
    names = ["S0\n(0k)", "S5\n(5k)", "S10\n(10k)"]
    cols = ["#EAF2FB", "#FFF2DC", "#E4F3E8"]
    eds = [BLUE, ORANGE, GREEN]
    for (x, y), name, fc, ec in zip(centers, names, cols, eds):
        c = Circle((x, y), 8.2, facecolor=fc, edgecolor=ec, linewidth=2.2, zorder=2)
        ax.add_patch(c)
        ax.text(x, y, name, ha="center", va="center", fontsize=12.5, fontweight="bold",
                color="#16233A", zorder=3, linespacing=1.2)
    # Chuyen tien trong bang (khong co canh S5 -> S10 khi coin=10)
    arrow(ax, 25.8, 61.4, 41.0, 61.4, color=BLUE, head=14)
    label(ax, 33.5, 67, "coin = 2'b01", BLUE, 10)
    arrow(ax, 58.8, 61.4, 74.0, 61.4, color=ORANGE, head=14)
    label(ax, 66.5, 67, "coin = 2'b01", ORANGE, 10)
    arrow(ax, 25.8, 54.5, 41.0, 54.5, color=ORANGE, head=14)
    label(ax, 33.5, 47, "coin = 2'b10", ORANGE, 10)
    # Cac canh quay ve S0
    arrow(ax, 41.5, 52.5, 24.5, 47.0, color=GREEN, rad=0.12, head=13, lw=1.7)
    label(ax, 30, 39, "S5 + coin=2'b10: dispense=1", GREEN, 9.5)
    arrow(ax, 74.5, 52.5, 25.0, 39.0, color=RED, rad=0.22, head=13, lw=1.7)
    label(ax, 59, 36, "S10 + coin=2'b01: dispense=1", RED, 9.5)
    arrow(ax, 83.0, 49.5, 24.0, 29.0, color="#7A2E2B", rad=0.30, head=13, lw=1.7)
    label(ax, 55, 27, "S10 + coin=2'b10: dispense=1, change=1", "#7A2E2B", 9.5)
    # Reset dong bo
    arrow(ax, 4.5, 70, 8.5, 64, color=NAVY, head=12, lw=1.5)
    label(ax, 5.5, 75, "rst = 1 -> S0", NAVY, 9.5)
    label(ax, 50, 12, "Gia 15k; coin 2'b01 = 5k, coin 2'b10 = 10k. Khi rst = 1: state = S0, dispense = 0, change = 0.", NAVY, 10)
    save(fig, "fig_fsm.png")


# ----------------------------------------------------------------图 5: verification
def fig_verification():
    fig, ax = newFig(13.0, 5.2)
    label(ax, 50, 95, "Vong kiem chung khep kin giua dac ta va RTL (Chapter 3)", NAVY, 15)
    steps = [
        ("Dac ta\nspec.json", "#E8EDF5", NAVY),
        ("Contract\nOracle Python", "#DCE9F7", BLUE),
        ("Vector kiểm chứng\ntung chu ky", "#E4E0F7", "#5B4FA0"),
        ("RTL Verilog-2001\nsinh tu LLM", "#FBE6D8", ORANGE),
        ("Icarus / ModelSim\nvvp + VCD", "#F7F0D8", "#9A7B12"),
        ("So sanh\nbang ket qua", "#DDF1E4", GREEN),
    ]
    xs = [2, 18.5, 35, 51.5, 68, 84.5]
    for i, ((t, fc, ec), x) in enumerate(zip(steps, xs)):
        box(ax, x, 48, 13.5, 22, t, fc=fc, ec=ec, fs=10, bold=True)
        if i < 5:
            arrow(ax, x + 14, 59, xs[i + 1] - 0.5, 59, color=BLUE, head=12)
    arrow(ax, 90.5, 47, 12.0, 32, color=RED, rad=-0.18, lw=1.7)
    label(ax, 51, 29, "That bai -> Reflection Repair (nhiet do 0.25 / 0.45, toi da 3 lan)", RED, 10.5)
    box(ax, 36, 10, 28, 12, "Dat -> Quartus II\n(LE, FF, Pin, TimeQuest STA)", fc="#EAF5EC", ec=GREEN, fs=10.5, bold=True)
    arrow(ax, 50, 47, 50, 23, color=GREEN, lw=1.6)
    save(fig, "fig_verification.png")


# ----------------------------------------------------------------图 6: performance
def fig_perf1():
    fig, ax = plt.subplots(figsize=(9.6, 5.0), dpi=220)
    labels = ["FuncPass@1\n(76 mach, 1-shot)", "Pass@1\n(10 mach, GPU lab)", "Sinh mach lan dau\n(7B, 6 de)"]
    before = [55.38, 60.0, 33.3]
    after = [78.46, 80.0, 83.3]
    x = range(len(labels))
    b1 = ax.bar([i - 0.19 for i in x], before, width=0.38, label="Truoc / Base", color="#9FB6CE", edgecolor=NAVY, linewidth=1.0)
    b2 = ax.bar([i + 0.19 for i in x], after, width=0.38, label="Sau / Adapter + RAG / Closed-loop", color="#2E6CA4", edgecolor=NAVY, linewidth=1.0)
    for bars in (b1, b2):
        for b in bars:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 1.2,
                    f"{b.get_height():.2f}".rstrip("0").rstrip(".") + "%",
                    ha="center", va="bottom", fontsize=10.5, color="#16233A")
    ax.set_ylabel("Ty le dat (%)", fontsize=12)
    ax.set_ylim(0, 100)
    ax.set_xticks(list(x))
    ax.set_xticklabels(labels, fontsize=10.5)
    ax.grid(axis="y", linestyle=":", alpha=0.55)
    ax.set_axisbelow(True)
    ax.legend(fontsize=9.5, loc="upper left", frameon=True)
    ax.set_title("So sanh ket qua ghi nhan trong README.md (nhanh 14b-vllm-camunda)",
                 fontsize=13, color=NAVY, pad=12)
    fig.tight_layout()
    path = os.path.join(ASSETS, "fig_perf1.png")
    fig.savefig(path, dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("OK fig_perf1.png")


def fig_perf2():
    fig, ax = plt.subplots(figsize=(9.6, 5.0), dpi=220)
    groups = ["Do chinh xac token\n(tran tham so)", "Do chinh xac token\n(teacher val)"]
    before = [80.78, 93.07]
    after = [99.50, 95.68]
    x = range(len(groups))
    b1 = ax.bar([i - 0.19 for i in x], before, width=0.38, label="Trước huấn luyện", color="#C9B7A6", edgecolor="#6B4A13", linewidth=1.0)
    b2 = ax.bar([i + 0.19 for i in x], after, width=0.38, label="Sau huan luyen", color="#B5651D", edgecolor="#6B4A13", linewidth=1.0)
    for bars in (b1, b2):
        for b in bars:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.5,
                    f"{b.get_height():.2f}%", ha="center", va="bottom", fontsize=10.5)
    ax.set_ylabel("Ty le dung token (%)", fontsize=12)
    ax.set_ylim(70, 101)
    ax.set_xticks(list(x))
    ax.set_xticklabels(groups, fontsize=10.5)
    ax.grid(axis="y", linestyle=":", alpha=0.55)
    ax.set_axisbelow(True)
    ax.legend(fontsize=9.5, loc="lower right", frameon=True)
    ax.set_title("Ket qua huan luyen 7B (nguon: training/artifacts/metrics.json)",
                 fontsize=13, color=NAVY, pad=12)
    fig.tight_layout()
    path = os.path.join(ASSETS, "fig_perf2.png")
    fig.savefig(path, dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("OK fig_perf2.png")


# ----------------------------------------------------------------图 7: repo structure
def fig_structure():
    fig, ax = newFig(12.6, 5.4)
    label(ax, 50, 96, "Cau truc repo nguon va so luong tep (do truc tiep, tong 162 tep)", NAVY, 15)
    groups = [
        ("agent/", "27 file .py", "Loi Spec2RTL, oracle, RAG, linter, mo phong, 8 test", BLUE),
        ("camunda_web/", "7 file .py + 1 BPMN + 1 HTML", "Web UI FastAPI, worker, embedded BPMN, diagram", "#5B4FA0"),
        ("lab_training/", "9 file .py/.sh", "Pipeline 14B GPU, serve vLLM, bench, API", ORANGE),
        ("training/", "7 file .py + artifacts", "Pipeline 7B, semantic RAG, LoRA, metrics", GREEN),
        ("knowledge_base/", "4 file .json/.jsonl", "VerilogDB, reflection DB, thong ke", "#2E7D5B"),
        ("benchmarks/", "4 testbench .v + 12 de .md", "VerilogEval, RTLLM, VeriPrefer", "#9A7B12"),
        ("reports/ + docs/", "8 md + 8 pdf + 4 tai lieu", "Bao cao chuyen sau va huong dan", "#5A6672"),
        ("src/ + sim/ + specs/", "6 .v + 3 .v + 14 .txt", "Module mau, testbench, dac ta dau vao", NAVY),
    ]
    for i, (name, count, desc, ec) in enumerate(groups):
        col = i % 2
        row = i // 2
        x = 2 + col * 49
        y = 72 - row * 17
        box(ax, x, y, 46, 14, "", fc="#F7FAFD", ec=ec, lw=1.5)
        ax.text(x + 1.5, y + 9.6, name, ha="left", va="center", fontsize=11,
                color=ec, fontweight="bold", zorder=3)
        ax.text(x + 1.5, y + 5.8, count, ha="left", va="center", fontsize=9.6,
                color="#33445C", zorder=3)
        ax.text(x + 1.5, y + 2.5, desc, ha="left", va="center", fontsize=9.0,
                color="#5A6672", zorder=3)
    save(fig, "fig_structure.png")


# ----------------------------------------------------------------图 8: 8 thanh phan chinh (Canva muc 02)
def fig_components():
    fig, ax = newFig(13.0, 6.2)
    label(ax, 50, 96, "Thành phần chính: lõi AI & tri thức / xác thực EDA & hạ tầng", NAVY, 15)
    ax.text(50, 89, "Theo slide nhóm (Canva) đối chiếu với mã nguồn nhánh 14b-vllm-camunda",
            ha="center", va="center", fontsize=10, color=GREY)
    left = [
        ("Qwen2.5-Coder-14B-Instruct", "Sinh RTL & hợp đồng JSON | 1 GPU 48 GB BF16"),
        ("LoRA kb4_orpo (Sinh RTL)", "ORPO từ cặp PASS/FAIL mô phỏng"),
        ("LoRA kb3_lora_repair", "Đọc log iverilog/linter, vá lỗi cục bộ"),
        ("vLLM + RAG VerilogDB (539 module)", "Multi-LoRA, 39-46 token/s, giảm ảo giác"),
    ]
    right = [
        ("Deterministic & Python Ref Oracle", "Tự sinh vector & đáp án toán học"),
        ("Verilog Linter + Icarus Verilog", "Bắt latch ẩn/SV, trọng tài vvp độc lập"),
        ("Quartus II 13.0sp1 + Yosys/netlistsvg", "Cyclone II LE/FF/Fmax, vẽ SVG trên Web"),
        ("Camunda 8 / Embedded BPMN + FastAPI", "Điều phối 5 bước & giao diện Web"),
    ]
    box(ax, 1.5, 74, 46, 10, "NHÓM 1 · LÕI AI & TRI THỨC", fc="#DCE9F7", ec=BLUE, fs=11, bold=True)
    box(ax, 52.5, 74, 46, 10, "NHÓM 2 · XÁC THỰC EDA & HẠ TẦNG", fc="#DDF1E4", ec=GREEN, fs=11, bold=True)
    for col, items, ec in ((1.5, left, BLUE), (52.5, right, GREEN)):
        for i, (t, d) in enumerate(items):
            y = 57 - i * 14
            box(ax, col, y, 46, 11.5, "", fc="#F7FAFD", ec=ec, lw=1.4)
            ax.text(col + 1.4, y + 7.6, t, ha="left", va="center", fontsize=10.2,
                    color="#16233A", fontweight="bold", zorder=3)
            ax.text(col + 1.4, y + 3.3, d, ha="left", va="center", fontsize=9.0,
                    color="#5A6672", zorder=3)
    save(fig, "fig_components.png")


# ----------------------------------------------------------------图 9: 7 tang chuc nang (Canva muc 03)
def fig_7layers():
    fig, ax = newFig(12.6, 6.6)
    label(ax, 50, 96, "Kiến trúc 7 tầng chức năng (theo slide nhóm)", NAVY, 15)
    layers = [
        ("Tầng 1 · Giao diện", "Web UI & CLI nhập đặc tả, chọn backend, tải gói .zip", "#E8EDF5", NAVY),
        ("Tầng 2 · Điều phối BPMN", "Chạy 5 bước, quản lý job, giới hạn tải, ẩn API key", "#DCE9F7", BLUE),
        ("Tầng 3 · Đặc tả & Oracle", "Domain Guard, hợp đồng JSON, Deterministic & Python Ref", "#E4E0F7", "#5B4FA0"),
        ("Tầng 4 · Tri thức RAG", "Truy hồi 2-3 mẫu gần nhất từ 539 module, ẩn danh tên mẫu", "#F3E4F5", "#8A4F8A"),
        ("Tầng 5 · Sinh mô hình", "Qwen 14B + Multi-LoRA (kb4_orpo, kb3_lora_repair)", "#FBE6D8", ORANGE),
        ("Tầng 6 · Kiểm chứng EDA", "Linter tĩnh, sinh testbench, mô phỏng iverilog/vvp", "#F7F0D8", "#9A7B12"),
        ("Tầng 7 · Phản xạ & Tổng hợp", "Sửa lỗi <=3 lượt, Quartus PPA, sơ đồ SVG/FSM & VCD", "#DDF1E4", GREEN),
    ]
    for i, (t, d, fc, ec) in enumerate(layers):
        y = 76 - i * 10.6
        box(ax, 4, y, 92, 8.6, "", fc=fc, ec=ec, lw=1.5)
        ax.text(6, y + 4.3, t, ha="left", va="center", fontsize=10.5,
                color=ec, fontweight="bold", zorder=3)
        ax.text(43, y + 4.3, d, ha="left", va="center", fontsize=9.6,
                color="#33445C", zorder=3)
        if i < 6:
            arrow(ax, 50, y - 0.4, 50, y - 2.0, color=ec, head=9, lw=1.3)
    label(ax, 50, 5, "Dữ liệu đi xuống theo 7 tầng; tín hiệu lỗi từ tầng 6 quay lại tầng 5 (tối đa 3 lượt)", GREY, 9.6)
    save(fig, "fig_7layers.png")


# ----------------------------------------------------------------图 10: performance Canva
def fig_perf_canva():
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.2, 5.0), dpi=220)
    labels = ["14B GPU Lab\n(9 mach Oracle)", "LoRA 7B\n(113 test, token)", "RAG + LoRA\n(6 mach unseen)"]
    before = [7/8*100, 80.8, 33.3]
    after = [9/9*100, 99.5, 83.3]
    x = range(3)
    b1 = ax1.bar([i-0.19 for i in x], before, width=0.38, label="Trước", color="#9FB6CE", edgecolor=NAVY, linewidth=1)
    b2 = ax1.bar([i+0.19 for i in x], after, width=0.38, label="Sau", color="#2E6CA4", edgecolor=NAVY, linewidth=1)
    for bars in (b1, b2):
        for b in bars:
            ax1.text(b.get_x()+b.get_width()/2, b.get_height()+1.4,
                     f"{b.get_height():.1f}%", ha="center", va="bottom", fontsize=9.5)
    ax1.set_ylim(0, 112)
    ax1.set_xticks(list(x)); ax1.set_xticklabels(labels, fontsize=9.5)
    ax1.set_ylabel("Ty le dat / chinh xac (%)", fontsize=10.5)
    ax1.set_title("Do chinh xac (slide nhom, Canva)", fontsize=12, color=NAVY)
    ax1.grid(axis="y", linestyle=":", alpha=0.5); ax1.set_axisbelow(True)
    ax1.legend(fontsize=9, loc="upper left")

    labels2 = ["14B GPU Lab\n(7/8 -> 9/9)", "Mach la ngoai Oracle\n(python_ref, 3/4)"]
    vals = [72.01, 38.54]
    bars = ax2.bar([0, 1], vals, width=0.48, color=["#B5651D", "#5A80C4"], edgecolor=NAVY, linewidth=1)
    ax2.text(0, vals[0]+1.5, "72,01 s", ha="center", va="bottom", fontsize=10, fontweight="bold")
    ax2.text(1, vals[1]+1.5, "38,54 s", ha="center", va="bottom", fontsize=10, fontweight="bold")
    ax2.plot([-0.24, 0.55], [27.22, 27.22], linestyle="--", color=GREEN, linewidth=1.2)
    ax2.text(0.72, 27.22, "Sau: 27,22 s/mach\n(2,65x nhanh hon)",
             fontsize=9.5, color=GREEN, va="center", ha="left")
    ax2.set_ylim(0, 88); ax2.set_xticks([0, 1]); ax2.set_xticklabels(labels2, fontsize=9.5)
    ax2.set_ylabel("Thoi gian trung binh (giay/mach)", fontsize=10.5)
    ax2.set_title("Toc do suy luan (slide nhom, Canva)", fontsize=12, color=NAVY)
    ax2.grid(axis="y", linestyle=":", alpha=0.5); ax2.set_axisbelow(True)
    fig.tight_layout()
    path = os.path.join(ASSETS, "fig_perf_canva.png")
    fig.savefig(path, dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("OK fig_perf_canva.png")


# ----------------------------------------------------------------图 11: PPA
def fig_ppa():
    fig, ax = plt.subplots(figsize=(9.6, 4.6), dpi=220)
    circuits = ["dem_bit1_8bit\n(To hop)", "alu_4bit\n(To hop)", "phat_hien_1011\n(FSM)", "may_ban_nuoc\n(FSM)"]
    le = [12, 17, 4, 17]
    ff = [0, 0, 4, 6]
    x = range(4)
    b1 = ax.bar([i-0.19 for i in x], le, width=0.38, label="LE (Logic Element)", color="#2E6CA4", edgecolor=NAVY, linewidth=1)
    b2 = ax.bar([i+0.19 for i in x], ff, width=0.38, label="FF (Flip-Flop)", color="#B5651D", edgecolor="#6B4A13", linewidth=1)
    for bars in (b1, b2):
        for b in bars:
            ax.text(b.get_x()+b.get_width()/2, b.get_height()+0.35, str(int(b.get_height())),
                    ha="center", va="bottom", fontsize=10)
    ax.set_ylim(0, 22); ax.set_xticks(list(x)); ax.set_xticklabels(circuits, fontsize=10)
    ax.set_ylabel("So luong tai nguyen", fontsize=11)
    ax.set_title("Tai nguyen FPGA Cyclone II (Quartus II 13.0sp1 - slide nhom)", fontsize=12, color=NAVY, pad=10)
    ax.grid(axis="y", linestyle=":", alpha=0.5); ax.set_axisbelow(True)
    ax.legend(fontsize=9.5, loc="upper right")
    fig.tight_layout()
    path = os.path.join(ASSETS, "fig_ppa.png")
    fig.savefig(path, dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("OK fig_ppa.png")


if __name__ == "__main__":
    fig_structure()
    fig_components()
    fig_7layers()
    fig_pipeline()
    fig_bpmn()
    fig_backend()
    fig_fsm()
    fig_verification()
    fig_perf_canva()
    fig_perf2()
    fig_ppa()
    print("DONE figures in", ASSETS)
