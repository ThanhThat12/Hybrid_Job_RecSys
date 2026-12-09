"""
Sinh file Word (.docx) báo cáo đồ án chuẩn đại học Việt Nam với văn phong
kỹ thuật tự nhiên, mạch lạc (giảm lặp cấu trúc, hạn chế bullet khuôn mẫu).

Cách chạy:
    python scripts/03_generate_word_report.py
"""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib.patches as patches
import matplotlib.pyplot as plt
import numpy as np
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

ROOT_DIR = Path(__file__).resolve().parent.parent
OUT_DATA_DIR = ROOT_DIR / "data" / "outputs"
REPORT_DIR = ROOT_DIR / "reports"
FIG_DIR = REPORT_DIR / "figures"

NAVY = RGBColor(0x1B, 0x36, 0x5D)
DARK_GRAY = RGBColor(0x22, 0x22, 0x22)
MUTED_GRAY = RGBColor(0x55, 0x55, 0x55)


def set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_table_borders(table, color: str = "BFBFBF", sz: str = "4") -> None:
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def add_page_number_footer(section) -> None:
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_pre = p.add_run("Trang ")
    run_pre.font.name = "Times New Roman"
    run_pre.font.size = Pt(11)
    run_pre.font.color.rgb = MUTED_GRAY

    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")

    r = p.add_run()
    r.font.name = "Times New Roman"
    r.font.size = Pt(11)
    r.font.color.rgb = MUTED_GRAY
    r._r.append(fld_begin)
    r._r.append(instr)
    r._r.append(fld_sep)
    r._r.append(fld_end)


def add_toc_field(doc: Document) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = 'TOC \\o "1-3" \\h \\z \\u'
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    placeholder = p.add_run(
        "[Mục lục tự động: Mở file trong Microsoft Word, nhấn chuột phải vào dòng này và chọn Update Field -> Update entire table]"
    )
    placeholder.font.name = "Times New Roman"
    placeholder.font.size = Pt(12)
    placeholder.font.italic = True
    placeholder.font.color.rgb = MUTED_GRAY
    run_end = p.add_run()
    run_end._r.append(fld_end)


def add_cover_page(doc: Document) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Cm(15.5)
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'  <w:top w:val="double" w:sz="18" w:space="12" w:color="1B365D"/>'
        f'  <w:left w:val="double" w:sz="18" w:space="12" w:color="1B365D"/>'
        f'  <w:bottom w:val="double" w:sz="18" w:space="12" w:color="1B365D"/>'
        f'  <w:right w:val="double" w:sz="18" w:space="12" w:color="1B365D"/>'
        f"</w:tcBorders>"
    )
    tcPr.append(borders)
    margins = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'  <w:top w:w="500" w:type="dxa"/>'
        f'  <w:bottom w:w="500" w:type="dxa"/>'
        f'  <w:left w:w="400" w:type="dxa"/>'
        f'  <w:right w:w="400" w:type="dxa"/>'
        f"</w:tcMar>"
    )
    tcPr.append(margins)

    def cp(text: str, size: int = 13, bold: bool = False, italic: bool = False,
           color=DARK_GRAY, align=WD_ALIGN_PARAGRAPH.CENTER, space_before: int = 0, space_after: int = 6):
        p = cell.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = 1.3
        r = p.add_run(text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = color
        return p

    cell.paragraphs[0]._element.getparent().remove(cell.paragraphs[0]._element)

    cp("BỘ GIÁO DỤC VÀ ĐÀO TẠO", size=13, bold=True)
    cp("TRƯỜNG ĐẠI HỌC [TÊN TRƯỜNG CỦA BẠN]", size=14, bold=True, color=NAVY)
    cp("KHOA CÔNG NGHỆ THÔNG TIN", size=13, bold=True, space_after=18)
    cp("────────── ✦ ──────────", size=12, color=NAVY, space_after=30)

    cp("BÁO CÁO ĐỒ ÁN TỐT NGHIỆP", size=18, bold=True, color=NAVY, space_after=8)
    cp("NGÀNH: [KHOA HỌC DỮ LIỆU / CÔNG NGHỆ THÔNG TIN]", size=13, bold=True, space_after=28)

    cp("ĐỀ TÀI:", size=13, bold=True, space_after=8)
    cp(
        "NGHIÊN CỨU VÀ XÂY DỰNG HỆ THỐNG GỢI Ý VIỆC LÀM LAI\n"
        "THEO KIẾN TRÚC ĐA TẦNG KẾT HỢP TRANSFORMER\n"
        "VÀ MẠNG NƠ-RON ĐỒ THỊ (GNN)",
        size=16,
        bold=True,
        color=NAVY,
        space_after=10,
    )
    cp(
        "(A Multi-Stage Hybrid Job Recommendation System Combining\n"
        "Transformer Embeddings and Graph Neural Networks)",
        size=12,
        italic=True,
        color=MUTED_GRAY,
        space_after=48,
    )

    info_lines = [
        ("Giảng viên hướng dẫn:", "[Học hàm, Học vị. Họ và tên GVHD]"),
        ("Sinh viên thực hiện:", "[Họ và tên sinh viên]"),
        ("Mã số sinh viên:", "[MSSV]"),
        ("Lớp:", "[Tên lớp]"),
    ]
    for label, val in info_lines:
        p = cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Cm(2.2)
        p.paragraph_format.space_after = Pt(6)
        r1 = p.add_run(f"{label:<24} ")
        r1.font.name = "Times New Roman"
        r1.font.size = Pt(13)
        r1.font.bold = True
        r2 = p.add_run(val)
        r2.font.name = "Times New Roman"
        r2.font.size = Pt(13)

    cp("", space_before=60)
    cp("[ĐÀ NẴNG / TP. HỒ CHÍ MINH / HÀ NỘI], THÁNG 11 NĂM 2026", size=13, bold=True, space_after=0)
    doc.add_page_break()


def add_heading_chapter(doc: Document, title: str) -> None:
    p = doc.add_heading(title, level=1)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(12)
    for r in p.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(15)
        r.font.bold = True
        r.font.color.rgb = NAVY


def add_heading_sec(doc: Document, title: str, level: int = 2) -> None:
    p = doc.add_heading(title, level=level)
    p.paragraph_format.space_before = Pt(10 if level == 2 else 6)
    p.paragraph_format.space_after = Pt(6)
    for r in p.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(14 if level == 2 else 13)
        r.font.bold = True
        r.font.italic = level == 3
        r.font.color.rgb = NAVY if level == 2 else DARK_GRAY


def add_body(doc: Document, text: str, bold_prefix: str | None = None, indent: bool = True) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(6)
    if indent:
        p.paragraph_format.first_line_indent = Cm(1.0)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = "Times New Roman"
        rb.font.size = Pt(13)
        rb.font.bold = True
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(13)


def add_formula(doc: Document, formula: str, eq_num: str) -> None:
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = tbl.rows[0].cells
    c0.width = Cm(13.5)
    c1.width = Cm(2.0)

    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(4)
    p0.paragraph_format.space_after = Pt(4)
    r0 = p0.add_run(formula)
    r0.font.name = "Times New Roman"
    r0.font.size = Pt(12.5)
    r0.font.italic = True

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_before = Pt(4)
    p1.paragraph_format.space_after = Pt(4)
    r1 = p1.add_run(f"({eq_num})")
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(12)


def add_bullet(doc: Document, text: str) -> None:
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(13)


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    caption: str,
    highlight_last_row: bool = False,
) -> None:
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(8)
    p_cap.paragraph_format.space_after = Pt(4)
    rc = p_cap.add_run(caption)
    rc.font.name = "Times New Roman"
    rc.font.size = Pt(12)
    rc.font.bold = True
    rc.font.italic = True

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    hdr_cells = tbl.rows[0].cells
    for i, h in enumerate(headers):
        set_cell_shading(hdr_cells[i], "1B365D")
        hdr_cells[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = hdr_cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(h)
        r.font.name = "Times New Roman"
        r.font.size = Pt(11)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for r_idx, row_data in enumerate(rows):
        cells = tbl.rows[r_idx + 1].cells
        is_last = highlight_last_row and (r_idx == len(rows) - 1)
        bg = "E8F0FE" if is_last else ("F7F9FC" if r_idx % 2 == 1 else "FFFFFF")
        for c_idx, val in enumerate(row_data):
            set_cell_shading(cells[c_idx], bg)
            cells[c_idx].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cells[c_idx].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            r = p.add_run(str(val))
            r.font.name = "Times New Roman"
            r.font.size = Pt(11)
            r.font.bold = is_last


def add_figure(doc: Document, img_path: Path | None, caption: str, width_cm: float = 14.5) -> None:
    if not img_path or not img_path.exists():
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(8)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.add_run().add_picture(str(img_path), width=Cm(width_cm))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(8)
    r = p_cap.add_run(caption)
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    r.font.italic = True


def generate_architecture_diagram() -> Path:
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    fig, ax = plt.subplots(figsize=(10.5, 5.4), dpi=200)
    ax.set_xlim(0, 10.5)
    ax.set_ylim(0, 5.4)
    ax.axis("off")

    def draw_box(x, y, w, h, title, body, fc="#E8F0FE", ec="#1B365D", title_color="#1B365D"):
        rect = patches.FancyBboxPatch(
            (x, y), w, h, boxstyle="round,pad=0.08,rounding_size=0.12",
            facecolor=fc, edgecolor=ec, linewidth=1.5
        )
        ax.add_patch(rect)
        ax.text(x + w / 2, y + h - 0.25, title, ha="center", va="top", fontsize=9.2, fontweight="bold", color=title_color)
        ax.text(x + w / 2, y + h / 2 - 0.14, body, ha="center", va="center", fontsize=8.0, color="#222222", linespacing=1.35)

    def arrow(x1, y1, x2, y2):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle="->", color="#1B365D", lw=1.6))

    ax.text(5.25, 5.15, "KIẾN TRÚC HỆ GỢI Ý VIỆC LÀM LAI ĐA TẦNG (HYBRID CASCADE 3 TẦNG)",
            ha="center", va="center", fontsize=11.5, fontweight="bold", color="#1B365D")

    draw_box(0.2, 3.25, 2.0, 1.45, "Dữ liệu Nội dung", "Hồ sơ User (CV, History)\n& 285.155 JD (Title,\nRequirements, Desc)", fc="#F7F9FC", ec="#4A6FA5")
    draw_box(0.2, 1.15, 2.0, 1.45, "Dữ liệu Tương tác", "254.931 lượt Apply\n(Đồ thị hai phía\nUser - Job)", fc="#FFF4E5", ec="#D97706", title_color="#B45309")

    stage1_bg = patches.FancyBboxPatch((2.55, 0.7), 2.35, 4.15, boxstyle="round,pad=0.08,rounding_size=0.15",
                                       facecolor="#F0F5FF", edgecolor="#2E75B6", linestyle="--", linewidth=1.3)
    ax.add_patch(stage1_bg)
    ax.text(3.725, 4.65, "TẦNG 1: RECALL\n(285K -> ~200-300 jobs)", ha="center", va="top", fontsize=8.8, fontweight="bold", color="#1B365D")
    draw_box(2.72, 3.05, 2.0, 1.05, "Kênh Transformer", "SBERT Bi-Encoder (384d)\n+ FAISS IndexFlatIP\n(Top-150 ngữ nghĩa)", fc="#FFFFFF", ec="#2E75B6")
    draw_box(2.72, 1.72, 2.0, 1.05, "Kênh GNN (LightGCN)", "Lan truyền 2 tầng (64d)\nHuấn luyện BPR Loss\n(Top-150 cộng tác)", fc="#FFFFFF", ec="#D97706", title_color="#B45309")
    draw_box(2.72, 0.85, 2.0, 0.65, "Cold-Start Switching", "Warm: SBERT U LightGCN\nCold: Chỉ SBERT (GNN=0)", fc="#E6F4EA", ec="#1E8E3E", title_color="#137333")

    draw_box(5.3, 1.55, 2.25, 2.55, "TẦNG 2: RANKING\n(~250 -> Top 30)",
             "Trích xuất 7 đặc trưng:\n• sbert_sim, lgcn_score\n• same_city, same_state\n• job_pop_log, user_exp\n• is_warm_user\n\nLightGBM (200 cây GBDT)\n+ Giải thích SHAP",
             fc="#E8F0FE", ec="#1B365D")

    draw_box(7.95, 2.4, 2.3, 1.7, "TẦNG 3: RE-RANKING\n(Top 30 -> Top 10)",
             "• Time Decay (ưu tiên tin mới)\n• Diversity Cap (tối đa 2 tin\n  trùng tiêu đề / công ty)",
             fc="#F3E8FD", ec="#7B1FA2", title_color="#6A1B9A")
    draw_box(7.95, 1.0, 2.3, 1.0, "ĐẦU RA CUỐI CÙNG",
             "Top-10 Việc làm gợi ý\n(Latency: 29,5 ms/user)",
             fc="#1B365D", ec="#1B365D", title_color="#FFFFFF")
    ax.texts[-1].set_color("#FFFFFF")

    arrow(2.22, 3.9, 2.70, 3.6)
    arrow(2.22, 1.9, 2.70, 2.2)
    arrow(4.92, 2.82, 5.28, 2.82)
    arrow(7.57, 3.15, 7.93, 3.15)
    arrow(9.1, 2.38, 9.1, 2.04)

    out_path = FIG_DIR / "fig_cascade_architecture.png"
    plt.tight_layout()
    plt.savefig(out_path, bbox_inches="tight")
    plt.close()
    return out_path


def generate_charts(metrics_payload: dict | None) -> tuple[Path | None, Path | None]:
    if not metrics_payload:
        return None, None
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    m = metrics_payload["metrics"]
    labels_map = {
        "B1_Popularity": "Popularity",
        "B2_TFIDF": "TF-IDF",
        "B3_Transformer_SBERT": "SBERT",
        "B4_GNN_LightGCN": "LightGCN",
        "Proposed_Cascade_Stage2": "Cascade S2",
        "Proposed_Cascade_Full_3Stage": "Cascade Full\n(Đề xuất)",
    }
    keys = [k for k in labels_map if k in m]
    x_labels = [labels_map[k] for k in keys]
    x = np.arange(len(keys))
    w = 0.26

    ndcg = [m[k]["all"]["NDCG@10"] for k in keys]
    rec = [m[k]["all"]["Recall@10"] for k in keys]
    mrr = [m[k]["all"]["MRR@10"] for k in keys]

    plt.figure(figsize=(8.5, 4.3), dpi=180)
    plt.bar(x - w, ndcg, width=w, label="NDCG@10", color="#1B365D")
    plt.bar(x, rec, width=w, label="Recall@10", color="#2E75B6")
    plt.bar(x + w, mrr, width=w, label="MRR@10", color="#5B9BD5")
    plt.xticks(x, x_labels, fontsize=9)
    plt.ylabel("Giá trị chỉ số (@10)", fontsize=10)
    plt.title("So sánh hiệu năng các mô hình trên tập đánh giá tổng (ALL - 3.000 users)", fontsize=11, fontweight="bold")
    plt.grid(axis="y", linestyle="--", alpha=0.4)
    plt.legend()
    plt.tight_layout()
    fig1 = FIG_DIR / "fig_all_comparison.png"
    plt.savefig(fig1)
    plt.close()

    warm_ndcg = [m[k]["warm"]["NDCG@10"] for k in keys]
    cold_ndcg = [m[k]["cold"]["NDCG@10"] for k in keys]

    plt.figure(figsize=(8.5, 4.3), dpi=180)
    w2 = 0.35
    plt.bar(x - w2 / 2, warm_ndcg, width=w2, label="Warm Users (1.657)", color="#1B365D")
    plt.bar(x + w2 / 2, cold_ndcg, width=w2, label="Cold-Start Users (1.343)", color="#ED7D31")
    plt.xticks(x, x_labels, fontsize=9)
    plt.ylabel("NDCG@10", fontsize=10)
    plt.title("So sánh NDCG@10 giữa nhóm Warm Users và Cold-Start Users", fontsize=11, fontweight="bold")
    plt.grid(axis="y", linestyle="--", alpha=0.4)
    plt.legend()
    plt.tight_layout()
    fig2 = FIG_DIR / "fig_warm_vs_cold.png"
    plt.savefig(fig2)
    plt.close()

    return fig1, fig2


def build_report() -> Path:
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    metrics_path = OUT_DATA_DIR / "careerbuilder_metrics.json"
    metrics_payload = json.loads(metrics_path.read_text(encoding="utf-8")) if metrics_path.exists() else None
    fig_arch = generate_architecture_diagram()
    fig1, fig2 = generate_charts(metrics_payload)

    doc = Document()

    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.left_margin = Cm(3.5)
        sec.right_margin = Cm(2.0)
        sec.top_margin = Cm(2.5)
        sec.bottom_margin = Cm(2.5)
        sec.different_first_page_header_footer = True
        add_page_number_footer(sec)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(13)

    # === 1. TRANG BÌA ===
    add_cover_page(doc)

    # === 2. LỜI CAM ĐOAN ===
    add_heading_chapter(doc, "LỜI CAM ĐOAN")
    add_body(
        doc,
        "Tôi xin cam đoan báo cáo đồ án tốt nghiệp này là kết quả quá trình nghiên cứu và thực hiện của bản thân tôi dưới sự hướng dẫn của [Học hàm, Học vị. Họ và tên Giảng viên hướng dẫn]. Toàn bộ mã nguồn, kết quả thực nghiệm và số liệu trình bày trong báo cáo đều được tôi trực tiếp chạy kiểm chứng trên các tập dữ liệu CareerBuilder 2012, medajob và VietJobs. Các tài liệu tham khảo đã được trích dẫn đầy đủ và rõ ràng.",
    )
    p_sign = doc.add_paragraph()
    p_sign.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sign.paragraph_format.space_before = Pt(24)
    r_s = p_sign.add_run("[Địa phương], ngày ... tháng ... năm 2026\nSinh viên thực hiện\n\n\n[Họ và tên sinh viên]")
    r_s.font.name = "Times New Roman"
    r_s.font.size = Pt(13)
    r_s.font.italic = True
    doc.add_page_break()

    # === 3. LỜI CẢM ƠN ===
    add_heading_chapter(doc, "LỜI CẢM ƠN")
    add_body(
        doc,
        "Để hoàn thành đồ án tốt nghiệp này, trước hết em xin gửi lời cảm ơn chân thành đến [Học hàm, Học vị. Họ và tên GVHD]. Trong suốt thời gian làm bài, thầy/cô đã dành nhiều thời gian hướng dẫn, góp ý về hướng tiếp cận mô hình cũng như chỉ ra những thiếu sót để em kịp thời điều chỉnh.",
    )
    add_body(
        doc,
        "Em cũng xin cảm ơn quý thầy cô Khoa Công nghệ Thông tin, Trường Đại học [Tên Trường] đã truyền đạt nhiều kiến thức nền tảng hữu ích trong suốt những năm đại học. Cuối cùng, em cảm ơn gia đình và bạn bè đã luôn động viên, hỗ trợ để em hoàn thành báo cáo đúng thời hạn.",
    )
    doc.add_page_break()

    # === 4. TÓM TẮT ĐỒ ÁN ===
    add_heading_chapter(doc, "TÓM TẮT ĐỒ ÁN")
    add_body(
        doc,
        "Trong các hệ thống tuyển dụng trực tuyến, việc gợi ý việc làm phù hợp cho ứng viên gặp nhiều khó khăn hơn hẳn so với gợi ý phim ảnh hay sản phẩm thương mại điện tử. Dữ liệu tương tác thường rất thưa, tin tuyển dụng có thời hạn ngắn và tỷ lệ người dùng mới chưa có lịch sử ứng tuyển (Cold-Start) chiếm gần một nửa lượng truy cập. Nếu chỉ áp dụng lọc cộng tác truyền thống thì hệ thống gần như không đưa ra được gợi ý cho người dùng mới, còn lọc theo nội dung đơn thuần lại bỏ qua kinh nghiệm hành vi của cộng đồng cũng như các ràng buộc về địa điểm và thời gian đăng tin.",
    )
    add_body(
        doc,
        "Trong đồ án này, tôi xây dựng một hệ gợi ý việc làm lai theo mô hình phễu 3 tầng (Cascade). Ở tầng đầu tiên (Recall), hệ thống kết hợp hai nguồn tìm kiếm là biểu diễn ngữ nghĩa từ Transformer (SBERT kết hợp FAISS) và đồ thị hành vi từ mạng nơ-ron đồ thị LightGCN, kèm theo cơ chế chuyển mạch tự động cho người dùng mới. Ở tầng thứ hai (Ranking), mô hình LightGBM được huấn luyện trên 7 đặc trưng gồm điểm ngữ nghĩa, điểm đồ thị, mức độ khớp địa lý, kinh nghiệm và độ phổ biến để dự đoán xác suất ứng tuyển, đồng thời dùng SHAP để kiểm tra mức ảnh hưởng của từng đặc trưng. Tầng cuối cùng (Re-ranking) điều chỉnh lại thứ hạng dựa trên độ mới của tin tuyển dụng và hạn chế các tin trùng lặp trong danh sách Top-10.",
    )
    add_body(
        doc,
        "Kết quả thử nghiệm trên tập dữ liệu chuẩn CareerBuilder 2012 (Window 1 với 285.155 việc làm, chia tập theo mốc thời gian) cho thấy mô hình đề xuất đạt NDCG@10 là 0.0485, tăng 40,4% so với LightGCN chạy độc lập, với tốc độ xử lý trung bình 29,5 ms cho mỗi người dùng. Riêng với nhóm ứng viên mới chưa có tương tác, hệ thống vẫn đạt NDCG@10 gấp 9,3 lần so với SBERT thuần trong khi LightGCN cho kết quả bằng 0. Bên cạnh phần thực nghiệm trên dữ liệu tiếng Anh, đồ án cũng xây dựng một giao diện demo bằng Streamlit trên kho 13.471 việc làm tiếng Việt tổng hợp từ medajob và VietJobs.",
    )
    add_body(doc, "Gợi ý việc làm, Hệ gợi ý lai, Kiến trúc Cascade 3 tầng, Transformer, LightGCN, LightGBM, Cold-Start, SHAP.", bold_prefix="Từ khóa: ", indent=False)
    doc.add_page_break()

    # === 5. MỤC LỤC & DANH MỤC ===
    add_heading_chapter(doc, "MỤC LỤC")
    add_toc_field(doc)
    doc.add_page_break()

    add_heading_chapter(doc, "DANH MỤC CÁC CHỮ VIẾT TẮT")
    add_styled_table(
        doc,
        headers=["Chữ viết tắt", "Tiếng Anh đầy đủ", "Giải thích tiếng Việt"],
        rows=[
            ["CBF", "Content-Based Filtering", "Lọc dựa trên nội dung"],
            ["CF", "Collaborative Filtering", "Lọc cộng tác"],
            ["GNN", "Graph Neural Network", "Mạng nơ-ron đồ thị"],
            ["LightGCN", "Light Graph Convolution Network", "Mạng tích chập đồ thị nhẹ cho hệ gợi ý"],
            ["SBERT", "Sentence-BERT", "Mô hình Transformer mã hóa câu/đoạn văn bản"],
            ["FAISS", "Facebook AI Similarity Search", "Thư viện tìm kiếm vector tương đồng tốc độ cao"],
            ["GBDT", "Gradient Boosted Decision Trees", "Cây quyết định tăng cường độ dốc (LightGBM)"],
            ["BPR", "Bayesian Personalized Ranking", "Hàm mất mát xếp hạng cá nhân hóa theo cặp"],
            ["SHAP", "SHapley Additive exPlanations", "Phương pháp giải thích mức độ đóng góp đặc trưng"],
            ["NDCG@K", "Normalized Discounted Cumulative Gain", "Độ đo chất lượng xếp hạng chuẩn hóa tại Top-K"],
            ["MRR@K", "Mean Reciprocal Rank", "Trung bình nghịch đảo thứ hạng kết quả đúng đầu tiên"],
        ],
        caption="Bảng 0.1. Danh mục các từ viết tắt sử dụng trong báo cáo",
    )
    doc.add_page_break()

    # === MỞ ĐẦU ===
    add_heading_chapter(doc, "MỞ ĐẦU")
    add_heading_sec(doc, "1. Lý do chọn đề tài", level=2)
    add_body(
        doc,
        "Hiện nay, phần lớn ứng viên tìm việc đều thông qua các cổng tuyển dụng trực tuyến như LinkedIn, CareerBuilder, TopCV hay ITviec. Lượng tin tuyển dụng được đăng mới mỗi ngày rất lớn, khiến người tìm việc tốn nhiều công sức nếu chỉ lọc thủ công bằng từ khóa. Cách tìm kiếm theo từ khóa cứng cũng dễ bỏ sót những công việc có cùng bản chất nhưng đặt tên chức danh khác nhau.",
    )
    add_body(
        doc,
        "Về mặt kỹ thuật, xây dựng một hệ gợi ý việc làm hiệu quả không hề đơn giản. Các mô hình lọc cộng tác hay mạng nơ-ron đồ thị học tốt thói quen ứng tuyển của người dùng cũ, nhưng lại hoàn toàn bó tay khi gặp ứng viên mới tạo tài khoản hoặc tin tuyển dụng vừa mới đăng. Ngược lại, nếu chỉ so khớp văn bản CV với mô tả công việc bằng TF-IDF hay Transformer thì hệ thống lại thiếu thông tin về xu hướng ứng tuyển thực tế và hay gợi ý những tin ở xa khu vực sinh sống. Xuất phát từ thực tế đó, tôi chọn đề tài nghiên cứu và xây dựng hệ gợi ý việc làm lai theo kiến trúc đa tầng, kết hợp đồng thời ngữ nghĩa văn bản từ Transformer, quan hệ đồ thị từ LightGCN và mô hình xếp hạng LightGBM.",
    )
    add_heading_sec(doc, "2. Mục tiêu và phạm vi nghiên cứu", level=2)
    add_body(doc, "Đồ án tập trung giải quyết ba mục tiêu cụ thể sau:")
    add_bullet(doc, "Khảo sát đặc điểm bài toán gợi ý việc làm và tiền xử lý ba tập dữ liệu thực tế gồm CareerBuilder 2012 (dữ liệu chuẩn quốc tế), medajob và VietJobs (dữ liệu tuyển dụng Việt Nam).")
    add_bullet(doc, "Thiết kế, cài đặt hệ gợi ý lai theo mô hình Cascade 3 tầng gồm tầng truy hồi đa kênh (Transformer kết hợp LightGCN và cơ chế chuyển mạch Cold-Start), tầng xếp hạng đa đặc trưng bằng LightGBM có giải thích SHAP, và tầng hậu xử lý ưu tiên tin mới cùng độ đa dạng.")
    add_bullet(doc, "Đánh giá định lượng mô hình trên tập dữ liệu chia theo thời gian (so sánh với 4 mô hình cơ sở, tách riêng nhóm người dùng cũ và mới, đo độ trễ suy luận), sau đó xây dựng một ứng dụng demo bằng Streamlit chạy trên kho việc làm tiếng Việt.")

    add_heading_sec(doc, "3. Bố cục báo cáo", level=2)
    add_body(
        doc,
        "Báo cáo được chia thành 5 chương chính. Chương 1 trình bày đặc thù của bài toán gợi ý việc làm và cơ sở lý thuyết của các thuật toán sử dụng. Chương 2 mô tả quá trình phân tích, làm sạch và chia tập cho ba bộ dữ liệu. Chương 3 đi sâu vào thiết kế chi tiết từng tầng trong kiến trúc Cascade đề xuất. Chương 4 trình bày kết quả thực nghiệm, so sánh các mô hình và phân tích nguyên nhân. Cuối cùng, Chương 5 giới thiệu giao diện demo trên dữ liệu tiếng Việt trước khi rút ra kết luận chung.",
    )
    doc.add_page_break()

    # =========================================================================
    # CHƯƠNG 1: TỔNG QUAN VÀ CƠ SỞ LÝ THUYẾT
    # =========================================================================
    add_heading_chapter(doc, "CHƯƠNG 1. TỔNG QUAN VÀ CƠ SỞ LÝ THUYẾT")

    add_heading_sec(doc, "1.1. Đặc thù của bài toán gợi ý việc làm", level=2)
    add_body(
        doc,
        "Khi bắt tay vào tìm hiểu các hệ thống gợi ý, ta dễ nhận thấy bài toán tuyển dụng có nhiều điểm khác biệt so với gợi ý phim ảnh trên Netflix hay gợi ý hàng hóa trên các sàn thương mại điện tử. Chính những khác biệt này khiến việc áp dụng nguyên mẫu các thuật toán truyền thống thường không đem lại kết quả như mong đợi.",
    )
    add_body(
        doc,
        "Thứ nhất là vấn đề khởi động lạnh (Cold-Start) diễn ra rất thường xuyên. Một ứng viên sau khi tìm được việc làm phù hợp thường sẽ rời bỏ nền tảng, trong khi lượng tài khoản mới đăng ký lại tăng liên tục. Ở phía nhà tuyển dụng, tin đăng mới xuất hiện mỗi giờ và đóng lại chỉ sau khoảng một đến bốn tuần khi đã nhận đủ hồ sơ. Do đó, dữ liệu tương tác giữa người dùng và công việc luôn ở trạng thái cực kỳ thưa, và tỷ lệ người dùng chưa từng có lịch sử ứng tuyển thường chiếm gần một nửa lượng truy cập thực tế.",
    )
    add_body(
        doc,
        "Thứ hai là tính nhạy cảm cao với các ràng buộc ngữ cảnh. Khi xem phim, người dùng ít quan tâm bộ phim đó quay ở đâu. Nhưng khi tìm việc, khoảng cách địa lý, mức lương kỳ vọng và số năm kinh nghiệm lại là những điều kiện tiên quyết. Hai tin tuyển dụng có nội dung công việc gần như giống hệt nhau nhưng đặt tại hai thành phố cách xa nhau sẽ mang lại xác suất ứng tuyển khác nhau hoàn toàn. Ngoài ra, phản hồi trong tuyển dụng chủ yếu là phản hồi ngầm (xem tin, lưu tin, nộp hồ sơ) và mỗi vị trí chỉ tuyển một số lượng người nhất định chứ không thể gợi ý ồ ạt cho tất cả mọi người.",
    )

    add_styled_table(
        doc,
        headers=["Tiêu chí", "Gợi ý Phim / Thương mại điện tử", "Gợi ý Việc làm (Job RecSys)"],
        rows=[
            ["Vòng đời mục (Item)", "Dài (nhiều tháng đến nhiều năm)", "Ngắn (thường từ vài ngày đến vài tuần)"],
            ["Tỷ lệ Cold-Start", "Trung bình", "Rất cao ở cả ứng viên mới lẫn tin đăng mới"],
            ["Ràng buộc địa lý, lương", "Ít ảnh hưởng", "Ảnh hưởng trực tiếp đến quyết định ứng tuyển"],
            ["Loại phản hồi", "Chấm điểm sao (Explicit) + Implicit", "Chủ yếu là Implicit (Xem, Lưu, Ứng tuyển)"],
            ["Khả năng gợi ý lặp", "Gợi ý cùng 1 sản phẩm cho rất nhiều người", "Giới hạn chỉ tiêu tuyển dụng cho mỗi vị trí"],
        ],
        caption="Bảng 1.1. So sánh đặc thù bài toán gợi ý việc làm với hệ gợi ý truyền thống",
    )

    add_heading_sec(doc, "1.2. Các phương pháp gợi ý và mô hình nền tảng", level=2)

    add_heading_sec(doc, "1.2.1. Biểu diễn văn bản bằng Transformer Bi-Encoder (SBERT) và FAISS", level=3)
    add_body(
        doc,
        "Cách tiếp cận lọc theo nội dung cổ điển thường dựa vào TF-IDF để đếm tần suất xuất hiện của từ khóa. Tuy nhiên, TF-IDF hoạt động dựa trên so khớp từ chính xác nên không nhận ra mối liên hệ giữa những cách diễn đạt đồng nghĩa, chẳng hạn giữa 'Data Analyst' và 'Chuyên viên phân tích dữ liệu', hoặc giữa các chức danh liên quan gần nhau.",
    )
    add_body(
        doc,
        "Sentence-BERT (SBERT) [3] khắc phục điểm yếu này bằng kiến trúc mạng Siamese Bi-Encoder dựa trên Transformer. Thay vì ghép cặp từng hồ sơ với từng tin tuyển dụng rồi đưa qua BERT (vốn rất chậm khi có hàng trăm nghìn tin), SBERT mã hóa độc lập văn bản hồ sơ ứng viên u và mô tả công việc j thành hai vector đặc có cùng số chiều d (ví dụ 384 chiều với mô hình all-MiniLM-L6-v2). Sau khi đi qua lớp Mean Pooling và chuẩn hóa độ dài đơn vị L2 (‖v‖₂ = 1), độ tương đồng ngữ nghĩa giữa u và j chỉ cần tính bằng tích vô hướng:",
    )
    add_formula(doc, "Sim_SBERT(u, j) = (v_u · v_j) / (‖v_u‖₂ · ‖v_j‖₂) = v_uᵀ · v_j", "1.1")
    add_body(
        doc,
        "Lợi thế lớn của Bi-Encoder là toàn bộ vector của kho việc làm có thể được tính sẵn một lần và lưu vào chỉ mục FAISS (IndexFlatIP) [6]. Khi một ứng viên gửi yêu cầu gợi ý, hệ thống chỉ cần mã hóa hồ sơ của người đó rồi tra cứu Top-K việc làm gần nhất trong FAISS chỉ trong vài mili-giây.",
    )

    add_heading_sec(doc, "1.2.2. Mạng nơ-ron đồ thị LightGCN và hàm mất mát BPR", level=3)
    add_body(
        doc,
        "Lịch sử ứng tuyển giữa tập người dùng U và tập việc làm J có thể xem như một đồ thị hai phía G = (U ∪ J, E), trong đó mỗi cạnh nối (u, j) biểu thị việc ứng viên u đã nộp hồ sơ vào công việc j. Trong các mô hình lọc cộng tác dựa trên đồ thị, LightGCN [2] được ưa chuộng nhờ thiết kế rất gọn. Nhóm tác giả chỉ ra rằng khi các đỉnh chỉ có ID mà không mang đặc trưng đầu vào phức tạp, việc dùng ma trận trọng số biến đổi tuyến tính và hàm kích hoạt phi tuyến như GCN truyền thống không những làm mô hình nặng hơn mà còn làm giảm độ chính xác.",
    )
    add_body(
        doc,
        "Vì vậy, LightGCN chỉ giữ lại bước lan truyền thông tin từ các đỉnh lân cận có chuẩn hóa đối xứng theo bậc đỉnh:",
    )
    add_formula(doc, "e_u^(k+1) = Σ_{j ∈ N_u} [ 1 / √(|N_u| · |N_j|) ] · e_j^(k)", "1.2")
    add_formula(doc, "e_j^(k+1) = Σ_{u ∈ N_j} [ 1 / √(|N_j| · |N_u|) ] · e_u^(k)", "1.3")
    add_body(
        doc,
        "Trong công thức trên, N_u là tập các việc làm ứng viên u đã nộp, còn N_j là tập những người đã nộp vào việc làm j. Hệ số chia cho căn bậc hai tích bậc đỉnh giúp giữ cho độ lớn vector không bị phình to ở những tin tuyển dụng quá phổ biến. Vector đại diện cuối cùng được lấy trung bình qua L tầng lan truyền (thường chọn L = 2 để học được quan hệ bậc hai mà chưa bị hiện tượng làm mịn quá mức):",
    )
    add_formula(doc, "e_u = (1 / (L + 1)) · Σ_{k=0}^{L} e_u^(k) ;    e_j = (1 / (L + 1)) · Σ_{k=0}^{L} e_j^(k)", "1.4")
    add_body(
        doc,
        "Điểm dự đoán tương hợp là tích vô hướng ŷ_{u,j} = e_uᵀ · e_j. Quá trình huấn luyện sử dụng hàm mất mát Bayesian Personalized Ranking (BPR Loss) [7], ép điểm của việc làm thực tế đã nộp j⁺ luôn cao hơn một việc làm ngẫu nhiên chưa nộp j⁻:",
    )
    add_formula(doc, "L_BPR = - Σ_{(u, j⁺, j⁻)} ln σ(ŷ_{u, j⁺} - ŷ_{u, j⁻}) + λ · ‖Θ^(0)‖₂²", "1.5")

    add_heading_sec(doc, "1.2.3. Xếp hạng với LightGBM và giải thích mô hình SHAP", level=3)
    add_body(
        doc,
        "LightGBM [4] là thuật toán cây quyết định tăng cường độ dốc (GBDT) nổi tiếng với tốc độ huấn luyện nhanh nhờ cơ chế gom nhóm tần suất (Histogram-based) và tách nhánh theo lá (Leaf-wise). Khi đưa vào tầng xếp hạng của hệ gợi ý, LightGBM có ưu thế rõ rệt trên dữ liệu dạng bảng vì nó tự học được các ngưỡng kết hợp phi tuyến giữa nhiều loại tín hiệu khác nhau như độ tương đồng văn bản, điểm đồ thị, vị trí địa lý và số năm kinh nghiệm.",
    )
    add_body(
        doc,
        "Để tránh tình trạng mô hình hoạt động như một hộp đen, đồ án dùng thêm thư viện SHAP [5]. Dựa trên giá trị Shapley trong lý thuyết trò chơi, SHAP cho biết cụ thể mỗi đặc trưng đã kéo xác suất dự đoán tăng lên hay giảm xuống bao nhiêu, qua đó giúp người xây dựng mô hình phát hiện sớm các hiện tượng lệch như phụ thuộc quá mức vào độ phổ biến.",
    )

    add_heading_sec(doc, "1.3. Kiến trúc hệ gợi ý lai đa tầng (Multi-Stage Cascade)", level=2)
    add_body(
        doc,
        "Theo tổng hợp của Burke [1], hệ gợi ý lai có thể kết hợp theo nhiều kiểu như tính tổng trọng số (Weighted), chuyển đổi theo điều kiện (Switching) hay xếp tầng nối tiếp (Cascade). Cần lưu ý rằng Cascade 3 tầng (Recall, Ranking, Re-ranking) là cách tổ chức luồng xử lý của toàn hệ thống, khác với khái niệm mô hình như Transformer hay GNN. Khi kho việc làm lên tới hàng trăm nghìn tin, việc tính đầy đủ mọi đặc trưng cho tất cả các cặp ứng viên và việc làm là quá chậm. Nhờ chia thành phễu 3 tầng, hệ thống vừa tận dụng được tốc độ truy hồi nhanh của FAISS và LightGCN ở tầng đầu, vừa giữ được độ chính xác cao khi chấm điểm chi tiết bằng LightGBM trên vài trăm ứng viên ở tầng sau.",
    )

    add_heading_sec(doc, "1.4. Các chỉ số đánh giá hệ gợi ý", level=2)
    add_body(
        doc,
        "Hiệu năng của hệ thống được đo trên danh sách Top-K việc làm gợi ý (K = 10 cho đầu ra cuối cùng và K = 200 cho tầng Recall) bằng bốn thước đo phổ biến cùng độ trễ trung bình mỗi truy vấn:",
    )
    add_formula(doc, "Precision@K = |R_u(K) ∩ T_u| / K ;      Recall@K = |R_u(K) ∩ T_u| / |T_u|", "1.6")
    add_formula(doc, "DCG@K = Σ_{i=1}^{K} rel_i / log₂(i + 1) ;      NDCG@K = DCG@K / IDCG@K", "1.7")
    add_formula(doc, "MRR@K = (1 / |U_test|) · Σ_{u ∈ U_test} (1 / rank_u)", "1.8")
    add_body(
        doc,
        "Ở đây R_u(K) là tập K việc làm mô hình gợi ý cho người dùng u, T_u là tập việc làm người đó thực sự ứng tuyển trong giai đoạn kiểm thử, rel_i nhận giá trị 1 nếu kết quả đứng thứ i là đúng và 0 nếu sai, còn rank_u là thứ hạng của kết quả đúng đầu tiên tìm thấy. Hai chỉ số NDCG@10 và MRR@10 được chú trọng nhất vì trong thực tế người dùng thường chỉ xem kỹ vài vị trí đầu trang.",
    )
    doc.add_page_break()

    # =========================================================================
    # CHƯƠNG 2: PHÂN TÍCH VÀ TIỀN XỬ LÝ DỮ LIỆU
    # =========================================================================
    add_heading_chapter(doc, "CHƯƠNG 2. PHÂN TÍCH VÀ TIỀN XỬ LÝ DỮ LIỆU")

    add_heading_sec(doc, "2.1. Bộ dữ liệu Benchmark CareerBuilder 2012 (Window 1)", level=2)
    add_body(
        doc,
        "CareerBuilder 2012 [8] là bộ dữ liệu công khai khá đầy đủ cho bài toán gợi ý việc làm, gồm thông tin ứng viên, lịch sử chức danh từng làm, nội dung tin tuyển dụng và nhật ký ứng tuyển chia làm 7 cửa sổ thời gian. Trong quá trình xử lý thực tế, tôi gặp hai vấn đề lớn cần tháo gỡ trước khi đưa vào huấn luyện.",
    )
    add_body(
        doc,
        "Vấn đề thứ nhất nằm ở tệp jobs.tsv có dung lượng tới 3,40 GB. Phần lớn dung lượng bị phình to là do nội dung mô tả chứa rất nhiều thẻ HTML thô và ký tự xuống dòng lỗi, khiến việc đọc thẳng toàn bộ tệp bằng pandas rất dễ gây tràn RAM. Tôi đã viết script 01_prepare_careerbuilder.py đọc dữ liệu theo từng lô 50.000 dòng, lọc lấy Window 1, gỡ bỏ thẻ HTML bằng biểu thức chính quy rồi cắt độ dài văn bản vừa khớp giới hạn đầu vào của Transformer. Sau khi lưu sang định dạng Parquet, bảng việc làm giảm dung lượng từ 3,40 GB xuống chỉ còn 93,57 MB, rất thuận tiện để tải lên Google Colab hoặc Kaggle.",
    )
    add_body(
        doc,
        "Vấn đề thứ hai liên quan đến cách chia tập huấn luyện và kiểm thử. Khi kiểm tra cột Split có sẵn của cuộc thi, tôi phát hiện toàn bộ người dùng ở nhóm Test đều không xuất hiện trong nhóm Train (tỷ lệ Cold-Start là 100%). Nếu giữ nguyên cách chia này thì không thể đánh giá hiệu quả của nhánh đồ thị LightGCN đối với nhóm người dùng đã có lịch sử. Do đó, tôi chia lại dữ liệu Window 1 theo mốc thời gian thực tế cutoff = 2012-04-08 00:00:00. Cách chia này vừa tránh được rò rỉ dữ liệu tương lai, vừa tạo ra tỷ lệ tự nhiên gồm 54,8% người dùng cũ (13.645 Warm Users) và 45,2% người dùng mới (11.272 Cold-Start Users) trong tổng số 24.917 người dùng kiểm thử.",
    )
    add_styled_table(
        doc,
        headers=["Bảng dữ liệu", "Số dòng sau xử lý", "Dung lượng Parquet", "Vai trò trong hệ thống"],
        rows=[
            ["cb_apps.parquet", "353.582 lượt apply", "4,42 MB", "Train (254.931) và Test (97.456) theo mốc 08/04/2012"],
            ["cb_jobs.parquet", "285.155 việc làm", "93,57 MB", "Nội dung JD đã xóa HTML, địa điểm, ngày đăng"],
            ["cb_users.parquet", "77.060 ứng viên", "1,47 MB", "Thông tin địa lý (City, State), học vấn, kinh nghiệm"],
            ["cb_user_history.parquet", "331.609 chức danh", "4,81 MB", "Chuỗi chức danh quá khứ ghép thành UserText"],
        ],
        caption="Bảng 2.1. Thống kê bộ dữ liệu CareerBuilder 2012 (Window 1) sau tiền xử lý",
    )

    add_heading_sec(doc, "2.2. Bộ dữ liệu thực tiễn tiếng Việt từ medajob và VietJobs", level=2)
    add_body(
        doc,
        "Để kiểm tra xem mô hình có áp dụng được vào dữ liệu việc làm tại Việt Nam hay không, tôi thu thập và đối chiếu hai nguồn dữ liệu trong nước là medajob và VietJobs.csv. Bộ medajob có sẵn cấu trúc bảng giống một trang web tuyển dụng thực tế với 1.471 tin hợp lệ và 93 hồ sơ ứng viên đầy đủ kỹ năng, mức lương mong muốn, địa điểm. Tuy nhiên, bảng tương tác của bộ này rất mỏng, chỉ có 56 lượt đánh giá và bảng lượt xem bị trống. Ngược lại, tệp VietJobs.csv nặng 98,3 MB chứa hàng trăm nghìn mô tả công việc tiếng Việt khá chi tiết nhưng lại không có dữ liệu người dùng.",
    )
    add_body(
        doc,
        "Nhận thấy hai nguồn này bổ sung tốt cho nhau, tôi viết script 02_prepare_vietnamese.py để chuẩn hóa và gộp chúng thành một kho dữ liệu thống nhất. Các bước làm sạch bao gồm đồng nhất tên tỉnh thành (quy các dạng 'TP.HCM', 'hcm', 'ho chi minh' về chung 'Hồ Chí Minh'), đổi toàn bộ mức lương về đơn vị triệu đồng mỗi tháng, tách danh sách kỹ năng về chữ thường và lọc lấy 12.000 tin chất lượng từ VietJobs gộp cùng 1.471 tin của medajob. Kết quả thu được bộ dữ liệu 13.471 việc làm tiếng Việt gọn nhẹ (16,11 MB) phục vụ trực tiếp cho giao diện demo.",
    )
    add_styled_table(
        doc,
        headers=["Tập dữ liệu tiếng Việt", "Số bản ghi", "Dung lượng", "Đặc điểm chính"],
        rows=[
            ["vn_jobs.parquet", "13.471 việc làm", "16,11 MB", "Gộp 1.471 tin medajob và 12.000 tin VietJobs"],
            ["vn_users.parquet", "93 hồ sơ ứng viên", "0,03 MB", "Có sẵn kỹ năng, lương kỳ vọng, địa điểm, kinh nghiệm"],
            ["vn_ratings.parquet", "56 lượt đánh giá", "< 0,01 MB", "Dữ liệu tương tác rất thưa, đại diện cho Cold-Start thực tế"],
        ],
        caption="Bảng 2.2. Thống kê kho dữ liệu tuyển dụng tiếng Việt sau hợp nhất",
    )
    doc.add_page_break()

    # =========================================================================
    # CHƯƠNG 3: THIẾT KẾ KIẾN TRÚC HỆ GỢI Ý VIỆC LÀM LAI ĐA TẦNG
    # =========================================================================
    add_heading_chapter(doc, "CHƯƠNG 3. THIẾT KẾ KIẾN TRÚC HỆ GỢI Ý VIỆC LÀM LAI ĐA TẦNG")

    add_heading_sec(doc, "3.1. Kiến trúc tổng thể Hybrid Cascade 3 tầng", level=2)
    add_body(
        doc,
        "Luồng xử lý của toàn hệ thống được tổ chức theo mô hình phễu 3 tầng như minh họa ở Hình 3.1. Ý tưởng chính là không bắt một mô hình duy nhất phải gánh toàn bộ công việc từ lọc thô đến xếp hạng tinh. Tầng 1 chịu trách nhiệm lọc nhanh từ 285.155 tin xuống còn khoảng 200 đến 300 việc làm tiềm năng để không bỏ sót lựa chọn đúng. Tầng 2 tính toán đầy đủ các đặc trưng so khớp và dùng LightGBM rút gọn xuống Top-30. Cuối cùng, Tầng 3 tinh chỉnh thứ hạng theo yếu tố thời gian và độ đa dạng để trả về Top-10 hiển thị cho người dùng.",
    )
    add_figure(doc, fig_arch, "Hình 3.1. Sơ đồ kiến trúc tổng thể Hệ gợi ý việc làm lai Cascade 3 tầng", width_cm=15.2)

    add_heading_sec(doc, "3.2. Tầng 1: Truy hồi đa kênh (Recall) và cơ chế chuyển mạch Cold-Start", level=2)
    add_body(
        doc,
        "Ở tầng đầu tiên, hệ thống chạy song song hai kênh tìm kiếm độc lập. Kênh thứ nhất dựa trên ngữ nghĩa văn bản: tôi ghép tối đa 5 chức danh gần nhất trong lịch sử làm việc cùng chuyên ngành và bằng cấp để tạo đoạn mô tả hồ sơ ứng viên (UserText), đồng thời ghép tiêu đề, yêu cầu và mô tả công việc thành JobText. Mô hình sentence-transformers/all-MiniLM-L6-v2 mã hóa toàn bộ văn bản sang vector 384 chiều chuẩn hóa L2 và đưa vào FAISS IndexFlatIP để lấy nhanh Top-150 tin gần nghĩa nhất.",
    )
    add_body(
        doc,
        "Kênh thứ hai khai thác lịch sử ứng tuyển thông qua đồ thị hai phía User - Job xây dựng từ 254.931 lượt nộp đơn trong tập Train. Mô hình LightGCN được thiết lập với vector nhúng 64 chiều, 2 tầng lan truyền và huấn luyện trong 25 epoch bằng thuật toán Adam (learning rate = 0.01, batch size = 4.096, hệ số điều chuẩn 10⁻⁴) tối ưu hàm mất mát BPR. Sau khi huấn luyện xong, các vector việc làm cũng được lập chỉ mục FAISS để truy vấn Top-150 việc làm cộng tác.",
    )
    add_body(
        doc,
        "Điểm then chốt nối hai kênh này là cơ chế chuyển mạch Cold-Start Switching. Trước khi gộp ứng viên, hệ thống kiểm tra xem mã người dùng có nằm trong tập đỉnh của đồ thị Train hay không. Nếu là người dùng cũ (Warm), hệ thống hợp nhất danh sách ứng viên từ cả SBERT và LightGCN (tối đa khoảng 300 việc làm) và tính bổ sung điểm SBERT cho những tin lấy từ nhánh đồ thị. Ngược lại, nếu là người dùng mới (Cold-Start), nhánh LightGCN được ngắt hoàn toàn (đặt lgcn_score = 0.0) để hệ thống dựa vào kênh ngữ nghĩa mà không bị nhiễu.",
    )

    add_heading_sec(doc, "3.3. Tầng 2: Xếp hạng đa đặc trưng bằng LightGBM", level=2)
    add_body(
        doc,
        "Danh sách vài trăm việc làm thu được từ Tầng 1 mới chỉ phản ánh riêng lẻ độ giống nhau về văn bản hoặc hành vi. Để tổng hợp thêm các yếu tố ngữ cảnh quan trọng như địa điểm và kinh nghiệm, tôi xây dựng mô hình xếp hạng Tầng 2 bằng LightGBM. Dữ liệu huấn luyện cho tầng này được lấy từ tập Train: mỗi lượt ứng tuyển thật (nhãn 1) đi kèm với 4 việc làm lấy mẫu âm ngẫu nhiên (nhãn 0), tạo thành 125.000 mẫu huấn luyện. Mỗi cặp ứng viên và việc làm được mô tả qua 7 đặc trưng trình bày trong Bảng 3.1.",
    )
    add_body(
        doc,
        "Mô hình LGBMClassifier được huấn luyện với 200 cây quyết định, tốc độ học 0.05, tối đa 31 lá mỗi cây và tỷ lệ lấy mẫu con 0.8 để hạn chế quá khớp. Một điểm rất hay của việc đưa biến cờ is_warm_user vào tập đặc trưng là các cây quyết định sẽ tự động tách nhánh xử lý riêng: với nhánh người dùng cũ, mô hình phối hợp điểm LightGCN với SBERT và địa lý; còn với nhánh người dùng mới, mô hình dồn trọng số sang điểm SBERT, khớp thành phố/bang và độ phổ biến của tin.",
    )
    add_styled_table(
        doc,
        headers=["Tên đặc trưng", "Nhóm", "Ý nghĩa và vai trò trong mô hình"],
        rows=[
            ["sbert_sim", "Ngữ nghĩa", "Độ tương đồng Cosine từ Transformer Bi-Encoder giữa hồ sơ và JD"],
            ["lgcn_score", "Đồ thị GNN", "Điểm tích vô hướng User - Job từ LightGCN (bằng 0.0 nếu là Cold-Start)"],
            ["same_city", "Địa lý", "Nhận giá trị 1 nếu ứng viên và công việc cùng thành phố, ngược lại là 0"],
            ["same_state", "Địa lý", "Nhận giá trị 1 nếu ứng viên và công việc cùng tiểu bang/tỉnh thành"],
            ["job_pop_log", "Độ phổ biến", "Log(1 + số lượt apply trong tập Train) nhằm giảm độ lệch phân phối"],
            ["user_exp", "Hồ sơ", "Tổng số năm kinh nghiệm làm việc của ứng viên"],
            ["is_warm_user", "Chuyển mạch", "Giúp cây quyết định tự phân nhánh trọng số cho Warm và Cold-Start"],
        ],
        caption="Bảng 3.1. Bộ 7 đặc trưng đầu vào cho mô hình xếp hạng Tầng 2 (LightGBM)",
    )

    add_heading_sec(doc, "3.4. Tầng 3: Hậu xử lý nghiệp vụ (Re-ranking)", level=2)
    add_body(
        doc,
        "Từ Top-30 việc làm có xác suất cao nhất ở Tầng 2, Tầng 3 thực hiện hai bước điều chỉnh ngắn gọn nhưng sát với thực tế tuyển dụng trước khi chốt Top-10. Bước đầu tiên là áp dụng hệ số suy giảm theo độ tuổi của tin tuyển dụng (age_days tính bằng số ngày từ lúc đăng đến thời điểm gợi ý) nhằm ưu tiên các tin mới đăng:",
    )
    add_formula(doc, "FinalScore(u, j) = P_LGBM(u, j) × [ 0.9 + 0.1 / (1 + 0.01 · age_days) ]", "3.1")
    add_body(
        doc,
        "Bước thứ hai là bộ lọc đa dạng hóa (Diversity Cap). Hệ thống duyệt từ trên xuống theo FinalScore và chỉ cho phép tối đa 2 tin có cùng tiêu đề chuẩn hóa (hoặc cùng công ty trên bản demo tiếng Việt) xuất hiện trong Top-10. Cách làm này tránh được việc danh sách gợi ý bị lấp đầy bởi những tin đăng lặp đi lặp lại của cùng một vị trí.",
    )
    doc.add_page_break()

    # =========================================================================
    # CHƯƠNG 4: THỰC NGHIỆM, ĐÁNH GIÁ VÀ PHÂN TÍCH KẾT QUẢ
    # =========================================================================
    add_heading_chapter(doc, "CHƯƠNG 4. THỰC NGHIỆM, ĐÁNH GIÁ VÀ PHÂN TÍCH KẾT QUẢ")

    add_heading_sec(doc, "4.1. Môi trường và thiết lập thực nghiệm", level=2)
    add_body(
        doc,
        "Quá trình mã hóa 285.155 tin tuyển dụng bằng SBERT, huấn luyện LightGCN trên PyTorch và huấn luyện LightGBM được chạy trên GPU của Google Colab / Kaggle. Để đánh giá khách quan, tôi lấy mẫu ngẫu nhiên cố định (seed = 42) 3.000 người dùng từ tập Test sau mốc 08/04/2012, trong đó có 1.657 người dùng cũ (55,2%) và 1.343 người dùng mới (44,8%). Mọi mô hình đều phải tìm ra Top-10 trên toàn bộ không gian 285.155 việc làm (loại trừ những tin người dùng đã nộp trước đó ở tập Train). Hệ thống đề xuất được đem so sánh trực tiếp với 4 mô hình cơ sở gồm Popularity (gợi ý theo độ phổ biến), TF-IDF, SBERT thuần và LightGCN thuần.",
    )

    add_heading_sec(doc, "4.2. So sánh hiệu năng với các mô hình cơ sở", level=2)
    if metrics_payload:
        m = metrics_payload["metrics"]
        order = [
            ("B1_Popularity", "B1: Popularity"),
            ("B2_TFIDF", "B2: TF-IDF CBF"),
            ("B3_Transformer_SBERT", "B3: Transformer (SBERT)"),
            ("B4_GNN_LightGCN", "B4: GNN (LightGCN)"),
            ("Proposed_Cascade_Stage2", "Cascade Stage 2 (+LightGBM)"),
            ("Proposed_Cascade_Full_3Stage", "Cascade Full 3-Stage (Đề xuất)"),
        ]
        table_rows = []
        for k, disp in order:
            if k not in m:
                continue
            a = m[k]["all"]
            w_m = m[k]["warm"]
            c_m = m[k]["cold"]
            table_rows.append([
                disp,
                f"{a['Precision@10']:.4f}",
                f"{a['Recall@10']:.4f}",
                f"{a['NDCG@10']:.4f}",
                f"{a['MRR@10']:.4f}",
                f"{w_m['NDCG@10']:.4f}",
                f"{c_m['NDCG@10']:.4f}",
            ])
        add_styled_table(
            doc,
            headers=["Mô hình", "P@10 (ALL)", "R@10 (ALL)", "NDCG@10 (ALL)", "MRR@10 (ALL)", "NDCG@10 (WARM)", "NDCG@10 (COLD)"],
            rows=table_rows,
            caption="Bảng 4.1. Kết quả thực nghiệm so sánh các mô hình trên CareerBuilder 2012 (Window 1)",
            highlight_last_row=True,
        )
        if fig1:
            add_figure(doc, fig1, "Hình 4.1. Biểu đồ so sánh NDCG@10, Recall@10 và MRR@10 trên tập đánh giá tổng (ALL)")

    add_body(
        doc,
        "Quan sát Bảng 4.1 và Hình 4.1 cho thấy sự phân hóa khá rõ giữa các hướng tiếp cận. Ba mô hình đầu tiên là Popularity, TF-IDF và SBERT thuần đạt NDCG@10 rất thấp (chỉ từ 0.0012 đến 0.0023). Nguyên nhân dễ hiểu là khi tìm kiếm trên toàn bộ 285.155 việc làm trải rộng khắp nước Mỹ mà không xét đến địa điểm hay hành vi ứng tuyển, một công việc có nội dung rất giống CV nhưng nằm ở bang khác vẫn không được ứng viên lựa chọn. Trong khi đó, LightGCN nhờ khai thác đồ thị ứng tuyển đã kéo NDCG@10 lên 0.0345 và MRR@10 lên 0.0483.",
    )
    add_body(
        doc,
        "Khi kết hợp đầy đủ cả ba tầng, mô hình Cascade Full 3-Stage đạt kết quả cao nhất ở tất cả các thước đo: Precision@10 đạt 0.0212, Recall@10 đạt 0.0623 (tăng 32,9% so với LightGCN), NDCG@10 đạt 0.0485 (tăng 40,4% so với LightGCN và cao gấp khoảng 24,7 lần SBERT thuần), còn MRR@10 đạt 0.0710 (tăng 47,0%). Ở Tầng 1, phễu truy hồi đa kênh kéo được 20,17% việc làm đúng vào Top-200 (Recall@200 = 0.2017). Thời gian xử lý trung bình cho Tầng 2 và Tầng 3 chỉ mất 29,5 ms cho mỗi người dùng, hoàn toàn đáp ứng yêu cầu phản hồi nhanh của một trang web tuyển dụng.",
    )

    add_heading_sec(doc, "4.3. Phân tích riêng nhóm Warm Users và Cold-Start Users", level=2)
    if fig2:
        add_figure(doc, fig2, "Hình 4.2. So sánh hiệu năng NDCG@10 giữa nhóm Warm Users và Cold-Start Users")
    add_body(
        doc,
        "Việc tách kết quả thành hai nhóm người dùng cũ và mới ở Hình 4.2 làm lộ rõ lý do vì sao kiến trúc lai lại cần thiết. Với 1.343 người dùng Cold-Start, LightGCN thuần cho điểm bằng 0.0000 ở mọi chỉ số do không có cạnh nối nào trong đồ thị huấn luyện. Trong tình huống này, hệ thống Cascade vẫn duy trì được NDCG@10 đạt 0.0191 (gấp 9,3 lần SBERT thuần) và MRR@10 đạt 0.0329 (gấp 13,5 lần SBERT thuần). Khoảng cách lớn so với SBERT thuần đến từ việc LightGBM ở Tầng 2 đã biết kết hợp điểm ngữ nghĩa với đặc trưng cùng thành phố, cùng bang và kinh nghiệm của ứng viên.",
    )
    add_body(
        doc,
        "Với nhóm 1.657 người dùng Warm vốn là thế mạnh của lọc cộng tác, Cascade Full 3-Stage cũng không chỉ ngang bằng mà còn vượt lên trên LightGCN thuần: NDCG@10 tăng từ 0.0625 lên 0.0723 (+15,7%), Recall@10 tăng từ 0.0848 lên 0.0967 (+14,0%) và MRR@10 tăng từ 0.0874 lên 0.1019 (+16,5%). Điều này cho thấy ngay cả khi đã có lịch sử ứng tuyển, việc bổ sung thông tin nội dung và ngữ cảnh vẫn giúp lọc bớt các gợi ý nhiễu từ đồ thị.",
    )

    add_heading_sec(doc, "4.4. Đánh giá vai trò Tầng 3 (Ablation Study) và giải thích SHAP", level=2)
    add_body(
        doc,
        "Một chi tiết khá thú vị khi đối chiếu hai phiên bản của mô hình đề xuất là sự chênh lệch rõ rệt giữa Cascade Stage 2 (chưa có Tầng 3 Re-ranking) và Cascade Full 3-Stage. Khi bỏ Tầng 3, NDCG@10 trên tập tổng tụt từ 0.0485 xuống 0.0421 (giảm 13,2%), và riêng ở nhóm Warm giảm từ 0.0723 xuống 0.0609 (thấp hơn nhẹ so với LightGCN thuần). Sau khi bật lại Tầng 3, điểm số trên nhóm Warm lập tức bật tăng thêm 18,7%. Kết quả này phản ánh đúng hành vi ngoài đời thực của người tìm việc: họ luôn ưu tiên nộp đơn vào những tin mới đăng trong vài ngày gần nhất và ít khi nộp nhiều tin có tiêu đề giống hệt nhau. Như vậy, hai quy tắc đơn giản là Time Decay và Diversity Cap đóng vai trò không nhỏ vào hiệu quả chung của hệ thống.",
    )
    shap_img = OUT_DATA_DIR / "shap_summary.png"
    if shap_img.exists():
        add_figure(doc, shap_img, "Hình 4.3. Biểu đồ SHAP Summary phân tích mức độ đóng góp đặc trưng của Tầng 2 LightGBM")
    else:
        add_body(
            doc,
            "Để kiểm tra xem mô hình LightGBM ở Tầng 2 dựa vào những tín hiệu nào khi xếp hạng, đồ án xuất biểu đồ SHAP Summary Plot từ notebook huấn luyện (tệp shap_summary.png) nhằm đối chiếu mức đóng góp của lgcn_score, sbert_sim, same_city, same_state và job_pop_log. [Chèn ảnh shap_summary.png từ Colab/Kaggle vào vị trí này].",
        )
    doc.add_page_break()

    # =========================================================================
    # CHƯƠNG 5: XÂY DỰNG ỨNG DỤNG DEMO TRÊN DỮ LIỆU TIẾNG VIỆT
    # =========================================================================
    add_heading_chapter(doc, "CHƯƠNG 5. XÂY DỰNG ỨNG DỤNG DEMO TRÊN DỮ LIỆU TIẾNG VIỆT")

    add_heading_sec(doc, "5.1. Kiến trúc triển khai ứng dụng Streamlit", level=2)
    add_body(
        doc,
        "Bên cạnh thực nghiệm định lượng trên CareerBuilder 2012, tôi xây dựng thêm một ứng dụng demo bằng Python và Streamlit (app/streamlit_app.py) chạy trên kho 13.471 việc làm tiếng Việt hợp nhất từ medajob và VietJobs cùng 93 hồ sơ ứng viên. Ứng dụng dùng cơ chế lưu đệm @st.cache_data và @st.cache_resource để chỉ nạp dữ liệu và dựng chỉ mục tìm kiếm một lần khi khởi động. Thử nghiệm thực tế trên CPU máy tính cá nhân cho thấy thời gian trả về Top-10 việc làm trung bình khoảng 95,8 ms. Ngoài chế độ chạy nhanh bằng TF-IDF Bi-gram cục bộ, ứng dụng cũng tự động nhận diện và sử dụng ma trận vector Transformer tiếng Việt (vn_job_embeddings.npy) nếu người dùng chép tệp kết quả từ Colab về.",
    )

    add_heading_sec(doc, "5.2. Cơ chế chấm điểm giải thích và các chức năng chính", level=2)
    add_body(
        doc,
        "Do tập dữ liệu tiếng Việt hiện chỉ có 56 lượt đánh giá thực tế, ứng dụng minh họa trực tiếp cách hệ thống xử lý bài toán Cold-Start bằng việc tính minh bạch 6 điểm thành phần quy về thang [0, 1]. Cụ thể gồm điểm tương đồng ngữ nghĩa văn bản (s_sem), tỷ lệ khớp kỹ năng cứng có ưu tiên các kỹ năng JD yêu cầu (s_skill = 0.65·Recall_JD + 0.35·Recall_User), độ phù hợp khoảng lương (s_sal), khớp địa điểm (s_loc), chênh lệch kinh nghiệm (s_exp) và điểm hành vi (s_beh) chỉ bật lên khi người dùng bắt đầu tương tác. Giao diện được chia thành thanh tùy chỉnh bên trái và 3 tab chính:",
    )
    add_bullet(doc, "Tab 1 (Gợi ý Việc làm Cascade 3 Tầng): cho phép chọn một hồ sơ có sẵn từ medajob hoặc nhập mới hoàn toàn kỹ năng, mức lương, địa điểm để kiểm thử Cold-Start. Màn hình hiển thị các con số của phễu lọc (13.471 việc làm -> Top-200 -> Top-10 cùng thời gian chạy), danh sách Top-10 kèm thanh tiến trình giải thích từng điểm thành phần và liệt kê rõ kỹ năng đã khớp hay còn thiếu. Khi bấm nút 'Ứng tuyển / Lưu tin' ở một vài việc làm, hệ thống sẽ lập tức chuyển từ trạng thái COLD-START SWITCHING sang WARM USER và cập nhật lại bảng gợi ý theo hành vi vừa ghi nhận.")
    add_bullet(doc, "Tab 2 (Phân tích Dữ liệu Tiếng Việt): vẽ các biểu đồ tương tác bằng Plotly thống kê Top 10 địa điểm tuyển dụng, Top 10 ngành nghề và Top 15 kỹ năng được yêu cầu nhiều nhất trong kho dữ liệu hợp nhất.")
    add_bullet(doc, "Tab 3 (Kết quả Thực nghiệm CareerBuilder 2012): đọc trực tiếp tệp careerbuilder_metrics.json và shap_summary.png để hiển thị bảng so sánh các mô hình, cho phép chuyển đổi qua lại giữa 3 nhóm ALL, WARM và COLD ngay trên giao diện.")
    add_body(
        doc,
        "[Chèn 3 đến 4 ảnh chụp màn hình giao diện Streamlit thực tế tại đây: màn hình Tab 1 lúc ở trạng thái Cold-Start, màn hình Tab 1 sau khi bấm Ứng tuyển chuyển sang Warm User, Tab 2 EDA và Tab 3 Kết quả thực nghiệm.]",
        indent=False,
    )
    doc.add_page_break()

    # =========================================================================
    # KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN
    # =========================================================================
    add_heading_chapter(doc, "KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN")
    add_heading_sec(doc, "1. Kết quả đạt được", level=2)
    add_body(
        doc,
        "Qua quá trình nghiên cứu và cài đặt, đồ án đã hoàn thành các mục tiêu đề ra ban đầu. Về mặt dữ liệu, tôi đã xây dựng được quy trình tiền xử lý gọn nhẹ giúp đọc luồng tệp jobs.tsv 3,40 GB mà không tràn bộ nhớ, chia lại tập CareerBuilder 2012 theo mốc thời gian hợp lý và chuẩn hóa thành công kho 13.471 việc làm tiếng Việt từ medajob và VietJobs.",
    )
    add_body(
        doc,
        "Về mặt mô hình, kiến trúc Cascade 3 tầng kết hợp Transformer (SBERT + FAISS), LightGCN, LightGBM và Re-ranking đã chứng minh được hiệu quả rõ ràng qua thực nghiệm. Hệ thống đạt NDCG@10 là 0.0485 (tăng 40,4% so với LightGCN), xử lý tốt nhóm người dùng mới với kết quả gấp 9,3 lần SBERT thuần, đồng thời giữ độ trễ trung bình chỉ 29,5 ms/người dùng. Ứng dụng demo bằng Streamlit cũng đã chạy ổn định trên dữ liệu tiếng Việt, hỗ trợ giải thích lý do gợi ý và minh họa trực quan quá trình chuyển đổi từ Cold-Start sang Warm User.",
    )

    add_heading_sec(doc, "2. Hạn chế và hướng phát triển", level=2)
    add_body(
        doc,
        "Hạn chế lớn nhất của đồ án hiện tại nằm ở nguồn dữ liệu tương tác tiếng Việt còn quá ít (56 lượt đánh giá trong medajob), nên nhánh LightGCN mới chỉ được huấn luyện và đánh giá đầy đủ trên dữ liệu tiếng Anh CareerBuilder 2012. Bên cạnh đó, mô hình hiện tại mới tập trung dự đoán xác suất ứng viên nộp đơn mà chưa xét đến chiều ngược lại là nhà tuyển dụng có mời phỏng vấn hay không.",
    )
    add_body(
        doc,
        "Trong thời gian tới, đề tài có thể phát triển tiếp theo ba hướng: bổ sung bài toán gợi ý hai chiều (Reciprocal Recommendation) khi có dữ liệu phản hồi từ nhà tuyển dụng; kết hợp thêm các mô hình ngôn ngữ lớn (LLM) để tự động trích xuất kỹ năng từ tệp CV định dạng PDF và viết câu giải thích tự nhiên; và cập nhật nhúng đồ thị theo thời gian thực khi hệ thống phát sinh lượt ứng tuyển mới.",
    )
    doc.add_page_break()

    # =========================================================================
    # TÀI LIỆU THAM KHẢO
    # =========================================================================
    add_heading_chapter(doc, "TÀI LIỆU THAM KHẢO")
    refs = [
        "[1] R. Burke, 'Hybrid Recommender Systems: Survey and Experiments,' User Modeling and User-Adapted Interaction, vol. 12, no. 4, pp. 331–370, 2002.",
        "[2] X. He, K. Deng, X. Wang, Y. Li, Y. Zhang, and M. Wang, 'LightGCN: Simplifying and Powering Graph Convolution Network for Recommendation,' in Proc. 43rd Int. ACM SIGIR Conf. on Research and Development in Information Retrieval (SIGIR), 2020, pp. 639–648.",
        "[3] N. Reimers and I. Gurevych, 'Sentence-BERT: Sentence Embeddings using Siamese BERT-Networks,' in Proc. EMNLP-IJCNLP, 2019, pp. 3982–3992.",
        "[4] G. Ke et al., 'LightGBM: A Highly Efficient Gradient Boosting Decision Tree,' in Advances in Neural Information Processing Systems (NeurIPS), vol. 30, 2017.",
        "[5] S. M. Lundberg and S.-I. Lee, 'A Unified Approach to Interpreting Model Predictions,' in Advances in Neural Information Processing Systems (NeurIPS), vol. 30, 2017.",
        "[6] J. Johnson, M. Douze, and H. Jégou, 'Billion-Scale Similarity Search with GPUs,' IEEE Transactions on Big Data, vol. 7, no. 3, pp. 535–547, 2019.",
        "[7] S. Rendle, C. Freudenthaler, Z. Gantner, and L. Schmidt-Thieme, 'BPR: Bayesian Personalized Ranking from Implicit Feedback,' in Proc. UAI, 2009, pp. 452–461.",
        "[8] CareerBuilder, 'Job Recommendation Challenge Dataset,' Kaggle, 2012.",
    ]
    for ref in refs:
        add_body(doc, ref, indent=False)

    out_docx = REPORT_DIR / "Bao_cao_Do_an_Hybrid_Job_RecSys.docx"
    doc.save(out_docx)
    print(f"Report generated successfully: {out_docx}")
    return out_docx


if __name__ == "__main__":
    build_report()
