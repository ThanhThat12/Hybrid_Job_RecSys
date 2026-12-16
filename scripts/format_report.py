from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.shared import Cm, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


ROOT = Path(__file__).resolve().parent.parent
REPORT = ROOT / "reports" / "Bao_cao_Do_an_Hybrid_Job_RecSys.docx"
MEDIA = ROOT / "session_state_report_media"
OUT = ROOT / "reports" / "Bao_cao_Do_an_Hybrid_Job_RecSys_formatted.docx"
NAVY = RGBColor(0x1B, 0x36, 0x5D)


def remove_if_blank_between(document: Document, start: int, end: int) -> None:
    for paragraph in list(document.paragraphs)[start:end]:
        if not paragraph.text.strip():
            p = paragraph._element
            p.getparent().remove(p)


def set_repeat_table_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def add_caption(document: Document, text: str) -> None:
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(8)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(11)
    r.font.italic = True
    r.font.color.rgb = RGBColor(0x55, 0x55, 0x55)


def insert_after(anchor, element) -> None:
    anchor._element.addnext(element)


def set_heading(paragraph) -> None:
    paragraph.paragraph_format.keep_with_next = True
    for run in paragraph.runs:
        run.font.name = "Times New Roman"
        run.font.color.rgb = NAVY


def add_image_after(document: Document, anchor, image_path: Path, caption: str) -> object:
    p_img = document.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.add_run().add_picture(str(image_path), width=Cm(15.2))
    insert_after(anchor, p_img._element)

    p_cap = document.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(2)
    p_cap.paragraph_format.space_after = Pt(8)
    r = p_cap.add_run(caption)
    r.font.name = "Times New Roman"
    r.font.size = Pt(11)
    r.font.italic = True
    r.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
    insert_after(p_img, p_cap._element)
    return p_cap


def add_heading_after(document: Document, anchor, text: str) -> object:
    p = document.add_paragraph(text, style="Heading 2")
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    set_heading(p)
    insert_after(anchor, p._element)
    return p


def add_body_after(document: Document, anchor, text: str) -> object:
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.first_line_indent = Cm(0.75)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(13)
    insert_after(anchor, p._element)
    return p


def main() -> None:
    document = Document(REPORT)

    for section in document.sections:
        section.page_width = Cm(21)
        section.page_height = Cm(29.7)
        section.left_margin = Cm(3.5)
        section.right_margin = Cm(2)
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)

    normal = document.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(13)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")

    for style_name in ("Title", "Subtitle", "Heading 1", "Heading 2", "Heading 3"):
        if style_name in document.styles:
            style = document.styles[style_name]
            style.font.name = "Times New Roman"
            style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")

    for paragraph in document.paragraphs:
        if paragraph.style.name == "Normal":
            paragraph.paragraph_format.line_spacing = 1.5
            paragraph.paragraph_format.space_after = Pt(6)
        if paragraph.style.name.startswith("Heading"):
            set_heading(paragraph)

    for table in document.tables:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        for row in table.rows:
            for cell in row.cells:
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.name = "Times New Roman"
                        run.font.size = Pt(11)
        if table.rows:
            set_repeat_table_header(table.rows[0])

    image_paragraphs = []
    for paragraph in document.paragraphs:
        rel_ids = paragraph._p.xpath(".//a:blip/@r:embed")
        for rel_id in rel_ids:
            target = document.part.rels[rel_id].target_ref
            if target in {
                "media/image4.png",
                "media/image5.png",
                "media/image6.png",
                "media/image7.png",
                "media/image8.png",
                "media/image9.png",
                "media/image10.png",
                "media/image11.png",
                "media/image12.png",
                "media/image13.png",
                "media/image14.png",
                "media/image15.png",
            }:
                image_paragraphs.append(paragraph)
    for paragraph in image_paragraphs:
        parent = paragraph._element.getparent()
        parent.remove(paragraph._element)

    placeholder = None
    for paragraph in document.paragraphs:
        if "Chèn 3 đến 4 ảnh" in paragraph.text:
            placeholder = paragraph
            break

    if placeholder is not None:
        placeholder.text = ""
        placeholder._element.getparent().remove(placeholder._element)
    # Rebuild Chapter 5 demo imagery after the tab-description bullets.
    tab3 = next(
        (p for p in document.paragraphs if p.text.startswith("Tab 3 (")),
        None,
    )
    if tab3 is None:
        raise RuntimeError("Không tìm thấy mục Tab 3 trong báo cáo.")

    anchor = add_heading_after(document, tab3, "5.3. Minh họa giao diện ứng dụng")
    order = [
        ("image4.png", "Hình 5.1. Giao diện Streamlit ở trạng thái Cold-Start"),
        ("image6.png", "Hình 5.2. Top-10 việc làm và các thanh giải thích điểm"),
        ("image7.png", "Hình 5.3. Giao diện sau khi chuyển sang trạng thái Warm"),
    ]
    for filename, caption in order:
        anchor = add_image_after(document, anchor, MEDIA / filename, caption)

    anchor = add_heading_after(document, anchor, "5.4. Kết quả phân tích dữ liệu tiếng Việt")
    anchor = add_body_after(
        document,
        anchor,
        "Tab Phân tích dữ liệu trực quan hóa quy mô kho việc làm, phân bố địa điểm, ngành nghề và các kỹ năng phổ biến.",
    )
    for filename, caption in [
        ("image5.png", "Hình 5.4. Tổng quan và biểu đồ địa điểm, ngành nghề"),
        ("image8.png", "Hình 5.5. Biểu đồ thống kê địa điểm và ngành nghề"),
        ("image9.png", "Hình 5.6. Top 15 kỹ năng được yêu cầu"),
    ]:
        anchor = add_image_after(document, anchor, MEDIA / filename, caption)

    anchor = add_heading_after(document, anchor, "5.5. Minh họa kết quả thực nghiệm")
    anchor = add_body_after(
        document,
        anchor,
        "Tab kết quả thực nghiệm cho phép đối chiếu bảng số liệu và biểu đồ của ba nhóm ALL, WARM và COLD.",
    )
    benchmark_items = [
        ("image10.png", "Hình 5.7. Bảng kết quả và biểu đồ nhóm ALL"),
        ("image11.png", "Hình 5.8. So sánh chỉ số trên nhóm ALL"),
        ("image12.png", "Hình 5.9. Bảng kết quả nhóm Warm"),
        ("image13.png", "Hình 5.10. So sánh chỉ số nhóm Warm"),
        ("image14.png", "Hình 5.11. Bảng kết quả nhóm Cold"),
        ("image15.png", "Hình 5.12. So sánh chỉ số nhóm Cold"),
    ]
    for filename, caption in benchmark_items:
        anchor = add_image_after(document, anchor, MEDIA / filename, caption)

    # Remove empty paragraphs and keep each figure/caption with the following text.
    for paragraph in list(document.paragraphs):
        if not paragraph.text.strip() and len(paragraph._p.xpath(".//w:drawing")) == 0:
            if paragraph._p.xpath(".//w:br[@w:type='page']"):
                continue
            parent = paragraph._element.getparent()
            if parent is not None:
                parent.remove(paragraph._element)

    OUT.parent.mkdir(parents=True, exist_ok=True)
    document.save(OUT)
    print(f"Formatted report: {OUT}")


if __name__ == "__main__":
    main()
