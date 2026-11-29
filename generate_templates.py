"""自動產生 Word 數學考卷轉換神器所需的 4 份 .docx 範本檔。"""

import os
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Mm, Pt, RGBColor

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def apply_font_style(style, size_pt: float, bold: bool = False) -> None:
    """設定中文字型為標楷體、英數為 Times New Roman。"""
    style.font.name = "Times New Roman"
    style.font.size = Pt(size_pt)
    style.font.bold = bold
    style.font.color.rgb = RGBColor(0x00, 0x00, 0x00)

    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:eastAsia"), "標楷體")
    rfonts.set(qn("w:cs"), "Times New Roman")


def create_template(
    filename: str,
    width_mm: float,
    height_mm: float,
    two_columns: bool,
) -> None:
    doc = Document()

    # 頁面大小與邊界設定
    section = doc.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Mm(width_mm)
    section.page_height = Mm(height_mm)
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin = Cm(1.5)
    section.right_margin = Cm(1.5)

    # 分欄設定（雙欄加上中線分隔）
    if two_columns:
        sect_pr = section._sectPr
        old_cols = sect_pr.find(qn("w:cols"))
        if old_cols is not None:
            sect_pr.remove(old_cols)
        cols = parse_xml(
            f'<w:cols {nsdecls("w")} w:num="2" w:space="720" w:sep="1"/>'
        )
        sect_pr.append(cols)

    # 內文與標題樣式設定
    normal = doc.styles["Normal"]
    apply_font_style(normal, 13, bold=False)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.25

    for style_name in ("Body Text", "First Paragraph", "Compact", "List Paragraph"):
        if style_name in doc.styles:
            s = doc.styles[style_name]
            apply_font_style(s, 13, bold=False)
            s.paragraph_format.space_before = Pt(0)
            s.paragraph_format.space_after = Pt(4)
            s.paragraph_format.line_spacing = 1.25

    heading_sizes = {
        "Heading 1": 18,
        "Heading 2": 16,
        "Heading 3": 14,
    }
    for h_name, h_size in heading_sizes.items():
        if h_name in doc.styles:
            h = doc.styles[h_name]
            apply_font_style(h, h_size, bold=True)
            h.paragraph_format.space_before = Pt(8)
            h.paragraph_format.space_after = Pt(6)

    out_path = os.path.join(BASE_DIR, filename)
    doc.save(out_path)
    print(f"Generated: {out_path}")


def main() -> None:
    specs = [
        # JIS B4: 257 x 364 mm
        ("b4_two_columns_template.docx", 257, 364, True),
        ("b4_single_template.docx", 257, 364, False),
        # ISO A4: 210 x 297 mm
        ("a4_two_columns_template.docx", 210, 297, True),
        ("a4_single_template.docx", 210, 297, False),
    ]
    for filename, w, h, two_cols in specs:
        create_template(filename, w, h, two_cols)


if __name__ == "__main__":
    main()
