import glob
import os
import re
import sys
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor

# ==============================================================================
# CẤU HÌNH THÔNG TIN BÁO CÁO (Chỉnh sửa thông tin nhóm tại đây)
# ==============================================================================
REPORT_META = {
    "report_type": "BÁO CÁO CUỐI KỲ HỌC PHẦN",
    "course_name": "KIẾN TRÚC DOANH NGHIỆP",
    "topic_title": "CHUỖI ĐIỆN MÁY ÁNH KIM (ĐỀ TÀI 02)",
    "instructor": "TS. Trịnh Công Duy",
    "group_name": "Nhóm [XX]",
    "class_name": "Lớp [22T_...]",
    "members": [
        ("1", "[Họ và tên thành viên 1]", "[MSSV 1]", "Lớp [...]", "[Phụ trách chương / mục]", "25%"),
        ("2", "[Họ và tên thành viên 2]", "[MSSV 2]", "Lớp [...]", "[Phụ trách chương / mục]", "25%"),
        ("3", "[Họ và tên thành viên 3]", "[MSSV 3]", "Lớp [...]", "[Phụ trách chương / mục]", "25%"),
        ("4", "[Họ và tên thành viên 4]", "[MSSV 4]", "Lớp [...]", "[Phụ trách chương / mục]", "25%"),
    ],
    "location_date": "Đà Nẵng, .../2026",
    "header_text": "Báo cáo Kiến trúc Doanh nghiệp – Đề tài 02: Chuỗi điện máy Ánh Kim",
    "footer_left": "Nhóm [XX] – Khoa Công nghệ Thông tin, Trường Đại học Bách khoa – ĐHĐN",
}

# Bảng màu thuần trắng – đen chuẩn đồ án in ấn truyền thống (không dùng tông xanh)
COLOR_PRIMARY = RGBColor(0x00, 0x00, 0x00)    # Đen thuần
COLOR_SECONDARY = RGBColor(0x00, 0x00, 0x00)  # Đen thuần
COLOR_MUTED = RGBColor(0x33, 0x33, 0x33)      # Xám đậm trung tính (Header/Footer/Ghi chú)
COLOR_TEXT = RGBColor(0x00, 0x00, 0x00)       # Đen thuần

HEX_PRIMARY = "000000"
HEX_SECONDARY = "000000"
HEX_TABLE_HEADER_BG = "EAEAEA"
HEX_BORDER = "000000"
HEX_CALLOUT_BG = "F5F5F5"


# ==============================================================================
# HÀM TIỆN ÍCH XML CHO WORD (Viền trang, Field tự động, Bảng biểu chuẩn)
# ==============================================================================
def set_run_font(run, size_pt=13, bold=False, italic=False, color=COLOR_TEXT, font_name="Times New Roman"):
    run.font.name = font_name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color


def add_field(paragraph, field_instr, placeholder_text="", size_pt=12, italic=False, color=COLOR_TEXT):
    run = paragraph.add_run()
    set_run_font(run, size_pt=size_pt, italic=italic, color=color)
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> %s </w:instrText>' % (nsdecls("w"), field_instr))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)

    if placeholder_text:
        r_ph = paragraph.add_run(placeholder_text)
        set_run_font(r_ph, size_pt=size_pt, italic=italic, color=COLOR_MUTED)

    run_end = paragraph.add_run()
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run_end._r.append(fldChar3)


def enable_update_fields_on_open(doc):
    settings = doc.settings.element
    update_fields = OxmlElement("w:updateFields")
    update_fields.set(qn("w:val"), "true")
    settings.append(update_fields)


def configure_a4_margins(section, top=2.0, bottom=2.0, left=3.0, right=2.0):
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(top)
    section.bottom_margin = Cm(bottom)
    section.left_margin = Cm(left)
    section.right_margin = Cm(right)
    section.header_distance = Cm(1.1)
    section.footer_distance = Cm(1.1)


def set_page_number_format(section, fmt="decimal", start=1):
    sectPr = section._sectPr
    for existing in sectPr.findall(qn("w:pgNumType")):
        sectPr.remove(existing)
    pgNumType = OxmlElement("w:pgNumType")
    pgNumType.set(qn("w:fmt"), fmt)
    if start is not None:
        pgNumType.set(qn("w:start"), str(start))
    sectPr.append(pgNumType)


def clear_page_border(section):
    sectPr = section._sectPr
    for existing in sectPr.findall(qn("w:pgBorders")):
        sectPr.remove(existing)


def clear_page_number_format(section):
    sectPr = section._sectPr
    for existing in sectPr.findall(qn("w:pgNumType")):
        sectPr.remove(existing)


def set_cover_page_border(section):
    sectPr = section._sectPr
    pgBorders = parse_xml(
        f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">'
        f'  <w:top w:val="double" w:sz="18" w:space="24" w:color="{HEX_PRIMARY}"/>'
        f'  <w:left w:val="double" w:sz="18" w:space="24" w:color="{HEX_PRIMARY}"/>'
        f'  <w:bottom w:val="double" w:sz="18" w:space="24" w:color="{HEX_PRIMARY}"/>'
        f'  <w:right w:val="double" w:sz="18" w:space="24" w:color="{HEX_PRIMARY}"/>'
        f'</w:pgBorders>'
    )
    sectPr.append(pgBorders)


def set_paragraph_border_bottom(paragraph, color=HEX_SECONDARY, sz="6"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="4" w:color="{color}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


def set_paragraph_border_top(paragraph, color=HEX_SECONDARY, sz="6"):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz}" w:space="4" w:color="{color}"/>'
        f'</w:pBdr>'
    )
    pPr.append(pBdr)


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'  <w:top w:w="{top}" w:type="dxa"/>'
        f'  <w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'  <w:left w:w="{left}" w:type="dxa"/>'
        f'  <w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def set_table_borders(table, color=HEX_BORDER, sz="4", none=False):
    tblPr = table._tbl.tblPr
    val = "none" if none else "single"
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideV w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_row_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def add_styled_runs(paragraph, text, base_size=13, base_color=COLOR_TEXT, base_bold=False, base_italic=False):
    """Hỗ trợ định dạng inline Markdown: **đậm**, *nghiêng*, `code`."""
    tokens = re.split(r'(\*\*.*?\*\*|\*[^*]+?\*|`[^`]+?`)', text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = paragraph.add_run(tok[2:-2])
            set_run_font(r, size_pt=base_size, bold=True, italic=base_italic, color=base_color)
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            r = paragraph.add_run(tok[1:-1])
            set_run_font(r, size_pt=base_size, bold=base_bold, italic=True, color=base_color)
        elif tok.startswith("`") and tok.endswith("`") and len(tok) > 2:
            r = paragraph.add_run(tok[1:-1])
            set_run_font(r, size_pt=base_size - 1, bold=base_bold, italic=base_italic, color=COLOR_PRIMARY, font_name="Consolas")
        else:
            r = paragraph.add_run(tok)
            set_run_font(r, size_pt=base_size, bold=base_bold, italic=base_italic, color=base_color)


def add_callout_box(doc, title, body_lines):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Cm(16.0)
    set_cell_shading(cell, HEX_CALLOUT_BG)
    set_cell_margins(cell, top=120, bottom=120, left=180, right=160)
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'  <w:top w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:bottom w:val="none"/>'
        f'  <w:left w:val="single" w:sz="24" w:space="0" w:color="{HEX_SECONDARY}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(tcBorders)

    p0 = cell.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(4)
    p0.paragraph_format.line_spacing = 1.25
    r_title = p0.add_run(title)
    set_run_font(r_title, size_pt=12.5, bold=True, color=COLOR_PRIMARY)

    for line in body_lines:
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.25
        add_styled_runs(p, line, base_size=12, base_color=COLOR_TEXT)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def configure_styles(doc):
    # Normal — Đúng quy chuẩn bắt buộc: Times New Roman 13pt, giãn dòng 1.3
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(13)
    normal.font.color.rgb = COLOR_TEXT
    rPr = normal.element.get_or_add_rPr()
    rFonts = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), "Times New Roman")
    rPr.insert(0, rFonts)
    normal.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    normal.paragraph_format.line_spacing = 1.3
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # Heading 1 — Chương (Căn lề trái theo yêu cầu, thuần đen Times New Roman 16pt)
    h1 = doc.styles["Heading 1"]
    h1.font.name = "Times New Roman"
    h1.font.size = Pt(16)
    h1.font.bold = True
    h1.font.color.rgb = COLOR_PRIMARY
    h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h1.paragraph_format.space_before = Pt(6)
    h1.paragraph_format.space_after = Pt(12)
    h1.paragraph_format.line_spacing = 1.25
    h1.paragraph_format.keep_with_next = True

    # Heading 2 — Mục lớn (1.1, 1.2... — Căn lề trái)
    h2 = doc.styles["Heading 2"]
    h2.font.name = "Times New Roman"
    h2.font.size = Pt(14)
    h2.font.bold = True
    h2.font.color.rgb = COLOR_SECONDARY
    h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(6)
    h2.paragraph_format.line_spacing = 1.25
    h2.paragraph_format.keep_with_next = True

    # Heading 3 — Tiểu mục (1.1.1... — Căn lề trái)
    h3 = doc.styles["Heading 3"]
    h3.font.name = "Times New Roman"
    h3.font.size = Pt(13)
    h3.font.bold = True
    h3.font.italic = True
    h3.font.color.rgb = COLOR_PRIMARY
    h3.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h3.paragraph_format.space_before = Pt(8)
    h3.paragraph_format.space_after = Pt(4)
    h3.paragraph_format.line_spacing = 1.25
    h3.paragraph_format.keep_with_next = True

    # Khóa cứng font Times New Roman cho cả 3 Heading (bỏ theme font Calibri cũ nếu có)
    for hs in (h1, h2, h3):
        hrPr = hs.element.get_or_add_rPr()
        for rf in list(hrPr.findall(qn("w:rFonts"))):
            hrPr.remove(rf)
        rFonts = OxmlElement("w:rFonts")
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rFonts.set(qn(attr), "Times New Roman")
        hrPr.insert(0, rFonts)


def setup_header_footer(section, show_header=True, show_footer=True):
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False

    # Clear existing
    for p in list(section.header.paragraphs):
        p.text = ""
    for p in list(section.footer.paragraphs):
        p.text = ""

    if show_header:
        hp = section.header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hp.paragraph_format.space_after = Pt(4)
        r = hp.add_run(REPORT_META["header_text"])
        set_run_font(r, size_pt=10, italic=True, color=COLOR_MUTED)
        set_paragraph_border_bottom(hp, color=HEX_BORDER, sz="6")

    if show_footer:
        fp = section.footer.paragraphs[0]
        fp.paragraph_format.space_before = Pt(4)
        fp.paragraph_format.space_after = Pt(0)
        set_paragraph_border_top(fp, color=HEX_BORDER, sz="6")

        # Dùng bảng 2 cột không viền để căn trái tên nhóm & căn phải số trang
        ftbl = section.footer.add_table(rows=1, cols=2, width=Cm(16.0))
        ftbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(ftbl, none=True)
        c0, c1 = ftbl.rows[0].cells
        c0.width = Cm(13.0)
        c1.width = Cm(3.0)

        p_left = c0.paragraphs[0]
        p_left.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_left.paragraph_format.space_after = Pt(0)
        rl = p_left.add_run(REPORT_META["footer_left"])
        set_run_font(rl, size_pt=10, italic=True, color=COLOR_MUTED)

        p_right = c1.paragraphs[0]
        p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_right.paragraph_format.space_after = Pt(0)
        rr = p_right.add_run("Trang ")
        set_run_font(rr, size_pt=10, bold=False, color=COLOR_MUTED)
        add_field(p_right, "PAGE", "", size_pt=10, color=COLOR_PRIMARY)


# ==============================================================================
# CẬP NHẬT CHỮ TRÊN TRANG BÌA GỐC (GIỮ NGUYÊN 100% KHUNG, MÀU, LOGO MẪU DUT)
# ==============================================================================
def _replace_paragraph_text_preserve_format(p_el, new_text):
    """Thay toàn bộ nội dung chữ của 1 đoạn trong bìa gốc, giữ nguyên định dạng run đầu tiên."""
    runs = p_el.findall(qn("w:r"))
    text_runs = [r for r in runs if r.find(qn("w:t")) is not None]
    if not text_runs:
        return
    t0 = text_runs[0].find(qn("w:t"))
    t0.text = new_text
    t0.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    for r in text_runs[1:]:
        for t in r.findall(qn("w:t")):
            t.text = ""


def _replace_member_line_preserve_tabs(p_el, member_name, member_class):
    """Thay tên sinh viên và lớp trên dòng thành viên, giữ nguyên hoàn toàn mọi thẻ <w:tab/> căn cột."""
    before_t = []
    after_t = []
    seen_tab = False
    for r in p_el.findall(qn("w:r")):
        for child in list(r):
            if child.tag == qn("w:tab"):
                seen_tab = True
            elif child.tag == qn("w:t"):
                if not seen_tab:
                    before_t.append(child)
                else:
                    after_t.append(child)

    if before_t:
        before_t[0].text = member_name
        before_t[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        for t in before_t[1:]:
            t.text = ""

    if after_t:
        after_t[0].text = member_class
        after_t[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        for t in after_t[1:]:
            t.text = ""


def update_original_dut_cover_page(doc):
    """Giữ nguyên 100% bìa mẫu OCOPify (viền hoa văn, khung xanh/đen, logo IT FACULTY, chữ đen) và chỉ thay đúng nội dung chữ."""
    cover_p = doc.element.body[0]
    member_markers = [
        ("Nguyễn Đăng Phú", 0),
        ("Võ Văn Hiếu", 1),
        ("Nguyễn Đăng Khôi", 2),
        ("Hồ Đăng Nhân", 3),
    ]

    for p_el in cover_p.findall(".//" + qn("w:p")):
        full = "".join((t.text or "") for t in p_el.findall(".//" + qn("w:t"))).strip()
        if not full:
            continue
        if "BÁO CÁO ĐỒ ÁN CHUYÊN NGÀNH" in full:
            _replace_paragraph_text_preserve_format(p_el, REPORT_META["report_type"])
        elif full == "HỆ THỐNG THÔNG TIN":
            _replace_paragraph_text_preserve_format(p_el, REPORT_META["course_name"])
        elif "WEBSITE BÁN HÀNG NỘI THẤT" in full:
            _replace_paragraph_text_preserve_format(p_el, REPORT_META["topic_title"])
        elif full.startswith("Đà Nẵng,"):
            _replace_paragraph_text_preserve_format(p_el, REPORT_META["location_date"])
        else:
            for marker, idx in member_markers:
                if marker in full:
                    if idx < len(REPORT_META["members"]):
                        m = REPORT_META["members"][idx]
                        _replace_member_line_preserve_tabs(p_el, m[1], m[3])
                    else:
                        _replace_paragraph_text_preserve_format(p_el, "")
                    break

    # Chuyển Section 1 (trang bìa) sang khổ A4 (vẫn giữ nguyên hoàn toàn vị trí & tỷ lệ khung bìa gốc)
    sec1 = doc.sections[0]
    sec1.page_width = Cm(21.0)
    sec1.page_height = Cm(29.7)
    setup_header_footer(sec1, show_header=False, show_footer=False)


def add_front_title(doc, title_text, page_break_before=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(12)
    p.paragraph_format.page_break_before = page_break_before
    set_run_font(p.add_run(title_text), size_pt=16, bold=True, color=COLOR_PRIMARY)
    return p


def build_front_matter(doc):
    # Section 2 có sẵn ngay sau section break của trang bìa gốc (số trang La Mã i, ii, iii...)
    sec2 = doc.sections[1]
    clear_page_border(sec2)
    configure_a4_margins(sec2, top=2.0, bottom=2.0, left=3.0, right=2.0)
    set_page_number_format(sec2, fmt="lowerRoman", start=1)
    setup_header_footer(sec2, show_header=True, show_footer=True)

    # 1. Bảng phân công nhiệm vụ thành viên
    add_front_title(doc, "BẢNG PHÂN CÔNG NHIỆM VỤ THÀNH VIÊN", page_break_before=False)
    p_intro = doc.add_paragraph()
    add_styled_runs(
        p_intro,
        "Bảng dưới đây tổng hợp phạm vi phụ trách và tỷ lệ đóng góp của từng thành viên trong nhóm tư vấn đối với Báo cáo Kiến trúc Doanh nghiệp – Đề tài 02 (Chuỗi điện máy Ánh Kim).",
        base_size=13,
    )

    headers = ["STT", "Họ và tên", "MSSV", "Nội dung phụ trách chính", "Đóng góp"]
    rows = [[m[0], m[1], m[2], m[4], m[5]] for m in REPORT_META["members"]]
    render_styled_table(doc, [headers] + rows, col_widths_cm=[1.3, 4.3, 2.4, 5.8, 2.2], caption="Bảng 0.1. Phân công nhiệm vụ các thành viên trong nhóm (Nguồn: Biên bản phân công nhóm)")

    # 2. Mục lục tự động
    add_front_title(doc, "MỤC LỤC", page_break_before=True)
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_field(
        p_toc,
        'TOC \\o "1-3" \\h \\z \\u',
        "[Mở bằng Microsoft Word → chuột phải vào đây chọn 'Update Field' → 'Update entire table' để tự động cập nhật Mục lục và số trang.]",
        size_pt=12,
        italic=True,
    )

    # 3. Danh mục bảng biểu & Danh mục hình ảnh
    add_front_title(doc, "DANH MỤC BẢNG BIỂU", page_break_before=True)
    p_lot = doc.add_paragraph()
    p_lot.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_field(
        p_lot,
        'TOC \\h \\z \\c "Bảng"',
        "[Mở bằng Microsoft Word → chuột phải chọn 'Update Field' để tự động tổng hợp Danh mục bảng biểu.]",
        size_pt=12,
        italic=True,
    )

    add_front_title(doc, "DANH MỤC HÌNH ẢNH VÀ SƠ ĐỒ", page_break_before=True)
    p_lof = doc.add_paragraph()
    p_lof.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    add_field(
        p_lof,
        'TOC \\h \\z \\c "Hình"',
        "[Mở bằng Microsoft Word → chuột phải chọn 'Update Field' để tự động tổng hợp Danh mục hình ảnh và sơ đồ.]",
        size_pt=12,
        italic=True,
    )

    # 4. Danh mục từ viết tắt
    add_front_title(doc, "DANH MỤC TỪ VIẾT TẮT", page_break_before=True)
    abbr_rows = [
        ["Từ viết tắt", "Tiếng Anh đầy đủ", "Giải nghĩa tiếng Việt"],
        ["ADM", "Architecture Development Method", "Phương pháp phát triển kiến trúc (chu trình lõi của TOGAF)"],
        ["API", "Application Programming Interface", "Giao diện lập trình ứng dụng"],
        ["CIO", "Chief Information Officer", "Giám đốc Công nghệ Thông tin"],
        ["EA", "Enterprise Architecture", "Kiến trúc Doanh nghiệp"],
        ["ERP", "Enterprise Resource Planning", "Hệ thống hoạch định nguồn lực doanh nghiệp"],
        ["KPI", "Key Performance Indicator", "Chỉ số đo lường hiệu suất cốt lõi"],
        ["M&A", "Mergers and Acquisitions", "Mua bán và sáp nhập doanh nghiệp"],
        ["MDM", "Master Data Management", "Quản lý dữ liệu chủ"],
        ["OMS", "Order Management System", "Hệ thống quản lý đơn hàng"],
        ["POS", "Point of Sale", "Phần mềm quản lý bán hàng tại điểm bán"],
        ["TOGAF", "The Open Group Architecture Framework", "Khung kiến trúc doanh nghiệp của The Open Group"],
    ]
    render_styled_table(doc, abbr_rows, col_widths_cm=[2.6, 6.2, 7.2])


# ==============================================================================
# RENDER BẢNG, ẢNH & MARKDOWN SANG WORD CHUẨN ĐỒ ÁN
# ==============================================================================
def render_styled_table(doc, rows, col_widths_cm=None, caption=None):
    if not rows:
        return
    if caption:
        pc = doc.add_paragraph()
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pc.paragraph_format.space_before = Pt(8)
        pc.paragraph_format.space_after = Pt(4)
        pc.paragraph_format.keep_with_next = True
        set_run_font(pc.add_run(caption), size_pt=12, bold=True, italic=True, color=COLOR_PRIMARY)

    ncols = max(len(r) for r in rows)
    table = doc.add_table(rows=len(rows), cols=ncols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table, color=HEX_BORDER, sz="4")

    for r_idx, row in enumerate(rows):
        trow = table.rows[r_idx]
        set_row_cant_split(trow)
        if r_idx == 0:
            set_row_repeat_header(trow)
        for c_idx in range(ncols):
            cell = trow.cells[c_idx]
            val = row[c_idx] if c_idx < len(row) else ""
            if col_widths_cm and c_idx < len(col_widths_cm):
                cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=75, bottom=75, left=105, right=105)

            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15

            if r_idx == 0:
                set_cell_shading(cell, HEX_TABLE_HEADER_BG)
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                clean_val = val.replace("**", "")
                set_run_font(p.add_run(clean_val), size_pt=12, bold=True, color=COLOR_TEXT)
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (c_idx == 0 and len(val) <= 10) else WD_ALIGN_PARAGRAPH.LEFT
                add_styled_runs(p, val, base_size=12, base_color=COLOR_TEXT)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def parse_markdown_table(table_lines):
    rows = []
    for line in table_lines:
        stripped = line.replace("|", "").replace("-", "").replace(":", "").strip()
        if not stripped:
            continue
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        rows.append(cells)
    return rows


def render_markdown_file(doc, file_path, base_dir, first_in_section=False, is_sample_mode=False):
    with open(file_path, "r", encoding="utf-8") as f:
        lines = f.readlines()

    table_buffer = []
    h1_seen = False

    for raw_line in lines:
        line = raw_line.strip()

        if line.startswith("|") and line.endswith("|"):
            table_buffer.append(line)
            continue
        elif table_buffer:
            render_styled_table(doc, parse_markdown_table(table_buffer))
            table_buffer = []

        if not line:
            continue

        # Ghi chú barem dạng *(Yêu cầu: ...)* -> trong bản mẫu hiển thị bằng hộp hướng dẫn tinh tế; bản chính có thể bỏ qua
        if line.startswith("*(") and line.endswith(")*"):
            if is_sample_mode:
                add_callout_box(doc, "Định hướng nội dung theo Barem đề bài", [line[2:-2]])
            continue

        if line.startswith("> "):
            add_callout_box(doc, "Lưu ý / Trích dẫn nguồn", [line[2:]])
            continue

        # Ảnh / sơ đồ Markdown: ![Caption](path)
        img_match = re.match(r'^!\[(.*?)\]\((.*?)\)$', line)
        if img_match:
            caption, img_rel_path = img_match.groups()
            img_abs_path = os.path.normpath(os.path.join(base_dir, img_rel_path))
            if os.path.exists(img_abs_path):
                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.space_before = Pt(8)
                p_img.paragraph_format.space_after = Pt(4)
                p_img.paragraph_format.keep_with_next = True
                p_img.add_run().add_picture(img_abs_path, width=Inches(5.8))

                cap_p = doc.add_paragraph()
                cap_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cap_p.paragraph_format.space_after = Pt(8)
                set_run_font(cap_p.add_run(caption), size_pt=12, italic=True, color=COLOR_MUTED)
            continue

        if line.startswith("# "):
            p = doc.add_heading(level=1)
            if h1_seen or not first_in_section:
                p.paragraph_format.page_break_before = True
            h1_seen = True
            set_run_font(p.add_run(line[2:].strip()), size_pt=16, bold=True, color=COLOR_PRIMARY)
        elif line.startswith("## "):
            p = doc.add_heading(level=2)
            set_run_font(p.add_run(line[3:].strip()), size_pt=14, bold=True, color=COLOR_SECONDARY)
            if is_sample_mode:
                p_ph = doc.add_paragraph()
                p_ph.paragraph_format.first_line_indent = Cm(1.0)
                set_run_font(
                    p_ph.add_run("[Nội dung phân tích tự viết của nhóm — dẫn chứng trực tiếp số liệu từ Hồ sơ Đề 02 và đối chiếu Giáo trình TS. Trịnh Công Duy (2026) / Ross–Weill–Robertson.]"),
                    size_pt=13,
                    italic=True,
                    color=COLOR_MUTED,
                )
        elif line.startswith("### "):
            p = doc.add_heading(level=3)
            set_run_font(p.add_run(line[4:].strip()), size_pt=13, bold=True, italic=True, color=COLOR_PRIMARY)
        elif line.startswith("- ") or line.startswith("* "):
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.3
            p.paragraph_format.space_after = Pt(4)
            add_styled_runs(p, line[2:].strip(), base_size=13)
        else:
            p = doc.add_paragraph()
            p.paragraph_format.first_line_indent = Cm(1.0)
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            add_styled_runs(p, line, base_size=13)

    if table_buffer:
        render_styled_table(doc, parse_markdown_table(table_buffer))


def render_shared_memory_table(doc, md_path, caption=None):
    if not os.path.exists(md_path):
        return
    with open(md_path, "r", encoding="utf-8") as f:
        table_lines = [ln.strip() for ln in f.readlines() if ln.strip().startswith("|") and ln.strip().endswith("|")]
    if table_lines:
        render_styled_table(doc, parse_markdown_table(table_lines), caption=caption)


def build_sample_showcase_elements(doc):
    """Thêm 1 trang minh họa định dạng chuẩn (Bảng mẫu + Khung sơ đồ mẫu) vào cuối Chương 1 ở chế độ sample."""
    p_note = doc.add_paragraph()
    p_note.paragraph_format.space_before = Pt(6)
    p_note.paragraph_format.space_after = Pt(6)
    set_run_font(
        p_note.add_run("Minh họa định dạng bảng và hình chuẩn đồ án (sẽ được thay bằng nội dung thực khi biên dịch bản chính thức):"),
        size_pt=12.5,
        bold=True,
        italic=True,
        color=COLOR_SECONDARY,
    )

    sample_tbl = [
        ["Mã NT", "Tên nguyên tắc", "Phát biểu ngắn gọn", "Lý do từ Hồ sơ Đề 02", "Hệ quả kiến trúc"],
        [
            "PR-01",
            "Một mã hàng, một số tồn kho toàn quốc",
            "Ánh Kim dùng duy nhất 1 bộ danh mục 18.000 mã chuẩn và 1 nguồn tồn kho thời gian thực.",
            "3 miền dùng 3 bộ mã tạo ra 41.000 mã, App chỉ thấy kho miền Nam gây hủy 11% đơn online (Hồ sơ Đề 02, Số liệu 2025).",
            "Bắt buộc làm MDM ánh xạ mã trước khi thay POS/ERP; cấm chi nhánh tự tạo mã cục bộ.",
        ],
        [
            "PR-02..06",
            "[Bổ sung đủ tối thiểu 6 nguyên tắc TOGAF]",
            "[Phát biểu nguyên tắc]",
            "[Dẫn chiếu cụ thể từ Hồ sơ Đề 02]",
            "[Hệ quả kỹ thuật, vận hành, quản trị]",
        ],
    ]
    render_styled_table(
        doc,
        sample_tbl,
        col_widths_cm=[1.7, 3.0, 3.8, 3.8, 3.7],
        caption="Bảng 1.1. Mẫu trình bày Bộ Nguyên tắc kiến trúc chuẩn TOGAF (Nguồn: Hồ sơ Đề 02 và tổng hợp nhóm)",
    )

    # Khung placeholder Sơ đồ mẫu
    fig_tbl = doc.add_table(rows=1, cols=1)
    fig_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    fc = fig_tbl.cell(0, 0)
    fc.width = Cm(15.0)
    set_cell_shading(fc, "FAFAFA")
    set_cell_margins(fc, top=280, bottom=280, left=200, right=200)
    set_table_borders(fig_tbl, color=HEX_BORDER, sz="4")
    pf = fc.paragraphs[0]
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf.paragraph_format.space_after = Pt(0)
    set_run_font(
        pf.add_run("[KHUNG CHÈN SƠ ĐỒ ARCHIMATE / DRAW.IO / MERMAID]\nVí dụ: Sơ đồ điều chỉnh chu trình TOGAF ADM cho Chuỗi điện máy Ánh Kim (xuất PNG độ phân giải 300 DPI từ 03_Diagrams/)"),
        size_pt=12,
        italic=True,
        color=COLOR_MUTED,
    )
    cap_f = doc.add_paragraph()
    cap_f.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap_f.paragraph_format.space_before = Pt(4)
    cap_f.paragraph_format.space_after = Pt(8)
    set_run_font(
        cap_f.add_run("Hình 1.1. Minh họa vị trí chèn sơ đồ và kiểu chú thích chuẩn (Nguồn: Nhóm tư vấn xây dựng)"),
        size_pt=12,
        italic=True,
        color=COLOR_MUTED,
    )


def build_back_matter(doc, shared_memory_dir):
    # Section 4: Tài liệu tham khảo & Phụ lục (không tính vào 40 trang nội dung chính)
    sec4 = doc.add_section(WD_SECTION.NEW_PAGE)
    clear_page_border(sec4)
    clear_page_number_format(sec4)
    configure_a4_margins(sec4, top=2.0, bottom=2.0, left=3.0, right=2.0)
    setup_header_footer(sec4, show_header=True, show_footer=True)

    # Tài liệu tham khảo
    h_ref = doc.add_heading(level=1)
    set_run_font(h_ref.add_run("TÀI LIỆU THAM KHẢO"), size_pt=16, bold=True, color=COLOR_PRIMARY)

    refs = [
        "[1] TS. Trịnh Công Duy (Chủ biên) (2026), Giáo trình Kiến trúc Doanh nghiệp (Enterprise Architecture), Khoa Công nghệ Thông tin, Trường Đại học Bách khoa – Đại học Đà Nẵng.",
        "[2] Ross, J. W., Weill, P., & Robertson, D. C. (2006), Enterprise Architecture as Strategy: Creating a Foundation for Business Execution, Harvard Business School Press.",
        "[3] The Open Group (2022), The TOGAF Standard, 10th Edition, The Open Group.",
        "[4] TS. Trịnh Công Duy (2026), Bộ đề tài tình huống học phần Kiến trúc Doanh nghiệp – Đề 02: Chuỗi điện máy Ánh Kim, Khoa Công nghệ Thông tin, Trường Đại học Bách khoa – Đại học Đà Nẵng.",
    ]
    for ref in refs:
        pr = doc.add_paragraph()
        pr.paragraph_format.left_indent = Cm(0.8)
        pr.paragraph_format.first_line_indent = Cm(-0.8)
        pr.paragraph_format.space_after = Pt(6)
        add_styled_runs(pr, ref, base_size=13)

    # Phụ lục A: Danh mục yêu cầu có truy vết
    h_pa = doc.add_heading(level=1)
    h_pa.paragraph_format.page_break_before = True
    set_run_font(h_pa.add_run("PHỤ LỤC A: DANH MỤC YÊU CẦU CÓ TRUY VẾT"), size_pt=16, bold=True, color=COLOR_PRIMARY)
    render_shared_memory_table(
        doc,
        os.path.join(shared_memory_dir, "Requirements_Traceability.md"),
        caption="Bảng A.1. Ma trận truy vết yêu cầu kiến trúc (Nguồn: 01_Shared_Memory/Requirements_Traceability.md)",
    )

    # Phụ lục B: Bảng tổng hợp bằng chứng hồ sơ
    h_pb = doc.add_heading(level=1)
    h_pb.paragraph_format.page_break_before = True
    set_run_font(h_pb.add_run("PHỤ LỤC B: BẢNG TỔNG HỢP BẰNG CHỨNG HỒ SƠ"), size_pt=16, bold=True, color=COLOR_PRIMARY)
    render_shared_memory_table(
        doc,
        os.path.join(shared_memory_dir, "Evidence_Table.md"),
        caption="Bảng B.1. Tổng hợp bằng chứng nguyên văn từ Hồ sơ Đề 02 (Nguồn: 01_Shared_Memory/Evidence_Table.md)",
    )

    # Phụ lục C: Biên bản họp nhóm
    h_pc = doc.add_heading(level=1)
    h_pc.paragraph_format.page_break_before = True
    set_run_font(h_pc.add_run("PHỤ LỤC C: BIÊN BẢN HỌP NHÓM"), size_pt=16, bold=True, color=COLOR_PRIMARY)
    render_styled_table(
        doc,
        [
            ["Buổi họp", "Ngày", "Thành viên tham dự", "Nội dung thảo luận & Quyết định kiến trúc đã chốt", "Đầu việc giao"],
            ["Buổi 01", "[dd/mm/2026]", "[Đủ 4/4]", "Phân tích Hồ sơ Đề 02, thống nhất phương pháp luận & phân công chương.", "Hoàn thiện Chương 1"],
            ["Buổi 02", "[dd/mm/2026]", "[...]", "[Cập nhật sau mỗi buổi họp chốt chương]", "[...]"],
        ],
        col_widths_cm=[1.9, 2.2, 2.6, 5.8, 3.5],
        caption="Bảng C.1. Nhật ký biên bản họp nhóm tư vấn",
    )

    # Phụ lục D: Khai báo sử dụng AI (Bắt buộc)
    h_pd = doc.add_heading(level=1)
    h_pd.paragraph_format.page_break_before = True
    set_run_font(h_pd.add_run("PHỤ LỤC D: KHAI BÁO SỬ DỤNG CÔNG CỤ AI (BẮT BUỘC)"), size_pt=16, bold=True, color=COLOR_PRIMARY)
    render_shared_memory_table(
        doc,
        os.path.join(shared_memory_dir, "AI_Usage_Log.md"),
        caption="Bảng D.1. Nhật ký khai báo sử dụng, kiểm chứng và chỉnh sửa nội dung hỗ trợ từ AI (Nguồn: 01_Shared_Memory/AI_Usage_Log.md)",
    )


def build_docx(chapters_dir, shared_memory_dir, assets_dir, output_path, is_sample_mode=False):
    cover_tpl = os.path.join(assets_dir, "dut_cover_template.docx")
    doc = Document(cover_tpl)
    configure_styles(doc)
    enable_update_fields_on_open(doc)

    # Section 1: Giữ nguyên 100% trang bìa mẫu gốc DUT (chỉ cập nhật chữ tên môn/đề tài/thành viên)
    update_original_dut_cover_page(doc)

    # Section 2: Phần mở đầu (số trang La Mã i, ii, iii...)
    build_front_matter(doc)

    # Section 3: Nội dung chính (Tóm tắt điều hành -> Chương 1..7 -> Kết luận, đánh số trang 1, 2, 3...)
    sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
    clear_page_border(sec3)
    configure_a4_margins(sec3, top=2.0, bottom=2.0, left=3.0, right=2.0)
    set_page_number_format(sec3, fmt="decimal", start=1)
    setup_header_footer(sec3, show_header=True, show_footer=True)

    chapter_files = sorted(glob.glob(os.path.join(chapters_dir, "C0*.md")))
    main_files = [f for f in chapter_files if not os.path.basename(f).startswith("C08_")]

    for idx, fpath in enumerate(main_files):
        render_markdown_file(doc, fpath, chapters_dir, first_in_section=(idx == 0), is_sample_mode=is_sample_mode)
        if is_sample_mode and os.path.basename(fpath).startswith("C01_"):
            build_sample_showcase_elements(doc)

    # Phần Kết luận (từ C08_KetLuan_PhuLuc.md - chỉ lấy phần Kết luận ở Section 3, Phụ lục ở Section 4)
    c08_path = os.path.join(chapters_dir, "C08_KetLuan_PhuLuc.md")
    h_kl = doc.add_heading(level=1)
    h_kl.paragraph_format.page_break_before = True
    set_run_font(h_kl.add_run("KẾT LUẬN"), size_pt=16, bold=True, color=COLOR_PRIMARY)

    if is_sample_mode:
        add_callout_box(
            doc,
            "Định hướng nội dung theo Barem đề bài",
            ["Tối thiểu 1 trang: Tóm lược các phát hiện kiến trúc trọng yếu đối với Chuỗi điện máy Ánh Kim, nêu rõ hạn chế của phân tích dựa trên hồ sơ giả định, và liệt kê những vấn đề cần xác minh thực địa nếu được tiếp cận doanh nghiệp thật."],
        )
        p_kl = doc.add_paragraph()
        p_kl.paragraph_format.first_line_indent = Cm(1.0)
        set_run_font(
            p_kl.add_run("[Nội dung Kết luận tự viết của nhóm — tối thiểu 1 trang A4.]"),
            size_pt=13,
            italic=True,
            color=COLOR_MUTED,
        )
    elif os.path.exists(c08_path):
        render_markdown_file(doc, c08_path, chapters_dir, first_in_section=True, is_sample_mode=False)

    # Section 4: Tài liệu tham khảo & Phụ lục A, B, C, D
    build_back_matter(doc, shared_memory_dir)

    doc.save(output_path)
    print(f"Xuất báo cáo thành công: {output_path}")


if __name__ == "__main__":
    script_dir = os.path.dirname(os.path.abspath(__file__))
    project_root = os.path.dirname(script_dir)
    sample_mode = "--sample" in sys.argv
    out_name = "Mau_BaoCao_KTDN_DeTai02_AnhKim.docx" if sample_mode else "BaoCao_KTDN_DeTai02_AnhKim.docx"
    build_docx(
        chapters_dir=os.path.join(project_root, "02_Chapters"),
        shared_memory_dir=os.path.join(project_root, "01_Shared_Memory"),
        assets_dir=os.path.join(script_dir, "assets"),
        output_path=os.path.join(script_dir, out_name),
        is_sample_mode=sample_mode,
    )
