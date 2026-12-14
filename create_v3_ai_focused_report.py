import os
import re
import win32com.client
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

M_NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

NAVY_HEX = "1B2A4A"
BLUE_HEX = "1F618D"
LIGHT_BG_HEX = "F1F5F9"
HIGHLIGHT_BG_HEX = "EAFAF1"
BORDER_HEX = "CBD5E1"

NAVY_RGB = RGBColor(27, 42, 74)
BLUE_RGB = RGBColor(31, 97, 141)
GREEN_RGB = RGBColor(20, 90, 50)
DARK_RGB = RGBColor(38, 43, 48)
MUTED_RGB = RGBColor(95, 106, 118)
WHITE_RGB = RGBColor(255, 255, 255)

FONT_NAME = "맑은 고딕"


# ---------------- Native Word OMML Builders ----------------
def m_r(text, plain=False, sz=17, color_hex=None):
    sty = '<m:rPr><m:sty m:val="p"/></m:rPr>' if plain else ''
    col = f'<w:color w:val="{color_hex}"/>' if color_hex else ''
    esc = text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    return (
        f'<m:r>{sty}'
        f'<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>'
        f'{col}<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr>'
        f'<m:t xml:space="preserve">{esc}</m:t></m:r>'
    )


def m_sub(base_xml, sub_xml):
    return f'<m:sSub><m:e>{base_xml}</m:e><m:sub>{sub_xml}</m:sub></m:sSub>'


def m_sup(base_xml, sup_xml):
    return f'<m:sSup><m:e>{base_xml}</m:e><m:sup>{sup_xml}</m:sup></m:sSup>'


def m_frac(num_xml, den_xml):
    return f'<m:f><m:num>{num_xml}</m:num><m:den>{den_xml}</m:den></m:f>'


def m_delim(inner_xml, beg='(', end=')'):
    return f'<m:d><m:dPr><m:begChr m:val="{beg}"/><m:endChr m:val="{end}"/></m:dPr><m:e>{inner_xml}</m:e></m:d>'


def m_nary(chr_sym, sub_xml, sup_xml, expr_xml, lim_loc='undOvr'):
    return (
        f'<m:nary><m:naryPr><m:chr m:val="{chr_sym}"/><m:limLoc m:val="{lim_loc}"/></m:naryPr>'
        f'<m:sub>{sub_xml}</m:sub><m:sup>{sup_xml}</m:sup><m:e>{expr_xml}</m:e></m:nary>'
    )


def make_omath(inner_xml):
    return parse_xml(f'<m:oMath {M_NS} {W_NS}>{inner_xml}</m:oMath>')


def make_omath_para(inner_xml):
    return parse_xml(f'<m:oMathPara {M_NS} {W_NS}><m:oMath>{inner_xml}</m:oMath></m:oMathPara>')


def inline_omml(token, sz=17, color_hex=None):
    R = lambda t, plain=False: m_r(t, plain=plain, sz=sz, color_hex=color_hex)
    if token == 'D_t':
        return make_omath(m_sub(R('D'), R('t')))
    if token == 'C_t':
        return make_omath(m_sub(R('C'), R('t')))
    if token == 'E_t':
        return make_omath(m_sub(R('E'), R('t')))
    if token == 'C_{t-5}':
        return make_omath(m_sub(R('C'), R('t') + R('−', True) + R('5', True)))
    if token == 'E_{t-5}':
        return make_omath(m_sub(R('E'), R('t') + R('−', True) + R('5', True)))
    if token == 'g_base':
        return make_omath(m_sub(R('g'), R('base', True)))
    if token == 'ΔG_t':
        return make_omath(R('Δ', True) + m_sub(R('G'), R('t')))
    if token == 't+10':
        return make_omath(R('t') + R('+', True) + R('10', True))
    if token == 't-5':
        return make_omath(R('t') + R('−', True) + R('5', True))
    if token == 'D_t < 25':
        return make_omath(m_sub(R('D'), R('t')) + R(' < ', True) + R('25', True))
    if token == '25 ≤ D_t < 60':
        return make_omath(R('25', True) + R(' ≤ ', True) + m_sub(R('D'), R('t')) + R(' < ', True) + R('60', True))
    if token == 'D_t ≥ 60':
        return make_omath(m_sub(R('D'), R('t')) + R(' ≥ ', True) + R('60', True))
    if token == 'C+15·rate':
        return make_omath(m_sub(R('C'), R('t') + R('−', True) + R('5', True)) + R(' + 15·', True) + R('rate', True))
    raise ValueError(token)


def display_eq_1(sz=17):
    R = lambda t, plain=False: m_r(t, plain=plain, sz=sz)
    return make_omath_para(
        R('Δ', True) + m_sub(R('G'), R('t')) + R(' = ', True) + R('max', True)
        + m_delim(R('0', True) + R(', ', True) + m_sub(R('G'), R('t')) + R(' − ', True) + R('1.15', True))
    )


def display_eq_2(sz=17):
    R = lambda t, plain=False: m_r(t, plain=plain, sz=sz)
    s_c = m_nary('∑', R('i') + R('=', True) + R('1', True), R('t'), R('Δ', True) + m_sub(R('G'), R('i')))
    s_e = m_nary('∑', R('i') + R('=', True) + R('1', True), R('t'), m_sup(m_delim(R('Δ', True) + m_sub(R('G'), R('i'))), R('2', True)))
    return make_omath_para(m_sub(R('C'), R('t')) + R(' = ', True) + s_c + R(',     ', True) + m_sub(R('E'), R('t')) + R(' = ', True) + s_e)


def display_eq_3(sz=17):
    R = lambda t, plain=False: m_r(t, plain=plain, sz=sz)
    f_c = m_frac(m_sub(R('C'), R('t')), R('80', True))
    f_e = m_frac(m_sub(R('E'), R('t')), R('100', True))
    brk = m_delim(R('0.70', True) + R(' × ', True) + f_c + R(' + ', True) + R('0.30', True) + R(' × ', True) + f_e, beg='[', end=']')
    lhs = m_sub(R('D'), R('t'))
    mid = R('min', True) + m_delim(R('100', True) + R(', ', True) + brk + R(' × ', True) + R('100', True))
    rhs = R('min', True) + m_delim(R('100', True) + R(', ', True) + R('0.875', True) + m_sub(R('C'), R('t')) + R(' + ', True) + R('0.30', True) + m_sub(R('E'), R('t')))
    return make_omath_para(lhs + R(' = ', True) + mid + R(' = ', True) + rhs)


TOKEN_PATTERN = re.compile(
    r'(25 ≤ D_t < 60|D_t < 25|D_t ≥ 60|C\+15·rate|C_\{t-5\}|E_\{t-5\}|g_base|ΔG_t|D_t|C_t|E_t|\bt\+10\b|\bt-5\b)'
)


def style_run(run, size=8.6, bold=False, color=DARK_RGB):
    run.font.name = FONT_NAME
    run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def add_rich_text(p, text, size=8.6, bold=False, color=DARK_RGB):
    """Append text with inline OMML equations automatically rendered."""
    color_hex = str(color) if color != DARK_RGB else None
    sz_hp = int(round(size * 2))
    pos = 0
    for m in TOKEN_PATTERN.finditer(text):
        if m.start() > pos:
            r = p.add_run(text[pos:m.start()])
            style_run(r, size=size, bold=bold, color=color)
        p._p.append(inline_omml(m.group(0), sz=sz_hp, color_hex=color_hex))
        pos = m.end()
    if pos < len(text):
        r = p.add_run(text[pos:])
        style_run(r, size=size, bold=bold, color=color)


def set_cell_shading(cell, fill_hex):
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def set_cell_margins(cell, top=30, bottom=30, left=55, right=55):
    tcMar = OxmlElement('w:tcMar')
    for m_k, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        nd = OxmlElement(f'w:{m_k}')
        nd.set(qn('w:w'), str(val))
        nd.set(qn('w:type'), 'dxa')
        tcMar.append(nd)
    cell._tc.get_or_add_tcPr().append(tcMar)


def set_table_borders(table, color=BORDER_HEX, sz="4"):
    table._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/>'
        f'</w:tblBorders>'
    ))


def add_section_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(5.0)
    p.paragraph_format.space_after = Pt(2.0)
    p.paragraph_format.keep_with_next = True
    p._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="1" w:color="{NAVY_HEX}"/></w:pBdr>'
    ))
    style_run(p.add_run(text), size=10.3, bold=True, color=NAVY_RGB)
    return p


def add_subsection_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(3.5)
    p.paragraph_format.space_after = Pt(1.4)
    p.paragraph_format.keep_with_next = True
    style_run(p.add_run(text), size=9.1, bold=True, color=BLUE_RGB)
    return p


def add_body(doc, text, space_after=1.8, bold_prefix=None, left_indent=0.0):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.09
    if left_indent:
        p.paragraph_format.left_indent = Cm(left_indent)
    if bold_prefix:
        add_rich_text(p, bold_prefix, size=8.4, bold=True, color=NAVY_RGB)
    add_rich_text(p, text, size=8.4, bold=False, color=DARK_RGB)
    return p


def add_equation_block(doc):
    tbl = doc.add_table(rows=3, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="D6E4F0"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="D6E4F0"/>'
        f'<w:left w:val="single" w:sz="12" w:space="0" w:color="1F618D"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="D6E4F0"/>'
        f'<w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    ))
    eqs = [(display_eq_1(17), "(1)"), (display_eq_2(17), "(2)"), (display_eq_3(17), "(3)")]
    widths = [Cm(16.2), Cm(1.6)]
    for i, (eq_xml, num_s) in enumerate(eqs):
        row = tbl.rows[i]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for j in range(2):
            cell = row.cells[j]
            cell.width = widths[j]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, "F8FAFC")
            set_cell_margins(cell, top=22 if i == 0 else 10, bottom=22 if i == 2 else 10, left=60, right=50)
        p_eq = row.cells[0].paragraphs[0]
        p_eq.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_eq.paragraph_format.space_before = Pt(0)
        p_eq.paragraph_format.space_after = Pt(0)
        p_eq.paragraph_format.keep_with_next = (i < 2)
        p_eq._p.append(eq_xml)

        p_num = row.cells[1].paragraphs[0]
        p_num.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_num.paragraph_format.space_before = Pt(0)
        p_num.paragraph_format.space_after = Pt(0)
        p_num.paragraph_format.keep_with_next = (i < 2)
        style_run(p_num.add_run(num_s), size=8.4, bold=True, color=NAVY_RGB)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(1.8)


def add_callout_box(doc, title, lines, bg_hex=HIGHLIGHT_BG_HEX, border_hex="145A32"):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Cm(17.8)
    cell = tbl.cell(0, 0)
    cell.width = Cm(17.8)
    tbl.rows[0]._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=50, bottom=50, left=105, right=95)
    cell._tc.get_or_add_tcPr().append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{BORDER_HEX}"/>'
        f'<w:left w:val="single" w:sz="18" w:space="0" w:color="{border_hex}"/>'
        f'</w:tcBorders>'
    ))
    p0 = cell.paragraphs[0]
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after = Pt(2.2)
    p0.paragraph_format.line_spacing = 1.12
    style_run(p0.add_run(title), size=9.0, bold=True, color=NAVY_RGB)
    for idx, item in enumerate(lines):
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.8 if idx < len(lines) - 1 else 0)
        p.paragraph_format.line_spacing = 1.12
        if isinstance(item, tuple):
            add_rich_text(p, item[0], size=8.4, bold=True, color=NAVY_RGB)
            add_rich_text(p, item[1], size=8.4, bold=False, color=DARK_RGB)
        else:
            add_rich_text(p, item, size=8.4, bold=False, color=DARK_RGB)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(1.8)


def add_styled_table(doc, headers, rows, col_widths_cm, highlight_row_idx=None, caption=None, left_align_cols=(0,)):
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(2.5)
        pc.paragraph_format.space_after = Pt(1.5)
        pc.paragraph_format.keep_with_next = True
        add_rich_text(pc, caption, size=8.3, bold=True, color=NAVY_RGB)

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl)

    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        cell.width = Cm(col_widths_cm[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=26, bottom=26, left=45, right=45)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_with_next = True
        add_rich_text(p, h, size=7.9, bold=True, color=WHITE_RGB)

    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        is_hl = (highlight_row_idx is not None and i == highlight_row_idx)
        bg = HIGHLIGHT_BG_HEX if is_hl else ("F8FAFC" if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            cell.width = Cm(col_widths_cm[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=20, bottom=20, left=45, right=45)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j in left_align_cols else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.07
            if i < len(rows) - 1:
                p.paragraph_format.keep_with_next = True
            add_rich_text(p, val, size=7.8, bold=is_hl or (j == 0), color=GREEN_RGB if is_hl else DARK_RGB)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(1.8)


def add_figure(doc, img_path, width_cm, caption):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(1.5)
    p_img.paragraph_format.space_after = Pt(1.0)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(img_path, width=Cm(width_cm))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(2.8)
    add_rich_text(p_cap, caption, size=7.9, bold=True, color=MUTED_RGB)


def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    style_run(p.add_run("- "), size=8.0, color=MUTED_RGB)
    r_pg = p.add_run()
    style_run(r_pg, size=8.0, color=MUTED_RGB)
    r_pg._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w')))
    r_pg._r.append(parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w')))
    r_pg._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w')))
    r_pg._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w')))
    style_run(p.add_run(" -"), size=8.0, color=MUTED_RGB)


def build_v3_report(docx_path, pdf_path):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.12)
    sec.bottom_margin = Cm(1.12)
    sec.left_margin = Cm(1.55)
    sec.right_margin = Cm(1.55)
    add_page_number_footer(sec)

    normal = doc.styles['Normal']
    normal.font.name = FONT_NAME
    normal._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    normal.font.size = Pt(8.6)

    # ================= HEADER (표지 없음, 논문형 1페이지 바로 시작) =================
    p_tag = doc.add_paragraph()
    p_tag.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tag.paragraph_format.space_before = Pt(0)
    p_tag.paragraph_format.space_after = Pt(1.5)
    style_run(p_tag.add_run("스마트 신선 물류 AI 예측 모델 연구 보고서"), size=8.5, bold=True, color=BLUE_RGB)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(2.0)
    style_run(
        p_title.add_run("IoT 충격 가속도 데이터 기반 사과 파손 사전 경보를 위한\nAI 분류 모델 비교 연구: Random Forest vs Decision Tree"),
        size=13.5, bold=True, color=NAVY_RGB
    )

    p_meta = doc.add_paragraph()
    p_meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_meta.paragraph_format.space_before = Pt(0)
    p_meta.paragraph_format.space_after = Pt(4.5)
    style_run(p_meta.add_run("작성자: 한성민   |   작성일: 2026년 12월 13일   |   데이터: 실제 차량 12회 주행 실험 (총 5,181건)"), size=8.3, color=MUTED_RGB)

    # ================= 1. 서론 (간결하게 핵심만!) =================
    add_section_heading(doc, "1. 서론: 연구 목적 및 AI 모델 비교 배경")
    add_body(
        doc,
        "운송 중 사과 타박상은 1.8G 이상의 순간 충격(Van Zeebroeck et al., 2007; Acıcan et al., 2007)과 반복 노면 진동에 의한 누적 피로(팔그렌-마이너 법칙; Lu & Zhou, 2009)로 발생한다. 도착 후 낙과·파손 사과를 사후 선별하는 기존 방식은 폐기 손실이 이미 확정되는 한계가 있으므로, 본 연구는 파손 임계 도달 전에 운전석 경보를 울리는 '사전 예방 예측 체계'를 목표로 한다. 이를 위해 실제 차량 12회 주행의 순수 충격 가속도(g_force) 시계열 5,181건에서 시계열 자기상관 누수를 원천 차단하는 주행 단위 분리(Session Split: 학습 8주행 4,285건 vs 미학습 테스트 4주행 896건)를 적용하고, AI 방법 A(Random Forest)와 AI 방법 B(Decision Tree)를 정밀 비교하여 방법 A를 최종 선정한 근거를 규명한다."
    )

    # ================= 2. 실험 설계 요약 (앞부분 압축!) =================
    add_section_heading(doc, "2. 데이터·손상 지수 수식 및 핵심 입력 변수 설계")

    add_subsection_heading(doc, "2.1 통합 손상 지수 수식 및 USDA 단일 기준(1등급=1기준) 정의")
    add_body(
        doc,
        "외생 노이즈(온도·조도)를 배제한 순수 충격 가속도에서 주행별 독립 적분으로 ① 평탄 주행 기저 진동(1.15G) 이하를 제거한 유효 초과 충격량(ΔG_t), ② 선형 누적 충격량(C_t)과 제곱 누적 에너지(E_t), ③ 반복 피로(70%)와 강한 충돌 파괴 에너지(30%)를 결합한 통합 손상 지수(D_t)를 식 (1)~(3)과 같이 산출한다.",
        space_after=2.0
    )
    add_equation_block(doc)
    add_body(
        doc,
        "사과 품질 등급은 운송 중 밀봉 박스 내 멍 직경(mm)을 실시간 측정할 수 없으므로, USDA 연방 규정(7 CFR Part 51, §§51.316~51.318)의 타박상 결함 3단계 및 '작은 멍의 복합 누적' 조항에 근거해 단일 지표 D_t로 1:1 대리 매핑(Proxy Mapping)하였다: Grade A(정상, D_t < 25, 3,034건), Grade B(주의, 25 ≤ D_t < 60, 578건), Grade C(위험, D_t ≥ 60, 1,569건). 기존 Grade B에 혼합되던 순간 충격(≥1.8G) OR 조건을 독립 Peak Alert로 분리해 B→A 역행 모순(37건→0건)을 완전 해소하였다. 또한 민감도 테스트 결과 가중치 80:20~50:50(등급 변동 ≤1.1%, C 100%, 선행 +24~26스텝), 기저 임계치 1.10~1.15G, 등급 경계 ±10%(정확도 94.3~94.9%) 전 구간에서 강건성을 확인하였다(E_t 제외 시 조기경보 -2스텝 실패, C_t 제외 시 F1 75.3% 급락)."
    )

    add_subsection_heading(doc, "2.2 사전 검증: 단순 규칙의 한계 및 핵심 3변수 경량 입력 확정")
    add_body(
        doc,
        "1스텝은 IoT 센서가 데이터를 1회 계측·전송한 기록 단위(주행별 중앙값 5~15초)이며, 시차 분리(t-5 입력 → t+10 미래 등급 예측)로 후보 변수 6종을 설계하였다. 본 AI 모델 비교에 앞서 단순 충격량 규칙과 입력 변수 개수별(1·2·3·6개) Ablation을 검증한 핵심 결과를 [표 1]에 요약하였다. 단순 유지 규칙은 정확도 숫자만 높을 뿐 선행 경보가 0스텝 이하로 예방이 불가능하고, 1개 변수는 위험 미탐(14.5%) 또는 주의 붕괴(33.0%)가 발생한다. 반면 핵심 3변수(C_{t-5}, E_{t-5}, shock_rate)는 6개 전체(95.42%)와 단 0.22%p(2건) 차이로 사실상 동등한 성능(95.20%)을 달성하므로, 모델 복잡도와 과적합 위험을 줄이기 위해 변수를 절반으로 경량화한 핵심 3변수를 공통 입력으로 확정하였다."
    )
    add_styled_table(
        doc,
        ["비교 대상 (미학습 테스트 4주행, 896건)", "정확도", "Macro F1", "정상 오경보", "위험(C) 재현", "선행 경보(Lead)", "핵심 검증 결론"],
        [
            ["단순규칙① 현재 등급 유지 (t→t+10)", "96.65%", "92.79%", "0건", "95.00%", "0스텝 (불가)", "파손 시점 알림 → 사전 예방 불가"],
            ["단순규칙② 선형 외삽 (C+15·rate)", "86.50%", "72.89%", "1건", "55.00%", "-79스텝 (실패)", "비선형 에너지 급증 미반영"],
            ["RF 1변수 (C 또는 E 단독)", "93.1~94.1%", "80.4~87.8%", "1~12건", "85.5~100%", "+25~27스텝", "C 미탐 14.5% 또는 B 재현 33% 붕괴"],
            ["★ RF 핵심 3변수 (C_{t-5}, E_{t-5}, 속도)", "95.20%", "87.87%", "1건", "100.00%", "+25스텝 (5분16초)", "변수 50% 경량화 + 최적 균형 확정"],
            ["RF 6변수 전체 (+단기 변동 3종)", "95.42%", "88.54%", "1건", "100.00%", "+25스텝 (5분16초)", "3변수 대비 +0.22%p(단 2건 차이)"]
        ],
        [4.5, 1.7, 1.7, 1.6, 1.8, 2.5, 4.0],
        highlight_row_idx=3,
        caption="[표 1] 단순 규칙의 예방 한계 및 입력 변수 Ablation 검증 요약 (핵심 3변수 확정 근거)"
    )

    # ================= 3. 핵심 섹션: AI 방법 비교 (Random Forest vs Decision Tree) =================
    add_section_heading(doc, "3. AI 방법 비교: Random Forest(방법 A) vs Decision Tree(방법 B) 및 선정 이유")

    add_subsection_heading(doc, "3.1 비교 대상 AI 두 방법론의 구조적 차이 및 학습 설계")
    add_body(
        doc,
        "동일한 핵심 3변수(C_{t-5}, E_{t-5}, shock_rate)와 주행 단위 분할(학습 8주행 4,285건 / 미학습 테스트 4주행 896건: 기존 분리 고위험 10/02 return·주의 10/11 + 신규 안전 11/15·11/16) 조건에서 비선형 트리 기반 두 AI 방법론을 직접 비교하였다([표 2])."
    )
    add_styled_table(
        doc,
        ["비교 항목", "AI 방법 A: 초경량 Random Forest (최종 선정)", "AI 방법 B: 단일 Decision Tree (비교 대조군)"],
        [
            ["모델 구조 및 원리", "부트스트랩 표본과 무작위 변수 분할로 100그루 트리를 병렬 학습 후 다수결·확률 평균(Bagging) 결합 (Breiman, 2001)", "단일 결정 트리 1개로 조건 분기 규칙을 순차 생성 (직관적 해석은 용이하나 단일 경계에 전적으로 의존)"],
            ["과적합 제어 전략", "4-Fold GroupKFold GridSearchCV(Macro F1 기준)로 주행 단위 교차검증 → max_depth=8, min_samples_leaf=5 규제 도출", "깊이 제약 없이 학습 데이터를 완전 분할하여 학습 주행의 국소 경계값·노이즈까지 암기(Overfitting)할 위험 높음"],
            ["확률 출력 및 경보 특성", "100그루 앙상블 평균으로 연속적이고 보정된 파손 확률 산출 → '확률 ≥50% 선제 경보' 작동 안정성 우수", "리프 노드 순도가 높아 예측 확률이 0 또는 1로 극단화 → 미학습 주행 경계 구간에서 확률 변별력 급락"]
        ],
        [3.2, 7.4, 7.2],
        caption="[표 2] AI 방법 A(Random Forest)와 AI 방법 B(Decision Tree)의 구조적·학습 설계 비교"
    )

    add_subsection_heading(doc, "3.2 미학습 테스트 주행(4건, 896건) 정량 성능 및 주행별 일반화 비교")
    add_body(
        doc,
        "학습에 전혀 사용하지 않은 4개 주행 전체에 두 모델을 투입한 결과를 [표 3]과 [그림 1]에 제시하였다. 방법 B(Decision Tree)는 학습 주행 정확도 100.00%로 완전히 암기한 반면, 미학습 테스트에서는 정확도 94.31%(오답 51건), ROC-AUC 92.08%로 일반화 성능이 저하되었다. 특히 실제 파손이 발생한 가장 중요한 고위험 주행(10/02 return, 478건)에서 90.38%에 그쳤다. 참고로 비교 공정성을 확인하기 위해 DT에도 RF와 동일한 4-Fold GroupKFold 규제를 적용해 보았으나(max_depth=4, min_samples_leaf=2), 오히려 테스트 정확도 91.52%·F1 79.79%·ROC-AUC 91.92%로 하락하고 오경보 20건이 그대로 유지되어 단일 트리의 구조적 한계가 확인되었다. 반면 방법 A(Random Forest)는 미학습 전체 정확도 95.20%(오답 43건), ROC-AUC 99.12%(+7.04%p 압도), 고위험 주행 93.93%(+3.55%p 우위)와 신규 주행 2건 모두 100.0% 완벽 예측을 달성하였다."
    )
    add_styled_table(
        doc,
        ["평가 지표 (미학습 테스트 4주행, 896건)", "방법 B: Decision Tree (DT)", "방법 A: Random Forest (RF)", "방법 A의 비교 우위"],
        [
            ["학습 주행(8개, 4,285건) 정확도 (Train)", "100.00% (학습 주행 완전 암기)", "99.91% (깊이·리프 규제 적용)", "분기 복잡도 제한(미학습 일반화 입증)"],
            ["미학습 테스트 전체 정확도 (Test, 896건)", "94.31% (오답 51건)", "95.20% (오답 43건)", "+0.89%p (오답 8건 감축)"],
            ["테스트 Macro F1 / ROC-AUC", "87.86% / 92.08%", "87.87% / 99.12%", "ROC-AUC +7.04%p 압도적 우위"],
            ["정상 주행 오경보 (Grade A 605건 중)", "20건 (정상 특이도 96.69%)", "단 1건 (정상 특이도 99.83%)", "오경보 95.0% 감축"],
            ["파손 위험 적중률 (Grade C 200건 중)", "200/200건 (100.0%)", "200/200건 (100.0%)", "위험 미탐지 0건"],
            ["고위험 테스트 주행 (10/02 return, 478건)", "90.38%", "93.93%", "+3.55%p 우위"],
            ["주의(10/11) / 신규(11/15·11/16) 주행", "97.25% / 100.0%·100.0%", "92.31% / 100.0%·100.0%", "신규 안전 주행 100% 완벽 예측"]
        ],
        [5.8, 3.8, 4.2, 4.0],
        highlight_row_idx=3,
        caption="[표 3] AI 방법 B(Decision Tree) vs AI 방법 A(Random Forest) 미학습 주행 정량 성능 비교"
    )
    add_figure(
        doc,
        os.path.join("results", "v2", "v2_fig5_dt_vs_rf_comp.png"),
        13.6,
        "[그림 1] 방법 B(DT) vs 방법 A(RF) 비교: (좌) 학습/테스트 정확도·F1·ROC-AUC 비교, (우) 미학습 4개 주행별 예측 정확도"
    )

    add_subsection_heading(doc, "3.3 오차 행렬(Confusion Matrix) 정밀 분석: 오경보 차단력의 결정적 차이")
    add_body(
        doc,
        "[그림 2]의 오차 행렬은 두 모델의 실전 운용 신뢰성 차이를 가장 극명하게 보여준다. 실제 정상 주행 구간(Grade A, 605건)에서 방법 B(DT)는 단일 분기 경계에 과도하게 민감해 20건을 주의(Grade B)로 잘못 경보하였다. 반면 방법 A(RF)는 100그루 나무의 다수결 합의 덕분에 605건 중 604건을 정확히 안전으로 판정하고 오경보를 단 1건(특이도 99.83%)으로 줄였다. 비록 RF가 A↔B 경계에서 다소 보수적으로 판정해 Grade B(91건) 재현율(53.8% vs DT 65.9%)은 소폭 낮으나, 그 대가로 정상 주행 오경보를 95.0% 차단하고 실제 파손 위험 구간(Grade C, 200건)을 단 한 건의 누락도 없이 200/200건(100.0%) 전량 적중시켜 실전 최적의 균형(Trade-off)을 달성하였다."
    )
    add_figure(
        doc,
        os.path.join("results", "v2", "v2_fig6_confusion_matrices.png"),
        13.4,
        "[그림 2] 미학습 테스트 주행(896건) 오차 행렬 비교: (좌) 방법 B(DT, 정상 오경보 20건) vs (우) 방법 A(RF, 정상 오경보 단 1건)"
    )

    add_subsection_heading(doc, "3.4 방법 B(Decision Tree) 대신 방법 A(Random Forest)를 최종 선정한 4가지 핵심 이유")
    add_callout_box(
        doc,
        "★ 핵심 결론: A(Random Forest)와 B(Decision Tree) 중 A를 최종 모델로 선정한 4가지 근거",
        [
            ("1) 선제 경보의 핵심 기반인 압도적 확률 변별력 (ROC-AUC 99.12% vs 92.08%, +7.04%p): ",
             "본 연구의 사전 경보는 단순 클래스 출력이 아니라 '미래 Grade C 예측 확률 ≥50%' 시점에 경보를 발령하는 구조이다. 단일 트리(B)는 학습 주행 100% 암기로 리프 확률이 0/1로 극단화되어 미학습 ROC-AUC가 92.08%에 그친 반면, 랜덤 포레스트(A)는 100그루 앙상블 평균으로 99.12%의 정교한 확률 변별력을 확보하였다."),
            ("2) 실운전 현장의 알람 피로 원천 차단 — 정상 주행 오경보 95.0% 감축 (20건 → 단 1건): ",
             "평탄한 정상 주행 중 거짓 경보가 반복되면 운전자가 경보장치를 꺼버리는 현장 실패로 이어진다. RF(A)는 DT(B) 대비 정상 구간 오경보를 20건에서 단 1건으로 95.0% 줄여(특이도 99.83%) 현장 신뢰성을 결정적으로 높였다."),
            ("3) 실제 파손이 발생하는 고위험 주행 우위 (+3.55%p) 및 전체 오답 감축: ",
             "소규모 주의 주행(10/11, 182건)에서는 DT가 일시적으로 높았으나, 실제 파손이 발생해 사전 경보가 가장 중요한 고위험 주행(10/02 return, 478건)에서 RF가 93.93%로 DT(90.38%)를 +3.55%p 앞섰고 전체 오답도 51건→43건으로 감축하였다."),
            ("4) 신규 주행 완벽 일반화 및 연산·복잡도 대비 효율성: ",
             "신규 측정 주행 2건(11/15·11/16) 모두 100.0%를 달성하면서도, 핵심 3변수와 100그루 경량 구조(최대 깊이 8)만으로 6변수 전체(95.42%)와 단 0.22%p 차이인 95.20%를 기록해 과적합 위험과 모델 복잡도를 동시에 낮춘 가장 균형 잡힌 선택이다.")
        ]
    )

    # ================= 4. 최종 모델(방법 A) 실증 검증 및 최종 선정 종합 판단 =================
    add_section_heading(doc, "4. 최종 선정 모델(Random Forest)의 실증 검증 및 선정 종합 판단")
    add_body(
        doc,
        "최종 선정된 방법 A(경량 RF 3변수)가 실제 미학습 고위험 주행에서 사전 경보 목적을 충족하는지 검증한 결과를 [그림 3]에 제시하였다. 특성 중요도는 직전 누적 초과 충격량(C_{t-5}) 43.2%, 직전 누적 충격 에너지(E_{t-5}) 41.4%, 시간당 충격 축적 속도(shock_rate) 15.4%로 세 핵심 변수가 고르게 기여하였다([그림 3] 좌). 또한 학습에 전혀 사용하지 않은 고위험 주행(10/02 return)에서 실제 손상 지수가 Grade C(60점)에 도달한 시점은 289스텝(11:44:19)이었으나, 방법 A(RF)는 앙상블 기반의 안정적 확률 추정 덕분에 그보다 25스텝(실측 타임스탬프 기준 316초, 약 5분 16초) 앞선 264스텝(11:39:03)에 파손 위험 확률 50%를 돌파하며 선제 경보 발령에 성공하였다([그림 3] 우)."
    )
    add_figure(
        doc,
        os.path.join("results", "report", "rep_fig4_imp_warning.png"),
        13.5,
        "[그림 3] 최종 선정 방법 A(RF): (좌) 핵심 3변수 중요도, (우) 미학습 고위험 주행 25스텝(실측 5분 16초) 전 선제 경보 실증"
    )
    add_styled_table(
        doc,
        ["모델 선정 평가 기준", "방법 A: Random Forest (최종 선정)", "방법 B: Decision Tree (탈락)", "방법 A 최종 선택 판단 근거"],
        [
            ["일반화 및 과적합 억제", "Test 95.20% / AUC 99.12% (규제)", "Train 100% 암기 → AUC 92.08%", "미학습 확률 변별력 +7.04%p 압도"],
            ["정상 주행 오경보 억제", "605건 중 단 1건 (특이도 99.83%)", "605건 중 20건 (특이도 96.69%)", "오경보 95.0% 감축 → 알람 신뢰성 확보"],
            ["고위험 파손 주행 예측", "10/02 return 93.93% / C 100.0%", "10/02 return 90.38% / C 100.0%", "핵심 파손 주행 정확도 +3.55%p 우위"],
            ["선제 조기 경보 안정성", "파손 25스텝(실측 5분 16초) 전 경보", "확률 0%/100% 극단화(단계 추정 불가)", "보정된 앙상블 확률 기반 안정적 경보"],
            ["신규 주행·경량 효율성", "신규 2주행 100% / 핵심 3변수·100트리", "신규 2주행 100% / 단일 트리 취약", "성능 손실 없이 안정성·경량성 동시 확보"]
        ],
        [3.4, 4.9, 4.7, 4.8],
        caption="[표 4] AI 방법 A(Random Forest) vs 방법 B(Decision Tree) 최종 모델 선정 종합 판단표"
    )

    # ================= 5. 결론 및 참고문헌 =================
    add_section_heading(doc, "5. 결론: Random Forest 최종 선정 요약")
    add_body(
        doc,
        "본 연구는 사과 운송 충격 가속도 데이터(12회 주행, 5,181건)를 주행 단위 분리 환경에서 검증하며, 단순 규칙의 사전 예방 불가 한계(0스텝)와 입력 변수 Ablation(핵심 3변수 확정)을 거친 뒤 AI 방법 A(Random Forest)와 방법 B(Decision Tree)를 정밀 비교하였다. 결론적으로 방법 B(Decision Tree)는 학습 주행의 완전 암기(100.0%)로 인해 미학습 주행에서 확률 변별력 저하(ROC-AUC 92.08%)와 정상 구간 오경보 급증(20건)이라는 명확한 한계를 노출하였다. 반면 방법 A(Random Forest)는 다수 트리 배깅과 주행 단위 교차검증(GroupKFold) 규제를 통해 ① 미학습 정확도 95.20%(오답 51→43건), ② 압도적 확률 변별력 ROC-AUC 99.12%(+7.04%p), ③ 정상 주행 오경보 95.0% 감축(20건→단 1건, 특이도 99.83%), ④ 고위험 파손 주행 정확도 +3.55%p 우위(93.93%) 및 파손 위험(Grade C) 100.0% 적중, ⑤ 실제 파손 25스텝(실측 5분 16초) 전 선제 경보를 모두 입증하였다. 따라서 오경보 억제와 사전 파손 예방 신뢰성을 동시에 만족하는 방법 A(초경량 3변수 Random Forest)를 본 연구의 최종 AI 모델로 선정하였다."
    )
    add_body(
        doc,
        "다만 본 연구의 손상 지수 D_t 등급 경계(25/60점)는 USDA 연방 규정(7 CFR Part 51)에 대응시킨 대리 지표(Proxy)이므로, 향후 실제 품종별 타박상 직경(mm) 실측값과의 보정(Calibration)을 통해 실측 정합성을 한층 높일 수 있다.",
        space_after=2.0
    )

    add_section_heading(doc, "참고문헌 (References)")
    refs = [
        "[1] USDA Agricultural Marketing Service (AMS), United States Standards for Grades of Apples, 7 CFR Part 51, Subpart B (§§ 51.300–51.318).",
        "[2] Lu, L. X., & Zhou, D. Z. (2009). Model for vibration-cumulative bruising of fruit based on fatigue damage theory. Transactions of the Chinese Society of Agricultural Engineering.",
        "[3] Van Zeebroeck, M., et al. (2007). Impact damage of apples during transport and handling. Postharvest Biology and Technology, 45(2), 157–167.",
        "[4] Acıcan, T., Alibaş, K., & Özelkök, I. S. (2007). Mechanical damage to apples during transport in wooden crates. Biosystems Engineering, 96(2), 239–248.",
        "[5] Breiman, L. (2001). Random Forests. Machine Learning, 45(1), 5–32."
    ]
    for ref in refs:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.0)
        p.paragraph_format.line_spacing = 1.05
        style_run(p.add_run(ref), size=7.6, color=MUTED_RGB)

    doc.save(docx_path)
    print(f"[완료] AI 핵심집중 v3 DOCX 저장: {docx_path}")

    abs_docx = os.path.abspath(docx_path)
    abs_pdf = os.path.abspath(pdf_path)
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    try:
        wdoc = word.Documents.Open(abs_docx)
        wdoc.Repaginate()
        pages = wdoc.ComputeStatistics(2)
        wdoc.ExportAsFixedFormat(abs_pdf, 17)
        wdoc.Close(False)
        print(f"[검증] Word PDF 변환 완료: {pdf_path} | 정확 페이지 수 = {pages} 페이지")
        return pages
    finally:
        word.Quit()


if __name__ == "__main__":
    build_v3_report(
        "사과_운송_충격예측_AI모델비교_레포트_v3_핵심요약.docx",
        "사과_운송_충격예측_AI모델비교_레포트_v3_핵심요약.pdf"
    )
