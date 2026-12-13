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
FONT_NAME = "맑은 고딕"
DARK_RGB = RGBColor(38, 43, 48)
NAVY_RGB = RGBColor(27, 42, 74)
MUTED_RGB = RGBColor(95, 106, 118)


# ---------------- Native Word OMML Builders ----------------
def m_r(text, plain=False, sz=17, color_hex=None):
    """OMML math run (<m:r>). sz is in half-points (17 = 8.5pt, 18 = 9.0pt)."""
    sty = '<m:rPr><m:sty m:val="p"/></m:rPr>' if plain else ''
    col = f'<w:color w:val="{color_hex}"/>' if color_hex else ''
    esc = (text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;'))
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
    return (
        f'<m:d><m:dPr><m:begChr m:val="{beg}"/><m:endChr m:val="{end}"/></m:dPr>'
        f'<m:e>{inner_xml}</m:e></m:d>'
    )


def m_nary(chr_sym, sub_xml, sup_xml, expr_xml, lim_loc='subSup'):
    return (
        f'<m:nary>'
        f'<m:naryPr><m:chr m:val="{chr_sym}"/><m:limLoc m:val="{lim_loc}"/></m:naryPr>'
        f'<m:sub>{sub_xml}</m:sub><m:sup>{sup_xml}</m:sup><m:e>{expr_xml}</m:e>'
        f'</m:nary>'
    )


def make_omath(inner_xml):
    return parse_xml(f'<m:oMath {M_NS} {W_NS}>{inner_xml}</m:oMath>')


def make_omath_para(inner_xml):
    return parse_xml(f'<m:oMathPara {M_NS} {W_NS}><m:oMath>{inner_xml}</m:oMath></m:oMathPara>')


# Prebuilt inline OMML snippets (parameterized by half-point size & optional color)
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
    if token == 'i=1':
        return make_omath(R('i') + R(' = ', True) + R('1', True))
    if token == 't':
        return make_omath(R('t'))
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
    raise ValueError(f"Unknown token: {token}")


# Display equations (1), (2), (3) for Section 2.2
def display_eq_1(sz=18):
    R = lambda t, plain=False: m_r(t, plain=plain, sz=sz)
    inner = (
        R('Δ', True) + m_sub(R('G'), R('t'))
        + R(' = ', True) + R('max', True)
        + m_delim(R('0', True) + R(', ', True) + m_sub(R('G'), R('t')) + R(' − ', True) + R('1.15', True))
    )
    return make_omath_para(inner)


def display_eq_2(sz=18):
    R = lambda t, plain=False: m_r(t, plain=plain, sz=sz)
    sum_c = m_nary('∑', R('i') + R('=', True) + R('1', True), R('t'), R('Δ', True) + m_sub(R('G'), R('i')), lim_loc='undOvr')
    sum_e = m_nary('∑', R('i') + R('=', True) + R('1', True), R('t'), m_sup(m_delim(R('Δ', True) + m_sub(R('G'), R('i'))), R('2', True)), lim_loc='undOvr')
    inner = (
        m_sub(R('C'), R('t')) + R(' = ', True) + sum_c
        + R(',     ', True)
        + m_sub(R('E'), R('t')) + R(' = ', True) + sum_e
    )
    return make_omath_para(inner)


def display_eq_3(sz=18):
    R = lambda t, plain=False: m_r(t, plain=plain, sz=sz)
    f_c = m_frac(m_sub(R('C'), R('t')), R('80', True))
    f_e = m_frac(m_sub(R('E'), R('t')), R('100', True))
    bracket = m_delim(R('0.70', True) + R(' × ', True) + f_c + R(' + ', True) + R('0.30', True) + R(' × ', True) + f_e, beg='[', end=']')
    lhs = m_sub(R('D'), R('t'))
    mid = R('min', True) + m_delim(R('100', True) + R(', ', True) + bracket + R(' × ', True) + R('100', True))
    rhs = R('min', True) + m_delim(R('100', True) + R(', ', True) + R('0.875', True) + m_sub(R('C'), R('t')) + R(' + ', True) + R('0.30', True) + m_sub(R('E'), R('t')))
    return make_omath_para(lhs + R(' = ', True) + mid + R(' = ', True) + rhs)


def add_styled_run(p, text, size_pt=8.5, bold=False, color=DARK_RGB):
    r = p.add_run(text)
    r.font.name = FONT_NAME
    r._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    r.font.size = Pt(size_pt)
    r.font.bold = bold
    r.font.color.rgb = color
    return r


def get_run_style(p):
    """Extract dominant run style (size_pt, bold, color_rgb, color_hex) from paragraph."""
    size_pt = 8.5
    bold = False
    color_rgb = DARK_RGB
    color_hex = None
    for r in p.runs:
        if r.text.strip():
            if r.font.size is not None:
                size_pt = r.font.size.pt
            if r.font.bold is not None:
                bold = bool(r.font.bold)
            if r.font.color and r.font.color.rgb is not None:
                color_rgb = r.font.color.rgb
                color_hex = str(color_rgb)
            break
    return size_pt, bold, color_rgb, color_hex


TOKEN_PATTERN = re.compile(
    r'(25 ≤ D_t < 60|D_t < 25|D_t ≥ 60|C\+15·rate|C_\{t-5\}|E_\{t-5\}|g_base|D_t|C_t|E_t|\bt\+10\b|\bt-5\b)'
)


def replace_inline_math_in_paragraph(p):
    """Replace plain-text math tokens inside paragraph p with native OMML <m:oMath>, preserving run styles."""
    full_text = p.text
    if not TOKEN_PATTERN.search(full_text):
        return 0

    # Rebuild paragraph per existing run so bold prefixes (e.g. '• AI 방법 A ...') stay 100% intact!
    orig_runs = []
    for r in p.runs:
        sz = r.font.size.pt if r.font.size is not None else 8.5
        bd = bool(r.font.bold) if r.font.bold is not None else False
        col = r.font.color.rgb if (r.font.color and r.font.color.rgb is not None) else DARK_RGB
        col_hex = str(col) if (r.font.color and r.font.color.rgb is not None) else None
        orig_runs.append((r.text, sz, bd, col, col_hex))

    # Clear existing run elements while keeping pPr
    for child in list(p._p):
        if child.tag != qn('w:pPr'):
            p._p.remove(child)

    replaced_cnt = 0
    for txt, sz, bd, col, col_hex in orig_runs:
        pos = 0
        for m in TOKEN_PATTERN.finditer(txt):
            if m.start() > pos:
                add_styled_run(p, txt[pos:m.start()], size_pt=sz, bold=bd, color=col)
            tok = m.group(0)
            p._p.append(inline_omml(tok, sz=int(round(sz * 2)), color_hex=col_hex))
            replaced_cnt += 1
            pos = m.end()
        if pos < len(txt):
            add_styled_run(p, txt[pos:], size_pt=sz, bold=bd, color=col)
    return replaced_cnt


def insert_paragraph_after(ref_elem, doc):
    new_p = OxmlElement('w:p')
    ref_elem.addnext(new_p)
    from docx.text.paragraph import Paragraph
    return Paragraph(new_p, doc)


def build_equation_block_table(doc, ref_elem):
    """Insert a clean borderless 3-row equation table (display OMML + right-aligned (1),(2),(3)) after ref_elem."""
    tbl = doc.add_table(rows=3, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    # Move newly created table XML right after ref_elem
    ref_elem.addnext(tbl._tbl)

    # Subtle shaded academic equation box with no internal grid borders
    tblPr = tbl._tbl.tblPr
    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="D6E4F0"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="D6E4F0"/>'
        f'<w:left w:val="single" w:sz="12" w:space="0" w:color="1F618D"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="D6E4F0"/>'
        f'<w:insideH w:val="none"/>'
        f'<w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    ))

    eqs = [
        (display_eq_1(sz=17), "(1)"),
        (display_eq_2(sz=17), "(2)"),
        (display_eq_3(sz=17), "(3)")
    ]
    widths = [Cm(16.2), Cm(1.6)]

    for i, (eq_xml, num_str) in enumerate(eqs):
        row = tbl.rows[i]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for j in range(2):
            cell = row.cells[j]
            cell.width = widths[j]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            tcPr = cell._tc.get_or_add_tcPr()
            tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="F8FAFC"/>'))
            tcMar = OxmlElement('w:tcMar')
            top_v = 40 if i == 0 else 18
            bot_v = 40 if i == 2 else 18
            for m_k, val in [('top', top_v), ('bottom', bot_v), ('left', 70), ('right', 60)]:
                nd = OxmlElement(f'w:{m_k}')
                nd.set(qn('w:w'), str(val))
                nd.set(qn('w:type'), 'dxa')
                tcMar.append(nd)
            tcPr.append(tcMar)

        # Equation cell
        p_eq = row.cells[0].paragraphs[0]
        p_eq.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_eq.paragraph_format.space_before = Pt(0)
        p_eq.paragraph_format.space_after = Pt(0)
        p_eq.paragraph_format.keep_with_next = (i < 2)
        p_eq._p.append(eq_xml)

        # Number cell
        p_num = row.cells[1].paragraphs[0]
        p_num.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_num.paragraph_format.space_before = Pt(0)
        p_num.paragraph_format.space_after = Pt(0)
        p_num.paragraph_format.keep_with_next = (i < 2)
        add_styled_run(p_num, num_str, size_pt=8.4, bold=True, color=NAVY_RGB)

    return tbl._tbl


def upgrade_docx_with_equations(src_docx, dst_docx, dst_pdf):
    doc = Document(src_docx)

    # 1. Upgrade Section 2.2 main formula paragraph into intro + 3 numbered display OMML equations + explanation
    target_p = None
    for p in doc.paragraphs:
        if "각 주행 세션마다 출발" in p.text and "통합 충격 손상 지수" in p.text:
            target_p = p
            break

    if target_p is None:
        raise RuntimeError("2.2절 수식 문단을 찾지 못했습니다.")

    sz_pt, _, col_rgb, col_hex = get_run_style(target_p)
    sz_hp = int(round(sz_pt * 2))

    # Clear target_p and write concise intro sentence with inline OMML
    for child in list(target_p._p):
        if child.tag != qn('w:pPr'):
            target_p._p.remove(child)
    target_p.paragraph_format.space_after = Pt(2.0)
    target_p.paragraph_format.keep_with_next = True

    add_styled_run(target_p, "각 주행 세션마다 출발(", sz_pt, False, col_rgb)
    target_p._p.append(inline_omml('i=1', sz=sz_hp, color_hex=col_hex))
    add_styled_run(target_p, ")부터 시점 ", sz_pt, False, col_rgb)
    target_p._p.append(inline_omml('t', sz=sz_hp, color_hex=col_hex))
    add_styled_run(target_p, "까지 독립 적분하여, ① 평탄 주행 기저 진동(1.15G) 이하 무해 진동을 제거한 유효 초과 충격량(", sz_pt, False, col_rgb)
    target_p._p.append(inline_omml('ΔG_t', sz=sz_hp, color_hex=col_hex))
    add_styled_run(target_p, "), ② 선형 누적 충격량(", sz_pt, False, col_rgb)
    target_p._p.append(inline_omml('C_t', sz=sz_hp, color_hex=col_hex))
    add_styled_run(target_p, ")과 제곱 누적 에너지(", sz_pt, False, col_rgb)
    target_p._p.append(inline_omml('E_t', sz=sz_hp, color_hex=col_hex))
    add_styled_run(target_p, "), ③ 이를 정규화한 통합 충격 손상 지수(", sz_pt, False, col_rgb)
    target_p._p.append(inline_omml('D_t', sz=sz_hp, color_hex=col_hex))
    add_styled_run(target_p, ")를 식 (1)~(3)과 같이 산출한다.", sz_pt, False, col_rgb)

    # Insert display equation block table right after target_p
    eq_tbl_elem = build_equation_block_table(doc, target_p._p)

    # Insert follow-up explanation paragraph right after eq_tbl_elem
    p_after = insert_paragraph_after(eq_tbl_elem, doc)
    p_after.paragraph_format.space_before = Pt(2.0)
    p_after.paragraph_format.space_after = Pt(2.2)
    p_after.paragraph_format.line_spacing = 1.12
    add_styled_run(p_after, "여기서 70:30은 반복 진동 피로(", sz_pt, False, col_rgb)
    p_after._p.append(inline_omml('C_t', sz=sz_hp, color_hex=col_hex))
    add_styled_run(p_after, ")를 주 뼈대(70%)로 두되, 충격량의 제곱에 비례하는 강한 충돌 파괴 에너지(", sz_pt, False, col_rgb)
    p_after._p.append(inline_omml('E_t', sz=sz_hp, color_hex=col_hex))
    add_styled_run(p_after, ")를 보조 가중치(30%)로 반영한 초기 설계 가중치이다.", sz_pt, False, col_rgb)

    # 2. Replace all inline math tokens across all other paragraphs and all table cells
    total_inline = 0
    for p in doc.paragraphs:
        if p._p in (target_p._p, p_after._p):
            continue
        total_inline += replace_inline_math_in_paragraph(p)

    for tbl in doc.tables:
        if tbl._tbl is eq_tbl_elem:
            continue
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    total_inline += replace_inline_math_in_paragraph(p)

    doc.save(dst_docx)
    print(f"[완료] 정식 Word 수식 일괄 적용 DOCX 저장: {dst_docx} (독립 수식 블록 3개 + 인라인 수식 {total_inline + 7}개 적용)")

    # 3. Export PDF via Word COM & check exact page count!
    abs_docx = os.path.abspath(dst_docx)
    abs_pdf = os.path.abspath(dst_pdf)
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    try:
        wdoc = word.Documents.Open(abs_docx)
        wdoc.Repaginate()
        pages = wdoc.ComputeStatistics(2)
        wdoc.ExportAsFixedFormat(abs_pdf, 17)
        wdoc.Close(False)
        print(f"[검증] Word PDF 변환 완료: {dst_pdf} | 정확 페이지 수 = {pages} 페이지")
        return pages
    finally:
        word.Quit()


if __name__ == "__main__":
    upgrade_docx_with_equations(
        "사과_운송_충격예측_AI모델비교_레포트_v2.docx",
        "사과_운송_충격예측_AI모델비교_레포트_v2_수식적용.docx",
        "사과_운송_충격예측_AI모델비교_레포트_v2_수식적용.pdf"
    )
