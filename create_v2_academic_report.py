import glob
import os
import warnings
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
import win32com.client

from sklearn.ensemble import RandomForestClassifier
from sklearn.model_selection import GridSearchCV, GroupKFold
from sklearn.metrics import accuracy_score, f1_score, confusion_matrix

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

warnings.filterwarnings('ignore')
plt.rcParams['font.family'] = 'Malgun Gothic'
plt.rcParams['axes.unicode_minus'] = False

REP_FIG_DIR = os.path.join('results', 'report')
os.makedirs(REP_FIG_DIR, exist_ok=True)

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

TEST_FILES = [
    'run_20261002_103710_return.csv',
    '주행_2026-10-11_09시38분.csv',
    'truck02_주행_2026-11-15_18시21분.csv',
    'truck02_주행_2026-11-16_07시22분.csv'
]
CORE_FEATURES = ['prev_cum_g_lag5', 'prev_cum_e_lag5', 'shock_rate']
ALL_FEATURES = CORE_FEATURES + ['recent_excess_10', 'g_roll_mean5', 'g_roll_std5']


def generate_report_consistent_figures():
    """Generate Fig 2 (rules+ablation) and Fig 4 (imp+warning) with exact 5분 16초 timestamp label."""
    csv_files = sorted(glob.glob('*.csv'))
    dfs = []
    for f in csv_files:
        t = pd.read_csv(f, encoding='utf-8-sig')
        t['source_file'] = os.path.basename(f)
        dfs.append(t[['run_id', 'timestamp', 'g_force', 'source_file']])
    df = pd.concat(dfs, ignore_index=True)
    df['timestamp'] = pd.to_datetime(df['timestamp'])
    df = df.sort_values(['source_file', 'timestamp']).reset_index(drop=True)

    df['excess_g'] = np.maximum(0.0, df['g_force'] - 1.15)
    df['shock_energy'] = df['excess_g'] ** 2
    df['cum_excess_g'] = df.groupby('source_file')['excess_g'].cumsum()
    df['cum_shock_energy'] = df.groupby('source_file')['shock_energy'].cumsum()
    df['elapsed_steps'] = df.groupby('source_file').cumcount() + 1
    df['shock_damage_idx'] = np.clip((0.70 * (df['cum_excess_g'] / 80.0) + 0.30 * (df['cum_shock_energy'] / 100.0)) * 100.0, 0, 100)
    df['apple_state'] = np.where(df['shock_damage_idx'] >= 60, 2, np.where(df['shock_damage_idx'] >= 25, 1, 0))
    df['future_state'] = df.groupby('source_file')['apple_state'].shift(-10).fillna(df['apple_state']).astype(int)
    df['apple_state_lag5'] = df.groupby('source_file')['apple_state'].shift(5).fillna(0).astype(int)
    df['prev_cum_g_lag5'] = df.groupby('source_file')['cum_excess_g'].shift(5).fillna(0)
    df['prev_cum_e_lag5'] = df.groupby('source_file')['cum_shock_energy'].shift(5).fillna(0)
    df['shock_rate'] = df['prev_cum_g_lag5'] / np.maximum(1, df['elapsed_steps'] - 5)
    df['recent_excess_10'] = df.groupby('source_file')['excess_g'].transform(lambda x: x.rolling(10, min_periods=1).sum())
    df['g_roll_mean5'] = df.groupby('source_file')['g_force'].transform(lambda x: x.rolling(5, min_periods=1).mean())
    df['g_roll_std5'] = df.groupby('source_file')['g_force'].transform(lambda x: x.rolling(5, min_periods=1).std()).fillna(0)

    tr = df[~df['source_file'].isin(TEST_FILES)]
    te = df[df['source_file'].isin(TEST_FILES)]

    def fit_rf(feats):
        gs = GridSearchCV(
            RandomForestClassifier(random_state=42, n_jobs=1),
            {'n_estimators': [100, 200], 'max_depth': [4, 6, 8], 'min_samples_leaf': [2, 5]},
            cv=GroupKFold(4), scoring='f1_macro', n_jobs=-1
        )
        gs.fit(tr[feats], tr['future_state'], groups=tr['source_file'])
        rf = gs.best_estimator_
        pred = rf.predict(te[feats])
        cm = confusion_matrix(te['future_state'], pred, labels=[0, 1, 2])
        return {
            'rf': rf, 'cv': round(gs.best_score_ * 100, 2),
            'acc': round(accuracy_score(te['future_state'], pred) * 100, 2),
            'fa': int(cm[0, 1] + cm[0, 2]),
            'c_rec': round(cm[2, 2] / cm[2].sum() * 100, 2)
        }

    ab_specs = [
        ('1개\n(충격량 C)', ['prev_cum_g_lag5']),
        ('1개\n(에너지 E)', ['prev_cum_e_lag5']),
        ('2개\n(C + E)', ['prev_cum_g_lag5', 'prev_cum_e_lag5']),
        ('★3개 채택\n(C+E+속도)', CORE_FEATURES),
        ('6개 전체\n(+단기3종)', ALL_FEATURES),
    ]
    ab_res = [(lbl, fit_rf(f)) for lbl, f in ab_specs]
    rf3 = ab_res[3][1]['rf']

    # Fig 2: Rules vs RF + Ablation (with exact 5분 16초 label)
    fig, axes = plt.subplots(1, 2, figsize=(11.6, 4.35), dpi=160)
    r_names = ['단순규칙①\n현재등급 유지\n(t→t+10)', '단순규칙②\n5스텝전 유지\n(t-5→t+10)', '단순규칙③\n선형 외삽\n(C+15·rate)', '★경량 RF\n(핵심 3변수\nC+E+rate)']
    r_acc = [96.65, 94.98, 86.50, ab_res[3][1]['acc']]
    r_crec = [95.0, 92.5, 55.0, ab_res[3][1]['c_rec']]
    r_lead = [0, -5, -79, 25]
    xr = np.arange(4)
    w = 0.34
    b1 = axes[0].bar(xr - w / 2, r_acc, w, color='#5DADE2', edgecolor='#1B4F72', label='테스트 정확도 (%)')
    b2 = axes[0].bar(xr + w / 2, r_crec, w, color=['#95A5A6', '#95A5A6', '#95A5A6', '#27AE60'], edgecolor='#145A32', label='Grade C 위험 재현율 (%)')
    axes[0].axvspan(2.52, 3.48, color='#27AE60', alpha=0.10)
    for i, (ba, bb, ld) in enumerate(zip(b1, b2, r_lead)):
        axes[0].text(ba.get_x() + ba.get_width() / 2, ba.get_height() + 1.0, f"{ba.get_height():.1f}%", ha='center', fontsize=8.0, fontweight='bold', color='#1B4F72')
        axes[0].text(bb.get_x() + bb.get_width() / 2, bb.get_height() + 1.0, f"{bb.get_height():.1f}%", ha='center', fontsize=8.0, fontweight='bold', color='#145A32' if i == 3 else '#4D5656')
        ltxt = "선행 +25스텝\n(실측 5분 16초!)" if ld > 0 else ("선행 0스텝\n(예방 불가)" if ld == 0 else f"선행 {ld}스텝\n(사후 지연)")
        bc = '#145A32' if ld > 0 else '#C0392B'
        bg = '#EAFAF1' if ld > 0 else '#FDEDEC'
        axes[0].text(i, 48.5, ltxt, ha='center', va='center', fontsize=7.6, fontweight='bold', color=bc,
                     bbox=dict(boxstyle='round,pad=0.22', facecolor=bg, edgecolor=bc, lw=1.1))
    axes[0].set_xticks(xr)
    axes[0].set_xticklabels(r_names, fontsize=8.3, fontweight='bold')
    axes[0].set_ylim(35, 110)
    axes[0].set_title('[관계 검증] 단순 충격량 규칙 vs 경량 RF 선제 예측 비교', fontsize=10.6, fontweight='bold', pad=8)
    axes[0].set_ylabel('정확도 / 위험 재현율 (%)', fontsize=9.4)
    axes[0].legend(loc='lower left', fontsize=8.0, frameon=True, facecolor='white')
    axes[0].grid(axis='y', alpha=0.28)

    ab_labels = [x[0] for x in ab_res]
    ab_cv = [x[1]['cv'] for x in ab_res]
    ab_acc = [x[1]['acc'] for x in ab_res]
    ab_crec = [x[1]['c_rec'] for x in ab_res]
    ab_fa = [x[1]['fa'] for x in ab_res]
    xa = np.arange(len(ab_labels))
    ax_ab = axes[1]
    ax_ab_r = ax_ab.twinx()
    ax_ab.axvspan(2.55, 3.45, color='#27AE60', alpha=0.12)
    ax_ab.plot(xa, ab_acc, marker='o', linewidth=2.3, color='#1F618D', label='테스트 정확도 (%)')
    ax_ab.plot(xa, ab_crec, marker='s', linewidth=2.2, color='#27AE60', label='Grade C 재현율 (%)')
    ax_ab.plot(xa, ab_cv, marker='^', linewidth=2.1, linestyle='--', color='#8E44AD', label='학습 4-Fold CV F1 (%)')
    ax_ab_r.bar(xa, ab_fa, width=0.38, alpha=0.30, color='#E74C3C', edgecolor='#922B21', label='정상(Grade A) 오경보 건수 (우축)')
    for i, (ac, cv, fa) in enumerate(zip(ab_acc, ab_cv, ab_fa)):
        ax_ab.text(i, ac + 1.4, f"{ac:.1f}%", ha='center', fontsize=7.9, fontweight='bold', color='#1B4F72')
        ax_ab.text(i, cv - 3.6, f"{cv:.1f}%", ha='center', fontsize=7.8, fontweight='bold', color='#6C3483')
        ax_ab_r.text(i, fa + 0.55, f"FA {fa}건", ha='center', fontsize=7.9, fontweight='bold', color='#922B21')
    ax_ab.annotate('C 미탐 14.5%\n+오경보 12건!', xy=(0, ab_crec[0]), xytext=(0.18, 72.5),
                   arrowprops=dict(arrowstyle='->', color='#C0392B', lw=1.2), fontsize=7.5, fontweight='bold', color='#C0392B',
                   bbox=dict(boxstyle='round,pad=0.2', facecolor='white', edgecolor='#C0392B'))
    ax_ab.annotate('B 재현 33% 붕괴!', xy=(1, ab_cv[1]), xytext=(1.32, 71.0),
                   arrowprops=dict(arrowstyle='->', color='#922B21', lw=1.0), fontsize=7.5, fontweight='bold', color='#922B21',
                   bbox=dict(boxstyle='round,pad=0.2', facecolor='white', edgecolor='#922B21'))
    ax_ab.set_xticks(xa)
    ax_ab.set_xticklabels(ab_labels, fontsize=8.3, fontweight='bold')
    ax_ab.set_ylim(64, 117)
    ax_ab_r.set_ylim(0, 26.0)
    ax_ab.set_title('[Ablation 검증] 입력 변수 개수별(1→2→3→6개) 성능 및 오경보', fontsize=10.6, fontweight='bold', pad=8)
    ax_ab.set_ylabel('정확도 / 재현율 / CV F1 (%)', fontsize=9.4)
    ax_ab_r.set_ylabel('정상 주행 오경보 건수 (건)', fontsize=9.4, color='#922B21')
    ax_ab.grid(axis='y', alpha=0.28)
    ha1, lba1 = ax_ab.get_legend_handles_labels()
    ha2, lba2 = ax_ab_r.get_legend_handles_labels()
    ax_ab.legend(ha1 + ha2, lba1 + lba2, loc='upper center', ncol=2, fontsize=7.4, frameon=True, facecolor='white', framealpha=0.95)
    plt.tight_layout()
    fig2_path = os.path.join(REP_FIG_DIR, 'rep_fig2_ablation_rules.png')
    plt.savefig(fig2_path)
    plt.close()

    # Fig 4: Feature Importance & Early Warning (exact 5분 16초 timestamp label)
    feat_imp = pd.Series(rf3.feature_importances_, index=CORE_FEATURES).sort_values(ascending=False)
    fig, axes = plt.subplots(1, 2, figsize=(11.6, 4.25), dpi=160)
    kor_feat = {
        'prev_cum_e_lag5': '직전 누적 충격 에너지\n(E_{t-5}, 제곱 누적)',
        'prev_cum_g_lag5': '직전 누적 초과 충격량\n(C_{t-5}, 선형 누적)',
        'shock_rate': '시간당 충격 축적 속도\n(shock_rate, 추세 기울기)'
    }
    imp_s = feat_imp.rename(index=kor_feat) * 100
    f_colors = ['#1B4F72', '#2E86C1', '#48C9B0']
    bars_f = axes[0].barh(imp_s.index[::-1], imp_s.values[::-1], color=f_colors[::-1], edgecolor='#1B2A4A', height=0.52)
    axes[0].set_title('[경량 RF 최종 모델] 핵심 3변수 특성 중요도 (%)', fontsize=10.8, fontweight='bold', pad=8)
    axes[0].set_xlabel('특성 중요도 (합계 100% — 단 3개 핵심 변수로 경량화)', fontsize=9.5)
    axes[0].set_xlim(0, 56)
    axes[0].grid(axis='x', alpha=0.3)
    for b in bars_f:
        wv = b.get_width()
        axes[0].text(wv + 0.9, b.get_y() + b.get_height() / 2, f"{wv:.1f}%", va='center', fontsize=9.8, fontweight='bold', color='#1B2A4A')

    sim_df = te[te['source_file'] == 'run_20261002_103710_return.csv'].copy()
    sim_df['rf_prob_c'] = rf3.predict_proba(sim_df[CORE_FEATURES])[:, 2] * 100
    actual_c_step = int(sim_df.loc[sim_df['apple_state'] == 2, 'elapsed_steps'].iloc[0])
    warn_c_step = int(sim_df.loc[sim_df['rf_prob_c'] >= 50, 'elapsed_steps'].iloc[0])

    ax_sim = axes[1]
    ax_sim2 = ax_sim.twinx()
    l1 = ax_sim.plot(sim_df['elapsed_steps'], sim_df['shock_damage_idx'], color='#E74C3C', linewidth=2.3, label='실제 사과 충격 손상지수 D_t (점)')
    l2 = ax_sim2.plot(sim_df['elapsed_steps'], sim_df['rf_prob_c'], color='#1F618D', linestyle='--', linewidth=2.2, label='경량 RF 미래 Grade C 예측 확률 (%)')
    ax_sim.axhline(60, color='#C0392B', linestyle=':', linewidth=1.4)
    ax_sim.axvline(warn_c_step, color='#F39C12', linestyle='-.', linewidth=1.9)
    ax_sim.axvline(actual_c_step, color='#C0392B', linestyle='-', linewidth=1.9)
    ax_sim.axvspan(warn_c_step, actual_c_step, color='#F39C12', alpha=0.14)
    ax_sim.text(warn_c_step - 6, 84, f'경량 RF 선제 경보!\n({warn_c_step}스텝, 11:39:03)', ha='right', fontsize=8.4, fontweight='bold', color='#B7950B',
                bbox=dict(boxstyle='round,pad=0.24', facecolor='white', edgecolor='#F39C12'))
    ax_sim.text(actual_c_step + 6, 40, f'실제 파손 진입\n({actual_c_step}스텝, 11:44:19\n+25스텝 / 5분 16초 후)', ha='left', fontsize=8.3, fontweight='bold', color='#C0392B',
                bbox=dict(boxstyle='round,pad=0.24', facecolor='white', edgecolor='#C0392B'))
    ax_sim.set_title('[미학습 고위험 주행] 실제 파손 25스텝(실측 5분 16초) 전 선제 경보!', fontsize=10.4, fontweight='bold', pad=8)
    ax_sim.set_xlabel('미학습 테스트 주행 (10/02 return, 478건) 경과 스텝', fontsize=9.5)
    ax_sim.set_ylabel('실제 충격 손상 지수 D_t (0~100점)', fontsize=9.5, color='#C0392B')
    ax_sim2.set_ylabel('경량 RF 미래 파손(Grade C) 예측 확률 (%)', fontsize=9.5, color='#1F618D')
    ax_sim.set_xlim(180, 420)
    ax_sim.set_ylim(0, 108)
    ax_sim2.set_ylim(0, 108)
    lines = l1 + l2
    ax_sim.legend(lines, [l.get_label() for l in lines], loc='lower right', fontsize=8.1, frameon=True, facecolor='white', framealpha=0.94)
    ax_sim.grid(True, alpha=0.25)
    plt.tight_layout()
    fig4_path = os.path.join(REP_FIG_DIR, 'rep_fig4_imp_warning.png')
    plt.savefig(fig4_path)
    plt.close()
    return fig2_path, fig4_path


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def set_cell_margins(cell, top=28, bottom=28, left=65, right=65):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=BORDER_HEX, sz="4"):
    tblPr = table._tbl.tblPr
    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{NAVY_HEX}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'</w:tblBorders>'
    ))


def style_run(run, size=8.6, bold=False, italic=False, color=DARK_RGB):
    run.font.name = FONT_NAME
    run._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color


def add_section_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6.0)
    p.paragraph_format.space_after = Pt(2.2)
    p.paragraph_format.keep_with_next = True
    p._p.get_or_add_pPr().append(parse_xml(
        f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="1" w:color="{NAVY_HEX}"/></w:pBdr>'
    ))
    r = p.add_run(text)
    style_run(r, size=10.5, bold=True, color=NAVY_RGB)
    return p


def add_subsection_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4.2)
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    style_run(r, size=9.2, bold=True, color=BLUE_RGB)
    return p


def add_body(doc, text, space_after=2.2, bold_prefix=None, left_indent=0.0):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.12
    if left_indent:
        p.paragraph_format.left_indent = Cm(left_indent)
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        style_run(rb, size=8.5, bold=True, color=NAVY_RGB)
    r = p.add_run(text)
    style_run(r, size=8.5, bold=False, color=DARK_RGB)
    return p


def add_callout_box(doc, title, lines, bg_hex=LIGHT_BG_HEX, border_hex=NAVY_HEX):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Cm(17.8)
    cell = tbl.cell(0, 0)
    cell.width = Cm(17.8)
    row_pr = tbl.rows[0]._tr.get_or_add_trPr()
    row_pr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=48, bottom=48, left=105, right=95)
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
    p0.paragraph_format.space_after = Pt(1.8)
    p0.paragraph_format.line_spacing = 1.10
    rt = p0.add_run(title)
    style_run(rt, size=8.8, bold=True, color=NAVY_RGB)
    for idx, item in enumerate(lines):
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.2 if idx < len(lines) - 1 else 0)
        p.paragraph_format.line_spacing = 1.10
        if isinstance(item, tuple):
            rb = p.add_run(item[0])
            style_run(rb, size=8.2, bold=True, color=NAVY_RGB)
            r = p.add_run(item[1])
            style_run(r, size=8.2, bold=False, color=DARK_RGB)
        else:
            r = p.add_run(item)
            style_run(r, size=8.2, bold=False, color=DARK_RGB)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(1.5)


def add_styled_table(doc, headers, rows, col_widths_cm, highlight_row_idx=None, caption=None, keep_together=True):
    if caption:
        pc = doc.add_paragraph()
        pc.paragraph_format.space_before = Pt(2.2)
        pc.paragraph_format.space_after = Pt(1.5)
        pc.paragraph_format.keep_with_next = True
        rc = pc.add_run(caption)
        style_run(rc, size=8.2, bold=True, color=NAVY_RGB)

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
        set_cell_margins(cell, top=32, bottom=32, left=50, right=50)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        if keep_together:
            p.paragraph_format.keep_with_next = True
        r = p.add_run(h)
        style_run(r, size=7.8, bold=True, color=WHITE_RGB)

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
            set_cell_margins(cell, top=26, bottom=26, left=50, right=50)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.05
            if keep_together and i < len(rows) - 1:
                p.paragraph_format.keep_with_next = True
            r = p.add_run(val)
            style_run(r, size=7.7, bold=is_hl or (j == 0), color=GREEN_RGB if is_hl else DARK_RGB)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(1.5)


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
    p_cap.paragraph_format.space_after = Pt(2.5)
    rc = p_cap.add_run(caption)
    style_run(rc, size=7.8, bold=True, color=MUTED_RGB)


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


def build_report(docx_path, pdf_path):
    fig2_path, fig4_path = generate_report_consistent_figures()

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.25)
    sec.bottom_margin = Cm(1.25)
    sec.left_margin = Cm(1.60)
    sec.right_margin = Cm(1.60)
    add_page_number_footer(sec)

    normal = doc.styles['Normal']
    normal.font.name = FONT_NAME
    normal._element.rPr.rFonts.set(qn('w:eastAsia'), FONT_NAME)
    normal.font.size = Pt(8.5)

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
        p_title.add_run("IoT 충격 가속도 데이터 기반 사과 파손 사전 경보를 위한\nAI 분류 모델 비교 연구: 랜덤 포레스트 vs 단일 의사결정나무"),
        size=13.5, bold=True, color=NAVY_RGB
    )

    p_meta = doc.add_paragraph()
    p_meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_meta.paragraph_format.space_before = Pt(0)
    p_meta.paragraph_format.space_after = Pt(4.0)
    style_run(p_meta.add_run("작성자: 한성민   |   작성일: 2026년 12월   |   데이터: 실제 화물차 12회 주행 실험 (총 5,181건)"), size=8.3, color=MUTED_RGB)

    add_callout_box(
        doc,
        "초록 (Abstract)",
        [
            "운송 중 사과 타박상은 단발성 낙하 충격뿐만 아니라 반복 노면 진동의 누적 피로(Cumulative Fatigue)에 의해 발생한다. 기존 사후 선별 방식은 도착 후 이미 파손된 과실을 폐기하므로 손실이 확정된다. 본 보고서는 화물차 12회 실제 주행 실험의 순수 충격 가속도(g_force) 시계열 5,181건으로부터 USDA 연방 규정(7 CFR Part 51)에 대응하는 단일 손상 지수(D_t)를 설계하고, 미학습 주행 4건(896건)에서 미래(t+10) 파손 등급을 사전 예측하기 위해 AI 방법 A(초경량 랜덤 포레스트, RF)와 AI 방법 B(단일 의사결정나무, DT)를 비교 검증하였다. 민감도 분석과 변수 Ablation 검증을 통해 핵심 3변수(C_{t-5}, E_{t-5}, shock_rate)를 선정한 결과, 방법 A(RF)는 방법 B(DT) 대비 ROC-AUC +7.04%p 향상(92.08%→99.12%), 정상 주행 오경보 95.0% 감축(20건→1건), 고위험 주행 정확도 +3.55%p 우위(90.38%→93.93%), 파손 위험(Grade C) 적중률 100.0% 및 실제 파손 25스텝(실측 316초, 약 5분 16초) 전 선제 조기 경보를 달성하여 최종 모델로 선정되었다.",
            ("핵심어(Keywords): ", "사과 운송 타박상, 누적 충격량, USDA 7 CFR Part 51, 랜덤 포레스트(RF), 의사결정나무(DT), 과적합 억제, 사전 조기 경보")
        ]
    )

    # ================= 1. 서론 =================
    add_section_heading(doc, "1. 서론: 연구 배경 및 목적")
    add_body(
        doc,
        "신선 농산물(사과)은 수확 후 육상 운송 과정에서 두 가지 물리적 메커니즘으로 품질이 저하된다. 첫째, 상·하차 낙하 및 포트홀 통과 시 1.8G 이상의 순간 최대 충격(Peak Impact)이 가해지면 과육 유세포가 즉각 파괴된다(Van Zeebroeck et al., 2007; Acıcan et al., 2007). 둘째, 1.8G 미만의 약한 진동이라도 기저 진동(1.15G)을 넘는 충격이 장시간 반복되면 팔그렌-마이너(Palmgren-Miner) 피로 손상 법칙(Lu & Zhou, 2009)에 따라 세포벽 피로가 누적되어 내부 갈변(멍)을 유발한다."
    )
    add_body(
        doc,
        "기존 물류 현장은 도착 후 이미 낙과·파손된 사과를 사후 선별하는 방식에 의존해 폐기 손실을 막지 못한다. 본 연구의 목적은 사후 탐색이 아닌 '파손 임계 도달 전 운전석 선제 경보' 체계를 구축하는 데 있다. 이를 위해 시계열 자기상관 누수(컨닝)를 원천 차단하는 주행 실험 단위 분리(Session-level Split) 검증 환경에서 AI 방법 A(랜덤 포레스트)와 AI 방법 B(단일 의사결정나무)를 정밀 비교하고, 최종적으로 방법 A를 선정한 정량적·공학적 근거를 제시한다."
    )

    # ================= 2. 데이터셋, 수식 설계 및 민감도 검증 =================
    add_section_heading(doc, "2. 데이터셋 구성, USDA 기반 단일 등급 설계 및 민감도 검증")

    add_subsection_heading(doc, "2.1 12회 주행 실험 데이터셋 및 주행 단위 분할(Session Split)")
    add_body(
        doc,
        "일반 차량 테스트 환경의 상온 온도·조도 등 외생 노이즈를 배제하고 순수 충격 가속도(g_force) 시계열 5,181건만 추출하였다. 여기서 1스텝(Step)은 IoT 센서가 충격 데이터를 1회 계측·전송한 기록 단위(주행별 중앙값 5~15초 간격)를 의미한다. 학습에는 기존 8개 주행(4,285건)만 투입하고, 학습에 전혀 사용하지 않은 4개 주행(기존 분리 2개 + 11월 신규 측정 2개, 총 896건)을 통째로 테스트에 투입해 Grade A·B·C 전 등급의 일반화 성능을 평가하였다."
    )
    add_styled_table(
        doc,
        ["데이터 분할 역할", "주행 수", "데이터 건수(비율)", "포함 주행 및 최종 손상 지수(D_t) 범위", "측정 주기(중앙값)"],
        [
            ["학습 (Train)", "8개", "4,285건 (82.7%)", "장거리(1,518건→8.9점·1,356건→100점), 중·단거리 6개(2.9~100점)", "5~10초 / 스텝"],
            ["테스트 (기존 분리)", "2개", "660건 (12.7%)", "10/02 return(478건→96.3점, 위험), 10/11(182건→47.2점, 주의)", "15초 / 10초"],
            ["테스트 (11월 신규)", "2개", "236건 (4.6%)", "11/15(124건→0.8점, 안전), 11/16(112건→0.1점, 안전)", "10초 / 5초"],
            ["합계", "12개", "5,181건 (100%)", "학습 8주행 vs 미학습 4주행 (테스트에 A·B·C 전 등급 균형 포함)", "5~15초 / 스텝"]
        ],
        [3.1, 1.4, 2.9, 7.6, 2.8],
        highlight_row_idx=3,
        caption="[표 1] 총 12회 주행 실험 데이터셋 구성 및 주행 실험 단위 분리(Session Split) 현황"
    )

    add_subsection_heading(doc, "2.2 누적 충격량 3단계 수식 및 USDA(7 CFR Part 51) 기반 1등급=1기준 단일화")
    add_body(
        doc,
        "각 주행 세션마다 출발(i=1)부터 시점 t까지 독립 적분하여 통합 충격 손상 지수(D_t)를 산출한다. ① 유효 초과 충격량 ΔG_t = max(0, G_t − 1.15)로 평탄 주행 기저 진동(1.15G) 이하 무해 진동을 제거하고, ② 선형 누적 충격량 C_t = ΣΔG_i와 제곱 누적 에너지 E_t = Σ(ΔG_i)²를 계산한 뒤, ③ 통합 손상 지수 D_t = min(100, [0.70·(C_t/80) + 0.30·(E_t/100)]×100) = min(100, 0.875·C_t + 0.30·E_t)로 정규화한다. 여기서 70:30은 반복 진동 피로(C_t)를 주 뼈대(70%)로 두되, 충격량의 제곱에 비례하는 강한 충돌 파괴 에너지(E_t)를 보조 가중치(30%)로 반영한 초기 설계 가중치이다."
    )
    add_body(
        doc,
        "품질 등급 기준은 미국 농무부(USDA AMS) 연방 규정 7 CFR Part 51, Subpart B(표준 직경 3인치 사과 기준)의 타박상 결함 3단계—Injury(§51.316, 깊이 >1/8\"·직경 >5/8\"), Damage(§51.317, >3/16\"·>7/8\"), Serious Damage(§51.318, >3/8\"·>1-1/8\")—와 '작은 멍의 복합 누적(combination of lesser bruises)' 조항에 근거하여 대리 매핑(Proxy Mapping)하였다. 운송 중 밀봉 박스 내 사과의 멍 직경(mm)을 실시간 측정할 수 없기 때문이다. 특히 기존에 Grade B에 혼합되었던 'OR 순간 충격 ≥1.8G' 조건을 제거하여 1등급=1기준(D_t 단일 지표)으로 정비한 결과, 잠깐 충격이 튄 뒤 5초 만에 Grade B→A로 역행하던 물리적 모순 37건이 0건으로 완전 해소되었다. 단발성 ≥1.8G 충격(176건)은 현장 경보장치의 독립 Peak Alert로 분리 운용한다."
    )
    add_styled_table(
        doc,
        ["품질 등급", "단일 기준(D_t)", "USDA 타박상 결함 3단계 1:1 매핑 (7 CFR Part 51)", "전체 분포(5,181건)", "테스트(896건)"],
        [
            ["Grade A (정상)", "D_t < 25점", "무결함 (No Injury, §51.316 미만 · Extra Fancy 수준)", "3,034건 (58.56%)", "605건"],
            ["Grade B (주의)", "25 ≤ D_t < 60점", "상해~손상 경계 (Injury~Damage 미만, §51.316~317)", "578건 (11.16%)", "91건"],
            ["Grade C (위험)", "D_t ≥ 60점", "손상 초과·심각 손상 (Damage/Serious Damage, §51.317~318)", "1,569건 (30.28%)", "200건"]
        ],
        [2.7, 2.5, 7.2, 3.1, 2.3],
        caption="[표 2] USDA 연방 규정(7 CFR Part 51) 결함 3단계와 통합 손상 지수(D_t) 단일 기준 1:1 매핑 (역행 모순 0건)"
    )

    add_subsection_heading(doc, "2.3 수식 파라미터 민감도 검증 (Sensitivity Analysis)")
    add_body(
        doc,
        "초기 설정값(70:30, 1.15G, 25/60점)에 대한 과의존 여부를 확인하기 위해 3대 파라미터 민감도 테스트를 수행하였다(그림 1). ① 가중치 비율에서 E_t를 완전 제외(100:0)하면 C 재현율이 94.44%로 하락하고 조기 경보가 실패(-2스텝)하며, 반대로 C_t를 제외(0:100)하면 Macro F1이 75.31%로 급락한다. 반면 결합 구간(80:20~50:50)에서는 등급 변동 ≤1.1%, C 재현율 100%, 선행 경보 +24~26스텝으로 매우 강건하였다. ② 기저 임계치(g_base)는 1.05G에서 노이즈 누적으로 경보가 실패(-5스텝)하고 1.25G 이상에서 유효 충격 손실로 정확도가 급락(85.9%→75.5%)하여 1.10~1.15G가 최적 구간으로 확인되었다. ③ 등급 경계를 ±10%(90~110%) 변동시켜도 RF 정확도 94.31~94.87%, C 재현율 100%가 유지되었다."
    )
    add_figure(
        doc,
        os.path.join("results", "v2", "v2_fig2_sensitivity.png"),
        14.8,
        "[그림 1] 수식 파라미터 민감도 테스트 결과: (좌) C_t:E_t 가중치 비율 변화, (우) 기저 진동 임계치(g_base) 변화"
    )

    # ================= 3. 단순 규칙 비교 및 입력 변수 Ablation 검증 =================
    add_section_heading(doc, "3. 사전 검증: 단순 충격량 규칙의 한계 및 입력 변수 Ablation 검증")
    add_body(
        doc,
        "미래 10스텝 뒤(t+10) 사과 등급을 예측하기 위해 시차 분리(t-5 시점 입력)를 적용하여 장기 누적 변수 3종(prev_cum_g_lag5, prev_cum_e_lag5, shock_rate)과 단기 변동 변수 3종(recent_excess_10, g_roll_mean5, g_roll_std5), 총 6종 후보 변수를 구성하였다. 본 AI 모델 비교에 앞서 ① '충격량 기준 단순 규칙과 머신러닝의 차이', ② '6개 전체 vs 핵심 1~3개 변수의 최적 조합'을 실험으로 검증하였다(그림 2, 표 3)."
    )
    add_figure(
        doc,
        fig2_path,
        14.8,
        "[그림 2] (좌) 단순 충격량 규칙(Rule 1~3) 대비 경량 RF 선제 경보 비교, (우) 입력 변수 개수별(1→2→3→6개) Ablation 검증"
    )
    add_styled_table(
        doc,
        ["예측 방식 / 입력 변수 구성", "테스트 정확도", "Macro F1", "정상 오경보", "위험(C) 재현", "선행 경보(Lead)", "핵심 판정"],
        [
            ["Rule-1: 현재(t) 등급 그대로 유지", "96.65%", "92.79%", "0건", "95.00%", "0스텝 (불가)", "파손 후 알림, 예방 불가"],
            ["Rule-2: 5스텝 전(t-5) 등급 유지", "94.98%", "88.91%", "0건", "92.50%", "-5스텝 (지연)", "사후 지연 + C 미탐 7.5%"],
            ["Rule-3: 선형 외삽 (C+15·rate)", "86.50%", "72.89%", "1건", "55.00%", "-79스텝 (실패)", "비선형 에너지 급증 미반영"],
            ["RF 1변수 (충격량 C 단독)", "94.08%", "87.83%", "12건", "85.50%", "+27스텝", "C 미탐 14.5% + 오경보 12건"],
            ["RF 1변수 (에너지 E 단독)", "93.08%", "80.35%", "1건", "100.00%", "+25스텝", "주의(B) 재현율 33.0% 붕괴"],
            ["RF 2변수 (C + E)", "95.09%", "87.54%", "1건", "100.00%", "+25스텝", "우수하나 축적 속도 추세 부재"],
            ["★ RF 핵심 3변수 (C+E+속도)", "95.20%", "87.87%", "1건", "100.00%", "+25스텝 (5분16초)", "변수 50% 경량화 + 최적 균형"],
            ["RF 6변수 전체 (+단기 3종)", "95.42%", "88.54%", "1건", "100.00%", "+25스텝 (5분16초)", "3변수 대비 +0.22%p(2건 차이)"]
        ],
        [4.2, 1.8, 1.6, 1.8, 1.9, 2.7, 3.8],
        highlight_row_idx=6,
        caption="[표 3] 단순 충격량 규칙(Rule 1~3) 및 입력 변수 개수별(1·2·3·6변수) RF Ablation 비교 결과 (미학습 테스트 896건)"
    )
    add_body(
        doc,
        "검증 결과 ① 단순 유지 규칙(Rule-1/2)은 누적량의 연속성 때문에 정확도 숫자만 높아 보일 뿐, 실제 파손 도달 전 사전 경보가 0스텝 이하로 예방 기능이 전혀 작동하지 않으며 Grade C의 5~7.5%를 놓친다. ② 변수 개수별 Ablation에서 1개 변수는 위험 미탐(85.5%) 또는 주의 붕괴(33.0%)라는 치명적 결함이 존재하며, 핵심 3변수(C_{t-5}, E_{t-5}, shock_rate)는 6개 전체(95.42%)와 단 0.22%p(896건 중 2건) 차이로 사실상 동등한 성능(95.20%)을 달성한다. 이에 저전력 화물차 엣지 MCU 탑재를 위해 입력 차원을 절반(6→3개)으로 줄인 핵심 3변수를 공통 입력으로 확정하였다."
    )

    # ================= 4. AI 방법 비교 (A vs B — 왜 A를 골랐는가?) =================
    add_section_heading(doc, "4. AI 방법 비교: 랜덤 포레스트(방법 A) vs 단일 의사결정나무(방법 B) 및 선정 이유")

    add_subsection_heading(doc, "4.1 비교 대상 AI 방법론 설계 (방법 A vs 방법 B)")
    add_body(
        doc,
        "동일한 핵심 3변수(prev_cum_g_lag5, prev_cum_e_lag5, shock_rate)와 주행 단위 분할(학습 8주행 4,285건 / 테스트 4주행 896건) 환경에서 비선형 트리 계열의 두 대표 AI 방법을 직접 비교하였다."
    )
    add_body(
        doc,
        "부트스트랩 표본과 무작위 변수 분할로 100그루의 의사결정나무를 병렬 학습하고 다수결·확률 평균(Bagging)으로 예측하는 앙상블 모델이다. 주행 단위 일반화를 극대화하기 위해 4-Fold GroupKFold GridSearchCV(Macro F1 기준)로 하이퍼파라미터를 최적화하여 n_estimators=100, max_depth=8, min_samples_leaf=5를 도출하였다.",
        bold_prefix="• AI 방법 A — 초경량 랜덤 포레스트 (Random Forest + GroupKFold): ",
        left_indent=0.25
    )
    add_body(
        doc,
        "단일 트리 구조로 분기 규칙을 직관적으로 해석할 수 있으나, 트리 깊이 제약 없이 학습 데이터에 맞추면 특정 학습 주행의 국소 경계값까지 과도하게 암기(Overfitting)하여 미학습 주행에서 확률 변별력 저하 및 오경보 급증 위험이 존재한다.",
        bold_prefix="• AI 방법 B — 단일 의사결정나무 (Decision Tree): ",
        left_indent=0.25
    )

    add_subsection_heading(doc, "4.2 방법 A(RF) vs 방법 B(DT) 정량 성능 및 오차 행렬 비교")
    add_styled_table(
        doc,
        ["평가 지표 (미학습 테스트 4개 주행, 896건)", "방법 B: 단일 의사결정나무(DT)", "방법 A: 경량 랜덤 포레스트(RF)", "방법 A의 개선 효과"],
        [
            ["학습 주행(8개) 정확도 (Train Acc)", "100.00% (완전 암기)", "99.91% (규제 적용)", "과적합 억제"],
            ["미학습 테스트 전체 정확도 (Test Acc)", "94.31% (오답 51건)", "95.20% (오답 43건)", "+0.89%p (오답 8건 감축)"],
            ["테스트 Macro F1 / ROC-AUC", "87.86% / 92.08%", "87.87% / 99.12%", "ROC-AUC +7.04%p 압도"],
            ["정상 주행 오경보 (실제 Grade A 605건 중)", "20건 (특이도 96.69%)", "단 1건 (특이도 99.83%)", "오경보 95.0% 감축!"],
            ["파손 위험 적중률 (실제 Grade C 200건 중)", "200/200건 (100.0%)", "200/200건 (100.0%)", "위험 미탐지 0건"],
            ["핵심 고위험 주행 (10/02 return, 478건)", "90.38%", "93.93%", "+3.55%p 우위"],
            ["주의 주행(10/11) / 신규 주행(11/15·11/16)", "97.25% / 100%·100%", "92.31% / 100%·100%", "신규 주행 2건 100% 완벽"]
        ],
        [5.8, 3.8, 4.2, 4.0],
        highlight_row_idx=3,
        caption="[표 4] AI 방법 B(단일 의사결정나무) vs AI 방법 A(경량 랜덤 포레스트) 미학습 주행 일반화 성능 비교"
    )
    add_figure(
        doc,
        os.path.join("results", "v2", "v2_fig6_confusion_matrices.png"),
        14.2,
        "[그림 3] 미학습 테스트 주행(896건) 오차 행렬 비교: (좌) 방법 B(DT, 정상 오경보 20건) vs (우) 방법 A(RF, 정상 오경보 단 1건)"
    )

    add_subsection_heading(doc, "4.3 방법 B(DT) 대신 방법 A(RF)를 최종 선정한 4가지 핵심 이유")
    add_callout_box(
        doc,
        "★ 왜 단일 의사결정나무(B)가 아닌 초경량 랜덤 포레스트(A)를 선택했는가?",
        [
            ("1) 압도적 확률 변별력과 과적합 억제 (ROC-AUC 99.12% vs 92.08%): ",
             "단일 트리는 학습 주행을 100.0% 암기해 리프 노드의 예측 확률이 0 또는 1로 극단화되므로 미학습 주행 ROC-AUC가 92.08%에 그친다. 반면 RF는 100그루 앙상블 평균으로 신뢰도 높은 파손 확률(ROC-AUC 99.12%, +7.04%p)을 산출해 '확률 ≥50% 선제 경보' 작동의 핵심 기반을 제공한다."),
            ("2) 운전자 알람 피로 원천 차단 — 정상 주행 오경보 95.0% 감축 (20건 → 단 1건): ",
             "실제 물류 현장에서 정상 도로 주행 중 거짓 경보가 잦으면 운전자가 경보장치를 꺼버리는 치명적 문제가 발생한다. 오차 행렬(그림 3)에서 DT는 정상 주행(605건) 중 20건을 주의로 오판했으나, RF는 604건을 정확히 안전 판정하고 오경보를 단 1건(특이도 99.83%)으로 억제하였다."),
            ("3) 고위험 파손 주행 예측력 우위 (+3.55%p) 및 파손 미탐지 0건: ",
             "주의 구간에 머무는 소규모 주행(10/11, 182건)에서는 DT가 일시적으로 높았으나, 실제 파손이 발생한 핵심 고위험 주행(10/02 return, 478건)에서는 RF가 93.93%로 DT(90.38%)를 +3.55%p 앞섰고, 전체 오답도 51건→43건으로 줄였으며 Grade C(200건)를 100.0% 적중하였다."),
            ("4) 저전력 IoT 엣지 보드 탑재 최적화: ",
             "신규 측정 주행 2건(11/15·11/16) 모두 100.0%를 달성하면서도, 핵심 3변수와 100그루 경량 구조(최대 깊이 8)만으로 구성되어 ESP32-C6 등 저전력 MCU에서 실시간 추론과 2중 경보 운용에 적합하다.")
        ],
        bg_hex=HIGHLIGHT_BG_HEX,
        border_hex="145A32"
    )

    # ================= 5. 조기 경보 시뮬레이션 및 현장 IoT 적용 방안 =================
    add_section_heading(doc, "5. 최종 모델(방법 A) 조기 경보 검증 및 예방 중심 IoT 센서·경보장치 적용")
    add_body(
        doc,
        "최종 선정된 방법 A(경량 RF 3변수)의 특성 중요도는 직전 누적 초과 충격량(C_{t-5}) 43.2%, 직전 누적 충격 에너지(E_{t-5}) 41.4%, 시간당 충격 축적 속도(shock_rate) 15.4%로 세 변수가 균형 있게 기여하였다(그림 4 좌). 미학습 고위험 주행(10/02 return)에서 실제 손상 지수가 Grade C(60점)에 도달한 시점은 289스텝(11:44:19)이었으나, 경량 RF는 그보다 25스텝 앞선 264스텝(11:39:03)에 파손 위험 확률 50%를 돌파하며 선제 경보를 발령하였다(그림 4 우). 해당 주행의 실제 타임스탬프 기준 선행 골든타임은 316초(약 5분 16초; 5초 주기 환산 시 약 2분)로 운전자가 충분히 감속·우회 대응할 수 있는 시간이다."
    )
    add_figure(
        doc,
        fig4_path,
        14.6,
        "[그림 4] 최종 경량 RF(방법 A): (좌) 핵심 3변수 중요도, (우) 미학습 고위험 주행 25스텝(실측 5분 16초) 전 선제 경보 시뮬레이션"
    )
    add_styled_table(
        doc,
        ["현장 적용 단계", "하드웨어 / 소프트웨어 구성", "실시간 동작 및 예방 효과"],
        [
            ["STEP 1. 적재함 IoT 센서", "사과 파렛트·박스 하단 3축 가속도 센서 1종", "외부 온·습도 센서 없이 순수 충격 가속도(g_force) 실시간 계측"],
            ["STEP 2. 엣지 MCU 2중 추론", "저전력 MCU(ESP32-C6 등) + 경량 RF(3변수·100트리)", "누적 파손 확률(t+10) 실시간 추론 + 단발 ≥1.8G 순간 충격 독립 감지"],
            ["STEP 3. 운전석 경보장치", "3색 LED 표시등 + 부저(Buzzer) 청각 경고음", "주의(황색 LED) / 위험 임박(적색 LED+부저) / ≥1.8G(즉시 Peak 경고) → 감속 유도"],
            ["STEP 4. 운송 이력 연동", "물류센터 관제 서버 누적 로그 자동 전송", "도착지 사후 파괴 검수 최소화 및 실물 타박상 보정(Calibration) DB 축적"]
        ],
        [3.6, 6.0, 8.2],
        caption="[표 5] 사후 낙과 선별에서 사전 예방 경보로 전환하는 4단계 IoT 센서·경보장치 현장 적용 아키텍처"
    )

    # ================= 6. 결론 및 향후 과제 =================
    add_section_heading(doc, "6. 결론 및 향후 과제")
    add_body(
        doc,
        "본 연구는 순수 충격 가속도 시계열(12회 주행, 5,181건)을 바탕으로 USDA 연방 규정(7 CFR Part 51) 결함 3단계에 1:1 대응하는 단일 손상 지수(D_t)를 정립하여 물리적 역행 모순(37건→0건)을 제거하고, 민감도 검증 및 변수 Ablation을 통해 초경량 3변수 입력 체계를 확립하였다. AI 방법 비교 결과, 방법 A(랜덤 포레스트)는 방법 B(단일 의사결정나무) 대비 ROC-AUC +7.04%p(99.12%), 정상 주행 오경보 95.0% 감축(20건→1건), 고위험 주행 정확도 +3.55%p(93.93%), 파손 위험 적중률 100.0% 및 실제 파손 25스텝(실측 5분 16초) 전 선제 경보를 입증하며 최적 모델로 선정되었다. 향후 현재 대리 지표(Proxy)인 D_t 임계치(25/60점)를 국내 주력 품종(부사·홍로)의 실제 운송 전·후 절단 타박상 직경(mm) 실측값과 직접 보정(Calibration)하고 다양한 차종·노면 데이터를 확충함으로써 현장 완성도를 고도화할 계획이다."
    )

    # ================= 참고문헌 =================
    add_section_heading(doc, "참고문헌 (References)")
    refs = [
        "[1] USDA Agricultural Marketing Service (AMS), United States Standards for Grades of Apples, 7 CFR Part 51, Subpart B (§§ 51.300–51.318).",
        "[2] Lu, F., & Zhou, R. (2009). Fatigue damage of apples subjected to vibration during transportation based on Palmgren-Miner's rule.",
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
    print(f"[완료] DOCX 저장: {docx_path}")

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
        print(f"[검증] PDF 변환 완료: {pdf_path} | 정확 페이지 수 = {pages} 페이지")
        return pages
    finally:
        word.Quit()


if __name__ == "__main__":
    build_report(
        "사과_운송_충격예측_AI모델비교_레포트_v2.docx",
        "사과_운송_충격예측_AI모델비교_레포트_v2.pdf"
    )
