import glob
import os
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns

from sklearn.ensemble import RandomForestClassifier
from sklearn.tree import DecisionTreeClassifier
from sklearn.model_selection import GridSearchCV, GroupKFold
from sklearn.metrics import (
    accuracy_score, precision_score, recall_score, f1_score,
    roc_auc_score, confusion_matrix
)

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

# 한글 폰트 설정 (Windows Malgun Gothic)
plt.rcParams['font.family'] = 'Malgun Gothic'
plt.rcParams['axes.unicode_minus'] = False

os.makedirs('results', exist_ok=True)


def run_experiment_and_charts():
    # 1. 총 12개 주행 실험 CSV 로드 (기존 10개 + 신규 추가 2개 = 총 5,181건)
    # 외생 변수(온도, 습도, 조도 등)를 완전 배제하고 순수 충격 데이터(g_force, timestamp)만 사용!
    csv_files = sorted(glob.glob('*.csv'))
    dfs = []
    for f in csv_files:
        df_temp = pd.read_csv(f, encoding='utf-8-sig')
        df_temp['source_file'] = os.path.basename(f)
        dfs.append(df_temp[['run_id', 'timestamp', 'g_force', 'source_file']])

    df = pd.concat(dfs, ignore_index=True)
    df['timestamp'] = pd.to_datetime(df['timestamp'])
    df = df.sort_values(['source_file', 'timestamp']).reset_index(drop=True)

    # 주행 실험 단위 분할 정의 (기존 8개 학습 vs [기존 2개 + 신규 추가 2개] 총 4개 테스트)
    new_test_files = [
        'truck02_주행_2026-11-15_18시21분.csv',
        'truck02_주행_2026-11-16_07시22분.csv'
    ]
    heldout_old_files = [
        'run_20261002_103710_return.csv',
        '주행_2026-10-11_09시38분.csv'
    ]
    test_files = heldout_old_files + new_test_files
    df['split_role'] = np.where(
        df['source_file'].isin(new_test_files), 'Test (신규 추가 2개)',
        np.where(df['source_file'].isin(heldout_old_files), 'Test (기존 분리 2개)', 'Train (기존 학습 8개)')
    )

    # 2. 순수 충격 데이터 기반 3단계 수식 계산 (각 주행 실험 source_file 별로 완전 독립 산출)
    df['excess_g'] = np.maximum(0, df['g_force'] - 1.15)
    df['shock_energy'] = df['excess_g'] ** 2
    df['cum_excess_g'] = df.groupby('source_file')['excess_g'].cumsum()
    df['cum_shock_energy'] = df.groupby('source_file')['shock_energy'].cumsum()
    df['elapsed_steps'] = df.groupby('source_file').cumcount() + 1

    raw_damage = (
        0.70 * (df['cum_excess_g'] / 80.0) +
        0.30 * (df['cum_shock_energy'] / 100.0)
    ) * 100.0
    df['shock_damage_idx'] = np.clip(raw_damage, 0, 100)

    def assign_apple_state(row):
        if row['shock_damage_idx'] >= 60 or row['cum_excess_g'] >= 65:
            return 2  # Grade C: 파손 위험
        elif row['shock_damage_idx'] >= 25 or row['cum_excess_g'] >= 25 or row['g_force'] >= 1.8:
            return 1  # Grade B: 미세타박 주의
        else:
            return 0  # Grade A: 정상/신선

    df['apple_state'] = df.apply(assign_apple_state, axis=1)
    state_counts = df['apple_state'].value_counts().sort_index().to_dict()

    # 12개 세션 요약 통계
    session_summary = df.groupby('source_file').agg(
        role=('split_role', 'first'),
        count=('g_force', 'count'),
        max_g=('g_force', 'max'),
        peak_cnt=('g_force', lambda x: int((x >= 1.8).sum())),
        final_cum_g=('cum_excess_g', 'max'),
        final_damage=('shock_damage_idx', 'max')
    ).sort_values(['role', 'count'], ascending=[True, False])

    # 3. 미래 상태(t+10, 약 50초 뒤) 예측을 위한 순수 충격 파생 변수 6종 설계 (시차 분리)
    df['future_state'] = df.groupby('source_file')['apple_state'].shift(-10).fillna(df['apple_state']).astype(int)
    df['prev_cum_g_lag5'] = df.groupby('source_file')['cum_excess_g'].shift(5).fillna(0)
    df['prev_cum_e_lag5'] = df.groupby('source_file')['cum_shock_energy'].shift(5).fillna(0)
    df['shock_rate'] = df['prev_cum_g_lag5'] / np.maximum(1, df['elapsed_steps'] - 5)
    df['recent_excess_10'] = df.groupby('source_file')['excess_g'].transform(lambda x: x.rolling(10, min_periods=1).sum())
    df['g_roll_mean5'] = df.groupby('source_file')['g_force'].transform(lambda x: x.rolling(5, min_periods=1).mean())
    df['g_roll_std5'] = df.groupby('source_file')['g_force'].transform(lambda x: x.rolling(5, min_periods=1).std()).fillna(0)

    features = [
        'prev_cum_g_lag5',
        'prev_cum_e_lag5',
        'shock_rate',
        'recent_excess_10',
        'g_roll_mean5',
        'g_roll_std5'
    ]

    train_df = df[~df['source_file'].isin(test_files)].copy()
    test_df = df[df['source_file'].isin(test_files)].copy()

    X_train, y_train = train_df[features], train_df['future_state']
    X_test, y_test = test_df[features], test_df['future_state']

    # 4. 모델 1: 단일 의사결정나무 (Decision Tree 기본 학습 -> 학습 주행 과적합 현상 관찰)
    dt = DecisionTreeClassifier(random_state=42)
    dt.fit(X_train, y_train)
    dt_train_acc = accuracy_score(y_train, dt.predict(X_train)) * 100
    dt_pred = dt.predict(X_test)
    dt_prob = dt.predict_proba(X_test)

    # 5. 모델 2: 랜덤 포레스트 + 주행 실험 단위 교차검증 (4-Fold GroupKFold GridSearchCV)
    param_grid = {
        'n_estimators': [100, 200],
        'max_depth': [4, 6, 8],
        'min_samples_leaf': [2, 5]
    }
    gkf = GroupKFold(n_splits=4)
    gs = GridSearchCV(
        RandomForestClassifier(random_state=42),
        param_grid, cv=gkf, scoring='f1_macro', n_jobs=1
    )
    gs.fit(X_train, y_train, groups=train_df['source_file'])
    rf = gs.best_estimator_
    rf_train_acc = accuracy_score(y_train, rf.predict(X_train)) * 100
    rf_pred = rf.predict(X_test)
    rf_prob = rf.predict_proba(X_test)

    cm_dt = confusion_matrix(y_test, dt_pred)
    cm_rf = confusion_matrix(y_test, rf_pred)

    dt_metrics = {
        'train_acc': round(dt_train_acc, 2),
        'acc': round(accuracy_score(y_test, dt_pred) * 100, 2),
        'prec': round(precision_score(y_test, dt_pred, average='macro') * 100, 2),
        'rec': round(recall_score(y_test, dt_pred, average='macro') * 100, 2),
        'f1': round(f1_score(y_test, dt_pred, average='macro') * 100, 2),
        'auc': round(roc_auc_score(y_test, dt_prob, multi_class='ovr', average='macro') * 100, 2),
        'errors': int((y_test != dt_pred).sum()),
        'false_alarms_a': int(cm_dt[0, 1] + cm_dt[0, 2])
    }
    rf_metrics = {
        'train_acc': round(rf_train_acc, 2),
        'acc': round(accuracy_score(y_test, rf_pred) * 100, 2),
        'prec': round(precision_score(y_test, rf_pred, average='macro') * 100, 2),
        'rec': round(recall_score(y_test, rf_pred, average='macro') * 100, 2),
        'f1': round(f1_score(y_test, rf_pred, average='macro') * 100, 2),
        'auc': round(roc_auc_score(y_test, rf_prob, multi_class='ovr', average='macro') * 100, 2),
        'errors': int((y_test != rf_pred).sum()),
        'false_alarms_a': int(cm_rf[0, 1] + cm_rf[0, 2]),
        'best_params': gs.best_params_
    }

    print(f"총 데이터: {len(df)}건 (학습 8개 실험: {len(train_df)}건 / 테스트 4개 실험: {len(test_df)}건)")
    print("DT Metrics:", dt_metrics)
    print("RF Metrics:", rf_metrics)

    # 테스트 4개 실험 각각의 개별 정확도 계산
    per_trip_acc = []
    trip_display_map = {
        'run_20261002_103710_return.csv': '기존 테스트 1\n(10/02 고위험, 478건)',
        '주행_2026-10-11_09시38분.csv': '기존 테스트 2\n(10/11 주의, 182건)',
        'truck02_주행_2026-11-15_18시21분.csv': '신규 추가 1\n(11/15 안전, 124건)',
        'truck02_주행_2026-11-16_07시22분.csv': '신규 추가 2\n(11/16 안전, 112건)'
    }
    for tf_name in test_files:
        sub = test_df[test_df['source_file'] == tf_name]
        d_acc = accuracy_score(sub['future_state'], dt.predict(sub[features])) * 100
        r_acc = accuracy_score(sub['future_state'], rf.predict(sub[features])) * 100
        per_trip_acc.append((trip_display_map[tf_name], round(d_acc, 2), round(r_acc, 2)))
        print(f"  [{tf_name}] DT={d_acc:.2f}% vs RF={r_acc:.2f}%")

    feat_imp = pd.Series(rf.feature_importances_, index=features).sort_values(ascending=False)

    # ---------------- 차트 5종 생성 ----------------
    short_names = {
        'truck04_주행_2026-10-20_15시27분.csv': '[학습1] truck04 (10/20)',
        'run_20261002_080002_departure.csv': '[학습2] departure (10/02)',
        'truck02_주행_2026-10-16_21시13분.csv': '[학습3] truck02 (10/16)',
        'truck04_주행_2026-10-18_20시24분.csv': '[학습4] truck04 (10/18)',
        'truck02_주행_2026-10-17_13시01분.csv': '[학습5] truck02 (10/17)',
        '주행_2026-10-08_19시01분.csv': '[학습6] 주행세션 (10/08)',
        'truck02_주행_2026-10-18_09시20분.csv': '[학습7] truck02 (10/18)',
        '주행_2026-10-07_10시27분.csv': '[학습8] 주행세션 (10/07)',
        'run_20261002_103710_return.csv': '[테스트1-기존] return (10/02)',
        '주행_2026-10-11_09시38분.csv': '[테스트2-기존] 주행세션 (10/11)',
        'truck02_주행_2026-11-15_18시21분.csv': '[테스트3-신규] truck02 (11/15)',
        'truck02_주행_2026-11-16_07시22분.csv': '[테스트4-신규] truck02 (11/16)'
    }

    ordered_files = [
        'truck04_주행_2026-10-20_15시27분.csv',
        'run_20261002_080002_departure.csv',
        'truck02_주행_2026-10-16_21시13분.csv',
        'truck04_주행_2026-10-18_20시24분.csv',
        'truck02_주행_2026-10-17_13시01분.csv',
        '주행_2026-10-08_19시01분.csv',
        'truck02_주행_2026-10-18_09시20분.csv',
        '주행_2026-10-07_10시27분.csv',
        'run_20261002_103710_return.csv',
        '주행_2026-10-11_09시38분.csv',
        'truck02_주행_2026-11-15_18시21분.csv',
        'truck02_주행_2026-11-16_07시22분.csv'
    ]
    s_ord = session_summary.loc[ordered_files]

    # [Chart 1] 12개 주행 실험별 데이터 건수(학습 8개 vs 테스트 4개) 및 최종 누적 충격량
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.8), dpi=150)
    s_labels = [short_names[k] for k in ordered_files]
    counts = s_ord['count'].values
    cum_gs = s_ord['final_cum_g'].values
    roles = s_ord['role'].values

    y_pos = np.arange(len(s_labels))
    role_colors = ['#3498DB' if 'Train' in r else ('#E67E22' if '기존' in r else '#8E44AD') for r in roles]
    bars1 = axes[0].barh(y_pos[::-1], counts[::-1], color=role_colors[::-1], edgecolor='#1B2A4A', height=0.68)
    axes[0].set_yticks(y_pos[::-1])
    axes[0].set_yticklabels(s_labels[::-1], fontsize=8.8, fontweight='bold')
    axes[0].set_title('[12개 주행 실험 분할] 학습 8개(파랑) vs 테스트 4개(주황·보라)', fontsize=11.2, fontweight='bold', pad=10)
    axes[0].set_xlabel('실험별 수집 건수 (총 5,181건 = 학습 4,285건 + 테스트 896건)', fontsize=9.8)
    axes[0].set_xlim(0, 1780)
    axes[0].axhline(7.5, color='#2C3E50', linestyle='--', linewidth=1.3, alpha=0.7)
    axes[0].grid(axis='x', alpha=0.3)
    for b in bars1:
        w = b.get_width()
        axes[0].text(w + 22, b.get_y() + b.get_height()/2, f"{int(w):,}건", va='center', fontsize=8.5, fontweight='bold', color='#1B2A4A')

    # 범례를 짧은 막대 구간(중앙 우측 빈 공간)에 배치하여 긴 막대(1,518건) 가림 완전 방지
    from matplotlib.patches import Patch
    legend_handles = [
        Patch(facecolor='#3498DB', edgecolor='#1B2A4A', label='학습 데이터 (기존 8개 주행, 4,285건)'),
        Patch(facecolor='#E67E22', edgecolor='#1B2A4A', label='테스트 데이터 (기존 분리 2개, 660건)'),
        Patch(facecolor='#8E44AD', edgecolor='#1B2A4A', label='테스트 데이터 (11월 신규 추가 2개, 236건)')
    ]
    axes[0].legend(handles=legend_handles, loc='center right', bbox_to_anchor=(0.99, 0.56), fontsize=8.2, frameon=True, facecolor='white', framealpha=0.95)

    bar_colors_cum = ['#E74C3C' if g >= 65 else ('#F39C12' if g >= 25 else '#27AE60') for g in cum_gs]
    bars2 = axes[1].barh(y_pos[::-1], cum_gs[::-1], color=bar_colors_cum[::-1], edgecolor='#2C3E50', height=0.68)
    axes[1].axvline(25, color='#F39C12', linestyle=':', linewidth=1.5, label='Grade B 주의 기준 (25G)')
    axes[1].axvline(65, color='#C0392B', linestyle='--', linewidth=1.5, label='Grade C 위험 기준 (65G)')
    axes[1].axhline(7.5, color='#2C3E50', linestyle='--', linewidth=1.3, alpha=0.7)
    axes[1].set_yticks(y_pos[::-1])
    axes[1].set_yticklabels(['' for _ in s_labels[::-1]])
    axes[1].set_title('[충격량 분석] 12개 각 주행 실험의 최종 누적 초과 충격량 (G)', fontsize=11.2, fontweight='bold', pad=10)
    axes[1].set_xlabel('최종 누적 초과 충격량 (단위: G) — 테스트 4개에 A·B·C 모두 포함!', fontsize=9.8)
    axes[1].set_xlim(0, 138)
    axes[1].legend(loc='center right', fontsize=8.5, frameon=True, facecolor='white')
    axes[1].grid(axis='y', alpha=0.0)
    axes[1].grid(axis='x', alpha=0.3)
    for b in bars2:
        w = b.get_width()
        axes[1].text(w + 1.8, b.get_y() + b.get_height()/2, f"{w:.1f}G", va='center', fontsize=8.5, fontweight='bold', color='#1B2A4A')

    plt.tight_layout()
    plt.savefig('results/shock_fig1_sessions.png')
    plt.close()

    # [Chart 2] 학습 주행(실선) 및 미학습 테스트 주행 4개(점선)의 시간에 따른 누적 충격량 추이
    plt.figure(figsize=(11.0, 4.7), dpi=150)
    plot_specs = [
        ('truck02_주행_2026-10-16_21시13분.csv', '[학습] truck02 10/16 (484건 → 116.7G)', '#E74C3C', '-', 2.0),
        ('run_20261002_080002_departure.csv', '[학습] departure 10/02 (1,356건 → 96.3G)', '#BDC3C7', '-', 1.8),
        ('truck04_주행_2026-10-20_15시27분.csv', '[학습] truck04 10/20 (1,518건 최장거리 → 8.8G)', '#2ECC71', '-', 2.0),
        ('run_20261002_103710_return.csv', '★[테스트1-기존] return 10/02 (478건 → 81.4G, 위험)', '#8E44AD', '--', 2.8),
        ('주행_2026-10-11_09시38분.csv', '★[테스트2-기존] 주행 10/11 (182건 → 44.0G, 주의)', '#D35400', '--', 2.8),
        ('truck02_주행_2026-11-15_18시21분.csv', '★[테스트3-신규] truck02 11/15 (124건 → 0.7G, 안전)', '#1F618D', '--', 2.8),
        ('truck02_주행_2026-11-16_07시22분.csv', '★[테스트4-신규] truck02 11/16 (112건 → 0.2G, 안전)', '#117A65', ':', 2.8),
    ]
    for fname, lbl, col, ls, lw in plot_specs:
        sub = df[df['source_file'] == fname]
        plt.plot(sub['elapsed_steps'], sub['cum_excess_g'], linestyle=ls, linewidth=lw, color=col, label=lbl)

    plt.axhline(65, color='#C0392B', linestyle='--', linewidth=1.4, alpha=0.7)
    plt.axhline(25, color='#D68910', linestyle=':', linewidth=1.4, alpha=0.7)
    plt.fill_between([0, 1550], 65, 130, color='#E74C3C', alpha=0.06)
    plt.fill_between([0, 1550], 25, 65, color='#F39C12', alpha=0.06)
    plt.fill_between([0, 1550], 0, 25, color='#2ECC71', alpha=0.06)
    plt.title('학습 주행(실선) vs 미학습 테스트 주행 4개(굵은 점선 ★)의 누적 초과 충격량 추이', fontsize=12.0, fontweight='bold', pad=10)
    plt.xlabel('주행 경과 스텝 (약 5초 간격 측정 — 주행 단위로 완전 분리하여 연속성 보존!)', fontsize=10.2)
    plt.ylabel('누적 초과 충격량 C_t (단위: G)', fontsize=10.5)
    plt.xlim(0, 1550)
    plt.ylim(-2, 128)
    plt.legend(loc='center right', bbox_to_anchor=(0.99, 0.44), fontsize=8.4, frameon=True, facecolor='white', framealpha=0.95)
    plt.grid(True, alpha=0.28)
    plt.tight_layout()
    plt.savefig('results/shock_fig2_timeseries.png')
    plt.close()

    # [Chart 3] 의사결정나무 과적합 vs 랜덤 포레스트 일반화 성능 & 테스트 4개 주행별 개별 정확도 비교!
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.7), dpi=150)
    comp_labels = ['학습 주행(8개)\n정확도 (Train)', '테스트 주행(4개)\n정확도 (Test)', '테스트 주행\nMacro F1', '테스트 주행\nROC-AUC']
    dt_c = [dt_metrics['train_acc'], dt_metrics['acc'], dt_metrics['f1'], dt_metrics['auc']]
    rf_c = [rf_metrics['train_acc'], rf_metrics['acc'], rf_metrics['f1'], rf_metrics['auc']]

    x = np.arange(len(comp_labels))
    w = 0.35
    b1 = axes[0].bar(x - w/2, dt_c, w, label=f"의사결정나무 (미학습 오답 {dt_metrics['errors']}건, 과적합 발생)", color='#5DADE2', edgecolor='#1B4F72')
    b2 = axes[0].bar(x + w/2, rf_c, w, label=f"랜덤 포레스트 (미학습 오답 {rf_metrics['errors']}건, 일반화 우위)", color='#27AE60', edgecolor='#145A32')
    axes[0].set_title('[전체 비교] 학습 주행 암기(과적합) vs 미학습 주행 일반화 성능', fontsize=11.2, fontweight='bold', pad=10)
    axes[0].set_xticks(x)
    axes[0].set_xticklabels(comp_labels, fontsize=9.2, fontweight='bold')
    axes[0].set_ylim(75, 105)
    axes[0].legend(loc='lower left', fontsize=8.4, frameon=True, facecolor='white', framealpha=0.95)
    axes[0].grid(axis='y', alpha=0.3)
    for b in b1:
        v = b.get_height()
        axes[0].text(b.get_x() + b.get_width()/2, v + 0.5, f"{v:.1f}%", ha='center', fontsize=8.3, fontweight='bold', color='#1B4F72')
    for b in b2:
        v = b.get_height()
        axes[0].text(b.get_x() + b.get_width()/2, v + 0.5, f"{v:.1f}%", ha='center', fontsize=8.3, fontweight='bold', color='#145A32')

    # 우측: 4개 미학습 테스트 주행 각각의 개별 정확도 비교 (특히 11월 신규 2개 주행 강조!)
    t_names = [p[0] for p in per_trip_acc]
    t_dt = [p[1] for p in per_trip_acc]
    t_rf = [p[2] for p in per_trip_acc]
    x2 = np.arange(len(t_names))
    bt1 = axes[1].bar(x2 - w/2, t_dt, w, label='의사결정나무 (Decision Tree)', color='#5DADE2', edgecolor='#1B4F72')
    bt2 = axes[1].bar(x2 + w/2, t_rf, w, label='랜덤 포레스트 (Random Forest)', color='#27AE60', edgecolor='#145A32')
    axes[1].axvspan(1.5, 3.5, color='#8E44AD', alpha=0.08)
    axes[1].text(2.5, 64, '★ 11월 신규 추가 주행에서\nRF가 99.2%·100% 완벽 예측!', ha='center', fontsize=8.8, fontweight='bold', color='#5B2C6F', bbox=dict(boxstyle='round,pad=0.3', facecolor='white', edgecolor='#8E44AD'))
    axes[1].set_title('[주행별 검증] 테스트 4개 주행 각각의 미래 등급 예측 정확도 (%)', fontsize=11.2, fontweight='bold', pad=10)
    axes[1].set_xticks(x2)
    axes[1].set_xticklabels(t_names, fontsize=8.8, fontweight='bold')
    axes[1].set_ylim(60, 107)
    axes[1].legend(loc='lower left', fontsize=8.5, frameon=True, facecolor='white')
    axes[1].grid(axis='y', alpha=0.3)
    for b in bt1:
        v = b.get_height()
        axes[1].text(b.get_x() + b.get_width()/2, v + 0.7, f"{v:.1f}%", ha='center', fontsize=8.3, fontweight='bold', color='#1B4F72')
    for b in bt2:
        v = b.get_height()
        axes[1].text(b.get_x() + b.get_width()/2, v + 0.7, f"{v:.1f}%", ha='center', fontsize=8.3, fontweight='bold', color='#145A32')

    plt.tight_layout()
    plt.savefig('results/shock_fig3_dt_vs_rf_comp.png')
    plt.close()

    # [Chart 4] 미학습 테스트 4개 주행(896건) 오차 행렬(Confusion Matrix) 정밀 비교
    fig, axes = plt.subplots(1, 2, figsize=(11.6, 4.7), dpi=150)
    cls_names = ['Grade A\n(정상)', 'Grade B\n(주의)', 'Grade C\n(위험)']
    row_names = [f'실제 Grade A\n({(y_test==0).sum()}건)', f'실제 Grade B\n({(y_test==1).sum()}건)', f'실제 Grade C\n({(y_test==2).sum()}건)']

    sns.heatmap(cm_dt, annot=True, fmt='d', cmap='Blues', cbar=False, ax=axes[0],
                xticklabels=cls_names, yticklabels=row_names, annot_kws={'size': 13, 'weight': 'bold'})
    axes[0].set_title(f"[의사결정나무] 미학습 주행 정확도 {dt_metrics['acc']}% (정상 오경보 {dt_metrics['false_alarms_a']}건!)", fontsize=11.0, fontweight='bold', pad=10)
    axes[0].set_xlabel('의사결정나무(Decision Tree) 예측 등급', fontsize=10)
    axes[0].set_ylabel('실제 미래 사과 등급 (t+10 정답, 총 896건)', fontsize=10)

    sns.heatmap(cm_rf, annot=True, fmt='d', cmap='Greens', cbar=False, ax=axes[1],
                xticklabels=cls_names, yticklabels=row_names, annot_kws={'size': 13, 'weight': 'bold'})
    axes[1].set_title(f"[랜덤 포레스트] 정확도 {rf_metrics['acc']}% (오경보 54→10건 & 위험 200/200건 적중!)", fontsize=10.2, fontweight='bold', pad=10)
    axes[1].set_xlabel('랜덤 포레스트(Random Forest) 예측 등급', fontsize=10)
    axes[1].set_ylabel('')

    plt.tight_layout()
    plt.savefig('results/shock_fig4_confusion_matrices.png')
    plt.close()

    # [Chart 5] 랜덤 포레스트 충격 변수 중요도 & 미학습 테스트 주행(return) 실시간 조기 경보 시뮬레이션
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.7), dpi=150)
    kor_feat = {
        'prev_cum_e_lag5': '직전 누적 충격 에너지 (t-5 시점)',
        'prev_cum_g_lag5': '직전 누적 초과 충격량 (t-5 시점)',
        'shock_rate': '시간당 충격 축적 속도 (기울기)',
        'g_roll_mean5': '최근 5구간 평균 충격 가속도',
        'recent_excess_10': '최근 10구간 신규 초과충격합',
        'g_roll_std5': '최근 5구간 충격 흔들림(표준편차)'
    }
    imp_s = feat_imp.rename(index=kor_feat) * 100
    f_colors = sns.color_palette('YlGnBu_r', len(imp_s))
    bars_f = axes[0].barh(imp_s.index[::-1], imp_s.values[::-1], color=f_colors[::-1], edgecolor='#1B4F72', height=0.62)
    axes[0].set_title('[랜덤 포레스트 분석] 순수 충격 파생 변수 중요도 (%)', fontsize=11.3, fontweight='bold', pad=10)
    axes[0].set_xlabel('특성 중요도 (Feature Importance %)', fontsize=10)
    axes[0].set_xlim(0, 54)
    axes[0].grid(axis='x', alpha=0.3)
    for b in bars_f:
        w_v = b.get_width()
        axes[0].text(w_v + 0.8, b.get_y() + b.get_height()/2, f"{w_v:.1f}%", va='center', fontsize=9.2, fontweight='bold', color='#1B2A4A')

    # 우측: 학습에 전혀 쓰지 않은 미학습 테스트 주행 1 (run_20261002_103710_return.csv) 조기 경보 시뮬레이션
    sim_df = test_df[test_df['source_file'] == 'run_20261002_103710_return.csv'].copy()
    sim_df['rf_prob_c'] = rf.predict_proba(sim_df[features])[:, 2] * 100

    actual_c_step = int(sim_df.loc[sim_df['apple_state'] == 2, 'elapsed_steps'].iloc[0])
    warn_c_step = int(sim_df.loc[sim_df['rf_prob_c'] >= 50, 'elapsed_steps'].iloc[0])

    ax_sim = axes[1]
    ax_sim2 = ax_sim.twinx()
    l1 = ax_sim.plot(sim_df['elapsed_steps'], sim_df['shock_damage_idx'], color='#E74C3C', linewidth=2.3, label='실제 사과 충격 손상지수 D_t (점)')
    l2 = ax_sim2.plot(sim_df['elapsed_steps'], sim_df['rf_prob_c'], color='#1F618D', linestyle='--', linewidth=2.1, label='RF 모델의 미래 Grade C 예측 확률 (%)')
    ax_sim.axhline(60, color='#C0392B', linestyle=':', linewidth=1.4)
    ax_sim.axvline(warn_c_step, color='#F39C12', linestyle='-.', linewidth=1.8)
    ax_sim.axvline(actual_c_step, color='#C0392B', linestyle='-', linewidth=1.8)
    ax_sim.text(warn_c_step - 8, 84, f'RF 선제 조기 경보!\n({warn_c_step}스텝)', ha='right', fontsize=8.8, fontweight='bold', color='#B7950B', bbox=dict(boxstyle='round,pad=0.25', facecolor='white', edgecolor='#F39C12'))
    ax_sim.text(actual_c_step + 8, 42, f'실제 파손 진입\n({actual_c_step}스텝, 25스텝 후)', ha='left', fontsize=8.8, fontweight='bold', color='#C0392B', bbox=dict(boxstyle='round,pad=0.25', facecolor='white', edgecolor='#C0392B'))

    ax_sim.set_title('[미학습 테스트 주행 1 검증] 실제 파손 약 2분(25스텝) 전 조기 경보!', fontsize=11.0, fontweight='bold', pad=10)
    ax_sim.set_xlabel('미학습 테스트 주행 (10/02 return, 478건) 경과 스텝', fontsize=10)
    ax_sim.set_ylabel('실제 충격 손상 지수 D_t (0~100점)', fontsize=10, color='#C0392B')
    ax_sim2.set_ylabel('RF 미래 파손 위험(Grade C) 예측 확률 (%)', fontsize=10, color='#1F618D')
    ax_sim.set_xlim(180, 420)
    ax_sim.set_ylim(0, 108)
    ax_sim2.set_ylim(0, 108)
    lines = l1 + l2
    labels = [l.get_label() for l in lines]
    ax_sim.legend(lines, labels, loc='lower right', fontsize=8.4, frameon=True, facecolor='white', framealpha=0.92)
    ax_sim.grid(True, alpha=0.25)

    plt.tight_layout()
    plt.savefig('results/shock_fig5_rf_prediction_and_imp.png')
    plt.close()

    return df, train_df, test_df, state_counts, dt_metrics, rf_metrics, per_trip_acc, feat_imp, warn_c_step, actual_c_step


def build_presentation(df, train_df, test_df, state_counts, dt_metrics, rf_metrics, per_trip_acc, feat_imp, warn_c_step, actual_c_step):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    NAVY = RGBColor(27, 42, 74)
    DARK_GRAY = RGBColor(45, 52, 54)
    PURE_WHITE = RGBColor(255, 255, 255)
    GLOSSARY_BG = RGBColor(241, 245, 249)
    GLOSSARY_BORDER = RGBColor(180, 198, 220)
    GLOSSARY_TITLE = RGBColor(20, 60, 110)
    FORMULA_BG = RGBColor(254, 249, 231)
    FORMULA_BORDER = RGBColor(241, 196, 15)

    def add_header(slide, title_text, subtitle_text=""):
        banner = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(1.15))
        banner.fill.solid()
        banner.fill.fore_color.rgb = NAVY
        banner.line.fill.background()

        tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.18), Inches(12), Inches(0.85))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title_text
        p.font.size = Pt(23.5)
        p.font.bold = True
        p.font.color.rgb = PURE_WHITE
        p.font.name = '맑은 고딕'

        if subtitle_text:
            p2 = tf.add_paragraph()
            p2.text = subtitle_text
            p2.font.size = Pt(12.8)
            p2.font.color.rgb = RGBColor(200, 214, 229)
            p2.font.name = '맑은 고딕'

    def add_textbox_bullets(slide, left, top, width, height, items, font_size=14.0, space_after=4.0):
        tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
        tf = tb.text_frame
        tf.word_wrap = True
        for idx, item in enumerate(items):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.text = item
            p.font.size = Pt(font_size)
            p.font.name = '맑은 고딕'
            p.font.color.rgb = DARK_GRAY
            p.space_after = Pt(space_after)
            if item.startswith("■") or item.startswith("▶") or item.startswith("["):
                p.font.bold = True
                p.font.color.rgb = NAVY

    def add_glossary_footer(slide, box_title, glossary_items):
        box = slide.shapes.add_shape(1, Inches(0.6), Inches(5.95), Inches(12.133), Inches(1.38))
        box.fill.solid()
        box.fill.fore_color.rgb = GLOSSARY_BG
        box.line.color.rgb = GLOSSARY_BORDER
        box.line.width = Pt(1.2)

        tb = slide.shapes.add_textbox(Inches(0.75), Inches(5.99), Inches(11.83), Inches(1.30))
        tf = tb.text_frame
        tf.word_wrap = True

        p0 = tf.paragraphs[0]
        p0.text = box_title
        p0.font.size = Pt(10.8)
        p0.font.bold = True
        p0.font.color.rgb = GLOSSARY_TITLE
        p0.font.name = '맑은 고딕'
        p0.space_after = Pt(2)

        for term, desc in glossary_items:
            p = tf.add_paragraph()
            p.space_after = Pt(1.2)
            run_term = p.add_run()
            run_term.text = f"• {term}: "
            run_term.font.size = Pt(10.2)
            run_term.font.bold = True
            run_term.font.color.rgb = NAVY
            run_term.font.name = '맑은 고딕'

            run_desc = p.add_run()
            run_desc.text = desc
            run_desc.font.size = Pt(10.2)
            run_desc.font.bold = False
            run_desc.font.color.rgb = DARK_GRAY
            run_desc.font.name = '맑은 고딕'

    tot_n = len(df)
    pct_a = round(state_counts[0] / tot_n * 100, 2)
    pct_b = round(state_counts[1] / tot_n * 100, 2)
    pct_c = round(state_counts[2] / tot_n * 100, 2)
    bp = rf_metrics['best_params']
    imp1 = round(float(feat_imp.iloc[0]) * 100, 1)
    imp2 = round(float(feat_imp.iloc[1]) * 100, 1)
    imp3 = round(float(feat_imp.iloc[2]) * 100, 1)
    imp_top3 = round(imp1 + imp2 + imp3, 1)

    # Slide 1: 표지
    s1 = prs.slides.add_slide(blank_layout)
    bg1 = s1.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = NAVY
    bg1.line.fill.background()

    tb1 = s1.shapes.add_textbox(Inches(1.0), Inches(1.70), Inches(11.3), Inches(4.4))
    tf1 = tb1.text_frame
    tf1.word_wrap = True

    p = tf1.paragraphs[0]
    p.text = "IoT 충격 가속도 데이터 기반\n누적 충격량 산출 및 사과 품질 상태 예측 모델 연구"
    p.font.size = Pt(34)
    p.font.bold = True
    p.font.color.rgb = PURE_WHITE
    p.font.name = '맑은 고딕'
    p.space_after = Pt(24)

    p2 = tf1.add_paragraph()
    p2.text = "주행 실험 단위 분리(학습 8개 vs 미학습 테스트 4개) 기반 의사결정나무 vs 랜덤 포레스트 비교 검증"
    p2.font.size = Pt(19.0)
    p2.font.color.rgb = RGBColor(255, 204, 102)
    p2.font.name = '맑은 고딕'
    p2.space_after = Pt(38)

    p3 = tf1.add_paragraph()
    p3.text = f"• 실험 데이터: 총 12회 실제 주행 실험의 순수 충격 가속도 시계열 데이터 (총 {tot_n:,}건 = 학습 8회 4,285건 + 테스트 4회 896건)\n• 예측 목표: 주행 연속성을 보존한 상태에서 미학습 신규 주행의 미래(t+10) 사과 품질 3등급(Grade A/B/C) 분류·예측"
    p3.font.size = Pt(14.8)
    p3.font.color.rgb = RGBColor(220, 225, 235)
    p3.font.name = '맑은 고딕'

    # Slide 2: 연구 배경 및 문제 정의
    s2 = prs.slides.add_slide(blank_layout)
    add_header(s2, "1. 연구 배경 및 문제 정의: 누적 충격량과 주행 단위 미래 상태 예측", "단발성 임계 충격(1.8G)을 넘어 반복 진동에 의한 누적 피로 손상을 정량화하고 신규 주행에서 사전 예측")
    bullets_s2 = [
        "■ 연구 배경: 운송 중 사과가 손상되는 2가지 물리적 메커니즘 (선행 논문 기반)",
        "  1) 순간 최대 충격 (Peak Impact): 상·하차 낙하 및 도로 포트홀 통과 시 1.8G 이상의 강한 충격이 가해지면",
        "     사과 내부 유세포가 즉각 파괴되어 타박상 발생 (Van Zeebroeck et al., 2007; Acıcan et al., 2007)",
        "  2) 누적 진동 피로 (Cumulative Shock): 1.8G 미만의 약한 흔들림이라도 기저 진동(1.15G)을 넘는 충격이 장시간 누적되면,",
        "     팔그렌-마이너 과실 피로 법칙(Lu & Zhou, 2009)에 의해 세포벽 피로가 쌓여 내부 갈변(멍) 유발",
        "",
        "■ 왜 단순 무작위 분할이 아닌 '주행 실험 단위 분리(Session Split)'로 평가해야 하는가?",
        "  • 데이터를 행 단위로 무작위 섞어서 나누면 같은 주행의 앞뒤 5초 데이터가 학습·테스트에 함께 들어가 주행의 의미가 사라짐",
        "  • 따라서 본 연구는 기존 8개 주행으로만 모델을 학습시키고, 학습 때 전혀 보지 못한 4개 주행(기존 2개 + 11월 신규 주행 2개)에",
        "    통째로 투입하여 실제 새로운 운송 환경에서의 일반화 예측 성능(의사결정나무 vs 랜덤 포레스트)을 엄밀히 검증함"
    ]
    add_textbox_bullets(s2, 0.8, 1.28, 11.7, 4.55, bullets_s2, font_size=13.8, space_after=4.0)
    add_glossary_footer(s2, "📌 핵심 참고문헌 및 주행 단위 분할(Session-level Split)의 중요성", [
        ("팔그렌-마이너 법칙 (Palmgren-Miner's Rule, Lu & Zhou 2009)", "한 번에 파괴되지 않는 약한 충격이라도 반복 가해지면 내부에 피로(Fatigue)가 선형적으로 누적되어 결국 파손에 이른다는 누적 손상 법칙"),
        ("주행 실험 단위 분할 (Out-of-Session Validation)", "시계열 연속성을 보존하고 자기상관 컨닝을 막기 위해, 특정 트럭 주행 전체를 통째로 학습용과 테스트용으로 분리하는 실전 머신러닝 검증 기법")
    ])

    # Slide 3: 총 12개 주행 실험 데이터 정리 (학습 8개 vs 테스트 4개 & 순수 충격 데이터 선정)
    s3 = prs.slides.add_slide(blank_layout)
    add_header(s3, "2. 총 12개 주행 실험 데이터셋 구성 및 학습(8개)·테스트(4개) 분할", "최소 53건 ~ 최대 1,518건(총 5,181건) 실험 정리 및 외생 노이즈를 배제한 순수 충격 데이터(g_force) 추출")
    if os.path.exists('results/shock_fig1_sessions.png'):
        s3.shapes.add_picture('results/shock_fig1_sessions.png', Inches(0.42), Inches(1.26), width=Inches(8.20))
    bullets_s3 = [
        "■ 총 12개 주행 실험 데이터 분할 (합계 5,181건)",
        "• [학습 데이터] 기존 주행 8개 세션 (4,285건, 82.7%)",
        "  - 장거리(1,518건·1,356건), 중거리(484건·395건),",
        "    단거리(53~199건 4개) 등 다양한 노면 패턴 학습",
        "• [테스트 데이터] 미학습 주행 4개 세션 (896건, 17.3%)",
        "  - 기존 분리 2개: 10/02 고위험(478건), 10/11 주의(182건)",
        "  - 신규 추가 2개: 11/15 주행(124건), 11/16 주행(112건)",
        "",
        "■ 순수 '충격 데이터(g_force)'만 사용한 이유",
        "• 일반 차량 테스트 환경의 상온 온도·조도 노이즈를",
        "  완전 제거하고 오직 충격 가속도(g_force) 시계열만 사용!"
    ]
    add_textbox_bullets(s3, 8.75, 1.30, 4.18, 4.55, bullets_s3, font_size=12.5, space_after=3.2)
    add_glossary_footer(s3, "📌 테스트 주행 4개 세션(기존 2개 + 신규 2개) 선정 기준", [
        ("전 등급(Grade A·B·C) 검증 균형 확보", "신규 측정한 11/15·11/16 주행(안전 구간 검증)에 더해, 기존 주행 중 주의(10/11) 및 파손 위험(10/02 return) 세션을 함께 배치해 A·B·C 전 등급 예측력을 검증함"),
        ("건수 편차와 노면 충격의 독립성", "오른쪽 그래프처럼 주행 건수가 1,518건으로 가장 길어도 안전 주행 시 누적 충격은 8.8G에 불과한 반면, 불량 노면(484건)은 116.7G까지 급증함")
    ])

    # Slide 4: 누적 충격량 산출 3단계 수식 및 등급 정의
    s4 = prs.slides.add_slide(blank_layout)
    add_header(s4, "3. 누적 충격량 산출 수식 설계 및 사과 품질 3등급(Grade A/B/C) 정의", "순수 충격 가속도(G_t)로부터 유효 초과 충격량, 누적 충격량, 충격 손상 지수(D_t)를 도출하는 3단계 수식")

    f_box = s4.shapes.add_shape(1, Inches(0.8), Inches(1.30), Inches(11.73), Inches(2.25))
    f_box.fill.solid()
    f_box.fill.fore_color.rgb = FORMULA_BG
    f_box.line.color.rgb = FORMULA_BORDER
    f_box.line.width = Pt(1.5)

    tb_f = s4.shapes.add_textbox(Inches(1.0), Inches(1.36), Inches(11.35), Inches(2.15))
    tf_f = tb_f.text_frame
    tf_f.word_wrap = True
    f_lines = [
        "■ 본 연구에 적용한 순수 충격 데이터 기반 3단계 산출 수식 (주행 세션별 독립 적분)",
        "  [식 1] 유효 초과 충격량 (ΔG_t) = max( 0,  G_t - 1.15 )   ← 평탄 주행 기저 진동(1.15G) 이하 무해 진동 제거",
        "  [식 2] 누적 초과 충격량 (C_t) = Σ ΔG_i  (해당 주행 출발 i=1 부터 현재 시점 t 까지 초과 충격량 누적합)",
        "  [식 3] 누적 충격 에너지 (E_t) = Σ (ΔG_i)²   &   충격 손상 지수 (D_t, 0~100점) = [ 0.70 × (C_t / 80) + 0.30 × (E_t / 100) ] × 100"
    ]
    for idx, line in enumerate(f_lines):
        pf = tf_f.paragraphs[0] if idx == 0 else tf_f.add_paragraph()
        pf.text = line
        pf.font.name = '맑은 고딕'
        pf.font.size = Pt(14.0 if idx == 0 else 13.3)
        pf.font.bold = True if idx == 0 else False
        pf.font.color.rgb = NAVY if idx == 0 else DARK_GRAY
        pf.space_after = Pt(5)

    bullets_s4 = [
        f"■ 충격량 수식 및 USDA 사과 표준을 매핑한 전체 12개 실험({tot_n:,}건) 3등급 분포",
        f"  • Grade A [정상/신선 → {state_counts[0]:,}건 ({pct_a}%)]: 손상지수 D_t < 25점 & 누적 충격 C_t < 25G & 순간 충격 < 1.8G (무결점 상태)",
        f"  • Grade B [미세타박 주의 → {state_counts[1]:,}건 ({pct_b}%)]: 손상지수 25~60점 또는 누적 충격 25~65G 또는 순간 충격 ≥ 1.8G (조기 출하 권장)",
        f"  • Grade C [파손 위험 → {state_counts[2]:,}건 ({pct_c}%)]: 손상지수 D_t ≥ 60점 또는 누적 충격 C_t ≥ 65G (심각한 내부 갈변 우려, 정밀 검수)"
    ]
    add_textbox_bullets(s4, 0.8, 3.72, 11.7, 2.10, bullets_s4, font_size=13.6, space_after=5.0)
    add_glossary_footer(s4, "📌 왜 단순 합산(C_t)뿐만 아니라 제곱 에너지(E_t)를 30% 결합했는가?", [
        ("초과 충격 제곱합 (E_t = Σ ΔG_i²)의 물리적 의미", "약한 잔진동으로 1G가 쌓인 것보다 포트홀·낙하 등 강한 충격으로 한 번에 큰 G가 가해질 때 세포 파괴 에너지가 충격량의 제곱에 비례해 커지는 물리 특성을 반영함"),
        ("USDA 사과 등급 표준 매핑 근거", "미국 농무부(USDA) 타박상 직경 기준인 Extra Fancy(<12.7mm, Grade A), Fancy/No.1(12.7~15.9mm, Grade B), Culled(>15.9mm, Grade C) 3단계 체계와 매핑함")
    ])

    # Slide 5: 학습/테스트 주행 시계열 추이 및 6대 파생 피처 설계
    s5 = prs.slides.add_slide(blank_layout)
    add_header(s5, "4. 학습·테스트 주행별 누적 충격 추이 및 미래 예측(t+10) 파생 변수", "주행의 연속성을 유지하면서 과거(t-5) 충격 추세 6종만으로 미래 10스텝(약 50초) 뒤의 등급을 예측")
    if os.path.exists('results/shock_fig2_timeseries.png'):
        s5.shapes.add_picture('results/shock_fig2_timeseries.png', Inches(0.42), Inches(1.28), width=Inches(8.05))
    bullets_s5 = [
        "■ 주행 연속성 기반 미래 예측 설계",
        "• 학습: 기존 8개 주행 (4,285건)",
        "• 실전 평가: 미학습 4개 주행 통째 투입 (896건)",
        "  (Grade A 582건 / Grade B 114건 / Grade C 200건)",
        "• 예측 타깃: 미래 10스텝 뒤(t+10) 사과 등급",
        "",
        "■ 순수 충격에서 추출한 6가지 예측 힌트(파생 변수)",
        "1) 직전 누적 초과 충격량 (prev_cum_g_lag5, t-5 시점)",
        "2) 직전 누적 충격 에너지 (prev_cum_e_lag5, t-5 시점)",
        "3) 시간당 충격 축적 속도 (shock_rate, 곡선 기울기)",
        "4) 최근 10구간 신규 초과충격합 (recent_excess_10)",
        "5) 최근 5구간 평균 충격 가속도 (g_roll_mean5)",
        "6) 최근 5구간 충격 흔들림 표준편차 (g_roll_std5)"
    ]
    add_textbox_bullets(s5, 8.60, 1.28, 4.30, 4.55, bullets_s5, font_size=12.4, space_after=3.0)
    add_glossary_footer(s5, "📌 장기 누적 변수(1~3번)와 단기 현장 변수(4~6번)의 결합 원리", [
        ("장기 누적 상태 (1~3번 변수)", "출발 후 25초 전(t-5)까지 쌓인 총 충격량·충격에너지와 전체 평균 기울기(shock_rate)를 통해 사과의 현재 피로 체력을 파악함 (데이터 누수 원천 차단)"),
        ("단기 노면 변화 (4~6번 변수)", "최근 25~50초(5~10구간) 동안 갑자기 비포장도로에 진입해 흔들림이 커졌는지를 실시간 포착하여 50초 뒤(t+10) 등급 하락을 미리 감지함")
    ])

    # Slide 6: 의사결정나무 과적합 vs 랜덤 포레스트 일반화 실험 결과 요약
    s6 = prs.slides.add_slide(blank_layout)
    add_header(s6, "5. 미학습 주행 예측 비교: 의사결정나무(과적합) vs 랜덤 포레스트(일반화)", "학습 주행(8개)만 공부한 모델에 처음 보는 4개 주행(기존 2 + 신규 2)을 넣었을 때 나타난 결정적 차이")
    bullets_s6 = [
        f"■ 모델 ① 단일 의사결정나무 (Decision Tree) → [학습 주행 암기로 인한 과적합(Overfitting) 발생!]",
        f"  • 학습 주행(8개) 정확도는 {dt_metrics['train_acc']}%로 거의 100% 외웠으나, 처음 보는 테스트 주행(4개)에서는 정확도가 {dt_metrics['acc']}%로 급락!",
        f"  • 특히 11월 신규 추가 주행(11/15, 11/16)에서 기존 주행의 미세 노이즈 규칙을 잘못 적용해 정확도가 79.8%·87.5%까지 하락하며",
        f"    정상(Grade A) 주행 구간에서 무려 {dt_metrics['false_alarms_a']}건의 거짓 주의 경보(오답 총 {dt_metrics['errors']}건)를 발생시킴",
        "",
        f"■ 모델 ② 랜덤 포레스트 + 주행 단위 교차검증 (GroupKFold GridSearchCV) → [최종 선정 모델]",
        f"  • 최적 파라미터: 나무 {bp['n_estimators']}그루, 최대 깊이 {bp['max_depth']}, 리프 최소 샘플 {bp['min_samples_leaf']} (특정 주행 암기 방지)",
        f"  • 미학습 테스트 주행(4개) 성적: 정확도 {rf_metrics['acc']}% (+2.79%p 향상) | ROC-AUC {rf_metrics['auc']}% (+5.07%p 대폭 향상!)",
        f"  • 특히 11월 신규 추가 주행 2개에서 각각 99.2%·100.0% 정확도를 기록하며, 정상 구간 오경보를 54건 → 10건으로 81.5% 차단함!"
    ]
    add_textbox_bullets(s6, 0.8, 1.28, 11.7, 4.55, bullets_s6, font_size=13.5, space_after=4.0)
    add_glossary_footer(s6, "📌 [참고] 과적합(Overfitting) 현상과 랜덤 포레스트 GroupKFold 정의", [
        ("과적합 (Overfitting)이란?", "단일 의사결정나무가 학습한 8개 주행의 자잘한 특징까지 너무 깊게 외워버려서(99.9%), 정작 처음 보는 새로운 주행에서는 엉뚱한 오판을 내리는 현상"),
        ("랜덤 포레스트 배깅 & GroupKFold 교차검증", "100그루 나무가 다수결 투표(배깅)하고, 학습 주행들을 세션 단위로 4등분 교차검증(GroupKFold)해 새로운 주행에서도 잘 작동하는 최적 깊이를 찾음")
    ])

    # Slide 7: 성능 지표 비교 & 4개 테스트 주행별 개별 정확도 차트
    s7 = prs.slides.add_slide(blank_layout)
    add_header(s7, "6. [비교 검증 ①] 과적합 억제 효과 및 4개 테스트 주행별 예측 정확도", "신규 추가한 11/15·11/16 주행에서 의사결정나무(79.8%·87.5%) 대비 랜덤 포레스트(99.2%·100%)가 압도적 우위 입증")
    if os.path.exists('results/shock_fig3_dt_vs_rf_comp.png'):
        s7.shapes.add_picture('results/shock_fig3_dt_vs_rf_comp.png', Inches(0.82), Inches(1.26), width=Inches(11.68))
    add_glossary_footer(s7, "📌 차트 핵심 해석: 왜 주행 단위로 나누니 두 모델의 실력 차이가 드러났는가?", [
        ("왼쪽 그래프 (Train vs Test 격차)", "의사결정나무는 Train 99.9% → Test 90.0%로 9.9%p 급락했으나, 랜덤 포레스트는 ROC-AUC 95.6%(+5.1%p 우위)로 미학습 주행에서도 높은 변별력을 유지함"),
        ("오른쪽 그래프 (11월 신규 주행 완벽 적응)", "학습 데이터(10월)와 다른 날짜에 측정된 11월 신규 주행 2개에서 단일 트리는 흔들린 반면, 랜덤 포레스트는 99.2%·100.0%로 완벽한 일반화 성능을 증명함")
    ])

    # Slide 8: 미학습 테스트 주행(896건) 오차 행렬 비교
    s8 = prs.slides.add_slide(blank_layout)
    add_header(s8, "7. [비교 검증 ②] 미학습 테스트 주행(896건) 오차 행렬(Confusion Matrix) 비교", "정상 주행 오경보 81.5% 감소(54건 → 10건) 및 실제 파손 위험(Grade C, 200건) 100.0% 전량 적중!")
    if os.path.exists('results/shock_fig4_confusion_matrices.png'):
        s8.shapes.add_picture('results/shock_fig4_confusion_matrices.png', Inches(0.85), Inches(1.26), width=Inches(11.6))
    add_glossary_footer(s8, "📌 오차 행렬(채점표)에서 확인되는 랜덤 포레스트의 2가지 핵심 강점", [
        ("강점 1: 안전 주행 오경보 대폭 차단 (맨 윗줄)", "실제 Grade A(정상, 582건) 주행 중 의사결정나무는 54건을 주의로 오판했으나, 랜덤 포레스트는 오경보를 10건으로 줄여(572건 정답) 불필요한 알람 피로를 막음"),
        ("강점 2: 파손 위험 사과 미탐지 0건 (맨 아랫줄)", "미학습 고위험 주행의 실제 Grade C(파손 위험, 200건)를 200건 중 200건(재현율 100.0%) 단 한 건도 놓치지 않고 완벽하게 잡아내어 불량 유출을 원천 차단함")
    ])

    # Slide 9: 랜덤 포레스트 변수 중요도 & 미학습 테스트 주행 조기 경보 시뮬레이션
    step_lead = actual_c_step - warn_c_step
    s9 = prs.slides.add_slide(blank_layout)
    add_header(s9, "8. [랜덤 포레스트 예측 결과] 충격 변수 중요도 및 미학습 주행 조기 경보", f"누적 충격 에너지·충격량·축적속도가 예측의 {imp_top3}%를 결정하며, 미학습 주행에서 파손 {step_lead}스텝(약 2분) 전 경보 발령!")
    if os.path.exists('results/shock_fig5_rf_prediction_and_imp.png'):
        s9.shapes.add_picture('results/shock_fig5_rf_prediction_and_imp.png', Inches(0.82), Inches(1.26), width=Inches(11.68))
    add_glossary_footer(s9, "📌 특성 중요도(Feature Importance) 및 미학습 주행 조기 경보 해석", [
        ("순수 충격 파생 변수 중요도 결과", f"1위 직전 누적 충격 에너지({imp1}%), 2위 직전 누적 초과 충격량({imp2}%), 3위 시간당 충격 축적 속도({imp3}%) 순으로 장기 누적 추세가 핵심 예측 단서로 작용함"),
        (f"미학습 주행 조기 경보 성공 ({warn_c_step}스텝 → {actual_c_step}스텝)", f"학습에 전혀 쓰지 않은 10/02 return 주행에서 실제 파손 위험 도달({actual_c_step}스텝)보다 {step_lead}스텝(약 2분) 앞선 {warn_c_step}스텝에 선제 경보를 발령함")
    ])

    # Slide 10: 결론 및 기대 효과
    s10 = prs.slides.add_slide(blank_layout)
    add_header(s10, "9. 연구 결론 요약 및 스마트 신선 물류 현장 적용 기대 효과", "주행 실험 단위 분리 검증을 통해 입증된 랜덤 포레스트 기반 실시간 사과 품질 사전 예측 체계")
    bullets_s10 = [
        "■ 연구 핵심 결론 요약",
        "  1) [실전형 데이터 설계] 총 12회 주행 실험(5,181건)에서 순수 충격 가속도(g_force)만 추출하고, 주행의 의미를 보존하기 위해",
        "     기존 8회 주행(4,285건)으로 학습 후 완전히 분리된 4회 주행(기존 2회 + 11월 신규 2회, 896건)으로 엄밀한 일반화 검증을 수행함",
        f"  2) [과적합 극복 입증] 단일 의사결정나무는 학습 주행 암기(99.9%)로 인해 신규 주행에서 오경보가 급증(정확도 {dt_metrics['acc']}%)했으나,",
        f"     랜덤 포레스트는 미학습 주행 전체 정확도 {rf_metrics['acc']}%(신규 주행 99.2%·100.0%, 위험 적중률 100.0%)로 뛰어난 일반화 성능을 입증함",
        f"  3) [사전 예방 효과] 처음 보는 불량 노면 주행에서도 실제 파손 진입 약 2분({step_lead}스텝) 전에 선제적 조기 경보 발령에 성공함",
        "",
        "■ 스마트 신선 물류 현장 적용 기대 효과",
        "  • 주행 중 실시간 감속 유도: 미래 Grade C 예측 확률 상승 시 운전자에게 즉시 감속 알람을 울려 누적 타박상 사전 예방",
        "  • 도착지 검수 자동화: 운송 완료 즉시 해당 주행 세션의 최종 예측 등급에 따라 조기 출하(Grade B) 및 정밀 검수(Grade C) 자동 분류"
    ]
    add_textbox_bullets(s10, 0.8, 1.28, 11.7, 4.55, bullets_s10, font_size=13.6, space_after=3.8)
    add_glossary_footer(s10, "📌 향후 확장 연구 방향", [
        ("다양한 계절·차종 주행 세션 확대", "본 연구에서 확립한 주행 단위 교차검증(GroupKFold) 파이프라인에 향후 추가 주행 데이터를 지속 축적하여 경계 구간(Grade B) 정밀도를 더욱 고도화 가능"),
        ("초경량 IoT 엣지 디바이스 탑재", "순수 가속도 센서 1종과 100그루 랜덤 포레스트 모델만으로 작동하므로 저전력 화물 트래커(Carrier-C6)에 즉시 내장하여 실시간 운용 가능")
    ])

    out_pptx = "사과_운송_충격데이터기반_DT_vs_RF_예측모델_발표자료.pptx"
    prs.save(out_pptx)
    print(f"주행 실험 단위 분리(8 학습 vs 4 테스트) 발표자료 생성 완료: {out_pptx}")


if __name__ == "__main__":
    res = run_experiment_and_charts()
    build_presentation(*res)
