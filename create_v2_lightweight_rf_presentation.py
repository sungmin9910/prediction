import glob
import os
import warnings
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from matplotlib.patches import Patch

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
from pptx.enum.text import PP_ALIGN

warnings.filterwarnings('ignore')

# 한글 폰트 설정 (Windows Malgun Gothic)
plt.rcParams['font.family'] = 'Malgun Gothic'
plt.rcParams['axes.unicode_minus'] = False

OUT_DIR = os.path.join('results', 'v2')
os.makedirs(OUT_DIR, exist_ok=True)

NEW_TEST_FILES = [
    'truck02_주행_2026-11-15_18시21분.csv',
    'truck02_주행_2026-11-16_07시22분.csv'
]
HELDOUT_OLD_FILES = [
    'run_20261002_103710_return.csv',
    '주행_2026-10-11_09시38분.csv'
]
TEST_FILES = HELDOUT_OLD_FILES + NEW_TEST_FILES

CORE_FEATURES = ['prev_cum_g_lag5', 'prev_cum_e_lag5', 'shock_rate']
ALL_FEATURES = [
    'prev_cum_g_lag5',
    'prev_cum_e_lag5',
    'shock_rate',
    'recent_excess_10',
    'g_roll_mean5',
    'g_roll_std5'
]


def load_raw_data():
    csv_files = sorted(glob.glob('*.csv'))
    dfs = []
    for f in csv_files:
        df_temp = pd.read_csv(f, encoding='utf-8-sig')
        df_temp['source_file'] = os.path.basename(f)
        dfs.append(df_temp[['run_id', 'timestamp', 'g_force', 'source_file']])

    df = pd.concat(dfs, ignore_index=True)
    df['timestamp'] = pd.to_datetime(df['timestamp'])
    df = df.sort_values(['source_file', 'timestamp']).reset_index(drop=True)
    df['split_role'] = np.where(
        df['source_file'].isin(NEW_TEST_FILES), 'Test (신규 추가 2개)',
        np.where(df['source_file'].isin(HELDOUT_OLD_FILES), 'Test (기존 분리 2개)', 'Train (기존 학습 8개)')
    )
    return df


def build_features_and_labels(raw_df, g_base=1.15, w_c=0.70, w_e=0.30, scale=1.0, horizon=10):
    df = raw_df.copy()
    df['excess_g'] = np.maximum(0.0, df['g_force'] - g_base)
    df['shock_energy'] = df['excess_g'] ** 2
    df['cum_excess_g'] = df.groupby('source_file')['excess_g'].cumsum()
    df['cum_shock_energy'] = df.groupby('source_file')['shock_energy'].cumsum()
    df['elapsed_steps'] = df.groupby('source_file').cumcount() + 1

    raw_damage = (
        w_c * (df['cum_excess_g'] / 80.0) +
        w_e * (df['cum_shock_energy'] / 100.0)
    ) * 100.0
    df['shock_damage_idx'] = np.clip(raw_damage, 0, 100)

    # [확정 v2] 1등급 = 1기준 (통합 손상 지수 D_t 단일 지표로만 A/B/C 판정!)
    # 기존 OR(g_force >= 1.8) 혼합으로 발생하던 B->A 역행 모순(37건)을 0건으로 완전 해소하고,
    # 단발성 1.8G 충격은 현장 경보장치의 독립 Peak Alert로 분리 운용함.
    d_b = 25.0 * scale
    d_c = 60.0 * scale
    df['apple_state'] = np.where(
        df['shock_damage_idx'] >= d_c, 2,
        np.where(df['shock_damage_idx'] >= d_b, 1, 0)
    )

    df['future_state'] = df.groupby('source_file')['apple_state'].shift(-horizon).fillna(df['apple_state']).astype(int)
    df['prev_cum_g_lag5'] = df.groupby('source_file')['cum_excess_g'].shift(5).fillna(0)
    df['prev_cum_e_lag5'] = df.groupby('source_file')['cum_shock_energy'].shift(5).fillna(0)
    df['shock_rate'] = df['prev_cum_g_lag5'] / np.maximum(1, df['elapsed_steps'] - 5)
    df['recent_excess_10'] = df.groupby('source_file')['excess_g'].transform(lambda x: x.rolling(10, min_periods=1).sum())
    df['g_roll_mean5'] = df.groupby('source_file')['g_force'].transform(lambda x: x.rolling(5, min_periods=1).mean())
    df['g_roll_std5'] = df.groupby('source_file')['g_force'].transform(lambda x: x.rolling(5, min_periods=1).std()).fillna(0)
    return df


def fit_eval_rf(df, features, n_jobs=-1):
    train_df = df[~df['source_file'].isin(TEST_FILES)].copy()
    test_df = df[df['source_file'].isin(TEST_FILES)].copy()
    X_train, y_train = train_df[features], train_df['future_state']
    X_test, y_test = test_df[features], test_df['future_state']

    param_grid = {
        'n_estimators': [100, 200],
        'max_depth': [4, 6, 8],
        'min_samples_leaf': [2, 5]
    }
    gkf = GroupKFold(n_splits=4)
    gs = GridSearchCV(
        RandomForestClassifier(random_state=42, n_jobs=1),
        param_grid, cv=gkf, scoring='f1_macro', n_jobs=n_jobs
    )
    gs.fit(X_train, y_train, groups=train_df['source_file'])
    rf = gs.best_estimator_

    train_acc = accuracy_score(y_train, rf.predict(X_train)) * 100
    pred = rf.predict(X_test)
    prob = rf.predict_proba(X_test)
    cm = confusion_matrix(y_test, pred, labels=[0, 1, 2])
    fa_a = int(cm[0, 1] + cm[0, 2])
    b_rec = (cm[1, 1] / cm[1].sum() * 100) if cm[1].sum() > 0 else 0.0
    c_rec = (cm[2, 2] / cm[2].sum() * 100) if cm[2].sum() > 0 else 0.0

    sim_df = test_df[test_df['source_file'] == 'run_20261002_103710_return.csv'].copy()
    if 2 in rf.classes_:
        idx_c = list(rf.classes_).index(2)
        sim_df['rf_prob_c'] = rf.predict_proba(sim_df[features])[:, idx_c] * 100
    else:
        sim_df['rf_prob_c'] = 0.0
    c_rows = sim_df.loc[sim_df['apple_state'] == 2, 'elapsed_steps']
    w_rows = sim_df.loc[sim_df['rf_prob_c'] >= 50, 'elapsed_steps']
    actual_c_step = int(c_rows.iloc[0]) if len(c_rows) > 0 else None
    warn_c_step = int(w_rows.iloc[0]) if len(w_rows) > 0 else None
    lead_steps = (actual_c_step - warn_c_step) if (actual_c_step is not None and warn_c_step is not None) else None

    try:
        auc = round(roc_auc_score(y_test, prob, multi_class='ovr', average='macro') * 100, 2)
    except Exception:
        auc = 0.0

    return {
        'model': rf,
        'best_params': gs.best_params_,
        'cv_f1': round(gs.best_score_ * 100, 2),
        'train_acc': round(train_acc, 2),
        'acc': round(accuracy_score(y_test, pred) * 100, 2),
        'prec': round(precision_score(y_test, pred, average='macro') * 100, 2),
        'rec': round(recall_score(y_test, pred, average='macro') * 100, 2),
        'f1': round(f1_score(y_test, pred, average='macro') * 100, 2),
        'auc': auc,
        'errors': int((y_test != pred).sum()),
        'false_alarms_a': fa_a,
        'b_rec': round(b_rec, 2),
        'c_rec': round(c_rec, 2),
        'cm': cm,
        'actual_c_step': actual_c_step,
        'warn_c_step': warn_c_step,
        'lead_steps': lead_steps,
        'pred': pred,
        'prob': prob
    }


def run_experiments_and_charts():
    raw_df = load_raw_data()
    df = build_features_and_labels(raw_df)

    # 기존 혼합 기준(v1) vs 단일 D_t 기준(v2) 역행 모순(B->A) 검증
    old_mixed = np.where(
        (df['shock_damage_idx'] >= 60) | (df['cum_excess_g'] >= 65), 2,
        np.where((df['shock_damage_idx'] >= 25) | (df['cum_excess_g'] >= 25) | (df['g_force'] >= 1.8), 1, 0)
    )
    prev_old = pd.Series(old_mixed).groupby(df['source_file']).shift(1)
    prev_new = df['apple_state'].groupby(df['source_file']).shift(1)
    bounce_old = int(((prev_old == 1) & (old_mixed == 0)).sum())
    bounce_new = int(((prev_new == 1) & (df['apple_state'] == 0)).sum())
    c_early_by_e = int(((df['shock_damage_idx'] >= 60) & (df['cum_excess_g'] < 65)).sum())
    peak_events_total = int((df['g_force'] >= 1.8).sum())
    state_counts = df['apple_state'].value_counts().sort_index().to_dict()
    base_states = df['apple_state'].values

    train_df = df[~df['source_file'].isin(TEST_FILES)].copy()
    test_df = df[df['source_file'].isin(TEST_FILES)].copy()
    y_test = test_df['future_state']
    test_counts = y_test.value_counts().sort_index().to_dict()

    print(f"[검증] 총 {len(df):,}건 (학습 {len(train_df):,}건 / 테스트 {len(test_df):,}건)")
    print(f"[검증] 단일 D_t 등급 분포: A={state_counts[0]}, B={state_counts[1]}, C={state_counts[2]}")
    print(f"[검증] B->A 역행 모순: 기존 혼합 기준={bounce_old}건 -> 단일 D_t 기준={bounce_new}건 (완전 해소!), E_t 조기포착={c_early_by_e}건, 1.8G 이상 Peak={peak_events_total}건")

    # 1. 최종 B안(핵심 3변수) DT vs RF
    dt3 = DecisionTreeClassifier(random_state=42)
    dt3.fit(train_df[CORE_FEATURES], train_df['future_state'])
    dt3_pred = dt3.predict(test_df[CORE_FEATURES])
    dt3_prob = dt3.predict_proba(test_df[CORE_FEATURES])
    cm_dt3 = confusion_matrix(y_test, dt3_pred, labels=[0, 1, 2])
    dt3_metrics = {
        'train_acc': round(accuracy_score(train_df['future_state'], dt3.predict(train_df[CORE_FEATURES])) * 100, 2),
        'acc': round(accuracy_score(y_test, dt3_pred) * 100, 2),
        'prec': round(precision_score(y_test, dt3_pred, average='macro') * 100, 2),
        'rec': round(recall_score(y_test, dt3_pred, average='macro') * 100, 2),
        'f1': round(f1_score(y_test, dt3_pred, average='macro') * 100, 2),
        'auc': round(roc_auc_score(y_test, dt3_prob, multi_class='ovr', average='macro') * 100, 2),
        'errors': int((y_test != dt3_pred).sum()),
        'false_alarms_a': int(cm_dt3[0, 1] + cm_dt3[0, 2]),
        'cm': cm_dt3
    }

    rf3_metrics = fit_eval_rf(df, CORE_FEATURES)
    rf3 = rf3_metrics['model']

    # 참고 비교용 6변수 DT/RF
    dt6 = DecisionTreeClassifier(random_state=42).fit(train_df[ALL_FEATURES], train_df['future_state'])
    dt6_pred = dt6.predict(test_df[ALL_FEATURES])
    cm_dt6 = confusion_matrix(y_test, dt6_pred, labels=[0, 1, 2])
    dt6_fa = int(cm_dt6[0, 1] + cm_dt6[0, 2])
    dt6_acc = round(accuracy_score(y_test, dt6_pred) * 100, 2)

    rf6_metrics = fit_eval_rf(df, ALL_FEATURES)

    print(f"DT(6): Acc={dt6_acc}%, FA={dt6_fa} | DT(3): Acc={dt3_metrics['acc']}%, F1={dt3_metrics['f1']}%, AUC={dt3_metrics['auc']}%, FA={dt3_metrics['false_alarms_a']}, Err={dt3_metrics['errors']}")
    print(f"RF(6): Acc={rf6_metrics['acc']}%, CV_F1={rf6_metrics['cv_f1']}%, F1={rf6_metrics['f1']}%, AUC={rf6_metrics['auc']}%, FA={rf6_metrics['false_alarms_a']}, Err={rf6_metrics['errors']}")
    print(f"RF(3): Acc={rf3_metrics['acc']}%, CV_F1={rf3_metrics['cv_f1']}%, F1={rf3_metrics['f1']}%, AUC={rf3_metrics['auc']}%, FA={rf3_metrics['false_alarms_a']}, C_Rec={rf3_metrics['c_rec']}%, Err={rf3_metrics['errors']}, Lead={rf3_metrics['lead_steps']}, Best={rf3_metrics['best_params']}")

    # 테스트 4개 주행별 개별 정확도 (3변수 DT vs RF)
    trip_display_map = {
        'run_20261002_103710_return.csv': '기존 테스트 1\n(10/02 고위험, 478건)',
        '주행_2026-10-11_09시38분.csv': '기존 테스트 2\n(10/11 주의, 182건)',
        'truck02_주행_2026-11-15_18시21분.csv': '신규 추가 1\n(11/15 안전, 124건)',
        'truck02_주행_2026-11-16_07시22분.csv': '신규 추가 2\n(11/16 안전, 112건)'
    }
    per_trip_acc = []
    for tf_name in TEST_FILES:
        sub = test_df[test_df['source_file'] == tf_name]
        d_acc = round(accuracy_score(sub['future_state'], dt3.predict(sub[CORE_FEATURES])) * 100, 2)
        r_acc = round(accuracy_score(sub['future_state'], rf3.predict(sub[CORE_FEATURES])) * 100, 2)
        per_trip_acc.append((trip_display_map[tf_name], d_acc, r_acc))
        print(f"  [{tf_name}] DT(3)={d_acc:.2f}% vs RF(3)={r_acc:.2f}%")

    # 2. 민감도 테스트 (단일 D_t 기준 + 경량 3변수 RF)
    print("\n[민감도 테스트 실행 중 (단일 D_t 기준 + 경량 3변수 RF)]")
    w_list = [(1.0, 0.0), (0.8, 0.2), (0.7, 0.3), (0.6, 0.4), (0.5, 0.5), (0.0, 1.0)]
    sens_weight = []
    for wc, we in w_list:
        d_tmp = build_features_and_labels(raw_df, w_c=wc, w_e=we)
        diff_pct = round((d_tmp['apple_state'].values != base_states).mean() * 100, 2)
        m = fit_eval_rf(d_tmp, CORE_FEATURES)
        sens_weight.append({
            'label': f"{int(wc*100)}:{int(we*100)}",
            'diff': diff_pct, 'acc': m['acc'], 'f1': m['f1'],
            'fa': m['false_alarms_a'], 'c_rec': m['c_rec'], 'lead': m['lead_steps']
        })
        print(f"  Weight {int(wc*100)}:{int(we*100)} -> diff={diff_pct}%, acc={m['acc']}%, f1={m['f1']}%, c_rec={m['c_rec']}%, fa={m['false_alarms_a']}, lead={m['lead_steps']}")

    gb_list = [1.05, 1.10, 1.15, 1.20, 1.25, 1.30]
    sens_gbase = []
    for gb in gb_list:
        d_tmp = build_features_and_labels(raw_df, g_base=gb)
        diff_pct = round((d_tmp['apple_state'].values != base_states).mean() * 100, 2)
        m = fit_eval_rf(d_tmp, CORE_FEATURES)
        sens_gbase.append({
            'label': f"{gb:.2f}G", 'diff': diff_pct, 'acc': m['acc'],
            'f1': m['f1'], 'fa': m['false_alarms_a'], 'c_rec': m['c_rec'], 'lead': m['lead_steps']
        })
        print(f"  g_base {gb:.2f}G -> diff={diff_pct}%, acc={m['acc']}%, f1={m['f1']}%, c_rec={m['c_rec']}%, lead={m['lead_steps']}")

    sc_list = [0.8, 0.9, 1.0, 1.1, 1.2]
    sens_scale = []
    for sc in sc_list:
        d_tmp = build_features_and_labels(raw_df, scale=sc)
        m = fit_eval_rf(d_tmp, CORE_FEATURES)
        sens_scale.append({
            'label': f"{int(sc*100)}%", 'acc': m['acc'], 'f1': m['f1'],
            'fa': m['false_alarms_a'], 'c_rec': m['c_rec'], 'lead': m['lead_steps']
        })
        print(f"  Scale {int(sc*100)}% -> acc={m['acc']}%, f1={m['f1']}%, fa={m['false_alarms_a']}, c_rec={m['c_rec']}%, lead={m['lead_steps']}")

    # 3. 단순 규칙(Rule) vs RF & 입력 변수 개수별 Ablation 검증
    print("\n[단순 규칙 비교 및 Ablation 검증 실행 중]")
    df['apple_state_lag5'] = df.groupby('source_file')['apple_state'].shift(5).fillna(0).astype(int)
    te_r = df[df['source_file'].isin(TEST_FILES)].copy()
    ret_mask = (te_r['source_file'] == 'run_20261002_103710_return.csv').values
    ret_df = te_r[ret_mask]
    c_step_base = int(ret_df.loc[ret_df['apple_state'] == 2, 'elapsed_steps'].iloc[0])

    def eval_rule(name, pred_arr):
        cm = confusion_matrix(te_r['future_state'], pred_arr, labels=[0, 1, 2])
        acc = round(accuracy_score(te_r['future_state'], pred_arr) * 100, 2)
        f1 = round(f1_score(te_r['future_state'], pred_arr, average='macro') * 100, 2)
        fa = int(cm[0, 1] + cm[0, 2])
        c_rec = round(cm[2, 2] / cm[2].sum() * 100, 2)
        ret_p = np.asarray(pred_arr)[ret_mask]
        idx_w = np.where(ret_p == 2)[0]
        lead = int(c_step_base - ret_df['elapsed_steps'].iloc[idx_w[0]]) if len(idx_w) > 0 else -99
        return {'name': name, 'acc': acc, 'f1': f1, 'fa': fa, 'c_rec': c_rec, 'lead': lead}

    c_extrap = te_r['prev_cum_g_lag5'] + 15.0 * te_r['shock_rate']
    rule_results = [
        eval_rule('단순규칙①\n현재등급 유지\n(t→t+10)', te_r['apple_state'].values),
        eval_rule('단순규칙②\n5스텝전 유지\n(t-5→t+10)', te_r['apple_state_lag5'].values),
        eval_rule('단순규칙③\n선형 외삽\n(C+15·rate)', np.where(c_extrap >= 65, 2, np.where(c_extrap >= 25, 1, 0))),
        {
            'name': '★경량 RF\n(핵심 3변수\nC+E+rate)',
            'acc': rf3_metrics['acc'], 'f1': rf3_metrics['f1'],
            'fa': rf3_metrics['false_alarms_a'], 'c_rec': rf3_metrics['c_rec'],
            'lead': rf3_metrics['lead_steps']
        }
    ]
    for rr in rule_results:
        print(" ", rr['name'].replace('\n', ' '), "->", {k: v for k, v in rr.items() if k != 'name'})

    ablation_specs = [
        ('1개\n(충격량 C)', ['prev_cum_g_lag5']),
        ('1개\n(에너지 E)', ['prev_cum_e_lag5']),
        ('2개\n(C + E)', ['prev_cum_g_lag5', 'prev_cum_e_lag5']),
        ('★3개 채택\n(C+E+속도)', CORE_FEATURES),
        ('6개 전체\n(+단기3종)', ALL_FEATURES),
    ]
    ablation_results = []
    for lbl, f_sub in ablation_specs:
        m = rf3_metrics if f_sub == CORE_FEATURES else (rf6_metrics if f_sub == ALL_FEATURES else fit_eval_rf(df, f_sub))
        ablation_results.append({
            'label': lbl, 'cv_f1': m['cv_f1'], 'acc': m['acc'], 'f1': m['f1'],
            'auc': m['auc'], 'fa': m['false_alarms_a'], 'b_rec': m['b_rec'], 'c_rec': m['c_rec'],
            'err': m['errors'], 'lead': m['lead_steps']
        })
        print("  Ablation", lbl.replace('\n', ' '), "->", ablation_results[-1])

    feat_imp = pd.Series(rf3.feature_importances_, index=CORE_FEATURES).sort_values(ascending=False)
    print("RF(3) Feature Importances:", {k: round(float(v) * 100, 1) for k, v in feat_imp.items()})

    # ---------------- 차트 7종 생성 (results/v2/) ----------------
    session_summary = df.groupby('source_file').agg(
        role=('split_role', 'first'),
        count=('g_force', 'count'),
        max_g=('g_force', 'max'),
        peak_cnt=('g_force', lambda x: int((x >= 1.8).sum())),
        final_cum_g=('cum_excess_g', 'max'),
        final_damage=('shock_damage_idx', 'max')
    )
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
    ordered_files = list(short_names.keys())
    s_ord = session_summary.loc[ordered_files]

    # [v2 Fig 1] 12개 주행 실험 분할 및 최종 손상 지수
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.8), dpi=150)
    s_labels = [short_names[k] for k in ordered_files]
    counts = s_ord['count'].values
    damages = s_ord['final_damage'].values
    roles = s_ord['role'].values
    y_pos = np.arange(len(s_labels))

    role_colors = ['#3498DB' if 'Train' in r else ('#E67E22' if '기존' in r else '#8E44AD') for r in roles]
    bars1 = axes[0].barh(y_pos[::-1], counts[::-1], color=role_colors[::-1], edgecolor='#1B2A4A', height=0.68)
    axes[0].set_yticks(y_pos[::-1])
    axes[0].set_yticklabels(s_labels[::-1], fontsize=8.8, fontweight='bold')
    axes[0].set_title('[12개 주행 실험 분할] 학습 8개(파랑) vs 테스트 4개(주황·보라)', fontsize=11.0, fontweight='bold', pad=10)
    axes[0].set_xlabel('실험별 수집 건수 (총 5,181건 = 학습 4,285건 + 테스트 896건)', fontsize=9.6)
    axes[0].set_xlim(0, 1780)
    axes[0].axhline(7.5, color='#2C3E50', linestyle='--', linewidth=1.3, alpha=0.7)
    axes[0].grid(axis='x', alpha=0.3)
    for b in bars1:
        w = b.get_width()
        axes[0].text(w + 22, b.get_y() + b.get_height() / 2, f"{int(w):,}건", va='center', fontsize=8.5, fontweight='bold', color='#1B2A4A')
    legend_handles = [
        Patch(facecolor='#3498DB', edgecolor='#1B2A4A', label='학습 데이터 (기존 8개 주행, 4,285건)'),
        Patch(facecolor='#E67E22', edgecolor='#1B2A4A', label='테스트 데이터 (기존 분리 2개, 660건)'),
        Patch(facecolor='#8E44AD', edgecolor='#1B2A4A', label='테스트 데이터 (11월 신규 추가 2개, 236건)')
    ]
    axes[0].legend(handles=legend_handles, loc='center right', bbox_to_anchor=(0.99, 0.56), fontsize=8.2, frameon=True, facecolor='white', framealpha=0.95)

    bar_colors_d = ['#E74C3C' if d >= 60 else ('#F39C12' if d >= 25 else '#27AE60') for d in damages]
    bars2 = axes[1].barh(y_pos[::-1], damages[::-1], color=bar_colors_d[::-1], edgecolor='#2C3E50', height=0.68)
    axes[1].axvline(25, color='#F39C12', linestyle=':', linewidth=1.5, label='Grade B 주의 기준 (D_t = 25점)')
    axes[1].axvline(60, color='#C0392B', linestyle='--', linewidth=1.5, label='Grade C 위험 기준 (D_t = 60점)')
    axes[1].axhline(7.5, color='#2C3E50', linestyle='--', linewidth=1.3, alpha=0.7)
    axes[1].set_yticks(y_pos[::-1])
    axes[1].set_yticklabels(['' for _ in s_labels[::-1]])
    axes[1].set_title('[손상 지수 분석] 12개 주행 실험별 최종 충격 손상 지수 D_t (점)', fontsize=11.0, fontweight='bold', pad=10)
    axes[1].set_xlabel('최종 충격 손상 지수 D_t (0~100점) — 테스트 4개에 A·B·C 모두 포함!', fontsize=9.6)
    axes[1].set_xlim(0, 118)
    axes[1].legend(loc='center right', fontsize=8.4, frameon=True, facecolor='white')
    axes[1].grid(axis='x', alpha=0.3)
    for b in bars2:
        w = b.get_width()
        axes[1].text(w + 1.5, b.get_y() + b.get_height() / 2, f"{w:.1f}점", va='center', fontsize=8.5, fontweight='bold', color='#1B2A4A')
    plt.tight_layout()
    plt.savefig(os.path.join(OUT_DIR, 'v2_fig1_sessions.png'))
    plt.close()

    # [v2 Fig 2] 민감도 테스트 2패널 (가중치 비율 vs 기저 임계치)
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.65), dpi=150)

    w_labels = [x['label'] for x in sens_weight]
    w_acc = [x['acc'] for x in sens_weight]
    w_crec = [x['c_rec'] for x in sens_weight]
    w_lead = [x['lead'] for x in sens_weight]
    xw = np.arange(len(w_labels))

    ax1 = axes[0]
    ax1_r = ax1.twinx()
    ax1.axvspan(0.6, 4.4, color='#27AE60', alpha=0.09, label='강건 안정 구간 (변동 ≤1.1%, C 100%)')
    ax1.axvspan(-0.4, 0.4, color='#E74C3C', alpha=0.10, label='E_t 제외 시 조기경보 실패')
    ax1.plot(xw, w_acc, marker='o', linewidth=2.3, color='#1F618D', label='RF 테스트 정확도 (%)')
    ax1.plot(xw, w_crec, marker='s', linewidth=2.3, color='#27AE60', label='Grade C 위험 재현율 (%)')
    ax1_r.bar(xw, w_lead, width=0.36, alpha=0.32, color='#E67E22', edgecolor='#B9770E', label='조기 경보 선행 스텝 (우축)')
    for i, (ac, ld) in enumerate(zip(w_acc, w_lead)):
        ax1.text(i, ac - 2.3, f"{ac:.1f}%", ha='center', fontsize=8.0, fontweight='bold', color='#1B4F72')
        ax1_r.text(i, ld + 1.4 if ld >= 0 else 2.2, f"{ld:+d}스텝", ha='center', fontsize=8.0, fontweight='bold', color='#A04000' if ld >= 0 else '#C0392B')
    ax1.set_xticks(xw)
    ax1.set_xticklabels([lbl + ('\n(현재)' if lbl == '70:30' else '') for lbl in w_labels], fontsize=8.8, fontweight='bold')
    ax1.set_ylim(84, 111)
    ax1_r.set_ylim(-6, 56)
    ax1_r.axhline(0, color='#C0392B', linestyle=':', linewidth=1.1)
    ax1.set_title('[민감도 ①] 가중치 비율(C_t : E_t) 변화에 따른 성능·선행경보', fontsize=10.8, fontweight='bold', pad=10)
    ax1.set_xlabel('누적 충격량(C_t) : 제곱 에너지(E_t) 가중치 비율', fontsize=9.6)
    ax1.set_ylabel('정확도 / 재현율 (%)', fontsize=9.6)
    ax1_r.set_ylabel('조기 경보 선행 시간 (스텝)', fontsize=9.6, color='#A04000')
    ax1.grid(axis='y', alpha=0.28)
    h1, lb1 = ax1.get_legend_handles_labels()
    h2, lb2 = ax1_r.get_legend_handles_labels()
    ax1.legend(h1 + h2, lb1 + lb2, loc='upper center', ncol=2, fontsize=7.3, frameon=True, facecolor='white', framealpha=0.95)

    g_labels = [x['label'] for x in sens_gbase]
    g_acc = [x['acc'] for x in sens_gbase]
    g_f1 = [x['f1'] for x in sens_gbase]
    g_crec = [x['c_rec'] for x in sens_gbase]
    xg = np.arange(len(g_labels))

    ax2 = axes[1]
    ax2.axvspan(0.65, 2.35, color='#27AE60', alpha=0.10, label='최적 기저 구간 (1.10~1.15G)')
    ax2.plot(xg, g_acc, marker='o', linewidth=2.4, color='#1F618D', label='RF 테스트 정확도 (%)')
    ax2.plot(xg, g_f1, marker='^', linewidth=2.2, linestyle='--', color='#8E44AD', label='RF Macro F1 (%)')
    ax2.plot(xg, g_crec, marker='s', linewidth=2.0, color='#27AE60', label='Grade C 재현율 (%)')
    for i, (ac, f1v) in enumerate(zip(g_acc, g_f1)):
        ax2.text(i, ac + 1.5, f"{ac:.1f}%", ha='center', fontsize=8.0, fontweight='bold', color='#1B4F72')
        ax2.text(i, f1v - 4.2, f"{f1v:.1f}%", ha='center', fontsize=7.8, fontweight='bold', color='#6C3483')
    ax2.annotate('1.05G: 노이즈 과다누적\n(선행경보 실패)', xy=(0, g_crec[0]), xytext=(0.15, 62),
                 arrowprops=dict(arrowstyle='->', color='#C0392B', lw=1.2), fontsize=8.0, fontweight='bold', color='#C0392B',
                 bbox=dict(boxstyle='round,pad=0.25', facecolor='white', edgecolor='#C0392B'))
    ax2.annotate('1.25G 이상:\n유효충격 손실로 급락', xy=(4, g_f1[4]), xytext=(2.75, 52),
                 arrowprops=dict(arrowstyle='->', color='#C0392B', lw=1.2), fontsize=8.0, fontweight='bold', color='#C0392B',
                 bbox=dict(boxstyle='round,pad=0.25', facecolor='white', edgecolor='#C0392B'))
    ax2.set_xticks(xg)
    ax2.set_xticklabels([lbl + ('\n(현재)' if lbl == '1.15G' else '') for lbl in g_labels], fontsize=8.8, fontweight='bold')
    ax2.set_ylim(34, 108)
    ax2.set_title('[민감도 ②] 기저 진동 임계치(g_base) 변화에 따른 모델 안정성', fontsize=10.8, fontweight='bold', pad=10)
    ax2.set_xlabel('기저 진동 제거 기준 임계치 (g_base)', fontsize=9.6)
    ax2.set_ylabel('성능 지표 (%)', fontsize=9.6)
    ax2.grid(True, alpha=0.28)
    ax2.legend(loc='lower left', fontsize=8.0, frameon=True, facecolor='white', framealpha=0.95)

    plt.tight_layout()
    plt.savefig(os.path.join(OUT_DIR, 'v2_fig2_sensitivity.png'))
    plt.close()

    # [v2 Fig 3] 주행별 손상 지수 추이 (실측 최종 D_t 자동 반영)
    plt.figure(figsize=(11.0, 4.7), dpi=150)
    def d_max(fn):
        return float(session_summary.loc[fn, 'final_damage'])
    plot_specs = [
        ('truck02_주행_2026-10-16_21시13분.csv', f"[학습] truck02 10/16 (484건 → D_t {d_max('truck02_주행_2026-10-16_21시13분.csv'):.1f}점)", '#E74C3C', '-', 2.0),
        ('run_20261002_080002_departure.csv', f"[학습] departure 10/02 (1,356건 → D_t {d_max('run_20261002_080002_departure.csv'):.1f}점)", '#BDC3C7', '-', 1.8),
        ('truck04_주행_2026-10-20_15시27분.csv', f"[학습] truck04 10/20 (1,518건 최장거리 → D_t {d_max('truck04_주행_2026-10-20_15시27분.csv'):.1f}점)", '#2ECC71', '-', 2.0),
        ('run_20261002_103710_return.csv', f"★[테스트1-기존] return 10/02 (478건 → D_t {d_max('run_20261002_103710_return.csv'):.1f}점, 위험)", '#8E44AD', '--', 2.8),
        ('주행_2026-10-11_09시38분.csv', f"★[테스트2-기존] 주행 10/11 (182건 → D_t {d_max('주행_2026-10-11_09시38분.csv'):.1f}점, 주의)", '#D35400', '--', 2.8),
        ('truck02_주행_2026-11-15_18시21분.csv', f"★[테스트3-신규] truck02 11/15 (124건 → D_t {d_max('truck02_주행_2026-11-15_18시21분.csv'):.1f}점, 안전)", '#1F618D', '--', 2.8),
        ('truck02_주행_2026-11-16_07시22분.csv', f"★[테스트4-신규] truck02 11/16 (112건 → D_t {d_max('truck02_주행_2026-11-16_07시22분.csv'):.1f}점, 안전)", '#117A65', ':', 2.8),
    ]
    for fname, lbl, col, ls, lw in plot_specs:
        sub = df[df['source_file'] == fname]
        plt.plot(sub['elapsed_steps'], sub['shock_damage_idx'], linestyle=ls, linewidth=lw, color=col, label=lbl)

    plt.axhline(60, color='#C0392B', linestyle='--', linewidth=1.4, alpha=0.75)
    plt.axhline(25, color='#D68910', linestyle=':', linewidth=1.4, alpha=0.75)
    plt.fill_between([0, 1550], 60, 108, color='#E74C3C', alpha=0.06)
    plt.fill_between([0, 1550], 25, 60, color='#F39C12', alpha=0.06)
    plt.fill_between([0, 1550], 0, 25, color='#2ECC71', alpha=0.06)
    plt.title('학습 주행(실선) vs 미학습 테스트 주행 4개(굵은 점선 ★)의 충격 손상 지수(D_t) 추이', fontsize=11.8, fontweight='bold', pad=10)
    plt.xlabel('주행 경과 스텝 (약 5초 간격 측정 — 단조 누적 D_t 단일 지표로 B→A 역행 0건!)', fontsize=10.0)
    plt.ylabel('충격 손상 지수 D_t (0~100점)', fontsize=10.3)
    plt.xlim(0, 1550)
    plt.ylim(-3, 108)
    plt.legend(loc='center right', bbox_to_anchor=(0.99, 0.44), fontsize=8.3, frameon=True, facecolor='white', framealpha=0.95)
    plt.grid(True, alpha=0.28)
    plt.tight_layout()
    plt.savefig(os.path.join(OUT_DIR, 'v2_fig3_timeseries.png'))
    plt.close()

    # [v2 Fig 4] 단순 규칙 vs RF & 입력 변수 개수별 Ablation 검증
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.65), dpi=150)

    r_names = [r['name'] for r in rule_results]
    r_acc = [r['acc'] for r in rule_results]
    r_crec = [r['c_rec'] for r in rule_results]
    r_lead = [r['lead'] for r in rule_results]
    xr = np.arange(len(r_names))
    w = 0.34
    b_r1 = axes[0].bar(xr - w / 2, r_acc, w, color='#5DADE2', edgecolor='#1B4F72', label='테스트 정확도 (%)')
    b_r2 = axes[0].bar(xr + w / 2, r_crec, w, color=['#95A5A6', '#95A5A6', '#95A5A6', '#27AE60'], edgecolor='#145A32', label='Grade C 위험 재현율 (%)')
    axes[0].axvspan(2.52, 3.48, color='#27AE60', alpha=0.10)
    for i, (b1, b2, ld) in enumerate(zip(b_r1, b_r2, r_lead)):
        axes[0].text(b1.get_x() + b1.get_width() / 2, b1.get_height() + 1.0, f"{b1.get_height():.1f}%", ha='center', fontsize=8.0, fontweight='bold', color='#1B4F72')
        axes[0].text(b2.get_x() + b2.get_width() / 2, b2.get_height() + 1.0, f"{b2.get_height():.1f}%", ha='center', fontsize=8.0, fontweight='bold', color='#145A32' if i == 3 else '#4D5656')
        lead_txt = f"선행 +{ld}스텝\n(약 2분 전!)" if ld > 0 else (f"선행 {ld}스텝\n(예방 불가)" if ld == 0 else f"선행 {ld}스텝\n(사후 지연)")
        box_col = '#145A32' if ld > 0 else '#C0392B'
        bg_col = '#EAFAF1' if ld > 0 else '#FDEDEC'
        axes[0].text(i, 48, lead_txt, ha='center', va='center', fontsize=8.0, fontweight='bold', color=box_col,
                     bbox=dict(boxstyle='round,pad=0.25', facecolor=bg_col, edgecolor=box_col, lw=1.1))
    axes[0].set_xticks(xr)
    axes[0].set_xticklabels(r_names, fontsize=8.5, fontweight='bold')
    axes[0].set_ylim(35, 110)
    axes[0].set_title('[관계 검증] 단순 충격량 규칙 vs 경량 RF 선제 예측 비교', fontsize=10.8, fontweight='bold', pad=10)
    axes[0].set_ylabel('정확도 / 위험 재현율 (%)', fontsize=9.6)
    axes[0].legend(loc='lower left', fontsize=8.2, frameon=True, facecolor='white')
    axes[0].grid(axis='y', alpha=0.28)

    ab_labels = [a['label'] for a in ablation_results]
    ab_cv = [a['cv_f1'] for a in ablation_results]
    ab_acc = [a['acc'] for a in ablation_results]
    ab_crec = [a['c_rec'] for a in ablation_results]
    ab_fa = [a['fa'] for a in ablation_results]
    xa = np.arange(len(ab_labels))

    ax_ab = axes[1]
    ax_ab_r = ax_ab.twinx()
    ax_ab.axvspan(2.55, 3.45, color='#27AE60', alpha=0.12)
    ax_ab.plot(xa, ab_acc, marker='o', linewidth=2.3, color='#1F618D', label='테스트 정확도 (%)')
    ax_ab.plot(xa, ab_crec, marker='s', linewidth=2.2, color='#27AE60', label='Grade C 재현율 (%)')
    ax_ab.plot(xa, ab_cv, marker='^', linewidth=2.1, linestyle='--', color='#8E44AD', label='학습 4-Fold CV F1 (%)')
    ax_ab_r.bar(xa, ab_fa, width=0.38, alpha=0.30, color='#E74C3C', edgecolor='#922B21', label='정상(Grade A) 오경보 건수 (우축)')

    for i, (ac, cv, cr, fa) in enumerate(zip(ab_acc, ab_cv, ab_crec, ab_fa)):
        ax_ab.text(i, ac + 1.4, f"{ac:.1f}%", ha='center', fontsize=7.9, fontweight='bold', color='#1B4F72')
        ax_ab.text(i, cv - 3.6, f"{cv:.1f}%", ha='center', fontsize=7.8, fontweight='bold', color='#6C3483')
        ax_ab_r.text(i, fa + 0.55, f"FA {fa}건", ha='center', fontsize=7.9, fontweight='bold', color='#922B21')
    ax_ab.annotate('C 미탐 14.5%\n+오경보 12건!', xy=(0, ab_crec[0]), xytext=(0.18, 72.5),
                   arrowprops=dict(arrowstyle='->', color='#C0392B', lw=1.2), fontsize=7.5, fontweight='bold', color='#C0392B',
                   bbox=dict(boxstyle='round,pad=0.22', facecolor='white', edgecolor='#C0392B'))
    ax_ab.annotate('B 재현 33% 붕괴!', xy=(1, ab_cv[1]), xytext=(1.32, 71.0),
                   arrowprops=dict(arrowstyle='->', color='#922B21', lw=1.0), fontsize=7.5, fontweight='bold', color='#922B21',
                   bbox=dict(boxstyle='round,pad=0.2', facecolor='white', edgecolor='#922B21'))
    ax_ab.set_xticks(xa)
    ax_ab.set_xticklabels(ab_labels, fontsize=8.4, fontweight='bold')
    ax_ab.set_ylim(64, 117)
    ax_ab_r.set_ylim(0, 26.0)
    ax_ab.set_title('[Ablation 검증] 입력 변수 개수별(1→2→3→6개) 성능 및 오경보', fontsize=10.8, fontweight='bold', pad=10)
    ax_ab.set_ylabel('정확도 / 재현율 / CV F1 (%)', fontsize=9.6)
    ax_ab_r.set_ylabel('정상 주행 오경보 건수 (건)', fontsize=9.6, color='#922B21')
    ax_ab.grid(axis='y', alpha=0.28)
    ha1, lba1 = ax_ab.get_legend_handles_labels()
    ha2, lba2 = ax_ab_r.get_legend_handles_labels()
    ax_ab.legend(ha1 + ha2, lba1 + lba2, loc='upper center', ncol=2, fontsize=7.5, frameon=True, facecolor='white', framealpha=0.95)

    plt.tight_layout()
    plt.savefig(os.path.join(OUT_DIR, 'v2_fig4_ablation_and_rules.png'))
    plt.close()

    # [v2 Fig 5] 경량 3변수 DT vs RF 전체 지표 & 4개 테스트 주행별 정확도
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.7), dpi=150)
    comp_labels = ['학습 주행(8개)\n정확도 (Train)', '테스트 주행(4개)\n정확도 (Test)', '테스트 주행\nMacro F1', '테스트 주행\nROC-AUC']
    dt_c = [dt3_metrics['train_acc'], dt3_metrics['acc'], dt3_metrics['f1'], dt3_metrics['auc']]
    rf_c = [rf3_metrics['train_acc'], rf3_metrics['acc'], rf3_metrics['f1'], rf3_metrics['auc']]

    x = np.arange(len(comp_labels))
    w = 0.35
    b1 = axes[0].bar(x - w / 2, dt_c, w, label=f"의사결정나무 3변수 (오답 {dt3_metrics['errors']}건, 오경보 {dt3_metrics['false_alarms_a']}건)", color='#5DADE2', edgecolor='#1B4F72')
    b2 = axes[0].bar(x + w / 2, rf_c, w, label=f"경량 랜덤 포레스트 3변수 (오답 {rf3_metrics['errors']}건, 오경보 {rf3_metrics['false_alarms_a']}건)", color='#27AE60', edgecolor='#145A32')
    axes[0].set_title('[경량 3변수 비교] 의사결정나무 vs 랜덤 포레스트 일반화 성능', fontsize=10.9, fontweight='bold', pad=10)
    axes[0].set_xticks(x)
    axes[0].set_xticklabels(comp_labels, fontsize=9.1, fontweight='bold')
    axes[0].set_ylim(75, 106)
    axes[0].legend(loc='lower left', fontsize=8.2, frameon=True, facecolor='white', framealpha=0.95)
    axes[0].grid(axis='y', alpha=0.3)
    for b in b1:
        v = b.get_height()
        axes[0].text(b.get_x() + b.get_width() / 2, v + 0.5, f"{v:.1f}%", ha='center', fontsize=8.3, fontweight='bold', color='#1B4F72')
    for b in b2:
        v = b.get_height()
        axes[0].text(b.get_x() + b.get_width() / 2, v + 0.5, f"{v:.1f}%", ha='center', fontsize=8.3, fontweight='bold', color='#145A32')

    t_names = [p[0] for p in per_trip_acc]
    t_dt = [p[1] for p in per_trip_acc]
    t_rf = [p[2] for p in per_trip_acc]
    x2 = np.arange(len(t_names))
    bt1 = axes[1].bar(x2 - w / 2, t_dt, w, label='의사결정나무 (3변수)', color='#5DADE2', edgecolor='#1B4F72')
    bt2 = axes[1].bar(x2 + w / 2, t_rf, w, label='경량 랜덤 포레스트 (3변수)', color='#27AE60', edgecolor='#145A32')
    axes[1].axvspan(-0.5, 0.5, color='#E74C3C', alpha=0.07)
    axes[1].axvspan(1.5, 3.5, color='#8E44AD', alpha=0.07)
    axes[1].text(0.0, 74.0, '★ 고위험 주행\nRF가 +3.6%p 우위!', ha='center', fontsize=8.3, fontweight='bold', color='#922B21',
                 bbox=dict(boxstyle='round,pad=0.28', facecolor='white', edgecolor='#E74C3C'))
    axes[1].text(2.5, 79.0, '★ 11월 신규 주행\n둘 다 100.0% 완벽 예측!', ha='center', fontsize=8.3, fontweight='bold', color='#5B2C6F',
                 bbox=dict(boxstyle='round,pad=0.28', facecolor='white', edgecolor='#8E44AD'))
    axes[1].set_title('[주행별 검증] 테스트 4개 주행 각각의 미래 등급 예측 정확도 (%)', fontsize=10.9, fontweight='bold', pad=10)
    axes[1].set_xticks(x2)
    axes[1].set_xticklabels(t_names, fontsize=8.6, fontweight='bold')
    axes[1].set_ylim(65, 107)
    axes[1].legend(loc='lower right', fontsize=8.3, frameon=True, facecolor='white')
    axes[1].grid(axis='y', alpha=0.3)
    for b in bt1:
        v = b.get_height()
        axes[1].text(b.get_x() + b.get_width() / 2, v + 0.7, f"{v:.1f}%", ha='center', fontsize=8.3, fontweight='bold', color='#1B4F72')
    for b in bt2:
        v = b.get_height()
        axes[1].text(b.get_x() + b.get_width() / 2, v + 0.7, f"{v:.1f}%", ha='center', fontsize=8.3, fontweight='bold', color='#145A32')
    plt.tight_layout()
    plt.savefig(os.path.join(OUT_DIR, 'v2_fig5_dt_vs_rf_comp.png'))
    plt.close()

    # [v2 Fig 6] 미학습 테스트 주행(896건) 오차 행렬 비교
    fig, axes = plt.subplots(1, 2, figsize=(11.6, 4.7), dpi=150)
    cls_names = ['Grade A\n(정상)', 'Grade B\n(주의)', 'Grade C\n(위험)']
    row_names = [f'실제 Grade A\n({test_counts[0]}건)', f'실제 Grade B\n({test_counts[1]}건)', f'실제 Grade C\n({test_counts[2]}건)']

    sns.heatmap(cm_dt3, annot=True, fmt='d', cmap='Blues', cbar=False, ax=axes[0],
                xticklabels=cls_names, yticklabels=row_names, annot_kws={'size': 13, 'weight': 'bold'})
    axes[0].set_title(f"[의사결정나무 3변수] 정확도 {dt3_metrics['acc']}% (정상 오경보 {dt3_metrics['false_alarms_a']}건)", fontsize=10.8, fontweight='bold', pad=10)
    axes[0].set_xlabel('의사결정나무(3변수) 예측 등급', fontsize=10)
    axes[0].set_ylabel('실제 미래 사과 등급 (t+10 정답, 총 896건)', fontsize=10)

    sns.heatmap(rf3_metrics['cm'], annot=True, fmt='d', cmap='Greens', cbar=False, ax=axes[1],
                xticklabels=cls_names, yticklabels=row_names, annot_kws={'size': 13, 'weight': 'bold'})
    axes[1].set_title(f"[경량 랜덤 포레스트 3변수] 정확도 {rf3_metrics['acc']}% (오경보 20→1건 & 위험 200/200!)", fontsize=10.2, fontweight='bold', pad=10)
    axes[1].set_xlabel('경량 랜덤 포레스트(3변수) 예측 등급', fontsize=10)
    axes[1].set_ylabel('')
    plt.tight_layout()
    plt.savefig(os.path.join(OUT_DIR, 'v2_fig6_confusion_matrices.png'))
    plt.close()

    # [v2 Fig 7] 핵심 3변수 중요도 & 미학습 고위험 주행 조기 경보 시뮬레이션
    fig, axes = plt.subplots(1, 2, figsize=(11.8, 4.7), dpi=150)
    kor_feat = {
        'prev_cum_e_lag5': '직전 누적 충격 에너지\n(E_{t-5}, 제곱 누적)',
        'prev_cum_g_lag5': '직전 누적 초과 충격량\n(C_{t-5}, 선형 누적)',
        'shock_rate': '시간당 충격 축적 속도\n(shock_rate, 추세 기울기)'
    }
    imp_s = feat_imp.rename(index=kor_feat) * 100
    f_colors = ['#1B4F72', '#2E86C1', '#48C9B0']
    bars_f = axes[0].barh(imp_s.index[::-1], imp_s.values[::-1], color=f_colors[::-1], edgecolor='#1B2A4A', height=0.52)
    axes[0].set_title('[경량 RF 최종 모델] 핵심 3변수 특성 중요도 (%)', fontsize=11.2, fontweight='bold', pad=10)
    axes[0].set_xlabel('특성 중요도 (합계 100% — 단 3개 핵심 변수로 경량화)', fontsize=9.8)
    axes[0].set_xlim(0, 56)
    axes[0].grid(axis='x', alpha=0.3)
    for b in bars_f:
        w_v = b.get_width()
        axes[0].text(w_v + 0.9, b.get_y() + b.get_height() / 2, f"{w_v:.1f}%", va='center', fontsize=10.0, fontweight='bold', color='#1B2A4A')

    sim_df = test_df[test_df['source_file'] == 'run_20261002_103710_return.csv'].copy()
    sim_df['rf_prob_c'] = rf3.predict_proba(sim_df[CORE_FEATURES])[:, 2] * 100
    actual_c_step = rf3_metrics['actual_c_step']
    warn_c_step = rf3_metrics['warn_c_step']
    lead_steps = rf3_metrics['lead_steps']

    ax_sim = axes[1]
    ax_sim2 = ax_sim.twinx()
    l1 = ax_sim.plot(sim_df['elapsed_steps'], sim_df['shock_damage_idx'], color='#E74C3C', linewidth=2.3, label='실제 사과 충격 손상지수 D_t (점)')
    l2 = ax_sim2.plot(sim_df['elapsed_steps'], sim_df['rf_prob_c'], color='#1F618D', linestyle='--', linewidth=2.2, label='경량 RF 미래 Grade C 예측 확률 (%)')
    ax_sim.axhline(60, color='#C0392B', linestyle=':', linewidth=1.4)
    ax_sim.axvline(warn_c_step, color='#F39C12', linestyle='-.', linewidth=1.9)
    ax_sim.axvline(actual_c_step, color='#C0392B', linestyle='-', linewidth=1.9)
    ax_sim.axvspan(warn_c_step, actual_c_step, color='#F39C12', alpha=0.14)
    ax_sim.text(warn_c_step - 6, 84, f'경량 RF 선제 경보!\n({warn_c_step}스텝)', ha='right', fontsize=8.8, fontweight='bold', color='#B7950B',
                bbox=dict(boxstyle='round,pad=0.25', facecolor='white', edgecolor='#F39C12'))
    ax_sim.text(actual_c_step + 6, 42, f'실제 파손 진입\n({actual_c_step}스텝, +{lead_steps}스텝 후)', ha='left', fontsize=8.8, fontweight='bold', color='#C0392B',
                bbox=dict(boxstyle='round,pad=0.25', facecolor='white', edgecolor='#C0392B'))
    ax_sim.set_title(f'[미학습 고위험 주행] 실제 파손 약 2분({lead_steps}스텝) 전 선제 경보!', fontsize=10.9, fontweight='bold', pad=10)
    ax_sim.set_xlabel('미학습 테스트 주행 (10/02 return, 478건) 경과 스텝', fontsize=9.8)
    ax_sim.set_ylabel('실제 충격 손상 지수 D_t (0~100점)', fontsize=9.8, color='#C0392B')
    ax_sim2.set_ylabel('경량 RF 미래 파손(Grade C) 예측 확률 (%)', fontsize=9.8, color='#1F618D')
    ax_sim.set_xlim(180, 420)
    ax_sim.set_ylim(0, 108)
    ax_sim2.set_ylim(0, 108)
    lines = l1 + l2
    ax_sim.legend(lines, [l.get_label() for l in lines], loc='lower right', fontsize=8.3, frameon=True, facecolor='white', framealpha=0.94)
    ax_sim.grid(True, alpha=0.25)
    plt.tight_layout()
    plt.savefig(os.path.join(OUT_DIR, 'v2_fig7_rf_imp_and_warning.png'))
    plt.close()

    return {
        'df': df, 'state_counts': state_counts, 'test_counts': test_counts,
        'bounce_old': bounce_old, 'bounce_new': bounce_new,
        'c_early_by_e': c_early_by_e, 'peak_events_total': peak_events_total,
        'dt3': dt3_metrics, 'rf3': rf3_metrics,
        'dt6_acc': dt6_acc, 'dt6_fa': dt6_fa, 'rf6': rf6_metrics,
        'per_trip_acc': per_trip_acc, 'feat_imp': feat_imp,
        'sens_weight': sens_weight, 'sens_gbase': sens_gbase, 'sens_scale': sens_scale,
        'rule_results': rule_results, 'ablation_results': ablation_results
    }


def build_presentation(res):
    df = res['df']
    state_counts = res['state_counts']
    test_counts = res['test_counts']
    dt3 = res['dt3']
    rf3 = res['rf3']
    rf6 = res['rf6']
    feat_imp = res['feat_imp']
    sens_scale = res['sens_scale']
    sens_weight = res['sens_weight']

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    NAVY = RGBColor(27, 42, 74)
    BLUE_ACC = RGBColor(31, 97, 141)
    GREEN_ACC = RGBColor(20, 90, 50)
    DARK_GRAY = RGBColor(45, 52, 54)
    PURE_WHITE = RGBColor(255, 255, 255)
    GLOSSARY_BG = RGBColor(241, 245, 249)
    GLOSSARY_BORDER = RGBColor(180, 198, 220)
    GLOSSARY_TITLE = RGBColor(20, 60, 110)
    FORMULA_BG = RGBColor(254, 249, 231)
    FORMULA_BORDER = RGBColor(241, 196, 15)
    CARD_BG_1 = RGBColor(235, 245, 251)
    CARD_BG_2 = RGBColor(234, 250, 241)
    CARD_BG_3 = RGBColor(254, 245, 231)
    CARD_BG_4 = RGBColor(245, 238, 248)

    def add_header(slide, title_text, subtitle_text=""):
        banner = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(1.15))
        banner.fill.solid()
        banner.fill.fore_color.rgb = NAVY
        banner.line.fill.background()

        tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.16), Inches(12.2), Inches(0.88))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title_text
        p.font.size = Pt(22.2)
        p.font.bold = True
        p.font.color.rgb = PURE_WHITE
        p.font.name = '맑은 고딕'

        if subtitle_text:
            p2 = tf.add_paragraph()
            p2.text = subtitle_text
            p2.font.size = Pt(12.2)
            p2.font.color.rgb = RGBColor(200, 214, 229)
            p2.font.name = '맑은 고딕'

    def add_textbox_bullets(slide, left, top, width, height, items, font_size=13.4, space_after=3.6):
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
        p0.font.size = Pt(10.5)
        p0.font.bold = True
        p0.font.color.rgb = GLOSSARY_TITLE
        p0.font.name = '맑은 고딕'
        p0.space_after = Pt(2)

        for term, desc in glossary_items:
            p = tf.add_paragraph()
            p.space_after = Pt(1.2)
            run_term = p.add_run()
            run_term.text = f"• {term}: "
            run_term.font.size = Pt(9.9)
            run_term.font.bold = True
            run_term.font.color.rgb = NAVY
            run_term.font.name = '맑은 고딕'

            run_desc = p.add_run()
            run_desc.text = desc
            run_desc.font.size = Pt(9.9)
            run_desc.font.bold = False
            run_desc.font.color.rgb = DARK_GRAY
            run_desc.font.name = '맑은 고딕'

    tot_n = len(df)
    pct_a = round(state_counts[0] / tot_n * 100, 2)
    pct_b = round(state_counts[1] / tot_n * 100, 2)
    pct_c = round(state_counts[2] / tot_n * 100, 2)
    bp = rf3['best_params']
    imp_e = round(float(feat_imp['prev_cum_e_lag5']) * 100, 1)
    imp_g = round(float(feat_imp['prev_cum_g_lag5']) * 100, 1)
    imp_r = round(float(feat_imp['shock_rate']) * 100, 1)
    warn_c_step = rf3['warn_c_step']
    actual_c_step = rf3['actual_c_step']
    step_lead = rf3['lead_steps']
    fa_drop_vs_dt3 = round((1 - rf3['false_alarms_a'] / dt3['false_alarms_a']) * 100, 1)
    spec_a = round((test_counts[0] - rf3['false_alarms_a']) / test_counts[0] * 100, 2)
    sc90 = [s for s in sens_scale if s['label'] == '90%'][0]
    sc110 = [s for s in sens_scale if s['label'] == '110%'][0]
    w100_0 = [s for s in sens_weight if s['label'] == '100:0'][0]
    w0_100 = [s for s in sens_weight if s['label'] == '0:100'][0]
    r1_acc = res['rule_results'][0]['acc']
    r2_acc = res['rule_results'][1]['acc']
    diff_rf6_rf3 = round(rf6['acc'] - rf3['acc'], 2)

    # ---------------- Slide 1: 표지 ----------------
    s1 = prs.slides.add_slide(blank_layout)
    bg1 = s1.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = NAVY
    bg1.line.fill.background()

    tb1 = s1.shapes.add_textbox(Inches(1.0), Inches(1.50), Inches(11.3), Inches(4.8))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    p = tf1.paragraphs[0]
    p.text = "IoT 충격 가속도 데이터 기반\n누적 충격량 산출 및 사과 파손 사전 경보 모델 연구"
    p.font.size = Pt(34)
    p.font.bold = True
    p.font.color.rgb = PURE_WHITE
    p.font.name = '맑은 고딕'
    p.space_after = Pt(20)

    p2 = tf1.add_paragraph()
    p2.text = "USDA 기준 단일화 · 민감도 검증 · 변수 Ablation 기반 초경량 3변수 랜덤 포레스트(RF) 사전 예방 체계 (v2 확정판)"
    p2.font.size = Pt(17.5)
    p2.font.color.rgb = RGBColor(255, 204, 102)
    p2.font.name = '맑은 고딕'
    p2.space_after = Pt(32)

    p3 = tf1.add_paragraph()
    p3.text = (
        f"• 실험 데이터: 총 12회 실제 주행 실험의 순수 충격 가속도 시계열 (총 {tot_n:,}건 = 학습 8회 4,285건 + 미학습 테스트 4회 896건)\n"
        f"• 핵심 개선(v2): ① USDA 7 CFR Part 51 근거·단일 기준(1등급=1기준 D_t) 정립  ② 수식 민감도 검증  ③ 단순규칙 vs 경량 3변수 RF Ablation 검증\n"
        f"• 연구 목표: 사후 낙과·파손 선별이 아닌, IoT 센서·경보장치로 파손 도달 약 2분({step_lead}스텝) 전 선제적 감속·예방 경보 구현"
    )
    p3.font.size = Pt(14.0)
    p3.font.color.rgb = RGBColor(220, 225, 235)
    p3.font.name = '맑은 고딕'

    # ---------------- Slide 2: 연구 배경 및 목적 ----------------
    s2 = prs.slides.add_slide(blank_layout)
    add_header(s2, "1. 연구 배경 및 목적: 사후 낙과 선별을 넘어 '파손 전 선제 경보'로", "반복 진동 누적 피로를 정량화하고, 미학습 신규 주행에서 파손 도달 전에 미리 경보하는 예방 중심 모델 설계")
    bullets_s2 = [
        "■ 연구 배경: 운송 중 사과가 손상되는 2가지 물리적 메커니즘 (선행 논문 기반)",
        "  1) 순간 최대 충격 (Peak Impact): 상·하차 낙하 및 포트홀 통과 시 1.8G 이상의 강한 충격이 가해지면",
        "     사과 내부 유세포가 즉각 파괴되어 타박상 발생 (Van Zeebroeck et al., 2007; Acıcan et al., 2007)",
        "  2) 누적 진동 피로 (Cumulative Shock): 1.8G 미만의 약한 흔들림이라도 기저 진동(1.15G) 초과 충격이 누적되면",
        "     팔그렌-마이너 과실 피로 법칙(Lu & Zhou, 2009)에 의해 세포벽 피로가 쌓여 내부 갈변(멍) 유발",
        "",
        "■ 연구 목적 및 실전 검증 원칙 (Session-level Split)",
        "  • [예방 중심 패러다임] 이미 낙과·파손된 사과를 사후에 찾는 것보다, 파손 임계 도달 전에 미리 경보해 감속·예방하는 것이 핵심!",
        "  • [주행 단위 엄밀 검증] 행 단위 무작위 분할(컨닝)을 배제하고 기존 8개 주행만 학습한 뒤, 완전히 처음 보는 4개 주행",
        "    (기존 분리 2개 + 11월 신규 2개)에 통째로 투입하여 실제 신규 운송 환경의 일반화 성능과 사전 경보 능력을 검증함"
    ]
    add_textbox_bullets(s2, 0.8, 1.28, 11.7, 4.55, bullets_s2, font_size=13.5, space_after=3.8)
    add_glossary_footer(s2, "📌 핵심 참고문헌 및 예방 중심 검증 설계", [
        ("팔그렌-마이너 법칙 (Palmgren-Miner's Rule, Lu & Zhou 2009)", "한 번에 파괴되지 않는 약한 충격이라도 반복 가해지면 내부에 피로(Fatigue)가 누적되어 결국 파손에 이른다는 누적 손상 법칙"),
        ("주행 실험 단위 분리 (Out-of-Session Validation)", "시계열 연속성을 보존하고 자기상관 데이터 누수를 막기 위해, 특정 트럭 주행 세션 전체를 통째로 학습용과 테스트용으로 분리하는 실전 검증 기법")
    ])

    # ---------------- Slide 3: 12개 주행 데이터셋 분할 ----------------
    s3 = prs.slides.add_slide(blank_layout)
    add_header(s3, "2. 총 12개 주행 실험 데이터셋 구성 및 학습(8개)·테스트(4개) 분할", "최소 53건 ~ 최대 1,518건(총 5,181건) 실험 정리 및 외생 노이즈를 배제한 순수 충격 데이터(g_force) 추출")
    s3.shapes.add_picture(os.path.join(OUT_DIR, 'v2_fig1_sessions.png'), Inches(0.42), Inches(1.26), width=Inches(8.20))
    bullets_s3 = [
        "■ 총 12개 주행 실험 데이터 분할 (합계 5,181건)",
        "• [학습 데이터] 기존 주행 8개 세션 (4,285건, 82.7%)",
        "  - 장거리(1,518건·1,356건), 중거리(484건·395건),",
        "    단거리(53~199건 4개) 등 다양한 노면 패턴 학습",
        "• [테스트 데이터] 미학습 주행 4개 세션 (896건, 17.3%)",
        "  - 기존 분리 2개: 10/02 고위험(478건), 10/11 주의(182건)",
        "  - 신규 추가 2개: 11/15 안전(124건), 11/16 안전(112건)",
        "",
        "■ 순수 '충격 데이터(g_force)'만 사용한 이유",
        "• 일반 차량 테스트 환경의 상온 온도·조도 노이즈를",
        "  완전 제거하고 오직 충격 가속도(g_force) 시계열만 사용"
    ]
    add_textbox_bullets(s3, 8.75, 1.30, 4.18, 4.55, bullets_s3, font_size=12.4, space_after=3.2)
    add_glossary_footer(s3, "📌 테스트 주행 4개 세션(기존 2개 + 신규 2개) 선정 기준", [
        ("전 등급(Grade A·B·C) 검증 균형 확보", "신규 측정한 11/15·11/16 주행(안전 구간)에 더해, 기존 주행 중 주의(10/11) 및 파손 위험(10/02 return) 세션을 함께 배치해 A·B·C 전 등급 예측력을 검증함"),
        ("주행 길이와 손상 지수의 독립성", "오른쪽 그래프처럼 주행 건수가 1,518건으로 가장 길어도 안전 주행 시 최종 손상 지수 D_t는 8.9점에 불과한 반면, 불량 노면(484건)은 100.0점까지 급증함")
    ])

    # ---------------- Slide 4: 수식 설계 + USDA 공식 기준 + 1등급=1기준 단일화 ----------------
    s4 = prs.slides.add_slide(blank_layout)
    add_header(s4, "3. 누적 충격량 수식 설계 및 USDA 표준 기반 단일 3등급(1등급=1기준) 정의", "USDA 연방 규정(7 CFR Part 51) 타박상 결함 3단계와 손상 지수(D_t) 단일 지표를 1:1 매핑하여 물리적 모순 제거")

    f_box = s4.shapes.add_shape(1, Inches(0.8), Inches(1.26), Inches(11.73), Inches(2.05))
    f_box.fill.solid()
    f_box.fill.fore_color.rgb = FORMULA_BG
    f_box.line.color.rgb = FORMULA_BORDER
    f_box.line.width = Pt(1.5)

    tb_f = s4.shapes.add_textbox(Inches(1.0), Inches(1.31), Inches(11.35), Inches(1.96))
    tf_f = tb_f.text_frame
    tf_f.word_wrap = True
    f_lines = [
        "■ 순수 충격 가속도(G_t) 기반 3단계 손상 지수 산출 수식 (주행 세션별 독립 적분)",
        "  [식 1] 유효 초과 충격량 (ΔG_t) = max( 0,  G_t - 1.15 )   ← 평탄 주행 기저 진동(1.15G) 이하 무해 진동 제거",
        "  [식 2] 누적 초과 충격량 (C_t) = Σ ΔG_i  &  누적 충격 에너지 (E_t) = Σ (ΔG_i)²  (세포 파괴 에너지는 충격량 제곱에 비례)",
        "  [식 3] 통합 충격 손상 지수 (D_t, 0~100점) = [ 0.70 × (C_t / 80) + 0.30 × (E_t / 100) ] × 100 = 0.875·C_t + 0.30·E_t"
    ]
    for idx, line in enumerate(f_lines):
        pf = tf_f.paragraphs[0] if idx == 0 else tf_f.add_paragraph()
        pf.text = line
        pf.font.name = '맑은 고딕'
        pf.font.size = Pt(13.4 if idx == 0 else 12.6)
        pf.font.bold = True if idx == 0 else False
        pf.font.color.rgb = NAVY if idx == 0 else DARK_GRAY
        pf.space_after = Pt(4.0)

    bullets_s4 = [
        f"■ USDA 타박상 결함 3단계(7 CFR §§ 51.316~51.318) ↔ 통합 지수 D_t 단일 기준 1:1 매핑 ({tot_n:,}건)",
        f"  • Grade A [정상 → {state_counts[0]:,}건 ({pct_a}%)]: D_t < 25점  ↔  USDA 무결함(No Injury, § 51.316 미만 · Extra Fancy 수준)",
        f"  • Grade B [주의 → {state_counts[1]:,}건 ({pct_b}%)]: 25점 ≤ D_t < 60점  ↔  USDA 상해~손상 경계(Injury~Damage 미만, § 51.316~317)",
        f"  • Grade C [위험 → {state_counts[2]:,}건 ({pct_c}%)]: D_t ≥ 60점  ↔  USDA 손상 초과·심각 손상(Damage/Serious Damage, § 51.317~318)",
        f"  ★ [1등급=1기준 개선 효과] 기존 Grade B에 섞여 있던 순간충격(≥1.8G) OR 조건을 분리해 B→A 역행 모순({res['bounce_old']}건→{res['bounce_new']}건) 완전 해소!"
    ]
    add_textbox_bullets(s4, 0.8, 3.42, 11.7, 2.45, bullets_s4, font_size=12.6, space_after=4.0)
    add_glossary_footer(s4, "📌 왜 미국 농무부(USDA) 기준을 충격 가속도 지수(D_t)에 적용했는가? (근거 및 한계 명시)", [
        ("USDA 공식 근거 (7 CFR Part 51, 3인치 사과 기준)", "Injury(>1/8\" 깊이·5/8\" 직경), Damage(>3/16\"·7/8\"), Serious Damage(>3/8\"·1-1/8\") 기준과 '작은 멍의 복합 누적(combination of lesser bruises)' 조항이 누적 손상 지수 설계의 국제 표준 근거임"),
        ("대리 매핑(Proxy) 적용 이유 및 한계", "운송 중 박스 안 사과를 절단·실측할 수 없어 충격 에너지 비례 법칙으로 USDA 3단계에 대리 매핑했으며, 단발성 ≥1.8G 충격은 독립 Peak Alert로 분리함 (향후 품종별 실물 mm 보정 필요)")
    ])

    # ---------------- Slide 5: [검증 ①] 민감도 테스트 ----------------
    s5 = prs.slides.add_slide(blank_layout)
    add_header(s5, "4. [검증 ①] 수식 파라미터 민감도 테스트 (가중치 · 기저 임계치 · 등급 경계)", "사람이 정한 설정값(70:30, 1.15G, 25/60점)을 변화시켜도 결과가 안정적인지(강건성)와 각 항의 필수성을 실측 검증")
    s5.shapes.add_picture(os.path.join(OUT_DIR, 'v2_fig2_sensitivity.png'), Inches(0.76), Inches(1.24), width=Inches(11.80))
    add_glossary_footer(s5, "📌 민감도 테스트 핵심 결론 (파라미터 변동 시 강건성 + 물리적 필수성 동시 입증)", [
        ("① 가중치 비율 (C_t : E_t) 상호 보완 & 강건성", f"E_t 제외(100:0) 시 조기경보 실패({w100_0['lead']}스텝), C_t 제외(0:100) 시 F1 급락({w0_100['f1']}%)하는 반면, 결합 구간(80:20~50:50)은 등급 변동 ≤1.1%, C 재현율 100%, 선행경보 +24~26스텝으로 강건함"),
        ("② 기저 임계치(1.15G) & 등급 경계(±10%) 안정성", f"1.10~1.15G가 무해 진동 제거와 유효 충격 보존의 최적 구간이며, 등급 경계를 ±10%(90%~110%) 변동시켜도 RF 정확도 {sc90['acc']}%~{sc110['acc']}% · C 재현율 100%로 안정 유지됨")
    ])

    # ---------------- Slide 6: 주행별 손상 지수 추이 & 파생 변수 후보 6종 ----------------
    s6 = prs.slides.add_slide(blank_layout)
    add_header(s6, "5. 주행별 손상 지수(D_t) 추이 및 미래 예측(t+10) 파생 변수 설계", "단조 누적 D_t 단일 지표로 B→A 역행 모순(0건)을 제거하고, 과거(t-5) 장기 누적 3종·단기 변동 3종 후보 변수를 설계")
    s6.shapes.add_picture(os.path.join(OUT_DIR, 'v2_fig3_timeseries.png'), Inches(0.42), Inches(1.28), width=Inches(8.05))
    bullets_s6 = [
        "■ 주행 연속성 기반 미래 예측 설계",
        "• 학습: 기존 8개 주행 (4,285건)",
        "• 실전 평가: 미학습 4개 주행 통째 투입 (896건)",
        f"  (Grade A {test_counts[0]}건 / Grade B {test_counts[1]}건 / Grade C {test_counts[2]}건)",
        "• 예측 목표: 미래 10스텝(약 50초) 뒤 사과 등급",
        "",
        "■ 순수 충격 파생 변수 후보 6종 (★최종 핵심 3종)",
        "★1) 직전 누적 초과 충격량 (prev_cum_g_lag5, t-5)",
        "★2) 직전 누적 충격 에너지 (prev_cum_e_lag5, t-5)",
        "★3) 시간당 충격 축적 속도 (shock_rate, 추세 기울기)",
        "  4) 최근 10구간 초과충격합 (recent_excess_10)",
        "  5) 최근 5구간 평균 충격가속도 (g_roll_mean5)",
        "  6) 최근 5구간 충격 흔들림 (g_roll_std5)"
    ]
    add_textbox_bullets(s6, 8.58, 1.26, 4.35, 4.58, bullets_s6, font_size=12.1, space_after=2.8)
    add_glossary_footer(s6, "📌 핵심 검증 질문: '단순 규칙과 뭐가 다른가? 변수를 6개 다 써야 하는가, 1~3개만 써도 되는가?'", [
        ("시차 분리(t-5 입력 → t+10 타깃) 설계", "현재 시점 t의 값을 쓰지 않고 25초 전(t-5) 누적 상태와 축적 속도를 입력해 50초 뒤(t+10) 등급 하락을 선제 예측함"),
        ("다음 슬라이드에서 2가지 핵심 의문을 정면 검증", "① 단순 충격량 유지 규칙 대비 ML의 선제 경보 우위, ② 변수 1개·2개·3개·6개 전수 Ablation 비교를 통해 최적의 경량 변수 조합을 확정함")
    ])

    # ---------------- Slide 7: [검증 ②] 충격량-기준 관계 & Ablation 검증 ----------------
    s7 = prs.slides.add_slide(blank_layout)
    add_header(s7, "6. [검증 ②] 충격량-기준 관계(단순 규칙 vs ML) 및 변수 개수별 Ablation 검증", f"단순 유지 규칙은 사전 경보가 불가(0스텝)하며, 핵심 3변수 경량 RF는 변수 절반으로 6개 전체와 동등({rf3['acc']}% vs {rf6['acc']}%) 성능 달성!")
    s7.shapes.add_picture(os.path.join(OUT_DIR, 'v2_fig4_ablation_and_rules.png'), Inches(0.76), Inches(1.24), width=Inches(11.80))
    add_glossary_footer(s7, "📌 B안 채택 근거: 1개는 구멍이 크고, 핵심 3변수는 6개 전체의 99.8% 성능을 변수 절반(50% 경량화)으로 달성!", [
        ("① 충격량-기준 관계 (단순 규칙 vs RF)", f"단순 유지 규칙(Rule-1/2)은 누적 연속성 때문에 정확도만 {r2_acc:.1f}~{r1_acc:.1f}%로 보일 뿐 선행 경보가 0스텝 이하(예방 불가) & C 미탐(5~7.5%) 발생. 반면 RF는 +{step_lead}스텝 선제 경보·C 100% 적중 달성"),
        ("② 변수 개수별 Ablation (1·2·3·6개)", f"1개(C)는 C 미탐 14.5%+오경보 12건, 1개(E)는 B 재현 33% 붕괴. 핵심 3변수(C+E+속도)는 6개 전체({rf6['acc']}%)와 단 {diff_rf6_rf3}%p(2건) 차이로 {rf3['acc']}%(AUC {rf3['auc']}%, 오경보 단 {rf3['false_alarms_a']}건) 달성!")
    ])

    # ---------------- Slide 8: 경량 3변수 DT vs RF 일반화 비교 요약 ----------------
    s8 = prs.slides.add_slide(blank_layout)
    add_header(s8, "7. 경량 3변수 모델 비교: 의사결정나무(DT) vs 랜덤 포레스트(RF) 일반화 검증", f"단일 D_t 기준과 핵심 3변수 적용 시 경량 RF 정확도 {rf3['acc']}% · ROC-AUC {rf3['auc']}% · 정상 오경보 단 {rf3['false_alarms_a']}건 달성!")
    bullets_s8 = [
        f"■ 모델 ① 단일 의사결정나무 (Decision Tree, 3변수) → [과적합으로 인한 정상 구간 오경보 잔존]",
        f"  • 학습 주행(8개) 정확도 {dt3['train_acc']}%로 암기했으나, 미학습 테스트(4개)에서 정확도 {dt3['acc']}% · ROC-AUC {dt3['auc']}%로 하락",
        f"  • 특히 고위험 주행(10/02 return)에서 정확도가 90.4%로 떨어지며, 정상(Grade A) 구간에서 {dt3['false_alarms_a']}건의 오경보(총 오답 {dt3['errors']}건) 발생",
        "",
        f"■ 모델 ② 초경량 랜덤 포레스트 + GroupKFold (Random Forest, 핵심 3변수) → [v2 최종 선정 모델]",
        f"  • 최적 파라미터: 나무 {bp['n_estimators']}그루, 최대 깊이 {bp['max_depth']}, 리프 최소 샘플 {bp['min_samples_leaf']} (4-Fold CV F1 = {rf3['cv_f1']}%)",
        f"  • 미학습 테스트(4개) 성적: 정확도 {rf3['acc']}% | Macro F1 {rf3['f1']}% | ROC-AUC {rf3['auc']}% (+{round(rf3['auc']-dt3['auc'],2)}%p 압도적 변별력!)",
        f"  • 정상 오경보 {fa_drop_vs_dt3}% 감축: DT 3변수({dt3['false_alarms_a']}건) → ★최종 경량 RF 3변수 단 {rf3['false_alarms_a']}건! (정상 특이도 {spec_a}%, 신규 주행 2건 모두 100.0%!)"
    ]
    add_textbox_bullets(s8, 0.8, 1.28, 11.7, 4.55, bullets_s8, font_size=13.2, space_after=3.8)
    add_glossary_footer(s8, "📌 v1(혼합 기준·6변수) 대비 v2(단일 D_t·경량 3변수)의 핵심 성능 도약", [
        ("물리적 모순 해소로 성능 대폭 향상", f"Grade B의 1.8G OR 조건을 분리(B→A 역행 37건→0건)한 결과, RF 정확도가 92.75%→{rf3['acc']}% (+2.45%p), ROC-AUC 95.6%→{rf3['auc']}%로 급상승함"),
        ("오경보 사실상 제로화 + 엣지 경량화", f"정상 주행 {test_counts[0]}건 중 오경보를 기존 10건→단 {rf3['false_alarms_a']}건으로 줄이면서 입력 변수를 절반(6→3개)으로 축소해 저전력 IoT 보드 탑재를 최적화함")
    ])

    # ---------------- Slide 9: [비교 검증 ①] 3변수 DT vs RF & 4개 테스트 주행별 정확도 ----------------
    s9 = prs.slides.add_slide(blank_layout)
    add_header(s9, "8. [비교 검증 ①] 과적합 억제 효과 및 4개 테스트 주행별 예측 정확도", f"고위험 주행(10/02 return)에서 DT(90.4%) 대비 경량 RF(93.9%)가 +3.6%p 우위, 11월 신규 주행 2건 모두 100.0% 완벽 예측!")
    s9.shapes.add_picture(os.path.join(OUT_DIR, 'v2_fig5_dt_vs_rf_comp.png'), Inches(0.80), Inches(1.26), width=Inches(11.72))
    add_glossary_footer(s9, "📌 차트 핵심 해석: 경량 3변수 기준 두 모델의 일반화 실력 차이", [
        ("왼쪽 그래프 (ROC-AUC 99.1% 압도적 변별력)", f"단일 트리는 학습 주행 암기({dt3['train_acc']}%)로 인해 미학습 ROC-AUC가 {dt3['auc']}%에 머문 반면, 경량 RF는 {rf3['auc']}%로 최고 수준의 확률 예측력을 입증함"),
        ("오른쪽 그래프 (고위험·신규 주행 실전 검증)", "가장 중요한 파손 발생 주행(10/02 return)에서 RF가 DT보다 +3.6%p 앞서며, 11월 신규 주행 2건(11/15·11/16)은 단 1건의 오답 없이 모두 100.0% 정확도를 달성함")
    ])

    # ---------------- Slide 10: [비교 검증 ②] 오차 행렬 비교 ----------------
    s10 = prs.slides.add_slide(blank_layout)
    add_header(s10, "9. [비교 검증 ②] 미학습 테스트 주행(896건) 오차 행렬(Confusion Matrix) 비교", f"정상 주행 오경보 {fa_drop_vs_dt3}% 감축({dt3['false_alarms_a']}건 → 단 {rf3['false_alarms_a']}건!) 및 실제 파손 위험(Grade C, 200건) 100.0% 전량 적중!")
    s10.shapes.add_picture(os.path.join(OUT_DIR, 'v2_fig6_confusion_matrices.png'), Inches(0.85), Inches(1.26), width=Inches(11.60))
    add_glossary_footer(s10, "📌 오차 행렬(채점표)에서 입증된 경량 3변수 RF의 2가지 핵심 강점", [
        (f"강점 1: 정상 주행 오경보 {test_counts[0]}건 중 단 {rf3['false_alarms_a']}건 (특이도 {spec_a}%)", f"실제 Grade A({test_counts[0]}건) 중 DT(3변수)는 {dt3['false_alarms_a']}건을 오경보했으나, 경량 RF는 {test_counts[0]-rf3['false_alarms_a']}건을 정확히 안전 판정해 운전자의 불필요한 알람 피로를 원천 차단함"),
        ("강점 2: 파손 위험(Grade C) 미탐지 0건 (재현율 100.0%)", "미학습 고위험 주행의 실제 Grade C(200건)를 단 한 건의 누락도 없이 200/200건 전량 적중시켜 파손 임박 경보 누락을 원천 방지함")
    ])

    # ---------------- Slide 11: [경량 RF 예측 결과] 핵심 3변수 중요도 & 25스텝 선제 경보 ----------------
    s11 = prs.slides.add_slide(blank_layout)
    add_header(s11, "10. [경량 RF 예측 결과] 핵심 3변수 중요도 및 미학습 주행 25스텝 전 조기 경보", f"에너지({imp_e}%) · 누적충격({imp_g}%) · 축적속도({imp_r}%) 3요소 결합으로 실제 파손 약 2분({step_lead}스텝) 전 선제 경보 성공!")
    s11.shapes.add_picture(os.path.join(OUT_DIR, 'v2_fig7_rf_imp_and_warning.png'), Inches(0.80), Inches(1.26), width=Inches(11.72))
    add_glossary_footer(s11, "📌 핵심 3변수 시너지 및 조기 경보 시뮬레이션 해석", [
        ("핵심 3변수의 역할 분담", f"누적 충격 에너지({imp_e}%)가 강한 충격의 파괴력을, 누적 초과 충격량({imp_g}%)이 전반적 피로 축적을, 시간당 축적 속도({imp_r}%)가 파손 도달 가속 추세를 포착해 상호 보완함"),
        (f"선제 조기 경보 골든타임 확보 ({warn_c_step}스텝 → {actual_c_step}스텝)", f"처음 보는 10/02 return 주행에서 실제 파손 진입({actual_c_step}스텝)보다 {step_lead}스텝(약 2분 5초) 앞선 {warn_c_step}스텝에 경보를 발령해 운전자가 감속·대응할 골든타임을 확보함")
    ])

    # ---------------- Slide 12: 결론 및 예방 중심 센서·경보장치 현장 적용 ----------------
    s12 = prs.slides.add_slide(blank_layout)
    add_header(s12, "11. 연구 결론 및 예방 중심 IoT 센서 · 경보장치 현장 적용 방안", "사후 낙과·파손 선별이 아닌 '파손 전 사전 경보' 패러다임과 2중 안전망(경량 RF 누적 경보 + 순간 충격 Peak 경보)")

    bullets_s12 = [
        "■ 연구 핵심 결론 요약 (v2 확정판)",
        f"  1) [USDA 표준 단일화 & 민감도 입증] USDA 7 CFR Part 51 결함 3단계와 단일 손상 지수(D_t)를 1:1 매핑(B→A 역행 37→0건)하고, 가중치·기저·경계 민감도 검증으로 강건성을 입증함",
        f"  2) [단순 규칙 극복 & 경량 3변수 최적화] 단순 유지 규칙은 예방이 불가(0스텝)한 반면, 경량 3변수 RF는 변수 절반으로 정확도 {rf3['acc']}% · AUC {rf3['auc']}% · 오경보 단 {rf3['false_alarms_a']}건 · 위험 100% 달성",
        f"  3) [예방 중심 조기 경보] 이미 상한 낙과·파손 사과를 사후에 찾는 것이 아니라, 파손 임계 도달 약 2분({step_lead}스텝) 전 운전석 경보를 울려 타박상 발생 자체를 사전 예방함"
    ]
    add_textbox_bullets(s12, 0.7, 1.24, 11.9, 1.95, bullets_s12, font_size=12.5, space_after=3.4)

    sec_tb = s12.shapes.add_textbox(Inches(0.7), Inches(3.26), Inches(11.9), Inches(0.35))
    sp = sec_tb.text_frame.paragraphs[0]
    sp.text = "■ 실시간 현장 적용 시스템 아키텍처: 적재함 IoT 센서 → 엣지 MCU 2중 경보 추론 → 운전석 경보장치"
    sp.font.size = Pt(13.1)
    sp.font.bold = True
    sp.font.color.rgb = NAVY
    sp.font.name = '맑은 고딕'

    cards = [
        ("STEP 1. 적재함 IoT 센서", "3축 가속도 센서 모듈", "사과 파렛트·적재함 하단 부착\n순수 충격 가속도(g_force)를\n5초 간격으로 실시간 계측\n(외부 온·습도 센서 불필요)", CARD_BG_1, BLUE_ACC),
        ("STEP 2. 엣지 MCU 추론", "경량 3변수 RF + Peak 감지", "저전력 MCU(ESP32-C6 등)에서\n핵심 3변수(C, E, 속도)로 50초 뒤\n누적 파손 확률 실시간 추론 +\n단발 ≥1.8G 순간 충격 별도 감지", CARD_BG_2, GREEN_ACC),
        ("STEP 3. 운전석 경보장치", "시각·청각 2중 선제 알람", "• 주의(Grade B): 황색 LED 점등\n• 위험 임박(Grade C ≥50%):\n  적색 LED + 부저 경고음 발령\n• 순간 ≥1.8G: 즉시 Peak 경고!", CARD_BG_3, RGBColor(183, 149, 11)),
        ("STEP 4. 운송 이력 연동", "도착지 검수·보정 활용", "주행 중 누적 손상 이력을\n물류센터 관제 서버로 전송\n파손 예방 효과 확인 및\n향후 실물 mm 보정 DB 축적", CARD_BG_4, RGBColor(108, 52, 131)),
    ]
    card_w = 2.74
    gap = 0.34
    start_x = 0.70
    card_y = 3.68
    card_h = 2.12

    for i, (step_t, sub_t, body_t, bg_c, bd_c) in enumerate(cards):
        cx = start_x + i * (card_w + gap)
        rect = s12.shapes.add_shape(1, Inches(cx), Inches(card_y), Inches(card_w), Inches(card_h))
        rect.fill.solid()
        rect.fill.fore_color.rgb = bg_c
        rect.line.color.rgb = bd_c
        rect.line.width = Pt(1.8)

        tb_c = s12.shapes.add_textbox(Inches(cx + 0.12), Inches(card_y + 0.10), Inches(card_w - 0.24), Inches(card_h - 0.18))
        tf_c = tb_c.text_frame
        tf_c.word_wrap = True

        p0 = tf_c.paragraphs[0]
        p0.text = step_t
        p0.font.size = Pt(11.2)
        p0.font.bold = True
        p0.font.color.rgb = bd_c
        p0.font.name = '맑은 고딕'
        p0.space_after = Pt(2)

        p1 = tf_c.add_paragraph()
        p1.text = sub_t
        p1.font.size = Pt(11.8)
        p1.font.bold = True
        p1.font.color.rgb = NAVY
        p1.font.name = '맑은 고딕'
        p1.space_after = Pt(5)

        p2 = tf_c.add_paragraph()
        p2.text = body_t
        p2.font.size = Pt(10.1)
        p2.font.color.rgb = DARK_GRAY
        p2.font.name = '맑은 고딕'

        if i < len(cards) - 1:
            arr_tb = s12.shapes.add_textbox(Inches(cx + card_w + 0.02), Inches(card_y + 0.80), Inches(gap - 0.04), Inches(0.45))
            ap = arr_tb.text_frame.paragraphs[0]
            ap.text = "▶"
            ap.alignment = PP_ALIGN.CENTER
            ap.font.size = Pt(16)
            ap.font.bold = True
            ap.font.color.rgb = NAVY
            ap.font.name = '맑은 고딕'

    add_glossary_footer(s12, "📌 현장 적용의 본질적 가치: '낙과 탐색'에서 '사전 예방 경보'로", [
        ("사후 탐색 대비 예방 경보의 경제적 가치", "이미 낙과·타박상이 발생한 사과를 도착 후 골라내면 폐기 손실이 확정되지만, 주행 중 파손 약 2분 전 운전석 경보장치로 감속을 유도하면 상품성 저하 자체를 막을 수 있음"),
        ("확장성 및 향후 과제", "가속도 센서 1종과 핵심 3변수 경량 RF만으로 저비용 보급이 가능하며, 향후 실제 품종별(부사·홍로) 사과 절단 타박상 직경(mm)과 D_t 임계치를 직접 보정(Calibration)해 고도화할 예정임")
    ])

    out_pptx = "사과_운송_충격예측_경량RF_검증강화_발표자료_v2.pptx"
    prs.save(out_pptx)
    print(f"\n[완료] v2 확정판 발표자료 생성 완료: {out_pptx} (총 {len(prs.slides)}슬라이드)")


if __name__ == "__main__":
    results = run_experiments_and_charts()
    build_presentation(results)
