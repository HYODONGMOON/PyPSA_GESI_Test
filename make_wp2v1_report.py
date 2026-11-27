"""
WP2 재분석(v1) 보고서(Word) + 그림 + 표

선행: python analyze_wp2_v1.py  (reports/wp2v1_<날짜>/national.csv, regional.csv, corridor.csv, expansion.csv, pair_B_minus_A.csv)
사용법:
  python make_wp2v1_report.py
"""
import glob
import os
from datetime import datetime

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

plt.rcParams['font.family'] = 'Malgun Gothic'
plt.rcParams['axes.unicode_minus'] = False
plt.rcParams['font.size'] = 9

D = sorted(glob.glob('reports/wp2v1_*'))[-1]
OUT = D
nat = pd.read_csv(f'{D}/national.csv').set_index('case')
reg = pd.read_csv(f'{D}/regional.csv')
corr = pd.read_csv(f'{D}/corridor.csv')
exp = pd.read_csv(f'{D}/expansion.csv') if os.path.getsize(f'{D}/expansion.csv') > 5 else pd.DataFrame()
pair = pd.read_csv(f'{D}/pair_B_minus_A.csv', dtype={'year': str}).set_index(['cond', 'year'])

REGION_KR = {'BSN': '부산울산', 'CBD': '충북', 'CND': '대전세종충남', 'GBD': '대구경북', 'GGD': '서울경기',
             'GND': '경남', 'GWD': '강원', 'ICN': '인천', 'JBD': '전북', 'JJD': '제주', 'JND': '광주전남'}
REG = ['GGD', 'ICN', 'GWD', 'CBD', 'CND', 'JBD', 'GBD', 'BSN', 'GND', 'JND', 'JJD']
YEARS = ('2035', '2040')
CONDS = ('F', 'R', 'RG')
COND_KR = {'F': 'F(설비·망 고정)', 'R': 'R(전원·저장 보강)', 'RG': 'RG(전원·저장 + 망 보강)'}
ALLOC_KR = {'A': 'A 정부계획', 'B': 'B 기업설문'}
C_A, C_B = '#7F8C8D', '#8E5EA2'
FAB_MW = {'2035': {'A': {'CBD': 2835, 'CND': 1371, 'GGD': 9384, 'JBD': 126, 'JND': 2266},
                   'B': {'BSN': 614, 'CBD': 7406, 'CND': 3581, 'GBD': 554, 'GND': 331, 'GWD': 1498, 'JBD': 105, 'JND': 1892}},
          '2040': {'A': {'CBD': 3358, 'CND': 1545, 'GGD': 11125, 'JBD': 126, 'JND': 3310},
                   'B': {'BSN': 747, 'CBD': 9164, 'CND': 4217, 'GBD': 674, 'GND': 403, 'GWD': 1825, 'JBD': 89, 'JND': 2344}}}


def cs(c, a, y):
    return f'{c}_{a}_{y}'


def N(c, a, y, k):
    return float(nat.at[cs(c, a, y), k])


def R(c, a, y):
    return reg[reg.case == cs(c, a, y)].set_index('region').reindex(REG)


def kr_corr(c):
    hv = '(HVDC)' in c
    a, b = c.replace('(HVDC)', '').split('-')
    return f"{REGION_KR[a]}–{REGION_KR[b]}" + (' HVDC' if hv else '')


def kr_dir(d):
    if not isinstance(d, str) or '→' not in d:
        return '-'
    a, b = d.split('→')
    return f'{REGION_KR[a]}→{REGION_KR[b]}'


def PR(c, y, k):
    return float(pair.at[(c, y), k])


figs = {}


def save(fig, name):
    p = os.path.join(OUT, name)
    fig.tight_layout()
    fig.savefig(p, dpi=200)
    plt.close(fig)
    figs[name] = p


x = np.arange(len(REG))
lab = [REGION_KR[r] for r in REG]

# fig1 배분
fig, ax = plt.subplots(1, 2, figsize=(10, 3.3), sharey=True)
for k, y in enumerate(YEARS):
    A, B = R('F', 'A', y).Fab_TWh, R('F', 'B', y).Fab_TWh
    ax[k].bar(x - 0.2, A, 0.4, color=C_A, label=ALLOC_KR['A'])
    ax[k].bar(x + 0.2, B, 0.4, color=C_B, label=ALLOC_KR['B'])
    ax[k].set_xticks(x, lab, rotation=45, ha='right', fontsize=8)
    ax[k].set_title(f'({chr(97 + k)}) {y}년 반도체(Fab) 수요 (TWh)'); ax[k].legend(fontsize=8); ax[k].grid(axis='y', alpha=0.3)
save(fig, 'fig1_fab_allocation.png')

# fig2 F 공급부족
fig, ax = plt.subplots(1, 2, figsize=(10, 3.3), sharey=True)
for k, y in enumerate(YEARS):
    ax[k].bar(x - 0.2, R('F', 'A', y).slack_TWh, 0.4, color=C_A, label=ALLOC_KR['A'])
    ax[k].bar(x + 0.2, R('F', 'B', y).slack_TWh, 0.4, color=C_B, label=ALLOC_KR['B'])
    ax[k].set_xticks(x, lab, rotation=45, ha='right', fontsize=8)
    ax[k].set_title(f'({chr(97 + k)}) {y}년 F 조건 지역별 공급부족 (TWh)'); ax[k].legend(fontsize=8); ax[k].grid(axis='y', alpha=0.3)
save(fig, 'fig2_F_slack.png')

# fig3 비용 분해
fig, ax = plt.subplots(1, 2, figsize=(10, 3.4), sharey=True)
for k, y in enumerate(YEARS):
    names = [f'{c}\n{a}' for c in CONDS for a in 'AB']
    op = [N(c, a, y, 'op_cost_조') for c in CONDS for a in 'AB']
    gs = [N(c, a, y, 'inv_gen_storage_조') for c in CONDS for a in 'AB']
    gr = [N(c, a, y, 'inv_grid_조') for c in CONDS for a in 'AB']
    xx = np.arange(len(names))
    ax[k].bar(xx, op, color='#5D6D7E', label='운영비')
    ax[k].bar(xx, gs, bottom=op, color='#F2B134', label='추가 발전·저장 투자')
    ax[k].bar(xx, gr, bottom=np.add(op, gs), color='#C0392B', label='추가 망 투자')
    ax[k].set_xticks(xx, names, fontsize=8)
    ax[k].set_title(f'({chr(97 + k)}) {y}년 시스템 비용 (조원/년, 페널티 제외)'); ax[k].grid(axis='y', alpha=0.3)
ax[0].legend(fontsize=7.5, loc='upper left')
save(fig, 'fig3_cost.png')

# fig4 순수입 (R, RG)
fig, ax = plt.subplots(1, 2, figsize=(10, 3.6), sharey=True)
for k, y in enumerate(YEARS):
    for j, (c, a, col, off) in enumerate((('R', 'A', C_A, -0.3), ('R', 'B', C_B, -0.1), ('RG', 'A', '#B3B6B7', 0.1),
                                          ('RG', 'B', '#C39BD3', 0.3))):
        ax[k].bar(x + off, R(c, a, y).net_import_TWh, 0.2, color=col, label=f'{c}·{ALLOC_KR[a]}')
    ax[k].axhline(0, color='k', lw=0.6)
    ax[k].set_xticks(x, lab, rotation=45, ha='right', fontsize=8)
    ax[k].set_title(f'({chr(97 + k)}) {y}년 지역별 연간 순수입 (TWh, +수입/-수출)'); ax[k].grid(axis='y', alpha=0.3)
ax[0].legend(fontsize=7, ncol=2)
save(fig, 'fig4_net_import.png')

# fig5 망 보강
if not exp.empty:
    cors = sorted(exp.corridor.unique())
    fig, ax = plt.subplots(1, 2, figsize=(10, 3.2), sharey=True)
    for k, y in enumerate(YEARS):
        for a, col, off in (('A', C_A, -0.2), ('B', C_B, 0.2)):
            e = exp[exp.case == cs('RG', a, y)].set_index('corridor').reindex(cors).added_GW.fillna(0)
            ax[k].bar(np.arange(len(cors)) + off, e, 0.4, color=col, label=ALLOC_KR[a])
        ax[k].set_xticks(np.arange(len(cors)), [kr_corr(c) for c in cors], rotation=30, ha='right', fontsize=8)
        ax[k].set_title(f'({chr(97 + k)}) {y}년 RG 조건 회랑별 증설량 (GW)'); ax[k].legend(fontsize=8); ax[k].grid(axis='y', alpha=0.3)
    save(fig, 'fig5_grid_expansion.png')

# fig6 혼잡시간 (2040, 주요 회랑)
key = corr[corr.case.str.endswith('2040')].groupby('corridor').cong_h.max()
key = key[key > 500].index.tolist()
fig, ax = plt.subplots(figsize=(10, 3.6))
xx = np.arange(len(key))
for j, (c, a) in enumerate([(c, a) for c in CONDS for a in 'AB']):
    v = corr[corr.case == cs(c, a, '2040')].set_index('corridor').reindex(key).cong_h
    ax.bar(xx + (j - 2.5) * 0.13, v, 0.13, label=f'{c}·{ALLOC_KR[a]}',
           color=[C_A, C_B, '#AAB7B8', '#BB8FCE', '#D5DBDB', '#E8DAEF'][j])
ax.set_xticks(xx, [kr_corr(c) for c in key], rotation=30, ha='right', fontsize=8)
ax.set_title('2040년 주요 회랑 혼잡시간 (h, 이용률 99% 이상)'); ax.legend(fontsize=7, ncol=3); ax.grid(axis='y', alpha=0.3)
save(fig, 'fig6_congestion_2040.png')

# fig7 재생 보강 (R, RG 2040)
fig, ax = plt.subplots(1, 2, figsize=(10, 3.4), sharey=True)
for k, c in enumerate(('R', 'RG')):
    for a, off, col in (('A', -0.2, C_A), ('B', 0.2, C_B)):
        r = R(c, a, '2040')
        ax[k].bar(x + off, r.PV_add_GW, 0.4, color='#F2B134' if a == 'A' else '#F8C471', edgecolor=col, label=f'PV·{ALLOC_KR[a]}')
        ax[k].bar(x + off, r.WT_add_GW, 0.4, bottom=r.PV_add_GW, color='#3C8DBC' if a == 'A' else '#85C1E9', edgecolor=col,
                  label=f'풍력·{ALLOC_KR[a]}')
    ax[k].set_xticks(x, lab, rotation=45, ha='right', fontsize=8)
    ax[k].set_title(f'({chr(97 + k)}) 2040년 {c} 조건 지역별 재생 추가 설치 (GW)'); ax[k].grid(axis='y', alpha=0.3)
ax[0].legend(fontsize=7, ncol=2)
save(fig, 'fig7_re_additions_2040.png')

# fig8 B−A 비용 차이
fig, ax = plt.subplots(1, 2, figsize=(10, 3.0))
for k, (col, ttl) in enumerate((('d_sys_조', 'B-A 시스템 비용 차이 (조원/년)'), ('d_per_moved_천원MWh', '재배치 전력량당 비용 차이 (천원/MWh)'))):
    for j, y in enumerate(YEARS):
        ax[k].bar(np.arange(3) + (j - 0.5) * 0.35, [PR(c, y, col) for c in CONDS], 0.35, label=f'{y}년',
                  color=['#5DADE2', '#2E86C1'][j])
    ax[k].axhline(0, color='k', lw=0.6)
    ax[k].set_xticks(np.arange(3), [COND_KR[c] for c in CONDS], fontsize=8)
    ax[k].set_title(f'({chr(97 + k)}) {ttl}'); ax[k].legend(fontsize=8); ax[k].grid(axis='y', alpha=0.3)
save(fig, 'fig8_cost_diff.png')

# ───────────── 표 ─────────────
T_alloc = []
for r in REG:
    row = [REGION_KR[r]]
    for y in YEARS:
        a, b = FAB_MW[y]['A'].get(r, 0), FAB_MW[y]['B'].get(r, 0)
        row += [f'{a:,}', f'{b:,}', f'{R("F", "A", y).at[r, "Fab_TWh"]:.1f}', f'{R("F", "B", y).at[r, "Fab_TWh"]:.1f}']
    T_alloc.append(row)
T_alloc.append(['합계'] + sum([[f"{sum(FAB_MW[y]['A'].values()):,}", f"{sum(FAB_MW[y]['B'].values()):,}",
                               f"{N('F', 'A', y, 'demand_Fab_TWh'):.1f}", f"{N('F', 'B', y, 'demand_Fab_TWh'):.1f}"] for y in YEARS], []))
T_alloc = pd.DataFrame(T_alloc, columns=['지역', '2035 A (MW)', '2035 B (MW)', '2035 A (TWh)', '2035 B (TWh)',
                                         '2040 A (MW)', '2040 B (MW)', '2040 A (TWh)', '2040 B (TWh)'])


def case_cols(y):
    return [(c, a) for c in CONDS for a in 'AB']


def ind_table(y, rows):
    out = []
    for lab_, k, f in rows:
        out.append([lab_] + [f.format(N(c, a, y, k)) for c, a in case_cols(y)])
    return pd.DataFrame(out, columns=['지표'] + [f'{c}·{a}' for c, a in case_cols(y)])


ROWS_MAIN = [
    ('공급부족 slack (TWh)', 'slack_TWh', '{:.1f}'), ('최대 공급부족 (GW)', 'slack_max_GW', '{:.1f}'),
    ('공급부족 발생시간 (h)', 'slack_hours', '{:,.0f}'),
    ('운영비 (조원/년)', 'op_cost_조', '{:.2f}'), ('추가 발전·저장 투자 (조원/년)', 'inv_gen_storage_조', '{:.2f}'),
    ('추가 망 투자 (조원/년)', 'inv_grid_조', '{:.3f}'), ('시스템 비용 (조원/년)', 'system_cost_조', '{:.2f}'),
    ('전국 총비용 (조원/년, 기존설비 포함)', 'total_cost_조', '{:.2f}'),
    ('PV (GW)', 'PV_GW', '{:.1f}'), ('풍력 (GW)', 'WT_GW', '{:.1f}'), ('ESS (GW / GWh)', 'ESS_GW', '{:.1f}'),
    ('수전해 추가 (GW)', 'Electrolyser_add_GW', '{:.1f}'),
    ('출력제한 (TWh)', 'curtail_TWh', '{:.1f}'), ('출력제한률 (%)', 'curtail_%', '{:.1f}'),
    ('가스 발전 (TWh)', 'GAS_TWh', '{:.1f}'),
    ('CO2 그림자가격 (천원/t)', 'CO2_shadow_천원/t', '{:,.0f}'),
    ('반도체 가중 전력가격 (천원/MWh)', 'price_Fab_loadw', '{:,.1f}'),
    ('송전 혼잡시간 합계 (h)', 'grid_cong_h_sum', '{:,.0f}'), ('송전 수송거리 (TWh·km)', 'grid_TWhkm', '{:,.0f}'),
    ('송전 증설 (GW)', 'grid_added_GW', '{:.1f}'), ('수도권 순수입 (TWh)', 'metro_net_import_TWh', '{:.1f}')]

T_pair = []
for c in CONDS:
    for y in YEARS:
        T_pair.append([COND_KR[c], y, f"{PR(c, y, 'sys_A_조'):.2f}", f"{PR(c, y, 'sys_B_조'):.2f}", f"{PR(c, y, 'd_sys_조'):+.3f}",
                       f"{PR(c, y, 'd_sys_pct'):+.2f}", f"{PR(c, y, 'd_total_pct'):+.3f}", f"{PR(c, y, 'd_op_조'):+.3f}",
                       f"{PR(c, y, 'd_inv_gs_조'):+.3f}", f"{PR(c, y, 'd_inv_grid_조'):+.3f}", f"{PR(c, y, 'moved_TWh'):.1f}",
                       f"{PR(c, y, 'd_per_moved_천원MWh'):+.2f}", f"{PR(c, y, 'd_per_fab_천원MWh'):+.2f}"])
T_pair = pd.DataFrame(T_pair, columns=['조건', '연도', 'A 비용', 'B 비용', 'B−A', '시스템비용 대비 %', '전국 총비용 대비 %',
                                       'Δ운영비', 'Δ발전·저장 투자', 'Δ망 투자', '재배치 전력량 (TWh)',
                                       '재배치 MWh당 (천원)', 'Fab MWh당 (천원)'])


def price_table(y):
    rows = []
    for r in REG:
        row = [REGION_KR[r]]
        for c in ('R', 'RG'):
            for a in 'AB':
                v = R(c, a, y).at[r, 'price_loadw']
                row.append(f'{v:,.1f}')
        rows.append(row)
    for c in ('R', 'RG'):
        pass
    rows.append(['반도체 가중 평균'] + [f"{N(c, a, y, 'price_Fab_loadw'):,.1f}" for c in ('R', 'RG') for a in 'AB'])
    return pd.DataFrame(rows, columns=['지역', 'R·A', 'R·B', 'RG·A', 'RG·B'])


def trade_table(c, y):
    rows = []
    for r in REG:
        ra, rb = R(c, 'A', y).loc[r], R(c, 'B', y).loc[r]
        rows.append([REGION_KR[r], f'{ra.net_import_TWh:+.1f}', f'{rb.net_import_TWh:+.1f}', f'{ra.gross_import_TWh:.1f}',
                     f'{rb.gross_import_TWh:.1f}', f'{ra.gross_export_TWh:.1f}', f'{rb.gross_export_TWh:.1f}',
                     f'{ra.max_net_import_GW:.1f}', f'{rb.max_net_import_GW:.1f}', f'{ra.max_net_export_GW:.1f}',
                     f'{rb.max_net_export_GW:.1f}'])
    return pd.DataFrame(rows, columns=['지역', '순수입 A', '순수입 B', '총수입 A', '총수입 B', '총수출 A', '총수출 B',
                                       '최대 순수입 A (GW)', '최대 순수입 B (GW)', '최대 순수출 A (GW)', '최대 순수출 B (GW)'])


def cong_table(y):
    k = corr[corr.case.str.endswith(y)].groupby('corridor').cong_h.max()
    k = k[k > 100].sort_values(ascending=False).index
    rows = []
    for cr in k:
        row = [kr_corr(cr)]
        for c in CONDS:
            for a in 'AB':
                z = corr[(corr.case == cs(c, a, y)) & (corr.corridor == cr)].iloc[0]
                row.append(f"{z.cong_h:,.0f} ({z['cong_share_%']:.0f}%)")
        z = corr[(corr.case == cs('R', 'B', y)) & (corr.corridor == cr)].iloc[0]
        za = corr[(corr.case == cs('R', 'A', y)) & (corr.corridor == cr)].iloc[0]
        row += [f"{za['util_max_%']:.0f} / {z['util_max_%']:.0f}", f"{kr_dir(za.cong_dir)} / {kr_dir(z.cong_dir)}"]
        rows.append(row)
    return pd.DataFrame(rows, columns=['회랑'] + [f'{c}·{a}' for c in CONDS for a in 'AB'] +
                        ['R 최대이용률 A/B (%)', 'R 혼잡 방향 A/B'])


def exp_table():
    if exp.empty:
        return pd.DataFrame()
    cors = sorted(exp.corridor.unique())
    rows = []
    for cr in cors + ['합계']:
        row = [kr_corr(cr) if cr != '합계' else '합계']
        for y in YEARS:
            for a in 'AB':
                e = exp[exp.case == cs('RG', a, y)]
                e = e if cr == '합계' else e[e.corridor == cr]
                row.append(f"{e.added_GW.sum():.1f} / {e.GWkm.sum():,.0f} / {e.annual_cost_억원.sum():,.0f}" if len(e) else '-')
        rows.append(row)
    return pd.DataFrame(rows, columns=['회랑', '2035 A', '2035 B', '2040 A', '2040 B'])


def supply_table(y):
    rows = []
    for r in REG:
        row = [REGION_KR[r]]
        for c in ('R', 'RG'):
            for a in 'AB':
                z = R(c, a, y).loc[r]
                row.append(f'{z.PV_add_GW:.1f} / {z.WT_add_GW:.1f}')
        za = R('R', 'A', y).loc[r]
        row.append(f'{za.ESS_GW:.1f} / {za.ESS_GWh:.0f}')
        row.append(f"{R('R', 'A', y).at[r, 'curtail_%']:.1f} / {R('R', 'B', y).at[r, 'curtail_%']:.1f}")
        rows.append(row)
    return pd.DataFrame(rows, columns=['지역', 'R·A PV/풍력', 'R·B PV/풍력', 'RG·A PV/풍력', 'RG·B PV/풍력',
                                       'ESS GW/GWh (공통)', 'R 출력제한률 A/B (%)'])


def host_table():
    rows = []
    H = {y: 8784.0 for y in YEARS}
    for y in YEARS:
        for a in 'AB':
            fab = N('F', a, y, 'demand_Fab_TWh')
            sl = N('F', a, y, 'slack_TWh')
            rows.append([y, ALLOC_KR[a], f'{fab:.1f} ({fab * 1e3 / H[y]:.1f})', f'{sl:.1f}',
                         f'{max(fab - sl, 0):.1f} ({max(fab - sl, 0) * 1e3 / H[y]:.1f})',
                         f"{N('R', a, y, 'host_nat_zc_TWh'):.1f} ({N('R', a, y, 'host_nat_zc_avgGW'):.1f})",
                         f"{N('RG', a, y, 'host_nat_zc_TWh'):.1f} ({N('RG', a, y, 'host_nat_zc_avgGW'):.1f})",
                         f"{N('R', a, y, 'host_nat_firm_GW'):.1f}", f"{N('RG', a, y, 'host_nat_firm_GW'):.1f}"])
    return pd.DataFrame(rows, columns=['연도', '배치', 'Fab 수요 TWh (평균 GW)', 'F 공급부족 (TWh)',
                                       'F 수용 가능 Fab TWh (GW)', 'R 추가 무탄소 여력 TWh (GW)',
                                       'RG 추가 무탄소 여력 TWh (GW)', 'R 설비 여유 최소 (GW)', 'RG 설비 여유 최소 (GW)'])


def diag_table():
    rows = []
    for y in YEARS:
        for c in CONDS:
            for a in 'AB':
                k = cs(c, a, y)
                rows.append([k, f"{nat.at[k, 'objective_조']:.2f}", f"{nat.at[k, 'objective_constant_조']:.2f}",
                             f"{nat.at[k, 'penalty_marginal_조']:.2f}", f"{nat.at[k, 'penalty_capacity_조']:.2f}",
                             f"{nat.at[k, 'objective_excl_penalty_조']:.2f}", f"{nat.at[k, 'system_cost_조']:.2f}",
                             f"{nat.at[k, 'slack_TWh']:.2f}", f"{nat.at[k, 'EV_slack_TWh']:.2f}",
                             f"{nat.at[k, 'heat_fallback_TWh']:.2f}"])
    return pd.DataFrame(rows, columns=['실행', '목적함수', '목적함수 상수', '페널티(한계)', '페널티(용량)', '목적함수−페널티',
                                       '시스템 비용', '전력 slack TWh', 'EV slack TWh', '열 보완 TWh'])


# ───────────── Word ─────────────
doc = Document()
st = doc.styles['Normal']
st.font.name = 'Malgun Gothic'; st.font.size = Pt(10)
st.element.rPr.rFonts.set(qn('w:eastAsia'), 'Malgun Gothic')
for sname in ('Heading 1', 'Heading 2', 'Heading 3', 'Title'):
    hs = doc.styles[sname]
    hs.font.name = 'Malgun Gothic'
    hs.element.rPr.rFonts.set(qn('w:eastAsia'), 'Malgun Gothic')
    hs.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
for sec in doc.sections:
    sec.left_margin = sec.right_margin = Cm(2.0)
    sec.top_margin = sec.bottom_margin = Cm(2.0)


def P(text, bold=False, size=None, italic=False, align=None):
    p = doc.add_paragraph()
    r = p.add_run(text); r.bold = bold; r.italic = italic
    if size:
        r.font.size = Pt(size)
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(3)
    return p


def B(items):
    for it in items:
        p = doc.add_paragraph(style='List Bullet')
        if isinstance(it, tuple):
            r = p.add_run(it[0]); r.bold = True
            p.add_run(it[1])
        else:
            p.add_run(it)
        p.paragraph_format.space_after = Pt(1)


def T(df, font=8, caption=None):
    if caption:
        P(caption, bold=True, size=9)
    t = doc.add_table(rows=1, cols=len(df.columns))
    t.style = 'Light Grid Accent 1'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, c in enumerate(df.columns):
        cell = t.rows[0].cells[j]; cell.text = ''
        r = cell.paragraphs[0].add_run(str(c)); r.bold = True; r.font.size = Pt(font)
    for _, row in df.iterrows():
        cells = t.add_row().cells
        for j, c in enumerate(df.columns):
            v = row[c]
            txt = f'{v:,.2f}' if isinstance(v, (float, np.floating)) else str(v)
            cells[j].text = ''
            rr = cells[j].paragraphs[0].add_run(txt); rr.font.size = Pt(font)
            cells[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER if j else WD_ALIGN_PARAGRAPH.LEFT
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def F(name, caption, width=16.5):
    if name not in figs:
        return
    doc.add_picture(figs[name], width=Cm(width))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    P(caption, italic=True, size=8.5, align=WD_ALIGN_PARAGRAPH.CENTER)


def rv(c, a, y, r, col):
    return float(R(c, a, y).at[r, col])


def metro(c, a, y, col='slack_TWh'):
    return rv(c, a, y, 'GGD', col) + rv(c, a, y, 'ICN', col)


def eg(a, y, cr):
    e = exp[(exp.case == cs('RG', a, y)) & (exp.corridor == cr)] if not exp.empty else exp
    return float(e.added_GW.sum()) if len(e) else 0.0


doc.add_heading('신규 반도체 FAB 입지 시나리오별 전력수급·송전망 영향 분석 (WP2 재분석)', 0)
P('정부계획 기반 배치(A) vs 기업설문 기반 배치(B) — 2035·2040년, 공급조건 F·R·RG', size=11)
P(f"작성일: {datetime.now().strftime('%Y-%m-%d')}   |   모형: PyPSA 0.31.1 + CPLEX, 8,784시간 단일연도   |   실행 12회 모두 최적해",
  size=9, italic=True)

doc.add_heading('개요', 1)
P('반도체(Fab) 전력수요의 총량은 같고 지역 배분만 다른 두 배치를 비교하였다. A는 정부계획 기반(서울경기 중심), '
  'B는 기업설문 기반(충북·대전세종충남 중심)이다. 공급 측은 대응 수단이 단계적으로 늘어나는 세 조건(F→R→RG)으로 구성하여, '
  '입지만 바꿨을 때의 운영 영향(F), 현지 전원·저장 보강으로 대응할 때의 비용(R), 송전망 보강까지 허용할 때의 추가 효과(RG)를 구분하였다.')
T(pd.DataFrame([
    ['F: 설비·망 고정', "인터페이스 C1:N24 설비용량으로 모든 발전·저장·링크 고정(확장 불가)", '기준망 고정',
     '입지만 바꿨을 때의 운영·수급 영향'],
    ['R: 전원·저장 보강', 'F 설비 유지 + PV·풍력(잠재량 20% 상한), ESS(저장·충방전), H2 저장, 수전해, 연료전지, 열저장 확장', '기준망 고정',
     '현지 공급과 유연성으로 대응 가능한 범위'],
    ['RG: 망 보강 추가', 'R과 동일', '필요 구간 증설(기존 용량의 3배 이내, 건설비 × 1)', '송전 보강의 추가 효과와 필요 구간']],
    columns=['조건', '발전·저장·유연성', '송전망', '확인할 내용']), caption='표 0-1. 분석 구성 (2 배치 × 3 조건 × 2 연도 = 12회)')

d_sl = {y: N('F', 'B', y, 'slack_TWh') - N('F', 'A', y, 'slack_TWh') for y in YEARS}
doc.add_heading('핵심 메시지', 2)
B([
    ('1. 설비·망이 고정되면(F) 어느 배치든 대규모 공급부족이 생긴다. ',
     f"공급부족은 2035년 {N('F', 'A', '2035', 'slack_TWh'):.0f} TWh, 2040년 {N('F', 'A', '2040', 'slack_TWh'):.0f} TWh로, "
     f"반도체 수요의 {100 * N('F', 'A', '2035', 'slack_TWh') / N('F', 'A', '2035', 'demand_Fab_TWh'):.0f}%·"
     f"{100 * N('F', 'A', '2040', 'slack_TWh') / N('F', 'A', '2040', 'demand_Fab_TWh'):.0f}%에 해당한다. CO2 상한이 구속되어 "
     f"무탄소 공급 부족분이 slack으로 나타나며, 배치를 바꿔도 총량은 거의 같다(B−A {d_sl['2035']:+.1f}, {d_sl['2040']:+.1f} TWh)."),
    ('2. 배치는 부족의 위치를 바꾼다. ',
     f"수도권(서울경기+인천) 공급부족은 2040년 {metro('F', 'A', '2040'):.0f} → {metro('F', 'B', '2040'):.0f} TWh로 줄지만, "
     f"대전세종충남은 {rv('F', 'A', '2040', 'CND', 'slack_TWh'):.0f} → {rv('F', 'B', '2040', 'CND', 'slack_TWh'):.0f} TWh로 늘어난다. "
     f"충북은 두 배치 모두 {rv('F', 'A', '2040', 'CBD', 'slack_TWh'):.0f}~{rv('F', 'B', '2035', 'CBD', 'slack_TWh'):.0f} TWh 부족"
     "(대구경북→충북 회랑 포화)."),
    ('3. 전원·저장 보강(R)으로 필수 수요는 모두 충족되며, 비용 차이는 작다. ',
     f"추가 투자 {N('R', 'A', '2035', 'inv_gen_storage_조'):.1f}조원(2035), {N('R', 'A', '2040', 'inv_gen_storage_조'):.1f}조원(2040)/년. "
     f"B 배치가 {abs(PR('R', '2035', 'd_sys_조')):.2f}·{abs(PR('R', '2040', 'd_sys_조')):.2f}조원/년 저렴"
     f"(시스템 비용의 {abs(PR('R', '2035', 'd_sys_pct')):.1f}·{abs(PR('R', '2040', 'd_sys_pct')):.1f}%, "
     f"재배치 전력량 MWh당 {PR('R', '2035', 'd_per_moved_천원MWh'):+.1f}·{PR('R', '2040', 'd_per_moved_천원MWh'):+.1f}천원)."),
    ('4. 송전망 보강(RG) 수요는 B 배치에서 줄어든다. ',
     f"필요 증설량 2035년 {N('RG', 'A', '2035', 'grid_added_GW'):.1f} → {N('RG', 'B', '2035', 'grid_added_GW'):.1f} GW, "
     f"2040년 {N('RG', 'A', '2040', 'grid_added_GW'):.1f} → {N('RG', 'B', '2040', 'grid_added_GW'):.1f} GW. "
     f"서울경기–대전세종충남 보강(A {eg('A', '2035', 'GGD-CND'):.1f}·{eg('A', '2040', 'GGD-CND'):.1f} GW)이 B에서는 거의 불필요하고, "
     f"강원–대구경북({eg('A', '2040', 'GWD-GBD'):.0f} GW 내외)은 두 배치 공통 보강 구간."),
    ('5. 배치 효과는 비용보다 흐름에서 크다. ',
     f"R 조건 수도권 순수입은 2040년 {N('R', 'A', '2040', 'metro_net_import_TWh'):.0f} → {N('R', 'B', '2040', 'metro_net_import_TWh'):.0f} TWh로 "
     f"절반 이하가 되고, 충북 순수입은 {rv('R', 'A', '2040', 'CBD', 'net_import_TWh'):.0f} → {rv('R', 'B', '2040', 'CBD', 'net_import_TWh'):.0f} TWh로 늘어난다. "
     f"혼잡시간 합계는 {N('R', 'A', '2040', 'grid_cong_h_sum'):,.0f} → {N('R', 'B', '2040', 'grid_cong_h_sum'):,.0f} h."),
])

doc.add_heading('1. 분석 조건', 1)
doc.add_heading('입력과 공통 설정', 2)
B([('입력: ', 'interface_WP2_2035.xlsx, interface_WP2_2040.xlsx (원본 수정 없이 작업 폴더로 복사해 사용)'),
   ('수요: ', "통합 입력의 연도별 수요(인터페이스 B32:H351) 적용. A는 입력값 그대로, B는 지역별 Demand_Fab 평균부하만 교체(시간 패턴 동일, 총량 동일)"),
   ('설비: ', '인터페이스 C1:N24의 기술·지역별 용량으로 고정. 석탄은 지역 합계가 표와 같도록 호기 용량을 비례 조정'),
   ('CO2: ', f"전력 부문 배출 상한(고정) 2035년 {N('F', 'A', '2035', 'CO2_cap_Mt'):.1f} Mt, 2040년 {N('F', 'A', '2040', 'CO2_cap_Mt'):.1f} Mt"),
   ('기타 입력시트 옵션: ', 'EV 고정 충전패턴(B38=Y, 스마트충전 비중 C38=20%), V2G(B39), 석탄 이용률 상한(B41), 재생 잠재량 상한 20%(B42/B43)'),
   ('망 보강(RG): ', 'AC 345kV 2,000 천원/MW·km(최소 30 km), HVDC 3,000 천원/MW·km + 변환소 300,000 천원/MW, 40년·4.5%·O&M 1% 연간화'),
   ('솔버: ', 'CPLEX Barrier(crossover 생략), 수렴 허용오차 1e-6, 12회 모두 optimal')])
doc.add_heading('비용 정의', 2)
B([('운영비: ', '연료·변동비(페널티 제외)'),
   ('추가 발전·저장 투자 / 추가 망 투자: ', '연간화 건설비 × 기준 용량 대비 증설분'),
   ('시스템 비용: ', '운영비 + 추가 투자 (기존 설비 고정비는 상수로 제외, 이전 보고서와 같은 기준)'),
   ('전국 총비용: ', '시스템 비용 + 기존 설비 연간화 고정비 (변화율 산정 기준)'),
   ('재배치 전력량: ', 'A→B로 지역을 옮긴 Fab 전력량 = ½ Σ|B−A| (2035년 '
    f"{PR('R', '2035', 'moved_TWh'):.1f} TWh, 2040년 {PR('R', '2040', 'moved_TWh'):.1f} TWh)"),
   ('인공 페널티(진단): ', '전력 slack 5,000 천원/MWh + 용량비, EV slack, 열 보완 발전 5,000 천원/MWh — 비용 비교에서 제외하고 부록에 별도 기록')])
T(T_alloc, font=7.5, caption='표 1. 지역별 신규 Fab 수요 배분 (평균부하 MW, 연간 TWh)')
F('fig1_fab_allocation.png', '그림 1. 지역별 반도체 수요 — A 정부계획 vs B 기업설문')

for y in YEARS:
    T(ind_table(y, ROWS_MAIN), font=7, caption=f'표 2-{YEARS.index(y) + 1}. {y}년 조건·배치별 주요 지표')

doc.add_heading('2. F 조건: 설비·망 고정 시 운영·수급 영향', 1)
F('fig2_F_slack.png', '그림 2. F 조건 지역별 공급부족 — A vs B')
B([
    ('공급부족 규모: ', f"2035년 {N('F', 'A', '2035', 'slack_TWh'):.1f}/{N('F', 'B', '2035', 'slack_TWh'):.1f} TWh(A/B), "
     f"2040년 {N('F', 'A', '2040', 'slack_TWh'):.1f}/{N('F', 'B', '2040', 'slack_TWh'):.1f} TWh. 최대 {N('F', 'A', '2040', 'slack_max_GW'):.1f} GW, "
     f"연중 {N('F', 'A', '2040', 'slack_hours'):,.0f}시간 발생 — 특정 시간대가 아니라 상시적인 무탄소 에너지 부족"),
    ('원인: ', f"CO2 상한이 구속(그림자가격 약 {N('F', 'A', '2040', 'CO2_shadow_천원/t'):,.0f} 천원/t = slack 페널티가 결정한 값)되고, "
     f"출력제한은 {N('F', 'A', '2040', 'curtail_%'):.1f}%에 불과해 남는 무탄소 전력이 거의 없다. 송전 보강만으로는 해소되지 않는 전국적 부족"),
    ('위치 이동: ', f"수도권 부족 {metro('F', 'A', '2035'):.0f} → {metro('F', 'B', '2035'):.0f} TWh(2035), {metro('F', 'A', '2040'):.0f} → "
     f"{metro('F', 'B', '2040'):.0f} TWh(2040). 대신 대전세종충남이 {rv('F', 'A', '2040', 'CND', 'slack_TWh'):.0f} → "
     f"{rv('F', 'B', '2040', 'CND', 'slack_TWh'):.0f} TWh(최대 {rv('F', 'B', '2040', 'CND', 'slack_max_GW'):.1f} GW)로 증가"),
    ('운영·흐름: ', f"운영비는 사실상 같고(B−A {PR('F', '2035', 'd_op_조'):+.3f}, {PR('F', '2040', 'd_op_조'):+.3f}조원), "
     f"수도권 순수입 {N('F', 'A', '2040', 'metro_net_import_TWh'):.0f} → {N('F', 'B', '2040', 'metro_net_import_TWh'):.0f} TWh, "
     f"혼잡시간 합계 {N('F', 'A', '2040', 'grid_cong_h_sum'):,.0f} → {N('F', 'B', '2040', 'grid_cong_h_sum'):,.0f} h로 감소"),
    ('해석 주의: ', 'slack은 모든 지역에서 같은 비용이므로, 위치는 송전 제약이 정하는 "부족의 출구"이다. '
     'F의 가격·혼잡비용·CO2 그림자가격은 페널티가 결정하므로 R·RG와 직접 비교하지 않는다.')])

doc.add_heading('3. R 조건: 전원·저장 보강으로 대응', 1)
F('fig7_re_additions_2040.png', '그림 3. 2040년 지역별 재생 추가 설치량 — R(a), RG(b)')
T(supply_table('2040'), font=7, caption='표 3. 2040년 지역별 재생 추가 설치(PV/풍력 GW), ESS, 출력제한률')
B([
    ('필수 수요 충족: ', f"공급부족 {N('R', 'A', '2035', 'slack_TWh'):.2f} TWh(2035), {N('R', 'A', '2040', 'slack_TWh'):.2f} TWh(2040)"),
    ('보강 구성: ', f"PV +{N('R', 'A', '2040', 'PV_add_GW'):.0f} GW, 풍력 +{N('R', 'A', '2040', 'WT_add_GW'):.0f} GW, 수전해 +{N('R', 'A', '2040', 'Electrolyser_add_GW'):.1f} GW(2040, A). "
     "ESS·H2 저장은 기준 용량이 이미 커서 추가 투자가 거의 선택되지 않음"),
    ('배치에 따른 차이: ', f"B는 PV 추가가 {N('R', 'A', '2040', 'PV_add_GW') - N('R', 'B', '2040', 'PV_add_GW'):.1f} GW 적고 "
     f"출력제한률 {N('R', 'A', '2040', 'curtail_%'):.1f} → {N('R', 'B', '2040', 'curtail_%'):.1f}%. 투자비 {PR('R', '2040', 'd_inv_gs_조'):+.3f}조원/년(2040)"),
    ('흐름: ', f"수도권 순수입 {N('R', 'A', '2035', 'metro_net_import_TWh'):.0f} → {N('R', 'B', '2035', 'metro_net_import_TWh'):.0f} TWh(2035), "
     f"{N('R', 'A', '2040', 'metro_net_import_TWh'):.0f} → {N('R', 'B', '2040', 'metro_net_import_TWh'):.0f} TWh(2040). "
     f"충북 순수입 {rv('R', 'A', '2040', 'CBD', 'net_import_TWh'):.0f} → {rv('R', 'B', '2040', 'CBD', 'net_import_TWh'):.0f} TWh")])

doc.add_heading('4. RG 조건: 송전망 보강의 추가 효과', 1)
F('fig5_grid_expansion.png', '그림 4. RG 조건 회랑별 증설량 — A vs B')
T(exp_table(), font=7.5, caption='표 4. 회랑별 망 보강 (증설 GW / GW·km / 연간화 투자비 억원)')
sav = {(a, y): N('R', a, y, 'system_cost_조') - N('RG', a, y, 'system_cost_조') for a in 'AB' for y in YEARS}
B([
    ('증설 필요량: ', f"A {N('RG', 'A', '2035', 'grid_added_GW'):.1f} GW·{N('RG', 'A', '2035', 'grid_added_GWkm'):,.0f} GW·km → "
     f"B {N('RG', 'B', '2035', 'grid_added_GW'):.1f} GW·{N('RG', 'B', '2035', 'grid_added_GWkm'):,.0f} GW·km(2035), "
     f"A {N('RG', 'A', '2040', 'grid_added_GW'):.1f} → B {N('RG', 'B', '2040', 'grid_added_GW'):.1f} GW(2040). "
     f"연간 망 투자 {N('RG', 'A', '2040', 'inv_grid_조'):.3f} → {N('RG', 'B', '2040', 'inv_grid_조'):.3f}조원(2040)"),
    ('배치 의존 구간: ', f"서울경기–대전세종충남은 A에서 {eg('A', '2035', 'GGD-CND'):.1f}·{eg('A', '2040', 'GGD-CND'):.1f} GW 필요하나 "
     f"B에서는 {eg('B', '2035', 'GGD-CND'):.1f}·{eg('B', '2040', 'GGD-CND'):.1f} GW — 수도권 반도체 수요가 충청→수도권 송전 보강을 유발"),
    ('공통(no-regret) 구간: ', f"강원–대구경북 {eg('A', '2035', 'GWD-GBD'):.1f}/{eg('B', '2035', 'GWD-GBD'):.1f} GW(2035), "
     f"{eg('A', '2040', 'GWD-GBD'):.1f}/{eg('B', '2040', 'GWD-GBD'):.1f} GW(2040). 경남–광주전남, 광주전남–제주도 두 배치 공통이며, "
     "경남–전북은 2035년에만 공통"),
    ('보강의 가치: ', f"R 대비 시스템 비용 절감 A {sav[('A', '2035')]:.2f}·{sav[('A', '2040')]:.2f}조원, B {sav[('B', '2035')]:.2f}·{sav[('B', '2040')]:.2f}조원(2035·2040). "
     f"재생 출력제한률 {N('R', 'A', '2040', 'curtail_%'):.1f} → {N('RG', 'A', '2040', 'curtail_%'):.1f}%(2040, A), "
     f"혼잡시간 합계 {N('R', 'A', '2040', 'grid_cong_h_sum'):,.0f} → {N('RG', 'A', '2040', 'grid_cong_h_sum'):,.0f} h"),
    ('모형 한계: ', '신규 송전은 조류 제어 가능한 무손실 링크로 근사(KVL 미적용). 실제 경과지·단가 반영 시 재검토 필요')])

doc.add_heading('5. 비용 비교: 입지에 따른 수요당 비용 차이', 1)
F('fig3_cost.png', '그림 5. 조건·배치별 시스템 비용 구성')
T(T_pair, font=6.5, caption='표 5. B−A 비용 차이 (조원/년, %, 천원/MWh) — F는 공급부족이 커서 비용 비교 대상이 아님(진단용)')
F('fig8_cost_diff.png', '그림 6. 조건별 B−A 비용 차이(a)와 재배치 전력량당 비용 차이(b)')
for y in YEARS:
    T(price_table(y), font=7.5, caption=f'표 6-{YEARS.index(y) + 1}. {y}년 지역별 수요가중 전력가격 (천원/MWh) — 입지별 MWh당 공급비용 신호')
B([
    ('전국 비용 영향은 미미: ', f"R·RG에서 B−A는 {PR('R', '2035', 'd_sys_조'):+.3f}~{PR('RG', '2040', 'd_sys_조'):+.3f}조원/년으로 "
     f"전국 총비용의 {min(PR(c, y, 'd_total_pct') for c in ('R', 'RG') for y in YEARS):+.3f}~"
     f"{max(PR(c, y, 'd_total_pct') for c in ('R', 'RG') for y in YEARS):+.3f}%"),
    ('재배치 MWh당: ', f"R {PR('R', '2035', 'd_per_moved_천원MWh'):+.2f}·{PR('R', '2040', 'd_per_moved_천원MWh'):+.2f}, "
     f"RG {PR('RG', '2035', 'd_per_moved_천원MWh'):+.2f}·{PR('RG', '2040', 'd_per_moved_천원MWh'):+.2f} 천원/MWh(2035·2040) — "
     "수요가중 평균 전력가격(약 145~170 천원/MWh)의 1% 미만"),
    ('송전 보강 시 차이 축소: ', 'RG에서는 망 보강으로 지역 간 가격 차가 줄어 B의 비용 이점이 R의 1/3 수준으로 작아짐'),
    ('입지 가격 신호: ', f"2040년 R 조건 반도체 가중 전력가격 {N('R', 'A', '2040', 'price_Fab_loadw'):.1f} → {N('R', 'B', '2040', 'price_Fab_loadw'):.1f} 천원/MWh, "
     f"RG {N('RG', 'A', '2040', 'price_Fab_loadw'):.1f} → {N('RG', 'B', '2040', 'price_Fab_loadw'):.1f}")])

doc.add_heading('6. 지역 수입·수출 구조', 1)
F('fig4_net_import.png', '그림 7. 지역별 연간 순수입 — R·RG × A·B')
for y in YEARS:
    T(trade_table('R', y), font=6.5, caption=f'표 7-{YEARS.index(y) + 1}. {y}년 R 조건 지역별 수입·수출 (TWh, GW) — RG는 엑셀 표 참조')
B([
    ('수도권: ', f"서울경기 순수입 {rv('R', 'A', '2040', 'GGD', 'net_import_TWh'):.0f} → {rv('R', 'B', '2040', 'GGD', 'net_import_TWh'):.0f} TWh, "
     f"최대 순수입 {rv('R', 'A', '2040', 'GGD', 'max_net_import_GW'):.1f} → {rv('R', 'B', '2040', 'GGD', 'max_net_import_GW'):.1f} GW(2040)"),
    ('충청권: ', f"충북 순수입 {rv('R', 'A', '2040', 'CBD', 'net_import_TWh'):.0f} → {rv('R', 'B', '2040', 'CBD', 'net_import_TWh'):.0f} TWh, "
     f"최대 {rv('R', 'A', '2040', 'CBD', 'max_net_import_GW'):.1f} → {rv('R', 'B', '2040', 'CBD', 'max_net_import_GW'):.1f} GW. "
     f"대전세종충남은 순수출({rv('R', 'A', '2040', 'CND', 'net_import_TWh'):+.0f}) → 균형({rv('R', 'B', '2040', 'CND', 'net_import_TWh'):+.0f} TWh)"),
    ('공급 지역: ', f"대구경북·광주전남·부산울산이 주요 순수출 지역(2040 R·B {rv('R', 'B', '2040', 'GBD', 'net_import_TWh'):.0f}, "
     f"{rv('R', 'B', '2040', 'JND', 'net_import_TWh'):.0f}, {rv('R', 'B', '2040', 'BSN', 'net_import_TWh'):.0f} TWh)"),
    ('RG에서의 변화: ', f"망 보강 시 수도권 순수입이 다시 증가(2040 A {N('R', 'A', '2040', 'metro_net_import_TWh'):.0f} → "
     f"{N('RG', 'A', '2040', 'metro_net_import_TWh'):.0f} TWh) — 송전이 수도권 현지 재생 투자를 대체")])

doc.add_heading('7. 핵심 회랑의 혼잡', 1)
F('fig6_congestion_2040.png', '그림 8. 2040년 주요 회랑 혼잡시간')
for y in YEARS:
    T(cong_table(y), font=6.5, caption=f'표 8-{YEARS.index(y) + 1}. {y}년 회랑별 혼잡시간(비율), R 조건 최대 이용률·혼잡 방향')
def ch(c, a, y, cr):
    return float(corr[(corr.case == cs(c, a, y)) & (corr.corridor == cr)].cong_h.iloc[0])


B([('구조적 병목: ', f"대구경북→충북({ch('R', 'A', '2040', 'GBD-CBD'):,.0f}/{ch('R', 'B', '2040', 'GBD-CBD'):,.0f} h, 2040 R A/B)과 "
    f"광주전남→제주는 모든 조건·배치에서 혼잡하며, 망 보강(RG) 후에도 각각 {ch('RG', 'A', '2040', 'GBD-CBD'):,.0f}·"
    f"{ch('RG', 'A', '2040', 'JND-JJD'):,.0f} h가 남음(2040 A). 경남→전북은 R까지 혼잡하나 RG에서 보강으로 대부분 해소"),
   ('배치 의존 구간: ', f"서울경기–대전세종충남 혼잡은 A {ch('R', 'A', '2040', 'GGD-CND'):,.0f} h → B {ch('R', 'B', '2040', 'GGD-CND'):,.0f} h"
    f"(2040 R), RG에서도 {ch('RG', 'A', '2040', 'GGD-CND'):,.0f} → {ch('RG', 'B', '2040', 'GGD-CND'):,.0f} h. "
    f"HVDC 강원→서울경기 혼잡도 A가 더 큼({ch('R', 'A', '2040', 'GWD-GGD(HVDC)'):,.0f} vs {ch('R', 'B', '2040', 'GWD-GGD(HVDC)'):,.0f} h)"),
   ('망 보강 후: ', f"RG 혼잡시간 합계 {N('RG', 'A', '2040', 'grid_cong_h_sum'):,.0f}/{N('RG', 'B', '2040', 'grid_cong_h_sum'):,.0f} h(2040 A/B)로 R 대비 크게 감소")])

doc.add_heading('8. 신규 FAB 수용 규모', 1)
T(host_table(), font=7, caption='표 9. 신규 Fab 수용 규모 (사후 근사)')
B([('F 수용 가능 규모: ', f"설비·망 고정 시 추가 대책 없이 공급 가능한 Fab 수요는 약 {N('F', 'A', '2035', 'demand_Fab_TWh') - N('F', 'A', '2035', 'slack_TWh'):.0f} TWh"
    f"(평균 {(N('F', 'A', '2035', 'demand_Fab_TWh') - N('F', 'A', '2035', 'slack_TWh')) / 8.784:.1f} GW, 2035), "
    f"{N('F', 'A', '2040', 'demand_Fab_TWh') - N('F', 'A', '2040', 'slack_TWh'):.0f} TWh"
    f"(평균 {(N('F', 'A', '2040', 'demand_Fab_TWh') - N('F', 'A', '2040', 'slack_TWh')) / 8.784:.1f} GW, 2040). "
    '공급부족을 신규 수요(Fab)에 귀속한 값으로, 이 규모를 넘으면 무탄소 전원 보강이 필요'),
   ('R·RG 추가 여력: ', '보강 후 남는 출력제한 전력(무탄소)으로 흡수 가능한 추가 수요는 평균 '
    f"{N('R', 'A', '2035', 'host_nat_zc_avgGW'):.1f} GW(2035), {N('R', 'A', '2040', 'host_nat_zc_avgGW'):.1f} GW(2040) 수준 "
    '— 저장 손실·시간 불일치를 무시한 상한값'),
   ('설비 여유(참고): ', '전국 설비 여유의 최소값(화석 포함, CO2 상한 미고려)은 R·RG에서 약 21~24 GW. CO2 상한 때문에 실제 수용 규모는 무탄소 여력이 결정'),
   ('산정 방법: ', '사후 근사. 정확한 수용 한계는 Fab 수요 배율 스윕(추가 실행)으로 확인 가능')])

doc.add_heading('9. 종합 및 정책 시사점', 1)
B([('비용 중립적, 흐름은 크게 다름: ', '전원·저장·망 보강을 허용하면 B 배치의 전국 비용 차이는 0.1% 내외로 미미하나, 수도권 수입 의존과 송전 보강 수요는 뚜렷이 줄어듦'),
   ('충청권 병목: ', 'B 배치에서는 충북·대전세종충남의 수입과 최대 순수입 GW가 커지고, F 조건에서는 대전세종충남에 공급부족이 집중 — 충청권 접속망과 현지 무탄소 공급 계획이 선결 과제'),
   ('수도권 송전 보강: ', 'A 배치는 서울경기–대전세종충남 보강이 필요하고, B 배치는 이를 대부분 대체'),
   ('no-regret 투자: ', '강원–대구경북 등 동해안 연계는 배치와 무관하게 필요한 공통 보강 구간'),
   ('F 공급부족: ', '현재 입력 설비로는 CO2 상한 하에서 반도체 수요를 충족할 수 없음 — 배치 선택 이전에 무탄소 공급 확충이 필요')])

doc.add_heading('부록 A. 진단 항목', 1)
T(diag_table(), font=6.5, caption='표 A-1. 목적함수·인공 페널티 (조원/년, TWh)')
B([('목적함수 상수: ', 'PyPSA가 확장 설비의 기준 용량 고정비를 상수로 분리한 값'),
   ('열 보완 발전: ', '히트펌프 등 열 설비를 표 용량으로 고정하여 서울경기·부산울산·인천에서 열 공급 부족분이 발생(A/B 동일). '
    '현재 코드의 열 보완 단가는 5,000 천원/MWh로, 페널티(한계) 항목의 대부분을 차지하나 배치 비교에는 영향 없음'),
   ('EV slack: ', '모든 실행에서 0')])

doc.add_heading('부록 B. 결과 파일', 1)
B([f"네트워크: results/WP2v1_20261113/{{F|R|RG}}_{{A|B}}_{{연도}}.nc, 실행 로그 run_2035.log·run_2040.log, 용량 확인 capacity_check_*.csv",
   f"지표: {OUT}/national.csv, regional.csv, corridor.csv, expansion.csv, pair_B_minus_A.csv, WP2v1_지표.xlsx",
   '스크립트: run_wp2_v1.py(실행), analyze_wp2_v1.py(지표), make_wp2v1_report.py(보고서)'])

path = os.path.join(OUT, 'WP2v1_입지시나리오_분석보고서.docx')
doc.save(path)
print('저장:', path)
