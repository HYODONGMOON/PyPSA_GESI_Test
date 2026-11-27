"""
2040 A 경로 MGA 민감도(ε = 0.5·1·2·3%) 보고서(Word) + 그림 + 표 생성

선행:
  python run_mga_A2040.py                      # B0 + MGA (B0 재사용 시 --b0-dir, 수렴 문제 시 --barrier-alg 1)
  python analyze_mga.py <B0 폴더> <MGA 폴더> --out reports/mga_A2040_<날짜>
사용법:
  python make_mga_A2040_report.py --dir reports/mga_A2040_<날짜>
"""
import argparse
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

ap = argparse.ArgumentParser()
ap.add_argument('--dir', required=True)
D = ap.parse_args().dir
OUT = D
nat = pd.read_csv(f'{D}/mga_national.csv', index_col=0)
reg = pd.read_csv(f'{D}/mga_regional.csv')
summ = pd.read_csv(f'{D}/mga_summary_all.csv').set_index('case')

REGION_KR = {'BSN': '부산울산', 'CBD': '충북', 'CND': '대전세종충남', 'GBD': '대구경북', 'GGD': '서울경기',
             'GND': '경남', 'GWD': '강원', 'ICN': '인천', 'JBD': '전북', 'JJD': '제주', 'JND': '광주전남'}
REG = ['GGD', 'ICN', 'GWD', 'CBD', 'CND', 'JBD', 'GBD', 'BSN', 'GND', 'JND', 'JJD']
C_PV, C_WT, COL_B0, C_MGA, C_PEN, C_CHP, C_GAS = '#F2B134', '#3C8DBC', '#7F7F7F', '#1F4E79', '#C0392B', '#8E5EA2', '#E07B39'
SHADES = ['#BDD7EE', '#9DC3E6', '#2E75B6', '#1F4E79']

MGA = sorted([c for c in nat.index if c.startswith('MGA-')], key=lambda c: float(c.split('-', 1)[1]))
CASES = ['B0'] + MGA
EPS = {c: float(c.split('-', 1)[1]) for c in MGA}
C_B0 = float(nat.at['B0', 'cost_sys'])
RE_B0 = float(nat.at['B0', 'RE_GW'])
OBJ_B0 = float(summ.at['B0', 'objective_full'])
PEN_B0 = OBJ_B0 / 1e9 - C_B0
R = {c: reg[reg.case == c].set_index('region').reindex(REG) for c in CASES}


def V(c, k):
    return float(nat.at[c, k]) if k in nat.columns else float('nan')


def inc(c):
    return 100 * (V(c, 'cost_sys') / C_B0 - 1)


def dre(c):
    return V(c, 'RE_GW') - RE_B0


def g(c, k):
    return V(c, k) - V('B0', k)


def label(c):
    return 'B0' if c == 'B0' else f'MGA-{EPS[c]:g}'


figs = {}


def save(fig, name):
    p = os.path.join(OUT, name)
    fig.tight_layout()
    fig.savefig(p, dpi=200)
    plt.close(fig)
    figs[name] = p


# ───────────── 그림 ─────────────
prev = ['B0'] + MGA[:-1]
SEG = [f"{(EPS[p] if p != 'B0' else 0):g}→{EPS[c]:g}%" for p, c in zip(prev, MGA)]
red = [V(p, 'RE_GW') - V(c, 'RE_GW') for p, c in zip(prev, MGA)]
mc = [(V(c, 'cost_sys') - V(p, 'cost_sys')) * 1e4 / max(r_, 1e-9) for p, c, r_ in zip(prev, MGA, red)]

fig, ax = plt.subplots(1, 2, figsize=(11, 3.8))
x = [0.0] + [inc(c) for c in MGA]
y = [RE_B0] + [V(c, 'RE_GW') for c in MGA]
ax[0].plot(x, y, '-o', color=C_MGA, label='MGA 최소 설비 경계', zorder=3)
ax[0].scatter([0], [RE_B0], s=70, color=COL_B0, zorder=4, label='B0 (비용 최소)')
for c in MGA:
    ax[0].annotate(f'{dre(c):+.1f} GW', (inc(c), V(c, 'RE_GW')), textcoords='offset points', xytext=(4, 5), fontsize=7.5)
ax[0].set_xlabel('시스템 비용 증가율 (%, B0 대비)'); ax[0].set_ylabel('PV + 풍력 총 설비 (GW)')
ax[0].set_title('(a) 비용 증가 허용률별 최소 재생설비'); ax[0].grid(alpha=0.3); ax[0].legend(fontsize=7.5)
xx = np.arange(len(MGA))
ax[1].bar(xx, mc, color=C_MGA, width=0.6)
for i, (m_, r_) in enumerate(zip(mc, red)):
    ax[1].text(i, m_ * 1.02, f'{m_:,.0f}\n(-{r_:.1f} GW)', ha='center', fontsize=7)
ax[1].set_xticks(xx, SEG, fontsize=7.5)
ax[1].set_ylabel('억원/년 per GW 감축'); ax[1].set_ylim(0, max(mc) * 1.3)
ax[1].set_title('(b) 구간별 재생설비 1 GW 감축당 추가비용'); ax[1].grid(axis='y', alpha=0.3)
save(fig, 'fig1_frontier.png')

fig, ax = plt.subplots(figsize=(9, 3.6))
xx = np.arange(len(CASES))
pv = [V(c, 'PV_GW') for c in CASES]; wt = [V(c, 'WT_GW') for c in CASES]
ax.bar(xx, pv, color=C_PV, label='PV', width=0.6)
ax.bar(xx, wt, bottom=pv, color=C_WT, label='풍력', width=0.6)
for i in range(len(CASES)):
    ax.text(i, pv[i] / 2, f'{pv[i]:.0f}', ha='center', fontsize=7.5)
    ax.text(i, pv[i] + wt[i] / 2, f'{wt[i]:.0f}', ha='center', fontsize=7.5, color='white')
    ax.text(i, pv[i] + wt[i] + 4, f'{pv[i] + wt[i]:.0f}', ha='center', fontsize=8, fontweight='bold')
ax.set_xticks(xx, [label(c) for c in CASES]); ax.set_ylabel('GW'); ax.set_ylim(0, max(np.add(pv, wt)) * 1.2)
ax2 = ax.twinx()
ax2.plot(xx, [V(c, 'curtail_%') for c in CASES], '-o', color=C_PEN, label='출력제한률')
ax2.set_ylabel('출력제한률 (%)'); ax2.set_ylim(0, max(V(c, 'curtail_%') for c in CASES) * 1.6)
h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1 + h2, l1 + l2, fontsize=8, loc='upper right', ncol=3)
ax.set_title('케이스별 PV·풍력 설비와 출력제한률'); ax.grid(axis='y', alpha=0.3)
save(fig, 'fig2_capacity_mix.png')

SHOW = MGA[-3:] if len(MGA) >= 3 else MGA
fig, ax = plt.subplots(1, len(SHOW) + 1, figsize=(13, 3.8), sharey=True)
yy = np.arange(len(REG))[::-1]
for k, c in enumerate(SHOW):
    ax[k].barh(yy + 0.2, R[c].PV_GW - R['B0'].PV_GW, 0.4, color=C_PV, label='PV')
    ax[k].barh(yy - 0.2, R[c].WT_GW - R['B0'].WT_GW, 0.4, color=C_WT, label='풍력')
    ax[k].axvline(0, color='k', lw=0.6); ax[k].grid(axis='x', alpha=0.3)
    ax[k].set_title(f'({chr(97 + k)}) {c} - B0 (GW)'); ax[k].legend(fontsize=7, loc='lower left')
ax[0].set_yticks(yy, [REGION_KR[r] for r in REG])
k = len(SHOW)
for j, c in enumerate(['B0'] + SHOW):
    ax[k].barh(yy + 0.3 - 0.2 * j, 100 * R[c].WT_GW / R[c].WT_max_GW, 0.2, label=c,
               color=([COL_B0] + SHADES[-len(SHOW):])[j])
ax[k].axvline(100, color=C_PEN, ls='--', lw=1); ax[k].set_xlim(0, 115)
ax[k].set_title(f'({chr(97 + k)}) 풍력 설비 / 보급 상한 (%)'); ax[k].legend(fontsize=7, loc='lower right')
ax[k].grid(axis='x', alpha=0.3)
save(fig, 'fig3_regional.png')

items = [('PV 발전', 'PV_TWh'), ('풍력 발전', 'WT_TWh'), ('출력제한', 'curtail_TWh'),
         ('LNG 발전', 'LNG_power_TWh'), ('CHP 발전', 'CHP_power_TWh'), ('연료전지 발전', 'fuelcell_power_TWh'),
         ('EV 충전', 'EV_charge_TWh'), ('V2G 방전', 'V2G_TWh'), ('ESS 충전', 'ESS_charge_TWh')]
fig, ax = plt.subplots(figsize=(11, 3.8))
xx = np.arange(len(items)); wdt = 0.8 / len(MGA)
for j, c in enumerate(MGA):
    ax.bar(xx - 0.4 + wdt * (j + 0.5), [g(c, k_) for _, k_ in items], wdt, label=c, color=SHADES[j % len(SHADES)])
ax.axhline(0, color='k', lw=0.6)
ax.axvspan(-0.5, 2.5, color=C_PV, alpha=0.08); ax.axvspan(2.5, 5.5, color=C_GAS, alpha=0.08)
ax.axvspan(5.5, 8.5, color=C_WT, alpha=0.08)
ax.set_xticks(xx, [n_ for n_, _ in items], fontsize=8)
ax.set_ylabel('B0 대비 변화 (TWh)'); ax.legend(fontsize=8, loc='lower left'); ax.grid(axis='y', alpha=0.3)
ax.set_title('재생설비 감축의 메커니즘: B0 대비 연간 전력 수급 변화')
save(fig, 'fig4_mechanism.png')

groups = [('PV 투자비', ['c_capex_PV']), ('풍력 투자비', ['c_capex_WT']),
          ('가스 연료비(발전기)', ['c_opex_gas']), ('CHP 운전비', ['c_opex_CHP']),
          ('ESS 투자·운전비', ['c_capex_ESS', 'c_capex_ESS_Ch', 'c_capex_ESS_Disch', 'c_opex_ESS_Ch', 'c_opex_ESS_Disch']),
          ('V2G·연료전지 운전비', ['c_opex_EV_V2G', 'c_opex_Fuelcell']),
          ('수소설비 투자비', ['c_capex_Electrolyser', 'c_capex_Fuelcell', 'c_capex_H2_Storage'])]
colors = [C_PV, C_WT, C_GAS, C_CHP, '#2E7D32', '#66BB6A', '#9E9E9E']
fig, ax = plt.subplots(figsize=(10.5, 3.8))
xx = np.arange(len(MGA))
pos = np.zeros(len(MGA)); neg = np.zeros(len(MGA))
for (nm, ks), col in zip(groups, colors):
    vals = np.array([sum(np.nan_to_num(V(c, k_)) - np.nan_to_num(V('B0', k_)) for k_ in ks) for c in MGA])
    base = np.where(vals >= 0, pos, neg)
    ax.bar(xx, vals, 0.6, bottom=base, color=col, label=nm)
    pos += np.where(vals >= 0, vals, 0); neg += np.where(vals < 0, vals, 0)
tot = [V(c, 'cost_sys') - C_B0 for c in MGA]
ax.plot(xx, tot, 'k_', markersize=26, mew=2.5, label='순 비용 증가')
for i, t in enumerate(tot):
    ax.text(i + 0.33, t, f'+{t:.2f}', va='center', fontsize=8)
ax.axhline(0, color='k', lw=0.6)
ax.set_xticks(xx, MGA); ax.set_ylabel('B0 대비 변화 (조원/년)'); ax.grid(axis='y', alpha=0.3)
ax.legend(fontsize=7.5, loc='center left', bbox_to_anchor=(1.01, 0.5)); ax.set_title('비용 구성 변화 (B0 대비)')
save(fig, 'fig5_cost_breakdown.png')


# ───────────── 표 ─────────────
def main_table():
    return pd.DataFrame([{
        '시나리오': label(c),
        '비용 증가 허용률': '—' if c == 'B0' else f'{EPS[c]:g}%',
        '시스템 비용 (조원)': V(c, 'cost_sys'),
        '실제 비용 증가율 (%)': 0.0 if c == 'B0' else inc(c),
        '태양광 GW': V(c, 'PV_GW'), '풍력 GW': V(c, 'WT_GW'),
        'B0 대비 재생 감소 GW': -dre(c),
        'ESS GW/GWh': f"{V(c, 'ESS_GW'):.1f} / {V(c, 'ESS_GWh'):.0f}",
        '출력제한율 (%)': V(c, 'curtail_%')} for c in CASES])


def detail_table():
    return pd.DataFrame([{
        '시나리오': label(c),
        '비용 상한 (조원)': '—' if c == 'B0' else f"{V(c, 'cost_cap') / 1e9:.3f}",
        '1단계 최소 신규 K* (GW)': V(c, 'stage1_K_MW') / 1e3,
        '최종 PV 신규 (GW)': V(c, 'PV_new_GW'), '최종 풍력 신규 (GW)': V(c, 'WT_new_GW'),
        '최종 신규 합계 (GW)': V(c, 'RE_new_GW'),
        '1단계 비용 (조원)': '—' if c == 'B0' else f"{V(c, 'stage1_C_sys') / 1e9:.3f}",
        '2단계 비용 (조원)': V(c, 'cost_sys'),
        '배출량 (Mt)': V(c, 'CO2_Mt'),
        '열보조공급 (TWh)': V(c, 'heat_fallback_TWh')} for c in CASES])


def balance_table(cols):
    items = [('PV 발전량', 'PV_TWh'), ('풍력 발전량', 'WT_TWh'), ('출력제한량', 'curtail_TWh'),
             ('PV 이용률 (%)', 'PV_CF_%'), ('풍력 이용률 (%)', 'WT_CF_%'), ('원자력', 'nuclear_TWh'),
             ('LNG 발전', 'LNG_power_TWh'), ('CHP 발전', 'CHP_power_TWh'), ('CHP 열', 'CHP_heat_TWh'),
             ('가스 연료 총량', 'gas_fuel_TWh'), ('히트펌프 전력 (고정)', 'HP_elec_TWh'),
             ('열보조공급', 'heat_fallback_TWh'), ('수전해 전력 (고정)', 'electrolyser_elec_TWh'),
             ('수소 생산', 'H2_prod_TWh'), ('연료전지 수소 사용', 'H2_fuelcell_TWh'),
             ('외부 수소 공급', 'H2_offtake_TWh'), ('연료전지 비중 (%)', 'H2_fuelcell_share_%'),
             ('연료전지 발전', 'fuelcell_power_TWh'), ('EV 충전 (V1G 포함)', 'EV_charge_TWh'),
             ('V2G 방전', 'V2G_TWh'), ('ESS 충전', 'ESS_charge_TWh'), ('HVDC 수송량', 'HVDC_TWh'),
             ('CO2 잠재가격 (천원/t)', 'CO2_price'), ('부하가중 전력가격 (천원/MWh)', 'EL_price_loadw')]
    df = pd.DataFrame({'항목 (TWh)': [a for a, _ in items]})
    for c in cols:
        df[label(c)] = [V(c, k_) for _, k_ in items]
    return df


def regional_table(cols):
    rows = []
    for r in REG:
        row = {'지역': REGION_KR[r]}
        for c in cols:
            row[f'{label(c)} PV'] = R[c].at[r, 'PV_GW']
            row[f'{label(c)} 풍력'] = R[c].at[r, 'WT_GW']
        row['PV 상한'] = R['B0'].at[r, 'PV_max_GW']
        row['풍력 상한'] = R['B0'].at[r, 'WT_max_GW']
        rows.append(row)
    return pd.DataFrame(rows)


def h2_regional_table(cols):
    rows = []
    for r in REG:
        row = {'지역': REGION_KR[r]}
        for c in cols:
            row[f'{label(c)} 수전해 GW'] = R[c].at[r, 'electrolyser_GW']
            row[f'{label(c)} 수전해 TWh'] = R[c].at[r, 'electrolyser_TWh']
        rows.append(row)
    return pd.DataFrame(rows)


mc_tbl = pd.DataFrame({'구간': SEG, '추가비용 (조원/년)': [V(c, 'cost_sys') - V(p, 'cost_sys') for p, c in zip(prev, MGA)],
                       '재생 감소 (GW)': red, '1 GW 감축당 비용 (억원/년)': mc})
at_cap = lambda c, t: [REGION_KR[r] for r in REG if R[c].at[r, f'{t}_GW'] >= 0.995 * R[c].at[r, f'{t}_max_GW']]

TBL = {'표1_결과요약': main_table(), '표2_단계별상세': detail_table(), '표3_구간효율': mc_tbl,
       '표4_수급변화': balance_table(CASES), '표5_지역별설비': regional_table(CASES),
       '표6_지역별수전해': h2_regional_table(CASES)}
with pd.ExcelWriter(os.path.join(OUT, 'MGA_A2040_분석_표.xlsx')) as xw:
    for k_, v in TBL.items():
        v.to_excel(xw, sheet_name=k_, index=False)
    nat.T.to_excel(xw, sheet_name='전국_전체지표')
    reg.to_excel(xw, sheet_name='지역_전체지표', index=False)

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
        if not it:
            continue
        p = doc.add_paragraph(style='List Bullet')
        if isinstance(it, tuple):
            r = p.add_run(it[0]); r.bold = True
            p.add_run(it[1])
        else:
            p.add_run(it)
        p.paragraph_format.space_after = Pt(1)


def T(df, font=8, caption=None, fmt='{:,.2f}'):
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
            txt = fmt.format(v) if isinstance(v, (float, np.floating)) else str(v)
            cells[j].text = ''
            rr = cells[j].paragraphs[0].add_run(txt); rr.font.size = Pt(font)
            cells[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER if j else WD_ALIGN_PARAGRAPH.LEFT
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def F(name, caption, width=16.5):
    doc.add_picture(figs[name], width=Cm(width))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    P(caption, italic=True, size=8.5, align=WD_ALIGN_PARAGRAPH.CENTER)


def H(text, lv):
    doc.add_heading(text, lv)


mL = MGA[-1]
m1 = 'MGA-1' if 'MGA-1' in MGA else MGA[0]
m05 = MGA[0]
eps_txt = '·'.join(f'{EPS[c]:g}' for c in MGA)

doc.add_heading('2040년 A 경로 MGA 민감도 분석', 0)
P(f'비용 증가 허용률 {eps_txt}%에서 태양광·풍력 신규 설비 최소화', size=12)
P(f'작성일: {datetime.now():%Y-%m-%d}   |   모형: PyPSA 0.31.1 + linopy + CPLEX Barrier, 8,784시간 단일연도', size=9)

H('개요', 1)
P('기준 결과(results/20261117/A_2040)의 비용 최적해(B0)에서 시스템 비용을 조금 더 허용할 때 태양광·풍력 신규 설비를 '
  '얼마나 줄일 수 있는지와, 그 대안이 어떤 설비·운영 구성인지를 확인한다. 방법은 이전 MGA 분석과 같다. 비용 상한 '
  'C ≤ (1+ε)·C_B0 아래에서 PV·풍력 신규 용량을 최소화한 뒤(1단계), 같은 용량 수준에서 비용을 다시 최소화한다(2단계).')
T(pd.DataFrame([
    ['기준 결과', 'results/20261117/A_2040/optimization_result_20261118_123700.nc (목적함수 70.5322조원)'],
    ['입력', '현재 interface. 기준 결과 실행 후 바뀐 풍력 투자비와 V2G 용량만 기준 결과 값으로 맞춤(메모리, 파일 미수정)'],
    ['주요 조건', '히트펌프 전력 27.6 TWh·수전해 전력 33.5 TWh 고정(입력시트 B48·B49), V1G 30%, DC 수요 −50%, '
                '재생에너지 지역별 보급 상한(잠재량 20%), ESS 충전·방전 용량 연동'],
    ['B0', f"비용 최소화, 전력 slack 0 고정. 목적함수 {OBJ_B0 / 1e9:.4f}조원(기준 결과 대비 "
           f"{100 * (OBJ_B0 / 1e9 / 70.5322 - 1):+.3f}%)으로 기준 결과를 재현"],
    ['MGA-ε', f'ε = {eps_txt}% — 모든 케이스가 B0 비용을 기준으로 별도 실행'],
    ['대체 목적함수', 'Σ(태양광 + 풍력) 신규 용량 [GW] 최소화 (11개 지역 × 2기술 = 22개 확장 설비)'],
    ['비용 정의', f'PyPSA 목적함수 − 열·수소 보조공급 페널티. B0 페널티 {PEN_B0:.2f}조원을 빼 C_B0 = {C_B0:.4f}조원'],
], columns=['항목', '내용']), font=8, caption='표 0-1. 분석 구성')

H('핵심 결과', 2)
B([('1. 비용을 조금 더 허용하면 재생설비를 줄일 수 있다. ',
    f"MGA-{EPS[m05]:g}에서 PV·풍력 총설비가 {RE_B0:.1f} → {V(m05, 'RE_GW'):.1f} GW로 {-dre(m05):.1f} GW 줄어든다"
    f"(추가비용 {V(m05, 'cost_sys') - C_B0:.2f}조원/년). "
    + ', '.join(f"{EPS[c]:g}%는 {-dre(c):.1f} GW" for c in MGA[1:]) + ' 감소한다.'),
   ('2. 감축 효율은 구간별로 다르다. ',
    '1 GW 감축당 추가비용은 ' + ', '.join(f"{s} 구간 {m_:,.0f}억원/년" for s, m_ in zip(SEG, mc)) + '이다.'),
   ('3. 설비 구성 변화. ',
    f"MGA-{EPS[mL]:g}에서 PV {g(mL, 'PV_GW'):+.1f} GW, 풍력 {g(mL, 'WT_GW'):+.1f} GW. "
    f"풍력 이용률({V('B0', 'WT_CF_%'):.1f}%)이 PV({V('B0', 'PV_CF_%'):.1f}%)보다 높아 같은 발전량을 적은 GW로 얻는다. "
    f"보급 상한에 닿은 지역이 많아(B0 PV 상한 도달: {', '.join(at_cap('B0', 'PV')) or '없음'}; "
    f"풍력 상한 도달: {', '.join(at_cap('B0', 'WT')) or '없음'}) 풍력 전환 여지는 지역 상한에 제약된다."),
   ('4. 출력제한과 저장. ',
    f"출력제한률 {V('B0', 'curtail_%'):.1f}% → MGA-{EPS[mL]:g} {V(mL, 'curtail_%'):.1f}%, "
    f"ESS 저장용량 {V('B0', 'ESS_GWh'):.0f} → {V(mL, 'ESS_GWh'):.0f} GWh, ESS 충전 {g(mL, 'ESS_charge_TWh'):+.1f} TWh."),
   ('5. 수소. ',
    f"수전해 전력은 33.5 TWh로 고정되어 수소 생산({V('B0', 'H2_prod_TWh'):.2f} TWh)은 모든 케이스에서 같다. "
    f"연료전지 비중은 B0 {V('B0', 'H2_fuelcell_share_%'):.1f}% → MGA-{EPS[mL]:g} {V(mL, 'H2_fuelcell_share_%'):.1f}%, "
    f"수전해 설비는 {V('B0', 'electrolyser_GW'):.1f} → {V(mL, 'electrolyser_GW'):.1f} GW이다."),
   ('6. 열보조공급 페널티가 크다. ',
    f"히트펌프 전력을 27.6 TWh로 고정한 결과 열수요 일부를 히트펌프·CHP로 채우지 못해 열보조공급이 "
    f"{V('B0', 'heat_fallback_TWh'):.2f} TWh 쓰이고, 페널티가 목적함수의 {100 * PEN_B0 / (OBJ_B0 / 1e9):.0f}%({PEN_B0:.1f}조원)를 차지한다. "
    'MGA에서는 지역별 열보조공급을 B0 이하로 제한해 이 경로로 비용을 우회하지 못하게 하였다.')])
T(main_table(), font=8, caption='표 0-2. 결과 요약')
F('fig1_frontier.png', '그림 1. 비용 증가 허용률별 최소 재생설비 경계(a)와 구간별 1 GW 감축당 추가비용(b)')

doc.add_page_break()
H('1. 분석 방법', 1)
H('1.1 기준 결과 재현', 2)
B([('입력 대조: ', '현재 interface로 만든 네트워크를 기준 결과의 입력과 항목별로 대조하였다(발전기·링크·저장·선로의 용량·비용·효율, '
    '부하 시계열, 시간별 출력 상한). 기준 결과 실행 뒤 interface에서 풍력 연간화 투자비(319,908 → 336,746천원/MW)와 '
    'V2G 용량(합계 961 MW → 약 2.27배)이 바뀌어 있어, 이 두 항목만 기준 결과 값으로 맞췄다. 그 밖의 차이는 없다'
    '(DR 시간별 상한은 최적화 직전에 같은 방식으로 설정되므로 차이가 아님).'),
   ('B0 재현: ', f"B0 목적함수 {OBJ_B0 / 1e9:.4f}조원으로 기준 결과(70.5322조원)와 "
    f"{100 * abs(OBJ_B0 / 1e9 / 70.5322 - 1):.3f}% 차이이다(내부점법 수렴 허용오차 수준). 전력 slack은 0으로 고정하였다.")])
H('1.2 단계별 계산', 2)
B([('MGA 1단계: ', 'C ≤ (1+ε)·C_B0 제약을 추가하고 목적함수를 태양광·풍력 신규 용량 합계 최소화로 교체한다. 결과 K*는 그 비용 한도에서 가능한 최소 신규 용량이다.'),
   ('MGA 2단계: ', '신규 용량 ≤ K*(1+10⁻⁴) 제약을 두고 원래 비용을 다시 최소화한다. 보고하는 비용은 2단계 값이다.'),
   ('기준 고정: ', '모든 케이스는 같은 B0 입력에서 따로 실행하며, 상한은 항상 B0 비용 기준이다.')])
H('1.3 공통 제약과 구현', 2)
B([('사용자 정의 제약 보존: ', 'PyPSA_GUI.optimize_network를 그대로 호출하고, 그 안의 제약(CO2 통합, DR, DC/Fab RE 조달, 석탄 이용률, '
    'ESS 충전·방전 용량 연동, 히트펌프·수전해 연간 전력소비) 뒤에 MGA 제약과 목적함수 교체만 덧붙였다.'),
   ('보조공급: ', '열·수소 보조공급 페널티는 시스템 비용에서 제외하고, MGA 단계에서는 지역별 열보조공급량을 B0 이하로 제한하였다.'),
   ('수소: ', '수전해 전력 합계는 33.5 TWh로 고정되고, 설비 위치·운전 시점과 생산 수소의 용도(연료전지 또는 외부 공급)는 최적화로 정해진다.')])
H('1.4 수치 처리', 2)
B([('Barrier 시작점: ', 'MGA 1단계는 기본 설정(barrier.algorithm 3)에서 수렴하지 않았다(지난 2040 ESS −30% MGA와 같은 증상). '
    '이전 2035년 MGA와 같이 시작점 알고리즘만 1(infeasibility-estimate start)로 바꿔 풀었다. 문제 정의는 동일하다.'),
   ('수렴: ', f"모든 단계가 정상(optimal) 종료된 해이다. 2단계 비용이 상한을 최대 {max(inc(c) - EPS[c] for c in MGA):.3f}%p 넘는 것은 "
    '내부점법 허용오차 수준이다.')])
T(detail_table(), font=7.5, caption='표 1-1. 단계별 상세 결과')

doc.add_page_break()
H('2. 비용 허용률별 최소 재생설비', 1)
F('fig2_capacity_mix.png', '그림 2. 케이스별 PV·풍력 설비와 출력제한률')
B([('감소 구성: ', f"PV 신규 {V('B0', 'PV_new_GW'):.1f} → {V(mL, 'PV_new_GW'):.1f} GW, 풍력 신규 {V('B0', 'WT_new_GW'):.1f} → "
    f"{V(mL, 'WT_new_GW'):.1f} GW (MGA-{EPS[mL]:g}). PV 감소분의 일부를 풍력이 대신한다."),
   ('체감: ', f"첫 구간(0→{EPS[m05]:g}%)의 1 GW 감축당 비용은 {mc[0]:,.0f}억원/년이고, 마지막 구간({SEG[-1]})은 {mc[-1]:,.0f}억원/년으로 "
    f"{mc[-1] / mc[0]:.1f}배이다."),
   ('출력제한: ', f"{V('B0', 'curtail_%'):.1f}% → " + ' → '.join(f"{label(c)} {V(c, 'curtail_%'):.1f}%" for c in MGA)
    + f". PV 출력제한 {V('B0', 'PV_curtail_TWh'):.1f} → {V(mL, 'PV_curtail_TWh'):.1f} TWh, "
      f"풍력 출력제한 {V('B0', 'WT_curtail_TWh'):.1f} → {V(mL, 'WT_curtail_TWh'):.1f} TWh.")])
T(mc_tbl, font=8, caption='표 2-1. 구간별 재생설비 감축 효율')

doc.add_page_break()
H('3. 감축 메커니즘', 1)
F('fig4_mechanism.png', '그림 3. B0 대비 연간 전력 수급 변화')
B([('PV→풍력: ', f"풍력 투자비는 PV보다 비싸지만 이용률이 높아(B0 풍력 {V('B0', 'WT_CF_%'):.1f}%, PV {V('B0', 'PV_CF_%'):.1f}%), "
    f"GW를 줄이는 것이 목표가 되면 풍력이 유리해진다. MGA-{EPS[mL]:g}에서 PV 투자비 {g(mL, 'c_capex_PV'):+.2f}조원, "
    f"풍력 투자비 {g(mL, 'c_capex_WT'):+.2f}조원으로 풍력 투자비 증가가 더 크다(그림 4)."),
   ('잉여전력 순환 감소: ', f"PV 잉여가 줄어 출력제한({g(mL, 'curtail_TWh'):+.1f} TWh), ESS 충전({g(mL, 'ESS_charge_TWh'):+.1f} TWh), "
    f"V2G 방전({g(mL, 'V2G_TWh'):+.1f} TWh)이 함께 줄고, 재생 발전량도 {-(g(mL, 'PV_TWh') + g(mL, 'WT_TWh')):.1f} TWh 덜 필요하다 (MGA-{EPS[mL]:g})."),
   ('ESS: ', f"ESS는 모든 케이스에서 기존 설비({V('B0', 'ESS_GW'):.1f} GW / {V('B0', 'ESS_GWh'):.0f} GWh)와 거의 같고, "
    f"신규 저장용량은 {V(mL, 'ESS_new_GWh'):.1f} GWh 수준이다. ESS 확대는 설비 감축 수단으로 선택되지 않았다."),
   ('가스·열: ', f"CO2 상한({V('B0', 'CO2_Mt'):.2f} Mt)이 구속되어 가스 연료 총량({V('B0', 'gas_fuel_TWh'):.0f} TWh)은 그대로이다. "
    f"CHP 열은 {V('B0', 'CHP_heat_TWh'):.1f} → {V(mL, 'CHP_heat_TWh'):.1f} TWh로 거의 변하지 않는다. 히트펌프 전력이 고정되어 있어 "
    '이전 분석에서 보였던 CHP-히트펌프 대체 경로는 나타나지 않는다.'),
   ('수소: ', f"수소 생산은 {V('B0', 'H2_prod_TWh'):.2f} TWh로 같고, 연료전지 사용이 {V('B0', 'H2_fuelcell_TWh'):.2f} → "
    f"{V(mL, 'H2_fuelcell_TWh'):.2f} TWh로 늘어 외부 공급이 그만큼 준다. 수전해 설비는 {V('B0', 'electrolyser_GW'):.1f} → "
    f"{V(mL, 'electrolyser_GW'):.1f} GW로 늘어난다(전력소비량은 고정, 운전 시간대가 재생 출력 변화에 맞춰 조정됨).")])
T(balance_table(CASES), font=7.5, caption='표 3-1. 전력·열·수소·가스 수급 (TWh)', fmt='{:,.1f}')
F('fig5_cost_breakdown.png', '그림 4. B0 대비 비용 구성 변화')
B([('가격 지표 해석 주의: ', 'MGA 2단계에서는 신규 재생 용량 상한이 구속되므로 CO2 잠재가격과 전력가격이 B0와 달라진다. '
    '이는 재생 확대를 인위적으로 제한한 데 따른 잠재가격이며 시장 가격 전망으로 해석하면 안 된다.')])

doc.add_page_break()
H('4. 지역별 설비 변화', 1)
F('fig3_regional.png', '그림 5. 지역별 PV·풍력 변화와 풍력 보급 상한 대비 설비 비율')
dPV = (R[mL].PV_GW - R['B0'].PV_GW).sort_values()
dWT = (R[mL].WT_GW - R['B0'].WT_GW).sort_values(ascending=False)
B([('PV 감소: ', ', '.join(f"{REGION_KR[r]} {R['B0'].at[r, 'PV_GW']:.1f} → {R[mL].at[r, 'PV_GW']:.1f} GW"
                          for r in dPV.index[:3] if dPV[r] < -0.1) + f" (MGA-{EPS[mL]:g})."),
   ('풍력 증가: ', ', '.join(f"{REGION_KR[r]} {R['B0'].at[r, 'WT_GW']:.1f} → {R[mL].at[r, 'WT_GW']:.1f} GW"
                           for r in dWT.index[:3] if dWT[r] > 0.1) + '.'),
   ('보급 상한: ', f"B0에서 이미 풍력 상한에 닿은 지역({', '.join(at_cap('B0', 'WT'))})은 풍력을 더 늘릴 수 없다. "
    f"MGA-{EPS[mL]:g}에서 풍력 상한 도달 지역은 {', '.join(at_cap(mL, 'WT'))}이다. 풍력 전환 여지는 지역 보급 상한에 제약된다.")])
T(regional_table(CASES), font=6.5, caption='표 4-1. 지역별 PV·풍력 설비 (GW)', fmt='{:,.1f}')
T(h2_regional_table(['B0', mL]), font=7, caption='표 4-2. 지역별 수전해 설비와 전력소비', fmt='{:,.2f}')

doc.add_page_break()
H('5. 종합 및 한계', 1)
B([('정책 메시지: ', f"시스템 비용 +{inc(m05):.1f}%(약 {V(m05, 'cost_sys') - C_B0:.2f}조원/년)로 {-dre(m05):.0f} GW, "
    f"+{inc(m1):.1f}%(약 {V(m1, 'cost_sys') - C_B0:.2f}조원/년)로 {-dre(m1):.0f} GW, "
    f"+{inc(mL):.1f}%(약 {V(mL, 'cost_sys') - C_B0:.2f}조원/년)로 {-dre(mL):.0f} GW를 줄일 수 있다."),
   ('한계: ', '① 단일연도(2040) 최적화이다. ② 대체 목적함수는 PV와 풍력 GW를 같은 가중치로 본다. '
    '③ MGA 대안의 가격 지표는 잠재가격이다. ④ 열보조공급 페널티가 커서, 히트펌프 고정량과 열수요의 정합성 점검이 필요하다.')])

doc.add_page_break()
H('부록. 산출 파일과 실행 방법', 1)
B(['결과 폴더: results/mga_sweep_A2040_* (B0.nc, MGA-*.nc, mga_summary.csv)',
   f'분석 표: {OUT}/MGA_A2040_분석_표.xlsx',
   '실행: run_mga_A2040.py --eps 0.5 1 2 3 (B0) / --b0-dir <B0 폴더> --barrier-alg 1 (MGA), analyze_mga.py, make_mga_A2040_report.py'])

path = os.path.join(OUT, 'MGA_A2040_민감도분석_보고서.docx')
doc.save(path)
print(f'완료: {path}')
pd.set_option('display.width', 250)
print(main_table().round(3).to_string(index=False))
print(mc_tbl.round(1).to_string(index=False))
print(balance_table(CASES).round(2).to_string(index=False))
