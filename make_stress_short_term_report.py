"""
2030 단기 스트레스 테스트 보고서(Word) + 그림 + 표 생성

선행:
  python run_stress_short_term.py
  python analyze_stress_short_term.py --dir results/stress_short_term_<시각> --out reports/stress_short_term_<날짜>
사용법:
  python make_stress_short_term_report.py --dir reports/stress_short_term_<날짜> --result results/stress_short_term_<시각>
"""
import argparse
import json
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
ap.add_argument('--result', required=True)
A = ap.parse_args()
OUT = A.dir

M = pd.read_csv(f'{OUT}/stress_metrics.csv').set_index('case')
RG = pd.read_csv(f'{OUT}/stress_regional.csv')
CR = pd.read_csv(f'{OUT}/stress_corridor.csv')
COND = {c: json.load(open(os.path.join(A.result, c, 'applied_conditions.json'), encoding='utf-8')) for c in M.index}

REGION_KR = {'BSN': '부산울산', 'CBD': '충북', 'CND': '대전세종충남', 'GBD': '대구경북', 'GGD': '서울경기',
             'GND': '경남', 'GWD': '강원', 'ICN': '인천', 'JBD': '전북', 'JJD': '제주', 'JND': '광주전남'}
REG = ['GGD', 'ICN', 'GWD', 'CBD', 'CND', 'JBD', 'GBD', 'BSN', 'GND', 'JND', 'JJD']
CASES = list(M.index)
LABEL = {'0_base': '기준', '1.1_demand': '1.1 수요', '1.2_demand_SC': '1.2 수요+SC', '2.1_delay': '2.1 지연',
         '2.2_delay_SC': '2.2 지연+SC', '2.3_delay_flex': '2.3 지연+유연', '2.4_delay_SC_flex': '2.4 지연+SC+유연',
         '3.1_RE': '3.1 재생', '3.2_RE_SC': '3.2 재생+SC', '3.3_RE_SC_flex': '3.3 재생+SC+유연'}
DESC = {'0_base': '현재 interface 그대로',
        '1.1_demand': '지역별 Demand_EL 교체', '1.2_demand_SC': '1.1 + 섹터커플링 확대',
        '2.1_delay': '송전망 2년 지연', '2.2_delay_SC': '2.1 + 섹터커플링 확대',
        '2.3_delay_flex': '2.1 + 전력망 유연 운영', '2.4_delay_SC_flex': '2.1 + 섹터커플링 + 유연 운영',
        '3.1_RE': '지역별 PV 확대', '3.2_RE_SC': '3.1 + 섹터커플링 확대', '3.3_RE_SC_flex': '3.2 + 전력망 유연 운영'}
B = '0_base'


def V(c, k):
    return float(M.at[c, k])


def d(c, k, ref=B):
    return V(c, k) - V(ref, k)


def pct(c, ref=B):
    return 100 * (V(c, 'cost_sys') / V(ref, 'cost_sys') - 1)


def reg(case, col):
    return RG[RG.case == case].set_index('region')[col].reindex(REG)


def corr(case, name, col='congested_h'):
    s = CR[(CR.case == case) & (CR.corridor == name)][col]
    return float(s.iloc[0]) if len(s) else 0.0


def price_mainland(case):
    return float(reg(case, 'EL_price').drop('JJD').mean())


COL = {'coal': '#595959', 'gas': '#E07B39', 'CHP': '#8E5EA2', 'solar': '#F2B134', 'nuclear': '#2E75B6',
       'other': '#BFBFBF', 'opex_gen': '#E07B39', 'opex_link': '#8E5EA2', 'capex_new': '#1F4E79'}
figs = {}


def save(fig, name):
    p = os.path.join(OUT, name)
    fig.tight_layout()
    fig.savefig(p, dpi=200)
    plt.close(fig)
    figs[name] = p


# ───────────── 그림 ─────────────
sens = [c for c in CASES if c != B]
x = np.arange(len(sens))

fig, ax = plt.subplots(figsize=(11, 3.8))
bottom_p, bottom_n = np.zeros(len(sens)), np.zeros(len(sens))
for k, lab in (('opex_gen', '발전 연료·운영비'), ('opex_link', 'CHP 등 링크 운영비'), ('capex_new', '신규 저장설비 투자비')):
    v = np.array([d(c, k) for c in sens])
    b = np.where(v >= 0, bottom_p, bottom_n)
    ax.bar(x, v, 0.6, bottom=b, color=COL[k], label=lab)
    bottom_p += np.clip(v, 0, None); bottom_n += np.clip(v, None, 0)
tot = np.array([d(c, 'cost_sys') for c in sens])
ax.scatter(x, tot, color='k', zorder=5, s=18, label='합계')
for i, t in enumerate(tot):
    ax.annotate(f'{t:+.2f}\n({pct(sens[i]):+.1f}%)', (i, t), textcoords='offset points',
                xytext=(0, 8 if t >= 0 else -22), ha='center', fontsize=7.5)
ax.axhline(0, color='k', lw=0.6)
ax.set_xticks(x, [LABEL[c] for c in sens], rotation=20, ha='right')
ax.set_ylabel('기준 대비 비용 변화 (조원/년)')
ax.legend(fontsize=8, ncol=4, loc='upper left')
ax.set_ylim(min(bottom_n.min(), tot.min()) - 1.0, max(bottom_p.max(), tot.max()) + 1.2)
save(fig, 'fig1_cost.png')

fig, ax = plt.subplots(figsize=(11, 3.8))
groups = [('coal', 'gen_coal_TWh', '석탄'), ('gas', 'gen_gas_TWh', 'LNG 발전'), ('CHP', 'gen_CHP_TWh', 'CHP'),
          ('solar', 'gen_solar_TWh', '태양광'), ('nuclear', 'gen_nuclear_TWh', '원자력')]
bottom_p, bottom_n = np.zeros(len(sens)), np.zeros(len(sens))
for key, col, lab in groups:
    v = np.array([d(c, col) for c in sens])
    b = np.where(v >= 0, bottom_p, bottom_n)
    ax.bar(x, v, 0.6, bottom=b, color=COL[key], label=lab)
    bottom_p += np.clip(v, 0, None); bottom_n += np.clip(v, None, 0)
ax.axhline(0, color='k', lw=0.6)
ax.set_xticks(x, [LABEL[c] for c in sens], rotation=20, ha='right')
ax.set_ylabel('기준 대비 발전량 변화 (TWh)')
ax.legend(fontsize=8, ncol=5, loc='upper left')
ax.set_ylim(bottom_n.min() - 2, bottom_p.max() + 5)
save(fig, 'fig2_mix.png')

fig, ax = plt.subplots(1, 2, figsize=(11, 3.8))
sel = [B, '2.1_delay', '2.3_delay_flex', '3.1_RE', '3.3_RE_SC_flex']
shade = ['#7F7F7F', '#C0392B', '#E6A0A0', '#F2B134', '#1F4E79']
w_ = 0.16
for i, c in enumerate(sel):
    cur = reg(c, 'PV_curtail_TWh') + reg(c, 'WT_curtail_TWh')
    ax[0].bar(np.arange(len(REG)) + (i - 2) * w_, cur.values, w_, color=shade[i], label=LABEL[c])
ax[0].set_xticks(range(len(REG)), [REGION_KR[r] for r in REG], rotation=45, ha='right')
ax[0].set_ylabel('출력제한 (TWh)')
ax[0].set_title('(a) 지역별 재생에너지 출력제한', fontsize=9)
ax[0].legend(fontsize=7)
KEYC = ['JBD-CND', 'GGD-CND', 'GBD-CBD', 'GND-JND', 'GND-JBD', 'GWD-HVDC']
for i, c in enumerate(sel):
    ax[1].bar(np.arange(len(KEYC)) + (i - 2) * w_, [corr(c, k) for k in KEYC], w_, color=shade[i], label=LABEL[c])
ax[1].set_xticks(range(len(KEYC)), KEYC, rotation=30, ha='right')
ax[1].set_ylabel('혼잡 시간 (h/년, 용량의 99% 이상)')
ax[1].set_title('(b) 주요 송전 구간 혼잡 시간', fontsize=9)
save(fig, 'fig3_grid.png')

fig, ax = plt.subplots(1, 2, figsize=(11, 3.6))
hs = reg('1.2_demand_SC', 'H_Storage_added_GWh')
ax[0].bar([REGION_KR[r] for r in REG], hs.values, color='#8E5EA2')
ax[0].set_ylabel('신규 열저장 (GWh)')
ax[0].set_title('(a) 섹터커플링 확대 시 지역별 신규 열저장 (1.2)', fontsize=9)
ax[0].tick_params(axis='x', rotation=45)
pairs = [('1.1_demand', '1.2_demand_SC'), ('2.1_delay', '2.2_delay_SC'), ('3.1_RE', '3.2_RE_SC')]
items = [('heat_fallback_TWh', '열 보조공급'), ('gen_CHP_TWh', 'CHP 발전'), ('gen_gas_TWh', 'LNG 발전'),
         ('curtail_TWh', '출력제한')]
xx = np.arange(len(items))
for i, (a, b_) in enumerate(pairs):
    ax[1].bar(xx + (i - 1) * 0.25, [d(b_, k, a) for k, _ in items], 0.25, label=f'{LABEL[b_]} - {LABEL[a]}',
              color=['#9DC3E6', '#2E75B6', '#1F4E79'][i])
ax[1].axhline(0, color='k', lw=0.6)
ax[1].set_xticks(xx, [l for _, l in items])
ax[1].set_ylabel('변화 (TWh)')
ax[1].set_title('(b) 섹터커플링 확대에 따른 변화', fontsize=9)
ax[1].legend(fontsize=7)
save(fig, 'fig4_sector.png')


# ───────────── 표 ─────────────
def main_table():
    rows = []
    for c in CASES:
        rows.append([LABEL[c], V(c, 'cost_sys'), d(c, 'cost_sys'), pct(c), V(c, 'curtail_%'), V(c, 'gen_coal_TWh'),
                     V(c, 'gen_gas_TWh'), V(c, 'gen_CHP_TWh'), V(c, 'gen_solar_TWh'), V(c, 'heat_fallback_TWh'),
                     V(c, 'power_slack_TWh'), price_mainland(c)])
    return pd.DataFrame(rows, columns=['케이스', '비용(조원)', '증감(조원)', '증감(%)', '출력제한(%)', '석탄', 'LNG', 'CHP',
                                       '태양광', '열보조', '제주부족', '육지가격'])


def cost_table():
    rows = [[LABEL[c], V(c, 'opex_gen'), V(c, 'opex_link'), V(c, 'capex_new'), V(c, 'cost_sys'),
             V(c, 'penalty_heat'), V(c, 'penalty_slack'), V(c, 'objective')] for c in CASES]
    return pd.DataFrame(rows, columns=['케이스', '발전운영비', '링크운영비', '신규투자비', '비용 계', '열보조 페널티',
                                       '전력 slack 페널티', '목적함수'])


def storage_table():
    rows = [[LABEL[c], V(c, 'ESS_GW'), V(c, 'ESS_GWh'), V(c, 'ESS_added_GWh'), V(c, 'H_Storage_added_GWh'),
             V(c, 'ESS_charge_TWh'), V(c, 'V1G_charge_TWh'), V(c, 'electrolyser_GW') * 1e3, V(c, 'electrolyser_TWh')]
            for c in CASES]
    return pd.DataFrame(rows, columns=['케이스', 'ESS(GW)', 'ESS(GWh)', 'ESS 신규(GWh)', '열저장 신규(GWh)',
                                       'ESS 충전(TWh)', 'V1G 충전(TWh)', '수전해(MW)', '수전해(TWh)'])


def regional_table(cases, col, scale=1.0):
    t = pd.DataFrame({LABEL[c]: reg(c, col) * scale for c in cases})
    t.index = [REGION_KR[r] for r in REG]
    return t.reset_index().rename(columns={'index': '지역'})


def corridor_table(cases):
    names = sorted(CR.corridor.unique(), key=lambda k: -corr(B, k) - corr('2.1_delay', k))
    names = [k for k in names if max(corr(c, k) for c in cases) > 0]
    rows = [[k, corr('0_base', k, 's_nom_GW'), corr('2.1_delay', k, 's_nom_GW')] + [corr(c, k) for c in cases]
            for k in names]
    return pd.DataFrame(rows, columns=['구간', '용량 기준(GW)', '용량 지연(GW)'] + [LABEL[c] for c in cases])


delay_lines = COND['2.1_delay']['log']['line_delay_MW']
dl_tbl = pd.DataFrame([[k, v[0], v[1], v[1] - v[0]] for k, v in delay_lines.items()],
                      columns=['선로', '2030 계획(MW)', '2년 지연(MW)', '변화(MW)'])
dem = COND['1.1_demand']['log']['Demand_EL_MW']
dem_tbl = pd.DataFrame([[REGION_KR[r], dem[r][0], dem[r][1], 100 * (dem[r][1] / dem[r][0] - 1)] for r in REG],
                       columns=['지역', '기준(MW)', '조정(MW)', '변화(%)'])
pv = COND['3.1_RE']['log']['PV_MW']
pv_tbl = pd.DataFrame([[REGION_KR[r], pv[r][0], pv[r][1], pv[r][1] - pv[r][0]] for r in REG],
                      columns=['지역', '기준(MW)', '확대(MW)', '증가(MW)'])

with pd.ExcelWriter(os.path.join(OUT, '단기스트레스테스트_분석_표.xlsx')) as xw:
    main_table().to_excel(xw, '결과요약', index=False)
    cost_table().to_excel(xw, '비용구성', index=False)
    storage_table().to_excel(xw, '저장_섹터커플링', index=False)
    M.reset_index().to_excel(xw, '전체지표', index=False)
    RG.to_excel(xw, '지역별', index=False)
    CR.to_excel(xw, '송전구간', index=False)
    dl_tbl.to_excel(xw, '조건_송전지연', index=False)
    dem_tbl.to_excel(xw, '조건_수요', index=False)
    pv_tbl.to_excel(xw, '조건_PV', index=False)

# ───────────── 문서 ─────────────
doc = Document()
st = doc.styles['Normal']
st.font.name = 'Malgun Gothic'; st.font.size = Pt(10)
st.element.rPr.rFonts.set(qn('w:eastAsia'), 'Malgun Gothic')
for s in ('Title', 'Heading 1', 'Heading 2', 'Heading 3'):
    hst = doc.styles[s]
    hst.font.name = 'Malgun Gothic'
    hst.element.rPr.rFonts.set(qn('w:eastAsia'), 'Malgun Gothic')
    hst.font.color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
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


def BL(items):
    for it in items:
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


H = doc.add_heading
C0 = V(B, 'cost_sys')
cut_total = sum(v[0] - v[1] for v in delay_lines.values()) / 1e3
pv_add = sum(v[1] - v[0] for v in pv.values()) / 1e3
dem_add = d('1.1_demand', 'demand_EL_TWh')
jbd = reg(B, 'PV_curtail_TWh') + reg(B, 'WT_curtail_TWh')
jbd_d = reg('2.1_delay', 'PV_curtail_TWh') + reg('2.1_delay', 'WT_curtail_TWh')
sc_gain = [d(b_, 'cost_sys', a) for a, b_ in pairs]
pen_share = 100 * V(B, 'penalty_heat') / V(B, 'objective')

H('2030년 단기 스트레스 테스트 결과', 0)
P('수요관리 조정 · 송전망 지연 · 재생에너지 확대와 섹터커플링 확대 · 전력망 유연 운영의 조합 (9개 케이스)', size=12)
P(f'작성일: {datetime.now():%Y-%m-%d}   |   모형: PyPSA 0.31.1 + linopy + CPLEX Barrier, 2030년 8,784시간 단일연도', size=9)

H('개요', 1)
P('현재 interface.xlsx(2030년, REF(2050), CO2 상한 145.9 Mt)를 기준으로, stress_test_short_term.xlsx에 정리한 조건을 '
  '바꿔 가며 2030년 전력·열 시스템의 운영 결과를 비교하였다. 2030년 분석은 발전·송전 설비가 고정이며, 섹터커플링 확대 '
  '케이스에서만 저장설비 신규 투자가 허용된다.')
T(pd.DataFrame([
    ['기준', '현재 interface 그대로. interface·통합 입력 파일은 수정하지 않고, 조건은 메모리 상에서만 적용'],
    ['수요관리 조정(D)', f'지역별 Demand_EL을 시트 값으로 교체 (전 지역 약 +1.17%, 전력수요 +{dem_add:.1f} TWh)'],
    ['섹터커플링 확대(SC)', 'V1G 비중 5 → 10%, 수전해 0.0476 TWh, 전 지역 ESS·H2 저장·열저장·ESS 충방전 확장 허용(기존 용량은 하한)'],
    ['송전망 2년 지연(G)', f'선로별 2029~2030년 증설분 제외 (4개 선로, −{cut_total:.1f} GW)'],
    ['전력망 유연 운영(F)', '전 선로 이용률 +20%, 연 1,000시간 한도 (인터페이스_1 E54:F75 = 20 / 1000과 동일)'],
    ['재생에너지 확대(R)', f'지역별 PV 용량을 시트 값으로 교체 (합계 {V(B, "PV_GW"):.1f} → {V("3.1_RE", "PV_GW"):.2f} GW, +{pv_add:.2f} GW)'],
    ['비용 정의', '목적함수 − 열 보조공급·전력 slack 페널티 = 연간 운영비 + 섹터커플링 신규 저장설비 연간화 투자비 (단위 조원/년)'],
], columns=['항목', '내용']), font=8, caption='표 0-1. 분석 조건')

H('핵심 결과', 2)
BL([('1. 송전망 지연이 가장 큰 운영 부담이다. ',
     f"2029~2030년 증설분 {cut_total:.1f} GW가 빠지면 출력제한률이 {V(B, 'curtail_%'):.1f}% → {V('2.1_delay', 'curtail_%'):.1f}%로 "
     f"두 배가 되고, 태양광 발전이 {-d('2.1_delay', 'gen_solar_TWh'):.1f} TWh 줄어 LNG 발전으로 대체된다(비용 {d('2.1_delay', 'cost_sys'):+.2f}조원, "
     f"{pct('2.1_delay'):+.1f}%). 출력제한 증가는 전북에 집중된다({jbd['JBD']:.1f} → {jbd_d['JBD']:.1f} TWh)."),
    ('2. 전력망 유연 운영은 2030년 지연 상황에서 효과가 작다. ',
     f"지연 케이스에 유연 운영을 더해도 비용은 {d('2.3_delay_flex', 'cost_sys', '2.1_delay'):+.3f}조원, 출력제한은 "
     f"{d('2.3_delay_flex', 'curtail_TWh', '2.1_delay'):+.2f} TWh에 그친다. 유연 운영은 수전지역 부하 상위 1,000시간에만 허용되는데, "
     '출력제한은 주로 부하가 낮은 낮 시간대 전북→충남 방향에서 생기는 것으로 보여 시간대가 맞지 않는다.'),
    ('3. 재생에너지 확대는 운영비를 줄인다. ',
     f"PV +{pv_add:.2f} GW로 태양광 발전 {d('3.1_RE', 'gen_solar_TWh'):+.1f} TWh, LNG {d('3.1_RE', 'gen_gas_TWh'):+.1f} TWh, "
     f"운영비 {d('3.1_RE', 'cost_sys'):+.2f}조원({pct('3.1_RE'):+.1f}%)이다. 다만 CO2 상한이 구속되어 남는 배출 여유만큼 석탄이 "
     f"{d('3.1_RE', 'gen_coal_TWh'):+.1f} TWh 늘고, 출력제한도 {d('3.1_RE', 'curtail_TWh'):+.1f} TWh 늘어난다. PV 투자비는 비용에 포함되지 않았다."),
    ('4. 수요 증가분은 LNG가 맡는다. ',
     f"전력수요 +{dem_add:.1f} TWh에 LNG 발전 {d('1.1_demand', 'gen_gas_TWh'):+.1f} TWh, 석탄 {d('1.1_demand', 'gen_coal_TWh'):+.1f} TWh로 "
     f"대응한다(CO2 상한 때문에 석탄이 LNG로 바뀜). 비용 {d('1.1_demand', 'cost_sys'):+.2f}조원({pct('1.1_demand'):+.1f}%)."),
    ('5. 섹터커플링 확대의 실제 효과는 열 공급 경로 변화이다. ',
     f"확장이 허용되면 열저장 {V('1.2_demand_SC', 'H_Storage_added_GWh'):.0f} GWh(서울경기 {hs['GGD']:.0f} GWh 중심)가 지어져 CHP 발전이 "
     f"{d('1.2_demand_SC', 'gen_CHP_TWh', '1.1_demand'):+.1f} TWh 늘고 LNG 발전소 발전이 {d('1.2_demand_SC', 'gen_gas_TWh', '1.1_demand'):+.1f} TWh 줄며, "
     f"열 보조공급이 {d('1.2_demand_SC', 'heat_fallback_TWh', '1.1_demand'):+.1f} TWh 준다. ESS 신규는 {V('1.2_demand_SC', 'ESS_added_GWh'):.1f} GWh에 그친다. "
     f"페널티를 뺀 비용은 오히려 {min(sc_gain):+.2f}~{max(sc_gain):+.2f}조원 늘어나는데, 이 투자는 열 보조공급 페널티(5,000천원/MWh)를 "
     '피하기 위한 것이어서 페널티 가정에 크게 좌우된다(6장).'),
    ('6. 기준 시나리오 자체에 열·제주 공급 부족이 있다. ',
     f"열수요의 상당 부분({V(B, 'heat_fallback_TWh'):.1f} TWh)을 열 보조공급이 채우고, 그 페널티가 목적함수의 {pen_share:.0f}%를 차지한다. "
     f"제주는 전남–제주 선로가 연 {corr(B, 'JND-JJD'):,.0f}시간 혼잡하여 전력 부족(slack) {V(B, 'power_slack_TWh'):.2f} TWh가 생긴다. "
     '두 항목은 결과 해석 전에 입력 점검이 필요하다.')])
T(main_table(), font=7, caption='표 0-2. 케이스별 결과 요약 (발전량·열보조·제주부족 TWh, 육지가격 = 제주 제외 지역 평균 한계가격 천원/MWh)')
F('fig1_cost.png', '그림 1. 기준 대비 비용 변화 (페널티 제외, 조원/년)')

doc.add_page_break()
H('1. 분석 방법', 1)
H('1.1 기준 입력', 2)
BL([('입력: ', '현재 interface.xlsx로 통합 입력을 임시 폴더에 새로 만들어 썼다. 프로젝트의 integrated_input_data.xlsx는 '
     '이전 실행(PV 확대·저장설비 확장이 켜진 상태)의 값이 남아 있어 사용하지 않았다.'),
    ('공통 조건: ', 'CO2 상한 145.9 Mt, EV 충전(V1G 5%, V2G), '
     '히트펌프 전력 2.898 TWh(설비가 있는 5개 지역에 열수요 비중으로 배분), 수전해 0 TWh.'),
    ('설비: ', '발전·송전·저장 설비는 모두 고정(2030년 계획값). 섹터커플링 확대 케이스에서만 저장설비 확장을 허용한다.')])
H('1.2 조건 적용 방법', 2)
BL([('수요관리 조정: ', '통합 입력의 지역별 Demand_EL(연평균 MW)을 시트 값으로 바꾼다. 시간 패턴은 그대로이다(표 1-1).'),
    ('섹터커플링 확대: ', 'V1G 비중(입력시트 C38)과 수전해 목표(B49)는 모델이 interface를 읽는 함수의 반환값만 바꿨다. 저장설비 확장은 '
     '지역_BSN 시트의 확장 옵션을 다른 지역 시트가 모두 참조하므로 11개 지역 전체에 적용했고, 기존 용량은 모델의 기존 규칙대로 확장 하한이 된다.'),
    ('송전망 2년 지연: ', "기존 방식(입력시트 B10)은 2028/2030 전체 용량 비율(0.873)을 모든 선로에 곱해 기존 선로까지 줄였다. "
     "이번에는 '지역간 연결(~2038)' 시트의 선로별 증설 데이터에서 2025~2030년 증설분(DF열)과 2025~2028년 증설분(DS열, '-2')의 "
     f"차이만 해당 선로에서 뺐다. 증설분에만 지연이 반영되며, 감소량은 {cut_total:.1f} GW이다(기존 방식이라면 약 15.6 GW). "
     '동해안–수도권 HVDC(16 GW)는 2028년 이전 완공으로 되어 있어 영향이 없다(표 1-2).'),
    ('전력망 유연 운영: ', '인터페이스_1 E54:F75를 20 / 1000으로 둔 것과 같은 설정을 기본 용량이 있는 모든 선로에 적용했다. 각 선로는 수전지역 부하 상위 '
     '1,000시간에 용량의 120%까지, 나머지 시간에는 기본 용량까지 쓸 수 있다. 지연 케이스에서는 지연된 용량을 기본 용량으로 한다.'),
    ('재생에너지 확대: ', '지역별 PV 고정 용량을 시트 값으로 바꿨다(표 1-3).')])
T(dem_tbl, font=7.5, caption='표 1-1. 수요관리 조정 Demand_EL (MW, 연평균)', fmt='{:,.1f}')
T(dl_tbl, font=7.5, caption='표 1-2. 송전망 2년 지연이 적용된 선로', fmt='{:,.0f}')
T(pv_tbl, font=7.5, caption='표 1-3. 재생에너지 확대 PV 용량 (MW)', fmt='{:,.1f}')
H('1.3 비용 정의와 수치 처리', 2)
BL([('비용: ', '목적함수에서 열 보조공급(5,000천원/MWh)과 전력 slack 페널티를 뺀 값이다. 설비가 고정이므로 PV 확대 투자비, 송전망 지연에 따른 '
     '투자 절감은 포함되지 않는다. 비용 차이는 연간 운영비 차이(섹터커플링 케이스는 저장설비 투자비 포함)로 읽어야 한다(표 1-4).'),
    ('수렴: ', '모든 케이스가 최적해로 끝났다. 1.1·1.2·2.1은 기본 Barrier 설정(algorithm 3)이 수렴하지 않아 같은 문제를 algorithm 1로 자동 재시도해 풀었다.')])
T(cost_table(), font=7, caption='표 1-4. 비용 구성 (조원/년)')

doc.add_page_break()
H('2. 수요관리 조정', 1)
BL([('수요: ', f"조정값은 전 지역에서 기준보다 약 1.17% 높아 전력수요가 {V(B, 'demand_EL_TWh'):.1f} → {V('1.1_demand', 'demand_EL_TWh'):.1f} TWh로 "
     f"{dem_add:+.1f} TWh 늘어난다. 이름은 수요관리지만 수요가 늘어나는 조건이므로 값의 의도를 확인할 필요가 있다."),
    ('공급: ', f"LNG 발전 {d('1.1_demand', 'gen_gas_TWh'):+.1f} TWh, 석탄 {d('1.1_demand', 'gen_coal_TWh'):+.1f} TWh, 태양광 "
     f"{d('1.1_demand', 'gen_solar_TWh'):+.2f} TWh(출력제한 감소). CO2 상한이 구속되어 수요가 늘면 석탄을 LNG로 바꿔 배출을 맞춘다."),
    ('비용·가격: ', f"비용 {d('1.1_demand', 'cost_sys'):+.2f}조원({pct('1.1_demand'):+.1f}%), 육지 평균 한계가격 {price_mainland(B):.0f} → "
     f"{price_mainland('1.1_demand'):.0f}천원/MWh, CO2 잠재가격 {V(B, 'CO2_price'):.1f} → {V('1.1_demand', 'CO2_price'):.1f}천원/tCO2."),
    ('섹터커플링 확대(1.2): ', f"비용 {d('1.2_demand_SC', 'cost_sys', '1.1_demand'):+.2f}조원(1.1 대비), 출력제한 "
     f"{d('1.2_demand_SC', 'curtail_TWh', '1.1_demand'):+.2f} TWh, 제주 부족전력 {d('1.2_demand_SC', 'power_slack_TWh', '1.1_demand'):+.2f} TWh. "
     '자세한 경로는 5장.')])
F('fig2_mix.png', '그림 2. 기준 대비 전력 발전량 변화 (전력 버스 기준; LNG = LNG 발전소, CHP = 열병합 전기)')

doc.add_page_break()
H('3. 송전망 지연', 1)
F('fig3_grid.png', '그림 3. 지역별 출력제한(a)과 주요 송전 구간 혼잡 시간(b)')
BL([('병목: ', f"지연으로 전북–충남 구간(JBD_CND2 4.65 → 1.92 GW)과 전남–전북 구간 용량이 줄어, 전북–충남 혼잡 시간이 "
     f"{corr(B, 'JBD-CND'):,.0f} → {corr('2.1_delay', 'JBD-CND'):,.0f}시간으로 늘고, 동해안 HVDC 혼잡도 {corr(B, 'GWD-HVDC'):,.0f} → "
     f"{corr('2.1_delay', 'GWD-HVDC'):,.0f}시간으로 늘어난다(서남권 대신 동해안 경로로 수도권 공급)."),
    ('출력제한: ', f"전북 {jbd['JBD']:.2f} → {jbd_d['JBD']:.2f} TWh, 전남 {jbd['JND']:.2f} → {jbd_d['JND']:.2f} TWh. "
     f"다른 지역의 출력제한은 오히려 준다. 전국 출력제한률 {V(B, 'curtail_%'):.1f}% → {V('2.1_delay', 'curtail_%'):.1f}%."),
    ('가격: ', f"전북 한계가격 {reg(B, 'EL_price')['JBD']:.0f} → {reg('2.1_delay', 'EL_price')['JBD']:.0f}천원/MWh, 전남 "
     f"{reg(B, 'EL_price')['JND']:.0f} → {reg('2.1_delay', 'EL_price')['JND']:.0f}, 충남 {reg(B, 'EL_price')['CND']:.0f} → "
     f"{reg('2.1_delay', 'EL_price')['CND']:.0f}. 발전 지역과 수요 지역의 가격 차이가 벌어진다."),
    ('유연 운영(2.3): ', f"출력제한 {d('2.3_delay_flex', 'curtail_TWh', '2.1_delay'):+.2f} TWh, 비용 {d('2.3_delay_flex', 'cost_sys', '2.1_delay'):+.3f}조원(2.1 대비). "
     '유연 운영 허용 시간(수전지역 부하 상위 1,000시간)이 수요 피크 시간대여서, 태양광 잉여로 출력제한이 생기는 시간대와 잘 겹치지 않는 것으로 보인다. '
     '재생 잉여 시간대에 허용하는 방식이면 효과가 커질 수 있다.'),
    ('섹터커플링(2.2, 2.4): ', f"출력제한이 {d('2.2_delay_SC', 'curtail_TWh', '2.1_delay'):+.2f} TWh 줄지만(ESS 충전 "
     f"{d('2.2_delay_SC', 'ESS_charge_TWh', '2.1_delay'):+.2f} TWh), 지연으로 늘어난 출력제한({d('2.1_delay', 'curtail_TWh'):+.2f} TWh)을 상쇄하기에는 작다.")])
T(corridor_table([B, '2.1_delay', '2.3_delay_flex', '2.4_delay_SC_flex']), font=7,
  caption='표 3-1. 송전 구간별 용량과 혼잡 시간 (h/년)', fmt='{:,.1f}')
T(regional_table([B, '2.1_delay', '2.3_delay_flex', '2.4_delay_SC_flex'], 'PV_curtail_TWh'), font=7.5,
  caption='표 3-2. 지역별 태양광 출력제한 (TWh)')

doc.add_page_break()
H('4. 재생에너지 확대', 1)
BL([('발전: ', f"PV +{pv_add:.2f} GW에서 태양광 발전 {d('3.1_RE', 'gen_solar_TWh'):+.1f} TWh(잠재 증가분 중 출력제한 "
     f"{d('3.1_RE', 'curtail_TWh'):+.1f} TWh). 출력제한률 {V(B, 'curtail_%'):.1f}% → {V('3.1_RE', 'curtail_%'):.1f}%."),
    ('대체: ', f"LNG {d('3.1_RE', 'gen_gas_TWh'):+.1f} TWh, 석탄 {d('3.1_RE', 'gen_coal_TWh'):+.1f} TWh. CO2 상한 145.9 Mt가 구속되어 있어, "
     'PV가 줄인 배출 여유를 연료비가 싼 석탄이 다시 채운다(배출량은 그대로).'),
    ('비용: ', f"운영비 {d('3.1_RE', 'cost_sys'):+.2f}조원({pct('3.1_RE'):+.1f}%). PV {pv_add:.2f} GW의 연간화 투자비는 포함되지 않았으므로 "
     '순편익은 이 값에서 PV 투자비를 빼서 판단해야 한다.'),
    ('조합(3.2, 3.3): ', f"섹터커플링을 더하면 출력제한 {d('3.2_RE_SC', 'curtail_TWh', '3.1_RE'):+.2f} TWh, 유연 운영까지 더하면 "
     f"{d('3.3_RE_SC_flex', 'curtail_TWh', '3.1_RE'):+.2f} TWh(3.1 대비). 제주 부족전력은 {V('3.1_RE', 'power_slack_TWh'):.2f} → "
     f"{V('3.3_RE_SC_flex', 'power_slack_TWh'):.2f} TWh로 줄어 9개 케이스 중 가장 작다.")])
T(regional_table([B, '3.1_RE', '3.2_RE_SC', '3.3_RE_SC_flex'], 'PV_TWh'), font=7.5,
  caption='표 4-1. 지역별 태양광 발전량 (TWh)')

doc.add_page_break()
H('5. 섹터커플링 확대와 전력망 유연 운영의 효과', 1)
F('fig4_sector.png', '그림 4. 섹터커플링 확대 시 신규 열저장(a)과 각 세트에서의 변화(b)')
BL([('열저장이 핵심이다: ', f"섹터커플링 확대 케이스에서 신규 저장의 대부분은 열저장({V('1.2_demand_SC', 'H_Storage_added_GWh'):.0f} GWh)이고, "
     f"ESS는 {V('1.2_demand_SC', 'ESS_added_GWh'):.1f} GWh, 수소 저장은 거의 없다. 열저장이 CHP 열을 시간 이동시켜 CHP 운전을 늘린다"
     f"(CHP 전기 {d('1.2_demand_SC', 'gen_CHP_TWh', '1.1_demand'):+.1f} TWh, CHP 가스 소비 {d('1.2_demand_SC', 'gas_fuel_CHP_TWh', '1.1_demand'):+.1f} TWh)."),
    ('전력 측 효과: ', f"CHP 전기가 LNG 발전소 발전({d('1.2_demand_SC', 'gen_gas_TWh', '1.1_demand'):+.1f} TWh)을 대체하고, V1G 10%로 V1G 충전량이 "
     f"{V('1.1_demand', 'V1G_charge_TWh'):.2f} → {V('1.2_demand_SC', 'V1G_charge_TWh'):.2f} TWh로 늘어 출력제한과 제주 부족전력이 준다."),
    ('비용 해석: ', f"페널티를 뺀 비용은 저장설비 투자비({V('1.2_demand_SC', 'capex_new'):.2f}조원/년)와 CHP 링크 운영비 증가로 "
     f"{min(sc_gain):+.2f}~{max(sc_gain):+.2f}조원 늘지만, 열 보조공급 페널티가 {V('1.1_demand', 'penalty_heat') - V('1.2_demand_SC', 'penalty_heat'):.1f}조원 줄어 "
     '목적함수는 크게 낮아진다. 즉 열저장 투자는 열 보조공급(가상 열원)을 5,000천원/MWh로 평가했기 때문에 선택된 것이다. 열 보조공급을 '
     '실제 열원(예: 가스 보일러) 비용으로 바꾸면 결과가 달라질 수 있다.'),
    ('유연 운영: ', f"섹터커플링 위에 유연 운영을 더한 효과는 비용 {d('2.4_delay_SC_flex', 'cost_sys', '2.2_delay_SC'):+.3f}조원(2.4−2.2), "
     f"{d('3.3_RE_SC_flex', 'cost_sys', '3.2_RE_SC'):+.3f}조원(3.3−3.2)으로 작다.")])
T(storage_table(), font=7, caption='표 5-1. 저장·섹터커플링 지표')
T(regional_table(['1.2_demand_SC', '2.2_delay_SC', '3.2_RE_SC'], 'H_Storage_added_GWh'), font=7.5,
  caption='표 5-2. 지역별 신규 열저장 (GWh)', fmt='{:,.1f}')

doc.add_page_break()
H('6. 종합 및 한계', 1)
BL([('정책 메시지: ', f"2030년 단기 위험 가운데 송전망 지연의 운영 영향이 가장 크다(출력제한 2배, 비용 {pct('2.1_delay'):+.1f}%). "
     '영향은 서남권(전북·전남)→중부권 경로에 집중되므로, 해당 구간 증설 일정 관리가 우선이다. 피크 시간 위주의 유연 운영은 이 문제를 '
     f"풀지 못한다. 재생에너지 확대는 운영비를 {-pct('3.1_RE'):.1f}% 줄이지만 CO2 상한 아래에서 석탄 발전을 늘리는 부작용이 있다."),
    ('기준 시나리오 점검 필요: ', f"① 열수요의 {V(B, 'heat_fallback_TWh'):.0f} TWh를 열 보조공급이 채워 그 페널티가 목적함수의 {pen_share:.0f}%이다. "
     '2030년 열 공급 설비(CHP 열, 히트펌프, 보일러) 구성 점검이 필요하며, 섹터커플링 결과는 이 가정에 민감하다. '
     f"② 제주 전력 부족 {V(B, 'power_slack_TWh'):.2f} TWh(전남–제주 연계 {corr(B, 'JND-JJD', 's_nom_GW') * 1e3:,.0f} MW) — 제주 공급설비·연계선 입력 확인이 필요하다. "
     '③ 수요관리 조정 값이 기준보다 높다.'),
    ('한계: ', '① 2030년 단일연도이며 설비가 고정이어서 비용은 운영비 비교이다(PV·송전 투자비 미포함). ② 송전망 지연은 증설 계획 데이터의 연도별 '
     '증설분으로 근사했다. ③ 유연 운영은 수전지역 피크 1,000시간 규칙을 그대로 썼다. ④ 육지 평균 가격은 지역 단순 평균이다.')])

doc.add_page_break()
H('부록. 산출 파일과 실행 방법', 1)
BL([f'결과 폴더: {A.result} (케이스별 optimization_result_*.xlsx·nc, applied_conditions.json)',
    f'분석 표: {OUT}/단기스트레스테스트_분석_표.xlsx',
    '실행: run_stress_short_term.py (전체 또는 --only 2.1 2.4), analyze_stress_short_term.py, make_stress_short_term_report.py'])

path = os.path.join(OUT, '단기스트레스테스트_결과보고서.docx')
doc.save(path)
print(f'완료: {path}')
pd.set_option('display.width', 250)
print(main_table().round(2).to_string(index=False))
