"""
interface.xlsx ESS 비용을 연도별 출력부(원/kW)·저장부(원/kWh) 투자비와 연간화 비용으로 정리
  시스템 비용(ESS 4Hr, 원/kW) = 2025 값('★Unit Cost Projection' C19·D19) × 연도 배수(H39:Q54 'ESS' 행)
  저장부 투자비 = CAPEX × s / h (원/kWh),  출력부 투자비 = CAPEX × (1 − s) (원/kW, 충전·방전 각 절반)
  연간화 = (CAPEX + FOM) × (CRF + f) / (1 + f)   (G57:Q74 식과 같음, 저장부 'ESS' 행, 출력부 'ESS_Ch' 행)
  s = 입력시트 B58, h = B57, 할인율 H58, 가산율 입력시트 B36
"""
import os
import shutil
import tempfile

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, 'reports', 'cost_comparison', 'ESS_연도별_비용.xlsx')

tmp = os.path.join(tempfile.gettempdir(), 'ess_cost_table_if.xlsx')
shutil.copyfile(os.path.join(BASE, 'interface.xlsx'), tmp)
wb = openpyxl.load_workbook(tmp, data_only=True)
u, inp = wb['★Unit Cost Projection'], wb['입력시트']
cell = lambda r, c: u.cell(r, c).value

base = next(r for r in range(6, 35) if str(cell(r, 2) or '').strip().startswith('ESS'))
mult = next(r for r in range(39, 55) if str(cell(r, 7) or '').strip() == 'ESS')
qrow = {str(cell(r, 7)).strip(): r for r in range(59, 75) if cell(r, 7) is not None}
years = [cell(38, c) for c in range(8, 13)]
fyears = [cell(58, c) for c in range(10, 15)]
rate = float(cell(58, 8))
h = float(inp['B57'].value or 4)
s = float(inp['B58'].value if inp['B58'].value not in (None, '') else 0.6)
adder = float(inp['B36'].value or 0)
capex0, fom0 = float(cell(base, 3)), float(cell(base, 4))
life_s, life_p = float(cell(qrow['ESS'], 8)), float(cell(qrow['ESS_Ch'], 8))
crf = lambda n: rate / (1 - (1 + rate) ** -n)

rows = []
for i, y in enumerate(years):
    capex = (1 + adder) * capex0 * float(cell(mult, 8 + i))
    fom = (1 + adder) * fom0 * float(cell(mult, 13 + i))
    f_s = float(cell(qrow['ESS'], 10 + fyears.index(y)))
    f_p = float(cell(qrow['ESS_Ch'], 10 + fyears.index(y)))
    ann_s = lambda x: x * (crf(life_s) + f_s) / (1 + f_s)
    ann_p = lambda x: x * (crf(life_p) + f_p) / (1 + f_p)
    sys_kw = capex
    st_kwh, pw_kw = capex * s / h, capex * (1 - s)
    st_fom, pw_fom = fom * s / h, fom * (1 - s)
    a_st, a_pw = ann_s((capex + fom) * s / h), ann_p((capex + fom) * (1 - s))
    rows.append(dict(year=y, sys_kw=sys_kw, sys_fom=fom, st_kwh=st_kwh, st_fom=st_fom, pw_kw=pw_kw, pw_fom=pw_fom,
                     a_st=a_st, a_pw=a_pw, a_ch=a_pw / 2, a_sys=a_st * h + a_pw,
                     crf_s=crf(life_s), crf_p=crf(life_p), f=f_s))

# ---------- 엑셀 ----------
thin = Side(style='thin', color='B0B0B0')
B = Border(left=thin, right=thin, top=thin, bottom=thin)
HF = PatternFill('solid', fgColor='1F4E79')
SF = PatternFill('solid', fgColor='DDEBF7')
AF = PatternFill('solid', fgColor='FFF2CC')
out = openpyxl.Workbook()
ws = out.active
ws.title = 'ESS 연도별 비용'
ws['A1'] = 'ESS 연도별 투자비·연간화 비용 (interface.xlsx 기준)'
ws['A1'].font = Font(bold=True, size=14)
ws['A2'] = (f'기준 시스템 {h:g}h, 저장부 비용 비중 {s:.0%} (입력시트 B57·B58), 할인율 {rate:.0%}, '
            f'수명 저장부 {life_s:g}년·출력부 {life_p:g}년, 가산율 B36 = {adder:g}')
ws['A2'].font = Font(italic=True, color='555555')

head = ['구분', '항목', '단위'] + [str(y) for y in years]
spec = [
    ('투자비', f'ESS 시스템 ({h:g}h) CAPEX', '원/kW', 'sys_kw', None),
    ('투자비', '시스템 FOM', '원/kW·년', 'sys_fom', None),
    ('투자비', f'저장부 CAPEX (시스템 × {s:.0%} ÷ {h:g}h)', '원/kWh', 'st_kwh', SF),
    ('투자비', f'출력부 CAPEX (시스템 × {1 - s:.0%}, 충·방전 합)', '원/kW', 'pw_kw', SF),
    ('투자비', '저장부 FOM', '원/kWh·년', 'st_fom', None),
    ('투자비', '출력부 FOM', '원/kW·년', 'pw_fom', None),
    ('연간화', f'저장부 연간화 비용 (수명 {life_s:g}년)', '원/kWh·년', 'a_st', AF),
    ('연간화', f'출력부 연간화 비용 (수명 {life_p:g}년, 충·방전 합)', '원/kW·년', 'a_pw', AF),
    ('연간화', '  └ 충전·방전 링크 각 (모델 입력)', '원/kW·년', 'a_ch', None),
    ('연간화', f'{h:g}h 시스템 1 kW 연간 비용 (저장부 × {h:g} + 출력부)', '원/kW·년', 'a_sys', AF),
    ('계수', f'CRF 저장부 ({life_s:g}년)', '-', 'crf_s', None),
    ('계수', f'CRF 출력부 ({life_p:g}년)', '-', 'crf_p', None),
    ('계수', 'FOM 비율 f (FOM ÷ CAPEX)', '-', 'f', None),
]
for j, t in enumerate(head, 1):
    c = ws.cell(4, j, t)
    c.font, c.fill, c.alignment, c.border = Font(bold=True, color='FFFFFF'), HF, Alignment(horizontal='center'), B
for i, (grp, name, unit, key, fill) in enumerate(spec, 5):
    vals = [grp, name, unit] + [r[key] for r in rows]
    for j, v in enumerate(vals, 1):
        c = ws.cell(i, j, v)
        c.border = B
        if fill:
            c.fill = fill
        if j > 3:
            c.number_format = '0.0000' if key in ('crf_s', 'crf_p', 'f') else '#,##0'
            c.alignment = Alignment(horizontal='right')
for j, wdt in enumerate([8, 52, 11] + [13] * len(years), 1):
    ws.column_dimensions[get_column_letter(j)].width = wdt

n0 = 5 + len(spec) + 1
notes = [
    '계산식',
    f"· 시스템 CAPEX·FOM = '★Unit Cost Projection' C{base}·D{base} (2025 ESS(4Hr)) × 연도 배수 (H{mult}:L{mult}, M{mult}:Q{mult}) × (1 + B36)",
    f'· 저장부 = 시스템 × s ÷ h,  출력부(PCS) = 시스템 × (1 − s), 충전·방전 링크에 각 절반',
    '· 연간화 비용 = (CAPEX + FOM) × (CRF + f) ÷ (1 + f)  — G57:Q74 Q열 식과 같음 (FOM 중복 보정 포함)',
    f'· CRF = r ÷ (1 − (1 + r)^−n), r = H58 = {rate:.0%}, n = 저장부 H{qrow["ESS"]} / 출력부 H{qrow["ESS_Ch"]}',
    '· 모델 입력: 저장부 Store capital_cost = 저장부 연간화 × 1000 (천원/MWh·년 = 원/kWh·년),',
    '              ESS_Ch·ESS_Disch Link capital_cost = 충전·방전 각 (천원/MW·년 = 원/kW·년)',
    f'· 2035·2045년 배수는 Unit Cost 시트의 보간값 (B4:V34의 연도 열은 2025·2030·2038·2040·2050)',
]
for k, t in enumerate(notes):
    ws.cell(n0 + k, 1, t).font = Font(bold=(k == 0))
ws.freeze_panes = 'D5'
os.makedirs(os.path.dirname(OUT), exist_ok=True)
out.save(OUT)
print(OUT)
for r in rows:
    print({k: (round(v, 4) if isinstance(v, float) and v < 1 else round(v, 1) if isinstance(v, float) else v) for k, v in r.items()})
