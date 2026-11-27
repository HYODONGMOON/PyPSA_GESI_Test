"""
'★Unit Cost Projection'(interface.xlsx) vs PyPSA technology-data 비용 비교 엑셀

사용법: python make_cost_comparison.py [--rate 1500]
입력: interface.xlsx (읽기 전용), reports/cost_comparison/pypsa_costs/costs_<연도>.csv
       (https://github.com/PyPSA/technology-data outputs, 없으면 내려받음)
산출: reports/cost_comparison/비용비교_UnitCost_vs_PyPSA.xlsx
"""
import argparse
import os
import shutil
import tempfile
import urllib.request

import openpyxl
import pandas as pd
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUT_DIR = os.path.join('reports', 'cost_comparison')
CSV_DIR = os.path.join(OUT_DIR, 'pypsa_costs')
YEARS = [2025, 2030, 2040, 2050]
# 시트 열: 연도별 (CAPEX, FOM, VOM, Fuel) 시작 열
YEAR_COL = {2025: 3, 2030: 7, 2038: 11, 2040: 15, 2050: 19}

# (시트 행, 우리 기술명, PyPSA 항목 또는 'ESS4h', 비교 메모)
MAPPING = [
    (6, 'Solar PV(< 100MW)', 'solar-rooftop commercial', '상업용 지붕형과 비교'),
    (7, 'Solar PV(> 100MW)', 'solar-utility', ''),
    (8, 'Onshore Wind', 'onwind', ''),
    (9, 'Offshore Wind (Fixed)', 'offwind', 'PyPSA는 계통연결(해저케이블·변전소) 별도'),
    (10, 'Offshore Wind (Floating)', 'offwind-float', 'PyPSA는 계통연결 별도'),
    (11, 'Pumped Storage Hydropower', 'PHS', ''),
    (12, 'Hydrogen Turbine', 'OCGT', '우리 값 없음(#REF!), 참고로 OCGT'),
    (14, 'Coal (유연탄)', 'coal', ''),
    (15, 'LNG', 'CCGT', ''),
    (16, 'Nuclear', 'nuclear', ''),
    (17, 'CHP', 'central gas CHP', '우리 값 없음(#REF!)'),
    (19, 'ESS(4Hr)', 'ESS4h', 'PyPSA = 4 × battery storage(EUR/kWh) + battery inverter(EUR/kW)'),
    (21, 'Electrolyzer (PEM) 100MW', 'electrolysis', 'PyPSA electrolysis (DEA, AEC 기반)'),
    (22, 'Electrolyzer (AEC) 100MW', 'electrolysis', ''),
    (23, 'Fuel Cell (SOFC-CHP) 2.5MW_e', 'fuel cell', ''),
    (24, 'Fuel Cell (LT-PEMFC CHP)  0.1MW_e', 'fuel cell', ''),
    (25, 'Heatpump (kW)', 'decentral air-sourced heat pump', 'PyPSA는 kW_th 기준'),
    (27, 'Hydrogen Storage (Physical)', 'hydrogen storage tank type 1 including compressor', '원/kWh 비교'),
    (27, 'Hydrogen Storage (Physical)', 'hydrogen storage underground', '참고: 지하(염공동) 저장'),
    (29, 'Heat Storage (small-scale)', 'decentral water tank storage', '원/kWh 비교'),
    (30, '축열조', 'central water tank storage', '원/kWh 비교'),
    (32, 'Transmission lines 345kV', 'HVAC overhead', '우리 원/km, PyPSA EUR/MW/km → 동등 용량(MW) 산정'),
    (33, 'Transmission lines 500kV', 'HVAC overhead', '〃'),
    (34, 'Transmission lines 765kV', 'HVAC overhead', '〃'),
]
STORAGE_ROWS = {27, 29, 30}
LINE_ROWS = {32, 33, 34}
FUEL_TECH = {'coal': 'coal', 'CCGT': 'gas', 'OCGT': 'gas', 'central gas CHP': 'gas', 'nuclear': 'uranium'}
# 수명 비교: 시트 G59:G74 이름 → PyPSA 항목
LIFE_MAP = {'PV': 'solar-utility', 'WT': 'onwind', 'LNG': 'CCGT', 'Coal': 'coal', 'Nuclear': 'nuclear',
            'Hydro': 'hydro', 'CHP': 'central gas CHP', 'ESS': 'battery storage', 'HP': 'decentral air-sourced heat pump',
            'Fuelcell': 'fuel cell', 'H_Storage': 'central water tank storage',
            'H2_Storage': 'hydrogen storage tank type 1 including compressor', 'Electrolyser': 'electrolysis',
            'Pumped': 'PHS', 'ESS_Ch': 'battery inverter', 'ESS_Disch': 'battery inverter'}


def load_pypsa():
    os.makedirs(CSV_DIR, exist_ok=True)
    out = {}
    for y in YEARS:
        p = os.path.join(CSV_DIR, f'costs_{y}.csv')
        if not os.path.exists(p):
            urllib.request.urlretrieve(
                f'https://raw.githubusercontent.com/PyPSA/technology-data/master/outputs/costs_{y}.csv', p)
        out[y] = pd.read_csv(p).set_index(['technology', 'parameter'])
    return out


def pv(db, y, tech, par):
    try:
        v = db[y].loc[(tech, par), 'value']
        return float(v.iloc[0] if isinstance(v, pd.Series) else v)
    except KeyError:
        return None


def pypsa_values(db, y, tech):
    """EUR 기준: capex(EUR/kW 또는 EUR/kWh, 선로 EUR/MW/km), fom(EUR/단위/년), vom(EUR/MWh), fuel(EUR/MWh_e), life, eff"""
    if tech == 'ESS4h':
        st, inv = pv(db, y, 'battery storage', 'investment'), pv(db, y, 'battery inverter', 'investment')
        fom_inv = pv(db, y, 'battery inverter', 'FOM') or 0.0
        capex = 4 * st + inv
        return {'capex': capex, 'fom': inv * fom_inv / 100, 'vom': None, 'fuel': None,
                'life': pv(db, y, 'battery storage', 'lifetime'), 'eff': pv(db, y, 'battery inverter', 'efficiency'),
                'unit': 'EUR/kW (4h)'}
    capex = pv(db, y, tech, 'investment')
    fom = pv(db, y, tech, 'FOM')
    eff = pv(db, y, tech, 'efficiency')
    fuel = None
    ft = FUEL_TECH.get(tech)
    if ft:
        f = pv(db, y, tech, 'fuel') or pv(db, y, ft, 'fuel')
        if f is not None and eff:
            fuel = f / eff
    unit = db[y].loc[(tech, 'investment'), 'unit'] if (tech, 'investment') in db[y].index else ''
    if isinstance(unit, pd.Series):
        unit = unit.iloc[0]
    return {'capex': capex, 'fom': capex * fom / 100 if (capex is not None and fom is not None) else None,
            'vom': pv(db, y, tech, 'VOM'), 'fuel': fuel, 'life': pv(db, y, tech, 'lifetime'), 'eff': eff, 'unit': unit}


def num(v):
    return float(v) if isinstance(v, (int, float)) else None


def read_ucp():
    src = os.path.abspath('interface.xlsx')
    tmp = os.path.join(tempfile.gettempdir(), 'ucp_interface.xlsx')
    shutil.copy(src, tmp)
    wb = openpyxl.load_workbook(tmp, read_only=True, data_only=True)
    ws = wb['★Unit Cost Projection']
    rows = {r: [c for c in row] for r, row in enumerate(ws.iter_rows(min_row=1, max_row=80, max_col=24, values_only=True), 1)}
    ucp = {}
    for r in {m[0] for m in MAPPING}:
        row = rows[r]
        ucp[r] = {y: {'capex': num(row[c - 1]), 'fom': num(row[c]), 'vom': num(row[c + 1]), 'fuel': num(row[c + 2])}
                  for y, c in YEAR_COL.items()}
    life = {}
    for r in range(59, 75):
        name, lt = rows[r][6], rows[r][7]
        if name:
            life[str(name).strip()] = num(lt)
    disc = num(rows[58][7]) or 0.05
    return ucp, life, disc


HDR = PatternFill('solid', fgColor='1F4E79')
SUB = PatternFill('solid', fgColor='D9E1F2')
OURS = PatternFill('solid', fgColor='FFF2CC')
THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
RED = PatternFill('solid', fgColor='F8CBAD')
GREEN = PatternFill('solid', fgColor='C6EFCE')
BLUE = PatternFill('solid', fgColor='BDD7EE')


def header(ws, row, values, fill=HDR, color='FFFFFF'):
    for j, v in enumerate(values, 1):
        c = ws.cell(row, j, v)
        c.fill, c.font, c.border = fill, Font(bold=True, color=color), BORDER
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)


def ratio_format(ws, rng):
    ws.conditional_formatting.add(rng, CellIsRule(operator='greaterThan', formula=['1.5'], fill=RED))
    ws.conditional_formatting.add(rng, CellIsRule(operator='between', formula=['0.67', '1.5'], fill=GREEN))
    ws.conditional_formatting.add(rng, CellIsRule(operator='lessThan', formula=['0.67'], fill=BLUE))


def widths(ws, w):
    for j, x in enumerate(w, 1):
        ws.column_dimensions[get_column_letter(j)].width = x


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--rate', type=float, default=1500.0, help='원/EUR')
    a = ap.parse_args()
    db = load_pypsa()
    ucp, life, disc = read_ucp()
    wb = openpyxl.Workbook()

    # ── 설정 ──
    ws = wb.active
    ws.title = '설정·설명'
    ws['A1'] = '★Unit Cost Projection vs PyPSA technology-data 비용 비교'
    ws['A1'].font = Font(bold=True, size=14)
    ws['A3'], ws['B3'], ws['C3'] = '환율 (원/EUR)', a.rate, '← 바꾸면 모든 원화 환산·비율이 다시 계산됨'
    ws['A4'], ws['B4'] = '할인율', disc
    ws['B3'].fill = ws['B4'].fill = OURS
    ws['B3'].font = ws['B4'].font = Font(bold=True)
    notes = [
        '자료: PyPSA technology-data (github.com/PyPSA/technology-data, outputs/costs_<연도>.csv). 대부분 덴마크 에너지청(DEA) 기술 카탈로그 기반.',
        'PyPSA 투자비 통화연도: 대부분 EUR2025 (원자료 시트 currency_year 열). 물가 보정은 하지 않음.',
        '우리 값: interface.xlsx ★Unit Cost Projection (2025, 2030, 2040, 2050 열). #REF! 셀은 빈칸.',
        '비율 = 우리 / PyPSA. 1.5 초과 빨강(우리가 비쌈), 0.67~1.5 초록(유사), 0.67 미만 파랑(우리가 쌈).',
        'FOM: PyPSA는 투자비 대비 %/년 → 원/kW/년으로 환산. ESS는 인버터 FOM만 있음(저장부 FOM 없음).',
        'VOM: 시트 머리글은 원/kWh이지만 값의 크기(석탄 약 11,000)로 보아 원/MWh로 보고 PyPSA EUR/MWh와 비교.',
        '연료비: PyPSA 연료단가(EUR/MWh_th) ÷ 발전효율 = EUR/MWh_e. 시트 연료비도 원/MWh_e로 가정.',
        'ESS(4Hr): PyPSA = 4 × battery storage(EUR/kWh) + battery inverter(EUR/kW)를 4시간 시스템 kW당 비용으로 합산.',
        '저장설비(수소·열): 시트 원/kWh 용량 vs PyPSA EUR/kWh.',
        '송전선로: 시트 원/km(선로 1km당), PyPSA EUR/MW/km → "동등 용량" = 시트 원/km ÷ PyPSA 원/MW/km (이 용량보다 실제 선로 용량이 크면 우리 비용이 쌈).',
        '해상풍력: PyPSA offwind/offwind-float 투자비는 계통연결(해저케이블·변전소) 제외.',
        '연간화 비교: CRF(할인율, 수명) × CAPEX + FOM. 수명은 각자의 값(우리: 시트 G59:H74, PyPSA: lifetime).',
    ]
    for i, t in enumerate(notes, 6):
        ws.cell(i, 1, f'• {t}')
    widths(ws, [16, 12, 60])
    RATE = "'설정·설명'!$B$3"
    DISC = "'설정·설명'!$B$4"

    # ── 비교 시트 공통 ──
    def comp_sheet(title, key, unit_ours, note_extra=''):
        s = wb.create_sheet(title)
        top = ['기술(우리)', 'PyPSA 항목', '우리 단위', 'PyPSA 단위', '비고']
        sub = []
        for y in YEARS:
            sub += [f'{y}\n우리', f'{y}\nPyPSA(EUR)', f'{y}\nPyPSA(원)', f'{y}\n비율']
        header(s, 1, top + sub)
        r = 2
        ratio_cols = []
        for row, name, tech, memo in MAPPING:
            if key in ('vom', 'fuel') and row in STORAGE_ROWS | LINE_ROWS:
                continue
            if key == 'fom' and row in STORAGE_ROWS:
                continue
            if key == 'fom' and tech == 'ESS4h':
                memo = 'PyPSA는 인버터 FOM만 있음(저장부 FOM 없음) → 비율 해석 주의'
            vals = {y: pypsa_values(db, y, tech) for y in YEARS}
            if key == 'capex':
                pu = vals[2030]['unit']
                uo = '원/kWh' if row in STORAGE_ROWS else ('원/km' if row in LINE_ROWS else '원/kW')
            elif key == 'fom':
                pu, uo = 'EUR/kW/년', '원/kW/년'
                if row in LINE_ROWS:
                    pu, uo = 'EUR/MW/km/년', '원/km/년'
                if row in STORAGE_ROWS:
                    pu = 'EUR/kWh/년'
            elif key == 'vom':
                pu, uo = 'EUR/MWh', '원/MWh'
            else:
                pu, uo = 'EUR/MWh_e', '원/MWh_e'
            s.cell(r, 1, name); s.cell(r, 2, 'ESS: battery storage×4 + inverter' if tech == 'ESS4h' else tech)
            s.cell(r, 3, uo); s.cell(r, 4, pu); s.cell(r, 5, memo)
            any_val = False
            for k, y in enumerate(YEARS):
                c0 = 6 + 4 * k
                ours = ucp[row][y][key]
                eur = vals[y][key]
                if ours is not None:
                    s.cell(r, c0, ours).fill = OURS
                    any_val = True
                if eur is not None:
                    s.cell(r, c0 + 1, eur)
                    any_val = True
                    L = get_column_letter
                    s.cell(r, c0 + 2, f'={L(c0 + 1)}{r}*{RATE}')
                    if row in LINE_ROWS and key in ('capex', 'fom'):
                        # 동등 용량(MW) = 원/km ÷ 원/MW/km
                        s.cell(r, c0 + 3, f'=IFERROR({L(c0)}{r}/{L(c0 + 2)}{r},"")').number_format = '#,##0" MW"'
                    else:
                        s.cell(r, c0 + 3, f'=IFERROR({L(c0)}{r}/{L(c0 + 2)}{r},"")').number_format = '0.00'
                for j in range(4):
                    s.cell(r, c0 + j).border = BORDER
                    if j < 3:
                        s.cell(r, c0 + j).number_format = '#,##0.0' if key != 'capex' or row not in STORAGE_ROWS else '#,##0.0'
            if not any_val:
                for j in range(1, 6 + 4 * len(YEARS)):
                    s.cell(r, j).value = None
                continue
            r += 1
        for k in range(len(YEARS)):
            col = get_column_letter(9 + 4 * k)
            ratio_cols.append(col)
            line_rows = [i for i in range(2, r) if s.cell(i, 3).value in ('원/km', '원/km/년')]
            first_line = min(line_rows) if line_rows else r
            ratio_format(s, f'{col}2:{col}{first_line - 1}')
        widths(s, [30, 34, 11, 14, 36] + [12, 11, 12, 8] * len(YEARS))
        s.freeze_panes = 'F2'
        s.row_dimensions[1].height = 32
        if note_extra:
            s.cell(r + 1, 1, note_extra).font = Font(italic=True, color='7F7F7F')
        return s

    comp_sheet('CAPEX 비교', 'capex', '원/kW')
    comp_sheet('FOM 비교', 'fom', '원/kW/년')
    comp_sheet('VOM 비교', 'vom', '원/MWh', '시트 VOM 머리글은 원/kWh이나 원/MWh로 해석')
    comp_sheet('연료비 비교', 'fuel', '원/MWh_e', 'PyPSA 연료단가 ÷ 효율. 시트 Fuel Cost 머리글은 원/kWh이나 원/MWh_e로 해석')

    # ── 수명·효율 ──
    s = wb.create_sheet('수명·효율')
    header(s, 1, ['시트 기술', '우리 수명(년)', 'PyPSA 항목', 'PyPSA 수명(2030)', 'PyPSA 수명(2040)', '수명 비율',
                  'PyPSA 효율(2030)', 'PyPSA 효율(2040)'])
    r = 2
    for name, tech in LIFE_MAP.items():
        s.cell(r, 1, name); s.cell(r, 2, life.get(name)); s.cell(r, 3, tech)
        s.cell(r, 4, pv(db, 2030, tech, 'lifetime')); s.cell(r, 5, pv(db, 2040, tech, 'lifetime'))
        s.cell(r, 6, f'=IFERROR(B{r}/E{r},"")').number_format = '0.00'
        s.cell(r, 7, pv(db, 2030, tech, 'efficiency')); s.cell(r, 8, pv(db, 2040, tech, 'efficiency'))
        s.cell(r, 2).fill = OURS
        for j in range(1, 9):
            s.cell(r, j).border = BORDER
        r += 1
    widths(s, [14, 12, 46, 14, 14, 10, 14, 14])

    # ── 연간화 비교 (2030, 2040) ──
    s = wb.create_sheet('연간화 비교')
    cols = ['기술(우리)', 'PyPSA 항목', '우리 수명', 'PyPSA 수명']
    for y in (2030, 2040):
        cols += [f'{y} 우리\n연간화', f'{y} PyPSA\n연간화', f'{y}\n비율']
    header(s, 1, cols)
    life_key = {6: 'PV', 7: 'PV', 8: 'WT', 9: 'WT', 10: 'WT', 11: 'Pumped', 14: 'Coal', 15: 'LNG', 16: 'Nuclear',
                19: 'ESS', 21: 'Electrolyser', 22: 'Electrolyser', 23: 'Fuelcell', 24: 'Fuelcell', 25: 'HP',
                27: 'H2_Storage', 29: 'H_Storage', 30: 'H_Storage'}
    r = 2
    for row, name, tech, memo in MAPPING:
        if row not in life_key or ucp[row][2030]['capex'] is None:
            continue
        lo = life.get(life_key[row])
        lp = pypsa_values(db, 2040, tech)['life']
        s.cell(r, 1, name); s.cell(r, 2, 'ESS4h' if tech == 'ESS4h' else tech); s.cell(r, 3, lo); s.cell(r, 4, lp)
        for k, y in enumerate((2030, 2040)):
            c0 = 5 + 3 * k
            o, p = ucp[row][y], pypsa_values(db, y, tech)
            if o['capex'] is None or p['capex'] is None or not lo or not lp:
                continue
            crf_o = f'{DISC}/(1-(1+{DISC})^-C{r})'
            crf_p = f'{DISC}/(1-(1+{DISC})^-D{r})'
            s.cell(r, c0, f'={o["capex"]}*{crf_o}+{o["fom"] or 0}').fill = OURS
            s.cell(r, c0 + 1, f'=({p["capex"]}*{crf_p}+{p["fom"] or 0})*{RATE}')
            L = get_column_letter
            s.cell(r, c0 + 2, f'=IFERROR({L(c0)}{r}/{L(c0 + 1)}{r},"")').number_format = '0.00'
            s.cell(r, c0).number_format = s.cell(r, c0 + 1).number_format = '#,##0'
        for j in range(1, 11):
            s.cell(r, j).border = BORDER
        r += 1
    for col in ('G', 'J'):
        ratio_format(s, f'{col}2:{col}{r - 1}')
    s.cell(r + 1, 1, '단위: 원/kW/년 (저장설비 원/kWh/년). CRF = r/(1-(1+r)^-수명), 할인율은 설정 시트 B4. '
                     'ESS는 우리 수명=ESS(30년)를 시스템 전체에 적용, PyPSA는 저장부 수명 사용(인버터 10년 미반영).').font = \
        Font(italic=True, color='7F7F7F')
    widths(s, [30, 34, 10, 10, 13, 13, 8, 13, 13, 8])
    s.freeze_panes = 'C2'

    # ── 원자료 ──
    s = wb.create_sheet('PyPSA 원자료')
    header(s, 1, ['technology', 'parameter', 'year', 'value', 'unit', 'currency_year', 'source'])
    techs = {m[2] for m in MAPPING if m[2] != 'ESS4h'} | {'battery storage', 'battery inverter', 'gas', 'uranium',
                                                           'hydro'} | set(LIFE_MAP.values())
    r = 2
    for y in YEARS:
        d = db[y].reset_index()
        d = d[d.technology.isin(techs) & d.parameter.isin(['investment', 'FOM', 'VOM', 'fuel', 'efficiency', 'lifetime'])]
        for _, x in d.sort_values(['technology', 'parameter']).iterrows():
            for j, v in enumerate([x.technology, x.parameter, y, x.value, x.unit, x.currency_year, x.source], 1):
                s.cell(r, j, v)
            r += 1
    widths(s, [46, 12, 8, 12, 16, 12, 80])
    s.auto_filter.ref = f'A1:G{r - 1}'

    path = os.path.join(OUT_DIR, '비용비교_UnitCost_vs_PyPSA.xlsx')
    wb.save(path)
    print('저장:', path)

    # 콘솔 요약 (CAPEX 비율)
    rows = []
    for row, name, tech, memo in MAPPING:
        line = row in LINE_ROWS
        rec = {'tech': name, 'pypsa': tech}
        for y in (2030, 2040):
            o, p = ucp[row][y]['capex'], pypsa_values(db, y, tech)['capex']
            rec[y] = (o / (p * a.rate)) if (o and p) else None
            if line and rec[y]:
                rec[y] = f'{rec[y]:,.0f} MW 동등'
        rows.append(rec)
    pd.set_option('display.width', 200)
    print(pd.DataFrame(rows).to_string(index=False))


if __name__ == '__main__':
    main()
