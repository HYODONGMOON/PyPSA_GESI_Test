"""
결과 폴더 비교 집계 (comparision_results.xlsx '20261130' 시트 항목)

상위 폴더 아래의 결과 폴더(r1, r2, ...)마다 최신 optimization_result_*.nc 를 읽어
주요 결과를 행(항목) × 열(결과 폴더) 표로 만든다.

사용법:
  python compare_results.py results\\비교폴더                 # 하위 결과 폴더 전부
  python compare_results.py results\\비교폴더 --only r1 r3    # 일부 폴더만
  출력: <상위 폴더>\\comparison_<시각>.xlsx

단위: 에너지 MWh, 용량 MW / MWh, 배출 tCO2, 비용 천원
"""
import argparse
import glob
import json
import logging
import os
import shutil
import tempfile
from datetime import datetime

import pandas as pd
import pypsa

logging.disable(logging.WARNING)


def load_nc(path):
    """netCDF는 한글 경로를 열지 못하므로 임시 폴더로 복사해 읽는다."""
    tmp = os.path.join(tempfile.gettempdir(), f'cmp_{os.getpid()}.nc')
    shutil.copy2(path, tmp)
    try:
        return pypsa.Network(tmp)
    finally:
        os.remove(tmp)


def find_nc(folder):
    files = glob.glob(os.path.join(folder, '**', 'optimization_result_*.nc'), recursive=True)
    return max(files, key=os.path.getmtime) if files else None


def total_cost_from_stats(nc_path):
    stats = nc_path[:-3] + '_stats.json'
    if os.path.exists(stats):
        with open(stats, encoding='utf-8') as f:
            return json.load(f).get('total_cost')
    return None


def collect(n, nc_path):
    w = n.snapshot_weightings.generators
    g, L, S = n.generators, n.links, n.stores
    gp, p0, p1 = n.generators_t.p, n.links_t.p0, n.links_t.p1

    def kind(index, suffix):
        return [x for x in index if x.endswith('_' + suffix)]

    def gen(names):
        return float(gp.reindex(columns=names).fillna(0).mul(w, axis=0).sum().sum())

    def link_out(names, port='p1'):
        df = getattr(n.links_t, port).reindex(columns=names).fillna(0)
        return float(-df.mul(w, axis=0).sum().sum())

    def link_in(names):
        return float(p0.reindex(columns=names).fillna(0).mul(w, axis=0).sum().sum())

    el = g.bus.astype(str).str.endswith('_EL')
    pv = list(g.index[(g.carrier == 'solar') & el])
    wt = list(g.index[(g.carrier == 'wind') & el])
    lng = kind(g.index, 'LNG')
    coal = list(g.index[g.carrier == 'coal'])
    slack = kind(g.index, 'slack')
    chp, fc = kind(L.index, 'CHP'), kind(L.index, 'Fuelcell')

    pmax = n.get_switchable_as_dense('Generator', 'p_max_pu')

    def curtail(names):
        pot = pmax[names].mul(g.loc[names, 'p_nom_opt'], axis=1)
        return float((pot - gp[names]).clip(lower=0).mul(w, axis=0).sum().sum())

    slack_p = gp.reindex(columns=slack).fillna(0).sum(axis=1)

    co2 = n.carriers['co2_emissions'] if 'co2_emissions' in n.carriers else pd.Series(dtype=float)
    em = 0.0
    for name in g.index:
        c = float(co2.get(g.at[name, 'carrier'], 0.0) or 0.0)
        if c and 'Fuel_Supply' not in name:
            em += gen([name]) / float(g.at[name, 'efficiency'] or 1.0) * c
    gas_links = list(L.index[L.carrier == 'gas'])
    em += link_in(gas_links) * float(co2.get('gas', 0.0) or 0.0)

    cost = total_cost_from_stats(nc_path)
    cost = float(n.objective) if cost is None else float(cost)
    const = float(getattr(n, 'objective_constant', 0.0) or 0.0)

    lp = n.loads_t.p
    el_loads = [c for c in lp.columns if str(n.loads.at[c, 'bus']).endswith('_EL')]
    el_load = lp[el_loads].sum(axis=1)
    flex_names = (kind(L.index, 'EV_Charger') + kind(L.index, 'EV_Charger_V1G') + kind(L.index, 'EV_Charger_V2G')
                  + kind(L.index, 'HP') + kind(L.index, 'Electrolyser'))
    total_load = el_load + p0.reindex(columns=flex_names).fillna(0).sum(axis=1)
    mp = n.buses_t.marginal_price
    lmp = mp.reindex(columns=n.loads.loc[el_loads, 'bus']).fillna(0)
    lmp.columns = el_loads
    lmp_avg = float((lmp * lp[el_loads]).sum().sum() / lp[el_loads].sum().sum()) if el_loads else float('nan')
    gc = n.global_constraints
    co2_price = float(-gc.at['CO2_limit', 'mu']) if 'CO2_limit' in gc.index else float('nan')

    def load_e(tag):
        names = [c for c in el_loads if c.strip().endswith('_' + tag)]
        return float(lp[names].mul(w, axis=0).sum().sum())

    def cap(names):
        return float(L.loc[[x for x in names if x in L.index], 'p_nom_opt'].sum())

    rows = [
        ('수소(MWh)', '외부수소공급', gen(kind(g.index, 'H2_Offtake'))),
        ('수소(MWh)', '일반수소수요', gen(kind(g.index, 'H2_General'))),
        ('수소(MWh)', '전해조', link_out(kind(L.index, 'Electrolyser'))),
        ('열(MWh)', 'CHP', link_out(chp, 'p2')),
        ('열(MWh)', 'Fuelcell', link_out(fc, 'p2')),
        ('열(MWh)', 'HP', link_out(kind(L.index, 'HP'))),
        ('전력(MWh)', 'CHP', link_out(chp)),
        ('전력(MWh)', 'DR', gen(kind(g.index, 'DR'))),
        ('전력(MWh)', 'ESS_Disch', link_out(kind(L.index, 'ESS_Disch'))),
        ('전력(MWh)', 'EV_Charger', link_in(kind(L.index, 'EV_Charger'))),
        ('전력(MWh)', 'EV_Charger_V1G', link_in(kind(L.index, 'EV_Charger_V1G'))),
        ('전력(MWh)', 'EV_Charger_V2G', link_in(kind(L.index, 'EV_Charger_V2G'))),
        ('전력(MWh)', 'EV_V2G', link_out(kind(L.index, 'EV_V2G'))),
        ('전력(MWh)', 'Fuelcell', link_out(fc)),
        ('전력(MWh)', 'HVDC', float(p0.reindex(columns=kind(L.index, 'HVDC')).fillna(0).abs().mul(w, axis=0).sum().sum())),
        ('전력(MWh)', 'LNG', gen(lng)),
        ('전력(MWh)', '석탄', gen(coal)),
        ('전력(MWh)', '수력', gen(kind(g.index, 'Hydro'))),
        ('전력(MWh)', '원자력', gen(list(g.index[g.carrier == 'nuclear']))),
        ('전력(MWh)', '태양광', gen(pv)),
        ('전력(MWh)', '풍력', gen(wt)),
        ('slack', '전력량(TWh)', float((slack_p * w).sum()) / 1e6),
        ('slack', 'peak(MW)', float(slack_p.max())),
        ('slack', '평균(MW)', float((slack_p * w).sum() / w.sum())),
        ('출력제한(MWh)', '계', curtail(pv) + curtail(wt)),
        ('출력제한(MWh)', '태양광', curtail(pv)),
        ('출력제한(MWh)', '풍력', curtail(wt)),
        ('설비용량(MW)', '계', float(g.loc[pv + wt, 'p_nom_opt'].sum())),
        ('설비용량(MW)', '태양광', float(g.loc[pv, 'p_nom_opt'].sum())),
        ('설비용량(MW)', '풍력', float(g.loc[wt, 'p_nom_opt'].sum())),
        ('MWh', 'ESS', float(S.loc[kind(S.index, 'ESS'), 'e_nom_opt'].sum())),
        ('MW', 'ESS_charger', float(L.loc[kind(L.index, 'ESS_Ch'), 'p_nom_opt'].sum())),
        ('MW', 'ESS_discharger', float(L.loc[kind(L.index, 'ESS_Disch'), 'p_nom_opt'].sum())),
        ('MWh', 'H_storage', float(S.loc[kind(S.index, 'H_Storage'), 'e_nom_opt'].sum())),
        ('MWh', 'H2_storage', float(S.loc[kind(S.index, 'H2_Storage'), 'e_nom_opt'].sum())),
        ('MW', 'Fuelcell', float(L.loc[fc, 'p_nom_opt'].sum())),
        ('MW', 'Electrolyser', float(L.loc[kind(L.index, 'Electrolyser'), 'p_nom_opt'].sum())),
        ('tCO2', '배출량', em),
        ('천원', 'Total Cost', cost),
        ('천원', 'Total Cost(기존설비 고정비 포함)', cost + const),
        ('MW', 'Pumped_discharger', cap(kind(L.index, 'Pumped_Disch'))),
        ('MW', 'EV_V2G', cap(kind(L.index, 'EV_V2G'))),
        ('MW', 'DR', float(g.loc[kind(g.index, 'DR'), 'p_nom_opt'].sum())),
        ('수요', '전력부하(MWh)', float((el_load * w).sum())),
        ('수요', '  일반수요(MWh)', load_e('Demand_EL')),
        ('수요', '  데이터센터(MWh)', load_e('Demand_DC')),
        ('수요', '  반도체 Fab(MWh)', load_e('Demand_Fab')),
        ('수요', 'HP 투입(MWh)', link_in(kind(L.index, 'HP'))),
        ('수요', '전해조 투입(MWh)', link_in(kind(L.index, 'Electrolyser'))),
        ('수요', '피크 전력부하(MW)', float(el_load.max())),
        ('수요', '피크 부문결합 포함(MW)', float(total_load.max())),
        ('가격', 'CO2 잠재가격(천원/tCO2)', co2_price),
        ('가격', '부하가중 평균 LMP(원/kWh)', lmp_avg),
        ('기타', '분석시간(h)', float(w.sum())),
    ]
    return pd.Series({(a, b): v for a, b, v in rows})


def _ratio(a, b, scale=1.0):
    return a / b * scale if b and b == b and abs(b) > 1e-9 else float('nan')


INDICATOR_DEFS = {}


def indicators(df, years=5.0, base_pv=None, base_wt=None, growth_base='input'):
    """비교표(df)로 주요 지표 표를 만든다.
    growth_base: 'input' = 입력한 기준 설비(MW) 대비, 'prev' = 바로 왼쪽 열 대비."""
    out = {}
    cols = list(df.columns)
    for i, c in enumerate(cols):
        s = df[c]

        def v(a, b):
            x = s.get((a, b), float('nan'))
            return float(x) if x == x else 0.0

        H = v('기타', '분석시간(h)') or 8760.0
        pv, wt = v('설비용량(MW)', '태양광'), v('설비용량(MW)', '풍력')
        re = pv + wt
        pv_g, wt_g, hy_g = v('전력(MWh)', '태양광'), v('전력(MWh)', '풍력'), v('전력(MWh)', '수력')
        gen = sum(v('전력(MWh)', k) for k in ('CHP', 'LNG', '석탄', '수력', '원자력', '태양광', '풍력', 'Fuelcell'))
        ev = v('전력(MWh)', 'EV_Charger') + v('전력(MWh)', 'EV_Charger_V1G') + v('전력(MWh)', 'EV_Charger_V2G')
        hp, ely = v('수요', 'HP 투입(MWh)'), v('수요', '전해조 투입(MWh)')
        cons = v('수요', '전력부하(MWh)') + ev + hp + ely
        new_dem = v('수요', '  데이터센터(MWh)') + v('수요', '  반도체 Fab(MWh)')
        peak = v('수요', '피크 전력부하(MW)')
        curt = v('출력제한(MWh)', '계')
        ess_mw, phs_mw = v('MW', 'ESS_discharger'), v('MW', 'Pumped_discharger')
        flex_mw = ess_mw + phs_mw
        cost = v('천원', 'Total Cost(기존설비 고정비 포함)')

        if growth_base == 'prev':
            if i == 0:
                b_pv = b_wt = None
            else:
                p = df[cols[i - 1]]
                b_pv, b_wt = float(p.get(('설비용량(MW)', '태양광'), 0)), float(p.get(('설비용량(MW)', '풍력'), 0))
        else:
            b_pv, b_wt = base_pv, base_wt
        nan = float('nan')

        def growth(now, base):
            if base is None or not base or years <= 0:
                return nan, nan, nan
            return ((now - base) / years / 1e3, (now / base - 1) / years * 100,
                    ((now / base) ** (1 / years) - 1) * 100 if now > 0 else nan)

        g_re = growth(re, (b_pv + b_wt) if b_pv is not None and b_wt is not None else None)
        g_pv, g_wt = growth(pv, b_pv), growth(wt, b_wt)

        rows = [
            ('재생에너지 보급', '재생에너지 설비 (PV+WT)', 'GW', re / 1e3, '태양광 + 풍력 설비용량'),
            ('재생에너지 보급', '연평균 보급 증가량', 'GW/년', g_re[0], '(설비 − 기준 설비) ÷ 기간'),
            ('재생에너지 보급', '연평균 보급 증가율 (단순)', '%/년', g_re[1], '(설비 ÷ 기준 설비 − 1) ÷ 기간'),
            ('재생에너지 보급', '연평균 보급 증가율 (CAGR)', '%/년', g_re[2], '(설비 ÷ 기준 설비)^(1/기간) − 1'),
            ('재생에너지 보급', '태양광 연평균 증가율 (단순)', '%/년', g_pv[1], '태양광 기준'),
            ('재생에너지 보급', '풍력 연평균 증가율 (단순)', '%/년', g_wt[1], '풍력 기준'),
            ('재생에너지 보급', '재생에너지 발전 비중', '%', _ratio(pv_g + wt_g + hy_g, gen, 100), '(태양광+풍력+수력) ÷ 총발전량'),
            ('재생에너지 보급', 'VRE 발전 비중', '%', _ratio(pv_g + wt_g, gen, 100), '(태양광+풍력) ÷ 총발전량'),
            ('재생에너지 보급', '출력제한률', '%', _ratio(curt, pv_g + wt_g + curt, 100), '출력제한량 ÷ (발전량 + 출력제한량)'),
            ('재생에너지 보급', '태양광 이용률', '%', _ratio(pv_g, pv * H, 100), '발전량 ÷ (설비 × 시간)'),
            ('재생에너지 보급', '풍력 이용률', '%', _ratio(wt_g, wt * H, 100), '발전량 ÷ (설비 × 시간)'),
            ('재생에너지 보급', '재생설비 / 피크수요', '배', _ratio(re, peak), '(PV+WT) ÷ 전력부하 피크'),
            ('유연성', '(ESS+양수) / (PV+WT)', '%', _ratio(flex_mw, re, 100), '저장 방전 설비(MW) ÷ 재생 설비(MW)'),
            ('유연성', '(ESS+양수+V2G+DR) / (PV+WT)', '%',
             _ratio(flex_mw + v('MW', 'EV_V2G') + v('MW', 'DR'), re, 100), '유연성 자원 출력 합계 ÷ 재생 설비'),
            ('유연성', '(ESS+양수) / 피크수요', '%', _ratio(flex_mw, peak, 100), '저장 방전 설비 ÷ 전력부하 피크'),
            ('유연성', 'ESS 방전 설비', 'GW', ess_mw / 1e3, 'ESS_Disch 설비용량'),
            ('유연성', '양수 방전 설비', 'GW', phs_mw / 1e3, 'Pumped_Disch 설비용량'),
            ('유연성', 'ESS 평균 지속시간', 'h', _ratio(v('MWh', 'ESS'), ess_mw), 'ESS 용량(MWh) ÷ 방전 설비(MW)'),
            ('유연성', 'ESS 연간 등가 사이클', '회', _ratio(v('전력(MWh)', 'ESS_Disch'), v('MWh', 'ESS')), '연간 방전량 ÷ ESS 용량'),
            ('유연성', 'V2G 방전량', 'TWh', v('전력(MWh)', 'EV_V2G') / 1e6, 'EV_V2G 연간 방전량'),
            ('유연성', 'V2G 이용시간', 'h', _ratio(v('전력(MWh)', 'EV_V2G'), v('MW', 'EV_V2G')), 'V2G 방전량 ÷ V2G 설비'),
            ('유연성', '전해조 이용시간', 'h', _ratio(ely, v('MW', 'Electrolyser')), '전해조 투입 전력량 ÷ 설비'),
            ('수요·부문결합', '최종 전력소비', 'TWh', cons / 1e6, '전력부하(일반+데이터센터+Fab) + EV 충전 + HP + 전해조'),
            ('수요·부문결합', '피크수요 (전력부하)', 'GW', peak / 1e3, '전력부하(일반+데이터센터+Fab) 시간 최대'),
            ('수요·부문결합', '피크수요 (부문결합 포함)', 'GW', v('수요', '피크 부문결합 포함(MW)') / 1e3, '전력부하 + EV 충전 + HP + 전해조 시간 최대'),
            ('수요·부문결합', '부하율 (전력부하)', '%', _ratio(v('수요', '전력부하(MWh)'), peak * H, 100), '평균 ÷ 피크'),
            ('수요·부문결합', '신규수요(데이터센터+Fab) 비중', '%', _ratio(new_dem, cons, 100), '(데이터센터 + 반도체 Fab) ÷ 최종 전력소비'),
            ('수요·부문결합', '부문결합 전력 비중', '%', _ratio(ev + hp + ely, cons, 100), '(EV + HP + 전해조) ÷ 최종 전력소비'),
            ('수요·부문결합', '공급부족(slack) 비중', '%', _ratio(v('slack', '전력량(TWh)') * 1e6, cons, 100), 'slack 전력량 ÷ 최종 전력소비'),
            ('환경·경제', 'CO2 배출량', 'MtCO2', v('tCO2', '배출량') / 1e6, '발전 + CHP 연료 배출'),
            ('환경·경제', '발전 배출계수', 'gCO2/kWh', _ratio(v('tCO2', '배출량'), gen, 1e3), '배출량 ÷ 총발전량'),
            ('환경·경제', 'CO2 잠재가격', '천원/tCO2', v('가격', 'CO2 잠재가격(천원/tCO2)') or nan, 'CO2 상한 제약의 쌍대가격'),
            ('환경·경제', '총비용 (기존설비 고정비 포함)', '조원', cost / 1e9, 'Total Cost + 기존설비 고정비'),
            ('환경·경제', '평균 전력공급비용', '원/kWh', _ratio(cost, cons), '총비용 ÷ 최종 전력소비'),
            ('환경·경제', '부하가중 평균 LMP', '원/kWh', v('가격', '부하가중 평균 LMP(원/kWh)') or nan, 'Σ(지역 한계가격 × 전력부하) ÷ Σ전력부하'),
        ]
        out[c] = {(a, b, u): x for a, b, u, x, _ in rows}
        for a, b, u, _, d in rows:
            INDICATOR_DEFS[(a, b, u)] = d
    ind = pd.DataFrame(out)
    ind.index = pd.MultiIndex.from_tuples(ind.index, names=['구분', '지표', '단위'])
    return ind


def list_result_folders(parent):
    """결과 nc가 들어 있는 하위 폴더 이름 (이름순)"""
    subs = sorted(d for d in os.listdir(parent) if os.path.isdir(os.path.join(parent, d)))
    return [d for d in subs if find_nc(os.path.join(parent, d))]


def build_table(parent, subs, log=print, cache=None):
    """subs 순서대로 열을 만든 비교표. cache: {nc 경로: (수정시각, Series)}"""
    cols = {}
    for d in subs:
        nc = find_nc(os.path.join(parent, d))
        if nc is None:
            log(f"[건너뜀] {d}: optimization_result_*.nc 없음")
            continue
        key, mtime = os.path.abspath(nc), os.path.getmtime(nc)
        if cache is not None and key in cache and cache[key][0] == mtime:
            cols[d] = cache[key][1]
            log(f"[집계] {d}: 캐시 사용")
            continue
        log(f"[집계] {d}: {os.path.relpath(nc, parent)}")
        cols[d] = collect(load_nc(nc), nc)
        if cache is not None:
            cache[key] = (mtime, cols[d])
    if not cols:
        return None
    df = pd.DataFrame(cols)
    df.index = pd.MultiIndex.from_tuples(df.index, names=['구분', '항목'])
    return df


def save_excel(df, out, ind=None):
    sheets = [('비교', df)] + ([('주요지표', ind)] if ind is not None else [])
    with pd.ExcelWriter(out, engine='openpyxl') as wr:
        for name, d in sheets:
            d.to_excel(wr, sheet_name=name)
            ws = wr.sheets[name]
            nl = d.index.nlevels
            for i, wd in enumerate([16, 34, 12][:nl]):
                ws.column_dimensions[ws.cell(1, 1 + i).column_letter].width = wd
            for i in range(len(d.columns)):
                ws.column_dimensions[ws.cell(1, nl + 1 + i).column_letter].width = 20
            for row in ws.iter_rows(min_row=2, min_col=nl + 1):
                for c in row:
                    if isinstance(c.value, (int, float)):
                        c.number_format = '#,##0.00'


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('parent', nargs='?', default='results', help='결과 폴더들이 들어 있는 상위 폴더')
    ap.add_argument('--only', nargs='+', help='비교할 하위 폴더 이름')
    args = ap.parse_args()

    parent = os.path.abspath(args.parent)
    subs = sorted(d for d in os.listdir(parent) if os.path.isdir(os.path.join(parent, d)))
    if args.only:
        subs = [d for d in args.only if d in subs]
    df = build_table(parent, subs)
    if df is None:
        print("비교할 결과가 없습니다.")
        return
    out = os.path.join(parent, f"comparison_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
    save_excel(df, out, indicators(df))
    with pd.option_context('display.width', 250, 'display.max_columns', 30, 'display.float_format', '{:,.1f}'.format):
        print(df)
    print(f"\n저장: {out}")


if __name__ == '__main__':
    main()
