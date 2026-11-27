"""
WP2 재분석(v1): 입지(A 정부계획기반 / B 기업설문기반) × 공급조건(F / R / RG) × 2035·2040

입력 : interface_WP2_{연도}.xlsx (원본은 수정하지 않고 wp2v1_work/{연도}/interface.xlsx 로 복사해 사용)
조건 (모두 메모리에서만 적용):
  F  : '인터페이스' C1:N24 설비용량으로 모든 발전·저장·링크 고정(확장 불가), 기준망 고정
  R  : F + 재생(PV·WT), ESS(저장·충전·방전), H2_Storage, Electrolyser, Fuelcell, H_Storage 확장 허용
       (하한 = F 용량, PV·WT 상한 = 입력시트 B42/B43 잠재량 상한)
  RG : R + 필요 구간 송전 확장(run_transmission_sweep.apply_need_based, 건설비 × 1)
  B  : 지역별 Demand_Fab 평균부하를 FAB_B 값으로 교체(시간 패턴은 기존과 같음)

사용법:
  python run_wp2_v1.py --year 2040 [--only F_A R_B ...] [--check]
"""
import argparse
import os
import shutil
import time
from datetime import datetime

import numpy as np
import openpyxl
import pandas as pd

import PyPSA_GUI as m
from run_mga_sweep import solution_assigned
from run_transmission_sweep import apply_need_based

TOL_ENV = 'PYPSA_CPLEX_CONVERGETOL'
KR2CODE = {'부산울산': 'BSN', '충북': 'CBD', '대전세종충남': 'CND', '대구경북': 'GBD', '서울경기': 'GGD', '경남': 'GND',
           '강원': 'GWD', '인천': 'ICN', '전북': 'JBD', '제주': 'JJD', '광주전남': 'JND'}
FAB_B = {
    '2035': {'BSN': 614, 'CBD': 7406, 'CND': 3581, 'GBD': 554, 'GGD': 0, 'GND': 331, 'GWD': 1498, 'ICN': 0,
             'JBD': 105, 'JJD': 0, 'JND': 1892},
    '2040': {'BSN': 747, 'CBD': 9164, 'CND': 4217, 'GBD': 674, 'GGD': 0, 'GND': 403, 'GWD': 1825, 'ICN': 0,
             'JBD': 89, 'JJD': 0, 'JND': 2344},
}
# 표 항목 → (구성요소, 이름 접미어, 용량 속성)
TECH_MAP = {
    'PV': ('generators', 'PV', 'p_nom'), 'WT': ('generators', 'WT', 'p_nom'), 'LNG': ('generators', 'LNG', 'p_nom'),
    'Nuclear': ('generators', 'Nuclear', 'p_nom'), 'Hydro': ('generators', 'Hydro', 'p_nom'),
    'DR': ('generators', 'DR', 'p_nom'), 'Coal': ('generators', None, 'p_nom'),
    'ESS': ('stores', 'ESS', 'e_nom'), 'H2_Storage': ('stores', 'H2_Storage', 'e_nom'),
    'H_Storage': ('stores', 'H_Storage', 'e_nom'), 'Pumped': ('stores', 'Pumped ', 'e_nom'),
    'EV_DSM': ('stores', 'EV_DSM', 'e_nom'),
    'Electrolyser': ('links', 'Electrolyser', 'p_nom'), 'HP': ('links', 'HP', 'p_nom'), 'CHP': ('links', 'CHP', 'p_nom'),
    'EV_Charger': ('links', 'EV_Charger', 'p_nom'), 'EV_V2G': ('links', 'EV_V2G', 'p_nom'),
    'ESS_Ch': ('links', 'ESS_Ch', 'p_nom'), 'ESS_Disch': ('links', 'ESS_Disch', 'p_nom'),
    'Heat_Ch': ('links', 'Heat_Ch', 'p_nom'), 'Heat_Disch': ('links', 'Heat_Disch', 'p_nom'),
    'Fuelcell': ('links', 'Fuelcell', 'p_nom'), 'HVDC': ('links', 'HVDC', 'p_nom'),
}
EXEMPT = ('_slack', 'EV_Slack_Failsafe', 'H_Fallback', 'Fuel_Supply')
R_EXTEND = {'generators': ('PV', 'WT'), 'stores': ('ESS', 'H2_Storage', 'H_Storage'),
            'links': ('ESS_Ch', 'ESS_Disch', 'Electrolyser', 'Fuelcell')}
CASES = [f'{c}_{a}' for c in ('F', 'R', 'RG') for a in ('A', 'B')]


def prepare_workdir(year):
    wd = os.path.abspath(os.path.join('wp2v1_work', year))
    os.makedirs(wd, exist_ok=True)
    src, dst = f'interface_WP2_{year}.xlsx', os.path.join(wd, 'interface.xlsx')
    if not os.path.exists(dst) or os.path.getmtime(src) > os.path.getmtime(dst):
        shutil.copy2(src, dst)
    m.get_base_dir = lambda: wd
    return wd


def read_capacity_table(interface_path):
    ws = openpyxl.load_workbook(interface_path, read_only=True, data_only=True)['인터페이스']
    rows = list(ws.iter_rows(min_row=1, max_row=24, min_col=3, max_col=14, values_only=True))
    codes = [KR2CODE[str(v).strip()] for v in rows[0][1:]]
    tab = {}
    for r in rows[1:]:
        if r[0] is None:
            continue
        tab[str(r[0]).strip()] = {c: float(v or 0.0) for c, v in zip(codes, r[1:])}
    return pd.DataFrame(tab).T


def _names(n, comp, suffix, reg):
    df = getattr(n, comp)
    if suffix is None:
        return list(df.index[(df.carrier == 'coal') & (df.index.str[:3] == reg)])
    name = f'{reg}_{suffix}'
    return [name] if name in df.index else []


def apply_fixed_capacity(n, tab):
    """표 용량으로 고정하고, 페널티·연료공급 항목을 제외한 모든 확장을 끈다."""
    rows = []
    charger_old = n.links.p_nom.copy()
    s = float(getattr(n, 'ev_charging_options', {}).get('smart_share', 0.0))
    for tech, (comp, suffix, attr) in TECH_MAP.items():
        if tech not in tab.index:
            continue
        df = getattr(n, comp)
        for reg, val in tab.loc[tech].items():
            names = _names(n, comp, suffix, reg)
            before = float(df.loc[names, attr].sum()) if names else 0.0
            if not names:
                if val > 0:
                    print(f"[용량 고정] 경고: {reg} {tech} {val:,.0f} 대상 구성요소 없음", flush=True)
                rows.append((tech, reg, val, before, 0.0, 0))
                continue
            if suffix is None:
                f = val / before if before > 0 else 0.0
                df.loc[names, attr] = df.loc[names, attr] * f
                if before == 0 and val > 0:
                    print(f"[용량 고정] 경고: {reg} 석탄 기존 호기 없음 → {val:,.0f} MW 반영 불가", flush=True)
            elif f'{names[0]}_V1G' in df.index:
                before += float(df.at[f'{names[0]}_V1G', attr])
                df.loc[names, attr] = (1.0 - s) * val
                df.at[f'{names[0]}_V1G', attr] = s * val
            else:
                df.loc[names, attr] = val
            twin = [f'{x}_V1G' for x in names if f'{x}_V1G' in df.index]
            rows.append((tech, reg, val, before, float(df.loc[names + twin, attr].sum()), len(names)))
    for comp, attr in (('generators', 'p_nom'), ('storage_units', 'p_nom'), ('stores', 'e_nom'), ('links', 'p_nom'),
                       ('lines', 's_nom')):
        df = getattr(n, comp)
        if df.empty:
            continue
        keep = df.index.str.contains('|'.join(EXEMPT))
        df.loc[~keep, f'{attr}_extendable'] = False
    ch = [c for c in n.links_t.p_min_pu.columns if c.endswith('_EV_Charger')]
    for c in ch:
        new = float(n.links.at[c, 'p_nom'])
        if new <= 0:
            continue
        r = float(charger_old[c]) / new
        n.links_t.p_min_pu[c] *= r
        if c in n.links_t.p_max_pu.columns:
            n.links_t.p_max_pu[c] *= r
        over = float(n.links_t.p_min_pu[c].max())
        if over > 1.0:
            print(f"[용량 고정] 경고: {c} 고정충전 하한이 용량 초과(최대 {over:.2f}) → 1.0으로 제한", flush=True)
            n.links_t.p_min_pu[c] = n.links_t.p_min_pu[c].clip(upper=1.0)
    return pd.DataFrame(rows, columns=['tech', 'region', 'table', 'network_before', 'network_after', 'n_comp'])


def apply_r_extension(n, orig_max, re_share):
    for comp, techs in R_EXTEND.items():
        df = getattr(n, comp)
        attr = 'e_nom' if comp == 'stores' else 'p_nom'
        idx = [x for x in df.index if any(x == f'{x[:3]}_{t}' for t in techs)]
        df.loc[idx, f'{attr}_extendable'] = True
        df.loc[idx, f'{attr}_min'] = df.loc[idx, attr]
        mx = orig_max[comp].reindex(idx).fillna(np.inf)
        if comp == 'generators':
            mx[:] = np.inf
        df.loc[idx, f'{attr}_max'] = np.maximum(mx, df.loc[idx, attr] + 1.0)
    if re_share is not None:
        m._apply_re_potential_cap(n, re_share)
    print(f"[R 조건] 확장 허용: {sum(len(v) for v in R_EXTEND.values())}개 기술 × 지역, 재생 상한 비중={re_share}", flush=True)


def apply_fab_b(n, input_data, year):
    """Fab 수요가 없던 지역은 기본 패턴(합 1)이 적용되므로, 기존 Fab 부하의 MW 가중 평균 형상을 공통으로 쓴다."""
    p = n.loads_t.p_set
    a_mw = input_data['loads'].set_index('name')['p_set'].astype(float)
    fab = [l for l in n.loads.index if l.endswith('_Demand_Fab') and l in p.columns and a_mw.get(l, 0) > 0]
    shape = p[fab].sum(axis=1) / a_mw[fab].sum()
    rows = []
    for reg, mw in FAB_B[year].items():
        name = f'{reg}_Demand_Fab'
        if name not in n.loads.index:
            print(f"[B 배치] 경고: {name} 부하 없음", flush=True)
            continue
        old = p[name] if name in p.columns else pd.Series(0.0, index=n.snapshots)
        n.loads_t.p_set[name] = shape * mw
        rows.append((reg, old.sum() / 1e6, n.loads_t.p_set[name].sum() / 1e6))
    df = pd.DataFrame(rows, columns=['region', 'A_TWh', 'B_TWh'])
    print(f"[B 배치] Fab 수요 {df.A_TWh.sum():.2f} → {df.B_TWh.sum():.2f} TWh", flush=True)
    return df


def build(input_data, case, year, tab, re_share):
    cond, alloc = case.split('_')
    n = m.create_network(input_data)
    orig_max = {c: getattr(n, c)[('e_nom' if c == 'stores' else 'p_nom') + '_max'].copy() for c in R_EXTEND}
    chk = apply_fixed_capacity(n, tab)
    if cond in ('R', 'RG'):
        apply_r_extension(n, orig_max, re_share)
    if cond == 'RG':
        apply_need_based(n, 1.0)
    fab = apply_fab_b(n, input_data, year) if alloc == 'B' else None
    return n, chk, fab


def run_case(input_data, case, year, tab, re_share, out_dir):
    label = f'{case}_{year}'
    print(f"\n{'=' * 80}\n[WP2 v1] {label}\n{'=' * 80}", flush=True)
    t0 = time.time()
    ok, tol_used = False, None
    for tol in (None, '1e-5'):
        if tol:
            os.environ[TOL_ENV] = tol
            print(f"[WP2 v1] {label}: 수렴 실패 → convergetol {tol} 재시도", flush=True)
        n, chk, fab = build(input_data, case, year, tab, re_share)
        try:
            ok = bool(m.optimize_network(n)) and solution_assigned(n)
        finally:
            os.environ.pop(TOL_ENV, None)
        if ok:
            tol_used = tol or '1e-6'
            break
    row = {'case': label, 'ok': ok, 'convergetol': tol_used, 'elapsed_min': round((time.time() - t0) / 60, 1),
           'objective': float(n.objective) if ok else np.nan}
    if ok:
        n.export_to_netcdf(os.path.join(out_dir, f'{label}.nc'))
    chk.to_csv(os.path.join(out_dir, f'capacity_check_{label}.csv'), index=False, encoding='utf-8-sig')
    if fab is not None:
        fab.to_csv(os.path.join(out_dir, f'fab_B_{label}.csv'), index=False, encoding='utf-8-sig')
    print(f"[WP2 v1] {label} {'완료' if ok else '실패'} ({row['elapsed_min']}분) obj={row['objective']:.4e}", flush=True)
    return row


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--year', required=True, choices=['2035', '2040'])
    ap.add_argument('--only', nargs='+')
    ap.add_argument('--out')
    ap.add_argument('--check', action='store_true', help='네트워크 구성만 확인하고 최적화하지 않음')
    args = ap.parse_args()
    year = args.year
    wd = prepare_workdir(year)
    out_dir = args.out or os.path.join('results', f"WP2v1_{datetime.now().strftime('%Y%m%d')}")
    os.makedirs(out_dir, exist_ok=True)

    m.ensure_integrated_input()
    input_data = m.read_input_data(os.path.join(wd, m.INPUT_FILE))
    input_data = m.standardize_bus_names_in_input(input_data)
    if 'generators' in input_data and not input_data['generators'].empty:
        input_data['generators']['committable'] = False
    iface = os.path.join(wd, 'interface.xlsx')
    tab = read_capacity_table(iface)
    re_share = m._read_re_potential_cap(iface)

    if args.check:
        for case in (args.only or ['RG_B']):
            n, chk, fab = build(input_data, case, year, tab, re_share)
            chk.to_csv(os.path.join(out_dir, f'capacity_check_{case}_{year}.csv'), index=False, encoding='utf-8-sig')
            s = chk.groupby('tech')[['table', 'network_before', 'network_after']].sum()
            print(s.round(0).to_string())
            for c, a in (('generators', 'p_nom'), ('stores', 'e_nom'), ('links', 'p_nom')):
                df = getattr(n, c)
                e = df[df[f'{a}_extendable']]
                print(f"[{c}] 확장 가능 {len(e)}개:", sorted(set(x[4:] if x[3] == '_' else x for x in e.index)))
            print('Fab TWh', {l: round(n.loads_t.p_set[l].sum() / 1e6, 2) for l in n.loads.index
                              if l.endswith('_Demand_Fab') and l in n.loads_t.p_set})
        return

    rows = []
    for case in [c for c in CASES if not args.only or c in args.only]:
        try:
            rows.append(run_case(input_data, case, year, tab, re_share, out_dir))
        except Exception as e:
            import traceback
            traceback.print_exc()
            rows.append({'case': f'{case}_{year}', 'ok': False, 'error': str(e)})
        pd.DataFrame(rows).to_csv(os.path.join(out_dir, f'run_summary_{year}.csv'), index=False, encoding='utf-8-sig')
    print(f"\n결과 폴더: {out_dir}")


if __name__ == '__main__':
    main()
