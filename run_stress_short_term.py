"""
단기 스트레스 테스트 연속 분석 (stress_test_short_term.xlsx)

기준: 현재 interface.xlsx. interface/통합 입력 파일은 수정하지 않는다.
통합 입력은 interface.xlsx로 임시 폴더에 새로 만들어 쓰고, 조건은 메모리 상에서만 바꾼다.

조건 (stress_test_short_term.xlsx)
  D  수요관리 조정   : 지역별 Demand_EL(MW, 연평균)을 시트 '1. 수요관리 조정' 값으로 교체
  S  섹터커플링 확대 : V1G 비중(입력시트 C38) 10%, 수전해(B49) 0.0476 TWh,
                       전 지역 ESS·H2_Storage·H_Storage·ESS_Ch·ESS_Disch 확장 허용(기존 용량 = 하한)
  G  송전망 2년 지연 : 선로별로 2029~2030년 증설분 제외
                       = 현재 용량 − ('지역간 연결(~2038)' DF열[2025~2030 증설] − DS열[2025~2028 증설])
  F  전력망 유연 운영: '인터페이스_1' E54:F75 이용률 20%, 한도 1000 h (전 선로)
  R  재생에너지 확대 : 지역별 PV 용량을 시트 '3. 재생에너지 확대' 값으로 교체

케이스: 0_base, 1.1 D, 1.2 D+S, 2.1 G, 2.2 G+S, 2.3 G+F, 2.4 G+S+F, 3.1 R, 3.2 R+S, 3.3 R+S+F

사용법:
  python run_stress_short_term.py              # 전체 실행
  python run_stress_short_term.py --only 2.1 2.4
  python run_stress_short_term.py --dry-run    # 네트워크만 만들어 조건 적용 확인 (최적화 생략)
"""
import argparse
import copy
import json
import os
import shutil
import tempfile
import time
from contextlib import contextmanager
from datetime import datetime

import openpyxl
import pandas as pd

import PyPSA_GUI as m
from run_demand_sweep import el_demand_twh, mix_rows
from run_ess_cost_sweep import summarize
from run_regional_cost_sweep import regional_capacity

STRESS_FILE = 'stress_test_short_term.xlsx'
INTERFACE_FILE = 'interface.xlsx'
REGION_CODE = {'부산울산': 'BSN', '충북': 'CBD', '대전세종충남': 'CND', '대구경북': 'GBD', '서울경기': 'GGD',
               '경남': 'GND', '강원': 'GWD', '인천': 'ICN', '전북': 'JBD', '제주': 'JJD', '광주전남': 'JND'}
SC_STORES = ('_ESS', '_H2_Storage', '_H_Storage')
SC_LINKS = ('_ESS_Ch', '_ESS_Disch')
FLEX_UTIL_PCT = 20.0
FLEX_HOURS = 1000.0

CASES = [
    ('0_base', ''),
    ('1.1_demand', 'D'),
    ('1.2_demand_SC', 'DS'),
    ('2.1_delay', 'G'),
    ('2.2_delay_SC', 'GS'),
    ('2.3_delay_flex', 'GF'),
    ('2.4_delay_SC_flex', 'GSF'),
    ('3.1_RE', 'R'),
    ('3.2_RE_SC', 'RS'),
    ('3.3_RE_SC_flex', 'RSF'),
]


def _copy(path):
    t = os.path.join(tempfile.gettempdir(), 'stress_' + os.path.basename(path))
    shutil.copy(path, t)
    return t


def _region_row(ws, row):
    out = {}
    for c in range(3, ws.max_column + 1):
        code = REGION_CODE.get(str(ws.cell(1, c).value).strip())
        v = ws.cell(row, c).value
        if code and isinstance(v, (int, float)):
            out[code] = float(v)
    return out


def read_stress(path):
    wb = openpyxl.load_workbook(_copy(path), data_only=True)
    s1, s3 = wb['1. 수요관리 조정'], wb['3. 재생에너지 확대']
    cfg = {'demand_el': _region_row(s1, 2), 'pv': _region_row(s3, 2),
           'v1g_share': float(s1['E8'].value), 'ely_twh': float(s1['C9'].value)}
    if len(cfg['demand_el']) != 11 or len(cfg['pv']) != 11:
        raise ValueError(f"지역 값 11개가 아님: Demand_EL {len(cfg['demand_el'])}, PV {len(cfg['pv'])}")
    return cfg


def read_line_tables(interface_path):
    """선로별 2년 지연 감소량(DF−DS)과 유연 운영 수전지역"""
    wb = openpyxl.load_workbook(_copy(interface_path), data_only=True)
    ws = wb['지역간 연결(~2038)']
    hdr = {}
    for c in range(1, ws.max_column + 1):
        h = ws.cell(5, c).value
        nxt = ws.cell(5, c + 1).value
        if h == 2024 and nxt == 2030:
            hdr['DE'], hdr['DF'] = c, c + 1
        elif str(h).strip() == '-2':
            hdr['DS'] = c
    if set(hdr) != {'DE', 'DF', 'DS'}:
        raise ValueError(f"'지역간 연결(~2038)' 열을 찾지 못함: {hdr}")
    delay_cut = {}
    for r in range(6, 51):
        name = ws.cell(r, 1).value
        if not name:
            continue
        df_, ds_ = (float(ws.cell(r, hdr[k]).value or 0) for k in ('DF', 'DS'))
        delay_cut[str(name).strip()] = (float(ws.cell(r, hdr['DE']).value or 0), df_, ds_)
    i1 = wb['인터페이스_1']
    load_region = {str(i1.cell(r, 1).value).strip(): (str(i1.cell(r, 9).value).strip() if i1.cell(r, 9).value else None)
                   for r in range(6, 51) if i1.cell(r, 1).value}
    return delay_cut, load_region


def build_base_input(interface_path):
    """interface.xlsx → 임시 통합 입력 (ensure_integrated_input과 같은 단계, 프로젝트 파일은 건드리지 않음)"""
    from process_regional_excel import RegionalExcelProcessor
    out = os.path.join(tempfile.gettempdir(), 'stress_integrated_input_data.xlsx')
    proc = RegionalExcelProcessor(interface_path)
    proc.output_path = out
    wb = openpyxl.load_workbook(interface_path, data_only=True)
    ok = bool(proc.read_selected_regions(wb))
    proc.read_coal_db(wb)
    for step in (proc.read_regional_data, proc.read_connections, proc.read_timeseries, proc.read_patterns):
        ok &= bool(step(wb))
    if not (ok and proc.create_integrated_data()):
        raise RuntimeError('임시 통합 입력 생성 실패')
    data = m.standardize_bus_names_in_input(m.read_input_data(out))
    data['generators']['committable'] = False
    return data


def apply_input_conditions(base, flags, stress, delay_cut):
    data = copy.deepcopy(base)
    log = {}
    if 'D' in flags:
        ld = data['loads']
        names = ld['name'].astype(str).str.strip()
        for code, v in stress['demand_el'].items():
            mask = names == f'{code}_Demand_EL'
            if mask.sum() != 1:
                raise ValueError(f'{code}_Demand_EL 부하를 찾지 못함')
            log.setdefault('Demand_EL_MW', {})[code] = (float(ld.loc[mask, 'p_set'].iloc[0]), v)
            ld.loc[mask, 'p_set'] = v
    if 'R' in flags:
        g = data['generators']
        names = g['name'].astype(str).str.strip()
        for code, v in stress['pv'].items():
            mask = names == f'{code}_PV'
            if mask.sum() != 1:
                raise ValueError(f'{code}_PV 발전기를 찾지 못함')
            log.setdefault('PV_MW', {})[code] = (float(g.loc[mask, 'p_nom'].iloc[0]), v)
            g.loc[mask, 'p_nom'] = v
    if 'S' in flags:
        st, lk = data['stores'], data['links']
        smask = st['name'].astype(str).str.strip().str.endswith(SC_STORES)
        lmask = lk['name'].astype(str).str.strip().str.endswith(SC_LINKS)
        st.loc[smask, 'e_nom_extendable'] = True
        lk.loc[lmask, 'p_nom_extendable'] = True
        log['SC_extendable'] = {'stores': int(smask.sum()), 'links': int(lmask.sum())}
    if 'G' in flags:
        ln = data['lines']
        cut_log = {}
        for i, name in ln['name'].astype(str).str.strip().items():
            if name not in delay_cut:
                continue
            _, df_, ds_ = delay_cut[name]
            cut = df_ - ds_
            if cut > 1e-6:
                old = float(ln.at[i, 's_nom'])
                ln.at[i, 's_nom'] = max(old - cut, 0.0)
                cut_log[name] = (old, float(ln.at[i, 's_nom']))
        log['line_delay_MW'] = cut_log
    return data, log


def flex_settings(data, load_region):
    out = {}
    for _, r in data['lines'].iterrows():
        base = float(r['s_nom'])
        if base > 0:
            name = str(r['name']).strip()
            out[name] = {'s_nom_flex': base * (1 + FLEX_UTIL_PCT / 100), 's_nom_base': base,
                         'time_limit': FLEX_HOURS, 'load_region': load_region.get(name)}
    return out


@contextmanager
def interface_overrides(flags, stress, flex):
    orig = (m._read_ev_charging_options, m._read_sector_power_targets, m._read_line_flex_settings)
    if 'S' in flags:
        def ev_opts(path):
            o = orig[0](path)
            print(f"[스트레스] V1G 비중 {o['smart_share']:.0%} → {stress['v1g_share']:.0%}")
            o['smart_share'] = stress['v1g_share']
            return o

        def sector_targets(path):
            o = orig[1](path)
            print(f"[스트레스] 수전해 목표 {o.get('ely_TWh')} → {stress['ely_twh']} TWh")
            o['ely_TWh'] = stress['ely_twh']
            return o
        m._read_ev_charging_options, m._read_sector_power_targets = ev_opts, sector_targets
    if 'F' in flags:
        m._read_line_flex_settings = lambda path: copy.deepcopy(flex)
    try:
        yield
    finally:
        m._read_ev_charging_options, m._read_sector_power_targets, m._read_line_flex_settings = orig


def network_checks(n):
    w = n.snapshot_weightings.generators
    g, st, lk = n.generators, n.stores, n.links
    pv = g.index[g.index.str.endswith('_PV')]
    sc_st = st.index[st.index.str.endswith(SC_STORES)]
    sc_lk = lk.index[lk.index.str.endswith(SC_LINKS)]
    ely = [l for l in lk.index if l.endswith('_Electrolyser')]
    v1g = lk.index[lk.index.str.endswith('_EV_Charger_V1G')]
    return {
        **el_demand_twh(n),
        'PV_GW': float(g.loc[pv, 'p_nom'].sum()) / 1e3,
        'SC_stores_ext': int(st.loc[sc_st, 'e_nom_extendable'].sum()),
        'SC_links_ext': int(lk.loc[sc_lk, 'p_nom_extendable'].sum()),
        'ESS_GWh_min': float(st.loc[sc_st[sc_st.str.endswith('_ESS')], 'e_nom_min'].sum()) / 1e3,
        'line_s_nom_GW': float(n.lines.s_nom.sum()) / 1e3,
        'V1G_charger_GW': float(lk.loc[v1g, 'p_nom'].sum()) / 1e3,
        'ely_target_TWh': (getattr(n, 'ely_energy_target', None) or 0) / 1e6,
        'n_electrolyser': len(ely),
    }


def run_case(base, label, flags, stress, delay_cut, load_region, out_dir, dry_run):
    print(f"\n{'=' * 80}\n[스트레스 테스트] {label} (조건: {flags or '기준'})\n{'=' * 80}", flush=True)
    t0 = time.time()
    data, log = apply_input_conditions(base, flags, stress, delay_cut)
    flex = flex_settings(data, load_region) if 'F' in flags else {}
    if flex:
        log['flex_lines'] = len(flex)
    with interface_overrides(flags, stress, flex):
        n = m.create_network(data)
        checks = network_checks(n)
        print(f"[스트레스] 적용 확인: {json.dumps(checks, ensure_ascii=False)}", flush=True)
        case_dir = os.path.join(out_dir, label)
        os.makedirs(case_dir, exist_ok=True)
        with open(os.path.join(case_dir, 'applied_conditions.json'), 'w', encoding='utf-8') as f:
            json.dump({'flags': flags, 'log': log, 'flex': flex, 'checks': checks}, f, ensure_ascii=False, indent=1)
        if dry_run:
            return {'case': label, 'flags': flags, **checks}, [], []
        ok = bool(m.optimize_network(n))
    row = summarize(n, label, 1.0, ok, time.time() - t0)
    row.pop('ess_cost_mult', None)
    row.update({'flags': flags, **checks})
    mix, reg = [], []
    if ok:
        mix, reg = mix_rows(n, label), regional_capacity(n, label)
        m.save_results(n, subdir=case_dir)
    print(f"[스트레스 테스트] {label} {'완료' if ok else '실패'} ({row['elapsed_min']}분)", flush=True)
    return row, mix, reg


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--only', nargs='+', help='케이스 번호 앞부분 (예: 0 1.1 2.4)')
    ap.add_argument('--dry-run', action='store_true')
    args = ap.parse_args()

    cases = CASES
    if args.only:
        cases = [c for c in CASES if c[0].split('_')[0] in args.only]
    root = m.get_base_dir()
    interface_path = os.path.abspath(os.path.join(root, INTERFACE_FILE))
    stress = read_stress(os.path.join(root, STRESS_FILE))
    delay_cut, load_region = read_line_tables(interface_path)
    print(f"[스트레스] 조건 파일: V1G {stress['v1g_share']:.0%}, 수전해 {stress['ely_twh']} TWh, "
          f"Demand_EL 합 {sum(stress['demand_el'].values()):,.0f} MW, PV 합 {sum(stress['pv'].values()):,.0f} MW")
    base = build_base_input(interface_path)

    tag = 'dryrun' if args.dry_run else datetime.now().strftime('%Y%m%d_%H%M%S')
    out_dir = os.path.join(root, 'results', f'stress_short_term_{tag}')
    os.makedirs(out_dir, exist_ok=True)
    rows, mixes, regs = [], [], []
    for label, flags in cases:
        try:
            row, mix, reg = run_case(base, label, flags, stress, delay_cut, load_region, out_dir, args.dry_run)
            rows.append(row); mixes += mix; regs += reg
        except Exception as e:
            import traceback
            traceback.print_exc()
            rows.append({'case': label, 'flags': flags, 'ok': False, 'error': str(e)})
        pd.DataFrame(rows).to_csv(os.path.join(out_dir, 'stress_summary.csv'), index=False, encoding='utf-8-sig')
        if mixes:
            pd.DataFrame(mixes).to_csv(os.path.join(out_dir, 'mix_by_carrier.csv'), index=False, encoding='utf-8-sig')
            pd.DataFrame(regs).to_csv(os.path.join(out_dir, 'regional_capacity.csv'), index=False, encoding='utf-8-sig')
    print(f"\n요약 파일: {out_dir}")


if __name__ == '__main__':
    main()
