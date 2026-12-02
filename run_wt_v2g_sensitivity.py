"""
풍력 최소용량 · V2G/V1G 민감도 연속 분석

interface/통합 입력 파일은 수정하지 않고 메모리 상에서만 조건을 바꿔 연속 실행한다.
  WT_m05 ~ WT_m20   : 풍력 최소용량('인터페이스' T3:AD3 → {R}_WT p_nom) × (1 − 5/10/15/20%)
  V2G_x2, V2G_x3    : {R}_EV_V2G 용량 × 2, × 3 (V1G 비중은 입력시트 C38 그대로)
  V1G50_V2G_x1~x3   : V1G 비중 50%(C38 대신) + V2G 용량 × 1, 2, 3

사용법:
  python run_wt_v2g_sensitivity.py [--only 케이스 ...]
"""
import argparse
import copy
import json
import os
import time
from datetime import datetime

import pandas as pd

import PyPSA_GUI as m
from run_ess_cost_sweep import summarize

CASES = ([('base', {})]
         + [(f'WT_m{p:02d}', {'wt': 1 - p / 100}) for p in (5, 10, 15, 20)]
         + [(f'V2G_x{k}', {'v2g': k}) for k in (2, 3)]
         + [(f'V1G50_V2G_x{k}', {'v1g': 0.5, 'v2g': k}) for k in (1, 2, 3)])

_orig_read_ev = m._read_ev_charging_options


def apply_case(input_data, cfg):
    data = copy.deepcopy(input_data)
    if 'wt' in cfg:
        g = data['generators']
        mask = g['name'].astype(str).str.endswith('_WT')
        for col in ('p_nom', 'p_nom_min'):
            if col in g.columns:
                g.loc[mask, col] = pd.to_numeric(g.loc[mask, col], errors='coerce') * cfg['wt']
    if 'v2g' in cfg:
        lk = data['links']
        mask = lk['name'].astype(str).str.endswith('_EV_V2G')
        for col in ('p_nom', 'p_nom_min', 'p_nom_max'):
            if col in lk.columns:
                lk.loc[mask, col] = pd.to_numeric(lk.loc[mask, col], errors='coerce') * cfg['v2g']
    share = cfg.get('v1g')

    def _read_ev(path):
        opts = _orig_read_ev(path)
        if share is not None and opts.get('fixed'):
            opts['smart_share'] = share
            print(f"[민감도] V1G 비중 {share:.0%} 적용 (C38 대신)", flush=True)
        return opts
    m._read_ev_charging_options = _read_ev
    return data


def extra_summary(n, row):
    g, P, L = n.generators, n.generators_t.p, n.links
    w = n.snapshot_weightings.generators
    for car, key in (('coal', 'coal'), ('nuclear', 'nuclear')):
        row[f'{key}_gen_TWh'] = float(P[g.index[g.carrier == car]].mul(w, axis=0).sum().sum()) / 1e6
    wt = g.index[g.carrier == 'wind']
    row['WT_min_GW'] = float(g.loc[wt, 'p_nom_min'].sum()) / 1e3
    row['WT_gen_TWh'] = float(P[wt].mul(w, axis=0).sum().sum()) / 1e6
    v2g = [l for l in L.index if l.endswith('_EV_V2G')]
    row['V2G_GW'] = float(L.loc[v2g, 'p_nom_opt'].sum()) / 1e3
    ch = [l for l in L.index if 'ev' in l.lower() and 'charg' in l.lower()]
    v1g = [l for l in ch if l.endswith('_V1G')]
    row['V1G_charger_GW'] = float(L.loc[v1g, 'p_nom_opt'].sum()) / 1e3
    row['V1G_charge_TWh'] = float(n.links_t.p0[v1g].mul(w, axis=0).sum().sum()) / 1e6 if v1g else 0.0
    row['EV_charge_peak_GW'] = float(n.links_t.p0[ch].sum(axis=1).max()) / 1e3
    pv = g.index[g.carrier == 'solar']
    row['PV_gen_TWh'] = float(P[pv].mul(w, axis=0).sum().sum()) / 1e6
    return row


def run_case(input_data, label, cfg, out_dir):
    print(f"\n{'=' * 80}\n[민감도] {label}: {cfg}\n{'=' * 80}", flush=True)
    data = apply_case(input_data, cfg)
    t0 = time.time()
    try:
        n = m.create_network(data)
        ok = bool(m.optimize_network(n))
    finally:
        m._read_ev_charging_options = _orig_read_ev
    elapsed = time.time() - t0
    if ok:
        m.save_results(n, subdir=os.path.join(out_dir, label))
    row = summarize(n, label, 1.0, ok, elapsed)
    row.pop('ess_cost_mult', None)
    row.update({'wt_mult': cfg.get('wt', 1.0), 'v2g_mult': cfg.get('v2g', 1.0), 'v1g_share': cfg.get('v1g')})
    if ok:
        extra_summary(n, row)
    print(f"[민감도] {label} 완료 ({row['elapsed_min']}분): " + json.dumps(
        {k: (round(v, 2) if isinstance(v, float) else v) for k, v in row.items()}, ensure_ascii=False), flush=True)
    return row


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--only', nargs='+')
    args = ap.parse_args()
    cases = [c for c in CASES if not args.only or c[0] in args.only]

    out_dir = os.path.join('results', f"WT_V2G_sensitivity_{datetime.now().strftime('%Y%m%d_%H%M%S')}")
    os.makedirs(out_dir, exist_ok=True)
    summary_path = os.path.join(out_dir, 'sensitivity_summary.csv')

    m.ensure_integrated_input()
    input_data = m.read_input_data(m.INPUT_FILE)
    input_data = m.standardize_bus_names_in_input(input_data)
    if 'generators' in input_data and not input_data['generators'].empty:
        input_data['generators']['committable'] = False

    rows = []
    for label, cfg in cases:
        try:
            rows.append(run_case(input_data, label, cfg, out_dir))
        except Exception as e:
            print(f"[민감도] {label} 오류: {e}", flush=True)
            rows.append({'case': label, 'ok': False, 'error': str(e)})
        pd.DataFrame(rows).to_csv(summary_path, index=False, encoding='utf-8-sig')

    print("\n[민감도] 전체 요약")
    print(pd.DataFrame(rows).round(3).to_string(index=False))
    print(f"\n요약 파일: {summary_path}")


if __name__ == '__main__':
    main()
