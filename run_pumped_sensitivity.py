"""
양수발전 설정 민감도 (현재 interface.xlsx 기준, 2030)

  0_base       : 현재 설정 (Store를 전력 버스에 직접 연결, e_nom = 설비용량 MW → 1시간·손실 없음)
  P_6h_eff866  : 양수를 {R}_PHS 버스로 옮기고 충전·방전 링크(p_nom = 설비용량, 효율 0.866) 추가,
                 저장용량 = 설비용량 × 6 h (왕복 효율 0.866² ≈ 0.75, PyPSA-Eur 기본값)

interface/통합 입력 파일은 수정하지 않는다 (임시 통합 입력 + 메모리 상 변경).

사용법:
  python run_pumped_sensitivity.py
  python run_pumped_sensitivity.py --only P_6h_eff866
  python run_pumped_sensitivity.py --dry-run
"""
import argparse
import json
import os
import time
from contextlib import contextmanager
from datetime import datetime

import pandas as pd

import PyPSA_GUI as m
import run_stress_short_term as st
from run_demand_sweep import mix_rows
from run_ess_cost_sweep import summarize
from run_regional_cost_sweep import regional_capacity

PHS_HOURS = 6.0
PHS_EFF = 0.866
CASES = [('0_base', False), ('P_6h_eff866', True)]


def apply_pumped(n, hours=PHS_HOURS, eff=PHS_EFF):
    """전력 버스에 붙은 {R}_Pumped Store → 별도 버스 + 충전/방전 링크 구조"""
    if 'PHS' not in n.carriers.index:
        n.add('Carrier', 'PHS', co2_emissions=0.0)
    log = {}
    for s in [i for i in n.stores.index if i.strip().endswith('_Pumped') and not str(n.stores.at[i, 'bus']).endswith('_PHS')]:
        p_mw = float(n.stores.at[s, 'e_nom'])
        el_bus = n.stores.at[s, 'bus']
        if p_mw <= 0:
            n.remove('Store', s)
            continue
        reg = s.strip().split('_')[0]
        phs_bus = f'{reg}_PHS'
        e_nom = p_mw * hours
        n.add('Bus', phs_bus, carrier='PHS')
        n.stores.loc[s, ['bus', 'carrier', 'e_nom', 'e_initial', 'e_cyclic', 'standing_loss']] = \
            [phs_bus, 'PHS', e_nom, 0.5 * e_nom, True, 0.0]
        n.add('Link', f'{reg}_Pumped_Ch', bus0=el_bus, bus1=phs_bus, carrier='PHS', p_nom=p_mw, efficiency=eff)
        n.add('Link', f'{reg}_Pumped_Disch', bus0=phs_bus, bus1=el_bus, carrier='PHS', p_nom=p_mw, efficiency=eff)
        log[reg] = {'p_nom_MW': p_mw, 'e_nom_MWh': e_nom}
    print(f"[양수] {hours:g}h, 충·방전 효율 {eff} 적용: {json.dumps(log, ensure_ascii=False)}", flush=True)
    return log


@contextmanager
def pumped_patch(enabled, log_out):
    orig = m.create_network
    if enabled:
        def create(*a, **k):
            n = orig(*a, **k)
            log_out.update(apply_pumped(n))
            return n
        m.create_network = create
    try:
        yield
    finally:
        m.create_network = orig


def pumped_stats(n):
    w = n.snapshot_weightings.generators
    out = {}
    disch = [l for l in n.links.index if l.endswith('_Pumped_Disch')]
    ch = [l for l in n.links.index if l.endswith('_Pumped_Ch')]
    if disch:
        out['PHS_discharge_TWh'] = float(-n.links_t.p1[disch].mul(w, axis=0).sum().sum()) / 1e6
        out['PHS_charge_TWh'] = float(n.links_t.p0[ch].mul(w, axis=0).sum().sum()) / 1e6
    else:
        idx = [s for s in n.stores.index if s.strip().endswith('_Pumped')]
        p = n.stores_t.p[idx].mul(w, axis=0)
        out['PHS_discharge_TWh'] = float(p.clip(lower=0).sum().sum()) / 1e6
        out['PHS_charge_TWh'] = float(-p.clip(upper=0).sum().sum()) / 1e6
    idx = [s for s in n.stores.index if s.strip().endswith('_Pumped')]
    out['PHS_e_nom_GWh'] = float(n.stores.loc[idx, 'e_nom'].sum()) / 1e3
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--only', nargs='+')
    ap.add_argument('--dry-run', action='store_true')
    args = ap.parse_args()
    cases = [c for c in CASES if not args.only or c[0] in args.only]
    root = m.get_base_dir()
    interface_path = os.path.abspath(os.path.join(root, st.INTERFACE_FILE))
    base = st.build_base_input(interface_path)
    tag = 'dryrun' if args.dry_run else datetime.now().strftime('%Y%m%d_%H%M%S')
    out_dir = os.path.join(root, 'results', f'pumped_sensitivity_{tag}')
    os.makedirs(out_dir, exist_ok=True)
    rows, mixes, regs = [], [], []
    for label, enabled in cases:
        print(f"\n{'=' * 80}\n[양수 민감도] {label}\n{'=' * 80}", flush=True)
        t0 = time.time()
        plog = {}
        try:
            with pumped_patch(enabled, plog):
                n = m.create_network(base)
            case_dir = os.path.join(out_dir, label)
            os.makedirs(case_dir, exist_ok=True)
            with open(os.path.join(case_dir, 'applied_conditions.json'), 'w', encoding='utf-8') as f:
                json.dump({'pumped': plog, 'hours': PHS_HOURS if enabled else 1.0,
                           'efficiency': PHS_EFF if enabled else 1.0}, f, ensure_ascii=False, indent=1)
            if args.dry_run:
                print(n.stores.loc[[s for s in n.stores.index if 'Pumped' in s], ['bus', 'e_nom', 'e_initial']])
                continue
            ok = bool(m.optimize_network(n))
            row = summarize(n, label, 1.0, ok, time.time() - t0)
            row.pop('ess_cost_mult', None)
            if ok:
                row.update(pumped_stats(n))
                mixes += mix_rows(n, label)
                regs += regional_capacity(n, label)
                m.save_results(n, subdir=case_dir)
            rows.append(row)
            print(f"[양수 민감도] {label} {'완료' if ok else '실패'} ({row['elapsed_min']}분)", flush=True)
        except Exception as e:
            import traceback
            traceback.print_exc()
            rows.append({'case': label, 'ok': False, 'error': str(e)})
        pd.DataFrame(rows).to_csv(os.path.join(out_dir, 'pumped_summary.csv'), index=False, encoding='utf-8-sig')
        if mixes:
            pd.DataFrame(mixes).to_csv(os.path.join(out_dir, 'mix_by_carrier.csv'), index=False, encoding='utf-8-sig')
            pd.DataFrame(regs).to_csv(os.path.join(out_dir, 'regional_capacity.csv'), index=False, encoding='utf-8-sig')
    print(f"\n요약 파일: {out_dir}")


if __name__ == '__main__':
    main()
