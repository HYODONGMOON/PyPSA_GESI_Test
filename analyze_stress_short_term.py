"""
단기 스트레스 테스트 결과 지표 산출 (run_stress_short_term.py 결과 폴더)

사용법:
  python analyze_stress_short_term.py --dir results/stress_short_term_<시각> --out reports/stress_short_term_<날짜>
산출: stress_metrics.csv(케이스별 지표), stress_regional.csv(지역별), stress_corridor.csv(구간별 선로 혼잡)
"""
import argparse
import glob
import os
import shutil
import tempfile
import warnings

import pandas as pd
import pypsa

warnings.filterwarnings('ignore')
REG = ['GGD', 'ICN', 'GWD', 'CBD', 'CND', 'JBD', 'GBD', 'BSN', 'GND', 'JND', 'JJD']


def load(case_dir):
    nc = glob.glob(os.path.join(case_dir, 'optimization_result_*.nc'))[0]
    tmp = os.path.join(tempfile.gettempdir(), 'stress_analyze.nc')
    shutil.copy(nc, tmp)
    return pypsa.Network(tmp)


def penalty_gens(n):
    g = n.generators.index
    return [x for x in g if x.endswith('_H_Fallback_Gen')], [x for x in g if 'slack' in x.lower()]


def metrics(n, case):
    w = n.snapshot_weightings.generators
    g, L, S = n.generators, n.links, n.stores
    P = n.generators_t.p.mul(w, axis=0)
    hf, sl = penalty_gens(n)
    pen = hf + sl
    gmc = n.get_switchable_as_dense('Generator', 'marginal_cost')
    lmc = n.get_switchable_as_dense('Link', 'marginal_cost')
    p0 = n.links_t.p0.mul(w, axis=0)
    r = {'case': case, 'objective': float(n.objective) / 1e9}
    r['penalty_heat'] = float((P[hf] * gmc[hf]).sum().sum()) / 1e9
    r['penalty_slack'] = float((P[sl] * gmc[sl]).sum().sum() + ((g.loc[sl, 'p_nom_opt'] - g.loc[sl, 'p_nom'])
                                                                 * g.loc[sl, 'capital_cost']).sum()) / 1e9
    r['cost_sys'] = r['objective'] - r['penalty_heat'] - r['penalty_slack']
    keep = [x for x in g.index if x not in pen]
    r['opex_gen'] = float((P[keep] * gmc[keep]).sum().sum()) / 1e9
    r['opex_link'] = float((p0 * lmc.reindex(columns=p0.columns).fillna(0)).sum().sum()) / 1e9
    capex = 0.0
    for comp, df, nom in (('Generator', g, 'p_nom'), ('Link', L, 'p_nom'), ('Store', S, 'e_nom'), ('Line', n.lines, 's_nom')):
        ext = df.index[df[f'{nom}_extendable']]
        ext = [x for x in ext if x not in pen]
        capex += float(((df.loc[ext, f'{nom}_opt'] - df.loc[ext, nom]) * df.loc[ext, 'capital_cost']).sum())
    r['capex_new'] = capex / 1e9
    r['cost_other'] = r['cost_sys'] - r['opex_gen'] - r['opex_link'] - r['capex_new']
    car = g.carrier
    gen = P.sum()
    on_el = g.bus.astype(str).str.endswith('_EL')
    for c in ('nuclear', 'coal', 'gas', 'solar', 'wind', 'DR'):
        r[f'gen_{c}_TWh'] = float(gen[g.index[(car == c) & on_el]].sum()) / 1e6
    r['gas_fuel_CHP_TWh'] = float(gen[g.index[(car == 'gas') & ~on_el]].sum()) / 1e6
    chp = L.index[L.carrier == 'gas']
    r['gen_CHP_TWh'] = float(-n.links_t.p1[chp].mul(w, axis=0).sum().sum()) / 1e6
    fc = [x for x in L.index if x.endswith('_Fuelcell')]
    r['gen_fuelcell_TWh'] = float(-n.links_t.p1[fc].mul(w, axis=0).sum().sum()) / 1e6 if fc else 0.0
    r['heat_fallback_TWh'] = float(P[hf].sum().sum()) / 1e6
    r['power_slack_TWh'] = float(P[sl].sum().sum()) / 1e6
    re = g.index[car.isin(['solar', 'wind'])]
    pmax = n.generators_t.p_max_pu.reindex(columns=re).fillna(g.loc[re, 'p_max_pu']).mul(g.loc[re, 'p_nom_opt'])
    pot = pmax.mul(w, axis=0).sum()
    cur = (pot - gen[re]).clip(lower=0)
    for c, k in (('solar', 'PV'), ('wind', 'WT')):
        idx = re[car[re] == c]
        r[f'{k}_GW'] = float(g.loc[idx, 'p_nom_opt'].sum()) / 1e3
        r[f'{k}_curtail_TWh'] = float(cur[idx].sum()) / 1e6
    r['curtail_TWh'] = float(cur.sum()) / 1e6
    r['curtail_%'] = 100 * r['curtail_TWh'] / max(float(pot.sum()) / 1e6, 1e-9)
    gc = n.global_constraints
    r['CO2_price'] = float(-gc.at['CO2_limit', 'mu']) if 'CO2_limit' in gc.index and 'mu' in gc.columns else float('nan')
    el = [b for b in n.buses.index if b.endswith('_EL')]
    mp = n.buses_t.marginal_price[el]
    r['EL_price'] = float(mp.mean().mean())
    # 저장·섹터커플링
    for key, suf in (('ESS', '_ESS'), ('H_Storage', '_H_Storage'), ('H2_Storage', '_H2_Storage')):
        idx = S.index[S.index.str.endswith(suf)]
        r[f'{key}_GWh'] = float(S.loc[idx, 'e_nom_opt'].sum()) / 1e3
        r[f'{key}_added_GWh'] = float((S.loc[idx, 'e_nom_opt'] - S.loc[idx, 'e_nom']).sum()) / 1e3
    ch = L.index[L.index.str.endswith('_ESS_Ch')]
    r['ESS_GW'] = float(L.loc[ch, 'p_nom_opt'].sum()) / 1e3
    r['ESS_charge_TWh'] = float(p0[ch].clip(lower=0).sum().sum()) / 1e6
    ely = [x for x in L.index if x.endswith('_Electrolyser')]
    r['electrolyser_GW'] = float(L.loc[ely, 'p_nom_opt'].sum()) / 1e3
    r['electrolyser_TWh'] = float(p0[ely].sum().sum()) / 1e6
    v1g = [x for x in L.index if x.endswith('_EV_Charger_V1G')]
    r['V1G_charge_TWh'] = float(p0[v1g].sum().sum()) / 1e6
    hp = [x for x in L.index if x.endswith('_HP')]
    r['HP_TWh'] = float(p0[hp].sum().sum()) / 1e6
    r['line_GW'] = float(n.lines.s_nom.sum()) / 1e3
    ld = n.get_switchable_as_dense('Load', 'p_set').mul(w, axis=0).sum()
    r['demand_EL_TWh'] = float(ld[[x for x in ld.index if x.strip().endswith('_Demand_EL')]].sum()) / 1e6
    return r


def regional(n, case):
    w = n.snapshot_weightings.generators
    g, P = n.generators, n.generators_t.p.mul(w, axis=0).sum()
    re = g.index[g.carrier.isin(['solar', 'wind'])]
    pot = n.generators_t.p_max_pu.reindex(columns=re).fillna(g.loc[re, 'p_max_pu']).mul(g.loc[re, 'p_nom_opt']).mul(w, axis=0).sum()
    S, L = n.stores, n.links
    mp = n.buses_t.marginal_price
    rows = []
    for rg in REG:
        row = {'case': case, 'region': rg}
        for t in ('PV', 'WT'):
            nm = f'{rg}_{t}'
            row[f'{t}_TWh'] = float(P.get(nm, 0)) / 1e6
            row[f'{t}_curtail_TWh'] = max(float(pot.get(nm, 0) - P.get(nm, 0)), 0) / 1e6
        for key in ('ESS', 'H_Storage'):
            nm = f'{rg}_{key}'
            row[f'{key}_added_GWh'] = float(S.at[nm, 'e_nom_opt'] - S.at[nm, 'e_nom']) / 1e3 if nm in S.index else 0.0
        row['EL_price'] = float(mp[f'{rg}_EL'].mean()) if f'{rg}_EL' in mp else float('nan')
        row['heat_fallback_TWh'] = float(P.get(f'{rg}_H_Fallback_Gen', 0)) / 1e6
        row['slack_TWh'] = float(P.get(f'{rg}_slack', 0)) / 1e6
        rows.append(row)
    return rows


def corridors(n, case):
    w = n.snapshot_weightings.generators
    Ln = n.lines
    smax = n.lines_t.s_max_pu.reindex(columns=Ln.index).fillna(Ln.s_max_pu) if not n.lines_t.s_max_pu.empty \
        else pd.DataFrame({l: Ln.at[l, 's_max_pu'] for l in Ln.index}, index=n.snapshots)
    cap = smax.mul(Ln.s_nom)
    flow = n.lines_t.p0
    cong = (flow.abs() >= 0.99 * cap) & (cap > 0)
    rows = []
    for (b0, b1), idx in Ln.groupby([Ln.bus0, Ln.bus1]).groups.items():
        rows.append({'case': case, 'corridor': f"{b0[:3]}-{b1[:3]}", 's_nom_GW': float(Ln.loc[idx, 's_nom'].sum()) / 1e3,
                     'base_cap_GW': float(Ln.loc[idx, 's_nom'].mul(smax[idx].min()).sum()) / 1e3,
                     'flow_TWh': float(flow[idx].abs().mul(w, axis=0).sum().sum()) / 1e6,
                     'congested_h': float(cong[idx].any(axis=1).mul(w).sum())})
    hv = [x for x in n.links.index if x.endswith('_HVDC')]
    for l in hv:
        c = float(n.links.at[l, 'p_nom_opt'])
        f = n.links_t.p0[l]
        rows.append({'case': case, 'corridor': f"{l[:3]}-HVDC", 's_nom_GW': c / 1e3, 'base_cap_GW': c / 1e3,
                     'flow_TWh': float(f.abs().mul(w).sum()) / 1e6,
                     'congested_h': float(((f.abs() >= 0.99 * c) & (c > 0)).mul(w).sum())})
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--dir', required=True)
    ap.add_argument('--out', required=True)
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    M, R, C = [], [], []
    for d in sorted(x for x in glob.glob(os.path.join(a.dir, '*')) if os.path.isdir(x)):
        case = os.path.basename(d)
        print('분석:', case, flush=True)
        n = load(d)
        M.append(metrics(n, case)); R += regional(n, case); C += corridors(n, case)
    for name, rows in (('stress_metrics', M), ('stress_regional', R), ('stress_corridor', C)):
        pd.DataFrame(rows).to_csv(os.path.join(a.out, f'{name}.csv'), index=False, encoding='utf-8-sig')
    pd.set_option('display.width', 300, 'display.max_columns', 80)
    print(pd.DataFrame(M).set_index('case').T.round(3).to_string())


if __name__ == '__main__':
    main()
