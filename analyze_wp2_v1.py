"""
WP2 재분석(v1) 지표 산정: results/WP2v1_<날짜>/{F|R|RG}_{A|B}_{연도}.nc → reports/wp2v1_<날짜>/

비용(천원 → 조원 = 1e9 천원)
  운영비          : 페널티 항목을 제외한 발전기·링크·저장 marginal_cost × 출력
  추가 발전·저장 투자 : 확장 가능 설비의 capital_cost × (최적 용량 − 기준 용량), 송전 제외
  추가 망 투자     : 증설 링크(AC_expansion)·HVDC의 capital_cost × 증설 용량
  시스템 비용      : 운영비 + 추가 투자(기존 설비 고정비는 상수로 제외, 이전 보고서와 같은 기준)
  전국 총비용      : 시스템 비용 + 기존 설비 연간화 고정비(capital_cost × 기준 용량)
  인공 페널티(진단) : 전력 slack(한계비용 + 용량비), EV slack, 열 보완 발전
사용법:
  python analyze_wp2_v1.py [--src results/WP2v1_20261113]
"""
import argparse
import glob
import logging
import os
import shutil
import tempfile

import numpy as np
import pandas as pd
import pypsa

logging.disable(logging.WARNING)

REG = ['GGD', 'ICN', 'GWD', 'CBD', 'CND', 'JBD', 'GBD', 'BSN', 'GND', 'JND', 'JJD']
REGION_KR = {'BSN': '부산울산', 'CBD': '충북', 'CND': '대전세종충남', 'GBD': '대구경북', 'GGD': '서울경기',
             'GND': '경남', 'GWD': '강원', 'ICN': '인천', 'JBD': '전북', 'JJD': '제주', 'JND': '광주전남'}
HVDC_KM = {'GWD_HVDC': 230.0, 'JBD_HVDC': 250.0, 'JND_HVDC': 400.0}
AC_MIN_KM = 30.0
PEN = ('_slack', 'EV_Slack_Failsafe', 'H_Fallback')
CONG = 0.99
ZERO_C = ('solar', 'wind', 'nuclear')


def is_pen(i):
    return any(k in i for k in PEN)


def load_nc(path):
    tmp = os.path.join(tempfile.gettempdir(), 'wp2v1_' + os.path.basename(path))
    shutil.copy2(path, tmp)
    n = pypsa.Network(tmp)
    os.remove(tmp)
    return n


def branches(n):
    """지역 EL 버스 간 연결: (이름, 종류, 회랑, bus0, bus1, 용량 MW, 기존 용량 MW, 길이 km, 단가, 출력 p0, p1)"""
    out = []
    L = n.lines
    for i in L.index:
        p0 = n.lines_t.p0[i]
        cap = float(L.at[i, 's_nom_opt'] if L.at[i, 's_nom_extendable'] else L.at[i, 's_nom']) * float(L.at[i, 's_max_pu'])
        out.append(dict(name=i, kind='AC', corridor=f"{L.at[i, 'bus0'][:3]}-{L.at[i, 'bus1'][:3]}", bus0=L.at[i, 'bus0'],
                        bus1=L.at[i, 'bus1'], cap=cap, base=cap, km=max(float(L.at[i, 'length']), AC_MIN_KM),
                        cc=0.0, p0=p0, p1=-p0))
    K = n.links
    for i in K.index:
        if K.at[i, 'carrier'] == 'AC_expansion' or i in HVDC_KM:
            ext = bool(K.at[i, 'p_nom_extendable'])
            cap = float(K.at[i, 'p_nom_opt'] if ext else K.at[i, 'p_nom'])
            base = float(K.at[i, 'p_nom']) if ext else cap
            kind = 'HVDC' if i in HVDC_KM else 'AC_EXP'
            corr = f"{K.at[i, 'bus0'][:3]}-{K.at[i, 'bus1'][:3]}"
            km = HVDC_KM.get(i, np.nan)
            out.append(dict(name=i, kind=kind, corridor=corr + ('(HVDC)' if kind == 'HVDC' else ''), bus0=K.at[i, 'bus0'],
                            bus1=K.at[i, 'bus1'], cap=cap, base=base, km=km, cc=float(K.at[i, 'capital_cost']),
                            p0=n.links_t.p0[i], p1=n.links_t.p1[i]))
    return out


def analyze(path):
    case = os.path.basename(path)[:-3]
    cond, alloc, year = case.split('_')
    n = load_nc(path)
    w = n.snapshot_weightings.generators
    H = float(w.sum())
    g, K, S = n.generators, n.links, n.stores
    P = n.generators_t.p.reindex(columns=g.index).fillna(0.0)
    E = P.mul(w, axis=0).sum() / 1e6
    lam = n.buses_t.marginal_price
    loadP = n.get_switchable_as_dense('Load', 'p_set')
    elb = [f'{r}_EL' for r in REG]
    el_loads = n.loads.index[n.loads.bus.isin(elb)]
    ltype = pd.Series({l: (l.strip().split('_Demand_')[1] if '_Demand_' in l else 'other') for l in n.loads.index})
    D = loadP.mul(w, axis=0).sum() / 1e6
    nat = dict(case=case, cond=cond, alloc=alloc, year=year)
    for t in ('EL', 'DC', 'Fab', 'EV', 'H'):
        nat[f'demand_{t}_TWh'] = D[ltype.index[ltype.str.strip() == t]].sum()
    nat['demand_ELbus_TWh'] = D[el_loads].sum()
    nat['demand_all_TWh'] = D.sum()

    # ── 공급부족(진단 포함)
    sl = [x for x in g.index if x.endswith('_slack')]
    ev = [x for x in g.index if 'EV_Slack_Failsafe' in x]
    hf = [x for x in g.index if 'H_Fallback' in x]
    slP = P[sl].sum(axis=1)
    nat['slack_TWh'] = E[sl].sum()
    nat['slack_max_GW'] = slP.max() / 1e3
    nat['slack_hours'] = float(((slP > 1.0) * w).sum())
    nat['EV_slack_TWh'] = E[ev].sum()
    nat['heat_fallback_TWh'] = E[hf].sum()

    # ── 비용
    mcG = n.get_switchable_as_dense('Generator', 'marginal_cost')
    opG = (P * mcG).mul(w, axis=0).sum()
    mcK = n.get_switchable_as_dense('Link', 'marginal_cost')
    opK = (n.links_t.p0.reindex(columns=K.index).fillna(0.0) * mcK).mul(w, axis=0).sum()
    opS = (n.stores_t.p.reindex(columns=S.index).fillna(0.0) * S.marginal_cost).mul(w, axis=0).sum() \
        if not S.empty else pd.Series(dtype=float)
    pen_mask = pd.Series([is_pen(i) for i in g.index], index=g.index)
    pen_marg = opG[pen_mask].sum()
    pen_cap = (g.loc[pen_mask, 'capital_cost'] * g.loc[pen_mask, 'p_nom_opt']).sum()
    nat['op_cost_조'] = (opG[~pen_mask].sum() + opK.sum() + opS.sum()) / 1e9
    inv_gs, inv_grid, fixed = 0.0, 0.0, 0.0
    inv_by = {}
    for comp, a in (('generators', 'p_nom'), ('stores', 'e_nom'), ('links', 'p_nom'), ('storage_units', 'p_nom')):
        df = getattr(n, comp)
        if df.empty:
            continue
        df = df[[not is_pen(i) for i in df.index]]
        ext = df[f'{a}_extendable'].astype(bool)
        opt = df[f'{a}_opt'].where(ext, df[a])
        add = (opt - df[a]).clip(lower=0).where(ext, 0.0)
        cost_add = df.capital_cost * add
        fixed += float((df.capital_cost * df[a]).sum())
        grid = (df.get('carrier', pd.Series('', index=df.index)) == 'AC_expansion') | df.index.isin(list(HVDC_KM))
        inv_grid += float(cost_add[grid].sum())
        inv_gs += float(cost_add[~grid].sum())
        for i in cost_add.index[(~grid) & (cost_add > 0)]:
            tech = i[4:] if i[3] == '_' else i
            inv_by[tech] = inv_by.get(tech, 0.0) + float(cost_add[i])
    nat['inv_gen_storage_조'] = inv_gs / 1e9
    nat['inv_grid_조'] = inv_grid / 1e9
    nat['system_cost_조'] = nat['op_cost_조'] + nat['inv_gen_storage_조'] + nat['inv_grid_조']
    nat['fixed_existing_조'] = fixed / 1e9
    nat['total_cost_조'] = nat['system_cost_조'] + nat['fixed_existing_조']
    nat['cost_per_MWh_천원'] = nat['system_cost_조'] * 1e9 / (nat['demand_all_TWh'] * 1e6)
    for k, v in inv_by.items():
        nat[f'inv_{k}_조'] = v / 1e9
    nat['penalty_marginal_조'] = pen_marg / 1e9
    nat['penalty_capacity_조'] = pen_cap / 1e9
    nat['objective_조'] = float(n.objective) / 1e9
    nat['objective_constant_조'] = float(getattr(n, 'objective_constant', 0.0)) / 1e9
    nat['objective_excl_penalty_조'] = nat['objective_조'] - (pen_marg + pen_cap) / 1e9

    gc = n.global_constraints
    if not gc.empty:
        nat['CO2_cap_Mt'] = float(gc.constant.iloc[0]) / 1e6
        nat['CO2_shadow_천원/t'] = -float(gc.mu.iloc[0])
    co2 = 0.0
    em = n.carriers.co2_emissions if 'co2_emissions' in n.carriers else pd.Series(dtype=float)
    for i in g.index:
        f = em.get(g.at[i, 'carrier'], 0.0)
        if f:
            co2 += E[i] * 1e6 * f / max(float(g.at[i, 'efficiency']), 1e-9)
    nat['CO2_gen_Mt_approx'] = co2 / 1e6

    # ── 가격
    lp = loadP[el_loads]
    lb = lam[n.loads.loc[el_loads, 'bus']].values
    payS = pd.Series((lp.values * lb * w.values[:, None]).sum(axis=0), index=el_loads)
    qS = lp.mul(w, axis=0).sum()
    nat['price_EL_loadw'] = payS.sum() / qS.sum()
    fab_l = [l for l in el_loads if ltype[l].strip() == 'Fab']
    nat['price_Fab_loadw'] = payS[fab_l].sum() / qS[fab_l].sum() if qS[fab_l].sum() > 0 else np.nan

    # ── 발전·출력제한
    for car, key in (('solar', 'PV'), ('wind', 'WT'), ('nuclear', 'NUC'), ('coal', 'COAL'), ('gas', 'GAS')):
        idx = g.index[(g.carrier == car) & ~pen_mask]
        nat[f'{key}_GW'] = g.loc[idx, 'p_nom_opt'].sum() / 1e3
        nat[f'{key}_add_GW'] = (g.loc[idx, 'p_nom_opt'] - g.loc[idx, 'p_nom']).clip(lower=0).sum() / 1e3
        nat[f'{key}_TWh'] = E[idx].sum()
    re = g.index[g.carrier.isin(['solar', 'wind'])]
    pmax = n.get_switchable_as_dense('Generator', 'p_max_pu')
    avail = pmax[re].mul(g.loc[re, 'p_nom_opt'])
    curt = (avail - P[re]).clip(lower=0).mul(w, axis=0).sum() / 1e6
    nat['RE_avail_TWh'] = avail.mul(w, axis=0).sum().sum() / 1e6
    nat['curtail_TWh'] = curt.sum()
    nat['curtail_%'] = 100 * nat['curtail_TWh'] / nat['RE_avail_TWh']

    def nom(comp, suffix):
        df = getattr(n, comp)
        a = 'e_nom' if comp == 'stores' else 'p_nom'
        idx = [i for i in df.index if i.endswith(suffix) and i[3] == '_']
        return df.loc[idx, f'{a}_opt'], df.loc[idx, a]
    for key, comp, suf in (('ESS_GW', 'links', '_ESS_Disch'), ('ESS_GWh', 'stores', '_ESS'),
                           ('H2store_GWh', 'stores', '_H2_Storage'), ('Electrolyser_GW', 'links', '_Electrolyser'),
                           ('Fuelcell_GW', 'links', '_Fuelcell'), ('Hstore_GWh', 'stores', '_H_Storage')):
        o, b = nom(comp, suf)
        nat[key] = o.sum() / 1e3
        nat[key.replace('_G', '_add_G')] = (o - b).clip(lower=0).sum() / 1e3

    # ── 송전·지역 흐름
    br = branches(n)
    wd = {f'{r}_EL': pd.Series(0.0, index=n.snapshots) for r in REG}
    gross_in = {r: 0.0 for r in REG}
    gross_out = {r: 0.0 for r in REG}
    for b in br:
        for bus, p in ((b['bus0'], b['p0']), (b['bus1'], b['p1'])):
            if bus in wd:
                wd[bus] = wd[bus] + p
                gross_out[bus[:3]] += float((p.clip(lower=0) * w).sum()) / 1e6
                gross_in[bus[:3]] += float((-p.clip(upper=0) * w).sum()) / 1e6

    corr_rows, exp_rows = [], []
    df_br = pd.DataFrame([{k: v for k, v in b.items() if k not in ('p0', 'p1')} for b in br])
    df_br['key'] = df_br.corridor
    for key, grp in df_br.groupby('key'):
        names = list(grp.name)
        f = sum(next(b['p0'] for b in br if b['name'] == nm) for nm in names)
        cap = float(grp.cap.sum())
        base = float(grp.base.sum())
        util = f.abs() / cap if cap > 0 else f * 0
        cong = util >= CONG
        fwd, rev = float((f.clip(lower=0) * w).sum()) / 1e6, float((-f.clip(upper=0) * w).sum()) / 1e6
        cf, cr = float((cong & (f > 0)).mul(w).sum()), float((cong & (f < 0)).mul(w).sum())
        a, b_ = key.replace('(HVDC)', '').split('-')
        km = float(grp.km.max()) if grp.km.notna().any() else np.nan
        added = cap - base
        exp_cost = float((grp.cc * (grp.cap - grp.base)).sum())
        rent = float((f * (lam[f'{b_}_EL'] - lam[f'{a}_EL']) * w).sum())
        corr_rows.append(dict(case=case, corridor=key, type='HVDC' if 'HVDC' in key else 'AC', cap_GW=cap / 1e3,
                              base_GW=base / 1e3, added_GW=added / 1e3, flow_fwd_TWh=fwd, flow_rev_TWh=rev,
                              flow_abs_TWh=fwd + rev, cong_h=float((cong * w).sum()),
                              **{'util_mean_%': 100 * (fwd + rev) * 1e6 / (cap * H) if cap else 0,
                                 'util_max_%': 100 * float(util.max()),
                                 'cong_share_%': 100 * float((cong * w).sum()) / H},
                              cong_fwd_h=cf, cong_rev_h=cr,
                              main_dir=(f'{a}→{b_}' if fwd >= rev else f'{b_}→{a}'),
                              cong_dir=('-' if cf + cr == 0 else (f'{a}→{b_}' if cf >= cr else f'{b_}→{a}')),
                              km=km, TWhkm=(fwd + rev) * (km if km == km else 0), rent_조=rent / 1e9))
        if added > 1.0:
            exp_rows.append(dict(case=case, corridor=key, added_GW=added / 1e3, GWkm=added / 1e3 * km,
                                 annual_cost_억원=exp_cost / 1e5))
    corr = pd.DataFrame(corr_rows)
    nat['grid_TWhkm'] = corr.TWhkm.sum()
    nat['grid_cong_h_sum'] = corr.cong_h.sum()
    nat['grid_added_GW'] = corr.added_GW.sum()
    nat['grid_added_GWkm'] = sum(r['GWkm'] for r in exp_rows)
    nat['grid_rent_조'] = corr.rent_조.sum()

    # ── 지역 지표 + 수용 여력(사후 근사)
    pmaxG = pmax.reindex(columns=g.index).fillna(1.0)
    availG = pmaxG.mul(g.p_nom_opt)
    headG = (availG - P).clip(lower=0)
    reg_rows = []
    nat_spare_all = headG.loc[:, ~pen_mask].sum(axis=1)
    nat_spare_zc = headG.loc[:, g.carrier.isin(ZERO_C) & ~pen_mask].sum(axis=1)
    for r in REG:
        bus = f'{r}_EL'
        rl = [l for l in el_loads if l[:3] == r]
        q = float(lp[rl].mul(w, axis=0).sum().sum()) / 1e6
        gi = g.index[(g.bus == bus) & ~pen_mask]
        pv = [x for x in gi if g.at[x, 'carrier'] == 'solar']
        wt = [x for x in gi if g.at[x, 'carrier'] == 'wind']
        net = wd[bus]  # 양수 = 수출
        imp_head = pd.Series(0.0, index=n.snapshots)
        for b in br:
            if bus in (b['bus0'], b['bus1']):
                p = b['p0'] if b['bus0'] == bus else b['p1']
                imp_head = imp_head + (b['cap'] + p).clip(lower=0)
        loc_all = headG[gi].sum(axis=1)
        loc_zc = headG[[x for x in gi if g.at[x, 'carrier'] in ZERO_C]].sum(axis=1)
        host_all = np.minimum(loc_all + imp_head, nat_spare_all)
        slr = P[f'{r}_slack'] if f'{r}_slack' in P else pd.Series(0.0, index=n.snapshots)
        host_all = host_all.where(slr <= 1.0, 0.0)
        fab = [l for l in rl if ltype[l].strip() == 'Fab']
        fabq = float(lp[fab].mul(w, axis=0).sum().sum()) / 1e6 if fab else 0.0
        o_ess, b_ess = nom('links', '_ESS_Disch')
        o_esh, b_esh = nom('stores', '_ESS')
        reg_rows.append(dict(
            case=case, region=r, load_TWh=q, Fab_TWh=fabq, Fab_avg_GW=fabq * 1e3 / H,
            PV_GW=g.loc[pv, 'p_nom_opt'].sum() / 1e3, PV_add_GW=(g.loc[pv, 'p_nom_opt'] - g.loc[pv, 'p_nom']).clip(lower=0).sum() / 1e3,
            WT_GW=g.loc[wt, 'p_nom_opt'].sum() / 1e3, WT_add_GW=(g.loc[wt, 'p_nom_opt'] - g.loc[wt, 'p_nom']).clip(lower=0).sum() / 1e3,
            ESS_GW=o_ess.get(f'{r}_ESS_Disch', 0) / 1e3, ESS_add_GW=max(o_ess.get(f'{r}_ESS_Disch', 0) - b_ess.get(f'{r}_ESS_Disch', 0), 0) / 1e3,
            ESS_GWh=o_esh.get(f'{r}_ESS', 0) / 1e3, ESS_add_GWh=max(o_esh.get(f'{r}_ESS', 0) - b_esh.get(f'{r}_ESS', 0), 0) / 1e3,
            RE_TWh=E[pv + wt].sum(), curtail_TWh=curt.reindex(pv + wt).sum(),
            **{'curtail_%': 100 * curt.reindex(pv + wt).sum() / max(avail[pv + wt].mul(w, axis=0).sum().sum() / 1e6, 1e-9)},
            gen_TWh=E[gi].sum(), slack_TWh=float((slr * w).sum()) / 1e6, slack_max_GW=float(slr.max()) / 1e3,
            slack_h=float(((slr > 1.0) * w).sum()),
            net_import_TWh=-float((net * w).sum()) / 1e6, gross_import_TWh=gross_in[r], gross_export_TWh=gross_out[r],
            max_net_import_GW=max(-float(net.min()), 0.0) / 1e3, max_net_export_GW=max(float(net.max()), 0.0) / 1e3,
            import_hours=float(((net < -1.0) * w).sum()),
            price_loadw=float(payS[rl].sum() / qS[rl].sum()) if qS[rl].sum() > 0 else np.nan,
            price_Fab=float(payS[fab].sum() / qS[fab].sum()) if fab and qS[fab].sum() > 0 else np.nan,
            price_mean=float(lam[bus].mean()),
            host_firm_GW=float(host_all.min()) / 1e3, host_p05_GW=float(host_all.quantile(0.05)) / 1e3,
            host_zc_TWh=float((loc_zc * w).sum()) / 1e6))
    reg = pd.DataFrame(reg_rows)
    nat['host_nat_firm_GW'] = float(nat_spare_all.where(slP <= 1.0, 0.0).min()) / 1e3
    nat['host_nat_p05_GW'] = float(nat_spare_all.where(slP <= 1.0, 0.0).quantile(0.05)) / 1e3
    nat['host_nat_zc_TWh'] = float((nat_spare_zc * w).sum()) / 1e6
    nat['host_nat_zc_avgGW'] = nat['host_nat_zc_TWh'] * 1e3 / H
    nat['Fab_supplied_TWh'] = nat['demand_Fab_TWh'] - min(nat['slack_TWh'], nat['demand_Fab_TWh'])
    nat['metro_net_import_TWh'] = reg.set_index('region').loc[['GGD', 'ICN'], 'net_import_TWh'].sum()
    return nat, reg, corr, pd.DataFrame(exp_rows)


def pair_table(nat, reg):
    """같은 조건·연도에서 B − A 비교"""
    rows = []
    for (cond, year), grp in nat.groupby(['cond', 'year']):
        if set(grp.alloc) != {'A', 'B'}:
            continue
        a, b = grp[grp.alloc == 'A'].iloc[0], grp[grp.alloc == 'B'].iloc[0]
        ra = reg[reg.case == a.case].set_index('region').Fab_TWh
        rb = reg[reg.case == b.case].set_index('region').Fab_TWh
        moved = 0.5 * (rb - ra).abs().sum()
        d = b.system_cost_조 - a.system_cost_조
        rows.append(dict(cond=cond, year=year, A=a.case, B=b.case,
                         sys_A_조=a.system_cost_조, sys_B_조=b.system_cost_조, d_sys_조=d,
                         d_sys_pct=100 * d / a.system_cost_조, d_total_pct=100 * d / a.total_cost_조,
                         d_op_조=b.op_cost_조 - a.op_cost_조, d_inv_gs_조=b.inv_gen_storage_조 - a.inv_gen_storage_조,
                         d_inv_grid_조=b.inv_grid_조 - a.inv_grid_조,
                         Fab_TWh=b.demand_Fab_TWh, moved_TWh=moved,
                         d_per_moved_천원MWh=d * 1e9 / (moved * 1e6) if moved else np.nan,
                         d_per_fab_천원MWh=d * 1e9 / (b.demand_Fab_TWh * 1e6),
                         d_slack_TWh=b.slack_TWh - a.slack_TWh,
                         d_penalty_조=(b.penalty_marginal_조 + b.penalty_capacity_조) - (a.penalty_marginal_조 + a.penalty_capacity_조),
                         price_Fab_A=a.price_Fab_loadw, price_Fab_B=b.price_Fab_loadw))
    return pd.DataFrame(rows)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--src', default=sorted(glob.glob('results/WP2v1_*'))[-1])
    args = ap.parse_args()
    out = os.path.join('reports', 'wp2v1_' + os.path.basename(args.src).split('_')[-1])
    os.makedirs(out, exist_ok=True)
    files = sorted(glob.glob(os.path.join(args.src, '*_*_20[34]?.nc')))
    nats, regs, corrs, exps = [], [], [], []
    for f in files:
        a, b, c, d = analyze(f)
        nats.append(a); regs.append(b); corrs.append(c); exps.append(d)
        print('done', a['case'], f"slack={a['slack_TWh']:.2f}TWh sys={a['system_cost_조']:.2f}조", flush=True)
    nat = pd.DataFrame(nats)
    reg, corr = pd.concat(regs), pd.concat(corrs)
    exp = pd.concat(exps) if any(len(e) for e in exps) else pd.DataFrame()
    pair = pair_table(nat, reg)
    nat.to_csv(os.path.join(out, 'national.csv'), index=False, encoding='utf-8-sig')
    reg.to_csv(os.path.join(out, 'regional.csv'), index=False, encoding='utf-8-sig')
    corr.to_csv(os.path.join(out, 'corridor.csv'), index=False, encoding='utf-8-sig')
    exp.to_csv(os.path.join(out, 'expansion.csv'), index=False, encoding='utf-8-sig')
    pair.to_csv(os.path.join(out, 'pair_B_minus_A.csv'), index=False, encoding='utf-8-sig')
    with pd.ExcelWriter(os.path.join(out, 'WP2v1_지표.xlsx')) as wr:
        nat.set_index('case').T.to_excel(wr, sheet_name='전국')
        pair.to_excel(wr, sheet_name='B-A 비교', index=False)
        for col in ('Fab_TWh', 'slack_TWh', 'net_import_TWh', 'gross_import_TWh', 'gross_export_TWh', 'max_net_import_GW',
                    'max_net_export_GW', 'PV_GW', 'WT_GW', 'ESS_GW', 'ESS_GWh', 'curtail_TWh', 'price_Fab', 'host_firm_GW'):
            reg.pivot_table(index='region', columns='case', values=col).reindex(REG).rename(index=REGION_KR).to_excel(
                wr, sheet_name=f'지역_{col}'[:31])
        for col in ('cong_h', 'util_max_%', 'flow_abs_TWh', 'added_GW'):
            corr.pivot_table(index='corridor', columns='case', values=col).to_excel(wr, sheet_name=f'회랑_{col}'[:31])
        if not exp.empty:
            exp.to_excel(wr, sheet_name='망보강', index=False)
    pd.set_option('display.width', 300, 'display.max_rows', 300)
    print(nat.set_index('case')[['slack_TWh', 'slack_max_GW', 'op_cost_조', 'inv_gen_storage_조', 'inv_grid_조',
                                 'system_cost_조', 'curtail_%', 'grid_added_GW']].round(3).to_string())
    print(pair.round(3).to_string())
    print('출력:', out)


if __name__ == '__main__':
    main()
