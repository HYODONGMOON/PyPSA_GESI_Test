"""
2040 A 경로 MGA 민감도 (ε = 0.5, 1, 2, 3%)

기준 결과: results/20261117/A_2040/optimization_result_20261118_123700.nc
입력 조건: 현재 interface.xlsx (B48·B49 부문결합 목표, V1G, ESS PCS 연동 포함)
  단, 기준 결과 실행 후 interface에서 바뀐 풍력 투자비(_WT capital_cost)와 V2G 용량(_EV_V2G p_nom)은
  네트워크 생성 후 기준 결과 값으로 맞춘다 (메모리에서만)

사용법:
  python run_mga_A2040.py --check            # 생성 네트워크와 기준 결과 입력 대조만
  python run_mga_A2040.py [--eps 0.5 1 2 3]  # run_mga_sweep 절차 실행
"""
import argparse
import glob
import os
import shutil
import sys
import tempfile

import pypsa

import run_mga_sweep as r
from run_mga_2040_ess30 import compare

REF_DIR = os.path.join('results', '20261117', 'A_2040')


def load_reference():
    src = glob.glob(os.path.join(REF_DIR, '*.nc'))[0]
    tmp = os.path.join(tempfile.gettempdir(), 'mga_A2040_ref.nc')
    shutil.copy2(src, tmp)
    return pypsa.Network(tmp), src


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--eps', type=float, nargs='+', default=[0.5, 1, 2, 3])
    ap.add_argument('--check', action='store_true', help='네트워크 대조만 하고 종료')
    ap.add_argument('--b0-dir', help='B0 재사용 폴더')
    ap.add_argument('--barrier-alg', type=int, choices=[0, 1, 2, 3])
    args = ap.parse_args()

    ref, src = load_reference()
    print(f"[A2040] 기준 결과: {src}\n[A2040] 기준 목적함수 {ref.objective / 1e9:.4f}조", flush=True)
    wt = [g for g in ref.generators.index if g.endswith('_WT')]
    v2g = [l for l in ref.links.index if l.endswith('_EV_V2G')]
    wt_cost = ref.generators.loc[wt, 'capital_cost']
    v2g_cols = [c for c in ('p_nom', 'p_nom_min', 'p_nom_max') if c in ref.links.columns]
    v2g_cap = ref.links.loc[v2g, v2g_cols]
    build0 = r.build

    def build(input_data):
        n = build0(input_data)
        n.generators.loc[wt, 'capital_cost'] = wt_cost.values
        for c in v2g_cols:
            n.links.loc[v2g, c] = v2g_cap[c].values
        print(f"[A2040] 기준 결과 값 적용: 풍력 투자비 {wt_cost.iloc[0]:,.0f} ({len(wt)}개), "
              f"V2G 용량 합 {v2g_cap['p_nom'].sum():,.0f} MW ({len(v2g)}개)", flush=True)
        return n

    r.build = build
    if args.check:
        n = r.build(r.load_input())
        bad = compare(n, ref)
        print('[A2040] 기준 결과와 차이:', bad or '없음')
        return
    argv = [sys.argv[0], '--eps', *[f'{e:g}' for e in args.eps], '--no-penalty', '--tag', 'A2040']
    if args.b0_dir:
        argv += ['--b0-dir', args.b0_dir]
    if args.barrier_alg is not None:
        argv += ['--barrier-alg', str(args.barrier_alg)]
    sys.argv = argv
    r.main()


if __name__ == '__main__':
    main()
