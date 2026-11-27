import os, shutil, sys, logging
import pandas as pd
import PyPSA_GUI as m

year = sys.argv[1]
wd = os.path.abspath(os.path.join('wp2v1_work', year))
os.makedirs(wd, exist_ok=True)
src = f'interface_WP2_{year}.xlsx'
dst = os.path.join(wd, 'interface.xlsx')
if not os.path.exists(dst) or os.path.getmtime(src) > os.path.getmtime(dst):
    shutil.copy2(src, dst)
m.get_base_dir = lambda: wd
m.ensure_integrated_input()
d = m.read_input_data(m.INPUT_FILE)
d = m.standardize_bus_names_in_input(d)
d['generators']['committable'] = False
n = m.create_network(d)
n.export_to_netcdf(os.path.join(wd, 'base_network.nc'))
pd.set_option('display.width', 250, 'display.max_rows', 500, 'display.max_columns', 30)
for c, attr in (('generators', 'p_nom'), ('storage_units', 'p_nom'), ('stores', 'e_nom'), ('links', 'p_nom'), ('lines', 's_nom')):
    df = getattr(n, c)
    if df.empty:
        continue
    ext = f'{attr}_extendable'
    df = df.assign(reg=df.index.str[:3], tech=df.index.str[4:].str.replace(r'^\d+_', '', regex=True))
    print(f'\n##### {c}')
    print(df.groupby('carrier').agg(cnt=(attr, 'size'), ext=(ext, 'sum'), cap=(attr, 'sum'),
                                    mx=(f'{attr}_max', lambda s: s.replace(float('inf'), -1).max()),
                                    cc=('capital_cost', 'mean'), ex=('tech', 'first')))
n.loads.assign(twh=n.loads_t.p_set.reindex(columns=n.loads.index).sum() / 1e6).to_csv(os.path.join(wd, 'loads.csv'), encoding='utf-8-sig')
for c in ('generators', 'storage_units', 'stores', 'links'):
    getattr(n, c).to_csv(os.path.join(wd, f'{c}.csv'), encoding='utf-8-sig')
