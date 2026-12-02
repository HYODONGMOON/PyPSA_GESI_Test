"""
결과 비교 뷰어 — 여러 결과 폴더의 주요 결과를 한 화면 표로 비교

사용법: python compare_results_viewer.py [상위 폴더]
  상위 폴더 아래의 결과 폴더(r1, r2, ...)를 골라 [집계]하면
  · 비교표   : 행 = 주요 결과 항목(compare_results.collect), 열 = 결과 폴더
  · 주요 지표: 재생에너지 보급·유연성·수요·환경/경제 지표(compare_results.indicators)
  를 보여준다. 기준 열 대비 차이·%, 표시 단위 변경, 엑셀 저장, 클립보드 복사를 지원한다.
"""
import json
import os
import queue
import sys
import threading
from datetime import datetime

import compare_results as cr

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SETTINGS = os.path.join(BASE_DIR, 'compare_results_viewer.json')
MODES = ['값', '기준 대비 차이', '기준 대비 %']
SCALES = {'그대로': 1.0, '÷ 1,000': 1e3, '÷ 1,000,000': 1e6}
GROWTH_BASES = {'입력한 기준 설비': 'input', '바로 왼쪽 열': 'prev'}


def _num(s):
    try:
        return float(str(s).replace(',', ''))
    except ValueError:
        return None


class CompareApp:
    def __init__(self, root, folder=None):
        import tkinter as tk
        from tkinter import ttk
        self.tk, self.ttk, self.root = tk, ttk, root
        root.title('결과 비교 뷰어')
        root.geometry('1450x880')
        cfg = self._load_cfg()
        self.var_folder = tk.StringVar(value=folder or cfg.get('folder') or os.path.join(BASE_DIR, 'results'))
        self.var_mode = tk.StringVar(value=MODES[0])
        self.var_base = tk.StringVar()
        self.var_scale = tk.StringVar(value='그대로')
        self.var_years = tk.StringVar(value=cfg.get('years', '5'))
        self.var_base_pv = tk.StringVar(value=cfg.get('base_pv', ''))
        self.var_base_wt = tk.StringVar(value=cfg.get('base_wt', ''))
        self.var_growth = tk.StringVar(value=cfg.get('growth', list(GROWTH_BASES)[0]))
        self.var_status = tk.StringVar()
        self.df = None
        self.cache = {}
        self.q = queue.Queue()

        top = ttk.Frame(root, padding=6)
        top.pack(fill='x')
        ttk.Label(top, text='상위 폴더').pack(side='left')
        ttk.Entry(top, textvariable=self.var_folder, width=100).pack(side='left', padx=4, fill='x', expand=True)
        ttk.Button(top, text='찾아보기', command=self._pick_folder).pack(side='left', padx=2)
        ttk.Button(top, text='새로고침', command=self._refresh).pack(side='left', padx=2)

        body = ttk.PanedWindow(root, orient='horizontal')
        body.pack(fill='both', expand=True, padx=6, pady=(0, 6))

        left = ttk.Frame(body, padding=4)
        ttk.Label(left, text='결과 폴더 (Ctrl/Shift로 여러 개 선택)').pack(anchor='w')
        lf = ttk.Frame(left)
        lf.pack(fill='both', expand=True)
        self.lb = tk.Listbox(lf, selectmode='extended', exportselection=False, width=34)
        sb = ttk.Scrollbar(lf, orient='vertical', command=self.lb.yview)
        self.lb.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')
        self.lb.pack(side='left', fill='both', expand=True)
        bf = ttk.Frame(left)
        bf.pack(fill='x', pady=4)
        ttk.Button(bf, text='전체 선택', command=lambda: self.lb.select_set(0, 'end')).pack(side='left', expand=True, fill='x')
        ttk.Button(bf, text='선택 해제', command=lambda: self.lb.select_clear(0, 'end')).pack(side='left', expand=True, fill='x')
        self.btn_run = ttk.Button(left, text='집계', command=self._run)
        self.btn_run.pack(fill='x', pady=(4, 0))
        body.add(left, weight=0)

        right = ttk.Frame(body, padding=4)
        opt = ttk.Frame(right)
        opt.pack(fill='x', pady=(0, 4))
        ttk.Label(opt, text='표시').pack(side='left')
        cb_mode = ttk.Combobox(opt, textvariable=self.var_mode, values=MODES, state='readonly', width=14)
        cb_mode.pack(side='left', padx=4)
        ttk.Label(opt, text='기준 열').pack(side='left', padx=(10, 0))
        self.cb_base = ttk.Combobox(opt, textvariable=self.var_base, state='readonly', width=28)
        self.cb_base.pack(side='left', padx=4)
        ttk.Label(opt, text='단위(비교표)').pack(side='left', padx=(10, 0))
        cb_scale = ttk.Combobox(opt, textvariable=self.var_scale, values=list(SCALES), state='readonly', width=12)
        cb_scale.pack(side='left', padx=4)
        ttk.Button(opt, text='엑셀 저장', command=self._save).pack(side='right', padx=2)
        ttk.Button(opt, text='클립보드 복사', command=self._copy).pack(side='right', padx=2)
        for cb in (cb_mode, self.cb_base, cb_scale):
            cb.bind('<<ComboboxSelected>>', lambda e: self._show())

        self.nb = ttk.Notebook(right)
        self.nb.pack(fill='both', expand=True)
        f_cmp = ttk.Frame(self.nb)
        self.tree = self._make_tree(f_cmp)
        self.nb.add(f_cmp, text='비교표')

        f_ind = ttk.Frame(self.nb)
        io = ttk.Frame(f_ind, padding=(0, 4))
        io.pack(fill='x')
        ttk.Label(io, text='분석 기간(년)').pack(side='left')
        ttk.Entry(io, textvariable=self.var_years, width=5).pack(side='left', padx=(2, 10))
        ttk.Label(io, text='증가율 기준').pack(side='left')
        cb_g = ttk.Combobox(io, textvariable=self.var_growth, values=list(GROWTH_BASES), state='readonly', width=14)
        cb_g.pack(side='left', padx=(2, 10))
        cb_g.bind('<<ComboboxSelected>>', lambda e: self._show())
        ttk.Label(io, text='기준 설비  태양광(GW)').pack(side='left')
        ttk.Entry(io, textvariable=self.var_base_pv, width=8).pack(side='left', padx=(2, 6))
        ttk.Label(io, text='풍력(GW)').pack(side='left')
        ttk.Entry(io, textvariable=self.var_base_wt, width=8).pack(side='left', padx=(2, 6))
        ttk.Button(io, text='적용', command=self._show).pack(side='left', padx=4)
        ttk.Label(io, text='※ 기준 설비 = 분석 기간 시작 시점(직전 기간) 설비', foreground='#666').pack(side='left', padx=8)
        self.tree_ind = self._make_tree(f_ind)
        self.nb.add(f_ind, text='주요 지표')
        self.nb.bind('<<NotebookTabChanged>>', lambda e: self._show())
        body.add(right, weight=1)

        ttk.Label(root, textvariable=self.var_status, anchor='w', padding=(6, 2)).pack(fill='x')
        root.protocol('WM_DELETE_WINDOW', self._close)
        self._refresh()
        root.after(100, self._poll)

    def _make_tree(self, parent):
        ttk = self.ttk
        tf = ttk.Frame(parent)
        tf.pack(fill='both', expand=True)
        tree = ttk.Treeview(tf, show='headings')
        ys = ttk.Scrollbar(tf, orient='vertical', command=tree.yview)
        xs = ttk.Scrollbar(tf, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        ys.pack(side='right', fill='y')
        xs.pack(side='bottom', fill='x')
        tree.pack(fill='both', expand=True)
        tree.tag_configure('g0', background='#FFFFFF')
        tree.tag_configure('g1', background='#EEF3FA')
        return tree

    # 설정
    def _load_cfg(self):
        try:
            with open(SETTINGS, encoding='utf-8') as f:
                return json.load(f)
        except Exception:
            return {}

    def _close(self):
        try:
            with open(SETTINGS, 'w', encoding='utf-8') as f:
                json.dump({'folder': self.var_folder.get(), 'years': self.var_years.get(),
                           'base_pv': self.var_base_pv.get(), 'base_wt': self.var_base_wt.get(),
                           'growth': self.var_growth.get()}, f, ensure_ascii=False, indent=1)
        except Exception:
            pass
        self.root.destroy()

    # 폴더
    def _pick_folder(self):
        from tkinter import filedialog
        d = filedialog.askdirectory(initialdir=self.var_folder.get())
        if d:
            self.var_folder.set(os.path.normpath(d))
            self._refresh()

    def _refresh(self):
        folder = self.var_folder.get()
        self.lb.delete(0, 'end')
        if not os.path.isdir(folder):
            self.var_status.set(f'폴더가 없습니다: {folder}')
            return
        self.var_status.set('결과 폴더 검색 중...')
        self.root.update_idletasks()
        subs = cr.list_result_folders(folder)
        for d in subs:
            self.lb.insert('end', d)
        self.lb.select_set(0, 'end')
        self.var_status.set(f'{len(subs)}개 결과 폴더. 비교할 폴더를 선택하고 [집계]를 누르세요.')

    # 집계
    def _run(self):
        subs = [self.lb.get(i) for i in self.lb.curselection()]
        if not subs:
            self.var_status.set('결과 폴더를 하나 이상 선택하세요.')
            return
        self.btn_run.state(['disabled'])
        parent = self.var_folder.get()

        def work():
            try:
                df = cr.build_table(parent, subs, log=lambda s: self.q.put(('log', s)), cache=self.cache)
                self.q.put(('done', df))
            except Exception as e:
                self.q.put(('error', str(e)))
        threading.Thread(target=work, daemon=True).start()

    def _poll(self):
        try:
            while True:
                kind, val = self.q.get_nowait()
                if kind == 'log':
                    self.var_status.set(val)
                elif kind == 'error':
                    self.btn_run.state(['!disabled'])
                    self.var_status.set(f'오류: {val}')
                else:
                    self.btn_run.state(['!disabled'])
                    self.df = val
                    if val is None:
                        self.var_status.set('비교할 결과가 없습니다.')
                    else:
                        cols = list(val.columns)
                        self.cb_base['values'] = cols
                        if self.var_base.get() not in cols:
                            self.var_base.set(cols[0])
                        self._show()
                        self.var_status.set(f'{len(cols)}개 결과 집계 완료 ({datetime.now():%H:%M:%S})')
        except queue.Empty:
            pass
        self.root.after(100, self._poll)

    # 표시
    def _ind_tab(self):
        return self.nb.index(self.nb.select()) == 1

    def _indicators(self):
        years = _num(self.var_years.get()) or 5.0
        pv, wt = _num(self.var_base_pv.get()), _num(self.var_base_wt.get())
        return cr.indicators(self.df, years=years,
                             base_pv=pv * 1e3 if pv else None, base_wt=wt * 1e3 if wt else None,
                             growth_base=GROWTH_BASES.get(self.var_growth.get(), 'input'))

    def _apply_mode(self, df, scale=1.0):
        mode, base = self.var_mode.get(), self.var_base.get()
        if mode == '기준 대비 차이' and base in df.columns:
            return df.sub(df[base], axis=0) / scale
        if mode == '기준 대비 %' and base in df.columns:
            b = df[base].where(df[base].abs() > 1e-9)
            return df.sub(df[base], axis=0).div(b.abs(), axis=0) * 100
        return df / scale

    def _view(self, ind=None):
        if self.df is None:
            return None
        if ind is None:
            ind = self._ind_tab()
        if ind:
            return self._apply_mode(self._indicators())
        return self._apply_mode(self.df, SCALES.get(self.var_scale.get(), 1.0))

    def _show(self):
        if self.df is None:
            return
        ind = self._ind_tab()
        view = self._view(ind)
        t = self.tree_ind if ind else self.tree
        keys = ['구분', '지표', '단위'] if ind else ['구분', '항목']
        cols = keys + list(view.columns) + (['정의'] if ind else [])
        t.delete(*t.get_children())
        t['columns'] = cols
        widths = {'구분': 110, '항목': 230, '지표': 230, '단위': 80, '정의': 330}
        for c in cols:
            t.heading(c, text=c)
            t.column(c, width=widths.get(c, 140), anchor='w' if c in widths else 'e', stretch=False)
        pct = self.var_mode.get() == '기준 대비 %'
        prev, band = None, 1
        for key, row in view.iterrows():
            grp = key[0]
            if grp != prev:
                band, prev, label = 1 - band, grp, grp
            else:
                label = ''
            vals = [('' if v != v else f'{v:,.1f}%') if pct else ('' if v != v else f'{v:,.2f}') for v in row.values]
            extra = [cr.INDICATOR_DEFS.get(key, '')] if ind else []
            t.insert('', 'end', values=[label] + list(key[1:]) + vals + extra, tags=(f'g{band}',))
        if ind and GROWTH_BASES.get(self.var_growth.get()) == 'input' and not (
                _num(self.var_base_pv.get()) and _num(self.var_base_wt.get())):
            self.var_status.set('연평균 증가율을 보려면 기준 설비(태양광·풍력 GW)를 입력하고 [적용]을 누르세요.')

    # 내보내기
    def _ind_with_defs(self, view):
        out = view.copy()
        out.insert(len(out.columns), '정의', [cr.INDICATOR_DEFS.get(k, '') for k in out.index])
        return out

    def _save(self):
        from tkinter import filedialog, messagebox
        if self.df is None:
            self.var_status.set('먼저 [집계]를 실행하세요.')
            return
        p = filedialog.asksaveasfilename(initialdir=self.var_folder.get(), defaultextension='.xlsx',
                                         initialfile=f"comparison_{datetime.now():%Y%m%d_%H%M%S}.xlsx",
                                         filetypes=[('Excel', '*.xlsx')])
        if not p:
            return
        try:
            cr.save_excel(self._view(False), p, self._ind_with_defs(self._view(True)))
            self.var_status.set(f'저장: {p}  (비교 / 주요지표 시트)')
            os.startfile(p)
        except Exception as e:
            messagebox.showerror('저장 실패', str(e))

    def _copy(self):
        if self.df is None:
            self.var_status.set('먼저 [집계]를 실행하세요.')
            return
        ind = self._ind_tab()
        view = self._ind_with_defs(self._view(True)) if ind else self._view(False)
        self.root.clipboard_clear()
        self.root.clipboard_append(view.to_csv(sep='\t'))
        self.var_status.set(f"{'주요 지표' if ind else '비교표'}를 클립보드에 복사했습니다 (엑셀에 바로 붙여넣기 가능).")


def main():
    import tkinter as tk
    root = tk.Tk()
    CompareApp(root, os.path.abspath(sys.argv[1]) if len(sys.argv) > 1 else None)
    root.mainloop()


if __name__ == '__main__':
    main()
