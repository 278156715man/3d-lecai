# -*- coding: utf-8 -*-
"""乐彩3D 三合一工作台
把「金银铜三跨」「定和尾」「不定位胆码3+1」三个抓取/计分程序合并到一个窗口，
每个栏目一页：抓本期、抓区间、生成积分榜、前5加权（结果直接显示在界面上）。

三个原程序保持不动，本程序按路径动态加载它们（互不影响各自的目录与数据）。
运行环境：Python 3.8 + openpyxl（原程序依赖）。
"""
import io
import os
import sys
import csv
import queue
import threading
import importlib.util
import datetime
import tkinter as tk
from tkinter import ttk, messagebox

BASE = r'E:\WPS云盘保存\3D三\乐彩抓取数据'

CATS = [
    {'key': 'kuadu', 'name': '金银铜三跨',
     'path': os.path.join(BASE, '乐彩3D三跨积分榜.py'),
     'cols': ['金跨', '银跨', '铜跨'],
     'w': {'金跨': 3, '银跨': 2, '铜跨': 1},
     'unit': '跨度', 'note': '加权：金3 · 银2 · 铜1'},
    {'key': 'hewei', 'name': '定和尾',
     'path': os.path.join(BASE, '合尾排名抓取', '乐彩3D三尾积分榜.py'),
     'cols': ['金尾', '银尾', '铜尾'],
     'w': {'金尾': 3, '银尾': 2, '铜尾': 1},
     'unit': '和尾', 'note': '加权：金3 · 银2 · 铜1'},
    {'key': 'danma', 'name': '胆码3+1',
     'path': os.path.join(BASE, '胆码3+1排名抓取', '乐彩3D胆码3+1积分榜.py'),
     'cols': ['胆1', '胆2', '胆3', '独胆'],
     'w': {'胆1': 2, '胆2': 2, '胆3': 2, '独胆': 4},
     'unit': '胆码', 'note': '加权：三胆每码2 · 独胆4'},
]

_MOD_CACHE = {}


def load_mod(cfg):
    """按路径加载原程序模块（只加载一次）"""
    key = cfg['path']
    if key in _MOD_CACHE:
        return _MOD_CACHE[key]
    if not os.path.isfile(key):
        raise RuntimeError('找不到原程序：%s' % key)
    alias = 'lekecai_' + cfg['key']
    spec = importlib.util.spec_from_file_location(alias, key)
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    _MOD_CACHE[key] = m
    return m


# ==================== 数据计算 ====================
def _zu6_count(n):
    """n 个号码的组六复式注数 = C(n,3)"""
    if n < 3:
        return 0
    v = 1
    for i in range(3):
        v = v * (n - i) // (i + 1)
    return v


def compute_top(mod, cfg, period, topn=5, k=4):
    """返回 (前N行, 加权定k个, 明细状态说明)
    前5 = 累计总分前 topn（末位并列全取）；权重见 cfg['w']"""
    people, _y, _m, _d, _last = mod.build_people(mod.BOARD_MONTH)
    pool = sorted(people.values(), key=lambda p: (-p['total'], p['name']))
    if not pool:
        return [], [], '还没有累计积分数据，请先抓取并生成积分榜'
    if len(pool) > topn:
        edge = pool[topn - 1]['total']
        pool = [p for p in pool if p['total'] >= edge]
    detail = mod.load_detail_csv(period)
    ok_state = ('计入', '超时计入')
    valid = {}
    for d in detail:
        if str(d.get('状态') or '') in ok_state:
            valid[str(d.get('UID') or '').strip()] = d
    wgt, cnt = {}, {}
    rows = []
    for i, p in enumerate(pool, 1):
        d = valid.get(str(p['uid']).strip()) or {}
        vals = []
        once = set()
        for c in cfg['cols']:
            v = str(d.get(c) or '').strip()
            vals.append(v)
            if v.isdigit():
                dg = int(v)
                wgt[dg] = wgt.get(dg, 0) + cfg['w'][c]
                once.add(dg)
        for dg in once:
            cnt[dg] = cnt.get(dg, 0) + 1
        rows.append({'rank': i, 'name': p['name'], 'uid': p['uid'],
                     'vals': vals, 'score': d.get('得分', ''),
                     'total': p['total'],
                     'miss': (not d)})
    top4 = sorted(wgt, key=lambda x: (-wgt[x], -cnt.get(x, 0), x))[:k]
    msg = ''
    miss = [r['name'] for r in rows if r['miss']]
    if miss:
        msg = '%s 期未找到：%s 的预测' % (period, '、'.join(miss))
    return rows, top4, msg


# ==================== 界面 ====================
def start_gui():
    root = tk.Tk()
    root.title('乐彩3D 三合一工作台（三跨 / 合尾 / 胆码3+1）')
    root.geometry('1180x760')

    nb = ttk.Notebook(root)
    nb.pack(fill='both', expand=True, padx=6, pady=6)

    today = datetime.date.today()
    panels = []
    for cfg in CATS:
        p = Panel(nb, cfg, today)
        nb.add(p, text='  %s  ' % cfg['name'])
        panels.append(p)

    bar = ttk.Frame(root)
    bar.pack(fill='x', padx=8, pady=(0, 6))
    ttk.Label(bar, text='提示：抓取走本机直连；开奖号留空则自动读 3D彩票数据.xlsx。'
                        '三个栏目各自独立保存数据与 Excel。',
              foreground='#666').pack(side='left')
    root.mainloop()


class Panel(ttk.Frame):
    def __init__(self, master, cfg, today):
        ttk.Frame.__init__(self, master)
        self.cfg = cfg
        self.q = queue.Queue()
        self.busy = False
        try:
            self.mod = load_mod(cfg)
        except Exception as e:                   # noqa: BLE001
            self.mod = None
            err = str(e)
        else:
            err = ''
        self.outdir = getattr(self.mod, 'OUT_DIR', '') if self.mod else ''

        top = ttk.Frame(self)
        top.pack(fill='x', padx=8, pady=(8, 2))
        ttk.Label(top, text='数据目录：').pack(side='left')
        ttk.Label(top, text=(self.outdir or '（未加载）'),
                  foreground='#1F6FB2').pack(side='left')
        ttk.Button(top, text='打开目录', width=9,
                   command=self.open_dir).pack(side='left', padx=6)
        ttk.Label(top, text=cfg['note'], foreground='#666').pack(side='right')

        r2 = ttk.Frame(self)
        r2.pack(fill='x', padx=8, pady=2)
        ttk.Label(r2, text='期号').pack(side='left')
        self.v_period = tk.StringVar(value=self.default_period())
        self.cb_period = ttk.Combobox(r2, textvariable=self.v_period, width=10)
        self.cb_period.pack(side='left', padx=(2, 10))
        ttk.Label(r2, text='tid').pack(side='left')
        self.v_tid = tk.StringVar()
        self.cb_tid = ttk.Combobox(r2, textvariable=self.v_tid, width=12)
        self.cb_tid.pack(side='left', padx=(2, 10))
        ttk.Label(r2, text='开奖号').pack(side='left')
        self.v_kj = tk.StringVar()
        ttk.Entry(r2, textvariable=self.v_kj, width=12).pack(side='left', padx=(2, 10))
        ttk.Label(r2, text='前N').pack(side='left')
        self.v_n = tk.StringVar(value='5')
        self.cb_n = ttk.Combobox(r2, textvariable=self.v_n, width=4,
                                 values=['4', '5', '6', '7', '8'])
        self.cb_n.pack(side='left', padx=(2, 6))
        self.cb_n.bind('<<ComboboxSelected>>', lambda e: self.do_top())
        ttk.Label(r2, text='定几码').pack(side='left')
        self.v_k = tk.StringVar(value='4')
        self.cb_k = ttk.Combobox(r2, textvariable=self.v_k, width=4,
                                 values=['3', '4', '5', '6', '7', '8'])
        self.cb_k.pack(side='left', padx=(2, 10))
        self.cb_k.bind('<<ComboboxSelected>>', lambda e: self.do_top())

        r3 = ttk.Frame(self)
        r3.pack(fill='x', padx=8, pady=2)
        ttk.Label(r3, text='区间').pack(side='left')
        self.v_p1 = tk.StringVar(value=self.default_period())
        self.cb_p1 = ttk.Combobox(r3, textvariable=self.v_p1, width=10)
        self.cb_p1.pack(side='left', padx=(2, 4))
        ttk.Label(r3, text='→').pack(side='left')
        self.v_p2 = tk.StringVar(value=self.default_period())
        self.cb_p2 = ttk.Combobox(r3, textvariable=self.v_p2, width=10)
        self.cb_p2.pack(side='left', padx=(4, 10))

        # 期号一变（下拉选或手输）就自动带出该期 tid
        self._map_cache = {}
        self.cb_period.bind('<<ComboboxSelected>>', self.auto_fill_tid)
        self.cb_tid.bind('<<ComboboxSelected>>', self.auto_fill_period)
        self.v_period.trace_add('write', self.on_period_typed)

        r4 = ttk.Frame(self)
        r4.pack(fill='x', padx=8, pady=(4, 6))
        for txt, fn, w in (('抓本期', self.do_period, 10),
                           ('抓区间', self.do_history, 10),
                           ('生成积分榜', self.do_board, 12),
                           ('刷新前5加权', self.do_top, 12),
                           ('打开Excel', self.open_xlsx, 11)):
            ttk.Button(r4, text=txt, width=w, command=fn).pack(side='left', padx=3)
        self.v_status = tk.StringVar(value=('加载失败：%s' % err) if err else '就绪')
        ttk.Label(r4, textvariable=self.v_status, foreground='#666').pack(side='left', padx=12)

        body = ttk.Panedwindow(self, orient='horizontal')
        body.pack(fill='both', expand=True, padx=8, pady=(0, 8))

        left = ttk.Frame(body)
        ttk.Label(left, text='运行日志').pack(anchor='w')
        self.txt = tk.Text(left, height=18, wrap='char', font=('Consolas', 9))
        sb = ttk.Scrollbar(left, orient='vertical', command=self.txt.yview)
        self.txt.configure(yscrollcommand=sb.set)
        self.txt.pack(side='left', fill='both', expand=True)
        sb.pack(side='right', fill='y')
        body.add(left, weight=3)

        right = ttk.Frame(body)
        body.add(right, weight=2)

        # ---- 上：前5加权 ----
        up = ttk.Frame(right)
        up.pack(fill='both', expand=True)
        ttk.Label(up, text='累计前N 的当日预测 + 加权结果').pack(anchor='w')
        self.v_res = tk.StringVar(value='点“刷新前5加权”出结果')
        lab = tk.Label(up, textvariable=self.v_res, font=('微软雅黑', 15, 'bold'),
                       fg='#C00000', anchor='w', justify='left', wraplength=540)
        lab.pack(fill='x', pady=(2, 6))
        cols = ['rank', 'name'] + cfg['cols'] + ['total', 'score']
        self.tree = ttk.Treeview(up, columns=cols, show='headings', height=8)
        heads = {'rank': '名次', 'name': '用户', 'total': '累计', 'score': '本期'}
        for c in cfg['cols']:
            heads[c] = c
        for c in cols:
            self.tree.heading(c, text=heads[c])
            self.tree.column(c, width=(92 if c == 'name' else 50), anchor='center')
        self.tree.pack(fill='both', expand=True)

        # ---- 下：期号 ↔ tid 对照表（可粘贴） ----
        down = ttk.LabelFrame(right, text=' 期号 ↔ tid 对照（每期不同；可提前粘贴下一期） ')
        down.pack(fill='x', pady=(8, 0))
        r5 = ttk.Frame(down)
        r5.pack(fill='x', padx=4, pady=4)
        ttk.Label(r5, text='期号').pack(side='left')
        self.v_map_period = tk.StringVar(value=self.v_period.get())
        ttk.Entry(r5, textvariable=self.v_map_period, width=10).pack(side='left', padx=(2, 6))
        ttk.Label(r5, text='tid').pack(side='left')
        self.v_map_tid = tk.StringVar()
        ttk.Entry(r5, textvariable=self.v_map_tid, width=13).pack(side='left', padx=(2, 6))
        ttk.Button(r5, text='添加/更新', width=10,
                   command=self.save_tid).pack(side='left', padx=2)
        ttk.Button(r5, text='删除选中', width=9,
                   command=self.del_tid).pack(side='left', padx=2)
        ttk.Button(r5, text='粘贴并保存', width=10,
                   command=self.paste_tid).pack(side='left', padx=2)

        mt = ttk.Frame(down)
        mt.pack(fill='x', padx=4, pady=(0, 4))
        self.map_tree = ttk.Treeview(mt, columns=('period', 'tid'),
                                     show='headings', height=5)
        self.map_tree.heading('period', text='期号')
        self.map_tree.heading('tid', text='tid')
        self.map_tree.column('period', width=90, anchor='center')
        self.map_tree.column('tid', width=110, anchor='center')
        sb2 = ttk.Scrollbar(mt, orient='vertical', command=self.map_tree.yview)
        self.map_tree.configure(yscrollcommand=sb2.set)
        self.map_tree.pack(side='left', fill='both', expand=True)
        sb2.pack(side='right', fill='y')
        self.map_tree.bind('<Double-1>', self.pick_tid_row)
        ttk.Label(down, text='用法：把新一期帖子里的 tid（或整条网址）粘进“tid”框，点“添加/更新”；'
                             '也可一次贴多行（每行“期号 tid”）→“粘贴并保存”。双击某行=填入上方期号/tid。',
                  foreground='#777', wraplength=540, justify='left').pack(anchor='w', padx=4, pady=(0, 4))

        self.txt.insert('end', '本栏目程序：%s\n' % cfg['path'])
        if err:
            self.txt.insert('end', '加载失败：%s\n' % err)
        self.txt.see('end')
        self.root = self.winfo_toplevel()
        self.root.after(200, self.pump)
        if not err:
            self.root.after(300, self.refresh_map_tree)
            self.root.after(500, self.do_top)    # 打开即出加权结果

    # ---------- tid 对照表 ----------
    def refresh_map_tree(self):
        if self.mod is None:
            return
        try:
            mp = self.mod.load_map() or {}
        except Exception as e:                   # noqa: BLE001
            self.log('读取 tid 映射失败：%s' % e)
            return
        for ch in self.map_tree.get_children():
            self.map_tree.delete(ch)
        for per in sorted(mp, reverse=True):
            self.map_tree.insert('', 'end', values=(per, mp[per]))
        kids = self.map_tree.get_children()
        if kids:
            self.map_tree.see(kids[0])
        # 同步下拉候选
        self._map_cache = dict(mp)
        self.cb_period['values'] = sorted(mp, reverse=True)
        self.cb_tid['values'] = sorted({str(v) for v in mp.values()}, reverse=True)
        older = sorted(mp)
        self.cb_p1['values'] = older
        self.cb_p2['values'] = older
        if not self.v_tid.get().strip():
            self.auto_fill_tid()

    def auto_fill_tid(self, _evt=None):
        """按当前期号查映射，自动填 tid"""
        per = self.v_period.get().strip()
        tid = (self._map_cache or {}).get(per)
        if tid:
            self.v_tid.set(str(tid))
            self.v_map_period.set(per)
        return tid

    def on_period_typed(self, *_a):
        per = self.v_period.get().strip()
        if len(per) == 7 and per.isdigit():
            self.auto_fill_tid()

    def auto_fill_period(self, _evt=None):
        """反查：选了/填了 tid，自动带出期号"""
        tid = self.v_tid.get().strip()
        if not tid.isdigit():
            return
        for per, t in (self._map_cache or {}).items():
            if str(t) == tid:
                self.v_period.set(per)
                self.v_map_period.set(per)
                return

    @staticmethod
    def parse_tid_text(text, default_period=''):
        """把粘贴内容解析成 [(期号, tid)]
        支持：2026334 13917401 / 2026334=13917401 / 整条帖子网址 / 只有 tid"""
        import re as _re
        out = []
        for ln in (text or '').replace('\r', '').split('\n'):
            ln = ln.strip().strip(',，;；')
            if not ln:
                continue
            m = _re.match(r'^(20\d{5})\D{1,3}(\d{5,9})$', ln)
            if m:
                out.append((m.group(1), m.group(2)))
                continue
            m = _re.search(r'tid=(\d+)', ln) or _re.search(r'thread-(\d+)', ln)
            if m and default_period:
                out.append((default_period, m.group(1)))
                continue
            if ln.isdigit() and len(ln) >= 5 and default_period:
                out.append((default_period, ln))
        return out

    def _apply_tid_pairs(self, pairs, quiet=False):
        if not pairs:
            return 0
        mp = self.mod.load_map() or {}
        for per, tid in pairs:
            mp[str(per)] = str(tid)
            if not quiet:
                self.log('已记录：%s 期 → tid=%s' % (per, tid))
        self.mod.save_map(mp)
        self.refresh_map_tree()
        return len(pairs)

    def save_tid(self):
        if self.mod is None:
            return
        per = self.v_map_period.get().strip() or self.v_period.get().strip()
        raw = self.v_map_tid.get().strip()
        if not raw:
            messagebox.showinfo('提示', 'tid 框里还没有内容')
            return
        pairs = self.parse_tid_text(raw, per)
        if not pairs:
            pairs = [(per, raw)] if (per.isdigit() and raw.isdigit()) else []
        if not pairs:
            messagebox.showinfo('提示', '没认出期号或 tid。填法：期号 2026334，tid 13917401；'
                                       '或直接把帖子网址整条贴进 tid 框。')
            return
        self._apply_tid_pairs(pairs)
        self.v_map_tid.set('')
        self.v_tid.set(pairs[-1][1])

    def del_tid(self):
        if self.mod is None:
            return
        sel = self.map_tree.selection()
        if not sel:
            messagebox.showinfo('提示', '先在表里选中一行')
            return
        mp = self.mod.load_map() or {}
        for it in sel:
            per = str(self.map_tree.item(it, 'values')[0])
            mp.pop(per, None)
            self.log('已删除：%s 期' % per)
        self.mod.save_map(mp)
        self.refresh_map_tree()

    def paste_tid(self):
        if self.mod is None:
            return
        try:
            txt = self.root.clipboard_get()
        except Exception:                        # noqa: BLE001
            messagebox.showinfo('提示', '剪贴板是空的')
            return
        per = self.v_map_period.get().strip() or self.v_period.get().strip()
        pairs = self.parse_tid_text(txt, per)
        if not pairs:
            # 剪贴板里只有一堆 tid：按行顺序对应上面期号、逐期往后排
            nums = [x for x in txt.replace('\r', '').split('\n') if x.strip().isdigit()]
            if nums and per.isdigit():
                for i, n in enumerate(nums):
                    pairs.append((str(int(per) + i), n.strip()))
        if not pairs:
            messagebox.showinfo('提示', '剪贴板里没找到 tid（可直接复制帖子网址）')
            return
        self._apply_tid_pairs(pairs)
        self.log('从剪贴板导入 %d 条' % len(pairs))

    def pick_tid_row(self, _evt=None):
        sel = self.map_tree.selection()
        if not sel:
            return
        per, tid = self.map_tree.item(sel[0], 'values')[:2]
        self.v_map_period.set(str(per))
        self.v_map_tid.set(str(tid))
        self.v_period.set(str(per))
        self.v_tid.set(str(tid))

    # ---------- 小工具 ----------
    def default_period(self):
        """默认期号：今天对应期；若还没抓到，就退回最近一个有明细的期"""
        if not self.mod:
            return ''
        try:
            cur = self.mod.period_of_date(datetime.date.today())
        except Exception:                        # noqa: BLE001
            cur = getattr(self.mod, 'START_PERIOD', '')
        try:
            have = [f[3:-4] for f in os.listdir(self.outdir)
                    if f.startswith('明细_') and f.endswith('.csv')]
        except OSError:
            have = []
        if have and cur not in have:
            return max(have)
        return cur

    def open_dir(self):
        if self.outdir and os.path.isdir(self.outdir):
            os.startfile(self.outdir)

    def open_xlsx(self):
        if not self.outdir:
            return
        for fn in os.listdir(self.outdir):
            if fn.startswith('积分榜_') and fn.endswith('.xlsx') and '_新' not in fn:
                os.startfile(os.path.join(self.outdir, fn))
                return
        messagebox.showinfo('提示', '还没有积分榜 Excel，先点“生成积分榜”。')

    def log(self, msg):
        self.q.put(str(msg))

    def pump(self):
        try:
            while True:
                msg = self.q.get_nowait()
                self.txt.insert('end', msg + '\n')
                self.txt.see('end')
        except queue.Empty:
            pass
        self.root.after(200, self.pump)

    def run_async(self, fn, done=None):
        if self.busy:
            messagebox.showinfo('提示', '上一件事还没跑完，稍等。')
            return
        if self.mod is None:
            messagebox.showerror('错误', '本栏目程序未加载：%s' % self.cfg['path'])
            return

        self.busy = True
        self.v_status.set('运行中…')

        def job():
            ok = True
            try:
                fn()
            except Exception as e:                # noqa: BLE001
                ok = False
                self.log('出错：%s' % e)
            self.q.put('__DONE__%d' % (1 if ok else 0))

        threading.Thread(target=job, daemon=True).start()
        self.poll_done(done)

    def poll_done(self, done):
        def check():
            done_flag = None
            try:
                while True:
                    item = self.q.get_nowait()
                    if item.startswith('__DONE__'):
                        done_flag = item.endswith('1')
                    else:
                        self.txt.insert('end', item + '\n')
                        self.txt.see('end')
            except queue.Empty:
                pass
            if done_flag is None:
                self.root.after(300, check)
            else:
                self.busy = False
                self.v_status.set('完成' if done_flag else '有报错，看日志')
                if done:
                    try:
                        done()
                    except Exception as e:        # noqa: BLE001
                        self.log('后续处理失败：%s' % e)
                # 队列里可能还有尾巴
                self.root.after(200, self.drain)
        self.root.after(300, check)

    def drain(self):
        try:
            while True:
                item = self.q.get_nowait()
                if not item.startswith('__DONE__'):
                    self.txt.insert('end', item + '\n')
                    self.txt.see('end')
        except queue.Empty:
            pass

    # ---------- 动作 ----------
    def do_period(self):
        m = self.mod
        period = self.v_period.get().strip()
        tid = self.v_tid.get().strip()
        kj = self.v_kj.get().strip()

        def job():
            use_tid = tid or (m.load_map() or {}).get(period)
            if not use_tid:
                self.log('没有 %s 的 tid，先抓楼主主题列表…' % period)
                mp = m.refresh_map(m.Fetcher(''), self.log, want=[period])
                use_tid = (mp or {}).get(period)
            if not use_tid:
                raise RuntimeError('找不到 %s 期的帖子地址（tid）' % period)
            m.run_period(use_tid, period, m.deadline_of(period), kj, '',
                         self.log, quiet=False)
        self.run_async(job, done=self.after_fetch)

    def do_history(self):
        m = self.mod
        p1, p2 = self.v_p1.get().strip(), self.v_p2.get().strip()
        kj = self.v_kj.get().strip()
        if not (p1.isdigit() and p2.isdigit()):
            messagebox.showinfo('提示', '请填区间起止期号，如 2026321 → 2026333')
            return

        def job():
            want = [str(x) for x in range(int(p1), int(p2) + 1)]
            mp = m.load_map() or {}
            miss = [p for p in want if p not in mp]
            if miss:
                self.log('补抓主题列表（缺 %d 期）…' % len(miss))
                mp = m.refresh_map(m.Fetcher(''), self.log, want=set(miss)) or mp
            done = 0
            for p in want:
                tid = mp.get(p)
                if not tid:
                    self.log('%s 期没找到 tid，跳过' % p)
                    continue
                self.log('—— %s 期（tid=%s）' % (p, tid))
                try:
                    m.run_period(tid, p, m.deadline_of(p), kj, '',
                                 self.log, quiet=True)
                    done += 1
                except Exception as e:            # noqa: BLE001
                    self.log('  %s 期失败：%s' % (p, e))
            self.log('区间处理结束，成功 %d / %d 期' % (done, len(want)))
        self.run_async(job, done=self.after_fetch)

    def do_board(self):
        m = self.mod
        self.run_async(lambda: m.build_board(log=self.log),
                       done=self.after_fetch)

    def after_fetch(self):
        try:
            self.refresh_map_tree()
        except Exception:                        # noqa: BLE001
            pass
        self.do_top_silent()

    def do_top_silent(self):
        try:
            self.do_top()
        except Exception:                        # noqa: BLE001
            pass

    def do_top(self):
        if self.mod is None:
            return
        period = self.v_period.get().strip() or self.default_period()
        try:
            topn = int(self.v_n.get().strip() or 5)
        except ValueError:
            topn = 5
        try:
            k = int(self.v_k.get().strip() or 4)
        except ValueError:
            k = 4
        k = max(1, min(10, k))
        rows, top4, msg = compute_top(self.mod, self.cfg, period, topn, k)
        for ch in self.tree.get_children():
            self.tree.delete(ch)
        for r in rows:
            self.tree.insert('', 'end', values=[r['rank'], r['name']] +
                             r['vals'] + [r['total'], r['score']])
        unit = self.cfg['unit']
        if top4:
            extra = '（%d码组六复式 %d 注）' % (
                len(top4), _zu6_count(len(top4))) if unit == '胆码' else ''
            self.v_res.set('%s 期 加权定%d个%s：%s%s'
                           % (period, len(top4), unit,
                              '、'.join(str(x) for x in top4), extra))
        else:
            self.v_res.set('%s 期 还没有可加权的预测数据' % period)
        if msg:
            self.log(msg)
        self.log('加权结果（%s 期 / 前%d人 → 定%d码）：%s' %
                 (period, topn, k, '、'.join(str(x) for x in top4) or '无'))


def main():
    if '--selftest' in sys.argv:
        per, topn, kk = None, 5, 4
        for i, a in enumerate(sys.argv):
            if a == '--period' and i + 1 < len(sys.argv):
                per = sys.argv[i + 1]
            elif a == '--topn' and i + 1 < len(sys.argv):
                topn = int(sys.argv[i + 1])
            elif a == '--k' and i + 1 < len(sys.argv):
                kk = int(sys.argv[i + 1])
        for cfg in CATS:
            try:
                m = load_mod(cfg)
            except Exception as e:               # noqa: BLE001
                print('[%s] 加载失败：%s' % (cfg['name'], e))
                continue
            p = per or m.period_of_date(datetime.date.today())
            rows, top4, msg = compute_top(m, cfg, p, topn, kk)
            print('=== %s  %s 期  (%s)' % (cfg['name'], p, cfg['note']))
            for r in rows:
                print('  %d %-14s %s 累计%s 本期%s'
                      % (r['rank'], r['name'], '/'.join(r['vals']),
                         r['total'], r['score']))
            print('  加权定%d个%s：%s' % (len(top4), cfg['unit'],
                                     '、'.join(str(x) for x in top4) or '无'))
            if cfg['unit'] == '胆码' and top4:
                print('  对应%d码组六复式：%d 注' % (len(top4), _zu6_count(len(top4))))
            if msg:
                print('  注：%s' % msg)
        return
    start_gui()


if __name__ == '__main__':
    main()
