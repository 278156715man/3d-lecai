# -*- coding: utf-8 -*-
"""
乐彩3D 三合一 · 网页版（Streamlit）
=========================================
三个栏目：金银铜三跨 / 定和尾 / 胆码3+1
功能：选期号 tid（可下拉可手输）、抓本期、抓区间、生成积分榜、
      加权前 N 人 → 定 k 码、期号↔tid 对照表维护

运行：streamlit run 乐彩3D三合一网页版.py
部署：Streamlit Community Cloud，主文件填 胆码合尾跨度程序合并/乐彩3D三合一网页版.py
环境：Python 3.8+，streamlit / pandas / openpyxl / requests
"""
import os
import sys
import importlib.util

import streamlit as st
import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))


def _find_base():
    if os.path.exists(os.path.join(HERE, '乐彩3D三跨积分榜.py')):
        return HERE
    up = os.path.dirname(HERE)
    if os.path.exists(os.path.join(up, '乐彩3D三跨积分榜.py')):
        return up
    return HERE


BASE = _find_base()

CATS = [
    {'key': 'kuadu', 'name': '金银铜三跨',
     'py': os.path.join(BASE, '乐彩3D三跨积分榜.py'),
     'repo_dir': BASE,
     'cols': ['金跨', '银跨', '铜跨'],
     'w': {'金跨': 3, '银跨': 2, '铜跨': 1},
     'unit': '跨度', 'short': '跨'},
    {'key': 'hewei', 'name': '定和尾',
     'py': os.path.join(BASE, '合尾排名抓取', '乐彩3D三尾积分榜.py'),
     'repo_dir': os.path.join(BASE, '合尾排名抓取'),
     'cols': ['金尾', '银尾', '铜尾'],
     'w': {'金尾': 3, '银尾': 2, '铜尾': 1},
     'unit': '和尾', 'short': '尾'},
    {'key': 'danma', 'name': '胆码3+1',
     'py': os.path.join(BASE, '胆码3+1排名抓取', '乐彩3D胆码3+1积分榜.py'),
     'repo_dir': os.path.join(BASE, '胆码3+1排名抓取'),
     'cols': ['胆1', '胆2', '胆3', '独胆'],
     'w': {'胆1': 2, '胆2': 2, '胆3': 2, '独胆': 4},
     'unit': '胆码', 'short': '胆'},
]

PATH_FILES = [('MAP_JSON', '期号_tid映射.json'),
              ('SUMMARY_CSV', '汇总_往期排名.csv'),
              ('BASELINE_CSV', '基线_20261211.csv'),
              ('BASELINE_DAY_CSV', '基线逐日_20261211.csv'),
              ('LEDGER_CSV', '台账_得分.csv'),
              ('TRACK_CSV', '前四跟踪.csv')]


@st.cache_resource(show_spinner=False)
def load_module(key):
    cat = [c for c in CATS if c['key'] == key][0]
    modname = 'lecai_' + key
    spec = importlib.util.spec_from_file_location(modname, cat['py'])
    mod = importlib.util.module_from_spec(spec)
    sys.modules[modname] = mod
    spec.loader.exec_module(mod)

    outdir = getattr(mod, 'OUT_DIR', '') or ''
    if not os.path.isdir(outdir):
        newdir = cat['repo_dir']
        if not os.path.isdir(newdir):
            os.makedirs(newdir, exist_ok=True)
        mod.OUT_DIR = newdir
        for attr, fn in PATH_FILES:
            if hasattr(mod, attr):
                setattr(mod, attr, os.path.join(newdir, fn))

    kj = getattr(mod, 'KJ_XLSX', '') or ''
    if not os.path.exists(kj):
        alt = os.path.join(BASE, '3D彩票数据.xlsx')
        if os.path.exists(alt):
            mod.KJ_XLSX = alt
    return mod


def get_map(mod):
    try:
        m = mod.load_map() or {}
    except Exception:
        m = {}
    return {str(k): str(v) for k, v in m.items()}


def recent_period(mod, m):
    periods = sorted([p for p in m if str(p).isdigit()])
    for p in reversed(periods):
        if os.path.exists(os.path.join(mod.OUT_DIR, '明细_%s.csv' % p)):
            return p
    return periods[-1] if periods else ''


def compute_top(mod, cat, period, topn=5, k=4):
    people, _y, _m, _d, _last = mod.build_people(mod.BOARD_MONTH)
    pool = sorted(people.values(), key=lambda p: (-p['total'], p['name']))
    if not pool:
        return [], [], [], '还没有累计积分数据'
    if len(pool) > topn:
        edge = pool[topn - 1]['total']
        pool = [p for p in pool if p['total'] >= edge]

    detail = mod.load_detail_csv(period)
    ok_state = ('计入', '超时计入')
    valid = {}
    for d in detail:
        if str(d.get('状态') or '') in ok_state:
            valid[str(d.get('UID') or '').strip()] = d

    wgt, cnt, rows = {}, {}, []
    for i, p in enumerate(pool, 1):
        d = valid.get(str(p['uid']).strip()) or {}
        vals, once = [], set()
        for c in cat['cols']:
            v = str(d.get(c) or '').strip()
            vals.append(v)
            if v.isdigit():
                dg = int(v)
                wgt[dg] = wgt.get(dg, 0) + cat['w'][c]
                once.add(dg)
        for dg in once:
            cnt[dg] = cnt.get(dg, 0) + 1
        rows.append({'名次': i, '用户名': p['name'], 'uid': str(p['uid']),
                     'vals': vals, '本期': d.get('得分', '') or '未抓取',
                     '累计': p['total'], 'miss': not bool(d)})

    res = sorted(wgt, key=lambda x: (-wgt[x], -cnt.get(x, 0), x))[:k]
    msg = ''
    miss = [r['用户名'] for r in rows if r['miss']]
    if miss:
        msg = '%s 期未找到：%s 的预测' % (period, '、'.join(miss))
    return rows, res, [(x, wgt[x], cnt.get(x, 0)) for x in res], msg


def zu6_count(n):
    if n < 3:
        return 0
    v = 1
    for i in range(3):
        v = v * (n - i) // (i + 1)
    return v


def run_fetch(mod, tid, period, kj_input, proxy):
    logs = []

    def log(msg):
        logs.append(str(msg))

    deadline = None
    try:
        deadline = mod.deadline_of(period)
    except Exception:
        deadline = None
    try:
        mod.run_period(str(tid), period, deadline, kj_input or '', proxy or None, log)
    except Exception as e:                                   # noqa: BLE001
        log('抓取失败：%s' % e)
    return logs


def run_fetch_range(mod, start, end, kj_input, proxy):
    logs = []

    def log(msg):
        logs.append(str(msg))

    try:
        mod.run_history(start, end, proxy or '', kj_input or '', log)
    except Exception as e:                                   # noqa: BLE001
        log('抓取失败：%s' % e)
    return logs


st.set_page_config(page_title='乐彩3D 三合一', page_icon='🎯', layout='wide')

st.markdown('## 乐彩3D 三合一工作台（三跨 / 合尾 / 胆码3+1）')

with st.sidebar:
    st.markdown('### 栏目')
    cat_name = st.radio('选择栏目', [c['name'] for c in CATS], label_visibility='collapsed')
    cat = [c for c in CATS if c['name'] == cat_name][0]
    key = cat['key']

    st.markdown('---')
    st.markdown('### 抓取设置')
    proxy = st.text_input('代理 IP（可空，留空直连）', key=f'{key}_proxy',
                          placeholder='如 1.2.3.4:8080')
    st.caption('论坛页面为 GBK 编码，直连通常可用；云端部署时抓取可能失败，建议在本机抓取后再同步数据。')

mod = load_module(key)
MAP = get_map(mod)

periods = sorted([p for p in MAP if p.isdigit()], reverse=True)
default_p = recent_period(mod, MAP)

st.markdown('---')
c1, c2, c3, c4, c5 = st.columns([1.1, 1.6, 1, 1, 1])

with c1:
    if periods:
        options = ['自定义…'] + periods
        idx = options.index(default_p) if default_p in options else 0
        picked = st.selectbox('期号', options, index=idx, key=f'{key}_psel')
    else:
        picked = '自定义…'
    if picked == '自定义…':
        period = st.text_input('输入期号', value=default_p or '2026', key=f'{key}_ptxt',
                               max_chars=7)
    else:
        period = picked

with c2:
    tid_key = f'{key}_tid'
    want = MAP.get(period, '')
    if st.session_state.get(f'{key}_lastp') != period:
        st.session_state[tid_key] = want
        st.session_state[f'{key}_lastp'] = period
    tid = st.text_input('tid（可粘贴帖子网址）', key=tid_key,
                        placeholder='13939410 或整条 https://bbs.17500.cn/thread-13939410-1-1.html')
    tid = str(tid or '').strip()
    digits = ''.join(ch for ch in tid if ch.isdigit())
    if len(digits) >= 12:
        import re as _re
        hit = _re.search(r'thread-(\d+)-', tid) or _re.search(r'tid=(\d+)', tid)
        tid = hit.group(1) if hit else digits[-10:]

with c3:
    topn = st.selectbox('前 N 人', [4, 5, 6, 7, 8], index=1, key=f'{key}_n')
with c4:
    kk = st.selectbox('定几码', [3, 4, 5, 6, 7, 8], index=1, key=f'{key}_k')
with c5:
    kj_in = st.text_input('开奖号（可空）', key=f'{key}_kj', placeholder='953')

b1, b2, b3, b4 = st.columns([1, 1, 1, 1.4])
with b1:
    do_fetch = st.button('抓本期', type='primary', use_container_width=True,
                         disabled=not (tid and period))
with b2:
    do_range = st.button('抓区间', use_container_width=True)
with b3:
    do_board = st.button('生成积分榜', use_container_width=True)
with b4:
    st.caption('数据目录：%s' % ('本机' if os.path.isdir(os.path.join(BASE, '合尾排名抓取')) and mod.OUT_DIR.startswith('E:') else '仓库内'))

if do_range:
    r1, r2 = st.columns(2)
    with r1:
        ps = st.text_input('起始期号', value=default_p or '', key=f'{key}_p1')
    with r2:
        pe = st.text_input('结束期号', value='', key=f'{key}_p2')
    if st.button('开始抓取区间', key=f'{key}_gorange'):
        if ps and pe:
            with st.spinner('正在抓取 %s → %s …' % (ps, pe)):
                logs = run_fetch_range(mod, ps, pe, kj_in, proxy)
            st.session_state[f'{key}_logs'] = logs
            st.rerun()
        else:
            st.warning('起始与结束期号都要填')

if do_fetch:
    with st.spinner('正在抓取 tid=%s …' % tid):
        logs = run_fetch(mod, tid, period, kj_in, proxy)
    st.session_state[f'{key}_logs'] = logs
    st.session_state[f'{key}_lastp'] = None
    st.rerun()

if do_board:
    logs = []

    def _log(msg):
        logs.append(str(msg))

    with st.spinner('正在生成月度积分榜 …'):
        try:
            mod.build_board(log=_log)
        except Exception as e:                               # noqa: BLE001
            _log('生成失败：%s' % e)
    st.session_state[f'{key}_logs'] = logs

logs = st.session_state.get(f'{key}_logs') or []
if logs:
    with st.expander('运行日志（%d 行）' % len(logs), expanded=True):
        st.code('\n'.join(logs[-200:]), language='text')

st.markdown('### %s 期 · 加权结果（前 %d 人 → 定 %d 码）' % (period or '—', topn, kk))

rows, res, wrows, msg = compute_top(mod, cat, period, topn, kk) if period else ([], [], [], '')

if res:
    big = '、'.join(str(x) for x in res)
    st.markdown(
        "<div style='font-size:42px;font-weight:800;color:#c0392b;line-height:1.25'>%s</div>"
        % big, unsafe_allow_html=True)
    extra = ''
    if cat['key'] == 'danma':
        extra = '　%d 码组六复式 %d 注，4 码 %d 注，5 码 %d 注' % (
            len(res), zu6_count(len(res)), zu6_count(4), zu6_count(5))
    st.caption('加权口径：' + ' · '.join('%s × %d' % (k, v) for k, v in cat['w'].items()) + extra)
else:
    st.info('该期还没有可用数据：先抓本期，或换一个有明细的期号')

if msg:
    st.warning(msg)

if rows:
    left, right = st.columns([1.25, 1])
    with left:
        df = pd.DataFrame([{
            '名次': r['名次'], '用户名': r['用户名'], 'UID': r['uid'],
            cat['cols'][0]: r['vals'][0], cat['cols'][1]: r['vals'][1],
            cat['cols'][2]: r['vals'][2],
            '本期': r['本期'], '累计': r['累计'],
        } for r in rows])
        st.dataframe(df, use_container_width=True, hide_index=True)
    with right:
        if wrows:
            st.dataframe(pd.DataFrame([{'号码': a, '权重': b, '人数': c} for a, b, c in wrows]),
                         use_container_width=True, hide_index=True)

st.markdown('### 期号 ↔ tid 对照')
st.caption('20:00 后新帖出来，把网址或 tid 粘进来登记；下次直接下拉选期号即可。')

tu1, tu2 = st.columns([1, 1])
with tu1:
    st.markdown('**新增 / 更新**')
    f1, f2 = st.columns(2)
    with f1:
        np_ = st.text_input('期号', value=default_p or '', key=f'{key}_np')
    with f2:
        nt_ = st.text_input('tid 或网址', key=f'{key}_nt', placeholder='13939410')
    if st.button('保存', key=f'{key}_savetid'):
        raw = str(nt_ or '').strip()
        num = ''.join(ch for ch in raw if ch.isdigit())
        if len(raw) >= 12:
            import re as _re
            hit = _re.search(r'thread-(\d+)-', raw) or _re.search(r'tid=(\d+)', raw)
            num = hit.group(1) if hit else num[-10:]
        if np_.strip() and num:
            m2 = get_map(mod)
            m2[str(np_.strip())] = num
            mod.save_map(m2)
            st.success('已保存 %s → %s' % (np_.strip(), num))
            st.rerun()
        else:
            st.warning('期号和 tid 都要填')

with tu2:
    st.markdown('**删除**')
    if MAP:
        drop = st.multiselect('选择要删除的期号', sorted(MAP.keys(), reverse=True), key=f'{key}_drop')
        if st.button('删除选中', key=f'{key}_deltid', disabled=not drop):
            m2 = get_map(mod)
            for p in drop:
                m2.pop(p, None)
            mod.save_map(m2)
            st.success('已删除 %d 条' % len(drop))
            st.rerun()

if MAP:
    st.dataframe(pd.DataFrame(sorted(MAP.items(), reverse=True), columns=['期号', 'tid']),
                 use_container_width=True, hide_index=True, height=240)

xlsx = os.path.join(mod.OUT_DIR, '积分榜_%s.xlsx' % (getattr(mod, 'BOARD_MONTH', '2026-12')))
if os.path.exists(xlsx):
    with open(xlsx, 'rb') as f:
        st.download_button('下载积分榜 Excel（%s）' % os.path.basename(xlsx),
                           f.read(), file_name=os.path.basename(xlsx),
                           mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

st.markdown('---')
st.caption('网页版与桌面版共用同一套数据文件；云端容器的文件在重启后会丢失，重要数据请在本机保存后再同步到仓库。')