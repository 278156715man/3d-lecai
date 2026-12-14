# -*- coding: utf-8 -*-
"""
乐彩论坛 福彩3D「不定位三胆+独胆」竞猜 —— 抓取 / 评分 / 月度积分榜
================================================================
一、计分规则（按你给的）：
    胆1正确 8 分、胆2正确 5 分、胆3正确 3 分
    一人每期只算一次，重复发帖取最后一次；截止该期开奖日 20:00
二、数据源：
    帖子   https://bbs.17500.cn/thread-{tid}-{页}-1.html
    往期tid 从楼主「李有林」空间主题列表自动解析
    开奖号  E:\\WPS云盘保存\\豆包写的代码福彩3D3+1选号程序\\3D彩票数据.xlsx
    历史积分 基线_20261211.csv（2026年12月1-11日累计分，来自你给的积分榜图）
三、输出（都在 E:\\WPS云盘保存\\3D三\\乐彩抓取数据）：
    明细_期号.csv / 排名_期号.csv      单期楼层明细与名次
    预测汇总.csv                       所有期所有人的预测数据，一个表累计
    台账_得分.csv                      逐期得分流水（积分榜的唯一账本）
    积分榜_2026-12.xlsx                月度积分榜（与论坛图同款配色格式）
四、代理IP：支持每期一条（往期必须人工填）
运行：双击 启动_三胆抓取.bat ，或
    python 乐彩3D三胆积分榜.py --cli --tid 13907885
    python 乐彩3D三胆积分榜.py --cli --periods 2026332 2026334 --ip-list ip.txt
环境：Python 3.8+，标准库 + openpyxl
"""
import collections
import csv
import datetime
import html as htmlmod
import io
import json
import os
import re
import sys
import threading
import queue
import time
import traceback
import urllib.request

# ==================== 路径与常量 ====================
OUT_DIR = r'E:\WPS云盘保存\3D三\乐彩抓取数据\胆码3+1排名抓取'
KJ_XLSX = r'E:\WPS云盘保存\3D三\乐彩抓取数据\3D彩票数据.xlsx'
KJ_SHEET = '3D彩票数据'
MAP_JSON = os.path.join(OUT_DIR, '期号_tid映射.json')
SUMMARY_CSV = os.path.join(OUT_DIR, '汇总_往期排名.csv')
BASELINE_CSV = os.path.join(OUT_DIR, '基线_20261211.csv')
BASELINE_DAY_CSV = os.path.join(OUT_DIR, '基线逐日_20261211.csv')
LEDGER_CSV = os.path.join(OUT_DIR, '台账_得分.csv')
BOARD_MONTH = '2026-12'
START_PERIOD = '2026321'          # 统计起点：12月1日
START_DAY = 1                     # 积分榜从 1 日开始列

BASE = 'https://bbs.17500.cn/'
THREAD_URL = BASE + 'thread-{tid}-{page}-1.html'
LZ_UID = 675458
SPACE_URL = (BASE + 'home.php?mod=space&uid=%d&do=thread&view=me&type=thread'
             '&from=space&page={page}') % LZ_UID
UA = ('Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
      '(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')

ANCHOR_PERIOD = 2026331
ANCHOR_DATE = datetime.date(2026, 12, 11)
GOLD, SILVER, BRONZE = 8, 5, 2
DU = 4

RE_TITLE_PERIOD = re.compile(r'第\s*(20\d{5})\s*期')
RE_THREAD_ITEM = re.compile(
    r'thread-(\d+)-\d-\d\.html"[^>]*>\s*(?:<[^>]+>)*\s*福彩3D第\s*'
    r'(20\d{5})\s*期不定位胆码3\+1竞猜')
RE_UID_NAME = re.compile(
    r'<a href="[^"]*?uid=(\d+)"[^>]*class="xw1"[^>]*>(.*?)</a>', re.S)
RE_POSTTIME = re.compile(r'<em id="authorposton\d+">\s*发表于\s*([^<]+)</em>')
RE_CONTENT = re.compile(
    r'<td class="t_f" id="postmessage_\d+"[^>]*>(.*?)</td>', re.S)
RE_FLOOR = re.compile(r'>\s*(\d+)\s*</em>\s*楼')


# ==================== 通用工具 ====================
def ensure_dir():
    if not os.path.isdir(OUT_DIR):
        os.makedirs(OUT_DIR)


def strip_tags(s):
    s = re.sub(r'<script.*?</script>', ' ', s, flags=re.S | re.I)
    s = re.sub(r'<br\s*/?>', '\n', s, flags=re.I)
    s = re.sub(r'<[^>]+>', ' ', s)
    s = htmlmod.unescape(s)
    return s.replace('\xa0', ' ')


def clean_content(raw):
    s = re.sub(r'<div class="a_pr">.*?</div>', ' ', raw, flags=re.S)
    s = strip_tags(s)
    out = []
    for ln in s.split('\n'):
        ln = re.sub(r'[ \t\r\u3000]+', ' ', ln).strip()
        if not ln:
            continue
        if any(k in ln for k in ('推荐排行', '乐彩网', '点击下载', '广告')):
            continue
        out.append(ln)
    return '\n'.join(out)


def norm_time(txt):
    t = txt.strip().replace('来自APP', '').replace('来自 APP', '').strip()
    today = datetime.date.today()
    m = re.match(r'(\d{4})-(\d{1,2})-(\d{1,2})\s+(\d{1,2}):(\d{2})', t)
    if m:
        y, mo, d, hh, mm = [int(x) for x in m.groups()]
        return datetime.datetime(y, mo, d, hh, mm)
    m = re.match(r'(\d{1,2})-(\d{1,2})\s+(\d{1,2}):(\d{2})', t)
    if m:
        mo, d, hh, mm = [int(x) for x in m.groups()]
        return datetime.datetime(today.year, mo, d, hh, mm)
    for key, delta in (('昨天', 1), ('前天', 2), ('今天', 0)):
        if t.startswith(key):
            m = re.search(r'(\d{1,2}):(\d{2})', t)
            hh, mm = (int(m.group(1)), int(m.group(2))) if m else (0, 0)
            d = today - datetime.timedelta(days=delta)
            return datetime.datetime(d.year, d.month, d.day, hh, mm)
    return None


def deadline_of(period):
    try:
        d = ANCHOR_DATE + datetime.timedelta(days=int(period) - ANCHOR_PERIOD)
    except (TypeError, ValueError):
        return None
    return datetime.datetime(d.year, d.month, d.day, 20, 0)


def draw_date(period):
    dl = deadline_of(period)
    return dl.date() if dl else None


def parse_dt(s):
    s = (s or '').strip()
    for fmt in ('%Y-%m-%d %H:%M', '%Y-%m-%d %H:%M:%S', '%Y/%m/%d %H:%M'):
        try:
            return datetime.datetime.strptime(s, fmt)
        except ValueError:
            pass
    return None


def span_of(digits):
    """开奖号码三位（用于胆码判定与展示），如 (9,5,7) -> '957'"""
    return ''.join(str(int(d)) for d in digits)


def is_open_three(nums):
    """组三：三个开奖号码里有两个相同"""
    return len(set(nums)) == 2


def is_leopard(nums):
    """豹子：三个开奖号码全同"""
    return len(set(nums)) == 1


def score_dan(digits):
    """返回 (评分函数, 展示用开奖号码串)"""
    nums = [int(d) for d in digits]
    uniq = set(nums)
    txt = ''.join(str(n) for n in nums)

    def fn(three, du):
        """three=三个胆码列表, du=独胆；返回 (得分, 命中说明)
        三胆命中8分 / 两胆5分 / 一胆2分；独胆正确4分（单加）；
        组三：三胆含开出的两码按三胆正确(8)记；豹子：含开出的一码按三胆(8)记"""
        cand = [int(x) for x in three if str(x).isdigit()]
        s = set(cand)
        n = len(s & uniq)
        if is_leopard(nums):
            base = GOLD if n >= 1 else 0
        elif is_open_three(nums):
            base = GOLD if n >= 2 else (BRONZE if n == 1 else 0)
        else:
            base = GOLD if n == 3 else (SILVER if n == 2 else (BRONZE if n == 1 else 0))
        sc = base
        hit = []
        if base:
            hit.append('三胆' if base == GOLD else ('两胆' if base == SILVER else '一胆'))
        du_ok = False
        if str(du).isdigit() and int(du) in uniq:
            sc += DU
            du_ok = True
            hit.append('独胆')
        return sc, ('、'.join(hit) if hit else '')
    return fn, txt


def tid_from_text(s):
    """tid 框里可以填 13907885，也可以直接粘整条帖子网址"""
    s = (s or '').strip()
    if s.isdigit():
        return s
    m = re.search(r'tid=(\d+)', s) or re.search(r'thread-(\d+)', s)
    return m.group(1) if m else ''


# ==================== 前5预测 + 加权Top4（画进积分榜 sheet 末尾） ====================
TOP5_TITLE = '根据总积分排名提取他们的当日预测内容'


def render_top5_block(ws, log=print):
    """在积分榜下方画「前5当日预测 + 加权后定4个开奖号码」；已有旧块先清除"""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    green = Side(style='medium', color='00B050')
    box = Border(left=green, right=green, top=green, bottom=green)
    thin = Side(style='thin', color='7F7F7F')
    cell_box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center')

    hit = None
    for row in range(1, ws.max_row + 1):
        if str(ws.cell(row=row, column=1).value or '').strip() == TOP5_TITLE:
            hit = row
            break
    if hit:
        for mr in list(ws.merged_cells.ranges):   # 先拆干净，否则新的合并会被旧区吞掉
            if mr.min_row >= hit:
                try:
                    ws.unmerge_cells(str(mr))
                except Exception:                 # noqa: BLE001
                    pass
        ws.delete_rows(hit, ws.max_row - hit + 1)

    groups = {}
    if os.path.isfile(TRACK_CSV):
        try:
            with io.open(TRACK_CSV, 'r', encoding='utf-8-sig', newline='') as f:
                for r in csv.DictReader(f):
                    if '累计' not in str(r.get('榜单') or ''):
                        continue
                    per = str(r.get('期号') or '').strip()
                    if per:
                        groups.setdefault(per, []).append(r)
        except Exception as e:                   # noqa: BLE001
            log('读取跟踪台账失败：%s' % e)
    if not groups:
        return

    r0 = ws.max_row + 2
    ws.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=11)
    c = ws.cell(row=r0, column=1, value=TOP5_TITLE)
    c.font = Font(name='微软雅黑', size=11, bold=True)
    c.alignment = center
    for col in range(1, 12):
        ws.cell(row=r0, column=col).border = box

    hr = r0 + 1
    heads = [((1, 1), '期号'), ((2, 2), '排名'), ((3, 4), '用户'),
             ((5, 5), '胆1'), ((6, 6), '胆2'), ((7, 7), '胆3'), ((8, 8), '独胆'),
             ((9, 11), '加权后定4个胆码')]
    for (c1, c2), txt in heads:
        if c2 > c1:
            ws.merge_cells(start_row=hr, start_column=c1, end_row=hr, end_column=c2)
        c = ws.cell(row=hr, column=c1, value=txt)
        c.font = Font(name='微软雅黑', size=10, bold=True)
        c.alignment = center
        c.fill = PatternFill('solid', fgColor='E2EFDA')

    rr = hr + 1
    pers = sorted(groups)
    if pers and pers[-1].isdigit():
        pers.append(str(int(pers[-1]) + 1))      # 预留下一期空框架
    for per in pers:
        lst = sorted(groups.get(per, []),
                     key=lambda r: int(float(r.get('名次') or 0)))[:5]
        wgt, cnt = {}, {}
        for r in lst:
            once = set()
            for key, w in (('胆1', 2), ('胆2', 2), ('胆3', 2), ('独胆', 4)):
                v = str(r.get(key) or '').strip()
                if v.isdigit():
                    k = int(v)
                    wgt[k] = wgt.get(k, 0) + w
                    once.add(k)
            for k in once:
                cnt[k] = cnt.get(k, 0) + 1
        top4 = sorted(wgt, key=lambda k: (-wgt[k], -cnt.get(k, 0), k))[:4]
        span_txt = '、'.join(str(k) for k in top4)

        n = len(lst) if lst else 5
        ws.cell(row=rr, column=1, value=per)
        if span_txt:
            ws.cell(row=rr, column=9, value=span_txt)
        if n > 1:
            ws.merge_cells(start_row=rr, start_column=1,
                           end_row=rr + n - 1, end_column=1)
            ws.merge_cells(start_row=rr, start_column=9,
                           end_row=rr + n - 1, end_column=11)
        for i, r in enumerate(lst):
            rw = rr + i
            ws.cell(row=rw, column=2, value=i + 1)
            ws.cell(row=rw, column=3, value=r.get('用户名'))
            ws.cell(row=rw, column=5, value=r.get('胆1'))
            ws.cell(row=rw, column=6, value=r.get('胆2'))
            ws.cell(row=rw, column=7, value=r.get('胆3'))
            ws.cell(row=rw, column=8, value=r.get('独胆'))
        for i in range(len(lst), n):             # 预留空行只写排名
            ws.cell(row=rr + i, column=2, value=i + 1)
        for i in range(n):
            ws.merge_cells(start_row=rr + i, start_column=3,
                           end_row=rr + i, end_column=4)
        rr += n

    for row in range(r0, rr):
        for col in range(1, 12):
            c = ws.cell(row=row, column=col)
            c.alignment = center
            c.border = cell_box
            if not c.font or not c.font.name:
                c.font = Font(name='微软雅黑', size=10)
    for col in range(1, 12):                     # 外框绿色
        ws.cell(row=r0, column=col).border = Border(
            left=green if col == 1 else None, right=green if col == 11 else None,
            top=green, bottom=None)
        ws.cell(row=rr - 1, column=col).border = Border(
            left=green if col == 1 else None, right=green if col == 11 else None,
            top=None, bottom=green)


# ==================== 网络 ====================
class Fetcher(object):
    def __init__(self, proxy=None, timeout=30):
        self.timeout = timeout
        handlers = [urllib.request.HTTPCookieProcessor()]
        self.proxy = (proxy or '').strip()
        if self.proxy and ('17500.cn' in self.proxy or 'thread-' in self.proxy
                           or 'forum.php' in self.proxy):
            # 误把帖子网址/论坛地址填进了代理栏：当直连处理，避免走隧道报错
            print('提示：代理栏填的是论坛网址（%s），已按直连处理' % self.proxy[:60])
            self.proxy = ''
        if self.proxy:
            if '://' not in self.proxy:
                self.proxy = 'http://' + self.proxy
            handlers.append(urllib.request.ProxyHandler(
                {'http': self.proxy, 'https': self.proxy}))
        else:
            handlers.append(urllib.request.ProxyHandler({}))
        self.opener = urllib.request.build_opener(*handlers)
        self.opener.addheaders = [('User-Agent', UA), ('Referer', BASE),
                                  ('Accept-Language', 'zh-CN,zh;q=0.9')]

    def get(self, url, tries=3, encoding='gb18030'):
        last = None
        for i in range(tries):
            try:
                return self.opener.open(url, timeout=self.timeout).read().decode(
                    encoding, 'replace')
            except Exception as e:              # noqa: BLE001
                last = e
                time.sleep(1.5 * (i + 1))
        raise last

    def test(self):
        try:
            h = self.get(BASE, tries=1)
        except Exception as e:                  # noqa: BLE001
            return False, '连接论坛失败：%s' % e
        if '<title>' not in h:
            return False, '返回内容异常（可能被拦截）'
        ip = ''
        try:
            r = urllib.request.Request('https://api.ipify.org?format=json',
                                       headers={'User-Agent': UA})
            ip = json.loads(self.opener.open(r, timeout=15).read().decode())['ip']
        except Exception:                       # noqa: BLE001
            pass
        tag = ('代理 ' + self.proxy) if self.proxy else '直连'
        return True, '%s 可用%s' % (tag, ('，出口IP ' + ip) if ip else '')


# ==================== 帖子解析 ====================
def parse_posts(html_text):
    parts = re.split(r'<div id="post_(\d+)">', html_text)
    posts = []
    for i in range(1, len(parts), 2):
        body = parts[i + 1] if i + 1 < len(parts) else ''
        m_ct = RE_CONTENT.search(body)
        if not m_ct:
            continue
        m_floor = RE_FLOOR.search(body)
        m_user = RE_UID_NAME.search(body)
        m_time = RE_POSTTIME.search(body)
        posts.append({
            'pid': parts[i],
            'floor': int(m_floor.group(1)) if m_floor else 0,
            'uid': m_user.group(1) if m_user else '',
            'name': strip_tags(m_user.group(2)).strip() if m_user else '（未知）',
            'time_raw': m_time.group(1).strip() if m_time else '',
            'time': norm_time(m_time.group(1)) if m_time else None,
            'text': clean_content(m_ct.group(1)),
        })
    return posts


def max_page(html_text):
    nums = [int(x) for x in re.findall(r'thread-\d+-(\d+)-1\.html', html_text)]
    nums += [int(x) for x in re.findall(r'[?&]page=(\d+)', html_text)]
    return max(nums) if nums else 1


def parse_printable(html_text):
    """解析 printable 视图（无楼层号、无 post_ div，但楼层完整）"""
    t = html_text if isinstance(html_text, str) else html_text.decode('gb18030', 'ignore')
    t = re.sub(r'<script.*?</script>', ' ', t, flags=re.S)
    t = re.sub(r'<style.*?</style>', ' ', t, flags=re.S)
    t = re.sub(r'<[^>]+>', '\n', t).replace('&nbsp;', ' ')
    parts = re.split(r'作者:\s*', t)
    out = []
    for i, b in enumerate(parts[1:], 1):
        m = re.match(r'\s*(.*?)\s*\(UID:(\d+)\)\s*时间:\s*([0-9\-: ]+)', b)
        if not m:
            continue
        body = b[m.end():]
        body = re.split(r'Powered by|返回列表|本社区所有言论', body)[0]
        out.append({
            'pid': 'P%d' % i,
            'floor': 1000 + i,
            'uid': m.group(2),
            'name': strip_tags(m.group(1)).strip() or '（未知）',
            'time_raw': m.group(3).strip(),
            'time': norm_time(m.group(3).strip()),
            'text': clean_content(body),
        })
    return out


def crawl_thread(fetcher, tid, log, max_pages=40):
    posts, seen = [], set()
    period, title = '', ''
    page, total = 1, 1
    while page <= total and page <= max_pages:
        h = fetcher.get(THREAD_URL.format(tid=tid, page=page))
        if page == 1:
            m = re.search(r'<title>(.*?)</title>', h, re.S)
            title = re.sub(r'\s+', ' ', m.group(1)).split('【')[0].split(' - 乐彩网')[0].strip() if m else ''
            mp = RE_TITLE_PERIOD.search(title)
            period = mp.group(1) if mp else ''
        total = max(total, max_page(h))
        before = len(posts)
        for p in parse_posts(h):
            if p['pid'] not in seen:
                seen.add(p['pid'])
                posts.append(p)
        log('  第 %d/%d 页，累计 %d 层' % (page, total, len(posts)))
        if len(posts) == before and page > 1:
            break                               # 该页没有新楼层，收工
        if page >= total and page < max_pages:
            total = page + 1                    # 页数信息可能不准，再探一页
        page += 1
        if page <= total:
            time.sleep(0.8)
    posts.sort(key=lambda x: x['floor'])
    # printable 视图兜底：个别期次普通视图会隐藏部分楼层
    try:
        ph = fetcher.get(BASE + 'forum.php?mod=viewthread&action=printable&tid=%d' % tid)
        extra = parse_printable(ph)
        have = set((p['uid'], (p['time'].strftime('%Y-%m-%d %H:%M')
                               if p['time'] else '')) for p in posts)
        add = 0
        for p in extra:
            key = (p['uid'], p['time'].strftime('%Y-%m-%d %H:%M') if p['time'] else '')
            if key in have:
                continue
            have.add(key)
            posts.append(p)
            add += 1
        if add:
            log('  printable 补漏 %d 层（共 %d 层）' % (add, len(posts)))
            posts.sort(key=lambda x: x['floor'])
    except Exception as e:                      # noqa: BLE001
        log('  printable 补漏失败：%s' % e)
    return period, title, posts


# ==================== 期号 → tid ====================
def load_map():
    try:
        with io.open(MAP_JSON, 'r', encoding='utf-8') as f:
            return json.load(f)
    except Exception:                           # noqa: BLE001
        return {}


def save_map(m):
    ensure_dir()
    try:
        with io.open(MAP_JSON, 'w', encoding='utf-8') as f:
            json.dump(m, f, ensure_ascii=False, indent=1, sort_keys=True)
    except Exception:                           # noqa: BLE001
        pass


def refresh_map(fetcher, log, want=None, max_pages=25):
    m = load_map()
    want = set(want or [])
    for page in range(1, max_pages + 1):
        try:
            h = fetcher.get(SPACE_URL.format(page=page))
        except Exception as e:                  # noqa: BLE001
            log('  主题列表第 %d 页抓取失败：%s' % (page, e))
            break
        items = RE_THREAD_ITEM.findall(h)
        if not items:
            break
        new = sum(1 for _, per in items if per not in m)
        for tid, per in items:
            m[per] = tid
        log('  主题列表第 %d 页：%d 条（新增 %d）' % (page, len(items), new))
        if want and want.issubset(set(m.keys())):
            break
        time.sleep(0.6)
    save_map(m)
    return m


# ==================== 预测解析 ====================
RE_PRED_A = re.compile(
    r'(\d{6,9})\s*\+\s*(\d)\s*[+＋,，、\s/]*\s*(\d)\s*[+＋,，、\s/]*\s*(\d)\s*\+\s*(\d)')
RE_PRED_B = re.compile(
    r'三胆[^0-9]{0,8}(\d)[^0-9]{0,4}(\d)[^0-9]{0,4}(\d)[^0-9]{0,8}独胆[^0-9]{0,4}(\d)')
RE_PRED_C = re.compile(
    r'(\d)\s*[+＋,，、/]\s*(\d)\s*[+＋,，、/]\s*(\d)\s*\+\s*(\d)')


def parse_prediction(text):
    """返回 (预测UID, [三胆1,三胆2,三胆3], 独胆)"""
    t = text.replace('\r', '')
    m = RE_PRED_A.search(t)
    if m:
        return (str(int(m.group(1))),
                [int(m.group(2)), int(m.group(3)), int(m.group(4))],
                int(m.group(5)))
    m = RE_PRED_B.search(t)
    if m:
        return ('', [int(m.group(1)), int(m.group(2)), int(m.group(3))],
                int(m.group(4)))
    for seg in t.split('\n'):
        m = RE_PRED_C.search(seg)
        if m:
            return ('', [int(m.group(1)), int(m.group(2)), int(m.group(3))],
                    int(m.group(4)))
    return None


# ==================== 开奖号 ====================
def load_kj():
    data = {}
    if not os.path.isfile(KJ_XLSX):
        return data, '开奖数据文件不存在：%s' % KJ_XLSX
    try:
        import openpyxl
    except ImportError:
        return data, '缺少 openpyxl，请执行：pip install openpyxl'
    try:
        wb = openpyxl.load_workbook(KJ_XLSX, data_only=True, read_only=True)
    except Exception as e:                      # noqa: BLE001
        return data, '打开开奖数据失败：%s' % e
    ws = wb[KJ_SHEET] if KJ_SHEET in wb.sheetnames else wb.worksheets[0]
    rows = ws.iter_rows(values_only=True)
    try:
        header = next(rows)
    except StopIteration:
        return data, '开奖数据表为空'
    idx = {}
    for i, cell in enumerate(header or ()):
        name = str(cell or '').strip()
        for key in ('期号', '百位', '十位', '个位', '开奖号码', '号码'):
            if name == key and key not in idx:
                idx[key] = i
    if '期号' not in idx:
        return data, '开奖数据表缺少“期号”列'
    for row in rows:
        if row is None or idx['期号'] >= len(row):
            continue
        per = row[idx['期号']]
        if per is None:
            continue
        per = str(per).strip()
        if per.endswith('.0'):
            per = per[:-2]
        if not per.isdigit():
            continue
        digits = []
        if all(k in idx for k in ('百位', '十位', '个位')):
            for k in ('百位', '十位', '个位'):
                v = row[idx[k]] if idx[k] < len(row) else None
                if v is None or str(v).strip() == '':
                    digits = []
                    break
                digits.append(int(str(v).strip()))
        else:
            for k in ('开奖号码', '号码'):
                if k in idx:
                    d = re.findall(r'\d', str(row[idx[k]] or ''))
                    if len(d) >= 3:
                        digits = [int(x) for x in d[:3]]
                    break
        if len(digits) == 3:
            data[per] = tuple(digits)
    wb.close()
    return data, '已读开奖数据 %d 期（最新 %s）' % (
        len(data), max(data.keys()) if data else '无')


def parse_kj_arg(text):
    """709 → 仅当期；2026331:709 → 指定期；可用逗号写多个"""
    text = (text or '').strip()
    out = {}
    if not text:
        return out
    for part in re.split(r'[,，;；\s]+', text):
        if not part:
            continue
        m = re.match(r'^(20\d{5})\s*[:：=]\s*(\d{3})$', part)
        if m:
            out[m.group(1)] = tuple(int(c) for c in m.group(2))
    if not out:
        d = re.findall(r'\d', text)
        if 3 <= len(d) <= 4:
            out['*'] = tuple(int(x) for x in d[:3])
    return out


# ==================== 评分 ====================
def build_rows(posts, period, deadline, kj_digits):
    detail, valid = [], []
    for p in posts:
        is_rule = ((p['floor'] == 1) or ('范例' in p['text'])
                   or ('格式：UID' in p['text']) or ('格式:UID' in p['text']))
        pred = None if is_rule else parse_prediction(p['text'])
        late = False
        status = ''
        if is_rule:
            status = '规则楼'
        elif not pred:
            status = '格式无效'
        elif deadline and p['time'] and p['time'] > deadline:
            late = True
        if status in ('规则楼', '格式无效', '超时作废'):
            detail.append({'楼层': p['floor'], '用户名': p['name'], 'UID': p['uid'],
                           '发帖时间': p['time_raw'], '发布时间': p['time'],
                           '预测原文': p['text'][:60].replace('\n', ' '),
                           '胆1': '', '胆2': '', '胆3': '', '独胆': '', '预测UID': '',
                           'UID是否一致': '', '状态': status, '得分': ''})
            continue
        pred_uid, three, du = pred
        valid.append({'楼层': p['floor'], '用户名': p['name'], 'UID': p['uid'],
                      '超时': late,
                      '发帖时间': p['time_raw'], '发布时间': p['time'],
                      '预测原文': p['text'][:60].replace('\n', ' '),
                      '胆1': three[0], '胆2': three[1], '胆3': three[2], '独胆': du,
                      '预测UID': pred_uid,
                      'UID是否一致': ('是' if pred_uid == p['uid'] else
                                  ('否' if pred_uid else '未填'))})

    last_by_uid = {}
    for r in valid:
        key = r['UID'] or ('名字:' + r['用户名'])
        old = last_by_uid.get(key)
        if old is None or ((r['发布时间'] or datetime.datetime.min) >
                           (old['发布时间'] or datetime.datetime.min)):
            last_by_uid[key] = r
    keep = set(id(r) for r in last_by_uid.values())

    span = span_of(kj_digits) if kj_digits else None
    for r in valid:
        if id(r) not in keep:
            r['状态'] = '重复，取最后一次'
            r['得分'] = ''
        else:
            r['状态'] = '超时计入' if r.get('超时') else '计入'
            if span is None:
                r['得分'] = '待开奖'
            else:
                fn, _txt = score_dan(kj_digits)
                sc, htxt = fn([r['胆1'], r['胆2'], r['胆3']], r['独胆'])
                r['得分'] = sc
                r['命中'] = htxt
        detail.append({'楼层': r['楼层'], '用户名': r['用户名'], 'UID': r['UID'],
                       '发帖时间': r['发帖时间'], '发布时间': r['发布时间'],
                       '预测原文': r['预测原文'], '胆1': r['胆1'],
                       '胆2': r['胆2'], '胆3': r['胆3'], '独胆': r['独胆'],
                       '预测UID': r['预测UID'], 'UID是否一致': r['UID是否一致'],
                       '状态': r['状态'], '得分': r['得分'],
                       '命中': r.get('命中', '')})

    detail.sort(key=lambda x: (x['楼层'] or 0))
    rank = list(last_by_uid.values())
    if span is None:
        rank.sort(key=lambda x: (x['发布时间'] or datetime.datetime.max, x['楼层']))
        for r in rank:
            r['名次'] = ''
    else:
        rank.sort(key=lambda x: (-(x['得分'] if isinstance(x['得分'], int) else -1),
                                 x['发布时间'] or datetime.datetime.max, x['楼层']))
        last_sc, last_pos = object(), 0
        for i, r in enumerate(rank, 1):
            if r['得分'] != last_sc:
                last_pos, last_sc = i, r['得分']
            r['名次'] = last_pos
    return detail, rank, span


def _drop_alt(path):
    """主文件写入成功后，清掉之前的“_新”副本"""
    base, ext = os.path.splitext(path)
    alt = base + '_新' + ext
    if os.path.exists(alt):
        try:
            os.remove(alt)
        except OSError:
            pass


def write_csv(path, header, rows):
    """写 CSV；目标文件被表格软件占用时，依次尝试：直接覆盖 → 换名另存"""
    ensure_dir()

    def dump(f):
        w = csv.writer(f)
        w.writerow(header)
        for r in rows:
            w.writerow(r)

    try:                       # 1) 直接覆盖（表格软件开着也能写）
        with io.open(path, 'w', encoding='utf-8-sig', newline='') as f:
            dump(f)
        _drop_alt(path)
        return path
    except OSError:
        pass

    tmp = path + '.tmp'
    try:                       # 2) 临时文件 + 改名
        with io.open(tmp, 'w', encoding='utf-8-sig', newline='') as f:
            dump(f)
        if os.path.exists(path):
            os.remove(path)
        os.rename(tmp, path)
        _drop_alt(path)
        return path
    except OSError:
        base, ext = os.path.splitext(path)
        alt = base + '_新' + ext        # 固定后缀，避免越存越多
        try:
            if os.path.exists(alt):
                os.remove(alt)
            os.rename(tmp, alt)
            print('提示：%s 正被表格软件打开，本次写入 %s'
                  % (os.path.basename(path), os.path.basename(alt)))
            return alt
        except OSError:
            try:
                os.remove(tmp)
            except OSError:
                pass
            raise


def save_period(period, detail, rank, span):
    h1 = ['名次', '用户名', 'UID', '胆1', '胆2', '胆3', '独胆', '发帖时间', '得分', '命中']
    rows1 = [[r['名次'], r['用户名'], r['UID'], r['胆1'], r['胆2'], r['胆3'],
              r.get('独胆', ''), r['发帖时间'], r['得分'], r.get('命中', '')]
             for r in rank]
    p1 = os.path.join(OUT_DIR, '排名_%s.csv' % period)
    p1 = write_csv(p1, h1, rows1)

    h2 = ['期号', '楼层', '用户名', 'UID', '发帖时间', '胆1', '胆2', '胆3', '独胆',
          '预测UID', 'UID是否一致', '状态', '得分', '命中', '预测原文']
    rows2 = [[period, r['楼层'], r['用户名'], r['UID'], r['发帖时间'], r['胆1'],
              r['胆2'], r['胆3'], r.get('独胆', ''), r['预测UID'], r['UID是否一致'],
              r['状态'], r['得分'], r.get('命中', ''), r['预测原文']]
             for r in detail]
    p2 = os.path.join(OUT_DIR, '明细_%s.csv' % period)
    p2 = write_csv(p2, h2, rows2)
    return p1, p2


def collect_predict_rows():
    """从各期 明细_期号.csv 汇总所有“计入”的预测，一个表看全部期次"""
    rows = []
    for fn in sorted(os.listdir(OUT_DIR)) if os.path.isdir(OUT_DIR) else []:
        if not (fn.startswith('明细_') and fn.endswith('.csv')):
            continue
        try:
            with io.open(os.path.join(OUT_DIR, fn), 'r',
                         encoding='utf-8-sig', newline='') as f:
                for d in csv.DictReader(f):
                    if (d.get('状态') or '') not in ('计入', '超时计入'):
                        continue
                    per = str(d.get('期号') or '')
                    try:
                        dt = draw_date(per).strftime('%Y-%m-%d')
                    except Exception:            # noqa: BLE001
                        dt = ''
                    rows.append({'期号': per, '日期': dt,
                                 '用户名': d.get('用户名', ''),
                                 'UID': d.get('UID', ''),
                                 '胆1': d.get('胆1', ''),
                                 '胆2': d.get('胆2', ''),
                                 '胆3': d.get('胆3', ''),
                                 '独胆': d.get('独胆', ''),
                                 '预测UID': d.get('预测UID', ''),
                                 'UID是否一致': d.get('UID是否一致', ''),
                                 '发帖时间': d.get('发帖时间', ''),
                                 '得分': d.get('得分', ''),
                                 '命中': d.get('命中', '')})
        except Exception:                        # noqa: BLE001
            continue

    def srt(r):
        v = str(r.get('得分') or '')
        sc = int(v) if v.isdigit() else -1
        return (r['期号'], -sc, str(r.get('发帖时间') or ''))
    rows.sort(key=srt)
    return rows


def append_summary(period, rank, span):
    header = ['期号', '名次', '用户名', 'UID', '胆1', '胆2', '胆3', '得分', '开奖号码']
    old = []
    if os.path.isfile(SUMMARY_CSV):
        try:
            with io.open(SUMMARY_CSV, 'r', encoding='utf-8-sig', newline='') as f:
                rd = csv.reader(f)
                next(rd, None)
                old = [row for row in rd if row and row[0] != str(period)]
        except Exception:                        # noqa: BLE001
            old = []
    new = [[period, r['名次'], r['用户名'], r['UID'], r['胆1'], r['胆2'],
            r['胆3'], r['得分'], '' if span is None else span] for r in rank]
    old.extend(new)
    old.sort(key=lambda x: (str(x[0]), x[1] if str(x[1]).isdigit() else 999))
    write_csv(SUMMARY_CSV, header, old)


# ==================== 台账 / 积分榜 ====================
def load_baseline(path=None):
    """优先读逐日基线（UID/用户名/1日..11日/总/独胆），没有再退回只有总分的旧基线"""
    if not path and os.path.isfile(BASELINE_DAY_CSV):
        path = BASELINE_DAY_CSV
    path = path or BASELINE_CSV
    out = {}
    if not os.path.isfile(path):
        return out
    with io.open(path, 'r', encoding='utf-8-sig', newline='') as f:
        for d in csv.DictReader(f):
            uid = (d.get('UID') or '').strip()
            if not uid:
                continue
            try:
                total = int(float(d.get('截止20261211总分') or d.get('总') or 0))
            except ValueError:
                total = 0
            try:
                du = int(float(d.get('独胆') or 0))
            except ValueError:
                du = 0
            out[uid] = {'name': (d.get('用户名') or '').strip(),
                        'total': total, 'du': du,
                        'days': {i: int(float(d.get('%d日' % i) or 0))
                                 for i in range(1, 12) if d.get('%d日' % i)}}
    return out


def load_ledger(path=None):
    path = path or LEDGER_CSV
    rows = []
    if not os.path.isfile(path):
        return rows
    with io.open(path, 'r', encoding='utf-8-sig', newline='') as f:
        for d in csv.DictReader(f):
            rows.append(d)
    return rows


def upsert_ledger(period, date, detail, path=None):
    """按 (期号,UID) 覆盖写入得分流水；只记“计入”且已出分的记录"""
    path = path or LEDGER_CSV
    header = ['期号', '日期', 'UID', '用户名', '胆1', '胆2', '胆3', '独胆', '命中', '得分']
    old = [r for r in load_ledger(path) if str(r.get('期号')) != str(period)]
    new = []
    for r in detail:
        if r['状态'] not in ('计入', '超时计入') or not isinstance(r['得分'], int):
            continue
        new.append({'期号': str(period), '日期': date.strftime('%Y-%m-%d'),
                    'UID': r['UID'], '用户名': r['用户名'], '胆1': r['胆1'],
                    '胆2': r['胆2'], '胆3': r['胆3'], '独胆': r.get('独胆', ''),
                    '命中': r.get('命中', ''), '得分': r['得分']})
    if not new:
        return None
    old = [r for r in old if str(r.get('期号')) != str(period)]
    rows = old + new
    rows.sort(key=lambda r: (str(r.get('日期')), int(r.get('得分') or 0)))
    write_csv(path, header, [[r['期号'], r['日期'], r['UID'], r['用户名'],
                              r['胆1'], r['胆2'], r['胆3'], r.get('独胆', ''),
                              r.get('命中', ''), r['得分']] for r in rows])
    return path


def build_people(month=BOARD_MONTH, baseline_path=None, ledger_path=None):
    """基线 + 台账 -> 每人累计分/独胆/每日得分（积分榜与前5跟踪共用）"""
    base = load_baseline(baseline_path)
    led = load_ledger(ledger_path)
    y, mth = [int(x) for x in month.split('-')]
    days = [(datetime.date(y, mth, d)) for d in range(1, 32)
            if (datetime.date(y, mth, d)).month == mth]

    people = {}
    for uid, v in base.items():
        byday = {}
        for dd, sc in (v.get('days') or {}).items():
            if sc:
                byday[datetime.date(y, mth, dd)] = sc
        people[uid] = {'uid': uid, 'name': v['name'], 'total': v['total'],
                       'du': v['du'], 'byday': byday}
    for r in led:
        if not str(r.get('日期', '')).startswith(month):
            continue
        uid = (r.get('UID') or '').strip()
        if not uid:
            continue
        p = people.setdefault(uid, {'uid': uid, 'name': r.get('用户名', ''),
                                    'total': 0, 'du': 0, 'byday': {}})
        p['name'] = r.get('用户名') or p['name']
        try:
            sc = int(float(r.get('得分') or 0))
        except ValueError:
            continue
        try:
            d = datetime.datetime.strptime(r['日期'], '%Y-%m-%d').date()
        except Exception:                        # noqa: BLE001
            continue
        if d.day < START_DAY:                    # 1-11 日已含在逐日基线里，避免重复计
            continue
        p['total'] += sc
        p['byday'][d] = p['byday'].get(d, 0) + sc
        if '独胆' in (r.get('命中') or ''):
            p['du'] += 1

    scored_days = [d for p in people.values() for d in p['byday']]
    last_score = max(scored_days) if scored_days else None
    return people, y, mth, days, last_score


def build_board(month=BOARD_MONTH, log=print, baseline_path=None,
                ledger_path=None, outdir=None):
    """生成月度积分榜 Excel（与论坛图同款：标题+彩色表头+红格=胆1命中）"""
    outdir = outdir or OUT_DIR
    people, y, mth, days, last_score = build_people(month, baseline_path,
                                                    ledger_path)
    last_day = last_score or datetime.date(y, mth, START_DAY)
    # 从 1 日起列，1-11 日取逐日基线，之后按台账逐日累加
    today = datetime.date.today()
    end_day = last_day
    if (today.year, today.month) == (y, mth) and today > end_day:
        end_day = today
    use_days = [d for d in days if d.day <= end_day.day]

    rows = sorted(people.values(), key=lambda p: (-p['total'], -p['du'], p['name']))
    hdr = ['UID', '用户名', '总'] + ['%d' % d.day for d in use_days]
    settled = last_score or (datetime.date(y, mth, 1) -
                             datetime.timedelta(days=1))
    body = []
    for p in rows:
        body.append([p['uid'], p['name'], p['total']] +
                    [(p['byday'].get(d, 0) if d <= settled else '')
                     for d in use_days])
    upto = last_score.strftime('%m月%d日') if last_score else '暂无得分'
    xlsx_path = os.path.join(outdir, '积分榜_%s.xlsx' % month)
    xlsx_path = save_board_xlsx(xlsx_path, month, hdr, body, upto)
    log('积分榜已生成：%s（%d 人，数据截止 %s）'
        % (os.path.basename(xlsx_path), len(body), upto))
    return xlsx_path, len(body)


def period_span_map():
    """期号 -> 开奖号码（只含已开奖的期）"""
    kj, _ = load_kj()
    return {str(k): span_of(v) for k, v in kj.items()}


def period_consensus(pred):
    """按期统计：0-9 押注分布（三胆+独胆合并）、最热胆码、热押Top3"""
    out = {}
    for per in sorted({r['期号'] for r in pred}):
        rs = [r for r in pred if r['期号'] == per]
        dist = {}
        for r in rs:
            for k in ('胆1', '胆2', '胆3', '独胆'):
                v = str(r.get(k) or '').strip()
                if v.isdigit():
                    dist[int(v)] = dist.get(int(v), 0) + 1
        hot = sorted(dist.items(), key=lambda kv: (-kv[1], kv[0]))
        mode_g, share = '', ''
        if hot:
            mode_g = hot[0][0]
            share = round(100.0 * hot[0][1] / len(rs), 1) if rs else ''
        top3 = [x for x, _ in hot[:3]]
        out[per] = {'dist': dist, 'mode_g': mode_g, 'share': share,
                    'top3': top3, 'n': len(rs)}
    return out


def build_person_stats(pred, span_map, base=None):
    """按 UID 汇总个人战绩：三胆/两胆/一胆/独胆 各中几次、任一命中、命中率、累计得分
    1-11 日按积分榜图逐日得分（8/5/3/0）计入，12 日起按抓取预测明细计入"""
    st = {}
    for uid, v in (base or {}).items():
        s = st.setdefault(uid, {'uid': uid, 'name': v.get('name', ''),
                                'n': 0, 'done': 0, 'g': 0, 's': 0, 'b': 0, 'du': 0,
                                'any': 0, 'score': 0,
                                'g0': 0, 's0': 0, 'b0': 0})
        for _dd, sc in sorted((v.get('days') or {}).items()):
            s['n'] += 1
            s['done'] += 1
            if sc == GOLD:
                s['g'] += 1
                s['g0'] += 1
            elif sc == SILVER:
                s['s'] += 1
                s['s0'] += 1
            elif sc == BRONZE:
                s['b'] += 1
                s['b0'] += 1
            else:
                continue
            s['any'] += 1
            s['score'] += sc
    for r in pred:
        # 1-11 日已在积分榜图的逐日得分里，抓取明细里这些期不能再重复计
        try:
            dd = datetime.datetime.strptime(str(r.get('日期') or ''), '%Y-%m-%d').date()
        except Exception:                        # noqa: BLE001
            try:
                dd = draw_date(str(r.get('期号')))
            except Exception:                    # noqa: BLE001
                dd = None
        if dd is not None and dd.day < START_DAY:
            continue
        uid = (r.get('UID') or '').strip() or ('名字:' + (r.get('用户名') or ''))
        s = st.setdefault(uid, {'uid': r.get('UID', ''),
                                'name': r.get('用户名', ''),
                                'n': 0, 'done': 0, 'g': 0, 's': 0, 'b': 0, 'du': 0,
                                'any': 0, 'score': 0,
                                'g0': 0, 's0': 0, 'b0': 0})
        s['n'] += 1
        sc = r.get('得分')
        if isinstance(sc, str) and sc.isdigit():
            s['score'] += int(sc)
        if not isinstance(sc, str) or not sc.isdigit():
            continue
        s['done'] += 1
        htxt = r.get('命中') or ''
        hit_any = False
        if '三胆' in htxt:
            s['g'] += 1
            hit_any = True
        elif '两胆' in htxt:
            s['s'] += 1
            hit_any = True
        elif '一胆' in htxt:
            s['b'] += 1
            hit_any = True
        if '独胆' in htxt:
            s['du'] = s.get('du', 0) + 1
            hit_any = True
        if hit_any:
            s['any'] += 1
    rows = sorted(st.values(),
                  key=lambda x: (-x['score'], -x['g'], x['name']))
    return rows


def save_board_xlsx(path, month, header, body, upto_text):
    """按论坛图配色写 Excel：标题行、蓝底日列、黄底用户名、红格=胆1命中"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    y, mth = [int(x) for x in month.split('-')]
    n_day = len(header) - 3
    last_col = get_column_letter(len(header))

    wb = Workbook()
    ws = wb.active
    ws.title = '%d-%02d积分榜' % (y, mth)

    thin = Side(style='thin', color='9E9E9E')
    red = Side(style='thin', color='FF0000')
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center')

    def fill(c):
        return PatternFill('solid', fgColor=c)

    # 标题
    ws.merge_cells('A1:%s1' % last_col)
    c = ws['A1']
    c.value = '不定位胆码3+1《竞猜栏目》%d年%d月份积分英雄榜' % (y, mth)
    c.font = Font(name='微软雅黑', size=16, bold=True, color='1F3864')
    c.alignment = center
    c.fill = fill('F2F5FA')
    ws.row_dimensions[1].height = 30

    # 表头
    for i, txt in enumerate(header, 1):
        c = ws.cell(row=2, column=i, value=txt)
        c.alignment = center
        c.border = box
        if 4 <= i <= 3 + n_day:                       # 日期列：蓝底白字
            c.fill = fill('1F6FB2')
            c.font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
        else:                                         # UID/用户名/总：浅青
            c.fill = fill('CCFFFF')
            c.font = Font(name='微软雅黑', size=11, bold=True, color='000000')
    ws.row_dimensions[2].height = 24

    # 数据
    for ri, row in enumerate(body, 3):
        ws.row_dimensions[ri].height = 20
        for ci, val in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci)
            c.value = (int(val) if isinstance(val, int) else
                       (val if val not in ('', None) else None))
            c.alignment = center
            c.border = box
            is_day = 4 <= ci <= 3 + n_day
            if ci == 1:                               # UID
                c.fill = fill('FFFFFF')
                c.font = Font(name='微软雅黑', size=11, color='8B0000')
            elif ci == 2:                             # 用户名：黄底红框
                c.fill = fill('FFFF33')
                c.font = Font(name='微软雅黑', size=11, bold=True, color='000000')
                c.border = Border(left=red, right=red, top=red, bottom=red)
            elif ci == 3:                             # 总：浅绿红字
                c.fill = fill('C6EFCE')
                c.font = Font(name='微软雅黑', size=11, bold=True, color='C00000')
            elif is_day:
                if isinstance(val, int) and val >= GOLD:   # 三胆命中：红底白字
                    c.fill = fill('C00000')
                    c.font = Font(name='微软雅黑', size=11, bold=True,
                                  color='FFFFFF')
                elif val in (0, None):                # 未中：底色 + 黑字 0
                    c.fill = fill('DFF7EE')
                    c.font = Font(name='微软雅黑', size=11, color='000000')
                else:                                 # 两胆5/一胆2：红字
                    c.fill = fill('DFF7EE')
                    c.font = Font(name='微软雅黑', size=11,
                                  bold=True, color='C00000')
            else:                                     # 兜底
                c.fill = fill('DFF7EE')
                c.font = Font(name='微软雅黑', size=11, color='000000')

    ws.column_dimensions['A'].width = 11
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 6.5
    for i in range(4, 4 + n_day):
        ws.column_dimensions[get_column_letter(i)].width = 4.8
    ws.freeze_panes = 'C3'

    note = ws.cell(row=3 + len(body), column=1,
                   value='注：总分为 %d月1日至%s累计；日列为当期得分，红格=三胆中(8分起)。'
                         % (mth, upto_text))
    note.font = Font(name='微软雅黑', size=9, color='808080')
    ws.merge_cells(start_row=3 + len(body), start_column=1,
                   end_row=3 + len(body), end_column=len(header))

    try:
        render_top5_block(ws)
    except Exception as e:                       # noqa: BLE001
        print('前5预测块绘制失败：%s' % e)

    # ===== 第二张表：所有期次的预测明细 =====
    ws2 = wb.create_sheet('预测明细')
    h2 = ['期号', '日期', '用户名', 'UID', '胆1', '胆2', '胆3', '独胆', '预测UID',
          'UID是否一致', '发帖时间', '得分', '命中', '最热胆码', '一致度%', '热押Top3']
    for i, txt in enumerate(h2, 1):
        c = ws2.cell(row=1, column=i, value=txt)
        c.alignment = center
        c.border = box
        c.fill = fill('1F6FB2')
        c.font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
    ws2.row_dimensions[1].height = 22
    pred = collect_predict_rows()
    span_map = period_span_map()
    cons = period_consensus(pred)
    for ri, r in enumerate(pred, 2):
        cp = cons.get(r.get('期号')) or {}
        for ci, key in enumerate(h2, 1):
            if key == '最热胆码':
                val = cp.get('mode_g', '')
            elif key == '一致度%':
                val = cp.get('share', '')
            elif key == '热押Top3':
                val = '/'.join([str(x) for x in cp.get('top3', [])])
            else:
                val = r.get(key)
            c = ws2.cell(row=ri, column=ci, value=(val if val not in ('', None) else None))
            c.alignment = center
            c.border = box
            c.font = Font(name='微软雅黑', size=10)
            if key == '命中' and r.get('命中'):
                c.fill = fill('FFE699')
            elif key == '最热胆码' and val not in ('', None):
                c.fill = fill('FFF2CC')
    ws2.column_dimensions['A'].width = 9
    ws2.column_dimensions['B'].width = 11
    ws2.column_dimensions['C'].width = 20
    ws2.column_dimensions['D'].width = 10
    for col in ('E', 'F', 'G'):
        ws2.column_dimensions[col].width = 6
    ws2.column_dimensions['H'].width = 10
    ws2.column_dimensions['I'].width = 10
    ws2.column_dimensions['J'].width = 16
    ws2.column_dimensions['K'].width = 8
    ws2.column_dimensions['L'].width = 8
    ws2.column_dimensions['M'].width = 9
    ws2.column_dimensions['N'].width = 8
    ws2.column_dimensions['O'].width = 12
    ws2.freeze_panes = 'A2'
    ws2.auto_filter.ref = 'A1:O%d' % (len(pred) + 1)

    # ===== 第三张表：个人统计（1-11日按图 + 12日起按抓取） =====
    base_map = load_baseline()
    stats = build_person_stats(pred, span_map, base_map)
    cap_per = []
    for _p in sorted(cons):
        try:
            if draw_date(_p).day >= START_DAY:
                cap_per.append(str(_p)[3:])
        except Exception:                        # noqa: BLE001
            pass
    cap_txt = ('%s–%s 期' % (cap_per[0], cap_per[-1])) if cap_per else ''
    ws3 = wb.create_sheet('个人统计')
    h3 = ['名次', '用户名', 'UID', '参与期数', '已开奖', '三胆中', '两胆中', '一胆中',
          '独胆中', '任一中', '任一命中率', '累计得分']
    for i, txt in enumerate(h3, 1):
        c = ws3.cell(row=1, column=i, value=txt)
        c.alignment = center
        c.border = box
        c.fill = fill('1F6FB2')
        c.font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
    ws3.row_dimensions[1].height = 22
    last_sc, last_pos = object(), 0
    for ri, s in enumerate(stats, 2):
        if ri == 2 or s['score'] != last_sc:
            last_pos, last_sc = ri - 1, s['score']
        rate = (round(100.0 * s['any'] / s['done'], 1) if s['done'] else '')
        vals = [last_pos, s['name'], s['uid'], s['n'], s['done'], s['g'], s['s'],
                s['b'], s.get('du', 0), s['any'], rate, s['score']]
        for ci, val in enumerate(vals, 1):
            c = ws3.cell(row=ri, column=ci, value=(val if val != '' else None))
            c.alignment = center
            c.border = box
            c.font = Font(name='微软雅黑', size=10)
            if ci == 2:
                c.fill = fill('FFFF33')
            elif ci == 3:
                c.font = Font(name='微软雅黑', size=10, color='8B0000')
            elif ci == 12:
                c.fill = fill('C6EFCE')
                c.font = Font(name='微软雅黑', size=10, bold=True, color='C00000')
    ws3.column_dimensions['A'].width = 6
    ws3.column_dimensions['B'].width = 20
    ws3.column_dimensions['C'].width = 10
    for col in ('D', 'E', 'F', 'G', 'H', 'I'):
        ws3.column_dimensions[col].width = 7.5
    ws3.column_dimensions['J'].width = 8
    ws3.column_dimensions['K'].width = 10
    ws3.column_dimensions['L'].width = 9
    ws3.freeze_panes = 'A2'
    ws3.auto_filter.ref = 'A1:L%d' % (len(stats) + 1)
    c = ws3.cell(row=len(stats) + 2, column=1,
                 value='注：全部期次均由抓取到的预测按 三胆8 / 两胆5 / 一胆2 / 独胆4 计分'
                       '（组三：含开出两码按 8 分；豹子：含一码按 8 分）；'
                       '任一命中率 = 任一中 / 已开奖期数。')
    c.font = Font(name='微软雅黑', size=9, color='808080')
    ws3.merge_cells(start_row=len(stats) + 2, start_column=1,
                    end_row=len(stats) + 2, end_column=11)

    # ===== 第四张表：三胆/两胆/一胆 命中排名 =====
    ws4 = wb.create_sheet('命中排名')
    blocks = [('三胆全中排名（中 1 次 = 8 分）', 'g', GOLD, 'C00000', 'FFFFFF'),
              ('两胆命中排名（中 1 次 = 5 分）', 's', SILVER, '2E75B6', 'FFFFFF'),
              ('一胆命中排名（中 1 次 = 2 分）', 'b', BRONZE, '7F6000', 'FFFFFF')]
    row = 1
    for title, key, pts, bg, fg in blocks:
        ws4.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
        c = ws4.cell(row=row, column=1, value=title)
        c.font = Font(name='微软雅黑', size=13, bold=True, color='FFFFFF')
        c.alignment = center
        c.fill = fill(bg)
        ws4.row_dimensions[row].height = 26
        row += 1
        h = ['名次', '用户名', 'UID', '命中次数', '其中基线', '其中抓取',
             '已开奖', key == 'g' and '三胆得分' or
             (key == 's' and '两胆得分' or '一胆得分')]
        for i, txt in enumerate(h, 1):
            c = ws4.cell(row=row, column=i, value=txt)
            c.alignment = center
            c.border = box
            c.fill = fill('DDEBF7')
            c.font = Font(name='微软雅黑', size=10, bold=True)
        row += 1
        sub = [s for s in sorted(stats, key=lambda x: (-x[key], -x['done'], x['name']))
               if s[key] > 0]
        last_v, last_pos = object(), 0
        for i, s in enumerate(sub, 1):
            if s[key] != last_v:
                last_pos, last_v = i, s[key]
            vals = [last_pos, s['name'], s['uid'], s[key], s.get(key + '0', 0),
                    s[key] - s.get(key + '0', 0), s['done'], s[key] * pts]
            for ci, val in enumerate(vals, 1):
                c = ws4.cell(row=row, column=ci, value=(val if val != '' else None))
                c.alignment = center
                c.border = box
                c.font = Font(name='微软雅黑', size=10)
                if ci == 4:
                    c.fill = fill('FFE699')
                    c.font = Font(name='微软雅黑', size=10, bold=True, color='C00000')
            row += 1
        if not sub:
            c = ws4.cell(row=row, column=1, value='（暂无命中记录）')
            c.font = Font(name='微软雅黑', size=9, color='808080')
            row += 1
        c = ws4.cell(row=row, column=1,
                     value='统计范围：本月抓取期次（%s），共 %d 人；'
                           '其中 %d 人有%s命中，%d 人 0 命中。'
                           % (cap_txt, len(stats), len(sub),
                              {'g': '三胆', 's': '两胆', 'b': '一胆'}[key],
                              len(stats) - len(sub)))
        c.font = Font(name='微软雅黑', size=9, color='808080')
        ws4.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
        row += 2
    ws4.column_dimensions['A'].width = 6
    ws4.column_dimensions['B'].width = 20
    ws4.column_dimensions['C'].width = 10
    ws4.column_dimensions['D'].width = 9
    ws4.column_dimensions['E'].width = 11
    ws4.column_dimensions['F'].width = 9
    ws4.column_dimensions['G'].width = 8
    ws4.column_dimensions['H'].width = 10

    # ===== 第五张表：开奖号码热度（当期押注分布 vs 实际开奖） =====
    ws5 = wb.create_sheet('胆码热度')
    h5 = ['期号', '日期', '开奖号码', '参与人数'] + [str(i) for i in range(10)] + \
         ['最热胆码', '最热占比%', '开奖号人气名次']
    for i, txt in enumerate(h5, 1):
        c = ws5.cell(row=1, column=i, value=txt)
        c.alignment = center
        c.border = box
        c.fill = fill('1F6FB2')
        c.font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
    ws5.row_dimensions[1].height = 22
    for ri, per in enumerate(sorted(cons), 2):
        cp = cons[per]
        span = span_map.get(per)
        try:
            dt = draw_date(per).strftime('%m-%d')
        except Exception:                            # noqa: BLE001
            dt = ''
        hot = sorted(cp['dist'].items(), key=lambda kv: (-kv[1], kv[0]))
        hot_span = hot[0][0] if hot else ''
        hot_share = (round(100.0 * hot[0][1] / cp['n'], 1) if hot else '')
        hot_cnt = hot[0][1] if hot else 0
        rank_span = ''
        if span:
            order = [x for x, _ in hot]
            ranks = [order.index(h) + 1 for h in set(int(ch) for ch in span)
                     if h in order]
            rank_span = min(ranks) if ranks else '未被人押'
        vals = [per, dt, span if span is not None else '未开奖', cp['n']] + \
               [cp['dist'].get(i, 0) for i in range(10)] + \
               [hot_span, hot_share, rank_span]
        for ci, val in enumerate(vals, 1):
            c = ws5.cell(row=ri, column=ci, value=(val if val != '' else None))
            c.alignment = center
            c.border = box
            c.font = Font(name='微软雅黑', size=10)
            if 5 <= ci <= 14 and isinstance(val, int) and val > 0 and val == hot_cnt:
                c.fill = fill('FCE4D6')
            if ci == 3 and span is not None:
                c.fill = fill('C00000')
                c.font = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
    ws5.column_dimensions['A'].width = 9
    ws5.column_dimensions['B'].width = 7
    ws5.column_dimensions['C'].width = 9
    ws5.column_dimensions['D'].width = 9
    for i in range(5, 15):
        ws5.column_dimensions[get_column_letter(i)].width = 4.5
    ws5.column_dimensions['O'].width = 9
    ws5.column_dimensions['P'].width = 10
    ws5.column_dimensions['Q'].width = 16
    c = ws5.cell(row=2 + len(cons), column=1,
                 value='注：0-9 列是当期所有人三胆+独胆合并后的押注次数；'
                       '“开奖号人气名次”= 开奖号码中最热数字排第几（1=最多人押）。')
    c.font = Font(name='微软雅黑', size=9, color='808080')
    ws5.merge_cells(start_row=2 + len(cons), start_column=1,
                    end_row=2 + len(cons), end_column=17)

    ensure_dir()
    try:
        wb.save(path)
        _drop_alt(path)
        return path
    except OSError:
        base, ext = os.path.splitext(path)
        alt = base + '_新' + ext
        try:
            if os.path.exists(alt):
                os.remove(alt)
        except OSError:
            pass
        wb.save(alt)
        print('提示：%s 正被表格软件打开，本次写入 %s'
              % (os.path.basename(path), os.path.basename(alt)))
        return alt


# ==================== 前5跟踪（每天 20:00） ====================
TRACK_SHEET = '前5跟踪'
TRACK_SHEET_OLD = '前4跟踪'
TRACK_CSV = os.path.join(OUT_DIR, '前四跟踪.csv')
TRACK_HDR = ['日期', '期号', '榜单', '名次', '用户名', 'UID', '胆1', '胆2', '胆3',
             '独胆', '发帖时间', '累计分', '得分', '命中']


def period_of_date(d):
    """日期 -> 期号（锚点 2026331 = 2026-12-11）"""
    return str(ANCHOR_PERIOD + (d - ANCHOR_DATE).days)


def load_detail_csv(period):
    p = os.path.join(OUT_DIR, '明细_%s.csv' % period)
    if not os.path.isfile(p):
        return []
    rows = []
    try:
        with io.open(p, 'r', encoding='utf-8-sig', newline='') as f:
            for d in csv.DictReader(f):
                rows.append(d)
    except Exception:                            # noqa: BLE001
        return []
    return rows


def _hit_text(score):
    """得分 -> 命中说明（三胆8 / 两胆5 / 一胆2；独胆单独4分，可叠加）"""
    try:
        v = int(float(score))
    except (TypeError, ValueError):
        return ''
    return {12: '三胆+独胆', 9: '两胆+独胆', 8: '三胆', 6: '一胆+独胆',
            5: '两胆', 4: '独胆', 2: '一胆', 0: '未中'}.get(v, '')


def track_top(period=None, tid=None, proxy=None, log=print, topn=5,
              month=BOARD_MONTH, force_fetch=False):
    """20:00 截止后取「累计分前4」+「胆1前4」，记录他们当期三胆预测，
    写入积分榜 Excel 的「前5跟踪」表；已开奖的历史行会自动回填得分"""
    ensure_dir()
    today = datetime.date.today()
    period = str(period or period_of_date(today))
    people, y, mth, _days, _last = build_people(month)
    if not people:
        log('没有积分数据，无法确定前四')
        return None
    by_total_all = sorted(people.values(),
                          key=lambda p: (-p['total'], -p['du'], p['name']))
    by_gold_all = sorted(people.values(),
                         key=lambda p: (-p['du'], -p['total'], p['name']))

    def _cut(seq, score_of, n=topn):
        """取前 n 名；第 n 名分数并列时全部纳入，不靠用户名截断"""
        if len(seq) <= n:
            return seq[:]
        edge = score_of(seq[n - 1])
        return [p for p in seq if score_of(p) >= edge]

    by_total = _cut(by_total_all, lambda p: p['total'])
    by_gold = _cut(by_gold_all, lambda p: p['du'])

    detail = load_detail_csv(period)
    if force_fetch or not any((d.get('状态') or '') in ('计入', '超时计入') for d in detail):
        m = load_map()
        tid = tid or m.get(period)
        fetcher = Fetcher(proxy)
        if not tid:
            log('期号 %s 还没有帖子地址，抓楼主主题列表…' % period)
            try:
                m = refresh_map(fetcher, log, want=[period])
            except Exception as e:                # noqa: BLE001
                log('主题列表抓取失败：%s' % e)
            tid = (m or {}).get(period)
        if tid:
            try:
                run_period(tid, period, deadline_of(period), None, proxy, log,
                           quiet=True)
            except Exception as e:                # noqa: BLE001
                log('当期抓取失败：%s' % e)
            detail = load_detail_csv(period)
        else:
            log('找不到 %s 期的帖子地址，只能用已有数据' % period)

    valid = {}
    for d in detail:
        if (d.get('状态') or '') not in ('计入', '超时计入'):
            continue
        valid[str(d.get('UID') or '').strip()] = d
    if not valid:
        log('当期没有有效预测数据，跟踪表未写入')
        return None

    date_txt = (draw_date(period)).strftime('%Y-%m-%d')
    rows = []
    for label, lst, scf in (('累计前%d' % topn, by_total, lambda p: p['total']),):
        prev_sc, prev_rank = None, 0
        for i, p in enumerate(lst, 1):
            sc = scf(p)
            rank = prev_rank if (prev_sc is not None and sc == prev_sc) else i
            prev_sc, prev_rank = sc, rank
            d = valid.get(str(p['uid']).strip()) or {}
            rows.append([date_txt, period, label, rank, p['name'], p['uid'],
                         d.get('胆1', ''), d.get('胆2', ''), d.get('胆3', ''),
                         d.get('独胆', ''), d.get('发帖时间', ''), p['total'],
                         d.get('得分', ''), _hit_text(d.get('得分'))])

    # 先写 CSV 台账（表格软件开着也能写），再由 CSV 重建 Excel 表
    old = []
    if os.path.isfile(TRACK_CSV):
        try:
            with io.open(TRACK_CSV, 'r', encoding='utf-8-sig', newline='') as f:
                old = [dict(d) for d in csv.DictReader(f)]
        except Exception:                        # noqa: BLE001
            old = []
    old = [r for r in old if str(r.get('期号') or '') != period]
    old = [r for r in old if '胆1' not in str(r.get('榜单') or '')]
    for row in rows:
        old.append({h: ('' if v is None else str(v)) for h, v in zip(TRACK_HDR, row)})

    def order(r):
        return (str(r.get('日期') or ''),
                0 if '累计' in str(r.get('榜单') or '') else 1,
                int(float(r.get('名次') or 0)))
    old.sort(key=order)
    write_csv(TRACK_CSV, TRACK_HDR,
              [[r.get(h, '') for h in TRACK_HDR] for r in old])
    log('跟踪台账：%s（%d 行）' % (os.path.basename(TRACK_CSV), len(old)))

    # 由 CSV 重建 Excel 的「前5跟踪」表，并按当期明细回填得分
    path = os.path.join(OUT_DIR, '积分榜_%s.xlsx' % month)
    if not os.path.isfile(path):
        build_board(month, log)
    try:
        from openpyxl import load_workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    except Exception as e:                        # noqa: BLE001
        log('缺少 openpyxl：%s' % e)
        return None

    wb = load_workbook(path)
    if TRACK_SHEET_OLD in wb.sheetnames:
        wb.remove(wb[TRACK_SHEET_OLD])
    if TRACK_SHEET in wb.sheetnames:
        idx = wb.sheetnames.index(TRACK_SHEET)
        wb.remove(wb[TRACK_SHEET])
    else:
        idx = len(wb.sheetnames)
    ws = wb.create_sheet(TRACK_SHEET, idx)

    thin = Side(style='thin', color='9E9E9E')
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center')
    for i, txt in enumerate(TRACK_HDR, 1):
        c = ws.cell(row=1, column=i, value=txt)
        c.alignment = center
        c.border = box
        c.fill = PatternFill('solid', fgColor='1F6FB2')
        c.font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
    ws.row_dimensions[1].height = 22

    cache = {period: detail}
    rr = 2
    for r in old:
        per = str(r.get('期号') or '')
        uid = str(r.get('UID') or '').strip()
        sc = (r.get('得分') or '').strip()
        if not sc and per and uid:
            if per not in cache:
                cache[per] = load_detail_csv(per)
            for d in cache[per]:
                if (str(d.get('UID') or '').strip() == uid and
                        (d.get('状态') or '') in ('计入', '超时计入')):
                    sc = (d.get('得分') or '').strip()
                    break
        hit = _hit_text(sc) if sc.isdigit() else (r.get('命中') or '')
        vals = [r.get(h, '') for h in TRACK_HDR]
        vals[TRACK_HDR.index('得分')] = sc
        vals[TRACK_HDR.index('命中')] = hit
        for ci, val in enumerate(vals, 1):
            c = ws.cell(row=rr, column=ci, value=(val if val != '' else None))
            c.alignment = center
            c.border = box
            c.font = Font(name='微软雅黑', size=10)
            if ci == 3:
                c.fill = PatternFill(
                    'solid', fgColor=('FFF2CC' if '胆1' in str(val) else 'DDEBF7'))
            if ci == TRACK_HDR.index('得分') + 1 and str(val).isdigit():
                c.fill = PatternFill('solid', fgColor='C6EFCE')
                c.font = Font(name='微软雅黑', size=10, bold=True, color='C00000')
        rr += 1
    for col, w in (('A', 11), ('B', 9), ('C', 10), ('D', 6), ('E', 20),
                   ('F', 10), ('G', 6), ('H', 6), ('I', 6), ('J', 16),
                   ('K', 8), ('L', 7), ('M', 8)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = 'A1:M%d' % max(1, rr - 1)

    # ===== 前5共识块：人数=押该数字的人数，加权=三胆每码2·独胆4 =====
    try:
        kj_all, _msg = load_kj()
    except Exception:                            # noqa: BLE001
        kj_all = {}
    groups = {}
    for r in old:
        per = str(r.get('期号') or '').strip()
        if per:
            groups.setdefault(per, []).append(r)

    t0 = rr + 1
    c = ws.cell(row=t0, column=1,
                value='加权共识（只算累计榜前%d；人数=几人押该数字；加权=三胆每码2分·独胆4分；红底=当期实际开奖号码）' % topn)
    c.font = Font(name='微软雅黑', size=11, bold=True, color='C00000')

    chdr = (['期号', '日期', '开奖号码'] + [str(k) for k in range(10)] +
            ['人数Top3', '加权Top4', '实际开奖号码位置'])
    for i, txt in enumerate(chdr, 1):
        c = ws.cell(row=t0 + 1, column=i, value=txt)
        c.alignment = center
        c.border = box
        c.fill = PatternFill('solid', fgColor='7F7F7F')
        c.font = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')

    cr = t0 + 2
    for per in sorted(groups):
        grp = groups[per]
        cnt, wgt, uids = {}, {}, set()
        for r in grp:
            if '累计' not in str(r.get('榜单') or ''):
                continue                         # 共识只按累计榜的人算
            uid = str(r.get('UID') or '').strip()
            if uid in uids:
                continue
            uids.add(uid)
            once = set()
            for key, w in (('胆1', 3), ('胆2', 2), ('胆3', 1)):
                v = str(r.get(key) or '').strip()
                if not v.isdigit():
                    continue
                k = int(v)
                wgt[k] = wgt.get(k, 0) + w
                once.add(k)
            for k in once:
                cnt[k] = cnt.get(k, 0) + 1
        digits = kj_all.get(per)
        span = (max(digits) - min(digits)) if digits else None
        rank_list = sorted(cnt, key=lambda k: (-cnt[k], -wgt.get(k, 0), k))
        rank_w = sorted(wgt, key=lambda k: (-wgt[k], -cnt.get(k, 0), k))
        top3 = '、'.join(str(k) for k in rank_list[:3])
        top4 = '、'.join(str(k) for k in rank_w[:4])
        if span is None:
            pos = '待开奖'
        elif span in rank_w[:4]:
            pos = '第%d位' % (rank_w.index(span) + 1)
        else:
            pos = '未进前4'
        vals = ([per, str(grp[0].get('日期') or ''), ('' if span is None else span)] +
                [cnt.get(k, '') for k in range(10)] + [top3, top4, pos])
        for i, val in enumerate(vals, 1):
            c = ws.cell(row=cr, column=i, value=(val if val != '' else None))
            c.alignment = center
            c.border = box
            c.font = Font(name='微软雅黑', size=10)
            if span is not None and i == 4 + span:
                c.fill = PatternFill('solid', fgColor='FFC7CE')
                c.font = Font(name='微软雅黑', size=10, bold=True, color='9C0006')
        cr += 1
    for col, w in (('N', 10), ('O', 12), ('P', 12)):
        ws.column_dimensions[col].width = w

    board_name = '%d-%02d积分榜' % (int(month.split('-')[0]), int(month.split('-')[1]))
    if board_name in wb.sheetnames:
        try:
            render_top5_block(wb[board_name], log)
        except Exception as e:                   # noqa: BLE001
            log('前5预测块刷新失败：%s' % e)

    try:
        wb.save(path)
        _drop_alt(path)
    except OSError:
        alt = os.path.splitext(path)[0] + '_新' + os.path.splitext(path)[1]
        wb.save(alt)
        path = alt
        log('提示：主文件被表格软件占用，本次写入 %s（CSV 台账已是最新）'
            % os.path.basename(alt))
    log('前5跟踪已写入：%s（%s 期，累计前%d）'
        % (os.path.basename(path), period, topn))
    for row in rows:
        log('  %-6s %-3s %-12s UID:%-9s 胆%s%s%s 独%s'
            % (row[2], row[3], row[4], row[5], row[6], row[7], row[8], row[9]))
    return path, rows


def _restore_track(log=print):
    """build_board 会重建整个工作簿，这里据 CSV 台账把「前5跟踪」表恢复回来"""
    if not os.path.isfile(TRACK_CSV):
        return
    try:
        with io.open(TRACK_CSV, 'r', encoding='utf-8-sig', newline='') as f:
            rows = list(csv.DictReader(f))
    except Exception:                            # noqa: BLE001
        return
    pers = sorted({str(r.get('期号') or '').strip() for r in rows
                   if str(r.get('期号') or '').strip()})
    if not pers:
        return
    try:
        track_top(period=pers[-1], log=log, force_fetch=False)
    except Exception as e:                       # noqa: BLE001
        log('前5跟踪表恢复失败：%s' % e)


# ==================== 主流程 ====================
def run_period(tid, period_hint, deadline, kj_input, proxy, log, quiet=False):
    ensure_dir()
    fetcher = Fetcher(proxy)
    log('抓取 tid=%s%s' % (tid, ('（代理 %s）' % proxy) if proxy else '（直连）'))
    period, title, posts = crawl_thread(fetcher, int(tid), log)
    if not period:
        period = period_hint or ''
    log('期号 %s ｜ %s ｜ 共 %d 层' % (period, title, len(posts)))

    if not deadline:
        deadline = deadline_of(period)
    log('截止时间（20:00 前有效）：%s'
        % (deadline.strftime('%Y-%m-%d %H:%M') if deadline else '不限制'))

    kj_map, msg = load_kj()
    log(msg)
    digits = None
    arg_kj = parse_kj_arg(kj_input)
    if period in arg_kj:
        digits = arg_kj[period]
        log('开奖号（手工 %s 期）：%s → 开奖号码 %s'
            % (period, ''.join(str(x) for x in digits), span_of(digits)))
    elif '*' in arg_kj:
        digits = arg_kj['*']
        log('开奖号（手工）：%s → 开奖号码 %s'
            % (''.join(str(x) for x in digits), span_of(digits)))
    if digits is None and period in kj_map:
        digits = kj_map[period]
        log('开奖号（数据表）：%s → 开奖号码 %s'
            % (''.join(str(x) for x in digits), span_of(digits)))
    if digits is None:
        log('该期开奖号不在数据表中，排名标“待开奖”。'
            '可在“开奖号”框填 709 或 2026331:709 后重算。')

    detail, rank, span = build_rows(posts, period, deadline, digits)
    p1, p2 = save_period(period, detail, rank, span)
    append_summary(period, rank, span)

    date = deadline.date() if deadline else draw_date(period)
    lp = upsert_ledger(period, date or datetime.date.today(), detail)
    if lp:
        log('台账已更新：%s' % os.path.basename(lp))
    elif span is not None:
        log('台账未写入（无可计入得分）')

    log('已导出：%s / %s' % (os.path.basename(p1), os.path.basename(p2)))
    log('有效参赛 %d 人；%s' % (len(rank),
                             ('开奖号码 %s' % span) if span is not None else '待开奖'))
    if not quiet:
        for r in rank[:10]:
            log('  %-4s %-12s UID:%-8s 胆%s%s%s 独%s  %s'
                % (r['名次'], r['用户名'], r['UID'], r['胆1'], r['胆2'],
                   r['胆3'], r.get('独胆', ''), r['得分']))
    m = load_map()
    m[period] = str(tid)
    save_map(m)
    return period, detail, rank, span


def parse_ip_lines(text):
    """每期IP：一行一个 IP:端口，或 期号=IP:端口（可混排）"""
    by_period, ordered = {}, []
    for ln in (text or '').replace('\r', '').split('\n'):
        ln = ln.strip()
        if not ln:
            continue
        m = re.match(r'^(20\d{5})\s*[=:：\s]\s*(.+)$', ln)
        if m:
            by_period[m.group(1)] = m.group(2).strip()
        else:
            ordered.append(ln.split()[0] if ' ' in ln else ln)
    return by_period, ordered


def run_history(start_period, end_period, proxy_text, kj_input, log,
                ip_text='', max_periods=40):
    """批量抓往期：每期可用不同代理IP"""
    by_period, ordered = parse_ip_lines(ip_text)
    single = (proxy_text or '').strip()
    direct = not single and not ordered and not by_period
    if direct:
        log('未填代理IP：按本机直连抓取')
    ensure_dir()
    want = [str(p) for p in range(int(start_period), int(end_period) + 1)]
    log('需要期号 %s ~ %s，共 %d 期' % (start_period, end_period, len(want)))

    first_ip = single or (ordered[0] if ordered else
                          (list(by_period.values())[0] if by_period else ''))
    probe = Fetcher(first_ip)
    ok, msg = probe.test()
    log('连接自检：%s' % msg)
    if not ok:
        raise RuntimeError('无法访问论坛：%s' % msg)

    m = refresh_map(probe, log, want=set(want))
    todo, missing_ip, missing_tid = [], [], []
    for i, per in enumerate(want):
        tid = m.get(per)
        if not tid:
            missing_tid.append(per)
            continue
        ip = by_period.get(per)
        if not ip and i < len(ordered):
            ip = ordered[i]
        if not ip:
            ip = single
        if not ip and not direct:
            missing_ip.append(per)
            continue
        todo.append((per, tid, ip))
    if missing_tid:
        log('未找到 tid 的期号：%s' % '、'.join(missing_tid))
    if missing_ip:
        log('缺代理IP的期号：%s' % '、'.join(missing_ip))
    todo = todo[:max_periods]
    log('开始逐期抓取：%d 期' % len(todo))

    done = 0
    for i, (per, tid, ip) in enumerate(todo, 1):
        log('[%d/%d] %s 期  tid=%s%s' % (i, len(todo), per, tid,
                                        ('  IP=%s' % ip) if ip else ''))
        try:
            run_period(tid, per, deadline_of(per), kj_input, ip, log, quiet=True)
            done += 1
        except Exception as e:                   # noqa: BLE001
            log('  失败：%s' % e)
        if i < len(todo):
            time.sleep(1.5)
    log('往期处理结束：成功 %d 期' % done)
    try:
        build_board(log=log)
    except Exception as e:                       # noqa: BLE001
        log('积分榜生成失败：%s' % e)
    return done


# ==================== 图形界面 ====================
def start_gui():
    import tkinter as tk
    from tkinter import ttk, messagebox, scrolledtext

    root = tk.Tk()
    root.title('乐彩3D 不定位胆码3+1 抓取·评分·积分榜（三胆8/两胆5/一胆2/独胆4）')
    root.geometry('1040x760')

    q = queue.Queue()
    state = {'busy': False}

    def log(msg):
        q.put(str(msg))

    pad = dict(padx=6, pady=3)

    f1 = ttk.LabelFrame(root, text='① 网络：本期用一条IP；抓往期每期可换不同IP')
    f1.pack(fill='x', **pad)
    ttk.Label(f1, text='本期代理IP：').grid(row=0, column=0, sticky='e', padx=3, pady=3)
    v_proxy = tk.StringVar(value='')
    ttk.Entry(f1, textvariable=v_proxy, width=30).grid(row=0, column=1, sticky='w')
    ttk.Label(f1, text='留空=直连（仅本期可用）').grid(row=0, column=2, sticky='w')
    ttk.Button(f1, text='测试IP', width=9,
               command=lambda: do_test()).grid(row=0, column=5, padx=4)

    ttk.Label(f1, text='每期代理IP：').grid(row=1, column=0, sticky='ne', padx=3)
    t_period_ip = tk.Text(f1, height=4, width=62, font=('Consolas', 9))
    t_period_ip.grid(row=1, column=1, columnspan=3, sticky='w', pady=2)
    ttk.Label(f1, text='一行一个：2026332=1.2.3.4:8080\n或只写 IP:端口（按期号顺序用）',
              foreground='#666').grid(row=1, column=4, columnspan=2, sticky='w')

    f2 = ttk.LabelFrame(root, text='② 本期：可填 tid 或直接粘帖子网址')
    f2.pack(fill='x', **pad)
    ttk.Label(f2, text='tid / 网址：').grid(row=0, column=0, sticky='e', padx=3, pady=3)
    v_tid = tk.StringVar(value='13907885')
    ttk.Entry(f2, textvariable=v_tid, width=26).grid(row=0, column=1, sticky='w')
    ttk.Label(f2, text='期号：').grid(row=0, column=2, sticky='e', padx=3)
    v_period = tk.StringVar(value='（自动识别）')
    ttk.Label(f2, textvariable=v_period, foreground='#00489c').grid(row=0, column=3,
                                                                   sticky='w')
    ttk.Label(f2, text='截止时间：').grid(row=0, column=4, sticky='e', padx=3)
    v_deadline = tk.StringVar(value='2026-12-12 20:00')
    ttk.Entry(f2, textvariable=v_deadline, width=17).grid(row=0, column=5, sticky='w')
    ttk.Label(f2, text='开奖号：').grid(row=1, column=0, sticky='e', padx=3, pady=3)
    v_kj = tk.StringVar(value='')
    ttk.Entry(f2, textvariable=v_kj, width=26).grid(row=1, column=1, sticky='w')
    ttk.Label(f2, text='留空=自动读 3D彩票数据.xlsx；也可 709 或 2026331:709').grid(
        row=1, column=2, columnspan=3, sticky='w')
    ttk.Button(f2, text='抓本期·评分·出榜', width=18,
               command=lambda: do_current()).grid(row=1, column=5, padx=3)

    f3 = ttk.LabelFrame(root, text='③ 往期批量（默认从 2026332=12月12日 起）')
    f3.pack(fill='x', **pad)
    ttk.Label(f3, text='起始期号：').grid(row=0, column=0, sticky='e', padx=3, pady=3)
    v_p1 = tk.StringVar(value=START_PERIOD)
    ttk.Entry(f3, textvariable=v_p1, width=12).grid(row=0, column=1, sticky='w')
    ttk.Label(f3, text='结束期号：').grid(row=0, column=2, sticky='e', padx=3)
    v_p2 = tk.StringVar(value=START_PERIOD)
    ttk.Entry(f3, textvariable=v_p2, width=12).grid(row=0, column=3, sticky='w')
    ttk.Label(f3, text='（tid 自动解析）').grid(row=0, column=4, sticky='w')
    ttk.Button(f3, text='抓取往期并出榜', width=18,
               command=lambda: do_history()).grid(row=0, column=5, padx=3)

    f4 = ttk.Frame(root)
    f4.pack(fill='x', **pad)
    ttk.Button(f4, text='生成积分榜(Excel)', width=18,
               command=lambda: do_board()).pack(side='left', padx=4)
    ttk.Button(f4, text='跟踪前四(20:00)', width=16,
               command=lambda: do_track()).pack(side='left', padx=4)
    ttk.Button(f4, text='打开输出目录', width=14,
               command=lambda: os.startfile(OUT_DIR)).pack(side='left', padx=4)
    ttk.Button(f4, text='清空日志', width=10,
               command=lambda: txt.delete('1.0', 'end')).pack(side='left', padx=4)
    ttk.Label(f4, text='输出目录：' + OUT_DIR, foreground='#666').pack(side='left', padx=8)

    txt = scrolledtext.ScrolledText(root, height=22, font=('Consolas', 10))
    txt.pack(fill='both', expand=True, padx=8, pady=5)

    def drain():
        try:
            while True:
                txt.insert('end', q.get_nowait() + '\n')
                txt.see('end')
        except queue.Empty:
            pass
        root.after(150, drain)

    def worker(fn):
        if state['busy']:
            messagebox.showinfo('提示', '正在运行，请稍候…')
            return
        state['busy'] = True

        def run():
            try:
                fn()
            except Exception as e:               # noqa: BLE001
                log('错误：%s' % e)
                log(traceback.format_exc())
            finally:
                state['busy'] = False
        threading.Thread(target=run, daemon=True).start()

    def do_test():
        def job():
            f = Fetcher(v_proxy.get())
            ok, msg = f.test()
            log(msg)
        worker(job)

    def do_current():
        def job():
            tid = tid_from_text(v_tid.get())
            if not tid:
                log('tid 或网址填写有误')
                return
            dl = parse_dt(v_deadline.get())
            if v_deadline.get().strip() and not dl:
                log('截止时间格式应为 2026-12-12 20:00')
                return
            per, detail, rank, span = run_period(
                tid, '', dl, v_kj.get().strip(), v_proxy.get(), log)
            v_period.set(per or '（未识别）')
            build_board(log=log)
        worker(job)

    def do_history():
        def job():
            a, b = v_p1.get().strip(), v_p2.get().strip()
            if not (a.isdigit() and b.isdigit()) or int(a) > int(b):
                log('期号范围填写有误')
                return
            run_history(a, b, v_proxy.get(), v_kj.get().strip(), log,
                        t_period_ip.get('1.0', 'end'))
        worker(job)

    def do_board():
        worker(lambda: build_board(log=log))

    def do_track():
        def job():
            track_top(None, tid_from_text(v_tid.get()) or None, v_proxy.get() or None,
                      log)
            build_board(log=log)
        worker(job)

    root.after(150, drain)
    log('准备就绪。统计口径：')
    log('  · 胆1 8 分 / 胆2 5 分 / 胆3 3 分；一人一期一次，重复取最后一次，20:00 截止')
    log('  · 起点 2026332 期（12月12日）；12月1-11日分数用你给的积分榜做基线')
    log('  · 开奖号自动读 %s' % KJ_XLSX)
    log('  · 抓往期必须填IP；“每期代理IP”可按期填不同IP')
    root.mainloop()


# ==================== 命令行 ====================
def main():
    argv = sys.argv[1:]
    if '--cli' not in argv:
        start_gui()
        return

    def opt(name, default=''):
        if name in argv:
            i = argv.index(name)
            if i + 1 < len(argv):
                return argv[i + 1]
        return default

    log = lambda m: print(m)
    try:
        if '--board' in argv:
            build_board(log=log)
            _restore_track(log)
            return
        if '--track' in argv:
            track_top(opt('--period') or None, opt('--tid') or None,
                      opt('--proxy') or None, log,
                      force_fetch=('--fetch' in argv))
            return
        ip_text = ''
        if '--ip-list' in argv:
            with io.open(opt('--ip-list'), 'r', encoding='utf-8-sig') as f:
                ip_text = f.read()
        if '--periods' in argv:
            i = argv.index('--periods')
            run_history(argv[i + 1], argv[i + 2], opt('--proxy'),
                        opt('--kaijiang'), log, ip_text)
        else:
            run_period(tid_from_text(opt('--tid', '13907885')), opt('--period'),
                       parse_dt(opt('--deadline')), opt('--kaijiang'),
                       opt('--proxy'), log)
            build_board(log=log)
    except Exception as e:                       # noqa: BLE001
        print('错误：%s' % e)
        sys.exit(1)


if __name__ == '__main__':
    main()
