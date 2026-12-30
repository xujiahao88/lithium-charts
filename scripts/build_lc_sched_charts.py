# -*- coding: utf-8 -*-
"""
build_lc_sched_charts.py — 下游排产（则言）→ lithium-charts 五个数据集

历史数据（2026-11-03 起）：**双源合并**，解决「排产 sheet 只有 2024-10 起」的历史缺口
  ① 则言排产.xlsx（不加密，openpyxl 读）
     · sheet《锂电排产-则言月初》——电池六家 / 正极 16 家 / 各环节备注，
       月度 **2024-01 ~ 2026-11**（原 readdata 只有 2024-10 起，2024 年只有 Q4 三个点）
     · sheet《锂盐-则言-（月）》——碳酸锂分企业（77 家）月度 **2023-01 起**
  ② readdata-N.xls（**加密，密码 yongfu**，msoffcrypto 解密 → xlrd）
     · sheet《排产》——2024-10 ~ 2026-11，用于：碳酸锂后三个月（则言锂盐表只到 2026-08）、
       前驱体/电解液/负极（则言里只有文字备注没有数）、电池全样本合计

合并规则
  · 电池 / 正极：2024-01~2024-09 用则言（readdata 无此段）；**2024-10 起 readdata 有值的
    全部月份覆盖则言**（2026-11-29 用户要求：以最新这份 readdata 为准，历史月含回溯修订，
    见 overlay_rd_latest；旧口径「仅最新月覆盖」已废）
  · 碳酸锂：2023-01~2024-09 取《锂盐》表，2024-10 起改用 readdata（两源在 2024-10 完全对齐，
    越往后越发散——2025-06 志存 4300 vs 1300，属不同复古版本，**只在 2024-10 这个接缝拼接**）
  · 前驱体 / 电解液 / 负极：仅 readdata（2024-10 起）

产出五个 dataset（各自一个 tab）
  · lc_sched      下游排产     —— 汇总表（电池六家 / 正极全样本 × 最近三月）+ 4 张季节性图
  · lc_sched_bat  电池分企业   —— 6 家，GWh
  · lc_sched_pos  正极分企业   —— 磷酸铁锂 11 家 + 三元 6 家
  · lc_sched_lc   碳酸锂分企业 —— 10 家 + 智利出口中国（进口参考），吨
  · lc_sched_co   其他材料     —— 前驱体 4 / 电解液 3 / 负极 2

口径要点（务必保留在 note 里）
  1. 电池「合计」行是全样本（2026-11 铁锂 246 / 三元 54 GWh），分企业只列 6 家
     （六家合计 175.3 GWh）——图片版式用的是**六家**，两者不可混比。
  2. 正极「合计」行是全样本（万吨，2026-11 铁锂 62.41 / 三元 9.83），分企业列示 11 家铁锂
     合计 43.75 万吨，差额为未列名企业。
  3. 环比一律按同一源表版本的相邻两月计算；历史月会被源表回溯修订。
  4. 碳酸锂分企业 2023-01~2024-09 来自《锂盐-则言-（月）》，2024-10 起来自 readdata；
     两源接缝在 2024-10 对齐（逐家一致，华友 3000 vs 3100 差 100 吨）。
  5. 前驱体/电解液/负极只有 2024-10 起，2024 曲线仍为 Q4 三点。

用法：
  python scripts/build_lc_sched_charts.py            # 落盘 data/lc_sched*.json + data.js + meta.json
  python scripts/build_lc_sched_charts.py --check    # 只打印结构与自检，不落盘
  python scripts/build_lc_sched_charts.py --zy X.xlsx --rd Y.xls --pwd yongfu
"""
import argparse
import datetime
import json
import os
import re
import tempfile
from decimal import Decimal, ROUND_HALF_UP

import msoffcrypto
import openpyxl
import xlrd

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data')
BASE = r'C:\Users\Administrator\Nutstore\1\我的坚果云\碳酸锂'
ZY_SRC = os.path.join(BASE, '则言排产.xlsx')
RD_SRC = os.path.join(BASE, 'readdata-10.xls')
PWD = 'yongfu'

M_START = (2023, 1)
M_END = (2026, 12)      # 「最新数据月」缺省值；main() 里按 readdata 实际月份动态覆盖
MONTHS = []


def _seq(a, b):
    out, (y, m) = [], a
    while (y, m) <= b:
        out.append((y, m))
        m += 1
        if m > 12:
            y, m = y + 1, 1
    return out


MONTHS = _seq(M_START, M_END)
YEARS = (2024, 2025, 2026, 2027)
# 配色（2026-12-29 用户定稿）：按「距最新年的位次」滚动——最新年永远红色（进行中、圆点标记），
# 依次 深蓝 → 浅蓝 → 灰；第 5 老及更老 = 黑色虚线（明年 2028 进来后 2024 自动变黑虚线）。
LATEST = 2027
RANK_COLOR = {1: '#FF0000', 2: '#1f4e8c', 3: '#00B0F0', 4: '#A5A5A5'}
OLD_COLOR, OLD_DASH = '#000000', 'dash'


def color_of(y):
    return RANK_COLOR.get(LATEST - y + 1, OLD_COLOR)


def dash_of(y):
    return OLD_DASH if (LATEST - y + 1) >= 5 else 'solid'


COLOR = {'%d' % y: color_of(y) for y in YEARS}
DASH_BY_YEAR = {'%d' % y: dash_of(y) for y in YEARS}
# 2027-01 起进入新周期：readdata-15 含 1 月排产计划，单点也必须带圆点标记才可见
# （2026-12-29 用户问「为什么季节图上 27 年的没显示」，根因即 YEARS 硬编码三年）
NUM_RE = re.compile(r'([\d.]+)\s*三元')
LFP_RE = re.compile(r'([\d.]+)\s*铁锂')

# 则言《锂电排产-则言月初》正极区：行 30~45，个别行 col3 名称为空（第 40 行 = BP（NCM））
POS_FALLBACK = ['D（LFP）', 'Y（LFP）', 'L（LFP）', 'W（LFP）', 'R（LFP）',
                'RB（NCM）', 'B（NCM）', 'D（NCM）', 'C（NCM）', 'RX（NCM）',
                'BP（NCM）', 'G（LFP）', 'YS（LFP）', '新增邦普（LFP）',
                '新增富临（LFP）', '新增协鑫（LFP）']

# 电池六家：源表只给字母代号，补中文名（C/B 两行源表已带全名）
BAT_NAME = {'C': '宁德时代', 'B': '比亚迪', 'E': '亿纬锂能', 'G': '国轩高科',
            'Z': '中创新航', 'R': '瑞浦兰钧'}

# readdata 碳酸锂代号 → 则言《锂盐》表企业名
LC_MAP = {
    'T（LC）': '天齐锂业',
    'G（LC）': '赣锋锂业',
    'Z（LC）': '志存锂业',
    'L（LC）': '蓝科（盐湖股份）',
    'Y（LC）': '永兴特钢',
    'S（LC）': '盛新锂能',
    'J（LC）': '九岭锂业',
    'H（LC）': '华友锂业',
    '天宜（不含奉新时代）（LC）': '天宜锂业',
    '中矿（LC）': '中矿资源',
}


# ---------------------------------------------------------------- 通用工具
def clean(v):
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return None if v != v else float(v)
    s = str(v).strip()
    if s in ('', '/', '-', '—', '#N/A', '#VALUE!', '#DIV/0!'):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def parse_pair(v):
    """「17三元+86.5铁锂」→ (三元, 铁锂)；缺项返回 None。"""
    s = str(v)
    a = NUM_RE.search(s)
    b = LFP_RE.search(s)
    return (float(a.group(1)) if a else None, float(b.group(1)) if b else None)


def txt(v):
    return re.sub(r'\s+', ' ', str(v)).strip() if v is not None else ''


def rnd(v, nd):
    """四舍五入（半进一，与 Excel 一致；内置 round 是银行家舍入，9.85→9.8 会错）。"""
    if v is None:
        return None
    d = Decimal(str(v)).quantize(Decimal('1' if not nd else '1.' + '0' * nd),
                                rounding=ROUND_HALF_UP)
    return int(d) if not nd else float(d)


def pct_mom(cur, prev):
    if cur is None or prev in (None, 0):
        return None
    return rnd((cur / prev - 1) * 100, 1)


def by_year(md, year):
    """{(y,m): v} → 该年 12 槽数组。"""
    out = [None] * 12
    for (y, m), v in md.items():
        if y == year:
            out[m - 1] = v
    return out


def ser(name, data, marker='none', width=1.5, dash=None):
    return {'name': name, 'color': COLOR[name], 'width': width,
            'dash': DASH_BY_YEAR.get(name, dash or 'solid'),
            'smooth': False, 'marker': marker, 'data': data}


def yrs_series(md, nd, marker_year=None, years=YEARS):
    my = marker_year or LATEST   # 最新年（进行中）带圆点标记
    return [ser('%d' % y, [rnd(v, nd) for v in by_year(md, y)],
                marker='circle' if y == my else 'none',
                width=2.5 if y == my else 1.5) for y in years]


def chart(key, title, group, series, nd, unit='', sub=None, tbl=None):
    c = {'key': key, 'title': title, 'type': 'line', 'axis': 0, 'group': group,
         'series': series, 'fmt': 'v', 'nd': nd}
    if tbl:
        c['table'] = tbl
    if sub:
        c['sub'] = sub
    return c


def _prev_m(m):
    """上一自然月：(2026,12)->(2026,11)；(2025,1)->(2024,12)。"""
    y, mm = m
    return (y, mm - 1) if mm > 1 else (y - 1, 12)


def _mlabel(m):
    return '%d-%02d' % (m[0], m[1])


def metric(cur, prev, nd):
    return {'labels': [_mlabel(M_END), _mlabel(_prev_m(M_END)), '环比%'],
            'kinds': ['val', 'val', 'pct'],
            'values': [rnd(cur, nd), rnd(prev, nd), pct_mom(cur, prev)]}


# ---------------------------------------------------------------- 源 ①：则言排产
def load_zy(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb['锂电排产-则言月初']
    mcols = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(2, c).value
        if isinstance(v, datetime.datetime):
            mcols[(v.year, v.month)] = c
    note_col = ws.max_column

    def cell(r, m):
        c = mcols.get(m)
        return ws.cell(r, c).value if c else None

    def note(r):
        return txt(ws.cell(r, note_col).value)

    bat, pos, tot, pos_tot = [], [], None, None
    pos_idx = 0
    for r in range(3, ws.max_row + 1):
        raw3 = ws.cell(r, 3).value
        lines = [txt(x) for x in str(raw3).split('\n') if txt(x)] if raw3 else []
        label = lines[-1] if lines else ''          # 「瑞浦兰钧\nR（GWH）」→ 取末行代号
        firm = txt(ws.cell(r, 2).value) or (lines[0] if len(lines) > 1 else '')
        if label in ('合计（GWH）',):
            tot = {'raw': {m: cell(r, m) for m in mcols}}
            continue
        if label in ('合计（万吨）',):
            pos_tot = {'raw': {m: cell(r, m) for m in mcols}, 'note': note(r)}
            continue
        if '（GWH）' in label.upper() and '合计' not in label:
            row = {'code': label, 'name': firm, 'note': note(r), 'tri': {}, 'lfp': {}}
            for m in mcols:
                a, b = parse_pair(cell(r, m))
                if a is not None:
                    row['tri'][m] = a
                if b is not None:
                    row['lfp'][m] = b
            bat.append(row)
            continue
        # 正极区：名称含（LFP）/（NCM）；第 40 行名称为空
        if ('（LFP）' in label) or ('（NCM）' in label) or (
                not label and 30 <= r <= 45):
            name = label or (POS_FALLBACK[pos_idx] if pos_idx < len(POS_FALLBACK) else '未命名')
            row = {'code': name, 'name': name, 'note': note(r), 'vals': {}}
            for m in mcols:
                v = clean(cell(r, m))
                if v is not None:
                    row['vals'][m] = v
            pos.append(row)
            pos_idx += 1
    return {'bat': bat, 'pos': pos, 'bat_total': tot, 'pos_total': pos_tot,
            'months': sorted(mcols)}


def load_ls(path):
    """则言《锂盐-则言-（月）》：碳酸锂分企业月度产量（吨），2023-01 起。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb['锂盐-则言-（月）']
    cols = {}
    for c in range(4, ws.max_column + 1):
        v = ws.cell(5, c).value
        if isinstance(v, (int, float)) and 30000 < v < 80000:
            d = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(v))
            cols[(d.year, d.month)] = c
    out = {}
    for r in range(6, ws.max_row + 1):
        n = txt(ws.cell(r, 2).value)
        if not n or n == '合计':
            continue
        out[n] = {m: clean(ws.cell(r, c).value) for m, c in cols.items()
                  if clean(ws.cell(r, c).value) is not None}
    return out, sorted(cols)


# ---------------------------------------------------------------- 源 ②：readdata（加密）
def open_rd(path, pwd):
    f = open(path, 'rb')
    of = msoffcrypto.OfficeFile(f)
    if not of.is_encrypted():
        f.close()
        return xlrd.open_workbook(path)
    of.load_key(password=pwd)
    tmp = tempfile.NamedTemporaryFile(suffix='.xls', delete=False)
    with open(tmp.name, 'wb') as g:
        of.decrypt(g)
    f.close()
    wb = xlrd.open_workbook(tmp.name)
    try:
        os.unlink(tmp.name)
    except Exception:
        pass
    return wb


def load_rd(path, pwd):
    wb = open_rd(path, pwd)
    sh = wb.sheet_by_name('排产')
    # ⭐ 2026-11-29：月份列改按**列头**解析。readdata-25 起历史月列头叫「N月产量」、
    #   最新月叫「N月排产计划」（且列数逐月 +1），不能再按下标硬算 26 个月——
    #   旧写法会把「12月排产计划」整列丢掉。首列固定 2024-10（源表无年份信息，跨年由月号回退推断）。
    months, y, prev = [], 2024, None
    for c in range(2, sh.ncols):
        mm = re.search(r'(\d{1,2})月', txt(sh.cell_value(1, c)))
        if not mm:
            continue
        m = int(mm.group(1))
        if not 1 <= m <= 12:
            continue
        if prev is not None and m <= prev:      # 12月→次年1月：月号回退即跨年
            y += 1
        months.append((y, m))
        prev = m
    if not months or months[0] != (2024, 10):
        print('[warn] 排产表首列月 = %s（预期 2024-10），请核对年份起点' % (months[0] if months else None,))

    def cell(r, i):
        return sh.cell_value(r, 2 + i)

    lc, mat, bat_total, pos_extra = [], [], None, []
    bat, pos, pos_total = [], [], None      # 2026-11-17：解析电池六家/正极/正极合计，供最新月覆盖
    for r in range(1, sh.nrows):
        label = txt(sh.cell_value(r, 1))
        note = txt(sh.cell_value(r, sh.ncols - 1))
        if '合计（GWH）' in label:
            bat_total = {'raw': {m: cell(r, i) for i, m in enumerate(months)}}
            continue
        if label in ('合计（万吨）',):       # 正极全样本合计（碳酸锂是「国内合计（万吨）」，不会命中）
            pos_total = {'raw': {m: cell(r, i) for i, m in enumerate(months)}}
            continue
        if '万华' in label:
            row = {'code': label, 'note': note, 'vals': {}}
            for i, m in enumerate(months):
                v = clean(cell(r, i))
                if v is not None:
                    row['vals'][m] = v
            pos_extra.append(row)
            continue
        if '（GWH）' in label and '合计' not in label:   # 电池六家「x三元+y铁锂」
            row = {'code': label, 'note': note, 'tri': {}, 'lfp': {}}
            for i, m in enumerate(months):
                a, b = parse_pair(cell(r, i))
                if a is not None:
                    row['tri'][m] = a
                if b is not None:
                    row['lfp'][m] = b
            bat.append(row)
            continue
        if ('（LFP）' in label) or ('（NCM）' in label):  # 正极（全角括号；前驱体「(NCM)」半角不会撞）
            row = {'code': label, 'note': note, 'vals': {}}
            for i, m in enumerate(months):
                v = clean(cell(r, i))
                if v is not None:
                    row['vals'][m] = v
            pos.append(row)
            continue
        if ('（LC）' in label) or ('智利' in label):
            row = {'code': label, 'note': note, 'vals': {}}
            for i, m in enumerate(months):
                v = clean(cell(r, i))
                if v is not None:
                    row['vals'][m] = v
            lc.append(row)
            continue
        if ('（FP）' in label or '（NCM)' in label or label in ('T', 'X', 'D（6F）', 'P', 'B')):
            row = {'code': label, 'note': note, 'vals': {}}
            for i, m in enumerate(months):
                v = clean(cell(r, i))
                if v is not None:
                    row['vals'][m] = v
            mat.append(row)
    # 归属分组：前驱体 4 行 → 电解液 3 行 → 负极 2 行（源表顺序）
    order = ['前驱体', '前驱体', '前驱体', '前驱体', '电解液', '电解液', '电解液', '负极', '负极']
    for i, row in enumerate(mat):
        row['seg'] = order[i] if i < len(order) else '其他'
    return {'lc': lc, 'mat': mat, 'bat_total': bat_total, 'pos_total': pos_total,
            'pos_extra': pos_extra, 'bat': bat, 'pos': pos, 'months': months}


def _code_tail(c):
    """代号尾段键：'瑞浦兰钧 R（GWH）' -> 'R（GWH）'。
    两份源的代号前缀不一致（2026-11-29 实测：则言=R（GWH），readdata=瑞浦兰钧 R（GWH）），
    精确匹配整行 MISS——瑞浦 12 月铁锂 9.0 因此丢过，六家合计少 9。"""
    return c.replace('\n', ' ').split()[-1]


def overlay_rd_latest(zy, rd):
    """2026-11-29 起用户要求：readdata（月初排产）为真源，readdata **有值的全部月份**
    （2024-10 起）电池六家/正极逐企业/正极全样本合计**覆盖**则言同月值——
    历史月也以最新这份 readdata 为准（含发布方回溯修订）；
    2024-09 及以前 readdata 无数据，仍整段用则言。
    匹配：先精确 code，再 _code_tail 尾段兜底，未命中打印 warn。"""
    months = rd['months']
    n = 0
    rb = {}
    for r in rd.get('bat') or []:
        rb[r['code']] = r
        rb.setdefault(_code_tail(r['code']), r)
    for row in zy['bat']:
        hit = rb.get(row['code']) or rb.get(_code_tail(row['code']))
        if not hit:
            print('[overlay][warn] 电池行未命中 readdata 代号:', row['code'])
            continue
        for f in ('tri', 'lfp'):
            for lm in months:
                v = hit[f].get(lm)
                if v is not None and row[f].get(lm) != v:
                    print('[overlay] 电池 %s %s %s: %s -> %s'
                          % (row['code'], f, lm, row[f].get(lm), v))
                    row[f][lm] = v
                    n += 1
    rp = {}
    for r in (rd.get('pos') or []) + (rd.get('pos_extra') or []):
        rp[r['code']] = r
        rp.setdefault(_code_tail(r['code']), r)
    for row in zy['pos'] + zy.get('pos_extra', []):
        hit = rp.get(row['code']) or rp.get(_code_tail(row['code']))
        if not hit:
            print('[overlay][warn] 正极行未命中 readdata 代号:', row['code'])
            continue
        for lm in months:
            v = hit['vals'].get(lm)
            if v is not None and row['vals'].get(lm) != v:
                print('[overlay] 正极 %s %s: %s -> %s'
                      % (row['code'], lm, row['vals'].get(lm), v))
                row['vals'][lm] = v
                n += 1
    if rd.get('pos_total'):
        for lm in months:
            if not rd['pos_total']['raw'].get(lm):
                continue
            old, new = zy['pos_total']['raw'].get(lm), rd['pos_total']['raw'][lm]
            if txt(old) != txt(new):
                print('[overlay] 正极全样本合计 %s: %s -> %s' % (lm, txt(old), txt(new)))
                zy['pos_total']['raw'][lm] = new
                n += 1
    print('[overlay] readdata 全量覆盖 %s~%s 完成，共 %d 处' % (months[0], months[-1], n))


# ---------------------------------------------------------------- 合并
def merge_lc(zy, ls, rd):
    """碳酸锂：2023-01~2024-09 取则言锂盐表，2024-10 起取 readdata。"""
    ls_map, ls_months = ls
    seam = (2024, 10)
    out = []
    for row in rd['lc']:
        code = row['code']
        if code.startswith('S（智利出口中国）'):
            out.append({'code': code, 'name': '智利出口中国', 'note': row['note'],
                        'vals': dict(row['vals']), 'seg': '进口参考'})
            continue
        zname = LC_MAP.get(code)
        md = {}
        if zname and zname in ls_map:
            md.update({m: v for m, v in ls_map[zname].items() if m < seam})
        md.update(row['vals'])          # 2024-10 起以 readdata 为准
        out.append({'code': code, 'name': zname or code, 'note': row['note'],
                    'vals': md, 'seg': '国内'})
    return out


def six_sum(bat, field):
    md = {}
    for m in MONTHS:
        tot, hit = 0.0, False
        for row in bat:
            v = row[field].get(m)
            if v is not None:
                tot += v
                hit = True
        if hit:
            md[m] = tot
    return md


# ---------------------------------------------------------------- DS1 汇总
def build_sched(zy, rd):
    six_tri = six_sum(zy['bat'], 'tri')
    six_lfp = six_sum(zy['bat'], 'lfp')
    p_tri, p_lfp = {}, {}
    for m, v in zy['pos_total']['raw'].items():
        a, b = parse_pair(v)
        if a is not None:
            p_tri[m] = a
        if b is not None:
            p_lfp[m] = b

    # ⭐ 汇总表滚动到「最近三月」（含 readdata 最新排产月），增速基期为其前一月；
    #   月份集合取电池六家与正极全样本并集（overlay 后含 (2026,12)），未来 12 月无值时自动回落
    ms_all = sorted(set(six_lfp) | set(p_lfp))
    c8, c9, c10, c11 = ms_all[-4], ms_all[-3], ms_all[-2], ms_all[-1]

    def _clab(m):
        return '%d/%d/1' % (m[0], m[1])

    cols = []
    for m, grp in [(c9, '电池 六家（GWh）'), (c10, '电池 六家（GWh）'), (c11, '电池 六家（GWh）'),
                   (c9, '正极 全样本（万吨）'), (c10, '正极 全样本（万吨）'), (c11, '正极 全样本（万吨）')]:
        cols.append({'key': 'c%d' % len(cols), 'label': _clab(m), 'group': grp})

    summary = {
        'columns': cols,
        'rows': {
            '三元合计': [rnd(six_tri.get(c9), 1), rnd(six_tri.get(c10), 1), rnd(six_tri.get(c11), 1),
                     rnd(p_tri.get(c9), 1), rnd(p_tri.get(c10), 1), rnd(p_tri.get(c11), 1)],
            '铁锂合计': [rnd(six_lfp.get(c9), 1), rnd(six_lfp.get(c10), 1), rnd(six_lfp.get(c11), 1),
                     rnd(p_lfp.get(c9), 1), rnd(p_lfp.get(c10), 1), rnd(p_lfp.get(c11), 1)],
            '铁锂增速%': [pct_mom(six_lfp.get(c9), six_lfp.get(c8)),
                      pct_mom(six_lfp.get(c10), six_lfp.get(c9)),
                      pct_mom(six_lfp.get(c11), six_lfp.get(c10)),
                      pct_mom(p_lfp.get(c9), p_lfp.get(c8)),
                      pct_mom(p_lfp.get(c10), p_lfp.get(c9)),
                      pct_mom(p_lfp.get(c11), p_lfp.get(c10))],
            '三元增速%': [pct_mom(six_tri.get(c9), six_tri.get(c8)),
                      pct_mom(six_tri.get(c10), six_tri.get(c9)),
                      pct_mom(six_tri.get(c11), six_tri.get(c10)),
                      pct_mom(p_tri.get(c9), p_tri.get(c8)),
                      pct_mom(p_tri.get(c10), p_tri.get(c9)),
                      pct_mom(p_tri.get(c11), p_tri.get(c10))],
        },
        'rowOrder': ['三元合计', '铁锂合计', '铁锂增速%', '三元增速%'],
        'rowMeta': {'铁锂增速%': {'signed': True, 'suffix': '%'},
                    '三元增速%': {'signed': True, 'suffix': '%'}},
        'currentWeek': _clab(c11), 'previousWeek': _clab(c10),
        'unit': 'GWh / 万吨', 'nd': 1,
    }

    charts = [
        chart('sched-bat-tri', '头部六家三元电池排产（GWh）', '电池 六家（GWh·月）',
              yrs_series(six_tri, 2), 2, 'GWh',
              tbl=metric(six_tri.get(c11), six_tri.get(c10), 2)),
        chart('sched-bat-lfp', '头部六家铁锂电池排产（GWh）', '电池 六家（GWh·月）',
              yrs_series(six_lfp, 1), 1, 'GWh',
              tbl=metric(six_lfp.get(c11), six_lfp.get(c10), 1)),
        chart('sched-pos-tri', '三元正极材料排产（万吨）', '正极 全样本（万吨·月）',
              yrs_series(p_tri, 2), 2, '万吨',
              tbl=metric(p_tri.get(c11), p_tri.get(c10), 2)),
        chart('sched-pos-lfp', '磷酸铁锂正极材料排产（万吨）', '正极 全样本（万吨·月）',
              yrs_series(p_lfp, 2), 2, '万吨',
              tbl=metric(p_lfp.get(c11), p_lfp.get(c10), 2)),
    ]

    all_lfp = None
    if rd.get('bat_total'):
        all_lfp = parse_pair(rd['bat_total']['raw'].get(M_END))[1]

    note = '｜'.join([
        '口径：则言排产（%s 月初口径，上下游综合评估的预测值），历史回溯至 2024-01' % _mlabel(M_END),
        '2024-10 起全部月份以最新 readdata 为准（2026-11-29 起，含回溯修订）；2024-09 及以前为则言',
        '电池按「头部六家」（C/B/E/G/Z/瑞浦兰钧）加总，与源表「合计」行（全样本，%s 铁锂 %s GWh）'
        '口径不同——图与表统一用六家，勿与全样本互换' % (_mlabel(M_END), rnd(all_lfp, 0) if all_lfp else '246'),
        '正极取源表「合计」行（全样本万吨），而分企业仅列 11 家铁锂（%s 合计 43.75 万吨），'
        '差额为未列名企业' % _mlabel(M_END),
        '增速 = 环比（同一源表版本相邻两月），历史月会被源表回溯修订',
        '⚠ 2024 年起为完整 12 个月，季节形状可与 2025/2026 直接对比（此前版本 2024 只有 Q4 三点）',
    ])
    return {
        'id': 'lc_sched', 'name': '下游排产',
        'axes': [[str(i + 1) for i in range(12)]],
        'asOf': '%d-%02d-01' % M_END,
        'charts': charts, 'summary': summary, 'note': note,
        'unit': 'GWh / 万吨',
    }


# ---------------------------------------------------------------- DS2 电池分企业
def build_bat(zy):
    charts = []
    for i, row in enumerate(zy['bat']):
        code = row['code'].replace('（GWH）', '').replace('（GWh）', '').strip()
        firm = row['name'] or BAT_NAME.get(code, '')
        vals = {m: (row['tri'].get(m) or 0) + (row['lfp'].get(m) or 0)
                for m in set(row['tri']) | set(row['lfp'])}
        cur, prev = vals.get(M_END), vals.get(_prev_m(M_END))
        sub = row['note'] or None
        if sub and len(sub) > 90:
            sub = sub[:88] + '…'
        t, l = row['tri'].get(M_END), row['lfp'].get(M_END)
        if t is not None and l is not None:
            sub = '%s（%d月：三元 %.2f + 铁锂 %.2f GWh）' % (
                (sub + '｜') if sub else '', M_END[1], t, l)
        charts.append(chart(
            'bat-%d' % i, '%s（%s）' % (firm, code), '电池分企业（GWh·月）',
            yrs_series(vals, 2), 2, 'GWh', sub=sub, tbl=metric(cur, prev, 2)))

    six_now = sum((r['tri'].get(M_END) or 0) + (r['lfp'].get(M_END) or 0) for r in zy['bat'])
    note = '｜'.join([
        '口径：则言排产《锂电排产-则言月初》电池分企业，2024-01 ~ %s（预测值）' % _mlabel(M_END),
        '纵轴为该企业「三元 + 铁锂」合计（GWh）；卡片副标题为源表「备注」原话 + %d 月拆分' % M_END[1],
        '六家合计 %s = %.1f GWh，而源表「合计」行（全样本）更大，差额为未列名企业' % (_mlabel(M_END), six_now),
        '企业代码：C=宁德时代、B=比亚迪、E=亿纬锂能、G=国轩高科、Z=中创新航、R=瑞浦兰钧',
    ])
    return {'id': 'lc_sched_bat', 'name': '电池分企业',
            'axes': [[str(i + 1) for i in range(12)]], 'asOf': '%d-%02d-01' % M_END,
            'charts': charts, 'note': note, 'unit': 'GWh'}


# ---------------------------------------------------------------- DS3 正极分企业
def pos_group(name):
    return '正极·三元（吨·月）' if 'NCM' in name.upper() else '正极·磷酸铁锂（吨·月）'


def build_pos(zy, rd):
    rows = [dict(r) for r in zy['pos']]
    # 则言月初表未列「新增万华」，用 readdata 补（2025-01 起）
    for r in rd.get('pos_extra', []):
        rows.append({'code': '新增万华（LFP）', 'name': '新增万华',
                     'note': (r['note'] + '｜则言月初表未列示，2025-01 起') if r['note']
                             else '则言月初表未列示，2025-01 起',
                     'vals': dict(r['vals'])})
    charts = []
    for i, row in enumerate(rows):
        name = row['code']
        vals = row['vals']
        cur, prev = vals.get(M_END), vals.get(_prev_m(M_END))
        sub = row['note'] or None
        if sub and len(sub) > 90:
            sub = sub[:88] + '…'
        charts.append(chart(
            'pos-%d' % i, name.replace('（LFP）', '（磷酸铁锂）').replace('（NCM）', '（三元）'),
            pos_group(name), yrs_series(vals, 0), 0, '吨',
            sub=sub, tbl=metric(cur, prev, 0)))

    lm = M_END
    lfp_listed = sum(r['vals'].get(lm, 0) for r in rows if '（LFP）' in r['code'])
    full_lfp = None
    if rd.get('pos_total') and rd['pos_total']['raw'].get(lm):
        full_lfp = parse_pair(rd['pos_total']['raw'][lm])[1]      # [1]=铁锂
    elif zy['pos_total'] and zy['pos_total']['raw'].get(lm):
        full_lfp = parse_pair(zy['pos_total']['raw'][lm])[1]
    fl = next((r for r in rows if '富临' in r['code']), None)
    fl_note = ('「新增富临」%d 月已报排产（%.1f 万吨）'
               % (M_END[1], fl['vals'][lm] / 10000) if fl and fl['vals'].get(lm) else
               '「新增富临」%d 月源表备注「未回复」、当月留空，图上是断点不是 0' % M_END[1])
    note = '｜'.join([
        '口径：则言排产《锂电排产-则言月初》正极分企业，2024-01 ~ %s（预测值，吨）' % _mlabel(M_END),
        '2024-10 起全部月份以最新 readdata 为准（2026-11-29 起，含回溯修订与补报）',
        '磷酸铁锂 11 家 + 三元 6 家；企业代号为源表自用字母，卡片副标题为源表「备注」原话',
        '列示 11 家铁锂 %s 合计 %.2f 万吨，源表「合计」行（全样本）为 %.2f 万吨——'
        '差额为未列名企业，勿把列示合计当全行业' % (_mlabel(M_END), lfp_listed / 10000, full_lfp or 0),
        fl_note,
    ])
    return {'id': 'lc_sched_pos', 'name': '正极分企业',
            'axes': [[str(i + 1) for i in range(12)]], 'asOf': '%d-%02d-01' % M_END,
            'charts': charts, 'note': note, 'unit': '吨'}


# ---------------------------------------------------------------- DS4 碳酸锂分企业
def build_lc(rows, rd):
    # 国内企业在前，「智利出口中国」放最后（性质是进口节奏参考）
    rows = [r for r in rows if r['seg'] != '进口参考'] + \
           [r for r in rows if r['seg'] == '进口参考']
    charts = []
    for i, row in enumerate(rows):
        vals = row['vals']
        cur, prev = vals.get(M_END), vals.get(_prev_m(M_END))
        grp = '碳酸锂·进口参考（吨·月）' if row['seg'] == '进口参考' else '碳酸锂分企业（吨·月）'
        sub = row['note'] or None
        if sub and len(sub) > 90:
            sub = sub[:88] + '…'
        charts.append(chart(
            'lc-%d' % i, '%s  %s' % (row['name'], row['code'].replace('（LC）', ''))
            if row['seg'] != '进口参考' else '智利出口中国（吨）',
            grp, yrs_series(vals, 0), 0, '吨', sub=sub, tbl=metric(cur, prev, 0)))

    note = '｜'.join([
        '口径：碳酸锂分企业月度排产（吨）——2023-01~2024-09 取则言《锂盐-则言-（月）》，'
        '2024-10 起取 readdata 排产表；两源在 2024-10 接缝处逐家对齐（华友差 100 吨）',
        'Z = 志存（含西海/原新疆志存），Y = 永兴特钢，H = 华友，S = 盛新，J = 九岭，L = 蓝科，'
        'T = 天齐，G = 赣锋，另有天宜（不含奉新时代）、中矿',
        '「智利出口中国」为智利发往中国的锂盐量，非国内产量，只作进口节奏参考，量级不可直接比',
        '列示 10 家不等于全国：源表「国内合计」%s 明显大于列示企业合计，差额为未列名产能' % _mlabel(M_END),
    ])
    return {'id': 'lc_sched_lc', 'name': '碳酸锂分企业',
            'axes': [[str(i + 1) for i in range(12)]], 'asOf': '%d-%02d-01' % M_END,
            'charts': charts, 'note': note, 'unit': '吨'}


# ---------------------------------------------------------------- DS5 其他材料
def build_mat(rd):
    charts = []
    for i, row in enumerate(rd['mat']):
        vals = row['vals']
        cur, prev = vals.get(M_END), vals.get(_prev_m(M_END))
        sub = row['note'] or None
        if sub and len(sub) > 90:
            sub = sub[:88] + '…'
        charts.append(chart(
            'mat-%d' % i, '%s（%s）' % (row['code'], row['seg']),
            '%s（吨·月）' % row['seg'], yrs_series(vals, 0), 0, '吨',
            sub=sub, tbl=metric(cur, prev, 0)))

    note = '｜'.join([
        '口径：readdata 排产表 前驱体 / 电解液 / 负极，2024-10 ~ %s（预测值，吨）' % _mlabel(M_END),
        '则言《锂电排产-则言月初》这三块只有文字备注、没有数值，故历史只能到 2024-10，'
        '2024 曲线仍为 Q4 三点，不可用于季节形状比较',
        '企业代号沿用源表：前驱体 T/H/Z/B，电解液 T/X/D（6F），负极 P/B',
    ])
    return {'id': 'lc_sched_co', 'name': '其他材料',
            'axes': [[str(i + 1) for i in range(12)]], 'asOf': '%d-%02d-01' % M_END,
            'charts': charts, 'note': note, 'unit': '吨'}


# ---------------------------------------------------------------- 落盘
SCHED_IDS = ['lc_sched', 'lc_sched_bat', 'lc_sched_pos', 'lc_sched_lc', 'lc_sched_co']


def write_all(ds_list):
    meta_path = os.path.join(DATA, 'meta.json')
    order = []
    if os.path.exists(meta_path):
        try:
            with open(meta_path, encoding='utf-8') as f:
                order = [d['id'] for d in json.load(f).get('datasets', [])]
        except Exception:
            pass
    pos = order.index('lc_sched') if 'lc_sched' in order else len(order)
    order = [x for x in order if x not in SCHED_IDS]
    order[pos:pos] = SCHED_IDS

    all_ds = []
    for did in order:
        hit = next((d for d in ds_list if d['id'] == did), None)
        if hit:
            all_ds.append(hit)
        else:
            p = os.path.join(DATA, did + '.json')
            if os.path.exists(p):
                with open(p, encoding='utf-8') as f:
                    all_ds.append(json.load(f))
            else:
                print('[warn] 缺少 %s.json，跳过' % did)

    stamp = datetime.datetime.now().isoformat(timespec='seconds')
    for d in ds_list:
        dd = {k: v for k, v in d.items() if not k.startswith('_')}
        p = os.path.join(DATA, dd['id'] + '.json')
        with open(p, 'w', encoding='utf-8') as f:
            json.dump(dd, f, ensure_ascii=False, separators=(',', ':'))
        print('[ok] 写 %s.json (%.0f KB) charts=%d asOf=%s'
              % (dd['id'], os.path.getsize(p) / 1024, len(dd['charts']), dd['asOf']))

    clean_all = [{k: v for k, v in d.items() if not k.startswith('_')} for d in all_ds]
    with open(os.path.join(DATA, 'data.js'), 'w', encoding='utf-8') as f:
        f.write('// 自动生成，勿手改。build_lc_sched_charts.py @ ' + stamp + '\n')
        f.write('window.CHART_DATA = ')
        json.dump({'updated': stamp, 'datasets': clean_all}, f,
                  ensure_ascii=False, separators=(',', ':'))
        f.write(';\n')
    print('[ok] 写 data.js (datasets=%d)' % len(clean_all))

    meta = {'updated': stamp,
            'datasets': [{'id': d['id'], 'name': d['name'],
                          'charts': len(d['charts']), 'asOf': d['asOf']}
                         for d in clean_all]}
    with open(meta_path, 'w', encoding='utf-8') as f:
        json.dump(meta, f, ensure_ascii=False, indent=1)
    print('[ok] 写 meta.json datasets=%d' % len(meta['datasets']))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--check', action='store_true')
    ap.add_argument('--zy', default=ZY_SRC)
    ap.add_argument('--rd', default=RD_SRC)
    ap.add_argument('--pwd', default=PWD)
    args = ap.parse_args()

    zy = load_zy(args.zy)
    ls = load_ls(args.zy)
    rd = load_rd(args.rd, args.pwd)
    overlay_rd_latest(zy, rd)
    # ⭐ 最新数据月以 readdata 实际为准（2026-11-29 起 readdata-25 已含「12月排产计划」列），
    #   下游 build_* 的 M_END / _prev_m(M_END) 全部自动滚动，不再硬编码 11 月。
    globals()['M_END'] = rd['months'][-1]
    globals()['MONTHS'] = _seq(M_START, M_END)
    print('[M_END] 最新数据月 = %s' % (M_END,))

    print('则言月初：电池 %d 家 / 正极 %d 家 / 月份 %s~%s'
          % (len(zy['bat']), len(zy['pos']), zy['months'][0], zy['months'][-1]))
    print('则言锂盐：%d 家 / 月份 %s~%s' % (len(ls[0]), ls[1][0], ls[1][-1]))
    print('readdata：碳酸锂 %d 行 / 材料 %d 行 / 月份 %s~%s'
          % (len(rd['lc']), len(rd['mat']), rd['months'][0], rd['months'][-1]))

    # ⭐ 2026-12-29 用户约定：企业没给的月按上月「持平」算，不再留断点。
    #    仅向后填充（首个有值月之前不补）；合计（six_sum/pos_total/汇总表）随之自然含持平值。
    #    ⚠️ 若某企业真停产为 0，必须手工写 0 而不是留空（持平规则无法区分「没给」与「停成 0」）。
    def carry_flat(vals):
        out = dict(vals)
        last = None
        for m in MONTHS:
            v = out.get(m)
            if v is not None:
                last = v
            elif last is not None:
                out[m] = last
        return out

    def carry_rows(rows, keys=('vals',)):
        for r in rows or []:
            for k in keys:
                if isinstance(r.get(k), dict):
                    r[k] = carry_flat(r[k])

    for r in zy['bat']:
        r['tri'] = carry_flat(r['tri'])
        r['lfp'] = carry_flat(r['lfp'])
    carry_rows(zy['pos'])
    if isinstance(zy.get('pos_total'), dict) and 'raw' in zy['pos_total']:
        zy['pos_total']['raw'] = carry_flat(zy['pos_total']['raw'])
    for r in rd.get('lc', []):
        r['vals'] = carry_flat(r['vals'])
    for r in rd.get('mat', []):
        r['vals'] = carry_flat(r['vals'])
    for r in rd.get('bat', []):
        r['tri'] = carry_flat(r['tri'])
        r['lfp'] = carry_flat(r['lfp'])
    for r in rd.get('pos', []):
        r['vals'] = carry_flat(r['vals'])

    lc_rows = merge_lc(zy, ls, rd)
    for r in lc_rows:
        r['vals'] = carry_flat(r['vals'])

    ds = [build_sched(zy, rd), build_bat(zy), build_pos(zy, rd),
          build_lc(lc_rows, rd), build_mat(rd)]
    for d in ds:
        yrs = {s['name']: sum(1 for v in s['data'] if v is not None)
               for s in d['charts'][0]['series']}
        print('  %-14s %-12s 图 %2d | 首图各年非空 %s'
              % (d['id'], d['name'], len(d['charts']), yrs))
    if ds[0].get('summary'):
        for k in ds[0]['summary']['rowOrder']:
            print('   %-8s %s' % (k, ds[0]['summary']['rows'][k]))

    # 自检：碳酸锂 2023 覆盖、正极 2024 覆盖
    lc0 = ds[3]['charts'][0]['series']
    print('   [自检] 碳酸锂首图年覆盖：',
          {s['name']: sum(1 for v in s['data'] if v is not None) for s in lc0})
    pos0 = ds[2]['charts'][0]['series']
    print('   [自检] 正极首图年覆盖：',
          {s['name']: sum(1 for v in s['data'] if v is not None) for s in pos0})

    if args.check:
        for d in ds:
            for c in d['charts']:
                print('     [%s] %s | %s' % (c['group'], c['title'], c.get('sub') or ''))
        return
    write_all(ds)


if __name__ == '__main__':
    main()
