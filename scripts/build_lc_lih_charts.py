# -*- coding: utf-8 -*-
"""把《氢氧化锂.xlsx》做成锂站 5 个 tab。

tab:
  lc_lih_price      氢氧化锂价格
  lc_lih_capacity   氢氧化锂产能
  lc_lih_output     氢氧化锂产量
  lc_lih_inventory  氢氧化锂库存
  lc_lih_cost       氢氧化锂成本利润

约定与 build_lc_mine_charts.py 一致：
  - 周轴 52 槽（ISO 周 → 基准年同周周四，53 周退到第 52 周）
  - 月轴 12 槽（'1'..'12'）
  - 每张图都带 table，前端才会渲染「⤓ 下载图片」按钮
"""
import os
import io
import sys
import json
import argparse
import bisect
import datetime

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, 'data')
SRC = r'C:\Users\Administrator\Nutstore\1\我的坚果云\碳酸锂\氢氧化锂.xlsx'
BASE_YEAR = 2026
# 2026-11-22 用户要求「做近五年就行」：周轴/月度产量由 6 年收为 5 年（2022–2026）。
# 产能月度、库存月度源表本身从 2023 才起步，保持原样（不超过五年）。
WEEK_YEARS = [2022, 2023, 2024, 2025, 2026]
MONTH_YEARS = [2023, 2024, 2025, 2026]
PROD_MONTH_YEARS = [2022, 2023, 2024, 2025, 2026]
# 现货等锂量价差系数：1.136（单耗）× 96%（折算折扣）= 1.09056。
# 2026-12-03 用户要求：盘面等锂量价差"不用乘 0.96"，即盘面用纯 1.136；
# 现货价差图仍沿用 LIH_COEF（×96%）。两者口径不同，勿混用。
LIH_COEF = 1.136 * 0.96   # = 1.09056，现货价差专用
LIH_COEF_FUT = 1.136      # 盘面等锂量价差专用（不乘 0.96）
# 2026-12-02 用户要求：比价页(lc_lih_ratio)只保留 2024/2025/2026 三年。
# 注意：这是比价页专属窗口，不要动全局 WEEK_YEARS（价格/产能/产量/库存页仍用近五年）。
RATIO_YEARS = [2024, 2025, 2026]
# 2026-12-02 用户要求：比价页加「盘面内外价差」= 广期所 LH − CME LTH 折算人民币。
# CME LTH 结算快照存 data/cme_lth_settle.json（官网反爬，目前仅 11-30 一个交易日）。
CME_JSON = os.path.join(DATA, 'cme_lth_settle.json')


# ---------------------------------------------------------------- 基础工具
def to_date(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if isinstance(v, str):
        s = v.strip()[:10]
        for fmt in ('%Y-%m-%d', '%Y/%m/%d'):
            try:
                return datetime.datetime.strptime(s, fmt).date()
            except ValueError:
                continue
    return None


def num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        f = float(v)
        return f if f == f and abs(f) != float('inf') else None
    return None


def rnd(v, nd):
    if v is None:
        return None
    return int(round(v)) if nd == 0 else round(v, nd)


def iso_key(d):
    iy, iw, _ = d.isocalendar()
    return (iy, iw)


def iso_slot(d):
    iy, iw, _ = d.isocalendar()
    try:
        # BASE_YEAR 可能有 53 个 ISO 周（如 2026），此时 fromisocalendar 不抛异常，
        # 但 WEEK_AXIS 只有 52 槽 → 按设计把第 53 周退到第 52 周，避免 WEEK_POS KeyError。
        return datetime.date.fromisocalendar(BASE_YEAR, min(iw, 52), 4)
    except ValueError:
        return datetime.date.fromisocalendar(BASE_YEAR, 52, 4)


def series_style(i, n):
    latest, prev = (i == n - 1), (i == n - 2)
    if latest:
        color = '#FF0000'
    elif prev:
        color = '#0070C0'
    elif i == n - 3:
        color = '#A5A5A5'
    else:
        color = '#9DC3E6'
    return {'color': color, 'width': 1.6,
            'dash': 'solid' if i >= n - 3 else 'dash',
            'marker': 'circle' if latest else 'none'}


def read_series(ws, date_col, val_col, min_year=2021):
    """读 (日期列, 数值列) → {date: value}；重复日期取最后一条。"""
    di = ord(date_col) - 65
    vi = ord(val_col) - 65
    out = {}
    for r in ws.iter_rows(min_row=5, values_only=True):
        d = to_date(r[di]) if di < len(r) else None
        if d is None or d.year < min_year:
            continue
        v = num(r[vi]) if vi < len(r) else None
        if v is None:
            continue
        out[d] = v          # 源表按日期倒序，后写覆盖 = 取较早行？ 需按日期排序后取最后
    # 按日期升序重建，重复日期取「行号更大 = 日期更晚」的一条
    # 上面倒序覆盖会让较早行胜出，修正：重新按 (date, rowidx) 处理
    return out


def read_series_ordered(ws, date_col, val_col, min_year=2021):
    """源表日期倒序；逐行覆盖后，最后写入的是最早行。改为显式保留最晚日期那条。"""
    di = ord(date_col) - 65
    vi = ord(val_col) - 65
    tmp = {}
    for idx, r in enumerate(ws.iter_rows(min_row=5, values_only=True)):
        d = to_date(r[di]) if di < len(r) else None
        if d is None or d.year < min_year:
            continue
        v = num(r[vi]) if vi < len(r) else None
        if v is None:
            continue
        tmp.setdefault(d, []).append((idx, v))
    out = {}
    for d, lst in tmp.items():
        # 同一天取行号最大（源表越靠上行日期越晚）
        out[d] = min(lst)[1]
    return out


def prev_obs(vals, last):
    cand = [d for d in vals if d < last]
    return max(cand) if cand else None


def yoy_date(vals, last, period):
    if period == 'week':
        iy, iw = iso_key(last)
        cand = [d for d in vals if iso_key(d) == (iy - 1, iw)]
    elif period == 'month':
        cand = [d for d in vals if d.year == last.year - 1 and d.month == last.month]
    elif period == 'day':
        # 去年同月日（±5 天内取最近交易日，避开周末/春节错位）
        try:
            target = last.replace(year=last.year - 1)
        except ValueError:
            target = last.replace(year=last.year - 1, day=28)
        cand = [d for d in vals if d.year == last.year - 1
                and abs((d - target).days) <= 5]
        if cand:
            return min(cand, key=lambda d: abs((d - target).days))
        return None
    else:
        cand = []
    return max(cand) if cand else None


def card_table(vals, nd, period='week', with_yoy=True):
    if not vals:
        return None
    last = max(vals)
    p = prev_obs(vals, last)
    cur = vals.get(last)
    if cur is None:
        return None
    prv = vals.get(p) if p else None
    labels = ['本期', '上期', '环比']
    kinds = ['val', 'val', 'delta']
    values = [rnd(cur, nd), rnd(prv, nd), rnd(cur - prv, nd)]
    if with_yoy and period in ('week', 'month', 'day'):
        y = yoy_date(vals, last, period)
        yv = vals.get(y) if y else None
        labels.append('同比')
        kinds.append('delta')
        values.append(rnd(cur - yv, nd) if yv is not None else None)
    return {'labels': labels, 'kinds': kinds, 'values': values}


# ---------------------------------------------------------------- 轴/图构造
WEEK_AXIS = [datetime.date.fromisocalendar(BASE_YEAR, w, 4) for w in range(1, 53)]
WEEK_LABEL = [d.strftime('%m-%d') for d in WEEK_AXIS]
WEEK_POS = {d: i for i, d in enumerate(WEEK_AXIS)}
WEEK_FIRST = [d.strftime('%m-%d') for d in WEEK_AXIS if d.month not in
              [] ]  # 占位，下面覆盖
_seen = set()
WEEK_FIRST = []
for d in WEEK_AXIS:
    if d.month not in _seen:
        _seen.add(d.month)
        WEEK_FIRST.append(d.strftime('%m-%d'))

MONTH_AXIS = [str(i) for i in range(1, 13)]

# 比价页盘面图专用月轴：LC/LH 与 CME LTH 只有 06–11 月合约，1–5 月及 12 月无数据。
# 2026-12-03 用户要求把没有数据的月份从横坐标删除 → 只保留 6–11 月。
FUT_MONTH_AXIS = [str(i) for i in range(6, 12)]

# 日度季节轴：365 槽（基准年 2026 非闰年），每月 1 号打刻度
DAY_AXIS = [datetime.date(BASE_YEAR, 1, 1) + datetime.timedelta(days=i)
            for i in range(365)]
DAY_LABEL = [d.strftime('%Y-%m-%d') for d in DAY_AXIS]
DAY_POS = {d.strftime('%m-%d'): i for i, d in enumerate(DAY_AXIS)}
DAY_TICKS = [i for i, d in enumerate(DAY_AXIS) if d.day == 1]


def week_seasonal(vals, years):
    out = {}
    for d, v in vals.items():
        iy, _ = iso_key(d)
        if iy not in years:
            continue
        out.setdefault(iy, {})[WEEK_POS[iso_slot(d)]] = v
    return out


def month_seasonal(vals, years):
    out = {}
    for d, v in vals.items():
        if d.year not in years:
            continue
        out.setdefault(d.year, {})[d.month - 1] = v
    return out


def seasonal_chart(key, title, group, vals, axis, nd, period, years,
                   table=True, with_yoy=True, multi=None):
    """axis: 0=周 1=月；multi=None 表示单序列，否则 [(名称, vals, 颜色)]。"""
    if multi is None:
        byyear = week_seasonal(vals, years) if period == 'week' else month_seasonal(vals, years)
        present = [y for y in years if y in byyear and
                   (y == BASE_YEAR or len(byyear[y]) >= 2)]
        if not present:
            return None
        n = len(years)
        ser = []
        for y in present:
            st = series_style(years.index(y), n)
            row = [None] * (52 if period == 'week' else 12)
            for i, v in byyear[y].items():
                row[i] = rnd(v, nd)
            ser.append({'name': str(y), 'color': st['color'], 'width': st['width'],
                        'dash': st['dash'], 'marker': st['marker'], 'data': row})
        ch_table = card_table(vals, nd, period, with_yoy) if table else None
    else:
        ser = []
        for name, vmap, color in multi:
            byyear = week_seasonal(vmap, years) if period == 'week' else month_seasonal(vmap, years)
            y = max(byyear) if byyear else None
            if y is None:
                continue
            row = [None] * (52 if period == 'week' else 12)
            for i, v in byyear[y].items():
                row[i] = rnd(v, nd)
            ser.append({'name': name, 'color': color, 'width': 1.6,
                        'dash': 'solid', 'marker': 'circle', 'data': row})
            vals = vmap
        if not ser:
            return None
        ch_table = card_table(vals, nd, period, with_yoy) if table else None
    ch = {'key': key, 'title': title, 'type': 'line', 'axis': axis,
          'group': group, 'series': ser, 'fmt': 'v', 'nd': nd}
    if ch_table:
        ch['table'] = ch_table
    return ch


def date_axis_chart(key, title, group, series_defs, nd=2):
    """series_defs: [(名称, {date:value}, 颜色)]，横轴为年度日期。"""
    alldates = sorted({d for _, m, _ in series_defs for d in m})
    if not alldates:
        return None
    # 年度轴：前端 date 轴对 01 月标签显示年份，对其它月显示「N月」；
    # 源表年度值都落在 12-31，直接用会全部显示成「12月」，故统一投影到 01-01。
    def annual_label(d):
        return '%04d-01-01' % d.year

    axis = [annual_label(d) for d in alldates]
    pos = {annual_label(d): i for i, d in enumerate(alldates)}
    ser = []
    for name, m, color in series_defs:
        row = [None] * len(axis)
        for d, v in m.items():
            row[pos[annual_label(d)]] = rnd(v, nd)
        ser.append({'name': name, 'color': color, 'width': 1.8,
                    'dash': 'solid', 'marker': 'circle', 'data': row})
    last = alldates[-1]
    p = prev_obs({d: 1 for d in alldates}, last)
    def vals_at(name):
        for nm, m, _ in series_defs:
            if nm == name:
                return m
        return {}
    v0 = vals_at(series_defs[0][0])
    cur = v0.get(last)
    prv = v0.get(p) if p else None
    tbl = {'labels': ['本期', '上期', '环比'], 'kinds': ['val', 'val', 'delta'],
           'values': [rnd(cur, nd), rnd(prv, nd),
                      rnd(cur - prv, nd) if cur is not None and prv is not None else None]}
    return {'key': key, 'title': title, 'type': 'line', 'axis': 1,
            'group': group, 'series': ser, 'fmt': 'v', 'nd': nd, 'table': tbl}


# ---------------------------------------------------------------- 数据读取
def load(wb):
    return {
        'price': wb['价格'], 'cap': wb['供给-产能'], 'out': wb['供给-产量'],
        'inv': wb['库存'], 'cost': wb['成本利润'],
    }


def build_price(ws):
    p = 'lc_lih_price'
    S = {
        '电氢': read_series_ordered(ws, 'A', 'B'),
        '价差': read_series_ordered(ws, 'A', 'C'),
        '电碳': read_series_ordered(ws, 'D', 'F'),
        'CIF': read_series_ordered(ws, 'G', 'H'),
        '中日价差': read_series_ordered(ws, 'J', 'L'),
        '汇率': read_series_ordered(ws, 'M', 'N'),
    }
    charts = []
    g1 = '价格（周，元/吨）'
    g2 = 'CIF 与汇率'
    charts.append(seasonal_chart(p + '-lih', '电池级氢氧化锂（粗颗粒）平均价', g1,
                                 S['电氢'], 0, 0, 'week', WEEK_YEARS))
    charts.append(seasonal_chart(p + '-spread', '电氢-电碳价差', g1,
                                 S['价差'], 0, 0, 'week', WEEK_YEARS))
    charts.append(seasonal_chart(p + '-lc', '电池级碳酸锂价格（对照）', g1,
                                 S['电碳'], 0, 0, 'week', WEEK_YEARS))
    charts.append(seasonal_chart(p + '-cnjp', '中国-日韩电氢价差', g2,
                                 S['中日价差'], 0, 0, 'week', WEEK_YEARS))
    charts.append(seasonal_chart(p + '-cif', 'CIF 中日韩电氢（美元/公斤）', g2,
                                 S['CIF'], 0, 2, 'week', WEEK_YEARS))
    charts.append(seasonal_chart(p + '-fx', '美元兑人民币汇率中间价', g2,
                                 S['汇率'], 0, 4, 'week', WEEK_YEARS))
    charts = [c for c in charts if c]
    return {'id': p, 'name': '氢氧化锂价格', 'axes': [WEEK_LABEL],
            'axisTypes': ['week'], 'monthFirst': WEEK_FIRST,
            'asOf': max(max(m) for m in S.values()).strftime('%Y-%m-%d'),
            'charts': charts,
            'note': ('单位：电氢/电碳/价差 元/吨，CIF 美元/公斤，汇率 元/美元。源表为日频，'
                     '按 ISO 周取周内最后一个交易日投影到周轴（基准年 2026）；仅展示近五年（2022–2026）。'
                     'CIF 与中日价差源表含重复日期，已按最后一条去重。')}


def build_capacity(ws):
    p = 'lc_lih_capacity'
    m = {
        '冶炼': read_series_ordered(ws, 'A', 'B'),
        '苛化': read_series_ordered(ws, 'A', 'C'),
        '总': read_series_ordered(ws, 'A', 'D'),
        '江西': read_series_ordered(ws, 'O', 'P'),
        '其他': read_series_ordered(ws, 'O', 'Q'),
        '四川': read_series_ordered(ws, 'O', 'R'),
    }
    a = {
        '国内冶炼': read_series_ordered(ws, 'F', 'G', 2021),
        '国内苛化': read_series_ordered(ws, 'F', 'H', 2021),
        '国内总': read_series_ordered(ws, 'F', 'I', 2021),
        '海外冶炼': read_series_ordered(ws, 'F', 'J', 2021),
        '海外苛化': read_series_ordered(ws, 'F', 'K', 2021),
        '海外总': read_series_ordered(ws, 'F', 'L', 2021),
        '全球总': read_series_ordered(ws, 'F', 'M', 2021),
    }
    charts = []
    g1 = '月度产能（吨）'
    for key, title, k in [
        ('smelt', '冶炼端产能', '冶炼'), ('caust', '苛化端产能', '苛化'),
        ('total', '总产能', '总'), ('jx', '江西产能', '江西'),
        ('sc', '四川产能', '四川'), ('other', '其他地区产能', '其他'),
    ]:
        c = seasonal_chart(p + '-' + key, title, g1, m[k], 0, 0, 'month', MONTH_YEARS)
        if c: charts.append(c)
    g2 = '年度产能（万吨）'
    c = date_axis_chart(p + '-annual', '国内 / 海外 / 全球总产能',
                        g2, [(n, a[n], col) for n, col in
                             [('国内总', '#FF0000'), ('海外总', '#0070C0'), ('全球总', '#7F7F7F')]])
    if c: charts.append(c)
    c = date_axis_chart(p + '-annual2', '分工艺年度产能（国内 / 海外）',
                        g2, [(n, a[n], col) for n, col in
                             [('国内冶炼', '#FF0000'), ('国内苛化', '#FFC000'),
                              ('海外冶炼', '#0070C0'), ('海外苛化', '#5B9BD5')]])
    if c: charts.append(c)
    mx = max([max(v) for v in m.values()] + [max(v) for v in a.values()])
    return {'id': p, 'name': '氢氧化锂产能',
            'axes': [MONTH_AXIS, sorted({('%04d-01-01' % d.year) for v in a.values() for d in v})],
            'axisTypes': ['month', 'date'], 'monthFirst': [],
            'asOf': mx.strftime('%Y-%m-%d'), 'charts': charts,
            'note': ('月度产能源表单位：吨；年度产能源表单位虽标注「实物吨」，'
                     '但数值量级与月度产能×12 一致（2025 国内总 76.85 ↔ 2025-12 月产能 7.02 万吨），'
                     '按万吨呈现。江西/四川/其他为月度分地区产能。')}


def build_output(ws):
    p = 'lc_lih_output'
    w = {
        '冶炼': read_series_ordered(ws, 'A', 'B'),
        '苛化': read_series_ordered(ws, 'A', 'C'),
        '总': read_series_ordered(ws, 'A', 'D'),
        '表需': read_series_ordered(ws, 'A', 'E'),
    }
    m = {
        '总': read_series_ordered(ws, 'G', 'H'),
        '冶炼': read_series_ordered(ws, 'G', 'I'),
        '苛化': read_series_ordered(ws, 'G', 'J'),
        '江西': read_series_ordered(ws, 'G', 'K'),
        '四川': read_series_ordered(ws, 'G', 'L'),
        '浙江': read_series_ordered(ws, 'G', 'M'),
        '广西': read_series_ordered(ws, 'G', 'N'),
        '湖南': read_series_ordered(ws, 'G', 'Q'),
        '其他': read_series_ordered(ws, 'G', 'R'),
        'CR5': read_series_ordered(ws, 'G', 'S'),
    }
    charts = []
    g1 = '周度产量（实物吨）'
    for key, title, k in [('smelt', '冶炼端产量', '冶炼'), ('caust', '苛化端产量', '苛化'),
                          ('total', '总产量', '总'), ('demand', '表需', '表需')]:
        c = seasonal_chart(p + '-w-' + key, title, g1, w[k], 0, 0, 'week', WEEK_YEARS)
        if c: charts.append(c)
    g2 = '月度产量（吨）'
    for key, title, k, nd in [
        ('total', '总产量', '总', 0), ('smelt', '冶炼端产量', '冶炼', 0),
        ('caust', '苛化端产量', '苛化', 0), ('jx', '江西', '江西', 0),
        ('sc', '四川', '四川', 0), ('zj', '浙江', '浙江', 0),
        ('gx', '广西', '广西', 0), ('hn', '湖南', '湖南', 0),
        ('other', '其他地区', '其他', 0), ('cr5', 'CR5 占比（%）', 'CR5', 2),
    ]:
        c = seasonal_chart(p + '-m-' + key, title, g2, m[k], 1, nd, 'month', PROD_MONTH_YEARS)
        if c: charts.append(c)
    mx = max([max(v) for v in w.values()] + [max(v) for v in m.values()])
    return {'id': p, 'name': '氢氧化锂产量',
            'axes': [WEEK_LABEL, MONTH_AXIS], 'axisTypes': ['week', 'month'],
            'monthFirst': WEEK_FIRST, 'asOf': mx.strftime('%Y-%m-%d'),
            'charts': charts,
            'note': ('周度产能源表仅 2026-05-21 起，为单年走势，按 ISO 周对齐到 52 槽基准年轴；'
                     '月度产量展示近五年（2022–2026）。山东、河北产量长期为 0，未单列。')}


def build_inventory(ws):
    p = 'lc_lih_inventory'
    w = {
        '上游': read_series_ordered(ws, 'A', 'B'),
        '下游': read_series_ordered(ws, 'A', 'C'),
        '其他': read_series_ordered(ws, 'A', 'D'),
        '总': read_series_ordered(ws, 'A', 'E'),
    }
    m = {
        '下游': read_series_ordered(ws, 'H', 'I'),
        '冶炼厂': read_series_ordered(ws, 'H', 'J'),
        '总': read_series_ordered(ws, 'H', 'K'),
    }
    charts = []
    g1 = '周度样本库存（实物吨）'
    for key, title, k in [('up', '上游锂盐厂', '上游'), ('down', '下游三元材料厂', '下游'),
                          ('other', '其他', '其他'), ('total', '总库存', '总')]:
        c = seasonal_chart(p + '-w-' + key, title, g1, w[k], 0, 0, 'week', WEEK_YEARS)
        if c: charts.append(c)
    g2 = '月度库存（实物吨）'
    for key, title, k in [('down', '下游', '下游'), ('smelter', '冶炼厂', '冶炼厂'),
                          ('total', '总计', '总')]:
        c = seasonal_chart(p + '-m-' + key, title, g2, m[k], 1, 0, 'month', MONTH_YEARS)
        if c: charts.append(c)
    mx = max([max(v) for v in w.values()] + [max(v) for v in m.values()])
    return {'id': p, 'name': '氢氧化锂库存',
            'axes': [WEEK_LABEL, MONTH_AXIS], 'axisTypes': ['week', 'month'],
            'monthFirst': WEEK_FIRST, 'asOf': mx.strftime('%Y-%m-%d'),
            'charts': charts,
            'note': ('周度样本库存源表仅 2026-05-21 起；月度库存展示 2023 年以来。'
                     '源表 F:G 的「上游/中游占比」仅 3 行、不成序列，未纳入。')}


def build_cost(ws):
    p = 'lc_lih_cost'
    d = {
        '出口利润': read_series_ordered(ws, 'A', 'B'),
        '进口0': read_series_ordered(ws, 'A', 'C'),
        '进口5': read_series_ordered(ws, 'A', 'D'),
        '冶炼利润': read_series_ordered(ws, 'A', 'E'),
        '苛化利润': read_series_ordered(ws, 'A', 'F'),
        '苛化成本': read_series_ordered(ws, 'A', 'G'),
        '冶炼成本': read_series_ordered(ws, 'A', 'H'),
    }
    m = {
        '锂辉石成本': read_series_ordered(ws, 'J', 'K'),
        '苛化加工费': read_series_ordered(ws, 'J', 'L'),
        '碳化加工费': read_series_ordered(ws, 'J', 'M'),
    }
    charts = []
    g1 = '日度利润 / 成本（元/吨，按周取周末值）'
    for key, title, k in [
        ('export', '出口利润', '出口利润'), ('imp0', '进口盈亏（零关税来源国）', '进口0'),
        ('imp5', '进口盈亏（5%关税来源国）', '进口5'),
        ('smelt', '生产利润（冶炼法）', '冶炼利润'),
        ('caust', '生产利润（苛化法）', '苛化利润'),
        ('scost', '现金生产成本（冶炼法）', '冶炼成本'),
        ('ccost', '现金生产成本（苛化法）', '苛化成本'),
    ]:
        c = seasonal_chart(p + '-' + key, title, g1, d[k], 0, 0, 'week', WEEK_YEARS)
        if c: charts.append(c)
    g2 = '月度成本 / 加工费（元/吨）'
    for key, title, k in [
        ('spod', '锂辉石-氢氧化锂生产成本', '锂辉石成本'),
        ('cau', '苛化加工费（碳酸锂-氢氧化锂）', '苛化加工费'),
        ('carb', '碳化加工费（氢氧化锂-碳酸锂）', '碳化加工费'),
    ]:
        c = seasonal_chart(p + '-' + key, title, g2, m[k], 1, 0, 'month', MONTH_YEARS)
        if c: charts.append(c)
    mx = max([max(v) for v in d.values()] + [max(v) for v in m.values()])
    return {'id': p, 'name': '氢氧化锂成本利润',
            'axes': [WEEK_LABEL, MONTH_AXIS], 'axisTypes': ['week', 'month'],
            'monthFirst': WEEK_FIRST, 'asOf': mx.strftime('%Y-%m-%d'),
            'charts': charts,
            'note': ('日频指标按 ISO 周取周内最后一个交易日投影到周轴；'
                     '进口盈亏仅 2026 年有值；现金成本源表含 2014 年孤立值，'
                     '已随近五年（2022 年起）窗口过滤。')}


def read_daily_prices(ws):
    """价格表 D=日期 E=电氢 F=电碳（同日配对）→ {date:(电氢, 电碳)}"""
    out = {}
    for r in ws.iter_rows(min_row=5, values_only=True):
        d = to_date(r[3]) if len(r) > 5 else None
        if d is None or d.year < 2022:
            continue
        e, f = num(r[4]), num(r[5])
        if e is None or f is None:
            continue
        if d not in out:            # 源表倒序，保留首次出现的较晚记录
            out[d] = (e, f)
    return out


def read_monthly_fees(ws):
    """成本利润表 J=月末日期 L=苛化加工费 M=碳化加工费 → {date:(苛化费, 碳化费)}"""
    out = {}
    for r in ws.iter_rows(min_row=5, values_only=True):
        d = to_date(r[9]) if len(r) > 12 else None
        if d is None or d.year < 2021:
            continue
        l, m = num(r[11]), num(r[12])
        if l is None or m is None:
            continue
        out[d] = (l, m)
    return out


def daily_chart(key, title, group, vals, nd, years, y_range=None):
    """日度季节图：交易日按 月-日 投影到基准年 365 槽，多年度叠加。
    y_range=(min,max) 时固定纵轴范围（前端 chart.yRange 读取）。"""
    byyear = {}
    for d, v in vals.items():
        if d.year not in years:
            continue
        md = d.strftime('%m-%d')
        if md not in DAY_POS:       # 闰年 02-29 在基准年无槽，跳过
            continue
        byyear.setdefault(d.year, {})[md] = v
    present = [y for y in years if y in byyear and
               (y == BASE_YEAR or len(byyear[y]) >= 20)]
    if not present:
        return None
    n = len(years)
    ser = []
    for y in present:
        st = series_style(years.index(y), n)
        row = [None] * len(DAY_AXIS)
        for md, v in byyear[y].items():
            row[DAY_POS[md]] = rnd(v, nd)
        ser.append({'name': str(y), 'color': st['color'], 'width': st['width'],
                    'dash': st['dash'], 'marker': st['marker'], 'data': row})
    out = {'key': key, 'title': title, 'type': 'line', 'axis': 0,
           'group': group, 'series': ser, 'fmt': 'v', 'nd': nd,
           'table': card_table(vals, nd, 'day')}
    if y_range:
        out['yRange'] = {'min': y_range[0], 'max': y_range[1]}
    return out


def read_futures(ws):
    """广期所 LC / LH 6–11 月合约收盘价（价格表 c22–c27 / c36–c41）。
    返回 {date: {'lc': {6:v,...11:v}, 'lh': {6:v,...11:v}}}。
    LH 合约 2026-11-13 才上市，仅 4 个交易日；只保留 LC 与 LH 都齐全的日期。"""
    out = {}
    for r in ws.iter_rows(min_row=5, values_only=True):
        d = to_date(r[0]) if len(r) > 0 else None
        if d is None or d.year < 2025:
            continue
        lc, lh = {}, {}
        for mo, c in zip(range(6, 12), range(22, 28)):   # c22..c27
            v = num(r[c - 1]) if c <= len(r) else None
            if v is not None:
                lc[mo] = v
        for mo, c in zip(range(6, 12), range(36, 42)):   # c36..c41
            v = num(r[c - 1]) if c <= len(r) else None
            if v is not None:
                lh[mo] = v
        if lc and lh:
            out[d] = {'lc': lc, 'lh': lh}
    return out


def read_fx(ws):
    """价格表 N=c14 美元/人民币中间价 → {date: fx}；源表倒序，保留首次出现的较晚记录。"""
    out = {}
    for r in ws.iter_rows(min_row=5, values_only=True):
        d = to_date(r[0]) if len(r) > 0 else None
        if d is None or d.year < 2025:
            continue
        v = num(r[13]) if len(r) > 13 else None   # c14 (1-based) → idx 13
        if v is not None and d not in out:
            out[d] = v
    return out


def read_cme_settle():
    """读 CME LTH 结算快照 JSON → (settle {date:{code:usd/kg}}, month_map {mo:code})。"""
    if not os.path.exists(CME_JSON):
        return {}, {}
    with open(CME_JSON, encoding='utf-8') as f:
        j = json.load(f)
    settle = {to_date(d): {k: num(v) for k, v in row.items() if num(v) is not None}
              for d, row in j.get('settle', {}).items()}
    settle = {d: row for d, row in settle.items() if d is not None}
    mmap = {str(k): v for k, v in j.get('month_map', {}).items()}
    return settle, mmap


def cme_cross_spread_chart(key, title, group, fut, fx, settle, mmap, nd=0):
    """盘面内外价差：广期所 LH（元/吨）− CME LTH（美元/kg×汇率×1000，元/吨）。
    横轴=合约月(6–11)，每个 CME 结算交易日一条线（当前仅 11-30 一个快照）。
    只保留 LH 与汇率与 CME 三者都有数据的日期。"""
    dates = sorted(set(settle) & set(fut) & set(fx))
    if not dates:
        return None
    ser = []
    for i, d in enumerate(dates):
        row = [None] * len(FUT_MONTH_AXIS)
        lh, rate = fut[d]['lh'], fx[d]
        for mo in range(6, 12):
            code = mmap.get(str(mo))
            usd = settle[d].get(code) if code else None
            if mo in lh and usd is not None:
                row[mo - 6] = rnd(lh[mo] - usd * rate * 1000, nd)
        st = series_style(i, len(dates))
        ser.append({'name': d.strftime('%m-%d'), 'color': st['color'],
                    'width': st['width'], 'dash': st['dash'],
                    'marker': st['marker'], 'data': row})
    lastd = dates[-1]
    lh, rate, row = fut[lastd]['lh'], fx[lastd], settle[lastd]
    labels, values = [], []
    for mo in range(6, 12):
        code = mmap.get(str(mo))
        usd = row.get(code) if code else None
        if mo in lh and usd is not None:
            labels.append('%02d合约' % mo)
            values.append(rnd(lh[mo] - usd * rate * 1000, nd))
    tbl = {'labels': labels, 'kinds': ['val'] * len(labels), 'values': values}
    return {'key': key, 'title': title, 'type': 'line', 'axis': 1,
            'group': group, 'series': ser, 'fmt': 'v', 'nd': nd, 'table': tbl}


def contract_spread_chart(key, title, group, fut, mode, nd=0, y_range=None, only_latest=False):
    """盘面价差：横轴=合约月(6–11)，每个交易日一条线（期限结构随时间移动）。
    mode='plain' → LC−LH；mode='eq' → LC−LIH_COEF_FUT×LH（盘面等锂量，纯 1.136，不乘 0.96）。
    only_latest=True → 只画最新交易日一条线（用户 2026-12-04 要求"结构只保留最新日期"）。
    """
    dates = sorted(fut)
    if only_latest:
        dates = dates[-1:]
    if not dates:
        return None
    ser = []
    for i, d in enumerate(dates):
        row = [None] * len(FUT_MONTH_AXIS)
        lc, lh = fut[d]['lc'], fut[d]['lh']
        for mo in range(6, 12):
            if mo in lc and mo in lh:
                row[mo - 6] = rnd(lc[mo] - lh[mo] if mode == 'plain'
                                  else lc[mo] - LIH_COEF_FUT * lh[mo], nd)
        st = series_style(i, len(dates))
        ser.append({'name': d.strftime('%m-%d'), 'color': st['color'],
                    'width': st['width'], 'dash': st['dash'],
                    'marker': st['marker'], 'data': row})
    lastd = dates[-1]
    lc, lh = fut[lastd]['lc'], fut[lastd]['lh']
    labels, values = [], []
    for mo in range(6, 12):
        if mo in lc and mo in lh:
            labels.append('%02d合约' % mo)
            values.append(rnd(lc[mo] - lh[mo] if mode == 'plain'
                              else lc[mo] - LIH_COEF_FUT * lh[mo], nd))
    tbl = {'labels': labels, 'kinds': ['val'] * len(labels), 'values': values}
    out = {'key': key, 'title': title, 'type': 'line', 'axis': 1,
           'group': group, 'series': ser, 'fmt': 'v', 'nd': nd, 'table': tbl}
    if y_range:
        out['yRange'] = {'min': y_range[0], 'max': y_range[1]}
    return out


def contract06_timeseries_chart(key, title, group, fut, mode, nd=0, y_range=None):
    """06 合约时间序列：横轴=交易日，纵轴=价差，一条线串起所有交易日。
    mode='plain' → LC06−LH06；mode='eq' → LC06−LIH_COEF_FUT×LH06（盘面等锂量，纯 1.136）。
    横轴用短交易日轴（axes[2]，与 fut 交易日列表一致），前端 axisTypes[2]='trade' 显示全部标签。
    """
    dates = sorted(fut)
    if not dates:
        return None
    row, labels = [], []
    for d in dates:
        lc6 = fut[d]['lc'].get(6)
        lh6 = fut[d]['lh'].get(6)
        if lc6 is None or lh6 is None:
            row.append(None)
        else:
            row.append(rnd(lc6 - lh6 if mode == 'plain'
                           else lc6 - LIH_COEF_FUT * lh6, nd))
        labels.append(d.strftime('%m-%d'))
    if not any(v is not None for v in row):
        return None
    st = series_style(0, 1)
    sname = 'LC06−LH06' if mode == 'plain' else 'LC06−1.136×LH06'
    ser = [{'name': sname, 'color': st['color'], 'width': 2.2,
            'dash': None, 'marker': True, 'data': row}]
    # 表格：全部交易日的价差序列
    tbl = {'labels': labels, 'kinds': ['val'] * len(labels), 'values': row}
    out = {'key': key, 'title': title, 'type': 'line', 'axis': 2,
           'group': group, 'series': ser, 'fmt': 'v', 'nd': nd, 'table': tbl}
    if y_range:
        out['yRange'] = {'min': y_range[0], 'max': y_range[1]}
    return out


def c06_structure_chart(key, title, group, fut, nd=0):
    """2026-12-04 用户再澄清：06合约等锂量"季节图"，横轴=月-日季节轴(365槽，与现货季节图一致)。
    即"06合约等锂量季节图" + "6–11月等锂量结构图"两张并一张：
    · 实线：06合约等锂量价差 LC06−1.136×LH06，逐交易日按其 月-日 落位，一条线串起所有交易日。
    · 虚线：最新交易日的 6–11 月期限结构 LC−1.136×LH，按合约月映射到对应月中旬(15日)落位。
    · 表格：保留 06 合约等锂量价差的交易日时间序列（不丢历史）。
    """
    dates = sorted(fut)
    if not dates:
        return None
    # 实线：06合约等锂量逐交易日走势，按交易日 月-日 落到季节轴
    solid = [None] * len(DAY_AXIS)
    labels, row = [], []
    for d in dates:
        a, b = fut[d]['lc'].get(6), fut[d]['lh'].get(6)
        v = rnd(a - LIH_COEF_FUT * b, nd) if a is not None and b is not None else None
        md = d.strftime('%m-%d')
        if v is not None and md in DAY_POS:
            solid[DAY_POS[md]] = v
        labels.append(md)
        row.append(v)
    if not any(v is not None for v in row):
        return None
    # 虚线：最新交易日 6–11 月期限结构，按合约月落到对应月 15 日
    lastd = dates[-1]
    lc, lh = fut[lastd]['lc'], fut[lastd]['lh']
    dash = [None] * len(DAY_AXIS)
    for mo in range(6, 12):
        if mo in lc and mo in lh:
            md = '%02d-15' % mo
            if md in DAY_POS:
                dash[DAY_POS[md]] = rnd(lc[mo] - LIH_COEF_FUT * lh[mo], nd)
    ser = [
        {'name': '06合约等锂量(LC06−1.136×LH06)', 'color': '#FF0000', 'width': 2.2,
         'dash': None, 'marker': True, 'data': solid},
        {'name': '期限结构(%s, 6–11月)' % lastd.strftime('%m-%d'), 'color': '#0070C0',
         'width': 1.8, 'dash': 'dash', 'marker': True, 'data': dash},
    ]
    # 2026-12-04 用户要求：卡片下方交易日表格倒序（最新日期排最前）；图线落位用 DAY_POS 不受影响
    labels, row = labels[::-1], row[::-1]
    tbl = {'labels': labels, 'kinds': ['val'] * len(labels), 'values': row}
    return {'key': key, 'title': title, 'type': 'line', 'axis': 0,
            'group': group, 'series': ser, 'fmt': 'v', 'nd': nd, 'table': tbl}


def cme_structure_chart(key, title, group, fut, fx, settle, mmap, nd=0):
    """2026-12-04 用户要求：盘面内外价差也做成「等锂量那个样子」——
    与 c06_structure_chart 同形态：横轴=月-日季节轴(axis=0)，
    · 实线：06 合约盘面内外价差 LH06 − CME JUN27×汇率×1000，逐交易日按 月-日 落位。
    · 虚线：最新交易日 6–11 月盘面内外价差期限结构，按合约月映射月中旬落位。
    · 表格：保留 06 合约盘面内外价差的交易日序列。
    """
    dates = sorted(set(settle) & set(fut) & set(fx))
    if not dates:
        return None

    def spread(d, mo):
        code = mmap.get(str(mo))
        usd = settle[d].get(code) if code else None
        lh = fut[d]['lh'].get(mo)
        rate = fx[d]
        if usd is None or lh is None or rate is None:
            return None
        return rnd(lh - usd * rate * 1000, nd)

    # 实线：06 合约逐交易日走势，按交易日 月-日 落到季节轴
    solid = [None] * len(DAY_AXIS)
    labels, row = [], []
    for d in dates:
        v = spread(d, 6)
        md = d.strftime('%m-%d')
        if v is not None and md in DAY_POS:
            solid[DAY_POS[md]] = v
        labels.append(md)
        row.append(v)
    if not any(v is not None for v in row):
        return None
    # 虚线：最新交易日 6–11 月期限结构，按合约月落到对应月 15 日
    lastd = dates[-1]
    dash = [None] * len(DAY_AXIS)
    for mo in range(6, 12):
        v = spread(lastd, mo)
        md = '%02d-15' % mo
        if v is not None and md in DAY_POS:
            dash[DAY_POS[md]] = v
    ser = [
        {'name': '06合约盘面内外价差(LH06−CME JUN27折算)', 'color': '#FF0000', 'width': 2.2,
         'dash': None, 'marker': True, 'data': solid},
        {'name': '期限结构(%s, 6–11月)' % lastd.strftime('%m-%d'), 'color': '#0070C0',
         'width': 1.8, 'dash': 'dash', 'marker': True, 'data': dash},
    ]
    # 2026-12-04 用户要求：卡片下方交易日表格倒序（最新日期排最前）；图线落位用 DAY_POS 不受影响
    labels, row = labels[::-1], row[::-1]
    tbl = {'labels': labels, 'kinds': ['val'] * len(labels), 'values': row}
    return {'key': key, 'title': title, 'type': 'line', 'axis': 0,
            'group': group, 'series': ser, 'fmt': 'v', 'nd': nd, 'table': tbl}


def build_ratio(ws_price, ws_cost):
    """日度比价 + 碳化/苛化利润 + 利润率（用户公式），全部日度季节图。"""
    p = 'lc_lih_ratio'
    px = read_daily_prices(ws_price)        # {date: (电氢, 电碳)}
    fees = read_monthly_fees(ws_cost)       # {月末: (苛化费, 碳化费)}
    fdates = sorted(fees)
    # 2026-11-23 用户改主意：不外推，只按加工费实测口径（2023-12 起，2024 年完整）算利润。
    # 早于首个加工费日的时段不产出利润点，图上自然只有 2024–2026 三年。
    # 2026-12-03 用户要求去掉利润率图 → 同步删除 carm/caum 及其计算。
    ratio, spread, carb, caust = {}, {}, {}, {}
    for d, (e, f) in px.items():
        ratio[d] = f / e                    # 电碳 ÷ 电氢（比价页窗口由 RATIO_YEARS 控制，2024–2026）
        spread[d] = f - LIH_COEF * e        # 碳酸锂 − 1.136×0.96×氢氧化锂（LIH_COEF 统一常量，勿各自硬编码）
        i = bisect.bisect_right(fdates, d) - 1
        if i < 0:
            continue                        # 无加工费实测 → 利润留空
        caust_fee, carb_fee = fees[fdates[i]]
        carb[d] = f / 1.16 - carb_fee / 1.16 - e
        caust[d] = e / 0.9 - caust_fee / 0.9 - f

    # 现货内外价差（中国-日韩电氢价差，价格表 A=日期 L=c12）：历史完整，日度季节图
    cn_jp = read_series_ordered(ws_price, 'A', 'L')
    # 盘面价差：广期所 LC / LH 6–11 月合约（LH 仅 4 个交易日）
    fut = read_futures(ws_price)
    # 盘面内外价差：汇率 + CME LTH 结算快照
    fx = read_fx(ws_price)
    cme_settle, cme_mmap = read_cme_settle()

    charts = [
        # 2026-12-04 用户要求：只保留等锂量口径。
        # ① 等锂量价差同一行：左=现货等锂量季节图，右=06合约等锂量季节图（两图并一张：
        #    实线=06合约逐交易日走势，虚线=最新日期 6–11 月期限结构）。
        daily_chart(p + '-spread', '现货等锂量价差 碳酸锂−1.136×氢氧化锂×96%（日，元/吨）',
                    '等锂量价差（现货 / 06季节图）', spread, 0, RATIO_YEARS, y_range=(-20000, 10000)),
        c06_structure_chart(p + '-c06struct', '06合约等锂量价差·季节图 + 6–11月结构（日，元/吨）',
                            '等锂量价差（现货 / 06季节图）', fut, 0),
        # 2026-12-04 用户要求：删掉独立的盘面结构图 futeq（结构虚线已并入 06 季节图）。
        # ② 内外价差同行（现货 + 盘面）
        daily_chart(p + '-cnjp', '氢氧化锂内外价差·现货（日，元/吨）',
                    '氢氧化锂内外价差', cn_jp, 0, RATIO_YEARS),
        # 2026-12-04 用户要求：盘面内外价差也做成「等锂量那个样子」——
        # 月-日季节轴 + 实线 06 合约逐日走势 + 虚线最新日 6–11 月结构（原 3 条期限结构线弃用）。
        cme_structure_chart(p + '-cme', '盘面内外价差·季节图 06合约 + 6–11月结构（日，元/吨）',
                            '氢氧化锂内外价差', fut, fx, cme_settle, cme_mmap, 0),
        # ④ 碳化/苛化利润同行
        daily_chart(p + '-carb', '碳化利润（日，元/吨氢氧化锂）', '碳化利润 / 苛化利润',
                    carb, 0, RATIO_YEARS),
        daily_chart(p + '-caust', '苛化利润（日，元/吨碳酸锂）', '碳化利润 / 苛化利润',
                    caust, 0, RATIO_YEARS),
        # 2026-12-04 用户要求删除：电碳/电氢比价(ratio)、盘面碳氢价差 LC−LH(futspread)、
        # 06合约碳氢价差 LC06−LH06(c06plain)、06合约等锂量时间序列(c06eq，已被季节图替代)。
        # 2026-12-03 已删：碳化/苛化利润率两张图。
    ]
    charts = [c for c in charts if c]

    # 2026-12-03 用户要求：内外价差·现货图卡片表格不再附盘面 LC06/LH06/LC−LH 三列（多余），
    # 只保留本期/上期/环比/同比。

    # 2026-12-04 重构：轴位 0=日度季节轴(365槽) 1=盘面6–11合约月轴 2=06季节图1–12月轴。
    month12_axis = MONTH_AXIS
    return {'id': p, 'name': '电氢电碳比价',
            'axes': [DAY_LABEL, FUT_MONTH_AXIS, month12_axis], 'axisType': 'date',
            'axisTypes': ['date', 'month', 'month'],
            'dateTicks': DAY_TICKS, 'monthFirst': [],
            'asOf': max(px).strftime('%Y-%m-%d'), 'charts': charts,
            'note': ('日度数据，近三年 2024–2026，按 月-日 对齐叠加。'
                     '2026-12-04 用户要求重构：只保留等锂量口径，删去「电碳/电氢比价」、'
                     '「盘面碳氢价差 LC−LH」与「06合约 LC06−LH06」三张图。'
                     '现货等锂量价差（左）与 06合约等锂量季节图（右）同一行；'
                     '现货 = 碳酸锂 − 1.136×氢氧化锂×96%（电碳价 − 1.136×0.96×电氢价，系数按用户指定）；'
                     '盘面等锂量 = LC − 1.136×LH（纯 1.136 单耗，不乘 0.96）。'
                     '06 季节图（两图并一张，独立的盘面结构图已删）：横轴为月-日季节轴，'
                     '实线为 06 合约等锂量 LC06−1.136×LH06 逐交易日走势，'
                     '虚线为最新交易日 6–11 月等锂量期限结构（按合约月落在对应月中旬）；'
                     '卡片表格保留 06 合约价差的交易日序列。'
                     '碳化利润（元/吨氢氧化锂）= 电碳价/1.16 − 碳化加工费/1.16 − 电氢价；'
                     '苛化利润（元/吨碳酸锂）= 电氢价/0.9 − 苛化加工费/0.9 − 电碳价。'
                     '加工费为月频、按最近一期前推到日度；源表自 2023-12 起，'
                     '故利润图仅覆盖有加工费实测的 2024–2026 三年（不做外推），2026-11 沿用 10 月加工费。'
                     '内外价差图用现货口径（中国-日韩电氢价差，源表 c12），历史完整。'
                     '⚠️ LH 期货 2026-11-13 才上市，盘面图仅有上市后的交易日，随数据积累更新。'
                     '盘面内外价差 = 广期所 LH 收盘价 − CME 氢氧化锂期货(LTH, CIF中日韩)结算价×美元人民币汇率×1000，'
                     '按 2027 年同月配对（LH2706↔JUN27 … LH2711↔NOV27）；'
                     '内盘来自源表、外盘为 CME 官网结算价（脚本 scripts/fetch_cme_settle.py 抓取，存 data/cme_lth_settle.json）。'
                     '2026-12-04 用户要求盘面内外价差也做成与 06 等锂量季节图同形态：横轴月-日季节轴，'
                     '实线为 06 合约盘面内外价差逐交易日走势，虚线为最新交易日 6–11 月期限结构；'
                     '原按交易日分三条的期限结构线弃用。'
                     'CME 结算价按 T+1 发布，北京时间 D 日白天可见的最新结算交易日为 D-1，故外盘线通常比内盘晚一天。')}


# ---------------------------------------------------------------- 写盘
def write_all(ds_list):
    meta_path = os.path.join(DATA, 'meta.json')
    order = []
    if os.path.exists(meta_path):
        try:
            with open(meta_path, encoding='utf-8') as f:
                order = [x['id'] for x in json.load(f).get('datasets', [])]
        except Exception:
            pass
    for d in ds_list:
        if d['id'] not in order:
            order.append(d['id'])
    all_ds = []
    for did in order:
        hit = next((x for x in ds_list if x['id'] == did), None)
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
        p = os.path.join(DATA, d['id'] + '.json')
        with open(p, 'w', encoding='utf-8') as f:
            json.dump(d, f, ensure_ascii=False, separators=(',', ':'))
        print('[ok] %s.json  charts=%d  asOf=%s  %.0fKB'
              % (d['id'], len(d['charts']), d['asOf'], os.path.getsize(p) / 1024))
    with open(os.path.join(DATA, 'data.js'), 'w', encoding='utf-8') as f:
        f.write('// 自动生成，勿手改。build_lc_lih_charts.py @ ' + stamp + '\n')
        f.write('window.CHART_DATA = ')
        json.dump({'updated': stamp, 'datasets': all_ds}, f,
                  ensure_ascii=False, separators=(',', ':'))
        f.write(';\n')
    print('[ok] data.js datasets=%d' % len(all_ds))
    meta = {'updated': stamp,
            'datasets': [{'id': d['id'], 'name': d['name'],
                          'charts': len(d['charts']), 'asOf': d['asOf']}
                         for d in all_ds]}
    with open(meta_path, 'w', encoding='utf-8') as f:
        json.dump(meta, f, ensure_ascii=False, indent=1)
    print('[ok] meta.json datasets=%d' % len(meta['datasets']))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--check', action='store_true')
    ap.add_argument('--src', default=SRC)
    args = ap.parse_args()
    wb = openpyxl.load_workbook(args.src, data_only=True)
    try:
        s = load(wb)
        ds_list = [build_price(s['price']), build_capacity(s['cap']),
                   build_output(s['out']), build_inventory(s['inv']),
                   build_cost(s['cost']), build_ratio(s['price'], s['cost'])]
    finally:
        wb.close()
    for ds in ds_list:
        print('\n== %s (%s) asOf=%s 图=%d' %
              (ds['name'], ds['id'], ds['asOf'], len(ds['charts'])))
        for c in ds['charts']:
            n0 = sum(1 for v in c['series'][0]['data'] if v is not None)
            print('   [%s] %-34s 年=%s 主系列非空=%d table=%s' %
                  (c['group'], c['title'], ','.join(x['name'] for x in c['series']),
                   n0, 'Y' if c.get('table') else '-'))
    if args.check:
        return
    write_all(ds_list)


if __name__ == '__main__':
    main()
