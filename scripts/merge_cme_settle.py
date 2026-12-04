# -*- coding: utf-8 -*-
"""把 fetch_cme_settle.py 抓到的 scratch_cdp_result.json 合并进 data/cme_lth_settle.json。

无人值守专用。要点（2026-12-04 踩坑固化）：
  1. raw 的 key 是 "JUN 27"（带空格），settle 里是 "JUN27"（无空格）；
  2. CME 页面下拉只保留最近约 5 个交易日，滚出下拉的历史日必须保留；
  3. 重叠交易日逐值校验，不一致直接拒绝写盘（口径变了要人工看）；
  4. 备份放 shot/，绝不放 data/（下游 build 会遍历 data/ 下所有 json）。

用法：
  python merge_cme_settle.py            # 校验 + 合并 + 写盘
  python merge_cme_settle.py --dry-run  # 只校验，不写盘
"""
import os
import sys
import json
import shutil
import datetime

try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SETTLE = os.path.join(BASE, 'data', 'cme_lth_settle.json')
RAW = os.path.join(BASE, 'scratch_cdp_result.json')
SHOT = os.path.join(BASE, 'shot')
DEFAULT_MMAP = {'6': 'JUN27', '7': 'JUL27', '8': 'AUG27',
                '9': 'SEP27', '10': 'OCT27', '11': 'NOV27'}


def iso(d):
    """'12/03/2026' -> '2026-12-03'"""
    m, dd, y = d.split('/')
    return '%s-%s-%s' % (y, m, dd)


def rkey(code):
    """'JUN27' -> 'JUN 27'（CME 页面 raw key 带空格）"""
    return code[:3] + ' ' + code[3:]


def main():
    dry = '--dry-run' in sys.argv
    old = json.load(open(SETTLE, encoding='utf-8'))
    raw = json.load(open(RAW, encoding='utf-8'))
    mmap = old.get('month_map') or DEFAULT_MMAP
    codes = list(mmap.values())

    incoming = {}
    for d, obj in raw.items():
        data = obj.get('data') or {}
        vals = {}
        for code in codes:
            v = data.get(rkey(code))
            if v in (None, ''):
                continue
            try:
                vals[code] = float(v)
            except (TypeError, ValueError):
                pass
        if vals:
            incoming[iso(d)] = vals

    conflicts = []
    for k, v in incoming.items():
        ov = old['settle'].get(k)
        if not ov:
            continue
        bad = [(c, ov.get(c), v[c]) for c in v if ov.get(c) != v[c]]
        if bad:
            conflicts.append((k, bad))
    if conflicts:
        print('[FATAL] 重叠交易日数值冲突，拒绝合并（请人工核查 CME 页面）：')
        for k, bad in conflicts:
            print('  ', k, bad)
        sys.exit(2)

    added = sorted(k for k in incoming if k not in old['settle'])
    dates = sorted(raw.keys(), key=lambda s: (s[6:], s[0:2], s[3:5]))
    lu = (raw.get(dates[-1]) or {}).get('lastUpdated') if dates else None
    print('[ok] 本次抓取 %d 个交易日；重叠校验通过；新增 %d 个 %s'
          % (len(raw), len(added), added))
    if dry:
        print('[dry-run] 未写盘。lastUpdated=', lu)
        return

    os.makedirs(SHOT, exist_ok=True)
    bak = os.path.join(SHOT, 'cme_lth_settle_bak_'
                       + datetime.datetime.now().strftime('%Y%m%d_%H%M%S') + '.json')
    shutil.copy(SETTLE, bak)
    for k, v in incoming.items():
        old['settle'].setdefault(k, {}).update(v)
    if lu:
        old['lastUpdated'] = lu
    old['fetched'] = datetime.datetime.now().isoformat(timespec='seconds')
    with open(SETTLE, 'w', encoding='utf-8') as f:
        json.dump(old, f, ensure_ascii=False, indent=2)
    print('[ok] 写盘 %s；累计交易日 %d；备份 %s'
          % (SETTLE, len(old['settle']), bak))


if __name__ == '__main__':
    main()
