# -*- coding: utf-8 -*-
"""
run_lc_pipeline.py — 碳酸锂下游周度「一条龙」

build（钢联 → lc_inv；SMM 三表 → lc_output / lc_cathode / lc_cell）
  → bump index.html ?v=NN
  → 推 GitHub Pages（deploy_repo.py）
  → Edge headless 出 2K 长图（默认只出「碳酸锂库存」）
  → 发微信（当前打开的会话）

注：4 个数据集每次都重建并推站（保证站点数据一致）；微信默认仍只发库存那张，
    避免同一周连发多条。要发下游图时加 --downstream（三张独立图，各带标题条）。

用法：
  python scripts/run_lc_pipeline.py                 # 全链，默认发微信（只发库存图）
  python scripts/run_lc_pipeline.py --downstream    # 另出「产量 / 正极 / 电芯」三张独立图并发送
  python scripts/run_lc_pipeline.py --downstream --stack   # 额外存一张合并图（不发）
  python scripts/run_lc_pipeline.py --no-send       # 只更新站点 + 出图
  python scripts/run_lc_pipeline.py --no-push       # 不推公网
  python scripts/run_lc_pipeline.py --no-shot       # 不出图
  python scripts/run_lc_pipeline.py --check-only    # 只试算，不落盘
  python scripts/run_lc_pipeline.py --force         # 忽略 asOf 去重，强制重跑重发
"""
import argparse
import datetime
import json
import os
import re
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PY = sys.executable
# ⚠️ 发微信必须用带 pywin32 的解释器（系统 Python312 没装 win32clipboard/win32gui，
#    直接用 PY 发会在 import 阶段崩）。构建/截图/推站仍用 PY（312，装了 openpyxl/PIL）。
SEND_PY = r'C:\Users\Administrator\.workbuddy\binaries\python\versions\3.13.12.old.29464\python.exe'
# 踩坑：send_to_wechat.py 的 print 含 emoji，GBK stdout 会 UnicodeEncodeError → 强制 utf-8
SEND_ENV = dict(os.environ, PYTHONIOENCODING='utf-8')
BUILD = os.path.join(ROOT, 'scripts', 'build_lc_inv_charts.py')
BUILD2 = os.path.join(ROOT, 'scripts', 'build_lc_downstream_charts.py')
BUILD3 = os.path.join(ROOT, 'scripts', 'build_lc_order_charts.py')
STACK = os.path.join(ROOT, 'scripts', 'stack_images.py')
SHOT = os.path.join(ROOT, 'scripts', 'shot_lithium.py')
DEPLOY = os.path.join(ROOT, 'deploy_repo.py')
SEND = r'C:\Users\Administrator\iron-ore-charts\scripts\send_to_wechat.py'
STATE = os.path.join(ROOT, 'shot', '.lc_inv_state.json')
IMG = os.path.join(ROOT, 'shot', '碳酸锂库存_长图.png')
IMG_DN = os.path.join(ROOT, 'shot', '碳酸锂下游_长图.png')

# 新能源车订单（高盛 chartbook）：**周度、月度各出一张**（2026-11-02 用户要求「月度和周度分开两张图」）。
# 同一数据集靠 ?axis= 过滤：0=周度轴（含汇总表）、1=月度轴（无汇总表，按月度口径不该套周度汇总）。
# 9 图 3 列 → 3 行；视口 1440 + scale 1.5 = 2160px 宽。
ORDER_SEGS = [
    ('lc_order', '新能源车订单 · 周度', 'shot/新能源车订单_周度_长图.png', 2300, 0, False,
     '高盛《中国新能源汽车周度图册》Exhibit 1'),
    ('lc_order', '新能源车订单 · 月度', 'shot/新能源车订单_月度_长图.png', 2100, 1, True,
     '高盛《中国新能源汽车周度图册》Exhibit 1｜周值按天分摊到自然月'),
]

# 下游三段（产量 / 正极 / 电芯）：默认各出**独立一张**（2026-10-21 用户要求「分成三张图」），
# 分别带标题条，便于在微信里单张查看；加 --stack 才额外拼一张合并图存档。
# 视口 1440（>1360 不触发塌列）+ scale 1.5 → 输出仍 2160px 宽，每张卡 440 CSS px。
DN_SEGS = [
    ('lc_output',  '碳酸锂产量', 'shot/碳酸锂产量_长图.png',  1200, '吨',  '上海有色网（SMM）周度产量'),
    ('lc_cathode', '正极材料',   'shot/正极材料_长图.png',    1400, '吨',  '上海有色网（SMM）周度产量与厂内库存'),
    ('lc_cell',    '动力电芯',   'shot/动力电芯_长图.png',     800, 'GWh', '上海有色网（SMM）动力电芯周度产量'),
]
DN_WIDTH = 1440
DN_SCALE = 1.5
REPO = 'lithium-charts'
DS_ID = 'lc_inv'

PUSH_FILES = [
    'index.html', 'README.md',
    'assets/app.js', 'assets/style.css', 'assets/vendor/echarts.min.js',
    'data/data.js', 'data/meta.json', 'data/lc_inv.json',
    'data/lc_output.json', 'data/lc_cathode.json', 'data/lc_cell.json',
    'data/lc_order.json',
    'data/lc_ore_ship.json', 'data/lc_chile_ship.json', 'data/lc_ore_inv.json',
    'data/lc_sched.json', 'data/lc_sched_bat.json', 'data/lc_sched_pos.json',
    'data/lc_sched_lc.json', 'data/lc_sched_co.json',
    'data/lc_lih_price.json', 'data/lc_lih_capacity.json', 'data/lc_lih_output.json',
    'data/lc_lih_inventory.json', 'data/lc_lih_cost.json', 'data/lc_lih_ratio.json',
    'data/cme_lth_settle.json',
    'scripts/build_lc_inv_charts.py', 'scripts/build_lc_downstream_charts.py',
    'scripts/build_lc_order_charts.py', 'scripts/build_lc_mine_charts.py',
    'scripts/build_lc_sched_charts.py', 'scripts/build_lc_lih_charts.py',
    'scripts/shot_lithium.py', 'scripts/stack_images.py',
    'scripts/run_lc_pipeline.py',
]


def run(cmd, **kw):
    print('\n$ ' + ' '.join(str(c) for c in cmd))
    r = subprocess.run([str(c) for c in cmd], **kw)
    if r.returncode != 0:
        raise SystemExit('命令失败 rc=%d: %s' % (r.returncode, cmd[1:3]))
    return r


def read_signature():
    # 4 个数据集 asOf 的组合签名。任一换期都应重发 ——
    # 否则只更新了 SMM 三表、lc_inv 没变时，会被判成「已发送」直接跳过。
    p = os.path.join(ROOT, 'data', 'meta.json')
    try:
        with open(p, encoding='utf-8') as f:
            ds = json.load(f).get('datasets', [])
        return '|'.join('%s=%s' % (d.get('id'), d.get('asOf')) for d in ds)
    except Exception:
        return None


def as_of_of(ds_id):
    p = os.path.join(ROOT, 'data', 'meta.json')
    try:
        with open(p, encoding='utf-8') as f:
            for d in json.load(f).get('datasets', []):
                if d.get('id') == ds_id:
                    return d.get('asOf')
    except Exception:
        pass
    return None


def bump_cache():
    p = os.path.join(ROOT, 'index.html')
    s = open(p, encoding='utf-8').read()
    old = sorted(set(re.findall(r'\?v=(\d+)', s)), key=int)
    if not old:
        print('[warn] index.html 无 ?v=NN，跳过 bump')
        return
    new = str(int(old[-1]) + 1)
    open(p, 'w', encoding='utf-8').write(s.replace('?v=' + old[-1], '?v=' + new))
    print('[ok] bump ?v=%s → %s' % (old[-1], new))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--no-send', action='store_true')
    ap.add_argument('--no-push', action='store_true')
    ap.add_argument('--no-shot', action='store_true')
    ap.add_argument('--check-only', action='store_true')
    ap.add_argument('--force', action='store_true')
    ap.add_argument('--downstream', action='store_true',
                    help='另出「产量 / 正极 / 电芯」三张独立长图并发送')
    ap.add_argument('--order', action='store_true',
                    help='出「新能源车订单」一张，并且只发送它（不发库存/下游图）')
    ap.add_argument('--stack', action='store_true',
                    help='额外把三张下游图拼成一张合并图存档（不单独发送）')
    args = ap.parse_args()

    # 1) build：钢联库存 + SMM 三表
    run([PY, BUILD] + (['--check'] if args.check_only else []), cwd=ROOT)
    run([PY, BUILD2] + (['--check'] if args.check_only else []), cwd=ROOT)
    run([PY, BUILD3] + (['--check'] if args.check_only else []), cwd=ROOT)
    if args.check_only:
        return

    as_of = as_of_of(DS_ID)
    sig = read_signature()
    print('\n📅 asOf =', as_of)
    print('🔖 签名 =', sig)

    st = {}
    if os.path.exists(STATE):
        try:
            st = json.load(open(STATE, encoding='utf-8'))
        except Exception:
            st = {}
    if not args.force and sig and st.get('sent_sig') == sig and not args.no_send:
        print('⏭️ 该期（%s）已发送过，跳过。需重发请加 --force' % as_of)
        return

    # 2) bump
    bump_cache()

    # 3) push
    if not args.no_push:
        env = dict(os.environ)
        # Windows 注册表里若开着 ProxyEnable（如 Clash 127.0.0.1:7897）而代理未启动，
        # urllib 会走系统代理并报 WinError 10061「目标计算机积极拒绝」→ 部署整条中断。
        # api.github.com 本来直连，这里显式禁用代理（2026-10-23 实测）。
        env['NO_PROXY'] = '*'
        env['no_proxy'] = '*'
        for k in ('HTTP_PROXY', 'HTTPS_PROXY', 'http_proxy', 'https_proxy'):
            env.pop(k, None)
        env['COMMIT_MSG'] = 'data: 碳酸锂产业链数据更新（库存至 %s）' % as_of
        run([PY, DEPLOY, REPO] + PUSH_FILES, cwd=ROOT, env=env)
    else:
        print('[skip] 不推公网')

    # 4) shot
    if not args.no_shot:
        run([PY, SHOT, '--ds', DS_ID, '--out', IMG,
             '--width', '1080', '--height', '4200', '--scale', '2',
             '--title', '碳酸锂库存'],
            cwd=ROOT)
    else:
        print('[skip] 不出图')

    # 4b) 下游三张独立图（可选；--stack 另存一张合并图）
    dn_imgs = []
    if args.downstream and not args.no_shot:
        for ds_id, name, out, h, unit, src in DN_SEGS:
            p = os.path.join(ROOT, out)
            d_asof = as_of_of(ds_id) or as_of
            run([PY, SHOT, '--ds', ds_id, '--out', p,
                 '--width', str(DN_WIDTH), '--height', str(h),
                 '--scale', str(DN_SCALE),
                 '--title', '碳酸锂产业链 · ' + name],
                cwd=ROOT)
            dn_imgs.append(p)
        if args.stack:
            run([PY, STACK, '--out', IMG_DN, '--inputs'] + dn_imgs + ['--gap', '30'],
                cwd=ROOT)

    # 4c) 新能源车订单（可选）：周度 / 月度各一张
    order_imgs = []
    if args.order and not args.no_shot:
        o_asof = as_of_of('lc_order') or as_of
        for ds_id, name, out, h, axis_idx, no_sum, src in ORDER_SEGS:
            p = os.path.join(ROOT, out)
            cmd = [PY, SHOT, '--ds', ds_id, '--out', p,
                   '--width', str(DN_WIDTH), '--height', str(h), '--scale', str(DN_SCALE),
                   '--axis', str(axis_idx),
                   '--title', '碳酸锂产业链 · ' + name]
            if no_sum:
                cmd.append('--no-sum')
            run(cmd, cwd=ROOT)
            order_imgs.append(p)

    # 5) send
    if args.no_send:
        print('\n[skip] 不发微信（--no-send）')
    else:
        if args.order:
            if not order_imgs:
                raise SystemExit('订单长图未生成')
            ok = True
            for p in order_imgs:
                if not os.path.exists(p):
                    raise SystemExit('订单长图不存在：%s' % p)
                r = subprocess.run([SEND_PY, SEND, p, '--no-countdown'], cwd=ROOT, env=SEND_ENV)
                ok = ok and (r.returncode == 0)
        else:
            if not os.path.exists(IMG):
                raise SystemExit('长图不存在：%s' % IMG)
            r = subprocess.run([SEND_PY, SEND, IMG, '--no-countdown'], cwd=ROOT, env=SEND_ENV)
            ok = (r.returncode == 0)
        if ok and args.downstream:
            for p in dn_imgs:
                if not os.path.exists(p):
                    raise SystemExit('下游图不存在：%s' % p)
                r2 = subprocess.run([SEND_PY, SEND, p, '--no-countdown'], cwd=ROOT, env=SEND_ENV)
                ok = ok and (r2.returncode == 0)
        if ok:
            st['sent_asOf'] = as_of
            st['sent_sig'] = sig
            st['sentAt'] = datetime.datetime.now().isoformat(timespec='seconds')
            os.makedirs(os.path.dirname(STATE), exist_ok=True)
            json.dump(st, open(STATE, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
            print('✅ 已发送并记账')
        else:
            print('⚠️ 微信发送未确认（rc=%d），未记账 → 下次运行会重试' % r.returncode)


if __name__ == '__main__':
    main()
