# -*- coding: utf-8 -*-
"""灌砂法压实度记录 + 报告批量生成主入口。

用法：
  python gen_all.py --config config.json --dry-run     # 只预览
  python gen_all.py --config config.json               # 全量执行
"""
import argparse
import json
import os
import shutil
import sys

import openpyxl

from data_gen import Params
from record import build_record, safe_name
from report import build_report

HERE = os.path.dirname(os.path.abspath(__file__))


def design_pct(s):
    import re
    m = re.search(r'(\d+(?:\.\d+)?)', str(s or ''))
    if not m:
        return 94
    v = float(m.group(1))
    return int(round(v * 100)) if v <= 1 else int(round(v))


def load_jobs(ledger, folder):
    """从台账读取指定 folder 的所有委托单"""
    ws = openpyxl.load_workbook(ledger, data_only=True).active
    jobs = []
    for r in range(2, ws.max_row + 1):
        path = str(ws.cell(row=r, column=34).value or '')
        if not path or '/' not in path:
            continue
        f = path.split('/')[-2]
        if folder and f != folder:
            continue
        coords = [str(ws.cell(row=r, column=c).value)
                  for c in range(9, 33)
                  if ws.cell(row=r, column=c).value not in (None, '')]
        if not coords:
            continue
        design_raw = ws.cell(row=r, column=4).value
        jobs.append({
            'row': r,
            'seq': ws.cell(row=r, column=1).value,
            'folder': f,
            'elev': str(ws.cell(row=r, column=6).value or ''),
            'part': str(ws.cell(row=r, column=5).value or '').strip(),
            'design': design_pct(design_raw),   # 数值化百分数（如 ≥0.94 → 94）
            'dpct': design_pct(design_raw),
            'coords': coords,
        })
    return jobs


def backup(folder_dir, tag):
    parent = os.path.dirname(folder_dir)
    dst = os.path.join(parent, f'{os.path.basename(folder_dir)}_bak_{tag}')
    if os.path.exists(dst):
        return dst
    shutil.copytree(folder_dir, dst)
    return dst


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--config', required=True)
    ap.add_argument('--dry-run', action='store_true')
    args = ap.parse_args()

    cfg = json.load(open(args.config, encoding='utf-8'))
    pm = Params.from_dict(cfg.get('params', {}))
    ledger = cfg['ledger']
    folder = cfg.get('folder')                  # 空 = 全部
    out_root = cfg['out_root']
    rec_base = cfg.get('record_template', os.path.join(HERE, '记录底稿.docx'))
    rpt_base = cfg.get('report_template', os.path.join(HERE, '报告底稿.docx'))
    seed_base = int(cfg.get('seed_base', 20260000))
    do_backup = cfg.get('backup', True)
    make_rpt = cfg.get('make_report', True)

    jobs = load_jobs(ledger, folder)
    print(f'目标委托单 {len(jobs)} 张，folder={folder or "全部"}')
    print(f'击实参数：MAXDRY={pm.max_dry} 锥砂={pm.cone_sand} '
          f'含水={pm.w_lo}-{pm.w_hi} 报告号={pm.report_id}')
    if args.dry_run:
        for j in jobs[:5]:
            print('  ', j['seq'], j['folder'], j['elev'], len(j['coords']), '点')
        return

    folders = sorted({j['folder'] for j in jobs})
    if do_backup:
        for f in folders:
            d = os.path.join(out_root, f)
            if os.path.isdir(d):
                print('备份', f, '→', backup(d, cfg.get('tag', 'bak')))

    ok_r = ok_p = pages_r = pages_p = 0
    fails = []
    for j in jobs:
        out_dir = os.path.join(out_root, j['folder'])
        os.makedirs(out_dir, exist_ok=True)
        try:
            rp, npr = build_record(j, pm, rec_base, out_dir, seed_base)
            ok_r += 1; pages_r += npr
            if make_rpt:
                _, npp = build_report(j, pm, rpt_base, rp, out_dir)
                ok_p += 1; pages_p += npp
        except Exception as e:
            fails.append((j['seq'], repr(e)[:200]))
            print('  FAIL', j['seq'], repr(e)[:160])
    print(f'记录 {ok_r} 份 / {pages_r} 页；报告 {ok_p} 份 / {pages_p} 页；失败 {len(fails)}')
    for f in fails[:10]:
        print(' ', f)


if __name__ == '__main__':
    main()
