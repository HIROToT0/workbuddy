# -*- coding: utf-8 -*-
"""记录 + 报告校验：结构、公式自洽、参数、报告与记录逐点一致。"""
import argparse
import json
import math
import os
import re
import sys

import docx
from docx.oxml.ns import qn

import record_layout as layout
from data_gen import Params
from gen_all import load_jobs
from record import grid_map, safe_name
from report import read_points, page_size


def tctext(tc):
    return ''.join(t.text or '' for t in tc.iter(qn('w:t'))).strip()


def cell(trs, ri, col):
    for c, span, tc in grid_map(trs[ri - 1]):
        if c <= col < c + span:
            return tc
    return None


def check_record(path, job, pm, box_weight):
    prob = []
    d = docx.Document(path)
    npts = len(job['coords'])
    expect_pages = max(1, math.ceil(npts / layout.PER_PAGE))
    if len(d.tables) != expect_pages:
        prob.append(f'页数{len(d.tables)}≠{expect_pages}')
    seen = 0
    for pi, t in enumerate(d.tables):
        trs = t._tbl.findall(qn('w:tr'))
        if len(trs) != 31:
            prob.append(f'p{pi+1}行数{len(trs)}≠31')
        # 表头
        head = [(4, 3, pm.tube_id), (4, 10, f'{pm.cone_sand:g}'),
                (5, 3, pm.report_id), (5, 10, f'{pm.max_dry:g}')]
        for row, col, exp in head:
            if tctext(cell(trs, row, col)) != exp:
                prob.append(f'p{pi+1}表头r{row}c{col}≠{exp}')
        for p in range(layout.PER_PAGE):
            pc = layout.PT_COL[p]
            if not tctext(cell(trs, 8, pc)):
                continue
            seen += 1
            # 整数显示
            for ri in (10, 11, 12, 13, 14, 15):
                v = tctext(cell(trs, ri, pc))
                if not re.fullmatch(r'\d+', v):
                    prob.append(f'p{pi+1}点{p+1}行{ri}非整数:{v!r}')
            dry = tctext(cell(trs, 25, pc))
            k = tctext(cell(trs, 26, pc))
            wavg = tctext(cell(trs, 24, pc))
            try:
                if abs(float(dry) / pm.max_dry * 100 - float(k)) > 0.15:
                    prob.append(f'p{pi+1}点{p+1}干密度/压实度不符')
                if float(k) < job['dpct'] - 1e-9:
                    prob.append(f'p{pi+1}点{p+1}压实度<设计')
                if not (pm.w_lo - 0.05 <= float(wavg) <= pm.w_hi + 0.05):
                    prob.append(f'p{pi+1}点{p+1}含水率越界')
            except Exception:
                prob.append(f'p{pi+1}点{p+1}数值异常')
            # 砂量自洽
            try:
                cone = float(tctext(cell(trs, 10, pc)))
                rough = float(tctext(cell(trs, 14, pc)))
                vol = float(tctext(cell(trs, 15, pc)))
                after = float(tctext(cell(trs, 13, pc)))
                if abs(cone - (pm.cone_sand + rough)) > 1e-6:
                    prob.append(f'p{pi+1}点{p+1}锥砂不自洽')
                if abs((pm.box_base - cone - after) / pm.sand_density - vol) > 1.5:
                    prob.append(f'p{pi+1}点{p+1}体积不自洽')
            except Exception:
                pass
            # 盒重
            b1, b2 = layout.BOX_PAIR[p]
            for bi in (b1, b2):
                bc = layout.BOX_COL[bi]
                name = tctext(cell(trs, 17, bc))
                bw = tctext(cell(trs, 18, bc))
                if name in box_weight and bw and abs(float(bw) - box_weight[name]) > 0.001:
                    prob.append(f'p{pi+1} {name}盒重不符')
    if seen != npts:
        prob.append(f'测点数{seen}≠{npts}')
    return prob


def check_report(path, job, pm):
    prob = []
    d = docx.Document(path)
    for par in d.paragraphs:
        if '报告编号' in par.text and re.search(r'DWYTG\d+', par.text):
            prob.append('报告编号未清空')
    expect = read_points(path.replace('报告_', '记录_'))
    psize = page_size(len(expect))
    npages = max(1, math.ceil(len(expect) / psize))
    if len(d.tables) != npages:
        prob.append(f'页数{len(d.tables)}≠{npages}')
    seen = []
    for t in d.tables:
        trs = t._tbl.findall(qn('w:tr'))
        for col, exp in ((4, pm.report_id), (10, f'{pm.max_dry:g}g/cm3'),
                         (16, f'{pm.best_water:g}%')):
            if tctext(cell(trs, 8, col)) != exp:
                prob.append(f'报告表头col{col}≠{exp}')
        for col in (1, 3, 5, 8, 11, 14, 17):
            if tctext(cell(trs, 23, col)) != '----':
                prob.append(f'统计行col{col}未留空')
        for i in range(5):
            ri = 9 + i
            seq = tctext(cell(trs, ri, 1))
            if not seq.isdigit():
                continue
            seen.append({
                'seq': int(seq),
                'coord': tctext(cell(trs, ri, 2)),
                'elev': tctext(cell(trs, ri, 6)),
                'wet': tctext(cell(trs, ri, 9)),
                'wavg': tctext(cell(trs, ri, 12)),
                'dry': tctext(cell(trs, ri, 15)),
                'k': tctext(cell(trs, ri, 18)),
            })
    if len(seen) != len(expect):
        prob.append(f'报告测点{len(seen)}≠记录{len(expect)}')
    else:
        for a, b in zip(seen, expect):
            for k in a:
                if str(a[k]) != str(b[k]):
                    prob.append(f'点{a["seq"]}{k}:报告≠记录')
                    break
    return prob


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--config', required=True)
    args = ap.parse_args()
    cfg = json.load(open(args.config, encoding='utf-8'))
    pm = Params.from_dict(cfg.get('params', {}))
    bw = json.load(open(os.path.join(os.path.dirname(__file__),
                                     'box_weight_full.json'), encoding='utf-8'))
    jobs = load_jobs(cfg['ledger'], cfg.get('folder'))
    bad = 0
    for j in jobs:
        od = os.path.join(cfg['out_root'], j['folder'])
        rp = os.path.join(od, f'记录_{j["seq"]:02d}_{safe_name(j["elev"])}.docx')
        pp = os.path.join(od, f'报告_{j["seq"]:02d}_{safe_name(j["elev"])}.docx')
        prob = check_record(rp, j, pm, bw)
        if cfg.get('make_report', True) and os.path.exists(pp):
            prob += check_report(pp, j, pm)
        if prob:
            bad += 1
            print(' ', j['seq'], prob[:5])
    print(f'检查 {len(jobs)} 份，异常 {bad} 份')


if __name__ == '__main__':
    main()
