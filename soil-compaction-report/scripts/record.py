# -*- coding: utf-8 -*-
"""原始记录生成：台账 job → 数据 → Word docx。"""
import math
import os
import re
import shutil

import docx
from docx.oxml.ns import qn

import record_layout as layout
from data_gen import gen_points

INT_FIELDS = ('cone_rough', 'wetmass', 'before', 'after', 'rough', 'vol')


def grid_map(tr):
    out, c = [], 1
    for tc in tr.findall(qn('w:tc')):
        tcPr = tc.find(qn('w:tcPr'))
        gs = tcPr.find(qn('w:gridSpan')) if tcPr is not None else None
        span = int(gs.get(qn('w:val'))) if gs is not None else 1
        out.append((c, span, tc))
        c += span
    return out


def set_head(tbl, pm):
    """记录表头 6 字段（行4 col3/10/17，行5 col3/10/17）"""
    fields = [
        (4, 3, pm.tube_id),
        (4, 10, f'{pm.cone_sand:g}'),
        (4, 17, f'{pm.sand_density:g}'),
        (5, 3, pm.report_id),
        (5, 10, f'{pm.max_dry:g}'),
        (5, 17, f'{pm.best_water:g}'),
    ]
    trs = tbl.findall(qn('w:tr'))
    for row, col, val in fields:
        for c, span, tc in grid_map(trs[row - 1]):
            if c <= col < c + span:
                layout.set_text(tc, val)
                break
        else:
            raise RuntimeError(f'记录表头字段未找到 row={row} col={col}')


def fmt_coord(s):
    """OCR 坐标归一 → X<数>  Y<数>"""
    s = str(s or '')
    t = re.sub(r'[AXBY]', ' ', s, flags=re.I)
    t = re.sub(r'[=:：;；,，]', ' ', t)
    nums = re.findall(r'-?\d+(?:\.\d+)?', t)
    return f'X{nums[0]}  Y{nums[1]}' if len(nums) >= 2 else s.strip()


def build_record(job, pm, base_doc, out_dir, seed_base=20260000):
    """生成一张委托单的记录 docx，返回 (路径, 页数)"""
    pts = gen_points(seed_base + job['row'], job['elev'],
                     job['coords'], job['design'], pm)
    for p in pts:
        for k in INT_FIELDS:                 # 质量/体积整数显示
            p[k] = int(round(p[k]))
        p['coord'] = fmt_coord(p['coord'])

    n = len(pts)
    npages = max(1, math.ceil(n / layout.PER_PAGE))
    name = safe_name(job['elev'])
    dst = os.path.join(out_dir, f'记录_{job["seq"]:02d}_{name}.docx')
    shutil.copyfile(base_doc, dst)

    d = docx.Document(dst)
    layout.tighten_page(d)
    pages = layout.make_pages(d, npages)
    for i, (p_title, p_num, tbl) in enumerate(pages):
        layout.clear_template_data(tbl)
        layout.compact_rows(tbl)
        layout.append_sign_row(tbl)
        layout.clear_record_number(p_num)
        layout.set_page_header(p_title, i + 1, npages)
        layout.fill_page(tbl, pts[i * layout.PER_PAGE:(i + 1) * layout.PER_PAGE],
                         i * layout.PER_PAGE + 1, job, i + 1, npages)
        set_head(tbl, pm)
    d.save(dst)
    return dst, npages


def safe_name(s):
    s = str(s or '').strip()
    if s in ('/', '', 'None'):
        return '无标高'
    return re.sub(r'[<>:"/\\|?*]', '_', s) or '无标高'
