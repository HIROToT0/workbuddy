# -*- coding: utf-8 -*-
"""检测报告生成：从已生成的记录 docx 反读逐点数据，保证报告=记录。"""
import copy
import math
import os
import shutil

import docx
from docx.oxml.ns import qn

import record_layout as layout
from record import grid_map, safe_name

PER_PAGE = 5
R_PT0 = 9
RPT_HEAD_ROW = 8
RPT_HEAD_COLS = {4: 'report_id', 10: 'max_dry', 16: 'best_water'}


def tctext(tc):
    return ''.join(t.text or '' for t in tc.iter(qn('w:t'))).strip()


def cell(trs, ri, col):
    for c, span, tc in grid_map(trs[ri - 1]):
        if c <= col < c + span:
            return tc
    return None


def set_text(tc, text, size=None):
    if tc is None:
        return
    ps = tc.findall(qn('w:p'))
    if not ps:
        return
    p = ps[0]
    runs = p.findall(qn('w:r'))
    if not runs:
        r = p.makeelement(qn('w:r'), {})
        rPr = r.makeelement(qn('w:rPr'), {})
        rPr.append(rPr.makeelement(qn('w:sz'), {qn('w:val'): str(size or 18)}))
        r.append(rPr)
        t = r.makeelement(qn('w:t'), {})
        t.text = str(text)
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        r.append(t); p.append(r)
        return
    first = True
    for r in runs:
        t = r.find(qn('w:t'))
        if t is None:
            continue
        t.text = str(text) if first else ''
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        rPr = r.find(qn('w:rPr'))
        if rPr is None:
            rPr = r.makeelement(qn('w:rPr'), {}); r.insert(0, rPr)
        color = rPr.find(qn('w:color'))
        if color is None:
            color = rPr.makeelement(qn('w:color'), {}); rPr.append(color)
        color.set(qn('w:val'), '000000')
        if size:
            for tag in ('w:sz', 'w:szCs'):
                el = rPr.find(qn(tag))
                if el is None:
                    el = rPr.makeelement(qn(tag), {}); rPr.append(el)
                el.set(qn('w:val'), str(size))
        first = False


def clear_text(tc):
    if tc is None:
        return
    for t in tc.iter(qn('w:t')):
        t.text = ''
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')


def read_points(record_path):
    """按测点序号从记录反读 7 字段"""
    d = docx.Document(record_path)
    pts = {}
    for tbl in d.tables:
        trs = tbl._tbl.findall(qn('w:tr'))
        for p in range(layout.PER_PAGE):
            pc = layout.PT_COL[p]
            seq = tctext(cell(trs, 7, pc))
            coord = tctext(cell(trs, 8, pc))
            if not seq.isdigit() or not coord:
                continue
            pts[int(seq)] = {
                'seq': int(seq), 'coord': coord,
                'elev': tctext(cell(trs, 9, pc)),
                'wet': tctext(cell(trs, 16, pc)),
                'wavg': tctext(cell(trs, 24, pc)),
                'dry': tctext(cell(trs, 25, pc)),
                'k': tctext(cell(trs, 26, pc)),
            }
    return [pts[i] for i in sorted(pts)]


def page_size(n):
    """n%5==1 时改 4 点均分，避免末页只剩1点撑页"""
    return 4 if n > 0 and n % PER_PAGE == 1 else PER_PAGE


def _page_break_before(p):
    pPr = p.find(qn('w:pPr'))
    if pPr is None:
        pPr = p.makeelement(qn('w:pPr'), {}); p.insert(0, pPr)
    if pPr.find(qn('w:pageBreakBefore')) is not None:
        return
    pPr.append(pPr.makeelement(qn('w:pageBreakBefore'), {}))


def make_pages(doc, npages):
    body = doc.element.body
    children = list(body)
    tbl_idx = next(i for i, ch in enumerate(children) if ch.tag == qn('w:tbl'))
    tmpl = [children[tbl_idx - 2], children[tbl_idx - 1], children[tbl_idx]]
    sect = next((ch for ch in children if ch.tag == qn('w:sectPr')), None)
    for ch in list(body):
        body.remove(ch)
    pages = []
    for i in range(npages):
        pages.append(list(tmpl) if i == 0 else [copy.deepcopy(x) for x in tmpl])
    for i, pg in enumerate(pages):
        for ch in pg:
            body.append(ch)
        if i < npages - 1:
            _page_break_before(pages[i + 1][0])
    if sect is not None:
        body.append(sect)
    return pages


def clear_number(paragraph):
    for r in paragraph.findall(qn('w:r')):
        for t in r.findall(qn('w:t')):
            t.text = ''
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    runs = paragraph.findall(qn('w:r'))
    if runs:
        t0 = runs[0].find(qn('w:t'))
        if t0 is None:
            t0 = runs[0].makeelement(qn('w:t'), {})
            t0.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            runs[0].append(t0)
        t0.text = '有见证检测                                                     报告编号:'


def compact(doc):
    for t in doc.tables:
        for tr in t._tbl.findall(qn('w:tr')):
            trPr = tr.find(qn('w:trPr'))
            th = trPr.find(qn('w:trHeight')) if trPr is not None else None
            if th is None:
                continue
            v = int(th.get(qn('w:val')))
            if v >= 800:    th.set(qn('w:val'), '420')
            elif v >= 480:  th.set(qn('w:val'), '320')
            elif v >= 390:  th.set(qn('w:val'), '300')
            elif v >= 340:  th.set(qn('w:val'), '280')
    sect = doc.element.body.find(qn('w:sectPr'))
    pg = sect.find(qn('w:pgMar')) if sect is not None else None
    if pg is not None:
        pg.set(qn('w:top'), '600')
        pg.set(qn('w:bottom'), '600')


def build_report(job, pm, base_doc, record_path, out_dir):
    pts = read_points(record_path)
    psize = page_size(len(pts))
    npages = max(1, math.ceil(len(pts) / psize))
    dst = os.path.join(out_dir, f'报告_{job["seq"]:02d}_{safe_name(job["elev"])}.docx')
    shutil.copyfile(base_doc, dst)
    d = docx.Document(dst)
    pages = make_pages(d, npages)
    head_vals = {
        4: pm.report_id,
        10: f'{pm.max_dry:g}g/cm3',
        16: f'{pm.best_water:g}%',
    }
    for pi, (p_title, p_num, tbl) in enumerate(pages):
        clear_number(p_num)   # 标题保持底稿原样，不加页码
        trs = tbl.findall(qn('w:tr'))
        set_text(cell(trs, 5, 4), job['part'],
                 size=14 if len(job['part']) > 34 else 16)
        set_text(cell(trs, 7, 10), f'≥ {job["dpct"]} %')
        for col, val in head_vals.items():
            set_text(cell(trs, RPT_HEAD_ROW, col), val)
        page_pts = pts[pi * psize:(pi + 1) * psize]
        for i in range(PER_PAGE):
            tr = trs[R_PT0 - 1 + i]
            if i >= len(page_pts):
                for col in (1, 2, 6, 9, 12, 15, 18):
                    clear_text(cell(trs, R_PT0 + i, col))
                if i == len(page_pts):
                    set_text(cell(trs, R_PT0 + i, 2), '以下空白')
                continue
            p = page_pts[i]
            ri = R_PT0 + i
            set_text(cell(trs, ri, 1), str(p['seq']))
            set_text(cell(trs, ri, 2), p['coord'], size=16)
            set_text(cell(trs, ri, 6), p['elev'], size=16)
            set_text(cell(trs, ri, 9), p['wet'])
            set_text(cell(trs, ri, 12), p['wavg'])
            set_text(cell(trs, ri, 15), p['dry'])
            set_text(cell(trs, ri, 18), p['k'])
        # 统计行、结论、备注保持底稿原样
    compact(d)
    d.save(dst)
    return dst, npages
