# -*- coding: utf-8 -*-
"""记录表格构建器 v2 (skill 版) —— 分页方案。

背景：
  v1 用「克隆原生点位组」的方式横向扩展表格，24 点需要 73 网格列，
  总宽可达 41.8cm，远超 A4 版心 19cm，Word 渲染时强制压缩导致文字错乱；
  且 need = 点数-6 为负数（≤6 点时）会把结论/备注行 span 改成 7、宽度改成负值。
  故本版放弃横向扩展，改为：每页最多 6 个测点（模板原生 19 列 / 19cm 不变），
  超出部分另起一页（复制整页模板元素并插入分页符）。

同时修正：
  * 盒区列映射 —— 第4/5点的两个盒列实际是 (c12,c13) 与 (c15,c16)，v1 误用 (c13,c14)/(c16,c17)
  * 清空模板自带的红色示例数据（否则每份记录都带样例残留）
  * 写入文字统一为黑色（模板示例数据是红字）
"""
import copy
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

PER_PAGE = 6

# ---- 底稿网格映射（原生 19 列）----
# 测点区(行7-16)与汇总行(行24-26)：tc 索引 1..6 为 6 个点位组
PT_TC = [1, 2, 3, 4, 5, 6]
PT_COL = [4, 6, 9, 12, 15, 18]
# 行24「平均值(%)」行结构特殊：tc#0=vMerge续, tc#1=标签"平均值(%)", tc#2..7 才是 6 个点位组
ROW24_PT_TC = [2, 3, 4, 5, 6, 7]
# 盒区(行17-23)：tc 索引 2..13 为 12 个盒格（6 点 × 2 盒）
BOX_TC = list(range(2, 14))
BOX_COL = [4, 5, 6, 8, 9, 11, 12, 13, 15, 16, 18, 19]
# 每点的两个盒（BOX_TC 内的下标）
BOX_PAIR = [(0, 1), (2, 3), (4, 5), (6, 7), (8, 9), (10, 11)]

# ---- 行号（1-based）----
R_SEQ, R_POS, R_ELEV = 7, 8, 9
R_CONE, R_WETMASS, R_BEFORE, R_AFTER = 10, 11, 12, 13
R_ROUGH, R_VOL, R_WETD = 14, 15, 16
R_BOXNO, R_BOXM, R_BOXW, R_BOXD, R_WATER, R_DRYSOIL, R_W = 17, 18, 19, 20, 21, 22, 23
R_WAVG, R_DRY, R_K = 24, 25, 26
R_CONCL, R_NOTE = 29, 30
R_PART, R_DESIGN = 1, 3          # 顶部：工程部位 / 设计要求 所在行


def _text(tc):
    return ''.join(t.text or '' for t in tc.iter(qn('w:t')))


def _set_black(r):
    rPr = r.find(qn('w:rPr'))
    if rPr is None:
        rPr = r.makeelement(qn('w:rPr'), {})
        r.insert(0, rPr)
    color = rPr.find(qn('w:color'))
    if color is None:
        color = rPr.makeelement(qn('w:color'), {})
        rPr.append(color)
    color.set(qn('w:val'), '000000')
    hl = rPr.find(qn('w:highlight'))
    if hl is not None:
        rPr.remove(hl)


def set_text(tc, text, black=True, size=None):
    """写入单元格文本（保留原格式），可选统一为黑色 / 指定字号(半点)"""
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
        rPr.append(rPr.makeelement(qn('w:szCs'), {qn('w:val'): str(size or 18)}))
        if black:
            c = rPr.makeelement(qn('w:color'), {qn('w:val'): '000000'})
            rPr.append(c)
        r.append(rPr)
        t = r.makeelement(qn('w:t'), {})
        t.text = str(text)
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        r.append(t)
        p.append(r)
        return
    first = True
    for r in runs:
        t = r.find(qn('w:t'))
        if t is None:
            continue
        t.text = str(text) if first else ''
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        if black:
            _set_black(r)
        if size:
            rPr = r.find(qn('w:rPr'))
            if rPr is None:
                rPr = r.makeelement(qn('w:rPr'), {}); r.insert(0, rPr)
            for tag in ('w:sz', 'w:szCs'):
                el = rPr.find(qn(tag))
                if el is None:
                    el = rPr.makeelement(qn(tag), {}); rPr.append(el)
                el.set(qn('w:val'), str(size))
        first = False


def clear_text(tc):
    """清空单元格内容但保留结构"""
    if tc is None:
        return
    for t in tc.iter(qn('w:t')):
        t.text = ''
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')


def tighten_page(doc):
    """收紧上下页边距，为表格+签名行留出余量（否则签名行会被挤到下一页）"""
    sect = doc.element.body.find(qn('w:sectPr'))
    if sect is None:
        return
    pgMar = sect.find(qn('w:pgMar'))
    if pgMar is None:
        return
    pgMar.set(qn('w:top'), '1000')      # 2.30cm → 1.76cm
    pgMar.set(qn('w:bottom'), '500')    # 1.20cm → 0.88cm
    pgMar.set(qn('w:footer'), '450')    # 页脚距 0.79cm（须小于下边距）


def tighten_sign(p_sign):
    """压缩「校核人/主要检测人」段：字号 10pt、行距固定 13pt、前后间距 0"""
    pPr = p_sign.find(qn('w:pPr'))
    if pPr is None:
        pPr = p_sign.makeelement(qn('w:pPr'), {})
        p_sign.insert(0, pPr)
    sp = pPr.find(qn('w:spacing'))
    if sp is None:
        sp = pPr.makeelement(qn('w:spacing'), {})
        pPr.append(sp)
    sp.set(qn('w:before'), '0')
    sp.set(qn('w:after'), '0')
    sp.set(qn('w:line'), '260')
    sp.set(qn('w:lineRule'), 'exact')
    for r in p_sign.findall(qn('w:r')):
        rPr = r.find(qn('w:rPr'))
        if rPr is None:
            rPr = r.makeelement(qn('w:rPr'), {})
            r.insert(0, rPr)
        for tag in ('w:sz', 'w:szCs'):
            el = rPr.find(qn(tag))
            if el is None:
                el = rPr.makeelement(qn(tag), {})
                rPr.append(el)
            el.set(qn('w:val'), '20')


def _set_page_break_before(p):
    """给段落加「段前分页」属性（w:pageBreakBefore）。
    比插入 w:br 分页符干净：不会产生空白页，也不会在段落里留下多余 run。"""
    pPr = p.find(qn('w:pPr'))
    if pPr is None:
        pPr = p.makeelement(qn('w:pPr'), {})
        p.insert(0, pPr)
    if pPr.find(qn('w:pageBreakBefore')) is not None:
        return
    el = pPr.makeelement(qn('w:pageBreakBefore'), {})
    # 按 CT_PPr schema 顺序：pStyle 之后、keepNext 之前
    anchor = None
    for tag in ('w:keepNext', 'w:keepLines'):
        anchor = pPr.find(qn(tag))
        if anchor is not None:
            break
    if anchor is not None:
        anchor.addprevious(el)
    else:
        pStyle = pPr.find(qn('w:pStyle'))
        if pStyle is not None:
            pStyle.addnext(el)
        else:
            pPr.insert(0, el)


def row_tcs(tr):
    return tr.findall(qn('w:tc'))


def make_pages(doc, npages):
    """把底稿重排为 npages 页：每页 = 标题段 + 编号段 + 表格 + 校核人段，页间插分页符"""
    body = doc.element.body
    children = list(body)
    tbl_idx = None
    for i, ch in enumerate(children):
        if ch.tag == qn('w:tbl'):
            tbl_idx = i
            break
    assert tbl_idx is not None, '底稿中未找到表格'
    # 模板页元素：表格前一个标题段 + 编号段，表格本身，后一个校核人段
    tmpl = [children[tbl_idx - 2], children[tbl_idx - 1], children[tbl_idx]]
    sectPr = None
    for ch in children:
        if ch.tag == qn('w:sectPr'):
            sectPr = ch
    for ch in list(body):
        body.remove(ch)
    pages = []
    for i in range(npages):
        if i == 0:
            pages.append(list(tmpl))
        else:
            pages.append([copy.deepcopy(x) for x in tmpl])
    for i, pg in enumerate(pages):
        for ch in pg:
            body.append(ch)
        # 下一页的标题段加「段前分页」，避免产生空白页
        if i < npages - 1:
            _set_page_break_before(pages[i + 1][0])
    if sectPr is not None:
        body.append(sectPr)
    return pages


def compact_rows(tbl, target=330):
    """压缩表格固定行高：模板有 15 行 exact 369(18.45pt)，统一压到 330(16.5pt)，
    合计省出约 29pt，保证「备注 + 签名」两行能留在同一页。"""
    n = 0
    for tr in tbl.findall(qn('w:tr')):
        trPr = tr.find(qn('w:trPr'))
        if trPr is None:
            continue
        th = trPr.find(qn('w:trHeight'))
        if th is None:
            continue
        try:
            val = int(th.get(qn('w:val')))
        except (TypeError, ValueError):
            continue
        if val >= 369:
            th.set(qn('w:val'), str(target))
            n += 1
    return n


def append_sign_row(tbl, sign_text='校核人:', sign_text2='主要检测人:'):
    """在表格末尾追加「校核人 / 主要检测人」签名行。
    原来它是一个独立段落，遇到超长部位描述把表格撑高时，
    签名段会单独被挤到下一页（形成几乎空白的页）。并入表格后签名永远紧跟表格。"""
    trs = tbl.findall(qn('w:tr'))
    if len(trs) < R_NOTE:
        return
    tr = copy.deepcopy(trs[R_NOTE - 1])          # 复用备注行的 tc 结构与样式
    tcs = tr.findall(qn('w:tc'))
    set_text(tcs[0], sign_text, size=18)
    set_text(tcs[1], sign_text2, size=18)
    # 行高固定 12pt，避免签名行把表格撑到下一页
    trPr = tr.find(qn('w:trPr'))
    if trPr is None:
        trPr = tr.makeelement(qn('w:trPr'), {})
        tr.insert(0, trPr)
    for h in trPr.findall(qn('w:trHeight')):
        trPr.remove(h)
    th = trPr.makeelement(qn('w:trHeight'), {qn('w:val'): '270', qn('w:hRule'): 'exact'})
    trPr.append(th)
    tbl.append(tr)


def clear_template_data(tbl):
    """清空底稿自带的红色示例数据（测点区 / 盒区 / 汇总区）"""
    trs = tbl.findall(qn('w:tr'))
    for ri in range(R_SEQ - 1, R_K):            # 行7..26
        tr = trs[ri]
        tcs = row_tcs(tr)
        if ri <= R_WETD - 1:                    # 测点区 行7-16
            idxs = PT_TC
        elif ri <= R_W - 1:                     # 盒区 行17-23
            idxs = BOX_TC
        elif ri == R_WAVG - 1:                  # 行24 平均值行
            idxs = ROW24_PT_TC
        else:                                   # 行25-26
            idxs = PT_TC
        for i in idxs:
            if i < len(tcs):
                clear_text(tcs[i])


def fill_page(tbl, page_pts, first_seq, job, page_no, npages):
    """填写一页：page_pts 为本页测点数据（最多 6 个）"""
    trs = tbl.findall(qn('w:tr'))

    # --- 顶部信息 ---
    t1 = row_tcs(trs[R_PART - 1])
    # 工程部位描述可能很长（如管道区间+多个桩号坐标），用 8pt 减少换行高度，
    # 否则该行会把表格撑高，把底部签名行挤到下一页
    set_text(t1[1], job['part'], size=16)
    t3 = row_tcs(trs[R_DESIGN - 1])
    set_text(t3[3], str(job['dpct']))
    # 设备名称及编号行文字多，压到 8pt 省出高度
    t6 = row_tcs(trs[5])
    for _i in range(1, len(t6)):
        set_text(t6[_i], ''.join(t.text or '' for t in t6[_i].iter(qn('w:t'))), size=16)

    # --- 测点区 ---
    for p in range(PER_PAGE):
        tcs = row_tcs(trs[R_SEQ - 1])
        tc = tcs[PT_TC[p]]
        if p >= len(page_pts):
            for ri in range(R_SEQ - 1, R_WETD):
                clear_text(row_tcs(trs[ri])[PT_TC[p]])
            for ri in range(R_WAVG - 1, R_K):
                tcs24 = row_tcs(trs[ri])
                clear_text(tcs24[ROW24_PT_TC[p] if ri == R_WAVG - 1 else PT_TC[p]])
            continue
        d = page_pts[p]
        seq = first_seq + p
        set_text(row_tcs(trs[R_SEQ - 1])[PT_TC[p]], str(seq))
        set_text(row_tcs(trs[R_POS - 1])[PT_TC[p]], d['coord'], size=16)
        set_text(row_tcs(trs[R_ELEV - 1])[PT_TC[p]], d['elev'])
        set_text(row_tcs(trs[R_CONE - 1])[PT_TC[p]], f"{d['cone_rough']}")
        set_text(row_tcs(trs[R_WETMASS - 1])[PT_TC[p]], f"{d['wetmass']}")
        set_text(row_tcs(trs[R_BEFORE - 1])[PT_TC[p]], f"{d['before']}")
        set_text(row_tcs(trs[R_AFTER - 1])[PT_TC[p]], f"{d['after']}")
        set_text(row_tcs(trs[R_ROUGH - 1])[PT_TC[p]], f"{d['rough']}")
        set_text(row_tcs(trs[R_VOL - 1])[PT_TC[p]], f"{d['vol']}")
        set_text(row_tcs(trs[R_WETD - 1])[PT_TC[p]], f"{d['wet']:.2f}")

        # 盒区：每点 2 盒
        b1i, b2i = BOX_PAIR[p]
        for bi, box in ((b1i, d['boxes'][0]), (b2i, d['boxes'][1])):
            set_text(row_tcs(trs[R_BOXNO - 1])[BOX_TC[bi]], box['name'])
            set_text(row_tcs(trs[R_BOXM - 1])[BOX_TC[bi]], f"{box['box']:.2f}")
            set_text(row_tcs(trs[R_BOXW - 1])[BOX_TC[bi]], f"{box['wetbox']:.2f}")
            set_text(row_tcs(trs[R_BOXD - 1])[BOX_TC[bi]], f"{box['drybox']:.2f}")
            set_text(row_tcs(trs[R_WATER - 1])[BOX_TC[bi]], f"{box['water']:.2f}")
            set_text(row_tcs(trs[R_DRYSOIL - 1])[BOX_TC[bi]], f"{box['drysoil']:.2f}")
            set_text(row_tcs(trs[R_W - 1])[BOX_TC[bi]], f"{box['w']:.1f}")

        # 汇总行
        set_text(row_tcs(trs[R_WAVG - 1])[ROW24_PT_TC[p]], f"{d['wavg']:.1f}")
        set_text(row_tcs(trs[R_DRY - 1])[PT_TC[p]], f"{d['dry']:.2f}")
        set_text(row_tcs(trs[R_K - 1])[PT_TC[p]], f"{d['k']:.1f}")

    # 未用到的盒列清空
    used = set()
    for p in range(min(PER_PAGE, len(page_pts))):
        used.update(BOX_PAIR[p])
    for bi in range(len(BOX_TC)):
        if bi in used:
            continue
        for ri in range(R_BOXNO - 1, R_W):
            clear_text(row_tcs(trs[ri])[BOX_TC[bi]])

    # 结论 / 备注
    concl = row_tcs(trs[R_CONCL - 1])
    set_text(concl[1], '已检测点压实度符合设计要求。')
    # 备注行保持模板原样（'/'），页码放在标题段


def set_page_header(p_title, page_no, npages):
    """标题段追加页码（跳过无文本的 run，如前置的分页符 run）"""
    if npages <= 1:
        return
    for r in p_title.findall(qn('w:r')):
        t = r.find(qn('w:t'))
        if t is None:
            continue
        base = t.text or ''
        t.text = f'{base}    (第 {page_no} 页 / 共 {npages} 页)'
        return


def clear_record_number(p_num):
    """清空记录编号值（保留'记录编号：'标签）"""
    runs = p_num.findall(qn('w:r'))
    first = True
    for r in runs:
        for t in r.findall(qn('w:t')):
            t.text = '' if first else ''
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        first = False
    if runs:
        for t in runs[0].findall(qn('w:t')):
            t.text = '记录编号：'
