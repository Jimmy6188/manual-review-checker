#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""_common.py — scan.py / render.py / validate.py / tables.py 共享的
页码偏移推断与跨页版式预处理。

统一用 sort=True 提取文本并推断偏移，保证各脚本对同一 PDF 算出相同偏移，
避免 render 按印刷页码渲染时错页。

跨页版式（一个 PDF 页并排印了 2 个印刷页，如 A4 横版拼 A5 两页）：
文本层按整页抽取时，左右两页的行会交错，页脚数字也成对出现，导致
guess_offset 失效、目录偏差误报。open_pages_doc() 自动识别后把每页
按左右半页裁成两页再返回，并把书签页码同步映射过去。
"""
import re
from collections import Counter

try:
    import pymupdf
except ImportError:  # 兼容旧版
    import fitz as pymupdf

NUM_LINE = re.compile(r'^\s*(\d{1,4})\s*$')

# 跨页判定：页宽/页高 >= 2.0（两页并排）且这类页占多数。
# 纵向两页并排（如 2 张 A4 竖版拼成 420x297，宽高比 1.41）与单张 A5 横版
# 无法用比例区分，不做自动判定——需要时用 --spread on 强制拆页。
SPREAD_RATIO = 2.0
SPREAD_SHARE = 0.5


def detect_spread(doc, ratio=SPREAD_RATIO, share=SPREAD_SHARE):
    """判断 doc 是否为跨页版式。"""
    n = doc.page_count
    if n == 0:
        return False
    hits = 0
    for p in doc:
        r = p.rect
        if r.height > 0 and r.width / r.height >= ratio:
            hits += 1
    return hits >= max(1, int(n * share))


def split_spread(doc):
    """把跨页 doc 按左右半页拆成单页副本，返回新 doc。

    每页 → 左半、右半两页（顺序：原第 1 页左半、右半，原第 2 页左半、右半…）。
    书签原页码 p（1 起）映射到拆分后第 2*(p-1)+1 页（左半页）。
    """
    out = pymupdf.open()
    for pg in doc:
        r = pg.rect
        mid = r.x0 + r.width / 2.0
        for x0, x1 in ((r.x0, mid), (mid, r.x1)):
            np_ = out.new_page(width=r.width / 2.0, height=r.height)
            np_.show_pdf_page(np_.rect, doc, pg.number,
                              clip=pymupdf.Rect(x0, r.y0, x1, r.y1))
    toc = []
    texts = {}

    def _text(pno):
        if pno not in texts:
            texts[pno] = re.sub(r'[\s\u3000\u2003\u00a0]+', '',
                                out[pno - 1].get_text('text', sort=True))
        return texts[pno]

    for lvl, title, pno in doc.get_toc(simple=True):
        if not (1 <= pno <= doc.page_count):
            continue
        # 书签原指向跨页整页，落到左半还是右半不确定：按标题文字定位到具体半页
        cand = (2 * (pno - 1) + 1, 2 * (pno - 1) + 2)
        key = re.sub(r'[\s\u3000\u2003\u00a0]+', '', title)
        hit = cand[0]
        for c in cand:
            if key and key in _text(c):
                hit = c
                break
        toc.append([lvl, title, hit])
    if toc:
        try:
            out.set_toc(toc)
        except Exception:
            pass
    return out


def open_pages_doc(path, spread='auto', ratio=SPREAD_RATIO):
    """打开 PDF 并返回 (doc, info)。

    spread: 'auto' 自动判定 / 'on' 强制按跨页拆 / 'off' 不拆。
    info: {'spread': bool, 'source_pages': 原页数, 'pages': 处理后页数}
    跨页拆分得到的 doc 是内存副本，调用方负责 close()。
    """
    src = pymupdf.open(path)
    if spread == 'on':
        is_sp = True
    elif spread == 'off':
        is_sp = False
    else:
        is_sp = detect_spread(src, ratio)
    if not is_sp:
        return src, {'spread': False, 'source_pages': src.page_count,
                     'pages': src.page_count}
    out = split_spread(src)
    info = {'spread': True, 'source_pages': src.page_count,
            'pages': out.page_count}
    src.close()
    return out, info


def spread_note(info):
    """跨页处理的一行提示文案；未拆页返回空串。"""
    if not info or not info.get('spread'):
        return ''
    return ('跨页版式：原 %d 个 PDF 页各含 2 个印刷页，已按左/右半页拆为 %d 页再分析'
            '（页码按拆分后推断；如判定有误可用 --spread off 关闭）'
            % (info['source_pages'], info['pages']))


def load_pages(doc):
    """每页按坐标排序的文本（sort=True，接近视觉阅读顺序）。"""
    return [p.get_text('text', sort=True) for p in doc]


def guess_offset(pages):
    """用页脚数字反推印刷页码偏移，取众数。返回 (offset, votes)。"""
    diffs = Counter()
    for i, t in enumerate(pages):
        lines = [l.strip() for l in t.strip().split('\n') if l.strip()]
        if not lines:
            continue
        for cand in reversed(lines[-3:]):
            m = NUM_LINE.match(cand)
            if m:
                footer = int(m.group(1))
                if 1 <= footer <= len(pages):
                    diffs[(i + 1) - footer] += 1
                break
    if not diffs:
        return 0, 0
    return diffs.most_common(1)[0]
