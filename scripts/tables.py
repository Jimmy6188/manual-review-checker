#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tables.py — 表格核对线索（只提供线索，不替代人工判断）。

用法:
    python tables.py <file.pdf> [-o tables.json] [--md tables.md]
    python tables.py <file.pdf> --spread on|off

做什么:
    用 PyMuPDF 的 find_tables() 识别每页表格，逐格取值后给出三类线索:
      1. 空单元格：行有项目名、列有表头、该格为空（如保养表的里程栏空白）
      2. 占位单元格：格内含 XXX / XX / 占位
      3. 表格清单：每张表的行列数与内容，供核对参数表、保养表、胎压表
    不判定对错，不出报告；结论仍按 SKILL.md 第 4 步定级、按第 3 步目视复核。

依赖: pymupdf（find_tables 需 PyMuPDF >= 1.23；本技能要求 2.x）
"""
import argparse
import json
import os
import re
import sys

try:
    import pymupdf
except ImportError:  # 兼容旧版
    import fitz as pymupdf

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _common import guess_offset, load_pages, open_pages_doc, spread_note

PLACEHOLDER = re.compile(r'(占位|X{2,})')
# 不参与「空单元格」判定的列：自由文本列与图标列（空是常态，报了全是噪声）
EXEMPT_HEADER = re.compile(r'(备注|说明|图标|图示|图片|照片|示意图|^图$|^注$)')
# 目录/索引页的引导线表格不算数据表
TOC_LEADER = re.compile(r'(\.{4,}|…{2,})')


def _clean(v):
    if v is None:
        return ''
    return re.sub(r'[ \t\u3000\u00a0]+', ' ', str(v)).strip()


def _header_rows(rows):
    """表头占前 1–2 行，返回 (表头行数, 各列列名)。

    两行表头时真列名常在第二行（跨列表头「保养间隔(…)」在第一行，
    月份 / km / 备注 在第二行）；但有的表第一行就是表头、第二行是数据。
    按「短文本格数」打分：短标签多的那行当主表头，缺的列再回填另一行。
    """
    nhead = 1 if len(rows) == 1 else 2
    cand = rows[:nhead]

    def score(r):
        return sum(1 for c in r if c and len(c) <= 8 and not re.search(r'[。；;，,]', c))

    primary = max(range(len(cand)), key=lambda i: score(cand[i]))
    order = [primary] + [i for i in range(len(cand)) if i != primary]
    heads = {}
    for c in range(max((len(r) for r in cand), default=0)):
        for i in order:
            r = cand[i]
            if c < len(r) and r[c]:
                heads[c] = r[c]
                break
    return primary + 1, heads


def _row_label(row):
    """行项目名：前两列里取第一个长度 >= 2 的文本（跳过 ■ ▲ ● 等标记符）。"""
    for c in row[:2]:
        if len(c) >= 2:
            return c
    return next((c for c in row if c), '')


def analyze_table(t):
    """返回一张表的行、列、表头与空单元格/占位线索。

    空单元格只报「该列整体是填写的、该行有项目名、这格却空着」的情况：
    图标列（文字层为空）、备注/说明列（自由文本，空是常态）、
    整体大半为空的列、合并跨列（无独立格框）一律不报，避免刷屏。
    """
    rows = [[_clean(c) for c in (row or [])] for row in t.extract()]
    cols = max((len(r) for r in rows), default=0)
    for r in rows:
        while len(r) < cols:
            r.append('')
    # 每个位置是否有独立格框：合并跨列的位置为 None（如故障表末行说明横跨两列）
    present = []
    for row in getattr(t, 'rows', []) or []:
        cells = getattr(row, 'cells', None) or []
        present.append([c is not None for c in cells])
    nhead, heads = _header_rows(rows)
    # 数据行：有项目名、且不是整行只剩一个分组名的分组行（如「制动」「车轮」）
    data_rows = []
    for ri in range(nhead, len(rows)):
        row = rows[ri]
        label = _row_label(row)
        if not label:
            continue
        if sum(1 for c in row if c) <= 1:
            continue  # 分组/分节行
        data_rows.append((ri, row, label))
    # 各列填写率：大半为空的列（图标列）不参与空单元格判定
    fill = {}
    for ci in range(cols):
        vals = [1 for _, row, _ in data_rows if row[ci] != '']
        fill[ci] = len(vals) / float(len(data_rows)) if data_rows else 0.0
    empty, ph = [], []
    for ri, row, label in data_rows:
        for ci in range(1, cols):
            cell = row[ci]
            colh = heads.get(ci, '')
            if cell != '' and PLACEHOLDER.search(cell):
                ph.append({'row': ri + 1, 'col': ci + 1,
                           'row_label': label[:40], 'col_header': colh[:24],
                           'text': cell[:60]})
            elif (cell == '' and colh and fill.get(ci, 0) >= 0.6
                  and not EXEMPT_HEADER.search(colh)
                  and ri < len(present) and ci < len(present[ri])
                  and present[ri][ci]):
                empty.append({'row': ri + 1, 'col': ci + 1,
                              'row_label': label[:40], 'col_header': colh[:24]})
    return {'rows': len(rows), 'cols': cols,
            'header': [heads.get(c, '') for c in range(cols)],
            'empty_cells': empty, 'placeholders': ph, 'data': rows}


def to_markdown(tables):
    out = []
    for tb in tables:
        out.append('### p%s 表%d（%d×%d）' % (tb['printed_page'], tb['index'],
                                           tb['rows'], tb['cols']))
        rows = tb['data']
        if not rows:
            out.append('（空）\n')
            continue
        head = rows[0]
        out.append('| ' + ' | '.join(x.replace('|', '\\|') for x in head) + ' |')
        out.append('|' + '---|' * len(head))
        for r in rows[1:]:
            out.append('| ' + ' | '.join(x.replace('|', '\\|').replace('\n', '<br>')
                                         for x in r) + ' |')
        out.append('')
    return '\n'.join(out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('pdf')
    ap.add_argument('-o', '--out', default='tables.json')
    ap.add_argument('--md', default=None, help='另存一份 Markdown 预览（可选）')
    ap.add_argument('--spread', choices=['auto', 'on', 'off'], default='auto',
                    help='跨页版式处理：auto 自动判定（默认）/ on 强制拆页 / off 不拆')
    ap.add_argument('--all', action='store_true',
                    help='同时列出单格文本框（警示框等，默认跳过）')
    args = ap.parse_args()

    doc, docinfo = open_pages_doc(args.pdf, spread=args.spread)
    pages = load_pages(doc)
    offset, votes = guess_offset(pages)
    total = doc.page_count
    body_pages = max(total - offset, 1)

    tables, skipped = [], 0
    for i, page in enumerate(doc):
        printed = i + 1 - offset
        try:
            found = page.find_tables()
        except Exception:
            continue
        idx = 0
        for t in getattr(found, 'tables', []):
            tb = analyze_table(t)
            if tb['rows'] < 2 or tb['cols'] < 2:
                skipped += 1
                if not args.all:
                    continue
            if printed < 1:
                continue  # 封面/前置页（目录）不参与表格核对
            n_lead = sum(1 for r in tb['data'] for c in r if TOC_LEADER.search(c))
            if n_lead >= max(2, len(tb['data']) // 2):
                skipped += 1
                continue  # 目录/索引引导线表格
            idx += 1
            tb['printed_page'] = printed
            tb['index'] = idx
            tables.append(tb)

    n_empty = sum(len(t['empty_cells']) for t in tables)
    n_ph = sum(len(t['placeholders']) for t in tables)
    data = {
        'file': os.path.abspath(args.pdf),
        'pages_pdf': total,
        'pages_pdf_source': docinfo.get('source_pages', total),
        'spread': docinfo.get('spread', False),
        'offset': offset,
        'offset_votes': votes,
        'printed_range': '1-%d' % body_pages,
        'summary': {'tables': len(tables),
                    'pages_with_tables': sorted({t['printed_page'] for t in tables
                                                 if t['printed_page'] >= 1}),
                    'empty_cells': n_empty, 'placeholder_cells': n_ph,
                    'single_cell_boxes_skipped': skipped},
        'tables': tables,
    }
    with open(args.out, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    if args.md:
        with open(args.md, 'w', encoding='utf-8') as f:
            f.write(to_markdown(tables))

    print('文件: %s' % os.path.basename(args.pdf))
    note = spread_note(docinfo)
    if note:
        print(note)
    print('表格: %d 张（跳过单格文本框 %d 个）| 印刷页码偏移: %d | 正文页码: 1-%d'
          % (len(tables), skipped, offset, body_pages))
    print('空单元格: %d 处' % n_empty)
    for t in tables:
        for e in t['empty_cells']:
            print('   p%s 表%d 第%d行 行「%s」列「%s」为空'
                  % (t['printed_page'], t['index'], e['row'],
                     e['row_label'], e['col_header']))
    print('占位单元格: %d 处' % n_ph)
    for t in tables:
        for e in t['placeholders']:
            print('   p%s 表%d 第%d行 行「%s」列「%s」：%s'
                  % (t['printed_page'], t['index'], e['row'],
                     e['row_label'], e['col_header'], e['text']))
    print('→ %s' % os.path.abspath(args.out))
    if args.md:
        print('→ %s' % os.path.abspath(args.md))
    print('   以上仅为线索：空单元格/占位是否成问题按第 4 步定级；'
          '版式类结论仍须按第 3 步目视复核。')


if __name__ == '__main__':
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass
    main()
