#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""build.py — 由一份 data.json 同时生成 HTML 报告与 Excel 清单。

用法:
    python build.py data.json                      # 输出到 data.json 所在目录
    python build.py data.json -o 输出目录 -n 前缀
    python build.py data.json --only html          # 只出 HTML
    python build.py data.json --only xlsx          # 只出 Excel

数据格式见 assets/report-data.example.json：
    {"meta": {...}, "items": [...], "top3": [...], "suspects": [...], "accept": [...]}

单一数据源：HTML 与 Excel 出自同一份 JSON，不会出现两处不一致。
"""
import argparse
import io
import json
import os
import re
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(os.path.dirname(HERE), 'assets', 'report-template.html')

SEV_ORDER = ['严重', '中等', '轻微', '待补', '偏离']
SEV_FILL = {
    '严重': 'FDE8E6', '中等': 'FDF3E0', '轻微': 'EAF0F8',
    '待补': 'F1F2F4', '偏离': 'F0EBF7',
}
# 中文报告字体；跨平台（macOS/Linux）部署时改为目标系统可用的中文字体，如 'PingFang SC' / 'Noto Sans CJK SC'
FONT_NAME = '微软雅黑'
HEAD_FILL = PatternFill('solid', fgColor='2C3E50')
HEAD_FONT = Font(name=FONT_NAME, size=10, bold=True, color='FFFFFF')
BODY_FONT = Font(name=FONT_NAME, size=10)
THIN = Side(style='thin', color='D9DDE3')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# (表头, 列宽, 字段, 是否自动换行)
COLS_MONO = [
    ('序号', 6, 'id', False),
    ('章节', 24, 'ch', True),
    ('严重程度', 10, 'sev', False),
    ('问题类别', 18, 'cat', True),
    ('原文位置', 18, 'loc', True),
    ('原文摘录', 42, 'quote', True),
    ('问题说明', 52, 'issue', True),
    ('修改建议', 42, 'fix', True),
    ('复核证据', 20, 'evidence', True),
]

COLS_TRANS = [
    ('序号', 6, 'id', False),
    ('章节', 20, 'ch', True),
    ('严重程度', 9, 'sev', False),
    ('问题类别', 16, 'cat', True),
    ('规则', 7, 'rule', False),
    ('译文位置', 15, 'loc', True),
    ('译文摘录', 34, 'quote', True),
    ('源文位置', 13, 'srcLoc', True),
    ('源文原文', 30, 'srcQuote', True),
    ('问题说明', 40, 'issue', True),
    ('修改建议', 34, 'fix', True),
    ('复核证据', 14, 'evidence', True),
]

CENTER_KEYS = ('id', 'sev', 'rule')

# 源文侧问题（改定稿用，不计入译文三级统计）
SRC_COLS = [
    ('序号', 6, 'id', False),
    ('源文位置', 18, 'loc', True),
    ('处理', 10, 'act', False),
    ('源文摘录', 40, 'quote', True),
    ('问题与建议', 60, 'issue', True),
]
SRC_FILL = {'必改': 'FDE8E6', '建议': 'FDF3E0', '待确认': 'F1F2F4'}

# 语言质量（L7，译文验收版）：不进主清单、不占三级统计，单列工作表供编辑回改
LQ_COLS = [
    ('序号', 6, 'id', False),
    ('章节', 22, 'ch', True),
    ('类型', 11, 'lqType', False),
    ('译文位置', 18, 'loc', True),
    ('译文摘录', 40, 'quote', True),
    ('源文原文', 36, 'srcQuote', True),
    ('建议改法', 36, 'fix', True),
]
LQ_TYPES = ('直译腔', '语法错', '搭配不当', '标点格式')
LQ_FILL = {'直译腔': 'FDF3E0', '语法错': 'FDE8E6', '搭配不当': 'FDF3E0', '标点格式': 'EAF0F8'}


def is_trans(data):
    return data.get('meta', {}).get('reviewMode') == 'translation'


def read_version():
    """读技能目录 VERSION，返回 (版本号, 发布日期)。读不到时返回空串，不阻断出件。"""
    p = os.path.join(os.path.dirname(HERE), 'VERSION')
    ver = date = ''
    try:
        with io.open(p, encoding='utf-8') as f:
            for i, line in enumerate(f):
                if i == 0:
                    parts = line.strip().split()
                    ver = parts[-1] if parts else ''
                if line.startswith('build-date:'):
                    date = line.split(':', 1)[1].strip()
    except Exception:
        pass
    return ver, date


def text_width(s):
    return sum(2 if ord(c) > 127 else 1 for c in str(s or ''))


def est_height(values, widths):
    lines = 1
    for v, w in zip(values, widths):
        n = text_width(v)
        if n:
            lines = max(lines, -(-n // max(w - 2, 4)))
    return min(max(lines * 15 + 4, 20), 200)


EVIDENCE_CATS = ('版式', '编号', '断句', '表格对齐', '图注', '目录', '格式')


def warn_evidence(items):
    """版式/结构类条目缺复核证据时只打印警告，不阻断出件。"""
    need = [it for it in items
            if any(k in str(it.get('cat', '')) for k in EVIDENCE_CATS)]
    missing = [it for it in need if not str(it.get('evidence', '')).strip()]
    if missing:
        print('警告：%d 条版式/结构类条目缺少复核证据（evidence），已照常出件，请在自评中标“存疑”。'
              % len(missing))
        for it in missing[:10]:
            print('  - %s  %s' % (it.get('loc', ''), it.get('cat', '')))
        if len(missing) > 10:
            print('  … 其余 %d 条见 data.json' % (len(missing) - 10))
    elif need:
        print('复核证据：%d 条版式/结构类条目均已填写。' % len(need))
    return len(missing)


# ---------------- Excel ----------------
def build_src_sheet(wb, data):
    """源文侧问题单独一页：给中文编辑改定稿用，不与译文三级统计混在一起。"""
    src = data.get('srcIssues', [])
    if not src:
        return None
    ws = wb.create_sheet('源文侧问题')
    meta = data.get('meta', {})
    n = len(SRC_COLS)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n)
    t = ws.cell(row=1, column=1,
                value='源文侧问题（改定稿用，不计入译文三级统计）　%s' % meta.get('srcReview', ''))
    t.font = Font(name=FONT_NAME, size=12, bold=True)
    t.alignment = Alignment(vertical='center')
    ws.row_dimensions[1].height = 26

    for i, (name, width, _, _) in enumerate(SRC_COLS, start=1):
        c = ws.cell(row=2, column=i, value=name)
        c.fill, c.font, c.border = HEAD_FILL, HEAD_FONT, BORDER
        c.alignment = Alignment(horizontal='center', vertical='center')
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.row_dimensions[2].height = 22

    widths = [w for _, w, _, _ in SRC_COLS]
    r = 3
    for i, it in enumerate(src, start=1):
        vals = []
        for _, _, key, _ in SRC_COLS:
            vals.append(i if key == 'id' else it.get(key, ''))
        for j, (v, (_, _, key, wrap)) in enumerate(zip(vals, SRC_COLS), start=1):
            c = ws.cell(row=r, column=j, value=v)
            c.font, c.border = BODY_FONT, BORDER
            c.alignment = Alignment(vertical='top', wrap_text=wrap,
                                    horizontal='center' if key in ('id', 'act') else 'left')
        fill = SRC_FILL.get(it.get('act', ''))
        if fill:
            ws.cell(row=r, column=3).fill = PatternFill('solid', fgColor=fill)
        ws.row_dimensions[r].height = est_height(vals, widths)
        r += 1

    ws.freeze_panes = 'A3'
    ws.auto_filter.ref = 'A2:%s%d' % (get_column_letter(n), r - 1)
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def build_lq_sheet(wb, data):
    """语言质量（L7）单独一页：不进主清单、不占三级统计，给编辑逐条回改用。"""
    lq = data.get('languageQuality') or []
    if not lq:
        return None
    ws = wb.create_sheet('语言质量')
    n = len(LQ_COLS)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n)
    t = ws.cell(row=1, column=1,
                value='语言质量（L7，不占三级统计、不进主清单；给建议改法，未改动原文）')
    t.font = Font(name=FONT_NAME, size=12, bold=True)
    t.alignment = Alignment(vertical='center')
    ws.row_dimensions[1].height = 26

    for i, (name, width, _, _) in enumerate(LQ_COLS, start=1):
        c = ws.cell(row=2, column=i, value=name)
        c.fill, c.font, c.border = HEAD_FILL, HEAD_FONT, BORDER
        c.alignment = Alignment(horizontal='center', vertical='center')
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.row_dimensions[2].height = 22

    widths = [w for _, w, _, _ in LQ_COLS]
    r = 3
    for i, it in enumerate(lq, start=1):
        vals = []
        for _, _, key, _ in LQ_COLS:
            vals.append(i if key == 'id' else it.get(key, ''))
        for j, (v, (_, _, key, wrap)) in enumerate(zip(vals, LQ_COLS), start=1):
            c = ws.cell(row=r, column=j, value=v)
            c.font, c.border = BODY_FONT, BORDER
            c.alignment = Alignment(vertical='top', wrap_text=wrap,
                                    horizontal='center' if key in ('id', 'lqType') else 'left')
        fill = LQ_FILL.get(it.get('lqType', ''))
        if fill:
            ws.cell(row=r, column=3).fill = PatternFill('solid', fgColor=fill)
        ws.row_dimensions[r].height = est_height(vals, widths)
        r += 1

    ws.freeze_panes = 'A3'
    ws.auto_filter.ref = 'A2:%s%d' % (get_column_letter(n), r - 1)
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def build_xlsx(data, path):
    wb = Workbook()
    ws = wb.active
    ws.title = '问题清单'

    meta = data.get('meta', {})
    items = data.get('items', [])
    trans = is_trans(data)
    COLS = COLS_TRANS if trans else COLS_MONO

    # 标题行（合并）
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(COLS))
    sub = '%s，%s' % ('终稿' if meta.get('stage') == 'final' else '中途版', meta.get('date', ''))
    if trans:
        sub = '%s→%s，%s' % (meta.get('sourceLang', 'zh-CN'),
                             meta.get('targetLang', 'en-US'), sub)
    t = ws.cell(row=1, column=1, value='%s　（%s）' % (meta.get('title', '审校问题清单'), sub))
    t.font = Font(name=FONT_NAME, size=12, bold=True)
    t.alignment = Alignment(vertical='center')
    ws.row_dimensions[1].height = 26

    # 表头
    hr = 2
    for i, (name, width, _, _) in enumerate(COLS, start=1):
        c = ws.cell(row=hr, column=i, value=name)
        c.fill, c.font, c.border = HEAD_FILL, HEAD_FONT, BORDER
        c.alignment = Alignment(horizontal='center', vertical='center')
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.row_dimensions[hr].height = 22

    widths = [w for _, w, _, _ in COLS]
    sev_col = [k for _, _, k, _ in COLS].index('sev') + 1
    r = hr + 1
    for i, it in enumerate(items, start=1):
        row = []
        for _, _, key, _ in COLS:
            if key == 'id':
                row.append(i)
            elif key == 'issue' and it.get('flag'):
                row.append('%s（%s）' % (it.get('issue', ''), it['flag']))
            else:
                row.append(it.get(key, ''))
        for j, (v, (_, _, key, wrap)) in enumerate(zip(row, COLS), start=1):
            c = ws.cell(row=r, column=j, value=v)
            c.font, c.border = BODY_FONT, BORDER
            c.alignment = Alignment(vertical='top', wrap_text=wrap,
                                    horizontal='center' if key in CENTER_KEYS else 'left')
        sev = it.get('sev', '')
        if sev in SEV_FILL:
            ws.cell(row=r, column=sev_col).fill = PatternFill('solid', fgColor=SEV_FILL[sev])
        ws.row_dimensions[r].height = est_height(row, widths)
        r += 1

    ws.freeze_panes = 'A3'
    if r > hr + 1:
        ws.auto_filter.ref = 'A%d:%s%d' % (hr, get_column_letter(len(COLS)), r - 1)
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    # ---------------- 汇总 ----------------
    s = wb.create_sheet('汇总')
    s.column_dimensions['A'].width = 26
    s.column_dimensions['B'].width = 96

    def head(row, title):
        c = s.cell(row=row, column=1, value=title)
        c.font = Font(name=FONT_NAME, size=11, bold=True, color='FFFFFF')
        c.fill = HEAD_FILL
        c.alignment = Alignment(vertical='center')
        s.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        s.row_dimensions[row].height = 22
        return row + 1

    def line(row, a, b, bold=False):
        ca = s.cell(row=row, column=1, value=a)
        cb = s.cell(row=row, column=2, value=b)
        ca.font = Font(name=FONT_NAME, size=10, bold=bold)
        cb.font = Font(name=FONT_NAME, size=10, bold=bold)
        cb.alignment = Alignment(vertical='top', wrap_text=True)
        s.row_dimensions[row].height = est_height([a, b], [26, 96])
        return row + 1

    order = SEV_ORDER if trans else SEV_ORDER[:4]
    cnt = {k: 0 for k in SEV_ORDER}
    for it in items:
        if it.get('sev') in cnt:
            cnt[it['sev']] += 1

    CN = '一二三四五六七八九十'
    no = [0]

    def num_head(title):
        no[0] += 1
        return '%s、%s' % (CN[no[0] - 1], title)

    row = 1
    row = head(row, num_head('各级数量'))
    for k in order:
        row = line(row, k, cnt[k])
    row = line(row, '合计', len(items), bold=True)

    row += 1
    row = head(row, num_head('问题类别分布'))
    cat = {}
    for it in items:
        cat[it.get('cat', '未分类')] = cat.get(it.get('cat', '未分类'), 0) + 1
    for k, v in sorted(cat.items(), key=lambda x: -x[1]):
        row = line(row, k, '%d 条（%.1f%%）' % (v, v / max(len(items), 1) * 100))

    if trans:
        row += 1
        row = head(row, num_head('检查层面分布（L1–L8 / STE 子集）'))
        layer = {}
        for it in items:
            k = str(it.get('rule', '')).strip() or '未标注'
            layer[k] = layer.get(k, 0) + 1
        for k, v in sorted(layer.items()):
            row = line(row, k, '%d 条' % v)

        row += 1
        row = head(row, num_head('规范偏离统计（STE 子集，非错误，不占三级）'))
        ste = [it for it in items if it.get('sev') == '偏离']
        if ste:
            for it in ste:
                row = line(row, 'S%s　%s' % (it.get('rule', '').lstrip('S') or '-', it.get('loc', '')),
                           '%s｜%s' % (it.get('quote', ''), it.get('issue', '')))
        else:
            row = line(row, '无', '未检出 STE 子集偏离，或本次未启用 steMode。')

        loc_items = meta.get('localizeItems') or []
        if loc_items:
            row += 1
            row = head(row, num_head('参数本地化例外清单（清单外一律按与源文不一致报）'))
            for x in loc_items:
                row = line(row, x.get('item', ''),
                           '依据：%s｜批准：%s' % (x.get('basis', '—'), x.get('approvedBy', '—')))

        row += 1
        row = head(row, num_head('语言质量汇总（L7，不占三级统计、不进主清单）'))
        lq = data.get('languageQuality') or []
        if lq:
            bytype, bych = {}, {}
            for x in lq:
                bytype[x.get('lqType', '未分类')] = bytype.get(x.get('lqType', '未分类'), 0) + 1
                bych[x.get('ch', '未标注')] = bych.get(x.get('ch', '未标注'), 0) + 1
            row = line(row, '合计 %d 条' % len(lq),
                       '　'.join('%s %d' % (k, bytype[k]) for k in LQ_TYPES if k in bytype)
                       + ('' if set(bytype) <= set(LQ_TYPES)
                          else '　未分类 %d' % sum(v for k, v in bytype.items() if k not in LQ_TYPES)))
            for k, v in sorted(bych.items(), key=lambda t: -t[1]):
                sub = {}
                for x in lq:
                    if x.get('ch', '未标注') == k:
                        t = x.get('lqType', '未分类')
                        sub[t] = sub.get(t, 0) + 1
                row = line(row, k, '%d 条（%s）' % (
                    v, '／'.join('%s %d' % (t, n) for t, n in sorted(sub.items(), key=lambda z: -z[1]))))
            row = line(row, '明细', '逐条见「语言质量」工作表；语言问题若导致歧义或误操作，应升入 L3 进主清单。')
        else:
            row = line(row, '无', '未检出语言质量问题，或本次未逐条记录。')

    row += 1
    row = head(row, num_head('最需优先处理的 3 个问题'))
    for i, c in enumerate(data.get('top3', []), start=1):
        row = line(row, '%d. %s' % (i, c.get('t', '')), '%s　%s' % (c.get('d', ''), c.get('w', '')), bold=True)

    pending = [it for it in items if it.get('sev') == '待补']
    row += 1
    row = head(row, num_head('待补资料清单（等客户提供后即可消除）'))
    if pending:
        for i, it in enumerate(pending, start=1):
            row = line(row, 'B%d　%s' % (i, it.get('loc', '')), '%s｜%s' % (it.get('quote', ''), it.get('issue', '')))
    else:
        row = line(row, '无', '终稿或资料已齐。')

    row += 1
    row = head(row, num_head('疑似问题清单（需人工复核）'))
    sus = data.get('suspects', [])
    if sus:
        for i, x in enumerate(sus, start=1):
            row = line(row, 'S%d　%s' % (i, x.get('loc', '')), '%s｜%s' % (x.get('quote', ''), x.get('note', '')))
    else:
        row = line(row, '无', '')

    row += 1
    row = head(row, num_head('源文侧问题清单（改定稿用，不计入译文三级统计）'))
    src = data.get('srcIssues', [])
    if src:
        cnt = {}
        for x in src:
            cnt[x.get('act', '待确认')] = cnt.get(x.get('act', '待确认'), 0) + 1
        row = line(row, '合计 %d 条' % len(src),
                   '　'.join('%s %d' % (k, cnt[k]) for k in ('必改', '建议', '待确认') if k in cnt)
                   + '｜%s' % meta.get('srcReview', ''))
        for i, x in enumerate(src, start=1):
            row = line(row, 'Z%d　%s' % (i, x.get('loc', '')),
                       '【%s】%s｜%s' % (x.get('act', ''), x.get('quote', ''), x.get('issue', '')))
    else:
        row = line(row, '无', '未对源文单独检查（单语版，或未启用源文侧清单）。')

    row += 1
    row = head(row, num_head('验收标准自评'))
    for a in data.get('accept', []):
        row = line(row, '%s　%s' % (a.get('no', ''), a.get('crit', '')), '%s　%s' % (a.get('res', ''), a.get('note', '')))

    build_src_sheet(wb, data)
    if trans:
        build_lq_sheet(wb, data)

    try:
        wb.save(path)
    except PermissionError:
        raise SystemExit('写入失败：%s 正被占用（请先在 Excel 中关闭该文件）' % path)
    return path


# ---------------- HTML ----------------
def build_html(data, path):
    tpl = io.open(TEMPLATE, encoding='utf-8').read()
    payload = json.dumps(data, ensure_ascii=False, indent=1)
    # 数据内联进 <script>，防三处破坏：</script> 提前闭合标签、U+2028/U+2029 破坏 JS 字符串字面量
    payload = (payload.replace('</', '<\\/')
                      .replace('\u2028', '\\u2028')
                      .replace('\u2029', '\\u2029'))
    new, n = re.subn(r'/\*BEGIN\*/.*?/\*END\*/', lambda m: '/*BEGIN*/' + payload + '/*END*/',
                     tpl, flags=re.S)
    if n != 1:
        raise SystemExit('模板数据块标记异常：找到 %d 处 /*BEGIN*/.../*END*/，应为 1 处' % n)
    io.open(path, 'w', encoding='utf-8').write(new)
    return path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('data')
    ap.add_argument('-o', '--outdir', default=None)
    ap.add_argument('-n', '--name', default=None)
    ap.add_argument('--only', choices=['html', 'xlsx', 'both'], default='both')
    args = ap.parse_args()

    with io.open(args.data, encoding='utf-8') as f:
        data = json.load(f)

    meta = data.get('meta', {})
    trans = is_trans(data)
    # 技能版本自动注入（供报告页脚追溯），data.json 不用填；已手填的不覆盖
    ver, vdate = read_version()
    if ver and not meta.get('skillVersion'):
        meta['skillVersion'] = ver
        meta['skillDate'] = vdate
    warn_evidence(data.get('items', []))
    if meta.get('stage') not in ('final', 'interim'):
        print('警告：meta.stage=%r 不合法（应为 final 或 interim），已按"中途版"处理。' % meta.get('stage'))
    if trans:
        if not meta.get('targetLang'):
            print('警告：reviewMode=translation 但未填 meta.targetLang，报告中按 en-US 显示。')
        d = meta.get('direction')
        if d not in ('zh2en', 'en2zh'):
            print('警告：reviewMode=translation 但 meta.direction 缺失或不合法'
                  '（应为 zh2en 或 en2zh）——方向决定 fix 落点与 verbatim 保护对象，'
                  '未声明时报告读者无法判断该改哪一版。')
        else:
            sl, tl = meta.get('sourceLang', ''), meta.get('targetLang', '')
            if sl[:2] == tl[:2]:
                print('警告：direction=%s 但 sourceLang 与 targetLang 相同（%s / %s）。' % (d, sl, tl))
            elif d == 'zh2en' and not sl.lower().startswith('zh'):
                print('提示：direction=zh2en，但 sourceLang=%r 不是中文，请复核方向。' % sl)
            elif d == 'en2zh' and not sl.lower().startswith('en'):
                print('提示：direction=en2zh，但 sourceLang=%r 不是英文，请复核方向。' % sl)
        if d == 'en2zh':
            stray_ste = [it for it in data.get('items', []) if it.get('rule') in
                         ('S1', 'S2', 'S3', 'S4', 'S5', 'S6')]
            if stray_ste:
                print('警告：direction=en2zh（目标语非英文），但存在 %d 条 STE 条目——'
                      'STE 仅适用于英文目标语，应删除。' % len(stray_ste))
            if meta.get('steMode') not in (None, 'off'):
                print('提示：direction=en2zh 时 meta.steMode 应为 off。')
        miss_src = [it for it in data.get('items', []) if not str(it.get('srcQuote', '')).strip()]
        if miss_src:
            print('警告：%d 条翻译版条目缺少源文原文（srcQuote），回改方无法核对依据。' % len(miss_src))
        up = meta.get('unitPolicy', 'verbatim')
        if up not in ('verbatim', 'localize'):
            print('警告：meta.unitPolicy=%r 不合法（应为 verbatim 或 localize），已按 verbatim 处理。' % up)
        elif up == 'localize' and not meta.get('localizeItems'):
            print('提示：unitPolicy=localize，但 localizeItems 为空——全篇按换算口径判定，请确认客户已书面要求。')
        lq = data.get('languageQuality') or []
        bad = [x for x in lq if x.get('lqType') not in LQ_TYPES]
        if bad:
            print('警告：%d 条语言质量条目 lqType 不合法（应为 %s），已按原值显示。'
                  % (len(bad), ' / '.join(LQ_TYPES)))
        noq = [x for x in lq if not str(x.get('quote', '')).strip()]
        if noq:
            print('警告：%d 条语言质量条目缺少译文摘录（quote），编辑无法定位。' % len(noq))
    else:
        stray = [it for it in data.get('items', []) if it.get('sev') == '偏离']
        if stray:
            print('警告：%d 条 sev=偏离 但 reviewMode 不是 translation，“偏离”档仅在翻译版使用。' % len(stray))
        if data.get('languageQuality'):
            print('警告：单语版不应填 languageQuality（L7 仅译文验收版使用），报告中该节不显示。')
    outdir = args.outdir or os.path.dirname(os.path.abspath(args.data))
    os.makedirs(outdir, exist_ok=True)
    name = args.name or re.sub(r'\.(pdf|docx?|indd)$', '', os.path.basename(meta.get('file', '文档')), flags=re.I)

    if meta.get('stage') == 'final':
        pend = [i for i in data.get('items', []) if i.get('sev') == '待补']
        if pend:
            print('警告：stage=final 但存在 %d 条“待补”条目，终稿应按严重计。' % len(pend))

    made = []
    if args.only in ('html', 'both'):
        made.append(build_html(data, os.path.join(outdir, name + '_审校报告.html')))
    if args.only in ('xlsx', 'both'):
        made.append(build_xlsx(data, os.path.join(outdir, name + '_审校清单.xlsx')))

    print('已生成 %d 个文件：' % len(made))
    for p in made:
        print('  ' + os.path.abspath(p))


if __name__ == '__main__':
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass
    main()
