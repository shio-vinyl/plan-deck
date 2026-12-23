"""逐页和全册的四项线索，inspect 用，都只作警告（docs/patterns.md“检查”，规则在 docs/visual-language.md）：
正文没有逐条标红、标题小标题和表格里的问句、同一位置同一尺寸的标签加色条在多页重复、出处只写在备注里。

逐条标红只看正文字号的条目：页眉、红字结论、小标题、表格单元格、深色块上的字不算（表里多是清单条目，色块上的字本来就不标红）。
阈值用虚构样稿试出，再拿人做的汇报稿对照过，宁可漏报；每条都要看渲染图判断。
"""
import colorsys
import re

from .audit import HEADER_BAND

A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'

# 逐条标红（docs/visual-language.md“加粗与标红”）
ITEM_CHARS = 20         # 一段这么多字以上算一个条目，图注、节点短语到不了
ITEM_PT = 17.5          # 折算到 19.05 cm 页高，小于它的算正文（正文 12—14 磅，矩阵表到 1.25 倍）
MARK_ITEMS, MARK_SHARE = 4, 0.25      # 条目不少于这么多、带强调色的不到这个比例才报
DARK = 0.6              # 底色亮度低于它算深色块

# 页面问句（docs/visual-language.md“不当讲解员”）
ASK_END = re.compile(r'[?？][”"’」）)]*$')
ASK_WORD = re.compile(r'(?<!无论)(?<!不论)(?:如何|怎样|哪些|由谁)')
ASK_MAX = 40            # 用疑问词提问的一般是短语；更长的是叙述句里的间接问句，只查问号
HEAD_MAX = 40           # 小标题不会比这更长
BOX_MAX = 60            # 单独成框、以问号结尾的一段这么长以内也算：用文本框拼的表格、导览条目
RESEARCH = re.compile(r'研究(?:的)?(?:问题|内容|议题)|(?:核心|科学|关键)问题|^挑战')

# 版式重复（docs/patterns.md“检查”）
STRIP_TOL = 0.012       # 位置和尺寸差在页面的这个比例以内算相同
STRIP_PAGES, STRIP_SHARE = 3, 0.1       # 至少这么多页、超过内容页的这个比例才报

# 出处（docs/visual-language.md“出处写在页面上”）
PROCESS = re.compile(r'^\s*[\[【][^\]】\n]{0,10}(?:改稿|修改|待确认)[^\]】\n]{0,10}[\]】]')      # 备注里的改稿记录：不是出处
CITED = re.compile(r'\d\s*号文|(?:GB|DB|CJJ|JGJ|TD)[/A-Z]*\s*\d')      # 页面上用简称或标准号引了文件，也算有出处
SOURCE = re.compile(r'《[^《》\n]{5,60}》|[\u4e00-\u9fff]{0,8}\s*[〔\[［(（【]\s*(?:19|20)\d{2}\s*[〕\]］)）】]\s*(?:第\s*)?\d+\s*号')


def _light(hexv):
    return colorsys.rgb_to_hls(*(int(hexv[i:i + 2], 16) / 255 for i in (0, 2, 4)))[1]


def _fill(el, theme):
    solid = el.find(A + 'solidFill') if el is not None else None
    return theme.color(solid) if solid is not None else None


def _runs(par, theme):
    """一段里有字的 run：[(字数, 字号 pt 或 None, 是否加粗, 颜色或 None)]。"""
    out = []
    for r in par.iter(A + 'r'):
        n = len(''.join((r.findtext(A + 't') or '').split()))
        if n:
            rp = r.find(A + 'rPr')
            sz = rp.get('sz') if rp is not None else None
            out.append((n, int(sz) / 100 if sz else None, rp is not None and rp.get('b') in ('1', 'true'), _fill(rp, theme)))
    return out


def _para_text(par):
    """一段的文字，换行换成空格，去掉手打的 ■、• 这类项目符号。"""
    text = ''.join(' ' if t.tag == A + 'br' else t.text or '' for t in par.iter(A + 't', A + 'br'))
    return text.lstrip('■□●○•·▪◆◇➢ \t\u3000').rstrip()


def page_paragraphs(placed, header, theme, k):
    """一页的文字按段列出。placed 同 inspect._layout_warnings；
    header(形状) 给页眉的种类：title 本页标题，parent 上级标题，lead 副标题和红字结论，不是页眉给 None；k 把字号折算到 19.05 cm 页高。
    返回 [{'shape', 'where'（页眉的种类、text、cell）, 'text', 'chars', 'pt', 'bold', 'colors', 'dark', 'alone'（独占一个框）}]。"""
    out, fills = [], []
    for sh, x, y, w, h, _ in placed:
        el = sh._element
        own = _fill(el.find(P + 'spPr'), theme)
        if getattr(sh, 'has_table', False) and sh.has_table:
            blocks = [('cell', tc, _fill(tc.find(A + 'tcPr'), theme)) for tc in el.iter(A + 'tc')]
        elif sh.has_text_frame and sh.text_frame.text.strip():
            cx, cy = x + w / 2, y + h / 2       # 文字和底色常是两个形状：没有自己的底色时看压在它下面的那一块
            under = next((c for a, b, c_w, c_h, c in reversed(fills) if a <= cx <= a + c_w and b <= cy <= b + c_h), None)
            blocks = [(header(sh) or 'text', el, own or under)]
        else:
            blocks = []
        for where, block, fill in blocks:
            pars = [(par, runs) for par in block.iter(A + 'p') for runs in [_runs(par, theme)] if runs]
            for par, runs in pars:
                sizes = [pt for _, pt, _, _ in runs if pt]
                out.append({'shape': sh.name, 'where': where, 'text': _para_text(par), 'chars': sum(r[0] for r in runs),
                            'pt': max(sizes) * k if sizes else None, 'bold': all(r[2] for r in runs),
                            'colors': {r[3] for r in runs if r[3]}, 'alone': len(pars) == 1,
                            'dark': fill is not None and _light(fill) < DARK})
        if own:
            fills.append((x, y, w, h, own))
    return out


def marking_warning(paras, is_emphasis):
    """正文条目里带强调色的比例过低。is_emphasis(色值) 判断是不是强调色。"""
    items = [p for p in paras if p['where'] == 'text' and p['chars'] >= ITEM_CHARS and not p['dark']
             and (p['pt'] is None or p['pt'] < ITEM_PT)]
    items = [p for p in items if not p['bold'] or any(map(is_emphasis, p['colors']))]       # 整段加粗又不标红的是小标题
    marked = sum(any(map(is_emphasis, p['colors'])) for p in items)
    if len(items) >= MARK_ITEMS and marked < MARK_SHARE * len(items):
        return (f'正文 {len(items)} 条里{f"只有 {marked} 条" if marked else "没有一条"}带强调色：除红字结论外，引领词、核心短语、关键数字也要逐条标，一般每条一处')
    return None


def _asks(p):
    """标题、小标题、单元格、独占一框的短段落里的问句；正文段落里的不算，上级标题每页都有，也不算。"""
    if p['where'] == 'parent' or RESEARCH.search(p['text']):
        return False
    ends = bool(ASK_END.search(p['text']))
    if p['where'] == 'text' and not (p['chars'] <= HEAD_MAX and (p['bold'] or (p['pt'] or 0) >= ITEM_PT)):
        return ends and p['alone'] and p['chars'] <= BOX_MAX
    return ends or (p['chars'] <= ASK_MAX and bool(ASK_WORD.search(p['text'])))


def question_warning(paras):
    """标题、小标题、表格单元格里的问句：(形状名, 警告)。写明是研究问题的页和条目不算。"""
    if any(p['where'] == 'title' and RESEARCH.search(p['text']) for p in paras):
        return None
    hits = [p for p in paras if _asks(p)]
    if not hits:
        return None
    shown = '、'.join(f'“{p["text"][:24]}”' for p in hits[:3]) + ('等' if len(hits) > 3 else '')
    return hits[0]['shape'], f'标题、小标题或表格里有 {len(hits)} 处问句：{shown}；写成陈述（现状缺口、规则、做法），研究问题本身除外'


def strips(items):
    """正文区里“深色标签＋右侧浅色条”的组合：[(标签 x, y, w, h, 色条 w)]，都是占页面的比例。items 是 audit._page 给的形状。
    色条里要有字：字写在色条上，或另有一个没有底色的文本框压在上面（泳道的底带上只有节点，不算）。"""
    out = []
    for a in items:
        if not a['fill'] or not a['chars'] or a['y'] < HEADER_BAND or a['w'] >= .25 or a['h'] <= .02 or _light(a['fill']) >= DARK:
            continue
        for b in items:
            if (b is a or b['kind'] != 'sp' or not (b['fill'] or b['line']) or b['fill'] and _light(b['fill']) < DARK or b['w'] <= 1.5 * a['w']
                    or abs(b['x'] - a['x'] - a['w']) >= .015 or abs(b['y'] - a['y']) >= .012 or abs(b['h'] - a['h']) >= .02):
                continue
            if b['chars'] or any(t['chars'] and not t['fill'] and b['x'] <= t['x'] + t['w'] / 2 <= b['x'] + b['w']
                                 and b['y'] <= t['y'] + t['h'] / 2 <= b['y'] + b['h'] for t in items if t is not b):
                out.append((a['x'], a['y'], a['w'], a['h'], b['w']))
                break
    return out


def repeat_warnings(by_page, checked):
    """by_page：{页码: strips()}。同一位置、同一尺寸的组合在多页重复：[(首页, 警告)]。"""
    groups = []         # [代表, {页码}]
    for n, found in by_page.items():
        for s in found:
            for g in groups:
                if all(abs(a - b) <= STRIP_TOL for a, b in zip(g[0], s)):
                    g[1].add(n)
                    break
            else:
                groups.append((s, {n}))
    out, seen = [], set()
    for s, pages in sorted(groups, key=lambda g: -len(g[1])):
        pages = sorted(pages)
        if len(pages) < STRIP_PAGES or len(pages) <= STRIP_SHARE * checked or set(pages) <= seen:
            continue
        seen |= set(pages)
        out.append((pages[0], f'第 {"、".join(map(str, pages))} 页在同一位置（页高 {s[1]:.0%} 处）用同一尺寸的深色标签加色条'
                    f'（{len(pages)}/{checked} 页）：按内容换做法，写进正文、做成通栏或放在图示的落点上，相邻页不连用同一种版式'))
    return out


def source_warning(paras, notes):
    """备注里有书名号文件名或文号，页面上一个都没有。页面文字按整页连起来查：文号常另起一行。"""
    page = '\n'.join(p['text'] for p in paras)
    if SOURCE.search(page) or CITED.search(page):
        return None
    notes = '\n'.join(x for x in notes.splitlines() if not PROCESS.match(x))
    found = list(dict.fromkeys(m.group().strip() for m in SOURCE.finditer(notes)))
    if not found:
        return None
    return (f'出处只在备注里（{"、".join(found[:3])}{"等" if len(found) > 3 else ""}）：文件全称、文号、条款号写在页面上，'
            '备注只放口径说明和数据处理过程')
