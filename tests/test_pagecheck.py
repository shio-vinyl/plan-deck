"""正文没有逐条标红、页面问句、版式重复、出处只在备注：inspect 的四项线索（docs/patterns.md“检查”）。江屿市和文件都是虚构的。"""
import io
import json
import os
import unittest
from contextlib import redirect_stdout

from helpers import TempDir
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Cm, Pt

from plan_deck import Deck
from plan_deck.cli import main
from plan_deck.inspect import inspect
from plan_deck.pagecheck import repeat_warnings, source_warning
from plan_deck.preset import build

MARK, ASK, REPEAT, SOURCE = '条带强调色', '处问句', '同一位置（', '出处只在备注'
PLAIN = ['片区内闲置厂房分布零散，产权单位较多，协商周期普遍在一年以上。',
         '沿江仓储用地到期后没有续期安排，岸线长期处于封闭状态。',
         '社区养老和托育设施布局不均，北侧三个社区步行范围内没有服务点。',
         '老旧小区停车位配建不足，夜间占用消防通道的情况较为普遍。']
MARKED = ['**闲置厂房：**' + PLAIN[0], '**沿江岸线：**' + PLAIN[1], '**社区设施：**' + PLAIN[2], '**停车：**' + PLAIN[3]]
RULE = '《江屿市城市更新办法》（江府〔2025〕8 号）'


def hits(res, key):
    return [w['page'] for w in res['warnings'] if key in w['warning']]


def saved(deck, tmp):
    return deck.save(os.path.join(tmp, 'd.pptx'))


def strip(p, y, text, h=1.4):
    """页底的深色标签加浅色条，手工画法：字写在另一个没有底色的文本框里。"""
    x0, _, x1, _ = p.style.body
    p.node(x0, y, 3, h, '本地启示', 'title', slot='tag')
    p.shape('rect', x0 + 3, y, x1 - x0 - 3, h, 'fill', 'strip')
    p.text(x0 + 3.2, y + 0.2, x1 - x0 - 3.4, [text], h=h - 0.4, slot='strip-text')


def bad_deck():
    """复现四种毛病：五页同一个模子（红字结论、两栏正文、底部标签条），正文不标红，用问句，文件名只写在备注里。"""
    deck = Deck(build('banner'))
    x0, y0, x1, y1 = deck.style.body
    mid = (x0 + x1) / 2
    heads = [('如何盘活闲置厂房', '沿江岸线由谁管理？'), ('哪些设施需要补齐', '停车问题怎样解决'),
             ('更新时序如何安排', '资金由谁承担'), ('现状', '做法'), ('现状', '做法')]
    for n, (a, b) in enumerate(heads, 1):
        p = deck.page('evidence', f'2.{n} 北岸片区更新做法', parent='二、案例借鉴')
        p.conclusion('北岸片区闲置空间多，更新需要统筹安排')
        p.text(x0, y0, mid - x0 - 0.5, [('h', a), *PLAIN[:2]], h=5, slot='left')
        p.text(mid, y0, x1 - mid, [('h', b), *PLAIN[2:]], h=5, slot='right')
        strip(p, y1 - 1.4, '江屿市可以结合片区策划，同步安排设施补齐和厂房改造。')
        p.notes(f'依据{RULE}第十二条整理。')
    return deck


class BadDeckTest(unittest.TestCase):
    def test_all_four_are_reported_as_warnings(self):
        with TempDir() as tmp:
            deck = bad_deck()
            path, style = saved(deck, tmp), os.path.join(tmp, 'style.json')
            with open(style, 'w', encoding='utf-8') as f:
                json.dump(build('banner'), f, ensure_ascii=False)
            for extra in ([], ['--style', style]):      # 没给 style 时认偏红的字
                buf = io.StringIO()
                with redirect_stdout(buf):
                    code = main(['inspect', path, *extra, '--brief'])
                res = json.loads(buf.getvalue())
                self.assertEqual((code, res['problems']), (0, []))
                self.assertEqual(hits(res, MARK), [1, 2, 3, 4, 5])
                self.assertEqual(hits(res, ASK), [1, 2, 3])
                self.assertEqual(hits(res, REPEAT), [1])
                self.assertEqual(hits(res, SOURCE), [1, 2, 3, 4, 5])
        text = {k: next(w['warning'] for w in res['warnings'] if k in w['warning']) for k in (MARK, ASK, REPEAT, SOURCE)}
        self.assertIn('正文 5 条里没有一条', text[MARK])
        self.assertIn('2 处问句：“如何盘活闲置厂房”、“沿江岸线由谁管理？”', text[ASK])
        self.assertIn('第 1、2、3、4、5 页', text[REPEAT])
        self.assertIn('《江屿市城市更新办法》、江府〔2025〕8 号', text[SOURCE])

    def test_fixed_deck_is_clean(self):
        """同样的内容按规则改过：逐条标红、小标题写陈述、文件名上页面、两页不同版式。"""
        deck = Deck(build('banner'))
        x0, y0, x1, y1 = deck.style.body
        p = deck.page('evidence', '2.1 北岸片区存在问题', parent='二、案例借鉴')
        p.conclusion('北岸片区闲置空间多，更新需要统筹安排')
        p.text(x0, y0, x1 - x0, [('h', '存在问题'), *MARKED, f'**依据：**{RULE}第十二条。'], h=y1 - y0)
        p.notes(f'依据{RULE}第十二条整理。')
        p = deck.page('evidence', '2.2 北岸片区更新做法', parent='二、案例借鉴')
        p.columns(x0, y0, x1 - x0, [('厂房', MARKED[0]), ('岸线', MARKED[1]), ('设施', MARKED[2])])
        with TempDir() as tmp:
            res = inspect(saved(deck, tmp), deck.style)
        self.assertEqual([hits(res, k) for k in (MARK, ASK, REPEAT, SOURCE)], [[], [], [], []])


class MarkingTest(unittest.TestCase):
    def test_share_and_exclusions(self):
        """四分之一以上带强调色不报；条目少、表格、深色块上的字、整段加粗的小标题不计；整页没有强调色的只报原来那一条。"""
        deck = Deck(build('banner'))
        x0, y0, x1, _ = deck.style.body
        w = x1 - x0

        def page(items):
            p = deck.page('evidence', '2.1 现状', parent='二、现状')
            p.conclusion('北岸片区闲置空间多')
            p.text(x0, y0, w, items)
            return p
        page([MARKED[0], *PLAIN[1:]])                               # 1：4 条里 1 条，刚好四分之一
        page([MARKED[0], *PLAIN[1:], PLAIN[0]])                     # 2：5 条里 1 条，报
        page(PLAIN[:3])                                             # 3：只有 3 条
        page([PLAIN[0]]).table(x0, y0 + 3, w, [['项目', '说明'], *[['甲', t] for t in PLAIN]], widths=[1, 5])      # 4：表里的不计
        p = page([PLAIN[0]])                                        # 5：深色块上的字不计，字和色块分开画也一样
        for i, t in enumerate(PLAIN[1:]):
            p.shape('rect', x0, y0 + 2 + 2 * i, w, 1.6, 'title', 'card', i)
            p.text(x0, y0 + 2 + 2 * i, w, [t], h=1.6, slot='card-text', i=i)
        page([f'__{PLAIN[0]}__', f'__{PLAIN[1]}__', *PLAIN[2:]])    # 6：整段加粗的不计，剩 2 条
        deck.page('evidence', '2.2 无强调', parent='二、现状').text(x0, y0, w, PLAIN * 2)      # 7：没有红字结论，一处强调色都没有
        with TempDir() as tmp:
            res = inspect(saved(deck, tmp), deck.style)
        self.assertEqual(hits(res, MARK), [2])
        self.assertEqual(hits(res, '没有强调色'), [7])


class QuestionTest(unittest.TestCase):
    def pages(self):
        deck = Deck(build('banner'))
        x0, y0, x1, _ = deck.style.body
        w = x1 - x0

        def page(kind, title, items, **kw):
            p = deck.page(kind, title, parent=kw.get('parent', '二、更新机制'))
            p.text(x0, y0, w, items)
            return p
        return deck, page, (x0, y0, w)

    def test_reported(self):
        deck, page, (x0, y0, w) = self.pages()
        page('evidence', '2.1 停车设施由谁运营', ['正文。'])                         # 1 本页标题
        page('evidence', '2.2 分工', ['正文。']).table(x0, y0 + 2, w, [['事项', '责任'], ['停车', '由谁运营'], ['电梯', '费用怎样分摊？']],
                                                     widths=[1, 2])              # 2 单元格两处
        page('evidence', '2.3 缺口', ['加装电梯涉及多方业主，资金和后期维护责任没有约定时，费用按什么标准分摊？'])      # 3 独占一框、以问号结尾
        with TempDir() as tmp:
            res = inspect(saved(deck, tmp))
        self.assertEqual(hits(res, ASK), [1, 2, 3])
        two = next(x['warning'] for x in res['warnings'] if x['page'] == 2 and ASK in x['warning'])
        self.assertIn('2 处问句：“由谁运营”、“费用怎样分摊？”', two)

    def test_not_reported(self):
        """研究问题本身、正文里的间接问句、无论如何、每页都有的上级标题、隐藏页。"""
        deck, page, (x0, y0, w) = self.pages()
        page('question', '如何增加规划的弹性？', ['正文。'])
        page('questions', '本章内容', [('h', '如何划定转换边界')])
        page('evidence', '1.2 研究问题', [('h', '如何划定转换边界')])
        page('evidence', '2.1 滨水空间', [('h', '挑战 1：滨水空间如何向市民开放？')])
        page('evidence', '2.2 现状', ['办法明确了如何计算补缴金额。', '项目清单怎样更新，由街道会同产权单位商定。'])
        page('evidence', '2.3 底线', [('h', '无论如何调整，绿地面积不减少')])
        page('evidence', '2.4 做法', ['正文。'], parent='二、如何推进更新')
        page('evidence', '2.5 由谁运营？', ['正文。'])
        with TempDir() as tmp:
            path = saved(deck, tmp)
            prs = Presentation(path)
            prs.slides[7]._element.set('show', '0')
            prs.save(path)
            res = inspect(path)
        self.assertEqual(hits(res, ASK), [])


class RepeatTest(unittest.TestCase):
    def test_threshold(self):
        """三页以上、超过内容页的一成才报；差在 1.2% 以内算相同。"""
        at = (0.05, 0.85, 0.1, 0.08, 0.8)
        near = (0.055, 0.845, 0.1, 0.08, 0.8)
        moved = (0.05, 0.5, 0.1, 0.08, 0.8)
        self.assertEqual(repeat_warnings({1: [at], 2: [at]}, 2), [])
        self.assertEqual(repeat_warnings({1: [at], 2: [at], 3: [moved]}, 3), [])
        self.assertEqual([n for n, _ in repeat_warnings({2: [at], 3: [near], 7: [at]}, 10)], [2])
        self.assertEqual(repeat_warnings({2: [at], 3: [near], 7: [at]}, 30), [])
        self.assertEqual(len(repeat_warnings({n: [at, moved] for n in range(1, 5)}, 4)), 1)      # 同几页上的两条只报一次

    def test_other_components_do_not_count(self):
        """泳道的底带、行数不同的标签行、栏头并列在几页上重复不报。"""
        deck = Deck(build('banner'))
        x0, y0, x1, y1 = deck.style.body
        w = x1 - x0
        for n in range(3):
            p = deck.page('process', f'3.{n} 部门分工', parent='三、实施')
            p.lanes(x0, y0, w, y1 - y0, [('街道', 'title'), ('区政府', 'title')], ['受理', '会商', '审定'],
                    [(0, 0, '收集诉求，核对主体和权属材料'), (1, 2, '审定片区更新方案和年度计划')])
        for n in range(3):
            p = deck.page('process', f'4.{n} 环节', parent='四、程序')
            p.rows(x0, y0, w, [(f'环节{k}', PLAIN[k]) for k in range(2 + n)])
        for n in range(3):
            deck.page('process', f'5.{n} 类型', parent='五、类型').columns(x0, y0, w, [('甲', PLAIN[0]), ('乙', PLAIN[1])])
        with TempDir() as tmp:
            res = inspect(saved(deck, tmp))
        self.assertEqual(hits(res, REPEAT), [])


class SourceTest(unittest.TestCase):
    def test_what_counts(self):
        def page(*texts):
            return [{'text': t} for t in texts]
        note = f'依据{RULE}第十二条。'
        self.assertIn('江屿市城市更新办法', source_warning(page('综合整治由街道组织实施。'), note))
        self.assertIn('江府办〔2024〕3 号', source_warning(page('综合整治由街道组织实施。'), '见江府办〔2024〕3 号。'))
        for text in ('《江屿市城市更新办法》第十二条', '江府〔2025〕8号', '江府[2025]第 8 号', '8 号文第十二条', '按 GB 50180 配建'):
            self.assertIsNone(source_warning(page(text), note), text)
        for quiet in ('', '讲的时候先说现状。', f'【改稿】{note}', f'[待确认] {note}', '见《示意图》。'):
            self.assertIsNone(source_warning(page('综合整治由街道组织实施。'), quiet), quiet)

    def test_section_page_is_not_checked(self):
        deck = Deck(build('banner'))
        deck.page('chapter', '第二部分').notes(f'依据{RULE}。')
        with TempDir() as tmp:
            self.assertEqual(hits(inspect(saved(deck, tmp)), SOURCE), [])


class PlainPptxTest(unittest.TestCase):
    def test_hand_made_deck(self):
        """不是运行时画的稿子（没有 pd: 名字、没写字号的字）也查，不报错。"""
        prs = Presentation()
        prs.slide_width, prs.slide_height = Cm(33.87), Cm(19.05)
        sl = prs.slides.add_slide(prs.slide_layouts[5])
        sl.shapes.title.text = '停车设施由谁运营？'
        tf = sl.shapes.add_textbox(Cm(2), Cm(5), Cm(29), Cm(10)).text_frame
        tf.word_wrap = True
        for i, t in enumerate(PLAIN):
            r = (tf.paragraphs[0] if i == 0 else tf.add_paragraph()).add_run()
            r.text = t
            if i:
                r.font.size = Pt(12)
        red = sl.shapes.add_textbox(Cm(2), Cm(3.5), Cm(29), Cm(1)).text_frame.paragraphs[0].add_run()
        red.text, red.font.size = '停车设施缺口较大', Pt(22)
        red.font.color.rgb = RGBColor(0xC0, 0, 0)
        sl.notes_slide.notes_text_frame.text = f'依据{RULE}。'
        with TempDir() as tmp:
            path = os.path.join(tmp, 'p.pptx')
            prs.save(path)
            res = inspect(path)
        self.assertEqual([hits(res, k) for k in (MARK, ASK, SOURCE)], [[1], [1], [1]])


if __name__ == '__main__':
    unittest.main()
