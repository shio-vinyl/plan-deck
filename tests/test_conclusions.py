"""红字结论写成目录式的警告，和按页序列出全册红字的 conclusions（docs/visual-language.md“红字结论”）。"""
import io
import json
import os
import unittest
from contextlib import redirect_stdout

from helpers import EXAMPLE_STYLE, TempDir
from pptx import Presentation
from pptx.util import Cm

from plan_deck import Deck
from plan_deck.cli import main
from plan_deck.inspect import conclusion_warnings, conclusions, inspect, is_conclusion


def clues(*texts):
    """每条红字的警告简称；texts 依次算第 1、2……页。"""
    rows = [{'page': n, 'text': t} for n, t in enumerate(texts, 1)]
    return [[c for c, _ in got] for got in conclusion_warnings(rows)]


class ConclusionCluesTest(unittest.TestCase):
    def test_doc_counter_examples_warn(self):
        """visual-language.md“红字结论”里的反例都报。"""
        cases = {
            '核准制由区规资部门核准，简化程序调规报区政府审定，其余方式由部门办理': ['3 段并列'],
            '各地做法分三类：按用地性质分表、有清单但不分表、只定比例或原则': ['冒号加顿号列举'],
            '清单文件分六部分、五个附件，操作手册分三章、六个附件': ['4 段并列'],      # 以顿号列举收尾的分句每项算一段
            '低效旧工业用地 24.1 km²，控制线内工改工，线外可转为新型产业、公共服务用地': ['3 段并列'],
            '从编制到评估全过程防范：定下限、记台账、触线转档、失衡暂停': ['冒号加顿号列举', '4 段并列'],
            '某类目标 11 条：转研发，转物流，转商业': ['3 段并列'],
            '先查清权属再选处置方式；合同约定收回的，符合四项条件可以不收回': ['有分号'],      # “……的，”不算一段
        }
        for text, want in cases.items():
            self.assertEqual(clues(text), [want], text)

    def test_doc_examples_pass(self):
        """正例、带事实的判断、政策原文的“情形 + 程序 + 结果”、名词的顿号列举（含分句末尾一处）、数字里的冒号和逗号都不报。"""
        for text in ('除简化程序调规还需要上报区政府进行审定外，其余日常调整流程均在规资部门内部解决',
                     '各地清单写法分为三类，北京、广州、深圳等地按用地性质分表',
                     '操作手册附有申请表、协议范本、地价计算表和案例汇编，可以直接用于办理',
                     '低效旧工业用地 24.1 km²，按工业用地控制线内外区分转换方向',
                     '社区公共服务设施覆盖率不到一半，存量空间有挖潜余地',
                     '现有配套设施已满足地区需要的，经区政府批准，可调整为经营性用房',
                     '养老、托育、社区食堂等设施需求增长较快，现有存量空间难以满足',
                     '不得转为商品住宅，工业用地不得转为商业、商务用地',
                     '重点引进低空经济、算力中心、研发中试',
                     '拆建比控制在 1:1.5 以内，净增建筑面积 1,200 万㎡'):
            self.assertEqual(clues(text), [[]], text)

    def test_same_head_as_previous_one(self):
        """前半句只和上一条比，报在后一条上；隔了一页的不报。"""
        got = clues('三张清单按调整类型分类，按调整比例分级管理',
                    '三张清单按调整类型分类，正面清单覆盖五个重点场景',
                    '负面清单列明不予办理的情形',
                    '三张清单按调整类型分类，试点期间每年评估')
        self.assertEqual(got, [[], ['前半句同第 1 页'], [], []])

    def test_which_shapes_are_conclusions(self):
        for name in ('pd:evidence:conclusion', 'pd:evidence:conclusion:1', 'pd:conclusion:conclusion', 'Conclusion 2'):
            self.assertTrue(is_conclusion(name), name)
        for name in ('pd:conclusion:title', 'pd:evidence:body', '文本框 12'):     # 页型叫 conclusion 的页上的标题不算
            self.assertFalse(is_conclusion(name), name)


class ConclusionListTest(unittest.TestCase):
    TEXTS = ['核准制由区规资部门核准，简化程序调规报区政府审定，其余方式由部门办理',
             '除简化程序调规需报区政府审定外，日常调整均在规资部门内部办理',
             '除简化程序调规需报区政府审定外，其余情形按清单办理']

    def build(self, tmp):
        """第 1—3 页各一条红字；第 4 页页型叫 conclusion、没有红字；第 5 页是隐藏页；第 1 页版面外另有一条旧红字。"""
        deck = Deck(EXAMPLE_STYLE)
        for i, text in enumerate(self.TEXTS, 1):
            deck.page('evidence', f'3.{i} 办理程序', parent='三、办理方式').conclusion(text)
        deck.page('conclusion', '本章小结')
        deck.page('evidence', '备用：旧稿').conclusion('清单文件分六部分、五个附件，操作手册分三章、六个附件')
        path = deck.save(os.path.join(tmp, 'd.pptx'))
        prs = Presentation(path)
        prs.slides[4]._element.set('show', '0')
        old = prs.slides[0].shapes.add_textbox(Cm(-30), Cm(2), Cm(20), Cm(1.5))
        old.name = 'pd:evidence:conclusion:9'
        old.text_frame.text = '旧稿：分六部分、五个附件'
        prs.save(path)
        return path

    def test_inspect_warns_on_visible_conclusions(self):
        with TempDir() as tmp:
            res = inspect(self.build(tmp))
        got = [(w['page'], w['shape'], w['warning'].split('：')[0]) for w in res['warnings'] if w['warning'].startswith('红字结论')]
        self.assertEqual(got, [(1, 'pd:evidence:conclusion', '红字结论有 3 段并列（逗号、顿号隔开）'),
                               (3, 'pd:evidence:conclusion', '红字结论的前半句和第 2 页相同（“除简化程序调规需报区政府审定外”）')])

    def test_list_and_table(self):
        with TempDir() as tmp:
            out = os.path.join(tmp, '过程稿', '红字结论.md')
            res = conclusions(self.build(tmp), out)
            with open(out, encoding='utf-8') as f:
                table = f.read()
        self.assertEqual([(r['page'], r['text']) for r in res['conclusions']], list(enumerate(self.TEXTS, 1)))
        self.assertEqual([len(r['warnings']) for r in res['conclusions']], [1, 0, 1])
        self.assertEqual((res['pages'], res['hiddenPages'], res['table']), (3, [5], out))
        self.assertNotIn('message', res)
        self.assertIn('隐藏页 5 的红字不列', table)
        self.assertIn(f'| 1 | {self.TEXTS[0]} | 3 段并列 |', table)
        self.assertIn(f'| 2 | {self.TEXTS[1]} |  |', table)
        self.assertIn(f'| 3 | {self.TEXTS[2]} | 前半句同第 2 页 |', table)
        self.assertNotIn('旧稿', table)

    def test_cli_and_deck_without_conclusions(self):
        with TempDir() as tmp:
            path = self.build(tmp)
            buf = io.StringIO()
            with redirect_stdout(buf):
                code = main(['conclusions', path])
            out = json.loads(buf.getvalue())
            self.assertEqual((code, out['ok'], len(out['conclusions'])), (0, True, 3))
            self.assertNotIn('table', out)
            deck = Deck(EXAMPLE_STYLE)
            deck.page('evidence', '1.1 研究范围')
            empty = conclusions(deck.save(os.path.join(tmp, 'e.pptx')))
        self.assertEqual((empty['conclusions'], empty['pages']), ([], 0))
        self.assertIn('没有找到名字含 conclusion 的形状', empty['message'])


if __name__ == '__main__':
    unittest.main()
