"""Regression coverage for third-level headings and inline emphasis."""
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT

import wfp_cli
from wfp_attachment_tests import AttachmentTestCase
from wfp_core import WordProcessor
from wfp_indent_tests import sample
from wfp_numbering_tests import add_list, numbered


def bold_text(p):
    return ''.join(WordProcessor._inline_run_text(r) for r in WordProcessor._iter_inline_runs(p) if r.bold)


class HeadingTests(AttachmentTestCase):
    def test_follow_body_and_explicit_choices(self):
        for mode, expected in [('preserve', (True, None)), ('bold', (True, True)), ('normal', (False, False))]:
            doc = sample('1.任务。保持原样', '2．　部署', '（1）四级')
            doc.paragraphs[0].runs[0].bold = True
            doc.paragraphs[1].alignment = Align.CENTER
            out = self.format(doc, h3_bold=mode, body_font='宋体', body_size=14,
                              h3_font='黑体', h3_size=17.5)
            p, q, fourth = out.paragraphs
            self.assertEqual(tuple(r.bold for r in (p.runs[0], q.runs[0])), expected)
            self.assertEqual(p.runs[0].text, '1.任务。')
            self.assertEqual((p.runs[0].font.name, p.runs[0].font.size.pt), ('黑体', 17.5))
            self.assertEqual((p.runs[1].font.name, p.runs[1].font.size.pt, p.runs[1].bold), ('宋体', 14, True))
            self.assertEqual(fourth.runs[0].font.name, '宋体')
            self.assertEqual(q.alignment, Align.CENTER)
            self.assertEqual(q._p.xpath('./w:pPr/w:outlineLvl/@w:val'), ['2'])
        out = self.format(sample('1.工作要求'), body_font='楷体', body_size=15)
        self.assertEqual((out.paragraphs[0].runs[0].font.name, out.paragraphs[0].runs[0].font.size.pt), ('楷体', 15))

    def test_auto_and_manual_numbers(self):
        doc = sample('任务。正文', '2. 2025年度目标', '3．落实', '4.2026年安排', '5.\t实施')
        add_list(doc, 100, [{'fmt': 'decimal', 'text': '%1.', 'suffix': 'tab'}])
        numbered(doc.paragraphs[0], 100, 0)
        out = self.format(doc, h3_bold='bold', convert_auto_numbering=True)
        self.assertEqual(bold_text(out.paragraphs[0]), '1.任务。')
        for p in out.paragraphs[1:]:
            self.assertEqual(bold_text(p), p.text)

    def test_avoid_numeric_contents_and_attachment_list(self):
        doc = sample('3.14万元', '2025.10.20', '1.2.1 项目', '1．２．工作',
                     '2.目标\t9', '3.目录……12', '附件：1.明细表', '2.清单')
        out = self.format(doc, h3_font='黑体', h3_bold='bold', enable_attachment_formatting=True)
        for p in out.paragraphs:
            self.assertFalse(p._p.xpath('./w:pPr/w:outlineLvl'), p.text)
            if not p.text.startswith('附件'):
                self.assertFalse(bold_text(p), p.text)

    def test_cli_config(self):
        config = wfp_cli.normalize_config({})
        self.assertEqual([config[k] for k in ('h3_font', 'h3_size', 'h3_bold', 'enumeration_bold_mode')],
                         ['inherit', 'inherit', 'preserve', 'off'])
        wfp_cli.apply_set_overrides(config, ['h3_font=楷体', 'h3_size=15.5', 'h3_bold=normal',
                                              'enumeration_bold_mode=lead'])
        self.assertEqual(config['h3_size'], 15.5)
        self.assertEqual(config['enumeration_bold_mode'], 'lead')
        for invalid in [0, -2, True, 'NaN', 'xx']:
            with self.assertRaises(ValueError):
                wfp_cli.normalize_config({'h3_size': invalid})


class EnumerationTests(AttachmentTestCase):
    def test_modes_and_boundaries(self):
        doc = sample('一是统一思想。其他文字；二是落实责任；十是总结',
                     '原因之一是投入不足。统一是要求。十一是其他。', '措施如下： 一是落实。',
                     '一是' + '长' * 41 + '。', '（一）推进。一是落实。', '1.计划。二是总结。')
        for mode, expected in [('off', ''), ('marker', '一是二是十是'), ('lead', '一是统一思想。二是落实责任；十是总结')]:
            out = self.format(doc, enumeration_bold_mode=mode, h2_bold='normal')
            self.assertEqual([p.text for p in doc.paragraphs], [p.text for p in out.paragraphs])
            self.assertEqual(bold_text(out.paragraphs[0]), expected)
            self.assertFalse(bold_text(out.paragraphs[1]))
            if mode != 'off':
                self.assertEqual(bold_text(out.paragraphs[3]), '一是')
                for i in (2, 4, 5):
                    self.assertEqual(bold_text(out.paragraphs[i])[:2], '二是' if i == 5 else '一是')
            self.assertFalse(out.paragraphs[0]._p.xpath('./w:pPr/w:outlineLvl'))

    def test_cross_run_bookmark_link_and_repeat(self):
        doc = Document()
        p = doc.add_paragraph('一')
        p.runs[0].italic = True
        mark = OxmlElement('w:bookmarkStart')
        mark.set(qn('w:id'), '2')
        mark.set(qn('w:name'), 'keep')
        p._p.append(mark)
        link = OxmlElement('w:hyperlink')
        rel = p.part.relate_to('https://example.org/', RT.HYPERLINK, is_external=True)
        link.set(qn('r:id'), rel)
        link.append(p.add_run('是推进。二是检验。')._r)
        p._p.append(link)
        mark = OxmlElement('w:bookmarkEnd')
        mark.set(qn('w:id'), '2')
        p._p.append(mark)
        p.add_run('尾文').bold = True
        for _ in range(2):
            doc = self.format(doc, enumeration_bold_mode='marker')
            q = doc.paragraphs[0]
            self.assertEqual(bold_text(q), '一是二是尾文')
            self.assertTrue(q.runs[0].italic)
            self.assertEqual(WordProcessor._paragraph_text(q), '一是推进。二是检验。尾文')
            self.assertEqual(q._p.xpath('./w:hyperlink/@r:id'), [rel])
            self.assertIn(rel, q.part.rels)
            self.assertEqual(q._p.xpath('./w:bookmarkStart/@w:name'), ['keep'])
            self.assertEqual(len(q._p.xpath('.//w:r')), 6)

    def test_skip_special_areas(self):
        doc = sample('一是题目', '一是正文。', '一是域结果', '一是对象', '附件：一是说明')
        doc.paragraphs[0].alignment = Align.CENTER
        doc.paragraphs[2]._p.append(OxmlElement('w:fldSimple'))
        doc.paragraphs[3].runs[0]._r.append(OxmlElement('w:pict'))
        doc.add_table(rows=1, cols=1).cell(0, 0).text = '一是表内'
        out = self.format(doc, enumeration_bold_mode='marker', title_bold='normal',
                          enable_table_formatting=False, enable_attachment_formatting=False)
        self.assertEqual([bold_text(p) for p in out.paragraphs], ['', '一是', '', '', ''])
        self.assertEqual(bold_text(out.tables[0].cell(0, 0).paragraphs[0]), '')
