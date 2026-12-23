"""First-line indentation regression tests on round-tripped documents."""
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml.ns import qn
from docx.shared import Pt

import wfp_cli
from wfp_attachment_tests import AttachmentTestCase
from wfp_config import DEFAULT_CONFIG
from wfp_core import WordProcessor
from wfp_indent import alignment
from wfp_numbering_tests import add_list, numbered


def sample(*lines):
    doc = Document()
    for line in lines:
        doc.add_paragraph(line)
    return doc


def first(p):
    values = p._p.xpath('./w:pPr/w:ind/@w:firstLineChars')
    return int(values[0]) if values else None


def values(doc):
    return [first(p) for p in doc.paragraphs]


class FirstLineTests(AttachmentTestCase):
    def test_modes_and_summary(self):
        for mode, expected in [('smart', [0, 200, 200]), ('preserve', [None, None, 200]),
                               ('all', [200, 200, 200])]:
            out = self.format(sample('各单位：', '通知如下：', '一、工作安排'), first_line_indent_mode=mode)
            self.assertEqual(values(out), expected)
        self.assertTrue(any('保护抬头 1 段' in line for line in self.logs))

    def test_header_multiline_address_and_speech(self):
        doc = sample('000001', '秘密★5年', '加急', '关于开展检查的通知', '市办〔2024〕2号',
                     '各区人民政府，', '市直各单位、各有关部门：', '具体要求如下：', '各位代表：')
        doc.paragraphs[3].alignment = Align.CENTER
        doc.paragraphs[5].paragraph_format.first_line_indent = Pt(28)
        out = self.format(doc)
        self.assertEqual(values(out), [0, 0, 0, None, None, None, 0, 200, 200])
        self.assertEqual(out.paragraphs[5].paragraph_format.first_line_indent, Pt(28))
        for t in ('各位代表：', '各位领导、同志们：', '张三委员:', '某某发展有限公司：'):
            self.assertEqual(values(self.format(sample(t, '请遵照执行'))), [0, 200])

    def test_addresses_and_colon_fallback(self):
        for heading in ('科技司：', '科技处，服务处：', '科技司，服务处：', '科技处，服务司:',
                        '信息中心：', '各位领导、各位同事：', '各位专家：', '各有关方面：',
                        '综合专班：', '创新联盟：', '创新联盟:'):
            doc = sample('关于年度计划的通知', heading, '下一步工作：', '正文。')
            doc.paragraphs[0].alignment = Align.CENTER
            self.assertEqual(values(self.format(doc))[1:], [0, 200, 200], heading)
        long_address = '各县（市、区）领导小组，各园区党工委、管委会，各人民团体、市属各企业：'
        self.assertEqual(values(self.format(sample(long_address, '正文。'))), [0, 200])
        doc = sample('科技司，', '信息中心、服务处：', '正文。')
        self.assertEqual(values(self.format(doc)), [0, 0, 200])
        for text in ('工作清单：', '一是提高效率：', '具体工作要求：', '主要包括以下几个方面：', '一、目标：', '现将事项通知如下:',
                     '请转交科技司：', '工作安排，服务处：', '已完成。创新联盟：', '时间：', '工作计划如下：'):
            self.assertEqual(values(self.format(sample(text, '正文。'))), [200, 200], text)
        self.assertEqual(values(self.format(sample('正文。', '创新联盟：'))), [200, 200])

    def test_preserve_indented_address(self):
        for heading in ('科技司：', '各位同事：', '信息中心：'):
            doc = sample(heading, '正文。')
            doc.paragraphs[0]._p.get_or_add_pPr().get_or_add_ind().set(qn('w:firstLineChars'), '125')
            out = self.format(doc, first_line_indent_chars=3)
            self.assertEqual(values(out), [125, 300])
            self.assertEqual(values(self.format(out)), [125, 200])
        doc = sample('各位领导：', '正文。')
        style = doc.styles.add_style('InsetAddress', WD_STYLE_TYPE.PARAGRAPH)
        style.paragraph_format.left_indent = Pt(24)
        style.paragraph_format.first_line_indent = Pt(12)
        doc.paragraphs[0].style = style
        p = self.format(doc).paragraphs[0]
        self.assertFalse(p._p.xpath('./w:pPr/w:ind'))
        self.assertEqual(p.style.paragraph_format.first_line_indent, Pt(12))
        self.assertEqual(p.style.paragraph_format.left_indent, Pt(24))
        for pad in ('　　', '    ', '\t'):
            p = self.format(sample(pad + '科技司：', '正文。')).paragraphs[0]
            self.assertEqual(p.text, pad + '科技司：')
            self.assertIsNone(first(p))

    def test_text_manual_address_padding(self):
        for ext in ('txt', 'md'):
            src, dst = self.folder / ('source.' + ext), self.folder / 'target.docx'
            src.write_text('　　科技司：\n正文。', encoding='utf8')
            proc = WordProcessor(DEFAULT_CONFIG)
            try:
                proc.format_document(str(src), str(dst))
            finally:
                proc._cleanup_temp_files()
            out = Document(dst)
            self.assertEqual(out.paragraphs[0].text, '　　科技司：')
            self.assertEqual(values(out), [None, 200])

    def test_split_title_and_imprint(self):
        doc = sample('市人民政府办公室文件', '某政办〔2025〕23号', '市人民政府办公室',
                     '关于开展全市安全', '工作检查的通知', '各有关单位：', '现将有关事项通知如下：',
                     '市人民政府办公室', '2025年1月1日', '（此件公开发布）', '抄送：市委办公室。',
                     '市人民政府办公室 2025年1月1日印发')
        self.assertEqual(values(self.format(doc)), [None]*5 + [0, 200, None, None, 200, None, None])

    def test_prose_and_short_paragraphs(self):
        for t in ('工作要求', '请遵照执行', '特此通知', '一是重点如下：', '现将有关事项通知如下：',
                  '各单位必须落实以下要求：', '请各单位：', '政策解读，内容如下。'):
            self.assertEqual(values(self.format(sample(t, '正文'))), [200, 200], t)

    def test_headings_alignment_and_styles(self):
        for mode in ('smart', 'preserve', 'all'):
            doc = sample('一、居中', '（一）右对齐', '1.第三级', '（1）第四级', '普通正文', '（二）标题。正文')
            parent = doc.styles.add_style('CenterParent', WD_STYLE_TYPE.PARAGRAPH)
            parent.paragraph_format.alignment = Align.CENTER
            child = doc.styles.add_style('Child', WD_STYLE_TYPE.PARAGRAPH)
            child.base_style = parent
            doc.paragraphs[0].style = child
            doc.paragraphs[1].alignment = Align.RIGHT
            doc.paragraphs[4].style = child
            doc.paragraphs[4].alignment = Align.LEFT
            out = self.format(doc, first_line_indent_mode=mode)
            self.assertEqual(values(out), [None, None, 200, 200, None if mode == 'preserve' else 200, 200])
            self.assertEqual(alignment(out.paragraphs[0]), Align.CENTER)
            self.assertEqual(alignment(out.paragraphs[1]), Align.RIGHT)
            for p, level in zip(out.paragraphs, [0, 1, 2, 3]):
                self.assertEqual(p._p.xpath('./w:pPr/w:outlineLvl/@w:val'), [str(level)])
            self.assertEqual(out.paragraphs[0].runs[0].font.name, DEFAULT_CONFIG['h1_font'])
            self.assertEqual(out.paragraphs[-1].text, '（二）标题。正文')

    def test_inherited_indent_and_zero(self):
        doc = sample('样式缩进', '字符缩进', '　　全角', '    半角')
        parent = doc.styles.add_style('Parent', WD_STYLE_TYPE.PARAGRAPH)
        parent.paragraph_format.first_line_indent = Pt(18)
        doc.paragraphs[0].style = parent
        doc.paragraphs[1]._p.get_or_add_pPr().get_or_add_ind().set(qn('w:firstLineChars'), '100')
        self.assertEqual(values(self.format(doc, first_line_indent_mode='preserve')), [200]*4)
        for n in range(4):
            out = self.format(doc, first_line_indent_chars=n)
            self.assertEqual(values(out), [100*n]*4)
            self.assertEqual([p.text for p in out.paragraphs][-2:], ['全角', '半角'])
            if not n:
                self.assertEqual(out.paragraphs[0].paragraph_format.first_line_indent.pt, 0)
            self.assertEqual(values(self.format(out, first_line_indent_chars=n)), values(out))

    def test_special_layout_and_unconverted_number(self):
        doc = sample('时间\t地点', '\t条目', '项目', '列表', '正文')
        doc.paragraphs[2].paragraph_format.first_line_indent = Pt(-16)
        add_list(doc, 100, [{'fmt': 'cardinalText', 'text': '%1.'}])
        numbered(doc.paragraphs[3], 100, 0)
        out = self.format(doc)
        self.assertEqual(values(out), [None]*4 + [200])
        self.assertEqual(out.paragraphs[1].text, '\t条目')
        self.assertEqual(out.paragraphs[2].paragraph_format.first_line_indent.pt, -16)
        self.assertEqual(out.paragraphs[3]._p.xpath('./w:pPr/w:numPr/w:numId/@w:val'), ['100'])

    def test_auto_and_manual_heading(self):
        doc = sample('自动编号', '二、手写编号', '正文')
        add_list(doc, 100, [{'fmt': 'japaneseCounting', 'text': '%1、', 'suffix': 'tab'}])
        numbered(doc.paragraphs[0], 100, 0)
        out = self.format(doc)
        self.assertEqual(out.paragraphs[0].text, '一、自动编号')
        self.assertEqual(values(out), [200]*3)

    def test_attachment_boundaries_and_disabled_options(self):
        doc = sample('正文。', '附件：1.项目', '2.名单', '附件1', '工作安排', '各单位：', '正文。')
        doc.paragraphs[3].paragraph_format.page_break_before = True
        doc.paragraphs[4].alignment = Align.CENTER
        doc.add_table(rows=1, cols=1).cell(0, 0).text = '表内段落'
        for enabled in (True, False):
            out = self.format(doc, enable_attachment_formatting=enabled)
            self.assertEqual(values(out), [200, 200 if enabled else None, None, 0 if enabled else None,
                                           None, 0, 200])
            self.assertTrue(out.paragraphs[3].paragraph_format.page_break_before)
            self.assertIsNone(first(out.tables[0].cell(0, 0).paragraphs[0]))

    def test_text_first_address_and_old_text_mode(self):
        for suffix in ('txt', 'md'):
            for mode in ('smart', 'all', 'preserve'):
                src = self.folder / ('input.' + suffix)
                dst = self.folder / 'output.docx'
                src.write_text('各有关单位：\n请遵照执行。\n', encoding='utf8')
                proc = WordProcessor(dict(DEFAULT_CONFIG, first_line_indent_mode=mode))
                try:
                    proc.format_document(str(src), str(dst))
                finally:
                    proc._cleanup_temp_files()
                out = Document(dst)
                self.assertEqual(first(out.paragraphs[0]), {'smart': 0, 'all': 200, 'preserve': None}[mode])
                self.assertEqual(first(out.paragraphs[1]), 200)

    def test_no_title_and_separate_attachment_opening(self):
        for ext in ('txt', 'md'):
            src = self.folder / ('input.' + ext)
            dst = self.folder / 'out.docx'
            src.write_text('第一句就是正文。\n附件1\n检查安排\n各位嘉宾：\n请遵照执行。', encoding='utf8')
            proc = WordProcessor(DEFAULT_CONFIG)
            try:
                proc.format_document(str(src), str(dst))
            finally:
                proc._cleanup_temp_files()
            out = Document(dst)
            self.assertEqual(values(out), [200, 0, None, 0, 200])
            self.assertEqual(alignment(out.paragraphs[2]), Align.CENTER)

    def test_paged_description_above_signature_is_not_a_new_title(self):
        for sign in [('市政府办公室 2024 年 6 月 6 日',), ('市政府办公室', '2024年6月6日')]:
            doc = sample('正文。', '附件：年度工作安排', *sign)
            doc.paragraphs[1].paragraph_format.page_break_before = True
            out = self.format(doc)
            self.assertEqual(len(doc.paragraphs), len(out.paragraphs))
            self.assertEqual(first(out.paragraphs[1]), 200)
            self.assertTrue(out.paragraphs[1].paragraph_format.page_break_before)
            self.assertIsNone(first(out.paragraphs[2]))

    def test_list_prefix_whitespace_and_spaced_number(self):
        doc = sample('正文。', '　　附件：1.实施方案', '2 .第二项', '附 件 1：', '一、开始')
        doc.paragraphs[1].paragraph_format.first_line_indent = Pt(-16)
        doc.paragraphs[3].paragraph_format.page_break_before = True
        out = self.format(doc)
        self.assertEqual(values(out), [200, 200, None, 0, 200])
        self.assertEqual(out.paragraphs[1].runs[-1].text, '1.实施方案')
        self.assertFalse(out.paragraphs[2]._p.xpath('./w:pPr/w:outlineLvl'))

    def test_config(self):
        self.assertEqual(wfp_cli.normalize_config({})['first_line_indent_mode'], 'smart')
        settings = {}
        wfp_cli.apply_set_overrides(settings, ['first_line_indent_mode=all', 'first_line_indent_chars=0'])
        self.assertEqual(wfp_cli.normalize_config(settings)['first_line_indent_mode'], 'all')
        for bad in ({'first_line_indent_mode': 'auto'}, {'first_line_indent_chars': -1}):
            with self.assertRaises(ValueError):
                wfp_cli.normalize_config(bad)
