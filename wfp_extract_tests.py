"""Synthetic and end-to-end tests for sample format extraction."""
import io
import json
from pathlib import Path
from contextlib import redirect_stdout, redirect_stderr
from unittest.mock import patch

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.shared import Pt, Cm

import wfp_cli
from wfp_attachment_tests import AttachmentTestCase
from wfp_config import DEFAULT_CONFIG
from wfp_core import WordProcessor
from wfp_extract import extract, analyze_document, Report
from wfp_numbering_tests import add_list, numbered


def style(run, font='FangSong', size=15):
    run.font.name = 'Arial'
    run.font.size = Pt(size)
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), font)


def body(font='FangSong', n=3):
    doc = Document()
    normal = doc.styles['Normal']
    style(normal, font)
    normal.paragraph_format.line_spacing = Pt(27.5)
    normal.paragraph_format.left_indent = Cm(1.5)
    custom = doc.styles.add_style('正文样式', WD_STYLE_TYPE.PARAGRAPH)
    custom.base_style = normal
    for i in range(n):
        p = doc.add_paragraph(f'这是第{i}段正文，主要用于测试样本文档。', custom)
        p._p.get_or_add_pPr().get_or_add_ind().set(qn('w:firstLineChars'), '150')
    return doc


class ExtractionTests(AttachmentTestCase):
    def fields(self, doc):
        return analyze_document(doc, WordProcessor(DEFAULT_CONFIG))

    def saved(self, doc, name='sample.docx'):
        path = self.folder / name
        doc.save(path)
        return path

    def test_inheritance_units_and_roundtrip(self):
        doc = body()
        doc.sections[0].top_margin = Cm(3.2)
        path = self.saved(doc)
        original = path.read_bytes()
        report = extract([path])
        self.assertEqual(path.read_bytes(), original)
        config = report.config(DEFAULT_CONFIG)
        expected = dict(body_font='仿宋', english_font='Arial', body_size=15, line_spacing=27.5,
                        margin_top=3.2, first_line_indent_chars=1.5, left_indent_cm=1.5)
        for key, value in expected.items():
            self.assertEqual(config[key], value, key)
        self.assertFalse(config['use_custom_english_font'])
        out = self.format(body('SimSun'), **config)
        fields = self.fields(out)
        self.assertEqual(fields['body_font'], '仿宋')
        self.assertEqual(fields['line_spacing'], ('pt', 27.5))
        self.assertEqual(fields['first_line_indent_chars'], 1.5)
        self.assertEqual(fields['page_number_align'], '奇偶分页')
        self.assertEqual(fields['page_number_size'], 14)

    def test_titles_numbering_and_inline_scope(self):
        doc = Document()
        for text, font, size in [('测试发〔2026〕3号', '仿宋', 16), ('关于开展', '标题字体', 21),
                                 ('专项工作的通知', '标题字体', 21), ('——副标题', '楷体', 14)]:
            style(self.paragraph(doc, text, True).runs[0], font, size)
        add_list(doc, 100, [{'fmt': 'decimal', 'text': '%1.', 'suffix': 'tab'}])
        for text in ['一、要求。', '（一）部署。', '落实。', '2.总结。']:
            p = doc.add_paragraph(text)
            if text == '落实。':
                numbered(p, 100, 0)
            style(p.runs[0], 'SimHei', 17)
            p.runs[0].bold = True
            p.add_run('后续正文的字体绝不能用于前面标题的投票。' * 4)
        before = doc._element.xml
        result = self.fields(doc)
        self.assertEqual(doc._element.xml, before)
        self.assertEqual(result['title_font'], '标题字体')
        self.assertEqual(result['subtitle_size'], 14)
        for level in ('h1', 'h2', 'h3'):
            self.assertEqual(result[level + '_font'], '黑体', level)
            self.assertEqual(result[level + '_bold'], 'bold')
        self.assertNotIn('body_font', result)

    def test_agreement_and_long_document(self):
        paths = [self.saved(body(f, n), f'{i}.docx') for i, (f, n) in enumerate(
            [('FangSong', 2), ('仿宋', 3), ('SimSun', 100)])]
        duplicate = self.folder / 'copy.docx'
        duplicate.write_bytes(paths[2].read_bytes())
        report = extract(paths + [duplicate])
        self.assertEqual(len(report.duplicates), 1)
        self.assertEqual(report.candidate('body_font'), ('仿宋', '推荐'))
        self.assertEqual(report.config(DEFAULT_CONFIG)['body_font'], '仿宋')
        report = extract([paths[0], paths[2]])
        self.assertEqual(report.candidate('body_font'), (None, '无多数'))
        self.assertEqual(report.config({'body_font': '测试字体'})['body_font'], '测试字体')

    def test_weak_evidence_manual_only(self):
        report = Report(samples=[('a', {'line_spacing': ('multiple', 1.5)}), ('b', {'body_size': 13})])
        self.assertEqual(report.config(DEFAULT_CONFIG), DEFAULT_CONFIG)
        override = report.config(DEFAULT_CONFIG, {'line_spacing'})
        self.assertEqual(override['line_spacing_unit'], 'multiple')
        self.assertEqual(override['line_spacing_multiple'], 1.5)
        self.assertEqual(override['body_size'], 16)
        self.assertNotIn('body_font', self.fields(body(n=1)))

    def test_internal_disagreement_and_mixed_units(self):
        doc = body(n=4)
        for p in doc.paragraphs[:2]:
            style(p.runs[0], '黑体')
        for p in doc.paragraphs:
            p.paragraph_format.line_spacing = 1.5
        fields = self.fields(doc)
        self.assertNotIn('body_font', fields)
        self.assertEqual(fields['line_spacing'], ('multiple', 1.5))
        self.assertEqual(fields['body_size'], 15)

    def test_section_and_table(self):
        doc = body()
        doc.sections[0].left_margin = Cm(3.6)
        doc.add_section().left_margin = Cm(1)
        title = self.paragraph(doc, '表1 工作任务清单', True)
        style(title.runs[0], '黑体', 12)
        table = doc.add_table(3, 2)
        for i, row in enumerate(table.rows):
            for cell in row.cells:
                r = cell.paragraphs[0].add_run('项目' if not i else '具体内容')
                style(r, '黑体' if not i else '宋体', 12)
                r.bold = not i
        fields = self.fields(doc)
        self.assertEqual(fields['margin_left'], 3.6)
        self.assertEqual(fields['table_caption_size'], 12)
        self.assertEqual(fields['table_header_bold'], 'bold')
        self.assertEqual(fields['table_font'], '宋体')
        self.assertEqual(fields['body_font'], '仿宋')

    def test_legacy_failure_and_cleanup(self):
        doc = self.saved(body())
        bad = self.folder / 'bad.docx'
        bad.write_bytes(b'invalid')
        legacy = self.folder / 'test.wps'
        legacy.write_bytes(b'legacy')
        copies = []
        def convert(source, dest):
            copies.append(Path(dest))
            Path(dest).write_bytes(doc.read_bytes())
        with patch.object(WordProcessor, '_com_available', return_value=False), \
             patch.object(WordProcessor, '_convert_legacy_with_soffice', side_effect=convert):
            report = extract([bad, legacy])
        self.assertEqual(len(report.samples), 1)
        self.assertEqual(len(report.errors), 1)
        self.assertFalse(copies[0].exists())
        self.assertEqual(legacy.read_bytes(), b'legacy')
        with patch.object(WordProcessor, '_com_available', return_value=False), \
             patch.object(WordProcessor, '_convert_legacy_with_soffice', side_effect=RuntimeError('无转换器')):
            report = extract([legacy, doc])
        self.assertEqual(len(report.errors), 1)
        self.assertEqual(len(report.samples), 1)

    def test_attachment_fallback_and_caption(self):
        doc = body()
        p = doc.add_paragraph('附件1')
        p.paragraph_format.page_break_before = True
        style(p.runs[0], '黑体')
        style(self.paragraph(doc, '附件标题', True).runs[0], '华文中宋', 20)
        for i in range(7):
            style(doc.add_paragraph('这是附件自己的正文，不能覆盖主文。').runs[0], '宋体', 13)
        style(self.paragraph(doc, '图1 示例', True).runs[0], '楷体', 12)
        fields = self.fields(doc)
        self.assertEqual(fields['attachment_font'], '黑体')
        self.assertEqual(fields['title_font'], '华文中宋')
        self.assertEqual(fields['body_font'], '仿宋')
        self.assertEqual(fields['figure_caption_font'], '楷体')

    def test_fractional_spacing_and_review(self):
        doc = body()
        for p in doc.paragraphs:
            pp = p._p.get_or_add_pPr()
            pp.get_or_add_spacing().set(qn('w:line'), '539.99999')
            pp.get_or_add_ind().set(qn('w:firstLineChars'), '700')
        fields = self.fields(doc)
        self.assertEqual(fields['line_spacing'], ('pt', 27))
        report = Report(samples=[('a', fields)])
        self.assertEqual(report.candidate('first_line_indent_chars'), (7, '请复核'))
        self.assertEqual(report.config(DEFAULT_CONFIG)['first_line_indent_chars'], 2)

    def test_cli_config_errors_and_stdout(self):
        source = self.saved(body())
        target = self.folder / 'result.json'
        base = self.folder / 'base.json'
        base.write_text('{"title_size":24}', encoding='utf-8')
        args = ['extract-config', str(source), '--config', str(base)]
        with redirect_stderr(io.StringIO()), redirect_stdout(io.StringIO()) as out:
            self.assertEqual(wfp_cli.main(args), 0)
            self.assertEqual(wfp_cli.main(args + ['-o', str(target)]), 0)
            result = json.loads(out.getvalue())
            self.assertEqual(result['title_size'], 24)
            self.assertEqual(result['body_font'], '仿宋')
            self.assertEqual(wfp_cli.main(['extract-config', 'missing.doc', '-o', str(target)]), 1)
            self.assertEqual(wfp_cli.main(args + ['-o', str(source)]), 1)
        self.assertEqual(wfp_cli.load_config(target)[0], result)
