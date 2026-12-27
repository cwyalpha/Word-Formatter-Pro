"""Read-only sample analysis. Each distinct document casts at most one vote per option."""
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from hashlib import sha256
from pathlib import Path
import re

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from lxml import etree

from wfp_config import DEFAULT_CONFIG
from wfp_core import (WordProcessor, RE_HEADING_H1, RE_HEADING_H2, RE_HEADING_H3,
                      RE_HEADING_H4, _initialize_com_for_thread, _uninitialize_com_for_thread)
from wfp_indent import IndentPlan
from wfp_numbering import (W, _Definitions, _Counters, _effective_indent, _label,
                           NumberingConversionError)
from wfp_signature import SignatureFormatter


LABELS = {
    'margin_top': '上边距', 'margin_bottom': '下边距', 'margin_left': '左边距',
    'margin_right': '右边距', 'footer_distance': '页脚距边界',
    'page_number_align': '页码对齐', 'page_number_font': '页码字体', 'page_number_size': '页码字号',
    'body_font': '正文字体', 'body_size': '正文字号', 'line_spacing': '正文行距',
    'first_line_indent_chars': '首行缩进', 'paragraph_indent': '左右缩进',
    'english_font': '数字和字母字体',
}
for _prefix, _label_name in (('title', '主标题'), ('subtitle', '副标题'), ('h1', '一级标题'),
                             ('h2', '二级标题'), ('h3', '三级标题'), ('attachment', '附件标识'),
                             ('figure_caption', '图片标题'), ('table_caption', '表格标题'),
                             ('table_header', '表头'), ('table', '表格')):
    for _suffix, _name in (('_font', '字体'), ('_size', '字号'), ('_bold', '加粗'),
                           ('_line_spacing', '行距')):
        if _prefix + _suffix in DEFAULT_CONFIG:
            LABELS[_prefix + _suffix] = _label_name + _name

ALIASES = {'simsun': '宋体', 'simhei': '黑体', 'fangsong': '仿宋', 'kaiti': '楷体',
           'fangsong_gb2312': '仿宋_GB2312', 'kaiti_gb2312': '楷体_GB2312',
           'microsoft yahei': '微软雅黑'}
META = re.compile(r'签发人|〔文号〕|[〔【\[（(]\s*\d{4}\s*[〕】\]）)]\s*\d*\s*号|'
                  r'^(?:特急|加急|急件|绝密|机密|秘密|目\s*录|\d{6}|第\s*\d+\s*期)$|'
                  r'^[（(]?[〇零一二三四五六七八九\d]{4}年')
CAPTION = re.compile(r'^(图|表)\s*[一二三四五六七八九十\d]')
CJK = re.compile(r'[\u3400-\u9fff]')
LATIN = re.compile('[a-zA-Z0-9]')


def changes(key, value):
    """Units and amounts must always be applied together."""
    if key.endswith('line_spacing'):
        unit, amount = value
        return {key + '_unit': unit, key if unit == 'pt' else key + '_multiple': amount}
    if key == 'paragraph_indent':
        unit, left, right = value
        return {'paragraph_indent_unit': unit, 'left_indent_' + unit: left, 'right_indent_' + unit: right}
    return {key: value}


def current_value(config, key):
    if key.endswith('line_spacing'):
        unit = config[key + '_unit']
        return unit, config[key if unit == 'pt' else key + '_multiple']
    if key == 'paragraph_indent':
        unit = config['paragraph_indent_unit']
        return unit, config['left_indent_' + unit], config['right_indent_' + unit]
    return config[key]


def display(key, value):
    if value is None:
        return '—'
    if isinstance(value, tuple):
        unit = {'pt': '磅', 'multiple': '倍', 'chars': '字符', 'cm': '厘米'}[value[0]]
        return ' / '.join(str(n) for n in value[1:]) + ' ' + unit
    if isinstance(value, str):
        return {'inherit': '跟随正文', 'bold': '加粗', 'normal': '不加粗',
                'preserve': '保留原样'}.get(value, value)
    unit = '磅' if key.endswith('_size') else '字符' if key == 'first_line_indent_chars' else '厘米'
    return f'{value:g} {unit}'


@dataclass
class Report:
    samples: list = field(default_factory=list)
    errors: list = field(default_factory=list)
    duplicates: list = field(default_factory=list)
    converted: list = field(default_factory=list)

    def votes(self, key):
        return Counter(fields[key] for _, fields in self.samples if key in fields)

    def candidate(self, key):
        counts = self.votes(key)
        if not counts:
            return None, '未识别'
        value, n = counts.most_common(1)[0]
        if 2 * n <= sum(counts.values()):
            return None, '无多数'
        if n < 2 and len(self.samples) > 1:
            return value, '仅一份'
        if key == 'first_line_indent_chars' and value > 4:
            return value, '请复核'
        return value, '推荐'

    def config(self, base, selected=None):
        result = dict(base)
        for key in LABELS:
            value, state = self.candidate(key)
            if value is not None and (state == '推荐' if selected is None else key in selected):
                result.update(changes(key, value))
        return result

    def describe(self, key):
        counts = self.votes(key)
        return '，'.join([f'{display(key, v)} × {n}' for v, n in counts.most_common()]
                        + [f'缺失或文内不一致 {len(self.samples) - sum(counts.values())} 份'])


def _attr(node, tag, key='val'):
    child = node.find(qn('w:' + tag)) if node is not None else None
    return child.get(qn('w:' + key)) if child is not None else None


def _read(nodes, tag, key='val'):
    for node in reversed(nodes):
        value = _attr(node, tag, key)
        if value is not None:
            return value


def _consensus(counts, minimum=1):
    if counts:
        value, n = counts.most_common(1)[0]
        if n >= minimum and n * 10 >= sum(counts.values()) * 7:
            return value


def _theme(doc):
    fonts = {}
    for rel in doc.part.rels.values():
        if rel.is_external or not rel.reltype.endswith('/theme'):
            continue
        root = etree.fromstring(rel.target_part.blob, etree.XMLParser(resolve_entities=False, no_network=True))
        ns = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
        for family in ('major', 'minor'):
            group = root.find('.//' + ns + 'fontScheme/' + ns + family + 'Font')
            if group is None:
                continue
            for suffix, tag in [('Ascii', 'latin'), ('HAnsi', 'latin'), ('EastAsia', 'ea')]:
                el = group.find(ns + tag)
                if el is not None:
                    fonts[family + suffix] = el.get('typeface')
            if not fonts.get(family + 'EastAsia'):
                hans = group.find(ns + 'font[@script="Hans"]')
                if hans is not None:
                    fonts[family + 'EastAsia'] = hans.get('typeface')
    return fonts


class Reader:
    """Resolve properties from document defaults, style chains and direct overrides."""
    def __init__(self, doc):
        numbering = next((r.target_part.element for r in doc.part.rels.values()
                          if not r.is_external and r.reltype.endswith('/numbering')), None)
        self.defs = _Definitions(doc.styles.element, numbering, W)
        self.counters = _Counters(W)
        self.theme = _theme(doc)
        self.defaults = {}
        for name in ('pPr', 'rPr'):
            self.defaults[name] = doc.styles.element.find(
                'w:docDefaults/w:' + name + 'Default/w:' + name, {'w': W})

    def label(self, p):
        try:
            data = self.defs.paragraph_properties(p._p)
            if data:
                num, level, levels = data[:3]
                return _label(levels, level, self.counters.advance(num, level, levels), W)
        except NumberingConversionError:
            return ''
        return ''

    def props(self, p, name):
        sid = _attr(p._p.pPr, 'pStyle') or self.defs.default_style
        seq = [self.defaults[name]]
        seq.extend(style.find(qn('w:' + name)) for style in self.defs.style_chain(sid))
        if name == 'pPr':
            seq.append(p._p.pPr)
        return [node for node in seq if node is not None]

    def font(self, seq, latin=False):
        for node in reversed(seq):
            for key in (('ascii', 'hAnsi') if latin else ('eastAsia',)):
                theme = _attr(node, 'rFonts', key + 'Theme')
                name = self.theme.get(theme) if theme else _attr(node, 'rFonts', key)
                if name:
                    return ALIASES.get(name.casefold(), name)
                if theme:
                    return None

    def run(self, base, run):
        direct = run._r.rPr
        style = _attr(direct, 'rStyle')
        props = base
        if style:
            props = base + [s.rPr for s in self.defs.style_chain(style) if s.rPr is not None]
        # Bold is a toggle in styles and an absolute value in direct formatting.
        bold = False
        for node in props:
            if node.find(qn('w:b')) is not None and _attr(node, 'b') not in ('false', 'off', '0'):
                bold = not bold
        if direct is not None:
            if direct.find(qn('w:b')) is not None:
                bold = _attr(direct, 'b') not in ('false', 'off', '0')
            props = props + [direct]
        size = float(_read(props, 'sz') or 0) / 2
        return (self.font(props), self.font(props, True), size if 0.5 <= size <= 1638 else None,
                'bold' if bold else 'normal')

    def text(self, p, end=None):
        base = self.props(p, 'rPr')
        fonts, latin, sizes, bold = (Counter() for _ in range(4))
        for run in WordProcessor._iter_inline_runs(p):
            text = WordProcessor._inline_run_text(run)[:end]
            if end is not None:
                end -= len(text)
            cn, en = len(CJK.findall(text)), len(LATIN.findall(text))
            if cn or en:
                f, a, z, b = self.run(base, run)
                if cn:
                    fonts[f] += cn
                    sizes[z] += cn
                    bold[b] += cn
                if en:
                    latin[a] += en
            if end == 0:
                break
        return {'font': _consensus(fonts), 'size': _consensus(sizes), 'bold': _consensus(bold),
                'english': _consensus(latin)}

    def paragraph(self, p, size):
        pp = self.props(p, 'pPr')
        rule = _read(pp, 'spacing', 'lineRule') or 'auto'
        # Some WPS exports store fractional twips instead of integers.
        line = round(float(_read(pp, 'spacing', 'line') or 0))
        info = {}
        if line > 0 and rule in ('auto', 'exact'):
            info['line_spacing'] = ('pt', line / 20) if rule == 'exact' else ('multiple', round(line / 240, 4))
        ind = _effective_indent(pp, W)
        def amount(key):
            return ind.get(qn('w:' + key))
        if amount('firstLineChars') is not None:
            info['first_line_indent_chars'] = round(float(amount('firstLineChars'))) / 100
        elif amount('firstLine') is not None and size:
            # Only map fixed indentation when it represents whole or half characters.
            chars = float(amount('firstLine')) / (20 * size)
            if abs(chars - round(chars * 2) / 2) < .04:
                info['first_line_indent_chars'] = round(chars * 2) / 2
        if info.get('first_line_indent_chars', 0) < 0:
            del info['first_line_indent_chars']
        sides = []
        for old, new in [('left', 'start'), ('right', 'end')]:
            chars = amount(new + 'Chars') or amount(old + 'Chars')
            twips = amount(new) or amount(old)
            if chars is not None:
                sides.append(('chars', round(float(chars)) / 100))
            elif twips is not None:
                sides.append(('cm', round(float(twips) * 2.54 / 1440, 2)))
            else:
                sides.append((None, 0))
        units = {u for u, v in sides if u}
        if len(units) == 1:
            info['paragraph_indent'] = (units.pop(), sides[0][1], sides[1][1])
        return info


def _page(doc, reader, section):
    fields = {}
    if section is None:
        return fields
    for key in ('margin_top', 'margin_bottom', 'margin_left', 'margin_right', 'footer_distance'):
        attr = key[7:] + '_margin' if key.startswith('margin_') else key
        length = getattr(section, attr)
        if length is not None and length.cm >= 0:
            fields[key] = round(length.cm, 2)

    # Resolve linked footers without accessing .footer.paragraphs, which creates a new part.
    refs = {}
    for s in doc.sections:
        for ref in s._sectPr.findall(qn('w:footerReference')):
            refs[ref.get(qn('w:type'))] = ref.get(qn('r:id'))
        if s._sectPr is section._sectPr:
            break
    parity = doc.settings.odd_and_even_pages_header_footer
    align, fonts, sizes = {}, Counter(), Counter()
    for kind in (('default', 'even') if parity else ('default',)):
        part = doc.part.related_parts.get(refs.get(kind))
        if part is None:
            continue
        for el in part.element.findall(qn('w:p')):
            p = Paragraph(el, part)
            code = ''.join(n.text or '' for n in el.iter(qn('w:instrText')))
            code += ' ' + ' '.join(n.get(qn('w:instr'), '') for n in el.iter(qn('w:fldSimple')))
            if not re.search(r'\bPAGE\b', code, re.I):
                continue
            if not list(el.iter(qn('w:tab'))):
                align[kind] = _read(reader.props(p, 'pPr'), 'jc')
            base = reader.props(p, 'rPr')
            for run in WordProcessor._iter_inline_runs(p):
                if run._r.find(qn('w:instrText')) is None and not re.search(r'\d', run.text):
                    continue
                cn, en, size, _ = reader.run(base, run)
                fonts[en or cn] += 1
                sizes[size] += 1
    if align.get('default') == 'center' and (not parity or align.get('even') == 'center'):
        fields['page_number_align'] = '居中'
    elif align.get('default') == 'right' and align.get('even') == 'left':
        fields['page_number_align'] = '奇偶分页'
    for key, counts in [('page_number_font', fonts), ('page_number_size', sizes)]:
        value = _consensus(counts)
        if value:
            fields[key] = value
    return fields


class Evidence:
    def __init__(self, reader):
        self.reader = reader
        self.values = defaultdict(Counter)

    def record(self, p, role, end=None):
        text = self.reader.text(p, end)
        for prop in ('font', 'size', 'bold'):
            key = role + '_' + prop
            if key in LABELS:
                self.values[key][text[prop]] += 1
        if role == 'body' and text['english']:
            self.values['english_font'][text['english']] += 1
        if role in ('title', 'subtitle', 'body', 'table'):
            params = self.reader.paragraph(p, text['size'])
            prefix = '' if role == 'body' else role + '_'
            self.values[prefix + 'line_spacing'][params.get('line_spacing')] += 1
            if role == 'body':
                for key in ('first_line_indent_chars', 'paragraph_indent'):
                    self.values[key][params.get(key)] += 1

    def results(self):
        body = {'body_font', 'body_size', 'line_spacing', 'first_line_indent_chars',
                'paragraph_indent', 'english_font'}
        for key, counts in self.values.items():
            value = _consensus(counts, 2 if key in body else 1)
            if value is not None:
                yield key, value


def _titles(blocks, reader, proc, attachments):
    titles = {}
    opening = True
    main_style = None
    for i, p in enumerate(blocks):
        if not isinstance(p, Paragraph):
            opening = False
            continue
        info = attachments.get(p._p)
        if info:
            opening = info['kind'] == 'body'
            main_style = None
            continue
        if not opening:
            continue
        text = proc._paragraph_text(p).strip()
        if not text:
            if main_style:
                opening = False
            continue
        if (META.search(text) or text.endswith('文件') or proc._has_drawing_or_pict(p)
                or proc._has_field_codes(p)):
            continue
        if (proc._is_level_heading(text) or CAPTION.match(text) or text.endswith(('。', '：', ':'))
                or proc._get_paragraph_alignment(p) != 1):
            opening = False
            continue
        props = reader.text(p)
        style = props['font'], props['size']
        if main_style is None:
            main_style = style
        titles[i] = 'subtitle' if style != main_style or text.startswith('——') else 'title'
    return titles


def analyze_document(doc, proc):
    reader = Reader(doc)
    blocks = list(proc._iter_block_items(doc))
    attachments = proc._classify_attachments(blocks, False)
    titles = _titles(blocks, reader, proc, attachments)
    signatures = SignatureFormatter(proc)
    signatures.classify(blocks, attachments)
    indent = IndentPlan(proc, blocks, attachments, set(titles), False)
    main, annex = Evidence(reader), Evidence(reader)
    target = main
    sections = list(doc.sections)
    section_index = 0
    weights = Counter()
    for i, p in enumerate(blocks):
        if not isinstance(p, Paragraph):
            continue
        idx = section_index
        if p._p.pPr is not None and p._p.pPr.sectPr is not None:
            section_index += 1
        label = reader.label(p)
        original = proc._paragraph_text(p)
        text = original.strip()
        if not text or p._p in signatures.protected or p._p in signatures.imprints:
            continue
        info = attachments.get(p._p)
        if info:
            if info['kind'] == 'body':
                target = annex
                target.record(p, 'attachment', info['prefix_end'])
            continue
        layout = indent.layouts.get(p._p)
        if (not layout or layout.toc or proc._has_drawing_or_pict(p) or proc._has_embedded_object(p)
                or proc._has_field_codes(p) or META.search(text)):
            continue
        if i in titles and not layout.numbered:
            target.record(p, titles[i])
            continue
        if CAPTION.match(text) and layout.alignment == 'center':
            target.record(p, 'figure_caption' if text.startswith('图') else 'table_caption')
            continue
        role = next((name for name, regex in [('h1', RE_HEADING_H1), ('h2', RE_HEADING_H2),
                                              ('h3', RE_HEADING_H3)]
                     if regex.match(label + text)), None)
        if role:
            end = original.index('。') + 1 if '。' in original else None
            target.record(p, role, end)
            continue
        if (p._p in indent.roles or layout.alignment in ('center', 'right', 'end') or layout.hanging
                or layout.numbered or RE_HEADING_H4.match(text) or '\t' in text
                or not CJK.search(text) or (len(text) < 10 and not text.endswith(('。', '！', '？', '；')))):
            continue
        target.record(p, 'body')
        if target is main:
            weights[idx] += 1

    tables = Evidence(reader)
    for table in doc.tables:
        if len(table.rows) < 2:
            continue
        for row, tr in enumerate(table._tbl.tr_lst):
            for tc in tr.tc_lst:
                for el in tc.p_lst:
                    p = Paragraph(el, table)
                    if CJK.search(p.text):
                        tables.record(p, 'table' if row else 'table_header')

    result = dict(annex.results())
    result.update(main.results())
    result.update(tables.results())
    index = 0 if len(sections) == 1 else _consensus(weights)
    if index is not None and index < len(sections):
        result.update(_page(doc, reader, sections[index]))
    return result


def extract(paths, *, soffice=None, timeout=120, log=None, progress=None, cancelled=None):
    """Analyze original DOCX packages and temporary legacy conversions, without formatting."""
    report = Report()
    seen = set()
    proc = WordProcessor(DEFAULT_CONFIG, log, soffice_path=soffice, soffice_timeout=timeout)
    paths = list(map(Path, paths))
    initialized = False
    try:
        for i, path in enumerate(paths, 1):
            if cancelled and cancelled():
                break
            if progress:
                progress(i, len(paths), path.name)
            try:
                ext = path.suffix.lower()
                if ext not in ('.docx', '.doc', '.wps'):
                    raise ValueError('仅支持 DOCX、DOC 和 WPS')
                digest = sha256()
                with path.open('rb') as stream:
                    for chunk in iter(lambda: stream.read(1024 * 1024), b''):
                        digest.update(chunk)
                key = digest.digest()
                if key in seen:
                    report.duplicates.append(str(path))
                    continue
                source = str(path)
                if ext != '.docx':
                    if not initialized:
                        initialized = _initialize_com_for_thread(log)
                    source, _ = proc.convert_to_docx(source)
                    report.converted.append(str(path))
                fields = analyze_document(Document(source), proc)
                if not fields:
                    raise ValueError('没有可识别的格式')
                report.samples.append((str(path), fields))
                seen.add(key)
            except Exception as exc:
                report.errors.append(f'{path.name}：{exc}')
            finally:
                proc._cleanup_temp_files()
    finally:
        try:
            proc.quit_com_app()
        finally:
            _uninitialize_com_for_thread(initialized, log)
    return report
