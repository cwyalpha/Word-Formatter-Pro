"""Conservative signature detection, date parsing and cross-platform font metrics.

This module has no GUI or Office dependency. It never creates or removes paragraphs.
"""
from datetime import date
from contextlib import contextmanager
from copy import deepcopy
from functools import lru_cache
import os
import math
from pathlib import Path
import re
import sys
import struct
import unicodedata

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph
from docx.text.run import Run

try:
    from fontTools.ttLib import TTLibError
except ImportError:
    class TTLibError(Exception):
        pass

_FONT_ERRORS = (ImportError, OSError, ValueError, KeyError, TTLibError)


_DIGITS = dict(zip('零〇○Ｏ一二三四五六七八九', (0, 0, 0, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9)))
_DATE_PART = r'[0-9零〇○Ｏ一二三四五六七八九十]+'
_DATE_CN = re.compile(r'^(?P<year>' + _DATE_PART + r')\s*年\s*(?P<month>' + _DATE_PART
                      + r')\s*月\s*(?P<day>' + _DATE_PART + r')\s*日$')
_DATE_NUMERIC = re.compile(r'^(?P<year>[0-9]{4})(?P<sep>[-/])(?P<month>[0-9]{1,2})'
                           r'(?P=sep)(?P<day>[0-9]{1,2})$')
_ORG_SUFFIX = re.compile(r'(?:人民政府|委员会|人民法院|人民检察院|研究院|研究所|办公室|办事处|'
                         r'工作组|领导小组|指挥部|管理局|总公司|分公司|公司|学校|大学|学院|医院|'
                         r'协会|学会|中心|党委|党组|党支部|党总支|总工会|工会|团委|'
                         r'政府|省委|市委|县委|区委|乡委|镇委|街道办|机关|管委会|党工委|联合会|理事会|分局|分行|支行|支队|大队|专班|[部厅局处科室院所站社厂])$')
_REVISIONS = ('ins', 'del', 'moveFrom', 'moveTo', 'pPrChange', 'rPrChange',
              'moveFromRangeStart', 'moveToRangeStart', 'numberingChange')
_UNSAFE = ('drawing', 'pict', 'object', 'fldChar', 'instrText', 'fldSimple', 'sdt',
           'footnoteReference', 'endnoteReference', 'sym', 'altChunk') + _REVISIONS
_TAIL_NOTE = re.compile(r'^[（(](?:此件|本文|本件|联系人|联系电话|联系方式|公开|不予公开|主动公开|依申请公开)')
_IMPRINT_DATE = re.compile(r'\d{4}年\d{1,2}月\d{1,2}日印发[。.]?$')
_NEW_TITLE = re.compile(r'通知|预案|方案|意见|办法|报告|规定|细则|公告|计划|制度|条例')
_TAIL_COPY = re.compile(r'^(?:抄送|抄报|印发机关|印发日期|印送)[：:]')


def _chinese_number(value, year=False):
    if value.isascii() and value.isdigit():
        if year and len(value) != 4:
            raise ValueError('year must have four digits')
        return int(value)
    if year:
        if len(value) != 4 or any(ch not in _DIGITS for ch in value):
            raise ValueError('year must have four digits')
        return int(''.join(str(_DIGITS[ch]) for ch in value))
    if '十' in value:
        if value.count('十') != 1:
            raise ValueError('invalid Chinese number')
        left, right = value.split('十')
        if (left and (len(left) != 1 or left not in _DIGITS or _DIGITS[left] == 0)
                or right and (len(right) != 1 or right not in _DIGITS or _DIGITS[right] == 0)):
            raise ValueError('invalid Chinese number')
        return (_DIGITS[left] if left else 1) * 10 + (_DIGITS[right] if right else 0)
    if not 1 <= len(value) <= 2 or any(ch not in _DIGITS for ch in value):
        raise ValueError('invalid Chinese number')
    return int(''.join(str(_DIGITS[ch]) for ch in value))


def parse_signature_date(text):
    """Return a real calendar date, or None; never infer a missing year/month/day."""
    value = unicodedata.normalize('NFKC', text.strip()).replace(' ', '')
    match = _DATE_CN.fullmatch(value) or _DATE_NUMERIC.fullmatch(value)
    if match is None:
        return None
    try:
        return date(_chinese_number(match['year'], year=True), _chinese_number(match['month']),
                    _chinese_number(match['day']))
    except (ValueError, KeyError, OverflowError):
        return None


def signature_line(text):
    """Combined signatory and date are never split, even at a manual line break."""
    match = re.fullmatch(r'(.{2,60}?)\s*([0-9０-９〇零○Ｏ一二三四五六七八九十年月日/\- \u3000]{8,32})', text.strip())
    return bool(match and SignatureFormatter.organization_text(match[1].strip())
                and parse_signature_date(match[2]))


def _font_key(name):
    return ''.join(ch for ch in name.casefold() if ch.isalnum())


@lru_cache(maxsize=1)
def _font_candidates():
    """Read font locations, including per-user fonts; do not run desktop utilities."""
    candidates = {}
    folders = []
    if sys.platform.startswith('win'):
        windows_fonts = Path(os.environ.get('WINDIR', r'C:\Windows')) / 'Fonts'
        folders = [windows_fonts, Path(os.environ.get('LOCALAPPDATA', str(Path.home())))
                   / 'Microsoft' / 'Windows' / 'Fonts']
        try:
            import winreg
            for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
                try:
                    with winreg.OpenKey(hive, r'SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts') as handle:
                        index = 0
                        while True:
                            try:
                                label, filename, _ = winreg.EnumValue(handle, index)
                            except OSError:
                                break
                            index += 1
                            if not isinstance(filename, str):
                                continue
                            path = Path(os.path.expandvars(filename))
                            if not path.is_absolute():
                                path = windows_fonts / path
                            if path.is_file():
                                candidates.setdefault(str(path), set()).add(_font_key(label))
                except OSError:
                    continue
        except ImportError:
            pass
    elif sys.platform == 'darwin':
        folders = [Path('/System/Library/Fonts'), Path('/Library/Fonts'), Path.home() / 'Library/Fonts']
    else:
        folders = [Path('/usr/share/fonts'), Path('/usr/local/share/fonts'), Path.home() / '.fonts',
                   Path(os.environ.get('XDG_DATA_HOME', str(Path.home() / '.local/share'))) / 'fonts']
        folders += [Path(folder) / 'fonts' for folder in
                    os.environ.get('XDG_DATA_DIRS', '/usr/local/share:/usr/share').split(os.pathsep) if folder]
    for folder in folders:
        try:
            for path in folder.rglob('*'):
                if path.suffix.lower() in ('.ttf', '.otf', '.ttc', '.otc') and path.is_file():
                    candidates.setdefault(str(path), set())
        except OSError:
            continue
    return tuple((path, tuple(labels)) for path, labels in candidates.items())


@lru_cache(maxsize=1024)
def _font_faces(path):
    if Path(path).suffix.lower() in ('.ttc', '.otc'):
        with open(path, 'rb') as stream:
            header = stream.read(12)
        if len(header) != 12:
            raise ValueError('incomplete font collection')
        tag, _, count = struct.unpack('>4sII', header)
        if tag != b'ttcf' or not 1 <= count <= 1024:
            raise ValueError('invalid font collection')
    else:
        count = 1
    faces = []
    for index in range(count):
        with _open_font(path, index) as font:
            names = set()
            for record in font['name'].names:
                if record.nameID in (1, 4, 6, 16):
                    try:
                        names.add(_font_key(record.toUnicode()))
                    except (UnicodeError, LookupError):
                        continue
            flags = font['head'].macStyle
            faces.append((index, frozenset(names), bool(flags & 1), bool(flags & 2)))
    return tuple(faces)


@contextmanager
def _open_font(path, index):
    from fontTools.ttLib import TTFont
    # Also close the input when TTFont rejects a corrupt file during construction.
    with open(path, 'rb') as stream:
        font = TTFont(stream, fontNumber=index, lazy=True)
        try:
            yield font
        finally:
            font.close()


@lru_cache(maxsize=128)
def _find_font(name, bold, italic):
    key = _font_key(name)
    candidates = sorted(_font_candidates(), key=lambda item: not any(key in label for label in item[1]))
    best, score = None, 3
    for path, _ in candidates:
        try:
            for index, names, face_bold, face_italic in _font_faces(path):
                if key not in names:
                    continue
                difference = int(face_bold != bold) + int(face_italic != italic)
                if difference < score:
                    best, score = (path, index), difference
                if score == 0:
                    return best
        except _FONT_ERRORS:
            continue
    return best


@lru_cache(maxsize=64)
def _font_advances(path, index):
    with _open_font(path, index) as font:
        cmap = font.getBestCmap() or {}
        metrics = font['hmtx'].metrics
        units = font['head'].unitsPerEm
        return {code: metrics[glyph][0] / units for code, glyph in cmap.items() if glyph in metrics}


class FontMetrics:
    def __init__(self, log):
        self.log = log
        self.warned = set()

    def measure(self, text, name, size, bold=False, italic=False):
        advances = None
        try:
            found = _find_font(name, bold, italic)
            if found:
                advances = _font_advances(*found)
        except _FONT_ERRORS:
            pass
        if advances is None or any(ord(ch) not in advances for ch in text):
            if name not in self.warned:
                self.warned.add(name)
                self.log('落款测宽：字体“{}”不可用或缺少字形，使用全角／半角宽度估算；'
                         '字体替换后的最终位置请在 Office/WPS 检查。'.format(name))
        total = 0.0
        for ch in text:
            if advances is not None and ord(ch) in advances:
                width = advances[ord(ch)]
            elif unicodedata.combining(ch):
                width = 0.0
            else:
                width = 1.0 if unicodedata.east_asian_width(ch) in ('W', 'F', 'A') else 0.5
            total += width * size
        return total


class SignatureFormatter:
    """Detect on original paragraphs; apply only to a confirmed, safe pair."""
    def __init__(self, processor):
        self.processor = processor
        self.config = processor.config
        self.log = processor._log
        self.metrics = FontMetrics(self.log)

    def text(self, para):
        return self.processor._paragraph_text(para)

    @staticmethod
    def has(para, tags):
        return any(para._p.find('.//' + qn('w:' + tag)) is not None for tag in tags)

    def blank(self, block):
        return (isinstance(block, Paragraph) and not self.text(block).strip()
                and not self.has(block, _UNSAFE + ('br', 'cr', 'sectPr', 'bookmarkStart', 'bookmarkEnd',
                                                  'commentRangeStart', 'commentRangeEnd')))

    def organization(self, para):
        return self.organization_text(self.text(para).strip())

    @staticmethod
    def organization_text(text):
        pieces = re.split(r'\s+', text)
        if len(pieces) > 1 and sum(bool(_ORG_SUFFIX.search(piece)) for piece in pieces) > 1:
            return False
        return (2 <= len(text) <= 60 and bool(_ORG_SUFFIX.search(text))
                and not re.search(r'[。；;：:！？!?\n\t、，,]|[（(](?:公章|印章|盖章|签章)', text)
                and not text.startswith(('附件', '抄送', '抄报', '印发', '主送'))
                and not re.match(r'^(?:请|由|联系|详见|根据|按照|本次|有关|如需|负责|参加|截至)', text)
                and not re.match(r'^(?:[一二三四五六七八九十]+[、.]|[（(]|[0-9]+[.、])', text))

    @staticmethod
    def _enabled(node):
        return node is not None and node.get(qn('w:val'), '1').lower() not in ('0', 'false', 'off')

    def safe(self, para, date_line=False):
        from wfp_indent import layout, properties
        if self.has(para, _UNSAFE + ('cr', 'sectPr', 'framePr')) or layout(para).numbered:
            return False
        text = self.text(para)
        breaks = list(para._p.iter(qn('w:br')))
        if breaks and not (date_line and len(breaks) == 1 and breaks[0].get(qn('w:type')) == 'page'
                           and text.rstrip(' \u3000').endswith('\n')):
            return False
        if '\n' in text.rstrip(' \u3000\n') or re.search(r'[^\S \u3000\n]', text):
            return False
        bidi = False
        for props in properties(para):
            if props is None:
                continue
            flag = props.find(qn('w:bidi'))
            if flag is not None:
                bidi = self._enabled(flag)
            direction = props.find(qn('w:textDirection'))
            if direction is not None and direction.get(qn('w:val')) != 'lrTb':
                return False
        if bidi:
            return False
        for run in self.processor._iter_inline_runs(para):
            if self._effective_flag(para, run, 'rtl'):
                return False
            props = run._r.rPr
            if props is None:
                continue
            for tag, default in (('spacing', '0'), ('w', '100'), ('position', '0'), ('vertAlign', 'baseline')):
                node = props.find(qn('w:' + tag))
                if node is not None and node.get(qn('w:val')) != default:
                    return False
        return True

    def _tail_status(self, blocks, i, end):
        """Return the reason for review, an empty string for a clear end, or None for body text."""
        copy = note = False
        boundary = self.has(blocks[i], ('br', 'sectPr'))
        for j in range(i + 1, end):
            p = blocks[j]
            if not isinstance(p, Paragraph):
                return '日期后有表格，文稿边界不明确'
            text = re.sub(r'\s+', '', self.text(p))
            if not text:
                if self.has(p, _UNSAFE):
                    return '日期旁有图片、域或修订'
                boundary |= self.has(p, ('sectPr', 'br'))
                continue
            if re.match(r'^附(?:件|表|录)(?:\d+|[一二三四五六七八九十]+)?(?:[：:]|$)', text):
                return ''
            if (_TAIL_NOTE.match(text) and text.endswith(('）', ')'))) or text.startswith(('附注：', '附注:')):
                note = True
                continue
            if _TAIL_COPY.match(text):
                copy = True
                continue
            if len(text) <= 80 and _IMPRINT_DATE.search(text):
                self.imprints.add(p._p)
                copy = True
                continue
            # An imprint may have the issuing office and the print date on separate lines.
            if (j + 1 < end and self.organization_text(text) and isinstance(blocks[j + 1], Paragraph)
                    and _IMPRINT_DATE.fullmatch(re.sub(r'\s+', '', self.text(blocks[j + 1])))):
                self.imprints.add(p._p)
                continue
            if copy and len(text) <= 150 and all(
                    _ORG_SUFFIX.search(name) or name.endswith(('部门', '单位', '同志', '领导', '人武部'))
                    for name in re.split(r'[、，,；;]', text.rstrip('。，,、；;'))):
                self.imprints.add(p._p)
                continue
            if self.processor._get_paragraph_alignment(p) == WD_ALIGN_PARAGRAPH.CENTER:
                title = text
                for other in blocks[j+1:min(end, j+3)]:
                    if not isinstance(other, Paragraph) or (
                            self.processor._get_paragraph_alignment(other) != WD_ALIGN_PARAGRAPH.CENTER):
                        break
                    title += self.text(other).strip()
                if _NEW_TITLE.search(title) and (note or boundary or p.paragraph_format.page_break_before
                                                 or (len(text) >= 5 and _NEW_TITLE.search(text[-2:]))):
                    return ''
            return None
        return ''

    @staticmethod
    def _joint(text):
        return sum(bool(_ORG_SUFFIX.search(s)) for s in re.split(r'[\s、，,；;]+', text)) > 1

    def _candidate(self, blocks, start, last, excluded, attachments, reason):
        """Collect the signatories first, including unsafe neighbours that must stay in place."""
        p = blocks[last]
        if signature_line(self.text(p)):
            return last, '单位与日期同段'
        previous = last - 1
        while previous >= start:
            item = blocks[previous]
            if not isinstance(item, Paragraph):
                reason = '署名与日期间有表格'
            elif self.text(item).strip():
                break
            elif not self.safe(item):
                reason = '署名与日期间有对象或分隔符'
            previous -= 1
        if previous < start:
            return last, '日期缺少独立署名'
        unit = blocks[previous]
        name = self.text(unit).strip()
        if unit._p in excluded or unit._p in attachments:
            return last, '日期前为标题或附件条目'
        if self._joint(name):
            reason = '疑似联合署名'
        elif not self.organization(unit):
            if name in ('正文', '普通正文', '特此通知', '特此报告', '特此函告', '请批示', '请审议', '以上请示'):
                return last, '日期前为普通正文'
            if re.fullmatch(r'(?:(?:签发人|负责人|签名|局长|主任)[：: ]*)?[\u4e00-\u9fff]{2,4}', name):
                return previous, '疑似个人签名'
            if re.search(r'[（(](?:公章|印章|盖章|签章)[）)]$', name):
                return previous, '疑似印章占位'
            return last, '缺少可确认的机关署名'
        before = previous - 1
        while before >= start and isinstance(blocks[before], Paragraph):
            neighbour = blocks[before]
            if self.blank(neighbour):
                before -= 1
                continue
            if self.organization(neighbour) or self._joint(self.text(neighbour).strip()):
                reason = '疑似联合署名'
                previous = before
                before -= 1
                continue
            if self.has(neighbour, _UNSAFE):
                reason = '署名前邻接图片、域或修订'
            break
        if not reason and (not self.safe(unit) or not self.safe(p, date_line=True)):
            reason = '署名或日期含图片、域、修订、特殊字距或复杂布局'
        return previous, reason

    def _table_signature(self, table):
        previous = ''
        for node in table._tbl.iter(qn('w:p')):
            text = ''.join(t.text or '' for t in node.iter(qn('w:t'))).strip()
            if text:
                if signature_line(text) or (parse_signature_date(text) and self.organization_text(previous)):
                    return True
                previous = text
        return False

    def classify(self, blocks, attachment_roles, excluded=()):
        """Share the same scan across all indent modes and the optional layout pass."""
        self.protected, self.tables, self.imprints = set(), set(), set()
        self.review = self.kept = 0
        enabled = self.config.get('enable_signature_formatting', False)
        if not enabled:
            self.log('落款专项排版未开启，保留候选的原有段落布局。')
        roles = {}
        boundaries = [i for i, block in enumerate(blocks) if isinstance(block, Paragraph)
                      and attachment_roles.get(block._p, {}).get('kind') == 'body']
        for section, (start, end) in enumerate(zip([0] + boundaries, boundaries + [len(blocks)])):
            label = '主文'
            if section:
                number = attachment_roles[blocks[start]._p].get('number')
                label = f'附件{number}' if number else f'第{section}个附件'
            for i in range(start, end):
                p = blocks[i]
                if not isinstance(p, Paragraph):
                    if self._table_signature(p):
                        self.tables.add(p._tbl)
                        self.review += 1
                        self.log(f'落款识别：{label}第{i+1}块待复核，表格内疑似落款，保留原表。')
                    continue
                text = self.text(p).strip()
                parsed = parse_signature_date(text)
                dynamic = not parsed and any(re.search(r'\b(?:DATE|CREATEDATE|SAVEDATE|PRINTDATE)\b', v, re.I)
                                             for v in p._p.xpath('.//w:instrText/text() | .//w:fldSimple/@w:instr'))
                if not (parsed or dynamic or signature_line(text)) or p._p in attachment_roles:
                    continue
                reason = self._tail_status(blocks, i, end)
                if reason is None:
                    self.log(f'落款识别：{label}第{i+1}段后仍有正文，跳过。')
                    continue
                first, reason = self._candidate(blocks, start, i, excluded, attachment_roles, reason)
                if dynamic:
                    reason = '动态日期域'
                self.protected.update(b._p for b in blocks[first:i+1] if isinstance(b, Paragraph))
                location = f'{label}第{first+1}至{i+1}块'
                if reason:
                    self.review += 1
                    self.log(f'落款识别：{location}待复核，{reason}，保留原布局。')
                    continue
                if not enabled or (section and not self.config.get('signature_include_attachments')):
                    self.kept += 1
                    why = '专项排版未开启' if not enabled else '未选择附件落款'
                    self.log(f'落款识别：{location}仅保护，{why}。')
                    continue
                unit = blocks[first]
                info = {'unit': unit, 'date': p, 'parsed': parsed, 'label': location,
                        'blank_before': first > start and self.blank(blocks[first - 1]),
                        'between': blocks[first + 1:i], 'index': first + 1}
                roles[unit._p] = {'info': info, 'kind': 'unit'}
                roles[p._p] = {'info': info, 'kind': 'date'}
                self.log(f'落款识别：{location}确认独立机关署名及有效日期。')
        return roles

    @staticmethod
    def _trim_padding(para):
        nodes = list(para._p.iter(qn('w:t')))
        for seq, strip in ((nodes, str.lstrip), (reversed(nodes), str.rstrip)):
            for node in seq:
                value = strip(node.text or '', ' \u3000')
                if value != (node.text or ''):
                    node.text = value
                    node.set(qn('xml:space'), 'preserve')
                if value:
                    break

    @staticmethod
    def _effective_flag(para, run, key):
        if run is not None and getattr(run.font, key) is not None:
            return getattr(run.font, key)
        for style in (run.style if run is not None else None, para.style):
            seen = set()
            while style is not None and style.style_id not in seen:
                seen.add(style.style_id)
                value = getattr(style.font, key)
                if value is not None:
                    return value
                style = style.base_style
        return False

    def _measure_paragraph(self, para, replacement=None):
        size = int(float(self.config.get('body_size', 16)) * 2) / 2
        body_font = self.config.get('body_font', '仿宋_GB2312')
        english_font = self.config.get('english_font', body_font) if self.config.get('use_custom_english_font') else body_font
        if replacement is not None:
            segments = [(text, Run(node.getparent(), para))
                        for node, text in self._replacement_values(para, replacement)]
        else:
            segments = [(self.processor._inline_run_text(run), run) for run in self.processor._iter_inline_runs(para)]
        # Strip only outside padding while retaining formatting changes within the text.
        if replacement is None:
            combined = ''.join(text for text, _ in segments)
            begin, end = len(combined) - len(combined.lstrip()), len(combined.rstrip())
            offset = 0
            trimmed = []
            for text, run in segments:
                trimmed.append((text[max(0, begin - offset):max(0, min(len(text), end - offset))], run))
                offset += len(text)
            segments = trimmed
        total = 0.0
        for text, run in segments:
            for ch in text:
                font = english_font if ch.isascii() else body_font
                total += self.metrics.measure(ch, font, size, self._effective_flag(para, run, 'bold'),
                                              self._effective_flag(para, run, 'italic'))
        return total

    @staticmethod
    def _replacement_values(para, new_text):
        nodes = list(para._p.iter(qn('w:t')))
        # Measure and write using the same trimmed text spans. Never assign
        # date digits to a run that originally held only positioning spaces.
        original = ''.join(n.text or '' for n in nodes)
        start = len(original) - len(original.lstrip(' \u3000'))
        stop = len(original.rstrip(' \u3000'))
        pos = 0
        remaining = new_text
        for node in nodes:
            end = pos + len(node.text or '')
            length = max(0, min(end, stop) - max(start, pos))
            value = remaining if pos < stop <= end else remaining[:length]
            pos = end
            remaining = remaining[len(value):]
            yield node, value

    @classmethod
    def _replace_text(cls, para, new_text):
        """Keep the original text nodes, wrappers and all range markers."""
        for node, value in cls._replacement_values(para, new_text):
            node.text = value
            node.set(qn('xml:space'), 'preserve')

    @staticmethod
    def _set_before(para, value, unit='pt'):
        spacing = para._p.get_or_add_pPr().get_or_add_spacing()
        spacing.set(qn('w:beforeAutospacing'), '0')
        spacing.set(qn('w:before'), str(int(round(value * 20))) if unit == 'pt' else '0')
        spacing.set(qn('w:beforeLines'), str(int(round(value * 100))) if unit == 'lines' else '0')
        p_pr = para._p.get_or_add_pPr()
        contextual = p_pr.find(qn('w:contextualSpacing'))
        if contextual is None:
            contextual = OxmlElement('w:contextualSpacing')
            p_pr.insert_element_before(contextual, 'w:mirrorIndents', 'w:suppressOverlap', 'w:jc',
                                       'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap',
                                       'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange')
        contextual.set(qn('w:val'), '0')

    @staticmethod
    def _disable_run_grid(run):
        properties = run._r.get_or_add_rPr()
        snap = properties.find(qn('w:snapToGrid'))
        if snap is None:
            snap = OxmlElement('w:snapToGrid')
            properties.insert_element_before(snap, 'w:vanish', 'w:webHidden', 'w:color', 'w:spacing',
                                             'w:w', 'w:kern', 'w:position', 'w:sz', 'w:szCs', 'w:highlight',
                                             'w:u', 'w:effect', 'w:bdr', 'w:shd', 'w:fitText', 'w:vertAlign',
                                             'w:rtl', 'w:cs', 'w:em', 'w:lang', 'w:eastAsianLayout',
                                             'w:specVanish', 'w:oMath', 'w:rPrChange')
        snap.set(qn('w:val'), '0')

    @staticmethod
    def _disable_automatic_spacing(para):
        # East Asian auto-spacing otherwise adds quarter-em gaps around date digits,
        # making the displayed width differ from the font's advance widths.
        order = ('autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing',
                 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection',
                 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange')
        p_pr = para._p.get_or_add_pPr()
        for tag in ('autoSpaceDE', 'autoSpaceDN', 'adjustRightInd', 'snapToGrid'):
            element = p_pr.find(qn('w:' + tag))
            if element is None:
                element = OxmlElement('w:' + tag)
                p_pr.insert_element_before(element, *('w:' + successor for successor in order[order.index(tag) + 1:]))
            element.set(qn('w:val'), '0')

    @staticmethod
    def _section_for_paragraph(doc, para):
        # sectPr describes the section ending at that paragraph; body sectPr is last.
        sections = list(doc.sections)
        section_index = 0
        for element in doc.element.body:
            if element is para._p:
                break
            if element.tag == qn('w:p') and element.find('./' + qn('w:pPr') + '/' + qn('w:sectPr')) is not None:
                section_index += 1
        return sections[min(section_index, len(sections) - 1)]

    def _usable_width(self, doc, para):
        section = self._section_for_paragraph(doc, para)
        cols = section._sectPr.find(qn('w:cols'))
        if cols is not None and (int(cols.get(qn('w:num'), '1')) > 1 or len(cols.findall(qn('w:col'))) > 1):
            return None
        direction = section._sectPr.find(qn('w:textDirection'))
        if direction is not None and direction.get(qn('w:val')) not in (None, 'lrTb'):
            return None
        width = section.page_width.pt if section.page_width else 595.28
        left = section.left_margin.pt if section.left_margin else 0
        right = section.right_margin.pt if section.right_margin else 0
        gutter = section.gutter.pt if section.gutter else 0
        return width - left - right - gutter

    @classmethod
    def _indent_character_size(cls, doc, para=None):
        # Word/WPS character indents use the document's default paragraph font size,
        # not the run or paragraph-mark size of the particular signature paragraph.
        styles = {element.get(qn('w:styleId')): element
                  for element in doc.styles.element.findall(qn('w:style'))}
        current = next((element for element in styles.values()
                        if element.get(qn('w:type')) == 'paragraph'
                        and element.get(qn('w:default')) in ('1', 'true', 'on')), styles.get('Normal'))
        visited = set()
        while current is not None and current not in visited:
            visited.add(current)
            size = current.find('./' + qn('w:rPr') + '/' + qn('w:sz'))
            if size is not None:
                break
            parent = current.find(qn('w:basedOn'))
            current = styles.get(parent.get(qn('w:val'))) if parent is not None else None
        else:
            size = doc.styles.element.find('./' + qn('w:docDefaults') + '/' + qn('w:rPrDefault')
                                            + '/' + qn('w:rPr') + '/' + qn('w:sz'))
        try:
            points = float(size.get(qn('w:val'))) / 2 if size is not None else 0
            if para is not None:
                grid = cls._section_for_paragraph(doc, para)._sectPr.find(qn('w:docGrid'))
                if grid is not None and grid.get(qn('w:type')) in ('linesAndChars', 'snapToChars'):
                    points += int(grid.get(qn('w:charSpace'), '0')) / 4096
            return points if math.isfinite(points) and points > 0 else None
        except (ValueError, TypeError):
            return None

    def format(self, doc, info, apply_color):
        unit, date_para = info['unit'], info['date']
        normalized = '{:04d}年{}月{}日'.format(info['parsed'].year, info['parsed'].month, info['parsed'].day)
        original_date = self.text(date_para)
        date_text = normalized if self.config.get('signature_normalize_date', False) else original_date.strip()
        # OOXML font sizes are stored in half-points, just like _set_run_font.
        size = int(float(self.config.get('body_size', 16)) * 2) / 2
        if size <= 0:
            self.log('落款排版：正文字号无效，保留落款。')
            return False
        em = self.metrics.measure('国', self.config.get('body_font', '仿宋_GB2312'), size)
        unit_width = self._measure_paragraph(unit)
        date_width = self._measure_paragraph(date_para, date_text if self.config.get('signature_normalize_date') else None)
        width = self._usable_width(doc, unit)
        layout = self.config.get('signature_layout', 'sealed')
        if layout == 'sealed':
            date_right = 4 * em
            unit_right = date_right + (date_width - unit_width) / 2
        else:
            unit_right = 2 * em
            date_right = unit_right + unit_width - 2 * em - date_width
            shift = max(0, 2 * em - date_right)
            unit_right += shift
            date_right += shift
        if (width is None or min(unit_right, date_right) < 0
                or unit_width + unit_right > width or date_width + date_right > width):
            self.log('落款排版：{}落款超出版心或为多栏布局，保留，不缩小字号。'.format(info['label']))
            return False
        indent_character_size = self._indent_character_size(doc, unit)
        if indent_character_size is None:
            self.log(f"落款排版：{info['label']}无法确定文档字符缩进基准，保留落款，待复核。")
            return False
        # Do not edit the original nodes until every layout check above has passed.
        self._trim_padding(unit)
        self._trim_padding(date_para)
        if self.config.get('signature_normalize_date', False):
            self._replace_text(date_para, normalized)
        for para, right in ((unit, unit_right), (date_para, date_right)):
            self._disable_automatic_spacing(para)
            self.processor._apply_font_to_runs(para, self.config.get('body_font', '仿宋_GB2312'), size,
                                              set_color=apply_color)
            for run in self.processor._iter_inline_runs(para):
                self._disable_run_grid(run)
            p_pr = para._p.get_or_add_pPr()
            # Explicit zeros override inherited first-line/character indents.
            ind = p_pr.get_or_add_ind()
            for key in ('left', 'right', 'start', 'end', 'leftChars', 'rightChars', 'startChars',
                        'endChars', 'firstLine', 'firstLineChars', 'hanging', 'hangingChars'):
                ind.attrib.pop(qn('w:' + key), None)
            para.paragraph_format.left_indent = Pt(0)
            para.paragraph_format.first_line_indent = Pt(0)
            para.paragraph_format.right_indent = Pt(right)
            # Character indents inherited from styles override twip values in Word/WPS.
            # Shadow both legacy and start/end character attributes, using the document
            # font size for their unit while retaining twip values for other readers.
            right_chars = str(int(round(right / indent_character_size * 100)))
            for key, value in (('leftChars', '0'), ('startChars', '0'), ('rightChars', right_chars),
                               ('endChars', right_chars), ('firstLineChars', '0'), ('hangingChars', '0')):
                ind.set(qn('w:' + key), value)
            mark = Run(OxmlElement('w:r'), para)
            self.processor._set_run_font(mark, self.config.get('body_font', '仿宋_GB2312'), size)
            self._disable_run_grid(mark)
            mark_properties = p_pr.find(qn('w:rPr'))
            if mark_properties is None:
                mark_properties = OxmlElement('w:rPr')
                p_pr.insert_element_before(mark_properties, 'w:sectPr', 'w:pPrChange')
            for property_name in ('rFonts', 'snapToGrid', 'sz'):
                for old in list(mark_properties.findall(qn('w:' + property_name))):
                    mark_properties.remove(old)
                mark_properties.append(deepcopy(mark._r.rPr.find(qn('w:' + property_name))))
            para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            spacing = p_pr.get_or_add_spacing()
            spacing.set(qn('w:afterAutospacing'), '0')
            spacing.set(qn('w:after'), '0')
            spacing.set(qn('w:afterLines'), '0')
            self.processor._apply_line_spacing(para, 'line_spacing', 'line_spacing_unit',
                                               'line_spacing_multiple', 28)
            para.paragraph_format.keep_together = True
        unit.paragraph_format.keep_with_next = True
        self._set_before(date_para, 0)
        # Retain explicit page breaks. They take priority over keeping the pair on one page.
        for blank in info['between']:
            blank.paragraph_format.keep_with_next = True
        if info['between']:
            self.log('落款间距：署名与日期之间已有空段，保留原有段落。')
        mode = self.config.get('signature_before_spacing_mode', 'auto')
        if mode == 'custom':
            self._set_before(unit, float(self.config.get('signature_before_spacing', 0)),
                             self.config.get('signature_before_spacing_unit', 'pt'))
        elif mode == 'auto' and layout == 'unsealed':
            if info['blank_before']:
                self.log('落款间距：署名前已有空段，保留并不追加30磅段前间距。')
            else:
                self._set_before(unit, 30)
        if self.text(date_para) != original_date and self.config.get('signature_normalize_date', False):
            self.log('落款日期：{} → {}。'.format(original_date.strip(), normalized))
        self.log('落款排版：{}采用{}，署名右缩进{:.2f}磅，日期右缩进{:.2f}磅。'.format(
            info['label'], '盖章公文文字布局' if layout == 'sealed' else '不盖章布局', unit_right, date_right))
        return True
