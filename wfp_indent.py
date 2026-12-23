"""Local paragraph layout and addressee detection. Never change text during the scan."""
from dataclasses import dataclass
import re

from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from wfp_numbering import W, _effective_indent
from wfp_signature import SignatureFormatter


@dataclass(frozen=True)
class Layout:
    alignment: str
    first: bool
    hanging: bool
    numbered: bool
    toc: bool
    left: bool


def properties(para):
    """Lowest priority first. Broken basedOn chains must not loop forever."""
    styles = para.part.styles.element
    yield styles.find('/'.join(qn('w:' + k) for k in ('docDefaults', 'pPrDefault', 'pPr')))
    style = para.style
    chain = []
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        chain.append(style.element.pPr)
        style = style.base_style
    yield from reversed(chain)
    yield para._p.pPr


def layout(para):
    cascade = [p for p in properties(para) if p is not None]
    align, num = None, None
    for p in cascade:
        jc = p.find(qn('w:jc'))
        if jc is not None:
            align = jc.get(qn('w:val'))
        number = p.find(qn('w:numPr') + '/' + qn('w:numId'))
        if number is not None:
            num = number.get(qn('w:val'))
    ind = _effective_indent(cascade, W)

    def nonzero(key):
        value = ind.get(qn('w:' + key + 'Chars'), ind.get(qn('w:' + key), '0'))
        return value not in ('0', '0.0', '')

    style = para.style
    toc = style is not None and bool(re.match(r'^(?:toc|目录)\s*\d+', style.name or '', re.I))
    return Layout(align, nonzero('firstLine'), nonzero('hanging'), num not in (None, '0'), toc,
                  nonzero('left') or nonzero('start'))


def alignment(para):
    try:
        direct = para.alignment
        if direct is not None:
            return direct
    except ValueError:
        pass
    return {'left': Align.LEFT, 'start': Align.LEFT, 'center': Align.CENTER,
            'right': Align.RIGHT, 'end': Align.RIGHT, 'both': Align.JUSTIFY,
            'distribute': Align.JUSTIFY, 'mediumKashida': Align.JUSTIFY,
            'highKashida': Align.JUSTIFY, 'lowKashida': Align.JUSTIFY,
            'thaiDistribute': Align.JUSTIFY}.get(layout(para).alignment)


_HEADER = re.compile(r'^(?:\d{6}|(?:绝密|机密|秘密)(?:★.{1,15})?|特急|加急|平急|特提|★|'
                     r'.{1,25}[〔\[【]\d{4}[〕\]】][\d\-—]+号|[^，。；：]{2,35}文件)$')
_ADDRESS = re.compile(r'(?:政府|单位|部门|机关|委会|委员会|办公室|办事处|街道办|街道|乡镇|'
                      r'开发区|管委|处室|科室|子公司|团队|团体|联合会|理事会|中心|小组|指挥部|支队|大队|分行|支行|公司|集团|企业|机构|组织|管委会|'
                      r'学校|大学|学院|医院|协会|学会|工会|党委|党组|支部|党委会|'
                      r'司局|厅局|局处|纪委|纪检组|纪检监察组|监委|党工委|政协|人大常委会|专班|工作组|推进组|领导小组|'
                      r'基地|分支机构|基层组织|联席会议|有关方面|负责人|领导们?|同志们?|代表们?|同事们?|委员们?|'
                      r'专家们?|朋友们?|来宾们?|老师们?|同学们?|同仁们?|嘉宾们?|成员们?|同胞们?|'
                      r'先生们?|女士们?|职工们?|会员们?|'
                      r'各位|[委办部厅局司处科室院所站社厂镇乡县区村市省馆台队校园场])(?:[（(][^()（）]{1,14}[）)])?$')
_PROSE = re.compile(r'^(?:请|现将|现就|根据|为进一步|关于|按照|通知|要求|具体|说明|附件|'
                    r'抄送|抄报|印送|印发|主送|联系|[一二三四五六七八九十]是|[一二三四五六七八九十]+、|[（(]|\d+[.．])|'
                    r'如下|[。！？!?：:]')
_ADDRESS_SEPARATOR = re.compile(r'[、，,；;](?![^（(）)]*[）)])')
_ACTION = re.compile(r'应当|必须|请于|应向|应报|报送至|请各|需向|应将|要向|转交|报请|提交给|发送至|移交至')
_INTRO = re.compile(r'^(?:现将|现就|经研究|现予|现对|主要|以下|有关事项|本次|特此|为贯彻|为落实)|'
                    r'如下|包括|分为|分别为|主要有|以下|下列|需要|应当|提出|明确|强调|指出|建议|决定|安排如下|'
                    r'(?:要求|事项|内容|目标|任务|情况|措施|安排|原则|意见|依据|标准|步骤|问题|方案|'
                    r'时间|地点|人员|方式|电话|地址|名单|清单|原因|背景|结果|说明|材料|职责|重点|范围|方面|例如|注意|附件|备注|详情|计划|提示|建议|目的|如下)$')
_IMPRINT = re.compile(r'^(?:(?:抄送|抄报|主送|印送|印发机关|印发日期)\s*[:：]|'
                      r'.{1,60}\d{4}年\s*\d{1,2}月\s*\d{1,2}日\s*印发$)')


def address_line(text):
    # Check every name, including the first one in a comma-separated address.
    if re.search(r'[。！？!?]|[：:].+', text):
        return False
    names = _ADDRESS_SEPARATOR.split(text.rstrip('：:、，,；;'))
    return all(name and not _PROSE.search(name) and not _ACTION.search(name)
               and _ADDRESS.search(name) for name in names)


def short_address(text):
    # A fallback for unlisted names only at the opening, never a document-wide colon rule.
    if not text.endswith(('：', ':')) or not 2 <= len(text[:-1]) <= 20:
        return False
    names = _ADDRESS_SEPARATOR.split(text[:-1])
    return all(re.fullmatch(r'[\u3400-\u9fffA-Za-z][\u3400-\u9fffA-Za-z0-9（）()·]{1,19}', name)
               and not (_PROSE.search(name) or _ACTION.search(name) or _INTRO.search(name))
               for name in names)


def addressee(lines):
    """Match a complete address, never a sentence based on the final colon alone."""
    count = 0
    for line in lines:
        text = re.sub(r'\s+', '', line)
        if not text:
            return 0
        last = text.endswith(('：', ':'))
        if not address_line(text):
            return 0
        count += 1
        if last:
            return count
    return 0


def leading_address(processor, blocks):
    lines = []
    for p in blocks:
        if not isinstance(p, Paragraph):
            break
        t = processor._paragraph_text(p).strip()
        if t:
            lines.append(t)
            if len(lines) == 16 or t.endswith(('：', ':')):
                break
    return addressee(lines)


class IndentPlan:
    """Snapshot decisions by paragraph element, independent of later paragraph insertions."""

    def __init__(self, processor, blocks, attachments, titles, is_text):
        self.processor = processor
        self.mode = processor.config.get('first_line_indent_mode', 'smart')
        self.is_text = is_text
        self.roles = {}
        self.layouts = {}
        self.applied = self.addresses = self.kept = 0
        self.titles = {blocks[i]._p for i in titles}
        section = []
        for p in blocks:
            if not isinstance(p, Paragraph):
                section.append((None, ''))
                continue
            text = processor._paragraph_text(p).strip()
            if not text:
                continue
            kind = attachments.get(p._p, {}).get('kind')
            if kind == 'body':
                self._classify(section)
                section = []
            if kind in ('body', 'list_item') or (kind and not processor.config.get('enable_attachment_formatting')):
                self.roles[p._p] = '附件标识或清单原布局'
                continue
            self.layouts[p._p] = layout(p)
            section.append((p, text))
        self._classify(section)

    def _classify(self, section):
        if self.mode != 'smart' or not section:
            return
        signatures = SignatureFormatter(self.processor)
        # Only inspect the opening. Some exported notices split a left-aligned
        # title over several paragraphs between the letterhead and addressee.
        opening = []
        for p, text in section:
            if p is None:
                break
            compact = re.sub(r'\s+', '', text)
            if len(opening) >= 16:
                break
            if _HEADER.fullmatch(compact):
                self.roles[p._p] = '版头' if re.fullmatch(r'\d{6}|(?:绝密|机密|秘密)(?:★.*)?|特急|加急|平急|特提', compact) else '发文信息'
                continue
            if p._p in self.titles or self.layouts[p._p].alignment == 'center':
                for before, label in opening:
                    if signatures.organization(before) or re.fullmatch(r'[A-D]类', label):
                        self.roles[before._p] = '发文信息'
                opening.clear()
                continue
            if re.search(r'[。！？!?]|如下[:：]$', compact) or self.processor._is_level_heading(compact):
                break
            opening.append((p, compact))
            if compact.endswith(('：', ':')):
                break
        # Never skip a short ordinary paragraph just to reach a later colon.
        for i, (p, text) in enumerate(opening):
            count = addressee(t for _, t in opening[i:])
            info = self.layouts[p._p]
            if (not count and i < 4 and short_address(text)
                    and not (info.first or info.left or info.hanging or info.numbered or info.toc)
                    and not self.processor._paragraph_text(p)[:1].isspace()):
                count = 1
                self.processor._log(f'抬头识别：开头顶格短段以冒号结尾，保留顶格（{text}）')
            if count:
                for entry, _ in opening[i:i+count]:
                    self.roles[entry._p] = '抬头'
                break
            if re.fullmatch(r'[A-D]类', text) or signatures.organization(p):
                self.roles[p._p] = '发文信息'
                continue
            if len(text) <= 60 and ('关于' in text or (i and text.endswith(
                    ('通知', '批复', '报告', '通报', '请示', '函', '意见', '决定', '纪要')))):
                self.roles[p._p] = '公文题名'
                continue
            break

        for p, text in section:
            if p is not None and _IMPRINT.match(text):
                self.roles[p._p] = '版记'

    def apply(self, para, index, heading=False, list_head=False):
        """Decide once, before heading text is split into styled runs."""
        proc = self.processor
        text = proc._paragraph_text(para)
        info = self.layouts.get(para._p)
        role = self.roles.get(para._p)
        reason = role
        if info:
            if info.alignment in ('center', 'right', 'end'):
                reason = '居中' if info.alignment == 'center' else '右对齐'
            elif info.numbered:
                reason = '保留自动编号'
            elif info.toc or '\t' in text or (info.hanging and not (heading or list_head) and role != '抬头'):
                reason = '目录、制表符或悬挂列表'
            elif role == '抬头' and (info.first or info.left or info.hanging or text != text.lstrip()):
                # Respect intentional offsets, including those inherited from a style.
                reason = '抬头原有缩进'
            elif role in ('抬头', '版头'):
                proc._strip_leading_whitespace(para)
                ind = para._p.get_or_add_pPr().get_or_add_ind()
                for attr in ('hanging', 'hangingChars', 'start', 'startChars'):
                    ind.attrib.pop(qn('w:' + attr), None)
                for attr in ('left', 'leftChars', 'firstLine', 'firstLineChars'):
                    ind.set(qn('w:' + attr), '0')
                para.alignment = Align.LEFT
            elif not role and self.mode == 'preserve' and not heading and not self.is_text:
                spaces = len(text) - len(text.lstrip())
                if spaces > 5 or (spaces == 0 and not info.first):
                    reason = '保留原有顶格或前导空白'
                    para.alignment = Align.JUSTIFY
        if reason:
            if role == '抬头':
                self.addresses += 1
            else:
                self.kept += 1
            proc._log(f'段落 {index}：保留特殊布局（{reason}）')
        else:
            proc._strip_leading_whitespace(para)
            proc._apply_text_indent_and_align(para)
            self.applied += 1
            proc._log(f'段落 {index}：{"层级标题" if heading else "正文"}应用首行缩进（{self.mode}）')

    def summary(self):
        return (f'缩进策略 {self.mode}：应用首行设置 {self.applied} 段，'
                f'保护抬头 {self.addresses} 段，保留特殊布局 {self.kept} 段。')
