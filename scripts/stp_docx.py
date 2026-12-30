"""DOCX for BSUIR STP 01–2024. Requires python-docx. Inspection is read-only."""
import argparse
import json
import re
from pathlib import Path
import sys
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

FONT = 'Times New Roman'
PAGE = dict(page_width=210, page_height=297, left_margin=30, right_margin=15,
            top_margin=20, bottom_margin=20)
H1, H2, UN = 'Heading 1', 'Heading 2', 'Без номера'
FIG, TAB, CELL = 'Подпись рисунка', 'Название таблицы', 'Ячейка'


def add_page(section):
    section.footer_distance = Mm(10)
    p = section.footer.paragraphs[0]
    p.style = 'Normal'
    p.alignment = Align.RIGHT
    p.paragraph_format.first_line_indent = Mm(0)
    for part in ('begin', 'code', 'separate', 'result', 'end'):
        if part == 'result':
            p.add_run('1')
            continue
        if part == 'code':
            field = OxmlElement('w:instrText')
            field.set(qn('xml:space'), 'preserve')
            field.text = ' PAGE '
        else:
            field = OxmlElement('w:fldChar')
            field.set(qn('w:fldCharType'), part)
        p.add_run()._r.append(field)


def create():
    d = Document()
    for key, value in PAGE.items():
        setattr(d.sections[0], key, Mm(value))
    for name, alignment, indent, before, after in [
        ('Normal', Align.JUSTIFY, 12.5, 0, 0),
        (H1, Align.LEFT, 12.5, 0, 18), (H2, Align.LEFT, 12.5, 18, 18),
        (UN, Align.CENTER, 0, 0, 18), (FIG, Align.CENTER, 0, 18, 18),
        (TAB, Align.LEFT, 0, 18, 0), (CELL, Align.LEFT, 0, 0, 0)
    ]:
        if name in d.styles:
            st = d.styles[name]
        else:
            st = d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            st.base_style = d.styles['Normal']
        heading = name in (H1, H2, UN)
        st.font.name = FONT
        fonts = st.element.rPr.rFonts
        for key in list(fonts.attrib):
            if key.lower().endswith('theme'):
                del fonts.attrib[key]
        for key in ('ascii', 'hAnsi', 'eastAsia', 'cs'):
            fonts.set(qn('w:' + key), FONT)
        st.font.size = Pt(14)
        st.font.bold = heading
        st.font.italic = False
        st.font.color.rgb = RGBColor(0, 0, 0)
        fmt = st.paragraph_format
        fmt.alignment = alignment
        fmt.first_line_indent = Mm(indent)
        fmt.space_before, fmt.space_after = Pt(before), Pt(after)
        fmt.line_spacing = Pt(18)
        fmt.keep_with_next = heading or name == TAB
        fmt.keep_together = heading or name in (TAB, FIG)
        if heading or name in (TAB, FIG):
            pr = st.element.get_or_add_pPr()
            flag = OxmlElement('w:suppressAutoHyphens')
            pr.insert_element_before(flag, 'w:spacing', 'w:ind', 'w:jc', 'w:outlineLvl')
            st.next_paragraph_style = d.styles['Normal']
        if name == H1:
            fmt.page_break_before = True
    add_page(d.sections[0])
    return d


def lab_table_values(table, header_rows=1):
    """Align the data region of a lab table without modifying headings."""
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as Vertical
    for row in table.rows[header_rows:]:
        for cell in row.cells:
            cell.vertical_alignment = Vertical.CENTER
            for para in cell.paragraphs:
                para.alignment = Align.LEFT


def inspect_lab_tables(d, check):
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as Vertical
    for idx, table in enumerate(d.tables, 1):
        for row_idx, row in enumerate(table.rows, 1):
            if row_idx == 1 or row._tr.xpath('./w:trPr/w:tblHeader[not(@w:val="0" or @w:val="false")]'):
                continue
            for col_idx, cell in enumerate(row.cells, 1):
                paras = [p for p in cell.paragraphs if p.text.strip()]
                if not paras:
                    continue
                loc = f'Таблица {idx}, строка {row_idx}, графа {col_idx}'
                vert = cell.vertical_alignment
                left = all(pick([p.paragraph_format] + [s.paragraph_format for s in chain(p.style)],
                                'alignment') == Align.LEFT for p in paras)
                if not left or vert != Vertical.CENTER:
                    check(loc, 'Со слов пользователя', 'Выравнивание значений',
                          f'слева — {left}, вертикаль — {vert}', 'слева и по центру высоты ячейки', False)


def lab_point(p, number, text, caption=None):
    """Add a body point. The legacy caption parameter is ignored."""
    if p.text or p._p.xpath('.//w:drawing|.//w:fldChar|.//m:oMath'):
        raise ValueError('Передай пустой абзац для нового пункта.')
    number = number.strip().rstrip('.')
    if not text.strip() or not number:
        raise ValueError('Для пункта нужны номер и текст.')
    p.style = 'Normal'
    p.add_run('\t')
    p.add_run(number).bold = True
    p.add_run(' ' + text.strip()).bold = False
    return p


def check_lab_point(p, check, where):
    """Check actual bold spans across runs, ignoring TOC fields."""
    visible = ''.join(r.text for r in p.runs)
    m = re.match(r'^\s*(\d+\.\d+\.\d+)(?=\.?\s|$)', visible)
    if not m:
        return
    style_fonts = [s.font for s in chain(p.style)]
    bold = []
    for r in p.runs:
        value = pick([r.font] + [s.font for s in chain(r.style)] + style_fonts, 'bold')
        bold.extend([bool(value)] * len(r.text))
    a, b = m.span(1)
    tail = visible[b:]
    valid = (tail.startswith(' ') and len(tail) > 1 and not tail[1].isspace()
             and all(bold[a:b]) and not any(bold[b:]) and p.style.name != 'Heading 3')
    check(where, 'Со слов пользователя', 'Пункт третьего уровня', visible.strip()[:55],
          'полужирный номер, один пробел и обычный текст в том же абзаце', valid)


LAB_CODE = 'Текст программы'
LAB_CODE_FONT = 'Courier New'
LAB_CODE_PT = 12
LAB_INLINE = 'Код в тексте'


def lab_inline_style(d):
    """Set only character properties, keeping paragraph spacing intact."""
    if LAB_INLINE not in d.styles:
        d.styles.add_style(LAB_INLINE, WD_STYLE_TYPE.CHARACTER)
    st = d.styles[LAB_INLINE]
    st.font.name = LAB_CODE_FONT
    st.font.size = Pt(LAB_CODE_PT)
    st.font.no_proof = True
    for key in ('eastAsia', 'cs'):
        st.element.rPr.rFonts.set(qn('w:' + key), LAB_CODE_FONT)
    return st


def lab_inline_code(p, text):
    """Append a source identifier or expression to a prose paragraph."""
    return p.add_run(text, style=lab_inline_style(p.part.document))


def lab_code_style(d):
    """Set up the code paragraph style shared by report and appendix listings."""
    if LAB_CODE not in d.styles:
        st = d.styles.add_style(LAB_CODE, WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = d.styles['Normal']
        st.element.get_or_add_rPr().append(OxmlElement('w:noProof'))
    st = d.styles[LAB_CODE]
    st.font.name = LAB_CODE_FONT
    st.font.size = Pt(LAB_CODE_PT)
    fonts = st.element.rPr.rFonts
    for key in list(fonts.attrib):
        if key.lower().endswith('theme'):
            del fonts.attrib[key]
    for key in ('eastAsia', 'cs'):
        fonts.set(qn('w:' + key), LAB_CODE_FONT)
    fmt = st.paragraph_format
    fmt.alignment = Align.LEFT
    fmt.first_line_indent = fmt.left_indent = fmt.right_indent = Mm(0)
    fmt.space_before = fmt.space_after = Pt(0)
    fmt.line_spacing = 1.0
    return st


LAB_FILENAME = 'Имя файла программы'
LAB_CODE_NAMES = {LAB_CODE.casefold(), 'код', 'код программы', 'code', 'source code'}


def lab_code_block(d, source, filename=None, before=None):
    """Add a body excerpt or an appendix file. Pass original, unnumbered source."""
    if not source.strip():
        raise ValueError('Нужен непустой текст программы.')
    if filename is not None and (not filename.strip() or not Path(filename).suffix):
        raise ValueError('Укажи имя файла с расширением.')
    lab_code_style(d)
    add = before.insert_paragraph_before if before is not None else d.add_paragraph
    last = d.paragraphs[-1] if filename and before is None and d.paragraphs else None
    if last is not None and last.style.name == UN and not last.text:
        gap = last
    else:
        gap = add('', style='Normal')
    gap.paragraph_format.keep_with_next = True
    if filename is not None:
        if LAB_FILENAME not in d.styles:
            st = d.styles.add_style(LAB_FILENAME, WD_STYLE_TYPE.PARAGRAPH)
            st.base_style = d.styles['Normal']
        st = d.styles[LAB_FILENAME]
        st.font.name, st.font.size, st.font.bold = FONT, Pt(14), True
        fmt = st.paragraph_format
        fmt.alignment = Align.LEFT
        fmt.keep_with_next = True
        fmt.space_before = fmt.space_after = Pt(0)
        fmt.left_indent = fmt.right_indent = fmt.first_line_indent = Mm(0)
        add(filename, style=st)
        add('', style='Normal').paragraph_format.keep_with_next = True
    lines = source.splitlines()
    for n, line in enumerate(lines, 1):
        p = add('', style=LAB_CODE)
        p.paragraph_format.keep_with_next = n == 1 and len(lines) > 1
        if filename is not None:
            field = OxmlElement('w:fldSimple')
            reset = r' \r 1' if n == 1 else ''
            field.set(qn('w:instr'), r' SEQ CodeLine' + reset + r' \# "000" ')
            field.append(p.add_run(f'{n:03d}')._r)
            p._p.append(field)
        # One presentation tab, followed by the unmodified source line.
        p.add_run('\t')
        if line:
            p.add_run(line)
    if filename is None:
        add('', style='Normal')


def lab_styles(d):
    """Use literal paragraph marks and tabs in reports prepared for this user."""
    for name in ('Normal', H1, H2, UN, FIG, TAB, CELL):
        fmt = d.styles[name].paragraph_format
        fmt.first_line_indent = fmt.left_indent = fmt.right_indent = Mm(0)
        fmt.space_before = fmt.space_after = Pt(0)
    lab_heading_styles(d)
    lab_code_style(d)
    lab_inline_style(d)
    lab_reference_style(d)
    if 'Титульный лист' not in d.styles:
        d.styles.add_style('Титульный лист', WD_STYLE_TYPE.PARAGRAPH)
    st = d.styles['Титульный лист']
    st.base_style = d.styles['Normal']
    st.font.bold = False
    st.paragraph_format.alignment = Align.CENTER
    settings = d.settings.element
    tab = settings.find(qn('w:defaultTabStop'))
    if tab is None:
        tab = OxmlElement('w:defaultTabStop')
        settings.append(tab)
    tab.set(qn('w:val'), str(Mm(12.5).twips))


def lab_cover(d, *, department, subject, number, topic, group, student, position,
              teacher, year, faculty='компьютерных сетей и систем'):
    """Build the first page of a new report. Call after lab_styles()."""
    if d.paragraphs or d.tables or len(d.sections) != 1:
        raise ValueError('Создавай титул на пустой основе.')
    section = d.sections[0]
    width = section.page_width - section.left_margin - section.right_margin
    section.different_first_page_header_footer = True
    footer = section.first_page_footer
    city = footer.paragraphs[0]
    city.style = 'Титульный лист'
    city.alignment = Align.CENTER
    city.text = f'Минск {year}'
    footer.add_paragraph(style='Титульный лист')

    def line(text='', left=False):
        p = d.add_paragraph(style='Титульный лист')
        p.alignment = Align.LEFT if left else Align.CENTER
        p.add_run(text).bold = False
        return p

    def blank(n):
        for _ in range(n):
            line()

    line('Министерство образования Республики Беларусь')
    blank(1)
    line('Учреждение образования')
    line('БЕЛОРУССКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ')
    line('ИНФОРМАТИКИ И РАДИОЭЛЕКТРОНИКИ')
    for name, value in [('Факультет', faculty), ('Кафедра', department), ('Дисциплина', subject)]:
        blank(1)
        line(name + ' ' + ' '.join(value.split()), left=True)
    blank(6)
    line('ОТЧЕТ')
    line(f'по лабораторной работе № {number}')
    blank(1)
    for part in topic.splitlines():
        line(part.upper())
    blank(7)
    roles = [(f'Выполнил ст. гр. {group}', student), (f'Проверил {position}', teacher)]
    # Estimate widths in millimetres. Use ordinary 12.5 mm tabs and check the Word render.
    try:
        from PIL import ImageFont
        font = ImageFont.truetype('times.ttf', 140)
        def measure(text):
            return font.getlength(text) * 25.4 / 720
    except (ImportError, OSError):
        def measure(text):
            return len(text) * 2.25
    step = 12.5
    target = int((width / Mm(1) - max(measure(name) for _, name in roles) - 1) / step)
    for i, (role, name) in enumerate(roles):
        if i:
            blank(1)
        count = max(2, target - int(measure(role) / step))
        line(role + '\t' * count + name, left=True)


def lab_heading_styles(d):
    """Capitalize section headings visually while keeping their text in sentence case for Word."""
    d.styles[H1].font.all_caps = True
    name = 'Раздел без номера'
    if name not in d.styles:
        st = d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = d.styles[UN]
        st.next_paragraph_style = d.styles['Normal']
    d.styles[name].font.all_caps = True
    d.styles[name].paragraph_format.page_break_before = True
    d.styles[H1].paragraph_format.page_break_before = True
    for st in d.styles:
        if st.name.lower() in ('toc 1', 'toc 2'):
            st.font.all_caps = False


def _lab_toc_stops(fmt, level, width):
    """Word copies the heading's leading Tab when the TOC has the w switch."""
    from docx.enum.text import WD_TAB_ALIGNMENT as Tab, WD_TAB_LEADER as Leader
    from docx.shared import Twips
    fmt.tab_stops.clear_all()
    # The first stop consumes the leading Tab without moving level 1 visibly.
    fmt.tab_stops.add_tab_stop(Twips(1) if level == 1 else Pt(14), Tab.LEFT)
    fmt.tab_stops.add_tab_stop(width, Tab.RIGHT, Leader.DOTS)


def _keep_toc_tabs(code):
    if re.match(r'^\s*TOC\b', code, re.I) and not re.search(r'\\w(?=\s|$)', code, re.I):
        return code.rstrip() + r' \w '
    return code


def lab_reference_style(d):
    """Use a dedicated paragraph style, including kerning for long links."""
    if 'Источник' not in d.styles:
        st = d.styles.add_style('Источник', WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = d.styles['Normal']
    st = d.styles['Источник']
    fmt = st.paragraph_format
    fmt.alignment = Align.JUSTIFY
    fmt.keep_together = True
    fmt.first_line_indent = fmt.left_indent = fmt.right_indent = Mm(0)
    fmt.space_before = fmt.space_after = Pt(0)
    pr = st.element.get_or_add_rPr()
    kern = pr.find(qn('w:kern'))
    if kern is None:
        kern = OxmlElement('w:kern')
        pr.insert_element_before(kern, 'w:position', 'w:sz', 'w:szCs', 'w:lang')
    kern.set(qn('w:val'), '28')
    return st


def lab_references(d):
    """Format reference entries without rewriting their text or hyperlinks."""
    style = lab_reference_style(d)
    for p in _reference_paragraphs(d):
        p.style = style
        # Remove a conflicting local override so the style controls alignment.
        p.alignment = None
        if not p.text.startswith('\t'):
            run = p.add_run('\t')
            p._p.insert(1 if p._p.pPr is not None else 0, run._r)


def lab_contents(d, before=None):
    """Insert a native TOC for a lab report, directly after the cover.
    Call with before=first_body_paragraph when editing an existing report.
    Populate the field in Word once the body is complete.
    """
    if any((n.text or '').strip().startswith('TOC ') for n in d._element.xpath('.//w:instrText')):
        raise ValueError('В документе уже есть содержание. Обнови существующее поле TOC.')
    sec = d.sections[0]
    width = sec.page_width - sec.left_margin - sec.right_margin
    for level in (1, 2):
        name = f'toc {level}'
        if name in d.styles:
            st = d.styles[name]
        else:
            st = d.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH, builtin=True)
        st.base_style = d.styles['Normal']
        st.font.name = FONT
        st.font.size = Pt(14)
        st.font.color.rgb = RGBColor(0, 0, 0)
        st.font.bold = st.font.italic = st.font.all_caps = False
        fmt = st.paragraph_format
        fmt.alignment = Align.LEFT
        fmt.left_indent = fmt.right_indent = fmt.first_line_indent = Mm(0)
        fmt.space_before = fmt.space_after = Pt(0)
        fmt.line_spacing = Pt(18)
        fmt.keep_together = True
        _lab_toc_stops(fmt, level, width)
    add = before.insert_paragraph_before if before is not None else d.add_paragraph
    title = add('СОДЕРЖАНИЕ', style=UN)
    title.paragraph_format.page_break_before = True
    space = add(style=UN)
    space.paragraph_format.keep_with_next = True
    p = add(style='toc 1')
    for part in ('begin','code','separate','end'):
        if part == 'code':
            field = OxmlElement('w:instrText')
            field.set(qn('xml:space'), 'preserve')
            field.text = _keep_toc_tabs(r' TOC \o "1-2" \h \z \u \f "C" \l "1-2" ')
        else:
            field = OxmlElement('w:fldChar')
            field.set(qn('w:fldCharType'),part)
        p.add_run()._r.append(field)
    if before is not None:
        before.paragraph_format.page_break_before = True
    return p


def lab_entry(p, caption=None, level=1):
    """Mark a non-numbered heading, or combine a multi-line appendix into one TOC entry."""
    if level not in (1, 2):
        raise ValueError('В содержание отчёта входят только уровни 1 и 2.')
    if caption is None:
        pr = p._p.get_or_add_pPr()
        outline = pr.find(qn('w:outlineLvl'))
        if outline is None:
            outline = OxmlElement('w:outlineLvl')
            pr.append(outline)
        outline.set(qn('w:val'), str(level-1))
        return
    caption = ' '.join(caption.split()).replace('"', '’')
    for part in ('begin', 'code', 'end'):
        run = p.add_run()

        if part == 'code':
            f = OxmlElement('w:instrText')
            f.set(qn('xml:space'), 'preserve')
            f.text = f' TC "{caption}" \\f "C" \\l "{level}" '
        else:
            f = OxmlElement('w:fldChar')
            f.set(qn('w:fldCharType'), part)
        run._r.append(f)


LAB_APPENDIX_TYPES = ('обязательное', 'справочное')


def lab_appendix(d, letter, status, title):
    """Start an appendix using the title and type provided for this report."""
    letter = letter.strip().upper()
    status = status.strip().lower().removeprefix('(').removesuffix(')')
    title = ' '.join(title.split())
    if status not in LAB_APPENDIX_TYPES:
        raise ValueError('Уточни тип приложения — обязательное или справочное.')
    if not re.fullmatch('[А-Я]', letter) or not title:
        raise ValueError('Укажи букву и название приложения.')
    head = d.add_paragraph('ПРИЛОЖЕНИЕ ' + letter, style=UN)
    head.paragraph_format.page_break_before = True
    lab_entry(head, f'Приложение {letter} ({status}) {title}')
    for line in (f'({status})', '', title, ''):
        p = d.add_paragraph(line, style=UN)
        p.paragraph_format.keep_with_next = True
    return head


def inspect_lab_appendices(d, check):
    ps = d.paragraphs
    rule = 'Со слов пользователя'
    for i, head in enumerate(ps):
        label = head.text.strip()
        if head.style.name.lower().startswith('toc ') or not re.fullmatch(r'ПРИЛОЖЕНИЕ\s+[А-Я]', label, re.I):
            continue
        status = ps[i+1].text.strip() if i+1 < len(ps) else ''
        valid = status in {f'({s})' for s in LAB_APPENDIX_TYPES}
        check(label, rule, 'Тип приложения', status, '(обязательное) или (справочное)', valid)
        if not valid:
            continue
        j = i + 2
        while j < len(ps) and not ps[j].text and not ps[j]._p.xpath(
                './/w:br|.//w:drawing|.//w:fldChar|.//m:oMath|.//w:tab'):
            j += 1
        check(label, rule, 'После типа приложения', j-i-2,
              'одна пробельная строка Enter перед названием', j == i+3)
        title = ps[j].text.strip() if j < len(ps) else ''
        check(label, rule, 'Название приложения', title, 'название после пустой строки', bool(title))


TOC_STYLE = re.compile(r'(?:toc|оглавление|содержание)\s*(\d+)', re.I)
REFERENCE_TITLES = {'СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ', 'СПИСОК ЛИТЕРАТУРЫ',
                    'СПИСОК ИСПОЛЬЗОВАННОЙ ЛИТЕРАТУРЫ', 'СПИСОК ИСТОЧНИКОВ'}
REFERENCE_STYLES = {'источник', 'bibliography', 'библиография'}


def _reference_paragraphs(d):
    in_sources = False
    for p in d.paragraphs:
        name = p.style.name if p.style else ''
        text = ' '.join(p.text.split())
        if not text or TOC_STYLE.fullmatch(name):
            continue
        if text.upper() in REFERENCE_TITLES:
            in_sources = True
        elif (name in (H1, 'Раздел без номера') or
              re.fullmatch(r'ПРИЛОЖЕНИЕ\s+[А-ЯA-Z]', text, re.I)):
            in_sources = False
        elif name.casefold() in REFERENCE_STYLES or (in_sources and re.match(r'^\[\d+\]', text)):
            yield p


def check_leading_tab(p, where, check, prop):
    # The right-hand page-number tab must never count as a leading tab.
    prefix = re.match(r'^\s*', p.text)[0]
    check(where, 'Со слов пользователя', prop, repr(prefix) if prefix else 'нет Tab',
          'ровно один Tab перед номером, без пробелов', prefix == '\t')


def inspect_lab_toc_tabs(d, check):
    # Word also stores tables of contents in content controls (not in d.paragraphs).
    from docx.text.paragraph import Paragraph
    for node in d._element.body.xpath('./w:p|./w:sdt/w:sdtContent//w:p'):
        p = Paragraph(node, d)
        match = TOC_STYLE.fullmatch(p.style.name)
        if match and match[1] == '2' and p.text.strip():
            label = p.text.strip().rsplit('\t', 1)[0].strip()
            check_leading_tab(p, 'Содержание | ' + label, check, 'Tab перед подразделом')


def word_toc_audit(path):
    """Report refresh effects separately from findings about the saved document."""
    import shutil
    import subprocess
    import tempfile
    shell = shutil.which('pwsh') or shutil.which('powershell')
    if not shell or sys.platform != 'win32':
        return {'status': 'не проверено', 'reason': 'Нужны Windows, PowerShell и Microsoft Word.'}
    try:
        with tempfile.TemporaryDirectory() as folder:
            copy = Path(folder) / 'toc.docx'
            shutil.copyfile(path, copy)
            cmd = [shell, '-NoProfile', '-NonInteractive', '-File',
                   str(Path(__file__).with_name('check_word_toc.ps1')), str(copy)]
            run = subprocess.run(cmd, capture_output=True, encoding='utf-8-sig', errors='replace',
                                 timeout=120, creationflags=subprocess.CREATE_NO_WINDOW)
            if run.returncode:
                return {'status': 'не проверено', 'reason': run.stderr.strip()[:500]}
            states = [json.loads(row) for row in run.stdout.splitlines() if row.strip()]
        if [s['phase'] for s in states] != ['saved', 'numbers', 'full']:
            raise ValueError('Не получены все три состояния содержания.')
        audit = {'status': 'проверено', 'stages': {}}
        for state in states:
            rows, targets = state['lines'], state['targets']
            subs = {}
            mismatches = []
            for i, line in enumerate(rows):
                match = re.match(r'^\s*(\d+\.\d+)(?=\s|$)', line)
                if match:
                    subs[match[1]] = bool(re.match(r'^\t\S', line))
                page = line.rsplit('\t', 1)[-1].strip()
                target = targets[i] if i < len(targets) else -1
                if not page.isdigit() or int(page) != target:
                    mismatches.append({'entry': line.strip(), 'target': target if target >= 0 else None})
            if state['phase'] == 'saved':
                original = subs
            lost = [key for key, tab in original.items() if tab and key in subs and not subs[key]]
            audit['stages'][state['phase']] = dict(
                entries=len(rows), links=len(targets), subsections=len(subs),
                leading_tabs=sum(subs.values()), lost_tabs=lost,
                missing_subsections=[key for key in original if key not in subs],
                page_mismatches=mismatches)
        if audit['stages']['full']['lost_tabs']:
            audit['recommendation'] = ('Проверь начальные Tab в заголовках и настрой поле TOC через lab_toc_tabs(d) до обновления '
                                       'и повтори проверку. Для одной пагинации обновляй только номера страниц.')
        return audit
    except (OSError, ValueError, subprocess.SubprocessError, KeyError) as exc:
        return {'status': 'не проверено', 'reason': str(exc)}


def lab_toc_tabs(d):
    """Preserve tabs on refresh and restore missing tabs in the cached level 2 entries."""
    from docx.text.paragraph import Paragraph
    sec = d.sections[0]
    width = sec.page_width - sec.left_margin - sec.right_margin
    for st in d.styles:
        match = TOC_STYLE.fullmatch(st.name)
        if match and match[1] in ('1', '2') and st.type == WD_STYLE_TYPE.PARAGRAPH:
            _lab_toc_stops(st.paragraph_format, int(match[1]), width)
    for field in d._element.body.xpath('.//w:fldSimple[@w:instr]'):
        key = qn('w:instr')
        field.set(key, _keep_toc_tabs(field.get(key)))
    # A TOC field can span runs. Leave PAGEREF and other nested fields intact.
    parts = []
    for node in d._element.body.xpath('.//w:fldChar|.//w:instrText'):
        if node.tag == qn('w:instrText'):
            parts.append(node)
        elif parts:
            code = ''.join(part.text or '' for part in parts)
            if code != _keep_toc_tabs(code):
                last = parts[-1]
                last.text = (last.text or '').rstrip() + r' \w '
                last.set(qn('xml:space'), 'preserve')
            parts = []
    for node in d._element.body.xpath('./w:p|./w:sdt/w:sdtContent//w:p'):
        p = Paragraph(node, d)
        match = TOC_STYLE.fullmatch(p.style.name)
        if not match or match[1] != '2' or not p.text.strip():
            continue
        if not p.text.startswith('\t'):
            run = p.add_run('\t')
            p._p.insert(1 if p._p.pPr is not None else 0, run._r)


def chain(style):
    seen = set()
    while style is not None and style.style_id not in seen:
        seen.add(style.style_id)
        yield style
        style = style.base_style


def pick(objects, key):
    for obj in objects:
        val = getattr(obj, key, None)
        if val is not None:
            return val
    return None


def lab_figure_props(d, inline):
    """Return the outline owner for a picture or a chart, not its plot area."""
    from lxml import etree as ET
    pic = inline.find('.//' + qn('pic:spPr'))
    if pic is not None:
        return pic, None
    ns = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
    chart = inline.find('.//' + ns + 'chart')
    if chart is None:
        return None, None
    part = d.part.related_parts[chart.get(qn('r:id'))]
    root = ET.fromstring(part.blob)
    sp = root.find(ns+'spPr')
    if sp is None:
        sp = ET.Element(ns+'spPr')
        root.insert(root.index(root.find(ns+'chart'))+1, sp)
    return sp, part


def lab_frame(d, shape):
    """Call only for a white-background picture or chart confirmed by visual inspection."""
    from lxml import etree as ET
    sp, part = lab_figure_props(d, shape._inline)
    if sp is None:
        raise ValueError('Ожидается встроенное изображение или диаграмма Word.')
    old = sp.find(qn('a:ln'))
    line = OxmlElement('a:ln')
    line.set('w', str(int(Pt(1))))
    line.set('cmpd','sng')
    fill = OxmlElement('a:solidFill')
    color = OxmlElement('a:srgbClr')
    color.set('val','000000')
    fill.append(color)
    line.append(fill)
    dash = OxmlElement('a:prstDash')
    dash.set('val','solid')
    line.append(dash)
    if old is not None:
        sp.replace(old, line)
    else:
        pos = next((i for i, el in enumerate(sp) if ET.QName(el).localname in
                    ('effectLst','effectDag','scene3d','sp3d','extLst')), len(sp))
        sp.insert(pos, line)
    if part is not None:
        corners = sp.getparent().find('{http://schemas.openxmlformats.org/drawingml/2006/chart}roundedCorners')
        if corners is not None:
            corners.set('val', '0')
        part._blob = ET.tostring(sp.getroottree(),encoding='UTF-8',xml_declaration=True,standalone=True)


def _code_block(p):
    if p.style.name.casefold() in LAB_CODE_NAMES:
        return True
    runs = [r for r in p.runs if r.text.strip()]
    return (p.style.name in ('Normal', 'Body Text', 'Основной текст')
            and len(p.text.strip().splitlines()) > 1 and bool(runs)
            and all((r.font.name or '').casefold() == LAB_CODE_FONT.casefold() for r in runs))


def inspect_lab_code(d, check):
    """Check the whitespace and file labels around top-level code blocks."""
    rule = 'Со слов пользователя'
    ps = d.paragraphs

    def code(p):
        return _code_block(p)

    def gap(i, step):
        count = 0
        while 0 <= i < len(ps):
            p = ps[i]
            if code(p) or p.text or p._p.xpath('.//w:drawing|.//w:fldChar|.//m:oMath|.//w:br'):
                break
            count += 1
            i += step
        return count

    appendix = False
    i = 0
    while i < len(ps):
        p = ps[i]
        if not code(p):
            if not p.style.name.lower().startswith('toc '):
                if re.fullmatch(r'ПРИЛОЖЕНИЕ\s+[А-ЯA-Z]', p.text.strip(), re.I):
                    appendix = True
                elif p.style.name in (H1, 'Раздел без номера'):
                    appendix = False
            i += 1
            continue
        start = i
        while i < len(ps) and code(ps[i]):
            i += 1
        where = f'Код, абзац {start+1}'
        before, after = gap(start-1, -1), gap(i, 1)
        check(where, rule, 'Перед кодом', before, 'одна пробельная строка Enter', before == 1)
        if not appendix:
            check(where, rule, 'После кода', after, 'одна пробельная строка Enter', after == 1)
        elif i + after < len(ps):
            following = ps[i + after]
            if following.style.name == LAB_FILENAME:
                check(where, rule, 'Между файлами', after, 'одна пробельная строка Enter', after == 1)
            elif following.style.name not in (H1, 'Раздел без номера') and not re.fullmatch(
                    r'ПРИЛОЖЕНИЕ\s+[А-ЯA-Z]', following.text.strip(), re.I):
                check(where, rule, 'Текст после листинга', following.text[:70],
                      'приложение заканчивается кодом, пояснения перенеси в основную часть', False)
        prev = start-before-1
        title = ps[prev] if prev >= 0 else None
        if not appendix:
            if title is not None and (title.style.name == 'Название листинга' or
                                      re.match(r'^Листинг\s+[\dА-Я]+\.', title.text.strip())):
                check(where, rule, 'Подпись', title.text, 'фрагмент без подписи «Листинг»', False)
            continue
        label = title.text.strip() if title is not None else ''
        valid = bool(re.fullmatch(r'[^/\\\r\n]+\.[\w+-]+', label))
        check(where, rule, 'Имя файла', label, 'имя с расширением перед кодом', valid)
        if valid:
            for run in title.runs:
                if not run.text.strip():
                    continue
                fonts = [run.font] + [st.font for st in chain(run.style)] + [st.font for st in chain(title.style)]
                face, size, bold = (pick(fonts, k) for k in ('name', 'size', 'bold'))
                pt = size.pt if size is not None else None
                check(where, rule, 'Оформление имени файла', f'{face}, {pt} пт, bold={bold}',
                      'Times New Roman 14 пт, полужирный',
                      (face or '').casefold() == FONT.casefold() and pt == 14 and bold)
        for n, line in enumerate(ps[start:i], 1):
            instr = ' '.join(line._p.xpath('./w:fldSimple/@w:instr|.//w:instrText/text()'))
            if not (re.search(r'\bSEQ\s+\w+', instr, re.I) or line._p.xpath('./w:pPr/w:numPr')
                    or re.match(rf'^{n:03d}\s', line.text)):
                check(where, rule, 'Нумерация строк', f'строка {n}', '001, 002, … по образцу', False)
                break


def inspect_lab_sections(d, check):
    """Check object order in the main story. Confirm actual page starts and backgrounds in the render."""
    from docx.text.paragraph import Paragraph
    rule = 'Со слов пользователя'
    for i, shape in enumerate(d.inline_shapes, 1):
        sp, _ = lab_figure_props(d, shape._inline)
        if sp is None:
            continue
        ln = sp.find(qn('a:ln'))
        color = ln.find(qn('a:solidFill')+'/'+qn('a:srgbClr')) if ln is not None else None
        dash = ln.find(qn('a:prstDash')) if ln is not None else None
        ok = (color is not None and color.get('val')=='000000' and
              ln.get('w')==str(int(Pt(1))) and ln.get('cmpd','sng')=='sng' and
              (dash is None or dash.get('val')=='solid'))
        if not ok:
            check(f'Объект {i}', rule, 'Рамка', 'проверь фон и контур',
                  'для белого фона — сплошная чёрная рамка 1 пт', False)
    active = None
    pending = None
    for node in list(d._element.body) + [None]:
        if node is not None and node.tag == qn('w:tbl'):
            pending = 'таблица'
            continue
        if node is not None and node.tag != qn('w:p'):
            continue
        if node is not None:
            p = Paragraph(node, d)
            name = p.style.name if p.style else ''
            text = p.text.strip()
            if node.xpath('.//w:drawing|.//w:pict'):
                pending = 'рисунок'
                continue
            if _code_block(p):
                if not re.fullmatch(r'ПРИЛОЖЕНИЕ\s+[А-ЯA-Z]', active or '', re.I):
                    pending = 'код'
                continue
            if name in (LAB_FILENAME, 'Название листинга'):
                continue
            if not text or name.lower().startswith('toc '):
                continue
            main = (name in (H1,'Раздел без номера') or
                    (name == UN and (text.upper().startswith('ПРИЛОЖЕНИЕ ') or
                    text.upper() in ('СОДЕРЖАНИЕ','ВВЕДЕНИЕ','ВЫВОД','ВЫВОДЫ','ЗАКЛЮЧЕНИЕ','СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ'))))
            if not main and name not in (H2,'Heading 3','Heading 4'):
                if name not in (FIG,TAB,'Caption','Формула','Рисунок') and not text.startswith(('Рисунок ', 'Таблица ')):
                    pending = None
                continue
            if main and not pick([p.paragraph_format]+[s.paragraph_format for s in chain(p.style)], 'page_break_before'):
                check(text, rule, 'Начало раздела', 'проверь разрыв и страницу',
                      'с новой страницы', False)
        if active and pending:
            check(active, rule, 'Конец раздела или подраздела', pending,
                  'после объекта нужен поясняющий текст до следующего заголовка', False)
        if node is not None:
            active, pending = text, None


def inspect(d, lab=False):
    report = dict(sections=len(d.sections), paragraphs=len(d.paragraphs),
                  tables=len(d.tables), candidates=[], unresolved={},
                  scope='Подсказки по секциям и абзацам верхнего уровня. Сверить роль, стили и рендер.')
    def check(where, clause, prop, actual, expected, ok):
        if actual is None:
            report['unresolved'].setdefault(prop, []).append(where.split(' | ')[0])
        elif not ok:
            report['candidates'].append(dict(at=where, clause=clause,
                property=prop, actual=str(actual), expected=expected))

    for i, sec in enumerate(d.sections, 1):
        for key, target in PAGE.items():
            val = getattr(sec, key)
            mm = round(val.mm, 2) if val is not None else None
            check(f'Секция {i}', '2.1.1', key, mm, f'{target} мм',
                  mm is not None and abs(mm - target) <= 0.1)
    if lab:
        inspect_lab_sections(d, check)
        inspect_lab_toc_tabs(d, check)
        inspect_lab_appendices(d, check)
        inspect_lab_code(d, check)
        inspect_lab_tables(d, check)
        for node in d._element.xpath('.//w:p[.//w:instrText]'):
            code = ''.join(node.xpath('.//w:instrText/text()')).strip()
            if re.match(r'TOC\s', code, re.I):
                for key in ('o', 'l'):
                    depth = re.search(r'\\' + key + r'\s+"?(\d+(?:-\d+)?)', code, re.I)
                    if depth:
                        check('Содержание', 'Со слов пользователя', 'Уровни TOC ' + key,
                              depth[1], '1-2', depth[1] == '1-2')
            elif re.match(r'TC\s', code, re.I) and re.search(r'\\l\s+"?[3-9]\b', code, re.I):
                check('Содержание', 'Со слов пользователя', 'Поле TC', code[:80],
                      'метки только для первого и второго уровней', False)
        # Reports imported from other templates may use Normal throughout.
        names = [' '.join(p.text.upper().split()) for p in d.paragraphs]
        complete = (any(p.style.name == 'Титульный лист' for p in d.paragraphs)
                    and any(p.style.name == H1 for p in d.paragraphs)) or (
                    any(re.search(r'\bОТЧ[ЕЁ]Т\b', line) for line in names[:30])
                    and any('ЛАБОРАТОРН' in line for line in names[:30])
                    and any(re.match(r'^1\s+\S', line) for line in names))
        if complete:
            from docx.text.paragraph import Paragraph
            nodes = d._element.body.xpath('./w:p|./w:sdt/w:sdtContent//w:p')
            paras = [Paragraph(node, d) for node in nodes]
            count = sum(p.text.strip().upper() == 'СОДЕРЖАНИЕ' for p in paras)
            check('После титульного листа', 'Со слов пользователя', 'Содержание',
                  count, 'один заголовок СОДЕРЖАНИЕ', count == 1)
            instr = [''.join(n.xpath('.//w:instrText/text()')) for n in nodes]
            instr.extend(d._element.body.xpath('.//w:fldSimple/@w:instr'))
            fields = [x for x in instr if re.match(r'^\s*TOC\b', x, re.I)]
            check('Содержание', 'Со слов пользователя', 'Поле TOC', len(fields), '1', len(fields) == 1)
            if fields:
                keep = bool(re.search(r'\\w(?=\s|$)', fields[0], re.I))
                check('Содержание', 'Со слов пользователя', 'Сохранение Tab', keep,
                      r'ключ \w в поле TOC', keep)
                cached = any(TOC_STYLE.fullmatch(p.style.name) and p.text.strip() for p in paras)
                check('Содержание', 'Проверка Word', 'Обновлённые строки', cached,
                      'обнови оглавление и проверь в Word', cached)
        title = [p for p in d.paragraphs if p.style and p.style.name == 'Титульный лист']
        for i, p in enumerate(title):
            where = f'Титул, строка {i+1}'
            rule = 'Со слов пользователя'
            for key, prev in [('Факультет', 'ИНФОРМАТИКИ И РАДИОЭЛЕКТРОНИКИ'),
                              ('Кафедра', 'Факультет'), ('Дисциплина', 'Кафедра')]:
                if p.text.startswith(key):
                    tail = p.text[len(key):]
                    check(where, rule, key, repr(tail[:2]), 'один пробел перед значением',
                          len(tail) > 1 and tail[0] == ' ' and not tail[1].isspace())
                    gap = i >= 2 and title[i-2].text.startswith(prev) and title[i-1].text == ''
                    check(where, rule, 'Перед реквизитом', gap, 'одна пустая строка', gap)
            for role in ('Выполнил', 'Проверил'):
                if role in p.text:
                    fields = p.text.split('\t')
                    ok = (fields[0].startswith(role) and len(fields) >= 3 and
                          not any(fields[1:-1]) and fields[-1].strip() and
                          not p._p.xpath('./w:pPr/w:tabs/w:tab'))
                    check(where, rule, 'Подпись', role, 'роль слева, несколько стандартных Tab, ФИО справа', ok)
    source_nodes = {p._p for p in _reference_paragraphs(d)} if lab else set()
    for i, p in enumerate(d.paragraphs, 1):
        text = ' '.join(p.text.split())
        name = p.style.name if p.style else ''
        where = f'Абзац {i} | {name} | {text[:64]}'
        styles = list(chain(p.style))
        formats = [p.paragraph_format] + [s.paragraph_format for s in styles]
        source = p._p in source_nodes
        if source:
            check_leading_tab(p, where, check, 'Tab перед источником')
            align = pick(formats, 'alignment')
            actual = {Align.LEFT: 'по левому краю', Align.RIGHT: 'по правому краю',
                      Align.CENTER: 'по центру', Align.JUSTIFY: 'по ширине'}.get(align, align)
            check(where, '2.1.1', 'Выравнивание источника', actual, 'по ширине', align == Align.JUSTIFY)
        is_code = lab and _code_block(p)
        caption = lab and bool(re.match(r'^(Рисунок|Таблица)\s+(?:[А-Я]\.)?\d+(?:\.\d+)*(?:\s+[–—-]|$)', text))
        if is_code:
            line = pick(formats, 'line_spacing')
            check(where, 'Со слов пользователя', 'Интервал кода',
                  f'{line.pt:g} пт' if hasattr(line, 'pt') else line, 'одинарный (1,0)',
                  isinstance(line, float) and line == 1.0)
        caps = pick([s.font for s in styles], 'all_caps')
        if lab:
            if name in ('Normal', 'Body Text', 'Основной текст', 'Heading 3'):
                check_lab_point(p, check, where)
            if text.upper() == 'СОДЕРЖАНИЕ':
                check(where, 'Со слов пользователя', 'Заголовок содержания', text,
                      'СОДЕРЖАНИЕ', caps or text == text.upper())
            toc_style = TOC_STYLE.fullmatch(name)
            if name in (H1, UN, 'Раздел без номера') or toc_style:
                label = p.text.strip().rsplit('\t', 1)[0].strip() if toc_style else text
                if label.upper() in ('ВЫВОД', 'ВЫВОДЫ', 'ЗАКЛЮЧЕНИЕ'):
                    correct = label == 'Заключение' if toc_style else (
                        label.upper() == 'ЗАКЛЮЧЕНИЕ' and (caps or label.isupper()))
                    check(where, 'Со слов пользователя', 'Название итогового раздела', label,
                          'Заключение' if toc_style else 'ЗАКЛЮЧЕНИЕ', correct)
            if text and toc_style:
                check(where, 'Со слов пользователя', 'Уровень в содержании', text[:65],
                      'только заголовки первого и второго уровней',
                      int(toc_style[1]) in (1, 2) and not re.match(r'^\d+\.\d+\.\d+\b', text.strip()))
                entry = p.text.strip().rsplit('\t', 1)[0].strip()
                letters = ''.join(c for c in entry if c.isalpha())
                if letters and (caps or letters[0].islower() or
                                (len(letters) > 4 and letters.isupper())):
                    check(where, 'Со слов пользователя', 'Регистр в содержании', entry,
                          'с прописной буквы, проверь аббревиатуры и имена', False)
            for prop in ('first_line_indent', 'left_indent', 'right_indent', 'space_before', 'space_after'):
                val = pick(formats, prop)
                if val:
                    check(where, 'Со слов пользователя', prop, f'{val.pt:g} пт', '0 пт, используй Enter и Tab', False)
            if text and not source and not is_code and not caption and name in ('Normal', 'Body Text', 'Основной текст', H1, H2, 'Heading 3'):
                check(where, 'Со слов пользователя', 'Начало абзаца', repr(p.text[:1]), 'Tab', p.text.startswith('\t'))
            if name == 'Титульный лист' and text:
                for r in p.runs:
                    bold = pick([r.font] + [st.font for st in chain(r.style)] + [st.font for st in styles], 'bold')
                    if bold and r.text.strip():
                        check(where, 'Со слов пользователя', 'Начертание', 'полужирное', 'обычное', False)
                        break
        if not text:
            continue
        align = pick(formats, 'alignment')
        indent = pick(formats, 'first_line_indent')
        mm = round(indent.mm, 2) if indent is not None else None
        spacing = pick(formats, 'line_spacing')
        rule = pick(formats, 'line_spacing_rule')
        if name in (H1, H2, UN, 'Раздел без номера'):
            centered = name in (UN, 'Раздел без номера') or text.upper() in {
                'СОДЕРЖАНИЕ','ВВЕДЕНИЕ','РЕФЕРАТ','ЗАКЛЮЧЕНИЕ','СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ'}
            target = Align.CENTER if centered else Align.LEFT
            check(where, '2.1.1', 'Выравнивание', align, target.name, align == target)
            if not centered:
                check(where, '2.2.5', 'Конец заголовка', text[-1], 'без точки', not text.endswith('.'))
                if name == H1:
                    check(where, '2.2.5', 'Регистр', text[:60], 'прописные', caps or text == text.upper())
        elif not is_code and not caption and name in ('Normal', 'Body Text', 'Основной текст'):
            if not source:
                check(where, '2.1.1', 'Выравнивание основного текста', align, 'JUSTIFY', align == Align.JUSTIFY)
            if not lab:
                check(where, '2.1.1', 'Первая строка', mm, '12,5 мм', mm is not None and abs(mm-12.5) <= 0.1)
            if isinstance(spacing, float):
                value, ok = f'× {spacing}', abs(spacing-1) < 0.005
            elif spacing is not None:
                value = f'{spacing.pt:g} пт ({rule})'
                ok = abs(spacing.pt-18) < 0.05 and rule == WD_LINE_SPACING.EXACTLY
            else:
                value, ok = None, False
            check(where, '2.1.1', 'Интервал', value, '1,0 (18 пт)', ok)
        seen = set()
        for run in p.runs:
            if not run.text.strip():
                continue
            fonts = [run.font] + [s.font for s in chain(run.style)] + [s.font for s in styles]
            face, size = pick(fonts, 'name'), pick(fonts, 'size')
            pt = size.pt if size is not None else None
            inline = lab and any(st.name == LAB_INLINE for st in chain(run.style))
            if lab and not is_code and not inline and name in ('Normal', 'Body Text', 'Основной текст'):
                # Recognize standalone method calls and snake_case names in imported files.
                inline = bool(re.fullmatch(
                    r'(?:[A-Za-z_]\w*(?:\.[A-Za-z_]\w*)*\(\)|[A-Za-z]\w*_\w+)',
                    run.text.strip()))
            if inline:
                at = f'{where} | {run.text[:40]}'
                check(at, 'Со слов пользователя', 'Шрифт кода в тексте', face, LAB_CODE_FONT,
                      (face or '').casefold() == LAB_CODE_FONT.casefold())
                check(at, 'Со слов пользователя', 'Кегль кода в тексте', pt, f'{LAB_CODE_PT} пт',
                      pt == LAB_CODE_PT)
                continue
            if (face, pt) in seen:
                continue
            seen.add((face, pt))
            if is_code:
                check(where, 'Со слов пользователя', 'Шрифт кода', face, LAB_CODE_FONT,
                      (face or '').casefold() == LAB_CODE_FONT.casefold())
                check(where, 'Со слов пользователя', 'Кегль кода', pt, f'{LAB_CODE_PT} пт',
                      pt == LAB_CODE_PT)
                continue
            check(where, '2.1.1', 'Шрифт', face, FONT, (face or '').lower()==FONT.lower())
            toc = text.upper() == 'СОДЕРЖАНИЕ'
            check(where, '2.2.7' if toc else '2.1.1', 'Кегль', pt, '14–16 пт' if toc else '14 пт',
                  pt is not None and 14 <= pt <= (16 if toc else 14))
    for key, items in report['unresolved'].items():
        report['unresolved'][key] = dict(count=len(items), first=items[:10])
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('action', choices=['new','inspect'])
    parser.add_argument('file', type=Path)
    parser.add_argument('--lab', action='store_true', help='Локальные правила лабораторной работы с Enter и Tab')
    parser.add_argument('--check-word', action='store_true',
                        help='Проверить обновление оглавления в Word на временной копии отчёта')
    args = parser.parse_args()
    if args.check_word and (args.action != 'inspect' or not args.lab):
        parser.error('--check-word применяется только с inspect --lab')
    if args.file.suffix.lower() != '.docx':
        parser.error('Укажи путь к DOCX.')
    if args.action == 'new':
        doc = create()
        if args.lab:
            lab_styles(doc)
        try:
            with args.file.open('xb') as f:
                doc.save(f)
        except FileExistsError:
            parser.error('Файл уже существует. Выбери новый путь.')
    else:
        sys.stdout.reconfigure(encoding='utf-8')
        report = inspect(Document(args.file), lab=args.lab)
        if args.check_word:
            report['word_toc'] = word_toc_audit(args.file)
        print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
