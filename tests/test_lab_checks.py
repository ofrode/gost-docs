"""Regression checks for the lab-report bibliography and the automatic contents."""
from pathlib import Path
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
import stp_docx as lab
from docx.enum.style import WD_STYLE_TYPE as Style
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align, WD_TAB_LEADER


class LabChecks(unittest.TestCase):
    def setUp(self):
        self.d = lab.create()
        lab.lab_styles(self.d)

    def errors(self):
        return [v['property'] for v in lab.inspect(self.d, lab=True)['candidates']]

    def test_inherited_alignment_and_override(self):
        style = self.d.styles['Источник']
        style.base_style = self.d.styles['Normal']
        style.paragraph_format.alignment = Align.LEFT
        p = self.d.add_paragraph('\t[1]\tКнига', style)
        self.assertEqual(self.errors(), ['Выравнивание источника'])
        p.alignment = Align.JUSTIFY
        self.assertEqual(self.errors(), [])
        p.text = '[1]\tКнига'
        self.assertEqual(self.errors(), ['Tab перед источником'])

    def test_toc_preserves_tabs_and_layout(self):
        lab.lab_contents(self.d)
        for i in range(2):
            lab.lab_toc_tabs(self.d)
        instr = self.d._element.xpath('.//w:instrText/text()')
        self.assertEqual(sum(text.count(r'\w') for text in instr), 1)
        for n, pos in ((1,1),(2,280)):
            stops = self.d.styles[f'toc {n}'].paragraph_format.tab_stops
            self.assertEqual(len(stops), 2)
            self.assertEqual(stops[0].position.twips, pos)
            self.assertEqual(stops[1].leader, WD_TAB_LEADER.DOTS)

    def test_old_field_and_reference(self):
        p = lab.lab_contents(self.d)
        node = p._p.xpath('.//w:instrText')[0]
        node.text = r' TOC \o "1-2" \h '
        lab.lab_toc_tabs(self.d)
        self.assertEqual(node.text, r' TOC \o "1-2" \h \w ')
        head = self.d.add_paragraph('Список использованных источников', 'Раздел без номера')
        ref = self.d.add_paragraph('[1]\tДокументация')
        ref.alignment = Align.LEFT
        lab.lab_references(self.d)
        lab.lab_references(self.d)
        self.assertEqual(ref.text, '\t[1]\tДокументация')
        self.assertEqual(ref.style.paragraph_format.alignment, Align.JUSTIFY)
        self.assertIsNone(ref.alignment)
        self.assertEqual(head.style.name, 'Раздел без номера')

    def test_reference_scope(self):
        self.d.add_paragraph('Список использованных источников', 'Раздел без номера')
        p = self.d.add_paragraph('[1]\tКнига')
        p.alignment = Align.LEFT
        self.assertCountEqual(self.errors(), ['Tab перед источником', 'Выравнивание источника'])
        p.text = '\t[1]\tКнига'
        p.alignment = Align.JUSTIFY
        lab.lab_appendix(self.d, 'А', 'обязательное', 'Код')
        lab.lab_code_block(self.d, '[1] + [2]', 'main.py')
        self.assertEqual(self.errors(), [])

    def test_both_style_languages_and_restore(self):
        for style in ('TOC 1', 'TOC 2', 'Оглавление 2'):
            st = self.d.styles.add_style(style, Style.PARAGRAPH)
            st.base_style = self.d.styles['Normal']
        self.d.add_paragraph('1 Раздел\t3', 'TOC 1')
        self.d.add_paragraph('1.1 Первый\t3', 'TOC 2')
        p = self.d.add_paragraph('1.2 Второй\t4', 'Оглавление 2')
        self.assertEqual(self.errors(), ['Tab перед подразделом'] * 2)
        lab.lab_toc_tabs(self.d)
        lab.lab_toc_tabs(self.d)
        self.assertEqual(self.errors(), [])
        for prefix in (' ', '\t\t', ' \t', '\t '):
            p.text = prefix + '1.2 Второй\t4'
            self.assertEqual(self.errors(), ['Tab перед подразделом'])

if __name__ == '__main__':
    unittest.main()
