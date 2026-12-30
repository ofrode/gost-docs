"""Offline checks with synthetic data. No access to a user's reports or Word."""
import io
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

from PIL import Image
from docx.shared import Pt
import pypdf
import pypdfium2

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
import stp_docx as lab


class Portable(unittest.TestCase):
    def setUp(self):
        self.d = lab.create()
        lab.lab_styles(self.d)

    def errors(self):
        return [r["property"] for r in lab.inspect(self.d, lab=True)["candidates"]]

    def test_cli_unicode_paths_and_no_overwrite(self):
        with tempfile.TemporaryDirectory() as tmp:
            for opts, name in (([], "Основа"), (["--lab"], "Отчёт")):
                path = Path(tmp) / (name + " № 1.docx")
                def run(cmd):
                    return subprocess.run([sys.executable, "-B", str(ROOT/"scripts/stp_docx.py"),
                                           cmd, str(path), *opts], cwd=tmp, capture_output=True)
                self.assertEqual(run("new").returncode, 0)
                data = path.read_bytes()
                self.assertNotEqual(run("new").returncode, 0)
                self.assertEqual(json.loads(run("inspect").stdout)["candidates"], [])
                self.assertEqual(data, path.read_bytes())

    def test_cover_and_field(self):
        d = self.d
        lab.lab_cover(d, department="Тест", subject="Предмет", number="1", topic="Тема",
                      group="Группа", student="Студент", position="асс.", teacher="Преподаватель", year="2026")
        f = lab.lab_contents(d)
        d.add_heading("\t1 Раздел", 1)
        self.assertIn("Минск 2026", d.sections[0].first_page_footer.paragraphs[0].text)
        self.assertEqual(self.errors(), ["Обновлённые строки"])
        node = f._p.xpath(".//w:instrText")[0]
        node.text = node.text.replace(r"\w", "")
        self.assertIn("Сохранение Tab", self.errors())
        lab.lab_toc_tabs(d)
        self.assertNotIn("Сохранение Tab", self.errors())

    def test_imported_report(self):
        for text in ("ОТЧЁТ", "по лабораторной работе № 1", "1 Задание"):
            self.d.add_paragraph(text)
        self.assertIn("Поле TOC", self.errors())
        self.assertNotIn("Поле TOC", [i["property"] for i in lab.inspect(self.d)["candidates"]])

    def test_table_and_figure(self):
        t = self.d.add_table(rows=2, cols=1)
        t.cell(1, 0).text = "42"
        self.assertIn("Выравнивание значений", self.errors())
        lab.lab_table_values(t)
        pic = io.BytesIO()
        Image.new("RGB", (40, 40), "white").save(pic, "PNG")
        pic.seek(0)
        shape = self.d.add_picture(pic)
        self.assertEqual(self.errors(), ["Рамка"])
        lab.lab_frame(self.d, shape)
        self.assertEqual(self.errors(), [])

    def test_code_and_point(self):
        d = self.d
        d.add_heading("\t1.2 Проверка", 2)
        p = lab.lab_point(d.add_paragraph(), "1.2.1", "Проверим функцию.")
        lab.lab_code_block(d, "print(1)")
        self.assertIn("Конец раздела или подраздела", self.errors())
        lab.lab_inline_code(d.add_paragraph("\tВызов "), "print()")
        self.assertEqual(self.errors(), [])
        p.runs[-1].bold = True
        self.assertIn("Пункт третьего уровня", self.errors())

    def test_imported_code_and_caption(self):
        d = self.d
        d.add_paragraph()
        p = d.add_paragraph("a = 1\nprint(a)")
        p.paragraph_format.line_spacing = 1.0
        p.runs[0].font.name = "Courier New"
        p.runs[0].font.size = Pt(12)
        d.add_paragraph("Рисунок 1 – Пример").alignment = lab.Align.CENTER
        self.assertEqual(self.errors(), ["После кода"])

    def test_appendix_no_explanations(self):
        d = self.d
        with self.assertRaises(ValueError):
            lab.lab_appendix(d, "А", "", "Листинг")
        lab.lab_appendix(d, "А", "обязательное", "Листинг программного кода")
        lab.lab_code_block(d, "pass\n\npass", filename="demo.py")
        self.assertEqual(self.errors(), [])
        d.add_paragraph("\tПояснение.")
        self.assertIn("Текст после листинга", self.errors())

    def test_without_word(self):
        with patch("shutil.which", return_value=None):
            self.assertEqual(lab.word_toc_audit("unused.docx")["status"], "не проверено")

    def test_standard_if_present(self):
        path = ROOT / "references/СТП.pdf"
        if not path.exists():
            self.skipTest("Установка без оригинала СТП")
        reader = pypdf.PdfReader(path)
        self.assertEqual(len(reader.pages), 179)
        self.assertIn("2.1.1", reader.pages[19].extract_text())
        with pypdfium2.PdfDocument(str(path)) as pdf:
            self.assertGreater(pdf[0].render(scale=0.25).width, 50)


if __name__ == "__main__":
    unittest.main()
