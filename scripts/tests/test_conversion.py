"""Behavior checks: run with the same Python used by the converter."""
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from docx import Document
from docx.shared import Cm, Pt

CONVERTER = Path(__file__).resolve().parents[1] / "convert.py"


class ConversionTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temporary = tempfile.TemporaryDirectory()
        self.root = Path(self.temporary.name)
        self.addCleanup(self.temporary.cleanup)

    def convert(self, markdown: str, *options: str) -> Document:
        source = self.root / "input.md"
        destination = self.root / "output.docx"
        source.write_text(markdown, encoding="utf-8")
        subprocess.run(
            [sys.executable, "-X", "utf8", str(CONVERTER), str(source), "-o", str(destination), "--force", *options],
            check=True, capture_output=True,
        )
        return Document(destination)

    def test_listing_preserves_code_and_matches_the_word_preset(self) -> None:
        code = "def run(value):\n\n    return value + 1"
        document = self.convert("Листинг 3 — Пример\n\n```python\n" + code + "\n```\n\n```text\nnext\n```\n")
        self.assertEqual(len(document.tables), 2)
        first = document.tables[0]
        self.assertEqual((len(first.rows), len(first.columns)), (1, 1))
        self.assertEqual(first.cell(0, 0).text, code)
        self.assertEqual(first.cell(0, 0).paragraphs[0].style.name, "Листинг (ГОСТ)")
        self.assertFalse(first._tbl.xpath(".//w:rPr/w:color|.//w:rPr/w:rStyle|.//w:tblHeader"))
        listing_style = document.styles["Листинг (ГОСТ)"]
        self.assertIsNone(listing_style.font.color.rgb)
        self.assertEqual(listing_style.font.name, "Courier New")
        self.assertEqual(listing_style.font.size.pt, 11)
        self.assertEqual(listing_style.base_style.name, "Normal")
        self.assertEqual(listing_style.next_paragraph_style.name, listing_style.name)
        self.assertTrue(listing_style.element.xpath('./w:link'))
        captions = ["".join(p._p.xpath(".//w:t/text()")) for p in document.paragraphs if p.style.name == "Подпись к листингу"]
        self.assertEqual(captions, ["Листинг 1 — Пример", "Листинг 2"])
        caption_style = document.styles["Подпись к листингу"]
        self.assertEqual(caption_style.base_style.name, "Подпись к таблице")
        self.assertIsNone(caption_style.font.size)

    def test_exhibit_numbers_are_independent_and_table_caption_is_italic(self):
        document = self.convert("Таблица 9 — Данные\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\nЛистинг — Код\n\n```text\nhello\n```\n\n| C | D |\n|---|---|\n| 3 | 4 |\n")
        captions = ["".join(p._p.xpath(".//w:t/text()")) for p in document.paragraphs if p.style.name in {"Подпись к таблице", "Подпись к листингу"}]
        self.assertEqual(captions, ["Таблица 1 — Данные", "Листинг 1 — Код", "Таблица 2"])
        self.assertTrue(document.styles["Подпись к таблице"].font.italic)
        self.assertFalse(document.element.xpath(".//w:tblHeader"))
        self.assertEqual(len(document.element.xpath(".//w:fldSimple")), 3)

    def test_numeric_markers_have_no_trailing_dot(self) -> None:
        from docx.oxml.ns import qn
        document = self.convert("1. Первый\n2. Второй\n\n- Маркер\n")
        numbering = document.part.numbering_part.element
        for paragraph in document.paragraphs:
            number_id = paragraph._p.pPr.numPr.numId.val
            number = numbering.xpath(f'./w:num[@w:numId="{number_id}"]')[0]
            abstract_id = number.find(qn('w:abstractNumId')).get(qn('w:val'))
            level = numbering.xpath(f'./w:abstractNum[@w:abstractNumId="{abstract_id}"]/w:lvl[@w:ilvl="0"]')[0]
            marker = level.find(qn('w:lvlText')).get(qn('w:val'))
            if paragraph.style.name == 'Нумерованный список':
                self.assertEqual(marker, '%1')
            else:
                self.assertEqual(level.find(qn('w:numFmt')).get(qn('w:val')), 'bullet')
                self.assertTrue(marker)

    def test_equations_have_real_blank_lines_and_aligned_definitions(self) -> None:
        document = self.convert("# 1 Test\n\n$$u=K e\\tag{1.4}$$\n\nгде $u$ — выход;  \n$K$ — коэффициент;  \n$e$ — ошибка.\n\nПосле пояснений.\n", "--strict")
        paragraphs = document.paragraphs
        index = next(i for i, p in enumerate(paragraphs) if p.style.name == "Формула")
        self.assertIn("(1.4)", paragraphs[index].text)
        for offset in (-1, 1):
            self.assertEqual(paragraphs[index + offset].style.name, "Пустая строка формулы")
            self.assertEqual(paragraphs[index + offset].text, "")
        definitions = [p for p in paragraphs if p.style.name.startswith("Пояснение формулы")]
        self.assertEqual(len(definitions), 3)
        self.assertTrue(definitions[0].text.startswith("где\t"))
        self.assertIn(" — выход;", definitions[0].text)
        self.assertTrue(all(p.style.name.endswith("продолжение") for p in definitions[1:]))
        self.assertEqual(len(document.element.xpath(".//m:oMath")), 4)
        self.assertEqual(paragraphs[-1].style.name, "Основной текст")
        self.assertTrue(document.styles["Формула"].element.xpath('./w:pPr/w:tabs/w:tab[@w:leader="dot"]'))

    def test_unused_presets_and_heading_indentation_remain_editable(self) -> None:
        document = self.convert("## 1.1 Заголовок\n\nТекст.\n")
        self.assertTrue(document.styles["Подпись к рисунку"].font.bold)
        for level in (1, 2, 3):
            layout = document.styles[f"Heading {level}"].paragraph_format
            self.assertAlmostEqual(layout.left_indent.cm, 1.25, places=2)
            self.assertEqual(layout.first_line_indent, 0)
        for paragraph in document.paragraphs:
            self.assertFalse(paragraph._p.xpath("./w:pPr/w:ind|./w:pPr/w:spacing|.//w:rPr/w:rFonts|.//w:rPr/w:sz"))

    def test_text_after_table_keeps_the_body_first_line_indent(self) -> None:
        document = self.convert("Таблица 1 — Данные\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\nПосле таблицы.\n\nДальше.\n\nЛистинг — Код\n\n```text\nhello\n```\n\nПосле листинга.\n")
        after_table = document.styles["Текст после таблицы"].paragraph_format
        self.assertAlmostEqual(after_table.first_line_indent.cm, document.styles["Основной текст"].paragraph_format.first_line_indent.cm, places=2)
        self.assertAlmostEqual(after_table.first_line_indent.cm, 1.25, places=2)
        self.assertEqual(after_table.space_before.pt, 17)
        for paragraph in document.paragraphs:
            if paragraph.text in {"После таблицы.", "После листинга."}:
                self.assertEqual(paragraph.style.name, "Текст после таблицы")
                self.assertFalse(paragraph._p.xpath("./w:pPr/w:ind"))
            elif paragraph.text == "Дальше.":
                self.assertEqual(paragraph.style.name, "Основной текст")

    def test_reference_template_keeps_its_own_profile(self) -> None:
        reference = Document()
        reference.styles["Normal"].font.name = "Arial"
        reference.styles["Normal"].font.size = Pt(11)
        reference.sections[0].left_margin = Cm(2)
        path = self.root / "reference.docx"
        reference.save(path)
        result = self.convert("Текст.\n", "--reference-doc", str(path))
        self.assertEqual(result.styles["Normal"].font.name, "Arial")
        self.assertEqual(result.styles["Normal"].font.size.pt, 11)
        self.assertAlmostEqual(result.sections[0].left_margin.cm, 2, places=2)


if __name__ == "__main__":
    unittest.main()
