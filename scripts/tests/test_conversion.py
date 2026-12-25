"""Behavior checks: run with the same Python used by the converter."""
import base64
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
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
        # A listing carried over to the next page follows the rules for tables.
        continuation = document.styles["Продолжение листинга"]
        self.assertEqual(continuation.base_style.name, "Подпись к листингу")
        self.assertTrue(continuation.paragraph_format.page_break_before)
        self.assertTrue(continuation.paragraph_format.keep_with_next)

    def test_inline_code_is_plain_text(self) -> None:
        document = self.convert(
            "Класс `ReplayClient` читает журнал.\n\n| Поле |\n|---|\n| `id` |\n\nЛистинг — Код\n\n```text\nkeep  spacing\n```\n"
        )
        paragraph = document.paragraphs[0]
        self.assertEqual(paragraph.text, "Класс ReplayClient читает журнал.")
        self.assertEqual(paragraph.style.name, "Основной текст")
        # No character style, font or size of its own: the text follows the body style.
        self.assertFalse(paragraph._p.xpath(".//w:rStyle|.//w:rPr/w:rFonts|.//w:rPr/w:sz"))
        cell = document.tables[0].rows[1].cells[0].paragraphs[0]
        self.assertEqual(cell.text, "id")
        self.assertFalse(cell._p.xpath(".//w:rStyle|.//w:rPr/w:rFonts|.//w:rPr/w:sz"))
        # Fenced code is still a listing with the monospace preset.
        listing = document.tables[1].cell(0, 0).paragraphs[0]
        self.assertEqual((listing.text, listing.style.name), ("keep  spacing", "Листинг (ГОСТ)"))

    def test_contents_styles_are_declared_as_word_builtin_with_zero_indents(self) -> None:
        document = self.convert("# Содержание\n\n# 1 Раздел\n\nТекст.\n")
        for level in (1, 2, 3):
            style = document.styles[f"toc {level}"]
            # Word rebuilds the contents with its own styles TOC 1-3 and keeps them only when they are
            # declared as its built-in ones; a custom style of that name is replaced by Word's defaults.
            self.assertEqual(style.style_id, f"TOC{level}")
            self.assertIsNone(style.element.get(qn("w:customStyle")))
            self.assertEqual(style.base_style.name, "Normal")
            layout = style.paragraph_format
            self.assertEqual((layout.left_indent, layout.right_indent, layout.first_line_indent), (0, 0, 0))
            self.assertEqual(layout.alignment, WD_ALIGN_PARAGRAPH.LEFT)

    def test_exhibit_numbers_are_independent_and_table_caption_is_italic(self):
        document = self.convert("Таблица 9 — Данные\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\nЛистинг — Код\n\n```text\nhello\n```\n\n| C | D |\n|---|---|\n| 3 | 4 |\n")
        captions = ["".join(p._p.xpath(".//w:t/text()")) for p in document.paragraphs if p.style.name in {"Подпись к таблице", "Подпись к листингу"}]
        self.assertEqual(captions, ["Таблица 1 — Данные", "Листинг 1 — Код", "Таблица 2"])
        self.assertTrue(document.styles["Подпись к таблице"].font.italic)
        self.assertFalse(document.element.xpath(".//w:tblHeader"))
        self.assertEqual(len(document.element.xpath(".//w:fldSimple")), 3)

    SECTIONED_MARKDOWN = (
        "Таблица — Обзор\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n"
        "# Введение\n\n![Рисунок — Схема](image.png)\n\n"
        "# 1 Первый раздел\n\n![Рисунок 7 — Схема](image.png)\n\n"
        "Таблица 2.3 — Данные\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n"
        "Листинг Б.1 — Код\n\n```text\nhello\n```\n\n"
        "| C | D |\n|---|---|\n| 3 | 4 |\n\n"
        "# 2 Второй раздел\n\nТаблица — Данные\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n"
        "Листинг — Код\n\n```text\nhello\n```\n\n"
        "# Заключение\n\nВыводы.\n\n"
        "# Список использованных источников\n\n1. Источник.\n\n"
        "# Приложение А. Формы\n\nТаблица — Форма\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\n"
        "# Приложение Б. Код\n\nЛистинг — Код\n\n```text\nhello\n```\n"
    )
    CAPTION_STYLES = {"Подпись к таблице", "Подпись к рисунку", "Подпись к листингу"}

    def sectioned_document(self, *options: str) -> Document:
        (self.root / "image.png").write_bytes(base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAQAAAAECAIAAAAmkwkpAAAAE0lEQVR4nGP8//8/AwwwwVl4OQCWbgMF7ZjH1AAAAABJRU5ErkJggg=="))
        return self.convert(self.SECTIONED_MARKDOWN, *options)

    @staticmethod
    def captions(document: Document) -> list[str]:
        return ["".join(p._p.xpath(".//w:t/text()")) for p in document.paragraphs
                if p.style.name in ConversionTests.CAPTION_STYLES]

    def test_exhibit_numbers_follow_top_level_sections(self) -> None:
        document = self.sectioned_document()
        self.assertEqual(self.captions(document), [
            "Таблица 1 — Обзор", "Рисунок 1 — Схема",
            "Рисунок 1.1 — Схема", "Таблица 1.1 — Данные", "Листинг 1.1 — Код", "Таблица 1.2",
            "Таблица 2.1 — Данные", "Листинг 2.1 — Код",
            "Таблица А.1 — Форма", "Листинг Б.1 — Код",
        ])
        # The section stays literal text; only the counter is a field that restarts.
        instructions = [field.get(qn("w:instr")) for field in document.element.xpath(".//w:fldSimple")]
        self.assertEqual(instructions[:4], [
            " SEQ MDTablePlain \\* ARABIC ", " SEQ MDFigurePlain \\* ARABIC ",
            " SEQ MDFigure \\* ARABIC \\s 1 ", " SEQ MDTable \\* ARABIC \\s 1 ",
        ])
        caption = next(p for p in document.paragraphs
                       if "".join(p._p.xpath(".//w:t/text()")).startswith("Таблица 1.1"))
        self.assertEqual([run.text for run in caption.runs], ["Таблица ", "1.", " — ", "Данные"])

    def test_exhibit_numbers_can_stay_sequential(self) -> None:
        document = self.sectioned_document("--exhibit-numbering", "sequential")
        self.assertEqual(self.captions(document), [
            "Таблица 1 — Обзор", "Рисунок 1 — Схема", "Рисунок 2 — Схема", "Таблица 2 — Данные",
            "Листинг 1 — Код", "Таблица 3", "Таблица 4 — Данные", "Листинг 2 — Код",
            "Таблица 5 — Форма", "Листинг 3 — Код",
        ])
        self.assertFalse(document.element.xpath(".//w:fldSimple[contains(@w:instr, '\\s 1')]"))

    def test_duplicate_section_numbers_fail_instead_of_misnumbering(self) -> None:
        source = self.root / "input.md"
        source.write_text("# 1 Первый\n\n| A |\n|---|\n| 1 |\n\n# 1 Второй\n\n| B |\n|---|\n| 2 |\n", encoding="utf-8")
        result = subprocess.run([sys.executable, "-X", "utf8", str(CONVERTER), str(source)], capture_output=True)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn(b"Duplicate section number", result.stderr)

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
        tabs = document.styles["Формула"].element.xpath('./w:pPr/w:tabs/w:tab')
        self.assertEqual([tab.get(qn("w:val")) for tab in tabs], ["center", "right"])
        self.assertFalse([tab for tab in tabs if tab.get(qn("w:leader"))], "no leader dots before the equation number")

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
