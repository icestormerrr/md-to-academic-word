"""Turn Pandoc's DOCX into the final styled, editable Word document."""
from __future__ import annotations

import copy
import re
from pathlib import Path

from docx import Document as open_document
from docx.document import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as Alignment, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph

import academic_styles as styles
from markdown_document import MARKER_PREFIX, PreparedDocument


def append_field(paragraph: Paragraph, instruction: str, placeholder: str = "") -> None:
    for kind in ("begin", "instruction", "separate", "text", "end"):
        run = OxmlElement("w:r")
        if kind in {"begin", "separate", "end"}:
            element = OxmlElement("w:fldChar")
            element.set(qn("w:fldCharType"), kind)
        elif kind == "instruction":
            element = OxmlElement("w:instrText")
            element.set(qn("xml:space"), "preserve")
            element.text = instruction
        else:
            element = OxmlElement("w:t")
            element.text = placeholder
        run.append(element)
        paragraph._p.append(run)


def insert_paragraph_after(paragraph: Paragraph, style_name: str) -> Paragraph:
    element = OxmlElement("w:p")
    paragraph._p.addnext(element)
    result = Paragraph(element, paragraph._parent)
    result.style = style_name
    return result


def configure_footer(document: Document, has_title: bool, external_template: bool) -> None:
    for section in document.sections:
        section.different_first_page_header_footer = has_title
        if not external_template:
            paragraph = section.footer.paragraphs[0]
            paragraph.clear()
            paragraph.style = "Номер страницы"
            append_field(paragraph, " PAGE ", "1")


def replace_toc_marker(paragraph: Paragraph, has_title: bool, external_template: bool) -> None:
    paragraph.clear()
    paragraph.style = "Normal" if external_template else "Заголовок оглавления"
    paragraph.add_run("Содержание")
    paragraph.paragraph_format.page_break_before = has_title
    if external_template:
        paragraph.alignment = Alignment.CENTER
        paragraph.paragraph_format.first_line_indent = 0
        paragraph.paragraph_format.space_after = Pt(28)
    entries = insert_paragraph_after(paragraph, "toc 1")
    append_field(entries, ' TOC \\o "1-3" \\h \\z \\u ', "Обновите оглавление в Word (Ctrl+A, F9).")


def resolve_document_markers(document: Document, has_title: bool, external_template: bool) -> None:
    inside_title = False
    break_before_next = False
    for paragraph in list(document.paragraphs):
        text = paragraph.text
        if text in {MARKER_PREFIX + "TITLE_BEGIN", MARKER_PREFIX + "TITLE_END", MARKER_PREFIX + "PAGEBREAK"}:
            if text.endswith("TITLE_BEGIN"):
                inside_title = True
            else:
                if text.endswith("TITLE_END"):
                    inside_title = False
                break_before_next = True
            paragraph._p.getparent().remove(paragraph._p)
            continue
        if text == MARKER_PREFIX + "TOC":
            replace_toc_marker(paragraph, has_title, external_template)
            break_before_next = True
            continue
        if break_before_next:
            paragraph.paragraph_format.page_break_before = True
            break_before_next = False
        if inside_title:
            paragraph.style = "Normal" if external_template else "Титульный лист"
            paragraph.paragraph_format.page_break_before = False
            if external_template:
                paragraph.alignment = Alignment.CENTER
                paragraph.paragraph_format.first_line_indent = 0
                paragraph.paragraph_format.space_after = Pt(14)


def format_equation(paragraph: Paragraph, label: str, document: Document, external_template: bool) -> None:
    for container in paragraph._p.xpath("./m:oMathPara"):
        position = paragraph._p.index(container)
        equations = list(container.findall(qn("m:oMath")))
        paragraph._p.remove(container)
        for equation in equations:
            paragraph._p.insert(position, equation)
            position += 1
    if external_template:
        layout = paragraph.paragraph_format
        layout.first_line_indent = 0
        layout.alignment = Alignment.LEFT
        layout.keep_with_next = True
        layout.space_before = layout.space_after = Pt(6)
        layout.tab_stops.clear_all()
        layout.tab_stops.add_tab_stop(int(styles.text_width(document) / 2), WD_TAB_ALIGNMENT.CENTER)
        layout.tab_stops.add_tab_stop(styles.text_width(document), WD_TAB_ALIGNMENT.RIGHT)
    else:
        paragraph.style = styles.EQUATION
    leading_tab = paragraph.add_run("\t")._r
    paragraph._p.remove(leading_tab)
    paragraph._p.insert(1 if paragraph._p.pPr is not None else 0, leading_tab)
    if label:
        paragraph.add_run("\t(" + label + ")")


def format_equations(document: Document, labels: list[str], external_template: bool) -> None:
    paragraphs = [paragraph for paragraph in document.paragraphs if paragraph._p.xpath("./m:oMathPara")]
    if len(paragraphs) != len(labels):
        raise ValueError(f"Expected {len(labels)} native display equations; found {len(paragraphs)}. Display equations must be standalone blocks outside tables and notes.")
    for paragraph, label in zip(paragraphs, labels):
        format_equation(paragraph, label, document, external_template)


def split_definition_lines(paragraph: Paragraph) -> list[Paragraph]:
    """Split hard line breaks, moving complete OMML and hyperlink nodes intact."""
    lines = [OxmlElement("w:p")]
    for child in paragraph._p:
        if child.tag == qn("w:pPr"):
            continue
        if child.tag != qn("w:r"):
            lines[-1].append(copy.deepcopy(child))
            continue
        properties = child.find(qn("w:rPr"))
        run = OxmlElement("w:r")
        if properties is not None:
            run.append(copy.deepcopy(properties))
        lines[-1].append(run)
        for item in child:
            if item.tag == qn("w:rPr"):
                continue
            if item.tag == qn("w:br") and item.get(qn("w:type"), "textWrapping") == "textWrapping":
                lines.append(OxmlElement("w:p"))
                run = OxmlElement("w:r")
                if properties is not None:
                    run.append(copy.deepcopy(properties))
                lines[-1].append(run)
            else:
                run.append(copy.deepcopy(item))
    result = []
    for element in lines:
        paragraph._p.addprevious(element)
        result.append(Paragraph(element, paragraph._parent))
    paragraph._p.getparent().remove(paragraph._p)
    return result


def replace_definition_prefix_with_tab(paragraph: Paragraph) -> None:
    texts = []
    for child in paragraph._p:
        if child.tag == qn("m:oMath"):
            break
        texts.extend(child.xpath(".//w:t"))
    visible_text = "".join(element.text or "" for element in texts)
    match = re.match(r"^\s*(где|where)\s+", visible_text, re.I)
    if not match:
        return
    remaining = match.end()
    for element in texts:
        original = element.text or ""
        consumed = min(len(original), remaining)
        element.text = original[consumed:]
        remaining -= consumed
        if not remaining:
            break
    prefix = paragraph.add_run(match.group(1) + "\t")._r
    paragraph._p.remove(prefix)
    paragraph._p.insert(1 if paragraph._p.pPr is not None else 0, prefix)


def format_equation_definitions(document: Document) -> None:
    for paragraph in list(document.paragraphs):
        if not re.match(r"^\s*(где|where)\s", paragraph.text, re.I):
            continue
        lines = split_definition_lines(paragraph)
        for index, line in enumerate(lines):
            line.style = styles.DEFINITION if index == 0 else styles.DEFINITION_CONTINUED
        replace_definition_prefix_with_tab(lines[0])


def add_equation_blank_lines(document: Document) -> None:
    for paragraph in list(document.paragraphs):
        if paragraph.style.name != styles.EQUATION:
            continue
        paragraph.insert_paragraph_before(style=styles.EQUATION_GAP)
        insert_paragraph_after(paragraph, styles.EQUATION_GAP)


def listing_caption(paragraph: Paragraph, number: int) -> tuple[Paragraph, int]:
    previous = paragraph._p.getprevious()
    if previous is not None and previous.tag == qn("w:p"):
        caption = Paragraph(previous, paragraph._parent)
        # The stated number may be 3, 2.3 or Б.1; exhibit_numbering replaces it later.
        match = re.match(r"^Листинг(?:\s+((?:[А-ЯЁA-Z]\.)?\d+(?:\.\d+)*))?(?:\s|[.—–-]|$)", caption.text.strip())
        if match:
            styles.assign_style(caption, styles.LISTING_CAPTION)
            if match.group(1):
                number = max(number, int(re.search(r"\d+$", match.group(1)).group()))
                return caption, number
            return caption, number + 1
    caption = paragraph.insert_paragraph_before(f"Листинг {number + 1}", styles.LISTING_CAPTION)
    return caption, number + 1


def remove_listing_highlighting(paragraph: Paragraph) -> None:
    for properties in paragraph._p.xpath(".//w:r/w:rPr"):
        styles.remove_properties(properties, ("rStyle", "color", "highlight", "shd", "rFonts", "sz", "szCs", "b", "bCs", "i", "iCs"))


def wrap_listings_in_tables(document: Document) -> None:
    listing_number = 0
    for paragraph in list(document.paragraphs):
        if paragraph.style.name != styles.LISTING:
            continue
        _, listing_number = listing_caption(paragraph, listing_number)
        remove_listing_highlighting(paragraph)
        table = document.add_table(rows=1, cols=1)
        table.style = styles.LISTING_GRID
        table.autofit = False
        table.columns[0].width = styles.text_width(document)
        table.cell(0, 0).width = styles.text_width(document)
        paragraph._p.addprevious(table._tbl)
        cell = table.cell(0, 0)
        cell._tc.remove(cell.paragraphs[0]._p)
        cell._tc.append(paragraph._p)
        # This is code, not a table header. One cell may flow across pages.
        styles.remove_properties(table.rows[0]._tr.get_or_add_trPr(), ("tblHeader", "cantSplit"))
        following = table._tbl.getnext()
        if following is not None and following.tag == qn("w:p"):
            next_paragraph = Paragraph(following, paragraph._parent)
            if next_paragraph.style.name == styles.BODY:
                styles.assign_style(next_paragraph, "Текст после таблицы")


def configure_russian_hyphenation(document: Document) -> None:
    normal = document.styles["Normal"].element.get_or_add_rPr()
    language = normal.find(qn("w:lang"))
    if language is None:
        language = OxmlElement("w:lang")
        normal.append(language)
    language.set(qn("w:val"), "ru-RU")
    for style in document.styles:
        if style.name in {styles.LISTING, styles.LISTING + " Знак"}:
            continue
        for language in style.element.xpath("./w:rPr/w:lang"):
            language.set(qn("w:val"), "ru-RU")
    for name, value in {"autoHyphenation": "true", "doNotHyphenateCaps": "true", "consecutiveHyphenLimit": "2"}.items():
        set_document_setting(document, name, value)


def set_document_setting(document: Document, name: str, value: str) -> None:
    setting = document.settings.element.find(qn("w:" + name))
    if setting is None:
        setting = OxmlElement("w:" + name)
        document.settings.element.append(setting)
    setting.set(qn("w:val"), value)


def format_word_document(
    path: Path, prepared: PreparedDocument, *, external_template: bool, exhibit_numbering: str = "chapter",
) -> None:
    """Apply document structure, style presets, then editable exhibit layout."""
    document = open_document(path)
    if external_template:
        styles.configure_toc_styles(document)
    else:
        styles.configure_academic_styles(document)
    configure_footer(document, prepared.has_title, external_template)
    resolve_document_markers(document, prepared.has_title, external_template)
    format_equations(document, prepared.equation_labels, external_template)
    if not external_template:
        format_equation_definitions(document)
        styles.apply_academic_styles(document)
        wrap_listings_in_tables(document)
        add_equation_blank_lines(document)
        configure_russian_hyphenation(document)
    from exhibit_numbering import number_exhibits
    number_exhibits(document, exhibit_numbering)
    set_document_setting(document, "updateFields", "true")
    document.core_properties.author = ""
    document.core_properties.last_modified_by = ""
    document.save(path)
