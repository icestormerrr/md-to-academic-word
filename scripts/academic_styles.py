"""Define and assign editable Word styles for the user's academic profile."""
from __future__ import annotations

from docx.document import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as Alignment
from docx.enum.text import WD_TAB_ALIGNMENT as TabAlignment, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Length, Pt
from docx.styles.style import ParagraphStyle
from docx.text.paragraph import Paragraph

BODY = "Основной текст"
GRID = "Таблица — сетка"
LISTING = "Листинг (ГОСТ)"
LISTING_GRID = "Листинг — рамка"
LISTING_CAPTION = "Подпись к листингу"
EQUATION = "Формула"
EQUATION_GAP = "Пустая строка формулы"
DEFINITION = "Пояснение формулы"
DEFINITION_CONTINUED = "Пояснение формулы — продолжение"
LAYOUT_PROPERTIES = ("ind", "spacing", "jc", "tabs", "keepNext", "keepLines", "contextualSpacing")
ALIASES = {
    "Normal": BODY, "Body Text": BODY, "First Paragraph": BODY, "Compact": BODY,
    "Figure": "Рисунок", "Captioned Figure": "Рисунок",
    "Image Caption": "Подпись к рисунку", "Table Caption": "Подпись к таблице",
    "Source Code": LISTING, "Листинг": LISTING,
}


def remove_properties(parent, names: tuple[str, ...]) -> None:
    if parent is None:
        return
    for name in names:
        for element in list(parent.findall(qn("w:" + name))):
            parent.remove(element)


def assign_style(paragraph: Paragraph, name: str) -> None:
    """Let styles control layout and font; retain semantic inline formatting."""
    paragraph.style = name
    remove_properties(paragraph._p.pPr, LAYOUT_PROPERTIES)
    for properties in paragraph._p.xpath(".//w:r/w:rPr"):
        remove_properties(properties, ("rFonts", "sz", "szCs"))


def set_font(style, name: str, size_pt: float) -> None:
    style.font.name = name
    style.font.size = Pt(size_pt)
    fonts = style.element.get_or_add_rPr().get_or_add_rFonts()
    for attribute in list(fonts.attrib):
        if "theme" in attribute.lower():
            del fonts.attrib[attribute]
    for script in ("ascii", "hAnsi", "eastAsia", "cs"):
        fonts.set(qn("w:" + script), name)


def create_paragraph_style(
    document: Document, name: str, *, base: str = BODY,
    size_pt: float | None = None, bold: bool | None = None,
    alignment=Alignment.JUSTIFY, left_cm: float = 0, first_line_cm: float = 1.25,
    before_pt: float = 0, after_pt: float = 0, line_spacing: float = 1.5,
    keep_with_next: bool = False,
) -> ParagraphStyle:
    style = document.styles[name] if name in document.styles else document.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = document.styles[base]
    style.hidden = False
    style.quick_style = True
    style.unhide_when_used = True
    style.priority = 10
    style.next_paragraph_style = document.styles[BODY] if BODY in document.styles else document.styles["Normal"]
    remove_properties(style.element, ("pPr", "rPr"))
    if size_pt is not None:
        style.font.size = Pt(size_pt)
    if bold is not None:
        style.font.bold = bold
    layout = style.paragraph_format
    layout.left_indent = Cm(left_cm)
    layout.right_indent = 0
    layout.first_line_indent = Cm(first_line_cm)
    layout.alignment = alignment
    layout.space_before = Pt(before_pt)
    layout.space_after = Pt(after_pt)
    layout.line_spacing = line_spacing
    layout.keep_with_next = keep_with_next
    layout.widow_control = True
    return style


def text_width(document: Document) -> int:
    section = document.sections[0]
    return section.page_width - section.left_margin - section.right_margin


def configure_page_and_body(document: Document) -> None:
    for section in document.sections:
        section.page_width, section.page_height = Cm(21), Cm(29.7)
        section.left_margin, section.right_margin = Cm(3), Cm(1)
        section.top_margin = section.bottom_margin = Cm(2)
    normal = document.styles["Normal"]
    set_font(normal, "Times New Roman", 14)
    normal.font.bold = False
    normal.font.color.rgb = None
    layout = normal.paragraph_format
    layout.line_spacing = 1.5
    layout.first_line_indent = Cm(1.25)
    layout.alignment = Alignment.JUSTIFY
    layout.space_before = layout.space_after = Pt(0)
    create_paragraph_style(document, BODY, base="Normal")


def configure_heading_styles(document: Document) -> None:
    for level in range(1, 7):
        style = create_paragraph_style(
            document, f"Heading {level}", size_pt=18 if level == 1 else 16 if level == 2 else 14,
            bold=True, left_cm=1.25, first_line_cm=0,
            before_pt=0 if level == 1 else 42 if level <= 3 else 14,
            after_pt=28 if level <= 3 else 14, keep_with_next=True,
        )
        style.font.all_caps = level == 1
        style.paragraph_format.page_break_before = level == 1
        outline = OxmlElement("w:outlineLvl")
        outline.set(qn("w:val"), str(level - 1))
        style.element.get_or_add_pPr().append(outline)


def configure_exhibit_styles(document: Document) -> None:
    create_paragraph_style(document, "Рисунок", alignment=Alignment.CENTER, first_line_cm=0, line_spacing=1, keep_with_next=True)
    create_paragraph_style(document, "Подпись к рисунку", size_pt=12, bold=True, alignment=Alignment.CENTER, first_line_cm=0, after_pt=17, line_spacing=1)
    create_paragraph_style(document, "Подпись к таблице", size_pt=12, alignment=Alignment.LEFT, first_line_cm=0, before_pt=17, line_spacing=1, keep_with_next=True)
    document.styles["Подпись к таблице"].font.italic = True
    continuation = create_paragraph_style(document, "Продолжение таблицы", base="Подпись к таблице", size_pt=12, alignment=Alignment.LEFT, first_line_cm=0, before_pt=0, line_spacing=1, keep_with_next=True)
    continuation.paragraph_format.page_break_before = True
    caption = document.styles.add_style(LISTING_CAPTION, WD_STYLE_TYPE.PARAGRAPH) if LISTING_CAPTION not in document.styles else document.styles[LISTING_CAPTION]
    caption.base_style = document.styles["Подпись к таблице"]
    caption.hidden, caption.quick_style = False, True
    caption.next_paragraph_style = document.styles[BODY]
    remove_properties(caption.element, ("pPr", "rPr"))
    # A listing carried over to the next page follows the rules for tables.
    listing_continuation = create_paragraph_style(document, "Продолжение листинга", base=LISTING_CAPTION, size_pt=12, alignment=Alignment.LEFT, first_line_cm=0, before_pt=0, line_spacing=1, keep_with_next=True)
    listing_continuation.paragraph_format.page_break_before = True
    # Same first-line indent as the body text; only the gap above differs.
    create_paragraph_style(document, "Текст после таблицы", before_pt=17)
    create_paragraph_style(document, "Текст таблицы", size_pt=12, alignment=Alignment.JUSTIFY, first_line_cm=0, line_spacing=1)
    create_paragraph_style(document, "Первая строка таблицы", base="Текст таблицы", bold=True, alignment=Alignment.CENTER, first_line_cm=0, line_spacing=1, keep_with_next=True)
    configure_listing_style(document)
    configure_border_style(document, GRID)
    configure_border_style(document, LISTING_GRID)


def configure_listing_style(document: Document) -> None:
    """Match the supplied Word preset, including its linked character style."""
    listing = create_paragraph_style(
        document, LISTING, base="Normal", size_pt=11,
        alignment=Alignment.LEFT, first_line_cm=0, line_spacing=1,
    )
    set_font(listing, "Courier New", 11)
    listing.next_paragraph_style = listing
    listing.element.get_or_add_pPr().append(OxmlElement("w:suppressAutoHyphens"))

    character_name = LISTING + " Знак"
    character = (
        document.styles[character_name] if character_name in document.styles
        else document.styles.add_style(character_name, WD_STYLE_TYPE.CHARACTER)
    )
    set_font(character, "Courier New", 11)
    character.hidden = True
    for source, target in ((listing, character), (character, listing)):
        properties = source.element.get_or_add_rPr()
        remove_properties(properties, ("color", "lang"))
        color = OxmlElement("w:color")
        color.set(qn("w:val"), "auto")
        properties.append(color)
        language = OxmlElement("w:lang")
        language.set(qn("w:val"), "en-US")
        properties.append(language)
        remove_properties(source.element, ("link",))
        link = OxmlElement("w:link")
        link.set(qn("w:val"), target.style_id)
        source.element.append(link)


def configure_border_style(document: Document, name: str) -> None:
    style = document.styles[name] if name in document.styles else document.styles.add_style(name, WD_STYLE_TYPE.TABLE)
    style.hidden, style.quick_style = False, True
    remove_properties(style.element, ("tblPr",))
    properties = OxmlElement("w:tblPr")
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = OxmlElement("w:" + edge)
        for attribute, value in {"val": "single", "sz": "4", "space": "0", "color": "auto"}.items():
            border.set(qn("w:" + attribute), value)
        borders.append(border)
    properties.append(borders)
    margins = OxmlElement("w:tblCellMar")
    for edge, width in (("top", 0), ("left", 108), ("bottom", 0), ("right", 108)):
        margin = OxmlElement("w:" + edge)
        margin.set(qn("w:w"), str(width))
        margin.set(qn("w:type"), "dxa")
        margins.append(margin)
    properties.append(margins)
    style.element.append(properties)


def configure_list_styles(document: Document) -> None:
    for kind in ("Нумерованный список", "Маркированный список"):
        for level in range(9):
            name = kind if level == 0 else f"{kind} — уровень {level + 1}"
            style = create_paragraph_style(document, name, base=BODY if level == 0 else kind, left_cm=2.25 + level, first_line_cm=-1)
            style.paragraph_format.tab_stops.add_tab_stop(Cm(2.25 + level), TabAlignment.LEFT)


def configure_equation_styles(document: Document) -> None:
    equation = create_paragraph_style(document, EQUATION, alignment=Alignment.LEFT, first_line_cm=0, keep_with_next=True)
    equation.paragraph_format.tab_stops.add_tab_stop(int(text_width(document) / 2), TabAlignment.CENTER)
    equation.paragraph_format.tab_stops.add_tab_stop(text_width(document), TabAlignment.RIGHT, WD_TAB_LEADER.SPACES)
    create_paragraph_style(document, EQUATION_GAP, first_line_cm=0, keep_with_next=True)
    definition = create_paragraph_style(document, DEFINITION, alignment=Alignment.LEFT, left_cm=1.25, first_line_cm=-1.25)
    definition.paragraph_format.tab_stops.add_tab_stop(Cm(1.25), TabAlignment.LEFT)
    create_paragraph_style(document, DEFINITION_CONTINUED, alignment=Alignment.LEFT, left_cm=1.25, first_line_cm=0)


def configure_auxiliary_styles(document: Document) -> None:
    toc_heading = create_paragraph_style(
        document, "Заголовок оглавления", base="Heading 1",
        alignment=Alignment.CENTER, left_cm=0, first_line_cm=0,
        after_pt=28, keep_with_next=True,
    )
    # Inherit Heading 1 typography, but exclude the TOC's own heading from its field.
    outline = OxmlElement("w:outlineLvl")
    outline.set(qn("w:val"), "9")
    toc_heading.element.get_or_add_pPr().append(outline)
    create_paragraph_style(document, "Номер страницы", alignment=Alignment.CENTER, first_line_cm=0, line_spacing=1)


def configure_toc_styles(document: Document) -> None:
    for level in range(1, 4):
        name = f"toc {level}"
        style = document.styles[name] if name in document.styles else document.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        # Word rebuilds the entries of a table of contents with its own styles TOC 1-3. A style declared
        # as a custom one is replaced by Word's defaults at that moment and the indents and the alignment
        # of Normal come back; declared as Word's built-in style it is kept.
        previous_id, built_in_id = style.style_id, f"TOC{level}"
        style.element.attrib.pop(qn("w:customStyle"), None)
        style.element.set(qn("w:styleId"), built_in_id)
        style.base_style = document.styles["Normal"]
        for reference in document.element.body.iter(qn("w:pStyle")):
            if reference.get(qn("w:val")) == previous_id:
                reference.set(qn("w:val"), built_in_id)
        set_font(style, "Times New Roman", 14)
        style.font.bold = False
        layout = style.paragraph_format
        layout.first_line_indent = layout.left_indent = layout.right_indent = 0
        layout.line_spacing = 1.5
        layout.alignment = Alignment.LEFT
        layout.tab_stops.clear_all()
        layout.tab_stops.add_tab_stop(text_width(document), TabAlignment.RIGHT, WD_TAB_LEADER.DOTS)


def configure_academic_styles(document: Document) -> None:
    configure_page_and_body(document)
    configure_heading_styles(document)
    configure_exhibit_styles(document)
    configure_list_styles(document)
    configure_equation_styles(document)
    configure_auxiliary_styles(document)
    configure_toc_styles(document)


def numbering_levels(document: Document) -> dict[tuple[int, int], object]:
    numbering = document.part.numbering_part.element
    abstracts = {item.get(qn("w:abstractNumId")): item for item in numbering.findall(qn("w:abstractNum"))}
    levels = {}
    for number in numbering.findall(qn("w:num")):
        abstract_id = number.find(qn("w:abstractNumId")).get(qn("w:val"))
        for level in abstracts[abstract_id].findall(qn("w:lvl")):
            key = (int(number.get(qn("w:numId"))), int(level.get(qn("w:ilvl"))))
            levels[key] = level
    return levels


def list_style_name(paragraph: Paragraph, levels: dict) -> str | None:
    properties = paragraph._p.pPr
    numbering = properties.numPr if properties is not None else None
    if numbering is None or numbering.numId is None:
        return None
    depth = numbering.ilvl.val if numbering.ilvl is not None else 0
    level = levels.get((numbering.numId.val, depth))
    bullet = level is not None and level.find(qn("w:numFmt")).get(qn("w:val")) == "bullet"
    if level is not None:
        remove_properties(level.find(qn("w:pPr")), ("ind", "tabs"))
        remove_number_marker_period(level)
    name = "Маркированный список" if bullet else "Нумерованный список"
    return name if depth == 0 else f"{name} — уровень {depth + 1}"


def remove_number_marker_period(level) -> None:
    """Remove the trailing dot from numeric markers, preserving bullet glyphs."""
    number_format = level.find(qn("w:numFmt"))
    marker = level.find(qn("w:lvlText"))
    if number_format is None or marker is None:
        return
    if number_format.get(qn("w:val")) in {"decimal", "decimalZero"}:
        marker.set(qn("w:val"), marker.get(qn("w:val"), "").removesuffix("."))


def infer_paragraph_style(paragraph: Paragraph, levels: dict) -> str:
    original = paragraph.style.name
    list_name = list_style_name(paragraph, levels)
    if list_name:
        return list_name
    if paragraph._p.xpath(".//w:drawing") and original != "Титульный лист":
        return "Рисунок"
    if original in {"Normal", "Body Text", "First Paragraph"}:
        previous, following = paragraph._p.getprevious(), paragraph._p.getnext()
        if following is not None and following.tag == qn("w:tbl") and paragraph.text.lstrip().startswith("Таблица "):
            return "Подпись к таблице"
        if previous is not None and previous.tag == qn("w:tbl"):
            return "Текст после таблицы"
    return ALIASES.get(original, original)


def apply_table_styles(document: Document) -> None:
    for table in document.tables:
        table.style = GRID
        table.autofit = False
        # Word positions a table by the text of its first cell (border = tblInd
        # - left cell margin) and expands a percentage width by both cell
        # margins, pushing the right border past the text area. Anchor the text
        # on the cell margin and pin the table width to the text area instead.
        properties = table._tbl.tblPr
        remove_properties(properties, ("tblInd", "tblW"))
        width = OxmlElement("w:tblW")
        width.set(qn("w:w"), str(Length(text_width(document)).twips))
        width.set(qn("w:type"), "dxa")
        indent = OxmlElement("w:tblInd")
        indent.set(qn("w:w"), "108")
        indent.set(qn("w:type"), "dxa")
        # Keep the schema order: tblW and tblInd belong before tblBorders/tblLayout.
        order = ("tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook")
        for element in (width, indent):
            name = element.tag.split("}")[1]
            position = order.index(name)
            following = next(child for name in order[position + 1:] for child in properties if child.tag == qn("w:" + name))
            following.addprevious(element)
        for column in table.columns:
            column.width = int(text_width(document) / len(table.columns))
        for row in table.rows:
            for cell in row.cells:
                cell.width = int(text_width(document) / len(table.columns))
        remove_properties(table._tbl.tblPr, ("tblBorders", "tblCellMar"))
        for row_index, row in enumerate(table.rows):
            properties = row._tr.get_or_add_trPr()
            remove_properties(properties, ("tblHeader",))
            if properties.find(qn("w:cantSplit")) is None:
                properties.append(OxmlElement("w:cantSplit"))
            for cell in row.cells:
                remove_properties(cell._tc.get_or_add_tcPr(), ("tcBorders", "tcMar"))
                for paragraph in cell.paragraphs:
                    assign_style(paragraph, "Первая строка таблицы" if row_index == 0 else "Текст таблицы")
                    if row_index == 0:
                        for run_properties in paragraph._p.xpath(".//w:r/w:rPr"):
                            remove_properties(run_properties, ("b", "bCs"))


def configure_hyperlink_colors(document: Document) -> None:
    """Keep links clickable while using the same automatic color as body text."""
    for name in ("Hyperlink", "FollowedHyperlink"):
        style = document.styles[name] if name in document.styles else document.styles.add_style(name, WD_STYLE_TYPE.CHARACTER)
        properties = style.element.get_or_add_rPr()
        remove_properties(properties, ("color",))
        color = OxmlElement("w:color")
        color.set(qn("w:val"), "auto")
        properties.append(color)
    for properties in document.element.xpath(".//w:hyperlink//w:rPr"):
        remove_properties(properties, ("color",))


def apply_academic_styles(document: Document) -> None:
    levels = numbering_levels(document)
    managed = {
        BODY, "Рисунок", "Подпись к рисунку", "Подпись к таблице", "Текст после таблицы",
        LISTING, LISTING_CAPTION, "Титульный лист", "Заголовок оглавления",
        EQUATION, EQUATION_GAP, DEFINITION, DEFINITION_CONTINUED,
    }
    for paragraph in document.paragraphs:
        name = infer_paragraph_style(paragraph, levels)
        if name in managed or name.startswith(("Heading ", "Нумерованный список", "Маркированный список")):
            assign_style(paragraph, name)
    apply_table_styles(document)
    configure_hyperlink_colors(document)
    for section in document.sections:
        for paragraph in section.footer.paragraphs:
            assign_style(paragraph, "Номер страницы")
