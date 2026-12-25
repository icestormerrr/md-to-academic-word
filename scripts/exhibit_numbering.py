"""Number exhibit captions with native Word SEQ fields, restarting in each chapter."""
import re
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from markdown_document import UNNUMBERED_HEADINGS

CAPTIONS = {
    'Подпись к таблице': ('Таблица', 'MDTable'),
    'Table Caption': ('Таблица', 'MDTable'),
    'Подпись к рисунку': ('Рисунок', 'MDFigure'),
    'Image Caption': ('Рисунок', 'MDFigure'),
    'Подпись к листингу': ('Листинг', 'MDListing'),
}

# An author's number in a caption: 7, 2.3 or Б.5.
AUTHOR_NUMBER = r"(?:[А-ЯЁA-Z]\.)?\d+(?:\.\d+)*"


def append_sequence(paragraph, sequence: str, number: int, restart: bool = False) -> None:
    field = OxmlElement('w:fldSimple')
    # \s 1 restarts the counter after every Heading 1, as Word's own captions do.
    switch = r' \s 1' if restart else ''
    field.set(qn('w:instr'), f' SEQ {sequence} \\* ARABIC{switch} ')
    run = OxmlElement('w:r')
    text = OxmlElement('w:t')
    text.text = str(number)
    run.append(text)
    field.append(run)
    paragraph._p.append(field)


# Sections that never number their objects: UNNUMBERED_HEADINGS, a table of
# contents and any bibliography heading that starts with «Список …».
AUXILIARY = UNNUMBERED_HEADINGS | {"содержание", "оглавление", "table of contents"}
LIST_HEADING = re.compile(r"^список\b", re.I)


def enter_chapter(heading: str, ordinal: int, used: set) -> tuple[str | None, int]:
    """Section key of a Heading 1: typed chapter number, appendix letter or ordinal."""
    text = heading.strip()
    explicit = re.match(r'^(\d+)(?:\s|\.\s|$)', text)
    appendix = re.match(r'^Приложение\s+([А-ЯЁA-Z])(?:[\s.]|$)', text, re.I)
    if explicit or appendix:
        key = (explicit or appendix).group(1).upper()
        # Word's SEQ restart cannot tell two sections with the same key apart.
        if key in used:
            raise ValueError('Duplicate section number in a Heading 1: ' + text)
        return key, ordinal
    if text.lower() in AUXILIARY or LIST_HEADING.match(text):
        return None, ordinal
    # An unnumbered heading takes the next free number, clear of typed ones.
    while str(ordinal + 1) in used:
        ordinal += 1
    return str(ordinal + 1), ordinal + 1


def number_exhibits(document, mode: str = 'chapter') -> None:
    """Replace caption prefixes only; leave title runs and links intact."""
    for table in document.tables:
        if table.style.name != "Таблица — сетка":
            continue
        previous = table._tbl.getprevious()
        from docx.text.paragraph import Paragraph
        if previous is not None and previous.tag == qn("w:p") and Paragraph(previous, table._parent).style.name in {"Подпись к таблице", "Table Caption"}:
            continue
        caption = document.add_paragraph("Таблица", "Подпись к таблице")
        table._tbl.addprevious(caption._p)
    chapter, ordinal, sections = None, 0, set()
    counters = {}
    for paragraph in document.paragraphs:
        name = paragraph.style.name
        if mode == 'chapter' and name == 'Heading 1':
            chapter, ordinal = enter_chapter(paragraph.text, ordinal, sections)
            sections.add(chapter)
        kind = CAPTIONS.get(name)
        if kind is None:
            continue
        label, sequence = kind
        prefix = re.match(rf'^{label}(?:\s+{AUTHOR_NUMBER})?\s*(?:[—–:-]\s*)?', paragraph.text)
        if prefix:
            remaining = prefix.end()
            for run in paragraph.runs:
                consumed = min(len(run.text), remaining)
                if consumed:
                    run.text = run.text[consumed:]
                    remaining -= consumed
                if not remaining:
                    break
        content = [element for element in paragraph._p if element.tag != qn('w:pPr')]
        for element in content:
            paragraph._p.remove(element)
        within_chapter = mode == 'chapter' and chapter is not None
        if mode == 'chapter':
            # Outside numbered sections objects keep one plain sequence of their own.
            field = sequence if within_chapter else sequence + 'Plain'
            counter = (field, chapter)
        else:
            field, counter = sequence, sequence
        counters[counter] = counters.get(counter, 0) + 1
        paragraph.add_run(label + ' ')
        if within_chapter:
            # The chapter stays literal text; the SEQ counter restarts at every Heading 1.
            paragraph.add_run(chapter + '.')
        append_sequence(paragraph, field, counters[counter], restart=within_chapter)
        if any((element.text or '') for child in content for element in child.iter(qn('w:t'))):
            paragraph.add_run(' — ')
        for element in content:
            paragraph._p.append(element)
