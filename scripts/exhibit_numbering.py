"""Number exhibit captions with independent native Word SEQ fields."""
import re
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

CAPTIONS = {
    'Подпись к таблице': ('Таблица', 'MDTable'),
    'Table Caption': ('Таблица', 'MDTable'),
    'Подпись к рисунку': ('Рисунок', 'MDFigure'),
    'Image Caption': ('Рисунок', 'MDFigure'),
    'Подпись к листингу': ('Листинг', 'MDListing'),
}


def append_sequence(paragraph, sequence: str, number: int) -> None:
    field = OxmlElement('w:fldSimple')
    field.set(qn('w:instr'), f' SEQ {sequence} \\* ARABIC ')
    run = OxmlElement('w:r')
    text = OxmlElement('w:t')
    text.text = str(number)
    run.append(text)
    field.append(run)
    paragraph._p.append(field)


def number_exhibits(document) -> None:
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
    counters = {}
    for paragraph in document.paragraphs:
        kind = CAPTIONS.get(paragraph.style.name)
        if kind is None:
            continue
        label, sequence = kind
        prefix = re.match(rf'^{label}(?:\s+\d+(?:\.\d+)*)?\s*(?:[—–:-]\s*)?', paragraph.text)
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
        counters[sequence] = counters.get(sequence, 0) + 1
        paragraph.add_run(label + ' ')
        append_sequence(paragraph, sequence, counters[sequence])
        if any((element.text or '') for child in content for element in child.iter(qn('w:t'))):
            paragraph.add_run(' — ')
        for element in content:
            paragraph._p.append(element)
