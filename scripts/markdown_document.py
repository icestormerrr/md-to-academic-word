"""Prepare Pandoc's document tree without changing the author's prose."""
from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field
from typing import Any

MARKER_PREFIX = "MD2WORD_INTERNAL_"
BIBLIOGRAPHY_HEADINGS = {"список литературы", "литература", "references"}
UNNUMBERED_HEADINGS = BIBLIOGRAPHY_HEADINGS | {"введение", "заключение"}
TITLE_FIELDS = (
    "institution", "faculty", "department", "document-type", "title", "subtitle",
    "author", "group", "teacher", "city", "date",
)
Node = dict[str, Any]


@dataclass(frozen=True)
class MarkdownOptions:
    toc: str = "auto"
    equation_numbering: str = "chapter"
    keep_bold: bool = False
    allow_remote_resources: bool = False


@dataclass
class PreparedDocument:
    tree: Node
    equation_labels: list[str]
    has_title: bool
    warnings: list[str]


def plain_text(value: Any) -> str:
    """Read visible text from the inline and metadata nodes used here."""
    if isinstance(value, list):
        return "".join(plain_text(item) for item in value)
    if not isinstance(value, dict):
        return ""
    kind = value.get("t")
    content = value.get("c")
    if kind in {"Str", "MetaString"}:
        return content
    if kind == "Code":
        return content[1]
    if kind in {"Space", "SoftBreak", "LineBreak"}:
        return " "
    if kind in {"Span", "Link", "Image"}:
        return plain_text(content[1])
    if kind in {"MetaInlines", "Para", "Plain", "Strong", "Emph"}:
        return plain_text(content)
    return ""


def text_paragraph(text: str) -> Node:
    return {"t": "Para", "c": [{"t": "Str", "c": text}]}


def marker_paragraph(name: str) -> Node:
    return text_paragraph(MARKER_PREFIX + name)


def read_raw_comment(block: Node) -> str:
    return block["c"][1] if block["t"] == "RawBlock" else ""


@dataclass
class EquationNumbering:
    mode: str
    chapter: int = 0
    counters: dict[int, int] = field(default_factory=dict)
    used_labels: set[str] = field(default_factory=set)
    labels: list[str] = field(default_factory=list)

    def enter_chapter(self, heading: str) -> None:
        explicit = re.match(r"^(\d+)\s", heading)
        if explicit:
            self.chapter = int(explicit.group(1))
        elif heading.lower() not in UNNUMBERED_HEADINGS:
            self.chapter += 1

    def number_equation(self, latex: str) -> str:
        """Remove the TeX tag, recording its label for native Word layout."""
        explicit_tag = re.search(r"\\tag\{([^{}]+)\}", latex)
        key = self.chapter if self.mode == "chapter" else 0
        prefix = f"{key}." if key else ""
        label = ""
        if self.mode != "none":
            if explicit_tag:
                label = explicit_tag.group(1)
                suffix = label[len(prefix):] if label.startswith(prefix) else ""
                if suffix.isdigit():
                    self.counters[key] = max(self.counters.get(key, 0), int(suffix))
            else:
                self.counters[key] = self.counters.get(key, 0) + 1
                label = prefix + str(self.counters[key])
        if label and label in self.used_labels:
            raise ValueError("Duplicate equation number: " + label)
        self.used_labels.add(label)
        self.labels.append(label)
        return re.sub(r"\\tag\{[^{}]+\}", "", latex)


def transform_inline_nodes(
    value: Any, options: MarkdownOptions, numbering: EquationNumbering,
) -> Any:
    """Validate resources, preserve semantic markup, and collect math labels."""
    if isinstance(value, list):
        result = []
        for item in value:
            if isinstance(item, dict) and item.get("t") == "Strong" and not options.keep_bold:
                result.extend(transform_inline_nodes(item["c"], options, numbering))
            else:
                result.append(transform_inline_nodes(item, options, numbering))
        return result
    if not isinstance(value, dict):
        return value
    if value.get("t") == "Code":
        # Inline code is ordinary text here; only fenced blocks become listings.
        return {"t": "Str", "c": value["c"][1]}
    if value.get("t") == "RawInline":
        raise ValueError("Unsupported raw inline markup; express it in Markdown: " + str(value["c"][1])[:100])
    if value.get("t") == "Image":
        target = value["c"][-1][0]
        if re.match(r"https?://", target) and not options.allow_remote_resources:
            raise ValueError("Remote image requires --allow-remote-resources: " + target)
    if value.get("t") == "Math" and value["c"][0]["t"] == "DisplayMath":
        latex = numbering.number_equation(value["c"][1])
        return {"t": "Math", "c": [{"t": "DisplayMath"}, latex]}
    return {key: transform_inline_nodes(item, options, numbering) for key, item in value.items()}


def bibliography_paragraphs(block: Node) -> list[Node]:
    """Keep citation numbers literal; Word must not renumber references."""
    start_number = block["c"][0][0]
    paragraphs = []
    for offset, source_item in enumerate(block["c"][1]):
        item = copy.deepcopy(source_item)
        if item and item[0]["t"] in {"Plain", "Para"}:
            item[0]["t"] = "Para"
            item[0]["c"].insert(0, {"t": "Str", "c": f"{start_number + offset}. "})
        paragraphs.extend(item)
    return paragraphs


class MarkdownPreparer:
    """Track document sections while walking the source once, in reading order."""

    def __init__(self, tree: Node, options: MarkdownOptions) -> None:
        self.tree = tree
        self.options = options
        self.numbering = EquationNumbering(options.equation_numbering)
        self.blocks: list[Node] = []
        self.warnings: list[str] = []
        self.inside_title = False
        self.inside_toc = False
        self.inside_bibliography = False
        self.has_title = False
        self.has_toc = False

    def prepare(self) -> PreparedDocument:
        source_blocks = self.tree["blocks"]
        source_blocks = omit_title_material(self.tree)
        for index, block in enumerate(source_blocks):
            if self.consume_comment(block) or self.consume_heading(block):
                continue
            if self.inside_toc:
                continue
            next_block = source_blocks[index + 1] if index + 1 < len(source_blocks) else None
            self.append_content(block, next_block)
        if self.inside_title:
            raise ValueError("Title-page closing marker is missing")
        self.add_missing_toc()
        self.tree["blocks"] = self.blocks
        return PreparedDocument(self.tree, self.numbering.labels, self.has_title, self.warnings)

    def consume_comment(self, block: Node) -> bool:
        if block["t"] != "RawBlock":
            return False
        raw = read_raw_comment(block)
        if "КОНЕЦ СОДЕРЖАНИЯ" in raw:
            self.inside_toc = False
        elif re.search(r"<!--\s*pagebreak\s*-->", raw, re.I):
            self.blocks.append(marker_paragraph("PAGEBREAK"))
        elif not raw.strip().startswith("<!--"):
            raise ValueError("Unsupported raw block; express it in Markdown: " + raw[:100])
        return True

    def consume_heading(self, block: Node) -> bool:
        if block["t"] != "Header":
            return False
        level, _, inline = block["c"]
        heading = plain_text(inline).strip()
        if self.inside_title:
            self.blocks.append({"t": "Para", "c": inline})
            return True
        if level != 1:
            return False
        if heading.lower() in {"содержание", "оглавление", "table of contents"}:
            self.inside_toc = True
            if self.options.toc != "off":
                self.blocks.append(marker_paragraph("TOC"))
                self.has_toc = True
            return True
        self.inside_toc = False
        self.inside_bibliography = heading.lower() in BIBLIOGRAPHY_HEADINGS
        self.numbering.enter_chapter(heading)
        return False

    def append_content(self, block: Node, next_block: Node | None) -> None:
        if self.inside_bibliography and block["t"] == "OrderedList":
            paragraphs = bibliography_paragraphs(block)
            self.blocks.extend(transform_inline_nodes(paragraphs, self.options, self.numbering))
            return
        previous_count = len(self.numbering.labels)
        self.blocks.append(transform_inline_nodes(block, self.options, self.numbering))
        if len(self.numbering.labels) > previous_count:
            explanation = plain_text(next_block).lstrip().lower()
            if not explanation.startswith(("где", "where")):
                self.warnings.append("Equation lacks an immediate explanation beginning with «где»: " + self.numbering.labels[-1])

    def add_missing_toc(self) -> None:
        needs_toc = self.options.toc == "on" or self.options.toc == "auto" and any(block["t"] == "Header" for block in self.blocks)
        if self.has_toc or not needs_toc:
            return
        position = next(
            (index + 1 for index, block in enumerate(self.blocks) if plain_text(block) == MARKER_PREFIX + "TITLE_END"),
            0,
        )
        self.blocks.insert(position, marker_paragraph("TOC"))


def omit_title_material(tree: Node) -> list[Node]:
    """Ignore title metadata and explicitly marked legacy title pages."""
    for name in TITLE_FIELDS:
        tree.get("meta", {}).pop(name, None)
    blocks = tree["blocks"]
    legacy_end = next((i for i, block in enumerate(blocks) if "КОНЕЦ ТИТУЛЬНОГО ЛИСТА" in read_raw_comment(block)), None)
    if legacy_end is not None:
        blocks = blocks[legacy_end + 1:]
    result = []
    inside_title = False
    for block in blocks:
        comment = read_raw_comment(block)
        if re.search(r"<!--\s*title-page\s*-->", comment, re.I):
            inside_title = True
        elif re.search(r"<!--\s*/title-page\s*-->", comment, re.I):
            inside_title = False
        elif not inside_title:
            result.append(block)
    if inside_title:
        raise ValueError("Title-page closing marker is missing")
    return result


def prepare_document(tree: Node, options: MarkdownOptions) -> PreparedDocument:
    return MarkdownPreparer(tree, options).prepare()
