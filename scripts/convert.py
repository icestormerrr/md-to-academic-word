#!/usr/bin/env python3
"""Convert Markdown into a styled DOCX with native, editable Word equations."""
from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
from dataclasses import dataclass

from markdown_document import MARKER_PREFIX, MarkdownOptions, PreparedDocument, prepare_document
from word_document import format_word_document

SKILL_ROOT = Path(__file__).resolve().parents[1]


@dataclass(frozen=True)
class ConversionOptions:
    source: Path
    output: Path
    reference: Path | None
    pandoc: Path
    markdown: MarkdownOptions
    strict: bool
    update_word: bool
    pdf: Path | None
    finalize_tables: bool = False
    exhibit_numbering: str = "chapter"


def run_command(command: list, *, data: bytes | None = None, cwd: Path | None = None) -> bytes:
    result = subprocess.run(
        [str(part) for part in command], input=data, stdout=subprocess.PIPE,
        stderr=subprocess.PIPE, cwd=cwd,
    )
    if result.returncode:
        raise RuntimeError(result.stderr.decode("utf-8", errors="replace"))
    if result.stderr:
        print(result.stderr.decode("utf-8", errors="replace"), file=sys.stderr)
    return result.stdout


def find_pandoc(explicit_path: str | None) -> Path:
    requested = explicit_path or os.environ.get("PANDOC")
    if requested:
        path = Path(requested)
        if not path.is_file():
            raise FileNotFoundError("Requested Pandoc executable does not exist: " + requested)
        return path.resolve()
    # The bootstrap installs the platform-specific Pandoc wheel outside Git.
    try:
        import pypandoc
        executable = "pandoc.exe" if os.name == "nt" else "pandoc"
        bundled = Path(pypandoc.__file__).parent / "files" / executable
    except ImportError:
        bundled = None
    candidates = [bundled, shutil.which("pandoc")]
    for candidate in candidates:
        if candidate and Path(candidate).is_file():
            return Path(candidate).resolve()
    raise RuntimeError("Pandoc not found. Run run.ps1/run.sh to prepare dependencies, or install Pandoc and pass --pandoc PATH.")


def validate_output(path: Path, extension: str, overwrite: bool) -> None:
    if path.suffix.lower() != extension:
        raise ValueError(f"Output must end in {extension}: {path}")
    if path.exists() and not overwrite:
        raise FileExistsError(f"Output exists; choose another name or use --force: {path}")


def parse_options() -> ConversionOptions:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("-o", "--output", type=Path)
    parser.add_argument("--reference-doc", type=Path, help="Use another Word template instead of the academic profile")
    parser.add_argument("--pandoc")
    parser.add_argument("--toc", choices=["auto", "on", "off"], default="auto")
    parser.add_argument("--equation-numbering", choices=["chapter", "sequential", "none"], default="chapter")
    parser.add_argument("--exhibit-numbering", choices=["chapter", "sequential"], default="chapter",
                        help="Number tables, figures and listings inside each Heading 1 section or through the document")
    parser.add_argument("--keep-bold", action="store_true", help="Preserve inline bold; academic default suppresses it")
    parser.add_argument("--allow-remote-resources", action="store_true")
    parser.add_argument("--strict", action="store_true", help="Fail if equation explanations are absent")
    parser.add_argument("--force", action="store_true")
    parser.add_argument("--finalize-tables", action="store_true", help="Split simple tables at Word page boundaries; implies --update-word")
    parser.add_argument("--update-word", action="store_true")
    parser.add_argument("--pdf", type=Path, help="Export PDF with installed Microsoft Word; implies --update-word")
    arguments = parser.parse_args()

    source = arguments.input.resolve(strict=True)
    output = (arguments.output or source.with_suffix(".docx")).resolve()
    reference = arguments.reference_doc.resolve(strict=True) if arguments.reference_doc else None
    if arguments.finalize_tables and reference:
        raise ValueError("--finalize-tables requires the built-in academic profile, without --reference-doc")
    pdf = arguments.pdf.resolve() if arguments.pdf else None
    validate_output(output, ".docx", arguments.force)
    if reference == output or source == output:
        raise ValueError("Output must not overwrite the source or reference")
    if pdf:
        validate_output(pdf, ".pdf", arguments.force)
    return ConversionOptions(
        source=source, output=output, reference=reference, pandoc=find_pandoc(arguments.pandoc),
        markdown=MarkdownOptions(arguments.toc, arguments.equation_numbering, arguments.keep_bold, arguments.allow_remote_resources),
        strict=arguments.strict, update_word=bool(arguments.update_word or pdf or arguments.finalize_tables), pdf=pdf,
        finalize_tables=arguments.finalize_tables,
        exhibit_numbering=arguments.exhibit_numbering,
    )


def read_markdown(source: Path) -> str:
    text = source.read_text(encoding="utf-8-sig")
    if MARKER_PREFIX in text:
        raise ValueError("Input contains a reserved internal marker")
    # Preserve Cyrillic placeholders as literal text, while leaving comments intact.
    text = re.sub(r"<([^<>\n]*[А-Яа-яЁё][^<>\n]*)>", lambda match: "\\<" + match.group(1) + ">", text)
    return re.sub(r"\\<(!--[^\n]*--)>", r"<\1>", text)


def parse_markdown(text: str, options: ConversionOptions) -> dict:
    command = [options.pandoc, "--from=markdown+tex_math_dollars+pipe_tables+footnotes", "--to=json"]
    result = run_command(command, data=text.encode("utf-8"), cwd=options.source.parent)
    return json.loads(result)


def write_pandoc_document(prepared: PreparedDocument, destination: Path, options: ConversionOptions) -> None:
    command = [
        options.pandoc, "--from=json", "--to=docx", "--standalone",
        "--output", destination, "--resource-path", options.source.parent,
    ]
    if options.reference:
        command += ["--reference-doc", options.reference]
    payload = json.dumps(prepared.tree, ensure_ascii=False).encode("utf-8")
    run_command(command, data=payload, cwd=options.source.parent)


def update_word_fields(document: Path, pdf: Path | None, finalize_tables: bool = False) -> None:
    if os.name != "nt":
        raise RuntimeError("--update-word requires Windows and Microsoft Word")
    powershell = shutil.which("powershell.exe") or shutil.which("pwsh")
    if not powershell:
        raise RuntimeError("PowerShell not found")
    command = [powershell, "-NoProfile", "-File", SKILL_ROOT / "scripts/update_word.ps1", "-DocumentPath", document]
    if finalize_tables:
        command += ["-FinalizeTables"]
    if pdf:
        pdf.parent.mkdir(parents=True, exist_ok=True)
        command += ["-PdfPath", pdf]
    print(run_command(command).decode("utf-8", errors="replace").strip())


def convert_document(options: ConversionOptions) -> PreparedDocument:
    """Read -> prepare -> render -> style -> refresh -> publish completed file."""
    text = read_markdown(options.source)
    tree = parse_markdown(text, options)
    prepared = prepare_document(tree, options.markdown)
    if options.strict and prepared.warnings:
        raise ValueError("\n".join(prepared.warnings))

    options.output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="md-to-academic-word-", dir=options.output.parent) as temporary:
        draft = Path(temporary) / "draft.docx"
        write_pandoc_document(prepared, draft, options)
        format_word_document(
            draft, prepared, external_template=options.reference is not None,
            exhibit_numbering=options.exhibit_numbering,
        )
        if options.update_word:
            update_word_fields(draft, options.pdf, options.finalize_tables)
        os.replace(draft, options.output)
    return prepared


def print_report(options: ConversionOptions, prepared: PreparedDocument) -> None:
    report = {
        "output": str(options.output),
        "display_equations": len(prepared.equation_labels),
        "warnings": prepared.warnings,
        "fields_updated": options.update_word,
        "exhibit_numbering": options.exhibit_numbering,
        "profile": "reference" if options.reference else "academic",
    }
    print(json.dumps(report, ensure_ascii=False, indent=2))


def main() -> None:
    options = parse_options()
    prepared = convert_document(options)
    print_report(options, prepared)


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print("ERROR: " + str(error), file=sys.stderr)
        sys.exit(1)
