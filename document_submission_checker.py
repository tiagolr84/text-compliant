"""Check document submissions for configurable formatting and anonymity rules.

Supported formats are DOCX, DOC, ODT, and RTF. LibreOffice is required to
convert formats other than DOCX.

Example:
    python document_submission_checker.py ./submissions --author "Jane Smith"
"""

from __future__ import annotations

import argparse
import csv
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any, Iterable, Optional
from zipfile import BadZipFile

from docx import Document
from docx.document import Document as DocumentType
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.ns import qn


SUPPORTED_EXTENSIONS = {".doc", ".docx", ".odt", ".rtf"}
DEFAULT_WORD_LIMIT = 3_000
DOUBLE_SPACING_LINE = 480

LITERARY_ENDINGS = {
    "after",
    "before",
    "end",
    "epilogue",
    "fin",
    "finis",
    "later",
    "now",
    "prologue",
    "the end",
    "then",
}

RELATIONSHIP_SIGNOFFS = {
    "dad",
    "father",
    "love",
    "mom",
    "mother",
    "mum",
    "yours",
}


def find_libreoffice() -> Optional[str]:
    """Return the first available LibreOffice command-line executable."""
    candidates = (
        "soffice",
        "libreoffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
    )
    for candidate in candidates:
        executable = shutil.which(candidate)
        if executable:
            return executable
        if Path(candidate).is_file():
            return candidate
    return None


def convert_to_docx(
    source: Path,
    output_directory: Path,
    libreoffice: str,
) -> Optional[Path]:
    """Convert a supported document to DOCX, returning ``None`` on failure."""
    try:
        process = subprocess.run(
            [
                libreoffice,
                "--headless",
                "--convert-to",
                "docx",
                "--outdir",
                str(output_directory),
                str(source),
            ],
            capture_output=True,
            check=False,
            text=True,
            timeout=60,
        )
    except (OSError, subprocess.SubprocessError):
        return None

    converted = output_directory / f"{source.stem}.docx"
    return converted if process.returncode == 0 and converted.is_file() else None


def is_separator(text: str) -> bool:
    """Return whether a paragraph consists only of decorative separators."""
    compact = re.sub(r"\s+", "", text)
    return bool(compact) and all(character in "*-#~_.…–—" for character in compact)


def looks_like_page_number(text: str) -> bool:
    """Return whether text resembles a standalone page number."""
    return bool(
        re.fullmatch(
            r"(?:page\s+\d+|\d+\s*\|\s*page|p\.\s*\d+|\d+)",
            text.strip(),
            flags=re.IGNORECASE,
        )
    )


def looks_like_signature(text: str) -> bool:
    """Conservatively identify a possible personal signature."""
    text = text.strip()
    if not text or is_separator(text) or looks_like_page_number(text):
        return False
    if any(character in text for character in "\"“”'!?"):
        return False
    if text.casefold() in LITERARY_ENDINGS or text.endswith((".", ",", ":", ";")):
        return False

    words = text.split()
    if not 1 <= len(words) <= 4:
        return False
    if len(words) == 1 and words[0].casefold() in RELATIONSHIP_SIGNOFFS:
        return False

    common_words = {
        "a", "an", "and", "are", "at", "be", "been", "big", "black", "blue",
        "by", "for", "in", "is", "new", "of", "old", "on", "or", "red",
        "small", "the", "was", "were", "white", "with",
    }
    if any(word.casefold() in common_words for word in words):
        return False
    return all(not word[0].isalpha() or word[0].isupper() for word in words)


def count_words(document: DocumentType, exclude_title: bool = True) -> int:
    """Count body words, optionally excluding the first non-empty paragraph."""
    paragraphs = [paragraph.text for paragraph in document.paragraphs if paragraph.text.strip()]
    if not paragraphs:
        return 0

    excluded = {0} if exclude_title else set()
    if len(paragraphs) > 1 and looks_like_signature(paragraphs[-1]):
        excluded.add(len(paragraphs) - 1)

    total = 0
    for index, text in enumerate(paragraphs):
        if index in excluded or is_separator(text):
            continue
        normalized = text.replace("–", " ").replace("—", " ")
        total += len(normalized.split())
    return total


def _spacing_from_properties(properties: Any) -> Optional[tuple[int, str]]:
    if properties is None:
        return None
    spacing = properties.find(qn("w:spacing"))
    if spacing is None:
        return None
    line = spacing.get(qn("w:line"))
    if line is None:
        return None
    try:
        return int(line), spacing.get(qn("w:lineRule"), "auto")
    except ValueError:
        return None


def _document_default_spacing(document: DocumentType) -> Optional[tuple[int, str]]:
    styles = document.part.styles
    if styles is None:
        return None
    defaults = styles._element.find(qn("w:docDefaults"))
    if defaults is None:
        return None
    paragraph_defaults = defaults.find(qn("w:pPrDefault"))
    if paragraph_defaults is None:
        return None
    return _spacing_from_properties(paragraph_defaults.find(qn("w:pPr")))


def _paragraph_spacing(paragraph: Any, default: Any) -> Any:
    spacing = _spacing_from_properties(paragraph._p.pPr)
    if spacing:
        return spacing

    style = paragraph.style
    while style is not None:
        spacing = _spacing_from_properties(style._element.pPr)
        if spacing:
            return spacing
        style = style.base_style
    return default


def is_double_spaced(document: DocumentType, exclude_title: bool = True) -> bool:
    """Return whether every checked body paragraph uses relative double spacing."""
    default = _document_default_spacing(document)
    spacings = set()
    title_skipped = not exclude_title

    for paragraph in document.paragraphs:
        if not paragraph.text.strip():
            continue
        if not title_skipped:
            title_skipped = True
            continue
        spacing = _paragraph_spacing(paragraph, default)
        if spacing:
            spacings.add(spacing)

    return spacings == {(DOUBLE_SPACING_LINE, "auto")}


def find_author_identity(
    document: DocumentType,
    author_name: str = "",
) -> tuple[bool, str]:
    """Search for a supplied author name and a possible trailing signature."""
    body = [paragraph.text.strip() for paragraph in document.paragraphs if paragraph.text.strip()]
    if not body:
        return False, ""

    header_and_footer = []
    for section in document.sections:
        header_and_footer.extend(
            paragraph.text.strip()
            for paragraph in section.header.paragraphs
            if paragraph.text.strip()
        )
        header_and_footer.extend(
            paragraph.text.strip()
            for paragraph in section.footer.paragraphs
            if paragraph.text.strip()
        )

    normalized_name = " ".join(author_name.split())
    if normalized_name:
        escaped_name = re.escape(normalized_name).replace(r"\ ", r"\s+")
        pattern = re.compile(rf"(?<!\w){escaped_name}(?!\w)", flags=re.IGNORECASE)
        if pattern.search(" ".join(body + header_and_footer)):
            return True, f"Author name found: {author_name}"

    if looks_like_signature(body[-1]):
        return True, f"Possible signature at end: {body[-1]!r}"
    return False, ""


def check_document(
    source: Path,
    *,
    author_name: str = "",
    word_limit: int = DEFAULT_WORD_LIMIT,
    exclude_title: bool = True,
    libreoffice: Optional[str] = None,
    temporary_directory: Optional[Path] = None,
) -> dict[str, Any]:
    """Check one document and return a report row."""
    source = Path(source)
    result: dict[str, Any] = {
        "file": source.name,
        "status": None,
        "word_count": None,
        "word_count_ok": None,
        "double_spacing": None,
        "author_found": None,
        "issues": [],
    }

    document_path = source
    if source.suffix.casefold() != ".docx":
        if not libreoffice or temporary_directory is None:
            result["status"] = "ERROR"
            result["issues"].append(
                f"LibreOffice is required to process {source.suffix.casefold()} files"
            )
            return result
        converted = convert_to_docx(source, temporary_directory, libreoffice)
        if converted is None:
            result["status"] = "ERROR"
            result["issues"].append(f"Could not convert {source.suffix} to DOCX")
            return result
        document_path = converted

    try:
        document = Document(document_path)
    except (BadZipFile, KeyError, OSError, PackageNotFoundError, ValueError) as error:
        result["status"] = "ERROR"
        result["issues"].append(f"Could not open document: {error}")
        return result

    word_count = count_words(document, exclude_title)
    result["word_count"] = word_count
    result["word_count_ok"] = word_count <= word_limit
    if not result["word_count_ok"]:
        result["issues"].append(f"Word count {word_count} exceeds {word_limit}")

    result["double_spacing"] = is_double_spaced(document, exclude_title)
    if not result["double_spacing"]:
        result["issues"].append("Body text is not consistently double-spaced")

    author_found, detail = find_author_identity(document, author_name)
    result["author_found"] = author_found
    if author_found:
        result["issues"].append(detail)

    result["status"] = "PASS" if not result["issues"] else "FAIL"
    return result


def write_csv(results: Iterable[dict[str, Any]], destination: Path) -> None:
    """Write check results to a CSV report."""
    fields = (
        "file",
        "status",
        "word_count",
        "word_count_ok",
        "double_spacing",
        "author_found",
        "issues",
    )
    with destination.open("w", newline="", encoding="utf-8") as stream:
        writer = csv.DictWriter(stream, fieldnames=fields)
        writer.writeheader()
        for result in results:
            row = dict(result)
            row["issues"] = "; ".join(result["issues"])
            writer.writerow(row)


def parse_arguments() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Check document submissions for length, spacing, and anonymity."
    )
    parser.add_argument("folder", type=Path, help="Directory containing submissions")
    parser.add_argument("--author", default="", help="Author name to search for")
    parser.add_argument(
        "--word-limit",
        type=int,
        default=DEFAULT_WORD_LIMIT,
        help=f"Maximum body word count (default: {DEFAULT_WORD_LIMIT})",
    )
    parser.add_argument(
        "--include-title",
        action="store_true",
        help="Include the first non-empty paragraph in the word count and spacing check",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("submission_report.csv"),
        help="CSV path, relative to the submissions directory by default",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_arguments()
    folder = args.folder.expanduser()
    if not folder.is_dir():
        print(f"ERROR: Directory not found: {folder}")
        return 2
    if args.word_limit < 1:
        print("ERROR: --word-limit must be greater than zero")
        return 2

    files = sorted(
        (
            path
            for path in folder.iterdir()
            if path.is_file() and path.suffix.casefold() in SUPPORTED_EXTENSIONS
        ),
        key=lambda path: path.name.casefold(),
    )
    if not files:
        supported = ", ".join(sorted(SUPPORTED_EXTENSIONS))
        print(f"No supported documents found ({supported}).")
        return 0

    needs_conversion = any(path.suffix.casefold() != ".docx" for path in files)
    libreoffice = find_libreoffice() if needs_conversion else None
    if needs_conversion and libreoffice is None:
        print("WARNING: LibreOffice was not found; non-DOCX files will report errors.")

    results = []
    with tempfile.TemporaryDirectory() as temporary:
        temporary_directory = Path(temporary)
        for source in files:
            result = check_document(
                source,
                author_name=args.author,
                word_limit=args.word_limit,
                exclude_title=not args.include_title,
                libreoffice=libreoffice,
                temporary_directory=temporary_directory,
            )
            results.append(result)
            marker = {"PASS": "✓", "FAIL": "✗", "ERROR": "!"}[result["status"]]
            print(f"{marker} {result['file']}")
            for issue in result["issues"]:
                print(f"  - {issue}")

    destination = args.output.expanduser()
    if not destination.is_absolute():
        destination = folder / destination
    try:
        write_csv(results, destination)
    except OSError as error:
        print(f"ERROR: Could not write report: {error}")
        return 2

    passed = sum(result["status"] == "PASS" for result in results)
    failed = sum(result["status"] == "FAIL" for result in results)
    errors = sum(result["status"] == "ERROR" for result in results)
    print(f"\nSummary: {passed} passed, {failed} failed, {errors} errors")
    print(f"Report: {destination}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
