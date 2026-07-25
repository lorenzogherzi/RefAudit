#!/usr/bin/env python3
"""Audit and optionally renumber numbered references in scientific DOCX files.

The input document is never saved or overwritten.  A corrected copy is only
created when the caller supplies --output.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import re
import sys
import tempfile
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterable, Sequence

from docx import Document
from docx.document import Document as DocumentObject
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from docx.text.paragraph import Paragraph
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table as ExcelTable
from openpyxl.worksheet.table import TableStyleInfo


REFERENCE_HEADINGS = {
    "references",
    "reference",
    "bibliography",
    "bibliografia",
    "referenze",
    "références",
}

REFERENCE_START_RE = re.compile(
    r"^\s*(?:\[(?P<bracket>\d+)\]|(?P<punct>\d+)[.)]|(?P<space>\d+)\s+)"
)
CITATION_CONTENT_PATTERN = (
    r"\s*\d+(?:\s*[-–]\s*\d+)?"
    r"(?:\s*,\s*\d+(?:\s*[-–]\s*\d+)?)*\s*"
)
CITATION_RE = re.compile(
    rf"(?:\[(?P<square_content>{CITATION_CONTENT_PATTERN})\]"
    rf"|\((?P<round_content>{CITATION_CONTENT_PATTERN})\))"
)
DOI_RE = re.compile(
    r"(?:https?://(?:dx\.)?doi\.org/|doi\s*:\s*)?(10\.\d{4,9}/[-._;()/:A-Z0-9]+)",
    re.IGNORECASE,
)


class RefAuditError(RuntimeError):
    """A user-facing validation or processing error."""


@dataclass
class CitationOccurrence:
    paragraph_index: int
    raw: str
    numbers: list[int]
    context: str
    delimiter: str
    descending_ranges: list[str] = field(default_factory=list)


@dataclass
class ReferenceEntry:
    number: int
    text: str
    paragraph_index: int
    first_paragraph: Paragraph = field(repr=False)
    block_elements: list[Any] = field(default_factory=list, repr=False)


@dataclass
class AuditContext:
    document: DocumentObject = field(repr=False)
    heading: Paragraph = field(repr=False)
    body_paragraphs: list[Paragraph] = field(repr=False)
    entries: list[ReferenceEntry] = field(repr=False)
    report: dict[str, Any]


def normalize_text(text: str) -> str:
    return re.sub(r"\s+", " ", text.replace("\u00a0", " ").strip()).casefold()


def paragraph_text(paragraph: Paragraph) -> str:
    """Return visible text nodes in order, including text inside hyperlinks."""
    return "".join(node.text or "" for node in paragraph._p.iter(qn("w:t")))


def file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def reference_number(match: re.Match[str]) -> int:
    return int(next(value for value in match.groupdict().values() if value is not None))


def parse_citation(content: str) -> tuple[list[int], list[str]]:
    numbers: list[int] = []
    descending: list[str] = []
    for item in content.split(","):
        item = item.strip().replace("–", "-")
        if "-" not in item:
            numbers.append(int(item))
            continue
        left, right = (int(part.strip()) for part in item.split("-", 1))
        if left <= right:
            numbers.extend(range(left, right + 1))
        else:
            numbers.extend((left, right))
            descending.append(item)
    return numbers, descending


def citation_match_parts(match: re.Match[str]) -> tuple[str, str, str]:
    """Return content and the original matching delimiters."""
    if match.group("square_content") is not None:
        return match.group("square_content"), "[", "]"
    return match.group("round_content"), "(", ")"


def plausible_citation_match(match: re.Match[str]) -> bool:
    """Avoid treating a parenthesized publication year as a citation."""
    content, opening, _closing = citation_match_parts(match)
    if opening == "[":
        return True
    numbers, _descending = parse_citation(content)
    return not (
        len(numbers) == 1
        and "," not in content
        and "-" not in content
        and "–" not in content
        and 1800 <= numbers[0] <= 2100
    )


def citation_matches(text: str) -> list[re.Match[str]]:
    return [match for match in CITATION_RE.finditer(text) if plausible_citation_match(match)]


def iter_paragraphs_before_heading(
    document: DocumentObject, heading: Paragraph
) -> Iterable[Paragraph]:
    """Yield all main-document paragraphs, including tables, before the heading."""
    for child in document.element.body.iterchildren():
        if child is heading._p:
            return
        for paragraph_element in child.iter(qn("w:p")):
            yield Paragraph(paragraph_element, document)


def find_reference_heading(document: DocumentObject) -> Paragraph:
    for paragraph in document.paragraphs:
        if normalize_text(paragraph_text(paragraph)) in REFERENCE_HEADINGS:
            return paragraph
    recognized = ", ".join(sorted(REFERENCE_HEADINGS))
    raise RefAuditError(
        f"Reference section not found. Recognized headings: {recognized}."
    )


def extract_reference_entries(
    document: DocumentObject, heading: Paragraph
) -> tuple[list[ReferenceEntry], list[str], list[Any]]:
    """Group each numbered reference with its following continuation blocks."""
    body = document.element.body
    after_heading = False
    prelude: list[Any] = []
    entries: list[ReferenceEntry] = []
    unnumbered: list[str] = []
    current: ReferenceEntry | None = None
    paragraph_index = 0

    for child in body.iterchildren():
        if child is heading._p:
            after_heading = True
            continue
        if not after_heading or child.tag == qn("w:sectPr"):
            continue

        if child.tag != qn("w:p"):
            if current is None:
                prelude.append(child)
            else:
                current.block_elements.append(child)
            unnumbered.append("<non-paragraph content>")
            continue

        paragraph = Paragraph(child, document)
        text = paragraph_text(paragraph).strip()
        match = REFERENCE_START_RE.match(text)
        if match:
            current = ReferenceEntry(
                number=reference_number(match),
                text=text,
                paragraph_index=paragraph_index,
                first_paragraph=paragraph,
                block_elements=[child],
            )
            entries.append(current)
        else:
            if current is None:
                prelude.append(child)
            else:
                current.block_elements.append(child)
            if text:
                unnumbered.append(text)
        paragraph_index += 1

    if not entries:
        raise RefAuditError("No numbered bibliography entries were found.")

    # Include continuation paragraphs in duplicate-text checks and reporting.
    for entry in entries:
        texts: list[str] = []
        for element in entry.block_elements:
            if element.tag == qn("w:p"):
                value = paragraph_text(Paragraph(element, document)).strip()
                if value:
                    texts.append(value)
        entry.text = " ".join(texts)
    return entries, unnumbered, prelude


def stripped_reference_text(text: str) -> str:
    return REFERENCE_START_RE.sub("", text, count=1).strip()


def exact_reference_key(text: str) -> str:
    """Return bibliography content suitable for conservative exact matching.

    Only the leading reference number and whitespace differences are ignored.
    Case, punctuation, accents, DOI text, and every other character remain
    significant so that automatic merging cannot silently join near-matches.
    """
    value = stripped_reference_text(text).replace("\u00a0", " ")
    return re.sub(r"\s+", " ", value).strip()


def audit_document(input_path: Path) -> AuditContext:
    document = Document(str(input_path))
    heading = find_reference_heading(document)
    body_paragraphs = list(iter_paragraphs_before_heading(document, heading))
    entries, unnumbered, _prelude = extract_reference_entries(document, heading)

    occurrences: list[CitationOccurrence] = []
    first_seen: list[int] = []
    seen: set[int] = set()
    citation_frequency: Counter[int] = Counter()
    within_group_duplicates: list[dict[str, Any]] = []

    for paragraph_index, paragraph in enumerate(body_paragraphs):
        text = paragraph_text(paragraph)
        for match in citation_matches(text):
            content, opening, closing = citation_match_parts(match)
            numbers, descending = parse_citation(content)
            occurrence = CitationOccurrence(
                paragraph_index=paragraph_index,
                raw=match.group(0),
                numbers=numbers,
                context=text[:300],
                delimiter=opening + closing,
                descending_ranges=descending,
            )
            occurrences.append(occurrence)
            citation_frequency.update(numbers)
            duplicates = sorted(
                number for number, count in Counter(numbers).items() if count > 1
            )
            if duplicates:
                within_group_duplicates.append(
                    {
                        "paragraph_index": paragraph_index,
                        "citation": match.group(0),
                        "numbers": duplicates,
                    }
                )
            for number in numbers:
                if number not in seen:
                    seen.add(number)
                    first_seen.append(number)

    listed_numbers = [entry.number for entry in entries]
    listed_counter = Counter(listed_numbers)
    duplicate_numbers = sorted(
        number for number, count in listed_counter.items() if count > 1
    )
    listed_set = set(listed_numbers)
    cited_set = set(first_seen)

    expected_bibliography = (
        list(range(1, max(listed_numbers) + 1)) if listed_numbers else []
    )
    missing_bibliography_numbers = sorted(set(expected_bibliography) - listed_set)
    bibliography_out_of_order = listed_numbers != sorted(listed_numbers)
    first_appearance_errors = [
        {
            "appearance_position": position,
            "found": number,
            "expected": position,
        }
        for position, number in enumerate(first_seen, start=1)
        if number != position
    ]

    text_groups: dict[str, list[int]] = {}
    entry_by_number: dict[int, ReferenceEntry] = {}
    doi_groups: dict[str, list[int]] = {}
    for entry in entries:
        entry_by_number.setdefault(entry.number, entry)
        key = exact_reference_key(entry.text)
        if key:
            text_groups.setdefault(key, []).append(entry.number)
        for doi in DOI_RE.findall(entry.text):
            doi_groups.setdefault(doi.casefold().rstrip(".,;)"), []).append(entry.number)

    first_position = {
        number: position for position, number in enumerate(first_seen, start=1)
    }
    exact_groups = [
        list(dict.fromkeys(numbers))
        for numbers in text_groups.values()
        if len(set(numbers)) > 1
    ]
    alias_to_canonical: dict[int, int] = {
        number: number for number in dict.fromkeys(listed_numbers)
    }
    duplicate_entries: list[dict[str, Any]] = []
    for numbers in exact_groups:
        distinct_numbers = numbers
        cited_numbers = [
            number for number in distinct_numbers if number in first_position
        ]
        kept_number = (
            min(cited_numbers, key=first_position.__getitem__)
            if cited_numbers
            else distinct_numbers[0]
        )
        for number in distinct_numbers:
            alias_to_canonical[number] = kept_number
        duplicate_entries.append(
            {
                "reference_numbers": distinct_numbers,
                "kept_number": kept_number,
                "removed_numbers": [
                    number for number in distinct_numbers if number != kept_number
                ],
                "match_type": "exact_text_after_number",
                "reference_text": stripped_reference_text(
                    entry_by_number[kept_number].text
                ),
            }
        )
    duplicate_dois = [
        {"doi": doi, "reference_numbers": numbers}
        for doi, numbers in doi_groups.items()
        if len(numbers) > 1
    ]
    descending_ranges = [
        {
            "paragraph_index": occurrence.paragraph_index,
            "citation": occurrence.raw,
            "ranges": occurrence.descending_ranges,
        }
        for occurrence in occurrences
        if occurrence.descending_ranges
    ]
    repeated_citations = [
        {"reference_number": number, "occurrences": count}
        for number, count in sorted(citation_frequency.items())
        if count > 1
    ]
    recognized_references = [
        {
            "bibliography_position": position,
            "reference_number": entry.number,
            "citation_count": citation_frequency[entry.number],
            "first_appearance_position": first_position.get(entry.number),
            "status": "cited" if entry.number in cited_set else "not cited",
            "reference_text": entry.text,
        }
        for position, entry in enumerate(entries, start=1)
    ]
    canonical_groups: dict[int, list[int]] = {}
    for number in dict.fromkeys(listed_numbers):
        canonical_groups.setdefault(alias_to_canonical[number], []).append(number)
    unique_references = []
    for canonical, equivalent_numbers in canonical_groups.items():
        cited_aliases = [
            number for number in equivalent_numbers if number in first_position
        ]
        unique_references.append(
            {
                "reference_number": canonical,
                "equivalent_numbers": equivalent_numbers,
                "bibliography_entry_count": sum(
                    listed_counter[number] for number in equivalent_numbers
                ),
                "citation_count": sum(
                    citation_frequency[number] for number in equivalent_numbers
                ),
                "first_appearance_position": (
                    min(first_position[number] for number in cited_aliases)
                    if cited_aliases
                    else None
                ),
                "status": "cited" if cited_aliases else "not cited",
                "reference_text": entry_by_number[canonical].text,
            }
        )
    appearance_rows = [
        {
            "appearance_position": position,
            "reference_number": number,
            "expected_number": position,
            "sequence_ok": number == position,
            "citation_count": citation_frequency[number],
            "present_in_bibliography": number in listed_set,
        }
        for position, number in enumerate(first_seen, start=1)
    ]
    frequency_rows = [
        {
            "reference_number": number,
            "citation_count": citation_frequency[number],
            "present_in_text": number in cited_set,
            "present_in_bibliography": number in listed_set,
            "first_appearance_position": first_position.get(number),
            "reference_text": next(
                (entry.text for entry in entries if entry.number == number), ""
            ),
        }
        for number in sorted(cited_set | listed_set)
    ]
    unique_listed_order = list(dict.fromkeys(listed_numbers))
    canonical_first_order = list(
        dict.fromkeys(
            alias_to_canonical[number]
            for number in first_seen
            if number in alias_to_canonical
        )
    )
    canonical_old_order = list(canonical_first_order)
    for number in unique_listed_order:
        canonical = alias_to_canonical[number]
        if canonical not in canonical_old_order:
            canonical_old_order.append(canonical)
    canonical_new_map = {
        old_number: new_number
        for new_number, old_number in enumerate(canonical_old_order, start=1)
    }
    proposed_map = {
        old_number: canonical_new_map[alias_to_canonical[old_number]]
        for old_number in unique_listed_order
    }
    correction_blockers: list[str] = []
    if duplicate_numbers:
        correction_blockers.append(
            f"duplicate bibliography numbers: {duplicate_numbers}"
        )
    if cited_set - listed_set:
        correction_blockers.append(
            "cited references missing from bibliography: "
            f"{sorted(cited_set - listed_set)}"
        )
    if descending_ranges:
        correction_blockers.append("descending citation ranges")
    report_old_order = list(dict.fromkeys(first_seen + unique_listed_order))
    renumber_rows = [
        {
            "old_number": old_number,
            "new_number": proposed_map[old_number],
            "kept_number": alias_to_canonical[old_number],
            "change": (
                "merge"
                if old_number != alias_to_canonical[old_number]
                else "unchanged"
                if old_number == proposed_map[old_number]
                else "renumber"
            ),
            "citation_count": citation_frequency[old_number],
            "first_appearance_position": first_position.get(old_number),
            "status": (
                f"exact duplicate; merge into {alias_to_canonical[old_number]}"
                if old_number != alias_to_canonical[old_number]
                else "cited"
                if old_number in cited_set
                else "uncited; moved to end"
            ),
            "reference_text": entry_by_number[old_number].text,
        }
        for old_number in report_old_order
        if old_number in proposed_map
    ]

    issue_flags = {
        "sequence_errors": bool(first_appearance_errors),
        "duplicate_numbers_in_bibliography": bool(duplicate_numbers),
        "missing_numbers_in_bibliography": bool(missing_bibliography_numbers),
        "bibliography_out_of_order": bibliography_out_of_order,
        "cited_but_missing": bool(cited_set - listed_set),
        "listed_but_not_cited": bool(listed_set - cited_set),
        "duplicate_citations_within_group": bool(within_group_duplicates),
        "descending_citation_ranges": bool(descending_ranges),
        "duplicate_bibliography_entries": bool(duplicate_entries),
        "duplicate_dois": bool(duplicate_dois),
    }

    report: dict[str, Any] = {
        "input": str(input_path),
        "reference_heading": paragraph_text(heading).strip(),
        "summary": {
            "citation_groups": len(occurrences),
            "square_bracket_groups": sum(
                occurrence.delimiter == "[]" for occurrence in occurrences
            ),
            "round_bracket_groups": sum(
                occurrence.delimiter == "()" for occurrence in occurrences
            ),
            "unique_cited_references": len(cited_set),
            "bibliography_entries": len(entries),
            "unique_bibliography_numbers": len(listed_set),
            "unique_bibliography_references": len(canonical_groups),
            "has_issues": any(issue_flags.values()),
            "issue_flags": issue_flags,
        },
        "sequence": {
            "first_appearance_order": first_seen,
            "errors": first_appearance_errors,
            "rows": appearance_rows,
        },
        "citations": {
            "repeated": repeated_citations,
            "frequency": frequency_rows,
            "duplicates_within_group": within_group_duplicates,
            "descending_ranges": descending_ranges,
            "occurrences": [
                {
                    "paragraph_index": item.paragraph_index,
                    "citation": item.raw,
                    "numbers": item.numbers,
                    "expanded_citation": (
                        item.raw[0]
                        + ",".join(str(number) for number in item.numbers)
                        + item.raw[-1]
                    ),
                    "delimiter": item.delimiter,
                    "context": item.context,
                }
                for item in occurrences
            ],
        },
        "bibliography": {
            "numbers_in_document_order": listed_numbers,
            "duplicate_numbers": duplicate_numbers,
            "missing_numbers": missing_bibliography_numbers,
            "out_of_order": bibliography_out_of_order,
            "cited_but_missing": sorted(cited_set - listed_set),
            "listed_but_not_cited": sorted(listed_set - cited_set),
            "duplicate_entries": duplicate_entries,
            "duplicate_dois": duplicate_dois,
            "unnumbered_content": unnumbered,
            "entries": [
                {"number": entry.number, "text": entry.text} for entry in entries
            ],
            "recognized_references": recognized_references,
            "unique_references": unique_references,
        },
        "renumbering": {
            "available": not correction_blockers,
            "blockers": correction_blockers,
            "proposed_order": canonical_old_order,
            "kept_old_order": canonical_old_order,
            "proposed_map": {
                str(old_number): new_number
                for old_number, new_number in proposed_map.items()
            },
            "rows": renumber_rows,
        },
    }
    return AuditContext(document, heading, body_paragraphs, entries, report)


def _set_text_node(node: Any, value: str) -> None:
    node.text = value
    xml_space = "{http://www.w3.org/XML/1998/namespace}space"
    if value.startswith(" ") or value.endswith(" "):
        node.set(xml_space, "preserve")
    else:
        node.attrib.pop(xml_space, None)


def replace_text_span(paragraph: Paragraph, start: int, end: int, value: str) -> None:
    """Replace a character span while retaining all unaffected Word runs."""
    nodes = [node for node in paragraph._p.iter(qn("w:t")) if node.text]
    positions: list[tuple[Any, int, int]] = []
    cursor = 0
    for node in nodes:
        node_end = cursor + len(node.text)
        positions.append((node, cursor, node_end))
        cursor = node_end

    affected = [item for item in positions if item[2] > start and item[1] < end]
    if not affected:
        raise RefAuditError("Could not map a citation back to its Word text runs.")

    first_node, first_start, _ = affected[0]
    last_node, last_start, _ = affected[-1]
    prefix = (first_node.text or "")[: max(0, start - first_start)]
    suffix = (last_node.text or "")[max(0, end - last_start) :]

    if first_node is last_node:
        _set_text_node(first_node, prefix + value + suffix)
        return

    _set_text_node(first_node, prefix + value)
    for node, _, _ in affected[1:-1]:
        _set_text_node(node, "")
    _set_text_node(last_node, suffix)


def replace_citations(paragraph: Paragraph, renumber_map: dict[int, int]) -> int:
    text = paragraph_text(paragraph)
    matches = citation_matches(text)
    for match in reversed(matches):
        content, opening, closing = citation_match_parts(match)
        numbers, descending = parse_citation(content)
        if descending:
            raise RefAuditError(
                f"Cannot safely correct descending range {match.group(0)!r}."
            )
        missing = sorted(set(numbers) - renumber_map.keys())
        if missing:
            raise RefAuditError(
                f"Citation {match.group(0)!r} contains unmapped references: {missing}."
            )
        new_numbers = sorted({renumber_map[number] for number in numbers})
        replacement = (
            opening + ",".join(str(number) for number in new_numbers) + closing
        )
        replace_text_span(paragraph, match.start(), match.end(), replacement)
    return len(matches)


def replace_reference_number(entry: ReferenceEntry, new_number: int) -> None:
    text = paragraph_text(entry.first_paragraph)
    match = REFERENCE_START_RE.match(text)
    if not match:
        raise RefAuditError(f"Reference {entry.number} no longer has a number prefix.")
    replace_text_span(entry.first_paragraph, match.start(), match.end(), f"{new_number}. ")


def corrected_copy(context: AuditContext, output_path: Path, force: bool) -> dict[str, Any]:
    report = context.report
    duplicate_numbers = report["bibliography"]["duplicate_numbers"]
    cited_missing = report["bibliography"]["cited_but_missing"]
    descending = report["citations"]["descending_ranges"]
    if duplicate_numbers:
        raise RefAuditError(
            f"Correction is ambiguous: duplicate bibliography numbers {duplicate_numbers}."
        )
    if cited_missing:
        raise RefAuditError(
            f"Correction is impossible: cited references missing from bibliography {cited_missing}."
        )
    if descending:
        raise RefAuditError("Correction is unsafe while descending citation ranges exist.")
    if output_path.exists() and not force:
        raise RefAuditError(
            f"Output already exists: {output_path}. Use --force to replace that copy."
        )

    entry_by_number = {entry.number: entry for entry in context.entries}
    renumber_map = {
        int(old_number): new_number
        for old_number, new_number in report["renumbering"]["proposed_map"].items()
    }
    final_old_order: list[int] = report["renumbering"]["kept_old_order"]

    changed_citation_groups = 0
    for paragraph in context.body_paragraphs:
        changed_citation_groups += replace_citations(paragraph, renumber_map)

    for old_number in final_old_order:
        replace_reference_number(entry_by_number[old_number], renumber_map[old_number])

    body = context.document.element.body
    section_properties = body.sectPr
    for entry in context.entries:
        for element in entry.block_elements:
            body.remove(element)
    for old_number in final_old_order:
        entry = entry_by_number[old_number]
        for element in entry.block_elements:
            if section_properties is None:
                body.append(element)
            else:
                section_properties.addprevious(element)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary_name = tempfile.mkstemp(
        prefix=f".{output_path.stem}.", suffix=".docx", dir=str(output_path.parent)
    )
    os.close(fd)
    temporary_path = Path(temporary_name)
    try:
        context.document.save(str(temporary_path))
        os.replace(temporary_path, output_path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()

    verification = audit_document(output_path).report
    expected_order = list(
        range(1, len(verification["sequence"]["first_appearance_order"]) + 1)
    )
    if (
        verification["sequence"]["first_appearance_order"] != expected_order
        or verification["bibliography"]["duplicate_numbers"]
        or verification["bibliography"]["missing_numbers"]
        or verification["bibliography"]["cited_but_missing"]
        or verification["bibliography"]["duplicate_entries"]
    ):
        output_path.unlink()
        raise RefAuditError(
            "Corrected-copy verification failed; the incomplete output was removed."
        )

    return {
        "output": str(output_path),
        "renumber_map": {
            str(old): new for old, new in sorted(renumber_map.items(), key=lambda x: x[1])
        },
        "citation_groups_processed": changed_citation_groups,
        "merged_duplicates": report["bibliography"]["duplicate_entries"],
        "verified": True,
    }


def render_console_report(report: dict[str, Any]) -> str:
    summary = report["summary"]
    bibliography = report["bibliography"]
    sequence = report["sequence"]
    citations = report["citations"]
    lines = [
        "Reference audit",
        f"  Citation groups: {summary['citation_groups']}",
        f"  Unique cited references: {summary['unique_cited_references']}",
        f"  Bibliography entries: {summary['bibliography_entries']}",
        f"  Issues found: {'yes' if summary['has_issues'] else 'no'}",
        "",
        "Findings",
        f"  First-appearance order: {sequence['first_appearance_order']}",
        f"  Sequence errors: {len(sequence['errors'])}",
        f"  Square-bracket citation groups: {summary['square_bracket_groups']}",
        f"  Round-bracket citation groups: {summary['round_bracket_groups']}",
        f"  Repeated citations: {len(citations['repeated'])}",
        f"  Duplicate numbers in bibliography: {bibliography['duplicate_numbers']}",
        f"  Missing bibliography numbers: {bibliography['missing_numbers']}",
        f"  Cited but missing: {bibliography['cited_but_missing']}",
        f"  Listed but not cited: {bibliography['listed_but_not_cited']}",
        f"  Duplicate bibliography entries: {len(bibliography['duplicate_entries'])}",
        f"  Duplicate DOI values: {len(bibliography['duplicate_dois'])}",
    ]
    return "\n".join(lines)


EXCEL_NAVY = "17365D"
EXCEL_BLUE = "2E75B6"
EXCEL_LIGHT_BLUE = "D9EAF7"
EXCEL_RED = "FCE4D6"
EXCEL_YELLOW = "FFF2CC"
EXCEL_TEXT = "1F2937"


def _excel_rows(
    rows: list[dict[str, Any]], fields: list[tuple[str, str]]
) -> list[list[Any]]:
    output: list[list[Any]] = []
    for row in rows:
        values: list[Any] = []
        for key, _label in fields:
            value = row.get(key)
            if isinstance(value, list):
                value = ", ".join(str(item) for item in value)
            values.append(value)
        output.append(values)
    return output


def _build_excel_sheet(
    workbook: Workbook,
    name: str,
    title: str,
    fields: list[tuple[str, str]],
    rows: list[dict[str, Any]],
    widths: list[float],
    table_name: str,
) -> None:
    sheet = workbook.create_sheet(name)
    sheet.sheet_view.showGridLines = False
    sheet["A1"] = title
    sheet["A1"].font = Font(name="Aptos Display", size=18, bold=True, color="FFFFFF")
    sheet["A1"].fill = PatternFill("solid", fgColor=EXCEL_NAVY)
    sheet["A1"].alignment = Alignment(vertical="center")
    sheet.row_dimensions[1].height = 28
    for column in range(1, len(fields) + 1):
        cell = sheet.cell(1, column)
        cell.fill = PatternFill("solid", fgColor=EXCEL_NAVY)

    header_row = 3
    for column, (_key, label) in enumerate(fields, start=1):
        cell = sheet.cell(header_row, column, label)
        cell.font = Font(name="Aptos", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=EXCEL_BLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    sheet.row_dimensions[header_row].height = 28

    data_rows = _excel_rows(rows, fields)
    if not data_rows:
        data_rows = [["No findings"] + [None] * (len(fields) - 1)]
    for row_index, values in enumerate(data_rows, start=header_row + 1):
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(row_index, column, value)
            cell.font = Font(name="Aptos", size=9, color=EXCEL_TEXT)
            field_key = fields[column - 1][0]
            left_aligned = field_key in {
                "metric",
                "category",
                "action",
                "status",
                "change",
                "reference_text",
                "context",
            }
            cell.alignment = Alignment(
                horizontal="left" if left_aligned else "center",
                vertical="top",
                wrap_text=column == len(fields) or isinstance(value, str),
            )
            cell.fill = PatternFill(
                "solid",
                fgColor="FFFFFF" if row_index % 2 == 0 else "F8FAFC",
            )
        estimated_lines = max(
            1,
            *[
                math.ceil(len(str(value or "")) / max(8, widths[index] * 1.5))
                for index, value in enumerate(values)
            ],
        )
        sheet.row_dimensions[row_index].height = min(
            90, max(22, 15 * estimated_lines)
        )

    end_row = header_row + len(data_rows)
    end_col_letter = sheet.cell(1, len(fields)).column_letter
    table = ExcelTable(
        displayName=table_name,
        ref=f"A{header_row}:{end_col_letter}{end_row}",
    )
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    sheet.add_table(table)
    sheet.freeze_panes = f"A{header_row + 1}"
    sheet.auto_filter.ref = f"A{header_row}:{end_col_letter}{end_row}"
    sheet.print_title_rows = f"1:{header_row}"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.page_margins.left = 0.3
    sheet.page_margins.right = 0.3
    sheet.page_margins.top = 0.5
    sheet.page_margins.bottom = 0.5

    thin = Side(style="thin", color="D7DEE8")
    for row in sheet.iter_rows(
        min_row=header_row, max_row=end_row, min_col=1, max_col=len(fields)
    ):
        for cell in row:
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[sheet.cell(1, index).column_letter].width = width


def write_excel_report(report: dict[str, Any], path: Path) -> None:
    workbook = Workbook()
    workbook.remove(workbook.active)
    summary = report["summary"]
    bibliography = report["bibliography"]
    renumbering = report["renumbering"]

    summary_rows = [
        {"metric": "Citation groups", "value": summary["citation_groups"]},
        {"metric": "Square-bracket groups", "value": summary["square_bracket_groups"]},
        {"metric": "Round-bracket groups", "value": summary["round_bracket_groups"]},
        {
            "metric": "Unique cited references",
            "value": summary["unique_cited_references"],
        },
        {"metric": "Bibliography entries", "value": summary["bibliography_entries"]},
        {
            "metric": "Unique bibliography numbers",
            "value": summary["unique_bibliography_numbers"],
        },
        {
            "metric": "Unique bibliography references",
            "value": summary["unique_bibliography_references"],
        },
        {
            "metric": "Exact duplicate entries",
            "value": len(bibliography["duplicate_entries"]),
        },
        {
            "metric": "Cited but missing from bibliography",
            "value": len(bibliography["cited_but_missing"]),
        },
        {
            "metric": "Listed but not cited",
            "value": len(bibliography["listed_but_not_cited"]),
        },
        {
            "metric": "Renumbering available",
            "value": "Yes" if renumbering["available"] else "No",
        },
        {
            "metric": "Renumbering blockers",
            "value": "; ".join(renumbering["blockers"]) or "None",
        },
    ]
    _build_excel_sheet(
        workbook,
        "Summary",
        "Reference Audit — Summary",
        [("metric", "Metric"), ("value", "Value")],
        summary_rows,
        [38, 60],
        "SummaryTable",
    )
    _build_excel_sheet(
        workbook,
        "Recognized References",
        "Recognized Bibliography Entries",
        [
            ("bibliography_position", "Bibliography position"),
            ("reference_number", "Reference no."),
            ("citation_count", "Citations"),
            ("first_appearance_position", "First appearance"),
            ("status", "Status"),
            ("reference_text", "Reference text"),
        ],
        bibliography["recognized_references"],
        [16, 13, 11, 14, 14, 70],
        "RecognizedReferencesTable",
    )
    _build_excel_sheet(
        workbook,
        "Unique References",
        "Unique References in Bibliography",
        [
            ("reference_number", "Reference no."),
            ("equivalent_numbers", "Equivalent nos."),
            ("bibliography_entry_count", "Bibliography entries"),
            ("citation_count", "Citations"),
            ("first_appearance_position", "First appearance"),
            ("status", "Status"),
            ("reference_text", "Reference text"),
        ],
        bibliography["unique_references"],
        [13, 16, 16, 11, 14, 14, 70],
        "UniqueReferencesTable",
    )
    missing_rows = [
        {
            "category": "Cited but missing from bibliography",
            "reference_number": number,
            "action": "Add the bibliography entry or remove/correct the citation.",
        }
        for number in bibliography["cited_but_missing"]
    ] + [
        {
            "category": "Listed but not cited in text",
            "reference_number": number,
            "action": "Add a citation or remove the unused bibliography entry.",
        }
        for number in bibliography["listed_but_not_cited"]
    ] + [
        {
            "category": "Missing inside bibliography numbering",
            "reference_number": number,
            "action": "Review numbering continuity.",
        }
        for number in bibliography["missing_numbers"]
    ]
    _build_excel_sheet(
        workbook,
        "Missing",
        "Missing or Unmatched References",
        [
            ("category", "Category"),
            ("reference_number", "Reference no."),
            ("action", "Recommended action"),
        ],
        missing_rows,
        [38, 14, 65],
        "MissingReferencesTable",
    )
    _build_excel_sheet(
        workbook,
        "Appearance Order",
        "Order of First Appearance",
        [
            ("appearance_position", "Appearance position"),
            ("reference_number", "Reference no."),
            ("expected_number", "Expected no."),
            ("sequence_ok", "Sequence OK"),
            ("citation_count", "Citations"),
            ("present_in_bibliography", "In bibliography"),
        ],
        report["sequence"]["rows"],
        [17, 13, 13, 13, 11, 16],
        "AppearanceOrderTable",
    )
    _build_excel_sheet(
        workbook,
        "Frequency",
        "Citation Frequency",
        [
            ("reference_number", "Reference no."),
            ("citation_count", "Citations"),
            ("present_in_text", "In text"),
            ("present_in_bibliography", "In bibliography"),
            ("first_appearance_position", "First appearance"),
            ("reference_text", "Reference text"),
        ],
        report["citations"]["frequency"],
        [13, 11, 11, 16, 14, 70],
        "CitationFrequencyTable",
    )
    _build_excel_sheet(
        workbook,
        "Renumbering",
        "Proposed Renumbering Report",
        [
            ("old_number", "Old no."),
            ("new_number", "New no."),
            ("kept_number", "Kept old no."),
            ("change", "Change"),
            ("citation_count", "Citations"),
            ("first_appearance_position", "First appearance"),
            ("status", "Status"),
            ("reference_text", "Reference text"),
        ],
        renumbering["rows"],
        [10, 10, 12, 13, 11, 14, 28, 65],
        "RenumberingTable",
    )
    _build_excel_sheet(
        workbook,
        "Citation Occurrences",
        "Citation Groups and Expanded Values",
        [
            ("paragraph_index", "Paragraph"),
            ("citation", "Original citation"),
            ("expanded_citation", "Expanded citation"),
            ("delimiter", "Style"),
            ("context", "Context"),
        ],
        report["citations"]["occurrences"],
        [12, 18, 22, 10, 90],
        "CitationOccurrencesTable",
    )

    for row in range(4, workbook["Summary"].max_row + 1):
        metric = workbook["Summary"].cell(row, 1).value
        value = workbook["Summary"].cell(row, 2).value
        if (
            metric in {
                "Cited but missing from bibliography",
                "Listed but not cited",
            }
            and isinstance(value, int)
            and value > 0
        ) or (metric == "Renumbering blockers" and value != "None"):
            for cell in workbook["Summary"][row]:
                cell.fill = PatternFill("solid", fgColor=EXCEL_RED)

    for sheet_name, status_column in (
        ("Recognized References", 5),
        ("Unique References", 5),
    ):
        sheet = workbook[sheet_name]
        for row in range(4, sheet.max_row + 1):
            if sheet.cell(row, status_column).value == "not cited":
                for cell in sheet[row]:
                    cell.fill = PatternFill("solid", fgColor=EXCEL_YELLOW)

    missing_sheet = workbook["Missing"]
    for row in range(4, missing_sheet.max_row + 1):
        if missing_sheet.cell(row, 1).value != "No findings":
            for cell in missing_sheet[row]:
                cell.fill = PatternFill("solid", fgColor=EXCEL_RED)

    appearance_sheet = workbook["Appearance Order"]
    for row in range(4, appearance_sheet.max_row + 1):
        if appearance_sheet.cell(row, 4).value is False:
            for cell in appearance_sheet[row]:
                cell.fill = PatternFill("solid", fgColor=EXCEL_RED)

    frequency_sheet = workbook["Frequency"]
    for row in range(4, frequency_sheet.max_row + 1):
        if (
            frequency_sheet.cell(row, 3).value is False
            or frequency_sheet.cell(row, 4).value is False
        ):
            for cell in frequency_sheet[row]:
                cell.fill = PatternFill("solid", fgColor=EXCEL_YELLOW)

    renumber_sheet = workbook["Renumbering"]
    for row in range(4, renumber_sheet.max_row + 1):
        if renumber_sheet.cell(row, 3).value == "renumber":
            for cell in renumber_sheet[row]:
                cell.fill = PatternFill("solid", fgColor=EXCEL_LIGHT_BLUE)

    path.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary_name = tempfile.mkstemp(
        prefix=f".{path.stem}.", suffix=".xlsx", dir=str(path.parent)
    )
    os.close(fd)
    temporary_path = Path(temporary_name)
    try:
        workbook.save(temporary_path)
        os.replace(temporary_path, path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()


DOCX_NAVY = RGBColor(23, 54, 93)
DOCX_BLUE = RGBColor(46, 116, 181)
DOCX_DARK_BLUE = RGBColor(31, 77, 120)
DOCX_MUTED = RGBColor(89, 99, 110)


def _set_run_font(
    run: Any,
    *,
    size: float,
    color: RGBColor = RGBColor(0, 0, 0),
    bold: bool = False,
    italic: bool = False,
) -> None:
    run.font.name = "Calibri"
    run._element.get_or_add_rPr()
    run._element.rPr.rFonts.set(qn("w:ascii"), "Calibri")
    run._element.rPr.rFonts.set(qn("w:hAnsi"), "Calibri")
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.bold = bold
    run.italic = italic


def _set_cell_shading(cell: Any, fill: str) -> None:
    properties = cell._tc.get_or_add_tcPr()
    shading = properties.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        properties.append(shading)
    shading.set(qn("w:fill"), fill)


def _set_repeat_table_header(row: Any) -> None:
    properties = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    properties.append(header)


def _set_table_geometry(table: Any, widths_inches: list[float]) -> None:
    total_dxa = sum(round(width * 1440) for width in widths_inches)
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False
    properties = table._tbl.tblPr
    table_width = properties.find(qn("w:tblW"))
    if table_width is None:
        table_width = OxmlElement("w:tblW")
        properties.append(table_width)
    table_width.set(qn("w:type"), "dxa")
    table_width.set(qn("w:w"), str(total_dxa))
    indent = properties.find(qn("w:tblInd"))
    if indent is None:
        indent = OxmlElement("w:tblInd")
        properties.append(indent)
    indent.set(qn("w:type"), "dxa")
    indent.set(qn("w:w"), "120")

    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths_inches:
        grid_column = OxmlElement("w:gridCol")
        grid_column.set(qn("w:w"), str(round(width * 1440)))
        grid.append(grid_column)

    for row in table.rows:
        for cell, width in zip(row.cells, widths_inches):
            cell.width = Inches(width)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            cell_properties = cell._tc.get_or_add_tcPr()
            cell_width = cell_properties.find(qn("w:tcW"))
            if cell_width is None:
                cell_width = OxmlElement("w:tcW")
                cell_properties.append(cell_width)
            cell_width.set(qn("w:type"), "dxa")
            cell_width.set(qn("w:w"), str(round(width * 1440)))
            margins = cell_properties.find(qn("w:tcMar"))
            if margins is None:
                margins = OxmlElement("w:tcMar")
                cell_properties.append(margins)
            for side, value in (
                ("top", 80),
                ("bottom", 80),
                ("start", 120),
                ("end", 120),
            ):
                element = margins.find(qn(f"w:{side}"))
                if element is None:
                    element = OxmlElement(f"w:{side}")
                    margins.append(element)
                element.set(qn("w:w"), str(value))
                element.set(qn("w:type"), "dxa")


def _add_word_table(
    document: DocumentObject,
    headers: list[str],
    rows: list[list[Any]],
    widths: list[float],
) -> None:
    table = document.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    _set_repeat_table_header(table.rows[0])
    for column, header in enumerate(headers):
        cell = table.rows[0].cells[column]
        _set_cell_shading(cell, "E8EEF5")
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_after = Pt(0)
        _set_run_font(paragraph.add_run(header), size=8.5, color=DOCX_NAVY, bold=True)

    display_rows = rows or [["No findings"] + [""] * (len(headers) - 1)]
    for row_index, values in enumerate(display_rows, start=1):
        cells = table.add_row().cells
        for column, value in enumerate(values):
            cell = cells[column]
            if row_index % 2 == 0:
                _set_cell_shading(cell, "F7F9FC")
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing = 1.0
            if column < len(headers) - 1 and not isinstance(value, str):
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _set_run_font(paragraph.add_run("" if value is None else str(value)), size=8.5)
    _set_table_geometry(table, widths)
    document.add_paragraph().paragraph_format.space_after = Pt(0)


def _configure_word_report(document: DocumentObject) -> None:
    section = document.sections[0]
    # Define identical odd/even furniture explicitly for consistent rendering.
    document.settings.odd_and_even_pages_header_footer = True
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    normal = document.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.25
    for name, size, color, before, after in (
        ("Heading 1", 16, DOCX_BLUE, 18, 10),
        ("Heading 2", 13, DOCX_BLUE, 14, 7),
        ("Heading 3", 12, DOCX_DARK_BLUE, 10, 5),
    ):
        style = document.styles[name]
        style.font.name = "Calibri"
        style.font.size = Pt(size)
        style.font.color.rgb = color
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)

    # Named override: omit running headers so dense report pages keep a
    # consistent top edge across Word and LibreOffice renderers.
    for header_part in (section.header, section.even_page_header):
        header = header_part.paragraphs[0]
        header.text = ""
        header.paragraph_format.space_after = Pt(0)

    for footer_part in (section.footer, section.even_page_footer):
        footer = footer_part.paragraphs[0]
        footer.text = ""
        footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        footer.paragraph_format.space_after = Pt(0)
        _set_run_font(footer.add_run("Page "), size=8.5, color=DOCX_MUTED)
        field = OxmlElement("w:fldSimple")
        field.set(qn("w:instr"), "PAGE")
        field_run = OxmlElement("w:r")
        field_properties = OxmlElement("w:rPr")
        field_size = OxmlElement("w:sz")
        field_size.set(qn("w:val"), "17")
        field_properties.append(field_size)
        field_color = OxmlElement("w:color")
        field_color.set(qn("w:val"), "59636E")
        field_properties.append(field_color)
        field_run.append(field_properties)
        field_text = OxmlElement("w:t")
        field_text.text = "1"
        field_run.append(field_text)
        field.append(field_run)
        footer._p.append(field)


def write_word_report(report: dict[str, Any], path: Path) -> None:
    document = Document()
    _configure_word_report(document)
    bibliography = report["bibliography"]
    renumbering = report["renumbering"]
    summary = report["summary"]

    title = document.add_paragraph()
    title.paragraph_format.space_before = Pt(10)
    title.paragraph_format.space_after = Pt(4)
    _set_run_font(
        title.add_run("Reference Audit Report"),
        size=24,
        color=DOCX_NAVY,
        bold=True,
    )
    subtitle = document.add_paragraph()
    subtitle.paragraph_format.space_after = Pt(16)
    _set_run_font(
        subtitle.add_run(Path(report["input"]).name),
        size=11,
        color=DOCX_MUTED,
        italic=True,
    )

    document.add_heading("Executive summary", level=1)
    summary_rows = [
        ["Citation groups", summary["citation_groups"]],
        ["Square / round groups", f"{summary['square_bracket_groups']} / {summary['round_bracket_groups']}"],
        ["Unique cited references", summary["unique_cited_references"]],
        ["Bibliography entries", summary["bibliography_entries"]],
        ["Unique bibliography numbers", summary["unique_bibliography_numbers"]],
        ["Unique bibliography references", summary["unique_bibliography_references"]],
        ["Exact duplicate entries", len(bibliography["duplicate_entries"])],
        ["Cited but missing", len(bibliography["cited_but_missing"])],
        ["Listed but not cited", len(bibliography["listed_but_not_cited"])],
        ["Renumbering available", "Yes" if renumbering["available"] else "No"],
        ["Renumbering blockers", "; ".join(renumbering["blockers"]) or "None"],
    ]
    _add_word_table(document, ["Metric", "Result"], summary_rows, [2.25, 4.25])

    document.add_page_break()
    document.add_heading("Recognized bibliography entries", level=1)
    recognized_rows = [
        [
            row["bibliography_position"],
            row["reference_number"],
            row["citation_count"],
            row["first_appearance_position"] or "",
            row["status"],
            row["reference_text"],
        ]
        for row in bibliography["recognized_references"]
    ]
    _add_word_table(
        document,
        ["Pos.", "No.", "Cites", "First", "Status", "Reference"],
        recognized_rows,
        [0.45, 0.45, 0.5, 0.5, 0.8, 3.8],
    )

    document.add_heading("Unique references in bibliography", level=1)
    unique_rows = [
        [
            row["reference_number"],
            ", ".join(str(number) for number in row["equivalent_numbers"]),
            row["bibliography_entry_count"],
            row["citation_count"],
            row["first_appearance_position"] or "",
            row["status"],
            row["reference_text"],
        ]
        for row in bibliography["unique_references"]
    ]
    _add_word_table(
        document,
        ["No.", "Equivalent", "Count", "Cites", "First", "Status", "Reference"],
        unique_rows,
        [0.4, 0.7, 0.5, 0.45, 0.45, 0.75, 3.25],
    )

    document.add_page_break()
    document.add_heading("Missing and unmatched references", level=1)
    missing_rows = [
        ["Cited but missing", number, "Add the bibliography entry or correct the citation."]
        for number in bibliography["cited_but_missing"]
    ] + [
        ["Listed but not cited", number, "Add a citation or remove the unused entry."]
        for number in bibliography["listed_but_not_cited"]
    ] + [
        ["Numbering gap", number, "Review bibliography numbering continuity."]
        for number in bibliography["missing_numbers"]
    ]
    _add_word_table(
        document,
        ["Category", "No.", "Recommended action"],
        missing_rows,
        [1.8, 0.6, 4.1],
    )

    document.add_heading("Order of first appearance", level=1)
    appearance_rows = [
        [
            row["appearance_position"],
            row["reference_number"],
            row["expected_number"],
            "Yes" if row["sequence_ok"] else "No",
            row["citation_count"],
            "Yes" if row["present_in_bibliography"] else "No",
        ]
        for row in report["sequence"]["rows"]
    ]
    _add_word_table(
        document,
        ["Position", "Ref.", "Expected", "OK", "Cites", "In bibliography"],
        appearance_rows,
        [0.9, 0.8, 1.0, 0.7, 0.8, 2.3],
    )

    document.add_heading("Citation frequency", level=1)
    frequency_rows = [
        [
            row["reference_number"],
            row["citation_count"],
            "Yes" if row["present_in_text"] else "No",
            "Yes" if row["present_in_bibliography"] else "No",
            row["first_appearance_position"] or "",
            row["reference_text"],
        ]
        for row in report["citations"]["frequency"]
    ]
    _add_word_table(
        document,
        ["Ref.", "Cites", "Text", "Biblio.", "First", "Reference"],
        frequency_rows,
        [0.5, 0.5, 0.5, 0.6, 0.5, 3.9],
    )

    document.add_page_break()
    document.add_heading("Renumbering report", level=1)
    status = document.add_paragraph()
    status.paragraph_format.space_after = Pt(8)
    status_text = (
        "Automatic correction is available."
        if renumbering["available"]
        else "Automatic correction is blocked: " + "; ".join(renumbering["blockers"])
    )
    _set_run_font(
        status.add_run(status_text),
        size=10,
        color=DOCX_NAVY if renumbering["available"] else RGBColor(155, 28, 28),
        bold=True,
    )
    renumber_rows = [
        [
            row["old_number"],
            row["new_number"],
            row["kept_number"],
            row["change"],
            row["citation_count"],
            row["first_appearance_position"] or "",
            row["status"],
            row["reference_text"],
        ]
        for row in renumbering["rows"]
    ]
    _add_word_table(
        document,
        ["Old", "New", "Kept", "Change", "Cites", "First", "Status", "Reference"],
        renumber_rows,
        [0.4, 0.4, 0.45, 0.75, 0.45, 0.45, 1.05, 2.55],
    )

    document.add_heading("Citation groups and expansion", level=1)
    occurrence_rows = [
        [
            row["paragraph_index"],
            row["citation"],
            row["expanded_citation"],
            row["delimiter"],
            row["context"],
        ]
        for row in report["citations"]["occurrences"]
    ]
    _add_word_table(
        document,
        ["Paragraph", "Original", "Expanded", "Style", "Context"],
        occurrence_rows,
        [0.7, 0.9, 1.1, 0.5, 3.3],
    )

    path.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary_name = tempfile.mkstemp(
        prefix=f".{path.stem}.", suffix=".docx", dir=str(path.parent)
    )
    os.close(fd)
    temporary_path = Path(temporary_name)
    try:
        document.save(temporary_path)
        os.replace(temporary_path, path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()


def validate_paths(
    input_path: Path,
    output_path: Path | None,
    json_report_path: Path | None,
    xlsx_report_path: Path | None,
    word_report_path: Path | None,
) -> tuple[Path, Path | None, Path | None, Path | None, Path | None]:
    input_path = input_path.expanduser().resolve(strict=True)
    if not input_path.is_file() or input_path.suffix.casefold() != ".docx":
        raise RefAuditError("Input must be an existing .docx file.")

    resolved_output = output_path.expanduser().resolve() if output_path else None
    resolved_json = (
        json_report_path.expanduser().resolve() if json_report_path else None
    )
    resolved_xlsx = (
        xlsx_report_path.expanduser().resolve() if xlsx_report_path else None
    )
    resolved_word = (
        word_report_path.expanduser().resolve() if word_report_path else None
    )
    outputs = {
        "corrected DOCX": resolved_output,
        "JSON report": resolved_json,
        "Excel report": resolved_xlsx,
        "Word report": resolved_word,
    }
    expected_suffixes = {
        "corrected DOCX": ".docx",
        "JSON report": ".json",
        "Excel report": ".xlsx",
        "Word report": ".docx",
    }
    for label, path in outputs.items():
        if path is None:
            continue
        if path.suffix.casefold() != expected_suffixes[label]:
            raise RefAuditError(
                f"{label} must use the {expected_suffixes[label]} extension."
            )
        if path == input_path or (
            path.exists() and os.path.samefile(path, input_path)
        ):
            raise RefAuditError(
                f"Refusing to overwrite the original DOCX with the {label}."
            )

    selected = [(label, path) for label, path in outputs.items() if path is not None]
    for index, (left_label, left_path) in enumerate(selected):
        for right_label, right_path in selected[index + 1 :]:
            same_path = left_path == right_path
            same_existing_file = (
                left_path.exists()
                and right_path.exists()
                and os.path.samefile(left_path, right_path)
            )
            if same_path or same_existing_file:
                raise RefAuditError(
                    f"{left_label} and {right_label} must use different paths."
                )
    return input_path, resolved_output, resolved_json, resolved_xlsx, resolved_word


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Audit square- or round-bracketed numbered citations and a numbered "
            "bibliography in a DOCX."
        )
    )
    parser.add_argument("input", type=Path, help="DOCX manuscript to analyze")
    parser.add_argument(
        "--output",
        type=Path,
        help="explicit path for an optional corrected copy; never the input path",
    )
    parser.add_argument("--json-report", type=Path, help="optional JSON report path")
    parser.add_argument(
        "--xlsx-report",
        type=Path,
        help="optional structured Excel report path",
    )
    parser.add_argument(
        "--word-report",
        type=Path,
        help="optional formatted Word report path",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="replace existing output copies or reports (never the input)",
    )
    parser.add_argument(
        "--fail-on-issues",
        action="store_true",
        help="return exit status 1 when the audit reports inconsistencies",
    )
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        (
            input_path,
            output_path,
            json_report_path,
            xlsx_report_path,
            word_report_path,
        ) = validate_paths(
            args.input,
            args.output,
            args.json_report,
            args.xlsx_report,
            args.word_report,
        )
        for label, path in (
            ("corrected DOCX", output_path),
            ("JSON report", json_report_path),
            ("Excel report", xlsx_report_path),
            ("Word report", word_report_path),
        ):
            if path and path.exists() and not args.force:
                raise RefAuditError(
                    f"{label} already exists: {path}. Use --force to replace it."
                )
        original_hash = file_sha256(input_path)
        context = audit_document(input_path)
        correction: dict[str, Any] | None = None
        if output_path:
            correction = corrected_copy(context, output_path, args.force)
            context.report["correction"] = correction

        if file_sha256(input_path) != original_hash:
            raise RefAuditError("Safety check failed: the input DOCX changed.")

        if json_report_path:
            json_report_path.parent.mkdir(parents=True, exist_ok=True)
            fd, temporary_name = tempfile.mkstemp(
                prefix=f".{json_report_path.stem}.",
                suffix=".json",
                dir=str(json_report_path.parent),
            )
            temporary_report = Path(temporary_name)
            try:
                with os.fdopen(fd, "w", encoding="utf-8") as stream:
                    json.dump(context.report, stream, indent=2, ensure_ascii=False)
                    stream.write("\n")
                os.replace(temporary_report, json_report_path)
            finally:
                if temporary_report.exists():
                    temporary_report.unlink()
        if xlsx_report_path:
            write_excel_report(context.report, xlsx_report_path)
        if word_report_path:
            write_word_report(context.report, word_report_path)

        print(render_console_report(context.report))
        if correction:
            print(f"\nCorrected copy: {correction['output']}")
        if json_report_path:
            print(f"JSON report: {json_report_path}")
        if xlsx_report_path:
            print(f"Excel report: {xlsx_report_path}")
        if word_report_path:
            print(f"Word report: {word_report_path}")
        return 1 if args.fail_on_issues and context.report["summary"]["has_issues"] else 0
    except (OSError, ValueError, RefAuditError) as error:
        print(f"error: {error}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
