import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from docx import Document
from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "refaudit.py"
sys.path.insert(0, str(ROOT))

from refaudit import citation_matches, parse_citation


def digest(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def synthetic_manuscript(path: Path) -> None:
    document = Document()
    document.add_heading("Synthetic study", level=1)
    paragraph = document.add_paragraph("The first anonymous result ")
    paragraph.add_run("[2").bold = True
    paragraph.add_run("]")
    paragraph.add_run(
        " was confirmed by [1, 2], summarized in [4-5] and reviewed in "
        "(4-5). The synthetic protocol year was (2024)."
    )
    table = document.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "Synthetic table evidence [2]."
    document.add_heading("References", level=1)
    document.add_paragraph(
        "1. Example A. Synthetic title A. Test Journal. 2024. "
        "doi:10.1000/example-a"
    )
    document.add_paragraph(
        "2. Example B. Synthetic title B. Test Journal. 2023. "
        "doi:10.1000/example-b"
    )
    document.add_paragraph(
        "4. Example C. Synthetic title C. Test Journal. 2022. "
        "doi:10.1000/example-c"
    )
    document.add_paragraph(
        "5. Example D. Synthetic title D. Test Journal. 2021. "
        "doi:10.1000/example-d"
    )
    document.add_paragraph(
        "6. Example E. Synthetic uncited title. Test Journal. 2020. "
        "doi:10.1000/example-e"
    )
    document.save(path)


def exact_duplicate_manuscript(path: Path) -> None:
    document = Document()
    document.add_heading("Synthetic duplicate study", level=1)
    document.add_paragraph("The duplicated work is first cited as [2].")
    document.add_paragraph("A different work follows [1].")
    document.add_paragraph("The same duplicated work later appears as [3].")
    document.add_heading("References", level=1)
    document.add_paragraph("1. Other A. Different title. Test Journal. 2023.")
    document.add_paragraph("2. Same A. Identical title. Test Journal. 2024.")
    document.add_paragraph("3. Same A. Identical title. Test Journal. 2024.")
    # A punctuation difference is intentionally not an exact match.
    document.add_paragraph("4. Same A. Identical title. Test Journal. 2024")
    document.save(path)


class RefAuditTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tempdir = tempfile.TemporaryDirectory()
        self.directory = Path(self.tempdir.name)
        self.input_path = self.directory / "synthetic.docx"
        synthetic_manuscript(self.input_path)

    def tearDown(self) -> None:
        self.tempdir.cleanup()

    def run_cli(self, *arguments: str) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            [sys.executable, str(SCRIPT), *arguments],
            text=True,
            capture_output=True,
            check=False,
        )

    def test_condensed_square_and_round_citations_expand(self) -> None:
        self.assertEqual(parse_citation("1,2-5"), ([1, 2, 3, 4, 5], []))
        matches = citation_matches("Square [1,2-5], round (1,2-5), year (2024).")
        self.assertEqual([match.group(0) for match in matches], ["[1,2-5]", "(1,2-5)"])

    def test_read_only_audit_and_json_findings(self) -> None:
        before = digest(self.input_path)
        report_path = self.directory / "audit.json"
        result = self.run_cli(
            str(self.input_path), "--json-report", str(report_path)
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(digest(self.input_path), before)

        report = json.loads(report_path.read_text(encoding="utf-8"))
        self.assertEqual(report["sequence"]["first_appearance_order"], [2, 1, 4, 5])
        self.assertEqual(report["summary"]["square_bracket_groups"], 4)
        self.assertEqual(report["summary"]["round_bracket_groups"], 1)
        self.assertTrue(report["summary"]["issue_flags"]["sequence_errors"])
        self.assertEqual(report["bibliography"]["missing_numbers"], [3])
        self.assertEqual(report["bibliography"]["listed_but_not_cited"], [6])
        repeated = {
            item["reference_number"]: item["occurrences"]
            for item in report["citations"]["repeated"]
        }
        self.assertEqual(repeated[2], 3)
        self.assertEqual(repeated[4], 2)
        expanded = [
            item["expanded_citation"]
            for item in report["citations"]["occurrences"]
        ]
        self.assertIn("[4,5]", expanded)
        self.assertIn("(4,5)", expanded)
        self.assertNotIn(
            "(2024)",
            [item["citation"] for item in report["citations"]["occurrences"]],
        )

    def test_corrected_copy_preserves_input_and_run_formatting(self) -> None:
        before = digest(self.input_path)
        output_path = self.directory / "corrected.docx"
        result = self.run_cli(
            str(self.input_path), "--output", str(output_path)
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertTrue(output_path.exists())
        self.assertEqual(digest(self.input_path), before)

        corrected = Document(output_path)
        body_text = "\n".join(paragraph.text for paragraph in corrected.paragraphs[:2])
        self.assertIn("[1]", body_text)
        self.assertIn("[1,2]", body_text)
        self.assertIn("[3,4]", body_text)
        self.assertIn("(3,4)", body_text)
        self.assertIn("(2024)", body_text)
        self.assertTrue(corrected.paragraphs[1].runs[1].bold)
        self.assertEqual(corrected.tables[0].cell(0, 0).text, "Synthetic table evidence [1].")

        references = [
            paragraph.text
            for paragraph in corrected.paragraphs
            if paragraph.text.startswith(("1. ", "2. ", "3. ", "4. ", "5. "))
        ]
        self.assertIn("Synthetic title B", references[0])
        self.assertIn("Synthetic title A", references[1])
        self.assertIn("Synthetic uncited title", references[-1])

    def test_refuses_to_overwrite_original_even_with_force(self) -> None:
        before = digest(self.input_path)
        result = self.run_cli(
            str(self.input_path),
            "--output",
            str(self.input_path),
            "--force",
        )
        self.assertEqual(result.returncode, 2)
        self.assertIn("Refusing to overwrite", result.stderr)
        self.assertEqual(digest(self.input_path), before)

    def test_existing_output_requires_force(self) -> None:
        output_path = self.directory / "existing.docx"
        output_path.write_bytes(b"do not replace")
        result = self.run_cli(
            str(self.input_path), "--output", str(output_path)
        )
        self.assertEqual(result.returncode, 2)
        self.assertEqual(output_path.read_bytes(), b"do not replace")

    def test_creates_structured_excel_and_word_reports(self) -> None:
        excel_path = self.directory / "audit.xlsx"
        word_path = self.directory / "audit.docx"
        result = self.run_cli(
            str(self.input_path),
            "--xlsx-report",
            str(excel_path),
            "--word-report",
            str(word_path),
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        workbook = load_workbook(excel_path, data_only=False)
        self.assertEqual(
            workbook.sheetnames,
            [
                "Summary",
                "Recognized References",
                "Unique References",
                "Missing",
                "Appearance Order",
                "Frequency",
                "Renumbering",
                "Citation Occurrences",
            ],
        )
        self.assertEqual(workbook["Recognized References"]["C4"].value, 1)
        word_report = Document(word_path)
        self.assertGreaterEqual(len(word_report.tables), 7)
        self.assertIn("Reference Audit Report", word_report.paragraphs[0].text)

    def test_json_report_cannot_be_a_hard_link_to_input(self) -> None:
        linked_path = self.directory / "linked-report.json"
        os.link(self.input_path, linked_path)
        before = digest(self.input_path)
        result = self.run_cli(
            str(self.input_path),
            "--json-report",
            str(linked_path),
            "--force",
        )
        self.assertEqual(result.returncode, 2)
        self.assertIn("overwrite the original", result.stderr)
        self.assertEqual(digest(self.input_path), before)

    def test_fail_on_issues_returns_one(self) -> None:
        result = self.run_cli(str(self.input_path), "--fail-on-issues")
        self.assertEqual(result.returncode, 1, result.stderr)

    def test_exact_duplicate_entries_merge_using_first_cited_number(self) -> None:
        duplicate_input = self.directory / "exact-duplicate.docx"
        report_path = self.directory / "exact-duplicate.json"
        corrected_path = self.directory / "exact-duplicate-corrected.docx"
        exact_duplicate_manuscript(duplicate_input)
        before = digest(duplicate_input)

        result = self.run_cli(
            str(duplicate_input),
            "--json-report",
            str(report_path),
            "--output",
            str(corrected_path),
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(digest(duplicate_input), before)

        report = json.loads(report_path.read_text(encoding="utf-8"))
        self.assertEqual(
            report["bibliography"]["duplicate_entries"],
            [
                {
                    "reference_numbers": [2, 3],
                    "kept_number": 2,
                    "removed_numbers": [3],
                    "match_type": "exact_text_after_number",
                    "reference_text": (
                        "Same A. Identical title. Test Journal. 2024."
                    ),
                }
            ],
        )
        self.assertEqual(
            report["renumbering"]["proposed_map"],
            {"1": 2, "2": 1, "3": 1, "4": 3},
        )
        self.assertEqual(report["summary"]["unique_bibliography_references"], 3)

        corrected = Document(corrected_path)
        body_text = "\n".join(paragraph.text for paragraph in corrected.paragraphs[:4])
        self.assertEqual(body_text.count("[1]"), 2)
        self.assertIn("[2]", body_text)
        references = [
            paragraph.text
            for paragraph in corrected.paragraphs
            if re.match(r"^\d+\.\s", paragraph.text)
        ]
        self.assertEqual(len(references), 3)
        self.assertEqual(
            sum("Identical title. Test Journal. 2024." in row for row in references),
            1,
        )
        self.assertTrue(
            any(row.endswith("Test Journal. 2024") for row in references),
            references,
        )


if __name__ == "__main__":
    unittest.main()
