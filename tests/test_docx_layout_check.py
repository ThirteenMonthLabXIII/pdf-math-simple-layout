"""Regression tests for Word transcription and layout findings."""
import json
import sys
import tempfile
import unittest
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement, parse_xml
from docx.shared import Twips
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from docx_layout_check import evaluate_layout_review, inspect_docx, make_review_template


MATH_XML = (
    '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
    '<m:r><m:t>x</m:t></m:r></m:oMath>'
)


class DocxLayoutCheckTest(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)

    def tearDown(self):
        self.temp.cleanup()

    def test_imported_tex_split_across_runs_is_located_in_a_nested_table(self):
        path = self.root / "nested.docx"
        doc = Document()
        inner = doc.add_table(rows=1, cols=1).cell(0, 0).add_table(rows=1, cols=1)
        p = inner.cell(0, 0).paragraphs[0]
        run = p.add_run(r"$\fr")
        run._r.append(OxmlElement("w:lastRenderedPageBreak"))
        p.add_run("ac{1}{2}$ 与 $x$").italic = True
        doc.save(path)
        original = path.read_bytes()

        report = inspect_docx(path, math_only=True)
        self.assertEqual(len(report["findings"]), 1)
        finding = report["findings"][0]
        self.assertEqual((finding["code"], finding["match_count"]), ("raw_tex", 2))
        self.assertGreater(finding["paragraph"], 1)
        self.assertIn(r"$\frac{1}{2}$", finding["samples"][0])
        self.assertEqual(inspect_docx(path)["findings"], report["findings"])
        self.assertEqual(path.read_bytes(), original)

    def test_ambiguous_glyphs_and_visible_equation_alignment_need_source_review(self):
        path = self.root / "glyphs.docx"
        doc = Document()
        doc.add_paragraph("圆的切线与 □ O 相交")
        p = doc.add_paragraph()
        p._p.append(parse_xml(MATH_XML.replace(">x<", ">x&amp;▫<")))
        doc.add_paragraph("损坏字符 \ufffd")
        doc.save(path)

        report = inspect_docx(path, math_only=True)
        self.assertCountEqual([f["code"] for f in report["findings"]],
                              ["suspect_math_glyph", "suspect_math_glyph",
                               "math_alignment_marker", "unmapped_character"])
        self.assertTrue(all(f["source_pdf_required"] for f in report["findings"]))
        self.assertEqual(len(make_review_template(path, self.root / "review.json")["findings"]), 4)

    def test_literal_currency_plain_boxes_and_independent_fragments_are_preserved(self):
        path = self.root / "intentional.docx"
        doc = Document()
        doc.add_paragraph("$5 至 $8，在□内打勾，A & B。")
        p = doc.add_paragraph("$x")
        p.add_run().add_break()
        p.add_run("y$")
        p = doc.add_paragraph("$a")
        p._p.append(parse_xml(MATH_XML))
        p.add_run("b$")
        doc.save(path)
        self.assertEqual(inspect_docx(path, math_only=True)["findings"], [])

        doc.add_paragraph("Prices $5 and $8. Solve $x$, then $ y^2 $.")
        doc.save(path)
        findings = inspect_docx(path, math_only=True)["findings"]
        self.assertEqual([(f["code"], f["match_count"]) for f in findings], [("raw_tex", 2)])
        self.assertTrue(all("Prices" not in sample for sample in findings[0]["samples"]))

    def test_finds_stacked_captions_after_a_figure_but_allows_individual_labels(self):
        path = self.root / "figures.docx"
        picture = BytesIO()
        Image.new("RGB", (8, 8), "white").save(picture, format="PNG")
        doc = Document()
        doc.add_paragraph("按图1和图2分别证明。")
        doc.add_picture(picture)
        doc.add_paragraph("图1")
        doc.add_paragraph()
        doc.add_paragraph("图 2")

        doc.add_picture(picture)
        doc.add_paragraph("图3")
        doc.add_picture(picture)
        doc.add_paragraph("图4")
        doc.save(path)
        original = path.read_bytes()

        findings = inspect_docx(path)["findings"]
        self.assertEqual([(f["code"], f["paragraph"], f["excerpt"]) for f in findings],
                         [("stacked_figure_captions", 3, "图1 / 图 2")])
        self.assertTrue(findings[0]["source_pdf_required"])
        self.assertEqual(inspect_docx(path, math_only=True)["findings"], [])
        self.assertEqual(path.read_bytes(), original)

    def test_flags_1687_twip_formula_indent_and_four_space_answer_blank(self):
        path = self.root / "suspect.docx"
        doc = Document()

        formula = doc.add_paragraph("formula x")
        formula.paragraph_format.left_indent = Twips(1687)
        formula._p.append(parse_xml(MATH_XML))

        # A modest 600-twip nested-question indent is intentional and must remain.
        nested = doc.add_paragraph("（2）nested subquestion")
        nested.paragraph_format.left_indent = Twips(600)

        doc.add_paragraph("答案：（    ）")
        doc.save(path)

        report = inspect_docx(path)
        codes = [item["code"] for item in report["findings"]]
        self.assertIn("formula_paragraph_indent", codes)
        self.assertIn("answer_blank_spacing", codes)
        self.assertNotIn("paragraph_indent", codes)
        formula_finding = next(x for x in report["findings"] if x["code"] == "formula_paragraph_indent")
        self.assertEqual(formula_finding["value_twips"], 1687)
        answer_finding = next(x for x in report["findings"] if x["code"] == "answer_blank_spacing")
        self.assertEqual(answer_finding["space_count"], 4)

    def test_fixed_formula_indent_and_two_space_answer_have_no_findings(self):
        path = self.root / "fixed.docx"
        doc = Document()
        formula = doc.add_paragraph("formula x")
        formula._p.append(parse_xml(MATH_XML))
        doc.add_paragraph("答案：（  ）")
        doc.save(path)
        self.assertEqual(inspect_docx(path)["findings"], [])

    def test_flags_formula_indent_in_named_paragraph_style(self):
        path = self.root / "bad-style.docx"
        doc = Document()
        bad_style = doc.styles.add_style("Bad Formula Style", WD_STYLE_TYPE.PARAGRAPH)
        bad_style.paragraph_format.left_indent = Twips(1687)
        formula = doc.add_paragraph()
        formula.style = bad_style
        formula._p.append(parse_xml(MATH_XML))
        doc.save(path)

        report = inspect_docx(path)
        finding = next(item for item in report["findings"] if item["code"] == "formula_paragraph_indent")
        self.assertEqual(finding["value_twips"], 1687)
        self.assertEqual(finding["property_source"], "style")
        self.assertEqual(finding["style_name"], "Bad Formula Style")

    def test_review_requires_current_hash_and_source_pdf_confirmation(self):
        path = self.root / "suspect.docx"
        review_path = self.root / "layout_review.json"
        doc = Document()
        formula = doc.add_paragraph("formula x")
        formula.paragraph_format.left_indent = Twips(1687)
        formula._p.append(parse_xml(MATH_XML))
        doc.save(path)

        template = make_review_template(path, review_path)
        self.assertEqual(len(template["findings"]), 1)
        review = json.loads(review_path.read_text("utf-8"))
        review["checked"] = True
        review["reviewer"] = "Codex regression test"
        review["findings"][0].update({
            "disposition": "intentional",
            "reason": "Synthetic test: the reviewer explicitly compared this placement with the source PDF.",
            "source_pdf_checked": False,
        })
        review_path.write_text(json.dumps(review), encoding="utf-8")
        report = inspect_docx(path)
        self.assertFalse(evaluate_layout_review(path, review_path, report)["complete"])
        review["findings"][0]["source_pdf_checked"] = True
        review_path.write_text(json.dumps(review), encoding="utf-8")
        self.assertTrue(evaluate_layout_review(path, review_path, report)["complete"])

        # A later DOCX edit invalidates the review even if the JSON was not changed.
        doc = Document(path)
        doc.add_paragraph("new content")
        doc.save(path)
        self.assertFalse(evaluate_layout_review(path, review_path)["complete"])


if __name__ == "__main__":
    unittest.main()
