#!/usr/bin/env python3
"""Automated tests for eq2word.py and extract_paper_eq.py."""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))

import eq2word  # noqa: E402
import extract_paper_eq  # noqa: E402

W_NS = eq2word.W_NS
M_NS = eq2word.M_NS


class TestEq2Word(unittest.TestCase):
    def test_strip_equation_number(self):
        self.assertEqual(eq2word.strip_equation_number(r"E = mc^2 \tag{1}"), "E = mc^2")
        self.assertEqual(eq2word.strip_equation_number(r"E = mc^2 \label{eq:e} \quad (2.3a)"), "E = mc^2")
        self.assertEqual(eq2word.strip_equation_number(r"a + b   （4）"), "a + b")
        # Must NOT strip legitimate mathematical function calls!
        self.assertEqual(eq2word.strip_equation_number(r"y = f(1) + O(1)"), r"y = f(1) + O(1)")

    def test_parse_size_half_points(self):
        self.assertEqual(eq2word.parse_size_half_points("小四"), 24)
        self.assertEqual(eq2word.parse_size_half_points("12pt"), 24)
        self.assertEqual(eq2word.parse_size_half_points("五号"), 21)
        self.assertEqual(eq2word.parse_size_half_points("10.5pt"), 21)

    def test_word_latex_sanitizer(self):
        out, warns = eq2word.convert_to_word_latex(
            r"\mathcal{L} = \dfrac{1}{n}\sum_{i=1}^n \bm{x}_i \in \mathbb{R}^d \tag{3}"
        )
        self.assertNotIn(r"\tag", out)
        self.assertNotIn(r"\dfrac", out)
        self.assertNotIn(r"\bm", out)
        self.assertIn(r"\frac", out)
        self.assertIn(r"\mathbf", out)
        self.assertIn("ℝ", out)
        self.assertTrue(len(warns) >= 1)

    def test_mathtype_sanitizer(self):
        out, _ = eq2word.convert_to_mathtype_tex(r"\bm{x} \coloneqq \dfrac{a}{b} \tag{2}")
        self.assertTrue(out.startswith(r"\[") and out.endswith(r"\]"))
        self.assertIn(r"\mathbf{x}", out)
        self.assertIn(":=", out)
        self.assertNotIn(r"\tag", out)

        inline_out, _ = eq2word.convert_to_mathtype_tex(r"\alpha_i", inline=True)
        self.assertEqual(inline_out, r"$\alpha_i$")

    def test_docx_generation_tnr_xiaosi_and_validation(self):
        pandoc = eq2word.find_pandoc()
        if not pandoc:
            self.skipTest("pandoc not installed")

        formula = (
            r"\mathcal{L}(\boldsymbol{\theta}) = \frac{1}{N}\sum_{i=1}^{N} "
            r"\left(\mathbf{x}_i \in \mathbb{R}^d + \sin(x_i) + 2.5\right) \tag{3}"
        )
        with tempfile.TemporaryDirectory() as td:
            out_docx = Path(td) / "test.docx"
            report = eq2word.build_docx(
                formulas=[formula],
                output_path=out_docx,
                pandoc_bin=pandoc,
                font_name="Times New Roman",
                east_asia="宋体",
                half_points=24,
                font_mode="tnr-smart",
                keep_number=False,
            )
            self.assertTrue(report["valid"], f"Validation failed: {report}")
            self.assertEqual(report["equation_count"], 1)
            self.assertEqual(report["leaked_latex"], [])
            self.assertGreater(report["tnr_run_count"], 0)
            self.assertGreater(report["sized_run_count"], 0)

            with zipfile.ZipFile(out_docx, "r") as zf:
                doc_xml = zf.read("word/document.xml").decode("utf-8")
                styles_xml = zf.read("word/styles.xml").decode("utf-8")

            self.assertNotIn("ns0:", doc_xml)
            self.assertNotIn("ns0:", styles_xml)
            self.assertIn('w:ascii="Times New Roman"', styles_xml)
            self.assertIn('w:eastAsia="宋体"', styles_xml)
            self.assertIn('w:val="24"', styles_xml)

            root = ET.fromstring(doc_xml.encode("utf-8"))
            found_r_double_struck = False
            found_italic_var = False
            found_upright_num = False
            found_native_plus = False
            for mr in root.iter(f"{{{M_NS}}}r"):
                mt = mr.find(f"{{{M_NS}}}t")
                txt = (mt.text or "") if mt is not None else ""
                mrpr = mr.find(f"{{{M_NS}}}rPr")
                wrpr = mr.find(f"{{{W_NS}}}rPr")
                has_nor = mrpr is not None and mrpr.find(f"{{{M_NS}}}nor") is not None
                has_scr = mrpr is not None and mrpr.find(f"{{{M_NS}}}scr") is not None
                if txt == "R" and has_scr:
                    found_r_double_struck = True
                    self.assertFalse(has_nor, "Blackboard bold R must NOT have m:nor")
                if txt == "N" and has_nor:
                    found_italic_var = True
                    self.assertIsNotNone(wrpr.find(f"{{{W_NS}}}i"), "Variable N should be italic TNR")
                if txt == "2.5" and has_nor:
                    found_upright_num = True
                    self.assertIsNone(wrpr.find(f"{{{W_NS}}}i"), "Number 2.5 should be upright TNR")
                if txt == "+":
                    found_native_plus = True
                    self.assertFalse(has_nor, "Operator + should keep native OMML math spacing")

            self.assertTrue(found_r_double_struck)
            self.assertTrue(found_italic_var)
            self.assertTrue(found_upright_num)
            self.assertTrue(found_native_plus)

    def test_docx_append_and_mixed(self):
        pandoc = eq2word.find_pandoc()
        if not pandoc:
            self.skipTest("pandoc not installed")

        with tempfile.TemporaryDirectory() as td:
            base_docx = Path(td) / "base.docx"
            r1 = eq2word.build_docx([r"a^2 + b^2 = c^2"], base_docx, pandoc)
            self.assertTrue(r1["valid"])
            self.assertEqual(r1["equation_count"], 1)

            r2 = eq2word.build_docx(
                [r"\begin{align} y &= ax + b \\ z &= cx + d \end{align}"],
                base_docx,
                pandoc,
                append_to=base_docx,
            )
            self.assertTrue(r2["valid"])
            self.assertEqual(r2["equation_count"], 2)

            mixed_md = "对于任意输入 $x_i \\in \\mathbb{R}^d$，损失函数定义为：\n\n$$\\mathcal{L} = \\frac{1}{n}\\sum_{i=1}^n x_i^2 \\tag{5}$$\n"
            mixed_docx = Path(td) / "mixed.docx"
            r3 = eq2word.build_docx([], mixed_docx, pandoc, mixed_markdown=mixed_md)
            self.assertTrue(r3["valid"])
            self.assertEqual(r3["equation_count"], 2)

    def test_mathml_output(self):
        pandoc = eq2word.find_pandoc()
        if not pandoc:
            self.skipTest("pandoc not installed")
        mml = eq2word.latex_to_mathml(r"\frac{a}{b} \tag{1}", pandoc)
        self.assertIn('xmlns="http://www.w3.org/1998/Math/MathML"', mml)
        self.assertIn("<mfrac>", mml)
        self.assertNotIn("<annotation", mml)

    def test_extract_paper_eq_spec_and_tex(self):
        self.assertEqual(
            extract_paper_eq.parse_eq_spec("Eq. (3), 5-7, (2.1)-(2.3)"),
            ["3", "5", "6", "7", "2.1", "2.2", "2.3"],
        )

        sample_tex = r"""
\newcommand{\RR}{\mathbb{R}}
\begin{document}
\begin{equation}
  x \in \RR^d \label{eq:first}
\end{equation}
\begin{equation*}
  y = 0
\end{equation*}
\begin{align}
  a &= b + c \\
  d &= e + f \nonumber \\
  g &= h + i \label{eq:third}
\end{align}
\end{document}
"""
        with tempfile.TemporaryDirectory() as td:
            tex_file = Path(td) / "paper.tex"
            tex_file.write_text(sample_tex, encoding="utf-8")
            res = extract_paper_eq.extract_from_tex(tex_file, ["1", "3"])
            self.assertEqual(res["total_numbered_equations"], 3)
            self.assertEqual(res["missing"], [])
            self.assertEqual(len(res["matched"]), 2)
            self.assertIn(r"\mathbb{R}^d", res["matched"][0]["latex"])
            self.assertIn("g &= h + i", res["matched"][1]["latex"])

    def test_cli_end_to_end(self):
        proc = subprocess.run(
            [sys.executable, str(SCRIPTS / "check_env.py"), "--json"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            check=True,
        )
        data = json.loads(proc.stdout)
        self.assertIn("os", data)
        self.assertIn("supported_formats_now", data)


if __name__ == "__main__":
    unittest.main(verbosity=2)
