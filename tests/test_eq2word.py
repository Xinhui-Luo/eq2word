#!/usr/bin/env python3
"""Automated unit & regression tests for eq2word.py, extract_paper_eq.py, check_env.py, and auto_setup.py."""

from __future__ import annotations

import json
import os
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


def _make_minimal_docx(path: Path, doc_xml: str, styles_xml: str | None = None) -> None:
    if styles_xml is None:
        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            f'<w:styles xmlns:w="{W_NS}">'
            '<w:style w:type="paragraph" w:styleId="Normal"><w:rPr/></w:style>'
            "</w:styles>"
        )
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("word/document.xml", doc_xml.encode("utf-8"))
        zf.writestr("word/styles.xml", styles_xml.encode("utf-8"))


class TestEq2Word(unittest.TestCase):
    def test_strip_equation_number_and_nested_tag(self):
        self.assertEqual(eq2word.strip_equation_number(r"E = mc^2 \tag{1}"), "E = mc^2")
        self.assertEqual(eq2word.strip_equation_number(r"E = mc^2 \tag{\text{A.1}}"), "E = mc^2")
        self.assertEqual(eq2word.strip_equation_number(r"E = mc^2 \label{eq:e} \quad (2.3a)"), "E = mc^2")
        self.assertEqual(eq2word.strip_equation_number(r"a + b   （4）"), "a + b")
        # Must NOT strip legitimate mathematical function calls!
        self.assertEqual(eq2word.strip_equation_number(r"y = f(1) + O(1)"), r"y = f(1) + O(1)")

    def test_parse_size_half_points(self):
        self.assertEqual(eq2word.parse_size_half_points("小四"), 24)
        self.assertEqual(eq2word.parse_size_half_points("12pt"), 24)
        self.assertEqual(eq2word.parse_size_half_points("五号"), 21)
        self.assertEqual(eq2word.parse_size_half_points("10.5pt"), 21)

    def test_normalize_latex_and_mixed_markdown(self):
        norm = eq2word.normalize_latex_for_pandoc(
            r"\begin{subequations}\begin{align} \bm{x}_i \coloneqq \mathbbm{1}_{y>0} \tag{\text{S1}} \end{align}\end{subequations}"
        )
        self.assertIn(r"\begin{aligned}", norm)
        self.assertIn(r"\boldsymbol{x}_i", norm)
        self.assertIn(":=", norm)
        self.assertIn(r"\mathbb{1}", norm)
        self.assertNotIn(r"\tag", norm)
        self.assertNotIn("subequations", norm)

        mixed = (
            "说明：代码 `\\bm{x}` 不应被改。\n\n"
            "行内公式 $\\bm{x}_i \\in \\mathbbm{R}^d$ 和行间公式：\n\n"
            "$$\n\\begin{align}\ny &= \\bm{W}x \\tag{5}\n\\end{align}\n$$\n"
        )
        cleaned_md = eq2word._normalize_mixed_markdown(mixed, keep_number=False)
        self.assertIn(r"`\bm{x}`", cleaned_md)
        self.assertIn(r"$\boldsymbol{x}_i \in \mathbb{R}^d$", cleaned_md)
        self.assertIn(r"\begin{aligned}", cleaned_md)
        self.assertIn(r"\boldsymbol{W}", cleaned_md)
        self.assertNotIn(r"\tag", cleaned_md)

    def test_word_latex_sanitizer(self):
        out, warns = eq2word.convert_to_word_latex(
            r"\mathcal{L} = \dfrac{1}{n}\sum_{i=1}^n \bm{x}_i \in \mathbb{R}^d + \mathbb{F} + \mathbbm{1} + \text{if } x > 0 \tag{3}"
        )
        self.assertNotIn(r"\tag", out)
        self.assertNotIn(r"\dfrac", out)
        self.assertNotIn(r"\bm", out)
        self.assertIn(r"\frac", out)
        self.assertIn(r"\mathbf", out)
        self.assertIn("ℝ", out)
        self.assertIn("𝔽", out)
        self.assertIn("𝟙", out)
        # Preserve spaces inside \text{if } instead of stripping spaces with \mathrm
        self.assertIn(r"\text{if }", out)
        self.assertTrue(len(warns) >= 1)

    def test_mathtype_sanitizer(self):
        out, _ = eq2word.convert_to_mathtype_tex(r"\bm{x} \coloneqq \dfrac{a}{b} + \mathbbm{1} \tag{2}")
        self.assertTrue(out.startswith(r"\[") and out.endswith(r"\]"))
        self.assertIn(r"\mathbf{x}", out)
        self.assertIn(r"\mathbb{1}", out)
        self.assertIn(":=", out)
        self.assertNotIn(r"\tag", out)

        inline_out, _ = eq2word.convert_to_mathtype_tex(r"\alpha_i", inline=True)
        self.assertEqual(inline_out, r"$\alpha_i$")

    def test_ooxml_schema_order_ctrlpr_and_leak_detection(self):
        # Synthetic OOXML verifying schema ordering, <m:ctrlPr> preservation in tnr-smart,
        # and leak detection on \sum_{i=1}^n and \alpha_i (which previously slipped past \b!)
        sample_doc = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            f'<w:document xmlns:w="{W_NS}" xmlns:m="{M_NS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">'
            "<w:body>"
            "<w:p>"
            '<w:pPr><w:pStyle w:val="Normal"/><w:sectPr/></w:pPr>'
            '<w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:lang w:val="en-US"/></w:rPr><w:t>ok</w:t></w:r>'
            "<m:oMath>"
            '<m:r><m:rPr><m:lit/><m:brk/></m:rPr><m:t>x</m:t></m:r>'
            '<m:d><m:dPr><m:ctrlPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr></m:ctrlPr></m:dPr><m:e><m:r><m:t>1</m:t></m:r></m:e></m:d>'
            "</m:oMath>"
            "</w:p>"
            "<w:sectPr/>"
            "</w:body></w:document>"
        )
        patched = eq2word._patch_document_xml(sample_doc.encode("utf-8"), "Times New Roman", "宋体", 24, "tnr-smart")
        root = ET.fromstring(patched)

        # 1. w:pPr -> w:rPr must appear BEFORE w:sectPr
        ppr = root.find(f".//{{{W_NS}}}pPr")
        ppr_tags = [eq2word._local_name(c.tag) for c in list(ppr)]
        self.assertLess(ppr_tags.index("rPr"), ppr_tags.index("sectPr"))

        # 2. w:rPr -> rStyle < rFonts < sz < lang
        wrpr = root.find(f".//{{{W_NS}}}r/{{{W_NS}}}rPr")
        wrpr_tags = [eq2word._local_name(c.tag) for c in list(wrpr)]
        self.assertLess(wrpr_tags.index("rStyle"), wrpr_tags.index("rFonts"))
        self.assertLess(wrpr_tags.index("sz"), wrpr_tags.index("lang"))

        # 3. m:rPr -> lit < nor < sty < brk
        mrpr = root.find(f".//{{{M_NS}}}r/{{{M_NS}}}rPr")
        mrpr_tags = [eq2word._local_name(c.tag) for c in list(mrpr)]
        self.assertEqual(mrpr_tags, ["lit", "nor", "sty", "brk"])

        # 4. m:ctrlPr in tnr-smart must NOT be overwritten to Times New Roman
        ctrl_rf = root.find(f".//{{{M_NS}}}ctrlPr/{{{W_NS}}}rPr/{{{W_NS}}}rFonts")
        self.assertEqual(ctrl_rf.get(f"{{{W_NS}}}ascii"), "Cambria Math")
        ctrl_sz = root.find(f".//{{{M_NS}}}ctrlPr/{{{W_NS}}}rPr/{{{W_NS}}}sz")
        self.assertEqual(ctrl_sz.get(f"{{{W_NS}}}val"), "24")

        # 5. validate_docx must catch leaked \sum_{i=1}^n and \alpha_i
        with tempfile.TemporaryDirectory() as td:
            leaked_docx = Path(td) / "leaked.docx"
            leaked_xml = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                f'<w:document xmlns:w="{W_NS}" xmlns:m="{M_NS}"><w:body>'
                r'<w:p><w:r><w:t>\sum_{i=1}^n \alpha_i</w:t></w:r><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p>'
                "</w:body></w:document>"
            )
            _make_minimal_docx(leaked_docx, leaked_xml)
            rep = eq2word.validate_docx(leaked_docx)
            self.assertFalse(rep["valid"])
            self.assertTrue(len(rep["leaked_latex"]) >= 1)

    def test_append_docx_preserves_original_xml_and_creates_backup(self):
        with tempfile.TemporaryDirectory() as td:
            target = Path(td) / "thesis.docx"
            source = Path(td) / "new_eq.docx"
            target_xml = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                f'<w:document xmlns:w="{W_NS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
                'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14">'
                "<w:body>"
                "<!-- preserve user comment -->"
                r'<w:p><w:r><w:t>Existing thesis text mentioning \alpha_i</w:t></w:r></w:p>'
                "<w:sectPr/>"
                "</w:body></w:document>"
            )
            source_xml = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                f'<w:document xmlns:w="{W_NS}" xmlns:m="{M_NS}"><w:body>'
                "<w:p><m:oMath><m:r><m:t>E=mc^2</m:t></m:r></m:oMath></w:p>"
                "<w:sectPr/>"
                "</w:body></w:document>"
            )
            _make_minimal_docx(target, target_xml)
            _make_minimal_docx(source, source_xml)

            bak = eq2word.append_docx_body(target, source, backup=True)
            self.assertIsNotNone(bak)
            self.assertTrue(bak.is_file())

            with zipfile.ZipFile(target, "r") as zf:
                merged = zf.read("word/document.xml").decode("utf-8")
            # Original comment & mc:Ignorable preserved untouched, xmlns:m added, oMath injected before w:sectPr
            self.assertIn("<!-- preserve user comment -->", merged)
            self.assertIn('mc:Ignorable="w14"', merged)
            self.assertIn(f'xmlns:m="{M_NS}"', merged)
            self.assertLess(merged.index("<m:oMath>"), merged.index("<w:sectPr/>"))
            ET.fromstring(merged.encode("utf-8"))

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
            self.assertIn("backup_path", r2)

            mixed_md = "对于任意输入 $\\bm{x}_i \\in \\mathbbm{R}^d$，损失函数定义为：\n\n$$\\mathcal{L} \\coloneqq \\frac{1}{n}\\sum_{i=1}^n x_i^2 \\tag{5}$$\n"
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

    def test_extract_paper_eq_spec_and_tex_advanced(self):
        self.assertEqual(
            extract_paper_eq.parse_eq_spec("Eq. (3), 5-7, (2.1)-(2.3)"),
            ["3", "5", "6", "7", "2.1", "2.2", "2.3"],
        )
        self.assertEqual(
            extract_paper_eq.parse_eq_spec("公式 (3) 和 (6)-(8)"),
            ["3", "6", "7", "8"],
        )

        # Regression: subscripted macro (\vx_i), parameterized macro (\norm{x}), \DeclareMathOperator,
        # nested cases inside align, \numberwithin{equation}{section}, and subequations!
        sample_tex = r"""
\numberwithin{equation}{section}
\newcommand{\RR}{\mathbb{R}}
\newcommand{\vx}{\mathbf{x}}
\newcommand{\norm}[1]{\left\|#1\right\|}
\DeclareMathOperator*{\argmin}{arg\,min}
\begin{document}
\section{Intro}
\begin{equation}
  \vx_i \in \RR_1^d, \quad \argmin_x \norm{\vx_i} \label{eq:first}
\end{equation}
\begin{equation*}
  y = 0
\end{equation}
\section{Method}
\begin{align}
  f(x) &= \begin{cases}
    1 & x > 0 \\
    0 & x \le 0
  \end{cases} \label{eq:cases} \\
  d &= e + f \nonumber \\
  g(x) &= h + i \label{eq:g}
\end{align}
\begin{subequations}
\begin{align}
  u &= 1 \\
  v &= 2
\end{align}
\end{subequations}
\end{document}
"""
        with tempfile.TemporaryDirectory() as td:
            tex_file = Path(td) / "paper.tex"
            tex_file.write_text(sample_tex, encoding="utf-8")
            res = extract_paper_eq.extract_from_tex(tex_file, ["1.1", "2.1", "2.2", "2.3a", "2.3b"])
            self.assertEqual(res["numbering_scheme"], "section")
            self.assertEqual(res["total_numbered_equations"], 5)
            self.assertEqual(res["missing"], [])
            by_num = {m["number"]: m["latex"] for m in res["matched"]}
            self.assertIn(r"\mathbf{x}_i", by_num["1.1"])
            self.assertIn(r"\mathbb{R}_1^d", by_num["1.1"])
            self.assertIn(r"\operatorname*{arg\,min}", by_num["1.1"])
            self.assertIn(r"\left\|\mathbf{x}_i\right\|", by_num["1.1"])
            # cases inside align must remain intact as a single equation 2.1!
            self.assertIn(r"\begin{cases}", by_num["2.1"])
            self.assertIn(r"\end{cases}", by_num["2.1"])
            self.assertIn("g(x) &= h + i", by_num["2.2"])
            self.assertIn("u &= 1", by_num["2.3a"])
            self.assertIn("v &= 2", by_num["2.3b"])

    def test_extract_from_md_and_docx(self):
        with tempfile.TemporaryDirectory() as td:
            md_path = Path(td) / "paper.md"
            md_path.write_text("$$\na = b \\tag{\\text{A.1}}\n$$\n\n$$\nc = d\n$$\n", encoding="utf-8")
            md_res = extract_paper_eq.extract_from_md(md_path, ["\\text{A.1}", "2"])
            self.assertEqual(md_res["missing"], [])
            self.assertEqual(len(md_res["matched"]), 2)

            docx_path = Path(td) / "paper.docx"
            doc_xml = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                f'<w:document xmlns:w="{W_NS}" xmlns:m="{M_NS}"><w:body>'
                "<w:p><m:oMath><m:r><m:t>E=mc^2</m:t></m:r></m:oMath><w:r><w:t> (3)</w:t></w:r></w:p>"
                "</w:body></w:document>"
            )
            _make_minimal_docx(docx_path, doc_xml)
            dx_res = extract_paper_eq.extract_from_docx(docx_path, ["3"])
            self.assertEqual(dx_res["missing"], [])
            self.assertEqual(len(dx_res["matched"]), 1)
            self.assertEqual(dx_res["matched"][0]["number"], "3")

    def test_extract_from_pdf_line_merge_and_dedup(self):
        try:
            try:
                import pymupdf as fitz  # type: ignore
            except ImportError:
                import fitz  # type: ignore
        except ImportError:
            self.skipTest("pymupdf not installed")

        with tempfile.TemporaryDirectory() as td:
            pdf_path = Path(td) / "sample.pdf"
            outdir = Path(td) / "crops"
            doc = fitz.open()
            # Page 1: inline citation "( 1 )" near middle + split right-margin tag "( 2.1 )"
            p1 = doc.new_page(width=595, height=842)
            p1.insert_text((250, 200), "see Eq. (1) above", fontsize=11)
            p1.insert_text((100, 350), "L(x) = a + b", fontsize=12)
            p1.insert_text((515, 350), "(", fontsize=11)
            p1.insert_text((521, 350), "2.1", fontsize=11)
            p1.insert_text((539, 350), ")", fontsize=11)
            # Page 2: true right-margin Eq. (1) + left-aligned leqno (3)
            p2 = doc.new_page(width=595, height=842)
            p2.insert_text((100, 300), "E = mc^2", fontsize=12)
            p2.insert_text((520, 300), "(1)", fontsize=11)
            p2.insert_text((50, 500), "(3)", fontsize=11)
            p2.insert_text((150, 500), "y = kx + b", fontsize=12)
            doc.save(str(pdf_path))
            doc.close()

            res = extract_paper_eq.extract_from_pdf(pdf_path, ["1", "2.1", "3"], outdir=outdir, dpi=150)
            self.assertEqual(res["engine"], "pymupdf")
            self.assertEqual(res["missing"], [])
            by_num = {m["number"]: m for m in res["matched"]}
            # Eq. (1) should deduplicate to page 2 (right margin), not page 1's inline citation
            self.assertEqual(by_num["1"]["page"], 2)
            self.assertTrue(Path(by_num["1"]["image_path"]).is_file())
            # Split "( 2.1 )" on page 1 should be merged and cropped
            self.assertEqual(by_num["2.1"]["page"], 1)
            self.assertTrue(Path(by_num["2.1"]["image_path"]).is_file())
            # Left-aligned leqno "(3)" on page 2 should be located
            self.assertEqual(by_num["3"]["page"], 2)
            self.assertTrue(Path(by_num["3"]["image_path"]).is_file())

    def test_pdf_cli_venv_reexec(self):
        """Regression: host python3 must re-exec into eq2word/.venv on macOS/Linux even when .venv/bin/python is a symlink."""
        vp = extract_paper_eq._venv_python()
        if not vp.is_file():
            self.skipTest("eq2word/.venv not present")
        chk = subprocess.run(
            [str(vp), "-c", "import pymupdf"],
            capture_output=True,
            text=True,
        )
        if chk.returncode != 0:
            self.skipTest("pymupdf not installed in eq2word/.venv")

        # Pick host Python outside .venv (works whether this test itself runs under host python or .venv python)
        host_py = getattr(sys, "_base_executable", None) or sys.executable
        if Path(host_py).parent == vp.parent:
            host_py = sys.executable

        with tempfile.TemporaryDirectory() as td:
            pdf_path = Path(td) / "reexec_sample.pdf"
            outdir = Path(td) / "crops"
            create_code = (
                "import pymupdf as fitz, sys; "
                "d = fitz.open(); "
                "p = d.new_page(width=595, height=842); "
                "p.insert_text((100, 300), 'E = mc^2', fontsize=12); "
                "p.insert_text((520, 300), '(1)', fontsize=11); "
                "d.save(sys.argv[1]); d.close()"
            )
            subprocess.run([str(vp), "-c", create_code, str(pdf_path)], check=True)

            env = dict(os.environ)
            env.pop("EQ2WORD_IN_VENV", None)
            proc = subprocess.run(
                [host_py, str(SCRIPTS / "extract_paper_eq.py"), str(pdf_path), "--eq", "1", "--outdir", str(outdir)],
                capture_output=True,
                text=True,
                encoding="utf-8",
                env=env,
                check=True,
            )
            res = json.loads(proc.stdout)
            self.assertEqual(res["engine"], "pymupdf", f"Expected venv re-exec to use pymupdf, got: {res}")
            self.assertEqual(res["missing"], [])
            self.assertEqual(len(res["matched"]), 1)
            self.assertTrue(Path(res["matched"][0]["image_path"]).is_file())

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

        # Dry-run auto_setup.py with --deps-only
        setup_proc = subprocess.run(
            [sys.executable, str(SCRIPTS / "auto_setup.py"), "--dry-run", "--deps-only"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            check=True,
        )
        self.assertIn("--deps-only", setup_proc.stdout)

    def test_journal_preset_resolution(self):
        tro = eq2word.resolve_journal_equation_preset("ieee-tro")
        self.assertEqual(tro["font_en"], "Times New Roman")
        self.assertEqual(tro["font_size_pt"], 10.0)

        hkxb = eq2word.resolve_journal_equation_preset("hkxb-cn")
        self.assertEqual(hkxb["font_zh"], "宋体")
        self.assertEqual(hkxb["font_size_pt"], 10.5)

    def test_strip_eq_number_neg_thin_space_and_outer_delimiter_order(self):
        # Negative thin space \! inside math (e.g. f\!(1)) must NOT strip (1)
        self.assertEqual(eq2word.strip_equation_number(r"y = f\!(1)"), r"y = f\!(1)")
        # Trailing equation numbers OUTSIDE \[...\] or $$...$$ must unwrap cleanly
        self.assertEqual(eq2word.normalize_latex_for_pandoc(r"\[ E = mc^2 \] \quad (1)"), "E = mc^2")
        self.assertEqual(eq2word.normalize_latex_for_pandoc(r"$$ E = mc^2 $$   (2.1)"), "E = mc^2")
        self.assertEqual(eq2word.normalize_latex_for_pandoc(r"\[ E = mc^2 \quad (1) \]"), "E = mc^2")
        self.assertEqual(eq2word.convert_to_word_latex(r"\[ E = mc^2 \] \quad (1)")[0], "E = mc^2")
        self.assertEqual(
            eq2word.convert_to_mathtype_tex(r"\[ E = mc^2 \] \quad (1)")[0],
            "\\[\nE = mc^2\n\\]",
        )

    def test_mixed_markdown_single_pass_linebreaks_and_currency(self):
        mixed = (
            "It costs $5 and $10 total.\n\n"
            "Price is $5 million ($approx) and $10 total, where $\\bm{x}_i = 1$.\n\n"
            "$$\n"
            "\\begin{align}\n"
            "a &= 1 \\\\[6pt]\n"
            "b &= 2 \\\\(c + d)\n"
            "\\end{align}\n"
            "$$\n\n"
            "\\[ c = 3 \\]\n\n"
            "\\begin{alignat*}{2}\n"
            "u &= 1 & v &= 2\n"
            "\\end{alignat*}\n\n"
            "Inline paren \\( \\bm{z}_k \\) here.\n"
        )
        cleaned = eq2word._normalize_mixed_markdown(mixed, keep_number=False)
        # Currency prose must stay untouched
        self.assertIn("It costs $5 and $10 total.", cleaned)
        self.assertIn("Price is $5 million ($approx) and $10 total, where $\\boldsymbol{x}_i = 1$.", cleaned)
        # \\[6pt] and \\( inside $$...$$ must NOT be re-scanned or cross-matched with \[ c = 3 \]
        self.assertIn(r"a &= 1 \\[6pt]", cleaned)
        self.assertIn(r"b &= 2 \\(c + d)", cleaned)
        self.assertIn("$$\nc = 3\n$$", cleaned)
        # alignat* converts to aligned and inline \(...\) normalizes cleanly
        self.assertIn(r"\begin{aligned}", cleaned)
        self.assertIn(r"$\boldsymbol{z}_k$", cleaned)

        pandoc = eq2word.find_pandoc()
        if pandoc:
            md_for_docx = (
                "It costs $5 and $10 total.\n\n"
                "$$\n\\begin{align}\na &= 1 \\\\[6pt]\nb &= 2\n\\end{align}\n$$\n\n"
                "\\[ c = 3 \\]\n"
            )
            with tempfile.TemporaryDirectory() as td:
                out_docx = Path(td) / "mixed_currency.docx"
                rep = eq2word.build_docx([], out_docx, pandoc, mixed_markdown=md_for_docx)
                self.assertTrue(rep["valid"], f"Mixed build failed: {rep}")
                self.assertEqual(rep["equation_count"], 2)
                self.assertEqual(rep["leaked_latex"], [])
                with zipfile.ZipFile(out_docx, "r") as zf:
                    root = ET.fromstring(zf.read("word/document.xml"))
                plain_text = "".join(wt.text or "" for wt in root.iter(f"{{{W_NS}}}t"))
                self.assertIn("$5", plain_text)
                self.assertIn("$10", plain_text)

    def test_validate_docx_catches_leaked_begin_end_environments(self):
        self.assertIsNotNone(eq2word._LEAK_PAT.search(r"\begin{align} x = 1 \end{align}"))
        self.assertIsNotNone(eq2word._LEAK_PAT.search(r"\end{cases}"))
        self.assertIsNotNone(eq2word._LEAK_PAT.search(r"\end{pmatrix}"))
        self.assertIsNone(eq2word._LEAK_PAT.search(r"C:\beginning\ending\file.txt"))

        for snippet in (r"\begin{align} x = 1 \end{align}", r"\begin{cases} 1 \\ 0 \end{cases}"):
            with tempfile.TemporaryDirectory() as td:
                leaked_docx = Path(td) / "leaked_env.docx"
                leaked_xml = (
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    f'<w:document xmlns:w="{W_NS}" xmlns:m="{M_NS}"><w:body>'
                    f"<w:p><w:r><w:t>{snippet}</w:t></w:r>"
                    "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p>"
                    "</w:body></w:document>"
                )
                _make_minimal_docx(leaked_docx, leaked_xml)
                rep = eq2word.validate_docx(leaked_docx)
                self.assertFalse(rep["valid"], f"Expected invalid report for leaked {snippet!r}")
                self.assertTrue(len(rep["leaked_latex"]) >= 1)

    def test_utf8_bom_files_load_and_mixed_cli(self):
        with tempfile.TemporaryDirectory() as td:
            json_path = Path(td) / "bom_formulas.json"
            json_path.write_text(json.dumps([{"latex": "E = mc^2"}, "a^2 + b^2 = c^2"]), encoding="utf-8-sig")
            self.assertEqual(eq2word.load_formulas_from_file(json_path), ["E = mc^2", "a^2 + b^2 = c^2"])

            txt_path = Path(td) / "bom_formulas.txt"
            txt_path.write_text("$$E = mc^2$$\n\n$$y = kx + b$$\n", encoding="utf-8-sig")
            loaded_txt = eq2word.load_formulas_from_file(txt_path)
            self.assertEqual(loaded_txt, ["$$E = mc^2$$", "$$y = kx + b$$"])
            self.assertFalse(loaded_txt[0].startswith("\ufeff"))

            pandoc = eq2word.find_pandoc()
            if pandoc:
                md_path = Path(td) / "bom_mixed.md"
                md_path.write_text("说明：$x = 1$\n\n$$y = 2$$\n", encoding="utf-8-sig")
                out_docx = Path(td) / "bom_mixed.docx"
                proc = subprocess.run(
                    [
                        sys.executable,
                        str(SCRIPTS / "eq2word.py"),
                        "--mixed",
                        "--file",
                        str(md_path),
                        "-o",
                        str(out_docx),
                        "--json",
                    ],
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    check=True,
                )
                rep = json.loads(proc.stdout)
                self.assertTrue(rep["valid"], f"BOM --mixed failed: {rep}")
                self.assertEqual(rep["equation_count"], 2)
                with zipfile.ZipFile(out_docx, "r") as zf:
                    doc_xml = zf.read("word/document.xml").decode("utf-8")
                self.assertNotIn("\ufeff", doc_xml)

    def test_keep_number_preserves_tag_in_docx_and_mathml(self):
        self.assertEqual(
            eq2word.normalize_latex_for_pandoc(r"E = mc^2 \tag{3}", keep_number=True),
            r"E = mc^2 \qquad (3)",
        )
        self.assertEqual(
            eq2word.normalize_latex_for_pandoc(r"E = mc^2 \tag{\text{A.1}}", keep_number=True),
            r"E = mc^2 \qquad (\text{A.1})",
        )
        self.assertEqual(
            eq2word.normalize_latex_for_pandoc(r"E = mc^2 \tag*{[A.1]}", keep_number=True),
            r"E = mc^2 \qquad [A.1]",
        )
        # word-latex and mathtype still behave cleanly when keep_number=True
        wl_out, _ = eq2word.convert_to_word_latex(r"E = mc^2 \tag{3}", keep_number=True)
        self.assertIn(r"\tag{3}", wl_out)
        mt_out, _ = eq2word.convert_to_mathtype_tex(r"E = mc^2 \tag{3}", keep_number=True)
        self.assertIn(r"\tag{3}", mt_out)

        pandoc = eq2word.find_pandoc()
        if not pandoc:
            self.skipTest("pandoc not installed")

        with tempfile.TemporaryDirectory() as td:
            out_docx = Path(td) / "keep_tag.docx"
            rep = eq2word.build_docx(
                [r"E = mc^2 \tag{3}"],
                out_docx,
                pandoc,
                keep_number=True,
            )
            self.assertTrue(rep["valid"], f"keep_number docx failed: {rep}")
            with zipfile.ZipFile(out_docx, "r") as zf:
                doc_xml = zf.read("word/document.xml").decode("utf-8")
            root = ET.fromstring(doc_xml.encode("utf-8"))
            math_texts = [mt.text or "" for mt in root.iter(f"{{{M_NS}}}t")]
            self.assertIn("3", math_texts, f"Expected tag '3' in OMML runs, got: {math_texts}")

            out_docx_star = Path(td) / "keep_tag_star.docx"
            rep_star = eq2word.build_docx(
                [r"E = mc^2 \tag*{\text{A.1}}"],
                out_docx_star,
                pandoc,
                keep_number=True,
            )
            self.assertTrue(rep_star["valid"], f"keep_number tag* docx failed: {rep_star}")
            with zipfile.ZipFile(out_docx_star, "r") as zf:
                star_root = ET.fromstring(zf.read("word/document.xml"))
            star_math = "".join(mt.text or "" for mt in star_root.iter(f"{{{M_NS}}}t"))
            self.assertIn("A.1", star_math)

        mml = eq2word.latex_to_mathml(r"E = mc^2 \tag{3}", pandoc, keep_number=True)
        self.assertIn("<mn>3</mn>", mml)

    def test_windows_install_bat_delayed_expansion_regression(self):
        bat_path = ROOT / "一键安装.bat"
        raw_bytes = bat_path.read_bytes()
        # Preserve Windows CRLF line endings
        self.assertGreater(raw_bytes.count(b"\r\n"), 0)
        self.assertEqual(raw_bytes.count(b"\n") - raw_bytes.count(b"\r\n"), 0)

        content = raw_bytes.decode("utf-8")
        self.assertIn("chcp 65001 >nul", content)
        self.assertIn("enabledelayedexpansion", content.lower())
        # winget install must be checked via !errorlevel! before printing success
        winget_idx = content.lower().index("winget install")
        after_winget = content[winget_idx:]
        self.assertIn("if !errorlevel! equ 0", after_winget.lower())
        self.assertIn("python.org/downloads", after_winget.lower())

        # No unguarded %errorlevel% inside parenthesized blocks (or anywhere in the script)
        paren_depth = 0
        for line_no, raw_line in enumerate(content.splitlines(), start=1):
            stripped = raw_line.strip()
            if not stripped or stripped.upper().startswith("REM ") or stripped.startswith("::"):
                continue
            if paren_depth > 0:
                self.assertNotIn(
                    "%errorlevel%",
                    stripped.lower(),
                    f"Unguarded %errorlevel% inside parenthesized block at line {line_no}: {raw_line}",
                )
            # Under EnableDelayedExpansion, literal [!] in echo would be stripped/expanded by cmd.exe
            if stripped.lower().startswith("echo "):
                self.assertNotIn(
                    "[!]",
                    stripped,
                    f"Unescaped [!] in echo under EnableDelayedExpansion at line {line_no}: {raw_line}",
                )
            # Track block parentheses outside quotes and caret escapes
            in_quotes = False
            i = 0
            while i < len(stripped):
                ch = stripped[i]
                if ch == "^" and not in_quotes:
                    i += 2
                    continue
                if ch == '"':
                    in_quotes = not in_quotes
                elif not in_quotes:
                    if ch == "(":
                        paren_depth += 1
                    elif ch == ")":
                        paren_depth = max(0, paren_depth - 1)
                i += 1
        self.assertEqual(paren_depth, 0, "Unbalanced parentheses in 一键安装.bat")
        self.assertNotIn("%errorlevel%", content.lower())


if __name__ == "__main__":
    unittest.main(verbosity=2)
