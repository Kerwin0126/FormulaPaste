"""End-to-end verification tests for FormulaPaste."""

from __future__ import annotations

import os
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from src.core.converter import convert_content, convert_preview_selection_to_office_html
from src.core.exporter import export_result
from src.core.models import TargetFormat
from src.core.normalizer import html_to_markdown_with_latex
from src.platform.clipboard import build_cf_html
from src.ui.main_window import SAMPLE_CONTENT


def test_all_targets() -> None:
    for fmt in TargetFormat:
        res = convert_content(SAMPLE_CONTENT, fmt)
        assert res.clipboard_html, f"{fmt} empty html"
        assert res.office_preview_html, f"{fmt} empty office preview"
        if fmt.is_presentation:
            assert "ppt-slide" in res.office_preview_html
        elif fmt.is_spreadsheet:
            assert "xl-grid" in res.office_preview_html
            assert "\\1" not in res.office_preview_html, "Excel preview contains literal \\1 backref"
            assert "3e-4" in res.office_preview_html and "`3e-4`" not in res.office_preview_html
        else:
            assert "word-page" in res.office_preview_html
            assert "#f1f5f9" in res.office_preview_html.lower()
        if not fmt.is_spreadsheet:
            assert res.formula_report.total == 5, f"{fmt} expected 5 formulas, got {res.formula_report.total}"
            assert res.formula_report.omml_success == 5, f"{fmt} omml errors: {res.formula_report.errors}"
            assert "m:oMath" in res.clipboard_html, f"{fmt} missing m:oMath"
            assert "http://schemas.microsoft.com/office/2004/12/omml" in res.clipboard_html, f"{fmt} missing 2004/12/omml ns"
            assert "http://schemas.openxmlformats.org/officeDocument/2006/math" not in res.clipboard_html, f"{fmt} leaked 2006/math ns into CF_HTML"
        else:
            assert "<table" in res.clipboard_html and "\t" in res.clipboard_text
        print(
            f"[OK] {fmt.label}: formulas={res.formula_report.omml_success}/{res.formula_report.total}, "
            f"tables={res.table_count}, {res.elapsed_ms:.1f}ms"
        )


def test_html_katex_recovery() -> None:
    sample_html = (
        '<p>能量公式：<span class="katex"><math><semantics>'
        '<annotation encoding="application/x-tex">E = mc^2</annotation>'
        "</semantics></math></span></p>"
    )
    recovered = html_to_markdown_with_latex(sample_html)
    assert "$E = mc^2$" in recovered, f"HTML recovery failed: {recovered}"
    print("[OK] HTML KaTeX recovery:", recovered)


def test_cf_html_and_exporters() -> None:
    word_res = convert_content(SAMPLE_CONTENT, TargetFormat.WORD)
    cf_bytes = build_cf_html(word_res.clipboard_html)
    assert cf_bytes.startswith(b"Version:1.0\r\nStartHTML:")
    print(f"[OK] CF_HTML framed bytes: {len(cf_bytes)} bytes")

    with tempfile.TemporaryDirectory() as td:
        for ext in (".docx", ".pptx", ".xlsx", ".html"):
            out = export_result(word_res, Path(td) / f"test{ext}")
            assert out.exists() and out.stat().st_size > 0
            if ext == ".docx":
                with zipfile.ZipFile(out) as z:
                    xml = z.read("word/document.xml").decode("utf-8")
                    assert "oMath" in xml, "DOCX missing oMath"
                    assert "F1F5F9" in xml, "DOCX table header missing fill color"
            elif ext == ".pptx":
                with zipfile.ZipFile(out) as z:
                    slides = [
                        n for n in z.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")
                    ]
                    combined = "".join(z.read(s).decode("utf-8") for s in slides)
                    assert "a14:m" in combined and "oMath" in combined, "PPTX missing native a14:m/oMath"
                    assert "`Ctrl+V`" not in combined, "PPTX still has raw backticks"
                    assert "**SGD**" not in combined, "PPTX still has raw ** markers"
                    assert "F1F5F9" in combined, "PPTX table header missing fill color"
            elif ext == ".xlsx":
                from openpyxl import load_workbook

                wb = load_workbook(out)
                vals = [
                    str(c.value)
                    for row in wb.active.iter_rows()
                    for c in row
                    if c.value is not None
                ]
                assert "3e-4" in vals and "`3e-4`" not in vals, f"XLSX backticks not cleaned: {vals}"
            print(f"[OK] Export {ext}: {out.stat().st_size} bytes")


def test_edge_cases_from_user_feedback() -> None:
    edge_md = r"""# 第一行超长标题测试一二三四五六七八

作者：Elena Umili$^{a,*}$

> 阅读体例说明：
> - 全文严格按原论文标题层级组织；上方 **`L3-7`**（说明）
> - 本身直白易懂

---

**$10^3$ 倍（上千倍）** 与 **任务规则 $M_t, M_r$ 已知固定，只学前端符号接地网络 $\theta_{sg}$**

$$\#RS(\varphi, D, sg^*) = \sum_{\alpha \in A} \mathbb{1}\left\{\bigwedge_{d \in D} (\varphi \circ \alpha)(sg^*(d)) = \varphi(sg^*(d))\right\}$$

$$\begin{aligned}
\sum_{a \in \mathcal{A}} \pi_\theta(a \mid s) \,\nabla_\theta \log \pi_\theta(a \mid s)\, b(s)
&= b(s) \sum_{a \in \mathcal{A}} \nabla_\theta \pi_\theta(a \mid s) \\
&= b(s)\, \nabla_\theta \underbrace{\sum_{a \in \mathcal{A}} \pi_\theta(a \mid s)}_{=\,1} = b(s) \cdot \mathbf{0} = \mathbf{0} \qquad \blacksquare
\end{aligned}$$
"""
    # 1. Word HTML & Previews: bare superscript -> <sup>a,*</sup>, no redundant <m:box>, no leaked **
    w_res = convert_content(edge_md, TargetFormat.WORD)
    assert w_res.formula_report.failed == 0, f"Unexpected formula failures: {w_res.formula_report.errors}"
    assert "<mtable" in w_res.preview_html, "aligned formula did not render as MathML mtable"
    assert "<m:m>" in w_res.clipboard_html, "aligned formula did not convert to OMML <m:m>"
    assert 'class="fp-math-error"' not in w_res.preview_html, "preview contains formula conversion error"
    assert "<sup>a,*</sup>" in w_res.clipboard_html, "Bare superscript not converted to <sup>"
    assert "<m:box>" not in w_res.clipboard_html, "Redundant <m:box> still present in OMML"
    assert "**" not in w_res.preview_html, "Source preview leaked **"
    assert "**" not in w_res.office_preview_html, "Word preview leaked **"
    assert "**" not in w_res.clipboard_html, "Word clipboard HTML leaked **"
    p_res = convert_content(edge_md, TargetFormat.PPT)
    assert "**" not in p_res.office_preview_html, "PPT preview leaked **"

    # 2. Excel: strictly tables only (no table in edge_md -> empty clipboard)
    x_res = convert_content(edge_md, TargetFormat.EXCEL)
    assert x_res.table_count == 0
    assert x_res.clipboard_html == "" and x_res.clipboard_text == ""

    # 3. DOCX & PPTX export checks
    with tempfile.TemporaryDirectory() as td:
        docx_path = export_result(w_res, Path(td) / "edge.docx")
        with zipfile.ZipFile(docx_path) as z:
            dxml = z.read("word/document.xml").decode("utf-8")
            assert "superscript" in dxml, "DOCX missing native superscript"
            assert "`L3-7`" not in dxml and "L3-7" in dxml, "DOCX kept backticks inside bold"
            assert "ListBullet" in dxml or "List Bullet" in dxml, "DOCX missing bullet inside blockquote"
            assert "w:pBdr" in dxml, "DOCX missing horizontal rule border"
            assert "**" not in dxml, "DOCX leaked ** across inline math"
            assert "<m:box>" not in dxml, "DOCX OMML still has redundant <m:box>"

        pptx_path = export_result(w_res, Path(td) / "edge.pptx")
        with zipfile.ZipFile(pptx_path) as z:
            slides = [n for n in z.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")]
            pxml = "".join(z.read(s).decode("utf-8") for s in slides)
            assert 'baseline="30000"' in pxml, "PPTX missing native superscript"
            assert "`L3-7`" not in pxml and "L3-7" in pxml, "PPTX kept backticks inside bold"
            assert "• 全文严格" in pxml, "PPTX missing bullet inside blockquote"
            assert "---" not in pxml, "PPTX rendered raw --- instead of line"
            assert "**" not in pxml, "PPTX leaked ** across inline math"
            assert "<m:box>" not in pxml, "PPTX OMML still has redundant <m:box>"

    # 4. Preview selection direct copy (Ctrl+C from preview -> Office OMML / clean Excel table)
    sel_html = '<p>能量公式：<span class="fp-math-inline"><math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mi>E</mi><mo>=</mo><mi>m</mi><msup><mi>c</mi><mn>2</mn></msup></mrow></math></span></p>'
    office_sel_html, office_sel_txt = convert_preview_selection_to_office_html(sel_html, TargetFormat.WORD)
    assert "http://schemas.microsoft.com/office/2004/12/omml" in office_sel_html
    assert "<!--[if gte msEquation 12]><m:oMath>" in office_sel_html
    assert "<m:box>" not in office_sel_html

    xl_sel_html = '<table class="xl-grid"><tr><th class="xl-corner"></th><th class="xl-col">A</th><th class="xl-col">B</th></tr><tr><th class="xl-row">1</th><td class="xl-header-cell">名称</td><td class="xl-header-cell">值</td></tr><tr><th class="xl-row">2</th><td class="xl-cell">lr</td><td class="xl-cell">3e-4</td></tr></table>'
    xl_out_html, xl_out_tsv = convert_preview_selection_to_office_html(xl_sel_html, TargetFormat.EXCEL)
    assert "xl-col" not in xl_out_html and "xl-row" not in xl_out_html
    assert "名称\t值" in xl_out_tsv and "lr\t3e-4" in xl_out_tsv

    # 5. Table with |Q|, |\Sigma|, |\Delta| inside inline math must NOT split into extra columns
    pipe_table_md = r"""| 符号 | 形状 / 域 | 含义 |
| --- | --- | --- |
| $\mathbf{p}_t = sg_\theta(s_t)$ | $\Delta^{|\Sigma|}$（行向量） | 神经符号接地器输出的符号概率分布 |
| $\mathbf{M}_t[i]$ | $\{0, 1\}^{|Q| \times |Q|}$ | 符号 $i \in \Sigma$ 对应的行随机转移矩阵 |
| $y_t \in \{0, \dots, |\Delta|-1\}$ | 标量类别索引 | 时刻 $t$ 环境返回的真实奖励档位 |
"""
    from src.core.table_parser import extract_markdown_tables

    parsed_tbls = extract_markdown_tables(pipe_table_md)
    assert len(parsed_tbls) == 1
    assert all(len(r) == 3 for r in parsed_tbls[0]), f"Expected 3 cols, got {[len(r) for r in parsed_tbls[0]]}"
    assert parsed_tbls[0][2][1] == r"$\{0, 1\}^{|Q| \times |Q|}$"
    pt_res = convert_content(pipe_table_md, TargetFormat.WORD)
    assert pt_res.formula_report.failed == 0
    with tempfile.TemporaryDirectory() as td:
        p_out = export_result(pt_res, Path(td) / "pipe_table.pptx")
        d_out = export_result(pt_res, Path(td) / "pipe_table.docx")
        with zipfile.ZipFile(p_out) as z:
            s_xml = z.read("ppt/slides/slide1.xml").decode("utf-8")
            assert r"$\Delta^{" not in s_xml, "PPTX table split inline math on |"
        with zipfile.ZipFile(d_out) as z:
            d_xml = z.read("word/document.xml").decode("utf-8")
            assert r"$\Delta^{" not in d_xml, "DOCX table split inline math on |"

    print("[OK] All user feedback edge cases + pipe-in-math table + preview selection copy passed cleanly")


def test_gui_instantiation() -> None:
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from src.ui.main_window import MainWindow

    app = QApplication.instance() or QApplication([])
    win = MainWindow()
    assert win._current_result is not None
    assert win._current_result.formula_report.omml_success == 5
    fname = win._build_export_filename(".docx")
    assert fname == "FPout_神经网络反向传播核心.docx", f"Unexpected export filename: {fname}"
    assert win._btn_copy.isEnabled()
    assert win._btn_view_office.text() == "Word 预览"
    win._on_target_changed(TargetFormat.WPS_WORD)
    assert win._btn_view_office.text() == "WPS 文字 预览"
    win._on_target_changed(TargetFormat.PPT)
    assert win._btn_view_office.text() == "PowerPoint 预览"
    assert not win._btn_copy.isEnabled()
    assert win._btn_copy.text() == "待开发，请导出"
    win._on_target_changed(TargetFormat.WORD)
    assert win._btn_view_office.text() == "Word 预览"
    assert win._btn_copy.isEnabled()
    assert win._btn_copy.text() == "复制输出内容"
    # Verify repeated show_toast calls do not grow the toast size
    win.show_toast("已复制内容")
    first_size = (win._toast_label.width(), win._toast_label.height())
    for _ in range(5):
        win.show_toast("已复制内容")
    assert (win._toast_label.width(), win._toast_label.height()) == first_size, "Toast grew across calls!"
    from src.ui.help_dialog import HelpDialog

    dlg_light = HelpDialog(win, dark=False)
    dlg_dark = HelpDialog(win, dark=True)
    dlg_light.close()
    dlg_dark.close()
    win.close()
    print("[OK] PySide6 MainWindow & HelpDialog instantiated & verified cleanly")


if __name__ == "__main__":
    test_all_targets()
    test_html_katex_recovery()
    test_cf_html_and_exporters()
    test_edge_cases_from_user_feedback()
    test_gui_instantiation()
    print("ALL_TESTS_PASSED")
