"""Main conversion pipeline from AI Markdown/HTML to Office formats."""

from __future__ import annotations

import re
import time
from dataclasses import dataclass
from html import escape

from bs4 import BeautifulSoup
from markdown_it import MarkdownIt

from .math_engine import (
    OMML_HTML_NS,
    latex_to_omml,
    mathml_to_omml,
    parse_simple_script_formula,
    wrap_omml_for_office_html,
)
from .models import ConversionOptions, ConversionResult, FormulaReport, TargetFormat
from .normalizer import normalize_ai_markdown
from .table_parser import extract_markdown_tables, tables_to_excel_html, tables_to_tsv


@dataclass
class _FormulaToken:
    placeholder: str
    latex: str
    is_block: bool
    mathml: str = ""
    omml: str = ""
    simple_script: tuple[str, str] | None = None
    error: str = ""


_MD_PARSER = MarkdownIt("commonmark", {"html": True, "breaks": True, "linkify": False}).enable(
    ["table", "strikethrough"]
)


def convert_content(
    raw_text: str,
    target: TargetFormat,
    options: ConversionOptions | None = None,
) -> ConversionResult:
    """Convert raw AI Markdown/LaTeX text for the selected Office target."""
    t0 = time.perf_counter()
    opts = options or ConversionOptions()
    warnings: list[str] = []

    normalized = normalize_ai_markdown(
        raw_text,
        fix_latex_delimiters=opts.fix_latex_delimiters,
        fix_inline_spaces=opts.fix_inline_spaces,
    )

    tables = extract_markdown_tables(normalized)
    table_count = len(tables)

    # Spreadsheet targets: strictly extract Markdown tables only
    if target.is_spreadsheet:
        if tables:
            excel_html = tables_to_excel_html(tables, keep_format=opts.keep_table_format)
            tsv_text = tables_to_tsv(tables)
            preview_body = _extract_fragment(excel_html)
            office_excel_preview = _build_excel_office_preview(tables, dark=False)
        else:
            warnings.append("未检测到 Markdown 表格（Excel 模式仅识别表格，已忽略普通正文）")
            excel_html = ""
            tsv_text = ""
            preview_body = (
                '<p style="color:#64748b;text-align:center;padding:36px 0;">'
                "当前输入内容中未检测到表格（Excel / WPS 表格模式仅识别表格）</p>"
            )
            office_excel_preview = _build_excel_empty_preview()

        elapsed_ms = (time.perf_counter() - t0) * 1000.0
        return ConversionResult(
            target=target,
            normalized_markdown=normalized,
            clipboard_html=excel_html,
            clipboard_text=tsv_text,
            preview_html=_build_preview_document(preview_body, target=target),
            office_preview_html=office_excel_preview,
            formula_report=FormulaReport(),
            table_count=table_count,
            elapsed_ms=elapsed_ms,
            warnings=warnings,
        )

    # Document & Presentation targets: extract formulas before Markdown rendering
    protected_md, tokens, report = _extract_and_convert_formulas(normalized)

    rendered_html = _fix_cjk_bold_html(_MD_PARSER.render(protected_md))

    # Build preview HTML (uses clean Presentation MathML for browser/WebEngine rendering)
    preview_body = _inject_preview_formulas(rendered_html, tokens)

    # Build Office clipboard HTML tailored to target app
    office_body = _inject_office_formulas(rendered_html, tokens, target=target, options=opts)
    office_body = _style_office_html_body(office_body, target=target, options=opts)
    clipboard_html = _wrap_office_html_document(office_body, target=target, options=opts)

    # Build true-to-export Office preview (Word A4 page / PPT 16:9 slides)
    if target.is_presentation:
        office_preview_html = _build_ppt_office_preview(normalized, tokens, protected_md)
    else:
        office_preview_html = _build_word_office_preview(preview_body)

    if target.is_presentation:
        warnings.append("PPT 直接复制功能待开发，请点击右上角「导出文件」生成原生 .pptx")

    elapsed_ms = (time.perf_counter() - t0) * 1000.0
    return ConversionResult(
        target=target,
        normalized_markdown=normalized,
        clipboard_html=clipboard_html,
        clipboard_text=normalized,
        preview_html=_build_preview_document(preview_body, target=target),
        office_preview_html=office_preview_html,
        formula_report=report,
        table_count=table_count,
        elapsed_ms=elapsed_ms,
        warnings=warnings,
    )


def _extract_and_convert_formulas(markdown: str) -> tuple[str, list[_FormulaToken], FormulaReport]:
    """Safely extract block ($$...$$) and inline ($...$) formulas outside code blocks."""
    tokens: list[_FormulaToken] = []
    report = FormulaReport()

    # Protect fenced code blocks and inline code first
    code_placeholders: list[tuple[str, str]] = []

    def _protect_code(m: re.Match[str]) -> str:
        key = f"FPCODEBLOCK{len(code_placeholders)}END"
        code_placeholders.append((key, m.group(0)))
        return key

    working = re.sub(r"(^|\n)(```[\s\S]*?```|~~~[\s\S]*?~~~)", lambda m: m.group(1) + _protect_code(m), markdown)
    working = re.sub(r"`[^`\n]+`", _protect_code, working)

    # 1. Extract display formulas: $$...$$
    def _replace_block(m: re.Match[str]) -> str:
        latex = m.group(1).strip()
        if not latex:
            return m.group(0)
        idx = len(tokens)
        placeholder = f"FPMATHBLOCK{idx}END"
        tok = _FormulaToken(placeholder=placeholder, latex=latex, is_block=True)
        _convert_token(tok, report)
        tokens.append(tok)
        return f"\n\n{placeholder}\n\n"

    working = re.sub(r"\$\$([\s\S]+?)\$\$", _replace_block, working)

    # 2. Extract inline formulas: $...$ (single line, not escaped, not currency)
    def _replace_inline(m: re.Match[str]) -> str:
        latex = m.group(1).strip()
        if not latex or "\n" in latex:
            return m.group(0)
        # Skip simple currency like "$5" or "$100"
        if re.fullmatch(r"\d+(?:[.,]\d+)?", latex):
            return m.group(0)
        idx = len(tokens)
        placeholder = f"FPMATHINLINE{idx}END"
        tok = _FormulaToken(placeholder=placeholder, latex=latex, is_block=False)
        _convert_token(tok, report)
        tokens.append(tok)
        return placeholder

    working = re.sub(r"(?<!\\)\$([^\$\n]+?)(?<!\\)\$", _replace_inline, working)

    # Restore protected code
    for key, original in reversed(code_placeholders):
        working = working.replace(key, original)

    return working, tokens, report


def _convert_token(tok: _FormulaToken, report: FormulaReport) -> None:
    report.total += 1
    if tok.is_block:
        report.block_count += 1
    else:
        report.inline_count += 1
        script = parse_simple_script_formula(tok.latex)
        if script is not None:
            tok.simple_script = script
            report.omml_success += 1
            return

    try:
        mathml, omml = latex_to_omml(tok.latex, display=tok.is_block, for_ooxml_file=False)
        tok.mathml = mathml
        tok.omml = omml
        report.omml_success += 1
    except Exception as exc:
        tok.error = str(exc)
        report.failed += 1
        report.errors.append(f"{tok.latex[:40]}: {exc}")


def _fix_cjk_bold_html(html: str) -> str:
    """Fix CommonMark flanking-delimiter edge cases where **...** adjacent to CJK punctuation
    (like **$10^3$ 倍（上千倍）**与...) was left as literal ** in rendered HTML, skipping <pre>/<code>.
    """
    if "**" not in html:
        return html

    protected_code: list[str] = []

    def _save(m: re.Match[str]) -> str:
        protected_code.append(m.group(0))
        return f"\x00PRECODE{len(protected_code) - 1}\x00"

    working = re.sub(r"<pre[\s\S]*?</pre>|<code[\s\S]*?</code>", _save, html, flags=re.IGNORECASE)
    working = re.sub(r"\*\*(?=\S)([^*\n]+?(?:\*(?!\*)[^*\n]+?)*)(?<=\S)\*\*", r"<strong>\1</strong>", working)

    for idx, orig in enumerate(protected_code):
        working = working.replace(f"\x00PRECODE{idx}\x00", orig)
    return working


def _inject_preview_formulas(html: str, tokens: list[_FormulaToken]) -> str:
    result = html
    for tok in tokens:
        if tok.simple_script is not None:
            tag, text = tok.simple_script
            replacement = f"<{tag}>{escape(text)}</{tag}>"
        elif tok.mathml:
            if tok.is_block:
                replacement = f'<div class="fp-math-block">{tok.mathml}</div>'
            else:
                replacement = f'<span class="fp-math-inline">{tok.mathml}</span>'
        else:
            err_title = escape(tok.error, quote=True)
            replacement = (
                f'<span class="fp-math-error" title="{err_title}">'
                f"{escape(tok.latex)}</span>"
            )
        result = result.replace(f"<p>{tok.placeholder}</p>", replacement)
        result = result.replace(tok.placeholder, replacement)
    return result


def _inject_office_formulas(
    html: str,
    tokens: list[_FormulaToken],
    *,
    target: TargetFormat,
    options: ConversionOptions,
) -> str:
    result = html
    table_ranges = _find_table_ranges(result) if (target == TargetFormat.PPT and options.ppt_skip_table_omml) else []
    use_mathml_fallback = target in (TargetFormat.WPS_WORD, TargetFormat.WPS_PPT)

    for tok in tokens:
        pos = result.find(tok.placeholder)
        in_table = any(s <= pos <= e for s, e in table_ranges) if (pos != -1 and table_ranges) else False

        if tok.simple_script is not None:
            tag, text = tok.simple_script
            replacement = f"<{tag}>{escape(text)}</{tag}>"
        elif tok.omml and not in_table:
            wrapped = wrap_omml_for_office_html(
                tok.omml,
                is_block=tok.is_block,
                mathml_fallback=tok.mathml,
                plain_fallback=tok.latex,
                use_mathml_fallback=use_mathml_fallback,
            )
            if tok.is_block:
                replacement = f'<p style="text-align:center;margin:10pt 0;line-height:1.5;">{wrapped}</p>'
            else:
                replacement = wrapped
        elif tok.mathml:
            replacement = tok.mathml
        else:
            replacement = escape(tok.latex)

        result = result.replace(f"<p>{tok.placeholder}</p>", replacement)
        result = result.replace(tok.placeholder, replacement)
    return result


def _find_table_ranges(html: str) -> list[tuple[int, int]]:
    return [(m.start(), m.end()) for m in re.finditer(r"<table[\s\S]*?</table>", html, re.IGNORECASE)]


def _style_office_html_body(body: str, *, target: TargetFormat, options: ConversionOptions) -> str:
    """Apply clean inline styles so Word / PowerPoint / WPS preserve layout & spacing."""
    is_ppt = target.is_presentation
    h1_size = "20pt" if is_ppt else "18pt"
    h2_size = "17pt" if is_ppt else "14pt"
    h3_size = "15pt" if is_ppt else "12.5pt"
    p_size = "14pt" if is_ppt else f"{options.font_size_pt}pt"
    code_size = "13pt" if is_ppt else "10pt"
    p_margin = "5pt 0" if is_ppt else "6pt 0"

    replacements = [
        ("<h1>", f'<h1 style="font-size:{h1_size};font-weight:bold;margin:12pt 0 6pt 0;line-height:1.35;color:#0f172a;">'),
        ("<h2>", f'<h2 style="font-size:{h2_size};font-weight:bold;margin:10pt 0 5pt 0;line-height:1.35;color:#1e293b;">'),
        ("<h3>", f'<h3 style="font-size:{h3_size};font-weight:bold;margin:8pt 0 4pt 0;line-height:1.35;color:#334155;">'),
        ("<p>", f'<p style="margin:{p_margin};line-height:1.55;font-size:{p_size};">'),
        ("<ul>", '<ul style="margin:6pt 0;padding-left:20pt;line-height:1.5;">'),
        ("<ol>", '<ol style="margin:6pt 0;padding-left:20pt;line-height:1.5;">'),
        ("<li>", '<li style="margin:3pt 0;">'),
        (
            "<table>",
            '<table style="border-collapse:collapse;width:100%;margin:10pt 0;border:1px solid #cbd5e1;font-size:10.5pt;">',
        ),
        (
            "<th>",
            '<th style="border:1px solid #cbd5e1;background:#f1f5f9;padding:6pt 8pt;font-weight:bold;text-align:left;">',
        ),
        (
            "<td>",
            '<td style="border:1px solid #cbd5e1;padding:6pt 8pt;">',
        ),
        (
            "<pre><code>",
            '<pre style="background:#f8fafc;border:1px solid #e2e8f0;padding:8pt 10pt;margin:8pt 0;font-family:Consolas,monospace;font-size:9.5pt;line-height:1.45;"><code>',
        ),
        (
            "<code>",
            f'<code style="background:#f1f5f9;padding:1pt 4pt;font-family:Consolas,monospace;font-size:{code_size};">',
        ),
        (
            "<blockquote>",
            '<blockquote style="border-left:3pt solid #3b82f6;background:#f8fafc;padding:6pt 10pt;color:#475569;margin:8pt 0;">',
        ),
    ]
    for old, new in replacements:
        body = body.replace(old, new)
    return body


def _wrap_office_html_document(
    body_content: str,
    *,
    target: TargetFormat,
    options: ConversionOptions,
) -> str:
    font_size = options.ppt_font_size_pt if target.is_presentation else options.font_size_pt
    return (
        '<html xmlns:o="urn:schemas-microsoft-com:office:office"\n'
        'xmlns:w="urn:schemas-microsoft-com:office:word"\n'
        f'xmlns:m="{OMML_HTML_NS}"\n'
        'xmlns="http://www.w3.org/TR/REC-html40">\n'
        "<head>\n"
        '<meta http-equiv="Content-Type" content="text/html; charset=utf-8">\n'
        '<meta name="Generator" content="FormulaPaste">\n'
        "</head>\n"
        f'<body lang="zh-CN" style="font-family:{options.font_family};font-size:{font_size}pt;line-height:1.55;">\n'
        "<!--StartFragment-->\n"
        f"{body_content}\n"
        "<!--EndFragment-->\n"
        "</body>\n"
        "</html>"
    )


def _extract_fragment(html: str) -> str:
    m = re.search(r"<!--StartFragment-->([\s\S]*?)<!--EndFragment-->", html)
    return m.group(1) if m else html


def _build_preview_document(body_html: str, *, target: TargetFormat, dark: bool = False) -> str:
    """Wrap preview body HTML in a clean, readable stylesheet for WebEngine/TextBrowser."""
    bg = "#14161a" if dark else "#ffffff"
    fg = "#e5e7eb" if dark else "#1f2937"
    muted = "#9ca3af" if dark else "#6b7280"
    border = "#2d333b" if dark else "#e5e7eb"
    code_bg = "#1e2228" if dark else "#f8fafc"
    th_bg = "#1f242c" if dark else "#f1f5f9"
    accent = "#3b82f6"

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<style>
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    padding: 20px 24px;
    background: {bg};
    color: {fg};
    font-family: "Microsoft YaHei UI", "Segoe UI", -apple-system, sans-serif;
    font-size: 14.5px;
    line-height: 1.7;
    word-wrap: break-word;
  }}
  h1, h2, h3, h4 {{ margin: 1.1em 0 0.5em; line-height: 1.35; font-weight: 600; }}
  h1 {{ font-size: 1.55em; border-bottom: 1px solid {border}; padding-bottom: 0.3em; }}
  h2 {{ font-size: 1.3em; }}
  h3 {{ font-size: 1.12em; }}
  p {{ margin: 0.55em 0; }}
  ul, ol {{ padding-left: 1.5em; margin: 0.5em 0; }}
  li {{ margin: 0.25em 0; }}
  blockquote {{
    margin: 0.8em 0;
    padding: 0.4em 1em;
    border-left: 3px solid {accent};
    color: {muted};
    background: {code_bg};
    border-radius: 0 6px 6px 0;
  }}
  pre {{
    background: {code_bg};
    border: 1px solid {border};
    border-radius: 8px;
    padding: 12px 14px;
    overflow-x: auto;
    font-family: "Cascadia Code", Consolas, monospace;
    font-size: 13px;
    line-height: 1.5;
  }}
  code {{
    background: {code_bg};
    padding: 2px 5px;
    border-radius: 4px;
    font-family: "Cascadia Code", Consolas, monospace;
    font-size: 0.92em;
  }}
  pre code {{ background: transparent; padding: 0; }}
  table {{
    border-collapse: collapse;
    width: 100%;
    margin: 12px 0;
    font-size: 13.5px;
  }}
  th, td {{
    border: 1px solid {border};
    padding: 7px 10px;
    text-align: left;
  }}
  th {{ background: {th_bg}; font-weight: 600; }}
  .fp-math-block {{
    display: flex;
    justify-content: center;
    margin: 14px 0;
    padding: 10px 14px;
    background: {code_bg};
    border-radius: 8px;
    overflow-x: auto;
  }}
  .fp-math-inline {{
    display: inline-block;
    padding: 0 2px;
  }}
  .fp-math-error {{
    color: #ef4444;
    background: rgba(239, 68, 68, 0.12);
    border-bottom: 1px dashed #ef4444;
    padding: 1px 4px;
    border-radius: 4px;
    font-family: Consolas, monospace;
  }}
  math {{
    font-family: "Cambria Math", "STIX Two Math", "Latin Modern Math", serif;
    font-size: 1.06em;
  }}
</style>
</head>
<body>
{body_html}
</body>
</html>"""


def convert_preview_selection_to_office_html(
    selected_html: str,
    target: TargetFormat,
    options: ConversionOptions | None = None,
) -> tuple[str, str]:
    """Convert an HTML fragment selected by the user in the preview pane into
    Office-compatible CF_HTML (with OMML equations) and clean plain text.
    """
    opts = options or ConversionOptions()
    soup = BeautifulSoup(selected_html, "lxml")

    # Remove preview-only chrome (slide badges, Excel row/col headers & sheet tabs)
    for junk in soup.select(".ppt-badge, .xl-tab, .xl-corner, .xl-col, .xl-row"):
        junk.decompose()

    # Spreadsheet target: strip empty header row if column letters were removed
    if target.is_spreadsheet:
        for tr in list(soup.find_all("tr")):
            if not tr.find(["td", "th"]):
                tr.decompose()
        body_inner = "".join(str(c) for c in (soup.body.children if soup.body else soup.children))
        plain_rows: list[str] = []
        for tr in soup.find_all("tr"):
            cells = [c.get_text(" ", strip=True) for c in tr.find_all(["th", "td"])]
            if cells:
                plain_rows.append("\t".join(cells))
        html_doc = (
            '<html><head><meta http-equiv="Content-Type" content="text/html; charset=utf-8"></head>'
            f"<body><!--StartFragment-->{body_inner}<!--EndFragment--></body></html>"
        )
        return html_doc, "\n".join(plain_rows)

    # Convert every <math> element in the selection into Office OMML conditional comments
    use_mathml_fallback = target in (TargetFormat.WPS_WORD, TargetFormat.WPS_PPT)
    omml_slots: list[tuple[str, str]] = []

    for math_tag in list(soup.find_all("math")):
        is_block = (
            math_tag.get("display") == "block"
            or math_tag.find_parent(class_="fp-math-block") is not None
        )
        mathml_str = str(math_tag)
        plain_fallback = math_tag.get_text()
        try:
            omml = mathml_to_omml(mathml_str, for_ooxml_file=False)
            wrapped = wrap_omml_for_office_html(
                omml,
                is_block=is_block,
                mathml_fallback=mathml_str,
                plain_fallback=plain_fallback,
                use_mathml_fallback=use_mathml_fallback,
            )
        except Exception:
            wrapped = mathml_str

        slot_key = f"FPSELOMML{len(omml_slots)}END"
        omml_slots.append((slot_key, wrapped))

        parent_block = math_tag.find_parent(class_="fp-math-block")
        if parent_block is not None:
            new_p = soup.new_tag("p")
            new_p["style"] = "text-align:center;margin:8pt 0;line-height:1.5;"
            new_p.string = slot_key
            parent_block.replace_with(new_p)
        else:
            math_tag.replace_with(slot_key)

    # Unwrap decorative preview wrappers while keeping semantic content
    for wrapper in list(soup.select(".word-page, .ppt-slide, .ppt-body, .fp-math-inline, .word-quote, .ppt-quote")):
        wrapper.unwrap()
    for title_div in list(soup.select(".ppt-title")):
        title_div.name = "h1"
        title_div.attrs.clear()

    # Strip preview CSS classes so Office uses clean inline styles
    for tag in soup.find_all(True):
        if "class" in tag.attrs:
            del tag.attrs["class"]

    body_inner = "".join(str(c) for c in (soup.body.children if soup.body else soup.children))
    body_inner = _style_office_html_body(body_inner, target=target, options=opts)

    for slot_key, wrapped in omml_slots:
        body_inner = body_inner.replace(slot_key, wrapped)

    office_html = _wrap_office_html_document(body_inner, target=target, options=opts)
    plain_text = soup.get_text("\n", strip=True)
    return office_html, plain_text


def render_preview_html_for_theme(preview_html: str, *, dark: bool) -> str:
    """Re-skin an already converted source preview HTML document for light/dark mode."""
    m = re.search(r"<body>([\s\S]*?)</body>", preview_html, re.IGNORECASE)
    body = m.group(1) if m else preview_html
    return _build_preview_document(body, target=TargetFormat.WORD, dark=dark)


def render_office_preview_for_theme(office_html: str, *, dark: bool) -> str:
    """Adjust the outer canvas backdrop of the realistic Office preview for light/dark mode."""
    canvas_bg = "#1b1f27" if dark else "#e9edf2"
    return re.sub(
        r"(--fp-canvas-bg:\s*)#[0-9a-fA-F]{6}",
        rf"\g<1>{canvas_bg}",
        office_html,
    )


def _build_word_office_preview(body_html: str) -> str:
    """Realistic Word / WPS Writer A4 paper preview matching actual export/paste output."""
    # Remove decorative markdown blockquote card; Word/DOCX renders blockquote as plain text/indented paragraph
    cleaned = body_html.replace("<blockquote>", '<div class="word-quote">').replace("</blockquote>", "</div>")
    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<style>
  :root {{ --fp-canvas-bg: #e9edf2; }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    padding: 20px;
    background: var(--fp-canvas-bg);
    font-family: "Microsoft YaHei", "Calibri", sans-serif;
    display: flex;
    justify-content: center;
  }}
  .word-page {{
    width: 100%;
    max-width: 720px;
    min-height: 520px;
    background: #ffffff;
    color: #000000;
    padding: 38px 46px;
    box-shadow: 0 2px 12px rgba(15, 23, 42, 0.12);
    border: 1px solid #d1d5db;
    font-size: 11pt;
    line-height: 1.55;
  }}
  h1 {{ font-size: 18pt; font-weight: bold; margin: 12pt 0 6pt 0; color: #000000; border: none; }}
  h2 {{ font-size: 14pt; font-weight: bold; margin: 10pt 0 5pt 0; color: #000000; }}
  h3 {{ font-size: 12.5pt; font-weight: bold; margin: 8pt 0 4pt 0; color: #000000; }}
  p {{ margin: 5pt 0; }}
  ul, ol {{ margin: 5pt 0; padding-left: 20pt; }}
  li {{ margin: 2pt 0; }}
  .word-quote {{ margin: 5pt 0; color: #000000; }}
  .word-quote p {{ margin: 4pt 0; }}
  pre {{
    font-family: Consolas, monospace;
    font-size: 9.5pt;
    margin: 6pt 0;
    padding: 6pt 8pt;
    background: #f9fafb;
    border: 1px solid #e5e7eb;
    white-space: pre-wrap;
  }}
  code {{
    font-family: Consolas, monospace;
    font-size: 10pt;
  }}
  table {{
    border-collapse: collapse;
    width: 100%;
    margin: 8pt 0;
    font-size: 10.5pt;
  }}
  th, td {{
    border: 1px solid #cbd5e1;
    padding: 5pt 8pt;
    text-align: left;
    color: #1e293b;
  }}
  th {{ font-weight: bold; background: #f1f5f9; color: #0f172a; }}
  .fp-math-block {{
    display: flex;
    justify-content: center;
    margin: 8pt 0;
    padding: 2pt 0;
    background: transparent;
  }}
  .fp-math-inline {{ display: inline-block; }}
  .fp-math-error {{ color: #dc2626; font-family: Consolas, monospace; }}
  math {{
    font-family: "Cambria Math", "STIX Two Math", serif;
    font-size: 11.5pt;
  }}
</style>
</head>
<body>
  <div class="word-page">{cleaned}</div>
</body>
</html>"""


def _build_ppt_office_preview(
    normalized_md: str,
    tokens: list[_FormulaToken],
    protected_md: str,
) -> str:
    """Realistic 16:9 PowerPoint / WPS Presentation slide-by-slide preview matching export_pptx."""
    # Split protected markdown into slides by H1/H2 headings (same rule as exporter.export_pptx)
    lines = protected_md.splitlines()
    slides: list[tuple[str, list[str]]] = []
    cur_title = "FormulaPaste 演示文稿"
    cur_lines: list[str] = []

    for line in lines:
        m = re.match(r"^(#{1,2})\s+(.+)$", line.strip())
        if m:
            if cur_lines:
                slides.append((cur_title, cur_lines))
                cur_lines = []
            cur_title = m.group(2).strip()
        else:
            cur_lines.append(line)

    if cur_lines or not slides:
        slides.append((cur_title, cur_lines))

    slide_cards: list[str] = []
    for idx, (title, body_lines) in enumerate(slides, start=1):
        body_md = "\n".join(body_lines).strip()
        body_html = _fix_cjk_bold_html(_MD_PARSER.render(body_md)) if body_md else ""
        body_html = _inject_preview_formulas(body_html, tokens)
        title_html = _inject_preview_formulas(escape(title), tokens)
        # Strip blockquote decorative box so it reflects actual PPTX plain paragraph output
        body_html = body_html.replace("<blockquote>", '<div class="ppt-quote">').replace("</blockquote>", "</div>")
        slide_cards.append(
            f'<div class="ppt-slide">'
            f'  <div class="ppt-badge">幻灯片 {idx} / {len(slides)} · 16:9 导出预览</div>'
            f'  <div class="ppt-title">{title_html}</div>'
            f'  <div class="ppt-body">{body_html}</div>'
            f"</div>"
        )

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<style>
  :root {{ --fp-canvas-bg: #e9edf2; }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    padding: 18px;
    background: var(--fp-canvas-bg);
    font-family: "Microsoft YaHei", sans-serif;
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 18px;
  }}
  .ppt-slide {{
    width: 100%;
    max-width: 720px;
    aspect-ratio: 16 / 9;
    background: #ffffff;
    color: #000000;
    border: 1px solid #cbd5e1;
    box-shadow: 0 3px 14px rgba(15, 23, 42, 0.12);
    padding: 26px 34px 20px 34px;
    position: relative;
    overflow: auto;
  }}
  .ppt-badge {{
    position: absolute;
    top: 8px;
    right: 12px;
    font-size: 10.5px;
    color: #64748b;
  }}
  .ppt-title {{
    font-size: 20px;
    font-weight: 700;
    color: #000000;
    margin-bottom: 14px;
    line-height: 1.3;
  }}
  .ppt-body {{
    font-size: 13.5px;
    line-height: 1.6;
    color: #111827;
  }}
  .ppt-body p {{ margin: 6px 0; }}
  .ppt-body h3, .ppt-body h4 {{ font-size: 15px; font-weight: 700; margin: 8px 0 4px; }}
  .ppt-body ul, .ppt-body ol {{ margin: 6px 0; padding-left: 20px; }}
  .ppt-body li {{ margin: 3px 0; }}
  .ppt-quote {{ margin: 6px 0; color: #111827; }}
  .ppt-body pre {{
    font-family: Consolas, monospace;
    font-size: 11.5px;
    background: #f8fafc;
    padding: 6px 8px;
    border: 1px solid #e2e8f0;
    white-space: pre-wrap;
  }}
  .ppt-body code {{ font-family: Consolas, monospace; font-size: 12.5px; }}
  .ppt-body table {{
    border-collapse: collapse;
    width: 100%;
    margin: 10px 0;
    font-size: 12px;
  }}
  .ppt-body th, .ppt-body td {{
    border: 1px solid #94a3b8;
    padding: 5px 8px;
    text-align: left;
  }}
  .ppt-body th {{ font-weight: 700; background: #f1f5f9; }}
  .fp-math-block {{
    display: flex;
    justify-content: flex-start;
    margin: 8px 0;
    padding: 0;
    background: transparent;
  }}
  .fp-math-inline {{ display: inline-block; }}
  .fp-math-error {{ color: #dc2626; font-family: Consolas, monospace; }}
  math {{
    font-family: "Cambria Math", "STIX Two Math", serif;
    font-size: 14.5px;
  }}
</style>
</head>
<body>
{"".join(slide_cards)}
</body>
</html>"""


def _format_excel_preview_cell(cell: str) -> str:
    """Format a Markdown cell cleanly for Excel preview without literal regex backrefs."""
    s = escape(cell)
    s = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s)
    s = re.sub(r"__(.+?)__", r"<b>\1</b>", s)
    s = re.sub(r"`([^`]+)`", r'<span style="font-family:Consolas,monospace">\1</span>', s)
    s = re.sub(r"~~(.+?)~~", r"<s>\1</s>", s)
    s = re.sub(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)", r"<i>\1</i>", s)
    return s


def _build_excel_office_preview(tables: list[list[list[str]]], *, dark: bool = False) -> str:
    """Realistic Excel / WPS Spreadsheet grid preview with column letters and row numbers."""
    sheets_html: list[str] = []
    for s_idx, table in enumerate(tables, start=1):
        col_count = max((len(r) for r in table), default=1)
        col_headers = "".join(f'<th class="xl-col">{_col_letter(c)}</th>' for c in range(col_count))
        rows_html = [f'<tr><th class="xl-corner"></th>{col_headers}</tr>']
        for r_idx, row in enumerate(table, start=1):
            cls = "xl-header-cell" if r_idx == 1 else "xl-cell"
            cells = "".join(f'<td class="{cls}">{_format_excel_preview_cell(cell)}</td>' for cell in row)
            rows_html.append(f'<tr><th class="xl-row">{r_idx}</th>{cells}</tr>')
        sheets_html.append(
            f'<div class="xl-sheet">'
            f'  <div class="xl-tab">Table_{s_idx}</div>'
            f'  <table class="xl-grid">{"".join(rows_html)}</table>'
            f"</div>"
        )

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<style>
  :root {{ --fp-canvas-bg: #e9edf2; }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    padding: 18px;
    background: var(--fp-canvas-bg);
    font-family: "Microsoft YaHei", "Calibri", sans-serif;
  }}
  .xl-sheet {{
    background: #ffffff;
    border: 1px solid #cbd5e1;
    box-shadow: 0 2px 10px rgba(15, 23, 42, 0.08);
    margin-bottom: 16px;
    overflow-x: auto;
  }}
  .xl-tab {{
    background: #f1f5f9;
    color: #1e293b;
    font-size: 11.5px;
    font-weight: 600;
    padding: 5px 12px;
    border-bottom: 1px solid #cbd5e1;
  }}
  .xl-grid {{ border-collapse: collapse; width: 100%; font-size: 12.5px; color: #000000; }}
  .xl-corner, .xl-col, .xl-row {{
    background: #f3f4f6;
    color: #4b5563;
    border: 1px solid #d1d5db;
    font-weight: 500;
    text-align: center;
    padding: 4px 8px;
    user-select: none;
  }}
  .xl-row {{ width: 34px; }}
  .xl-header-cell {{
    background: #e2e8f0;
    font-weight: 700;
    border: 1px solid #cbd5e1;
    padding: 6px 10px;
    text-align: left;
  }}
  .xl-cell {{
    background: #ffffff;
    border: 1px solid #d1d5db;
    padding: 6px 10px;
    text-align: left;
  }}
</style>
</head>
<body>
{"".join(sheets_html)}
</body>
</html>"""


def _build_excel_empty_preview() -> str:
    return """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<style>
  :root { --fp-canvas-bg: #e9edf2; }
  body {
    margin: 0;
    padding: 36px 24px;
    background: var(--fp-canvas-bg);
    font-family: "Microsoft YaHei UI", sans-serif;
    display: flex;
    justify-content: center;
  }
  .empty-card {
    background: #ffffff;
    border: 1px dashed #cbd5e1;
    border-radius: 10px;
    padding: 32px 40px;
    color: #64748b;
    font-size: 13.5px;
    text-align: center;
  }
</style>
</head>
<body>
  <div class="empty-card">未检测到 Markdown 表格<br/><span style="font-size:12px;color:#94a3b8;">Excel / WPS 表格模式仅识别并提取表格内容</span></div>
</body>
</html>"""


def _col_letter(idx: int) -> str:
    res = ""
    idx += 1
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(65 + rem) + res
    return res
