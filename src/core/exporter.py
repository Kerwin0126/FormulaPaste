"""File exporter for DOCX (native OMML), PPTX (native OMML), XLSX, and HTML."""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.oxml import parse_xml
from docx.shared import Pt
from lxml import etree
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.util import Inches, Pt as PptPt

from .math_engine import (
    OMML_NS,
    latex_to_omml,
    parse_simple_script_formula,
    wrap_omml_para,
)
from .models import ConversionResult
from .table_parser import extract_markdown_tables

_A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

_INLINE_MATH_RE = re.compile(r"(?<!\\)\$([^\$\n]+?)(?<!\\)\$")
_BLOCK_MATH_RE = re.compile(r"\$\$([\s\S]+?)\$\$")
_MATH_TOKEN_RE = re.compile(r"\x00MATH_(\d+)\x00")


@dataclass
class _InlineSegment:
    """A styled inline segment (either text or a protected LaTeX formula)."""

    kind: str  # "text" | "math" | "sup" | "sub"
    content: str
    bold: bool = False
    italic: bool = False
    code: bool = False


def export_result(result: ConversionResult, output_path: str | Path) -> Path:
    """Export conversion result according to file extension (.docx/.pptx/.xlsx/.html)."""
    path = Path(output_path)
    ext = path.suffix.lower()
    if ext == ".docx":
        export_docx(result.normalized_markdown, path)
    elif ext == ".pptx":
        export_pptx(result.normalized_markdown, path)
    elif ext == ".xlsx":
        export_xlsx(result.normalized_markdown, path)
    elif ext in (".html", ".htm"):
        path.write_text(result.clipboard_html, encoding="utf-8")
    else:
        raise ValueError(f"不支持的导出格式: {ext}")
    return path


# ---------------------------------------------------------------------------
# Unified Recursive Inline Parser (handles **bold `code`**, **$10^3$ text**, $^{a,*}$)
# ---------------------------------------------------------------------------
def _parse_inline_segments(
    text: str, *, bold_default: bool = False
) -> list[_InlineSegment]:
    """Parse nested **bold**, *italic*, `code`, and $...$ math without losing formatting across formulas."""
    # Step 1: Protect $...$ inline math spans with placeholders so **bold $math$ text** stays balanced
    math_slots: list[str] = []

    def _save_math(m: re.Match[str]) -> str:
        latex = m.group(1).strip()
        if not latex or re.fullmatch(r"\d+(?:[.,]\d+)?", latex):
            return m.group(0)
        idx = len(math_slots)
        math_slots.append(latex)
        return f"\x00MATH_{idx}\x00"

    protected = _INLINE_MATH_RE.sub(_save_math, text)

    # Step 2: Recursively parse **bold**, `code`, *italic*
    raw_spans: list[tuple[str, bool, bool, bool]] = []
    _recurse_inline_style(protected, bold=bold_default, italic=False, code=False, out=raw_spans)

    # Step 3: Split each styled text span on math placeholders
    segments: list[_InlineSegment] = []
    for chunk, bold, italic, code in raw_spans:
        if not chunk:
            continue
        pos = 0
        for m in _MATH_TOKEN_RE.finditer(chunk):
            if m.start() > pos:
                segments.append(
                    _InlineSegment("text", chunk[pos : m.start()], bold=bold, italic=italic, code=code)
                )
            latex = math_slots[int(m.group(1))]
            script = parse_simple_script_formula(latex)
            if script is not None:
                kind, s_text = script
                segments.append(
                    _InlineSegment(kind, s_text, bold=bold, italic=italic, code=False)
                )
            else:
                segments.append(_InlineSegment("math", latex, bold=bold, italic=italic, code=False))
            pos = m.end()
        if pos < len(chunk):
            segments.append(_InlineSegment("text", chunk[pos:], bold=bold, italic=italic, code=code))

    return segments


def _recurse_inline_style(
    text: str,
    *,
    bold: bool,
    italic: bool,
    code: bool,
    out: list[tuple[str, bool, bool, bool]],
) -> None:
    if not text:
        return
    if code:
        out.append((text, bold, italic, True))
        return

    # Match outermost inline formatting tokens (bold supports nested `code` and *italic*)
    pattern = re.compile(r"(\*\*(?=\S)(.+?)(?<=\S)\*\*|__(?=\S)(.+?)(?<=\S)__|`([^`]+)`|(?<!\*)\*(?=\S)(?!\*)(.+?)(?<=\S)(?<!\*)\*(?!\*))")
    idx = 0
    for m in pattern.finditer(text):
        if m.start() > idx:
            out.append((text[idx : m.start()], bold, italic, False))
        if m.group(2) is not None:
            _recurse_inline_style(m.group(2), bold=True, italic=italic, code=False, out=out)
        elif m.group(3) is not None:
            _recurse_inline_style(m.group(3), bold=True, italic=italic, code=False, out=out)
        elif m.group(4) is not None:
            out.append((m.group(4), bold, italic, True))
        elif m.group(5) is not None:
            _recurse_inline_style(m.group(5), bold=bold, italic=True, code=False, out=out)
        idx = m.end()
    if idx < len(text):
        out.append((text[idx:], bold, italic, False))


def _strip_markdown_inline(text: str) -> str:
    """Remove Markdown inline markers (**bold**, `code`, *italic*, ~~strike~~)."""
    s = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    s = re.sub(r"__(.+?)__", r"\1", s)
    s = re.sub(r"`([^`]+)`", r"\1", s)
    s = re.sub(r"~~(.+?)~~", r"\1", s)
    s = re.sub(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)", r"\1", s)
    return s


# ---------------------------------------------------------------------------
# DOCX Exporter
# ---------------------------------------------------------------------------
def export_docx(markdown: str, output_path: Path, *, for_ppt: bool = False) -> None:
    """Export Markdown + LaTeX to a native .docx with editable OMML equations."""
    from docx.oxml.ns import qn

    doc = Document()
    body_pt = 14 if for_ppt else 11
    code_pt = 12 if for_ppt else 9.5
    heading_pts = {1: 20, 2: 17, 3: 15, 4: 14} if for_ppt else {1: 18, 2: 14, 3: 12.5, 4: 11.5}

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Microsoft YaHei"
    normal_style.font.size = Pt(body_pt)
    rpr = normal_style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = parse_xml(
            '<w:rFonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'w:ascii="Microsoft YaHei" w:hAnsi="Microsoft YaHei" w:eastAsia="Microsoft YaHei"/>'
        )
        rpr.append(rfonts)
    else:
        rfonts.set(qn("w:eastAsia"), "Microsoft YaHei")

    blocks = _split_markdown_blocks(markdown)
    for btype, content in blocks:
        if btype == "heading":
            level, text = content
            lvl = min(max(level, 1), 4)
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(8 if for_ppt else 10)
            p.paragraph_format.space_after = Pt(4)
            _append_docx_inline(p, text, bold_default=True, font_size_pt=heading_pts[lvl])
        elif btype == "hr":
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(6)
            ppr = p._p.get_or_add_pPr()
            ppr.append(
                parse_xml(
                    '<w:pBdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                    '<w:bottom w:val="single" w:sz="6" w:space="1" w:color="CBD5E1"/>'
                    "</w:pBdr>"
                )
            )
        elif btype == "math_block":
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(4)
            _append_docx_math(p, str(content), is_block=True)
        elif btype == "code":
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(4)
            run = p.add_run(str(content))
            run.font.name = "Consolas"
            run.font.size = Pt(code_pt)
        elif btype == "table":
            rows = content
            if rows:
                tbl = doc.add_table(rows=len(rows), cols=len(rows[0]))
                tbl.style = "Table Grid"
                for r_idx, row in enumerate(rows):
                    for c_idx, cell_text in enumerate(row):
                        cell = tbl.cell(r_idx, c_idx)
                        if r_idx == 0:
                            tc_pr = cell._tc.get_or_add_tcPr()
                            tc_pr.append(
                                parse_xml(
                                    '<w:shd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
                                    'w:val="clear" w:color="auto" w:fill="F1F5F9"/>'
                                )
                            )
                        cell.text = ""
                        p = cell.paragraphs[0]
                        p.paragraph_format.space_before = Pt(3)
                        p.paragraph_format.space_after = Pt(3)
                        _append_docx_inline(
                            p,
                            cell_text,
                            bold_default=(r_idx == 0),
                            font_size_pt=(12 if for_ppt else 10.5),
                        )
        elif btype == "bullet":
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_after = Pt(3)
            _append_docx_inline(p, str(content), font_size_pt=body_pt)
        elif btype == "number":
            p = doc.add_paragraph(style="List Number")
            p.paragraph_format.space_after = Pt(3)
            _append_docx_inline(p, str(content), font_size_pt=body_pt)
        else:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            _append_docx_inline(p, str(content), font_size_pt=body_pt)

    doc.save(str(output_path))


def _append_docx_math(paragraph, latex: str, *, is_block: bool) -> None:
    try:
        _, omml = latex_to_omml(latex, display=is_block, for_ooxml_file=True)
        xml_str = wrap_omml_para(omml) if is_block else omml
        el = parse_xml(xml_str)
        paragraph._element.append(el)
    except Exception:
        paragraph.add_run(f"$${latex}$$" if is_block else f"${latex}$")


def _append_docx_inline(
    paragraph,
    text: str,
    *,
    bold_default: bool = False,
    font_size_pt: float = 11.0,
) -> None:
    for seg in _parse_inline_segments(text, bold_default=bold_default):
        if seg.kind == "math":
            _append_docx_math(paragraph, seg.content, is_block=False)
        elif seg.kind in ("sup", "sub"):
            r = paragraph.add_run(seg.content)
            r.font.name = "Microsoft YaHei"
            r.font.size = Pt(font_size_pt)
            r.bold = seg.bold
            r.italic = seg.italic
            if seg.kind == "sup":
                r.font.superscript = True
            else:
                r.font.subscript = True
        else:
            r = paragraph.add_run(seg.content)
            r.font.name = "Consolas" if seg.code else "Microsoft YaHei"
            r.font.size = Pt(max(font_size_pt - 1, 9.5) if seg.code else font_size_pt)
            r.bold = seg.bold
            r.italic = seg.italic


# ---------------------------------------------------------------------------
# PPTX Exporter
# ---------------------------------------------------------------------------
def export_pptx(markdown: str, output_path: Path) -> None:
    """Export Markdown + LaTeX to a native .pptx with editable OMML equations."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    blocks = _split_markdown_blocks(markdown)

    # Split into slides on H1/H2 headings
    slides_data: list[tuple[str, list[tuple[str, object]]]] = []
    cur_title = "FormulaPaste 演示文稿"
    cur_items: list[tuple[str, object]] = []

    for btype, content in blocks:
        if btype == "heading" and content[0] in (1, 2):
            if cur_items:
                slides_data.append((cur_title, cur_items))
                cur_items = []
            cur_title = content[1]
        else:
            cur_items.append((btype, content))

    if cur_items or not slides_data:
        slides_data.append((cur_title, cur_items))

    blank_layout = prs.slide_layouts[6]
    header_bg = RGBColor(0xF1, 0xF5, 0xF9)
    cell_bg = RGBColor(0xFF, 0xFF, 0xFF)
    dark_text = RGBColor(0x1E, 0x29, 0x3B)

    for title, items in slides_data:
        slide = prs.slides.add_slide(blank_layout)

        # Slide title
        title_box = slide.shapes.add_textbox(Inches(0.7), Inches(0.38), Inches(11.9), Inches(0.72))
        tf_title = title_box.text_frame
        tf_title.word_wrap = True
        p_title = tf_title.paragraphs[0]
        _append_pptx_inline(
            p_title,
            title,
            font_size_pt=26,
            bold_default=True,
            text_color=RGBColor(0x0F, 0x17, 0x2A),
        )

        # Flow items top-to-bottom in exact document order
        cur_top = 1.22
        pending_text_items: list[tuple[str, object]] = []

        def _flush_text_items() -> None:
            nonlocal cur_top, pending_text_items
            if not pending_text_items:
                return
            est_lines = 0.0
            for bt, ct in pending_text_items:
                if bt == "math_block":
                    est_lines += 2.2
                elif bt == "code":
                    est_lines += max(1, len(str(ct).splitlines())) * 0.9
                else:
                    s = str(ct[1] if bt == "heading" else ct)
                    est_lines += max(1.0, len(s) / 48.0) + 0.35
            box_h = min(max(0.55, est_lines * 0.38 + 0.15), max(0.8, 7.1 - cur_top))
            box = slide.shapes.add_textbox(
                Inches(0.7), Inches(cur_top), Inches(11.9), Inches(box_h)
            )
            tf = box.text_frame
            tf.word_wrap = True
            for idx_item, (bt, ct) in enumerate(pending_text_items):
                p = tf.paragraphs[0] if idx_item == 0 else tf.add_paragraph()
                p.space_after = PptPt(6)
                if bt == "math_block":
                    _append_pptx_math(p, str(ct), is_block=True)
                elif bt == "heading":
                    _append_pptx_inline(
                        p, str(ct[1]), font_size_pt=20, bold_default=True, text_color=dark_text
                    )
                elif bt == "code":
                    r = p.add_run()
                    r.text = str(ct)
                    r.font.size = PptPt(13)
                    r.font.name = "Consolas"
                    r.font.color.rgb = dark_text
                elif bt in ("bullet", "number"):
                    prefix = "• " if bt == "bullet" else "- "
                    _append_pptx_inline(p, prefix + str(ct), font_size_pt=16, text_color=dark_text)
                else:
                    _append_pptx_inline(p, str(ct), font_size_pt=16, text_color=dark_text)
            cur_top += box_h + 0.12
            pending_text_items = []

        for btype, content in items:
            if btype == "hr":
                _flush_text_items()
                line_shape = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT,
                    Inches(0.7),
                    Inches(cur_top + 0.06),
                    Inches(12.6),
                    Inches(cur_top + 0.06),
                )
                line_shape.line.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)
                line_shape.line.width = PptPt(1)
                cur_top += 0.18
            elif btype == "table" and isinstance(content, list) and content:
                _flush_text_items()
                rows_cnt = len(content)
                cols_cnt = len(content[0])
                tbl_h = min(max(0.9, rows_cnt * 0.48), max(1.0, 6.8 - cur_top))
                tbl_shape = slide.shapes.add_table(
                    rows_cnt, cols_cnt, Inches(0.7), Inches(cur_top), Inches(11.9), Inches(tbl_h)
                )
                tbl = tbl_shape.table
                for r_i, row in enumerate(content):
                    for c_i, cell_val in enumerate(row):
                        cell = tbl.cell(r_i, c_i)
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = header_bg if r_i == 0 else cell_bg
                        cell.text = ""
                        p = cell.text_frame.paragraphs[0]
                        _append_pptx_inline(
                            p,
                            cell_val,
                            font_size_pt=13,
                            bold_default=(r_i == 0),
                            text_color=dark_text,
                        )
                cur_top += tbl_h + 0.18
            else:
                pending_text_items.append((btype, content))

        _flush_text_items()

    prs.save(str(output_path))


def _append_pptx_inline(
    paragraph,
    text: str,
    *,
    font_size_pt: float = 16.0,
    bold_default: bool = False,
    text_color: RGBColor | None = None,
) -> None:
    color = text_color or RGBColor(0x1E, 0x29, 0x3B)
    for seg in _parse_inline_segments(text, bold_default=bold_default):
        if seg.kind == "math":
            _append_pptx_math(paragraph, seg.content, is_block=False)
        elif seg.kind in ("sup", "sub"):
            r = paragraph.add_run()
            r.text = seg.content
            r.font.name = "Microsoft YaHei"
            r.font.size = PptPt(font_size_pt)
            r.font.color.rgb = color
            r.font.bold = seg.bold
            r.font.italic = seg.italic
            # DrawingML baseline attribute: 30000 for superscript, -25000 for subscript
            r._r.get_or_add_rPr().set("baseline", "30000" if seg.kind == "sup" else "-25000")
        else:
            r = paragraph.add_run()
            r.text = seg.content
            r.font.name = "Consolas" if seg.code else "Microsoft YaHei"
            r.font.size = PptPt(max(font_size_pt - 1, 11) if seg.code else font_size_pt)
            r.font.color.rgb = color
            r.font.bold = seg.bold
            r.font.italic = seg.italic


def _append_pptx_math(paragraph, latex: str, *, is_block: bool) -> None:
    """Inject native PowerPoint OMML (<a14:m><m:oMathPara>...</m:oMathPara></a14:m>) into paragraph."""
    try:
        _, omml = latex_to_omml(latex, display=is_block, for_ooxml_file=True)
        omml_wrapped = wrap_omml_para(omml)
        a14_xml = (
            f'<a14:m xmlns:a14="{_A14_NS}" xmlns:m="{OMML_NS}" xmlns:a="{_A_NS}">'
            f"{omml_wrapped}"
            "</a14:m>"
        )
        m_elem = etree.fromstring(a14_xml.encode("utf-8"))
        paragraph._p.append(m_elem)
    except Exception:
        r = paragraph.add_run()
        r.text = latex
        r.font.size = PptPt(16)


# ---------------------------------------------------------------------------
# XLSX Exporter (Tables Only)
# ---------------------------------------------------------------------------
def export_xlsx(markdown: str, output_path: Path) -> None:
    """Export extracted Markdown tables ONLY to a styled .xlsx workbook."""
    tables = extract_markdown_tables(markdown)
    if not tables:
        raise ValueError("当前内容未检测到 Markdown 表格（Excel 模式仅识别表格）")

    wb = Workbook()
    header_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    header_font = Font(name="Microsoft YaHei", size=11, bold=True)
    body_font = Font(name="Microsoft YaHei", size=11)
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for idx, table in enumerate(tables):
        ws = wb.active if idx == 0 else wb.create_sheet(title=f"Table_{idx + 1}")
        if idx == 0:
            ws.title = "Table_1"

        col_widths: dict[int, int] = {}
        for r_idx, row in enumerate(table, start=1):
            for c_idx, val in enumerate(row, start=1):
                is_bold_cell = bool(re.fullmatch(r"\*\*.+\*\*", val.strip()))
                clean = _strip_markdown_inline(val)
                cell = ws.cell(row=r_idx, column=c_idx, value=clean)
                cell.font = header_font if (r_idx == 1 or is_bold_cell) else body_font
                if r_idx == 1:
                    cell.fill = header_fill
                cell.border = border
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                col_widths[c_idx] = max(col_widths.get(c_idx, 10), min(len(clean) + 6, 48))

        for c_idx, width in col_widths.items():
            col_letter = ws.cell(row=1, column=c_idx).column_letter
            ws.column_dimensions[col_letter].width = width

    wb.save(str(output_path))


# ---------------------------------------------------------------------------
# Block Splitter (handles blockquote unwrapping, HR, headings, tables, lists)
# ---------------------------------------------------------------------------
def _split_markdown_blocks(markdown: str) -> list[tuple[str, object]]:
    """Lightweight block splitter preserving headings, HR, math blocks, code blocks, tables, and lists."""
    block_maths: list[str] = []

    def _save_math(m: re.Match[str]) -> str:
        idx = len(block_maths)
        block_maths.append(m.group(1).strip())
        return f"\n@@MATH_BLOCK_{idx}@@\n"

    text = _BLOCK_MATH_RE.sub(_save_math, markdown)
    lines = text.splitlines()
    blocks: list[tuple[str, object]] = []
    i = 0
    n = len(lines)

    while i < n:
        line = lines[i]
        stripped = line.strip()
        if not stripped:
            i += 1
            continue

        # Unwrap leading blockquote markers ('> ', '> > ') so lists/headings/HR inside callouts work natively
        if stripped.startswith(">"):
            stripped = re.sub(r"^(?:>\s*)+", "", stripped).strip()
            line = stripped
            if not stripped:
                i += 1
                continue

        # Fenced code block
        if stripped.startswith("```") or stripped.startswith("~~~"):
            fence = stripped[:3]
            code_lines = []
            i += 1
            while i < n:
                nxt = re.sub(r"^(?:>\s*)+", "", lines[i].strip()).strip()
                if nxt.startswith(fence):
                    break
                code_lines.append(lines[i])
                i += 1
            i += 1
            blocks.append(("code", "\n".join(code_lines)))
            continue

        # Block math sentinel
        m_math = re.fullmatch(r"@@MATH_BLOCK_(\d+)@@", stripped)
        if m_math:
            blocks.append(("math_block", block_maths[int(m_math.group(1))]))
            i += 1
            continue

        # Horizontal rule (---, ***, ___)
        compact = stripped.replace(" ", "")
        if len(compact) >= 3 and len(set(compact)) == 1 and compact[0] in ("-", "*", "_"):
            blocks.append(("hr", ""))
            i += 1
            continue

        # Heading
        m_head = re.match(r"^(#{1,6})\s+(.+)$", stripped)
        if m_head:
            blocks.append(("heading", (len(m_head.group(1)), m_head.group(2).strip())))
            i += 1
            continue

        # Markdown table
        if "|" in stripped and i + 1 < n:
            next_stripped = re.sub(r"^(?:>\s*)+", "", lines[i + 1].strip()).strip()
            if re.match(r"^[\|\s:-]+$", next_stripped) and "-" in next_stripped:
                tbl_lines = [stripped, next_stripped]
                i += 2
                while i < n:
                    cand = re.sub(r"^(?:>\s*)+", "", lines[i].strip()).strip()
                    if "|" in cand:
                        tbl_lines.append(cand)
                        i += 1
                    else:
                        break
                parsed = extract_markdown_tables("\n".join(tbl_lines))
                if parsed:
                    blocks.append(("table", parsed[0]))
                continue

        # Bullet list
        if re.match(r"^[-*+]\s+", stripped):
            blocks.append(("bullet", re.sub(r"^[-*+]\s+", "", stripped)))
            i += 1
            continue

        # Numbered list
        if re.match(r"^\d+\.\s+", stripped):
            blocks.append(("number", re.sub(r"^\d+\.\s+", "", stripped)))
            i += 1
            continue

        # Paragraph
        blocks.append(("paragraph", stripped))
        i += 1

    return blocks
