"""Markdown and HTML table parser for Excel / WPS Spreadsheets."""

from __future__ import annotations

import re
from html import escape
from bs4 import BeautifulSoup


_INLINE_BOLD = re.compile(r"\*\*(.+?)\*\*|__(.+?)__")
_INLINE_ITALIC = re.compile(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)")
_INLINE_STRIKE = re.compile(r"~~(.+?)~~")
_INLINE_CODE = re.compile(r"`([^`]+)`")


def extract_markdown_tables(markdown: str) -> list[list[list[str]]]:
    """Extract all GFM tables from Markdown text as 3D list: [table][row][cell]."""
    lines = markdown.splitlines()
    tables: list[list[list[str]]] = []
    i = 0
    n = len(lines)

    while i < n:
        if _is_table_row(lines[i]) and i + 1 < n and _is_separator_row(lines[i + 1]):
            table: list[list[str]] = []
            table.append(_split_row(lines[i]))
            i += 2
            while i < n and _is_table_row(lines[i]):
                table.append(_split_row(lines[i]))
                i += 1
            # Normalize column count
            max_cols = max(len(r) for r in table)
            tables.append([r + [""] * (max_cols - len(r)) for r in table])
        else:
            i += 1

    return tables


def extract_html_tables(html: str) -> list[list[list[str]]]:
    """Extract tables from HTML as 3D list."""
    soup = BeautifulSoup(html, "lxml")
    tables: list[list[list[str]]] = []
    for tbl in soup.find_all("table"):
        rows: list[list[str]] = []
        for tr in tbl.find_all("tr"):
            cells = [cell.get_text(" ", strip=True) for cell in tr.find_all(["th", "td"])]
            if cells:
                rows.append(cells)
        if rows:
            max_cols = max(len(r) for r in rows)
            tables.append([r + [""] * (max_cols - len(r)) for r in rows])
    return tables


def _is_table_row(line: str) -> bool:
    s = line.strip()
    return "|" in s and len(s) >= 2


def _is_separator_row(line: str) -> bool:
    s = line.strip()
    if "|" not in s:
        return False
    cells = [c.strip() for c in s.strip("|").split("|")]
    if not cells:
        return False
    return all(bool(re.match(r"^:?-{2,}:?$", c)) for c in cells if c != "")


def _split_row(line: str) -> list[str]:
    """Split a Markdown table row on '|' outside $...$ inline math and `...` inline code."""
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]

    cells: list[str] = []
    buf: list[str] = []
    in_math = False
    in_code = False
    i = 0
    n = len(s)

    while i < n:
        ch = s[i]
        # Handle backslash escapes
        if ch == "\\" and i + 1 < n:
            nxt = s[i + 1]
            if not in_code and not in_math and nxt == "|":
                buf.append("|")
                i += 2
                continue
            buf.append(ch)
            buf.append(nxt)
            i += 2
            continue

        if ch == "`" and not in_math:
            in_code = not in_code
            buf.append(ch)
            i += 1
            continue

        if ch == "$" and not in_code:
            in_math = not in_math
            buf.append(ch)
            i += 1
            continue

        if ch == "|" and not in_math and not in_code:
            cell = "".join(buf).strip().replace("<br>", "\n").replace("<br/>", "\n")
            cells.append(cell)
            buf = []
            i += 1
            continue

        buf.append(ch)
        i += 1

    cells.append("".join(buf).strip().replace("<br>", "\n").replace("<br/>", "\n"))
    return cells


def _format_cell_html(cell: str, keep_format: bool) -> str:
    if not keep_format:
        return escape(cell).replace("\n", "<br/>")
    s = escape(cell)
    s = _INLINE_CODE.sub(
        r'<code style="background:#f3f4f6;font-family:Consolas,monospace;padding:1px 3px">\1</code>',
        s,
    )
    s = _INLINE_BOLD.sub(lambda m: f"<b>{m.group(1) or m.group(2)}</b>", s)
    s = _INLINE_ITALIC.sub(r"<i>\1</i>", s)
    s = _INLINE_STRIKE.sub(r"<s>\1</s>", s)
    return s.replace("\n", "<br/>")


def tables_to_excel_html(tables: list[list[list[str]]], *, keep_format: bool = True) -> str:
    """Build Office-compatible HTML for pasting tables into Excel / WPS Spreadsheets."""
    blocks: list[str] = []
    for table in tables:
        row_htmls: list[str] = []
        for r_idx, row in enumerate(table):
            tag = "th" if r_idx == 0 else "td"
            cell_htmls: list[str] = []
            for cell in row:
                inner = _format_cell_html(cell, keep_format)
                if r_idx == 0 and keep_format:
                    style = (
                        "border:1px solid #cbd5e1;padding:6px 10px;"
                        "background:#e2e8f0;font-weight:bold;text-align:left;"
                        "vertical-align:middle;"
                    )
                else:
                    style = (
                        "border:1px solid #cbd5e1;padding:6px 10px;"
                        "vertical-align:middle;"
                    )
                cell_htmls.append(f'<{tag} style="{style}">{inner}</{tag}>')
            row_htmls.append("<tr>" + "".join(cell_htmls) + "</tr>")
        blocks.append(
            '<table style="border-collapse:collapse;font-family:Microsoft YaHei,Calibri,sans-serif;font-size:11pt">'
            + "".join(row_htmls)
            + "</table>"
        )

    body = "<br/>".join(blocks)
    return (
        '<html><head><meta http-equiv="Content-Type" content="text/html; charset=utf-8"></head>'
        f"<body><!--StartFragment-->{body}<!--EndFragment--></body></html>"
    )


def tables_to_tsv(tables: list[list[list[str]]]) -> str:
    """Convert tables to tab-separated plain text fallback for Excel."""
    parts: list[str] = []
    for table in tables:
        lines = []
        for row in table:
            cleaned = [c.replace("\t", " ").replace("\n", " ") for c in row]
            lines.append("\t".join(cleaned))
        parts.append("\n".join(lines))
    return "\n\n".join(parts)
