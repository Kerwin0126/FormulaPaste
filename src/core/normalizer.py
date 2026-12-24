"""Input normalizer for AI-generated Markdown, LaTeX, and rich HTML."""

from __future__ import annotations

import re
from bs4 import BeautifulSoup, NavigableString, Tag

_CJK_RE = re.compile(r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]")
_TEX_CMD_RE = re.compile(r"\\[a-zA-Z]+")


def html_to_markdown_with_latex(html: str) -> str:
    """Convert rich HTML copied from AI web apps (ChatGPT/DeepSeek/Claude/Kimi)
    into clean Markdown with standard $...$ and $$...$$ LaTeX math.
    """
    if not html or not html.strip():
        return ""

    soup = BeautifulSoup(html, "lxml")

    # Remove non-content elements
    for tag in soup.find_all(["script", "style", "noscript", "button", "svg"]):
        tag.decompose()

    # 1. Recover KaTeX / MathJax / data-math-source formulas before general conversion
    _recover_web_formulas(soup)

    body = soup.body or soup
    md = _node_to_markdown(body)
    # Collapse excessive blank lines
    md = re.sub(r"\n{3,}", "\n\n", md)
    return md.strip()


def _recover_web_formulas(soup: BeautifulSoup) -> None:
    """Replace rendered KaTeX / MathJax DOM nodes with LaTeX placeholders."""
    # Process display formulas first so inner .katex nodes aren't double-processed
    for elem in list(soup.select(".katex-display, mjx-container[display='true'], [data-math-display='true']")):
        if elem.parent is None:
            continue
        latex = _extract_latex_from_tag(elem)
        if latex:
            elem.replace_with(NavigableString(f"\n$$\n{latex}\n$$\n"))

    for elem in list(soup.select(".katex, mjx-container, [data-math-source], math")):
        if elem.parent is None:
            continue
        latex = _extract_latex_from_tag(elem)
        if latex:
            is_display = (
                elem.get("display") == "block"
                or elem.get("data-math-display") == "true"
            )
            if is_display:
                elem.replace_with(NavigableString(f"\n$$\n{latex}\n$$\n"))
            else:
                elem.replace_with(NavigableString(f"${latex}$"))


def _extract_latex_from_tag(tag: Tag) -> str | None:
    """Extract raw TeX source from KaTeX/MathJax/custom formula elements."""
    for attr in ("data-math-source", "data-tex", "data-latex"):
        val = tag.get(attr)
        if isinstance(val, str) and val.strip():
            return _strip_outer_delimiters(val.strip())

    ann = tag.find("annotation", attrs={"encoding": "application/x-tex"}) or tag.find("annotation")
    if ann and ann.get_text(strip=True):
        return _strip_outer_delimiters(ann.get_text().strip())

    return None


def _strip_outer_delimiters(latex: str) -> str:
    for open_d, close_d in (("\\[", "\\]"), ("\\(", "\\)"), ("$$", "$$"), ("$", "$")):
        if len(latex) >= len(open_d) + len(close_d) and latex.startswith(open_d) and latex.endswith(close_d):
            return latex[len(open_d) : len(latex) - len(close_d)].strip()
    return latex


def _node_to_markdown(node: Tag | NavigableString, list_depth: int = 0) -> str:
    if isinstance(node, NavigableString):
        return str(node)

    name = (node.name or "").lower()
    if name in ("h1", "h2", "h3", "h4", "h5", "h6"):
        level = int(name[1])
        text = "".join(_node_to_markdown(c, list_depth) for c in node.children).strip()
        return f"\n\n{'#' * level} {text}\n\n"
    if name == "p":
        text = "".join(_node_to_markdown(c, list_depth) for c in node.children).strip()
        return f"\n\n{text}\n\n" if text else ""
    if name == "br":
        return "\n"
    if name in ("strong", "b"):
        text = "".join(_node_to_markdown(c, list_depth) for c in node.children)
        return f"**{text}**" if text.strip() else text
    if name in ("em", "i"):
        text = "".join(_node_to_markdown(c, list_depth) for c in node.children)
        return f"*{text}*" if text.strip() else text
    if name in ("del", "s"):
        text = "".join(_node_to_markdown(c, list_depth) for c in node.children)
        return f"~~{text}~~" if text.strip() else text
    if name == "code":
        if node.parent and node.parent.name == "pre":
            return node.get_text()
        return f"`{node.get_text()}`"
    if name == "pre":
        code_el = node.find("code")
        lang = ""
        if code_el and code_el.get("class"):
            for cls in code_el.get("class", []):
                if cls.startswith("language-"):
                    lang = cls.replace("language-", "")
                    break
        code_text = code_el.get_text() if code_el else node.get_text()
        return f"\n\n```{lang}\n{code_text.rstrip()}\n```\n\n"
    if name == "blockquote":
        inner = "".join(_node_to_markdown(c, list_depth) for c in node.children).strip()
        quoted = "\n".join(f"> {line}" for line in inner.splitlines())
        return f"\n\n{quoted}\n\n"
    if name == "ul":
        items = []
        for li in node.find_all("li", recursive=False):
            content = "".join(_node_to_markdown(c, list_depth + 1) for c in li.children).strip()
            indent = "  " * list_depth
            items.append(f"{indent}- {content}")
        return "\n" + "\n".join(items) + "\n"
    if name == "ol":
        items = []
        for idx, li in enumerate(node.find_all("li", recursive=False), start=1):
            content = "".join(_node_to_markdown(c, list_depth + 1) for c in li.children).strip()
            indent = "  " * list_depth
            items.append(f"{indent}{idx}. {content}")
        return "\n" + "\n".join(items) + "\n"
    if name == "a":
        href = node.get("href", "")
        text = "".join(_node_to_markdown(c, list_depth) for c in node.children).strip()
        return f"[{text}]({href})" if href else text
    if name == "table":
        return "\n\n" + _html_table_to_markdown(node) + "\n\n"
    if name == "hr":
        return "\n\n---\n\n"

    return "".join(_node_to_markdown(c, list_depth) for c in node.children)


def _html_table_to_markdown(table: Tag) -> str:
    rows: list[list[str]] = []
    for tr in table.find_all("tr"):
        cells = [
            " ".join("".join(_node_to_markdown(c) for c in cell.children).split())
            for cell in tr.find_all(["th", "td"])
        ]
        if cells:
            rows.append(cells)
    if not rows:
        return ""
    col_count = max(len(r) for r in rows)
    normalized_rows = [r + [""] * (col_count - len(r)) for r in rows]
    lines = [
        "| " + " | ".join(c.replace("|", "\\|") for c in normalized_rows[0]) + " |",
        "| " + " | ".join(["---"] * col_count) + " |",
    ]
    for row in normalized_rows[1:]:
        lines.append("| " + " | ".join(c.replace("|", "\\|") for c in row) + " |")
    return "\n".join(lines)


def normalize_ai_markdown(
    text: str,
    *,
    fix_latex_delimiters: bool = True,
    fix_inline_spaces: bool = True,
) -> str:
    """Normalize AI-generated Markdown text so formulas and blocks parse cleanly."""
    if not text:
        return ""

    # Normalize line endings & zero-width chars
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = text.replace("\u200b", "").replace("\ufeff", "")

    if not fix_latex_delimiters and not fix_inline_spaces:
        return text

    # Split by fenced code blocks so we never touch code
    segments = _split_by_fenced_code(text)
    processed: list[str] = []
    for is_code, seg in segments:
        if is_code:
            processed.append(seg)
            continue
        if fix_latex_delimiters:
            seg = _convert_bracket_delimiters(seg)
            seg = _fix_single_dollar_blocks(seg)
        if fix_inline_spaces:
            seg = _fix_inline_math_spaces(seg)
        processed.append(seg)

    return "".join(processed)


def _split_by_fenced_code(text: str) -> list[tuple[bool, str]]:
    """Split text into [(is_code_block, content), ...]."""
    lines = text.splitlines(keepends=True)
    result: list[tuple[bool, str]] = []
    buf: list[str] = []
    in_code = False
    fence = ""

    for line in lines:
        stripped = line.lstrip()
        if stripped.startswith("```") or stripped.startswith("~~~"):
            marker = stripped[:3]
            if not in_code:
                if buf:
                    result.append((False, "".join(buf)))
                    buf = []
                in_code = True
                fence = marker
                buf.append(line)
            elif stripped.startswith(fence):
                buf.append(line)
                result.append((True, "".join(buf)))
                buf = []
                in_code = False
                fence = ""
            else:
                buf.append(line)
        else:
            buf.append(line)

    if buf:
        result.append((in_code, "".join(buf)))
    return result


def _convert_bracket_delimiters(text: str) -> str:
    """Convert \\[...\\] -> $$...$$ and \\(...\\) -> $...$ outside inline code."""
    # Protect inline code `...`
    code_spans: list[str] = []

    def _save_code(m: re.Match[str]) -> str:
        code_spans.append(m.group(0))
        return f"\x00CODE{len(code_spans) - 1}\x00"

    text = re.sub(r"`[^`\n]+`", _save_code, text)

    # Display math: \[ ... \]
    text = re.sub(
        r"\\\[([\s\S]*?)\\\]",
        lambda m: f"\n$$\n{m.group(1).strip()}\n$$\n",
        text,
    )
    # Inline math: \( ... \)
    text = re.sub(
        r"\\\(([\s\S]*?)\\\)",
        lambda m: f"${m.group(1).strip()}$",
        text,
    )

    for idx, code in enumerate(code_spans):
        text = text.replace(f"\x00CODE{idx}\x00", code)
    return text


def _fix_single_dollar_blocks(text: str) -> str:
    """Convert standalone '$' delimiter lines into '$$'."""
    lines = text.split("\n")
    out: list[str] = []
    in_block = False
    for line in lines:
        if re.match(r"^\s*\$\s*$", line):
            prefix = line[: line.find("$")]
            out.append(f"{prefix}$$")
            in_block = not in_block
        else:
            out.append(line)
    return "\n".join(out)


def _fix_inline_math_spaces(text: str) -> str:
    """Trim inner spaces in $ x $ -> $x$ while ignoring currency like $5."""
    if "$" not in text:
        return text
    return "\n".join(_fix_inline_spaces_in_line(line) for line in text.split("\n"))


def _fix_inline_spaces_in_line(line: str) -> str:
    if "$" not in line:
        return line

    out: list[str] = []
    i = 0
    n = len(line)
    in_inline_code = False

    while i < n:
        ch = line[i]
        if ch == "`":
            in_inline_code = not in_inline_code
            out.append(ch)
            i += 1
            continue
        if in_inline_code or ch != "$":
            out.append(ch)
            i += 1
            continue
        if i > 0 and line[i - 1] == "\\":
            out.append(ch)
            i += 1
            continue
        if i + 1 < n and line[i + 1] == "$":
            out.append("$$")
            i += 2
            continue

        close = line.find("$", i + 1)
        if close == -1:
            out.append(line[i:])
            break

        content = line[i + 1 : close]
        stripped = content.strip()
        if not stripped or (_CJK_RE.search(stripped) and not _TEX_CMD_RE.search(stripped)):
            out.append("$")
            i += 1
            continue

        out.append(f"${stripped}$")
        i = close + 1

    return "".join(out)
