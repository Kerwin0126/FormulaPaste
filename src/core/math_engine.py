"""LaTeX -> Presentation MathML -> Office OMML conversion engine."""

from __future__ import annotations

import re
from html import escape
from html.entities import name2codepoint

import latex2mathml.converter
import mathml2omml
from lxml import etree

# OOXML namespace used INSIDE .docx / .pptx zip XML files
OMML_OOXML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
# Legacy Office HTML namespace REQUIRED by Word / PowerPoint / WPS clipboard CF_HTML
OMML_HTML_NS = "http://schemas.microsoft.com/office/2004/12/omml"
# Backward-compatible alias for exporter (.docx / .pptx)
OMML_NS = OMML_OOXML_NS

MATHML_NS = "http://www.w3.org/1998/Math/MathML"

# Common LaTeX macros from AI outputs that latex2mathml may need normalized
_LATEX_PREPROCESS_RULES: list[tuple[re.Pattern[str], str]] = [
    (re.compile(r"\\dfrac\b"), r"\\frac"),
    (re.compile(r"\\tfrac\b"), r"\\frac"),
    (re.compile(r"\\cfrac\b"), r"\\frac"),
    (re.compile(r"\\boldsymbol\b"), r"\\mathbf"),
    (re.compile(r"\\bm\b"), r"\\mathbf"),
    (re.compile(r"\\operatorname\{([^}]+)\}"), r"\\mathrm{\1}"),
    (re.compile(r"\\left\s*\."), ""),
    (re.compile(r"\\right\s*\."), ""),
    (re.compile(r"\\displaystyle\b"), ""),
    (re.compile(r"\\textstyle\b"), ""),
    (re.compile(r"\\,"), r"\\;"),
    # Normalize multiline environments not recognized by latex2mathml (e.g. aligned -> align)
    (re.compile(r"\\begin\{(?:aligned\*?|align\*?|split|eqnarray\*?|flalign\*?)\}(?:\[[^\]]*\])?"), r"\\begin{align}"),
    (re.compile(r"\\end\{(?:aligned\*?|align\*?|split|eqnarray\*?|flalign\*?)\}"), r"\\end{align}"),
    (re.compile(r"\\begin\{(?:gathered\*?|gather\*?)\}(?:\[[^\]]*\])?"), r"\\begin{gather}"),
    (re.compile(r"\\end\{(?:gathered\*?|gather\*?)\}"), r"\\end{gather}"),
    (re.compile(r"\\begin\{equation\*?\}"), ""),
    (re.compile(r"\\end\{equation\*?\}"), ""),
]

_SIMPLE_SCRIPT_SYMBOLS: dict[str, str] = {
    r"\ast": "*",
    r"\star": "★",
    r"\dagger": "†",
    r"\ddagger": "‡",
    r"\circ": "°",
    r"\prime": "′",
    r"\,": "",
    r"\;": " ",
}


def parse_simple_script_formula(latex: str) -> tuple[str, str] | None:
    """Detect bare superscript/subscript formulas like `^{a,*}` or `_{1}` that
    would otherwise create an empty base placeholder box in Word/PPT OMML.

    Returns ("sup", clean_text) or ("sub", clean_text), or None if not a simple bare script.
    """
    s = latex.strip()
    if not s or s[0] not in ("^", "_"):
        return None
    kind = "sup" if s[0] == "^" else "sub"
    rest = s[1:].strip()
    if rest.startswith("{") and rest.endswith("}"):
        inner = rest[1:-1].strip()
    elif len(rest) == 1:
        inner = rest
    else:
        return None

    # Replace simple LaTeX text symbols
    for cmd, sym in _SIMPLE_SCRIPT_SYMBOLS.items():
        inner = inner.replace(cmd, sym)
    inner = re.sub(r"\\(?:text|mathrm|mathbf)\{([^{}]+)\}", r"\1", inner)

    # Only handle clean inline characters (no remaining LaTeX commands or braces)
    if "\\" in inner or "{" in inner or "}" in inner or not inner:
        return None
    if not re.fullmatch(r"[A-Za-z0-9,.*†‡★°′+\-;\s()\[\]]+", inner):
        return None
    return kind, inner


def preprocess_latex(latex: str) -> str:
    """Clean and normalize AI-generated LaTeX before MathML conversion."""
    s = latex.strip()
    s = re.sub(r"\\tag\{[^}]*\}", "", s)
    for pattern, repl in _LATEX_PREPROCESS_RULES:
        s = pattern.sub(repl, s)
    s = s.strip()
    # If raw multiline formula uses \\ without any \begin{...} environment, wrap in align
    if r"\\" in s and r"\begin{" not in s:
        s = f"\\begin{{align}}\n{s}\n\\end{{align}}"
    return s


def latex_to_mathml(latex: str, *, display: bool = False) -> str:
    """Convert LaTeX formula string to clean Presentation MathML."""
    cleaned = preprocess_latex(latex)
    if not cleaned:
        raise ValueError("Empty LaTeX formula")

    display_mode = "block" if display else "inline"
    mathml = latex2mathml.converter.convert(cleaned, display=display_mode)
    if 'xmlns="' not in mathml:
        mathml = mathml.replace("<math", f'<math xmlns="{MATHML_NS}"', 1)
    return mathml


def _cleanup_omml_xml(omml: str) -> str:
    """Remove redundant <m:box><m:e>...</m:e></m:box> wrappers (which render as unwanted
    square boxes in Word/PPT) and fill any empty <m:e/> base slots with a zero-width space.
    """
    try:
        # Temporarily attach OOXML namespace so lxml can parse m:* elements cleanly
        raw = re.sub(r'\s+xmlns:m="[^"]*"', "", omml)
        if "<m:oMath>" in raw:
            raw_ns = raw.replace("<m:oMath>", f'<m:oMath xmlns:m="{OMML_OOXML_NS}">', 1)
        else:
            raw_ns = raw
        root = etree.fromstring(raw_ns.encode("utf-8"))
        m_prefix = f"{{{OMML_OOXML_NS}}}"

        # Iteratively unwrap <m:box> elements that carry no <m:boxPr> properties
        changed = True
        while changed:
            changed = False
            for box in list(root.iter(f"{m_prefix}box")):
                if box.find(f"{m_prefix}boxPr") is not None:
                    continue
                e_elem = box.find(f"{m_prefix}e")
                parent = box.getparent()
                if e_elem is not None and parent is not None:
                    idx = list(parent).index(box)
                    for child in list(e_elem):
                        parent.insert(idx, child)
                        idx += 1
                    parent.remove(box)
                    changed = True
                    break

        # Fill empty <m:e> elements with zero-width space so Word/PPT hides dashed box
        for e_elem in root.iter(f"{m_prefix}e"):
            if len(e_elem) == 0 and not (e_elem.text and e_elem.text.strip()):
                r_el = etree.SubElement(e_elem, f"{m_prefix}r")
                t_el = etree.SubElement(r_el, f"{m_prefix}t")
                t_el.text = "\u200b"

        cleaned = etree.tostring(root, encoding="unicode")
        # Strip namespace so caller decides whether to attach OOXML 2006 ns or inherit HTML 2004 ns
        cleaned = re.sub(r'\s+xmlns:m="[^"]*"', "", cleaned)
        return cleaned
    except Exception:
        return re.sub(r'\s+xmlns:m="[^"]*"', "", omml)


def mathml_to_omml(mathml: str, *, for_ooxml_file: bool = False) -> str:
    """Convert Presentation MathML XML string to clean Office OMML (<m:oMath>)."""
    # Defensively escape any bare '&' so XML SAX parser never fails
    safe_mathml = re.sub(
        r"&(?!(?:#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z][a-zA-Z0-9]*);)",
        "&amp;",
        mathml,
    )
    omml = mathml2omml.convert(safe_mathml, name2codepoint)
    omml = _cleanup_omml_xml(omml)
    if for_ooxml_file:
        omml = omml.replace("<m:oMath>", f'<m:oMath xmlns:m="{OMML_OOXML_NS}">', 1)
    return omml


def latex_to_omml(
    latex: str, *, display: bool = False, for_ooxml_file: bool = False
) -> tuple[str, str]:
    """Convert LaTeX to both (mathml, omml)."""
    mathml = latex_to_mathml(latex, display=display)
    omml = mathml_to_omml(mathml, for_ooxml_file=for_ooxml_file)
    return mathml, omml


def wrap_omml_for_office_html(
    omml: str,
    *,
    is_block: bool = False,
    mathml_fallback: str = "",
    plain_fallback: str = "",
    use_mathml_fallback: bool = False,
) -> str:
    """Wrap OMML in Microsoft Office conditional comments for CF_HTML clipboard."""
    result = f"<!--[if gte msEquation 12]>{omml}<![endif]-->"
    if use_mathml_fallback and mathml_fallback:
        result += f"<![if !msEquation]>{mathml_fallback}<![endif]>"
    elif plain_fallback:
        result += f"<![if !msEquation]>{escape(plain_fallback)}<![endif]>"
    return result


def wrap_omml_para(omml: str) -> str:
    """Wrap <m:oMath> inside <m:oMathPara> for block equations in DOCX/PPTX."""
    if "<m:oMathPara" in omml:
        return omml
    return f'<m:oMathPara xmlns:m="{OMML_OOXML_NS}">{omml}</m:oMathPara>'
