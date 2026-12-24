"""Windows native clipboard engine with exact CF_HTML byte-offset framing."""

from __future__ import annotations

import re
import time

try:
    import win32clipboard as wc
except ImportError:  # pragma: no cover
    wc = None


class ClipboardError(RuntimeError):
    """Raised when reading or writing the system clipboard fails."""


def _open_clipboard_retry(retries: int = 5, delay_s: float = 0.03) -> None:
    if wc is None:
        raise ClipboardError("pywin32 未安装，无法访问 Windows 原生剪贴板")
    last_err: Exception | None = None
    for _ in range(retries):
        try:
            wc.OpenClipboard(None)
            return
        except Exception as exc:
            last_err = exc
            time.sleep(delay_s)
    raise ClipboardError(f"剪贴板正被其他程序占用: {last_err}")


def build_cf_html(html: str) -> bytes:
    """Build Windows CF_HTML ('HTML Format') payload with exact UTF-8 byte offsets."""
    start_marker = "<!--StartFragment-->"
    end_marker = "<!--EndFragment-->"

    if start_marker in html and end_marker in html:
        html_doc = html
    else:
        html_doc = (
            '<html><head><meta charset="utf-8"></head><body>'
            f"{start_marker}{html}{end_marker}"
            "</body></html>"
        )

    html_bytes = html_doc.encode("utf-8")
    header_template = (
        "Version:1.0\r\n"
        "StartHTML:{:010d}\r\n"
        "EndHTML:{:010d}\r\n"
        "StartFragment:{:010d}\r\n"
        "EndFragment:{:010d}\r\n"
    )
    placeholder = header_template.format(0, 0, 0, 0).encode("ascii")
    start_html = len(placeholder)
    end_html = start_html + len(html_bytes)

    sm_b = start_marker.encode("ascii")
    em_b = end_marker.encode("ascii")
    sf_idx = html_bytes.find(sm_b)
    ef_idx = html_bytes.find(em_b)

    if sf_idx != -1 and ef_idx != -1 and ef_idx >= sf_idx:
        start_fragment = start_html + sf_idx + len(sm_b)
        end_fragment = start_html + ef_idx
    else:
        start_fragment = start_html
        end_fragment = end_html

    header = header_template.format(start_html, end_html, start_fragment, end_fragment).encode("ascii")
    return header + html_bytes


def write_rich_clipboard(*, html: str | None = None, text: str | None = None) -> None:
    """Write CF_HTML and CF_UNICODETEXT simultaneously to the Windows clipboard."""
    if html is None and text is None:
        return
    _open_clipboard_retry()
    try:
        wc.EmptyClipboard()
        if html is not None:
            fmt_html = wc.RegisterClipboardFormat("HTML Format")
            wc.SetClipboardData(fmt_html, build_cf_html(html))
        if text is not None:
            wc.SetClipboardData(wc.CF_UNICODETEXT, text)
    except Exception as exc:
        raise ClipboardError(f"写入剪贴板失败: {exc}") from exc
    finally:
        try:
            wc.CloseClipboard()
        except Exception:
            pass


def read_clipboard_content() -> tuple[str | None, str]:
    """Read (html_fragment_or_none, plain_text) from Windows clipboard."""
    _open_clipboard_retry()
    html_fragment: str | None = None
    plain_text = ""
    try:
        fmt_html = wc.RegisterClipboardFormat("HTML Format")
        if wc.IsClipboardFormatAvailable(fmt_html):
            raw = wc.GetClipboardData(fmt_html)
            if isinstance(raw, bytes):
                html_fragment = _extract_html_from_cf_bytes(raw)
            elif isinstance(raw, str):
                html_fragment = _extract_html_from_cf_bytes(raw.encode("utf-8", errors="ignore"))

        if wc.IsClipboardFormatAvailable(wc.CF_UNICODETEXT):
            txt = wc.GetClipboardData(wc.CF_UNICODETEXT)
            if isinstance(txt, str):
                plain_text = txt
    except Exception as exc:
        raise ClipboardError(f"读取剪贴板失败: {exc}") from exc
    finally:
        try:
            wc.CloseClipboard()
        except Exception:
            pass

    return html_fragment, plain_text


def _extract_html_from_cf_bytes(raw: bytes) -> str:
    meta: dict[str, str] = {}
    for line in raw.splitlines():
        if line.strip().startswith(b"<!--") or line.strip().startswith(b"<"):
            break
        if b":" in line:
            k, v = line.split(b":", 1)
            meta[k.decode("ascii", errors="ignore").strip()] = v.decode("ascii", errors="ignore").strip()

    for start_key, end_key in (("StartFragment", "EndFragment"), ("StartHTML", "EndHTML")):
        s_val = meta.get(start_key, "")
        e_val = meta.get(end_key, "")
        if s_val.isdigit() and e_val.isdigit():
            s_i, e_i = int(s_val), int(e_val)
            if 0 <= s_i < e_i <= len(raw):
                return raw[s_i:e_i].decode("utf-8", errors="ignore")

    m = re.search(rb"<!--StartFragment-->([\s\S]*?)<!--EndFragment-->", raw)
    if m:
        return m.group(1).decode("utf-8", errors="ignore")
    return raw.decode("utf-8", errors="ignore")
