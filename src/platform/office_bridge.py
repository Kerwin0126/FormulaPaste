"""Silent Microsoft Office COM bridge for native PowerPoint / Word clipboard copy.

PowerPoint's HTML clipboard parser drops OMML equations and distorts relative font sizes.
By generating a clean native .docx (with OOXML OMML equations and exact pt sizing) and
copying via a hidden, isolated Word.Application COM instance, Windows receives all 14+
native Office clipboard formats (RTF, Office HTML, OLE/OMML) so PowerPoint pastes
100% editable native equations with uniform typography.
"""

from __future__ import annotations

import atexit
import tempfile
from pathlib import Path

try:
    import pythoncom
    import win32com.client
except ImportError:  # pragma: no cover
    pythoncom = None
    win32com = None


class OfficeBridgeError(RuntimeError):
    """Raised when the silent Office COM clipboard bridge is unavailable or fails."""


class OfficeClipboardBridge:
    """Maintains an isolated, hidden Word.Application instance for fast native clipboard copies."""

    def __init__(self) -> None:
        self._word = None
        self._tmp_file = Path(tempfile.gettempdir()) / "formulapaste_ppt_bridge.docx"
        atexit.register(self.shutdown)

    @property
    def is_available(self) -> bool:
        return win32com is not None and pythoncom is not None

    def _ensure_word(self):
        if not self.is_available:
            raise OfficeBridgeError("pywin32 未安装，无法使用 Office 原生剪贴板通道")

        # Check if cached COM instance is still alive
        if self._word is not None:
            try:
                _ = self._word.Version
                return self._word
            except Exception:
                self._word = None

        try:
            pythoncom.CoInitialize()
        except Exception:
            pass

        try:
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0  # wdAlertsNone
            try:
                word.Options.CheckSpellingAsYouType = False
                word.Options.CheckGrammarAsYouType = False
            except Exception:
                pass
            self._word = word
            return word
        except Exception as exc:
            raise OfficeBridgeError(f"无法启动后台 Word COM 通道: {exc}") from exc

    def copy_docx_to_clipboard(self, docx_path: Path) -> None:
        """Open a .docx silently in the hidden Word instance and copy its full content."""
        word = self._ensure_word()
        doc = None
        try:
            doc = word.Documents.Open(
                str(docx_path.resolve()),
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
                Visible=False,
            )
            doc.Content.Copy()
        except Exception as exc:
            # Reset broken instance and retry once
            self.shutdown()
            raise OfficeBridgeError(f"Office 原生复制失败: {exc}") from exc
        finally:
            if doc is not None:
                try:
                    doc.Close(SaveChanges=False)
                except Exception:
                    pass

    @property
    def temp_docx_path(self) -> Path:
        return self._tmp_file

    def shutdown(self) -> None:
        if self._word is not None:
            try:
                self._word.Quit(SaveChanges=False)
            except Exception:
                pass
            self._word = None
        try:
            if self._tmp_file.exists():
                self._tmp_file.unlink()
        except Exception:
            pass
