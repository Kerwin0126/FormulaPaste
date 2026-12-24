"""Rich HTML/MathML preview widget with Office-compatible selection copy (Ctrl+C & context menu)."""

from __future__ import annotations

import json

from PySide6.QtCore import QEvent, QObject, Qt, Signal
from PySide6.QtGui import QAction, QColor, QKeyEvent, QKeySequence, QShortcut
from PySide6.QtWidgets import QMenu, QTextBrowser, QVBoxLayout, QWidget

try:
    from PySide6.QtWebEngineWidgets import QWebEngineView

    HAS_WEBENGINE = True
except Exception:  # pragma: no cover
    QWebEngineView = None
    HAS_WEBENGINE = False


_JS_EXTRACT_SELECTION = r"""
(() => {
  try {
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed || sel.rangeCount === 0) {
      return JSON.stringify({ html: "", text: "" });
    }
    const container = document.createElement("div");
    for (let i = 0; i < sel.rangeCount; i++) {
      const range = sel.getRangeAt(i).cloneRange();
      const expandToMath = (node) => {
        let el = node && node.nodeType === 1 ? node : (node ? node.parentElement : null);
        return el ? el.closest("math, .fp-math-block, .fp-math-inline") : null;
      };
      const startMath = expandToMath(range.startContainer);
      if (startMath) range.setStartBefore(startMath);
      const endMath = expandToMath(range.endContainer);
      if (endMath) range.setEndAfter(endMath);

      let frag = range.cloneContents();
      let ancestor = range.commonAncestorContainer;
      if (ancestor && ancestor.nodeType !== 1) ancestor = ancestor.parentElement;
      const semantic = new Set(["TABLE", "THEAD", "TBODY", "TR", "TH", "TD", "UL", "OL", "LI", "H1", "H2", "H3", "H4", "P", "PRE", "CODE", "STRONG", "B", "EM", "I", "SUP", "SUB"]);
      while (ancestor && ancestor !== document.body && ancestor !== document.documentElement) {
        if (semantic.has(ancestor.tagName)) {
          const wrap = ancestor.cloneNode(false);
          wrap.appendChild(frag);
          frag = wrap;
        }
        ancestor = ancestor.parentElement;
      }
      container.appendChild(frag);
    }
    return JSON.stringify({ html: container.innerHTML, text: sel.toString() });
  } catch (err) {
    return JSON.stringify({ html: "", text: "", error: String(err) });
  }
})();
"""


class RichPreviewWidget(QWidget):
    """Displays converted HTML + native MathML formulas and intercepts Ctrl+C / right-click copy."""

    selection_copy_requested = Signal(str, str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)

        self._use_webengine = HAS_WEBENGINE
        if self._use_webengine and QWebEngineView is not None:
            self._view = QWebEngineView(self)
            self._view.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
            self._view.customContextMenuRequested.connect(self._show_context_menu)
            self._view.installEventFilter(self)
            # Also monitor child focus proxy widget created by QtWebEngine
            if self._view.focusProxy() is not None:
                self._view.focusProxy().installEventFilter(self)
        else:
            self._view = QTextBrowser(self)
            self._view.setOpenExternalLinks(False)
            self._view.setFrameShape(QTextBrowser.Shape.NoFrame)
            self._view.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
            self._view.customContextMenuRequested.connect(self._show_context_menu)
            self._view.installEventFilter(self)

        layout.addWidget(self._view)

        # WidgetWithChildrenShortcut guarantees Ctrl+C is intercepted even inside WebEngine's child view
        self._copy_shortcut = QShortcut(QKeySequence.StandardKey.Copy, self)
        self._copy_shortcut.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
        self._copy_shortcut.activated.connect(self.trigger_selection_copy)

    @property
    def engine_name(self) -> str:
        return "WebEngine (Chromium MathML)" if self._use_webengine else "Qt TextBrowser"

    def set_html(self, html: str, *, dark: bool = False) -> None:
        if self._use_webengine and QWebEngineView is not None:
            bg = QColor("#14161a" if dark else "#ffffff")
            self._view.page().setBackgroundColor(bg)
            self._view.setHtml(html)
            # Re-attach event filter if WebEngine recreated its RenderWidgetHostView child
            if self._view.focusProxy() is not None:
                self._view.focusProxy().installEventFilter(self)
        else:
            self._view.setHtml(html)

    def eventFilter(self, obj: QObject, event: QEvent) -> bool:
        if event.type() == QEvent.Type.KeyPress and isinstance(event, QKeyEvent):
            is_ctrl_c = (
                event.key() == Qt.Key.Key_C
                and bool(event.modifiers() & Qt.KeyboardModifier.ControlModifier)
                and not bool(event.modifiers() & Qt.KeyboardModifier.ShiftModifier)
                and not bool(event.modifiers() & Qt.KeyboardModifier.AltModifier)
            )
            if is_ctrl_c:
                self.trigger_selection_copy()
                return True
        return super().eventFilter(obj, event)

    def _show_context_menu(self, pos) -> None:
        menu = QMenu(self)
        act_copy = QAction("复制选中内容（Office 公式格式）", self)
        act_copy.triggered.connect(self.trigger_selection_copy)
        menu.addAction(act_copy)

        act_select_all = QAction("全选", self)
        act_select_all.triggered.connect(self._select_all)
        menu.addAction(act_select_all)

        menu.exec(self._view.mapToGlobal(pos))

    def _select_all(self) -> None:
        if self._use_webengine and QWebEngineView is not None:
            self._view.page().runJavaScript(
                "(() => { const r = document.createRange(); r.selectNodeContents(document.body); "
                "const s = window.getSelection(); s.removeAllRanges(); s.addRange(r); })();"
            )
        elif isinstance(self._view, QTextBrowser):
            self._view.selectAll()

    def trigger_selection_copy(self) -> None:
        """Extract current selection from the preview and emit selection_copy_requested."""
        if self._use_webengine and QWebEngineView is not None:
            self._view.page().runJavaScript(_JS_EXTRACT_SELECTION, self._on_js_selection_result)
        elif isinstance(self._view, QTextBrowser):
            cursor = self._view.textCursor()
            if cursor.hasSelection():
                self.selection_copy_requested.emit(cursor.selection().toHtml(), cursor.selectedText())

    def _on_js_selection_result(self, payload) -> None:
        data = None
        if isinstance(payload, str) and payload.strip():
            try:
                data = json.loads(payload)
            except Exception:
                data = None
        elif isinstance(payload, dict):
            data = payload

        if isinstance(data, dict):
            html = str(data.get("html") or "")
            text = str(data.get("text") or "")
            self.selection_copy_requested.emit(html, text)
        else:
            self.selection_copy_requested.emit("", "")
