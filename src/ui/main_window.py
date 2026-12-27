"""Main minimalist modern GUI window for FormulaPaste."""

from __future__ import annotations

import sys
from pathlib import Path
import re

from PySide6.QtCore import QSettings, Qt, QTimer, Signal
from PySide6.QtGui import QDragEnterEvent, QDropEvent, QIcon, QKeySequence, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSizePolicy,
    QSplitter,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from ..core.converter import (
    convert_content,
    convert_preview_selection_to_office_html,
    render_office_preview_for_theme,
    render_preview_html_for_theme,
)
from ..core.exporter import export_docx, export_result
from ..core.models import ConversionOptions, ConversionResult, TargetFormat
from ..core.normalizer import html_to_markdown_with_latex
from ..platform.clipboard import (
    ClipboardError,
    read_clipboard_content,
    write_rich_clipboard,
)
from ..platform.hotkey import GlobalHotkeyManager
from ..platform.office_bridge import OfficeBridgeError, OfficeClipboardBridge
from .help_dialog import HelpDialog
from .preview_renderer import RichPreviewWidget
from .styles import DARK_THEME, LIGHT_THEME

def _asset_path(relative: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent.parent))
    return base / relative


SAMPLE_CONTENT = r"""# 神经网络反向传播核心公式

在深度学习中，给定损失函数 $\mathcal{L}(\theta)$，参数 $\theta$ 的梯度下降更新规则为：

$$\theta_{t+1} = \theta_t - \eta \nabla_\theta \mathcal{L}(\theta_t)$$

其中学习率 $\eta > 0$，交叉熵损失函数定义为：

\[
\mathcal{L} = -\frac{1}{N} \sum_{i=1}^{N} \sum_{c=1}^{C} y_{i,c} \log(\hat{y}_{i,c})
\]

## 常见优化器对比

| 优化器 | 核心特点 | 推荐学习率 | 适用场景 |
| --- | --- | --- | --- |
| **SGD** | 简单稳定，配合动量效果好 | `0.01` | CV 视觉任务 |
| **Adam** | 自适应一阶/二阶矩估计 | `0.001` | 通用深度学习 |
| **AdamW** | 解耦权重衰减，泛化更强 | `3e-4` | LLM / Transformer |

> 提示：切换顶部目标格式（Word / PowerPoint / Excel / WPS），点击右上角「复制输出内容」，然后直接到目标软件中 `Ctrl+V` 粘贴即可！
"""


class MainWindow(QMainWindow):
    """Primary desktop window for FormulaPaste."""

    hotkey_triggered = Signal()

    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("FormulaPaste — AI 公式与文档转码器")
        ico = _asset_path("assets/icon.ico")
        if ico.exists():
            self.setWindowIcon(QIcon(str(ico)))
        self.resize(1260, 780)
        self.setMinimumSize(960, 620)
        self.setAcceptDrops(True)

        self._dark_mode = False
        self._current_target = TargetFormat.WORD
        self._current_result: ConversionResult | None = None
        self._current_file: Path | None = None
        self._settings = QSettings("FormulaPaste", "FormulaPaste")
        self._hotkey_mgr = GlobalHotkeyManager()
        self._office_bridge = OfficeClipboardBridge()

        self._debounce_timer = QTimer(self)
        self._debounce_timer.setSingleShot(True)
        self._debounce_timer.setInterval(200)
        self._debounce_timer.timeout.connect(self._run_conversion)

        self._toast_timer = QTimer(self)
        self._toast_timer.setSingleShot(True)
        self._toast_timer.timeout.connect(self._hide_toast)

        self._build_ui()
        self._apply_theme(dark=False)
        self._setup_shortcuts()
        self.hotkey_triggered.connect(self._on_global_hotkey)

        # Load sample on startup so user immediately sees rich formula rendering
        self.editor.setPlainText(SAMPLE_CONTENT)
        self._run_conversion()

    # ------------------------------------------------------------------
    # UI Construction
    # ------------------------------------------------------------------
    def _build_ui(self) -> None:
        root = QWidget(self)
        root.setObjectName("RootContainer")
        self.setCentralWidget(root)

        main_layout = QVBoxLayout(root)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        main_layout.addWidget(self._build_top_bar())
        main_layout.addWidget(self._build_workspace(), 1)
        main_layout.addWidget(self._build_status_bar())

        # Floating toast overlay
        self._toast_label = QLabel(self)
        self._toast_label.setObjectName("ToastLabel")
        self._toast_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._toast_label.hide()

    def _build_top_bar(self) -> QFrame:
        bar = QFrame()
        bar.setObjectName("TopBar")
        bar.setFixedHeight(60)
        layout = QHBoxLayout(bar)
        layout.setContentsMargins(20, 8, 20, 8)
        layout.setSpacing(14)

        # Brand
        title_box = QHBoxLayout()
        title_box.setSpacing(8)
        icon_path = _asset_path("assets/icon.png")
        if icon_path.exists():
            logo_lbl = QLabel()
            pix = QPixmap(str(icon_path)).scaled(
                24, 24, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation
            )
            logo_lbl.setPixmap(pix)
            title_box.addWidget(logo_lbl)
        title = QLabel("FormulaPaste")
        title.setObjectName("AppTitle")
        subtitle = QLabel("AI 公式无损转码")
        subtitle.setObjectName("AppSubtitle")
        title_box.addWidget(title)
        title_box.addWidget(subtitle)
        layout.addLayout(title_box)

        layout.addStretch(1)

        # Target Format Segmented Switcher
        seg_frame = QFrame()
        seg_frame.setObjectName("SegmentContainer")
        seg_frame.setSizePolicy(QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Fixed)
        seg_layout = QHBoxLayout(seg_frame)
        seg_layout.setContentsMargins(4, 4, 4, 4)
        seg_layout.setSpacing(4)

        self._target_group = QButtonGroup(self)
        self._target_group.setExclusive(True)
        self._target_buttons: dict[TargetFormat, QPushButton] = {}

        for fmt in TargetFormat:
            btn = QPushButton(fmt.label)
            btn.setCheckable(True)
            btn.setProperty("class", "segment-btn")
            btn.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            # Reserve generous width by CJK (15px) vs ASCII (9px) + 38px padding
            est_w = sum(15 if ord(ch) > 127 else 9 for ch in fmt.label) + 38
            btn.setMinimumWidth(max(72, est_w))
            if fmt == self._current_target:
                btn.setChecked(True)
            btn.clicked.connect(lambda checked, f=fmt: self._on_target_changed(f))
            self._target_group.addButton(btn)
            self._target_buttons[fmt] = btn
            seg_layout.addWidget(btn)

        layout.addWidget(seg_frame)
        layout.addStretch(1)

        # Right utility buttons
        self._hotkey_btn = QPushButton("快捷键(实验)")
        self._hotkey_btn.setCheckable(True)
        self._hotkey_btn.setProperty("class", "ghost-btn")
        self._hotkey_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._hotkey_btn.setToolTip(
            f"开启实验性全局快捷键 ({GlobalHotkeyManager.DEFAULT_DISPLAY})：\n"
            "在任意位置复制 AI 内容后按快捷键，自动按当前目标格式转换并写回剪贴板"
        )
        self._hotkey_btn.toggled.connect(self._on_toggle_hotkey)
        layout.addWidget(self._hotkey_btn)

        self._theme_btn = QPushButton("深色")
        self._theme_btn.setProperty("class", "ghost-btn")
        self._theme_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._theme_btn.clicked.connect(self._toggle_theme)
        layout.addWidget(self._theme_btn)

        self._help_btn = QPushButton("帮助")
        self._help_btn.setProperty("class", "ghost-btn")
        self._help_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._help_btn.setToolTip("查看使用说明、快捷键与作者信息 (F1)")
        self._help_btn.clicked.connect(self._open_help_dialog)
        layout.addWidget(self._help_btn)

        return bar

    def _build_workspace(self) -> QWidget:
        wrapper = QWidget()
        layout = QHBoxLayout(wrapper)
        layout.setContentsMargins(18, 16, 18, 14)
        layout.setSpacing(0)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setHandleWidth(12)
        splitter.addWidget(self._build_input_card())
        splitter.addWidget(self._build_output_card())
        splitter.setStretchFactor(0, 1)
        splitter.setStretchFactor(1, 1)

        layout.addWidget(splitter)
        return wrapper

    def _build_input_card(self) -> QFrame:
        card = QFrame()
        card.setObjectName("Card")
        v = QVBoxLayout(card)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(0)

        header = QFrame()
        header.setObjectName("CardHeader")
        header.setFixedHeight(48)
        h = QHBoxLayout(header)
        h.setContentsMargins(16, 6, 12, 6)
        h.setSpacing(8)

        self._input_title = QLabel("输入内容 · Markdown / LaTeX / AI 粘贴")
        self._input_title.setObjectName("CardTitle")
        h.addWidget(self._input_title)
        h.addStretch(1)

        btn_smart_paste = QPushButton("智能粘贴")
        btn_smart_paste.setProperty("class", "secondary-btn")
        btn_smart_paste.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_smart_paste.setToolTip("读取剪贴板（自动识别 ChatGPT/DeepSeek 网页复制的富文本公式并还原）")
        btn_smart_paste.clicked.connect(self._smart_paste_from_clipboard)
        h.addWidget(btn_smart_paste)

        btn_open = QPushButton("打开文件")
        btn_open.setProperty("class", "ghost-btn")
        btn_open.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_open.setToolTip("导入 .md / .markdown / .txt / .html 文件（也支持直接拖拽进窗口）")
        btn_open.clicked.connect(self._open_file_dialog)
        h.addWidget(btn_open)

        btn_copy_md = QPushButton("复制标准MD")
        btn_copy_md.setProperty("class", "ghost-btn")
        btn_copy_md.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_copy_md.setToolTip(
            "复制清洗后的纯文本 Markdown（已将 \\(...\\) / \\[...\\] 转为标准 $...$ / $$...$$，适合直接粘贴到 Typora / Obsidian）"
        )
        btn_copy_md.clicked.connect(self._copy_normalized_markdown)
        h.addWidget(btn_copy_md)

        btn_sample = QPushButton("示例")
        btn_sample.setProperty("class", "ghost-btn")
        btn_sample.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_sample.clicked.connect(self._load_sample)
        h.addWidget(btn_sample)

        btn_clear = QPushButton("清空")
        btn_clear.setProperty("class", "ghost-btn")
        btn_clear.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_clear.clicked.connect(self._clear_input)
        h.addWidget(btn_clear)

        v.addWidget(header)

        self.editor = QPlainTextEdit()
        self.editor.setObjectName("SourceEditor")
        self.editor.setPlaceholderText(
            "在此粘贴 AI 输出的内容（支持 Markdown、LaTeX 公式 $...$ / $$...$$ / \\(...\\) / \\[...\\]），\n"
            "或点击「智能粘贴」自动还原网页端复制的公式，也可以直接拖入 .md / .txt / .html 文件..."
        )
        self.editor.textChanged.connect(self._schedule_conversion)
        v.addWidget(self.editor, 1)

        return card

    def _build_output_card(self) -> QFrame:
        card = QFrame()
        card.setObjectName("Card")
        v = QVBoxLayout(card)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(0)

        header = QFrame()
        header.setObjectName("CardHeader")
        header.setFixedHeight(48)
        h = QHBoxLayout(header)
        h.setContentsMargins(14, 6, 12, 6)
        h.setSpacing(8)

        # 3-tab preview switcher: Realistic Target Preview | Source Input Render | Output Code
        self._btn_view_office = QPushButton(f"{self._current_target.label} 预览")
        self._btn_view_office.setCheckable(True)
        self._btn_view_office.setChecked(True)
        self._btn_view_office.setProperty("class", "ghost-btn")
        self._btn_view_office.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_view_office.setToolTip("真实模拟导出/粘贴到当前目标软件中的页面与排版效果")

        self._btn_view_source = QPushButton("源输入")
        self._btn_view_source.setCheckable(True)
        self._btn_view_source.setProperty("class", "ghost-btn")
        self._btn_view_source.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_view_source.setToolTip("原始 Markdown 与公式的富文本渲染预览")

        self._btn_view_code = QPushButton("转码源码")
        self._btn_view_code.setCheckable(True)
        self._btn_view_code.setProperty("class", "ghost-btn")
        self._btn_view_code.setCursor(Qt.CursorShape.PointingHandCursor)

        view_group = QButtonGroup(self)
        view_group.setExclusive(True)
        view_group.addButton(self._btn_view_office)
        view_group.addButton(self._btn_view_source)
        view_group.addButton(self._btn_view_code)
        self._btn_view_office.clicked.connect(lambda: self._output_stack.setCurrentIndex(0))
        self._btn_view_source.clicked.connect(lambda: self._output_stack.setCurrentIndex(1))
        self._btn_view_code.clicked.connect(lambda: self._output_stack.setCurrentIndex(2))

        h.addWidget(self._btn_view_office)
        h.addWidget(self._btn_view_source)
        h.addWidget(self._btn_view_code)
        h.addStretch(1)

        self._btn_export = QPushButton("导出文件")
        self._btn_export.setProperty("class", "secondary-btn")
        self._btn_export.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_export.setToolTip("导出为原生 .docx / .pptx / .xlsx / .html 文件")
        self._btn_export.clicked.connect(self._export_file_dialog)
        h.addWidget(self._btn_export)

        self._btn_copy = QPushButton("复制输出内容")
        self._btn_copy.setProperty("class", "primary-btn")
        self._btn_copy.setCursor(Qt.CursorShape.PointingHandCursor)
        self._btn_copy.setToolTip("将转换后的 Office 富文本写入剪贴板，直接到目标软件中 Ctrl+V 粘贴 (Ctrl+Shift+C)")
        self._btn_copy.clicked.connect(self._copy_output_to_clipboard)
        h.addWidget(self._btn_copy)

        v.addWidget(header)

        self._output_stack = QStackedWidget()
        self._office_preview_widget = RichPreviewWidget()
        self._source_preview_widget = RichPreviewWidget()
        self._office_preview_widget.selection_copy_requested.connect(self._on_preview_selection_copy)
        self._source_preview_widget.selection_copy_requested.connect(self._on_preview_selection_copy)
        self._code_view = QPlainTextEdit()
        self._code_view.setObjectName("CodeView")
        self._code_view.setReadOnly(True)

        self._output_stack.addWidget(self._office_preview_widget)
        self._output_stack.addWidget(self._source_preview_widget)
        self._output_stack.addWidget(self._code_view)
        v.addWidget(self._output_stack, 1)

        return card

    def _build_status_bar(self) -> QFrame:
        bar = QFrame()
        bar.setObjectName("StatusBar")
        bar.setFixedHeight(38)
        h = QHBoxLayout(bar)
        h.setContentsMargins(20, 4, 20, 4)
        h.setSpacing(12)

        self._status_label = QLabel("就绪")
        self._status_label.setObjectName("StatusText")
        h.addWidget(self._status_label)

        self._hint_badge = QLabel("")
        self._hint_badge.setObjectName("HintBadge")
        h.addWidget(self._hint_badge)

        h.addStretch(1)

        self._chk_fix_latex = QCheckBox("自动修复 AI 公式定界符")
        self._chk_fix_latex.setChecked(True)
        self._chk_fix_latex.stateChanged.connect(self._schedule_conversion)
        h.addWidget(self._chk_fix_latex)

        return bar

    # ------------------------------------------------------------------
    # Shortcuts & Theme
    # ------------------------------------------------------------------
    def _setup_shortcuts(self) -> None:
        QShortcut(QKeySequence("Ctrl+Shift+C"), self, activated=self._copy_output_to_clipboard)
        QShortcut(QKeySequence("Ctrl+O"), self, activated=self._open_file_dialog)
        QShortcut(QKeySequence("Ctrl+S"), self, activated=self._export_file_dialog)
        QShortcut(QKeySequence("F1"), self, activated=self._open_help_dialog)

    def _open_help_dialog(self) -> None:
        dlg = HelpDialog(self, dark=self._dark_mode)
        dlg.exec()

    def _apply_theme(self, *, dark: bool) -> None:
        self._dark_mode = dark
        self.setStyleSheet(DARK_THEME if dark else LIGHT_THEME)
        self._theme_btn.setText("浅色" if dark else "深色")
        if self._current_result is not None:
            office_html = render_office_preview_for_theme(
                self._current_result.office_preview_html, dark=dark
            )
            self._office_preview_widget.set_html(office_html, dark=dark)
            themed_html = render_preview_html_for_theme(self._current_result.preview_html, dark=dark)
            self._source_preview_widget.set_html(themed_html, dark=dark)

    def _toggle_theme(self) -> None:
        self._apply_theme(dark=not self._dark_mode)

    # ------------------------------------------------------------------
    # Conversion Pipeline
    # ------------------------------------------------------------------
    def _on_target_changed(self, fmt: TargetFormat) -> None:
        self._current_target = fmt
        self._sync_copy_button_state()
        self._run_conversion()

    def _sync_copy_button_state(self) -> None:
        self._btn_view_office.setText(f"{self._current_target.label} 预览")
        if self._current_target.is_presentation:
            self._btn_copy.setEnabled(False)
            self._btn_copy.setText("待开发，请导出")
            self._btn_copy.setToolTip("PPT 直接粘贴功能待开发，请点击左侧「导出文件」生成原生 .pptx")
        else:
            self._btn_copy.setEnabled(True)
            self._btn_copy.setText("复制输出内容")
            self._btn_copy.setToolTip(
                "将转换后的 Office 富文本写入剪贴板，直接到目标软件中 Ctrl+V 粘贴 (Ctrl+Shift+C)"
            )

    def _schedule_conversion(self) -> None:
        self._debounce_timer.start()

    def _run_conversion(self) -> None:
        raw_text = self.editor.toPlainText()
        options = ConversionOptions(
            fix_latex_delimiters=self._chk_fix_latex.isChecked(),
            fix_inline_spaces=self._chk_fix_latex.isChecked(),
        )
        result = convert_content(raw_text, self._current_target, options=options)
        self._current_result = result

        office_html = render_office_preview_for_theme(
            result.office_preview_html, dark=self._dark_mode
        )
        self._office_preview_widget.set_html(office_html, dark=self._dark_mode)

        themed_html = render_preview_html_for_theme(result.preview_html, dark=self._dark_mode)
        self._source_preview_widget.set_html(themed_html, dark=self._dark_mode)
        self._code_view.setPlainText(result.clipboard_html)

        # Update status bar
        rep = result.formula_report
        parts = [f"目标: {self._current_target.label}"]
        if rep.total > 0:
            parts.append(
                f"公式: {rep.omml_success}/{rep.total} (行内 {rep.inline_count} · 块级 {rep.block_count})"
            )
            if rep.failed > 0:
                parts.append(f"失败 {rep.failed}")
        if result.table_count > 0:
            parts.append(f"表格: {result.table_count}")
        parts.append(f"{result.elapsed_ms:.1f} ms")
        self._status_label.setText("  |  ".join(parts))

        if result.warnings:
            self._hint_badge.setObjectName("WarningBadge")
            self._hint_badge.setText(result.warnings[0])
        else:
            self._hint_badge.setObjectName("HintBadge")
            self._hint_badge.setText(self._current_target.paste_hint)
        self._hint_badge.style().unpolish(self._hint_badge)
        self._hint_badge.style().polish(self._hint_badge)

    # ------------------------------------------------------------------
    # Clipboard & File Actions
    # ------------------------------------------------------------------
    def _smart_paste_from_clipboard(self) -> None:
        try:
            html_frag, plain = read_clipboard_content()
        except ClipboardError as exc:
            self.show_toast(str(exc))
            return

        if html_frag and any(
            marker in html_frag.lower()
            for marker in ("katex", "mjx-container", "<math", "<table", "data-math-source")
        ):
            converted_md = html_to_markdown_with_latex(html_frag)
            if converted_md.strip():
                self._current_file = None
                self._input_title.setText("输入内容 · 已智能还原网页公式")
                self.editor.setPlainText(converted_md)
                self._run_conversion()
                self.show_toast("已智能识别网页富文本公式并还原为 Markdown")
                return

        if plain:
            self._current_file = None
            self._input_title.setText("输入内容 · 剪贴板粘贴")
            self.editor.setPlainText(plain)
            self._run_conversion()
            self.show_toast("已粘贴剪贴板文本并完成转码")
        else:
            self.show_toast("剪贴板为空")

    def _on_preview_selection_copy(self, selected_html: str, selected_text: str) -> None:
        """Handle Ctrl+C or right-click copy directly from either preview pane."""
        if not selected_html.strip() and not selected_text.strip():
            self.show_toast("请先在预览区选中要复制的内容")
            return
        try:
            office_html, clean_plain = convert_preview_selection_to_office_html(
                selected_html,
                self._current_target,
            )
            write_rich_clipboard(
                html=office_html,
                text=clean_plain or selected_text,
            )
            if self._current_target.is_presentation:
                self.show_toast("已复制选中内容为通用 Office 公式格式（PPT 建议优先使用导出 .pptx）")
            else:
                self.show_toast(
                    f"已复制选中内容为 {self._current_target.label} 格式，直接 Ctrl+V 粘贴即可"
                )
        except Exception as exc:
            self.show_toast(f"复制选中内容失败: {exc}")

    def _copy_normalized_markdown(self) -> None:
        """Copy clean, normalized plain-text Markdown ($$ / $) suitable for Typora & Obsidian."""
        if self._current_result is None or not self._current_result.normalized_markdown.strip():
            self.show_toast("请先输入或粘贴内容")
            return
        try:
            write_rich_clipboard(html=None, text=self._current_result.normalized_markdown)
            self.show_toast("已复制标准化纯文本 Markdown（可直接粘贴至 Typora / Obsidian）")
        except ClipboardError as exc:
            self.show_toast(str(exc))

    def _copy_output_to_clipboard(self) -> None:
        if self._current_target.is_presentation:
            self.show_toast("PPT 直接复制待开发，请点击「导出文件」生成 .pptx")
            return
        if self._current_result is None or not self.editor.toPlainText().strip():
            self.show_toast("请先输入或粘贴内容")
            return
        if self._current_target.is_spreadsheet and self._current_result.table_count == 0:
            self.show_toast("当前内容未检测到表格（Excel 模式仅识别表格）")
            return

        try:
            write_rich_clipboard(
                html=self._current_result.clipboard_html,
                text=self._current_result.clipboard_text,
            )
            self.show_toast(
                f"已复制为 {self._current_target.label} 格式，直接 Ctrl+V 粘贴即可"
            )
        except ClipboardError as exc:
            self.show_toast(str(exc))

    def _get_saved_dir(self, key: str, fallback_key: str | None = None) -> str:
        for k in (key, fallback_key):
            if not k:
                continue
            val = self._settings.value(k, "", type=str)
            if val and Path(val).is_dir():
                return val
        return ""

    def _open_file_dialog(self) -> None:
        start_dir = self._get_saved_dir("last_open_dir", "last_export_dir")
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "选择要转换的文件",
            start_dir,
            "文档文件 (*.md *.markdown *.txt *.html *.htm);;所有文件 (*.*)",
        )
        if file_path:
            self._load_file(Path(file_path))

    def _load_file(self, path: Path) -> None:
        try:
            text = path.read_text(encoding="utf-8")
        except UnicodeDecodeError:
            text = path.read_text(encoding="gbk", errors="replace")
        except Exception as exc:
            QMessageBox.warning(self, "读取失败", f"无法读取文件:\n{exc}")
            return

        if path.suffix.lower() in (".html", ".htm"):
            text = html_to_markdown_with_latex(text)

        self._current_file = path
        self._settings.setValue("last_open_dir", str(path.parent))
        self._input_title.setText(f"源文件 · {path.name}")
        self.editor.setPlainText(text)
        self._run_conversion()
        self.show_toast(f"已加载文件: {path.name}")

    def _build_export_filename(self, default_ext: str) -> str:
        """Build default export name: FPout_<first line up to 20 chars / 10 CJK chars><ext>."""
        raw = self.editor.toPlainText()
        first_line = ""
        for line in raw.splitlines():
            cleaned = line.strip()
            if not cleaned:
                continue
            # Strip leading markdown markers (#, >, -, *, digits.) and inline ** / ` / $
            cleaned = re.sub(r"^(?:[>#*\-+]\s*|\d+\.\s+)+", "", cleaned)
            cleaned = re.sub(r"[`*~$\\/:?\"<>|]", "", cleaned).strip()
            if cleaned:
                first_line = cleaned
                break

        if not first_line:
            snippet = "output"
        else:
            # Truncate to max 20 display chars (CJK=2, ASCII=1 => ~10 CJK chars)
            chars: list[str] = []
            width = 0
            for ch in first_line:
                w = 2 if ord(ch) > 127 else 1
                if width + w > 20:
                    break
                chars.append(ch)
                width += w
            snippet = "".join(chars).strip(" ._-") or "output"

        return f"FPout_{snippet}{default_ext}"

    def _export_file_dialog(self) -> None:
        if self._current_result is None or not self.editor.toPlainText().strip():
            self.show_toast("没有可导出的内容")
            return
        if self._current_target.is_spreadsheet and self._current_result.table_count == 0:
            self.show_toast("当前内容未检测到表格（Excel 模式仅导出表格）")
            return

        default_ext = self._current_target.default_extension
        default_name = self._build_export_filename(default_ext)
        last_dir = self._get_saved_dir("last_export_dir", "last_open_dir")
        initial_path = str(Path(last_dir) / default_name) if last_dir else default_name

        filters = (
            "Word 文档 (*.docx);;"
            "PowerPoint 演示文稿 (*.pptx);;"
            "Excel 工作簿 (*.xlsx);;"
            "Office 兼容网页 (*.html)"
        )
        selected_filter = {
            ".docx": "Word 文档 (*.docx)",
            ".pptx": "PowerPoint 演示文稿 (*.pptx)",
            ".xlsx": "Excel 工作簿 (*.xlsx)",
            ".html": "Office 兼容网页 (*.html)",
        }.get(default_ext, "Word 文档 (*.docx)")

        save_path, _ = QFileDialog.getSaveFileName(
            self,
            "导出转换后的文件",
            initial_path,
            filters,
            selected_filter,
        )
        if not save_path:
            return

        try:
            out = export_result(self._current_result, save_path)
            self._settings.setValue("last_export_dir", str(out.parent))
            self.show_toast(f"导出成功: {out.name}")
        except Exception as exc:
            QMessageBox.critical(self, "导出失败", f"导出文件时出错:\n{exc}")

    def _load_sample(self) -> None:
        self._current_file = None
        self._input_title.setText("输入内容 · 示例文档")
        self.editor.setPlainText(SAMPLE_CONTENT)
        self._run_conversion()

    def _clear_input(self) -> None:
        self._current_file = None
        self._input_title.setText("输入内容 · Markdown / LaTeX / AI 粘贴")
        self.editor.clear()
        self._run_conversion()

    # ------------------------------------------------------------------
    # Experimental Global Hotkey
    # ------------------------------------------------------------------
    def _on_toggle_hotkey(self, checked: bool) -> None:
        if checked:
            ok, msg = self._hotkey_mgr.start(self.hotkey_triggered.emit)
            if not ok:
                self._hotkey_btn.blockSignals(True)
                self._hotkey_btn.setChecked(False)
                self._hotkey_btn.blockSignals(False)
            self.show_toast(msg)
        else:
            self._hotkey_mgr.stop()
            self.show_toast("已关闭实验性全局快捷键")

    def _on_global_hotkey(self) -> None:
        """Read current clipboard, convert for active target, and write back to clipboard."""
        self._smart_paste_from_clipboard()
        if self._current_result is not None and self.editor.toPlainText().strip():
            self._copy_output_to_clipboard()

    # ------------------------------------------------------------------
    # Drag & Drop Support
    # ------------------------------------------------------------------
    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent) -> None:
        urls = event.mimeData().urls()
        if not urls:
            return
        local_path = Path(urls[0].toLocalFile())
        if local_path.is_file():
            self._load_file(local_path)

    # ------------------------------------------------------------------
    # Toast Overlay
    # ------------------------------------------------------------------
    def show_toast(self, message: str, duration_ms: int = 2200) -> None:
        self._toast_label.setText(message)
        hint = self._toast_label.sizeHint()
        w = min(hint.width() + 24, self.width() - 40)
        h = hint.height() + 8
        self._toast_label.resize(w, h)
        x = (self.width() - w) // 2
        y = self.height() - h - 54
        self._toast_label.move(x, y)
        self._toast_label.raise_()
        self._toast_label.show()
        self._toast_timer.start(duration_ms)

    def _hide_toast(self) -> None:
        self._toast_label.hide()

    def closeEvent(self, event) -> None:
        self._hotkey_mgr.stop()
        self._office_bridge.shutdown()
        super().closeEvent(event)
