"""Modern Help & About dialog styled after Kerwin0126's recent desktop apps."""

from __future__ import annotations

import sys
from pathlib import Path

from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QDesktopServices, QPixmap
from PySide6.QtWidgets import (
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

GITHUB_PROFILE_URL = "https://github.com/Kerwin0126"
GITHUB_REPOS_URL = "https://github.com/Kerwin0126?tab=repositories"
AUTHOR_EMAIL = "mailto:kerwin126@foxmail.com"


class HelpDialog(QDialog):
    """Minimalist Help & About modal matching Light/Dark themes."""

    def __init__(self, parent: QWidget | None = None, *, dark: bool = False) -> None:
        super().__init__(parent)
        self.setWindowTitle("帮助与关于 — FormulaPaste")
        self.resize(620, 620)
        self.setMinimumSize(540, 500)
        self._dark = dark
        self._build_ui()
        self._apply_style()

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)

        content = QWidget()
        content.setObjectName("HelpContent")
        layout = QVBoxLayout(content)
        layout.setContentsMargins(24, 22, 24, 20)
        layout.setSpacing(14)

        # 1. Hero / Brand & Author Card (matching AhkKeyMapper / Better-lyrics style)
        hero = QFrame()
        hero.setObjectName("HelpCard")
        hero_l = QVBoxLayout(hero)
        hero_l.setContentsMargins(20, 18, 20, 16)
        hero_l.setSpacing(6)

        base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent.parent.parent))
        icon_file = base / "assets" / "icon.png"
        if icon_file.exists():
            icon_lbl = QLabel()
            icon_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
            pix = QPixmap(str(icon_file)).scaled(
                64, 64, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation
            )
            icon_lbl.setPixmap(pix)
            hero_l.addWidget(icon_lbl)

        title = QLabel("FormulaPaste | 公式无损转码")
        title.setObjectName("HelpHeroTitle")
        title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hero_l.addWidget(title)

        slogan = QLabel("把混乱的公式交给转码，把干净的排版留给自己。")
        slogan.setObjectName("HelpSlogan")
        slogan.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hero_l.addWidget(slogan)

        tags = QLabel("AI 公式无损转换 · 原生可编辑 OMML · Word / PPT / Excel / WPS · 本地毫秒级处理")
        tags.setObjectName("HelpTags")
        tags.setAlignment(Qt.AlignmentFlag.AlignCenter)
        tags.setWordWrap(True)
        hero_l.addWidget(tags)

        author = QLabel(
            '<b>作者：kerwin</b> &nbsp;·&nbsp; @ KUST (Kunming University of Science and Technology)'
            '<br/><span style="font-size:11.5px;">kerwin126@foxmail.com</span>'
        )
        author.setObjectName("HelpAuthor")
        author.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hero_l.addWidget(author)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        btn_row.addStretch(1)

        btn_github = QPushButton("GitHub 主页")
        btn_github.setObjectName("LinkPrimaryBtn")
        btn_github.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_github.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(GITHUB_PROFILE_URL)))
        btn_row.addWidget(btn_github)

        btn_repos = QPushButton("更多项目")
        btn_repos.setObjectName("LinkGhostBtn")
        btn_repos.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_repos.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(GITHUB_REPOS_URL)))
        btn_row.addWidget(btn_repos)

        btn_mail = QPushButton("联系作者")
        btn_mail.setObjectName("LinkGhostBtn")
        btn_mail.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_mail.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(AUTHOR_EMAIL)))
        btn_row.addWidget(btn_mail)

        btn_row.addStretch(1)
        hero_l.addSpacing(4)
        hero_l.addLayout(btn_row)
        layout.addWidget(hero)

        # 2. Quick Usage Guide
        layout.addWidget(
            self._make_section_card(
                "使用说明",
                "• <b>导入内容</b>：直接粘贴 AI 输出的 Markdown / LaTeX；点击「智能粘贴」可自动还原网页端（ChatGPT / DeepSeek / Claude 等）复制的 KaTeX/MathJax 公式；也可点击「打开文件」或直接拖入 <code>.md / .txt / .html</code>。<br/>"
                "• <b>Word / WPS 文字</b>：点击右上角「复制输出内容」复制整篇，或在右侧预览区用鼠标划选任意段落/公式后按 <code>Ctrl+C</code>（或右键复制），到 Word 中直接 <code>Ctrl+V</code> 即可编辑公式。<br/>"
                "• <b>PowerPoint / WPS 演示</b>：直接剪贴板粘贴待开发，请点击「导出文件」生成原生可编辑 <code>.pptx</code>（按 <code>#</code> / <code>##</code> 自动分页）。<br/>"
                "• <b>Excel / WPS 表格</b>：仅提取 Markdown 表格（自动忽略正文），支持复制粘贴及导出 <code>.xlsx</code>。<br/>"
                "• <b>Typora / Obsidian</b>：点击左侧「复制标准MD」，可将 <code>\\(...\\)</code> / <code>\\[...\\]</code> 统一转为 <code>$...$</code> / <code>$$...$$</code> 纯文本。",
            )
        )

        # 3. Shortcuts
        layout.addWidget(
            self._make_section_card(
                "快捷键速查",
                "• <code>Ctrl + Shift + C</code>：复制完整转换结果到剪贴板<br/>"
                "• <code>预览区划选 + Ctrl + C</code>：复制选中片段为 Office 原生公式 / 表格<br/>"
                "• <code>Ctrl + O</code>：打开本地文档 &nbsp;&nbsp;|&nbsp;&nbsp; <code>Ctrl + S</code>：导出文件（默认命名 <code>FPout_前10字</code>）<br/>"
                "• <code>Ctrl + Shift + Alt + V</code>：全局快捷键（需开启顶部「快捷键(实验)」）<br/>"
                "• <code>F1</code>：打开本帮助窗口",
            )
        )

        # 4. License & Credits (matching Kerwin0126's recent non-commercial attribution license notice)
        layout.addWidget(
            self._make_section_card(
                "许可与致谢",
                "本项目采用附带非商业限制的源码公开许可：允许非商业学习、使用、修改和分享；须保留作者署名、许可和修改说明，禁止冒认原创、换壳销售及未经授权的商业利用。<br/><br/>"
                "第三方组件与灵感致谢：<code>PasteMD</code>、<code>PySide6 (Qt6)</code>、<code>latex2mathml</code>、<code>mathml2omml-as</code>、<code>markdown-it-py</code>、<code>python-docx</code>、<code>python-pptx</code>、<code>openpyxl</code> 等，各组件继续适用其原有开源许可。",
            )
        )

        layout.addStretch(1)
        scroll.setWidget(content)
        root.addWidget(scroll, 1)

        # Footer close bar
        footer = QFrame()
        footer.setObjectName("HelpFooter")
        f_l = QHBoxLayout(footer)
        f_l.setContentsMargins(20, 10, 20, 10)
        f_l.addStretch(1)
        btn_close = QPushButton("知道了")
        btn_close.setObjectName("LinkPrimaryBtn")
        btn_close.setCursor(Qt.CursorShape.PointingHandCursor)
        btn_close.clicked.connect(self.accept)
        f_l.addWidget(btn_close)
        root.addWidget(footer)

    def _make_section_card(self, title: str, html_body: str) -> QFrame:
        card = QFrame()
        card.setObjectName("HelpCard")
        v = QVBoxLayout(card)
        v.setContentsMargins(18, 14, 18, 14)
        v.setSpacing(6)

        lbl_title = QLabel(title)
        lbl_title.setObjectName("HelpSectionTitle")
        v.addWidget(lbl_title)

        lbl_body = QLabel(html_body)
        lbl_body.setObjectName("HelpBody")
        lbl_body.setWordWrap(True)
        lbl_body.setTextFormat(Qt.TextFormat.RichText)
        lbl_body.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        v.addWidget(lbl_body)
        return card

    def _apply_style(self) -> None:
        if self._dark:
            self.setStyleSheet(
                """
                QDialog, QWidget#HelpContent, QScrollArea {
                    background-color: #0d1015;
                    color: #e2e8f0;
                    font-family: "Microsoft YaHei UI", "Segoe UI", sans-serif;
                }
                QFrame#HelpCard {
                    background-color: #141820;
                    border: 1px solid #232a36;
                    border-radius: 12px;
                }
                QLabel#HelpHeroTitle { font-size: 18px; font-weight: 700; color: #f8fafc; }
                QLabel#HelpSlogan { font-size: 13px; color: #93c5fd; font-weight: 500; }
                QLabel#HelpTags { font-size: 11.5px; color: #94a3b8; }
                QLabel#HelpAuthor { font-size: 12.5px; color: #cbd5e1; margin-top: 4px; }
                QLabel#HelpSectionTitle { font-size: 13.5px; font-weight: 700; color: #f1f5f9; }
                QLabel#HelpBody { font-size: 12.5px; color: #cbd5e1; line-height: 1.65; }
                QPushButton#LinkPrimaryBtn {
                    background-color: #3b82f6; color: #ffffff; border: none;
                    border-radius: 7px; padding: 6px 15px; font-size: 12px; font-weight: 600;
                }
                QPushButton#LinkPrimaryBtn:hover { background-color: #2563eb; }
                QPushButton#LinkGhostBtn {
                    background-color: #1e2430; color: #e2e8f0; border: 1px solid #2a3241;
                    border-radius: 7px; padding: 6px 13px; font-size: 12px; font-weight: 500;
                }
                QPushButton#LinkGhostBtn:hover { background-color: #283040; }
                QFrame#HelpFooter { background-color: #141820; border-top: 1px solid #232a36; }
                """
            )
        else:
            self.setStyleSheet(
                """
                QDialog, QWidget#HelpContent, QScrollArea {
                    background-color: #f4f6f9;
                    color: #18181b;
                    font-family: "Microsoft YaHei UI", "Segoe UI", sans-serif;
                }
                QFrame#HelpCard {
                    background-color: #ffffff;
                    border: 1px solid #e2e8f0;
                    border-radius: 12px;
                }
                QLabel#HelpHeroTitle { font-size: 18px; font-weight: 700; color: #0f172a; }
                QLabel#HelpSlogan { font-size: 13px; color: #2563eb; font-weight: 500; }
                QLabel#HelpTags { font-size: 11.5px; color: #64748b; }
                QLabel#HelpAuthor { font-size: 12.5px; color: #334155; margin-top: 4px; }
                QLabel#HelpSectionTitle { font-size: 13.5px; font-weight: 700; color: #0f172a; }
                QLabel#HelpBody { font-size: 12.5px; color: #334155; line-height: 1.65; }
                QPushButton#LinkPrimaryBtn {
                    background-color: #2563eb; color: #ffffff; border: none;
                    border-radius: 7px; padding: 6px 15px; font-size: 12px; font-weight: 600;
                }
                QPushButton#LinkPrimaryBtn:hover { background-color: #1d4ed8; }
                QPushButton#LinkGhostBtn {
                    background-color: #f8fafc; color: #334155; border: 1px solid #cbd5e1;
                    border-radius: 7px; padding: 6px 13px; font-size: 12px; font-weight: 500;
                }
                QPushButton#LinkGhostBtn:hover { background-color: #eef2f6; }
                QFrame#HelpFooter { background-color: #ffffff; border-top: 1px solid #e4e7ec; }
                """
            )
