"""Core data models and target format definitions."""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum


class TargetFormat(str, Enum):
    """Supported target office applications and output formats."""

    WORD = "word"
    PPT = "ppt"
    EXCEL = "excel"
    WPS_WORD = "wps_word"
    WPS_PPT = "wps_ppt"
    WPS_EXCEL = "wps_excel"

    @property
    def label(self) -> str:
        labels = {
            TargetFormat.WORD: "Word",
            TargetFormat.PPT: "PowerPoint",
            TargetFormat.EXCEL: "Excel",
            TargetFormat.WPS_WORD: "WPS 文字",
            TargetFormat.WPS_PPT: "WPS 演示",
            TargetFormat.WPS_EXCEL: "WPS 表格",
        }
        return labels[self]

    @property
    def default_extension(self) -> str:
        exts = {
            TargetFormat.WORD: ".docx",
            TargetFormat.PPT: ".pptx",
            TargetFormat.EXCEL: ".xlsx",
            TargetFormat.WPS_WORD: ".docx",
            TargetFormat.WPS_PPT: ".pptx",
            TargetFormat.WPS_EXCEL: ".xlsx",
        }
        return exts[self]

    @property
    def paste_hint(self) -> str:
        hints = {
            TargetFormat.WORD: "已生成 Word 原生公式 (OMML) 富文本，直接 Ctrl+V 粘贴即可编辑公式",
            TargetFormat.PPT: "PPT 直接复制待开发，请点击「导出文件」生成原生可编辑 .pptx",
            TargetFormat.EXCEL: "已提取表格为 Excel 样式 HTML + TSV，直接 Ctrl+V 粘贴到单元格",
            TargetFormat.WPS_WORD: "已生成 WPS 文字兼容公式 (OMML+MathML) 富文本，直接 Ctrl+V 粘贴",
            TargetFormat.WPS_PPT: "WPS 演示直接复制待开发，请点击「导出文件」生成原生可编辑 .pptx",
            TargetFormat.WPS_EXCEL: "已提取表格为 WPS 表格兼容 HTML + TSV，直接 Ctrl+V 粘贴到单元格",
        }
        return hints[self]

    @property
    def is_spreadsheet(self) -> bool:
        return self in (TargetFormat.EXCEL, TargetFormat.WPS_EXCEL)

    @property
    def is_presentation(self) -> bool:
        return self in (TargetFormat.PPT, TargetFormat.WPS_PPT)


@dataclass
class FormulaReport:
    """Statistics and diagnostics for math formula conversion."""

    total: int = 0
    inline_count: int = 0
    block_count: int = 0
    omml_success: int = 0
    failed: int = 0
    errors: list[str] = field(default_factory=list)


@dataclass
class ConversionOptions:
    """User-configurable conversion options."""

    fix_latex_delimiters: bool = True
    fix_inline_spaces: bool = True
    keep_table_format: bool = True
    ppt_skip_table_omml: bool = True
    font_family: str = "Microsoft YaHei, Calibri"
    font_size_pt: float = 11.0
    ppt_font_size_pt: float = 18.0


@dataclass
class ConversionResult:
    """Output bundle produced by the conversion pipeline."""

    target: TargetFormat
    normalized_markdown: str
    clipboard_html: str
    clipboard_text: str
    preview_html: str
    office_preview_html: str = ""
    formula_report: FormulaReport = field(default_factory=FormulaReport)
    table_count: int = 0
    elapsed_ms: float = 0.0
    warnings: list[str] = field(default_factory=list)
