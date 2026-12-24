<p align="center"><img src="assets/icon.png" width="104" alt="FormulaPaste 图标"></p>
<h1 align="center">FormulaPaste | 公式无损转码</h1>
<p align="center">把混乱的公式交给转码，把干净的排版留给自己。</p>
<p align="center">Windows 桌面端 AI 公式与文档转码工具 · 原生可编辑 OMML · Word / PPT / Excel / WPS · 浅色／深色双主题</p>
<p align="center"><strong>作者：<a href="https://github.com/Kerwin0126">kerwin</a></strong><br>@ KUST (Kunming University of Science and Technology)<br><a href="mailto:kerwin126@foxmail.com">kerwin126@foxmail.com</a></p>
<p align="center"><a href="https://github.com/Kerwin0126/FormulaPaste/releases">下载安装包 / 便携版</a> · <a href="docs/DEPLOYMENT.md">源码部署 / 打包教程</a> · <a href="https://github.com/Kerwin0126/FormulaPaste/issues">反馈问题</a> · <a href="LICENSE">非商业署名许可</a></p>

> [!IMPORTANT]
> **本项目采用附带非商业限制的源码公开许可，不是 OSI 定义的开源软件。** 允许非商业学习、使用、修改和分享；须保留作者署名、许可和修改说明，禁止冒认原创、换壳销售及未经授权的商业利用。完整条款见 [LICENSE](LICENSE)。第三方组件继续适用各自许可，详见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。

**FormulaPaste（公式无损转码）** 是一款面向 Windows 桌面端的简约现代化 GUI 工具，专为解决 **ChatGPT / DeepSeek / Claude / Kimi 等 AI 输出的 Markdown、LaTeX 公式及表格直接粘贴进 Word / PPT / Excel / WPS 后乱码、公式拍平或排版错乱** 等高频痛点而设计——无需安装庞大的 TeX Live 或 Pandoc，纯本地毫秒级完成转换。

---

## 界面预览

> 以下截图均截自真实运行的桌面程序界面，展示内置原创示例内容，不包含个人隐私数据。

<p align="center">
  <img src="docs/images/overview-light.png" width="100%" alt="FormulaPaste 主界面（浅色模式）" />
</p>
<p align="center"><sub>主界面浅色模式：顶部多目标一键切换、左右双栏实时转码与 Word 纸张级所见即所得预览</sub></p>

<table>
  <tr>
    <td align="center" width="50%"><img src="docs/images/overview-dark.png" alt="深色模式" /><br /><sub>一键切换深色外观主题，护眼专注</sub></td>
    <td align="center" width="50%"><img src="docs/images/ppt-preview.png" alt="PowerPoint 16:9 幻灯片分页预览" /><br /><sub>PowerPoint 16:9 幻灯片逐页预览与原生 .pptx 导出</sub></td>
  </tr>
  <tr>
    <td align="center" width="50%"><img src="docs/images/excel-preview.png" alt="Excel 电子表格网格预览" /><br /><sub>Excel 模式仅提取表格，带行列标网格预览与 .xlsx 导出</sub></td>
    <td align="center" width="50%"><img src="docs/images/help-dialog.png" alt="帮助与关于弹窗" /><br /><sub>内置使用指南、快捷键速查与作者信息弹窗</sub></td>
  </tr>
</table>

---

## 核心特性

- **多目标精准转码**：支持 `Word`、`PowerPoint`、`Excel`、`WPS 文字`、`WPS 演示`、`WPS 表格`，顶部一键切换。
- **原生可编辑公式（OMML）**：纯本地 `LaTeX -> Presentation MathML -> Office OMML` 管线，自动清理冗余公式方框（`<m:box>`）与裸上下标（如 `Elena Umili$^{a,*}$`）的占位空框。
- **所见即所得目标预览 + 划选直拷**：提供随目标动态联动的 `Word / PowerPoint / Excel / WPS 预览`、「源输入」与「转码源码」三视图；支持在预览区**直接用鼠标划选任意段落/公式/表格按 `Ctrl+C` 或右键复制**，粘贴进 Word / Excel 仍为原生可编辑公式与干净表格。
- **智能粘贴网页公式**：点击「智能粘贴」读取剪贴板 `CF_HTML`，自动提取网页端 KaTeX / MathJax 公式并还原为标准 Markdown + LaTeX。
- **完整文件导入与导出**：支持打开或拖拽 `.md / .markdown / .txt / .html` 文件；支持导出原生可编辑 `.docx`、`.pptx`、`.xlsx`、`.html`，默认按第一行前 10 个中文字自动命名（`FPout_内容.ext`）。
- **Typora / Obsidian 兼容**：左侧提供「复制标准MD」，一键将 `\(...\)` / `\[...\]` 统一为标准 `$...$` / `$$...$$` 纯文本。
- **实验性全局快捷键**：可选开启 `Ctrl + Shift + Alt + V`，在任意软件复制 AI 内容后后台一键转换剪贴板。

---

## 下载与使用

前往 [Releases 页面](https://github.com/Kerwin0126/FormulaPaste/releases) 下载发布包：
- **集成压缩包（`.zip`）**：内含**免安装直接运行的便携版 `FormulaPaste.exe`** 与 **Windows 标准安装程序 `FormulaPaste-Setup-v1.0.0.exe`**，按需选择即可。
- 也支持在 Releases 中单独下载安装程序。

如需从源码运行或自行打包，请查看 [docs/DEPLOYMENT.md](docs/DEPLOYMENT.md)。
