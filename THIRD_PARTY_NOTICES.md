# 第三方组件与许可

原创部分作者：**Kerwin**。根目录非商业许可（[LICENSE](LICENSE)）仅适用于本项目有权按该许可授权的原创部分，不改变第三方代码的版权、许可和署名。

## Qt / PySide6 / Shiboken

应用界面使用 PySide6 6.12.1、Shiboken6 6.12.1 和 Qt 6.12，遵循 LGPLv3 及 Qt WebEngine（内含 Chromium 第三方组件）对应上游许可。实际应用包含 Qt Core、Gui、Widgets、WebEngineCore、WebEngineWidgets。

- [Qt for Python 许可](https://doc.qt.io/qtforpython-6/licenses.html)
- [Qt LGPL 义务](https://www.qt.io/development/open-source-lgpl-obligations)
- 构建入口：[Qt](https://doc.qt.io/qt-6/build-sources.html)、[Qt for Python](https://doc.qt.io/qtforpython-6/building_from_source/index.html)。

安装版发行目录的动态库目录（`_internal`）保持独立，允许按上游许可修改、替换 LGPL 库，并为调试这些修改进行必要的逆向工程；非商业限制不覆盖第三方库本身的上游权利。

## 核心转换与文档处理依赖

- **latex2mathml**（MIT License）：LaTeX 公式转 Presentation MathML。
- **mathml2omml-as**（MIT License，源自 [AlloteSoftware/mathml2omml_as](https://github.com/AlloteSoftware/mathml2omml_as)）：Presentation MathML 转 Office OMML。
- **markdown-it-py**（MIT License）：CommonMark / GFM Markdown 解析。
- **python-docx / python-pptx / openpyxl**（MIT License）：原生 `.docx`、`.pptx`、`.xlsx` 文件生成。
- **beautifulsoup4 / lxml**（MIT / BSD License）：HTML 与 XML 树解析及 OMML 清理。
- **pywin32**（PSF License）：Windows 原生剪贴板 `CF_HTML` 字节级读写。
- **pynput**（LGPLv3）：可选的实验性全局快捷键监听。
- **Pillow**（HPND / MIT-CMU License）：图标与图像处理。

## 灵感与参考致谢

- [RICHQAQ/PasteMD](https://github.com/RICHQAQ/PasteMD)：参考了 Windows `CF_HTML` 字节偏移构造、Office 2004/12 OMML 条件注释封装及 AI LaTeX 空格修复思路。
- [zsjim818-cmd/chatgpt-mathml-copy-for-office](https://github.com/zsjim818-cmd/chatgpt-mathml-copy-for-office)：参考了网页端 KaTeX/MathJax 公式提取与选区向外补全思路。

## Python 与构建工具

- 本机二进制使用 Python 3.14，遵循 [Python Software Foundation License](https://docs.python.org/3/license.html)。
- 可执行文件打包使用 [PyInstaller](https://pyinstaller.org/)，Windows 安装程序使用 [Inno Setup](https://jrsoftware.org/isinfo.php)。
