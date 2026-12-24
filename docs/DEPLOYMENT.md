# 源码部署与打包教程

本文档说明如何在 Windows 上从源码运行 **FormulaPaste | 公式无损转码**，以及如何构建独立可运行的 `.exe` 与标准安装程序 `.exe`。

## 1. 环境准备

- Windows 10 / 11（64 位）
- Python 3.11+（推荐 Python 3.12 ~ 3.14）
- 打包安装程序需安装 [Inno Setup 6](https://jrsoftware.org/isinfo.php)

## 2. 源码运行

```powershell
git clone https://github.com/Kerwin0126/FormulaPaste.git
cd FormulaPaste

python -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\pip.exe install -r requirements.txt

# 启动图形界面
.\.venv\Scripts\python.exe main.py
```

也可以直接双击根目录的 `run.bat` 无黑窗启动。

## 3. 运行自动化测试

```powershell
.\.venv\Scripts\python.exe tests/test_pipeline.py
```

## 4. 打包便携版 EXE 与安装程序 EXE

安装 PyInstaller：

```powershell
.\.venv\Scripts\pip.exe install pyinstaller
```

### 4.1 构建目录版（供 Inno Setup 安装包使用）

```powershell
.\.venv\Scripts\pyinstaller.exe --noconfirm --clean --windowed `
  --icon assets/icon.ico `
  --add-data "assets;assets" `
  --collect-data latex2mathml `
  --collect-data mathml2omml `
  --collect-data docx `
  --collect-data pptx `
  --name FormulaPaste `
  main.py
```

产物位于 `dist/FormulaPaste/`。

### 4.2 构建单文件便携版 `FormulaPaste.exe`

```powershell
.\.venv\Scripts\pyinstaller.exe --noconfirm --clean --onefile --windowed `
  --icon assets/icon.ico `
  --add-data "assets;assets" `
  --collect-data latex2mathml `
  --collect-data mathml2omml `
  --collect-data docx `
  --collect-data pptx `
  --distpath dist/portable `
  --name FormulaPaste `
  main.py
```

产物位于 `dist/portable/FormulaPaste.exe`，双击即可运行。

### 4.3 构建 Windows 安装程序 `FormulaPaste-Setup-v1.0.0.exe`

确保已安装 Inno Setup 6，运行：

```powershell
iscc installer.iss
```

安装程序将生成在 `dist/installer/FormulaPaste-Setup-v1.0.0.exe`。
