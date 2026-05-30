[English](BUILDING.md) | **中文**

# 从源码构建 doc2pdf

本指南介绍如何从源码构建 `doc2pdf.exe`，适用于二次开发、自定义或再分发。

## 前置条件

| 依赖项 | 说明 |
|---|---|
| 操作系统 | 仅支持 Windows |
| Python | 3.x |
| Microsoft Word | 必须已安装（运行时必需，构建时不需要） |

## 步骤

### 1. 克隆仓库

```bash
git clone https://github.com/<your-username>/doc2pdf.git
cd doc2pdf
```

### 2. 创建并激活虚拟环境

```bash
python -m venv .venv
```

激活方式：

- **Git Bash：** `source .venv/Scripts/activate`
- **CMD：** `.venv\Scripts\activate.bat`
- **PowerShell：** `.venv\Scripts\Activate.ps1`

### 3. 安装依赖

```bash
pip install -r requirements.txt
```

这将同时安装运行时依赖（`pywin32`）和构建依赖（`pyinstaller`）。

### 4. 构建

```bash
build.bat
```

输出文件位于 `dist/doc2pdf.exe`。

### 5. 验证

```bash
dist\doc2pdf.exe --help
```

应能看到正常的帮助信息输出。
