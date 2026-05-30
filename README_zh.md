[English](README.md) | **中文**

# doc2pdf

一个基于 Microsoft Word COM 自动化接口的 Python 命令行工具，用于将 `.doc` / `.docx` 文件转换为 PDF。

## 功能特性

- 支持单文件或批量转换 doc/docx 文件为 PDF
- 支持密码保护的文档
- 递归扫描目录，输出目录结构与源目录保持一致

## 安装

### 方式一：下载可执行文件（推荐）

从 [GitHub Releases](../../releases) 下载 `doc2pdf.exe`，无需安装 Python，直接在命令行使用。

### 方式二：从源码运行

| 依赖项 | 说明 |
|---|---|
| 操作系统 | 仅支持 Windows |
| Microsoft Word | 必须已安装（通过 COM 自动化调用） |
| Python | 3.x |
| Python 依赖 | `pip install -r requirements.txt` |

从源码构建可执行文件的方法，请参见 [BUILDING_zh.md](BUILDING_zh.md)。

## 使用方法

### 转换单个文件

```bash
python doc2pdf.py report.docx
python doc2pdf.py report.docx -p mypassword
python doc2pdf.py report.docx -t ./output
```

### 批量转换目录

```bash
python doc2pdf.py ./docs -r
python doc2pdf.py ./docs -r -p mypassword
python doc2pdf.py ./docs -r -t ./output
```

## 参数说明

| 参数 | 是否必填 | 说明 |
|---|---|---|
| `file` | 是 | `.doc`/`.docx` 文件路径；与 `-r` 一起使用时为目录路径 |
| `-p`, `--password` | 否 | 打开受密码保护文件时使用的密码 |
| `-t`, `--target` | 否 | PDF 输出目录（不存在时自动创建） |
| `-r`, `--recursive` | 否 | 递归转换给定目录及其子目录下的所有 doc/docx 文件 |

### 递归模式下 `--target` 的行为

- `-t` 等于源目录时：忽略 `-t`，PDF 输出到源文件同级目录。
- `-t` 在源目录内部时：报错退出。
- 其他情况：在 `-t` 下镜像重建源目录结构，PDF 输出到对应位置。

## 许可证

[MIT](LICENSE)
