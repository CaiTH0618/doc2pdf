# doc2pdf

doc2pdf提供了一组doc转pdf的python脚本，具体特性包括：

- 可以支持通过用户给定密码来打开受密码保护的doc文件。
- 可以自行搜索给定路径下的所有doc文件，并将它们转换为pdf格式。

## 环境要求

- **操作系统**：仅支持 Windows。
- **Microsoft Word**：必须已安装。doc2pdf 通过 COM 自动化接口（`win32com.client.Dispatch("Word.Application")`）驱动 Word 完成转换，无 Word 则无法运行。
- **Python 依赖**：见 `requirements.txt`，可通过 `pip install -r requirements.txt` 安装。

## 使用方法

执行任何python脚本前，先进入环境

- Windows (Git Bash)： `source .venv/Scripts/activate`
- Windows (CMD)： `.venv\Scripts\activate.bat`
- Windows (PowerShell)： `.venv\Scripts\Activate.ps1`

将单个doc文件转换为pdf格式

- `python doc2pdf.py <doc_file_path>`
- `python doc2pdf.py <doc_file_path> --password <password>`
- `python doc2pdf.py <doc_file_path> --target <target_directory>`

将给定路径下的所有doc文件转换为pdf格式

- `python doc2pdf.py <directory_path> --recursive`
- `python doc2pdf.py <directory_path> --recursive --password <password>`
- `python doc2pdf.py <directory_path> --recursive --target <target_directory>`

## 参数规范

### `file`（位置参数，必填）

- 不带 `-r`：必须是 `.doc` 或 `.docx` 文件路径，否则报错退出。
- 带 `-r`：必须是文件夹路径，否则报错退出。

### `--password` / `-p`（可选）

打开受密码保护的文件时使用的密码。

### `--target` / `-t`（可选）

指定 PDF 输出目录。校验规则如下：

- `-t` 路径存在且为文件（非目录）：报错退出。
- `-t` 路径不存在：自动创建该目录。

**不带 `-r` 时：** 转换后的 PDF 输出到 `-t` 目录下。

**带 `-r` 时，附加规则：**

- `-t` 路径等于 `file` 路径：忽略 `-t`，PDF 输出到源文件同级目录。
- `-t` 路径在 `file` 文件夹内部：不允许，报错退出。请使用 `file` 文件夹本身或其外部路径。
- 其他情况：在 `-t` 下镜像重建 `file` 的目录结构，PDF 输出到对应位置。

### `--recursive` / `-r`（可选）

启用递归模式：遍历 `file` 文件夹及其所有子文件夹，将其中的 `.doc`/`.docx` 文件转换为 PDF。
