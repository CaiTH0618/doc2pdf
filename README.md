**English** | [中文](README_zh.md)

# doc2pdf

A Python command-line tool that converts `.doc` / `.docx` files to PDF using Microsoft Word's COM automation interface.

## Features

- Convert single or batch doc/docx files to PDF
- Support for password-protected documents
- Recursive directory scanning with output structure mirroring

## Installation

### Option A: Download the executable (recommended)

Download `doc2pdf.exe` from [GitHub Releases](../../releases). No Python installation required — just run it from the command line.

### Option B: Run from source

| Requirement | Details |
|---|---|
| OS | Windows only |
| Microsoft Word | Must be installed (uses COM automation) |
| Python | 3.x |
| Dependencies | `pip install -r requirements.txt` |

See [BUILDING.md](BUILDING.md) for instructions on building the executable from source.

## Usage

### Convert a single file

```bash
python doc2pdf.py report.docx
python doc2pdf.py report.docx -p mypassword
python doc2pdf.py report.docx -t ./output
```

### Batch convert a directory

```bash
python doc2pdf.py ./docs -r
python doc2pdf.py ./docs -r -p mypassword
python doc2pdf.py ./docs -r -t ./output
```

## Arguments

| Argument | Required | Description |
|---|---|---|
| `file` | Yes | Path to a `.doc`/`.docx` file, or a directory when used with `-r` |
| `-p`, `--password` | No | Password for opening protected files |
| `-t`, `--target` | No | Output directory for PDFs (created automatically if missing) |
| `-r`, `--recursive` | No | Recursively convert all doc/docx files under the given directory |

### `--target` behavior in recursive mode

- If `-t` equals the source directory, it is ignored (PDFs go alongside source files).
- If `-t` is inside the source directory, an error is raised.
- Otherwise, the source directory structure is mirrored under `-t`.

## License

[MIT](LICENSE)
