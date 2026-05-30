**English** | [中文](BUILDING_zh.md)

# Building doc2pdf from Source

This guide walks you through building `doc2pdf.exe` from source, useful for development, customization, or redistribution.

## Prerequisites

| Requirement | Details |
|---|---|
| OS | Windows only |
| Python | 3.x |
| Microsoft Word | Must be installed (required at runtime, not at build time) |

## Steps

### 1. Clone the repository

```bash
git clone https://github.com/<your-username>/doc2pdf.git
cd doc2pdf
```

### 2. Create and activate a virtual environment

```bash
python -m venv .venv
```

Activate:

- **Git Bash:** `source .venv/Scripts/activate`
- **CMD:** `.venv\Scripts\activate.bat`
- **PowerShell:** `.venv\Scripts\Activate.ps1`

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

This installs both runtime (`pywin32`) and build (`pyinstaller`) dependencies.

### 4. Build

```bash
build.bat
```

The output will be at `dist/doc2pdf.exe`.

### 5. Verify

```bash
dist\doc2pdf.exe --help
```

You should see the usage information printed correctly.
