import argparse
import os
import sys

import win32com.client


def _do_convert(word, file_path, pdf_path, password=None):
    """Convert a single doc/docx file to PDF using an existing Word instance.

    Returns:
        (True, pdf_path) on success, (False, error_message) on failure.
    """
    doc = None
    try:
        open_kwargs = {"FileName": file_path, "ReadOnly": True}
        if password:
            open_kwargs["PasswordDocument"] = password

        doc = word.Documents.Open(**open_kwargs)
        doc.SaveAs(pdf_path, FileFormat=17)  # 17 = wdFormatPDF
        return (True, pdf_path)

    except Exception as e:
        return (False, str(e))
    finally:
        if doc:
            doc.Close(False)


def convert_to_pdf(file_path, password=None, target_dir=None):
    file_path = os.path.abspath(file_path)
    if not os.path.isfile(file_path):
        print(f"Error: File does not exist: {file_path}", file=sys.stderr)
        sys.exit(1)

    if target_dir:
        target_dir = os.path.abspath(target_dir)
        if os.path.isfile(target_dir):
            print(f"Error: --target path exists and is a file, not a directory: {target_dir}",
                  file=sys.stderr)
            sys.exit(1)
        if not os.path.isdir(target_dir):
            os.makedirs(target_dir)
            print(f"Created target directory: {target_dir}")
        pdf_name = os.path.splitext(os.path.basename(file_path))[0] + ".pdf"
        pdf_path = os.path.join(target_dir, pdf_name)
    else:
        pdf_path = os.path.splitext(file_path)[0] + ".pdf"

    word = None
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False
        success, info = _do_convert(word, file_path, pdf_path, password)
        if success:
            print(f"Conversion successful: {info}")
        else:
            print(f"Conversion failed: {file_path} - {info}", file=sys.stderr)
            sys.exit(1)

    except Exception as e:
        print(f"Conversion failed: {e}", file=sys.stderr)
        sys.exit(1)
    finally:
        if word:
            try:
                word.Quit()
            except Exception:
                pass


def convert_recursive(dir_path, password=None, target_dir=None):
    dir_path = os.path.abspath(dir_path)
    if not os.path.isdir(dir_path):
        print(f"Error: Not a directory: {dir_path}", file=sys.stderr)
        sys.exit(1)

    if target_dir:
        target_dir = os.path.abspath(target_dir)

    doc_files = []
    subdirs = []
    for root, dirs, files in os.walk(dir_path):
        for d in dirs:
            subdirs.append(os.path.join(root, d))
        for name in files:
            if name.lower().endswith((".doc", ".docx")):
                doc_files.append(os.path.join(root, name))

    if not doc_files:
        print(f"No doc/docx files found under: {dir_path}")
        return

    print(f"Found {len(doc_files)} doc/docx file(s) to convert.")

    # Mirror directory structure into target_dir (create dirs only, skip files)
    if target_dir:
        os.makedirs(target_dir, exist_ok=True)
        for sub in subdirs:
            rel = os.path.relpath(sub, dir_path)
            dest = os.path.join(target_dir, rel)
            os.makedirs(dest, exist_ok=True)

    word = None
    try:
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False

        success_count = 0
        fail_count = 0
        for file_path in doc_files:
            if target_dir:
                rel = os.path.relpath(os.path.splitext(file_path)[0], dir_path)
                pdf_path = os.path.join(target_dir, rel + ".pdf")
            else:
                pdf_path = os.path.splitext(file_path)[0] + ".pdf"
            success, info = _do_convert(word, file_path, pdf_path, password)
            if success:
                print(f"  OK  {info}")
                success_count += 1
            else:
                print(f"  FAIL  {file_path} - {info}", file=sys.stderr)
                fail_count += 1

        print(f"Done: {success_count} succeeded, {fail_count} failed"
              f" (total {len(doc_files)}).")
        if fail_count > 0:
            sys.exit(1)

    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)
    finally:
        if word:
            try:
                word.Quit()
            except Exception:
                pass


def main():
    parser = argparse.ArgumentParser(
        description="Convert doc/docx files to PDF.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""Parameter rules:
  file
    Without -r: must be a .doc or .docx file path, otherwise exits with error.
    With -r: must be a directory path, otherwise exits with error.

  -p, --password
    Password for opening protected files.

  -t, --target
    Directory for output PDFs. Created automatically if it does not exist.
    Exits with error if the path exists and is a file (not a directory).

    Without -r: converted PDFs are placed in this directory.
    With -r, additional rules apply:
      - If target equals the source directory: --target is ignored.
      - Target must NOT be a subdirectory inside the source tree
        (use the source itself or an external path).
      - Otherwise: the source directory structure is mirrored under target,
        and PDFs are placed at the corresponding locations.

  -r, --recursive
    Recursively walk the source directory and all subdirectories, converting
    every .doc/.docx file found. Without --target, PDFs are saved alongside
    their source files.

Examples:
  python doc2pdf.py report.docx
  python doc2pdf.py report.docx -p mypassword
  python doc2pdf.py report.docx -t ./output
  python doc2pdf.py ./docs -r
  python doc2pdf.py ./docs -r -t ./output
""")
    parser.add_argument(
        "file",
        help="Path to a .doc/.docx file, or a directory when used with -r")
    parser.add_argument(
        "--password", "-p", default=None,
        help="Password for opening protected files")
    parser.add_argument(
        "--target", "-t", default=None,
        help="Target directory for output PDFs (see parameter rules below)")
    parser.add_argument(
        "--recursive", "-r", action="store_true",
        help="Recursively convert all .doc/.docx files under the given directory")
    args = parser.parse_args()

    if args.recursive:
        if not os.path.isdir(args.file):
            print(f"Error: With --recursive, 'file' must be a directory, not: {args.file}",
                  file=sys.stderr)
            sys.exit(1)
        if args.target:
            if os.path.isfile(args.target):
                print(f"Error: --target path exists and is a file, not a directory: {args.target}",
                      file=sys.stderr)
                sys.exit(1)
            file_abs = os.path.abspath(args.file)
            target_abs = os.path.abspath(args.target)
            if target_abs == file_abs:
                # -t points to file itself, ignore -t
                args.target = None
            else:
                # Disallow -t inside the source tree: if os.walk were to
                # traverse a pre-existing target directory it would pick up
                # stray files and create nested mirror directories.
                try:
                    rel = os.path.relpath(target_abs, file_abs)
                except ValueError:
                    pass  # different drives, outside
                else:
                    if not rel.startswith(".."):
                        print(
                            f"Error: --target must not be inside the source"
                            f" directory.\n  source : {file_abs}\n  target :"
                            f" {target_abs}",
                            file=sys.stderr,
                        )
                        sys.exit(1)
        convert_recursive(args.file, args.password, args.target)
    else:
        if not os.path.isfile(args.file) or not args.file.lower().endswith((".doc", ".docx")):
            print(f"Error: 'file' must be a .doc or .docx file, not: {args.file}",
                  file=sys.stderr)
            sys.exit(1)
        convert_to_pdf(args.file, args.password, args.target)


if __name__ == "__main__":
    main()
