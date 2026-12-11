# doc-to-docx

Copies a folder tree and converts every `.doc` file to `.docx` using Microsoft Word.
All other files (`.docx`, `.xls`, `.xlsx`, `.pdf`, ...) are copied unchanged, and the folder structure is kept.

- The source folder is never modified.
- Output goes to `<source> DOCX Transformed` next to the source (or `--out`).
- Several hidden Word instances run in parallel (`--workers`, default up to 4).
- `conversion_log.csv` in the output folder lists every file: converted / copied / skipped / FAILED, with the error.
- Re-running skips files already done, so a stopped or partly failed run can be resumed.
- Password-protected files are logged as FAILED instead of stopping on a prompt.

## Requirements

- Windows with Microsoft Word installed
- Python 3.8+
- `pip install -r requirements.txt` (installs pywin32)

## Usage

```
python doc_to_docx.py                                   # asks for the folder
python doc_to_docx.py "D:\path\to\folder"
python doc_to_docx.py "D:\path\to\folder" --out "D:\path\to\output" --workers 6
python doc_to_docx.py "D:\path\to\folder" --force       # redo everything
```

## Notes

- Conversion is Word's own "Save As .docx" in compatibility mode, so layout is kept.
- Macros are dropped (`.docx` cannot hold them).
