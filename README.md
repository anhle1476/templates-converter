# Template Converter CLI

A CLI tool to convert Word/PDF/XML templates to Markdown and aggregate them into a single UTF-8 `.md` file. Uses `markitdown` for high-quality Markdown conversion.

## Requirements
- Python >= 3.10
- Windows, macOS, or Linux

## Setup
```
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS/Linux
source .venv/bin/activate
pip install "markitdown[pdf,docx]" click
```

Optional for tests:
```
pip install python-docx pytest
```

Optional for legacy .doc conversion (choose one on Windows):
- Microsoft Word installed: `pip install pywin32`
- LibreOffice installed: no Python package needed, uses `soffice` CLI

## Usage
```
python convert_templates.py --input <folder> [--output <file>] [--sort <name|path|none>] [--assets-dir <dir>] [--verbose] [--doc-support <word|libreoffice|auto|off>] [--include-ext <exts>]
```

### Options
- `--input`: Folder containing templates (required)
- `--output`: Output markdown file. Default: `<folder_name>_combined.md`
- `--sort`: File ordering. Default: `name`
- `--assets-dir`: Directory to save attachments (images). Default: `assets` next to output
- `--verbose`: Verbose logging
- `--doc-support`: Method for legacy `.doc` support. Default: `auto`
  - `word`: Use Microsoft Word COM automation
  - `libreoffice`: Use `soffice --headless`
  - `auto`: Try Word, then LibreOffice
  - `off`: Skip `.doc` files
- `--include-ext`: Comma-separated list of file extensions to include. Default: `.pdf,.doc,.docx` (XML excluded by default)

### Delimiters
Each file is wrapped in:
```
>>>>>>>>>>>> START FILE: [relative_path] >>>>>>>>>>>
...
>>>>>>>>>>>> END FILE: [relative_path] <<<<<<<<<<<<
```

## Supported Formats
- `.docx`: Converted via MarkItDown. Headings, lists, tables, links preserved.
- `.pdf`: Converted via MarkItDown. Structure preserved where possible.
- `.xml`: Converted via MarkItDown as a text-based format.
- `.doc`: Converted to temporary `.docx` via the selected `--doc-support` method, then processed.

## Attachments and Images
- When MarkItDown provides attachments (e.g., images), they are saved under `assets/<relative_source_dir>/`.
- Image links in the Markdown are rewritten to point to saved files.

## Examples
```
python convert_templates.py --input "templates" --output "templates_combined.md"
python convert_templates.py --input "templates" --sort path --verbose
python convert_templates.py --input "templates" --doc-support libreoffice
```

## Notes
- Install `markitdown` with extras: `pip install "markitdown[pdf,docx]"`.
- MarkItDown requires binary streams internally; the CLI uses path-based conversion.
- On Windows, `.doc` support works best with Microsoft Word installed.

## Testing
Run tests:
```
pytest -q
```

## Quick Start on Windows
See `start.bat` for a convenience launcher.
