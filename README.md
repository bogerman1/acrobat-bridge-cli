# acrobat-bridge-cli

> Convert PDF to Word/Excel/PPTX/HTML via Adobe Acrobat Pro COM — from WSL or Windows CLI.

A Python CLI that bridges the 64-bit Acrobat DC COM `JSObject.SaveAs` limitation (E_NOTIMPL) by generating temporary VBScript files and executing them via `cscript.exe`. Works seamlessly from WSL.

## Why this exists

Adobe Acrobat Pro DC 64-bit exposes a COM interface (`AcroExch.App`, `AcroExch.PDDoc`) that can be automated programmatically. However, the `JSObject.SaveAs()` method — needed to export PDF as Word/Excel/PPTX — returns `E_NOTIMPL` (Not Implemented) when called from Python via `win32com`.

**VBScript's late-binding `CreateObject` works fine.** This tool bridges that gap:

```
Python (CLI) → generate VBS → cscript.exe → Acrobat COM → result.json → Python
```

## Features

- **13 output formats**: DOCX, DOC, XLSX, PPTX, HTML, TXT, RTF, XML, JPEG, PNG, TIFF, PDF/A
- **Single & batch conversion**: one file or entire directories
- **WSL-native**: paths automatically mapped between `/mnt/c/` and `C:\`
- **Environment check**: `acrobat-convert check` validates Acrobat, cscript, Python, Protected Mode
- **Progress bars & JSON output**: friendly CLI via [typer](https://typer.tiangolo.com/) + [rich](https://rich.readthedocs.io/)
- **Resume/skip**: batch mode skips already-converted files by default

## Prerequisites

| Requirement | Why |
|---|---|
| **Adobe Acrobat Pro DC** (64-bit) | The COM interface. *Reader* and *Standard* don't support SaveAs export. |
| **Protected Mode OFF** | In Acrobat: Edit → Preferences → Security (Enhanced) → uncheck "Enable Protected Mode". Required for COM automation. |
| **WSL** or **Windows** | Works from both. On WSL, `cscript.exe` is called through the Windows interop. |
| **Python ≥ 3.10** | On WSL side (or Windows side if running natively). |

No `pywin32` needed — the tool uses VBScript (`cscript.exe`) directly, not Python COM.

## Install

```bash
pip install acrobat-bridge-cli
```

Or from source:

```bash
git clone https://github.com/YOUR_USER/acrobat-bridge-cli.git
cd acrobat-bridge-cli
pip install -e ".[dev]"
```

## Usage

```bash
# Check your environment (Acrobat, cscript, Protected Mode)
acrobat-convert check

# List supported formats
acrobat-convert formats

# Single file
acrobat-convert single /mnt/c/Users/Alvin/report.pdf -o /mnt/c/Users/Alvin/report.docx

# Single file — XLSX
acrobat-convert single /mnt/c/Users/Alvin/data.pdf -o /mnt/c/Users/Alvin/data.xlsx -f xlsx

# Batch convert (skips existing files)
acrobat-convert batch /mnt/c/Users/Alvin/pdfs/ -d /mnt/c/Users/Alvin/docx/

# Batch with recursion + JSON output
acrobat-convert batch /mnt/c/Users/Alvin/pdfs/ -d /mnt/c/Users/Alvin/output/ --recursive --json

# Force re-convert (don't skip existing)
acrobat-convert batch ./pdfs/ -d ./output/ --no-skip
```

## Python API

```python
from acrobat_bridge.core import convert_pdf

result = convert_pdf(
    input_pdf="/mnt/c/Users/Alvin/input.pdf",
    output_path="/mnt/c/Users/Alvin/output.docx",
    fmt="docx",
    timeout=120,
    verbose=True,
)
# result = {
#     'success': True,
#     'output_path': 'C:\\Users\\Alvin\\output.docx',
#     'size': 6197,
#     'duration': 4.2,
#     'format': 'docx',
# }
```

## How it works

1. **VBS generation**: Python builds a VBScript that creates `AcroExch.App` → opens PDF → calls `JSObject.saveAs` → writes result JSON
2. **Execution**: `cscript.exe //Nologo temp.vbs` runs the VBS on Windows
3. **Result parsing**: Python reads the JSON result file and returns a structured dict

All temp files (`.vbs` + `.json`) are cleaned up automatically. On WSL, temp files are placed in `/mnt/c/Users/Alvin/AppData/Local/Temp/` so `cscript.exe` can access them.

## Troubleshooting

| Problem | Solution |
|---|---|
| `E_NOTIMPL` error | This is the exact bug this tool works around. If you see it, something is calling `JSObject` directly instead of through the VBScript bridge. |
| "Failed to open PDF" | Make sure the PDF path is Windows-accessible (on `/mnt/c/` if using WSL). |
| Acrobat window flashes | Normal — COM automation briefly shows the Acrobat window. Cannot be fully silent. |
| Conversion hangs | Set a `--timeout` value. Default is 300s. Complex PDFs may take longer. |
| "Protected Mode is ON" | Disable it: Edit → Preferences → Security (Enhanced) → uncheck "Enable Protected Mode", restart Acrobat. |

## Performance

- ~2-5 seconds per simple PDF (cold start ~8s)
- Serial only (Acrobat is single-instance)
- Batch mode processes files sequentially

## Supported Formats

| Format | Acrobat Converter ID |
|--------|---------------------|
| docx | `com.adobe.acrobat.docx` |
| doc | `com.adobe.acrobat.doc` |
| xlsx | `com.adobe.acrobat.xlsx` |
| pptx | `com.adobe.acrobat.pptx` |
| html | `com.adobe.acrobat.html` |
| txt | `com.adobe.acrobat.plain-text` |
| rtf | `com.adobe.acrobat.rtf` |
| xml | `com.adobe.acrobat.xml-1-00` |
| jpg/jpeg | `com.adobe.acrobat.jpeg` |
| png | `com.adobe.acrobat.png` |
| tiff | `com.adobe.acrobat.tiff` |
| pdfa | `com.adobe.acrobat.pdfa-1b` |

## License

MIT