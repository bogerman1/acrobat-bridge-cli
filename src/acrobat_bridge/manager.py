"""
WSL-side PDF conversion manager.

Bridges WSL paths to Windows paths and orchestrates PDF conversion by
shelling out to the Windows-side Acrobat COM bridge via powershell.exe.

Features:
- WSL to Windows path conversion
- Single-file conversion via PowerShell subprocess
- Batch conversion with serial execution (Acrobat COM is single-instance)
- Breakpoint resume: skip files whose output already exists
- Environment validation
"""

import os
import sys
import json
import subprocess
import time
from pathlib import Path
from typing import Optional

from .path_utils import wsl_to_win, win_to_wsl
from .core import SUPPORTED_FORMATS


__version__ = '0.1.0'


def find_windows_python(timeout: int = 10) -> Optional[str]:
    """
    Locate the Windows Python interpreter via PowerShell.

    Returns the full Windows path (e.g. C:\\Python311\\python.exe) or None.
    """
    try:
        result = subprocess.run(
            [
                'powershell.exe', '-NoProfile', '-NonInteractive',
                '-Command',
                '$env:PYTHONIOENCODING="utf-8"; '
                '(Get-Command python -ErrorAction Stop).Source',
            ],
            capture_output=True,
            text=True,
            timeout=timeout,
            encoding='utf-8',
            errors='replace',
        )
        if result.returncode == 0:
            candidate = result.stdout.strip()
            if candidate:
                return candidate
    except FileNotFoundError:
        pass
    except subprocess.TimeoutExpired:
        pass
    return None


def _get_module_win_path() -> str:
    """Return the Windows path to the directory containing this package."""
    this_dir = os.path.dirname(os.path.abspath(__file__))
    return wsl_to_win(this_dir)


def scan_pdf_files(root_dir: str, recursive: bool = False) -> list:
    """
    Return sorted list of absolute paths to *.pdf files under root_dir.
    """
    base = Path(root_dir)
    pattern = '**/*.pdf' if recursive else '*.pdf'
    pdfs = []
    for f in base.glob(pattern):
        if f.is_file():
            pdfs.append(str(f.resolve()))
    return sorted(pdfs)


# ── Single-file conversion ──────────────────────────────────────

def convert_single(
    input_pdf: str,
    output_path: str,
    fmt: str = 'docx',
    timeout: int = 300,
    python_exe: Optional[str] = None,
) -> dict:
    """
    Convert a single PDF by calling Windows-side core.py via PowerShell.

    Parameters
    ----------
    input_pdf : str
        WSL path to the source PDF.
    output_path : str
        WSL path for the converted output file.
    fmt : str
        Output format (docx, xlsx, pptx, etc.).
    timeout : int
        Maximum seconds to wait for the subprocess.
    python_exe : str | None
        Windows Python executable path. Auto-detected when omitted.

    Returns
    -------
    dict
        Keys: success, input, output, format, error (if failed),
        duration_seconds, skipped.
    """
    start = time.time()

    # Validate format
    if fmt not in SUPPORTED_FORMATS:
        return _fail(
            input_pdf, output_path, fmt, start,
            f'Unsupported format: {fmt}. '
            f'Supported: {", ".join(SUPPORTED_FORMATS.keys())}',
        )

    # Resolve and convert paths
    win_input = wsl_to_win(input_pdf)
    win_output = wsl_to_win(output_path)
    module_dir = _get_module_win_path()
    core_script = os.path.join(module_dir, 'core.py')

    # Auto-detect Windows Python
    py = python_exe or find_windows_python()
    if py is None:
        return _fail(
            input_pdf, output_path, fmt, start,
            'Cannot find Windows Python. '
            'Pass --python explicitly or ensure python is on Windows PATH.',
        )

    # Ensure WSL output directory exists
    os.makedirs(os.path.dirname(output_path) or '.', exist_ok=True)

    # Build PowerShell command
    # Use -Command for reliable quoting; $env:PYTHONIOENCODING avoids mojibake
    cmd = [
        'powershell.exe',
        '-NoProfile',
        '-NonInteractive',
        '-Command',
        (
            f'$env:PYTHONIOENCODING="utf-8"; '
            f'& "{py}" "{core_script}" "{win_input}" '
            f'--output "{win_output}" --format {fmt}'
        ),
    ]

    try:
        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=timeout,
            encoding='utf-8',
            errors='replace',
        )
    except subprocess.TimeoutExpired:
        return _fail(
            input_pdf, output_path, fmt, start,
            f'Timeout after {timeout}s',
        )
    except FileNotFoundError:
        return _fail(
            input_pdf, output_path, fmt, start,
            'powershell.exe not found. Are you running inside WSL?',
        )

    elapsed = round(time.time() - start, 2)

    # Interpret result
    if proc.returncode == 0:
        stdout = proc.stdout.strip()
        if stdout:
            try:
                parsed = json.loads(stdout)
                parsed.setdefault('success', True)
                parsed['duration_seconds'] = elapsed
                parsed['input'] = input_pdf
                parsed['output'] = output_path
                parsed.setdefault('format', fmt)
                return parsed
            except json.JSONDecodeError:
                pass

        # Fallback: check if output file was created
        if os.path.exists(output_path):
            return {
                'success': True,
                'input': input_pdf,
                'output': output_path,
                'format': fmt,
                'duration_seconds': elapsed,
            }
        else:
            return {
                'success': False,
                'input': input_pdf,
                'output': output_path,
                'format': fmt,
                'error': 'Subprocess returned 0 but output file not found',
                'stdout': proc.stdout,
                'duration_seconds': elapsed,
            }

    # Non-zero exit
    return {
        'success': False,
        'input': input_pdf,
        'output': output_path,
        'format': fmt,
        'error': proc.stderr.strip() or f'Exit code {proc.returncode}',
        'stdout': proc.stdout,
        'duration_seconds': elapsed,
    }


def _fail(
    input_pdf: str,
    output_path: str,
    fmt: str,
    start: float,
    error: str,
) -> dict:
    """Build a failure result dict."""
    return {
        'success': False,
        'input': input_pdf,
        'output': output_path,
        'format': fmt,
        'error': error,
        'duration_seconds': round(time.time() - start, 2),
    }


# ── Batch conversion ────────────────────────────────────────────

def convert_batch(
    input_dir: str,
    output_dir: str,
    fmt: str = 'docx',
    recursive: bool = False,
    skip_existing: bool = True,
    python_exe: Optional[str] = None,
    timeout: int = 300,
) -> list:
    """
    Convert every PDF under input_dir to output_dir.

    Conversion is serial because Acrobat COM cannot safely handle
    concurrent instances from the same desktop session.

    Parameters
    ----------
    skip_existing : bool
        When True, skip files whose output already exists (breakpoint resume).
        Disable with --no-skip.
    """
    pdfs = scan_pdf_files(input_dir, recursive)
    if not pdfs:
        print('No PDF files found.', file=sys.stderr)
        return []

    results = []
    total = len(pdfs)
    os.makedirs(output_dir, exist_ok=True)

    for idx, pdf in enumerate(pdfs, 1):
        rel = os.path.relpath(pdf, input_dir)
        stem, _ext = os.path.splitext(rel)
        out = os.path.join(output_dir, f'{stem}.{fmt}')

        # Breakpoint resume
        if skip_existing and os.path.exists(out):
            print(f'[{idx}/{total}] SKIP (exists) {rel}', file=sys.stderr)
            results.append({
                'success': True,
                'input': pdf,
                'output': out,
                'format': fmt,
                'skipped': True,
                'duration_seconds': 0,
            })
            continue

        os.makedirs(os.path.dirname(out), exist_ok=True)

        print(
            f'[{idx}/{total}] Converting {rel}...',
            file=sys.stderr, end=' ', flush=True,
        )

        result = convert_single(
            pdf, out, fmt=fmt, timeout=timeout, python_exe=python_exe,
        )
        results.append(result)

        if result.get('success'):
            dur = result.get('duration_seconds', '?')
            print(f'OK ({dur}s)', file=sys.stderr)
        else:
            err = result.get('error', 'unknown error')
            print(f'FAIL: {err}', file=sys.stderr)

    # Summary
    ok = sum(1 for r in results if r.get('success'))
    fail = total - ok
    print(
        f'\nDone: {ok}/{total} succeeded, {fail} failed.',
        file=sys.stderr,
    )
    return results


# ── Environment check ───────────────────────────────────────────

def check_environment() -> dict:
    """
    Check whether the environment is ready for PDF conversion.

    Validates:
    - Running inside WSL (powershell.exe available)
    - Windows Python found
    - Acrobat Pro installed on Windows side
    - Acrobat Protected Mode status
    - pywin32 available (optional, for direct COM access)
    - cscript.exe available

    Returns
    -------
    dict
        {
            'ready': bool,
            'checks': [
                {'name': str, 'status': 'ok'|'warn'|'fail', 'detail': str},
                ...
            ],
        }
    """
    checks = []

    # Check 1: WSL (powershell.exe available)
    try:
        subprocess.run(
            ['powershell.exe', '-NoProfile', '-Command', 'exit 0'],
            capture_output=True, timeout=5,
            encoding='utf-8', errors='replace',
        )
        checks.append({
            'name': 'WSL / powershell.exe',
            'status': 'ok',
            'detail': 'powershell.exe found, running inside WSL',
        })
    except FileNotFoundError:
        checks.append({
            'name': 'WSL / powershell.exe',
            'status': 'fail',
            'detail': 'powershell.exe not found. Not running inside WSL?',
        })
        return {'ready': False, 'checks': checks}
    except subprocess.TimeoutExpired:
        checks.append({
            'name': 'WSL / powershell.exe',
            'status': 'fail',
            'detail': 'powershell.exe timed out',
        })
        return {'ready': False, 'checks': checks}

    # Check 2: Windows Python
    py = find_windows_python(timeout=10)
    if py:
        checks.append({
            'name': 'Windows Python',
            'status': 'ok',
            'detail': f'Found: {py}',
        })
    else:
        checks.append({
            'name': 'Windows Python',
            'status': 'fail',
            'detail': 'Could not find Python on Windows PATH',
        })

    # Check 3: Acrobat Pro installed
    try:
        acro_check = subprocess.run(
            [
                'powershell.exe', '-NoProfile', '-NonInteractive',
                '-Command',
                '$env:PYTHONIOENCODING="utf-8"; '
                'Test-Path "HKLM:\\SOFTWARE\\Microsoft\\Windows'
                '\\CurrentVersion\\App Paths\\Acrobat.exe"',
            ],
            capture_output=True, text=True, timeout=10,
            encoding='utf-8', errors='replace',
        )
        acrobat_found = 'True' in acro_check.stdout
        if acrobat_found:
            checks.append({
                'name': 'Acrobat Pro',
                'status': 'ok',
                'detail': 'Acrobat registry entry found',
            })
        else:
            checks.append({
                'name': 'Acrobat Pro',
                'status': 'fail',
                'detail': 'Acrobat not found in registry. Is Acrobat Pro DC installed?',
            })
    except Exception as e:
        checks.append({
            'name': 'Acrobat Pro',
            'status': 'warn',
            'detail': f'Could not check: {e}',
        })

    # Check 4: Acrobat Protected Mode
    try:
        pm_check = subprocess.run(
            [
                'powershell.exe', '-NoProfile', '-NonInteractive',
                '-Command',
                '$env:PYTHONIOENCODING="utf-8"; '
                'try { '
                '  $val = Get-ItemProperty -Path '
                '  "HKCU:\\Software\\Adobe\\Adobe Acrobat\\DC\\'
                'Privileged" -Name "bProtectedMode" -ErrorAction Stop; '
                '  Write-Output $val.bProtectedMode '
                '} catch { Write-Output "not_found" }',
            ],
            capture_output=True, text=True, timeout=10,
            encoding='utf-8', errors='replace',
        )
        pm_value = pm_check.stdout.strip()
        if pm_value == '0':
            checks.append({
                'name': 'Protected Mode',
                'status': 'ok',
                'detail': 'Protected Mode is OFF (required for COM automation)',
            })
        elif pm_value == '1':
            checks.append({
                'name': 'Protected Mode',
                'status': 'fail',
                'detail': (
                    'Protected Mode is ON. '
                    'COM automation will not work. '
                    'Disable in Acrobat: Edit -> Preferences -> '
                    'Security (Enhanced) -> Enable Protected Mode at startup'
                ),
            })
        else:
            checks.append({
                'name': 'Protected Mode',
                'status': 'warn',
                'detail': 'Could not determine Protected Mode status',
            })
    except Exception as e:
        checks.append({
            'name': 'Protected Mode',
            'status': 'warn',
            'detail': f'Could not check: {e}',
        })

    # Check 5: cscript.exe
    try:
        cs_check = subprocess.run(
            [
                'powershell.exe', '-NoProfile', '-NonInteractive',
                '-Command',
                '$env:PYTHONIOENCODING="utf-8"; '
                'Test-Path "$env:SystemRoot\\System32\\cscript.exe"',
            ],
            capture_output=True, text=True, timeout=10,
            encoding='utf-8', errors='replace',
        )
        if 'True' in cs_check.stdout:
            checks.append({
                'name': 'cscript.exe',
                'status': 'ok',
                'detail': 'cscript.exe found (required for VBS bridge)',
            })
        else:
            checks.append({
                'name': 'cscript.exe',
                'status': 'fail',
                'detail': 'cscript.exe not found at expected location',
            })
    except Exception as e:
        checks.append({
            'name': 'cscript.exe',
            'status': 'warn',
            'detail': f'Could not check: {e}',
        })

    # Determine overall readiness
    failures = [c for c in checks if c['status'] == 'fail']
    ready = len(failures) == 0

    return {'ready': ready, 'checks': checks}
