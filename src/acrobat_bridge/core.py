"""
Core PDF conversion via Acrobat COM VBScript bridge.

Works around the 64-bit Acrobat DC JSObject E_NOTIMPL bug by generating
temporary VBScript files and executing them via cscript.exe.

Runs on Windows with Acrobat Pro DC installed.
"""

import os
import sys
import json
import shutil
import hashlib
import tempfile
import subprocess
import time
from typing import Dict, List, Optional

from .vbs_templates import generate_vbs

# ── Supported export formats ────────────────────────────────────
SUPPORTED_FORMATS: Dict[str, str] = {
    'docx': 'com.adobe.acrobat.docx',
    'doc': 'com.adobe.acrobat.doc',
    'xlsx': 'com.adobe.acrobat.xlsx',
    'pptx': 'com.adobe.acrobat.pptx',
    'html': 'com.adobe.acrobat.html',
    'txt': 'com.adobe.acrobat.plain-text',
    'rtf': 'com.adobe.acrobat.rtf',
    'xml': 'com.adobe.acrobat.xml-1-00',
    'jpg': 'com.adobe.acrobat.jpeg',
    'jpeg': 'com.adobe.acrobat.jpeg',
    'png': 'com.adobe.acrobat.png',
    'tiff': 'com.adobe.acrobat.tiff',
    'pdfa': 'com.adobe.acrobat.pdfa-1b',
}


def _to_windows_path(path: str) -> str:
    """
    Convert a Unix-style path to native Windows format.

    /c/Users/Alvin/test.pdf  ->  C:\\Users\\Alvin\\test.pdf
    /mnt/c/Users/Alvin/...   ->  C:\\Users\\Alvin\\...

    If the path is already Windows-style, return as-is.
    """
    # Already a Windows path
    if path.startswith('\\\\') or (len(path) >= 2 and path[1] == ':'):
        return path

    # Normalize and split
    norm = os.path.normpath(path).replace('\\', '/')

    if norm.startswith('/mnt/'):
        drive = norm[5:6].upper()
        rest = norm[6:]
    elif len(norm) >= 2 and norm[0] == '/' and norm[2] == '/':
        drive = norm[1:2].upper()
        rest = norm[2:]
    else:
        drive = 'C'
        rest = norm

    return f'{drive}:{rest}'.replace('/', '\\')


def _find_cscript() -> str:
    """Locate cscript.exe on the system."""
    paths = [
        os.path.join(
            os.environ.get('SystemRoot', 'C:\\Windows'),
            'System32',
            'cscript.exe',
        ),
        'cscript.exe',
        'cscript',
    ]
    for p in paths:
        if shutil.which(p) or os.path.isfile(p):
            return p
    return 'cscript.exe'


def _format_size(size: Optional[int]) -> str:
    """Format a byte count for human display."""
    if size is None:
        return '?'
    for unit in ('B', 'KB', 'MB', 'GB'):
        if size < 1024:
            return f'{size:.0f} {unit}'
        size /= 1024
    return f'{size:.1f} GB'


def convert_pdf(
    input_pdf: str,
    output_path: str,
    fmt: str = 'docx',
    timeout: int = 120,
    verbose: bool = False,
) -> Dict:
    """
    Convert a PDF to another format using Acrobat VBScript bridge.

    Parameters
    ----------
    input_pdf : str
        Path to the source PDF (Unix or Windows format).
    output_path : str
        Path for the converted output file.
    fmt : str
        Output format: docx, xlsx, pptx, html, txt, rtf, jpg, png, tiff, pdfa.
    timeout : int
        Maximum seconds to wait for cscript.exe.
    verbose : bool
        Print debug information to stdout.

    Returns
    -------
    dict
        {
            'success': bool,
            'error': str | None,
            'output_path': str | None,
            'size': int | None,
            'duration': float,
            'format': str,
        }
    """
    conv_id = SUPPORTED_FORMATS.get(fmt)
    if not conv_id:
        return {
            'success': False,
            'error': f'Unsupported format: {fmt}. '
                     f'Supported: {", ".join(SUPPORTED_FORMATS.keys())}',
            'output_path': None,
            'size': None,
            'duration': 0,
            'format': fmt,
        }

    start_time = time.time()

    # Normalize input path and verify existence
    input_pdf = os.path.abspath(os.path.expanduser(input_pdf))
    if not os.path.isfile(input_pdf):
        return {
            'success': False,
            'error': f'Input file not found: {input_pdf}',
            'output_path': None,
            'size': None,
            'duration': time.time() - start_time,
            'format': fmt,
        }

    output_path = os.path.abspath(os.path.expanduser(output_path))
    # Ensure output directory exists
    os.makedirs(os.path.dirname(output_path) or '.', exist_ok=True)

    # Unique ID to avoid VBS/result file collisions
    uid = hashlib.md5(
        (input_pdf + output_path + fmt + str(time.time())).encode()
    ).hexdigest()[:8]

    # In WSL, temp files must be on a Windows-accessible path (/mnt/c/)
    # because cscript.exe is a Windows binary and can't read /tmp/
    import platform
    if 'microsoft' in platform.uname().release.lower():
        # WSL detected — use Windows temp via /mnt/c
        _win_tmp = '/mnt/c/Users/Alvin/AppData/Local/Temp'
        os.makedirs(_win_tmp, exist_ok=True)
        tmpdir = _win_tmp
    else:
        tmpdir = tempfile.gettempdir()

    vbs_path = os.path.join(tmpdir, f'_acrobat_convert_{uid}.vbs')
    result_path = os.path.join(tmpdir, f'_acrobat_result_{uid}.json')

    # Clean up stale temp files
    for f in [vbs_path, result_path]:
        if os.path.isfile(f):
            try:
                os.remove(f)
            except OSError:
                pass

    try:
        # 1. Generate VBS script
        win_input = _to_windows_path(input_pdf)
        win_output = _to_windows_path(output_path)
        win_result = _to_windows_path(result_path)
        vbs_content = generate_vbs(win_input, win_output, conv_id, win_result)

        with open(vbs_path, 'w', encoding='ascii') as f:
            f.write(vbs_content)

        if verbose:
            print(f'[DEBUG] VBS script: {vbs_path}')
            print(f'[DEBUG] Result file: {result_path}')

        # 2. Execute cscript
        cscript = _find_cscript()
        win_vbs_path = _to_windows_path(vbs_path)
        cmd = [cscript, '//Nologo', win_vbs_path]

        if verbose:
            import shlex
            print(f'[DEBUG] Running: {shlex.join(cmd)}')

        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding='utf-8',
            errors='replace',
            timeout=timeout,
        )

        duration = time.time() - start_time

        if verbose:
            if proc.stdout.strip():
                print(f'[DEBUG] cscript stdout: {proc.stdout.strip()}')
            if proc.stderr.strip():
                print(f'[DEBUG] cscript stderr: {proc.stderr.strip()}')
            print(f'[DEBUG] cscript exit code: {proc.returncode}')
            print(f'[DEBUG] Duration: {duration:.2f}s')

        # 3. Read result file
        if not os.path.isfile(result_path):
            return {
                'success': False,
                'error': (
                    f'VBS did not produce result file '
                    f'(cscript exit={proc.returncode})'
                ),
                'output_path': None,
                'size': None,
                'duration': duration,
                'format': fmt,
            }

        with open(result_path, 'r', encoding='ascii') as f:
            result_data = json.loads(f.read())

        status = result_data.get('status', 'error')
        message = result_data.get('message', '')
        size = result_data.get('size', None)

        if status == 'ok':
            if os.path.isfile(output_path):
                return {
                    'success': True,
                    'error': None,
                    'output_path': output_path,
                    'size': os.path.getsize(output_path),
                    'duration': duration,
                    'format': fmt,
                }
            else:
                return {
                    'success': False,
                    'error': 'VBS reported success but output file not found',
                    'output_path': None,
                    'size': None,
                    'duration': duration,
                    'format': fmt,
                }
        else:
            return {
                'success': False,
                'error': message or (
                    f'Unknown error (cscript exit={proc.returncode})'
                ),
                'output_path': None,
                'size': None,
                'duration': duration,
                'format': fmt,
            }

    except subprocess.TimeoutExpired:
        duration = time.time() - start_time
        return {
            'success': False,
            'error': f'Conversion timed out (>{timeout}s)',
            'output_path': None,
            'size': None,
            'duration': duration,
            'format': fmt,
        }
    except FileNotFoundError:
        duration = time.time() - start_time
        return {
            'success': False,
            'error': 'cscript.exe not found. Are you on Windows?',
            'output_path': None,
            'size': None,
            'duration': duration,
            'format': fmt,
        }
    except Exception as e:
        duration = time.time() - start_time
        return {
            'success': False,
            'error': str(e),
            'output_path': None,
            'size': None,
            'duration': duration,
            'format': fmt,
        }
    finally:
        # Clean up temp files
        for f in [vbs_path, result_path]:
            if os.path.isfile(f):
                try:
                    os.remove(f)
                except OSError:
                    pass


def batch_convert(
    input_dir: str,
    output_dir: str,
    fmt: str = 'docx',
    recursive: bool = False,
    timeout: int = 120,
    verbose: bool = False,
) -> List[Dict]:
    """
    Batch convert all PDFs in a directory.

    Conversion is serial because Acrobat COM is single-instance.

    Parameters
    ----------
    input_dir : str
        Directory containing PDF files.
    output_dir : str
        Directory for converted output files.
    fmt : str
        Output format.
    recursive : bool
        Whether to scan subdirectories recursively.
    timeout : int
        Timeout per file in seconds.
    verbose : bool
        Print progress to stdout.

    Returns
    -------
    list[dict]
        One result dict per file, each in convert_pdf format plus
        'index' and 'input' keys.
    """
    input_dir = os.path.abspath(os.path.expanduser(input_dir))
    output_dir = os.path.abspath(os.path.expanduser(output_dir))
    os.makedirs(output_dir, exist_ok=True)

    # Collect PDF files
    pdf_files: List[str] = []
    try:
        if recursive:
            for root, _dirs, files in os.walk(input_dir):
                for f in files:
                    if f.lower().endswith('.pdf'):
                        pdf_files.append(os.path.join(root, f))
        else:
            for f in os.listdir(input_dir):
                fp = os.path.join(input_dir, f)
                if os.path.isfile(fp) and f.lower().endswith('.pdf'):
                    pdf_files.append(fp)
    except (FileNotFoundError, NotADirectoryError, OSError):
        return []

    if not pdf_files:
        return []

    # Determine output extension
    ext_map = {
        'docx': '.docx', 'doc': '.doc', 'xlsx': '.xlsx', 'pptx': '.pptx',
        'html': '.html', 'txt': '.txt', 'rtf': '.rtf', 'xml': '.xml',
        'jpg': '.jpg', 'jpeg': '.jpg', 'png': '.png', 'tiff': '.tiff',
        'pdfa': '.pdf',
    }
    ext = ext_map.get(fmt, f'.{fmt}')

    results: List[Dict] = []
    total = len(pdf_files)

    for i, pdf_path in enumerate(pdf_files, 1):
        base_name = os.path.splitext(os.path.basename(pdf_path))[0]

        # Preserve subdirectory structure when recursive
        if recursive:
            rel_dir = os.path.relpath(os.path.dirname(pdf_path), input_dir)
            out_subdir = os.path.join(output_dir, rel_dir)
            os.makedirs(out_subdir, exist_ok=True)
            out_path = os.path.join(out_subdir, base_name + ext)
        else:
            out_path = os.path.join(output_dir, base_name + ext)

        if verbose:
            print(
                f'[{i}/{total}] Converting: '
                f'{os.path.basename(pdf_path)} -> '
                f'{os.path.basename(out_path)}',
                flush=True,
            )

        result = convert_pdf(
            pdf_path, out_path, fmt=fmt, timeout=timeout, verbose=verbose,
        )
        result['index'] = i
        result['input'] = pdf_path
        results.append(result)

        if verbose:
            status = 'OK' if result['success'] else 'FAIL'
            error_msg = f' - {result["error"]}' if result['error'] else ''
            size_msg = (
                f' ({_format_size(result["size"])})'
                if result.get('size') else ''
            )
            dur_msg = f' [{result["duration"]:.1f}s]'
            print(f'  {status}{size_msg}{dur_msg}{error_msg}', flush=True)

    # Summary
    ok_count = sum(1 for r in results if r['success'])
    fail_count = total - ok_count
    if verbose and total > 1:
        print(
            f'\nDone: {total} files, {ok_count} succeeded, '
            f'{fail_count} failed',
        )

    return results


# ── Standalone Windows execution (called by manager.py via PowerShell) ──

if __name__ == '__main__':
    import argparse

    parser = argparse.ArgumentParser(
        description='Acrobat COM PDF Converter (VBScript bridge)',
    )
    parser.add_argument('input', help='Input PDF file path')
    parser.add_argument('--output', '-o', required=True,
                        help='Output file path')
    parser.add_argument('--format', '-f', dest='fmt', default='docx',
                        help='Output format (default: docx)')
    parser.add_argument('--timeout', '-t', type=int, default=120,
                        help='Timeout per file in seconds (default: 120)')
    parser.add_argument('--verbose', '-v', action='store_true',
                        help='Verbose output')

    args = parser.parse_args()

    result = convert_pdf(
        input_pdf=args.input,
        output_path=args.output,
        fmt=args.fmt,
        timeout=args.timeout,
        verbose=args.verbose,
    )

    # Output as JSON for consumption by manager.py
    json.dump(result, sys.stdout, indent=2, ensure_ascii=False)
    sys.stdout.write('\n')

    sys.exit(0 if result.get('success') else 1)
