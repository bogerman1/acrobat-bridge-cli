"""
WSL <-> Windows path conversion utilities.

Handles path translation between WSL (/mnt/c/Users/...) and native Windows
(C:\\Users\\...) formats, plus Device Independent paths (/c/Users/...) used
by Acrobat's JSObject.saveAs.

All functions handle trailing slashes correctly.
"""

import os


def wsl_to_win(wsl_path: str) -> str:
    """
    Convert WSL path to native Windows absolute path.

    /mnt/c/Users/Alvin/file.pdf  ->  C:\\Users\\Alvin\\file.pdf
    /mnt/d/data/report.pdf      ->  D:\\data\\report.pdf
    /c/Users/Alvin/file.pdf     ->  C:\\Users\\Alvin\\file.pdf (fallback)

    Handles trailing slashes by stripping them before conversion.
    """
    # Strip trailing slashes for clean processing
    had_trailing = wsl_path.rstrip('/') != wsl_path
    clean = wsl_path.rstrip('/')

    # If already a Windows path, return as-is (normalize separators)
    # UNCPATH: \\server\share
    if clean.startswith('\\\\') or (len(clean) >= 2 and clean[1] == ':'):
        normalized = clean.replace('/', '\\')
        return normalized + ('\\' if had_trailing else '')

    # Normalize separators for consistent parsing
    norm = os.path.normpath(clean).replace('\\', '/')

    drive: str = 'C'
    rest: str = norm

    # /mnt/c/Users/... format (standard WSL mount)
    if norm.startswith('/mnt/'):
        parts = norm.split('/')
        # parts = ['', 'mnt', 'c', 'Users', ...]
        if len(parts) >= 3 and parts[1] == 'mnt':
            drive = parts[2].upper()
            rest = '/'.join(parts[3:])

    # /c/Users/... format (alternative short form, used by some WSL configs)
    elif len(norm) >= 3 and norm[0] == '/' and norm[2] == '/':
        drive = norm[1].upper()
        rest = norm[3:]

    # Build Windows path
    win_rest = rest.replace('/', '\\')
    win_path = f'{drive}:\\{win_rest}'

    # Restore trailing slash if present
    if had_trailing and not win_path.endswith('\\'):
        win_path += '\\'

    return win_path


def win_to_wsl(win_path: str) -> str:
    """
    Convert native Windows absolute path to WSL path.

    C:\\Users\\Alvin\\file.pdf  ->  /mnt/c/Users/Alvin/file.pdf
    D:\\data\\report.pdf       ->  /mnt/d/data/report.pdf

    Handles trailing slashes by stripping them before conversion.
    """
    had_trailing = win_path.rstrip('\\').rstrip('/') != win_path
    clean = win_path.rstrip('\\').rstrip('/')

    if len(clean) >= 2 and clean[1] == ':':
        drive = clean[0].lower()
        # Strip "C:" prefix, then strip both \ and / from the start,
        # then normalize remaining backslashes to forward slashes
        rest = clean[2:].lstrip('\\').lstrip('/').replace('\\', '/')
        result = f'/mnt/{drive}/{rest}'
        if had_trailing:
            result += '/'
        return result

    # Not a recognizable Windows path, return as-is
    return win_path


def to_device_path(win_path: str) -> str:
    """
    Convert Windows path to Device Independent format.

    C:\\Users\\Alvin\\output.docx  ->  /c/Users/Alvin/output.docx

    This format is required by Acrobat's JSObject.saveAs first argument
    when called from VBScript.  Handles trailing slashes.
    """
    had_trailing = win_path.rstrip('\\').rstrip('/') != win_path
    clean = win_path.rstrip('\\').rstrip('/')

    if len(clean) >= 2 and clean[1] == ':':
        drive = clean[0].lower()
        rest = clean[2:].lstrip('\\').lstrip('/').replace('\\', '/')
        result = f'/{drive}/{rest}'
        if had_trailing:
            result += '/'
        return result

    # Fallback: just normalize slashes
    result = clean.replace('\\', '/')
    if had_trailing:
        result += '/'
    return result
