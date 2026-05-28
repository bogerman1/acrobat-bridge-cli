"""
acrobat-bridge-cli — PDF conversion via Acrobat Pro COM (VBScript bridge).

Convert PDF to Word/Excel/PPTX/HTML/TXT/RTF/XML and image formats using
Acrobat Pro DC on Windows, orchestrated from WSL via PowerShell.
"""

from .core import SUPPORTED_FORMATS, convert_pdf as _core_convert_pdf
from .manager import (
    convert_single,
    convert_batch,
    check_environment,
    find_windows_python,
)

__version__ = '0.1.0'
__all__ = [
    'convert_pdf',
    'batch_convert',
    'check_environment',
    'SUPPORTED_FORMATS',
    '__version__',
]


def convert_pdf(
    input_pdf: str,
    output_path: str,
    fmt: str = 'docx',
    timeout: int = 300,
) -> dict:
    """
    Convert a single PDF via Acrobat COM (WSL-side entry point).

    This is the WSL-side wrapper around manager.convert_single.
    For direct Windows-side usage, use core.convert_pdf instead.
    """
    return convert_single(
        input_pdf=input_pdf,
        output_path=output_path,
        fmt=fmt,
        timeout=timeout,
    )


def batch_convert(
    input_dir: str,
    output_dir: str,
    fmt: str = 'docx',
    recursive: bool = False,
    skip_existing: bool = True,
    timeout: int = 300,
) -> list:
    """
    Batch convert PDFs in a directory via Acrobat COM (WSL-side entry point).
    """
    return convert_batch(
        input_dir=input_dir,
        output_dir=output_dir,
        fmt=fmt,
        recursive=recursive,
        skip_existing=skip_existing,
        timeout=timeout,
    )
