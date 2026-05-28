"""
Tests for core.py: VBScript generation, SUPPORTED_FORMATS,
conversion logic, and format helpers.

Uses mocks to avoid requiring actual Acrobat/Windows at test time.
"""

import os
import json
import tempfile
from unittest import mock

import pytest

from acrobat_bridge.core import (
    SUPPORTED_FORMATS,
    convert_pdf,
    batch_convert,
    _format_size,
    _to_windows_path,
    _find_cscript,
)
from acrobat_bridge.vbs_templates import generate_vbs, _escape_vbs_path


class TestSupportedFormats:
    """SUPPORTED_FORMATS validation."""

    def test_all_common_formats(self):
        expected = {'docx', 'doc', 'xlsx', 'pptx', 'html', 'txt',
                    'rtf', 'xml', 'jpg', 'jpeg', 'png', 'tiff', 'pdfa'}
        assert set(SUPPORTED_FORMATS.keys()) == expected

    def test_ids_start_with_com_adobe(self):
        for name, conv_id in SUPPORTED_FORMATS.items():
            assert conv_id.startswith('com.adobe.acrobat.'), \
                f'{name}: {conv_id}'


class TestEscapeVbsPath:
    """VBS path escaping."""

    def test_backslash_doubled(self):
        assert _escape_vbs_path('C:\\Users\\Alvin') == \
            'C:\\\\Users\\\\Alvin'

    def test_no_backslashes(self):
        assert _escape_vbs_path('/c/Users/Alvin') == '/c/Users/Alvin'

    def test_already_escaped_doubled_again(self):
        assert _escape_vbs_path('C:\\\\Users') == 'C:\\\\\\\\Users'


class TestGenerateVbs:
    """VBScript template generation."""

    def test_contains_expected_elements(self):
        vbs = generate_vbs(
            'C:\\input.pdf', 'C:\\output.docx',
            'com.adobe.acrobat.docx', 'C:\\result.json',
        )
        assert 'CreateObject("AcroExch.App")' in vbs
        assert 'CreateObject("AcroExch.AVDoc")' in vbs
        assert 'jsObj.saveAs' in vbs
        assert 'com.adobe.acrobat.docx' in vbs
        assert 'WriteResult' in vbs

    def test_device_path_in_output(self):
        vbs = generate_vbs(
            'C:\\input.pdf', 'C:\\Users\\Alvin\\output.docx',
            'com.adobe.acrobat.docx', 'C:\\result.json',
        )
        assert '/c/Users/Alvin/output.docx' in vbs

    def test_all_placeholders_replaced(self):
        vbs = generate_vbs(
            'C:\\input.pdf', 'C:\\output.docx',
            'com.adobe.acrobat.docx', 'C:\\result.json',
        )
        for ph in ['__RESULT__', '__INPUT__', '__DEVICE_PATH__',
                    '__CONV_ID__', '__WIN_OUTPUT__']:
            assert ph not in vbs, f'Placeholder {ph} not replaced'


class TestFormatSize:
    """_format_size helper."""

    def test_bytes(self):
        assert _format_size(500) == '500 B'

    def test_kb(self):
        assert _format_size(2048) == '2 KB'

    def test_mb(self):
        assert _format_size(5 * 1024 * 1024) == '5 MB'

    def test_gb(self):
        assert _format_size(int(3 * 1024 * 1024 * 1024)) == '3 GB'

    def test_none(self):
        assert _format_size(None) == '?'


class TestToWindowsPath:
    """Unix -> Windows path conversion."""

    def test_mnt_format(self):
        assert _to_windows_path('/mnt/c/Users/Alvin/file.pdf') == \
            'C:\\Users\\Alvin\\file.pdf'

    def test_short_format(self):
        assert _to_windows_path('/c/Users/Alvin/file.pdf') == \
            'C:\\Users\\Alvin\\file.pdf'

    def test_already_windows(self):
        assert _to_windows_path('C:\\Users\\file.pdf') == \
            'C:\\Users\\file.pdf'

    def test_fallback_c_drive(self):
        result = _to_windows_path('/home/user/file.pdf')
        assert result.startswith('C:\\')


class TestFindCscript:
    """cscript.exe discovery."""

    def test_returns_string(self):
        result = _find_cscript()
        assert isinstance(result, str)
        assert len(result) > 0


class TestConvertPdf:
    """convert_pdf with mocked subprocess."""

    def test_invalid_format(self):
        with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as f:
            pdf_path = f.name
        try:
            result = convert_pdf(pdf_path, '/tmp/out.xyz', fmt='xyz')
            assert result['success'] is False
            assert 'Unsupported format' in result['error']
        finally:
            os.unlink(pdf_path)

    def test_file_not_found(self):
        result = convert_pdf('/nonexistent/file.pdf', '/tmp/out.docx')
        assert result['success'] is False
        assert 'not found' in result['error'].lower()

    def test_result_has_all_keys(self):
        with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as f:
            pdf_path = f.name
        try:
            result = convert_pdf(pdf_path, '/tmp/out.bad', fmt='bad')
            for key in ('success', 'error', 'output_path', 'size',
                        'duration', 'format'):
                assert key in result
        finally:
            os.unlink(pdf_path)

    @mock.patch('acrobat_bridge.core.subprocess.run')
    @mock.patch('acrobat_bridge.core._find_cscript')
    def test_mocked_success_flow(self, mock_cscript, mock_run):
        """Verify function doesn't crash in mocked success flow."""
        mock_cscript.return_value = 'cscript.exe'
        mock_run.return_value = mock.MagicMock(
            returncode=0, stdout='', stderr='',
        )

        with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as f:
            pdf_path = f.name
        out_path = '/tmp/test_out.docx'
        try:
            result = convert_pdf(pdf_path, out_path, fmt='docx')
            assert 'format' in result
        finally:
            os.unlink(pdf_path)


class TestBatchConvert:
    """batch_convert tests."""

    def test_empty_dir(self, tmp_path):
        results = batch_convert(str(tmp_path), str(tmp_path / 'out'))
        assert results == []

    def test_no_pdfs(self, tmp_path):
        (tmp_path / 'readme.txt').write_text('hello')
        results = batch_convert(str(tmp_path), str(tmp_path / 'out'))
        assert results == []

    def test_nonexistent_dir(self):
        results = batch_convert('/nonexistent/dir', '/tmp/out')
        assert results == []
