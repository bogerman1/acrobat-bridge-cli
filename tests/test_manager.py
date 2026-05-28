"""
Tests for manager.py: WSL orchestration layer.

Uses mocking to avoid requiring Windows/Acrobat at test time.
"""

import os
import subprocess
from unittest import mock

import pytest

from acrobat_bridge.manager import (
    scan_pdf_files,
    check_environment,
    convert_single,
    convert_batch,
    find_windows_python,
    _fail,
)


class TestScanPdfFiles:
    """PDF discovery."""

    def test_finds_pdfs(self, tmp_path):
        (tmp_path / 'doc1.pdf').write_text('pdf')
        (tmp_path / 'doc2.pdf').write_text('pdf')
        (tmp_path / 'readme.txt').write_text('txt')
        results = scan_pdf_files(str(tmp_path))
        assert len(results) == 2

    def test_recursive(self, tmp_path):
        (tmp_path / 'root.pdf').write_text('pdf')
        sub = tmp_path / 'sub'
        sub.mkdir()
        (sub / 'nested.pdf').write_text('pdf')
        results = scan_pdf_files(str(tmp_path), recursive=True)
        assert len(results) == 2

    def test_non_recursive(self, tmp_path):
        (tmp_path / 'top.pdf').write_text('pdf')
        sub = tmp_path / 'sub'
        sub.mkdir()
        (sub / 'nested.pdf').write_text('pdf')
        results = scan_pdf_files(str(tmp_path), recursive=False)
        assert len(results) == 1

    def test_empty(self, tmp_path):
        assert scan_pdf_files(str(tmp_path)) == []

    def test_no_pdfs(self, tmp_path):
        (tmp_path / 'readme.txt').write_text('hello')
        assert scan_pdf_files(str(tmp_path)) == []


class TestFail:
    """_fail helper."""

    def test_keys(self):
        result = _fail('in.pdf', 'out.docx', 'docx', 0.0, 'test err')
        expected = {'success', 'input', 'output', 'format', 'error',
                    'duration_seconds'}
        assert set(result.keys()) == expected
        assert result['success'] is False


class TestFindWindowsPython:
    """Windows Python discovery."""

    @mock.patch('acrobat_bridge.manager.subprocess.run')
    def test_found(self, mock_run):
        mock_run.return_value = mock.MagicMock(
            returncode=0, stdout='C:\\Python311\\python.exe\n', stderr='',
        )
        assert find_windows_python() == 'C:\\Python311\\python.exe'

    @mock.patch('acrobat_bridge.manager.subprocess.run')
    def test_not_found(self, mock_run):
        mock_run.side_effect = FileNotFoundError()
        assert find_windows_python() is None

    @mock.patch('acrobat_bridge.manager.subprocess.run')
    def test_timeout(self, mock_run):
        mock_run.side_effect = subprocess.TimeoutExpired('cmd', 5)
        assert find_windows_python() is None

    @mock.patch('acrobat_bridge.manager.subprocess.run')
    def test_nonzero_exit(self, mock_run):
        mock_run.return_value = mock.MagicMock(
            returncode=1, stdout='', stderr='err',
        )
        assert find_windows_python() is None


class TestCheckEnvironment:
    """Environment validation."""

    @mock.patch('acrobat_bridge.manager.find_windows_python')
    @mock.patch('acrobat_bridge.manager.subprocess.run')
    def test_all_pass(self, mock_run, mock_find):
        mock_find.return_value = 'C:\\Python\\python.exe'
        mock_run.side_effect = [
            mock.MagicMock(returncode=0, stdout='', stderr=''),
            mock.MagicMock(returncode=0, stdout='True\n', stderr=''),
            mock.MagicMock(returncode=0, stdout='0\n', stderr=''),
            mock.MagicMock(returncode=0, stdout='True\n', stderr=''),
        ]
        result = check_environment()
        assert result['ready'] is True

    @mock.patch('acrobat_bridge.manager.find_windows_python')
    @mock.patch('acrobat_bridge.manager.subprocess.run')
    def test_no_powershell(self, mock_run, mock_find):
        mock_run.side_effect = FileNotFoundError()
        result = check_environment()
        assert result['ready'] is False

    @mock.patch('acrobat_bridge.manager.find_windows_python')
    @mock.patch('acrobat_bridge.manager.subprocess.run')
    def test_no_python(self, mock_run, mock_find):
        mock_find.return_value = None
        mock_run.return_value = mock.MagicMock(
            returncode=0, stdout='', stderr='',
        )
        result = check_environment()
        py_checks = [c for c in result['checks'] if 'Python' in c['name']]
        assert any(c['status'] == 'fail' for c in py_checks)

    @mock.patch('acrobat_bridge.manager.find_windows_python')
    @mock.patch('acrobat_bridge.manager.subprocess.run')
    def test_protected_mode_on(self, mock_run, mock_find):
        mock_find.return_value = 'C:\\Python\\python.exe'
        mock_run.side_effect = [
            mock.MagicMock(returncode=0, stdout='', stderr=''),
            mock.MagicMock(returncode=0, stdout='True\n', stderr=''),
            mock.MagicMock(returncode=0, stdout='1\n', stderr=''),
            mock.MagicMock(returncode=0, stdout='True\n', stderr=''),
        ]
        result = check_environment()
        pm = [c for c in result['checks'] if 'Protected Mode' in c['name']]
        assert any(c['status'] == 'fail' for c in pm)


class TestConvertSingle:
    """convert_single with mocks."""

    def test_invalid_format(self):
        import tempfile
        with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as f:
            pdf_path = f.name
        try:
            result = convert_single(pdf_path, '/tmp/out.xyz', fmt='xyz')
            assert result['success'] is False
            assert 'Unsupported format' in result['error']
        finally:
            os.unlink(pdf_path)

    @mock.patch('acrobat_bridge.manager.find_windows_python')
    def test_no_python(self, mock_find):
        mock_find.return_value = None
        import tempfile
        with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as f:
            pdf_path = f.name
        try:
            result = convert_single(pdf_path, '/tmp/out.docx')
            assert result['success'] is False
            assert 'Cannot find Windows Python' in result['error']
        finally:
            os.unlink(pdf_path)

    @mock.patch('acrobat_bridge.manager.find_windows_python')
    @mock.patch('acrobat_bridge.manager.subprocess.run')
    def test_success(self, mock_run, mock_find):
        mock_find.return_value = 'C:\\Python\\python.exe'
        mock_run.return_value = mock.MagicMock(
            returncode=0,
            stdout='{"success": true, "size": 12345}\n',
            stderr='',
        )
        import tempfile
        with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as f:
            pdf_path = f.name
        try:
            result = convert_single(pdf_path, '/tmp/out.docx')
            assert result['success'] is True
            assert result['format'] == 'docx'
            assert 'duration_seconds' in result
        finally:
            os.unlink(pdf_path)

    @mock.patch('acrobat_bridge.manager.find_windows_python')
    @mock.patch('acrobat_bridge.manager.subprocess.run')
    def test_timeout(self, mock_run, mock_find):
        mock_find.return_value = 'C:\\Python\\python.exe'
        mock_run.side_effect = subprocess.TimeoutExpired('cmd', 30)
        import tempfile
        with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as f:
            pdf_path = f.name
        try:
            result = convert_single(pdf_path, '/tmp/out.docx')
            assert result['success'] is False
            assert 'Timeout' in result['error']
        finally:
            os.unlink(pdf_path)


class TestConvertBatch:
    """convert_batch with mocks."""

    @mock.patch('acrobat_bridge.manager.convert_single')
    def test_skip_existing(self, mock_conv, tmp_path):
        pdf = tmp_path / 'doc.pdf'
        pdf.write_text('pdf')
        out = tmp_path / 'output' / 'doc.docx'
        out.parent.mkdir(parents=True)
        out.write_text('already done')
        results = convert_batch(str(tmp_path), str(tmp_path / 'output'))
        assert len(results) == 1
        assert results[0].get('skipped') is True
        mock_conv.assert_not_called()

    @mock.patch('acrobat_bridge.manager.convert_single')
    def test_no_skip(self, mock_conv, tmp_path):
        pdf = tmp_path / 'doc.pdf'
        pdf.write_text('pdf')
        out = tmp_path / 'output' / 'doc.docx'
        out.parent.mkdir(parents=True)
        out.write_text('already done')
        mock_conv.return_value = {
            'success': True, 'format': 'docx', 'duration_seconds': 5.0,
        }
        results = convert_batch(
            str(tmp_path), str(tmp_path / 'output'), skip_existing=False,
        )
        assert len(results) == 1
        mock_conv.assert_called_once()

    def test_empty(self, tmp_path):
        results = convert_batch(str(tmp_path), str(tmp_path / 'out'))
        assert results == []
