"""
Tests for path_utils: WSL <-> Windows path conversion.

Covers wsl_to_win, win_to_wsl, to_device_path with edge cases
including trailing slashes, drive letters, Chinese paths, and roundtrips.
"""

import pytest
from acrobat_bridge.path_utils import wsl_to_win, win_to_wsl, to_device_path


class TestWslToWin:
    """wsl_to_win: WSL path -> native Windows path."""

    def test_standard_mnt_c(self):
        assert wsl_to_win('/mnt/c/Users/Alvin/file.pdf') == \
            'C:\\Users\\Alvin\\file.pdf'

    def test_mnt_d_drive(self):
        assert wsl_to_win('/mnt/d/data/report.pdf') == \
            'D:\\data\\report.pdf'

    def test_deep_nested(self):
        assert wsl_to_win('/mnt/c/a/b/c/d/file.pdf') == \
            'C:\\a\\b\\c\\d\\file.pdf'

    def test_trailing_slash(self):
        result = wsl_to_win('/mnt/c/Users/Alvin/')
        assert result.endswith('\\')
        assert result.startswith('C:\\')

    def test_no_trailing_slash(self):
        result = wsl_to_win('/mnt/c/data/file.pdf')
        assert not result.endswith('\\')

    def test_short_c_format(self):
        result = wsl_to_win('/c/Users/Alvin/file.pdf')
        assert result == 'C:\\Users\\Alvin\\file.pdf'

    def test_already_windows(self):
        path = 'C:\\Users\\Alvin\\test.pdf'
        assert wsl_to_win(path) == path

    def test_unc_path_passthrough(self):
        unc = '\\\\server\\share\\file.pdf'
        assert wsl_to_win(unc) == unc

    def test_chinese_path(self):
        result = wsl_to_win('/mnt/c/Users/Alvin/桌面/测试.pdf')
        assert result == 'C:\\Users\\Alvin\\桌面\\测试.pdf'


class TestWinToWsl:
    """win_to_wsl: Windows path -> WSL path."""

    def test_standard_c_drive(self):
        assert win_to_wsl('C:\\Users\\Alvin\\file.pdf') == \
            '/mnt/c/Users/Alvin/file.pdf'

    def test_d_drive(self):
        assert win_to_wsl('D:\\data\\report.pdf') == \
            '/mnt/d/data/report.pdf'

    def test_forward_slashes_input(self):
        assert win_to_wsl('C:/Users/Alvin/file.pdf') == \
            '/mnt/c/Users/Alvin/file.pdf'

    def test_trailing_slash(self):
        result = win_to_wsl('C:\\Users\\Alvin\\')
        assert result.endswith('/')

    def test_mixed_separators(self):
        result = win_to_wsl('C:\\Users/Alvin/test.pdf')
        assert result == '/mnt/c/Users/Alvin/test.pdf'

    def test_non_windows_passthrough(self):
        path = '/home/user/file.pdf'
        assert win_to_wsl(path) == path


class TestToDevicePath:
    """to_device_path: Windows path -> Device Independent format."""

    def test_standard(self):
        assert to_device_path('C:\\Users\\Alvin\\output.docx') == \
            '/c/Users/Alvin/output.docx'

    def test_d_drive(self):
        assert to_device_path('D:\\data\\report.pdf') == \
            '/d/data/report.pdf'

    def test_lowercase_drive_in_input(self):
        assert to_device_path('c:\\Users\\Alvin\\test.docx') == \
            '/c/Users/Alvin/test.docx'

    def test_path_with_spaces(self):
        assert to_device_path('C:\\Program Files\\test.docx') == \
            '/c/Program Files/test.docx'

    def test_chinese_path(self):
        result = to_device_path('C:\\Users\\Alvin\\桌面\\测试.docx')
        assert result == '/c/Users/Alvin/桌面/测试.docx'

    def test_forward_slashes_input(self):
        assert to_device_path('C:/Users/Alvin/file.pdf') == \
            '/c/Users/Alvin/file.pdf'

    def test_trailing_slash(self):
        result = to_device_path('C:\\Users\\Alvin\\')
        assert result.endswith('/')


class TestRoundtrips:
    """Roundtrip conversions should be lossless."""

    def test_wsl_win_wsl(self):
        orig = '/mnt/c/Users/Alvin/Documents/report.pdf'
        assert win_to_wsl(wsl_to_win(orig)) == orig

    def test_win_wsl_win(self):
        orig = 'D:\\projects\\data\\source.pdf'
        assert wsl_to_win(win_to_wsl(orig)) == orig

    def test_trailing_slash_preserved(self):
        orig = '/mnt/c/Users/Alvin/'
        assert win_to_wsl(wsl_to_win(orig)) == orig
