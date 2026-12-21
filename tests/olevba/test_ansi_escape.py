"""Test detection of ANSI escape sequences in VBA code (olevba)"""

import unittest

from oletools.olevba import VBA_Scanner


class TestAnsiEscapeCodes(unittest.TestCase):
    """VBA_Scanner flags ANSI escape sequences"""

    def test_ansi_escape_detected(self):
        code = 'Sub Test()\n    MsgBox "x"\x1b[2K\x1b[1AEnd Sub\nEnd Sub\n'
        results = VBA_Scanner(code).scan()
        keywords = [kw for (kind, kw, _) in results if kind == 'Suspicious']
        self.assertIn('ANSI escape codes', keywords)

    def test_plain_code_not_flagged(self):
        code = 'Sub Test()\n    MsgBox "hello"\nEnd Sub\n'
        results = VBA_Scanner(code).scan()
        keywords = [kw for (kind, kw, _) in results if kind == 'Suspicious']
        self.assertNotIn('ANSI escape codes', keywords)


if __name__ == '__main__':
    unittest.main()
