import unittest

from oletools.common.clsid import KNOWN_CLSIDS


class TestCommonClsid(unittest.TestCase):

    def test_known_clsids_uppercase(self):
        for k, v in KNOWN_CLSIDS.items():
            k_upper = k.upper()
            self.assertEqual(k, k_upper)

    def test_shell_explorer_versions_are_labelled(self):
        # Issue #897: Shell.Explorer.1 and Shell.Explorer.2 are different
        # controls, so a report that says only "Shell.Explorer" is misleading.
        self.assertTrue(
            KNOWN_CLSIDS['EAB22AC3-30C1-11CF-A7EB-0000C05BAE0B'].startswith('Shell.Explorer.1')
        )
        self.assertTrue(
            KNOWN_CLSIDS['8856F961-340A-11D0-A96B-00C04FD705A2'].startswith('Shell.Explorer.2')
        )
