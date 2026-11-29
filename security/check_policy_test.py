"""Unit tests for check_policy.py:  python -m unittest check_policy_test (run from the security folder)"""
import datetime, unittest
from check_policy import judge

T = datetime.date(2026, 11, 28)
F = {"scanner": "olevba", "rule": "AutoExec:Workbook_Open", "path": "a.cls", "sha256": "ab" * 32}


def entry(**kw):
    e = dict(F, reason="Loads the ribbon state", reviewer="WP", expires="2027-06-30")
    e.update(kw)
    return e


class PolicyTests(unittest.TestCase):
    def test_accepted_finding_passes(self):
        self.assertEqual(judge([F], {"accepted": [entry()]}, T)[0], [])

    def test_new_finding_fails(self):
        self.assertIn("NEW", judge([F], {"accepted": []}, T)[0][0])

    def test_changed_file_needs_review(self):
        p = judge([dict(F, sha256="cd" * 32)], {"accepted": [entry()]}, T)[0]
        self.assertTrue(any("NEW" in x for x in p) and any("STALE" in x for x in p))

    def test_expired_entry_fails(self):
        self.assertTrue(any("expired" in x for x in judge([F], {"accepted": [entry(expires="2026-01-01")]}, T)[0]))

    def test_stale_entry_fails(self):
        self.assertTrue(any("STALE" in x for x in judge([], {"accepted": [entry()]}, T)[0]))

    def test_wildcard_fails(self):
        self.assertTrue(any("wildcard" in x for x in judge([F], {"accepted": [entry(path="*")]}, T)[0]))

    def test_missing_reason_fails(self):
        self.assertTrue(any("missing reason" in x for x in judge([F], {"accepted": [entry(reason="")]}, T)[0]))


class PendingTests(unittest.TestCase):
    def test_pending_reviewer_fails(self):
        self.assertTrue(any("not reviewed" in x for x in judge([F], {"accepted": [entry(reviewer="PENDING")]}, T)[0]))


if __name__ == "__main__":
    unittest.main()
