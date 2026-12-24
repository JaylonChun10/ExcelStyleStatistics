import io
import json
import unittest
from unittest.mock import patch

import updater


@patch.object(updater, "APP_VERSION", "1.9.0")
class ReleaseTests(unittest.TestCase):
    def setUp(self):
        self.url = f"{updater.RELEASES}/download/v1.10.0/ExcelStyleStatistics.exe"
        self.release = dict(tag_name="v1.10.0", draft=False, prerelease=False,
                            assets=[dict(name="ExcelStyleStatistics.exe", browser_download_url=self.url, size=123, state="uploaded")])

    def check(self, **changes):
        payload = json.dumps(dict(self.release, **changes)).encode()
        with patch.object(updater, "urlopen", return_value=io.BytesIO(payload)):
            return updater.check_release()

    def test_numeric_order(self):
        self.assertEqual(self.check(), ("v1.10.0", "", self.url, None))

    def test_no_downgrades_or_previews(self):
        for case in [dict(tag_name="1.9.0"), dict(tag_name="v1.8.9"),
                     dict(draft=True), dict(prerelease=True)]:
            self.assertIsNone(self.check(**case))

    def test_invalid_download(self):
        for case in [dict(tag_name="latest"), dict(assets=[]),
                     dict(assets=[dict(browser_download_url="https://example.org/x.exe",
                                       size=123, state="uploaded")])]:
            with self.assertRaises(ValueError):
                self.check(**case)
