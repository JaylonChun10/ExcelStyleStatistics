import io
import json
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.error import HTTPError
from unittest.mock import patch

import updater


def response(**fields):
    return io.BytesIO(json.dumps(fields).encode())


@patch.object(updater, "APP_VERSION", "1.9.0")
class ReleaseTests(unittest.TestCase):
    def setUp(self):
        self.base = updater.RELEASES + "/download/v1.10.0/"
        self.meta = dict(version="1.10.0", note="更新", sha256="a" * 64)
        self.expected = ("v1.10.0", "更新", self.base + updater.ASSET, "sha256:" + "a" * 64)

    def test_static_only(self):
        def fetch(req, timeout):
            self.assertEqual(req.full_url, updater.MANIFEST)
            return response(**self.meta, url="https://example.org/x.exe")
        with patch.object(updater, "urlopen", side_effect=fetch):
            self.assertEqual(updater.check_release(), self.expected)

    def test_403_fallback(self):
        failure = HTTPError(updater.MANIFEST, 403, "Forbidden", {}, None)
        with patch.object(updater, "urlopen", side_effect=[
                failure, response(version="1.10.0"), response(**self.meta)]) as fetch:
            self.assertEqual(updater.check_release(), self.expected)
            self.assertEqual([c.args[0].full_url for c in fetch.call_args_list],
                             [updater.MANIFEST, updater.VERSION_HINT, self.base + "update.json"])

    def test_no_downgrades_or_previews(self):
        for version in ["1.9.0", "1.8.9"]:
            self.assertIsNone(updater._release(dict(self.meta, version=version)))
        for changes in [dict(version="1.10.0-beta"), dict(sha256=None), dict(sha256="bad")]:
            with self.assertRaises(ValueError):
                updater._release(dict(self.meta, **changes))

    def test_unpublished_or_mismatched_release(self):
        for last in [OSError(), response(**self.meta)]:
            with patch.object(updater, "urlopen", side_effect=[
                    OSError(), response(version="2.0.0"), last]):
                with self.assertRaisesRegex(RuntimeError, "正式版"):
                    updater.check_release()

    def test_failed_digest_preserves_original(self):
        with TemporaryDirectory() as folder:
            exe = Path(folder) / updater.ASSET
            exe.write_bytes(b"old")
            with patch.object(updater.sys, "executable", str(exe)), patch.object(
                    updater.sys, "frozen", True, create=True), patch.object(
                    updater, "urlopen", return_value=io.BytesIO(b"x" * 1048576)):
                with self.assertRaisesRegex(RuntimeError, "校验失败"):
                    updater._download(self.expected[2], self.expected[3])
            self.assertEqual(exe.read_bytes(), b"old")
            self.assertEqual(list(Path(folder).iterdir()), [exe])
