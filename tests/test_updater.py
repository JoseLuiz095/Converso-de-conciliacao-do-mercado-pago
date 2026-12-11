import io
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from updater import newer_release, open_installer
from version import INSTALLER, VERSION


class UpdaterTest(unittest.TestCase):
    def test_detects_new_version_with_installer(self):
        major = int(VERSION.split('.')[0]) + 1
        tag = f'v{major}.0.0'
        release = {'tag_name': tag, 'assets': [{'name': INSTALLER}, {'name': INSTALLER + '.sha256'}]}
        with patch('updater.request', return_value=io.BytesIO(json.dumps(release).encode())):
            self.assertEqual(newer_release(), tag)

    def test_ignores_same_version(self):
        release = {'tag_name': 'v' + VERSION, 'assets': []}
        with patch('updater.request', return_value=io.BytesIO(json.dumps(release).encode())):
            self.assertIsNone(newer_release())

    def test_rejects_unverified_installer(self):
        with tempfile.TemporaryDirectory() as cache:
            download = Path(cache) / 'download'
            download.mkdir()
            with (patch('updater.request', side_effect=[io.BytesIO(b'0' * 64), io.BytesIO(b'invalid')]),
                  patch('updater.tempfile.mkdtemp', return_value=str(download)),
                  patch('updater.subprocess.Popen') as run):
                with self.assertRaisesRegex(ValueError, 'integridade'):
                    open_installer('v2.0.0')
                run.assert_not_called()
            self.assertFalse(download.exists())
