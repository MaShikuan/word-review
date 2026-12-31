import unittest
from privacy_check import scan_bytes


class PrivacyTests(unittest.TestCase):
    def test_blocks_synthetic_user_path(self):
        self.assertIsNotNone(scan_bytes('private root'.encode(), markers=(b'private root',)))

    def test_blocks_absolute_windows_path(self):
        path = b'open ' + b'C:' + bytes([92]) + b'Users' + bytes([92]) + b'someone' + bytes([92]) + b'file.docx'
        self.assertEqual(scan_bytes(path, markers=()), '绝对本机路径')

    def test_blocks_email_and_token(self):
        self.assertEqual(scan_bytes(b'person' + bytes([64]) + b'example.test', markers=()), '邮箱地址')
        self.assertEqual(scan_bytes(b'ghp_' + b'x' * 30, markers=()), '访问令牌')

    def test_more_identifiers(self):
        for sample in (b'Z:' + b'/private', b'1' + b'38' + b'0'*8,
                       b'-'.join(b'0'*n for n in (8,4,4,4,12)),
                       b'\\\\' + b'host' + b'\\share'):
            self.assertIsNotNone(scan_bytes(sample, ()))
        from privacy_check import markers
        from pathlib import Path
        self.assertTrue(scan_bytes(str(Path.home()).encode('utf-16le'), markers(), True))

    def test_accepts_generic_path_configuration(self):
        data = b'%LOCALAPPDATA%\\WordReview\\settings.json and CODEX_HOME'
        self.assertIsNone(scan_bytes(data, markers=()))


if __name__ == '__main__':
    unittest.main()
