import io
import os
import sys
import tempfile
import unittest

from PIL import Image
from openpyxl import load_workbook

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import main


class OfflineTests(unittest.TestCase):
    def test_process_old_html_removes_tab_noise(self):
        payload = (
            "callback({html:'\\x3Cli class=\\x22f-single f-s-s\\x22>"
            "\\t\\t\\x3Cp class=\\x22txt-box-title\\x22\\x3E你好\\x3C/p\\x3E\\t"
            "\\x3C/li\\x3E',opuin=1234567890});"
        )
        html = main.process_old_html(payload)
        self.assertIn('你好', html)
        self.assertIn('f-single', html)
        self.assertNotIn('\\t', html)
        self.assertNotIn('ttt', html)
        self.assertNotIn('\\', html)

    def test_guess_extension(self):
        self.assertEqual(main.guess_extension('image/png; charset=utf-8', 'https://x/a'), '.png')
        self.assertEqual(main.guess_extension('', 'https://x/a.gif?x=1'), '.gif')
        self.assertEqual(main.guess_extension('', 'https://x/a.jpeg'), '.jpg')
        self.assertEqual(main.guess_extension('', 'https://x/a'), '.jpg')

    def test_safe_filename(self):
        self.assertEqual(main.safe_filename('a/b:c*?"<>|'), 'a_b_c______')
        self.assertEqual(main.safe_filename('  名字.  '), '名字')

    def test_write_xlsx(self):
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, 'out.xlsx')
            main.write_xlsx(
                path,
                ['时间', '内容'],
                [['2024-01-01', '=1+1'], ['2024-01-02', 'hello']],
            )
            ws = load_workbook(path).active
            self.assertEqual(ws['A1'].value, '时间')
            self.assertEqual(ws['B2'].value, "'=1+1")
            self.assertEqual(ws['B3'].value, 'hello')

    def test_detect_module_size_and_render(self):
        image = Image.new('L', (30, 30), 255)
        pixels = image.load()
        for y in range(30):
            for x in range(30):
                if (x // 3 + y // 3) % 2 == 0:
                    pixels[x, y] = 0

        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, 'qr.png')
            image.save(path)

            binary = image.point(lambda p: 255 if p >= 128 else 0, '1')
            self.assertEqual(main._detect_module_size(binary), 3)

            output = io.StringIO()
            main.print_qr_ascii(path, out=output)
            self.assertTrue(output.getvalue().strip())

    def test_parse_own_item(self):
        item = {
            'tid': 'abc123',
            'created_time': 1713085996,
            'content': ' hello\u200b ',
            'source_name': 'iPhone',
            'secret': 1,
            'pic': [{'url1': 'https://x/1.jpg'}, {'url1': 'https://x/2.jpg'}],
            'video': [{'url3': 'https://x/v.mp4', 'pic_url': 'https://x/cover.jpg'}],
            'rt_con': "{'content': '原内容', 'conlist': []}",
        }
        parsed = main.parse_own_item(item)
        self.assertEqual(parsed['content'], 'hello')
        self.assertEqual(parsed['images'],
                         ['https://x/1.jpg', 'https://x/2.jpg', 'https://x/cover.jpg'])
        self.assertEqual(parsed['videos'], ['https://x/v.mp4'])
        self.assertEqual(parsed['type'], '转发')
        self.assertEqual(parsed['secret'], '是')
        self.assertEqual(parsed['repost'], '原内容')
        self.assertIn('2024', parsed['time'])

    def test_parse_args_defaults(self):
        args = main.parse_args([])
        self.assertEqual(args.delay, 1.2)
        self.assertEqual(args.max_pages, 100)
        self.assertFalse(args.no_open)
        self.assertIsNone(args.user)


if __name__ == '__main__':
    unittest.main()
