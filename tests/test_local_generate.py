"""Observable local-generation behavior; no credentials or network allowed."""
import copy
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from PIL import Image
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from local_generate import build
from router import validate


class LocalGenerationTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.spec = {'pages': [{'title': '中文测试', 'content': ['完整正文', 'Second point'],
                                'source_locator': '用户原始资料', 'notes': '讲稿保留'}]}

    def test_offline_editable_text_images_notes(self):
        Image.new('RGB', (240, 120), 'navy').save(self.root / 'image.png')
        self.spec['pages'][0]['assets'] = [{'path': 'image.png', 'caption': '示例图'}]
        with patch('socket.socket.connect', side_effect=AssertionError('Network forbidden')), \
             patch('socket.create_connection', side_effect=AssertionError('Network forbidden')):
            result = build(self.spec, self.root / 'result.pptx', self.root)
        self.assertEqual(result['backend'], 'local')
        prs = Presentation(result['path'])
        self.assertEqual(len(prs.slides), 1)
        text = '\n'.join(s.text for s in prs.slides[0].shapes if s.has_text_frame)
        for fragment in ['中文测试', '完整正文', 'Second point', '示例图']:
            self.assertIn(fragment, text)
        self.assertIn('用户原始资料', prs.slides[0].notes_slide.notes_text_frame.text)
        picture = next(s for s in prs.slides[0].shapes if s.shape_type == 13)
        self.assertAlmostEqual(picture.width / picture.height, 2, places=4)
        self.assertEqual(picture.crop_left + picture.crop_right + picture.crop_top + picture.crop_bottom, 0)

    def test_no_service_page_cap(self):
        spec = {'pages': [{'title': f'Page {i}', 'content': 'Local page'} for i in range(501)]}
        result = build(spec, self.root / 'large.pptx')
        self.assertEqual(len(Presentation(result['path']).slides), 501)

    def test_existing_output_is_preserved(self):
        dest = self.root / 'existing.pptx'
        dest.write_bytes(b'user original')
        with self.assertRaises(FileExistsError):
            build(self.spec, dest)
        self.assertEqual(dest.read_bytes(), b'user original')

    def test_overflow_and_missing_assets_do_not_create_output(self):
        for change in [{'content': '很长的完整正文' * 1000},
                       {'assets': [{'path': 'missing.png'}]}]:
            spec = copy.deepcopy(self.spec)
            spec['pages'][0].update(change)
            dest = self.root / 'invalid.pptx'
            with self.assertRaises(ValueError):
                build(spec, dest, self.root)
            self.assertFalse(dest.exists())

    def test_count_and_template_are_not_silently_ignored(self):
        for change in [{'design': {'page_count': 2}}, {'template': {'path': 'template.pptx'}}]:
            with self.assertRaises(ValueError):
                build({**self.spec, **change}, self.root / 'bad.pptx')

    def test_four_three_and_workflow(self):
        result = build({**self.spec, 'design': {'aspect_ratio': '4:3'}}, self.root / 'normal.pptx')
        prs = Presentation(result['path'])
        self.assertAlmostEqual(prs.slide_width / prs.slide_height, 4 / 3)
        validate(json.loads((Path(__file__).resolve().parents[1] / 'workflow.json').read_text()))


if __name__ == '__main__':
    unittest.main()
