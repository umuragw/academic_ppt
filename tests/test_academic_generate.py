import json
from pathlib import Path
import socket
import sys
import tempfile
import unittest
from unittest.mock import patch

from pptx import Presentation
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from academic_generate import build, library


class AcademicTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root=Path(self.tmp.name)

    def test_default_style_and_explicit_override(self):
        for requested, expected in [(None, 1), (4, 4)]:
            spec = {'pages': [{'kind': 'cover', 'title': 'Test'}]}
            if requested is not None:
                spec['style'] = requested
            result = build(spec, self.root / f'cover-{expected}.pptx')
            self.assertEqual(result['style'], expected)
            self.assertEqual(len(Presentation(result['path']).slides), 1)

    def test_four_styles_offline_editable_and_clean(self):
        for style in range(1,5):
            spec={'style':style,'pages':[
                {'kind':'cover','title':'研究主题','content':'真实报告信息'},
                {'kind':'agenda','title':'汇报提纲','content':['研究问题','方法设计','实验结果']},
                {'title':'实验结果','lead':'同条件比较','table':{'columns':['方法','指标'], 'rows':[['基线','31.00'],['本文','31.10']]},'content':'结果只对给定协议成立','source':'验证资料','notes':'引用与解释'},
                {'kind':'thanks','title':'讨论与交流','content':'研究主题'}]}
            with patch.object(socket.socket,'connect',side_effect=AssertionError('Network forbidden')):
                result=build(spec,self.root/f'{style}.pptx')
            prs=Presentation(result['path'])
            self.assertEqual(len(prs.slides),4)
            tables=[sh.table for s in prs.slides for sh in s.shapes if sh.has_table]
            self.assertEqual(len(tables),1)
            self.assertEqual(tables[0].cell(2,1).text,'31.10')
            visible='\n'.join(sh.text for s in prs.slides for sh in s.shapes if sh.has_text_frame)
            self.assertNotIn('国家自然科学项目',visible)
            self.assertNotIn('科研答辩',visible)
            self.assertIn('引用与解释',prs.slides[2].notes_slide.notes_text_frame.text)
            self.assertAlmostEqual(prs.slide_width/prs.slide_height,16/9)
            # Pictures inherited from the actual templates remain valid image parts.
            for s in prs.slides:
                for sh in s.shapes:
                    if sh.shape_type==13:
                        part=s.part.related_part(sh._pic.blipFill.blip.rEmbed)
                        self.assertTrue(part.content_type.startswith('image/'))
                        self.assertGreater(len(part.blob),0)

    def test_reject_overwrite_and_bad_count(self):
        path=self.root/'keep.pptx';path.write_bytes(b'original')
        with self.assertRaises(FileExistsError):build({'pages':[{'title':'title'}]},path)
        self.assertEqual(path.read_bytes(),b'original')
        with self.assertRaises(ValueError):
            build({'pages':[{'title':'title'}],'design':{'page_count':2}},self.root/'bad.pptx')

    def test_long_text_is_not_truncated(self):
        dest=self.root/'overflow.pptx'
        with self.assertRaises(ValueError):build({'pages':[{'title':'标题','content':'完整正文'*5000}]},dest)
        self.assertFalse(dest.exists())

    def test_libraries_exist(self):
        root=Path(__file__).resolve().parents[1]
        for style in library()['styles']:
            for field in ['reference_deck','native_shells','preview']:
                self.assertTrue((root/style[field]).is_file())
            self.assertEqual(len(Presentation(root/style['native_shells']).slides),3)


if __name__=='__main__':unittest.main()
