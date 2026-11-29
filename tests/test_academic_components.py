from pathlib import Path
import sys,tempfile,unittest,hashlib
from pptx import Presentation
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from academic_generate import build, ROOT
from academic_components import panel, connect


class ComponentsTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup)
        self.path=Path(self.tmp.name)

    def test_four_styles_attached_connections_unique_page_numbers(self):
        for style in range(1,5):
            asset=ROOT/f'assets/shells/style-{style}.pptx'
            before=hashlib.sha256(asset.read_bytes()).digest()
            p=self.path/f'{style}.pptx'
            build({'style':style,'pages':[
                {'title':'方法流程','section_number':2,'flow':{'arrow':'line','nodes':[
                    {'title':'输入','content':'获取观测'},{'title':'处理','content':'构建条件'},
                    {'title':'输出','content':'得到重建结果'}]}},
                {'title':'并列证据','panels':[{'title':'实验','content':'对比指标'},{'title':'分析','content':'说明限制'}]},
                {'kind':'agenda','title':'提纲','content':['研究问题','研究方法','实验结果'],'active_index':2}
            ]},p)
            r=Presentation(p)
            self.assertEqual(hashlib.sha256(asset.read_bytes()).digest(),before)
            shapes=list(r.slides[0].shapes);ids={str(s.shape_id) for s in shapes if s.name=='academic-panel'}
            connectors=[s for s in shapes if s.name=='academic-flow']
            self.assertEqual(len(connectors),2)
            for s in connectors:
                start=s._element.xpath('.//a:stCxn')[0];end=s._element.xpath('.//a:endCxn')[0]
                self.assertIn(start.get('id'),ids);self.assertIn(end.get('id'),ids)
                self.assertNotEqual(start.get('id'),end.get('id'))
                self.assertEqual(len(s._element.xpath('.//a:tailEnd')),1)
            self.assertFalse(any(s.name=='academic-flow' for s in r.slides[1].shapes))
            self.assertIn('构建条件',r.slides[0].notes_slide.notes_text_frame.text)
            for slide in r.slides:
                self.assertEqual(sum(s.name=='academic-page-number' for s in slide.shapes),1)
            containers=list(r.slides)+list(r.slide_masters)+[l for m in r.slide_masters for l in m.slide_layouts]
            for item in containers:
                self.assertFalse(any(e.get('type')=='sldNum' for e in item._element.xpath('.//p:ph')))
                self.assertFalse(any(e.get('type')=='slidenum' for e in item._element.xpath('.//a:fld')))

    def test_conflicting_body_and_overflow_are_not_discarded(self):
        for content in [
            {'panels':[{'title':'甲','content':'a'},{'title':'乙','content':'b'}],'content':'must remain'},
            {'flow':{'nodes':[{'title':'输入','content':'长正文'*1000},{'title':'输出','content':'结果'}]}},
            {'flow':{'nodes':[{'title':'输入','content':'a'},{'title':'输出','content':'b'}]},'section_number':100}]:
            p=self.path/'failed.pptx'
            with self.assertRaises(ValueError):build({'pages':[{'title':'测试',**content}]},p)
            self.assertFalse(p.exists())

    def test_feedback_direction_and_dash_survive_save(self):
        p=self.path/'feedback.pptx';r=Presentation();s=r.slides.add_slide(r.slide_layouts[6])
        theme={'accent':'005DA2'}
        a=panel(s,theme,(1,1,3,1));b=panel(s,theme,(1,4,3,1))
        c=connect(s,theme,b,a,direction='up',feedback=True)
        self.assertEqual(c._element.xpath('.//a:stCxn')[0].get('idx'),'0')
        self.assertEqual(c._element.xpath('.//a:endCxn')[0].get('idx'),'2')
        r.save(p);r=Presentation(p)
        c=next(q for q in r.slides[0].shapes if q.name=='academic-feedback')
        self.assertEqual(c._element.xpath('.//a:prstDash')[0].get('val'),'dash')

    def test_local_markers_and_style_families(self):
        frames={1:['capsule_tab','ribbon_tab'],2:['side_band','pill_label'],
                3:['tab_outline','flat_band'],4:['dashed','underline']}
        for style in range(1,5):
            p=self.path/f'points-{style}.pptx'
            build({'style':style,'pages':[
                {'title':'分区内的两点','panels':[
                    {'title':'方案对照','frame':frames[style][0],'items':['保留甲方案','保留乙方案'],'marker':'alpha'},
                    {'title':'并列说明','frame':frames[style][1],'items':['保留条件一','保留条件二'],'marker':'triangle'}]},
                {'title':'恢复流程','flow':{'nodes':[{'title':'输入','content':'观测'}, {'title':'输出','content':'恢复'}]}}
            ]},p)
            r=Presentation(p);s=r.slides[0]
            visible='\n'.join(q.text for q in s.shapes if q.has_text_frame)
            for expected in ['(a)','(b)','保留甲方案','保留乙方案','保留条件一','保留条件二']:
                self.assertIn(expected,visible)
            self.assertEqual(sum(q.name=='academic-item-marker' for q in s.shapes),4)
            self.assertFalse(any(q.name=='academic-step-number' for q in s.shapes))
            self.assertFalse(any(q.name=='academic-step-number' for q in r.slides[1].shapes))
            actual={q._element.nvSpPr.cNvPr.get('descr') for q in s.shapes if q.name=='academic-panel'}
            self.assertEqual(actual,{'frame:'+f for f in frames[style]})
            self.assertTrue(any(q.name=='academic-geometric-arrow' for q in r.slides[1].shapes))

    def test_item_content_conflict_is_rejected(self):
        with self.assertRaises(ValueError):
            build({'pages':[{'title':'不能丢正文','panels':[
                {'title':'甲','content':'正文','items':['条目']},{'title':'乙','content':'完整'}]}]},self.path/'bad.pptx')


if __name__=='__main__':unittest.main()
