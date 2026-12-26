"""Offline regression tests for the release and the presentation defaults."""
from contextlib import redirect_stdout
from io import BytesIO, StringIO
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'scripts'))
import arrange
import design
import package
import styles


class ReleaseTests(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder=Path(temp.name)
        Image.new('RGB',(520,222),'teal').save(self.folder/'figure.png')
        Image.new('RGB',(120,70),'red').save(self.folder/'emblem.png')

    def command(self,script,*args,ok=True):
        result=subprocess.run([sys.executable,'-X','utf8',str(ROOT/'scripts'/script),*args],
                              cwd=self.folder,encoding='utf8',capture_output=True)
        self.assertEqual(result.returncode==0,ok, result.stderr+result.stdout)
        return result.stdout

    def test_defense_and_checks(self):
        pages=[styles.page('14',k) for k in ('cover','agenda','table')]
        pages[0]['text'].update(标题='处理工艺的选择',场合='研究进展汇报',副题='试验组与对照组')
        pages[1]['text'].update(条目1='试验设计',条目2='结果比较')
        pages[1]['agenda_details']=['材料与配方','实验结果的适用范围']
        for page in pages:
            page['images']={'主图':'figure.png'}
            page['image_sources']={'主图':'测试原图'}
        pages[2].update(text={'页标题':'两种工艺的水耗','结论':'实验结果仅适用于本试验条件。'},
                        table=[['工艺','水耗'],['甲','10'],['乙','15']],
                        images={'图甲':'figure.png','图乙':'figure.png'},
                        image_boxes={'图甲':[0,0,.5,1],'图乙':[.5,0,1,1]},
                        image_sources={'图甲':'图 1a','图乙':'图 1b'})
        plan=self.folder/'pages.json'
        plan.write_text(json.dumps(pages),encoding='utf8')
        deck=self.folder/'out.pptx'
        self.command('styles.py','build',plan,deck,'--logo','emblem.png')
        args=['--standard','--plan',plan,'--branding','all','--no-notes','--no-page-numbers']
        report=json.loads(self.command('check.py',deck,*args))
        self.assertEqual(report['errors'],[])
        prs=Presentation(deck)
        slide=prs.slides[-1]
        parts={q.name:q for q in slide.shapes}
        self.assertAlmostEqual(parts['图甲'].crop_right,.5)
        self.assertAlmostEqual(parts['图乙'].crop_left,.5)
        tab=next(q for q in slide.shapes if q.has_table)
        self.assertGreater(tab.left,parts['图甲'].left)
        tab.table.cell(1,1).text='999'
        tab.table.cell(1,1).fill.fore_color.rgb=RGBColor.from_string('AABBCC')
        parts['Title'].left=0
        bad=self.folder/'bad.pptx'
        prs.save(bad)
        errors=json.loads(self.command('check.py',bad,*args,ok=False))['errors']
        for label in ['纯白','数据','居中']:
            self.assertTrue(any(label in msg for msg in errors))

    def test_invalid_crop_and_question(self):
        page=styles.page('14','cover')
        page['text']['标题']='标题'
        page['images']={'主图':'figure.png'}
        page['image_boxes']={'主图':[0,.8,1,.2]}
        with self.assertRaises(ValueError):
            styles.validate(page)
        page['image_boxes']={}
        page['text']['标题']='为何选择该样品？'
        with self.assertRaises(ValueError):
            styles.validate(page)

    def test_word_images_and_external_link(self):
        word=self.folder/'article.docx'
        with ZipFile(word,'w') as z:
            z.writestr('word/document.xml','''<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
              xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <w:body><w:p><a:blip r:embed="img1"/><a:blip r:link="img2"/></w:p>
              <w:p><w:r><w:t>图 S2 催化剂表征</w:t></w:r></w:p></w:body></w:document>''')
            z.writestr('word/_rels/document.xml.rels','''<Relationships>
              <Relationship Id="img1" Type="rel/image" Target="media/1.png"/>
              <Relationship Id="img2" Type="rel/image" TargetMode="External" Target="https://invalid.example/image.png"/>
              </Relationships>''')
            z.write(self.folder/'figure.png','word/media/1.png')
        self.command('figures.py',word,'figs')
        data=json.loads((self.folder/'figs/index.json').read_text(encoding='utf8'))
        self.assertEqual(len(data['candidates']),1)
        self.assertEqual(data['skipped'],1)
        self.assertEqual(data['candidates'][0]['nearby_labels'],['图 S2'])
        self.assertEqual((self.folder/'figs/fig-001.png').read_bytes(),(self.folder/'figure.png').read_bytes())

    def test_public_archive(self):
        path=self.folder/'release.zip'
        with redirect_stdout(StringIO()):
            package.build(path)
        with ZipFile(path) as z:
            self.assertEqual(len(z.namelist()),len(package.FILES))
            self.assertFalse(any(n.endswith(('.png','.jpg','.docx','.pdf')) for n in z.namelist()))
            with ZipFile(BytesIO(z.read('easy-ppt-skill/assets/sdust-red-blue.pptx'))) as inner:
                self.assertFalse(any(n.startswith('ppt/media/') for n in inner.namelist()))

    def test_school_template_with_project_emblem(self):
        self.command('sdust.py','plan','pages.json','summary')
        plan=self.folder/'pages.json'
        pages=json.loads(plan.read_text(encoding='utf8'))
        pages[0]['images']={'主图':'figure.png'}
        pages[0]['text']={k:k for k in pages[0]['text']}
        plan.write_text(json.dumps(pages),encoding='utf8')
        self.command('sdust.py','build',plan,'output.pptx','--logo','emblem.png')
        self.command('check.py','output.pptx','--sdust','--logo','emblem.png','--branding','all','--content-images')

    def test_all_style_and_layout_profiles(self):
        self.assertEqual(len(styles.STYLES),23)
        self.assertEqual(len(arrange.PROFILES),22)
        prs=Presentation()
        for k in styles.STYLES:
            cover=styles.page(k,'cover')
            cover['text']['标题']='研究结果'
            cover['images']={'主图':'figure.png'}
            styles.render(prs,cover,self.folder,design.default_font())
        for profile in arrange.PROFILES:
            page=styles.page('01','compare')
            page['text']={k:k for k in page['text']}
            page.update(composition=profile,images={'左图':'figure.png','右图':'figure.png'},
                        image_boxes={'左图':[0,0,.5,1],'右图':[.5,0,1,1]})
            styles.render(prs,page,self.folder,design.default_font())
        for slide in prs.slides:
            self.assertEqual(sum(q.name=='Title divider' for q in slide.shapes),1)
            for q in slide.shapes:
                self.assertGreaterEqual(min(q.left,q.top),-1)
                self.assertLessEqual((q.left+q.width)/12700,960.01)
                self.assertLessEqual((q.top+q.height)/12700,540.01)
