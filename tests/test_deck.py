"""Run from anywhere with python -m unittest discover -s tests."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation

SCRIPTS = Path(__file__).resolve().parents[1]/"scripts"


class DeckTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.dir = Path(folder.name)
        self.plan = self.dir/"输入 计划.json"
        self.deck = self.dir/"测试.pptx"
        for j in range(3):
            Image.new("RGB",(240,140),(50,90,120+j*10)).save(self.dir/f"figure{j}.png")

    def cli(self,script,*args):
        subprocess.run([sys.executable,"-X","utf8",str(SCRIPTS/script),*args],
                       cwd=self.dir,check=True,stdout=subprocess.DEVNULL)

    def plan_for(self,style="16"):
        self.cli("styles.py","plan",style,self.plan,"cover","summary")
        data = json.loads(self.plan.read_text(encoding="utf8"))
        for j,page in enumerate(data):
            page["images"]={"主图":f"figure{j}.png"}
        data[0]["text"]["标题"] = "城市绿地与{{topic}}"
        data[0]["cues"] = ["讲解内容"]
        data[1]["text"]["条目1"] = "绿地分布"
        data[1]["text"]["条目2"] = "调查结论"
        data[1]["cues"] = ["介绍调查范围和结论"]
        data[2]["sources"] = ["工作记录"]
        data[2]["text"].update({k:k for k in data[2]["text"]})
        self.plan.write_text(json.dumps(data,ensure_ascii=False),encoding="utf8")

    def test_default(self):
        self.plan_for()
        self.cli("styles.py","build",self.plan,self.deck)
        self.cli("check.py",self.deck,"--plan",self.plan,"--no-notes","--no-page-numbers","--keep","{{topic}}")
        with ZipFile(self.deck) as z:
            self.assertFalse(any(n.startswith("ppt/notesSlides/") for n in z.namelist()))
            self.assertNotIn("山东科技大学".encode(),b"".join(z.read(n) for n in z.namelist() if n.endswith(".xml")))
        slides = Presentation(self.deck).slides
        self.assertEqual(len(slides),3)
        agenda = slides[1].shapes
        self.assertEqual([q.text for q in agenda if q.name=="Title"], ["目录"])
        self.assertEqual([q.text for q in agenda if q.name=="Agenda item"], ["绿地分布","调查结论"])
        self.assertTrue(any(q.name=="主图" and q.left==0 for q in agenda))

    def test_agenda_order(self):
        for script in ("styles.py", "sdust.py"):
            prefix = ["plan","01"] if script=="styles.py" else ["plan"]
            for n,(requested,expected) in enumerate([
                (["cover","explain","compare"],["cover","agenda","explain","compare"]),
                (["cover","explain","agenda","agenda"],["cover","agenda","explain"]),
                (["cover"],["cover"]),
                (["explain","compare"],["explain","compare"]),
                (["cover","explain","--no-agenda"],["cover","explain"]),
            ]):
                path = self.dir/f"{script}{n}.json"
                self.cli(script,*prefix,path,*requested)
                pages = json.loads(path.read_text(encoding="utf8"))
                self.assertEqual([p["layout"] for p in pages],expected)

    def test_existing_plan_keeps_authored_order(self):
        self.plan_for()
        pages = json.loads(self.plan.read_text(encoding="utf8"))
        del pages[1]
        self.plan.write_text(json.dumps(pages),encoding="utf8")
        with self.assertRaises(subprocess.CalledProcessError):
            self.cli("styles.py","build",self.plan,self.deck)
        self.cli("styles.py","build",self.plan,self.deck,"--no-agenda")
        self.assertEqual(len(Presentation(self.deck).slides),2)

    def test_school(self):
        self.plan_for("07")
        logo = self.dir/"校徽 色样.png"
        Image.new("RGB",(64,32),(12,115,66)).save(logo)
        self.cli("styles.py","build",self.plan,self.deck,"--logo",logo,"--school","示例大学","--font","黑体")
        self.cli("check.py",self.deck,"--plan",self.plan,"--no-notes","--no-page-numbers")
        slides = Presentation(self.deck).slides
        for slide in slides:
            marks = [s for s in slide.shapes if s.name=="School logo"]
            self.assertEqual(len(marks),1)
            self.assertAlmostEqual(marks[0].width/marks[0].height,2,places=3)
            self.assertIn('typeface="黑体"',slide._element.xml)
        self.assertIn("示例大学",slides[0]._element.xml)
        self.assertIn('val="127242"',slides[0]._element.xml)
        other = self.dir/"cover.pptx"
        self.cli("styles.py","build",self.plan,other,"--logo",logo,"--cover-only","--primary","562056","--notes")
        self.cli("check.py",other,"--plan",self.plan,"--notes","--no-page-numbers")
        slides = Presentation(other).slides
        self.assertIn('val="562056"',slides[0]._element.xml)
        self.assertNotIn("School logo",slides[1]._element.xml)

    def test_legacy_template(self):
        self.cli("sdust.py","plan",self.plan,"summary","results","summary")
        pages = json.loads(self.plan.read_text(encoding="utf8"))
        for j,page in enumerate(pages):
            page["images"]={"主图":f"figure{j}.png"}
            page["text"]={k:k for k in page["text"]}
            if "chart" in page:
                page["chart"]={"name":"示例","categories":["甲","乙"],"values":[8,6]}
        self.plan.write_text(json.dumps(pages),encoding="utf8")
        self.cli("sdust.py","build",self.plan,self.deck)
        self.cli("check.py",self.deck,"--sdust","--plan",self.plan,"--no-notes","--no-page-numbers")
        self.assertEqual(len(Presentation(self.deck).slides),3)


    def test_missing_content(self):
        self.plan_for()
        pages=json.loads(self.plan.read_text(encoding="utf8"))
        pages[1]["images"]={}
        self.plan.write_text(json.dumps(pages),encoding="utf8")
        with self.assertRaises(subprocess.CalledProcessError):
            self.cli("styles.py","build",self.plan,self.deck)
        self.assertFalse(self.deck.exists())

    def test_dense_columns(self):
        self.plan_for()
        pages=json.loads(self.plan.read_text(encoding="utf8"))
        pages[2].update(columns=3,composition="G19")
        self.plan.write_text(json.dumps(pages),encoding="utf8")
        self.cli("styles.py","build",self.plan,self.deck)
        from pptx.enum.text import PP_ALIGN
        slide=Presentation(self.deck).slides[2]
        bodies=[q for q in slide.shapes if q.has_text_frame and q.text.startswith("说明")]
        self.assertEqual(len({q.left for q in bodies}),3)
        self.assertTrue(all(q.text_frame.paragraphs[0].alignment==PP_ALIGN.LEFT for q in bodies))
