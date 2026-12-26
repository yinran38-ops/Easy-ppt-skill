from pathlib import Path
from io import BytesIO
import sys
import tempfile
import unittest

from PIL import Image
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[1]/"scripts"))
import campus
import styles
import design


class CampusTests(unittest.TestCase):
    def test_candidate_links(self):
        page = campus.Candidates("https://college.example/about/identity")
        page.feed('<img src="../a.jpg" alt="校徽"><img src="/banner.jpg"><img data-src="/logo.png?v=2"><a href="file:///logo.jpg">')
        self.assertEqual(set(page.matches), {"https://college.example/a.jpg", "https://college.example/logo.png?v=2"})

    def test_official_variants(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            mark, cover, figure = [folder/name for name in ("seal.png","cover.png","figure.png")]
            for path, size, color in [(mark,(70,70),"red"), (cover,(240,55),"navy"), (figure,(340,220),"green")]:
                buf = BytesIO()
                Image.new("RGB",size,color).save(buf,"PNG")
                campus.save_image(buf.getvalue(),path)
            with self.assertRaises(FileExistsError):
                campus.save_image(buf.getvalue(),mark)
            with self.assertRaises(OSError):
                campus.save_image(b"<html>Error</html>",folder/"error.png")
            pages = [styles.page("01", key) for key in ("cover","agenda","explain")]
            pages[0]["text"]["标题"]="项目研究"
            pages[1]["text"]["条目1"]="研究结果"
            pages[2]["text"].update(页标题="研究结果",小标题="试验",说明="对照试验",结论="结论")
            for page in pages:
                page["images"]={"主图":figure.name}
            brand=design.Brand(mark,"","610909","003366",False,False,cover)
            out=folder/"deck.pptx"
            styles.build(pages,folder,out,brand=brand)
            for i,slide in enumerate(Presentation(out).slides):
                images=[q.image.blob for q in slide.shapes if q.name=="School logo"]
                self.assertEqual(images,[(mark if i else cover).read_bytes()])
