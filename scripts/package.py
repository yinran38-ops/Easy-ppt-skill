"""Build an installable release from reviewed files only. Never include project inputs."""
import argparse
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED, ZipInfo

from pptx import Presentation
from pptx.oxml.ns import qn

ROOT=Path(__file__).resolve().parents[1]
FILES="""README.md SKILL.md requirements.txt .gitignore agents/openai.yaml
assets/sdust-red-blue.pptx
references/styles.md references/layouts.md references/production.md references/gallery.html
scripts/arrange.py scripts/campus.py scripts/check.py scripts/design.py scripts/draft.mjs
scripts/figures.py scripts/package.py scripts/render.py scripts/sdust.py scripts/styles.py
tests/test_deck.py tests/test_campus.py tests/test_release.py""".split()


def clean_template(path):
    """The public template retains layout geometry. School artwork stays local."""
    prs=Presentation(path)
    removed=False
    for owner in [*prs.slides,*prs.slide_layouts]:
        for shape in list(owner.shapes):
            if shape.name=="山东科技大学校徽":
                rid=shape._element.xpath(".//a:blip")[0].get(qn("r:embed"))
                shape._element.getparent().remove(shape._element)
                owner.part.drop_rel(rid)
                removed=True
    buf=BytesIO()
    if removed:
        prs.save(buf)
        data=buf.getvalue()
    else:
        data=path.read_bytes()
    with ZipFile(BytesIO(data)) as z:
        for name in z.namelist():
            if name.startswith(("ppt/media/","ppt/embeddings/","ppt/comments/","docProps/thumbnail")):
                raise ValueError("底稿仍有非布局素材 "+name)
            if name.endswith(".rels") and b'TargetMode="External"' in z.read(name):
                raise ValueError("底稿仍有外链")
    return data


def build(output):
    payload=BytesIO()
    with ZipFile(payload,"w") as z:
        for name in sorted(FILES):
            p=ROOT/name
            if not p.resolve().is_relative_to(ROOT):
                raise ValueError(name)
            data=clean_template(p) if name.endswith(".pptx") else p.read_bytes()
            if name.endswith((".py",".md",".yaml",".mjs",".html",".txt")):
                data=data.decode("utf-8-sig").replace("\r\n","\n").encode("utf8")
            info=ZipInfo("easy-ppt-skill/"+name)
            info.external_attr=0o100644 << 16
            z.writestr(info,data,compress_type=ZIP_DEFLATED,compresslevel=9)
    with ZipFile(payload) as z:
        if z.testzip():
            raise ValueError("压缩包校验失败")
    with output.open("xb") as f:
        f.write(payload.getvalue())
    print(f"{output}  ({len(FILES)} files)")


if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output",type=Path,help="new .zip path")
    args=parser.parse_args()
    if args.output.suffix.lower()!=".zip":
        parser.error("output must end in .zip")
    build(args.output)
