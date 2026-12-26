"""Optional SDUST template. CLI and image paths follow the generic builder."""
import argparse
from copy import deepcopy
import json
import re
from pathlib import Path
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

import design
import arrange
from styles import require, validate_chart

BASE = Path(__file__).resolve().parents[1]/"assets"/"sdust-red-blue.pptx"
LAYOUTS = "cover agenda explain formula flow compare results limits summary refs".split()
MARK = re.compile(r"〔([^〔〕\n]+)〕|§")
OPTIONAL = {"汇报人或小组分工","日期","英文标题或副题","应用范围","核心方法"}


def model(slide,layout):
    text,images = {},{}
    item = dict(layout=layout,text=text,images=images,image_sources={},sources=[])
    for q in slide.shapes:
        if not q.has_text_frame:
            continue
        for m in MARK.finditer(q.text):
            k = m[1] or "章节号"
            if q.name=="Data slot":
                item["chart"] = dict(name="",categories=[],values=[])
            elif q.name=="Image slot":
                images[k] = ""
            elif not (layout=="agenda" and (k=="章节号" or re.fullmatch(r"页\d",k))):
                text[k] = ""
    if layout in ("agenda","refs"):
        text["页标题"] = "目录" if layout=="agenda" else "参考文献"
    if not images:
        images["主图"]=""
    return item


def count_rows(layout,t):
    keys = ("章节","问题") if layout=="agenda" else ("作者","题名","出处")
    n = 0
    for j in range(1,7 if layout=="agenda" else 8):
        filled = [t.get(k+str(j),"").strip() for k in keys]
        if any(filled):
            require(all(filled) and j==n+1,"目录或文献需从第 1 项连续填齐")
            if layout=="agenda":
                for value in filled:
                    design.heading(value)
            n += 1
    require(n >= 1,"目录需要 1–6 项，文献需要 1–7 项")
    return n


def duplicate(prs,src):
    slide = prs.slides.add_slide(src.slide_layout)
    tree = slide.shapes._spTree
    for q in list(slide.shapes):
        tree.remove(q._element)
    for q in src.shapes:
        el = deepcopy(q._element)
        for blip in el.xpath(".//a:blip"):
            rid = qn("r:embed")
            part = src.part.related_part(blip.get(rid))
            blip.set(rid,slide.part.relate_to(part,src.part.rels[blip.get(rid)].reltype))
        tree.insert_element_before(el,"p:extLst")
    return slide


def populate(slide,item,folder,font,notes):
    layout,t,images = item["layout"],item["text"],item.get("images",{})
    spec = model(slide,layout)
    for k in ("页标题","本页要点","研究对象","核心方法","应用范围"):
        if t.get(k):
            design.heading(t[k])
    if layout!="cover":
        # Mask the old left-hand title band, leaving the section marker and logo exposed.
        patch=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,Pt(59),Pt(0),Pt(641),Pt(77))
        patch.fill.solid()
        patch.fill.fore_color.rgb=RGBColor.from_string("FFFFFF")
        patch.line.fill.background()
        patch.shadow.inherit=False
        for effect in patch._element.xpath("./p:style/a:effectRef"):
            effect.set("idx","0")
        design.divider(slide,77,"002060")
    legacy = {"章节号", *(f"页{j}" for j in range(1,7))} if layout=="agenda" else set()
    require(set(t)<=set(spec["text"])|legacy and all(isinstance(v,str) for v in t.values()),"文字字段错误")
    arrange.content_images(images,folder)
    extra=layout in ("summary","results")
    require((1<=len(images)<=4) if extra else set(images)==set(spec["images"]),"图片字段错误")
    count = count_rows(layout,t) if layout in ("agenda","refs") else 0
    if layout=="results":
        validate_chart(item["chart"])
    else:
        require("chart" not in item,"仅 results 接收数据图")
    for q in list(slide.shapes):
        if not q.has_text_frame:
            continue
        if layout=="agenda" and q.name=="Section":
            q._element.getparent().remove(q._element)
            continue
        if layout=="agenda" and q.left/9525<850 and 174.9<=q.top/9525<640:
            row = int((q.top/9525-174.9)//78)
            if row>=count or re.fullmatch(r"〔页\d〕",q.text):
                q._element.getparent().remove(q._element)
                continue
            q.top += int(9525*(6-count)*78/count*(row+.5))
        if q.name in ("Image slot","Data slot"):
            rect = tuple(v/12700 for v in (q.left,q.top,q.width,q.height))
            if q.name=="Data slot":
                design.chart(slide,rect,item["chart"],font,"002060","C00000","161616")
            else:
                k = MARK.search(q.text)[1]
                require(isinstance(images[k],str) and images[k].strip(),"缺少图片 "+k)
                x,y,w,h=rect
                if x<45:
                    x,w=0,x+w
                elif x+w>915:
                    w=960-x
                anchor="left" if x+w/2<=480 else "right"
                if layout=="cover":
                    anchor+="top"
                    h+=y
                    y=0
                qpic=design.picture(slide,(folder/images[k]).resolve(),(x,y,w,h),k,anchor)
                design.credit(qpic,item,k)
            q._element.getparent().remove(q._element)
            continue
        m = re.fullmatch(r"〔(?:作者|题名|出处)(\d)〕",q.text)
        if layout=="refs" and m and int(m[1])<=count:
            q.top += int(9525*(int(m[1])-1+.35)*(476/count-68))
        def value(match):
            k = match[1] or "章节号"
            v = t.get(k,"")
            require(v.strip() or (layout=="cover" and k in OPTIONAL) or
                    (layout=="refs" and m and int(m[1])>count),"缺少 "+k)
            return v
        for par in q.text_frame.paragraphs:
            for run in par.runs:
                run.text = MARK.sub(value,run.text)
        for el in q._element.xpath(".//a:latin | .//a:ea | .//a:cs"):
            el.set("typeface",font)
        if not q.text.strip():
            continue
        if q.name=="Title":
            if layout=="cover":
                q.left,q.width=Pt(16),Pt(928)
                design.divider(slide,(q.top+q.height)/12700+1,"002060",18,924)
            else:
                q.left,q.top,q.width,q.height=map(Pt,(222,3,516,69))
            q._element.getparent().append(q._element)
            size=design.fit_size(q.text,q.width/12700-10,q.height/12700,18,40 if layout=="cover" else 30)
            for par in q.text_frame.paragraphs:
                par.alignment=PP_ALIGN.CENTER
                for run in par.runs:
                    run.font.size=Pt(size)
                    if layout!="cover":
                        run.font.color.rgb=RGBColor.from_string("002060")
            continue
        if layout!="cover" and q.name!="Section":
            for par in q.text_frame.paragraphs:
                par.alignment=PP_ALIGN.LEFT
        if q.name=="Body":
            tf=q.text_frame
            width=(q.width-tf.margin_left-tf.margin_right)/12700
            height=(q.height-tf.margin_top-tf.margin_bottom)/12700
            size=design.fit_size(q.text,width,height,14,23)
            for par in tf.paragraphs:
                for run in par.runs:
                    run.font.size=Pt(size)
            design.emphasize(tf,item.get("emphasis",[]),"002060","C00000")
    if extra:
        # These two legacy layouts have no photo placeholders. Reserve a bottom image row.
        for q in list(slide.shapes):
            if q.top<Pt(120):
                continue
            q.top=Pt(120+(q.top/12700-120)*.70)
            q.height=int(q.height*.70)
            if q.has_text_frame:
                for par in q.text_frame.paragraphs:
                    for r in par.runs:
                        r.font.size=Pt(max(13,(r.font.size.pt if r.font.size else 18)*.82))
        step=966/len(images)
        for j,(key,file) in enumerate(images.items()):
            qpic=design.picture(slide,(folder/file).resolve(),(step*j,410,step-6,130),
                                key,"bottomleft" if j<len(images)/2 else "bottomright")
            design.credit(qpic,item,key)
    if notes:
        design.notes(slide,item)


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    sub = cli.add_subparsers(dest="cmd",required=True)
    plan = sub.add_parser("plan")
    plan.add_argument("output",type=Path)
    plan.add_argument("layouts",nargs="*")
    make = sub.add_parser("build")
    make.add_argument("plan",type=Path)
    make.add_argument("output",type=Path)
    design.options(make,campus=False)
    make.add_argument("--logo",type=Path,help="本次核实的山东科技大学官方标识 PNG/JPEG")
    for parser in (plan, make):
        parser.add_argument("--no-agenda", action="store_true", help="明确要求省略目录时使用")
    args = cli.parse_args()
    prs = Presentation(BASE)
    require(len(prs.slides)==len(LAYOUTS),"请核对底稿页数")
    src = dict(zip(LAYOUTS,prs.slides))
    if args.cmd=="plan":
        layouts = arrange.plan_layouts(args.layouts or LAYOUTS, args.no_agenda)
        require(layouts and all(k in src for k in layouts), "请至少选择一页，支持的版式为 "+" ".join(LAYOUTS))
        pages = [model(src[k],k) for k in layouts]
        with args.output.open("x",encoding="utf8") as out:
            json.dump(pages,out,ensure_ascii=False,indent=2)
        return
    pages = json.loads(args.plan.read_text(encoding="utf-8-sig"))
    require(isinstance(pages,list) and pages,"至少需要一页")
    arrange.check_agenda(pages, args.no_agenda)
    require(args.output.suffix.lower()==".pptx","请使用 .pptx")
    originals = list(prs.slides._sldIdLst)
    if args.logo:
        # Earlier installations may have an emblem on both the cover and the layout.
        for owner in [src["cover"], *prs.slide_layouts]:
            for q in list(owner.shapes):
                if q.name=="山东科技大学校徽":
                    rid=q._element.xpath(".//a:blip")[0].get(qn("r:embed"))
                    q._element.getparent().remove(q._element)
                    owner.part.drop_rel(rid)
    for i,item in enumerate(pages,1):
        try:
            slide=duplicate(prs,src[item["layout"]])
            if args.logo:
                arrange.content_images(item["images"],args.plan.parent,args.logo)
                rect=(339,139,282,75) if item["layout"]=="cover" else (740,18,200,57)
                design.picture(slide,args.logo.resolve(strict=True),rect,"School logo","center")
            populate(slide,item,args.plan.parent,args.font,args.notes)
        except Exception as e:
            raise ValueError(f"第 {i} 页 {e}") from e
    for entry in originals:
        prs.part.drop_rel(entry.rId)
        prs.slides._sldIdLst.remove(entry)
    with args.output.open("xb") as out:
        prs.save(out)


if __name__=="__main__":
    try:
        main()
    except (ValueError,KeyError,OSError,TypeError) as exc:
        raise SystemExit(str(exc))
