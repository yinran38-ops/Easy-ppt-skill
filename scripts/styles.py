"""Build editable slides from numbered design profiles and a fresh project plan."""
import argparse
import json
import math
from pathlib import Path
from typing import NamedTuple

import design
import arrange


class Style(NamedTuple):
    name: str
    main: str
    accent: str
    cover: str
    header: str
    grid: str
    use: str


# Only design tokens. No dependency on, or import of, the reference presentations.
STYLES = {f"{i:02}": Style(*row) for i, row in enumerate([
    ("湖蓝横幅", "005097", "227EAC", "band", "tab", "columns", "长篇课程、分章讲解"),
    ("藏蓝双红线", "002060", "C00000", "wings", "rule", "blocks", "简短答辩、方案比选"),
    ("深蓝细线", "002060", "95101D", "line", "rule", "rows", "技术原理、层级推导"),
    ("深蓝底栏", "145396", "C00000", "line", "footer", "blocks", "课堂讲解、双向比较"),
    ("朱红竖标", "B30D0E", "740000", "corner", "mark", "rows", "人文主题、案例叙述"),
    ("墨黑朱红", "740000", "DA3736", "ink", "dark", "columns", "影像展示、舞台演讲"),
    ("蓝金横幅", "004E95", "FAA519", "gold", "line", "blocks", "正式汇报、重点成果"),
    ("钴蓝双图", "145396", "C00000", "pair", "footer", "columns", "图解原理、并列案例"),
    ("靛蓝图带", "000064", "145396", "pair", "strip", "blocks", "连续观测、过程展示"),
    ("蓝橙对照", "004E95", "ED7D31", "gold", "line", "bands", "实验对照、分组结果"),
    ("酒红细标", "002060", "95101D", "wings", "rule", "rows", "文献精读、逐条论证"),
    ("藏蓝红题", "002060", "C00000", "line", "rule", "lead", "机制分析、结论突出"),
    ("蓝红分行", "145396", "95101D", "pair", "footer", "rows", "多阶段任务、教学步骤"),
    ("绛红图阵", "95101D", "003399", "line", "rule", "blocks", "多图证据、专题展示"),
    ("深蓝松绿", "002060", "287D35", "four", "footer", "columns", "多场景应用、分类比较"),
    ("亮蓝金线", "034C9C", "FFA405", "cap", "tab", "rows", "开题、研究路线"),
    ("靛青半幅", "112C73", "FFA405", "half", "tab", "blocks", "项目介绍、主图讲解"),
    ("红线三列", "002060", "C00000", "wings", "footer", "columns", "三类样本、应用对比"),
    ("海军蓝留白", "002060", "95101D", "left", "footer", "rows", "研究进展、顺序推演"),
    ("蓝金纵轴", "034C9C", "FFA405", "cap", "axis", "timeline", "里程碑、实验进度"),
    ("天蓝分节", "004E95", "397FB8", "band", "axis", "rows", "系列讲座、分节综述"),
    ("宝蓝红矩阵", "073697", "C00000", "band", "rule", "matrix", "指标对照、方案决策"),
    ("蓝红四图", "002060", "C00000", "four", "rule", "rows", "实地调研、观察记录"),
], 1)}

LAYOUTS = ("cover", "agenda", "section", "explain", "compare", "flow", "summary", "results", "refs", "table")
WHITE, INK, MUTE, HAIR = "FFFFFF", "192B40", "465A70", "CFDAE5"


def require(ok, message):
    if not ok:
        raise ValueError(message)


def key(value):
    k = str(value).zfill(2)
    require(k in STYLES, "风格编号应为 01 至 23")
    return k


def fields(layout):
    if layout == "cover":
        return ["标题", "副题", "场合", "署名", "日期"]
    if layout == "table":
        return ["页标题","结论"]
    if layout == "section":
        return ["章节号", "页标题", "副题"]
    if layout in ("agenda", "refs"):
        return ["页标题"] + [f"条目{i}" for i in range(1, 7)]
    if layout in ("results", "explain"):
        return ["页标题", "小标题", "说明", "结论"]
    n = {"compare": 2, "flow": 4, "summary": 3}[layout]
    return ["页标题"] + [f"{v}{i}" for i in range(1, n+1) for v in ("要点", "说明")] + ["结论"]


def page(style, layout):
    text = dict.fromkeys(fields(layout), "")
    if layout == "agenda":
        text["页标题"] = "目录"
    if layout == "refs":
        text["页标题"] = "参考文献"
    item = dict(style=style, layout=layout, text=text, images={"主图":""}, image_sources={}, emphasis=[], sources=[])
    if key(style) == "14" and layout in ("cover", "table"):
        item["composition"] = "defense"
    if layout == "agenda":
        item["columns"] = "auto"
        item["agenda_details"] = []
    if layout=="table":
        item["table"]=[["","",""],["","",""]]
    if layout in ("summary","flow","compare","explain"):
        item["composition"]="auto"
        item["columns"]="auto"
    if layout == "results":
        item["chart"] = dict(name="", categories=[], values=[])
    return item


def validate_chart(c):
    cats, vals = c["categories"], c["values"]
    require(isinstance(c["name"], str) and c["name"].strip() and isinstance(cats, list)
            and isinstance(vals, list) and len(cats) == len(vals) > 0
            and all(isinstance(x, str) and x.strip() for x in cats)
            and all(type(v) in (float, int) and math.isfinite(v) for v in vals), "检查指标名、分类及有限数值")


def validate(item):
    layout = item["layout"]
    require(layout in LAYOUTS, "未知版式")
    allowed = set(fields(layout))
    t = item["text"]
    require(set(t) <= allowed and all(isinstance(v, str) for v in t.values()), "文字字段或类型错误")
    optional = {"副题", "署名", "日期", "场合"}
    if layout in ("cover","table"):
        require(item.get("composition","auto") in ("auto","defense"),"封面、表格页仅支持 auto 或 defense")
    if layout in ("summary", "flow", "compare", "table"):
        optional.add("结论")
    for k in allowed - optional:
        if not k.startswith("条目"):
            require(t.get(k, "").strip(), "缺少"+k)
    if layout in ("agenda", "refs"):
        entries = [i for i in range(1, 7) if t.get(f"条目{i}", "").strip()]
        require(entries and entries == list(range(1, len(entries)+1)), "条目请从 1 连续填写")
        if layout == "agenda":
            details=item.get("agenda_details",[])
            require(isinstance(details,list) and (not details or len(details)==len(entries))
                    and all(isinstance(v,str) and v.strip() for v in details),"目录说明需按条目顺序全部填齐，或留空数组")
            for i in entries:
                design.heading(t[f"条目{i}"])
    images = item.get("images", {})
    for k in ("标题","页标题","小标题"):
        if k in t:
            design.heading(t[k])
    terms=item.get("emphasis",[])
    require(isinstance(terms,list) and all(isinstance(v,str) and v.strip() for v in terms),"强调词须为字符串数组")
    require(isinstance(images,dict) and 1<=len(images)<=4 and
            all(isinstance(v,str) and v.strip() for v in images.values()),"每页必须提供 1–4 张本地图片，路径不可留空")
    crops=item.get("image_boxes",{})
    require(isinstance(crops,dict) and set(crops)<=set(images),"image_boxes 的键应对应图片名称")
    for box in crops.values():
        require(isinstance(box,list) and len(box)==4 and all(type(x) in (int,float) for x in box)
                and 0<=box[0]<box[2]<=1 and 0<=box[1]<box[3]<=1,"分图框需填写 [左,上,右,下]，范围为 0 到 1")
    for k in t:
        if k.startswith("要点"):
            design.heading(t[k])
    if item.get("columns","auto") not in ("auto",1,2,3):
        raise ValueError("columns 应为 auto 或 1–3")
    for mapping in ("image_sources","image_captions"):
        labels=item.get(mapping,{})
        require(isinstance(labels,dict) and set(labels)<=set(images) and
                all(isinstance(v,str) for v in labels.values()),mapping+" 的键须与图片名称对应")
    if layout=="table":
        rows=item.get("table")
        require(isinstance(rows,list) and len(rows)>=2 and isinstance(rows[0],list) and rows[0]
                and all(isinstance(row,list) and len(row)==len(rows[0]) and
                        all(isinstance(v,str) for v in row) for row in rows),"表格需含表头及等列数的文字行")
    else:
        require("table" not in item,"请使用 table 版式添加表格")
    for k in ("cues", "sources"):
        values = item.get(k, [])
        require(isinstance(values, list) and all(isinstance(v, str) and v.strip() for v in values), "备注需用字符串数组")
    if layout == "results":
        validate_chart(item["chart"])
    else:
        require("chart" not in item, "仅 results 接收数据图")


def render(prs, item, folder, font, brand=None, notes=False):
    from pptx.util import Pt
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
    from pptx.dml.color import RGBColor
    from pptx.oxml.xmlchemy import OxmlElement

    validate(item)
    s = STYLES[key(item["style"])]
    lay, t, pics = item["layout"], item["text"], item.get("images", {})
    arrange.content_images(pics,folder,brand.logo if brand else None,item.get("image_boxes"))
    if brand and brand.cover_logo:
        arrange.content_images(pics,folder,brand.cover_logo,item.get("image_boxes"))
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rgb = RGBColor.from_string
    main, accent = (brand.main, brand.accent) if brand else (s.main, s.accent)
    dark = s.header == "dark" and lay != "cover"
    ink, muted, hair = (WHITE, "D9DDE3", "505055") if dark else (INK, MUTE, HAIR)
    def light_tint(value):
        return bytes(round(x*.45+140) for x in bytes.fromhex(value)).hex().upper()
    title = light_tint(main) if dark else main
    highlight = light_tint(accent) if dark else design.darken(accent)
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = rgb("171719" if dark else WHITE)

    def box(x, y, w, h, color):
        q = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *map(Pt, (x,y,w,h)))
        q.fill.solid()
        q.fill.fore_color.rgb = rgb(color)
        q.line.fill.background()
        q.shadow.inherit = False
        for effect in q._element.xpath("./p:style/a:effectRef"):
            effect.set("idx","0")

    def text(value, x, y, w, h, size, color=None, bold=False, align="left", name=None):
        if not value:
            return
        q = slide.shapes.add_textbox(*map(Pt, (x,y,w,h)))
        if name:
            q.name = name
        if name=="Title":
            size=design.fit_size(value,w,h,22,size)
        elif not value.isdigit():
            cap = min(26,size+5) if not bold else size+2
            size=design.fit_size(value,w,h,min(size,15 if not bold else 16),cap)
        tf = q.text_frame
        tf.margin_top = tf.margin_bottom = tf.margin_left = tf.margin_right = 0
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE if name in ("Title","Agenda item","Agenda number") or h<75 else MSO_ANCHOR.TOP
        for i, line in enumerate(value.split("\n")):
            p = tf.add_paragraph() if i else tf.paragraphs[0]
            p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
            p.space_after = p.space_before = Pt(0)
            r = p.add_run()
            r.text = line
            r.font.name, r.font.size, r.font.bold = font, Pt(size), bold
            r.font.color.rgb = rgb(color or ink)
            ea = OxmlElement("a:ea")
            ea.set("typeface", font)
            r._r.get_or_add_rPr().append(ea)

        if not bold and name!="Title" and (color or ink)==ink:
            design.emphasize(tf,item.get("emphasis",[]),title,highlight)

    keys=list(pics)
    if set(keys)=={"左图","右图"}:
        keys=["左图","右图"]
    elif "主图" in keys:
        keys.remove("主图")
        keys.insert(0,"主图")

    def image(k,x,y,w,h,anchor):
        caption=item.get("image_captions",{}).get(k,"")
        if caption:
            text(caption,x+5,y+h-24,w-10,23,14,muted)
            h-=26
        q=design.picture(slide,(folder/pics[k]).resolve(),(x,y,w,h),k,anchor,item.get("image_boxes",{}).get(k))
        design.credit(q,item,k)

    def strip(x,y,w,h,edge):
        # Outer pictures meet the slide edges. Inner pictures meet the same top/bottom edge.
        width=(w-6*(len(keys)-1))/len(keys)
        for j,k in enumerate(keys):
            anchor=edge+("left" if j==0 and (len(keys)>1 or x==0) else "right" if j==len(keys)-1 else "")
            image(k,x+j*(width+6),y,width,h,anchor)

    def emblem(x,y,w,h):
        use_cover = lay=="cover" and brand.cover_logo
        asset,light = (brand.cover_logo,brand.cover_light) if use_cover else (brand.logo,brand.light)
        box(x,y,w,h,main if light else WHITE)
        design.picture(slide,asset,(x+4,y+3,w-8,h-6),"School logo","center")

    if lay=="cover" and (item.get("composition")=="defense" or t.get("场合")):
        narrow = len(keys)==1 and arrange.aspect(item,folder,keys[0]) < 2.2
        meta="    ".join(v for v in (t.get("署名"),t.get("日期")) if v)
        event=t.get("场合","")
        sub=t.get("副题","")
        # Keep the title centered across the full canvas, below the logo/event row.
        top=52 if brand or event else 6
        title_h=60 if design.fit_size(t["标题"],920,60,22,38)>=30 else 98
        line=top+title_h
        depth=line+12+(42 if sub and not narrow else 0)+(36 if meta and not narrow else 0)
        if len(keys)==1 and not narrow:
            # Match the band to the figure if a small adjustment lets it fill both edges.
            fit=540-round(960/arrange.aspect(item,folder,keys[0]))
            if depth-15 <= fit <= depth+24:
                line+=fit-depth
                title_h+=fit-depth
                depth=fit
        box(0,0,960,depth,main)
        if brand:
            emblem(14,3,192,48)
            text(brand.school,214,6,257,40,16,WHITE,True)
        start=480 if brand and brand.school else 222 if brand else 20
        text(event,start,4,940-start,44,16,WHITE,True,"right")
        text(t["标题"],20,top,920,title_h,38,WHITE,True,"center","Title")
        design.divider(slide,line,WHITE,20,920)
        if narrow and (sub or meta):
            image(keys[0],398,depth,562,540-depth,"right")
            text(sub,18,depth+55,360,150,25,title,True)
            text(meta,18,depth+214,360,94,18,muted)
        else:
            text(sub,20,line+6,920,42,18,WHITE)
            text(meta,20,line+6+(42 if sub else 0),920,36,15,WHITE)
            strip(0,depth,960,540-depth,"bottom")
    elif lay=="cover":
        mode=s.cover
        band=mode in ("band","gold")
        if band:
            box(0,153,960,228,main)
        elif mode in ("cap","half","ink","corner"):
            box(0,0,960,151 if mode=="half" else 132,"171719" if mode=="ink" else main)
        elif mode=="wings":
            box(0,217,38,3,accent)
            box(922,217,38,3,accent)
        if brand:
            emblem(8,9,205,82)
            school_ink=WHITE if mode in ("cap","half","ink","corner") else main
            text(brand.school,8,92,205,39,17,school_ink,True,"center")
        start=222 if brand else 0
        strip(start,0,960-start,143,"top")
        color=WHITE if band else main
        text(t["标题"],42,160,876,118,43,color,True,"center","Title")
        design.divider(slide,286,WHITE if band else accent,36,888)
        text(t.get("副题"),18,298,924,68,22,WHITE if band else muted)
        meta="     ".join(v for v in (t.get("署名"),t.get("日期")) if v)
        text(meta,16,409,928,78,19,muted)
    else:
        logo=brand and not brand.cover_only
        inset=108 if logo and key(item["style"])=="14" else 144 if logo else 18
        text(t["页标题"],inset,2,960-2*inset,68,33,title,True,"center","Title")
        design.divider(slide,73,title)
        if logo:
            if inset==108:
                emblem(856,3,100,64)
            else:
                emblem(822,3,134,65)
        if lay=="section":
            text(t["章节号"],14,91,121,73,36,title,True)
            text(t.get("副题"),140,95,804,91,25,ink)
            strip(0,195,960,345,"bottom")
        elif lay=="agenda":
            arrange.agenda(item,folder,keys,image,strip,text,box,ink,highlight,hair)
        elif lay in ("refs","table"):
            side = (lay=="table" and item.get("composition")=="defense" and
                    len(keys)<=2 and len(item["table"][0])<=4)
            if side:
                step=456/len(keys)
                for j,k in enumerate(keys):
                    image(k,0,84+j*step,404,step-6,"left")
                x,width,end=422,524,532
            else:
                x,width,end=12,936,395
                strip(0,402,960,138,"bottom")
            if lay=="table":
                rows=item["table"]
                if t.get("结论"):
                    reserve=110 if side else 62
                    end-=reserve
                    text(t["结论"],x,end+3,width,reserve-6,20,highlight,True)
                table=slide.shapes.add_table(len(rows),len(rows[0]),Pt(x),Pt(88),
                                             Pt(width),Pt(end-96)).table
                if side and len(rows[0])>=3:
                    table.columns[0].width=Pt(width*.42)
                    for col in list(table.columns)[1:]:
                        col.width=Pt(width*.58/(len(rows[0])-1))
                for i,row in enumerate(rows):
                    for j,v in enumerate(row):
                        table.cell(i,j).text=v
                design.white_table(table,font,main)
                if side and len(rows[0])>=2:
                    for i,row in enumerate(table.rows):
                        for j,cell in enumerate(row.cells):
                            if j:
                                for p in cell.text_frame.paragraphs:
                                    p.alignment=PP_ALIGN.CENTER
                                    if i and j==len(rows[0])-1:
                                        for run in p.runs:
                                            run.font.bold=True
                                            run.font.color.rgb=rgb(design.darken(accent))
            else:
                entries=[t[f"条目{i}"] for i in range(1,7) if t.get(f"条目{i}","").strip()]
                gap=(end-84)/len(entries)
                for i,v in enumerate(entries):
                    y=84+i*gap
                    text(v,16,y,928,gap-4,17)
                    box(14,y+gap-2,932,1,hair)
        elif lay=="results":
            # Keep the chart and the evidence distinct, with a left-aligned reading column.
            right=s.grid=="rows"
            visual,copy=(422,16) if right else (0,555)
            strip(0,382,960,158,"bottom")
            design.chart(slide,(visual,85,538,286),item["chart"],font,
                         light_tint(main) if dark else main,
                         light_tint(accent) if dark else accent,ink)
            text(t["小标题"],copy,82,389,57,23,title,True)
            text(t["说明"],copy,146,389,139,20)
            text(t["结论"],copy,290,389,82,20,highlight,True)
        else:
            arrange.compose(item,folder,keys,image,text,box,title,highlight,ink,hair)
    if notes:
        design.notes(slide,item)


def build(pages, folder, output, *, font=None, brand=None, notes=False, no_agenda=False):
    from pptx import Presentation
    from pptx.util import Pt
    require(isinstance(pages,list) and pages, "计划应为非空页面数组")
    arrange.check_agenda(pages, no_agenda)
    require(output.suffix.lower()==".pptx", "输出需为 PPTX")
    if brand and (brand.cover_only or brand.school or brand.cover_logo):
        require(any(item["layout"]=="cover" for item in pages),"校名或封面标识需要 cover 页")
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    props = prs.core_properties
    props.author = props.last_modified_by = props.comments = ""
    for i,item in enumerate(pages,1):
        try:
            render(prs,item,folder,font or design.default_font(),brand,notes)
        except Exception as e:
            raise ValueError(f"第 {i} 页 {e}") from e
    with output.open("xb") as out:
        prs.save(out)


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    sub = cli.add_subparsers(dest="cmd",required=True)
    sub.add_parser("list")
    plan = sub.add_parser("plan")
    plan.add_argument("style",type=key)
    plan.add_argument("output",type=Path)
    plan.add_argument("layouts",nargs="*")
    make = sub.add_parser("build")
    make.add_argument("plan",type=Path)
    make.add_argument("output",type=Path)
    design.options(make)
    for parser in (plan, make):
        parser.add_argument("--no-agenda", action="store_true", help="明确要求省略目录时使用")
    args = cli.parse_args()
    if args.cmd=="list":
        for k,s in STYLES.items():
            print(k,s.name,s.main,s.accent,design.default_font(),s.use)
    elif args.cmd=="plan":
        layouts = arrange.plan_layouts(args.layouts or LAYOUTS, args.no_agenda)
        require(layouts, "至少需要一页")
        require(all(k in LAYOUTS for k in layouts),"可选版式 "+" ".join(LAYOUTS))
        pages = [page(args.style,k) for k in layouts]
        with args.output.open("x",encoding="utf8") as f:
            json.dump(pages,f,ensure_ascii=False,indent=2)
    else:
        build(json.loads(args.plan.read_text(encoding="utf-8-sig")),args.plan.parent,args.output,
              font=args.font,brand=design.branding(args),notes=args.notes,no_agenda=args.no_agenda)


if __name__ == "__main__":
    try:
        main()
    except (ValueError, KeyError, OSError, ImportError) as exc:
        raise SystemExit(str(exc))
