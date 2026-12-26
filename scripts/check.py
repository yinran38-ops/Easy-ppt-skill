"""Check PPTX files without Office. Optional new-file formatting for draft.mjs chart sheets only."""
import argparse
from collections import Counter
from io import BytesIO
import json
from pathlib import Path
import posixpath
import re
import sys
from urllib.parse import unquote
import xml.etree.ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED, BadZipFile

NS = dict(p="http://schemas.openxmlformats.org/presentationml/2006/main",
          a="http://schemas.openxmlformats.org/drawingml/2006/main",
          c="http://schemas.openxmlformats.org/drawingml/2006/chart",
          r="http://schemas.openxmlformats.org/officeDocument/2006/relationships",
          x="http://schemas.openxmlformats.org/spreadsheetml/2006/main")
for key, value in NS.items():
    ET.register_namespace(key, value)
RID = "{%s}id" % NS["r"]
X = "{%s}" % NS["x"]
HERE = Path(__file__).resolve().parent.parent
PRES = "ppt/presentation.xml"
VARIABLE = re.compile(r"\{\{[^{}\r\n]+?\}\}")
FOOTER = re.compile(r"^(?:引文|图源|[图数据资料图片]*来源|参考文献|参考资料|Sources?|References?)\s*[:：]|\b(?:doi|https?):|^\[\d+\]", re.I)

def norm(text):
    return "".join(text.split())

def lines(xml):
    return ["".join(t.text or "" for t in p.findall(".//a:t", NS)) for p in xml.findall(".//a:p", NS)]

def rels(z, part):
    parent, file = posixpath.split(part)
    name = posixpath.join(parent, "_rels", file+".rels")
    if name not in z.namelist():
        return {}
    return {r.get("Id"): (r.get("Type").rsplit("/",1)[1],
            posixpath.normpath(posixpath.join(parent, unquote(r.get("Target")))).lstrip("/"))
            for r in ET.fromstring(z.read(name)) if r.get("TargetMode") != "External"}

def targets(z, part, kind):
    return [path for typ,path in rels(z,part).values() if typ==kind]

def variables(z):
    seen = Counter()
    for part in z.namelist():
        if part.endswith(".xml") and part.startswith(("ppt/slides/","ppt/slideMasters/","ppt/slideLayouts/","ppt/notesSlides/")):
            for s in lines(ET.fromstring(z.read(part))):
                seen.update(VARIABLE.findall(s))
    return seen

def check_package(z, errors):
    bad=z.testzip()
    if bad:
        errors.append("压缩包损坏 "+bad)
    names=set(z.namelist())
    for name in names:
        if name.endswith(".rels"):
            directory, file=posixpath.split(name)
            parent=posixpath.dirname(directory)
            for r in ET.fromstring(z.read(name)):
                if r.get("TargetMode")=="External":
                    continue
                path=unquote(r.get("Target","").split("#")[0])
                if path and posixpath.normpath(posixpath.join(parent,path)).lstrip("/") not in names:
                    errors.append("断开的资源关系 "+name+" → "+path)
        elif name.endswith(".xml"):
            ET.fromstring(z.read(name))

def chart_sheet(raw, data, sources, format_new):
    """Verify the exact three-category chart snapshot before annotating outside its plotted range."""
    with ZipFile(BytesIO(raw)) as z:
        content={n:z.read(n) for n in z.namelist()}
    sheet_name="xl/worksheets/sheet1.xml"
    sheet=ET.fromstring(content[sheet_name])
    style=ET.fromstring(content["xl/styles.xml"])
    table=sheet.find("x:sheetData",NS)
    ss=["".join(v.itertext()) for v in ET.fromstring(content["xl/sharedStrings.xml"])]
    cells={}
    for c in sheet.findall(".//x:c",NS):
        v=c.findtext("x:v",default="",namespaces=NS)
        if c.get("t")=="s":
            v=ss[int(v)]
        if c.get("t")=="inlineStr":
            v="".join(c.itertext())
        cells[c.get("r")]=v
    if cells.get("B1")!=data["name"] or any(cells.get("A"+str(i))!=k or float(cells.get("B"+str(i),"nan"))!=v
            for i,(k,v) in enumerate(zip(data["categories"],data["values"]),2)):
        raise ValueError("原生图表工作表与计划数据不符")
    if not format_new:
        return None
    if not sources or "A1" in cells or sheet.findall(".//x:f",NS) or len(cells)!=1+len(data["values"])*2:
        raise ValueError("仅支持有来源、未经加工的内置工具图表，新数据表必须为空表头且无公式")
    for f in style.findall("x:fonts/x:font",NS):
        if f.find("x:name",NS) is None:
            ET.SubElement(f,X+"name",val="微软雅黑")
        if f.find("x:sz",NS) is None:
            ET.SubElement(f,X+"sz",val="11")
    def inline(row, ref, value):
        c=ET.Element(X+"c",r=ref,t="inlineStr")
        ET.SubElement(ET.SubElement(c,X+"is"),X+"t").text=value
        row.insert(0,c)
    inline(table.find("x:row[@r='1']",NS),"A1","方案")
    end=str(len(data["values"])+3)
    inline(ET.SubElement(table,X+"row",r=end),"A"+end,"Source: "+" | ".join(sources))
    dim=sheet.find("x:dimension",NS)
    if dim is not None:
        dim.set("ref","A1:B"+end)
    for key,obj in [(sheet_name,sheet),("xl/styles.xml",style)]:
        content[key]=ET.tostring(obj,encoding="utf-8",xml_declaration=True)
    buf=BytesIO()
    with ZipFile(buf,"w",ZIP_DEFLATED) as z:
        for k,v in content.items():
            z.writestr(k,v)
    return buf.getvalue()

def standard_page(s, width, err):
    """Check the editable objects emitted by Easy PPT, not arbitrary imported templates."""
    import design
    titles=[]
    rules=[]
    for shape in s.findall(".//p:sp", NS):
        name=shape.find("p:nvSpPr/p:cNvPr",NS)
        xf=shape.find("p:spPr/a:xfrm",NS)
        if name is None or xf is None:
            continue
        label=name.get("name")
        if label not in ("Title","Title divider"):
            continue
        off, ext=xf.find("a:off",NS),xf.find("a:ext",NS)
        if off is None or ext is None:
            continue
        x,y,w,h=int(off.get("x")),int(off.get("y")),int(ext.get("cx")),int(ext.get("cy"))
        if label=="Title divider":
            rules.append((y,w))
            continue
        titles.append((y,h))
        if abs(2*x+w-width)>25400 or any(p.get("algn")!="ctr" for p in shape.findall(".//a:p/a:pPr",NS)):
            err("主标题应相对全页居中")
        value="".join(lines(shape)).strip()
        if not value:
            err("主标题为空")
        try:
            design.heading(value)
        except ValueError:
            err("主标题应改成陈述句或主题短语")
    if len(titles)!=1:
        err("需有一个可编辑主标题")
    elif not any(titles[0][0]+titles[0][1]-12700<=y<=titles[0][0]+titles[0][1]+24*12700
                 and w>=width*.65 for y,w in rules):
        err("标题下方缺少通栏分隔线")
    for cell in s.findall(".//a:tbl/a:tr/a:tc",NS):
        fill=cell.find("a:tcPr/a:solidFill/a:srgbClr",NS)
        if fill is None or fill.get("val","").upper()!="FFFFFF":
            err("表格所有单元格应显式使用纯白底色")
            break


def audit(args):
    errors,attention,summary,updates=[],[],[],{}
    plan=json.loads(args.plan.read_text(encoding="utf-8-sig")) if args.plan else None
    if args.standard and plan and not args.no_agenda:
        import arrange
        try:
            arrange.check_agenda(plan)
        except ValueError as exc:
            errors.append(str(exc))
    with ZipFile(args.deck) as z:
        check_package(z,errors)
        root=ET.fromstring(z.read(PRES))
        rel=rels(z,PRES)
        slides=[rel[i.get(RID)][1] for i in root.findall("p:sldIdLst/p:sldId",NS)]
        size=root.find("p:sldSz",NS)
        height=int(size.get("cy"))
        width=int(size.get("cx"))
        if not slides or any(n is not None and len(slides)!=n for n in (args.pages,len(plan) if plan is not None else None)):
            errors.append("总页数与要求不符")
        if args.sdust:
            with ZipFile(HERE/"assets/sdust-red-blue.pptx") as tpl:
                slots={token for p in tpl.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml",p)
                       for t in lines(ET.fromstring(tpl.read(p))) for token in re.findall("〔[^〔〕]+〕",t)}
            if (size.get("cx"),size.get("cy"))!=("12192000","6858000"):
                errors.append("山科大模板画布尺寸变化")
            logo_path=args.logo or HERE/"assets/sdust-logo.png"
            logo=logo_path.read_bytes() if logo_path.is_file() else None
            marks={name for name in z.namelist() if logo and name.startswith("ppt/media/") and z.getinfo(name).file_size==len(logo) and z.read(name)==logo}
        found=variables(z)
        if args.source:
            with ZipFile(args.source) as src:
                missing=variables(src)-found
                if missing:
                    errors.append("缺少双花括号变量 "+str(dict(missing)))
        if args.keep:
            for key in args.keep:
                if key not in found:
                    errors.append("缺少变量 "+key)
        for i,part in enumerate(slides,1):
            def err(message):
                errors.append(f"第{i}页 {message}")
            s=ET.fromstring(z.read(part))
            full="\n".join(lines(s))
            sp=s.findall(".//p:sp",NS)
            note="\n".join("\n".join(lines(ET.fromstring(z.read(n)))) for n in targets(z,part,"notesSlide"))
            drawings=len(s.findall(".//p:pic",NS))
            logo_count=len(s.findall(".//p:pic/p:nvPicPr/p:cNvPr[@name='School logo']",NS))
            if args.standard:
                standard_page(s,width,err)
                if plan and i<=len(plan):
                    item=plan[i-1]
                    if any(not item.get("image_sources",{}).get(k,"").strip() for k in item.get("images",{})):
                        err("计划缺少逐图来源 image_sources")
                    if item.get("layout")=="table":
                        actual=[[norm("".join(lines(cell))) for cell in row.findall("a:tc",NS)]
                                for row in s.findall(".//a:tbl/a:tr",NS)]
                        if actual!=[[norm(v) for v in row] for row in item["table"]]:
                            err("表格数据或顺序与计划不符")
            if args.branding:
                if logo_count!=int(args.branding=="all" or (args.branding=="cover" and i==1)):
                    err("校徽数量或范围与 --branding 不一致")
            if args.content_images or args.standard or plan is not None:
                unique=set()
                links=rels(z,part)
                for pic in s.findall(".//p:pic",NS):
                    nv=pic.find("p:nvPicPr/p:cNvPr",NS)
                    name=nv.get("name","").lower() if nv is not None else ""
                    if name in ("school logo","logo","校徽","学校标识","装饰图","背景"):
                        continue
                    blip=pic.find(".//a:blip",NS)
                    if blip is None:
                        continue
                    path=links.get(blip.get("{%s}embed"%NS["r"]),(None,None))[1]
                    if path and path in z.namelist() and not (args.sdust and path in marks):
                        unique.add(path)
                if not unique:
                    err("缺少内容图，请补充相关的文献原图、项目图片或标注清楚的示意图")
            if args.no_notes and note.strip():
                err("包含非空讲者备注")
            if args.no_page_numbers:
                if s.findall(".//a:fld[@type='slidenum']",NS) or s.findall(".//p:ph[@type='sldNum']",NS):
                    err("包含页码字段")
                for shape in sp:
                    xy=shape.find("p:spPr/a:xfrm/a:off",NS)
                    if xy is not None and int(xy.get("x","0"))>.78*width and int(xy.get("y","0"))>.87*height:
                        if re.fullmatch(r"\s*\d+(?:\s*/\s*\d+)?\s*","".join(lines(shape))):
                            err("发现疑似右下角页码")
            charts=targets(z,part,"chart")
            titles=[]
            for sh in sp:
                nv=sh.find("p:nvSpPr/p:cNvPr",NS)
                label=nv.get("name","") if nv is not None else ""
                val="".join(lines(sh))
                if label=="Title" or sh.find(".//p:ph[@type='title']",NS) is not None:
                    titles.append(val)
                off=sh.find("p:spPr/a:xfrm/a:off",NS)
                if i<len(slides) and off is not None and int(off.get("y","0"))>0.78*height and FOOTER.search(val.strip()):
                    attention.append(f"第{i}页疑似页脚引用 {val[:44]}")
                if args.sdust and (label in ("Image slot","Data slot","Unused agenda row") or val=="§" or
                                   (slots.intersection(re.findall("〔[^〔〕]+〕", val)) and not re.fullmatch(r"\{\{.+\}\}", val))):
                    err("模板提示未清除 "+val[:30])
            if args.sdust:
                chain=[part]+targets(z,part,"slideLayout")
                chain+=[t for lay in chain[1:] for t in targets(z,lay,"slideMaster")]
                def logo_in(owner):
                    links=rels(z,owner)
                    return any(links.get(b.get("{%s}embed"%NS["r"]),(None,None))[1] in marks
                               for b in ET.fromstring(z.read(owner)).findall(".//a:blip",NS))
                if logo and not any(logo_in(owner) for owner in chain):
                    attention.append(f"第{i}页未找到原始校徽，检查压缩或替换")
            if args.notes and not note.strip():
                err("缺少备注")
            if args.refs and i==len(slides):
                if "参考文献" not in full and "references" not in full.lower():
                    err("末页未见参考文献标题")
                if len(set(re.findall(r"(?m)^\s*[\[［](\d+)[\]］]",full)))<args.refs:
                    err("编号文献不足，检查 [1] 形式和数量")
            if plan is not None and i<=len(plan):
                record=plan[i-1]
                for detail in record.get("agenda_details",[]):
                    if norm(detail) not in norm(full):
                        err("目录说明未按计划保留")
                for k,v in record["text"].items():
                    if v and norm(v) not in norm(full):
                        err("文字未按计划保留 "+k)
                for field in (("cues","sources") if args.notes or note.strip() else ()):
                    for value in record.get(field,[]):
                        if norm(value) not in norm(note):
                            err("缺少讲解或来源 "+value[:36])
                # Only the original SDUST cover includes a separate built-in logo.
                if args.sdust and not logo_count:
                    logo_count += int(record["layout"]=="cover" and bool(marks))
                if drawings<len(record.get("images",{}))+logo_count:
                    err("配图数量不足")
                if "chart" in record:
                    if len(charts)!=1:
                        err("原生图表数量不符")
                    else:
                        data=record["chart"]
                        doc=ET.fromstring(z.read(charts[0]))
                        for tag,field,cast in [('cat','categories',str),('val','values',float)]:
                            actual=[cast(x.text) for x in doc.findall(".//c:ser/c:"+tag+"//c:pt/c:v",NS)]
                            if actual!=data[field]:
                                err("图表分类或数值与计划不符")
                        sheets=targets(z,charts[0],"package")
                        if len(sheets)!=1:
                            err("图表缺少内嵌工作表")
                        else:
                            content=chart_sheet(z.read(sheets[0]),data,record.get("sources"),args.chart_copy)
                            if content:
                                updates[sheets[0]]=content
            summary.append({"page":i,"title":max(titles,key=len,default="")[:50],"images":drawings,"charts":len(charts),"notes":bool(note.strip())})
        if args.chart_copy and not errors:
            if not updates:
                errors.append("无可处理的配套图表，请省略 --chart-copy")
            else:
                with ZipFile(args.chart_copy,"x",ZIP_DEFLATED) as dest:
                    for n in z.namelist():
                        dest.writestr(n,updates[n] if n in updates else z.read(n))
    print(json.dumps(dict(pages=len(summary),variables=dict(found),errors=errors,review=attention,slides=summary),ensure_ascii=False,indent=2))
    return 1 if errors else 0

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("deck",type=Path)
    p.add_argument("--source",type=Path,help="compare literal double-brace variables in an earlier deck")
    p.add_argument("--plan",type=Path,help="verify slide content and chart data against the JSON plan")
    p.add_argument("--chart-copy",type=Path,help="new draft only, annotate previously blank embedded chart sheets")
    p.add_argument("--pages",type=int)
    p.add_argument("--refs",type=int,help="minimum numbered sources on the final slide")
    p.add_argument("--keep",action="append")
    mode=p.add_mutually_exclusive_group()
    mode.add_argument("--notes",action="store_true",help="require nonempty notes on every page")
    mode.add_argument("--no-notes",action="store_true",help="reject nonempty notes")
    p.add_argument("--content-images",action="store_true",help="require at least one embedded content picture per slide")
    p.add_argument("--no-page-numbers",action="store_true",help="check slide fields and lower-right numbers")
    p.add_argument("--sdust",action="store_true",help="check supplied logo, size and unfilled SDUST slots")
    p.add_argument("--logo",type=Path,help="local SDUST logo for byte comparison with --sdust")
    p.add_argument("--standard",action="store_true",help="audit Easy PPT titles, rules, image sources and white tables")
    p.add_argument("--no-agenda",action="store_true",help="agenda intentionally omitted in --standard mode")
    p.add_argument("--branding",choices=["none","cover","all"],help="check placement of script-generated school logos")
    params=p.parse_args()
    if params.logo and (not params.sdust or not params.logo.is_file()):
        p.error("--logo requires --sdust and an existing logo file")
    if params.chart_copy and (not params.plan or params.chart_copy.suffix.lower()!=".pptx"):
        p.error("--chart-copy requires --plan and a new .pptx")
    try:
        sys.exit(audit(params))
    except (BadZipFile,OSError,KeyError,ValueError,ET.ParseError,TypeError,AttributeError) as exc:
        sys.exit(f"检查中断 {exc}")
