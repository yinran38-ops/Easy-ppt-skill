"""Extract candidate figures from local papers, or export an exact PDF figure region."""
import argparse
import json
from pathlib import Path
import re
import posixpath
from zipfile import ZipFile, BadZipFile
from xml.etree import ElementTree as ET
from urllib.parse import unquote


def word_images(args):
    """Export only embedded main-body raster images, in reading order."""
    ns={"w":"http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "a":"http://schemas.openxmlformats.org/drawingml/2006/main",
        "r":"http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "v":"urn:schemas-microsoft-com:vml"}
    with ZipFile(args.pdf) as doc:
        rels=ET.fromstring(doc.read("word/_rels/document.xml.rels"))
        paths={r.get("Id"):posixpath.normpath(posixpath.join("word",unquote(r.get("Target")))).lstrip("/")
               for r in rels if r.get("Type","").endswith("/image") and r.get("TargetMode")!="External"}
        body=ET.fromstring(doc.read("word/document.xml")).find("w:body",ns)
        rows=body.findall(".//w:p",ns)
        labels=[]
        for p in rows:
            value="".join(t.text or "" for t in p.findall(".//w:t",ns)).strip()
            label=re.match(r"^(?:fig(?:ure)?[. ]*|图\s*)[A-Z]?\d+(?:[.\-]\d+)*[a-z]?",value,re.I)
            labels.append(label[0] if label else None)
        args.output.mkdir(parents=True,exist_ok=False)
        files,found={},[]
        skipped=0
        for i,p in enumerate(rows):
            for el in p.findall(".//a:blip",ns)+p.findall(".//v:imagedata",ns):
                rid=el.get("{%s}embed"%ns["r"]) or el.get("{%s}id"%ns["r"])
                path=paths.get(rid,"")
                if not path.startswith("word/media/") or not path.lower().endswith((".jpg",".jpeg",".png")):
                    skipped+=1
                    continue
                if path not in files:
                    name=f"fig-{len(files)+1:03}"+Path(path).suffix.lower()
                    with (args.output/name).open("xb") as out:
                        out.write(doc.read(path))
                    files[path]=name
                nearby=[labels[k] for k in (i,i+1,i+2,i-1) if 0<=k<len(rows) and labels[k]]
                found.append(dict(paragraph=i+1,file=files[path],nearby_labels=list(dict.fromkeys(nearby))))
        data=dict(source=args.source,candidates=found,skipped=skipped)
        (args.output/"index.json").write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding="utf8")
        print(f"已提取 {len(files)} 张内嵌原图，跳过 {skipped} 个外链或不支持的图形。请核对图号及原始裁切。")


def area(box):
    # PyMuPDF distributions do not all expose Rect.get_area().
    return max(0,box.width)*max(0,box.height)


def export(page, rect, path, dpi):
    import fitz
    clip = fitz.Rect(rect) & page.rect
    if clip.is_empty or clip.width<2 or clip.height<2:
        raise ValueError("取图范围不在有效页面内")
    factor=min(dpi/72,4200/max(clip.width,clip.height))
    pix=page.get_pixmap(matrix=fitz.Matrix(factor,factor),clip=clip,alpha=False,annots=False)
    with path.open("xb") as dest:
        dest.write(pix.tobytes("png"))


def index(doc,args):
    import fitz
    args.output.mkdir(parents=True,exist_ok=False)
    found=[]
    for i,page in enumerate(doc,1):
        bounds=page.rect
        figures=[]
        for block in page.get_text("blocks",flags=0):
            value=block[4].strip()
            label=re.match(r"^(?:fig(?:ure)?[. ]*|图\s*)[A-Z]?\d+(?:[.\-]\d+)*[a-z]?",value,re.I)
            if label:
                box=fitz.Rect(block[:4])*page.rotation_matrix
                figures.append(dict(label=label[0],y=round(box.y0,1)))
        candidates=[]
        for obj in page.get_image_info():
            box=(fitz.Rect(obj["bbox"])*page.rotation_matrix)&bounds
            if box.is_empty or area(box)<.014*area(bounds) or min(box.width,box.height)<30:
                continue
            if area(box)>.9*area(bounds):
                continue
            if any(area(box&old)>.94*area(box) for old in candidates):
                continue
            candidates.append(box)
        for j,box in enumerate(candidates,1):
            name=f"p{i:03}-img{j:02}.png"
            export(page,box,args.output/name,args.dpi)
            found.append(dict(page=i,file=name,box=[round(v,1) for v in box],
                              nearby_labels=[f["label"] for f in figures if abs(f["y"]-box.y1)<100]))
        if figures or candidates or args.all_pages:
            export(page,bounds,args.output/f"p{i:03}-context.png",84)
    with (args.output/"index.json").open("x",encoding="utf8") as out:
        json.dump(dict(source=args.source,pages=len(doc),candidates=found),out,ensure_ascii=False,indent=2)
    print(f"共 {len(found)} 个候选区域。请比对原页、图注和坐标轴后选用。")


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pdf",type=Path,metavar="INPUT",help="本地 PDF 或 DOCX")
    parser.add_argument("output",type=Path,help="新建候选目录，或指定 --page 与 --box 时输出的 PNG")
    parser.add_argument("--source",default="",help="文献标识或 DOI")
    parser.add_argument("--dpi",type=int,default=220)
    parser.add_argument("--all-pages",action="store_true",help="为扫描版或纯矢量论文额外输出各页缩略图")
    parser.add_argument("--page",type=int,help="从 1 开始的 PDF 页序")
    parser.add_argument("--box",nargs=4,type=float,metavar=("X0","Y0","X1","Y1"),
                        help="按可见页面左上角起算的四边比例，范围 0 到 1")
    args=parser.parse_args()
    if args.pdf.suffix.lower()==".docx":
        if args.page is not None or args.box or args.all_pages:
            parser.error("DOCX 按正文顺序取图，不使用 PDF 页码或图框")
        word_images(args)
        return
    if (args.page is None)!=(args.box is None) or args.dpi<72:
        parser.error("--page 和 --box 需成对给出，dpi 至少 72")
    try:
        import fitz
    except ImportError:
        raise SystemExit("请使用 python -m pip install pymupdf 安装可选的 PDF 取图依赖")
    with fitz.open(args.pdf) as doc:
        if not doc.is_pdf or doc.needs_pass:
            raise ValueError("需要可正常阅读的本地 PDF")
        if args.page is None:
            index(doc,args)
            return
        if not 1<=args.page<=len(doc) or args.output.suffix.lower()!=".png":
            raise ValueError("请指定有效页序与 PNG 文件名")
        page=doc[args.page-1]
        a,b,c,d=args.box
        if not (0<=a<c<=1 and 0<=b<d<=1):
            raise ValueError("取图范围应满足 0≤左<右≤1，0≤上<下≤1")
        w,h=page.rect.width,page.rect.height
        export(page,(a*w,b*h,c*w,d*h),args.output,args.dpi)


if __name__=="__main__":
    try:
        main()
    except (ValueError,OSError,RuntimeError,BadZipFile,KeyError,ET.ParseError) as exc:
        raise SystemExit(str(exc))
