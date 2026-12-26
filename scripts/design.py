"""Shared typography, optional campus palette, and editable chart settings."""
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
import re
import sys


def default_font():
    if sys.platform == "darwin":
        return "PingFang SC"
    if sys.platform == "win32":
        return "微软雅黑"
    return "Noto Sans CJK SC"


def color(value):
    value = value.removeprefix("#").upper()
    if not re.fullmatch("[0-9A-F]{6}", value):
        raise ValueError("颜色应为六位十六进制 RGB")
    return value


def luminance(hexcode):
    def linear(x):
        x /= 255
        return x/12.92 if x <= 0.04045 else ((x+0.055)/1.055)**2.4
    return sum(v*linear(n) for v,n in zip((.2126,.7152,.0722),bytes.fromhex(hexcode)))


def darken(value):
    # Preserve the hue while ensuring white lettering has sufficient contrast.
    while luminance(value) > .18:
        value = bytes(int(x*.93) for x in bytes.fromhex(value)).hex().upper()
    return value


def palette(path):
    from PIL import Image
    with Image.open(path) as im:
        if im.format not in ("PNG","JPEG"):
            raise ValueError("校徽请使用 PNG 或 JPEG")
        im.thumbnail((180,180))
        rgba = im.convert("RGBA")
        pixels = rgba.get_flattened_data() if hasattr(rgba,"get_flattened_data") else rgba.getdata()
        visible = [(r,g,b) for r,g,b,a in pixels if a>=128]
    if not visible:
        raise ValueError("校徽没有可见像素")
    light = sum(min(p)>210 for p in visible) > .9*len(visible) and len(visible)<.95*rgba.width*rgba.height
    colors = Counter(tuple(min(255,(v//12)*12+6) for v in p) for p in visible
                     if max(p)-min(p)>26 and max(p)>50 and min(p)<220)
    if not colors:
        return "29455E","527594",light
    base = colors.most_common(1)[0][0]
    second = next((c for c,n in colors.most_common(64) if n>=len(visible)*.01
                   and sum((x-y)**2 for x,y in zip(c,base))>140**2),None)
    primary = darken(bytes(base).hex().upper())
    if not second:
        second = tuple(round(x*.7+255*.3) for x in bytes.fromhex(primary))
    return primary,bytes(second).hex().upper(),light


@dataclass(frozen=True)
class Brand:
    logo: Path
    school: str
    main: str
    accent: str
    light: bool
    cover_only: bool
    cover_logo: Path | None = None
    cover_light: bool = False


def branding(args):
    cover_logo = getattr(args, "cover_logo", None)
    if not args.logo:
        if args.school or args.primary or args.accent or args.cover_only or cover_logo:
            raise ValueError("请先检索学校官网并核实标识，用 --logo 传入校徽文件。可用 campus.py 查找候选。")
        return None
    main,accent,light = palette(args.logo)
    return Brand(args.logo,args.school.strip(),darken(color(args.primary)) if args.primary else main,
                 color(args.accent) if args.accent else accent,light,args.cover_only,
                 cover_logo, palette(cover_logo)[2] if cover_logo else False)


def options(parser, campus=True):
    parser.add_argument("--font",default=default_font(),help="目标设备上的中文无衬线字体")
    parser.add_argument("--notes",action="store_true",help="将计划中的 cues 与 sources 写入备注")
    if campus:
        parser.add_argument("--logo",type=Path,help="启用校徽定制，使用本地 PNG/JPEG")
        parser.add_argument("--cover-logo",type=Path,help="封面专用的官方组合标识，内页及取色仍用 --logo")
        parser.add_argument("--school",default="",help="封面另列的校名，校徽已带字时可不填")
        parser.add_argument("--primary",help="主色 RGB，浅色将自动加深")
        parser.add_argument("--accent",help="强调色 RGB")
        parser.add_argument("--cover-only",action="store_true",help="只在封面显示校徽，配色仍用于全稿")


def picture(slide,path,rect,label,anchor=None,crop=None):
    from PIL import Image
    from pptx.util import Pt
    x,y,w,h = rect
    with Image.open(path) as im:
        if im.format not in ("PNG","JPEG"):
            raise ValueError("图片请使用 PNG 或 JPEG")
        a,b = im.size
    if crop:
        left,top,right,bottom=crop
        a,b=a*(right-left),b*(bottom-top)
    scale = min(w/a,h/b)
    # Align the actual image content, including when the aspect ratio leaves space.
    if anchor is None:
        anchor = "left" if x+w/2<=480 else "right"
    dx = 0 if "left" in anchor else w-a*scale if "right" in anchor else (w-a*scale)/2
    dy = 0 if "top" in anchor else h-b*scale if "bottom" in anchor else (h-b*scale)/2
    coords = (x+dx,y+dy,a*scale,b*scale)
    q = slide.shapes.add_picture(str(path),*map(Pt,coords))
    if crop:
        q.crop_left,q.crop_top,q.crop_right,q.crop_bottom=left,top,1-right,1-bottom
    q.name = label
    q._element.nvPicPr.cNvPr.set("descr",label)
    return q


def credit(q,item,key):
    info=item.get("image_sources",{}).get(key,"")
    if info:
        q._element.nvPicPr.cNvPr.set("descr",key+" | "+str(info))



def notes(slide,item):
    value = "\n\n".join("\n".join([label,*item[k]]) for label,k in
                       (("Notes","cues"),("Sources","sources")) if item.get(k))
    if value:
        slide.notes_slide.notes_text_frame.text = value


def chart(slide,rect,c,font,main,accent,ink):
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    from pptx.oxml.xmlchemy import OxmlElement
    data = CategoryChartData()
    data.categories = c["categories"]
    data.add_series(c["name"], c["values"])
    plot = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,*map(Pt,rect),data).chart
    # Normalize the signed axis IDs emitted by python-pptx 1.0.2.
    ids = {}
    for node in plot._chartSpace.xpath(".//c:axId | .//c:crossAx"):
        node.set("val",ids.setdefault(node.get("val"),str(100+len(ids))))
    plot.has_legend = False
    plot.has_title = True
    plot.chart_title.text_frame.text = c["name"]
    title = plot.chart_title.text_frame.paragraphs[0].font
    title.size = Pt(18)
    title.bold = True
    for f in (title,plot.category_axis.tick_labels.font,plot.value_axis.tick_labels.font):
        f.name = font
        if f is not title:
            f.size = Pt(15)
        f.color.rgb = RGBColor.from_string(ink)
        ea = OxmlElement("a:ea")
        ea.set("typeface",font)
        f._element.append(ea)
    for j,point in enumerate(plot.series[0].points):
        fill = point.format.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor.from_string(accent if j==len(c["values"])-1 else main)

def heading(value):
    """Ask the author to preserve the evidence level when rewriting questions."""
    clean = value.strip()
    if re.search(r"[?？]|(?:吗|呢)[。！!]*$|^(?:如何|为什么|为何|怎样|能否|是否|何时|哪些|什么|谁|哪里)", clean):
        raise ValueError(f"请将标题“{clean}”改为陈述式。待验证的问题可写成研究目的，保留原有证据强度。")


def divider(slide, y, color, x=0, width=960):
    from pptx.util import Pt
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.dml.color import RGBColor
    line=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,Pt(x),Pt(y),Pt(width),Pt(2))
    line.name="Title divider"
    line.fill.solid()
    line.fill.fore_color.rgb=RGBColor.from_string(color)
    line.line.fill.background()
    line.shadow.inherit=False
    for node in line._element.xpath("./p:style/a:effectRef"):
        node.set("idx","0")


def fit_size(value, width, height, low, high):
    """Conservative estimate in points, including explicit newlines and CJK width."""
    import unicodedata
    from math import ceil
    units=[sum(1 if unicodedata.east_asian_width(c) in "WF" else
               .33 if c.isspace() else .62 for c in row) for row in value.split("\n")]
    # Use a smaller cap as the text fills more of the available area.
    density=sum(units)*high**2*1.28/max(1,width*height)
    high=max(low,high-min(5,int(density*4)))
    for size in range(high,low-1,-1):
        lines=sum(max(1,ceil(n*size*1.06/max(1,width))) for n in units)
        if lines*size*1.28<=height:
            return size
    return low


def emphasize(frame, terms, primary, accent):
    """Split only matching runs. Preserve their fonts and original literal text."""
    from copy import deepcopy
    from pptx.dml.color import RGBColor
    from pptx.text.text import _Run
    if not terms:
        return
    colors={word:(primary if j%2==0 else accent) for j,word in enumerate(terms) if word}
    if not colors:
        return
    pattern=re.compile("("+"|".join(re.escape(k) for k in sorted(colors,key=len,reverse=True))+")")
    for p in frame.paragraphs:
        for r in list(p.runs):
            parts=pattern.split(r.text)
            if len(parts)==1:
                continue
            parent=r._r.getparent()
            for part in filter(None,parts):
                node=deepcopy(r._r)
                r._r.addprevious(node)
                segment=_Run(node,p)
                segment.text=part
                if part in colors:
                    segment.font.bold=True
                    segment.font.color.rgb=RGBColor.from_string(colors[part])
            parent.remove(r._r)


def white_table(table,font,primary):
    """Use explicit white fills even when the theme has banded cells."""
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    table.horz_banding=table.vert_banding=False
    table.first_row=table.last_row=table.first_col=table.last_col=False
    for i,row in enumerate(table.rows):
        for j,cell in enumerate(row.cells):
            cell.fill.solid()
            cell.fill.fore_color.rgb=RGBColor.from_string("FFFFFF")
            cell.margin_left=cell.margin_right=Pt(7)
            cell.margin_top=cell.margin_bottom=Pt(2)
            cell.vertical_anchor=MSO_ANCHOR.MIDDLE
            props=cell._tc.get_or_add_tcPr()
            for edge in ("lnB","lnT","lnR","lnL"):
                for old in props.xpath("./a:"+edge):
                    props.remove(old)
                ln=OxmlElement("a:"+edge)
                ln.set("w","9525")
                fill=OxmlElement("a:solidFill")
                stroke=OxmlElement("a:srgbClr")
                stroke.set("val","CBD4DC")
                fill.append(stroke)
                ln.append(fill)
                props.insert(0,ln)
            size=fit_size(cell.text,table.columns[j].width/12700-14,row.height/12700-4,14,21 if not i else 20)
            for p in cell.text_frame.paragraphs:
                p.alignment=PP_ALIGN.LEFT
                p.space_before=p.space_after=Pt(0)
                for r in p.runs:
                    r.font.name=font
                    r.font.size=Pt(size)
                    r.font.bold=i==0
                    r.font.color.rgb=RGBColor.from_string(primary if not i else "192B40")
                    if not r._r.xpath("./a:rPr/a:ea"):
                        ea=OxmlElement("a:ea")
                        ea.set("typeface",font)
                        r._r.get_or_add_rPr().append(ea)

