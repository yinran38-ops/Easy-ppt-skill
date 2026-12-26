"""Adapt the layout geometry of the 22 reference decks to the current evidence."""
from pathlib import Path

# Numbered by ascending source file size. Fraction is the image share along
# the split axis, normalized for the common title band and safe text bounds.
PROFILES = {
    "G01": ("left", .40),    "G02": ("bottom", .32),
    "G03": ("pairs", .43),   "G04": ("right", .35),
    "G05": ("flanks", .24),  "G06": ("bottom", .39),
    "G07": ("bottom", .34),  "G08": ("pairs", .51),
    "G09": ("right", .53),   "G10": ("top", .40),
    "G11": ("left", .63),    "G12": ("left", .34),
    "G13": ("flanks", .28),  "G14": ("pairs", .48),
    "G15": ("rows", .57),    "G16": ("rows", .38),
    "G17": ("left", .51),    "G18": ("lead", .40),
    "G19": ("bottom", .30),  "G20": ("top", .36),
    "G21": ("pairs", .54),   "G22": ("top", .52),
}


def plan_layouts(layouts, no_agenda=False):
    """Normalize layout names before the author supplies any slide content."""
    order = list(layouts)
    if no_agenda:
        return [k for k in order if k != "agenda"]
    if order[:1] == ["cover"] and len(order) > 1:
        order = [k for k in order if k != "agenda"]
        order.insert(1, "agenda")
    return order


def check_agenda(pages, no_agenda=False):
    # Do not synthesize a chapter list, reuse images or move authored pages.
    order = [p["layout"] for p in pages]
    if not no_agenda and order != plan_layouts(order):
        raise ValueError("封面后第 2 页应为唯一的 agenda 目录。请按正文顺序填写条目并配图。明确省略目录时使用 --no-agenda。")


def aspect(item,folder,key):
    from PIL import Image
    left,top,right,bottom=item.get("image_boxes",{}).get(key,(0,0,1,1))
    with Image.open(folder/item["images"][key]) as im:
        return im.width*(right-left)/(im.height*(bottom-top))


def agenda(item, folder, keys, image, strip, text, box, ink, highlight, hair):
    """A side image with aligned rows, or a bottom strip for a wide figure set."""
    t = item["text"]
    entries = [t[f"条目{i}"].strip() for i in range(1,7) if t.get(f"条目{i}", "").strip()]
    ratio=aspect(item,folder,keys[0])
    details=item.get("agenda_details",[])
    x, y, width, height = 16, 86, 928, 440
    if len(keys) >= 3 or (len(keys) == 1 and ratio >= 2.4):
        band = 166 if len(keys) >= 3 else min(236, round(960/ratio))
        strip(0, 540-band, 960, band, "bottom")
        height = 540-band-y-10
    else:
        # The reference portrait uses about one third of the canvas.
        side = max(326, min(485, round(448*ratio/len(keys))))
        step = 460/len(keys)
        for i,k in enumerate(keys):
            image(k, 0, 86+i*step, side, step-6, "left")
        x, width = side+22, 960-side-38
    cols = item.get("columns", "auto")
    if cols == "auto":
        cols = 2 if not details and len(entries) >= 4 and max(map(len, entries)) <= (width/2-56)//23 else 1
    if cols not in (1,2) or cols > len(entries):
        raise ValueError("目录可选一栏或两栏，每栏至少填写一项")
    rows = (len(entries)+cols-1)//cols
    span = (width+24)/cols
    gap = height/rows
    if details and gap<64:
        raise ValueError("目录说明行空间不足，可改用单幅侧图、两栏或精简条目")
    for i,entry in enumerate(entries):
        col, row = divmod(i, rows)
        left, top = x+col*span, y+row*gap
        h=gap-4 if not details else min(49,gap*.48)
        dy=0 if not details else max(0,(gap-h-40)/2)
        text(f"{i+1:02}", left, top+dy, 43, h, 20, highlight, True, name="Agenda number")
        text(entry, left+48, top+dy, span-72, h, 26 if cols==1 else 21, ink, True, name="Agenda item")
        if details:
            text(details[i], left+48, top+dy+h, span-72, min(36,gap-h-4), 14, ink)
        if row+1 < rows and i+1 < len(entries):
            box(left, top+gap-1, span-24, 1, hair)


def content_images(pics, folder, logo=None, crops=None):
    """Logos are separate from evidence and cannot satisfy the minimum."""
    if not pics:
        raise ValueError("每页至少需要一张内容图，校徽和原生图表均不计入")
    blocked = [Path(__file__).resolve().parents[1]/"assets"/"sdust-logo.png"]
    if logo:
        blocked.append(Path(logo))
    paths=[]
    crops=crops or {}
    for name,path in pics.items():
        if not isinstance(path,str) or not path.strip():
            raise ValueError("请填写内容图路径 "+name)
        image=(folder/path).resolve(strict=True)
        if name.strip().lower() in ("校徽","校标","logo","school logo","学校标识","装饰图","背景"):
            raise ValueError("学校标识及装饰素材请与内容图分开")
        region=tuple(crops.get(name,(0,0,1,1)))
        for old in blocked+[p for p,box in paths if box==region]:
            if old.is_file() and old.stat().st_size==image.stat().st_size and old.read_bytes()==image.read_bytes():
                raise ValueError("校徽或同页重复图不能作为新增内容图 "+name)
        paths.append((image,region))


def choose(item,keys,folder,blocks):
    requested=item.get("composition","auto")
    if requested!="auto":
        if requested not in PROFILES:
            raise ValueError("composition 应为 auto 或 G01–G22")
        return requested
    ratio=aspect(item,folder,keys[0])
    n=len(keys)
    length=sum(len(a)+len(b) for a,b in blocks)
    if n==2 and len(blocks)==2 and ratio<.8:
        return "G16"
    if n==len(blocks) and n>=2:
        if n==2 and ratio>1.7:
            return "G15"
        return "G14" if n==4 else "G08" if n==2 else "G20"
    if n>=3 and len(blocks)==1:
        return "G18" if n<=4 else "G17"
    if n==2 and len(blocks)==1 and ratio<1:
        return "G05"
    if n==2 and len(blocks)==1 and ratio<1.3:
        return "G13"
    if n==4 and length<140:
        return "G10"
    if n==3 and length>155:
        return "G07"
    if n>=3 or ratio>2.35:
        return "G19" if length>165 else "G22" if n>=3 else "G06" if n==2 else "G02"
    if n==2:
        return "G04" if length>150 else "G17"
    if len(blocks)>1 and length>165 and ratio>1.6:
        return "G06"
    if ratio<.83:
        return "G12"
    if length>165:
        return "G01"
    return "G11" if len(blocks)==1 else "G09"


def compose(item,folder,keys,image,text,box,title,highlight,ink,hair):
    """Compose non-overlapping reading areas on 960 x 540 pt slides."""
    t=item["text"]
    layout=item["layout"]
    if layout=="explain":
        blocks=[(t["小标题"],t["说明"])]
    else:
        blocks=[(t[f"要点{i}"],t[f"说明{i}"]) for i in range(1,5) if t.get(f"要点{i}")]
    choice=choose(item,keys,folder,blocks)
    mode,share=PROFILES[choice]
    count=len(keys)
    if item.get("columns","auto")!="auto" and mode in ("pairs","rows","lead","flanks","left","right"):
        mode,share="bottom",.35
    if mode in ("pairs","rows") and (count!=len(blocks) or count not in (2,4)):
        mode="top"
    if mode=="flanks" and count<2:
        mode,share="left",.38
    if mode=="lead" and count==1:
        mode="left"
    top=84
    bottom=540
    conclusion=t.get("结论")
    if conclusion:
        ch=69 if len(conclusion)>43 else 48
        bottom-=ch+7
        box(12,bottom+4,936,1,hair)
        text(conclusion,14,bottom+6,932,ch,20,highlight,True)
    height=bottom-top

    def block(pair,x,y,w,h):
        head,body=pair
        hh=min(h*.38,60 if len(head)*23>w else 38)
        text(head,x,y,w,hh,22,title,True)
        text(body,x,y+hh+3,w,h-hh-5,19,ink)

    def copy_area(x,y,w,h):
        # Column-major reading with a common left edge in each column.
        n=len(blocks)
        cols=item.get("columns","auto")
        if cols=="auto":
            if n>=3 and w>=820 and n==3:
                cols=3
            elif n>=2 and w>=490:
                cols=2
            else:
                cols=1
        if cols not in (1,2,3) or cols>n:
            raise ValueError("分栏数应为 1–3 且不超过要点数量")
        if w/cols<190:
            raise ValueError("指定栏宽不足，请换上图下文版式或减少栏数")
        groups=[n//cols+(i<n%cols) for i in range(cols)]
        cw=(w-20*(cols-1))/cols
        start=0
        for i,num in enumerate(groups):
            left=x+i*(cw+20)
            if i:
                box(left-10,y+4,1,h-8,hair)
            for j in range(num):
                yy=y+j*h/num
                if j:
                    box(left,yy,cw,1,hair)
                block(blocks[start+j],left,yy+3,cw,h/num-5)
            start+=num

    def stack(names,x,y,w,h,side):
        if len(names)>2 and w>360:
            # Split a wide image area into a full-height detail and a vertical sequence.
            split=(w-6)*.52
            stack(names[:2],x,y,split,h,"left")
            stack(names[2:],x+split+6,y,w-6-split,h,"right")
            return
        step=(h+6)/len(names)
        for i,k in enumerate(names):
            image(k,x,y+i*step,w,step-6,side+("top" if i==0 else "bottom"))

    if mode in ("left","right"):
        iw=round(960*share)
        if count==1 and item.get("composition","auto")=="auto":
            iw=min(iw,max(280,round(height*aspect(item,folder,keys[0]))))
        right=mode=="right"
        stack(keys,960-iw if right else 0,top,iw,height,mode)
        copy_area(14 if right else iw+16,top,930-iw,height-6)
    elif mode=="flanks":
        iw=round(960*share)
        stack(keys[::2],0,top,iw,height,"left")
        stack(keys[1::2],960-iw,top,iw,height,"right")
        copy_area(iw+14,top,932-2*iw,height-4)
    elif mode=="lead":
        iw=round(960*share)
        image(keys[0],0,top,iw,height,"lefttop")
        others=keys[1:]
        h=height*.47
        step=(954-iw)/len(others)
        for j,k in enumerate(others):
            image(k,iw+12+j*step,bottom-h,step-6,h,"bottomright")
        copy_area(iw+16,top,930-iw,height-h-8)
    elif mode in ("pairs","rows"):
        cols=2 if mode=="pairs" or count==4 else 1
        rh=height/(count//cols)
        span=960/cols
        for i,(pair,k) in enumerate(zip(blocks,keys)):
            x=(i%cols)*span
            y=top+(i//cols)*rh
            iw=span*share
            if cols==2 and count==2:
                image(k,x,y,span-6 if i==0 else span,rh*share,"topleft" if i==0 else "topright")
                block(pair,x+13,y+rh*share+6,span-26,rh*(1-share)-10)
            else:
                right=(i%2==1 and (cols==2 or choice=="G16"))
                image(k,x+span-iw if right else x,y,iw,rh-7,"right" if right else "left")
                block(pair,x+12 if right else x+iw+10,y+3,span-iw-23,rh-13)
    else:
        band=round(height*share)
        y=top if mode=="top" else bottom-band
        step=966/count
        for i,k in enumerate(keys):
            anchor=mode+("left" if i<count/2 else "right")
            image(k,i*step,y,step-6,band,anchor)
        copy_area(14,top+band+5 if mode=="top" else top,932,height-band-10)
