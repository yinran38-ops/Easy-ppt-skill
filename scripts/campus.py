"""Find logo candidates on a verified university website or save a chosen official asset."""
import argparse
from html.parser import HTMLParser
from io import BytesIO
import json
from pathlib import Path
import re
from urllib.parse import urljoin, urlsplit
from urllib.request import Request, HTTPRedirectHandler, build_opener

from PIL import Image


def origin(url):
    parts = urlsplit(url)
    if parts.scheme != "https" or not parts.hostname or parts.username is not None:
        raise ValueError("请提供已核实的学校官网 HTTPS 地址")
    return parts.hostname, parts.port or 443


class SameSite(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        if origin(req.full_url) != origin(newurl):
            raise ValueError("发生跨站跳转，请先核实目标站点")
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def fetch(url, limit):
    origin(url)
    req = Request(url, headers={"User-Agent": "Easy-PPT/1.0 (university branding lookup)"})
    with build_opener(SameSite).open(req, timeout=15) as response:
        raw = response.read(limit+1)
        if len(raw) > limit:
            raise ValueError("资源过大，请使用官网的标准尺寸图片")
        return raw, response.geturl(), response.headers.get_content_charset() or "utf-8"


class Candidates(HTMLParser):
    def __init__(self, url):
        super().__init__()
        self.base = url
        self.matches = {}

    def handle_starttag(self, tag, attrs):
        if tag not in ("img", "source", "a"):
            return
        attrs = dict(attrs)
        label = " ".join(attrs.get(k) or "" for k in ("alt", "title", "class", "id")).strip()
        for key in ("src", "data-src", "data-original", "href"):
            path = attrs.get(key)
            if not path:
                continue
            url = urljoin(self.base, path)
            if not re.search(r"\.(png|jpe?g|svg|webp)$", urlsplit(url).path, re.I):
                continue
            if not re.search(r"校徽|校标|校名|标识|logo|emblem|seal|wordmark|crest", label+" "+path, re.I):
                continue
            if urlsplit(url).scheme == "https":
                self.matches[url] = label[:120]


def save_image(raw, dest):
    with Image.open(BytesIO(raw)) as im:
        extensions = {"PNG": (".png",), "JPEG": (".jpg", ".jpeg")}
        if dest.suffix.lower() not in extensions.get(im.format, ()):
            raise ValueError("请核对原图格式和后缀，支持 PNG 或 JPEG")
        if im.width*im.height > 40_000_000 or im.width < 32 or im.height < 32:
            raise ValueError("请选用尺寸合适的官方标识")
        im.verify()
    with Image.open(BytesIO(raw)) as im:
        im.load()
    with dest.open("xb") as f:
        f.write(raw)


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("url", help="已核实的官网页面，或配合 --save 使用的官方图片直链")
    cli.add_argument("--save", type=Path, help="保存选定的原图到项目新路径")
    args = cli.parse_args()
    raw, source, charset = fetch(args.url, (12 if args.save else 3)*1024**2)
    if args.save:
        save_image(raw, args.save)
        print(json.dumps({"source":source, "file":str(args.save)}, ensure_ascii=False))
    else:
        found = Candidates(source)
        found.feed(raw.decode(charset, errors="replace"))
        print(json.dumps(found.matches, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError, LookupError, Image.DecompressionBombError) as exc:
        raise SystemExit(str(exc))
