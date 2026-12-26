"""Render local presentations in a separate LibreOffice profile."""
import argparse
import os
from pathlib import Path
import shutil
import subprocess
import tempfile


def render(deck, output, pdf_only=False):
    deck = deck.resolve(strict=True)
    output = output.resolve()
    office = (os.getenv("SOFFICE") or shutil.which("soffice") or shutil.which("libreoffice")
              or next((str(p) for p in (
                  Path(os.getenv("ProgramFiles","C:/Program Files"))/"LibreOffice/program/soffice.com",
                  Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"))
                       if p.is_file()),None))
    if not office:
        raise ValueError("请安装 LibreOffice 或设置 SOFFICE 可执行文件路径，也可用本机演示工具导出预览")
    if not pdf_only and not shutil.which("pdftoppm"):
        raise ValueError("导出 PNG 需要 Poppler 的 pdftoppm，可加 --pdf-only 仅输出 PDF")
    output.mkdir(parents=True,exist_ok=False)
    with tempfile.TemporaryDirectory() as tmp:
        profile = (Path(tmp)/"profile").resolve().as_uri()
        subprocess.run([office,"-env:UserInstallation="+profile,"--headless","--convert-to","pdf",
                        "--outdir",str(output),str(deck)],check=True,timeout=180)
    pdf = output/(deck.stem+".pdf")
    if not pdf.is_file() or not pdf.stat().st_size:
        raise ValueError("未生成 PDF，请检查 LibreOffice 输出")
    if not pdf_only:
        subprocess.run(["pdftoppm","-png","-scale-to","1280",str(pdf),str(output/"slide")],
                       check=True,timeout=300)


if __name__=="__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("deck",type=Path)
    cli.add_argument("output",type=Path)
    cli.add_argument("--pdf-only",action="store_true")
    args=cli.parse_args()
    try:
        render(args.deck,args.output,args.pdf_only)
    except (OSError,ValueError,subprocess.SubprocessError) as exc:
        raise SystemExit(str(exc))
