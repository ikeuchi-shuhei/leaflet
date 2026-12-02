# -*- coding: utf-8 -*-
"""
ダミー写真入りラフから確認用のPDF・PNGを作る（LibreOffice使用）。

LibreOffice は縦書きと横書きの同一書体が同じ文書にあると横書きの文字順が乱れる
不具合があるため、スライドを1枚ずつ別ファイルにし、縦書き部分だけ書体を差し替えて変換する。
（PowerPoint 本体では問題は起きない）

使い方:  python3 tools/make_preview.py <soffice.py のパス>
"""
import os
import shutil
import subprocess
import sys
import tempfile

from pptx import Presentation
from pptx.oxml.ns import qn
from pypdf import PdfWriter
from pypdf.generic import RectangleObject

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "02_ラフ", "治部邸パンフレット_ラフ_ダミー写真入り.pptx")
OUT = os.path.join(ROOT, "02_ラフ", "preview")
NAMES = ["1_外面_表4-表1", "2_中面_表2-表3"]


def avoid_vertical_glyph_bug(prs):
    """縦書きテキストだけ別書体（IPA明朝）にして、横書きの文字化けを防ぐ（確認用のみ）。"""
    for slide in prs.slides:
        for sh in slide.shapes:
            if not sh.has_text_frame:
                continue
            body = sh.text_frame._txBody.find(qn("a:bodyPr"))
            if body is None or body.get("vert") != "eaVert":
                continue
            for el in sh.text_frame._txBody.iter(qn("a:latin"), qn("a:ea")):
                el.set("typeface", "IPAMincho")


def main(soffice):
    os.makedirs(OUT, exist_ok=True)
    tmp = tempfile.mkdtemp()
    pdfs = []
    n = len(Presentation(SRC).slides)
    for keep in range(n):
        prs = Presentation(SRC)
        lst = prs.slides._sldIdLst
        for i, sid in reversed(list(enumerate(list(lst)))):
            if i != keep:
                prs.part.drop_rel(sid.rId)
                lst.remove(sid)
        avoid_vertical_glyph_bug(prs)
        f = os.path.join(tmp, f"p{keep}.pptx")
        prs.save(f)
        subprocess.run([sys.executable, soffice, "--headless", "--convert-to",
                        "pdf", "--outdir", tmp, f], check=True,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        pdf = os.path.join(tmp, f"p{keep}.pdf")
        pdfs.append(pdf)
        png = os.path.join(OUT, NAMES[keep])
        subprocess.run(["pdftoppm", "-png", "-r", "120", "-singlefile", pdf, png],
                       check=True)
        print(png + ".png")
    w = PdfWriter()
    for p in pdfs:
        w.append(p)
    # スライドは四方に3 mmの塗り足しを含む。仕上がり寸法をPDFにも記録する。
    bleed_pt = 3 * 72 / 25.4
    for page in w.pages:
        box = page.mediabox
        page.bleedbox = RectangleObject(box)
        page.trimbox = RectangleObject((
            float(box.left) + bleed_pt, float(box.bottom) + bleed_pt,
            float(box.right) - bleed_pt, float(box.top) - bleed_pt,
        ))
    out_pdf = os.path.join(OUT, "治部邸パンフレット_ラフ_プレビュー.pdf")
    with open(out_pdf, "wb") as fh:
        w.write(fh)
    print(out_pdf)
    shutil.rmtree(tmp)


if __name__ == "__main__":
    main(sys.argv[1])
