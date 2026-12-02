# -*- coding: utf-8 -*-
"""
ダミー写真入りラフから確認用のPDF・PNGを作る（LibreOffice使用）。

LibreOffice は縦書きと横書きの同一書体が同じ文書にあると横書きの文字順が乱れる
不具合があるため、スライドを1枚ずつ別ファイルにして変換し、最後にPDFを結合する。
（PowerPoint 本体では問題は起きない）

使い方:  python3 tools/make_preview.py <soffice.py のパス>
"""
import os
import shutil
import subprocess
import sys
import tempfile

from pptx import Presentation
from pypdf import PdfWriter

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "02_ラフ", "治部邸パンフレット_ラフ_ダミー写真入り.pptx")
OUT = os.path.join(ROOT, "02_ラフ", "preview")
NAMES = ["1_外面_表4-表1", "2_中面_表2-表3"]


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
    out_pdf = os.path.join(OUT, "治部邸パンフレット_ラフ_プレビュー.pdf")
    with open(out_pdf, "wb") as fh:
        w.write(fh)
    print(out_pdf)
    shutil.rmtree(tmp)


if __name__ == "__main__":
    main(sys.argv[1])
