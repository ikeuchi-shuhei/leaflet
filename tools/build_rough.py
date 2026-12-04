# -*- coding: utf-8 -*-
"""
リゾートセンター治部邸 パンフレット（A4二つ折り＝仕上がりA5・4ページ）ラフ生成スクリプト

出力:
  02_ラフ/治部邸パンフレット_ラフ.pptx             … 写真枠は空（クリックして写真を挿入）
  02_ラフ/治部邸パンフレット_ラフ_ダミー写真入り.pptx … 写真枠にダミー画像を入れた確認用

スライド = 見開き1面（A4横 = A5×2 = 297×210mm）＋塗り足し3mm → 303×216mm
  ※レイアウトの座標は第6版までのB5見開き（370×263mm）の値のまま書き、
    出力時に A4 見開きへ比例縮小する（to_mm / box / fpt を参照）。塗り足し3mmは縮小しない。
  スライド1: 外面（左=表4 裏表紙 / 右=表1 表紙）
  スライド2: 中面（左=表2 / 右=表3）

使い方:  python3 tools/build_rough.py
"""
import copy
import os
import sys

from lxml import etree
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Mm, Pt

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT_DIR = os.path.join(ROOT, "02_ラフ")
DUMMY_DIR = os.path.join(OUT_DIR, "_dummy_images")

# ------------------------------------------------------------------ 寸法
# 出力サイズ：仕上がりA5（148.5×210mm）の二つ折り＝開いてA4横（297×210mm）
BLEED = 3.0
OUT_PAGE_W, OUT_PAGE_H = 297.0 / 2, 210.0      # A5（A4の半分）
OUT_SLIDE_W = OUT_PAGE_W * 2 + BLEED * 2       # 303
OUT_SLIDE_H = OUT_PAGE_H + BLEED * 2           # 216

# レイアウト座標系（設計用）：B5見開き。以下の値と各ページの座標はすべてこの座標系
PAGE_W, PAGE_H = 182.0, 257.0            # B5（JIS）
SLIDE_W = PAGE_W * 2 + BLEED * 2         # 370
SLIDE_H = PAGE_H + BLEED * 2             # 263
FOLD_X = BLEED + PAGE_W                  # 185
SX = OUT_PAGE_W / PAGE_W                 # 横の縮小率 0.816
SY = OUT_PAGE_H / PAGE_H                 # 縦の縮小率 0.817
FONT_SCALE = SY                          # 文字・線・段落間隔の縮小率（レイアウトをそのまま保つ）


def _map(v, scale, design_len, out_len):
    """設計座標（mm）→ 出力座標（mm）。仕上がり内は比例縮小、塗り足し3mmはそのまま。"""
    if v <= BLEED:
        return v
    if v >= design_len - BLEED:
        return out_len - (design_len - v)
    return BLEED + (v - BLEED) * scale


def to_mm(x=None, y=None):
    if x is not None:
        return _map(x, SX, SLIDE_W, OUT_SLIDE_W)
    return _map(y, SY, SLIDE_H, OUT_SLIDE_H)


def box(x, y, w, h):
    """設計座標の枠 → 出力の (left, top, width, height)（EMU）。"""
    x0, x1 = to_mm(x=x), to_mm(x=x + w)
    y0, y1 = to_mm(y=y), to_mm(y=y + h)
    return Mm(x0), Mm(y0), Mm(x1 - x0), Mm(y1 - y0)


def fpt(size):
    """設計上のポイント数 → 出力のポイント数（0.1pt単位に丸める）。"""
    return Pt(round(size * FONT_SCALE, 1))

TRIM_T, TRIM_B = BLEED, BLEED + PAGE_H   # 3, 260
L_TRIM, R_TRIM = BLEED, SLIDE_W - BLEED  # 3, 367
SAFE_OUT = 12.0                          # 仕上がり線から文字までの余白
SAFE_FOLD = 10.0                         # 折り目から文字までの余白
LX0, LX1 = L_TRIM + SAFE_OUT, FOLD_X - SAFE_FOLD   # 左ページ文字領域 15–175
RX0, RX1 = FOLD_X + SAFE_FOLD, R_TRIM - SAFE_OUT   # 右ページ文字領域 195–355
TOP, BOTTOM = TRIM_T + 10, TRIM_B - 10             # 13–250

# ------------------------------------------------------------------ 色・書体
SUMI = "2F2A26"     # 墨（本文）
BENGARA = "8C3B2E"  # 弁柄（差し色・印）
BUDOU = "4E3550"    # 葡萄（施設名「治部邸」の1か所だけに使う）
KINCHA = "A98654"   # 金茶（罫線だけに使う）
KINARI = "F4EEE2"   # 生成り（地色パネル）
HAI = "7D766D"      # 灰（8pt以上の補足だけに使う）
RULE = "D9CBAE"     # 金茶の淡い色（表の行を区切る細罫）
WHITE = "FFFFFF"
PH_FILL = "D9D3C7"  # 写真枠の仮色

MINCHO = "游明朝"
GOTHIC = "游ゴシック Medium"   # 本文は Medium（Regular は細く印刷でかすれやすい）

KAKUNIN = "※要確認"


def rgb(h):
    return RGBColor.from_string(h)


# ------------------------------------------------------------------ テキスト
def _set_font(run, face, size, color, bold=False, spacing=None):
    f = run.font
    f.size = fpt(size)
    f.bold = bold
    f.color.rgb = rgb(color)
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", "ja-JP")
    if spacing:
        rPr.set("spc", str(int(spacing * 100)))  # 字間（pt）
    for tag in ("a:latin", "a:ea"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", face)


def text(slide, x, y, w, h, paras, *, face=GOTHIC, size=8.5, color=SUMI,
         bold=False, align="l", anchor="t", vertical=False, line=1.35,
         space_after=0.0, name=None, cols=1, col_gap=8.0):
    """paras: list[str | list[(text, opts)]]。opts で face/size/color/bold を上書き。"""
    tb = slide.shapes.add_textbox(*box(x, y, w, h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE,
                          "b": MSO_ANCHOR.BOTTOM}[anchor]
    bodyPr = tf._txBody.find(qn("a:bodyPr"))
    if vertical:
        bodyPr.set("vert", "eaVert")
    if cols > 1:
        bodyPr.set("numCol", str(cols))
        bodyPr.set("spcCol", str(int(Mm(col_gap * SX))))
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER,
                       "r": PP_ALIGN.RIGHT, "j": PP_ALIGN.JUSTIFY}[align]
        p.line_spacing = line
        if space_after:
            p.space_after = fpt(space_after)
        runs = [(para, {})] if isinstance(para, str) else para
        for t, o in runs:
            r = p.add_run()
            r.text = t
            _set_font(r, o.get("face", face), o.get("size", size),
                      o.get("color", color), o.get("bold", bold), o.get("spacing"))
    return tb


def rect(slide, x, y, w, h, fill, *, line=None, shape=MSO_SHAPE.RECTANGLE,
         name=None, line_w=0.5):
    s = slide.shapes.add_shape(shape, *box(x, y, w, h))
    if name:
        s.name = name
    if fill:
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(fill)
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = rgb(line)
        s.line.width = fpt(line_w)
    else:
        s.line.fill.background()
    st = s._element.find(qn("p:style"))
    if st is not None:  # テーマ既定の影・色を持ち込まない
        s._element.remove(st)
    if s.has_text_frame:
        s.text_frame.margin_left = s.text_frame.margin_right = 0
        s.text_frame.margin_top = s.text_frame.margin_bottom = 0
    return s


def hline(slide, x, y, w, color=KINCHA, weight=0.5):
    ln = slide.shapes.add_connector(1, Mm(to_mm(x=x)), Mm(to_mm(y=y)),
                                    Mm(to_mm(x=x + w)), Mm(to_mm(y=y)))
    ln.line.color.rgb = rgb(color)
    ln.line.width = fpt(weight)
    st = ln._element.find(qn("p:style"))
    if st is not None:
        ln._element.remove(st)
    return ln


def vline(slide, x, y, h, color=KINCHA, weight=0.5):
    ln = slide.shapes.add_connector(1, Mm(to_mm(x=x)), Mm(to_mm(y=y)),
                                    Mm(to_mm(x=x)), Mm(to_mm(y=y + h)))
    ln.line.color.rgb = rgb(color)
    ln.line.width = fpt(weight)
    st = ln._element.find(qn("p:style"))
    if st is not None:
        ln._element.remove(st)
    return ln


def seal(slide, x, y, size, label, *, fill=BENGARA, fsize=9):
    """角印モチーフ（朱の四角に白抜き文字）。"""
    s = rect(slide, x, y, size, size, fill, name=f"印_{label}")
    tf = s.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    lines = label.split("\n")
    for i, ln in enumerate(lines):
        if i:
            p = tf.add_paragraph()
            p.alignment = PP_ALIGN.CENTER
        p.line_spacing = 1.0
        r = p.add_run()
        r.text = ln
        _set_font(r, MINCHO, fsize, WHITE, True)
    return s


def section_head(slide, x, y, title, *, w=160):
    """見出し：明朝太字（墨）＋下に金茶の細罫。"""
    text(slide, x, y - 0.3, w, 9.5, [title], face=MINCHO, size=15,
         color=SUMI, bold=True, anchor="m", line=1.0, name=f"見出し_{title}")
    hline(slide, x, y + 10.5, w, KINCHA, 0.5)


def sub_head(slide, x, y, label, *, w=120):
    """小見出し：明朝太字 10.5pt（墨）。全ページ共通の書式。"""
    text(slide, x, y, w, 5, [label], face=MINCHO, size=10.5,
         color=SUMI, bold=True, line=1.0, name=f"小見出し_{label}")


ROW_H = 7.2


def info_table(slide, x, y, w, rows, *, label_w=22, value_align="l",
               value_color=SUMI, value_bold=False, name="表", spans=None):
    """項目列に生成りの地＋行は横の細罫（縦罫は使わない）。rows: [(項目, 内容 or [(text,opts)...])]。
    戻り値＝表の下端y。spans: {行番号: 結合する行数}（項目名だけを縦に結合し、その間は罫を内容列だけに引く）。"""
    spans = spans or {}
    lw = label_w + 4          # 項目列の幅（左右2mmの余白込み）
    n = len(rows)
    rect(slide, x, y, lw, n * ROW_H, KINARI, name=f"{name}_項目列")
    covered = set()
    for i, k in spans.items():
        covered.update(range(i + 1, i + k))
    hline(slide, x, y, w, KINCHA, 0.75)                 # 上端
    for i in range(1, n):                               # 行の区切り（淡い細罫）
        xs = x + lw if i in covered else x
        hline(slide, xs, y + i * ROW_H, x + w - xs, RULE, 0.5)
    hline(slide, x, y + n * ROW_H, w, KINCHA, 0.75)     # 下端
    for i, (a, b) in enumerate(rows):
        yy = y + i * ROW_H
        if a:
            text(slide, x + 2, yy, label_w, ROW_H * spans.get(i, 1), [a], size=8.5,
                 bold=True, anchor="m", line=1.0)
        runs = b if isinstance(b, list) else [(b, {})]
        text(slide, x + lw + 2.5, yy, w - lw - 4.5, ROW_H, [runs],
             size=8.5, color=value_color, bold=value_bold, anchor="m",
             align=value_align, line=1.0)
    return y + n * ROW_H


# ------------------------------------------------------------------ 写真枠（レイアウトの画像プレースホルダー）
PH_SEQ = [10]


def add_pic_placeholder(layout, key, x, y, w, h, prompt):
    idx = PH_SEQ[0]
    PH_SEQ[0] += 1
    ox, oy, ow, oh = box(x, y, w, h)
    sid = 100 + idx
    xml = f"""
<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:nvSpPr>
    <p:cNvPr id="{sid}" name="写真枠_{key}"/>
    <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
    <p:nvPr><p:ph type="pic" sz="quarter" idx="{idx}"/></p:nvPr>
  </p:nvSpPr>
  <p:spPr>
    <a:xfrm><a:off x="{ox}" y="{oy}"/><a:ext cx="{ow}" cy="{oh}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:solidFill><a:srgbClr val="{PH_FILL}"/></a:solidFill>
    <a:ln><a:noFill/></a:ln>
  </p:spPr>
  <p:txBody>
    <a:bodyPr lIns="72000" tIns="72000" rIns="72000" bIns="72000" anchor="ctr"><a:normAutofit/></a:bodyPr>
    <a:lstStyle>
      <a:lvl1pPr marL="0" indent="0" algn="ctr"><a:buNone/>
        <a:defRPr sz="{int(fpt(9).centipoints)}"><a:solidFill><a:srgbClr val="{SUMI}"/></a:solidFill>
          <a:latin typeface="{GOTHIC}"/><a:ea typeface="{GOTHIC}"/></a:defRPr>
      </a:lvl1pPr>
    </a:lstStyle>
    <a:p><a:r><a:rPr lang="ja-JP"/><a:t>{prompt}</a:t></a:r></a:p>
  </p:txBody>
</p:sp>"""
    layout.shapes._spTree.append(etree.fromstring(xml))
    return idx


# 写真枠の定義（キー, x, y, w, h, 内容）
SMALL_W = (160 - 8) / 3   # 表3の小さい写真の幅
SPOT_W = (160 - 9) / 4    # 表3の見どころ写真の幅
PLAN_W = (160 - 6) / 2    # 表3の間取り図（1階・2階）の幅
MAP_Y = 113.9             # 表4のアクセス地図の上端（＝アクセス本文の上端）
PHOTOS_OUTER = [
    ("01_表紙_外観", FOLD_X, 0, SLIDE_W - FOLD_X, 172,
     "写真01｜表紙メイン：外観（白壁と屋敷門）　※最重要カット"),
    ("02_表4_地図", LX0, MAP_Y, 72, 66,
     "写真02｜アクセス地図＋見どころの位置"),
    ("03_表4_QR", LX1 - 6 - 29, 196 + (54 - 29) / 2, 29, 29, "QRコード｜予約案内ページ"),
]
PHOTOS_INNER = [
    ("04_表2_縁側と庭", 0, 0, FOLD_X, 104,
     "写真04｜表2メイン：縁側から庭を望むカット（横位置）"),
    ("05_表3_和室", RX0, 27, RX1 - RX0, 50, "写真05｜和室（襖を開けた続き間）　※表3の主役"),
    ("06_表3_台所", RX0, 85, SMALL_W, 28, "写真06｜台所（土間＋システムキッチン）"),
    ("07_表3_浴室", RX0 + SMALL_W + 4, 85, SMALL_W, 28, "写真07｜浴室（大きめの浴槽）"),
    ("08_表3_寝室", RX0 + 2 * (SMALL_W + 4), 85, SMALL_W, 28, "写真08｜寝室（ふとんを敷いた和室）"),
    ("間取り図_1階", RX0, 141, PLAN_W, 44, "間取り図（1階）｜比率は仮。実物に合わせて調整"),
    ("間取り図_2階", RX0 + PLAN_W + 6, 141, PLAN_W, 44, "間取り図（2階）｜比率は仮。実物に合わせて調整"),
    ("09_表3_誕生寺", RX0, 205, SPOT_W, 24, "写真09｜誕生寺"),
    ("10_表3_道の駅", RX0 + (SPOT_W + 3), 205, SPOT_W, 24, "写真10｜道の駅くめなん"),
    ("11_表3_川柳公園", RX0 + 2 * (SPOT_W + 3), 205, SPOT_W, 24, "写真11｜川柳公園"),
    ("12_表3_時切稲荷神社", RX0 + 3 * (SPOT_W + 3), 205, SPOT_W, 24, "写真12｜時切稲荷神社"),
]

# ------------------------------------------------------------------ プレゼン骨格
def build_base():
    prs = Presentation()
    prs.slide_width = Mm(OUT_SLIDE_W)
    prs.slide_height = Mm(OUT_SLIDE_H)

    # テーマのフォントを和文書体に
    theme_part = None
    for rel in prs.slide_master.part.rels.values():
        if rel.reltype.endswith("/theme"):
            theme_part = rel.target_part
    th = etree.fromstring(theme_part.blob)
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    th.set("name", "治部邸パンフレット")
    for tag, face in (("majorFont", MINCHO), ("minorFont", GOTHIC)):
        f = th.find(f".//a:fontScheme/a:{tag}", ns)
        f.find("a:latin", ns).set("typeface", face)
        f.find("a:ea", ns).set("typeface", face)
    # 配色
    cs = th.find(".//a:clrScheme", ns)
    cs.set("name", "治部邸")
    for name, val in (("dk2", SUMI), ("lt2", KINARI), ("accent1", BENGARA),
                      ("accent2", BUDOU), ("accent3", KINCHA), ("accent4", HAI)):
        el = cs.find(f"a:{name}", ns)
        for c in list(el):
            el.remove(c)
        etree.SubElement(el, qn("a:srgbClr")).set("val", val)
    theme_part._blob = etree.tostring(th, xml_declaration=True,
                                      encoding="UTF-8", standalone=True)

    # レイアウト：既定の「Content with Caption」「Picture with Caption」を転用、他は削除
    master = prs.slide_master
    layouts = list(prs.slide_layouts)
    lay_outer, lay_inner = layouts[7], layouts[8]
    for lay, nm in ((lay_outer, "外面（表4｜表1）"), (lay_inner, "中面（表2｜表3）")):
        lay._element.cSld.set("name", nm)
        tree = lay.shapes._spTree
        for sp in list(tree)[2:]:
            tree.remove(sp)
    id_lst = master._element.find(qn("p:sldLayoutIdLst"))
    for lay in layouts:
        if lay in (lay_outer, lay_inner):
            continue
        for e in list(id_lst):
            if master.part.related_part(e.get(qn("r:id"))) is lay.part:
                master.part.drop_rel(e.get(qn("r:id")))
                id_lst.remove(e)
    # マスターの既存プレースホルダー（タイトル等）も除去
    mtree = master.shapes._spTree
    for sp in list(mtree)[2:]:
        mtree.remove(sp)

    ph_outer = {k: add_pic_placeholder(lay_outer, k, x, y, w, h, t)
                for k, x, y, w, h, t in PHOTOS_OUTER}
    ph_inner = {k: add_pic_placeholder(lay_inner, k, x, y, w, h, t)
                for k, x, y, w, h, t in PHOTOS_INNER}

    add_guides(prs)
    return prs, lay_outer, lay_inner, ph_outer, ph_inner


def add_guides(prs):
    """仕上がり線・折り目・文字安全域をガイド（印刷されない線）として追加。単位=1/8pt。"""
    def u(mm):
        return int(round(mm / 25.4 * 72 * 8))
    p15 = "http://schemas.microsoft.com/office/powerpoint/2012/main"
    vert = [L_TRIM, LX0, LX1, FOLD_X, RX0, RX1, R_TRIM]
    horz = [TRIM_T, TOP, BOTTOM, TRIM_B]
    root = prs.part._element
    ext_lst = root.find(qn("p:extLst"))
    if ext_lst is None:
        ext_lst = etree.SubElement(root, qn("p:extLst"))
    ext = etree.SubElement(ext_lst, qn("p:ext"))
    ext.set("uri", "{EFAFB233-063F-42B5-8137-9DF3F51BA10A}")
    gl = etree.SubElement(ext, f"{{{p15}}}sldGuideLst", nsmap={"p15": p15})
    gid = 1
    for v in vert:
        g = etree.SubElement(gl, f"{{{p15}}}guide")
        g.set("id", str(gid)); g.set("orient", "vert"); g.set("pos", str(u(to_mm(x=v))))
        gid += 1
    for h in horz:
        g = etree.SubElement(gl, f"{{{p15}}}guide")
        g.set("id", str(gid)); g.set("pos", str(u(to_mm(y=h))))
        gid += 1


def name_placeholders(slide):
    for ph in slide.placeholders:
        lay_ph = slide.slide_layout.placeholders.get(idx=ph.placeholder_format.idx)
        if lay_ph is not None:
            ph.name = lay_ph.name


# ------------------------------------------------------------------ スライド1：外面（表4｜表1）
def build_outer(prs, layout):
    s = prs.slides.add_slide(layout)
    name_placeholders(s)

    # ===== 表1（右）表紙 =====
    # 縦書きキャッチ：句読点なしの1行。短冊は使わず、写真の空や白壁の上に直接置く
    CATCH = {"face": MINCHO, "size": 22, "color": SUMI, "bold": True, "spacing": 3}
    text(s, 341, 16, 13, 100, [[("江戸の豪農屋敷に泊まる", CATCH)]], vertical=True,
         line=1.0, name="キャッチ")

    # 題字エリア：写真の下端（172mm）と仕上がり線（260mm）の中央に置く。
    # 所在地・名称は小さく灰色、「治部邸」を主役に、角印は施設名の右下（落款）
    y0 = 193
    text(s, RX0, y0, 140, 5, ["岡山県久米南町"], size=9, color=HAI, line=1.0)
    text(s, RX0, y0 + 6, 140, 5, ["農村型リゾートセンター"], face=MINCHO,
         size=10, color=HAI, bold=True, line=1.0)
    text(s, RX0 - 1, y0 + 11, 75, 25, ["治部邸"], face=MINCHO, size=56,
         color=BUDOU, bold=True, line=1.0, name="施設名")
    seal(s, RX0 + 63, y0 + 21, 14, "一日\n一組", fsize=10.5)
    text(s, RX0, y0 + 40, 80, 5, ["JIBU-TEI"], face=MINCHO, size=9,
         color=HAI, bold=True, line=1.0)

    # ===== 表4（左）裏表紙 =====
    section_head(s, LX0, TOP, "ご利用案内")

    # --- グループA：料金・時間・予約
    y = 28
    sub_head(s, LX0, y, "ご利用料金")
    tw = 106  # 表の幅（価格を項目の近くに置くため全幅にしない）
    ty = info_table(s, LX0, y + 6.5, tw, [
        ("宿泊（1泊）", "大人"),
        ("", "こども（3歳〜小学生）"),
        ("時間利用", "研修・休憩など（9:00〜22:00）"),
        ("時間延長", "アーリーイン・レイトアウト"),
    ], label_w=24, name="料金表", spans={0: 2})
    for i, price in enumerate(["3,130円", "2,080円", "1時間 1,030円", "1時間 1,030円"]):
        text(s, LX0 + tw - 42, y + 6.5 + i * ROW_H, 40, ROW_H, [price], size=8.5,
             bold=True, color=SUMI, align="r", anchor="m", line=1.0)
    text(s, LX0 + tw + 5, y + 6.5, LX1 - LX0 - tw - 5, 30, [
        "1名様からご利用いただけます。",
        "料金は1名1泊あたり。",
        "3歳未満は無料です。",
        "お支払いは当日、現地で現金にて。",
        [("こどもの年齢区分・3歳未満の料金、時間利用が1名単位か施設単位か " + KAKUNIN,
          {"color": BENGARA, "size": 7.5})],
    ], size=8, color=HAI, line=1.3, space_after=0.8, name="料金の注記")

    y = ty + 7
    col_w = (LX1 - LX0 - 6) / 2
    cx = LX0 + col_w + 6
    sub_head(s, LX0, y, "ご利用時間")
    sub_head(s, cx, y, "ご予約")
    t1 = info_table(s, LX0, y + 6.5, col_w, [
        ("チェックイン", "16:00〜18:00"),
        ("チェックアウト", "10:00"),
        ("時間利用", "9:00〜22:00"),
    ], label_w=24, name="時間表")
    t2 = info_table(s, cx, y + 6.5, col_w, [
        ("受付", [("完全予約制・3日前まで", {}), (" " + KAKUNIN, {"color": BENGARA, "size": 7.5})]),
        ("方法", "予約ページ（QR）・電話・メール"),
    ], label_w=10, name="予約表")
    text(s, cx, t2 + 2, col_w, 5, ["※到着が予定より30分以上遅れる際は、お電話を。"],
         size=8, color=HAI, line=1.0, name="到着の注記")

    # --- グループB：アクセス（地図枠の上端＝本文の上端）
    y = t1 + 9
    sub_head(s, LX0, y, "アクセス")
    assert abs(y + 6.5 - MAP_Y) < 0.2, y + 6.5   # 地図枠（PHOTOS_OUTER）の上端と本文の上端をそろえる
    ax = LX0 + 72 + 5
    H = {"bold": True, "color": BENGARA}
    acc = text(s, ax, y + 6.5, LX1 - ax, 60, [
        [("車で", H)],
        "山陽自動車道 岡山ICから約40分",
        "中国自動車道 津山IC・院庄ICから約30分",
        [("電車で", H)],
        "JR津山線 弓削駅からタクシーで約10分",
        [("町内の移動に", H)],
        "デマンド交通「カッピーのりあい号」",
        "町内どこでも1回300円（予約制の乗合）",
        [("予約 TEL 0120-728-306・アプリ ", {}),
         (KAKUNIN, {"color": BENGARA, "size": 7.5})],
        [("駐車場", H)],
        "普通車20台・大型車5台",
    ], size=8.5, line=1.38, name="アクセス本文")
    for i, para in enumerate(acc.text_frame.paragraphs):  # グループの間を約2mm空ける
        if i and para.text in ("電車で", "町内の移動に", "駐車場"):
            para.space_before = fpt(5.5)

    # 連絡先ボックス：左＝連絡先（項目名と内容の2列で頭をそろえる）／右＝区切り線＋案内文＋QR
    by, bh = 196, 54
    bg = rect(s, LX0, by, LX1 - LX0, bh, KINARI, name="お問い合わせ背景")
    s.shapes._spTree.insert(2, bg._element)  # 最背面へ（QRコード枠の下に）
    sub_head(s, LX0 + 6, by + 5, "ご予約・お問い合わせ")
    text(s, LX0 + 6, by + 12.5, 90, 10, ["農村型リゾートセンター 治部邸"], face=MINCHO,
         size=13, bold=True, color=SUMI, line=1.0)
    text(s, LX0 + 6, by + 21, 90, 6, [[("TEL ", {"size": 9, "bold": True, "color": BENGARA}),
                                       ("086-728-2677", {"size": 16, "bold": True, "color": BENGARA})]],
         line=1.0)
    info = [("住所", "〒709-3632　岡山県久米郡久米南町山手37"),
            ("MAIL", "jibutei.kumenan@gmail.com"),
            ("WEB", "sites.google.com/site/jibuteikumenan"),
            ("管理", "特定非営利活動法人 らんたん")]
    text(s, LX0 + 6, by + 30, 12, 20, [a for a, _ in info], size=8.5, bold=True,
         line=1.35, name="連絡先_項目")
    text(s, LX0 + 18, by + 30, 72, 20, [b for _, b in info], size=8.5,
         line=1.35, name="連絡先_内容")
    _, qx, qy, qw, qh, _ = PHOTOS_OUTER[2]
    vline(s, qx - 37, by + 9, bh - 18, KINCHA, 0.5)
    text(s, qx - 32, qy, 30, qh, ["ご予約・備品の", "ご案内は", "こちらから"], size=8.5,
         color=SUMI, bold=True, anchor="m", line=1.4, name="QRの案内")

    s.notes_slide.notes_text_frame.text = NOTES_OUTER
    return s


# ------------------------------------------------------------------ スライド2：中面（表2｜表3）
def build_inner(prs, layout):
    s = prs.slides.add_slide(layout)
    name_placeholders(s)

    # ===== 表2（左）=====
    # 見出し：本文と重ならない短い「つかみ」。本文は2段組（1行約24字）
    y = 111
    section_head(s, LX0, y, "白壁の内に息づく、豪農の暮らし")
    text(s, LX0, y + 15, LX1 - LX0, 30, [
        "治部邸は、ぶどう畑のひろがる久米南町山手地区の高原エリアに、白壁をめぐらし豪壮な屋敷門を構えた江戸時代の豪農の屋敷です。"
        "約670年前、九州日向国（宮崎県）から戦乱を逃れてこの地に帰農した旧庄屋・治部家の屋敷を、久米南町が受け継ぎ、宿として整備しました。",
        "団体旅行や企業研修、バーベキュー、演奏会など、幅広くご利用いただけます。",
    ], size=9, line=1.6, align="j", space_after=2, cols=2, col_gap=8, name="表2本文")

    # 特徴（大きな文字＋小さな単位 ― 全カード共通の書式。上下の余白は約5mm）
    sy, sh = 155, 33
    BIG = {"size": 24, "bold": True, "color": BENGARA, "face": MINCHO}
    UNIT = {"size": 11, "bold": True, "color": BENGARA, "face": MINCHO}
    stats = [
        ("貸し切り", [("1", BIG), ("日", UNIT), ("1", BIG), ("組", UNIT)], "屋敷をまるごと\nご利用いただけます"),
        ("宿泊定員", [("25", BIG), ("名まで", UNIT)], "団体・グループでの\n合宿や旅行に"),
        ("治部家の歴史", [("約", UNIT), ("670", BIG), ("年", UNIT)], "治部家がこの地に\n移り住んでから"),
    ]
    sw = (LX1 - LX0 - 8) / 3
    for i, (lab, big, cap) in enumerate(stats):
        x = LX0 + i * (sw + 4)
        rect(s, x, sy, sw, sh, KINARI, name=f"特徴カード{i+1}")
        text(s, x, sy + 5, sw, 4, [lab], size=8, bold=True, color=HAI, align="c", line=1.0)
        text(s, x, sy + 9.5, sw, 10, [big], align="c", anchor="b", line=1.0)
        text(s, x, sy + 21.5, sw, 8, cap.split("\n"), size=7.5, align="c", line=1.3)

    # 過ごし方（金茶の罫＋項目名＋説明。バーベキューの注記は項目の直下）
    gy = 195
    sub_head(s, LX0, gy, "こんな過ごし方に")
    scenes = [("合宿・研修", "大広間で勉強会や\nミーティングを", None),
              ("同窓会・家族旅行", "気兼ねなく\n貸し切りで", None),
              ("バーベキュー・花火", "季節の良い日は\n庭でにぎやかに", "※事前にお問い合わせ\nください"),
              ("撮影・演奏会", "ロケやコスプレ撮影、\n演奏会の会場にも", None)]
    cw = (LX1 - LX0 - 12) / 4
    for i, (t, d, note) in enumerate(scenes):
        x = LX0 + i * (cw + 4)
        hline(s, x, gy + 9, cw, KINCHA, 0.75)
        text(s, x, gy + 11.5, cw, 5, [t], size=9, bold=True, line=1.0, name=f"過ごし方{i+1}")
        text(s, x, gy + 18, cw, 9, d.split("\n"), size=8, color=HAI, line=1.35)
        if note:
            text(s, x, gy + 27, cw, 9, note.split("\n"), size=8, color=BENGARA, line=1.3,
                 name="バーベキューの注記")

    # 自炊の案内（食事・備品）：ページ下端までの余白を、利用前に知っておきたい情報で埋める
    iy, ih = 235, BOTTOM - 235
    rect(s, LX0, iy, LX1 - LX0, ih, KINARI, name="自炊の案内_背景")
    text(s, LX0 + 6, iy, 40, ih, ["自炊スタイルの宿です"], face=MINCHO, size=10.5,
         bold=True, anchor="m", line=1.0, name="自炊の案内_見出し")
    vline(s, LX0 + 48, iy + 3.5, ih - 7, KINCHA, 0.5)
    text(s, LX0 + 52, iy, LX1 - LX0 - 58, ih, [
        "食事の提供はありません。食材はお持ち込みください。",
        "寝具・冷暖房・調理器具あり。その他の備品はホームページで。",
    ], size=8.5, anchor="m", line=1.4, space_after=1, name="自炊の案内")

    # ===== 表3（右）=====
    section_head(s, RX0, TOP, "暮らすように過ごす、屋敷のしつらえ")
    # 主役の和室（大）＋ 台所・浴室・寝室（小）
    _, x, yy, w, h, _ = PHOTOS_INNER[1]
    text(s, x, yy + h + 1.5, w, 5, [[("和室　", {"bold": True, "face": MINCHO, "size": 9.5}),
                                     ("襖を開ければ続き間。縁側から庭を一望できます。", {"size": 8.5})]], line=1.0)
    caps = [("台所", "土間にシステムキッチンを完備。"),
            ("浴室", "4〜5人で入れる大きめの浴槽。"),
            ("寝室", "ふとんを敷いて和室でゆったり。")]
    for (t, d), (key, x, yy, w, h, _) in zip(caps, PHOTOS_INNER[2:5]):
        text(s, x, yy + h + 1.5, w, 9, [[(t, {"bold": True, "face": MINCHO, "size": 9.5})],
                                        [(d, {"size": 7.8})]], line=1.2)

    # 間取り図：1階・2階を左右に並べる（枠の比率は仮。実物の図に合わせて調整）
    sub_head(s, RX0, 129.5, "間取り図")
    for lab, (key, x, yy, w, h, _) in zip(("1階", "2階"), PHOTOS_INNER[5:7]):
        text(s, x, yy - 4.5, w, 4, [lab], face=MINCHO, size=9, bold=True, line=1.0,
             name=f"間取り図_{lab}")

    # 周辺（4か所を写真つきで横に並べる。位置は表4の地図に）
    vy = 191
    section_head(s, RX0, vy, "久米南町の見どころ")
    text(s, RX0 + 80, vy + 1, 80, 8, ["位置は裏表紙の地図に掲載"], size=8, color=HAI,
         align="r", anchor="b", line=1.0, name="見どころの注記")
    spots = [("誕生寺", "法然上人生誕の地。御影堂・山門は国の重要文化財。"),
             ("道の駅くめなん", "特産の柚子を使った加工品やゆずソフトが人気。"),
             ("川柳公園", "約300の句碑が並ぶ「川柳の小径」を散策。"),
             ("時切稲荷神社", "通称「とっきりさま」。日を切って祈ると失せ物が見つかると伝わる。")]
    for (t, d), (key, x, yy, w, h, _) in zip(spots, PHOTOS_INNER[7:11]):
        text(s, x, yy + h + 1.5, w, 18, [[(t, {"bold": True, "size": 9, "face": MINCHO})], d],
             size=8, color=HAI, line=1.3, name=f"見どころ_{t}")

    s.notes_slide.notes_text_frame.text = NOTES_INNER
    return s


NOTES_OUTER = """【外面】左＝表4（裏表紙）／右＝表1（表紙）
・第7版：仕上がりをA5二つ折り（開いてA4横 297×210mm、塗り足し込みのスライド 303×216mm）に変更。レイアウトは第6版のまま約0.82倍に縮小（文字・罫線も同率）。以下の第6版以前の寸法・文字サイズはB5時の値（例：写真01＝151.5×141mm、地図＝約59×54mm、QR＝約24mm、キャッチ＝18pt、「治部邸」＝45.8pt）。
・表1：写真01は塗り足しまで全面に。縦書きキャッチ「江戸の豪農屋敷に泊まる」は句読点なしの縦1行で、22pt・字間3pt（第6版）。短冊は使わず写真の上に直接置くので、写真の空や白壁など邪魔にならない位置へ移動して調整する。写真が暗い場合は文字を白にするか、薄い影を付ける。
・表1：施設名「治部邸」が主役。「岡山県久米南町」「農村型リゾートセンター」は灰色の小さな文字に下げ、「一日一組」の角印は施設名の右下に寄せて落款として一体のロゴにした（第4版）。「治部邸」の3文字は筆文字の題字（書家に依頼、または筆文字フォント）への差し替えを検討。
・第6版：キャッチを縦1行に／題字エリアを写真の下端と仕上がり線の中央に置き、「治部邸」を56ptに／表は縞をやめ、項目列に生成りの地＋横の細罫（上下は金茶、行の間は淡い金茶）。縦罫は線が増えて重くなるため使わない／利用時間の「休業日」を削除、予約表の「到着」を表の下の※注記に／連絡先は項目名と内容を2列に分けて頭をそろえ、右は区切り線＋案内文＋QRコードを並べて間延びを解消。
・表4：「料金・時間・予約」と「アクセス」の2グループ構成。表はすべて同じ書式・行の高さ。写真02の地図には、表3の見どころ4か所の位置も入れる（第4版）。
・第5版（デザイン改善ドキュメントの優先度「中」を反映）：料金表は幅を詰めて価格を項目の近くに置き、宿泊の2行を1つの縞と結合した項目名でまとめ、注記は表の右に／予約表の「定員」は表2の特徴カードと重なるので削除／アクセスはグループ間に約2mmの間隔を入れ、駐車場も見出し＋本文の同じ書式に、地図を大きく（70×60mm）／連絡先のURLは https:// を省き、QRコードを大きく（29mm）して主役に。
・第4版（デザイン改善ドキュメントの優先度「高」を反映）：見出しは墨、強調は弁柄、金茶は罫線のみ、葡萄は施設名だけ／番号の角印と小見出しの■を廃止し、見出しは明朝＋金茶の細罫に／最小 7.5pt、本文 8.5〜9pt・游ゴシック Medium、灰色は 8pt 以上。
・第3版（利用者目線レビューを反映）：料金注記に「1名様から」、小人→「こども（3歳〜小学生）」、価格は表と同じ大きさ（大きく扱わない）、到着連絡の基準を「予定より」に、QRの飛び先を予約案内ページ（新設）に。
【要確認（※要確認の赤字は確認後に削除）】
・こどもの年齢区分：「3歳〜中学校就学前」（公式）と「4歳〜小学生」の2通りの掲載あり。第3版は公式に合わせて「3歳〜小学生」と表記。3歳未満を無料と記載したので、料金を確認。
・QRコードの飛び先となる予約案内ページ（予約方法・備品の案内）を用意し、そのURLでQRコードを作る。
・予約期限：町公式＝3日前／別サイト＝7日前。
・時間利用料金の単位（1名／施設）、税込表記、料金の最新値。
・デマンド交通「カッピーのりあい号」：運賃300円、予約TEL 0120-728-306、アプリ予約、8日前から予約可、平日7:30〜18:30・土日祝8:00〜17:00、年末年始運休（町公式より。最新情報を確認）。町外へは行けない。
・管理団体：特定非営利活動法人 らんたん（治部邸Googleサイト・町公式より）。
出典：jibutei.net／sites.google.com/site/jibuteikumenan／久米南町公式（治部邸、デマンド交通カッピーのりあい号）／岡山観光WEB"""

NOTES_INNER = """【中面】左＝表2／右＝表3（表紙を開いて最初に見える見開き）
・第7版：仕上がりをA5二つ折り（開いてA4横）に変更し、全体を約0.82倍に縮小。以下の第6版以前の寸法はB5時の値（例：写真04＝151.5×85.5mm、和室＝約131×41mm、間取り図＝各約63×36mm、見どころ写真＝各約31×20mm）。
・第4版（デザイン改善ドキュメントの優先度「高」を反映）：表2の見出しを短い「つかみ」に替え、本文を2段組に（1行約24字）。表3は和室を大きく1枚＋台所・浴室・寝室の3枚に。写真08は庭から寝室（ふとんを敷いた和室）に変更。見どころは写真をやめて文字の2×2にし、位置は表4の地図に載せる。見出しの角印（壱〜参）を廃止。
・表2の見出し「白壁の内に息づく、豪農の暮らし」は仮のコピー。差し替え可。
・表2：本文は久米南町公式の紹介文「ぶどう畑のひろがる久米南町山手地区の高原エリアに、白壁をめぐらし豪壮な屋敷門を構えた江戸時代の豪農の屋敷です。」および治部邸公式サイトのキャッチから引用・再構成。
・特徴カード：1日1組／25名まで／約670年（治部家がこの地に移り住んでから。建物の築年数ではない）。第6版で3枚とも数字のカードにそろえ、上下の余白を約5mmに広げた。第3版で価格のカードを外した（価格は表4の料金表のみ）。
・第6版：「こんな過ごし方に」の下に「自炊スタイルの宿です」の案内枠を新設（食事の提供なし・食材はお持ち込み／寝具・冷暖房・調理器具あり、その他の備品はホームページで）。表3の備品の案内とカード3枚目の内容をここにまとめた。
・表3：設備4カット→間取り図（1階・2階）→久米南町の見どころ4件（誕生寺・道の駅くめなん・川柳公園・時切稲荷神社）。
・第6版：間取り図を1階・2階の2枠を左右に並べる形に（各77×44mm、比率は仮）。実物の図を見て、2階が小さければ1階の枠を広げるなど比率を決め直す。
・第6版：見どころの「北庄・上籾の棚田」を時切稲荷神社に差し替え、4か所に写真09〜12の枠を付けた。見どころの写真は、町・観光協会の提供写真など許諾を得たものを使う。既存の図面をそのまま載せず、部屋名と畳数だけを入れた簡略図に描き直す。挿入後は「図の形式→トリミング→枠に合わせる」で切れずに全体を表示。
・第5版（デザイン改善ドキュメントの優先度「中」を反映）：「こんな過ごし方に」の丸アイコンをやめ、金茶の罫＋項目名＋説明に。バーベキューの注記は項目の直下へ／間取り図は4:3の仮枠にし、右に備品の案内を置いた。
【要確認】
・移住年は町公式で「文和元年（1353年）」、他資料で1352年。第3版は「約670年前」と年数で表記（どちらの年でも約670年前）。
・「久米南町が受け継ぎ、宿として整備」：平成元年に町へ寄贈、平成2年に宿泊施設として整備（施設情報.md）。
・浴室「4〜5人が一度に入れる」は岡山観光WEB記事より。
・時切稲荷神社：通称「とっきりさま」。日を切って（期限を決めて）祈ると失せ物が見つかると伝わる（岡山観光WEBより）。紹介文を町・神社に確認。
出典：久米南町公式、jibutei.net、岡山観光WEB、じゃらんnet・Yahoo!トラベル・まっぷる（人気スポット）"""


# ------------------------------------------------------------------ ダミー画像
def dummy_image(key, w_mm, h_mm, label):
    os.makedirs(DUMMY_DIR, exist_ok=True)
    scale = 6  # px/mm（確認用なので軽め）
    W, H = int(w_mm * scale), int(h_mm * scale)
    im = Image.new("RGB", (W, H), "#" + PH_FILL)
    d = ImageDraw.Draw(im)
    step = 28
    for i in range(-H, W, step):
        d.line([(i, 0), (i + H, H)], fill="#CFC8BA", width=2)
    d.rectangle([0, 0, W - 1, H - 1], outline="#B7AE9E", width=3)
    font_path = "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"
    fs = max(14, min(int(H / 9), int(W / 22), 40))
    font = ImageFont.truetype(font_path, fs, index=0)
    lines = label.replace("｜", "\n").split("\n")
    bbs = [d.textbbox((0, 0), ln, font=font) for ln in lines]
    th = sum(b[3] - b[1] for b in bbs) + (len(lines) - 1) * fs * 0.4
    yy = (H - th) / 2
    for ln, b in zip(lines, bbs):
        tw = b[2] - b[0]
        pad = 8
        d.rectangle([(W - tw) / 2 - pad, yy - pad / 2, (W + tw) / 2 + pad,
                     yy + (b[3] - b[1]) + pad], fill="#F7F4EE")
        d.text(((W - tw) / 2, yy - b[1]), ln, font=font, fill="#4E3550")
        yy += (b[3] - b[1]) + fs * 0.4
    path = os.path.join(DUMMY_DIR, key + ".png")
    im.save(path)
    return path


def fill_dummies(slide, defs):
    by_name = {ph.name: ph for ph in slide.placeholders}
    for key, x, y, w, h, label in defs:
        ph = by_name["写真枠_" + key]
        ph.insert_picture(dummy_image(key, w * SX, h * SY, label.split("　")[0]))


# ------------------------------------------------------------------ main
def build(with_dummy):
    PH_SEQ[0] = 10
    prs, lo, li, _, _ = build_base()
    s1 = build_outer(prs, lo)
    s2 = build_inner(prs, li)
    if with_dummy:
        fill_dummies(s1, PHOTOS_OUTER)
        fill_dummies(s2, PHOTOS_INNER)
    prs.core_properties.title = "リゾートセンター治部邸 パンフレット ラフ（A4二つ折り・仕上がりA5）"
    prs.core_properties.author = ""
    return prs


if __name__ == "__main__":
    os.makedirs(OUT_DIR, exist_ok=True)
    a = os.path.join(OUT_DIR, "治部邸パンフレット_ラフ.pptx")
    b = os.path.join(OUT_DIR, "治部邸パンフレット_ラフ_ダミー写真入り.pptx")
    build(False).save(a)
    build(True).save(b)
    print(a)
    print(b)
