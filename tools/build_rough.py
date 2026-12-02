# -*- coding: utf-8 -*-
"""
リゾートセンター治部邸 パンフレット（B5二つ折り・4ページ）ラフ生成スクリプト

出力:
  02_ラフ/治部邸パンフレット_ラフ.pptx             … 写真枠は空（クリックして写真を挿入）
  02_ラフ/治部邸パンフレット_ラフ_ダミー写真入り.pptx … 写真枠にダミー画像を入れた確認用

スライド = 見開き1面（B5×2 = 364×257mm）＋塗り足し3mm → 370×263mm
  スライド1: 外面（左=表4 裏表紙 / 右=表1 表紙）
  スライド2: 中面（左=表2 / 右=表3）

使い方:  python3 tools/build_rough.py
"""
from io import BytesIO
import os

import qrcode

from lxml import etree
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Mm, Pt

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT_DIR = os.path.join(ROOT, "02_ラフ")
DUMMY_DIR = os.path.join(OUT_DIR, "_dummy_images")

# ------------------------------------------------------------------ 寸法
BLEED = 3.0
PAGE_W, PAGE_H = 182.0, 257.0            # B5（JIS）
SLIDE_W = PAGE_W * 2 + BLEED * 2         # 370
SLIDE_H = PAGE_H + BLEED * 2             # 263
FOLD_X = BLEED + PAGE_W                  # 185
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
BUDOU = "4E3550"    # 葡萄（見出し）
KINCHA = "A98654"   # 金茶（細部）
KINARI = "F4EEE2"   # 生成り（地色パネル）
HAI = "7D766D"      # 灰（キャプション）
WHITE = "FFFFFF"
PH_FILL = "D9D3C7"  # 写真枠の仮色

MINCHO = "游明朝"
GOTHIC = "游ゴシック"

SITE_URL = "https://sites.google.com/site/jibuteikumenan/"


def rgb(h):
    return RGBColor.from_string(h)


# ------------------------------------------------------------------ テキスト
def _set_font(run, face, size, color, bold=False):
    f = run.font
    f.size = Pt(size)
    f.bold = bold
    f.color.rgb = rgb(color)
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", "ja-JP")
    for tag in ("a:latin", "a:ea"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", face)


def text(slide, x, y, w, h, paras, *, face=GOTHIC, size=8.5, color=SUMI,
         bold=False, align="l", anchor="t", vertical=False, line=1.35,
         space_after=0.0, name=None):
    """paras: list[str | list[(text, opts)]]。opts で face/size/color/bold を上書き。"""
    tb = slide.shapes.add_textbox(Mm(x), Mm(y), Mm(w), Mm(h))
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
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER,
                       "r": PP_ALIGN.RIGHT, "j": PP_ALIGN.JUSTIFY}[align]
        p.line_spacing = line
        if space_after:
            p.space_after = Pt(space_after)
        runs = [(para, {})] if isinstance(para, str) else para
        for t, o in runs:
            r = p.add_run()
            r.text = t
            _set_font(r, o.get("face", face), o.get("size", size),
                      o.get("color", color), o.get("bold", bold))
    return tb


def rect(slide, x, y, w, h, fill, *, line=None, shape=MSO_SHAPE.RECTANGLE,
         name=None, line_w=0.5):
    s = slide.shapes.add_shape(shape, Mm(x), Mm(y), Mm(w), Mm(h))
    if name:
        s.name = name
    if fill:
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(fill)
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = rgb(line)
        s.line.width = Pt(line_w)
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
    ln = slide.shapes.add_connector(1, Mm(x), Mm(y), Mm(x + w), Mm(y))
    ln.line.color.rgb = rgb(color)
    ln.line.width = Pt(weight)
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


ROW_H = 7.2


def info_table(slide, x, y, w, rows, *, label_w=22, value_align="l",
               value_color=SUMI, value_bold=False, name="表"):
    """生成りの縞の表。rows: [(項目, 内容 or [(text,opts)...])]。戻り値＝表の下端y。"""
    for i, (a, b) in enumerate(rows):
        yy = y + i * ROW_H
        if i % 2 == 0:
            rect(slide, x, yy, w, ROW_H, KINARI, name=f"{name}_行{i+1}")
        text(slide, x + 2, yy, label_w, ROW_H, [a], size=9, bold=True,
             anchor="m", line=1.0)
        runs = b if isinstance(b, list) else [(b, {})]
        text(slide, x + 2 + label_w, yy, w - label_w - 4, ROW_H, [runs],
             size=9, color=value_color, bold=value_bold, anchor="m",
             align=value_align, line=1.0)
    return y + len(rows) * ROW_H


# ------------------------------------------------------------------ 写真枠（レイアウトの画像プレースホルダー）
PH_SEQ = [10]


def add_pic_placeholder(layout, key, x, y, w, h, prompt):
    idx = PH_SEQ[0]
    PH_SEQ[0] += 1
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
    <a:xfrm><a:off x="{Mm(x)}" y="{Mm(y)}"/><a:ext cx="{Mm(w)}" cy="{Mm(h)}"/></a:xfrm>
    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
    <a:solidFill><a:srgbClr val="{PH_FILL}"/></a:solidFill>
    <a:ln><a:noFill/></a:ln>
  </p:spPr>
  <p:txBody>
    <a:bodyPr lIns="72000" tIns="72000" rIns="72000" bIns="72000" anchor="ctr"><a:normAutofit/></a:bodyPr>
    <a:lstStyle>
      <a:lvl1pPr marL="0" indent="0" algn="ctr"><a:buNone/>
        <a:defRPr sz="900"><a:solidFill><a:srgbClr val="{SUMI}"/></a:solidFill>
          <a:latin typeface="{GOTHIC}"/><a:ea typeface="{GOTHIC}"/></a:defRPr>
      </a:lvl1pPr>
    </a:lstStyle>
    <a:p><a:r><a:rPr lang="ja-JP"/><a:t>{prompt}</a:t></a:r></a:p>
  </p:txBody>
</p:sp>"""
    layout.shapes._spTree.append(etree.fromstring(xml))
    return idx


# 写真枠の定義（キー, x, y, w, h, 内容）
PHOTOS_OUTER = [
    ("01_表紙_外観", FOLD_X + 3, 0, SLIDE_W - FOLD_X - 3, 172,
     "写真01｜白壁と屋敷門　右上は縦書き用に明るい余白を残す"),
    ("02_表4_地図", LX0, 108, 66, 69,
     "図02｜アクセス図　治部邸・弓削駅・周辺道路"),
    ("03_表4_QR", LX1 - 33.5, 202, 26, 26, "QRコード｜施設公式サイト"),
]
PHOTOS_INNER = [
    ("04_表2_縁側と庭", 0, 0, FOLD_X - 3, 98, "写真04｜縁側から眺める庭　縁側の奥行きが伝わる横位置"),
    ("05_表3_和室", RX0, 25, 88, 51, "写真05｜和室　襖を開けて続き間を見通す構図"),
    ("06_表3_台所", RX0, 94, 50, 28, "写真06｜台所　土間と調理台"),
    ("07_表3_浴室", RX0 + 55, 94, 50, 28, "写真07｜浴室　浴槽の広さが分かる構図"),
    ("08_表3_寝具", RX0 + 110, 94, 50, 28, "写真08｜寝具　和室に布団を敷いた状態"),
    ("09_表3_間取り図", RX0 + 92, 25, 68, 51, "図09｜間取り図　施設確認済みの図を全体表示"),
    ("10_周辺_誕生寺", RX0, 158, 77.5, 26, "写真10｜誕生寺　御影堂または山門"),
    ("11_周辺_道の駅", RX0 + 82.5, 158, 77.5, 26, "写真11｜道の駅くめなん　柚子の特産品"),
    ("12_周辺_川柳公園", RX0, 206, 77.5, 26, "写真12｜川柳公園　句碑の並ぶ小径"),
    ("13_周辺_棚田", RX0 + 82.5, 206, 77.5, 26, "写真13｜北庄・上籾の棚田　田の重なりが見える横位置"),
]

# ------------------------------------------------------------------ プレゼン骨格
def build_base():
    prs = Presentation()
    prs.slide_width = Mm(SLIDE_W)
    prs.slide_height = Mm(SLIDE_H)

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
    for name, val in (("dk2", BUDOU), ("lt2", KINARI), ("accent1", BENGARA),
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
        g.set("id", str(gid)); g.set("orient", "vert"); g.set("pos", str(u(v)))
        gid += 1
    for h in horz:
        g = etree.SubElement(gl, f"{{{p15}}}guide")
        g.set("id", str(gid)); g.set("pos", str(u(h)))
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

    # 表1　写真の右端に明るい余白を取る構図。各列は別々に移動できる。
    text(s, 343, 18, 11, 66, ["江戸の豪農屋敷に"], face=MINCHO,
         size=21, bold=True, color=SUMI, vertical=True, line=1.0,
         name="縦書きキャッチ・右列")
    text(s, 332, 47, 11, 38, ["泊まる"], face=MINCHO, size=21,
         bold=True, color=SUMI, vertical=True, line=1.0,
         name="縦書きキャッチ・左列")

    title_x = RX0 + 5
    text(s, title_x, 186, 140, 6, ["岡山県 久米南町"], size=9,
         color=SUMI, line=1.0)
    hline(s, title_x, 196, 18, weight=0.8)
    text(s, title_x, 202, 125, 6, ["農村型リゾートセンター"], size=9.5,
         line=1.0)
    text(s, title_x - 1, 209, 80, 28, ["治部邸"], face=MINCHO,
         size=55, color=BUDOU, bold=True, line=1.0, name="施設名")
    seal(s, title_x + 64, 216, 14, "一日\n一組", fsize=10)
    text(s, title_x, 238, 62, 5, ["JIBU-TEI"], face=MINCHO,
         size=9, line=1.0)

    # 表4　料金と時間を見比べ、予約先をすぐ探せる構成。
    text(s, LX0, TOP, 155, 10, ["ご利用案内"], face=MINCHO, size=20,
         bold=True, line=1.0)
    col_w = 77
    col2 = LX1 - col_w
    for x, title in [(LX0, "宿泊料金（1名1泊）"), (col2, "ご利用時間")]:
        text(s, x, 30, col_w, 7, [title], face=MINCHO,
             size=13, bold=True, line=1.0)
        hline(s, x, 38, col_w)
    info_table(s, LX0, 40, col_w, [
        ("大人", "3,130円"), ("小人", "2,080円"),
    ], label_w=25, value_align="r", value_color=BENGARA, value_bold=True,
        name="宿泊料金表")
    info_table(s, col2, 40, col_w, [
        ("チェックイン", "16:00〜18:00"), ("チェックアウト", "10:00"),
    ], label_w=30, value_align="r", name="宿泊時間表")
    text(s, LX0, 57, col_w, 15, [
        "当日、現地で現金にてお支払いください。",
        "食事は持ち込み・自炊です。",
    ], size=9, line=1.25)
    text(s, col2, 57, col_w, 15, [
        "日帰りの研修・休憩　9:00〜22:00", "休業日　年末年始",
    ], size=9, line=1.25)
    text(s, LX0, 72, 160, 14, [
        "宿泊の早めのチェックイン・延長は1時間1,030円です。",
        "小人の対象年齢、日帰り利用の料金、予約期限は施設へお問い合わせください。",
        "チェックインが予定より30分以上遅れる場合は、施設へご連絡ください。",
    ], size=9, line=1.22)

    text(s, LX0, 93, 135, 8, ["アクセス"], face=MINCHO, size=16,
         bold=True, line=1.0)
    hline(s, LX0, 103, 160)
    # 左にアクセス図、右に手段別案内。位置や経路の実測値は作図元で確認する。
    ax = LX0 + 72
    for y, title, lines in [
        (108, "車で", ["岡山ICから約40分", "津山IC・院庄ICから約30分"]),
        (130, "鉄道で", ["JR津山線 弓削駅からタクシーで約10分"]),
        (145, "町内の移動", ["予約制乗合「カッピーのりあい号」",
                         "乗車の予約　0120-728-306 またはアプリ"]),
        (168, "駐車場", ["普通車20台・大型車5台"]),
    ]:
        text(s, ax, y, LX1 - ax, 5, [title], size=9.5,
             bold=True, line=1.0)
        text(s, ax, y + 6, LX1 - ax, 13, lines, size=9, line=1.22)

    by = 188
    panel = rect(s, LX0, by, 160, BOTTOM - by, KINARI,
                 name="予約・問い合わせ背景")
    s.shapes._spTree.insert(2, panel._element)
    cx = LX0 + 6
    text(s, cx, by + 5, 115, 7, ["ご予約・お問い合わせ"], face=MINCHO,
         size=14, bold=True, line=1.0)
    text(s, cx, by + 15, 116, 6, ["完全予約制。電話・メール・予約サイトで受け付けます。"],
         size=9, line=1.0)
    text(s, cx, by + 22, 100, 10, [[("電話  ", {"size": 9}),
                                     ("086-728-2677", {"size": 17})]],
         bold=True, color=BENGARA, line=1.0)
    text(s, cx, by + 34, 119, 23, [
        "メール　jibutei.kumenan@gmail.com",
        "〒709-3632　岡山県久米郡久米南町山手37",
        "農村型リゾートセンター 治部邸",
        "管理　特定非営利活動法人 らんたん",
    ], size=9, line=1.2)
    text(s, LX1 - 37, 232, 33, 6, ["施設公式サイト"], size=9,
         bold=True, align="c", line=1.0)
    s.notes_slide.notes_text_frame.text = NOTES_OUTER
    return s


# ------------------------------------------------------------------ スライド2：中面（表2｜表3）
def build_inner(prs, layout):
    s = prs.slides.add_slide(layout)
    name_placeholders(s)

    # 表2。縁側の写真のすぐ下から本文を読み始められるようにする。
    text(s, LX0, 105, 160, 12, ["縁側に腰をおろして。"],
         face=MINCHO, size=23, bold=True, line=1.0, name="表2見出し")
    text(s, LX0, 122, 101, 58, [
        "ぶどう畑が広がる岡山・久米南町の高台。屋敷門をくぐると、白壁に囲まれた庭と、庭を望む縁側があります。",
        "江戸時代の豪農屋敷を、平成元年に久米南町が修復しました。旧庄屋・治部家が暮らした一棟を、今は家族や仲間で貸し切れます。",
        "食事は各自でご用意ください。持ち込んだ食材は土間の台所で調理できます。",
    ], size=10, line=1.38, space_after=4, name="治部邸の紹介")

    # 数字と単位を同じ行に組んで、一棟貸切と定員を拾い読みできるようにする。
    stat_x, stat_w = LX0 + 109, 51
    rect(s, stat_x, 121, stat_w, 55, KINARI, name="宿泊の特徴")
    large = {"size": 22, "bold": True, "color": BENGARA, "face": MINCHO}
    unit = {"size": 10, "bold": True, "color": BENGARA, "face": MINCHO}
    stats = [
        ("一棟貸切", [("1", large), ("日", unit), ("1", large), ("組", unit)]),
        ("宿泊定員", [("25", large), ("名まで", unit)]),
    ]
    for i, (label, number) in enumerate(stats):
        y = 125 + i * 26
        text(s, stat_x + 5, y, stat_w - 10, 5, [label], size=9, bold=True, line=1.0)
        text(s, stat_x + 5, y + 5.5, stat_w - 10, 13, [number], line=1.0)

    text(s, LX0, 184, 160, 8, ["屋敷での過ごし方"], face=MINCHO, size=16,
         bold=True, line=1.0)
    hline(s, LX0, 195, 160)
    scenes = [
        ("合宿・研修", "続き間の和室に集まり、勉強会や打ち合わせを。"),
        ("同窓会・家族旅行", "一緒に夕食を作り、食卓を囲んで語り合う。"),
        ("バーベキュー・花火", "庭でのご利用は、予約時に施設へご相談ください。"),
        ("撮影・演奏会", "白壁の屋敷でロケ撮影を。和室は演奏会にも。"),
    ]
    for i, (title, description) in enumerate(scenes):
        x = LX0 + (i % 2) * 83
        y = 199 + (i // 2) * 26
        text(s, x, y, 77, 7, [title], face=MINCHO, bold=True, size=12, line=1.0)
        text(s, x, y + 8, 77, 14, [description], size=9.5, line=1.3)

    # 表3。和室と間取り図を並べ、設備の写真を一段にまとめる。
    text(s, RX0, TOP, 160, 9, ["屋敷の間取りとしつらえ"],
         face=MINCHO, size=17, bold=True, line=1.0)
    captions = [
        ("和室", "襖を開けると、四間続きの大広間に。"),
        ("台所", "土間にある自炊用の台所。"),
        ("浴室", "ゆったりした大きめの浴槽。"),
        ("寝具", "夜は和室に布団を敷いて。"),
        ("間取り図", ""),
    ]
    for (title, caption), (_, x, y, w, h, _) in zip(captions, PHOTOS_INNER[1:6]):
        text(s, x, y + h + 1.2, w, 6, [title], size=10.5, face=MINCHO, bold=True, line=1.0)
        if caption:
            text(s, x, y + h + 7, w, 8, [caption], size=9, line=1.12)

    hline(s, RX0, 143, 160)
    text(s, RX0, 147, 160, 8, ["久米南町をめぐる"], face=MINCHO,
         size=16, bold=True, line=1.0)
    spots = [
        ("誕生寺", "法然上人誕生の地。国の重要文化財・御影堂と山門。"),
        ("道の駅くめなん", "町特産の柚子のお菓子や、ゆずソフトを味わう。"),
        ("川柳公園", "約300の句碑が並ぶ「川柳の小径」を散策。"),
        ("北庄・上籾の棚田", "「日本の棚田百選」に選ばれた二つの棚田。"),
    ]
    for (title, caption), (_, x, y, w, h, _) in zip(spots, PHOTOS_INNER[6:]):
        text(s, x, y + h + 1.5, w, 6, [title], size=11, face=MINCHO, bold=True, line=1.0)
        text(s, x, y + h + 7.5, w, 11, [caption], size=9, line=1.2)

    s.notes_slide.notes_text_frame.text = NOTES_INNER
    return s


NOTES_OUTER = """【第3版・外面】左＝裏表紙、右＝表紙
表紙の外観写真は折り目から3mm離して配置。屋敷門を中央〜左寄りに写し、右上の白壁や空に縦書き2列を置く。実写真を入れたら文字と屋根・門が重ならないように各列を移動する。
施設サイト https://sites.google.com/site/jibuteikumenan/ 。QRは原寸で読み取りテストを行う。地図には施設・弓削駅・主要な進入路を表示し、施設に経路を確認する。
【料金・予約の校正】大人3,130円・小人2,080円は町・施設の掲載額。発行前に現行料金、税込表記、延長料金を確認する。小人の年齢は「3歳〜中学校就学前」「4歳〜小学生」、申込期限は「3日前」「7日前」と資料間で異なる。研修・休憩の時間利用は掲載値1時間1,030円の課金単位を要確認。チェックイン予定から30分以上遅れる場合の連絡方法、現行の予約サイト・メール・管理者名も施設で確認する。
【交通】乗合の運賃（掲載資料は1回300円）・予約電話・アプリ・運行日・駐車料金は発行前に確認する。
出典　久米南町「久米南町リゾートセンター『治部邸』」「デマンド交通カッピーのりあい号」、治部邸公式サイト・Googleサイト、岡山観光WEB。参照先は 01_調査/施設情報.md。"""

NOTES_INNER = """【中面・第3版】左＝表2／右＝表3
表2　写真04は縁側の奥行きと庭を写した横位置。折り位置の手前3 mmに余白を取る。見出しから左の短い本文へ読み進め、右の数字で貸切と定員を確かめられる構成。
表3　写真05は襖を開いた和室。図09には、施設確認済みの間取り図を「トリミング→枠に合わせる」で入れる。入口・和室・台所・浴室の表記を写真キャプションと合わせ、B5原寸で室名が読めることを確認する。写真08は宿泊時の布団。周辺4件は2列に配置する。
【校正時】撮影・利用許諾を確認した写真に差し替える。寝具の現行仕様、庭でのバーベキュー・花火の利用条件は施設に確認。治部家の移住年は資料に異説がある。
出典　久米南町公式「久米南町リゾートセンター『治部邸』」、治部邸公式サイト、岡山観光WEB「泊まれる豪農屋敷『治部邸』」、久米南町の観光案内。詳細は01_調査/施設情報.md。"""


# ------------------------------------------------------------------ ダミー画像
def dummy_image(key, w_mm, h_mm, label):
    os.makedirs(DUMMY_DIR, exist_ok=True)
    scale = 6  # px/mm（確認用なので軽め）
    W, H = int(w_mm * scale), int(h_mm * scale)
    im = Image.new("RGB", (W, H), "#" + PH_FILL)
    d = ImageDraw.Draw(im)
    # 校正用の写真枠。明るい地色と細い対角線で、本文・見出しを引き立てる。
    d.line([(0, 0), (W, H)], fill="#C8C0B1", width=1)
    d.line([(0, H), (W, 0)], fill="#C8C0B1", width=1)
    font_path = "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"
    fs = max(14, min(int(H / 9), int(W / 22), 23))
    font = ImageFont.truetype(font_path, fs, index=0)
    lines = label.replace("｜", "\n").split("\n")
    bbs = [d.textbbox((0, 0), ln, font=font) for ln in lines]
    th = sum(b[3] - b[1] for b in bbs) + (len(lines) - 1) * fs * 0.4
    yy = (H - th) / 2
    for ln, b in zip(lines, bbs):
        tw = b[2] - b[0]
        pad = 8
        d.rectangle([(W - tw) / 2 - pad, yy - pad / 2, (W + tw) / 2 + pad,
                     yy + (b[3] - b[1]) + pad], fill="#" + PH_FILL)
        d.text(((W - tw) / 2, yy - b[1]), ln, font=font, fill="#5D564E")
        yy += (b[3] - b[1]) + fs * 0.4
    path = os.path.join(DUMMY_DIR, key + ".png")
    im.save(path)
    return path


def fill_pictures(slide, definitions, with_dummy):
    by_name = {ph.name: ph for ph in slide.placeholders}
    for key, _, _, width, height, label in definitions:
        placeholder = by_name["写真枠_" + key]
        if key == "03_表4_QR":
            # 4モジュールの余白を含めた正方形を、両版に同じ大きさで配置する。
            code = qrcode.QRCode(border=4, box_size=12)
            code.add_data(SITE_URL)
            with BytesIO() as stream:
                code.make_image().save(stream, format="PNG")
                stream.seek(0)
                picture = placeholder.insert_picture(stream)
            picture.click_action.hyperlink.address = SITE_URL
        elif with_dummy:
            placeholder.insert_picture(dummy_image(key, width, height, label.split("　")[0]))


# ------------------------------------------------------------------ main
def build(with_dummy):
    PH_SEQ[0] = 10
    prs, lo, li, _, _ = build_base()
    s1 = build_outer(prs, lo)
    s2 = build_inner(prs, li)
    fill_pictures(s1, PHOTOS_OUTER, with_dummy)
    fill_pictures(s2, PHOTOS_INNER, with_dummy)
    prs.core_properties.title = "リゾートセンター治部邸 パンフレット 第3版ラフ（B5二つ折り）"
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
