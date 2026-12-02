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

KAKUNIN = "※要確認"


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


def section_head(slide, x, y, num, title, *, w=140):
    """壱・弐… の角印＋見出し。"""
    seal(slide, x, y, 8.5, num, fsize=11)
    text(slide, x + 11.5, y - 0.3, w, 9.5, [title], face=MINCHO, size=15,
         color=BUDOU, bold=True, anchor="m", line=1.0)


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
    ("01_表紙_外観", FOLD_X, 0, SLIDE_W - FOLD_X, 172,
     "写真01｜表紙メイン：外観（白壁と屋敷門）　※縦位置・最重要カット"),
    ("02_表4_地図", LX0, 128, 74, 56,
     "写真02｜アクセス地図（周辺道路・IC・駅）"),
    ("03_表4_QR", LX1 - 30, 204, 24, 24, "QRコード｜公式サイト"),
]
PHOTOS_INNER = [
    ("04_表2_縁側と庭", 0, 0, FOLD_X, 104,
     "写真04｜表2メイン：縁側から庭を望むカット（横位置）"),
    ("05_表3_和室", RX0, 31, 78.5, 50, "写真05｜和室（四間続きの大広間）"),
    ("06_表3_台所", RX0 + 81.5, 31, 78.5, 50, "写真06｜台所（土間＋システムキッチン）"),
    ("07_表3_浴室", RX0, 91, 78.5, 50, "写真07｜浴室（大きめの浴槽）"),
    ("08_表3_庭", RX0 + 81.5, 91, 78.5, 50, "写真08｜庭（バーベキュー風景など）"),
    ("09_周辺_誕生寺", RX0, 214, 38, 21, "写真09｜誕生寺"),
    ("10_周辺_川柳公園", RX0 + 40.67, 214, 38, 21, "写真10｜川柳公園"),
    ("11_周辺_北庄棚田", RX0 + 81.33, 214, 38, 21, "写真11｜北庄棚田"),
    ("12_周辺_はす畑", RX0 + 122, 214, 38, 21, "写真12｜宮地やすらぎの里"),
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

    # ===== 表1（右）表紙 =====
    # 縦書きキャッチ（写真上の白い短冊）
    rect(s, 338, 16, 17, 92, WHITE, name="キャッチ短冊")
    text(s, 338, 20, 17, 84, ["江戸の豪農屋敷に、泊まる。"], face=MINCHO,
         size=17, color=BUDOU, bold=True, vertical=True, anchor="m",
         align="l", line=1.0, name="キャッチコピー")

    # 題字エリア
    y0 = 182
    text(s, RX0, y0, 140, 6, ["岡山県久米南町　農村型リゾートセンター"],
         size=8.5, color=HAI, line=1.0)
    text(s, RX0, y0 + 8, 120, 7, ["リゾートセンター"], face=MINCHO, size=14,
         color=SUMI, bold=True, line=1.0)
    text(s, RX0 - 1, y0 + 15, 120, 22, ["治部邸"], face=MINCHO, size=50,
         color=BUDOU, bold=True, line=1.0, name="施設名")
    text(s, RX0, y0 + 39, 80, 5, ["JIBU-TEI"], face=MINCHO, size=9,
         color=KINCHA, bold=True, line=1.0)
    hline(s, RX0, y0 + 48, RX1 - RX0, KINCHA, 0.5)
    text(s, RX0, y0 + 52, 140, 8,
         ["屋敷まるごと貸し切りの古民家宿"], face=MINCHO, size=11.5,
         color=SUMI, line=1.0)
    seal(s, RX1 - 19, y0 + 10, 19, "一日\n一組", fsize=13)

    # ===== 表4（左）裏表紙 =====
    section_head(s, LX0, TOP, "肆", "ご利用案内")

    # 料金
    y = TOP + 14
    text(s, LX0, y, 80, 5, [[("ご利用料金", {"bold": True, "color": BUDOU, "size": 10})],
                            ], line=1.0)
    rows = [
        ("宿泊（1泊）", "大人", "3,130円"),
        ("", "小人（3歳〜中学校就学前）" + "", "2,080円"),
        ("時間利用", "研修・休憩など（9:00〜22:00）", "1時間 1,030円"),
        ("時間延長", "アーリーイン・レイトアウト", "1時間 1,030円"),
    ]
    ty = y + 7
    for i, (a, b, c) in enumerate(rows):
        if i % 2 == 0:
            rect(s, LX0, ty - 1.2, LX1 - LX0, 7.4, KINARI, name=f"料金行背景{i}")
        text(s, LX0 + 2, ty, 26, 5, [a], size=8.5, bold=True, color=SUMI, line=1.0)
        text(s, LX0 + 28, ty, 90, 5, [b], size=8.5, line=1.0)
        text(s, LX1 - 42, ty, 40, 5, [c], size=9, bold=True, color=BENGARA,
             align="r", line=1.0)
        ty += 7.4
    text(s, LX0, ty + 0.5, LX1 - LX0, 9, [
        "宿泊料金は1名1泊あたり。お支払いは当日、現地にて現金でお願いします。",
        [("小人の年齢区分、時間利用が1名単位か施設単位か、税込表記の可否 " + KAKUNIN,
          {"color": BENGARA, "size": 7.5})],
    ], size=7.5, color=HAI, line=1.3)

    # 時間・予約
    y = ty + 13
    col_w = (LX1 - LX0 - 6) / 2
    text(s, LX0, y, col_w, 5, [[("ご利用時間", {"bold": True, "color": BUDOU, "size": 10})]], line=1.0)
    text(s, LX0, y + 7, col_w, 30, [
        [("チェックイン　", {"bold": True}), ("16:00〜18:00", {})],
        [("チェックアウト　", {"bold": True}), ("10:00", {})],
        [("時間利用　", {"bold": True}), ("9:00〜22:00", {})],
        [("休業日　", {"bold": True}), ("年末年始", {})],
    ], size=8.5, line=1.5)
    cx = LX0 + col_w + 6
    text(s, cx, y, col_w, 5, [[("ご予約", {"bold": True, "color": BUDOU, "size": 10})]], line=1.0)
    text(s, cx, y + 7, col_w, 34, [
        "完全予約制・1日1組（最大25名）。",
        [("ご利用日の3日前までに、予約サイト・お電話・メールでお申し込みください。", {}),
         (" " + KAKUNIN + "（3日前／7日前）", {"color": BENGARA, "size": 7.5})],
        "管理人は常駐していません。到着が30分以上遅れる場合はご連絡ください。",
    ], size=8.5, line=1.4, space_after=1.5)

    # アクセス
    y = 120
    text(s, LX0, y, 80, 5, [[("アクセス", {"bold": True, "color": BUDOU, "size": 10})]], line=1.0)
    ax = LX0 + 78
    text(s, ax, y + 8, LX1 - ax, 56, [
        [("車で", {"bold": True, "color": BENGARA})],
        "山陽自動車道 岡山ICから約40分",
        "中国自動車道 津山IC・院庄ICから約30分",
        [("電車で", {"bold": True, "color": BENGARA})],
        "JR津山線 弓削駅からタクシーで約10分",
        [("駐車場", {"bold": True, "color": BENGARA})],
        "普通車20台・大型車5台（無料 " + KAKUNIN + "）",
    ], size=8.5, line=1.45)

    # 連絡先ボックス
    by = 196
    bg = rect(s, LX0, by, LX1 - LX0, 54, KINARI, name="お問い合わせ背景")
    s.shapes._spTree.insert(2, bg._element)  # 最背面へ（QRコード枠の下に）
    text(s, LX0 + 6, by + 5, 120, 5, [[("ご予約・お問い合わせ", {"bold": True, "color": BUDOU, "size": 10})]], line=1.0)
    text(s, LX0 + 6, by + 12, 125, 10, ["リゾートセンター治部邸"], face=MINCHO,
         size=14, bold=True, color=SUMI, line=1.0)
    text(s, LX0 + 6, by + 21, 125, 6, [[("TEL ", {"size": 9, "bold": True, "color": BENGARA}),
                                        ("086-728-2677", {"size": 16, "bold": True, "color": BENGARA})]],
         line=1.0)
    text(s, LX0 + 6, by + 30, 120, 22, [
        "〒709-3632　岡山県久米郡久米南町山手37",
        "MAIL　jibutei.kumenan@gmail.com",
        "WEB　https://jibutei.net/",
        [("管理：久米南町 産業振興課　TEL 086-728-4412 ", {}),
         (KAKUNIN, {"color": BENGARA, "size": 7.5})],
    ], size=8, line=1.4)
    text(s, LX1 - 33, by + 34, 30, 4, ["公式サイトはこちら"], size=6.5, color=HAI,
         align="c", line=1.0)

    s.notes_slide.notes_text_frame.text = NOTES_OUTER
    return s


# ------------------------------------------------------------------ スライド2：中面（表2｜表3）
def build_inner(prs, layout):
    s = prs.slides.add_slide(layout)
    name_placeholders(s)

    # ===== 表2（左）=====
    y = 111
    section_head(s, LX0, y, "壱", "南北朝から続く家系が守った、豪農の屋敷", w=150)
    text(s, LX0, y + 13, LX1 - LX0, 34, [
        [("葡萄畑が広がる久米南町・山手の高台に、白壁をめぐらせ、豪壮な屋敷門を構える治部邸。"
          "文和元年（1352年）、戦乱を逃れて日向国（現在の宮崎県）からこの地へ移り住み、帰農した治部家の邸宅と伝えられています。", {}),
         (KAKUNIN + "（1352／1353年）", {"color": BENGARA, "size": 7.5})],
        "平成元年に所有者から久米南町へ寄贈され、翌平成2年、どなたでも泊まれる「農村型リゾートセンター」として生まれ変わりました。"
        "江戸時代の面影を残す座敷で、田舎の暮らしをそのまま味わう一夜をお過ごしください。",
    ], size=8.8, line=1.6, align="j", space_after=2)

    # 数字で見る
    sy = 160
    stats = [("28", "畳", "襖を開け放つと\n四間続きの大広間"),
             ("25", "名", "まで宿泊できる\nゆとりの広さ"),
             ("1", "日1組", "屋敷まるごと\n貸し切り")]
    sw = (LX1 - LX0 - 8) / 3
    for i, (n, unit, cap) in enumerate(stats):
        x = LX0 + i * (sw + 4)
        rect(s, x, sy, sw, 27, KINARI, name=f"数字カード{i+1}")
        text(s, x, sy + 3, sw, 11, [[(n, {"size": 26, "bold": True, "color": BENGARA, "face": MINCHO}),
                                     (unit, {"size": 11, "bold": True, "color": BENGARA, "face": MINCHO})]],
             align="c", anchor="b", line=1.0)
        text(s, x, sy + 16, sw, 10, cap.split("\n"), size=7.8, align="c", line=1.3)

    # 過ごし方
    gy = 194
    text(s, LX0, gy, 120, 6, [[("こんな過ごし方に", {"bold": True, "color": BUDOU, "size": 10.5, "face": MINCHO})]], line=1.0)
    scenes = [("学", "合宿・研修", "大広間で勉強会や\nミーティングを"),
              ("集", "同窓会・家族旅行", "気兼ねなく\n貸し切りで"),
              ("炭", "バーベキュー・花火", "季節の良い日は\n庭でにぎやかに"),
              ("映", "撮影・演奏会", "ロケやコスプレ撮影、\n演奏会の会場にも")]
    cw = (LX1 - LX0 - 9) / 4
    for i, (k, t, d) in enumerate(scenes):
        x = LX0 + i * (cw + 3)
        c = rect(s, x + cw / 2 - 7, gy + 9, 14, 14, BUDOU, shape=MSO_SHAPE.OVAL,
                 name=f"過ごし方アイコン{i+1}")
        tf = c.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = k
        _set_font(r, MINCHO, 15, WHITE, True)
        text(s, x, gy + 26, cw, 5, [t], size=8.3, bold=True, align="c", line=1.0)
        text(s, x, gy + 32, cw, 12, d.split("\n"), size=7.5, color=HAI, align="c", line=1.3)
    text(s, LX0, BOTTOM - 4, LX1 - LX0, 4,
         ["※バーベキュー・花火のご利用は事前にお問い合わせください。"],
         size=7, color=HAI, line=1.0)

    # ===== 表3（右）=====
    section_head(s, RX0, TOP + 2, "弐", "暮らすように過ごす、屋敷のしつらえ", w=150)
    caps = [("和室", "襖を開ければ四間続き。縁側から庭を一望。"),
            ("台所", "土間スタイルにシステムキッチンを完備。"),
            ("浴室", "4〜5人が一度に入れる大きめの浴槽。"),
            ("庭", "白壁に囲まれた庭でバーベキューも。")]
    pos = [(RX0, 82), (RX0 + 81.5, 82), (RX0, 142), (RX0 + 81.5, 142)]
    for (t, d), (x, yy) in zip(caps, pos):
        text(s, x, yy + 1.2, 78.5, 5, [[(t + "　", {"bold": True, "color": BUDOU, "face": MINCHO, "size": 9.5}),
                                        (d, {"size": 7.8})]], line=1.0)

    # 備品
    by = 152
    rect(s, RX0, by, RX1 - RX0, 47, KINARI, name="備品背景")
    text(s, RX0 + 5, by + 4, 150, 6, [[("滞在に必要なものは、そろっています", {"bold": True, "color": BUDOU, "size": 10.5, "face": MINCHO})]], line=1.0)
    lc = (RX1 - RX0 - 14) / 2
    items_l = ["寝具（ふとん・シーツ・ゆかた）",
               "食器・調理器具",
               "電子レンジ・トースター・炊飯器・冷蔵庫"]
    items_r = ["米・みそ・しょうゆ・酢・砂糖・塩",
               "こたつ・温風器・扇風機",
               "蚊帳・蚊取り器"]
    for col, items in ((0, items_l), (1, items_r)):
        text(s, RX0 + 5 + col * (lc + 4), by + 12, lc, 20,
             [[("●", {"color": KINCHA, "size": 6}), ("  " + it, {})] for it in items],
             size=8.3, line=1.55)
    text(s, RX0 + 5, by + 35, RX1 - RX0 - 10, 9, [
        "食事の提供はありません。食材・飲み物はお持ち込みいただき、みんなで調理をお楽しみください。",
        [("備品の貸出内容は公式サイトの「備品」ページでご確認ください " + KAKUNIN, {"color": BENGARA, "size": 7.2})],
    ], size=7.6, color=SUMI, line=1.35)

    # 周辺
    ny = 203
    text(s, RX0, ny, 150, 7, [[("参", {"bold": True, "color": BENGARA, "size": 10.5, "face": MINCHO}),
                               ("｜周辺のみどころ", {"bold": True, "color": BUDOU, "size": 10.5, "face": MINCHO})]],
         line=1.0)
    spots = [("誕生寺", "法然上人生誕の地。御影堂・山門は国の重要文化財。"),
             ("川柳公園", "約300の句碑が並ぶ「川柳の町」の散策路。"),
             ("北庄棚田", "日本の棚田百選。四季の棚田景観が美しい。"),
             ("宮地やすらぎの里", "7〜8月、はす畑が早朝に見頃。")]
    for i, (t, d) in enumerate(spots):
        x = RX0 + i * 40.67
        text(s, x, 236.5, 38, 14, [[(t, {"bold": True, "size": 7.8, "color": SUMI})], d],
             size=6.8, color=HAI, line=1.25)

    s.notes_slide.notes_text_frame.text = NOTES_INNER
    return s


NOTES_OUTER = """【外面】左＝表4（裏表紙）／右＝表1（表紙）
・表1：写真01は塗り足しまで全面に。縦書きキャッチは写真の上に白短冊で配置（写真の明るい部分に合わせて位置調整）。
・表4：料金・時間・予約・アクセス・連絡先。地図とQRは差し替え枠。
【要確認（※要確認の赤字は確認後に削除）】
・小人の年齢区分：「3歳〜中学校就学前」と「4歳〜小学生」の2通りの掲載あり。
・予約期限：町公式＝3日前／別サイト＝7日前。
・料金の最新値（掲載元により古い可能性）、時間利用料金の単位（1名／施設）、税込表記。
・駐車場の有料／無料。
・管理窓口（産業振興課）の電話番号：086-728-4412／086-728-2134 のどちらか。
出典：jibutei.net／久米南町公式 shisetsu/jibutei.html／岡山観光WEB（reserve/11851, okatabi/detail_1808）"""

NOTES_INNER = """【中面】左＝表2／右＝表3（表紙を開いて最初に見える見開き）
・表2：写真04を塗り足しまで（左・上）。由緒→数字で見る特徴→過ごし方の順。
・表3：設備4カット（和室・台所・浴室・庭）→備品→周辺観光。
【要確認】
・治部家の移住年：1352年（文和元年）／1353年 の2説の掲載あり。
・部屋数：12室／13室（本ラフでは記載せず）。
・浴室：「4〜5人が一度に入れる」は岡山観光WEB記事より。
・備品の最新リスト、バーベキュー器材の有無・料金。
出典：岡山観光WEB おか旅「泊まれる豪農屋敷『治部邸』」、jibutei.net、久米南町公式、岡山観光WEB 観光スポット"""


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
        ph.insert_picture(dummy_image(key, w, h, label.split("　")[0]))


# ------------------------------------------------------------------ main
def build(with_dummy):
    PH_SEQ[0] = 10
    prs, lo, li, _, _ = build_base()
    s1 = build_outer(prs, lo)
    s2 = build_inner(prs, li)
    if with_dummy:
        fill_dummies(s1, PHOTOS_OUTER)
        fill_dummies(s2, PHOTOS_INNER)
    prs.core_properties.title = "リゾートセンター治部邸 パンフレット ラフ（B5二つ折り）"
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
