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


def sub_head(slide, x, y, label, *, w=120):
    """小見出し：弁柄の小さな角＋明朝太字（全ページ共通の書式）。"""
    rect(slide, x, y + 1.1, 2.6, 2.6, BENGARA, name=f"小見出し印_{label}")
    text(slide, x + 4.2, y, w, 5, [label], face=MINCHO, size=10.5,
         color=BUDOU, bold=True, line=1.0, name=f"小見出し_{label}")


ROW_H = 7.2


def info_table(slide, x, y, w, rows, *, label_w=22, value_align="l",
               value_color=SUMI, value_bold=False, name="表"):
    """生成りの縞の表。rows: [(項目, 内容 or [(text,opts)...])]。戻り値＝表の下端y。"""
    for i, (a, b) in enumerate(rows):
        yy = y + i * ROW_H
        if i % 2 == 0:
            rect(slide, x, yy, w, ROW_H, KINARI, name=f"{name}_行{i+1}")
        text(slide, x + 2, yy, label_w, ROW_H, [a], size=8.3, bold=True,
             anchor="m", line=1.0)
        runs = b if isinstance(b, list) else [(b, {})]
        text(slide, x + 2 + label_w, yy, w - label_w - 4, ROW_H, [runs],
             size=8.3, color=value_color, bold=value_bold, anchor="m",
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
PHOTO_H = 42.0
PHOTO_W = 78.5
PHOTOS_OUTER = [
    ("01_表紙_外観", FOLD_X, 0, SLIDE_W - FOLD_X, 172,
     "写真01｜表紙メイン：外観（白壁と屋敷門）　※最重要カット"),
    ("02_表4_地図", LX0, 128, 70, 54,
     "写真02｜アクセス地図（周辺道路・IC・駅）"),
    ("03_表4_QR", LX1 - 30, 202, 24, 24, "QRコード｜予約案内ページ"),
]
PHOTOS_INNER = [
    ("04_表2_縁側と庭", 0, 0, FOLD_X, 104,
     "写真04｜表2メイン：縁側から庭を望むカット（横位置）"),
    ("05_表3_和室", RX0, 27, PHOTO_W, PHOTO_H, "写真05｜和室（続き間の大広間）"),
    ("06_表3_台所", RX0 + 81.5, 27, PHOTO_W, PHOTO_H, "写真06｜台所（土間＋システムキッチン）"),
    ("07_表3_浴室", RX0, 77, PHOTO_W, PHOTO_H, "写真07｜浴室（大きめの浴槽）"),
    ("08_表3_庭", RX0 + 81.5, 77, PHOTO_W, PHOTO_H, "写真08｜庭（バーベキュー風景など）"),
    ("09_表3_間取り図", RX0, 136, RX1 - RX0, 58, "間取り図｜挿入後「トリミング→枠に合わせる」で全体を表示"),
    ("10_周辺_誕生寺", RX0, 213, 38, 19, "写真10｜誕生寺"),
    ("11_周辺_道の駅", RX0 + 40.67, 213, 38, 19, "写真11｜道の駅くめなん"),
    ("12_周辺_川柳公園", RX0 + 81.33, 213, 38, 19, "写真12｜川柳公園"),
    ("13_周辺_棚田", RX0 + 122, 213, 38, 19, "写真13｜北庄・上籾の棚田"),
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
    # 縦書きキャッチ：句読点を使わず2行で組む（縦組みの句読点位置ずれを避ける）
    rect(s, 329, 16, 26, 66, WHITE, name="キャッチ短冊")
    text(s, 333, 21, 18, 56, ["江戸の豪農屋敷に", "　　　泊まる"], face=MINCHO,
         size=17, color=BUDOU, bold=True, vertical=True, anchor="m",
         align="l", line=1.25, name="キャッチコピー")

    # 題字エリア（所在地 → 施設名 → ローマ字 → 角印）
    y0 = 188
    text(s, RX0, y0, 140, 5, ["岡山県久米南町"], size=9, color=HAI, line=1.0)
    text(s, RX0, y0 + 7, 140, 7, ["農村型リゾートセンター"], face=MINCHO,
         size=15, color=SUMI, bold=True, line=1.0)
    text(s, RX0 - 1, y0 + 15, 120, 22, ["治部邸"], face=MINCHO, size=50,
         color=BUDOU, bold=True, line=1.0, name="施設名")
    text(s, RX0, y0 + 40, 80, 5, ["JIBU-TEI"], face=MINCHO, size=9,
         color=KINCHA, bold=True, line=1.0)
    seal(s, RX1 - 19, y0 + 18, 19, "一日\n一組", fsize=13)

    # ===== 表4（左）裏表紙 =====
    section_head(s, LX0, TOP, "肆", "ご利用案内")

    # --- グループA：料金・時間・予約
    y = 28
    sub_head(s, LX0, y, "ご利用料金")
    ty = info_table(s, LX0, y + 6.5, LX1 - LX0, [
        ("宿泊（1泊）", "大人"),
        ("", "こども（3歳〜小学生）"),
        ("時間利用", "研修・休憩など（9:00〜22:00）"),
        ("時間延長", "アーリーイン・レイトアウト"),
    ], label_w=24, name="料金表")
    for i, price in enumerate(["3,130円", "2,080円", "1時間 1,030円", "1時間 1,030円"]):
        text(s, LX1 - 42, y + 6.5 + i * ROW_H, 40, ROW_H, [price], size=8.3,
             bold=True, color=SUMI, align="r", anchor="m", line=1.0)
    text(s, LX0, ty + 1.5, LX1 - LX0, 8, [
        "1名様からご利用いただけます。宿泊料金は1名1泊あたり、3歳未満は無料です。お支払いは当日、現地にて現金でお願いします。",
        [("こどもの年齢区分・3歳未満の料金、時間利用が1名単位か施設単位か " + KAKUNIN,
          {"color": BENGARA, "size": 7.2})],
    ], size=7.4, color=HAI, line=1.3)

    y = ty + 14
    col_w = (LX1 - LX0 - 6) / 2
    cx = LX0 + col_w + 6
    sub_head(s, LX0, y, "ご利用時間")
    sub_head(s, cx, y, "ご予約")
    t1 = info_table(s, LX0, y + 6.5, col_w, [
        ("チェックイン", "16:00〜18:00"),
        ("チェックアウト", "10:00"),
        ("時間利用", "9:00〜22:00"),
        ("休業日", "年末年始"),
    ], label_w=24, name="時間表")
    info_table(s, cx, y + 6.5, col_w, [
        ("受付", [("完全予約制・3日前まで", {}), (" " + KAKUNIN, {"color": BENGARA, "size": 7})]),
        ("方法", "予約ページ（QR）・電話・メール"),
        ("定員", "1日1組・最大25名"),
        ("到着", "予定より30分以上遅れる際はお電話を"),
    ], label_w=10, name="予約表")

    # --- グループB：アクセス
    y = t1 + 9
    sub_head(s, LX0, y, "アクセス")
    ax = LX0 + 70 + 5
    text(s, ax, y + 6.5, LX1 - ax, 58, [
        [("車で", {"bold": True, "color": BENGARA})],
        "山陽自動車道 岡山ICから約40分",
        "中国自動車道 津山IC・院庄ICから約30分",
        [("電車で", {"bold": True, "color": BENGARA})],
        "JR津山線 弓削駅からタクシーで約10分",
        [("町内の移動に", {"bold": True, "color": BENGARA})],
        "デマンド交通「カッピーのりあい号」",
        "町内どこでも1回300円（予約制の乗合）",
        [("予約 TEL 0120-728-306・アプリ ", {}),
         (KAKUNIN, {"color": BENGARA, "size": 7})],
        [("駐車場", {"bold": True, "color": BENGARA}), ("　普通車20台・大型車5台", {})],
    ], size=8.2, line=1.38)

    # 連絡先ボックス
    by = 196
    bg = rect(s, LX0, by, LX1 - LX0, 54, KINARI, name="お問い合わせ背景")
    s.shapes._spTree.insert(2, bg._element)  # 最背面へ（QRコード枠の下に）
    sub_head(s, LX0 + 6, by + 5, "ご予約・お問い合わせ")
    text(s, LX0 + 6, by + 12.5, 125, 10, ["農村型リゾートセンター 治部邸"], face=MINCHO,
         size=13, bold=True, color=SUMI, line=1.0)
    text(s, LX0 + 6, by + 21, 125, 6, [[("TEL ", {"size": 9, "bold": True, "color": BENGARA}),
                                        ("086-728-2677", {"size": 16, "bold": True, "color": BENGARA})]],
         line=1.0)
    text(s, LX0 + 6, by + 30, 125, 22, [
        "〒709-3632　岡山県久米郡久米南町山手37",
        "MAIL　jibutei.kumenan@gmail.com",
        "WEB　https://sites.google.com/site/jibuteikumenan/",
        "管理　特定非営利活動法人 らんたん",
    ], size=8, line=1.4)
    text(s, LX1 - 33, by + 32, 30, 4, ["ご予約・備品のご案内"], size=6.5, color=HAI,
         align="c", line=1.0)

    s.notes_slide.notes_text_frame.text = NOTES_OUTER
    return s


# ------------------------------------------------------------------ スライド2：中面（表2｜表3）
def build_inner(prs, layout):
    s = prs.slides.add_slide(layout)
    name_placeholders(s)

    # ===== 表2（左）=====
    # 見出し：久米南町公式・治部邸公式サイトの紹介文から
    y = 111
    seal(s, LX0, y + 1, 8.5, "壱", fsize=11)
    text(s, LX0 + 11.5, y - 0.5, 150, 16, ["白壁をめぐらし、豪壮な屋敷門を構えた", "江戸時代の豪農の屋敷"],
         face=MINCHO, size=14, color=BUDOU, bold=True, line=1.2)
    text(s, LX0, y + 19, LX1 - LX0, 30, [
        "治部邸は、ぶどう畑のひろがる久米南町山手地区の高原エリアに、白壁をめぐらし豪壮な屋敷門を構えた江戸時代の豪農の屋敷です。"
        "約670年前、九州日向国（宮崎県）から戦乱を逃れてこの地に帰農した旧庄屋・治部家の屋敷を、久米南町が受け継ぎ、宿として整備しました。",
        "団体旅行や企業研修、バーベキュー、演奏会など、幅広くご利用いただけます。",
    ], size=8.8, line=1.6, align="j", space_after=2)

    # 特徴（大きな文字＋小さな単位 ― 全カード共通の書式）
    sy = 160
    BIG = {"size": 24, "bold": True, "color": BENGARA, "face": MINCHO}
    UNIT = {"size": 11, "bold": True, "color": BENGARA, "face": MINCHO}
    stats = [
        ("貸し切り", [("1", BIG), ("日", UNIT), ("1", BIG), ("組", UNIT)], "屋敷をまるごと\nご利用いただけます"),
        ("宿泊定員", [("25", BIG), ("名まで", UNIT)], "団体・グループでの\n合宿や旅行に"),
        ("台所完備", [("自炊", BIG), ("スタイル", UNIT)], "食事の提供はありません\n食材はお持ち込みください"),
    ]
    sw = (LX1 - LX0 - 8) / 3
    for i, (lab, big, cap) in enumerate(stats):
        x = LX0 + i * (sw + 4)
        rect(s, x, sy, sw, 28, KINARI, name=f"特徴カード{i+1}")
        text(s, x, sy + 3, sw, 4, [lab], size=7.5, bold=True, color=HAI, align="c", line=1.0)
        text(s, x, sy + 7.5, sw, 10, [big], align="c", anchor="b", line=1.0)
        text(s, x, sy + 19, sw, 8, cap.split("\n"), size=7.5, align="c", line=1.3)

    # 過ごし方
    gy = 195
    sub_head(s, LX0, gy, "こんな過ごし方に")
    scenes = [("学", "合宿・研修", "大広間で勉強会や\nミーティングを"),
              ("集", "同窓会・家族旅行", "気兼ねなく\n貸し切りで"),
              ("炭", "バーベキュー・花火", "季節の良い日は\n庭でにぎやかに"),
              ("映", "撮影・演奏会", "ロケやコスプレ撮影、\n演奏会の会場にも")]
    cw = (LX1 - LX0 - 9) / 4
    for i, (k, t, d) in enumerate(scenes):
        x = LX0 + i * (cw + 3)
        c = rect(s, x + cw / 2 - 7, gy + 8, 14, 14, BUDOU, shape=MSO_SHAPE.OVAL,
                 name=f"過ごし方アイコン{i+1}")
        tf = c.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = k
        _set_font(r, MINCHO, 15, WHITE, True)
        text(s, x, gy + 25, cw, 5, [t], size=8.3, bold=True, align="c", line=1.0)
        text(s, x, gy + 31, cw, 12, d.split("\n"), size=7.5, color=HAI, align="c", line=1.3)
    text(s, LX0, BOTTOM - 3, LX1 - LX0, 4,
         ["※バーベキュー・花火のご利用は事前にお問い合わせください。"],
         size=7, color=HAI, line=1.0)

    # ===== 表3（右）=====
    section_head(s, RX0, TOP, "弐", "暮らすように過ごす、屋敷のしつらえ", w=140)
    caps = [("和室", "襖を開ければ続き間。縁側から庭を一望。"),
            ("台所", "土間スタイルにシステムキッチンを完備。"),
            ("浴室", "4〜5人が一度に入れる大きめの浴槽。"),
            ("庭", "白壁に囲まれた庭でバーベキューも。")]
    for (t, d), (key, x, yy, w, h, _) in zip(caps, PHOTOS_INNER[1:5]):
        text(s, x, yy + h + 1.2, w, 5, [[(t + "　", {"bold": True, "color": BUDOU, "face": MINCHO, "size": 9.5}),
                                         (d, {"size": 7.8})]], line=1.0)

    # 間取り図
    sub_head(s, RX0, 129.5, "間取り図")
    text(s, RX0 + 24, 129.6, RX1 - RX0 - 24, 5,
         ["寝具・冷暖房・調理器具を備えています。そのほかの備品はホームページでご案内しています。"],
         size=7.5, color=HAI, align="r", line=1.0, name="備品")

    # 周辺
    section_head(s, RX0, 201, "参", "久米南町の見どころ", w=140)
    spots = [("誕生寺", "法然上人生誕の地。御影堂・山門は国の重要文化財。"),
             ("道の駅くめなん", "特産の柚子を使った加工品やゆずソフトが人気。"),
             ("川柳公園", "約300の句碑が並ぶ「川柳の小径」を散策。"),
             ("北庄・上籾の棚田", "ともに日本の棚田百選・つなぐ棚田遺産。")]
    for i, (t, d) in enumerate(spots):
        x = RX0 + i * 40.67
        text(s, x, 233.5, 38, 16, [[(t, {"bold": True, "size": 7.8, "color": SUMI})], d],
             size=6.8, color=HAI, line=1.25)

    s.notes_slide.notes_text_frame.text = NOTES_INNER
    return s


NOTES_OUTER = """【外面】左＝表4（裏表紙）／右＝表1（表紙）
・表1：写真01は塗り足しまで全面に。縦書きキャッチは句読点なしの2行組（白短冊）。写真の空や白壁など邪魔にならない位置へ移動して調整。
・表4：「料金・時間・予約」と「アクセス」の2グループ構成。表はすべて同じ縞の書式・行の高さ。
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
・表2：見出し・本文は久米南町公式の紹介文「ぶどう畑のひろがる久米南町山手地区の高原エリアに、白壁をめぐらし豪壮な屋敷門を構えた江戸時代の豪農の屋敷です。」および治部邸公式サイトのキャッチから引用・再構成。
・特徴カード：1日1組／25名まで／台所完備・自炊スタイル（食事の提供なし・食材は持ち込み）。第3版で価格のカードを外した（価格は表4の料金表のみ）。
・表3：間取り図の見出しの右に「寝具・冷暖房・調理器具あり、その他の備品はホームページで」を追加（第3版）。
・表3：設備4カット→間取り図→久米南町の見どころ4件（誕生寺・道の駅くめなん・川柳公園・北庄/上籾の棚田）。
・間取り図は写真枠に挿入後、「図の形式→トリミング→枠に合わせる」で切れずに全体を表示。
【要確認】
・移住年は町公式で「文和元年（1353年）」、他資料で1352年。第3版は「約670年前」と年数で表記（どちらの年でも約670年前）。
・「久米南町が受け継ぎ、宿として整備」：平成元年に町へ寄贈、平成2年に宿泊施設として整備（施設情報.md）。
・浴室「4〜5人が一度に入れる」は岡山観光WEB記事より。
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
