"""1800x1800mm 背面パネルを PPTX(1/2縮尺 900mm) で作る。寸法はすべて実寸mmで書く。
使い方: python3 build.py   （assets/panasonic.png, 任意で assets/ykkap.png）
"""
import os
from pptx import Presentation
from pptx.util import Mm, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
A = lambda n: os.path.join(HERE, "assets", n)
S = 0.5
BLUE, NAVY, ORANGE, WHITE, INK, PALE = "0A4DA0", "14213D", "C85A00", "FFFFFF", "14213D", "DCE9F7"

prs = Presentation()
prs.slide_width = prs.slide_height = Mm(900)
sl = prs.slides.add_slide(prs.slide_layouts[6])
mm = lambda v: Mm(v * S)
rgb = RGBColor.from_string


def rect(x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
    s = sl.shapes.add_shape(shape, mm(x), mm(y), mm(w), mm(h))
    s.fill.solid(); s.fill.fore_color.rgb = rgb(color)
    s.line.fill.background()
    st = s._element.find(qn("p:style"))  # テーマ由来の影を消す
    if st is not None:
        s._element.remove(st)
    return s


def text(x, y, w, h, runs, align="l", weight="Bold"):
    """runs: [(文字, em高さmm, 色[, 太さ])]"""
    tb = sl.shapes.add_textbox(mm(x), mm(y), mm(w), mm(h))
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
    for r_ in runs:
        t, em, col = r_[:3]
        wt = r_[3] if len(r_) > 3 else weight
        r = p.add_run(); r.text = t
        r.font.size = Pt(round(em * S * 72 / 25.4, 1)); r.font.color.rgb = rgb(col)
        face = "Noto Sans JP" if wt == "Bold" else f"Noto Sans JP {wt}"
        r.font.bold = wt == "Bold"
        rp = r._r.get_or_add_rPr()
        for tag in ("a:latin", "a:ea", "a:cs"):
            e = rp.find(qn(tag))
            if e is None:
                e = etree.SubElement(rp, qn(tag))
            e.set("typeface", face)
    return tb


def fade(x, y, w, h, color):
    s = rect(x, y, w, h, color)
    sp = s._element.spPr
    sp.remove(sp.find(qn("a:solidFill")))
    g = etree.fromstring(
        '<a:gradFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" rotWithShape="1"><a:gsLst>'
        f'<a:gs pos="0"><a:srgbClr val="{color}"/></a:gs>'
        f'<a:gs pos="100000"><a:srgbClr val="{color}"><a:alpha val="0"/></a:srgbClr></a:gs>'
        '</a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>')
    sp.insert(list(sp).index(sp.find(qn("a:prstGeom"))) + 1, g)


# --- 地と写真 ---
rect(0, 0, 1800, 1800, BLUE)
def poly(pts, color):
    fb = sl.shapes.build_freeform(mm(pts[0][0]), mm(pts[0][1]), scale=1.0)
    fb.add_line_segments([(mm(x), mm(y)) for x, y in pts[1:]], close=True)
    s = fb.convert_to_shape()
    s.fill.solid(); s.fill.fore_color.rgb = rgb(color); s.line.fill.background()
    st = s._element.find(qn("p:style"))
    if st is not None:
        s._element.remove(st)
    return s


def window(x, y, w, h, panes, frame=9):
    """室内の灯りが見える窓"""
    rect(x, y, w, h, "1B2A44")
    pw = (w - frame * (panes + 1)) / panes
    for i in range(panes):
        px = x + frame + i * (pw + frame)
        rect(px, y + frame, pw, h - frame * 2, "FFD88C")
        rect(px, y + frame, pw, (h - frame * 2) * .28, "FFE6B0")


def tree(x, base, r, h, c1="0B3B7E", c2="124C99"):
    rect(x - 7, base - h, 14, h, "0A2C5E")
    rect(x - r, base - h - r * 1.5, r * 2, r * 2.3, c1, MSO_SHAPE.OVAL)
    rect(x - r * .75, base - h - r * 1.35, r * 1.1, r * 1.5, c2, MSO_SHAPE.OVAL)


# 下半分の家のイラスト（すべて図形。拡大しても荒れない）
G = 1650
fade_top = 900
rect(0, fade_top, 1800, G - fade_top, "86B4E6")
fade(0, fade_top, 1800, G - fade_top, BLUE)
for x, w, h in [(-120, 620, 150), (380, 700, 110), (980, 560, 140), (1380, 620, 190)]:
    rect(x, G - h, w, h * 2, "3F77BF", MSO_SHAPE.OVAL)
tree(120, G, 105, 190); tree(262, G, 70, 120); tree(1700, G, 100, 210)
rect(0, G, 1800, 1800 - G, "0D2F63")
poly([(520, G), (650, G), (760, 1800), (430, 1800)], "8FA6C4")
# 外壁
WALL, WOOD, WOOD2, SHADE = "F5F2EB", "A8743F", "96652F", "DAD5CA"
rect(390, 1110, 1030, G - 1110, WALL)
rect(390, 1110, 1030, 22, SHADE)
for x0, y0, w0, h0 in [(690, 1165, 190, 175), (440, 1400, 330, G - 1400)]:
    rect(x0, y0, w0, h0, WOOD)
    for k in range(1, int(w0 // 24)):
        rect(x0 + k * 24, y0, 3, h0, WOOD2)
# 屋根と太陽光パネル
RT, RB, xl0, xr0, xl1, xr1 = 950, 1112, 470, 1340, 330, 1480
poly([(xl0, RT), (xr0, RT), (xr1, RB), (xl1, RB)], "22304A")
rect(xl1, RB - 2, xr1 - xl1, 14, "111A2C")


def on_roof(u, v):
    y = RT + (RB - RT) * v
    l = xl0 + (xl1 - xl0) * v; r = xr0 + (xr1 - xr0) * v
    return (l + (r - l) * u, y)


N = 9
for row in range(2):
    v0, v1 = .12 + row * .39, .12 + row * .39 + .36
    for i in range(N):
        u0 = .07 + .86 * i / N; u1 = .07 + .86 * (i + 1) / N - .006
        poly([on_roof(u0, v0), on_roof(u1, v0), on_roof(u1, v1), on_roof(u0, v1)], "2F6DB8")
        um = (u0 + u1) / 2
        poly([on_roof(um - .001, v0), on_roof(um + .001, v0), on_roof(um + .001, v1), on_roof(um - .001, v1)], "7FAEDF")
# 窓
window(470, 1175, 200, 155, 2); window(910, 1175, 150, 155, 1); window(1120, 1175, 240, 155, 2)
window(850, 1420, 510, G - 1420 - 8, 3)
rect(1005, 1429, 3, 50, "1B2A44"); rect(980, 1478, 54, 26, "FFF6DC", MSO_SHAPE.OVAL)      # 照明
rect(1050, 1570, 135, 34, "B98A4E"); rect(1050, 1540, 135, 34, "CFA063")                    # ソファ
rect(1268, 1575, 26, 40, "8A5A2B"); rect(1246, 1510, 70, 74, "5E8F63", MSO_SHAPE.OVAL)      # 観葉植物
# 玄関
rect(410, 1384, 390, 16, "22304A")
rect(545, 1432, 112, G - 1432, "3A2A1C"); rect(553, 1440, 96, G - 1440, "6B4524"); rect(632, 1500, 7, 90, "E9E3D5")
rect(690, 1470, 26, 40, "FFE6B0")
# 蓄電池・ヒートポンプ
rect(1450, 1478, 92, G - 1478, "E9EDF2"); rect(1450, 1478, 92, 12, "C5CEDA"); rect(1478, 1520, 36, 8, "2F6DB8")
rect(1558, 1560, 118, G - 1560, "E9EDF2"); rect(1572, 1572, 66, 66, "AEB9C7", MSO_SHAPE.OVAL); rect(1583, 1583, 44, 44, "8A97A8", MSO_SHAPE.OVAL)
# 植栽
for x, r in [(330, 44), (390, 34), (800, 30), (1720, 46), (1400, 30)]:
    rect(x - r, G - r, r * 2, r * 1.6, "0B3B7E", MSO_SHAPE.OVAL)
rect(0, G + 18, 420, 4, "1F4A8A"); rect(780, G + 18, 1020, 4, "1F4A8A")

# --- ロゴ帯 ---
rect(0, 0, 1800, 132, WHITE)
sl.shapes.add_picture(A("panasonic.png"), mm(80), mm(42), height=mm(50))
if os.path.exists(A("ykkap.png")):
    w, h = Image.open(A("ykkap.png")).size
    sl.shapes.add_picture(A("ykkap.png"), mm(1720 - 58 * w / h), mm(38), height=mm(58))
else:
    b = rect(1390, 30, 330, 74, WHITE)
    b.line.color.rgb = rgb("8A97A8"); b.line.width = Pt(2); b.line.dash_style = 4
    text(1390, 30, 330, 74, [("YKK AP ロゴ（支給データ）", 22, "5A6778")], "c", "Medium")

# --- 主見出し ---
text(80, 148, 1640, 66, [("2027年4月、ZEHは新しい基準へ。", 52, WHITE)], "c")
text(80, 212, 1640, 236, [("GX ZEH", 270, WHITE, "Black")], "c")
text(80, 446, 1640, 120, [("どんな仕様にすればいい？", 104, WHITE)], "c")

# --- 相談コーナー帯 ---
rect(0, 582, 1720, 96, ORANGE, MSO_SHAPE.PENTAGON)
text(80, 582, 1580, 96, [("窓も設備も、省エネ住宅相談コーナーへ", 64, WHITE)], "c")

# --- GX ZEHの要件：誰が受け持つかを色で分ける ---
X0, GAP, Y, H = 80, 16, 700, 188
W = (1640 - GAP * 3) / 4
rect(X0, Y, W, 44, "0068B7")
text(X0, Y, W, 44, [("窓・玄関ドア　YKK AP", 27, WHITE)], "c")
rect(X0 + W + GAP, Y, W * 3 + GAP * 2, 44, NAVY)
text(X0 + W + GAP, Y, W * 3 + GAP * 2, 44, [("設備・エネルギー　Panasonic", 27, WHITE)], "c")
cells = [
    ("断熱", [("等級", 44, INK), ("6", 92, INK, "Black")]),
    ("省エネ（再エネ除く）", [("35", 92, INK, "Black"), ("%以上削減", 38, INK)]),
    ("創エネ・蓄エネ", [("太陽光＋蓄電池", 47, INK)]),
    ("かしこく制御", [("HEMS", 76, INK, "Black")]),
]
for i, (lab, big) in enumerate(cells):
    x = X0 + i * (W + GAP)
    rect(x, Y + 44, W, H - 44, WHITE)
    text(x, Y + 52, W, 40, [(lab, 30, INK)], "c")
    text(x, Y + 90, W, 92, big, "c")
text(80, 893, 1640, 22, [("戸建住宅のGX ZEHの主な要件です。区分・地域により異なります。　イラストはイメージです。", 18, WHITE)], "l", "Medium")

prs.save(os.path.join(HERE, "GXZEH_背面パネル_1800x1800_編集用(縮尺1-2).pptx"))
