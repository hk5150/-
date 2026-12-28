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
BLUE, NAVY, SKY, WHITE, INK, PALE = "0A4DA0", "14213D", "0078C1", "FFFFFF", "14213D", "DCE9F7"

prs = Presentation()
prs.slide_width = prs.slide_height = Mm(900)
sl = prs.slides.add_slide(prs.slide_layouts[6])
OX = OY = 0; K = 1.0  # 部品をまとめて移動・拡大するための変換
mm = lambda v: Mm(v * S)
X = lambda v: Mm((OX + v * K) * S)
Y_ = lambda v: Mm((OY + v * K) * S)
L = lambda v: Mm(v * K * S)


def at(x=0, y=0, k=1.0):
    global OX, OY, K
    OX, OY, K = x, y, k


rgb = RGBColor.from_string


def rect(x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
    s = sl.shapes.add_shape(shape, X(x), Y_(y), L(w), L(h))
    s.fill.solid(); s.fill.fore_color.rgb = rgb(color)
    s.line.fill.background()
    st = s._element.find(qn("p:style"))  # テーマ由来の影を消す
    if st is not None:
        s._element.remove(st)
    return s


def text(x, y, w, h, runs, align="l", weight="Bold"):
    """runs: [(文字, em高さmm, 色[, 太さ])]"""
    tb = sl.shapes.add_textbox(X(x), Y_(y), L(w), L(h))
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
        r.font.size = Pt(round(em * K * S * 72 / 25.4, 1)); r.font.color.rgb = rgb(col)
        face = "Noto Sans JP" if wt == "Bold" else f"Noto Sans JP {wt}"
        r.font.bold = wt == "Bold"
        rp = r._r.get_or_add_rPr()
        for tag in ("a:latin", "a:ea", "a:cs"):
            e = rp.find(qn(tag))
            if e is None:
                e = etree.SubElement(rp, qn(tag))
            e.set("typeface", face)
    return tb


def vgrad(x, y, w, h, top, bottom):
    """上から下への不透明グラデーション（透明を使わず、PDFでも図形のまま出す）"""
    s = rect(x, y, w, h, top)
    s.fill.gradient(); s.fill.gradient_angle = 270
    a, b = s.fill.gradient_stops
    a.color.rgb, a.position = rgb(top), 0
    b.color.rgb, b.position = rgb(bottom), 1
    return s


MARKS = []


def layer(name):
    """以降の図形が属するレイヤー名（PowerPointの選択ウィンドウとIllustratorのレイヤーに出る）"""
    MARKS.append((len(sl.shapes), name))


layer("背景")
rect(0, 0, 1800, 1800, WHITE)


def poly(pts, color):
    fb = sl.shapes.build_freeform(X(pts[0][0]), Y_(pts[0][1]), scale=1.0)
    fb.add_line_segments([(X(x), Y_(y)) for x, y in pts[1:]], close=True)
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
        rect(px, y + frame, pw, h - frame * 2, "8FC4E8")
        rect(px, y + frame, pw, (h - frame * 2) * .28, "C3E2F6")


def tree(x, base, r, h, c1="3F7F4A", c2="5C9C62"):
    rect(x - 7, base - h, 14, h, "6B4A2B")
    rect(x - r, base - h - r * 1.5, r * 2, r * 2.3, c1, MSO_SHAPE.OVAL)
    rect(x - r * .75, base - h - r * 1.35, r * 1.1, r * 1.5, c2, MSO_SHAPE.OVAL)


# --- 下半分の家 ---
layer("家イラスト")
at(200, 500, 0.75)
G = 1650
fade_top = 905
vgrad(-300, fade_top, 2480, G - fade_top, WHITE, "A9D3F2")
for x, w, h in [(-420, 820, 170), (380, 700, 110), (980, 560, 140), (1380, 860, 200)]:
    rect(x, G - h, w, h * 2, "8DBB93", MSO_SHAPE.OVAL)
tree(120, G, 105, 190); tree(262, G, 70, 120); tree(1700, G, 100, 210)
rect(-300, G, 2480, 150, "5F9A5B")
poly([(520, G), (650, G), (760, 1800), (430, 1800)], "D9D5CB")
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
    rect(x - r, G - r, r * 2, r * 1.6, "3F7F4A", MSO_SHAPE.OVAL)
rect(-300, G + 18, 720, 4, "78B072"); rect(780, G + 18, 1400, 4, "78B072")
at()

# --- ロゴ ---
layer("ロゴ_差し替え")
sl.shapes.add_picture(A("panasonic_print.png"), mm(80), mm(34), height=mm(48))
if os.path.exists(A("ykkap.png")):
    w, h = Image.open(A("ykkap.png")).size
    sl.shapes.add_picture(A("ykkap.png"), mm(1720 - 58 * w / h), mm(30), height=mm(56))
else:
    b = rect(1390, 22, 330, 72, WHITE)
    b.line.color.rgb = rgb("8A97A8"); b.line.width = Pt(2); b.line.dash_style = 4
    text(1390, 22, 330, 72, [("YKK AP ロゴ（支給データ）", 22, "5A6778")], "c", "Medium")


RR = MSO_SHAPE.ROUNDED_RECTANGLE
OV = MSO_SHAPE.OVAL


def rrect(x, y, w, h, color, r=6, line=None, lw=1):
    s = rect(x, y, w, h, color, RR)
    s.adjustments[0] = min(.5, r / min(w, h))
    if line:
        s.line.color.rgb = rgb(line); s.line.width = Pt(lw)
    return s


# --- 見出しと3つのお悩み ---
layer("見出し_お悩み")
text(40, 116, 1700, 170, [("こんなお悩み、ありませんか？", 116, INK)], "c")
rows = [[("省エネ計算を頼める人が社内にいない", 49, INK)],
        [("施主様に性能をうまく説明できない", 49, INK)],
        [("GX ZEH", 52, BLUE, "Black"), ("って、どんな仕様にすればいい？", 49, INK)]]
for i, runs in enumerate(rows):
    y = 298 + i * 96
    rect(80, y + 8, 54, 54, BLUE if i == 2 else NAVY, OV)
    poly([(95, y + 35), (99, y + 31), (105, y + 39), (117, y + 22), (121, y + 25), (106, y + 47)], WHITE)
    text(156, y, 965, 70, runs)
    if i < 2:
        rect(156, y + 82, 924, 2, "C5CFDC")
rect(0, 594, 1100, 116, SKY, MSO_SHAPE.PENTAGON)
text(80, 594, 960, 116, [("そのお悩み、省エネ住宅相談コーナーへ", 53, WHITE)])

# --- GX ZEH 枠（YKK AP の青） ---
layer("GX_ZEH枠")
rect(1130, 298, 590, 412, BLUE)
text(1130, 314, 590, 54, [("2027年4月、ZEHは新基準へ", 37, WHITE)], "c")
text(1130, 368, 590, 176, [("GX ZEH", 150, WHITE, "Black")], "c")
for i, (lab, big) in enumerate([("断熱", [("等級", 30, INK), ("6", 66, BLUE, "Black")]),
                                ("省エネ※", [("35", 56, BLUE, "Black"), ("%以上減", 23, INK)]),
                                ("創・蓄・制御", [("蓄電池・HEMS", 22, BLUE)])]):
    x = 1146 + i * 188
    rect(x, 562, 182, 132, WHITE)
    text(x, 570, 182, 36, [(lab, 27, INK)], "c")
    text(x, 608, 182, 80, big, "c")

# --- ご相談いただけること ---
layer("相談項目")
rect(80, 732, 1640, 58, NAVY)
text(80, 732, 1640, 58, [("ご相談いただけること", 38, WHITE)], "c")


def ic_calc(x, y):
    rrect(x + 12, y, 52, 66, NAVY, 5); rect(x + 18, y + 6, 40, 12, WHITE)
    for a in range(3):
        for b in range(3):
            rect(x + 18 + b * 14.5, y + 24 + a * 13, 11, 9, SKY)


def ic_house(x, y):
    rect(x + 10, y + 26, 56, 40, NAVY); rect(x + 15, y + 28, 46, 34, SKY); rect(x + 20, y + 28, 36, 38, WHITE)
    poly([(x + 38, y), (x + 76, y + 28), (x, y + 28)], NAVY)
    rect(x + 26, y + 36, 10, 10, "0068B7"); rect(x + 41, y + 36, 10, 10, "0068B7"); rect(x + 32, y + 50, 12, 16, NAVY)


def ic_doc(x, y):
    poly([(x + 12, y), (x + 48, y), (x + 64, y + 16), (x + 64, y + 66), (x + 12, y + 66)], NAVY)
    poly([(x + 48, y), (x + 64, y + 16), (x + 48, y + 16)], SKY)
    for k in range(4):
        rect(x + 19 + k * 10, y + 38 - 5 * (k + 1), 7, 5 * (k + 1), SKY)
    rect(x + 19, y + 44, 38, 4, WHITE); rect(x + 19, y + 53, 28, 4, WHITE)


def ic_yen(x, y):
    for k in range(4):
        rect(x + 4, y + 44 - k * 13, 46, 18, NAVY, OV).line.color.rgb = rgb(WHITE)
    rect(x + 34, y + 26, 40, 40, SKY, OV)
    text(x + 34, y + 26, 40, 40, [("¥", 28, WHITE)], "c")


def ic_equip(x, y):  # 窓＋エアコン
    rect(x, y + 6, 34, 54, "0068B7"); rect(x + 4, y + 10, 11.5, 46, "C3E2F6"); rect(x + 18.5, y + 10, 11.5, 46, "C3E2F6")
    rrect(x + 40, y + 8, 40, 20, NAVY, 3); rect(x + 44, y + 21, 32, 3, WHITE)
    for k in range(3):
        rect(x + 48 + k * 10, y + 33, 4, 14, SKY)


def ic_check(x, y):
    rrect(x + 12, y + 5, 52, 61, NAVY, 4); rect(x + 17, y + 10, 42, 51, WHITE); rrect(x + 26, y, 24, 12, SKY, 3)
    for k in range(3):
        rect(x + 22, y + 20 + k * 13, 7, 7, SKY); rect(x + 33, y + 22 + k * 13, 21, 3, NAVY)


cards = [("省エネ計算", "（外皮計算・", "一次エネルギー計算）", ic_calc),
         ("GX ZEH仕様", "（等級を満たす断熱・", "設備の組み合わせ）", ic_house),
         ("施主様向け提案書", "（光熱費・室温・補助金まで", "1冊にまとめます）", ic_doc),
         ("補助金・減税", "（対象になる要件と", "必要な性能の確認）", ic_yen),
         ("窓・設備選び", "（窓・給湯・空調・", "太陽光・HEMS）", ic_equip),
         ("省エネ基準への対応", "（適合義務化と", "今後の基準引き上げ）", ic_check)]
CW = (1640 - 12 * 5) / 6
for i, (h, a, b, icon) in enumerate(cards):
    x, y = 80 + i * (CW + 12), 800
    hot = {1: BLUE, 2: SKY}.get(i)
    rrect(x, y, CW, 236, WHITE, 8, hot or "C5CFDC", 4 if hot else 1)
    rect(x + 12, y + 12, 42, 42, hot or NAVY, OV)
    text(x + 12, y + 12, 42, 42, [(str(i + 1), 27, WHITE)], "c")
    at(x + CW / 2 - 55, y + 18, 1.45); icon(0, 0); at()
    text(x, y + 124, CW, 44, [(h, 27, hot or INK)], "c")
    text(x, y + 168, CW, 28, [(a, 19.5, hot or INK)], "c")
    text(x, y + 196, CW, 28, [(b, 19.5, hot or INK)], "c")

# --- 提案書 ＋ 見本の模式図（数字は入れない） ---
layer("提案書_見本")
PY = 1052
rect(0, PY, 660, 146, NAVY, MSO_SHAPE.PENTAGON).adjustments[0] = .4
text(80, PY + 8, 540, 62, [("施主様向けの提案書も、", 44, WHITE)])
text(80, PY + 72, 540, 66, [("お作りします", 44, WHITE)])
TW = (1040 - 12 * 3) / 4
GREEN = "1F5A48"
for i, cap in enumerate(["表紙・性能サマリー", "光熱費の比較試算", "冬の室温シミュレーション", "ムダのないエアコン選び"]):
    x = 680 + i * (TW + 12)
    s_ = rect(x, PY, TW, 114, WHITE); s_.line.color.rgb = rgb("B7C2D0"); s_.line.width = Pt(1)
    text(x, PY + 117, TW, 28, [(cap, 19.5, INK)], "c")
    if i == 0:
        rect(x, PY, TW, 82, "CFE3F3"); rect(x, PY + 82, TW, 32, GREEN)
        rect(x + 28, PY + 20, TW - 56, 42, WHITE); text(x + 28, PY + 20, TW - 56, 42, [("省エネ住宅のご提案", 18, INK)], "c")
        for k in range(3):
            rect(x + 24 + k * 75, PY + 94, 50, 8, WHITE)
    elif i == 1:
        rect(x + 14, PY + 12, 60, 8, GREEN)
        rect(x + 14, PY + 34, 210, 20, "AEB6C0"); rect(x + 14, PY + 62, 84, 20, GREEN); rect(x + 14, PY + 94, 120, 8, SKY)
    elif i == 2:
        rect(x + 14, PY + 12, 60, 8, GREEN)
        for k, cols in enumerate([("8CCB8A", "C9E3A0", "B5DDB0", "8CCB8A"), ("3B5FD0", "2C4BC0", "4A70DA", "2C4BC0")]):
            bx = x + 22 + k * 116
            for c, (dx, dy, w_, h_) in zip(cols, [(0, 0, 52, 36), (55, 0, 35, 36), (0, 39, 35, 36), (38, 39, 52, 36)]):
                rect(bx + dx, PY + 30 + dy, w_, h_, c)
    else:
        rect(x + 14, PY + 12, 60, 8, GREEN)
        rrect(x + 24, PY + 38, 96, 34, "DCE3EB", 5); rect(x + 32, PY + 60, 80, 4, "8A97A8")
        for k in range(3):
            rect(x + 44 + k * 24, PY + 80, 5, 18, "4C9BD6")
        rect(x + 144, PY + 38, 86, 62, "DCE3EB"); rect(x + 152, PY + 44, 50, 50, "8A97A8", OV); rect(x + 165, PY + 57, 24, 24, "DCE3EB", OV)

layer("注記")
rect(0, 1764, 1800, 36, NAVY)
text(80, 1764, 1640, 36, [("対象：木造戸建て住宅（新築・リノベーション）　※GX ZEHは戸建住宅の主な要件。省エネは再エネを除く一次エネルギー削減率。区分・地域により異なります　※イラストはイメージです", 17, WHITE)], "l", "Medium")

for i, sh in enumerate(sl.shapes):
    sh.name = [n for k, n in MARKS if k <= i][-1] + f"_{i + 1:03d}"
prs.save(os.path.join(HERE, "GXZEH_背面パネル_v2_1800x1800_編集用(縮尺1-2).pptx"))
