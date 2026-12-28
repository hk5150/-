"""編集用PPTX → 入稿用データ（CMYK・塗り足し四辺10mm・実寸）
  *_入稿用_CMYK_塗り足し10mm.pdf/.eps       文字アウトライン済み
  *_文字編集用_CMYK_塗り足し10mm.pdf        文字が生きたまま（IllustratorにNoto Sans JPが必要）
"""
import io, itertools, os, subprocess
import pikepdf
from pikepdf import Array, Dictionary, Name
from fontTools import subset
from fontTools.pens.basePen import BasePen
from fontTools.ttLib import TTFont
from PIL import Image, ImageCms
from pptx import Presentation
from to_illustrator import FD, FONTS, M, NAME, SIZE, SRC, T, U, qn

B = 10 / 25.4 * 72                 # 塗り足し
PAGE = SIZE + 2 * B
n = lambda v: f"{v:.3f}".rstrip("0").rstrip(".") or "0"

# 主要色は濁らない版の組み合わせを指定（%）。YKK APの指定値が来たらここを書き換える
CMYK = {"0A4DA0": (100, 75, 0, 0), "0078C1": (90, 42, 0, 0), "0068B7": (100, 55, 0, 0),
        "14213D": (100, 85, 35, 45), "FFFFFF": (0, 0, 0, 0), "1F5A48": (85, 40, 75, 35),
        "A9D3F2": (34, 7, 0, 0), "C5CFDC": (20, 10, 5, 5)}
ICC = "/usr/share/color/icc/colord/FOGRA39L_coated.icc"
TR = ImageCms.buildTransform(ImageCms.createProfile("sRGB"), ICC, "RGB", "CMYK", renderingIntent=1)


def cmyk(h):
    if h not in CMYK:
        px = Image.new("RGB", (1, 1), "#" + h)
        CMYK[h] = tuple(round(v / 255 * 100) for v in ImageCms.applyTransform(px, TR).getpixel((0, 0)))
    return " ".join(n(v / 100) for v in CMYK[h])


def bleed(sp):
    """仕上がり線に接する図形を塗り足しまで伸ばす。左上原点・仕上がり基準のpt"""
    x0, y0 = sp.left * U, sp.top * U
    x1, y1 = x0 + sp.width * U, y0 + sp.height * U
    if abs(x0) < .5: x0 = -B
    if abs(y0) < .5: y0 = -B
    if abs(x1 - SIZE) < .5: x1 = SIZE + B
    if abs(y1 - SIZE) < .5: y1 = SIZE + B
    return x0, y0, x1, y1


P = lambda x, y: f"{n(x + B)} {n(SIZE + B - y)}"
poly = lambda pts: " ".join(f"{P(*p)} {'l' if i else 'm'}" for i, p in enumerate(pts)) + " h"


def rounded(x0, y0, x1, y1, rx, ry):
    k = .5522847498
    a, b = rx * (1 - k), ry * (1 - k)
    c = lambda *p: " ".join(P(*q) for q in p) + " c"
    return " ".join([P(x0 + rx, y0) + " m", P(x1 - rx, y0) + " l", c((x1 - a, y0), (x1, y0 + b), (x1, y0 + ry)),
                     P(x1, y1 - ry) + " l", c((x1, y1 - b), (x1 - a, y1), (x1 - rx, y1)),
                     P(x0 + rx, y1) + " l", c((x0 + a, y1), (x0, y1 - b), (x0, y1 - ry)),
                     P(x0, y0 + ry) + " l", c((x0, y0 + b), (x0 + a, y0), (x0 + rx, y0)), "h"])


def shape(sp, grads):
    x0, y0, x1, y1 = bleed(sp)
    w, h = x1 - x0, y1 - y0
    over = x0 < -B - .5 or y0 < -B - .5 or x1 > SIZE + B + .5 or y1 > SIZE + B + .5
    if sp.shape_type == T.FREEFORM:
        p = sp._element.spPr.find(qn("a:custGeom")).find(qn("a:pathLst")).find(qn("a:path"))
        kx, ky = w / max(1, int(p.get("w"))), h / max(1, int(p.get("h")))
        path = poly([(x0 + int(q.get("x")) * kx, y0 + int(q.get("y")) * ky) for q in p.iter(qn("a:pt"))])
    else:
        k = sp.auto_shape_type
        if k == M.OVAL:
            path = rounded(x0, y0, x1, y1, w / 2, h / 2)
        elif k == M.PENTAGON:
            d = min(w, h) * sp.adjustments[0]
            path = poly([(x0, y0), (x1 - d, y0), (x1, (y0 + y1) / 2), (x1 - d, y1), (x0, y1)])
        elif k == M.ROUNDED_RECTANGLE:
            r = min(w, h) * sp.adjustments[0]
            path = rounded(x0, y0, x1, y1, r, r)
        elif k == M.RECTANGLE:       # 四角は塗り足しの外を切り落とす
            x0, y0, x1, y1 = max(x0, -B), max(y0, -B), min(x1, SIZE + B), min(y1, SIZE + B)
            path, over = poly([(x0, y0), (x1, y0), (x1, y1), (x0, y1)]), False
        else:
            raise ValueError(k)
    if sp.fill.type == 3:
        a, b = [str(s.color.rgb) for s in sp.fill.gradient_stops]
        grads.append((cmyk(a), cmyk(b), SIZE + B - y0, SIZE + B - y1))
        return f"q {path} W n /Sh{len(grads)} sh Q"
    out, op = f"{cmyk(str(sp.fill.fore_color.rgb))} k ", "f"
    ln = sp._element.spPr.find(qn("a:ln"))
    if ln is not None and ln.find(qn("a:solidFill")) is not None:
        lw = (sp.line.width or 9525) * U
        dash = f"[{n(lw * 4)} {n(lw * 3)}] 0 d" if ln.find(qn("a:prstDash")) is not None else "[] 0 d"
        out += f"{cmyk(str(sp.line.color.rgb))} K {n(lw)} w {dash} "
        op = "B"
    clip = f"0 0 {n(PAGE)} {n(PAGE)} re W n " if over else ""
    return f"q {clip}{out}{path} {op} Q"


class OpsPen(BasePen):
    def __init__(self, gs, s, x, y):
        super().__init__(gs); self.o = []; self.f = lambda p: P(x + p[0] * s, y - p[1] * s)
    def _moveTo(self, p): self.o.append(self.f(p) + " m")
    def _lineTo(self, p): self.o.append(self.f(p) + " l")
    def _curveToOne(self, a, b, c): self.o.append(" ".join(map(self.f, (a, b, c))) + " c")
    def _closePath(self): self.o.append("h")


def text(sp, live, used):
    p = sp.text_frame.paragraphs[0]
    runs = []
    for r in p.runs:
        face = r.font.name
        runs.append((r.text, r.font.size.pt * 2, str(r.font.color.rgb), "Bold" if face == "Noto Sans JP" else face.split()[-1]))
    x, y, w, h = (v * U for v in (sp.left, sp.top, sp.width, sp.height))
    base = y + h / 2 + max(r[1] for r in runs) * .436
    adv = lambda t, s, wt: sum(FONTS[wt][3][FONTS[wt][1][ord(c)]][0] for c in t) * s / 1000
    cx = x + (w - sum(adv(t, s, wt) for t, s, _, wt in runs)) / 2 if p.alignment == 2 else x
    out = []
    for t, s, col, wt in runs:
        f, cmap, gs, hm = FONTS[wt]
        if live:
            for c in t:
                used[wt][f.getGlyphID(cmap[ord(c)])] = c
            hexs = "".join(f"{f.getGlyphID(cmap[ord(c)]):04X}" for c in t)
            out.append(f"BT {cmyk(col)} k /{wt} {n(s)} Tf {P(cx, base)} Td <{hexs}> Tj ET")
        else:
            gx, o = cx, []
            for c in t:
                pen = OpsPen(gs, s / 1000, gx, base)
                gs[cmap[ord(c)]].draw(pen); o += pen.o
                gx += hm[cmap[ord(c)]][0] * s / 1000
            if o:
                out.append(f"{cmyk(col)} k {' '.join(o)} f")
        cx += adv(t, s, wt)
    return "\n".join(out)


def font_obj(pdf, wt, gids):
    f = TTFont(FD % wt)
    opt = subset.Options(); opt.retain_gids = True; opt.notdef_outline = True; opt.layout_features = []
    sb = subset.Subsetter(opt); sb.populate(gids=list(gids)); sb.subset(f)
    buf = io.BytesIO(); f.save(buf)
    ff = pdf.make_stream(buf.getvalue()); ff.Length1 = len(buf.getvalue())
    ps = Name(f"/NSJPAA+NotoSansJP-{wt}")
    o, hm = FONTS[wt][0], FONTS[wt][3]
    order = o.getGlyphOrder()
    W = Array(list(itertools.chain.from_iterable((g, Array([hm[order[g]][0]])) for g in sorted(gids))))
    hd, os2 = o["head"], o["OS/2"]
    desc = pdf.make_indirect(Dictionary(Type=Name.FontDescriptor, FontName=ps, Flags=4, ItalicAngle=0,
        FontBBox=Array([hd.xMin, hd.yMin, hd.xMax, hd.yMax]), Ascent=o["hhea"].ascent, Descent=o["hhea"].descent,
        CapHeight=os2.sCapHeight, StemV={"Medium": 90, "Bold": 130, "Black": 170}[wt], FontFile2=ff))
    cid = pdf.make_indirect(Dictionary(Type=Name.Font, Subtype=Name.CIDFontType2, BaseFont=ps, W=W, DW=1000,
        CIDSystemInfo=Dictionary(Registry=pikepdf.String("Adobe"), Ordering=pikepdf.String("Identity"), Supplement=0),
        FontDescriptor=desc, CIDToGIDMap=Name.Identity))
    items = sorted(gids.items())
    bf = "".join(f"{len(c)} beginbfchar\n" + "".join(f"<{g:04X}> <{ch.encode('utf-16-be').hex().upper()}>\n" for g, ch in c) + "endbfchar\n"
                 for c in (items[i:i + 100] for i in range(0, len(items), 100)))
    tu = ("/CIDInit /ProcSet findresource begin 12 dict begin begincmap /CMapName /Adobe-Identity-UCS def /CMapType 2 def\n"
          "1 begincodespacerange <0000> <FFFF> endcodespacerange\n" + bf + "endcmap end end")
    return pdf.make_indirect(Dictionary(Type=Name.Font, Subtype=Name.Type0, BaseFont=ps, Encoding=Name("/Identity-H"),
        DescendantFonts=Array([cid]), ToUnicode=pdf.make_stream(tu.encode())))


def make(path, live):
    pdf = pikepdf.new(); grads, used, body = [], {w: {} for w in FONTS}, []
    res = Dictionary(Font=Dictionary(), Shading=Dictionary(), XObject=Dictionary())
    for sp in Presentation(SRC).slides[0].shapes:
        if sp.shape_type == T.PICTURE:          # ロゴは1色(スミ100%)の二値マスク。透明は使わない
            a = Image.open(io.BytesIO(sp.image.blob)).convert("RGBA").getchannel("A")
            a = a.resize((a.width * 2, a.height * 2), Image.LANCZOS).point(lambda v: 0 if v >= 128 else 255).convert("1")
            im = pdf.make_stream(a.tobytes()); im.Type = Name.XObject; im.Subtype = Name.Image
            im.Width, im.Height, im.ImageMask, im.BitsPerComponent = a.width, a.height, True, 1
            res.XObject.Logo = im
            x, y, w, h = (v * U for v in (sp.left, sp.top, sp.width, sp.height))
            body.append(f"q 0 0 0 1 k {n(w)} 0 0 {n(h)} {P(x, y + h)} cm /Logo Do Q")
        elif sp.shape_type == T.TEXT_BOX:
            body.append(text(sp, live, used))
        else:
            body.append(shape(sp, grads))
    for i, (c0, c1, a, b) in enumerate(grads, 1):
        num = lambda s: Array([pikepdf.Object.parse(v.encode()) for v in s.split()])
        res.Shading[f"/Sh{i}"] = Dictionary(ShadingType=2, ColorSpace=Name.DeviceCMYK, Coords=Array([0, round(a, 3), 0, round(b, 3)]),
            Function=Dictionary(FunctionType=2, Domain=Array([0, 1]), C0=num(c0), C1=num(c1), N=1), Extend=Array([True, True]))
    if live:
        for wt, g in used.items():
            res.Font[f"/{wt}"] = font_obj(pdf, wt, g)
    pdf.add_blank_page(page_size=(PAGE, PAGE)); pg = pdf.pages[0]
    pg.Contents = pdf.make_stream("\n".join(body).encode()); pg.Resources = res
    box = lambda i: Array([round(i, 3), round(i, 3), round(PAGE - i, 3), round(PAGE - i, 3)])
    pg.MediaBox = pg.CropBox = pg.BleedBox = box(0); pg.TrimBox = box(B)
    pdf.save(path)


if __name__ == "__main__":
    out = f"{NAME}_入稿用_CMYK_塗り足し10mm"
    make(out + ".pdf", False)
    make(f"{NAME}_文字編集用_CMYK_塗り足し10mm.pdf", True)
    subprocess.run(["pdftops", "-eps", "-level3", out + ".pdf", out + ".eps"], check=True)
    for k, v in sorted(CMYK.items(), key=lambda kv: -sum(kv[1])):
        if sum(v) > 280 or k in ("0A4DA0", "0078C1", "14213D"):
            print(k, v, "合計", sum(v))
