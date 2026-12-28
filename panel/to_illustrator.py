"""編集用PPTX → Illustrator用データ（実寸1800mm、1単位=1pt）
  *_AI編集用_文字あり.svg      文字を打ち替えられる（Noto Sans JP が必要）
  *_AI用_アウトライン.svg/.pdf/.eps  文字を図形化（フォント不要）
"""
import base64, glob, html, io, itertools, os
from fontTools.pens.svgPathPen import SVGPathPen
from fontTools.pens.transformPen import TransformPen
from fontTools.ttLib import TTFont
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE as M, MSO_SHAPE_TYPE as T
from pptx.oxml.ns import qn
from PIL import Image
import cairosvg

os.chdir(os.path.dirname(os.path.abspath(__file__)))
SRC = glob.glob("*_v4_ロゴなし_*.pptx")[0]
NAME = "GXZEH_背面パネル_v4_ロゴなし_1800x1800"
U = 2 / 12700                      # EMU(1/2縮尺) → 実寸pt
SIZE = 1800 / 25.4 * 72
FD = os.path.expanduser("~/.fonts/NSJP-%s.ttf")
FONTS = {}
for w in ("Medium", "Bold", "Black"):
    f = TTFont(FD % w)
    FONTS[w] = (f, f.getBestCmap(), f.getGlyphSet(), f["hmtx"])
n = lambda v: f"{v:.3f}".rstrip("0").rstrip(".")


def fill_of(sp, defs):
    f = sp.fill
    if f.type == 3:
        gid = f"grad{len(defs) + 1}"
        a, b = [str(s.color.rgb) for s in f.gradient_stops]
        y0, y1 = sp.top * U, (sp.top + sp.height) * U
        defs.append(f'<linearGradient id="{gid}" gradientUnits="userSpaceOnUse" x1="0" y1="{n(y0)}" x2="0" y2="{n(y1)}">'
                    f'<stop offset="0" stop-color="#{a}"/><stop offset="1" stop-color="#{b}"/></linearGradient>')
        return f'fill="url(#{gid})"'
    return f'fill="#{f.fore_color.rgb}"'


def stroke_of(sp):
    ln = sp._element.spPr.find(qn("a:ln"))
    if ln is None or ln.find(qn("a:solidFill")) is None:
        return ""
    w = (sp.line.width or 9525) * U
    d = f' stroke-dasharray="{n(w * 4)} {n(w * 3)}"' if ln.find(qn("a:prstDash")) is not None else ""
    return f' stroke="#{sp.line.color.rgb}" stroke-width="{n(w)}"{d}'


def shape(sp, defs):
    x, y, w, h = (v * U for v in (sp.left, sp.top, sp.width, sp.height))
    st = fill_of(sp, defs) + stroke_of(sp)
    if sp.shape_type == T.FREEFORM:
        p = sp._element.spPr.find(qn("a:custGeom")).find(qn("a:pathLst")).find(qn("a:path"))
        kx, ky = w / max(1, int(p.get("w"))), h / max(1, int(p.get("h")))
        pts = " ".join(f"{n(x + int(q.get('x')) * kx)},{n(y + int(q.get('y')) * ky)}" for q in p.iter(qn("a:pt")))
        return f'<polygon points="{pts}" {st}/>'
    k = sp.auto_shape_type
    if k == M.OVAL:
        return f'<ellipse cx="{n(x + w / 2)}" cy="{n(y + h / 2)}" rx="{n(w / 2)}" ry="{n(h / 2)}" {st}/>'
    if k == M.PENTAGON:
        d = min(w, h) * sp.adjustments[0]
        return f'<polygon points="{n(x)},{n(y)} {n(x + w - d)},{n(y)} {n(x + w)},{n(y + h / 2)} {n(x + w - d)},{n(y + h)} {n(x)},{n(y + h)}" {st}/>'
    r = f' rx="{n(min(w, h) * sp.adjustments[0])}"' if k == M.ROUNDED_RECTANGLE else ""
    if k not in (M.RECTANGLE, M.ROUNDED_RECTANGLE):
        raise ValueError(k)
    return f'<rect x="{n(x)}" y="{n(y)}" width="{n(w)}" height="{n(h)}"{r} {st}/>'


def text(sp, outline):
    p = sp.text_frame.paragraphs[0]
    runs = []
    for r in p.runs:
        face = r.font.name
        w = "Bold" if face == "Noto Sans JP" else face.split()[-1]
        runs.append((r.text, r.font.size.pt * 2, str(r.font.color.rgb), w))
    x, y, w, h = (v * U for v in (sp.left, sp.top, sp.width, sp.height))
    big = max(s for _, s, _, _ in runs)
    base = y + h / 2 + big * (1.160 - .288) / 2
    adv = lambda t, s, wt: sum(FONTS[wt][3][FONTS[wt][1][ord(c)]][0] for c in t) * s / 1000
    total = sum(adv(t, s, wt) for t, s, _, wt in runs)
    if total > w + 1:
        print("はみ出し注意:", sp.text_frame.text, round(total - w))
    cx = x + (w - total) / 2 if p.alignment == 2 else x
    out = []
    for t, s, col, wt in runs:
        if outline:
            f, cmap, gs, hm = FONTS[wt]
            pen = SVGPathPen(gs, ntos=n)
            gx = cx
            for c in t:
                g = cmap[ord(c)]
                gs[g].draw(TransformPen(pen, (s / 1000, 0, 0, -s / 1000, gx, base)))
                gx += hm[g][0] * s / 1000
            out.append(f'<path d="{pen.getCommands()}" fill="#{col}"/>')
        else:
            num = {"Medium": 500, "Bold": 700, "Black": 900}[wt]
            out.append(f'<tspan font-family="\'NotoSansJP-{wt}\', \'Noto Sans JP\'" font-weight="{num}" font-size="{n(s)}" fill="#{col}">{html.escape(t)}</tspan>')
        cx += adv(t, s, wt)
    if outline:
        return f'<g>{"".join(out)}</g>'
    a = (x + w / 2, "middle") if p.alignment == 2 else (x, "start")
    return f'<text x="{n(a[0])}" y="{n(base)}" text-anchor="{a[1]}" xml:space="preserve">{"".join(out)}</text>'


def picture(sp, opaque=False):
    x, y, w, h = (v * U for v in (sp.left, sp.top, sp.width, sp.height))
    blob = sp.image.blob
    if opaque:                     # EPSは透明を持てないので白地に合成（ロゴの背面は白）
        im = Image.open(io.BytesIO(blob)).convert("RGBA")
        buf = io.BytesIO()
        Image.alpha_composite(Image.new("RGBA", im.size, "white"), im).convert("RGB").save(buf, "PNG")
        blob = buf.getvalue()
    b = base64.b64encode(blob).decode()
    return (f'<image x="{n(x)}" y="{n(y)}" width="{n(w)}" height="{n(h)}" '
            f'xlink:href="data:image/png;base64,{b}"/>')


def make(outline, opaque=False):
    defs, body = [], []
    shapes = Presentation(SRC).slides[0].shapes
    for lay, grp in itertools.groupby(shapes, key=lambda s: s.name.rsplit("_", 1)[0]):
        body.append(f'<g id="{lay}">')
        for sp in grp:
            if sp.shape_type == T.PICTURE:
                body.append(picture(sp, opaque))
            elif sp.shape_type == T.TEXT_BOX:
                body.append(text(sp, outline))
            else:
                body.append(shape(sp, defs))
        body.append("</g>")
    return (f'<?xml version="1.0" encoding="UTF-8"?>\n<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" '
            f'width="{n(SIZE)}px" height="{n(SIZE)}px" viewBox="0 0 {n(SIZE)} {n(SIZE)}">\n<defs>{"".join(defs)}</defs>\n'
            + "\n".join(body) + "\n</svg>\n")


if __name__ == "__main__":
    open(f"{NAME}_AI編集用_文字あり.svg", "w").write(make(False))
    o = make(True)
    open(f"{NAME}_AI用_アウトライン.svg", "w").write(o)
    # 1px=0.75pt で書き出されるため 4/3 倍して実寸に合わせる
    cairosvg.svg2pdf(bytestring=o.encode(), write_to=f"{NAME}_AI用_アウトライン.pdf", scale=4 / 3)
    cairosvg.svg2eps(bytestring=make(True, True).encode(), write_to=f"{NAME}_AI用_アウトライン.eps", scale=4 / 3)
