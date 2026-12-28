"""提案書PDF（4ページ）→ パネル用画像 assets/teian_1〜4.png（約300dpi）。オレンジは青系に置き換える
使い方: python3 proposal.py 提案書.pdf"""
import os, subprocess, sys, tempfile
import pikepdf
FILL = {("0.941", "0.514", "0"): ("0.549", "0.788", "0.933"), ("0.992", "0.922", "0.827"): ("0.863", "0.914", "0.969")}
TEXT = {"b35c00": "0a4da0"}
A = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
pdf = pikepdf.open(sys.argv[1])
for p in pdf.pages:
    ins = []
    for ops, op in pikepdf.parse_content_stream(p):
        key = tuple(str(o) for o in ops)
        if str(op) in ("rg", "RG") and key in FILL:
            ops = [pikepdf.Object.parse(v.encode()) for v in FILL[key]]
        ins.append((ops, op))
    p.Contents = pdf.make_stream(pikepdf.unparse_content_stream(ins))
    for x in p.Resources.XObject.values():
        cs = x.get("/ColorSpace")
        if isinstance(cs, pikepdf.Array) and str(cs[0]) == "/Indexed":
            pal = bytes(cs[3]) if isinstance(cs[3], pikepdf.String) else cs[3].read_bytes()
            h = pal.hex()
            if h[:6] in TEXT:
                x.ColorSpace = pikepdf.Array([cs[0], cs[1], cs[2], pikepdf.String(bytes.fromhex(TEXT[h[:6]] + h[6:]))])
t = tempfile.mkdtemp(); pdf.save(t + "/a.pdf")
ps = [subprocess.Popen(["pdftoppm", "-png", "-singlefile", "-f", str(i), "-l", str(i), "-scale-to-x", "3000", "-scale-to-y", "-1", t + "/a.pdf", f"{A}/teian_{i}"]) for i in range(1, 5)]
assert not any(q.wait() for q in ps)
