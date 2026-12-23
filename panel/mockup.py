"""高い位置に貼り、下1/3(600mm)が手前のカウンター・人で隠れる想定の確認図"""
from PIL import Image, ImageDraw
p = Image.open("確認用_v2.png").convert("RGB").resize((1350, 1350))
c = Image.new("RGB", (2000, 2000), "#E9EAEC"); d = ImageDraw.Draw(c)
k = .75; F = 1850; TOP = 120          # 1mm=0.75px
d.rectangle((0, F, 2000, 2000), fill="#C9CBCF")
c.paste(p, (325, TOP))
hide = TOP + int(1200 * k)             # ここから下が隠れる
for x in (650, 1350):                  # 座った人の頭がちょうど隠れ始めの高さ
    d.rounded_rectangle((x - 165, hide + 178, x + 165, F), 70, fill="#59626E")
    d.ellipse((x - 82, hide, x + 82, hide + 164), fill="#59626E")
t = F - int(750 * k)
d.rectangle((345, t, 1655, F + 60), fill="#F7F7F5"); d.rectangle((325, t - 16, 1675, t + 10), fill="#B79468")
c.save("確認用_v2_ブース設置イメージ.png")
