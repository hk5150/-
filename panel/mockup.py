"""パネル前にカウンター(高さ900mm)と着席者を置いた見え方の確認図"""
from PIL import Image, ImageDraw
p=Image.open("確認用.png").convert("RGB").resize((1350,1350))
c=Image.new("RGB",(2000,1750),"#E9EAEC"); d=ImageDraw.Draw(c)
d.rectangle((0,1520,2000,1750),fill="#C9CBCF")
c.paste(p,(325,170))
k=.75; F=1520
def person(x,head,col):
    r=82; y=F-int(head*k)
    d.ellipse((x-r,y,x+r,y+2*r),fill=col)
    d.rounded_rectangle((x-165,y+2*r+14,x+165,F),70,fill=col)
for x in (650,1350): person(x,1250,"#59626E")
d.rectangle((345,F-int(900*k),1655,F+60),fill="#F7F7F5"); d.rectangle((325,F-int(900*k)-16,1675,F-int(900*k)+10),fill="#B79468")
c.save("確認用_ブース設置イメージ.png")
