"""Regenerate docs/demo-report.png from the synthetic samples.
Optional dev-only script; needs Pillow. Not a runtime dependency.
"""
import sys
sys.path.insert(0, "/home/hatch/workspace/open-source/excel-reconcile/src")
from decimal import Decimal
from excel_reconcile.cli import run
from excel_reconcile.report import summary_text
root="/home/hatch/workspace/open-source/excel-reconcile"
result,bank,ledger,out=run(f"{root}/examples/bank_sample.xlsx",f"{root}/examples/ledger_sample.xlsx",
    output="/tmp/demo-report.xlsx",tolerance=Decimal("0.05"),mask=True)
print(summary_text(result,len(bank),len(ledger)))

from openpyxl import load_workbook
wb=load_workbook("/tmp/demo-report.xlsx")
ws=wb["已匹配 Matched"]
rows=[[("" if c is None else str(c)) for c in r] for r in ws.iter_rows(values_only=True)]
print(rows[0]); [print(r) for r in rows[1:6]]

from PIL import Image,ImageDraw,ImageFont
F="/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"
FB="/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"
title=ImageFont.truetype(FB,34); h=ImageFont.truetype(FB,22); f=ImageFont.truetype(F,21); small=ImageFont.truetype(F,18)
W=1280; lines=summary_text(result,len(bank),len(ledger)).splitlines()
show=rows[:9]
H=150+len(lines)*32+50+len(show)*36+70
img=Image.new("RGB",(W,H),(250,248,243)); d=ImageDraw.Draw(img)
d.rectangle([0,0,W,92],fill=(31,58,64))
d.text((36,24),"excel-reconcile 演示报告（合成数据 · 已脱敏）",font=title,fill=(255,255,255))
y=116
for ln in lines:
    d.text((36,y),ln,font=f,fill=(40,40,40)); y+=32
y+=18; d.text((36,y),"已匹配（节选，来自实际生成的报告）",font=h,fill=(31,58,64)); y+=44
# pick columns: keep first 6 cols widths
widths=[110,140,140,170,140,500]
cols=[0,6,7,8,9,4]
for ri,r in enumerate(show):
    x=36
    if ri==0: d.rectangle([30,y-4,W-30,y+32],fill=(220,230,228))
    for ci,val in enumerate([r[c] for c in cols]):
        d.text((x,y),val[:22],font=small,fill=(30,30,30)); x+=widths[ci]
    y+=36
d.text((36,y+8),"纯本地运行 · 零网络 · 数据不出本机",font=small,fill=(110,110,110))
img.save(f"{root}/docs/demo-report.png")
print("saved",img.size)
