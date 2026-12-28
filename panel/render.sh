#!/bin/bash
# PPTX → 実寸1800mmのPDF と確認用PNG
set -e; cd "$(dirname "$0")"; python3 build.py
soffice --headless --convert-to 'pdf:impress_pdf_Export:{"UseLosslessCompression":{"type":"boolean","value":"true"},"ReduceImageResolution":{"type":"boolean","value":"false"}}' *.pptx >/dev/null 2>&1
python3 - <<'P'
import glob,os
from pypdf import PdfReader,PdfWriter
f=glob.glob("*縮尺1-2).pdf")[0]
w=PdfWriter(clone_from=f); p=w.pages[0]; p.scale_by(2); w.write("GXZEH_背面パネル_v4_ロゴなし_1800x1800_実寸.pdf"); os.remove(f)
print([float(v)/72*25.4 for v in p.mediabox])
P
pdftoppm -png -r 25 -singlefile GXZEH_背面パネル_v4_ロゴなし_1800x1800_実寸.pdf 確認用_v4
# 印刷用の画像（実寸150dpi = 約10630px角）
pdftoppm -png -r 150 -singlefile GXZEH_背面パネル_v4_ロゴなし_1800x1800_実寸.pdf GXZEH_背面パネル_v4_ロゴなし_1800x1800_150dpi
