"""変更理由まとめをPDFに書き出す"""
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor, black
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
import textwrap

pdfmetrics.registerFont(UnicodeCIDFont('HeiseiKakuGo-W5'))
FONT = 'HeiseiKakuGo-W5'

src = "/Users/masashi/Desktop/cursor/マーケ/メディキャリ/セミナー原稿/セミナーv2_変更理由まとめ.md"
dst = "/Users/masashi/Desktop/cursor/マーケ/メディキャリ/セミナー原稿/セミナーv2_変更理由まとめ.pdf"

with open(src, encoding="utf-8") as f:
    raw = f.read()

PAGE_W, PAGE_H = A4
MARGIN_X = 20 * mm
MARGIN_TOP = 25 * mm
MARGIN_BOTTOM = 20 * mm
MAX_W = PAGE_W - 2 * MARGIN_X

NAVY = HexColor('#1E3056')
ORANGE = HexColor('#E87828')
GRAY = HexColor('#666666')
LIGHT_BG = HexColor('#F5F5F5')

c = canvas.Canvas(dst, pagesize=A4)
c.setTitle("セミナーv2 変更理由まとめ")

y = PAGE_H - MARGIN_TOP
page_num = 1

def new_page():
    global y, page_num
    c.setFillColor(HexColor('#999999'))
    c.setFont(FONT, 7)
    c.drawRightString(PAGE_W - MARGIN_X, 10 * mm, f"- {page_num} -")
    c.showPage()
    page_num += 1
    y = PAGE_H - MARGIN_TOP

def check_space(needed):
    global y
    if y - needed < MARGIN_BOTTOM:
        new_page()

lines = raw.split('\n')

for line in lines:
    stripped = line.strip()

    if stripped.startswith('# ') and not stripped.startswith('## '):
        check_space(20 * mm)
        title = stripped[2:]
        c.setFillColor(NAVY)
        c.setFont(FONT, 16)
        wrapped = textwrap.wrap(title, width=30)
        for wl in wrapped:
            check_space(10 * mm)
            c.drawString(MARGIN_X, y, wl)
            y -= 7 * mm
        c.setStrokeColor(ORANGE)
        c.setLineWidth(1.5)
        c.line(MARGIN_X, y + 2 * mm, PAGE_W - MARGIN_X, y + 2 * mm)
        y -= 6 * mm
        continue

    if stripped.startswith('## '):
        check_space(15 * mm)
        y -= 4 * mm
        title = stripped[3:]
        c.setFillColor(NAVY)
        c.setFont(FONT, 13)
        wrapped = textwrap.wrap(title, width=35)
        for wl in wrapped:
            check_space(8 * mm)
            c.drawString(MARGIN_X, y, wl)
            y -= 6 * mm
        c.setStrokeColor(ORANGE)
        c.setLineWidth(0.8)
        c.line(MARGIN_X, y + 2 * mm, PAGE_W - MARGIN_X, y + 2 * mm)
        y -= 4 * mm
        continue

    if stripped.startswith('### '):
        check_space(12 * mm)
        y -= 3 * mm
        title = stripped[4:]
        c.setFillColor(ORANGE)
        c.setFont(FONT, 11)
        wrapped = textwrap.wrap(title, width=40)
        for wl in wrapped:
            check_space(7 * mm)
            c.drawString(MARGIN_X, y, wl)
            y -= 5.5 * mm
        y -= 2 * mm
        continue

    if stripped.startswith('---'):
        y -= 2 * mm
        continue

    if stripped.startswith('|') and '---|' in stripped:
        continue

    if stripped.startswith('|'):
        cells = [cell.strip() for cell in stripped.split('|')[1:-1]]
        if not cells:
            continue
        check_space(6 * mm)
        c.setFillColor(black)
        c.setFont(FONT, 8)
        col_w = MAX_W / len(cells)
        for i, cell in enumerate(cells):
            x = MARGIN_X + i * col_w
            truncated = cell[:25] + "…" if len(cell) > 25 else cell
            c.drawString(x + 2 * mm, y, truncated)
        y -= 5 * mm
        continue

    if stripped == '':
        y -= 2 * mm
        continue

    if stripped.startswith('**') and stripped.endswith('**'):
        check_space(7 * mm)
        text = stripped.strip('*')
        c.setFillColor(NAVY)
        c.setFont(FONT, 10)
        wrapped = textwrap.wrap(text, width=45)
        for wl in wrapped:
            check_space(6 * mm)
            c.drawString(MARGIN_X, y, wl)
            y -= 5 * mm
        continue

    if stripped.startswith('- '):
        check_space(6 * mm)
        text = stripped[2:]
        c.setFillColor(black)
        c.setFont(FONT, 9)
        wrapped = textwrap.wrap(text, width=50)
        for j, wl in enumerate(wrapped):
            check_space(5 * mm)
            prefix = "・" if j == 0 else "　"
            c.drawString(MARGIN_X + 3 * mm, y, prefix + wl)
            y -= 4.5 * mm
        continue

    c.setFillColor(black if not stripped.startswith('**') else NAVY)
    text = stripped.replace('**', '')
    c.setFont(FONT, 9)
    wrapped = textwrap.wrap(text, width=52)
    for wl in wrapped:
        check_space(5 * mm)
        c.drawString(MARGIN_X, y, wl)
        y -= 4.5 * mm

c.setFillColor(HexColor('#999999'))
c.setFont(FONT, 7)
c.drawRightString(PAGE_W - MARGIN_X, 10 * mm, f"- {page_num} -")
c.save()
print(f"PDF saved: {dst}")
