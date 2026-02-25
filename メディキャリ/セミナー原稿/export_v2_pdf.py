"""
メディキャリ リアルセミナーv2 のスライド内容をPDFで書き出す。
各ページ＝1スライドのテキスト内容を再現する。
"""
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor, white, black
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from pptx import Presentation
from pptx.util import Emu
import textwrap, re

pdfmetrics.registerFont(UnicodeCIDFont('HeiseiKakuGo-W5'))
FONT = 'HeiseiKakuGo-W5'

NAVY = HexColor('#1E3056')
ORANGE = HexColor('#E87828')
WHITE = white
LIGHT = HexColor('#F0F4F8')
DARK = HexColor('#1E3056')

PAGE_W, PAGE_H = landscape(A4)

src = "/Users/masashi/Desktop/cursor/マーケ/メディキャリ/セミナー原稿/メディキャリ_リアルセミナーv2.pptx"
dst = "/Users/masashi/Desktop/cursor/マーケ/メディキャリ/セミナー原稿/メディキャリ_リアルセミナーv2.pdf"

prs = Presentation(src)

def extract_slide_texts(slide):
    """スライドから全テキストを抽出し、段落ごとのリストで返す"""
    paragraphs = []
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        for para in shape.text_frame.paragraphs:
            txt = para.text.strip()
            if txt:
                size = None
                bold = False
                for run in para.runs:
                    if run.font.size:
                        size = run.font.size
                    if run.font.bold:
                        bold = True
                paragraphs.append({
                    "text": txt,
                    "size": int(Emu(size).pt) if size else 24,
                    "bold": bold,
                })
    return paragraphs

def get_bg_color(slide):
    """スライドの背景色をざっくり判定"""
    for shape in slide.shapes:
        if shape.shape_type is not None:
            fill = shape.fill
            if fill and fill.type is not None:
                try:
                    rgb = fill.fore_color.rgb
                    hex_str = str(rgb)
                    r = int(hex_str[0:2], 16)
                    if r > 180:
                        return "light"
                except:
                    pass
            break
    return "dark"

c = canvas.Canvas(dst, pagesize=landscape(A4))
c.setTitle("メディキャリ リアルセミナー v2")

total = len(prs.slides)

for idx, slide in enumerate(prs.slides):
    paras = extract_slide_texts(slide)
    if not paras:
        c.setFillColor(NAVY)
        c.rect(0, 0, PAGE_W, PAGE_H, fill=1, stroke=0)
        c.setFillColor(ORANGE)
        c.rect(0, PAGE_H - 3*mm, PAGE_W, 3*mm, fill=1, stroke=0)
        c.setFillColor(WHITE)
        c.setFont(FONT, 12)
        c.drawCentredString(PAGE_W/2, PAGE_H/2, f"Slide {idx+1}")
        c.setFillColor(HexColor('#9EA8B8'))
        c.setFont(FONT, 8)
        c.drawRightString(PAGE_W - 15*mm, 8*mm, f"{idx+1} / {total}")
        c.showPage()
        continue

    theme = get_bg_color(slide)
    if theme == "light":
        c.setFillColor(LIGHT)
        c.rect(0, 0, PAGE_W, PAGE_H, fill=1, stroke=0)
        default_text_color = DARK
    else:
        c.setFillColor(NAVY)
        c.rect(0, 0, PAGE_W, PAGE_H, fill=1, stroke=0)
        default_text_color = WHITE

    c.setFillColor(ORANGE)
    c.rect(0, PAGE_H - 3*mm, PAGE_W, 3*mm, fill=1, stroke=0)

    y = PAGE_H - 20*mm
    margin_x = 25*mm
    max_width = PAGE_W - 2 * margin_x

    for p in paras:
        raw_text = p["text"]
        pt_size = p["size"]

        pdf_size = min(max(pt_size * 0.55, 7), 22)
        if p["bold"] and pdf_size < 16:
            pdf_size = min(pdf_size * 1.15, 22)

        c.setFont(FONT, pdf_size)

        if "PART" in raw_text and p["bold"]:
            c.setFillColor(ORANGE)
        elif p["bold"] and pt_size >= 36:
            c.setFillColor(ORANGE)
        elif "❌" in raw_text or "NG" in raw_text:
            c.setFillColor(HexColor('#E04545'))
        elif "✅" in raw_text or "OK" in raw_text or "○" in raw_text:
            c.setFillColor(HexColor('#2E8B57') if theme == "light" else ORANGE)
        elif "→" in raw_text and pt_size <= 22:
            c.setFillColor(HexColor('#9EA8B8'))
        else:
            c.setFillColor(default_text_color)

        chars_per_line = int(max_width / (pdf_size * 0.65))
        if chars_per_line < 10:
            chars_per_line = 40
        lines = textwrap.wrap(raw_text, width=chars_per_line) or [raw_text]

        line_height = pdf_size * 1.5
        for line in lines:
            if y < 15*mm:
                break
            c.drawString(margin_x, y, line)
            y -= line_height

        y -= pdf_size * 0.4

    c.setFillColor(HexColor('#9EA8B8') if theme == "dark" else HexColor('#6B7B8D'))
    c.setFont(FONT, 8)
    c.drawRightString(PAGE_W - 15*mm, 8*mm, f"{idx+1} / {total}")

    c.showPage()

c.save()
print(f"PDF saved: {dst}")
print(f"Total pages: {total}")
