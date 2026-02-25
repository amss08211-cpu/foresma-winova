from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

NAVY = RGBColor(0x1E, 0x30, 0x56)
NAVY_DEEP = RGBColor(0x14, 0x22, 0x3E)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
ORANGE = RGBColor(0xE8, 0x78, 0x2A)
ORANGE_LIGHT = RGBColor(0xFF, 0x9E, 0x4A)
LIGHT_BG = RGBColor(0xF0, 0xF4, 0xF8)
LIGHT_GRAY = RGBColor(0x9E, 0xA8, 0xB8)
MID_GRAY = RGBColor(0x6B, 0x7B, 0x8D)
DARK_TEXT = RGBColor(0x1E, 0x30, 0x56)
RED_ACCENT = RGBColor(0xE0, 0x45, 0x45)
SOFT_BLUE = RGBColor(0x3A, 0x5B, 0x8C)
BADGE_BLUE = RGBColor(0x2A, 0x4A, 0x7F)

FULL_W = prs.slide_width
FULL_H = prs.slide_height
CX = Inches(1.8)
CW = Inches(9.733)


def rect(slide, left, top, width, height, fill_color, corner=0):
    if corner > 0:
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        shape.adjustments[0] = corner
    else:
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    return shape


def bg(slide, color=NAVY):
    rect(slide, Emu(0), Emu(0), FULL_W, FULL_H, color)


def accent_bar_left(slide, left, top, height, color=ORANGE, width=Inches(0.08)):
    rect(slide, left, top, width, height, color)


def accent_bar_h(slide, y, width=Inches(2), color=ORANGE):
    cx = Inches(6.667) - width // 2
    rect(slide, cx, y, width, Inches(0.06), color)


def badge(slide, text, left, top, width=Inches(4), bg_color=BADGE_BLUE, text_color=WHITE, font_size=16):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, Inches(0.5))
    shape.adjustments[0] = 0.5
    shape.fill.solid()
    shape.fill.fore_color.rgb = bg_color
    shape.line.fill.background()
    tf = shape.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = text_color
    p.font.bold = True
    p.font.name = "Noto Sans JP"
    p.alignment = PP_ALIGN.CENTER
    return shape


def card(slide, left, top, width, height, border_color=NAVY):
    bg_shape = rect(slide, left, top, width, height, WHITE, corner=0.02)
    accent_bar_left(slide, left, top, height, color=border_color, width=Inches(0.07))
    return bg_shape


def tx(slide, text, left, top, width, height,
       font_size=28, color=WHITE, bold=False, alignment=PP_ALIGN.CENTER,
       font_name="Noto Sans JP"):
    txbox = slide.shapes.add_textbox(left, top, width, height)
    tf = txbox.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    return txbox


def multi_tx(slide, lines, left, top, width, height,
             font_size=24, color=WHITE, bold=False, alignment=PP_ALIGN.CENTER,
             font_name="Noto Sans JP"):
    txbox = slide.shapes.add_textbox(left, top, width, height)
    tf = txbox.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        c, b, sz = color, bold, font_size
        if isinstance(line, dict):
            p.text = line["text"]
            c = line.get("color", color)
            b = line.get("bold", bold)
            sz = line.get("size", font_size)
        else:
            p.text = line
        p.font.size = Pt(sz)
        p.font.color.rgb = c
        p.font.bold = b
        p.font.name = font_name
        p.alignment = alignment
        p.space_before = Pt(int(sz * 0.5))
        p.space_after = Pt(0)
    return txbox


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def top_accent_line(slide, color=ORANGE, y=Emu(0)):
    rect(slide, Emu(0), y, FULL_W, Inches(0.06), color)


# =============================================================
# SLIDE 1 — Title
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
rect(sl, Inches(4), Inches(1.4), Inches(5.333), Inches(0.5), ORANGE, corner=0.5)
tx(sl, "医療職のための", Inches(4), Inches(1.4), Inches(5.333), Inches(0.5),
   font_size=20, color=WHITE, bold=True)
multi_tx(sl, [
    {"text": '"失敗しないキャリア"', "size": 48, "color": ORANGE, "bold": True},
    {"text": "完全攻略セミナー", "size": 46, "color": WHITE, "bold": True},
], CX, Inches(2.5), CW, Inches(3.5))
tx(sl, "メディキャリ", Inches(4.5), Inches(6.2), Inches(4.333), Inches(0.6),
   font_size=18, color=LIGHT_GRAY)

# =============================================================
# SLIDE 2
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
accent_bar_h(sl, Inches(3.0), Inches(2), ORANGE)
tx(sl, "本日はご参加いただき\nありがとうございます", CX, Inches(3.3), CW, Inches(1.5),
   font_size=40, bold=True, color=WHITE)

# =============================================================
# SLIDE 3 — Rules
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
rect(sl, Inches(0), Inches(0.06), FULL_W, Inches(1.0), NAVY)
tx(sl, "お願い", Inches(0), Inches(0.15), FULL_W, Inches(0.8),
   font_size=28, color=WHITE, bold=True)
card(sl, Inches(2), Inches(1.5), Inches(9.333), Inches(5.2), ORANGE)
multi_tx(sl, [
    {"text": "✔  音声はミュートでお願いします", "size": 26, "color": NAVY},
    {"text": "✔  メモを取りながら聞いてください", "size": 26, "color": NAVY},
    {"text": "✔  質問は最後にまとめてお答えします", "size": 26, "color": NAVY},
    "",
    {"text": "※ 内容すべてをメモする必要はありません", "size": 22, "color": MID_GRAY},
    {"text": "  「これ覚えておきたい」と思ったことだけでOKです", "size": 22, "color": MID_GRAY},
], Inches(3), Inches(2.0), Inches(7.5), Inches(4.5), alignment=PP_ALIGN.LEFT)

# =============================================================
# SLIDE 4 — Materials
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "本日の資料について", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "セミナー途中の「学びの記録」ワークに", "size": 30, "color": WHITE},
    {"text": "取り組んでいただいた方に", "size": 30, "color": WHITE},
    {"text": "本日の資料を無料で配布いたします", "size": 34, "color": ORANGE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# =============================================================
# SLIDE 5 — Presents
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "ワーク参加者限定プレゼント", Inches(3.667), Inches(0.5), Inches(6), ORANGE)
items_5 = [
    "① 本日のセミナー資料（全ページ）",
    "② 企業面接で実際に聞かれた質問集",
    "③ 医療職100人のキャリア図鑑",
]
for i, item in enumerate(items_5):
    y = Inches(1.5) + Emu(int(Inches(1.5).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(1.2), NAVY)
    tx(sl, item, Inches(2.5), y, Inches(8.5), Inches(1.2),
       font_size=28, color=NAVY, bold=True, alignment=PP_ALIGN.LEFT)

# =============================================================
# SLIDE 6 — Goal
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
badge(sl, "セミナーのゴール", Inches(4.667), Inches(1.5), Inches(4), ORANGE)
multi_tx(sl, [
    {"text": "今日のセミナーを聞いた後に", "size": 28, "color": LIGHT_GRAY},
    {"text": "「明日からまず何をすればいいか」が", "size": 36, "color": WHITE, "bold": True},
    {"text": "ハッキリとわかっている状態", "size": 38, "color": ORANGE, "bold": True},
], CX, Inches(2.8), CW, Inches(3))

# =============================================================
# SLIDE 7 — Promise
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "一つだけお約束してください", "size": 26, "color": MID_GRAY},
    "",
    {"text": "今日の話を聞いた後", "size": 34, "color": NAVY, "bold": True},
    {"text": '必ず「行動」に結びつけてください', "size": 38, "color": RED_ACCENT, "bold": True},
    "",
    {"text": "聞いて終わり、では何も変わりません", "size": 26, "color": MID_GRAY},
], CX, Inches(1.5), CW, Inches(5))

# =============================================================
# SLIDE 8 — Agenda
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
rect(sl, Inches(0), Inches(0.06), FULL_W, Inches(1.0), NAVY)
tx(sl, "本日の流れ", Inches(0), Inches(0.15), FULL_W, Inches(0.8),
   font_size=28, color=WHITE, bold=True)
agenda = [
    ("PART 1", '医療職のキャリアの "真実"'),
    ("PART 2", '転職で "失敗する人" の共通点'),
    ("PART 3", 'エージェントの "裏側"'),
    ("PART 4", "失敗しないキャリアの作り方"),
    ("PART 5", "メディキャリのご紹介 ＋ ワーク・質疑応答"),
]
for i, (num, txt) in enumerate(agenda):
    y = Inches(1.5) + Emu(int(Inches(1.1).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(0.9), ORANGE)
    tx(sl, num, Inches(2.3), y, Inches(1.5), Inches(0.9),
       font_size=20, color=ORANGE, bold=True, alignment=PP_ALIGN.CENTER)
    tx(sl, txt, Inches(3.8), y, Inches(7.2), Inches(0.9),
       font_size=24, color=NAVY, bold=True, alignment=PP_ALIGN.LEFT)

# =============================================================
# PART 1: EMPATHY + SELF-INTRO (Slides 9-22)
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "まず初めに", "size": 20, "color": MID_GRAY},
    "",
    {"text": "あなたは5年後", "size": 42, "color": NAVY, "bold": True},
    {"text": "どんな生活をしていたいですか？", "size": 42, "color": NAVY, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))
accent_bar_h(sl, Inches(6.5), Inches(3), NAVY)

# SLIDE 10
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
card(sl, Inches(2), Inches(1.2), Inches(9.333), Inches(5), ORANGE)
multi_tx(sl, [
    {"text": "「正直、今の延長線上にしか想像できない…」", "size": 26, "color": MID_GRAY},
    "",
    {"text": "「このまま臨床を続けるしかないのかな」", "size": 26, "color": MID_GRAY},
    "",
    {"text": "「転職したいけど、医療しか知らない」", "size": 26, "color": MID_GRAY},
    "",
    "",
    {"text": "そう感じている方、実は多いんです", "size": 32, "color": NAVY, "bold": True},
], Inches(2.8), Inches(1.5), Inches(8), Inches(4.5))

# SLIDE 11
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
accent_bar_h(sl, Inches(3.0), Inches(2), ORANGE)
tx(sl, "実は、私自身がそうでした", CX, Inches(3.3), CW, Inches(1.2),
   font_size=44, bold=True, color=WHITE)

# SLIDE 12 — Self-intro
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
rect(sl, Inches(0), Inches(0.06), Inches(13.333), Inches(1.0), NAVY)
tx(sl, "自己紹介", Inches(0), Inches(0.15), Inches(13.333), Inches(0.8),
   font_size=28, color=WHITE, bold=True)
card(sl, Inches(1.5), Inches(1.5), Inches(10.333), Inches(5.2), NAVY)
multi_tx(sl, [
    {"text": "○○（名前）", "size": 36, "color": NAVY, "bold": True},
    "",
    {"text": "・元 視能訓練士（眼科の国家資格）", "size": 22, "color": MID_GRAY},
    {"text": "・養成校 → 大学院（眼科疾患の研究）", "size": 22, "color": MID_GRAY},
    {"text": "・医療系IT企業での勤務経験", "size": 22, "color": MID_GRAY},
    {"text": "・ヘルスケアビジネスコンテスト入賞", "size": 22, "color": MID_GRAY},
    "",
    {"text": "臨床 × ビジネス × 研究 の3軸でキャリアを構築", "size": 26, "color": ORANGE, "bold": True},
], Inches(2.5), Inches(2.0), Inches(8.5), Inches(4.2), alignment=PP_ALIGN.LEFT)

# SLIDE 13
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "私自身も医療の国家資格を持っています", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "臨床も研究もやってきました", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "でも、このまま臨床だけを続けることに", "size": 32, "color": WHITE, "bold": True},
    {"text": "ずっと漠然とした不安を抱えていました", "size": 32, "color": WHITE, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 14
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "医療職って", "size": 34, "color": LIGHT_GRAY},
    {"text": "高校生の時に", "size": 46, "color": WHITE, "bold": True},
    {"text": "人生が決まってしまう", "size": 46, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))

# SLIDE 15
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
rect(sl, Inches(1.5), Inches(1.5), Inches(10.333), Inches(1.2), NAVY, corner=0.08)
tx(sl, "高校 → 養成校 → 国試 → 病院", Inches(1.5), Inches(1.6), Inches(10.333), Inches(1.0),
   font_size=34, color=WHITE, bold=True)
multi_tx(sl, [
    {"text": "ずっとレールの上を走ってきた", "size": 36, "color": NAVY, "bold": True},
    "",
    {"text": "就活も、自己分析も、業界研究も", "size": 28, "color": MID_GRAY},
    {"text": "経験したことがない", "size": 34, "color": RED_ACCENT, "bold": True},
], CX, Inches(3.2), CW, Inches(3.5))

# SLIDE 16
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "だから", "size": 24, "color": MID_GRAY},
    {"text": "「自分が何をしたいのか」", "size": 38, "color": NAVY, "bold": True},
    {"text": "「何ができるのか」", "size": 38, "color": NAVY, "bold": True},
    {"text": "考えたことすらない", "size": 38, "color": NAVY, "bold": True},
    "",
    {"text": "それは当然のことです", "size": 30, "color": ORANGE, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 17
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
tx(sl, "「転職」が頭をよぎっても…", CX, Inches(3.0), CW, Inches(1.2),
   font_size=42, bold=True, color=WHITE)

# SLIDE 18
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
card(sl, Inches(2), Inches(1.0), Inches(9.333), Inches(5.5), RED_ACCENT)
multi_tx(sl, [
    {"text": "✕  何をすればいいかわからない", "size": 28, "color": RED_ACCENT},
    {"text": "✕  周りに相談できる人がいない", "size": 28, "color": RED_ACCENT},
    {"text": "✕  同僚も先輩も全員医療職", "size": 28, "color": RED_ACCENT},
    {"text": "✕  「3年は続けろ」と言われる", "size": 28, "color": RED_ACCENT},
    "",
    {"text": "結局、何も変わらないまま", "size": 32, "color": NAVY, "bold": True},
    {"text": '気づけば "もう1年" が過ぎていく', "size": 32, "color": NAVY, "bold": True},
], Inches(3), Inches(1.5), Inches(7.5), Inches(4.5))

# SLIDE 19
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "あ、このまま私", "size": 36, "color": LIGHT_GRAY},
    {"text": "何も解決できずに", "size": 40, "color": WHITE, "bold": True},
    {"text": "ずっとこのままなのかな", "size": 40, "color": WHITE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))

# SLIDE 20
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "でも、安心してください", "size": 28, "color": ORANGE, "bold": True},
    "",
    {"text": "今日のこのセミナーが", "size": 36, "color": WHITE, "bold": True},
    {"text": "まさに悩んでいる皆さんの", "size": 36, "color": WHITE, "bold": True},
    {"text": "「最初の一歩」になります", "size": 36, "color": WHITE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# SLIDE 21
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
accent_bar_h(sl, Inches(2.5), Inches(2.5), NAVY)
multi_tx(sl, [
    {"text": "もう1人で悩まないでください", "size": 40, "color": NAVY, "bold": True},
    "",
    {"text": "今日、一緒に解決策を見つけましょう", "size": 30, "color": ORANGE, "bold": True},
], CX, Inches(3.0), CW, Inches(3.5))

# SLIDE 22
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
tx(sl, "ではここから本題に入っていきます", CX, Inches(3.0), CW, Inches(1.2),
   font_size=38, bold=True, color=WHITE)

# =============================================================
# PART 2: CAREER TRUTH (Slides 23-50)
# =============================================================
# SLIDE 23 — Section title
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY_DEEP)
top_accent_line(sl, ORANGE)
rect(sl, Inches(4.5), Inches(1.2), Inches(4.333), Inches(0.7), ORANGE, corner=0.5)
tx(sl, "PART 1", Inches(4.5), Inches(1.2), Inches(4.333), Inches(0.7),
   font_size=22, color=WHITE, bold=True)
multi_tx(sl, [
    {"text": "医療職のキャリアの", "size": 40, "color": WHITE, "bold": True},
    {"text": '"真実"', "size": 48, "color": ORANGE, "bold": True},
], CX, Inches(2.5), CW, Inches(3.5))

# SLIDE 24
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "まず知ってほしいのが", "size": 28, "color": LIGHT_GRAY},
    {"text": "医療職のキャリアに潜む", "size": 36, "color": WHITE, "bold": True},
    {"text": '"3つの落とし穴"', "size": 44, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))

# SLIDE 25 — Pitfall 1
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "落とし穴 ①", Inches(4.667), Inches(2.0), Inches(4), NAVY)
tx(sl, '年収に "天井" がある', CX, Inches(3.2), CW, Inches(1.5),
   font_size=46, bold=True, color=NAVY)

# SLIDE 26
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "理学療法士の場合", Inches(4.667), Inches(0.6), Inches(4), SOFT_BLUE)
multi_tx(sl, [
    {"text": "1単位 ＝ 20分 ＝ 約1,800円", "size": 30, "color": NAVY, "bold": True},
    {"text": "↓", "size": 28, "color": MID_GRAY},
    {"text": "1時間の売上 ≒ 約5,000円", "size": 30, "color": NAVY, "bold": True},
    {"text": "↓", "size": 28, "color": MID_GRAY},
    {"text": "どれだけ頑張っても", "size": 32, "color": DARK_TEXT},
    {"text": '売上の上限が "制度" で決まっている', "size": 36, "color": RED_ACCENT, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 27
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "PT・OTの平均年収：約350〜430万円", "size": 30, "color": LIGHT_GRAY},
    "",
    {"text": "10年働いても、20年働いても", "size": 36, "color": WHITE, "bold": True},
    {"text": "年収はほとんど上がらない", "size": 42, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))

# SLIDE 28
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "一般企業の場合", Inches(4.667), Inches(0.8), Inches(4), ORANGE)
multi_tx(sl, [
    {"text": "商品が良くなれば → 値上げできる", "size": 28, "color": MID_GRAY},
    {"text": "会社の業績が上がれば → 給料が上がる", "size": 28, "color": MID_GRAY},
    "",
    {"text": "「頑張り」が年収に反映される", "size": 36, "color": NAVY, "bold": True},
    "",
    {"text": "医療職にはこの仕組みがない", "size": 30, "color": RED_ACCENT, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# SLIDE 29 — Pitfall 2
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "落とし穴 ②", Inches(4.667), Inches(2.0), Inches(4), NAVY)
tx(sl, "「3年は続けろ」の罠", CX, Inches(3.2), CW, Inches(1.5),
   font_size=46, bold=True, color=NAVY)

# SLIDE 30
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
card(sl, Inches(2.5), Inches(1.2), Inches(8.333), Inches(5), SOFT_BLUE)
multi_tx(sl, [
    {"text": "「まだ1年目でしょ？」", "size": 30, "color": MID_GRAY},
    {"text": "「石の上にも3年だよ」", "size": 30, "color": MID_GRAY},
    {"text": "「まずは臨床をしっかりやりなさい」", "size": 30, "color": MID_GRAY},
    "",
    {"text": "↑ よく言われませんか？", "size": 30, "color": NAVY, "bold": True},
], Inches(3.2), Inches(1.8), Inches(7), Inches(4))

# SLIDE 31
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "でも、知っていますか？", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "一般企業への未経験転職は", "size": 34, "color": WHITE, "bold": True},
    {"text": "26歳前後を境に", "size": 44, "color": ORANGE, "bold": True},
    {"text": "急激に難しくなる", "size": 44, "color": ORANGE, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 32
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
tx(sl, "企業の採用担当の本音", CX, Inches(0.6), CW, Inches(0.8),
   font_size=20, color=MID_GRAY)
multi_tx(sl, [
    {"text": "「22歳の未経験」と「28歳の未経験」", "size": 34, "color": NAVY, "bold": True},
    "",
    {"text": "どちらを採用したいですか？", "size": 38, "color": NAVY, "bold": True},
    "",
    {"text": "→ 答えは明白です", "size": 32, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))

# SLIDE 33
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "3年待つ → 25〜26歳", "size": 30, "color": LIGHT_GRAY},
    {"text": "5年待つ → 27〜28歳", "size": 30, "color": LIGHT_GRAY},
    "",
    {"text": "一般企業への扉が", "size": 38, "color": WHITE, "bold": True},
    {"text": "どんどん閉じていく", "size": 38, "color": ORANGE, "bold": True},
], CX, Inches(1.5), CW, Inches(4.5))

# SLIDE 34 — Pitfall 3
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "落とし穴 ③", Inches(4.667), Inches(2.0), Inches(4), NAVY)
multi_tx(sl, [
    {"text": "「転職＝病院を変えること」", "size": 42, "color": NAVY, "bold": True},
    {"text": "という思い込み", "size": 42, "color": NAVY, "bold": True},
], CX, Inches(3.2), CW, Inches(2.5))

# SLIDE 35
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "A病院 → B病院", "size": 32, "color": MID_GRAY},
    {"text": "B病院 → Cクリニック", "size": 32, "color": MID_GRAY},
    "",
    {"text": "仕事内容は変わらない", "size": 30, "color": RED_ACCENT, "bold": True},
    {"text": "年収もほぼ変わらない", "size": 30, "color": RED_ACCENT, "bold": True},
    {"text": "根本的な問題は解決しない", "size": 34, "color": NAVY, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 36 — Summary
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
rect(sl, Inches(0), Inches(0.06), FULL_W, Inches(1.0), NAVY)
tx(sl, "まとめ：3つの落とし穴", Inches(0), Inches(0.15), FULL_W, Inches(0.8),
   font_size=28, color=WHITE, bold=True)
for i, txt in enumerate([
    "①  年収に制度上の天井がある",
    "②  「3年待つ」うちに転職の扉が閉じる",
    "③  病院間の転職では根本解決しない",
]):
    y = Inches(1.5) + Emu(int(Inches(1.2).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(1.0), RED_ACCENT)
    tx(sl, txt, Inches(2.5), y, Inches(8.5), Inches(1.0),
       font_size=26, color=NAVY, bold=True, alignment=PP_ALIGN.LEFT)
multi_tx(sl, [
    {"text": "でも、大丈夫です", "size": 32, "color": ORANGE, "bold": True},
    {"text": "知っていれば、対策ができます", "size": 32, "color": NAVY, "bold": True},
], CX, Inches(5.2), CW, Inches(2))

# SLIDE 37
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "ここからは", "size": 26, "color": LIGHT_GRAY},
    {"text": '"可能性" の話をします', "size": 40, "color": WHITE, "bold": True},
    "",
    {"text": "皆さんの選択肢は", "size": 28, "color": LIGHT_GRAY},
    {"text": "思っている以上に広いです", "size": 34, "color": ORANGE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# SLIDE 38
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY_DEEP)
top_accent_line(sl, ORANGE)
accent_bar_h(sl, Inches(2.8), Inches(2), ORANGE)
multi_tx(sl, [
    {"text": "医療資格を活かせる", "size": 38, "color": WHITE, "bold": True},
    {"text": '"企業" の世界', "size": 46, "color": ORANGE, "bold": True},
], CX, Inches(3.2), CW, Inches(3.5))

# SLIDE 39
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": 'そもそも「企業転職」って何？', "size": 32, "color": NAVY, "bold": True},
    "",
    {"text": "医療系一般企業・ヘルスケア企業に", "size": 26, "color": MID_GRAY},
    {"text": "勤めることを", "size": 26, "color": MID_GRAY},
    {"text": '医療職の「企業転職」と呼んでいます', "size": 30, "color": NAVY, "bold": True},
    "",
    {"text": "オフィスワーク / 土日休み / オフィスカジュアル", "size": 22, "color": LIGHT_GRAY},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 40 — Career Map
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "医療系一般企業の全体像", Inches(3.667), Inches(0.3), Inches(6), NAVY)
# Left column
card(sl, Inches(0.5), Inches(1.2), Inches(5.8), Inches(5.8), NAVY)
tx(sl, "【医療機関向け】", Inches(0.8), Inches(1.3), Inches(5), Inches(0.5),
   font_size=20, color=ORANGE, bold=True, alignment=PP_ALIGN.LEFT)
left_items = ["・医療機器メーカー", "・医薬品メーカー", "・医療IT（電子カルテ等）",
              "・医療系出版社・研修", "・人材紹介・コンサルティング"]
for i, item in enumerate(left_items):
    tx(sl, item, Inches(1), Inches(2.0 + i * 0.7), Inches(4.5), Inches(0.6),
       font_size=22, color=NAVY, alignment=PP_ALIGN.LEFT)
# Right column
card(sl, Inches(7), Inches(1.2), Inches(5.8), Inches(5.8), ORANGE)
tx(sl, "【ヘルスケア領域】", Inches(7.3), Inches(1.3), Inches(5), Inches(0.5),
   font_size=20, color=ORANGE, bold=True, alignment=PP_ALIGN.LEFT)
right_items = ["・産業保健", "・医療ITアプリ", "・フィットネス・ウェルネス",
               "・ヘルステック", "・健康食品・サプリ"]
for i, item in enumerate(right_items):
    tx(sl, item, Inches(7.5), Inches(2.0 + i * 0.7), Inches(4.5), Inches(0.6),
       font_size=22, color=NAVY, alignment=PP_ALIGN.LEFT)

# SLIDE 41
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "しかもこの右側はめちゃくちゃ幅広い", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "ライザップもこの一員", "size": 32, "color": WHITE, "bold": True},
    {"text": "Appleもこの一員", "size": 32, "color": WHITE, "bold": True},
    {"text": "Amazonの薬配達もここ", "size": 32, "color": WHITE, "bold": True},
    "",
    {"text": "皆さんの資格が活きる場所は", "size": 28, "color": LIGHT_GRAY},
    {"text": "想像以上にたくさんあります", "size": 34, "color": ORANGE, "bold": True},
], CX, Inches(1.0), CW, Inches(5.5))

# SLIDE 42
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "各領域 × 職種の広がり", Inches(3.667), Inches(0.4), Inches(6), SOFT_BLUE)
multi_tx(sl, [
    {"text": "営業 / マーケティング / 企画", "size": 26, "color": NAVY},
    {"text": "カスタマーサクセス / 開発", "size": 26, "color": NAVY},
    {"text": "メディカルライター / CRA", "size": 26, "color": NAVY},
    {"text": "フィールドアプリケーション…", "size": 26, "color": NAVY},
    "",
    {"text": "業界 × 職種 の掛け合わせで", "size": 32, "color": NAVY, "bold": True},
    {"text": "選択肢は無限に広がる", "size": 36, "color": ORANGE, "bold": True},
], CX, Inches(1.3), CW, Inches(5.5))

# SLIDE 43
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "ここで大事なこと", "size": 24, "color": LIGHT_GRAY},
    "",
    {"text": '医療資格を「活かす」とは', "size": 38, "color": WHITE, "bold": True},
    {"text": "どういうことか？", "size": 38, "color": WHITE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))

# SLIDE 44
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "臨床の場合", "size": 22, "color": MID_GRAY},
    {"text": '資格 ＝ その仕事をやるための "チケット"', "size": 30, "color": NAVY, "bold": True},
    "",
    {"text": "企業の場合", "size": 22, "color": MID_GRAY},
    {"text": '資格 ＝ 持っていると有利になる "武器"', "size": 30, "color": ORANGE, "bold": True},
    "",
    {"text": "この違いを理解してください", "size": 34, "color": NAVY, "bold": True},
], CX, Inches(1.3), CW, Inches(5.5))

# SLIDE 45
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "企業が医療資格者をわざわざ雇う理由", Inches(2.667), Inches(0.4), Inches(8), NAVY)
reasons = [
    "① 患者様とのコミュニケーション経験",
    "② 医療者との共通言語で話せること",
    "③ 医療の専門知識を体系的に持っていること",
]
for i, item in enumerate(reasons):
    y = Inches(1.3) + Emu(int(Inches(1.5).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(1.2), ORANGE)
    tx(sl, item, Inches(2.5), y, Inches(8.5), Inches(1.2),
       font_size=26, color=NAVY, bold=True, alignment=PP_ALIGN.LEFT)
tx(sl, 'この3つが企業で "評価される" ポイント', CX, Inches(6.0), CW, Inches(0.8),
   font_size=26, color=ORANGE, bold=True)

# SLIDE 46
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "つまり", "size": 24, "color": LIGHT_GRAY},
    "",
    {"text": "皆さんが「当たり前」だと思っている", "size": 32, "color": WHITE, "bold": True},
    {"text": "経験やスキルが", "size": 32, "color": WHITE, "bold": True},
    {"text": '企業にとっては "希少な武器" になる', "size": 36, "color": ORANGE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# SLIDE 47
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "数字で見る選択肢の広さ", Inches(3.667), Inches(0.5), Inches(6), NAVY)
multi_tx(sl, [
    {"text": "日本の企業数：約370万社", "size": 30, "color": NAVY, "bold": True},
    {"text": "日本の病院数：約8,500", "size": 24, "color": MID_GRAY},
    {"text": "日本のクリニック数：約10万件", "size": 24, "color": MID_GRAY},
    "",
    {"text": "転職サイトに載っている求人は", "size": 26, "color": MID_GRAY},
    {"text": "全体のほんの数パーセント", "size": 34, "color": RED_ACCENT, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 48
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
rect(sl, Inches(0), Inches(0.06), FULL_W, Inches(1.0), NAVY)
tx(sl, "ここまでのまとめ", Inches(0), Inches(0.15), FULL_W, Inches(0.8),
   font_size=28, color=WHITE, bold=True)
for i, txt in enumerate([
    "医療職の年収には制度上の天井がある",
    "でも、医療資格を活かせる企業は想像以上に多い",
    '企業では資格は "武器" になる',
    "選択肢は病院だけじゃない",
]):
    y = Inches(1.5) + Emu(int(Inches(1.2).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(1.0), ORANGE)
    tx(sl, f"・{txt}", Inches(2.5), y, Inches(8.5), Inches(1.0),
       font_size=24, color=NAVY, bold=True, alignment=PP_ALIGN.LEFT)

# SLIDE 49
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "では、こんなに選択肢があるのに", "size": 28, "color": LIGHT_GRAY},
    {"text": "なぜ多くの人が", "size": 36, "color": WHITE, "bold": True},
    {"text": "転職で失敗してしまうのか？", "size": 38, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))

# SLIDE 50
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY_DEEP)
top_accent_line(sl, ORANGE)
tx(sl, "ここからが今日の核心です", CX, Inches(3.0), CW, Inches(1.2),
   font_size=44, bold=True, color=WHITE)

# =============================================================
# PART 3: FAILURE PATTERNS (Slides 51-69)
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY_DEEP)
top_accent_line(sl, ORANGE)
rect(sl, Inches(4.5), Inches(1.2), Inches(4.333), Inches(0.7), ORANGE, corner=0.5)
tx(sl, "PART 2", Inches(4.5), Inches(1.2), Inches(4.333), Inches(0.7),
   font_size=22, color=WHITE, bold=True)
multi_tx(sl, [
    {"text": '転職で "失敗する人" の', "size": 40, "color": WHITE, "bold": True},
    {"text": "共通点", "size": 48, "color": ORANGE, "bold": True},
], CX, Inches(2.5), CW, Inches(3.5))

# SLIDE 52 — Checklist intro
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "ここで皆さんにワークを", "size": 28, "color": LIGHT_GRAY},
    {"text": "やっていただきます", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "「転職力チェックリスト」", "size": 42, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))

# SLIDE 53 — Checklist
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "転職力チェックリスト", Inches(3.667), Inches(0.3), Inches(6), NAVY)
checks = [
    "転職の条件は給料・勤務時間・勤務地の優先度が高い",
    "求人同士を比較して良し悪しを判断している",
    "今よりも条件が良くなれば転職していいと思う",
    "良い求人が見つかったら転職を考える",
    "自分の5年後のキャリア目標が明確でない",
    "自分の強みを3つ以上言語化できない",
    "転職＝転職サイトに登録することだと思っている",
    "「とりあえず情報収集」の段階から進んでいない",
]
for i, item in enumerate(checks):
    y = Inches(1.0) + Emu(int(Inches(0.75).emu * i))
    tx(sl, f"□  {item}", Inches(2), y, Inches(9.5), Inches(0.65),
       font_size=20, color=NAVY, alignment=PP_ALIGN.LEFT)
tx(sl, "いくつチェックがつきましたか？", Inches(2), Inches(7.0), Inches(9.5), Inches(0.5),
   font_size=22, color=ORANGE, bold=True, alignment=PP_ALIGN.LEFT)

# SLIDE 54 — Result
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "結果発表", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "2つ以上チェックがついた方…", "size": 34, "color": WHITE, "bold": True},
    "",
    {"text": "転職、失敗します", "size": 48, "color": ORANGE, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 55
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "特にこの4つに注意", Inches(4.167), Inches(0.4), Inches(5), RED_ACCENT)
danger = [
    "条件は給料・勤務時間・勤務地が優先",
    "求人同士を比較して良し悪しを判断",
    "今より条件が良くなれば転職していい",
    "良い求人が見つかったら転職を考える",
]
for i, item in enumerate(danger):
    y = Inches(1.3) + Emu(int(Inches(1.2).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(1.0), RED_ACCENT)
    tx(sl, f"・{item}", Inches(2.5), y, Inches(8.5), Inches(1.0),
       font_size=24, color=RED_ACCENT, bold=True, alignment=PP_ALIGN.LEFT)
tx(sl, "この思考のまま転職すると確実に失敗を繰り返します", CX, Inches(6.2), CW, Inches(0.6),
   font_size=22, color=NAVY, bold=True)

# SLIDE 56
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "なぜか？", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "これは全て", "size": 34, "color": WHITE, "bold": True},
    {"text": '"逃避型転職" の思考パターン', "size": 42, "color": ORANGE, "bold": True},
    {"text": "だからです", "size": 34, "color": WHITE, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 57
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, '"逃避型転職" とは', Inches(4.167), Inches(1.5), Inches(5), NAVY)
multi_tx(sl, [
    {"text": "今の状況が嫌だから", "size": 36, "color": NAVY, "bold": True},
    {"text": "そこから逃げるための転職", "size": 40, "color": RED_ACCENT, "bold": True},
], CX, Inches(3.5), CW, Inches(3))

# SLIDE 58
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
tx(sl, "転職を考えるきっかけ、こうなっていませんか？", Inches(1), Inches(0.4), Inches(11.333), Inches(0.6),
   font_size=22, color=MID_GRAY)
card(sl, Inches(2), Inches(1.2), Inches(9.333), Inches(5.5), RED_ACCENT)
multi_tx(sl, [
    {"text": "「人間関係が合わない」", "size": 28, "color": MID_GRAY},
    {"text": "「夜勤がきつい」", "size": 28, "color": MID_GRAY},
    {"text": "「給料が上がらない」", "size": 28, "color": MID_GRAY},
    {"text": "「精神的にきつい」", "size": 28, "color": MID_GRAY},
    "",
    {"text": "↓", "size": 28, "color": MID_GRAY},
    "",
    {"text": "今よりマシなところに行きたい", "size": 34, "color": NAVY, "bold": True},
], Inches(3), Inches(1.5), Inches(7.5), Inches(5))

# SLIDE 59
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "この思考で転職すると…", "size": 24, "color": LIGHT_GRAY},
    "",
    {"text": "今より年収が高いところがいい", "size": 28, "color": WHITE},
    {"text": "家から近い方がいい", "size": 28, "color": WHITE},
    {"text": "休みが多い方がいい", "size": 28, "color": WHITE},
    "",
    {"text": '「条件」だけを見て転職先を選ぶ', "size": 34, "color": ORANGE, "bold": True},
], CX, Inches(1.3), CW, Inches(5.5))

# SLIDE 60
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "そして、また嫌なことがあったら…", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "また転職", "size": 44, "color": WHITE, "bold": True},
    "",
    {"text": '"逃げの転職" は', "size": 36, "color": ORANGE, "bold": True},
    {"text": "残念ながら、繰り返します", "size": 36, "color": WHITE, "bold": True},
    {"text": "ほぼ必ず、繰り返します", "size": 36, "color": RED_ACCENT, "bold": True},
], CX, Inches(1.0), CW, Inches(5.5))

# SLIDE 61
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "日本の転職市場の現実", Inches(3.667), Inches(0.5), Inches(6), NAVY)
multi_tx(sl, [
    {"text": "生涯で在籍する企業数の平均：2〜3社", "size": 30, "color": NAVY, "bold": True},
    "",
    {"text": "20代で2社まで", "size": 28, "color": MID_GRAY},
    {"text": "30代で3社まで", "size": 28, "color": MID_GRAY},
    "",
    {"text": "これを大幅に超えると", "size": 26, "color": MID_GRAY},
    {"text": "書類選考すら通らなくなる", "size": 34, "color": RED_ACCENT, "bold": True},
], CX, Inches(1.3), CW, Inches(5.5))

# SLIDE 62
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
badge(sl, "医療業界特有の問題", Inches(4.167), Inches(0.5), Inches(5), RED_ACCENT)
multi_tx(sl, [
    {"text": "人手不足だから、転職がとにかく簡単", "size": 30, "color": WHITE, "bold": True},
    "",
    {"text": "面接で落ちることがほぼない", "size": 26, "color": LIGHT_GRAY},
    {"text": "転職サイトからの電話もひっきりなし", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "甘い蜜がたくさんある環境にいるから", "size": 26, "color": LIGHT_GRAY},
    {"text": '"逃げの転職" をしやすい', "size": 34, "color": ORANGE, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 63
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "あなたのキャリア", "size": 30, "color": MID_GRAY},
    {"text": "こうなっていませんか？", "size": 38, "color": NAVY, "bold": True},
], CX, Inches(2.5), CW, Inches(3))

# SLIDE 64
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "土台がない積み木の上に", "size": 36, "color": WHITE, "bold": True},
    {"text": "何を積んでも崩れる", "size": 42, "color": ORANGE, "bold": True},
], CX, Inches(2.5), CW, Inches(3))

# SLIDE 65
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "転職サイトやエージェントで", "size": 28, "color": MID_GRAY},
    {"text": "新しい積み木を次々置いても", "size": 28, "color": MID_GRAY},
    "",
    {"text": "結局すぐ崩れて", "size": 34, "color": NAVY, "bold": True},
    {"text": "うまくいかない", "size": 38, "color": RED_ACCENT, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# SLIDE 66
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "大事なのは――", "size": 24, "color": LIGHT_GRAY},
    "",
    {"text": "「本当は何を大事にしたいのか」", "size": 34, "color": WHITE, "bold": True},
    {"text": "「自分の強みや弱み」", "size": 34, "color": WHITE, "bold": True},
    "",
    {"text": "をしっかりと考え", "size": 28, "color": LIGHT_GRAY},
    {"text": 'キャリアの "土台" をつくること', "size": 40, "color": ORANGE, "bold": True},
], CX, Inches(1.3), CW, Inches(5.5))

# SLIDE 67
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "今日一番伝えたいこと", "size": 22, "color": MID_GRAY},
    "",
    {"text": "条件を見て転職する", "size": 36, "color": NAVY, "bold": True},
    {"text": "今が嫌だから転職する", "size": 36, "color": NAVY, "bold": True},
    "",
    {"text": "これを今日でやめてください", "size": 38, "color": RED_ACCENT, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 68
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "「じゃあどうすればいいの？」", "size": 36, "color": WHITE, "bold": True},
    "",
    {"text": "その話をこの後詳しくします", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "ですが、その前に", "size": 26, "color": LIGHT_GRAY},
    {"text": "もう一つ知っておくべきことがあります", "size": 30, "color": ORANGE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# SLIDE 69 — break intro
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
tx(sl, '皆さんが当たり前に使っている\n"あのサービス"の裏側です', CX, Inches(2.5), CW, Inches(2.5),
   font_size=36, bold=True, color=WHITE)

# =============================================================
# BREAK (Slide 70)
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "ここで少し休憩を挟みます", "size": 34, "color": NAVY, "bold": True},
    "",
    {"text": "・お茶を飲んでいただいたり", "size": 24, "color": MID_GRAY},
    {"text": "・少し立ったり座ったりして", "size": 24, "color": MID_GRAY},
    {"text": "・脳に血液を回してください", "size": 24, "color": MID_GRAY},
    "",
    {"text": "2〜3分後に再開します", "size": 28, "color": ORANGE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# =============================================================
# PART 4: AGENT TRUTH (Slides 71-86)
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY_DEEP)
top_accent_line(sl, ORANGE)
rect(sl, Inches(4.5), Inches(1.2), Inches(4.333), Inches(0.7), ORANGE, corner=0.5)
tx(sl, "PART 3", Inches(4.5), Inches(1.2), Inches(4.333), Inches(0.7),
   font_size=22, color=WHITE, bold=True)
multi_tx(sl, [
    {"text": "エージェントの", "size": 40, "color": WHITE, "bold": True},
    {"text": '"裏側"', "size": 48, "color": ORANGE, "bold": True},
], CX, Inches(2.5), CW, Inches(3.5))

# Slides 72-86: Agent section (compact)
for slide_data in [
    {"bg_c": NAVY, "accent": ORANGE, "lines": [
        {"text": "「転職しよう」と思ったとき", "size": 38, "color": WHITE, "bold": True},
        {"text": "皆さんは何をしますか？", "size": 38, "color": WHITE, "bold": True},
    ]},
]:
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg(sl, slide_data["bg_c"])
    top_accent_line(sl, slide_data["accent"])
    multi_tx(sl, slide_data["lines"], CX, Inches(2.5), CW, Inches(3))

# SLIDE 73
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "転職サイトに登録", "size": 36, "color": MID_GRAY},
    {"text": "エージェントに相談", "size": 36, "color": MID_GRAY},
    "",
    {"text": "↑ ほとんどの方がこれだと思います", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "でもちょっと待ってください", "size": 38, "color": NAVY, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 74
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "転職サイト・エージェントの仕組み", Inches(3.667), Inches(0.6), Inches(6), NAVY)
multi_tx(sl, [
    {"text": "皆さんが転職すると", "size": 28, "color": NAVY},
    {"text": "転職先の企業・病院から", "size": 28, "color": NAVY},
    {"text": "エージェントに手数料が支払われる", "size": 32, "color": NAVY, "bold": True},
], CX, Inches(2.5), CW, Inches(3.5))

# SLIDE 75
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "その手数料、いくらかご存知ですか？", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "1人あたり", "size": 30, "color": WHITE},
    {"text": "100〜200万円", "size": 56, "color": ORANGE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# SLIDE 76
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "つまり…", "size": 24, "color": LIGHT_GRAY},
    "",
    {"text": "あなたが転職すればするほど", "size": 30, "color": LIGHT_GRAY},
    {"text": "エージェントは儲かる", "size": 36, "color": WHITE, "bold": True},
    "",
    {"text": "あなたがまた転職に失敗しても", "size": 30, "color": LIGHT_GRAY},
    {"text": "また手数料が入る", "size": 36, "color": ORANGE, "bold": True},
], CX, Inches(1.3), CW, Inches(5.5))

# SLIDE 77
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "皆さんが失敗してくれることで", "size": 30, "color": NAVY, "bold": True},
    {"text": "得をする人々がいる", "size": 34, "color": RED_ACCENT, "bold": True},
    "",
    {"text": "それが転職市場の現実です", "size": 26, "color": MID_GRAY},
    "",
    {"text": "※ エージェントが悪いと言っているわけではありません", "size": 20, "color": LIGHT_GRAY},
], CX, Inches(1.8), CW, Inches(4.5))

# SLIDE 78
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "さらに問題なのは…", "size": 22, "color": MID_GRAY},
    "",
    {"text": "エージェントは", "size": 30, "color": NAVY},
    {"text": "あなたの人生を最優先にはしてくれない", "size": 34, "color": RED_ACCENT, "bold": True},
    {"text": "ことが多い", "size": 30, "color": NAVY},
    "",
    {"text": "ただ希望を聞いて求人をマッチングするだけの", "size": 22, "color": MID_GRAY},
    {"text": "エージェントがほとんど", "size": 22, "color": MID_GRAY},
], CX, Inches(1.3), CW, Inches(5.5))

# SLIDE 79
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "特に医療職の場合…", Inches(4.667), Inches(0.6), Inches(4), RED_ACCENT)
card(sl, Inches(2), Inches(1.6), Inches(9.333), Inches(4.5), RED_ACCENT)
multi_tx(sl, [
    {"text": "✕  医療業界のことしか知らない担当者が多い", "size": 28, "color": RED_ACCENT},
    "",
    {"text": "✕  一般企業への転職ノウハウがない", "size": 28, "color": RED_ACCENT},
    "",
    {"text": '✕  「またクリニック紹介しときますね」で終わる', "size": 28, "color": RED_ACCENT},
], Inches(3), Inches(2.2), Inches(7.5), Inches(3.5), alignment=PP_ALIGN.LEFT)

# SLIDE 80
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "一般企業に応募する場合", "size": 24, "color": LIGHT_GRAY},
    "",
    {"text": "エージェント経由 → 採用コスト150万", "size": 30, "color": RED_ACCENT, "bold": True},
    {"text": "直接応募 → 採用コスト 0円", "size": 30, "color": ORANGE, "bold": True},
    "",
    {"text": "企業はどちらを採用したいですか？", "size": 36, "color": WHITE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# SLIDE 81
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "じゃあエージェントは使わない方がいい？", "size": 30, "color": NAVY, "bold": True},
    "",
    {"text": "いいえ、そうではありません", "size": 34, "color": ORANGE, "bold": True},
], CX, Inches(2.5), CW, Inches(3))

# SLIDE 82
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "エージェントを使うべき場面もある", Inches(2.667), Inches(0.4), Inches(8), SOFT_BLUE)
multi_tx(sl, [
    {"text": "・大企業や外資系はエージェント経由限定のことも", "size": 24, "color": NAVY},
    {"text": "・非公開求人を持っている", "size": 24, "color": NAVY},
    {"text": "・選考のサポートを受けられる", "size": 24, "color": NAVY},
    "",
    {"text": "ただし、使い方が重要", "size": 34, "color": ORANGE, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 83
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": 'エージェントは "道具" です', "size": 36, "color": WHITE, "bold": True},
    "",
    {"text": "自分のキャリアの土台を作った上で", "size": 28, "color": LIGHT_GRAY},
    {"text": '"使いこなす側" になる必要がある', "size": 34, "color": ORANGE, "bold": True},
    "",
    {"text": "使われる側になってはいけない", "size": 28, "color": RED_ACCENT},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 84
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "直接応募する力と", "size": 32, "color": NAVY, "bold": True},
    {"text": "エージェントを見極める力", "size": 32, "color": NAVY, "bold": True},
    "",
    {"text": "この2つを身につけることが重要", "size": 30, "color": ORANGE, "bold": True},
    "",
    {"text": "エージェントに紹介されたものだけが", "size": 24, "color": MID_GRAY},
    {"text": "皆さんの選択肢ではありません", "size": 24, "color": MID_GRAY},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 85
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "でも、一番の問題は…", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "土台ができていないのに", "size": 36, "color": WHITE, "bold": True},
    {"text": "転職活動を始めてしまうこと", "size": 36, "color": ORANGE, "bold": True},
    "",
    {"text": "→ また失敗 → また転職 → …", "size": 24, "color": LIGHT_GRAY},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 86
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "だからこそ、まずは", "size": 28, "color": MID_GRAY},
    "",
    {"text": "「キャリアの土台づくり」", "size": 46, "color": NAVY, "bold": True},
    "",
    {"text": "から始めませんか？", "size": 34, "color": NAVY, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# =============================================================
# PART 5: HOW TO (Slides 87-122)
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY_DEEP)
top_accent_line(sl, ORANGE)
rect(sl, Inches(4.5), Inches(1.2), Inches(4.333), Inches(0.7), ORANGE, corner=0.5)
tx(sl, "PART 4", Inches(4.5), Inches(1.2), Inches(4.333), Inches(0.7),
   font_size=22, color=WHITE, bold=True)
multi_tx(sl, [
    {"text": "失敗しないキャリアの", "size": 40, "color": WHITE, "bold": True},
    {"text": "作り方", "size": 48, "color": ORANGE, "bold": True},
], CX, Inches(2.5), CW, Inches(3.5))

# SLIDE 88
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "ここからが今日の本題中の本題です", "size": 30, "color": LIGHT_GRAY},
    "",
    {"text": "集中して聞いてください", "size": 38, "color": ORANGE, "bold": True},
], CX, Inches(2.5), CW, Inches(3))

# SLIDE 89
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "多くの人がやっていること", "size": 22, "color": MID_GRAY},
    "",
    {"text": "求人を探す → 応募 → 面接 → 内定", "size": 30, "color": NAVY, "bold": True},
    "",
    {"text": "このステップに飛びつく", "size": 26, "color": MID_GRAY},
    "",
    {"text": "でも、その前にやるべきことがある", "size": 34, "color": RED_ACCENT, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 90
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "キャリアの全体設計図", Inches(3.667), Inches(0.3), Inches(6), NAVY)
steps_90 = [
    ("STEP 0", "自己分析・キャリアデザイン ← ここが抜けている", RED_ACCENT),
    ("STEP 1", "求人探し", NAVY),
    ("STEP 2", "書類作成", NAVY),
    ("STEP 3", "応募・面接", NAVY),
    ("STEP 4", "内定・入社", NAVY),
]
for i, (step, desc, clr) in enumerate(steps_90):
    y = Inches(1.2) + Emu(int(Inches(1.1).emu * i))
    c_border = ORANGE if i == 0 else NAVY
    card(sl, Inches(2), y, Inches(9.333), Inches(0.9), c_border)
    tx(sl, step, Inches(2.3), y, Inches(1.5), Inches(0.9),
       font_size=18, color=ORANGE if i == 0 else MID_GRAY, bold=True, alignment=PP_ALIGN.LEFT)
    tx(sl, desc, Inches(4), y, Inches(7), Inches(0.9),
       font_size=22, color=clr, bold=(i == 0), alignment=PP_ALIGN.LEFT)

# SLIDE 91
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "逃避型転職をする人の思考", "size": 22, "color": LIGHT_GRAY},
    {"text": "嫌なことがある → 条件で探す → 応募", "size": 28, "color": RED_ACCENT},
    "",
    {"text": "失敗しない人の思考", "size": 22, "color": LIGHT_GRAY},
    {"text": "自分を知る → 目標を決める → 逆算して行動", "size": 28, "color": ORANGE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# SLIDE 92
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
tx(sl, "STEP 0 の中身をもう少し詳しく説明します", CX, Inches(3.0), CW, Inches(1.2),
   font_size=34, bold=True, color=NAVY)

# SLIDE 93 — Self-analysis
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "① 自己分析", Inches(4.667), Inches(0.4), Inches(4), ORANGE)
items_93 = [
    '自分の「得意なこと」を分析する',
    "どういう時にやりがいを感じるのか",
    "自分の資質（生まれ持った性質）を知る",
    "強み・弱みを言語化する",
]
for i, item in enumerate(items_93):
    y = Inches(1.3) + Emu(int(Inches(1.3).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(1.0), NAVY)
    tx(sl, f"・{item}", Inches(2.5), y, Inches(8.5), Inches(1.0),
       font_size=24, color=NAVY, alignment=PP_ALIGN.LEFT)

# SLIDE 94
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "ここで重要なのは", "size": 24, "color": LIGHT_GRAY},
    "",
    {"text": '仕事は「興味」で選ぶのではなく', "size": 30, "color": WHITE},
    {"text": '「得意かどうか」で選ぶ', "size": 38, "color": ORANGE, "bold": True},
    "",
    {"text": "興味がある → 向いてなくて挫折", "size": 24, "color": RED_ACCENT},
    {"text": "得意だからやる → 成果が出てやりがいになる", "size": 24, "color": ORANGE_LIGHT},
], CX, Inches(1.3), CW, Inches(5.5))

# SLIDE 95
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "② キャリアデザイン（目標設定）", Inches(3.167), Inches(0.4), Inches(7), ORANGE)
items_95 = [
    "将来どうなりたいのか",
    "ライフステージの変化（結婚・出産・育児…）",
    "目標年収",
    "仕事を通じて誰とどんな役に立ちたいか",
]
for i, item in enumerate(items_95):
    y = Inches(1.3) + Emu(int(Inches(1.3).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(1.0), NAVY)
    tx(sl, f"・{item}", Inches(2.5), y, Inches(8.5), Inches(1.0),
       font_size=24, color=NAVY, alignment=PP_ALIGN.LEFT)

# SLIDE 96
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "目標が決まると", "size": 26, "color": LIGHT_GRAY},
    {"text": '今回の転職の "意味" が決まる', "size": 36, "color": WHITE, "bold": True},
    "",
    {"text": "5年後ここを目指したいから", "size": 28, "color": LIGHT_GRAY},
    {"text": "今回はこういう転職をするんだ", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "未来と今の行動が一致する", "size": 36, "color": ORANGE, "bold": True},
], CX, Inches(1.3), CW, Inches(5.5))

# SLIDE 97
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "この自己分析とキャリアデザイン", "size": 30, "color": NAVY, "bold": True},
    "",
    {"text": "誰も教えてくれない", "size": 28, "color": RED_ACCENT},
    {"text": "学校でも教わらない", "size": 28, "color": RED_ACCENT},
    {"text": "ネットで調べてもほとんど出てこない", "size": 28, "color": RED_ACCENT},
    "",
    {"text": "でも、これが全てのベースになる", "size": 32, "color": NAVY, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 98
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
tx(sl, "ここからは\n実際の転職活動の流れをお話しします", CX, Inches(2.5), CW, Inches(2.5),
   font_size=36, bold=True, color=WHITE)

# SLIDE 99
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "企業転職の基本フロー", Inches(3.667), Inches(0.3), Inches(6), NAVY)
flow = ["求人を探す", "↓", "書類を作成する（履歴書＋職務経歴書）", "↓",
        "エントリー・応募", "↓", "面接（2〜3回）", "↓", "（オファー面談）→ 内定・入社"]
multi_tx(sl, [{"text": t, "size": 22 if t == "↓" else 26, "color": MID_GRAY if t == "↓" else NAVY, "bold": t != "↓"} for t in flow],
         CX, Inches(1.0), CW, Inches(6))

# SLIDE 100
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "医療機関との違い ① 書類", Inches(3.167), Inches(0.4), Inches(7), NAVY)
multi_tx(sl, [
    {"text": "医療機関：履歴書だけでOK（手書きも可）", "size": 24, "color": MID_GRAY},
    {"text": "一般企業：履歴書 ＋ 職務経歴書が必須", "size": 28, "color": NAVY, "bold": True},
    "",
    {"text": "「何をしてきたか」だけでなく", "size": 24, "color": MID_GRAY},
    {"text": "「何ができるのか」を伝える書類が必要", "size": 28, "color": ORANGE, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 101
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "書類のポイント", Inches(4.667), Inches(0.4), Inches(4), ORANGE)
multi_tx(sl, [
    {"text": '✕ 「採血をしてきました」だけ', "size": 26, "color": RED_ACCENT},
    "",
    {"text": '○ 「採血を1時間→30分に効率化。', "size": 26, "color": NAVY, "bold": True},
    {"text": '   業務効率化のスキルを身につけた」', "size": 26, "color": NAVY, "bold": True},
    "",
    {"text": "事実 ＋ そこから何を学んだかを書く", "size": 28, "color": ORANGE, "bold": True},
], CX, Inches(1.3), CW, Inches(5.5))

# SLIDE 102
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "医療機関との違い ② 面接", Inches(3.167), Inches(0.4), Inches(7), NAVY)
multi_tx(sl, [
    {"text": "医療機関：1回、ほぼ落ちない", "size": 24, "color": MID_GRAY},
    {"text": "一般企業：2〜3回、戦略的に設計", "size": 28, "color": NAVY, "bold": True},
    "",
    {"text": "1次：採用担当", "size": 22, "color": MID_GRAY},
    {"text": "2次：現場の責任者・管理職", "size": 22, "color": MID_GRAY},
    {"text": "最終：役員クラス", "size": 22, "color": MID_GRAY},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 103
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "面接で必ず聞かれること", "size": 24, "color": LIGHT_GRAY},
    "",
    {"text": "「なんで医療職から企業なの？」", "size": 40, "color": ORANGE, "bold": True},
    "",
    {"text": "ここに明確に答えられないと落ちます", "size": 30, "color": WHITE, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 104
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "医療機関との違い ③ 期間", Inches(3.167), Inches(0.4), Inches(7), NAVY)
multi_tx(sl, [
    {"text": "医療機関：3週間〜1ヶ月", "size": 24, "color": MID_GRAY},
    {"text": "一般企業：2〜3ヶ月", "size": 28, "color": NAVY, "bold": True},
    "",
    {"text": "来年4月入社なら", "size": 24, "color": MID_GRAY},
    {"text": "12月〜1月から応募がベスト", "size": 28, "color": ORANGE, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# SLIDE 105
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "しかも一般企業の転職は", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "10社応募して、1〜2社受かれば上出来", "size": 36, "color": WHITE, "bold": True},
    "",
    {"text": "対策なしだと", "size": 24, "color": LIGHT_GRAY},
    {"text": "60社応募しても書類すら通らない", "size": 32, "color": ORANGE, "bold": True},
    "",
    {"text": "医療と一般企業の転職は全く別のゲームです", "size": 28, "color": WHITE, "bold": True},
], CX, Inches(1.0), CW, Inches(5.5))

# SLIDE 106
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "求人の探し方", Inches(4.667), Inches(0.4), Inches(4), SOFT_BLUE)
methods = [
    "スカウトサービス",
    "採用SNS（LinkedIn等）",
    "商品名・サービス名検索",
    "企業の採用ページに直接応募",
    "業界イベント・カンファレンス",
]
for i, item in enumerate(methods):
    y = Inches(1.2) + Emu(int(Inches(1.1).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(0.85), NAVY)
    tx(sl, f"・{item}", Inches(2.5), y, Inches(8.5), Inches(0.85),
       font_size=22, color=NAVY, alignment=PP_ALIGN.LEFT)
tx(sl, "転職サイトだけが入口じゃない", CX, Inches(6.8), CW, Inches(0.5),
   font_size=22, color=ORANGE, bold=True)

# SLIDE 107-108
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
tx(sl, "ここまで聞いて\n「やること多すぎない…？」\nと思った方", CX, Inches(2.0), CW, Inches(4),
   font_size=36, bold=True, color=WHITE)

sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "安心してください", "size": 30, "color": ORANGE, "bold": True},
    "",
    {"text": "全部1人でやる必要はありません", "size": 36, "color": WHITE, "bold": True},
    "",
    {"text": "でもその前に", "size": 26, "color": LIGHT_GRAY},
    {"text": "もう一つ大事なことをお伝えします", "size": 30, "color": WHITE},
], CX, Inches(1.8), CW, Inches(4.5))

# SLIDE 109 — Insurance card
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "医療の国家資格は", "size": 30, "color": LIGHT_GRAY},
    {"text": '"最強の保険" です', "size": 48, "color": ORANGE, "bold": True},
], CX, Inches(2.5), CW, Inches(3))

# SLIDE 110
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "どこに行っても", "size": 28, "color": WHITE},
    {"text": "年収300〜400万は絶対に稼げる", "size": 36, "color": WHITE, "bold": True},
    "",
    {"text": "このカードを持っている人は", "size": 24, "color": LIGHT_GRAY},
    {"text": "世の中にほとんどいません", "size": 24, "color": LIGHT_GRAY},
], CX, Inches(2.0), CW, Inches(4))

# SLIDE 111
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "つまり", Inches(5.667), Inches(0.5), Inches(2), ORANGE)
items_111 = [
    "一般企業に挑戦 → 合わなかったら戻れる",
    "ビジネススキル + 医療資格 → 事務長ルートも開ける",
    "年齢が若い今 → 最も選択肢が広い",
]
for i, item in enumerate(items_111):
    y = Inches(1.4) + Emu(int(Inches(1.1).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(0.85), NAVY)
    tx(sl, item, Inches(2.5), y, Inches(8.5), Inches(0.85),
       font_size=24, color=NAVY, bold=True, alignment=PP_ALIGN.LEFT)
multi_tx(sl, [
    {"text": '"今しかできないこと" を、今やる', "size": 38, "color": ORANGE, "bold": True},
    {"text": "それが最善の戦略です", "size": 30, "color": NAVY, "bold": True},
], CX, Inches(5.0), CW, Inches(2))

# SLIDE 112
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "事務長ルートとは？", Inches(4.667), Inches(0.5), Inches(4), NAVY)
multi_tx(sl, [
    {"text": "医療資格 ＋ ビジネススキル ＝ 事務長", "size": 32, "color": NAVY, "bold": True},
    "",
    {"text": "クリニックの経営を支えるポジション", "size": 24, "color": MID_GRAY},
    {"text": "採用・広告・経営戦略を担当", "size": 24, "color": MID_GRAY},
], CX, Inches(1.5), CW, Inches(4))
rect(sl, Inches(3), Inches(4.5), Inches(7.333), Inches(1.2), ORANGE, corner=0.05)
tx(sl, "年収600〜700万円も可能", Inches(3), Inches(4.6), Inches(7.333), Inches(1),
   font_size=40, color=WHITE, bold=True)
tx(sl, "ドクターと対等に話せる存在になる", CX, Inches(6.0), CW, Inches(0.8),
   font_size=26, color=ORANGE, bold=True)

# SLIDE 113
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
badge(sl, 'キャリアの「順番」が大事', Inches(3.667), Inches(0.4), Inches(6), ORANGE)
multi_tx(sl, [
    {"text": "20代 → 一般企業でビジネススキルを身につける", "size": 28, "color": WHITE, "bold": True},
    "",
    {"text": "30代 → 選択肢が広がる", "size": 28, "color": ORANGE, "bold": True},
    {"text": "  ・企業でそのままキャリアアップ", "size": 22, "color": LIGHT_GRAY},
    {"text": "  ・事務長として医療に復帰", "size": 22, "color": LIGHT_GRAY},
    {"text": "  ・訪問リハステーション開業", "size": 22, "color": LIGHT_GRAY},
    {"text": "  ・副業×本業のハイブリッド", "size": 22, "color": LIGHT_GRAY},
], CX, Inches(1.3), CW, Inches(5.5))

# SLIDE 114 — Case study intro
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY_DEEP)
top_accent_line(sl, ORANGE)
accent_bar_h(sl, Inches(2.8), Inches(2), ORANGE)
tx(sl, "ここで実際の事例をご紹介します", CX, Inches(3.2), CW, Inches(1),
   font_size=38, bold=True, color=WHITE)

# SLIDE 115 — Case study
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "事例：30歳・元クリニック看護師", Inches(2.667), Inches(0.3), Inches(8), NAVY)
card(sl, Inches(1), Inches(1.1), Inches(5.5), Inches(5.8), SOFT_BLUE)
multi_tx(sl, [
    {"text": "Before", "size": 18, "color": ORANGE, "bold": True},
    {"text": "・病院→美容→内科で3社目", "size": 18, "color": NAVY},
    {"text": "・30歳、次で4社目（ギリギリ）", "size": 18, "color": NAVY},
    {"text": "・結婚後、夫と休みを合わせたい", "size": 18, "color": NAVY},
    "",
    {"text": "自己分析の結果", "size": 18, "color": ORANGE, "bold": True},
    {"text": "・資質：コツコツ型、裏方向き", "size": 18, "color": NAVY},
    {"text": "・やりがい：現場の課題改善", "size": 18, "color": NAVY},
    {"text": "・目標：家庭との両立", "size": 18, "color": NAVY},
], Inches(1.3), Inches(1.5), Inches(4.8), Inches(5.2), alignment=PP_ALIGN.LEFT)

card(sl, Inches(6.8), Inches(1.1), Inches(5.5), Inches(5.8), ORANGE)
multi_tx(sl, [
    {"text": "After", "size": 18, "color": ORANGE, "bold": True},
    "",
    {"text": "大手企業に転職成功", "size": 24, "color": NAVY, "bold": True},
    "",
    {"text": "・研修制度充実", "size": 18, "color": NAVY},
    {"text": "・土日休み", "size": 18, "color": NAVY},
    {"text": "・年収アップ", "size": 18, "color": NAVY},
    "",
    {"text": "条件ではなく", "size": 18, "color": MID_GRAY},
    {"text": "強みと未来から逆算した結果", "size": 20, "color": ORANGE, "bold": True},
], Inches(7.1), Inches(1.5), Inches(4.8), Inches(5.2), alignment=PP_ALIGN.LEFT)

# SLIDE 116-122: Closing of Part 5
for sdata in [
    (NAVY, ORANGE, [
        {"text": "でも、この土台づくりを", "size": 30, "color": LIGHT_GRAY},
        {"text": "自分1人でやるのは", "size": 38, "color": WHITE, "bold": True},
        {"text": "本当にオススメしません", "size": 38, "color": RED_ACCENT, "bold": True},
    ]),
    (WHITE, NAVY, [
        {"text": "なぜかわかりますか？", "size": 44, "color": NAVY, "bold": True},
    ]),
]:
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg(sl, sdata[0])
    top_accent_line(sl, sdata[1])
    multi_tx(sl, sdata[2], CX, Inches(2.0), CW, Inches(4))

# Frustration slide
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "挫折する人がとても多いからです", Inches(3.167), Inches(0.5), Inches(7), RED_ACCENT)
frustrations = [
    "何から手をつけていいかわからず挫折",
    "弱みばかり目について自信をなくし挫折",
    "周りに相談相手がいなくて孤独で挫折",
    "仕事をしながらだと時間がなくて挫折",
]
for i, item in enumerate(frustrations):
    y = Inches(1.5) + Emu(int(Inches(1.2).emu * i))
    card(sl, Inches(2.5), y, Inches(8.333), Inches(0.9), RED_ACCENT)
    tx(sl, f"・{item}", Inches(3), y, Inches(7.5), Inches(0.9),
       font_size=24, color=NAVY, alignment=PP_ALIGN.LEFT)

# Wrong advisor slide
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
tx(sl, "しかも、相談相手を間違えると逆効果", CX, Inches(0.5), CW, Inches(0.8),
   font_size=24, color=MID_GRAY)
pairs = [
    ('同僚', '「辞めない方がいいよ」'),
    ('先輩', '「3年は頑張れ」'),
    ('家族', '「せっかく資格取ったのに」'),
    ('エージェント', '「この病院どうですか？」'),
]
for i, (who, what) in enumerate(pairs):
    y = Inches(1.5) + Emu(int(Inches(1.3).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(1.0), RED_ACCENT)
    tx(sl, f"✕  {who} →  {what}", Inches(2.5), y, Inches(8.5), Inches(1.0),
       font_size=26, color=RED_ACCENT, bold=True, alignment=PP_ALIGN.LEFT)

# Trainer analogy
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "パーソナルトレーナーなしで", "size": 28, "color": MID_GRAY},
    {"text": "ダイエットするのと同じ", "size": 34, "color": NAVY, "bold": True},
    "",
    {"text": "しかもキャリアは年収に直結する", "size": 26, "color": MID_GRAY},
    {"text": "筋トレ以上にプロに頼るべき", "size": 30, "color": ORANGE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# Best path
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
accent_bar_h(sl, Inches(2.0), Inches(2), ORANGE)
multi_tx(sl, [
    {"text": "失敗しないキャリアを手に入れるには", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "医療職の現場もビジネスの世界も", "size": 34, "color": WHITE, "bold": True},
    {"text": "両方知っているプロと一緒に", "size": 34, "color": ORANGE, "bold": True},
    "",
    {"text": "あなただけのキャリアを", "size": 28, "color": LIGHT_GRAY},
    {"text": "設計していくことが", "size": 28, "color": LIGHT_GRAY},
    {"text": "一番の近道です", "size": 36, "color": WHITE, "bold": True},
], CX, Inches(2.3), CW, Inches(4.5))

# =============================================================
# PART 6: SERVICE INTRO (Slides 123-134)
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY_DEEP)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "ここからは私たちが運営する", "size": 26, "color": LIGHT_GRAY},
    {"text": "「メディキャリ」について", "size": 42, "color": ORANGE, "bold": True},
    {"text": "お話しさせてください", "size": 26, "color": LIGHT_GRAY},
], CX, Inches(2.3), CW, Inches(3.5))

# MediCareer what
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
rect(sl, Inches(0), Inches(0.08), FULL_W, Inches(1.0), NAVY)
tx(sl, "メディキャリとは", Inches(0), Inches(0.15), FULL_W, Inches(0.8),
   font_size=28, color=WHITE, bold=True)
multi_tx(sl, [
    {"text": "医療職専門のキャリアコーチングサービス", "size": 34, "color": NAVY, "bold": True},
    "",
    {"text": "お客様の人生だけを考えた", "size": 26, "color": MID_GRAY},
    {"text": "「失敗しないキャリア設計」と", "size": 26, "color": MID_GRAY},
    {"text": "「一般企業への転職サポート」を", "size": 26, "color": MID_GRAY},
    {"text": "マンツーマンで提供する", "size": 26, "color": MID_GRAY},
    {"text": "実践型トレーニングです", "size": 30, "color": ORANGE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# Diff from agent
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "エージェント → あなたの転職で利益を得る", "size": 26, "color": RED_ACCENT},
    {"text": "メディキャリ → あなたの成功で一緒に喜ぶ", "size": 26, "color": ORANGE, "bold": True},
    "",
    {"text": "転職を確約するサービスではなく", "size": 22, "color": MID_GRAY},
    {"text": 'あなたの人生を根本から変える "トレーニング" です', "size": 28, "color": NAVY, "bold": True},
], CX, Inches(2.0), CW, Inches(4))

# 3 features
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "メディキャリの3つの特徴", Inches(3.667), Inches(0.4), Inches(6), NAVY)
features = [
    ('①', 'コーチは全員「医療職→一般企業」経験者'),
    ('②', '8,500本以上の動画教材でピンポイント学習'),
    ('③', 'あなた専用のキャリアプランをプロが徹底設計'),
]
for i, (num, feat) in enumerate(features):
    y = Inches(1.3) + Emu(int(Inches(1.7).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(1.4), ORANGE)
    tx(sl, num, Inches(2.3), y + Inches(0.15), Inches(0.8), Inches(1),
       font_size=32, color=ORANGE, bold=True, alignment=PP_ALIGN.CENTER)
    tx(sl, feat, Inches(3.2), y + Inches(0.15), Inches(7.8), Inches(1),
       font_size=26, color=NAVY, bold=True, alignment=PP_ALIGN.LEFT)

# Steps
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
badge(sl, "コーチングの流れ", Inches(4.667), Inches(0.4), Inches(4), ORANGE)
steps_svc = [
    ("STEP 1", "キャリア設計", "自己分析・価値観 / 業界・職種研究 / 5年先のプラン"),
    ("STEP 2", "ビジネス基礎力", "マナー・PC・話し方 / 面接・書類対策 / 8,500本動画"),
    ("STEP 3", "転職サポート", "書類添削・面接練習 / 企業紹介・選考同行"),
]
for i, (step, title, desc) in enumerate(steps_svc):
    y = Inches(1.3) + Emu(int(Inches(1.8).emu * i))
    rect(sl, Inches(2), y, Inches(9.333), Inches(1.5), SOFT_BLUE, corner=0.03)
    accent_bar_left(sl, Inches(2), y, Inches(1.5), ORANGE, Inches(0.07))
    tx(sl, step, Inches(2.3), y + Inches(0.05), Inches(2), Inches(0.5),
       font_size=16, color=ORANGE, bold=True, alignment=PP_ALIGN.LEFT)
    tx(sl, title, Inches(2.3), y + Inches(0.35), Inches(3), Inches(0.6),
       font_size=26, color=WHITE, bold=True, alignment=PP_ALIGN.LEFT)
    tx(sl, desc, Inches(2.3), y + Inches(0.9), Inches(8.5), Inches(0.5),
       font_size=16, color=LIGHT_GRAY, alignment=PP_ALIGN.LEFT)

# Results
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "選考対策の実績", "size": 22, "color": MID_GRAY},
    "",
    {"text": "書類通過率 95%", "size": 48, "color": ORANGE, "bold": True},
    "",
    {"text": "リクルート・楽天など", "size": 24, "color": MID_GRAY},
    {"text": "医療系以外の大手企業への実績も", "size": 26, "color": NAVY, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# Testimonials
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
accent_bar_h(sl, Inches(2.8), Inches(2), ORANGE)
tx(sl, "実際にご利用いただいた方の声", CX, Inches(3.2), CW, Inches(1),
   font_size=38, bold=True, color=WHITE)

sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
card(sl, Inches(1.5), Inches(1.0), Inches(10.333), Inches(5.5), NAVY)
multi_tx(sl, [
    {"text": '「自己分析で "なんで？なんで？" と', "size": 28, "color": NAVY},
    {"text": "  深掘りされたおかげで、", "size": 28, "color": NAVY},
    {"text": "  本当に自分がどう思っているのか", "size": 28, "color": NAVY},
    {"text": "  心の底まで突き止められました。", "size": 28, "color": NAVY},
    "",
    {"text": "  面接のとき、その引き出しを", "size": 28, "color": NAVY},
    {"text": "  色々なところから出せたので", "size": 28, "color": NAVY},
    {"text": "  すごく良かったです」", "size": 28, "color": ORANGE, "bold": True},
], Inches(2.5), Inches(1.5), Inches(8.5), Inches(4.5), alignment=PP_ALIGN.LEFT)

sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
card(sl, Inches(1.5), Inches(1.5), Inches(10.333), Inches(4.5), NAVY)
multi_tx(sl, [
    {"text": "「受講後、本当に自信がついて", "size": 32, "color": NAVY},
    {"text": "  笑顔が増えました。", "size": 32, "color": NAVY},
    "",
    {"text": '  友人からも "すごく明るくなったね" と', "size": 32, "color": NAVY},
    {"text": "  言ってもらえるようになりました」", "size": 32, "color": ORANGE, "bold": True},
], Inches(2.5), Inches(2.0), Inches(8.5), Inches(3.5), alignment=PP_ALIGN.LEFT)

sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "「もし出会わなければ", "size": 36, "color": WHITE},
    {"text": "  前の仕事を辞められていなかったと思う」", "size": 36, "color": WHITE},
    "",
    {"text": "——全員がそう答えてくださいました", "size": 28, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))

# Can't support individually
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "ただ、申し訳ございません", "size": 30, "color": MID_GRAY},
    "",
    {"text": "このセミナーでは", "size": 34, "color": NAVY, "bold": True},
    {"text": "ひとりひとりのお悩みに合わせた", "size": 34, "color": NAVY, "bold": True},
    {"text": "サポートができません", "size": 36, "color": RED_ACCENT, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# =============================================================
# WORK 2 + Q&A + CLOSING CTA
# =============================================================
# Work 2
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "ここでワークの時間です", "size": 34, "color": WHITE, "bold": True},
    "",
    {"text": "LINEに届いている", "size": 28, "color": LIGHT_GRAY},
    {"text": "「学びの記録」を開いてください", "size": 34, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))

sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "学びの記録に記入してください", Inches(3.167), Inches(0.3), Inches(7), NAVY)
work_items = [
    "① 今日のセミナーで学んだこと・気づき",
    "② 明日からまず何を始めるか",
    "③ 質問があれば記入",
    "④ 無料面談の希望日程（任意）",
]
for i, item in enumerate(work_items):
    y = Inches(1.2) + Emu(int(Inches(1.3).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(1.0), ORANGE)
    tx(sl, item, Inches(2.5), y, Inches(8.5), Inches(1.0),
       font_size=24, color=NAVY, bold=True, alignment=PP_ALIGN.LEFT)
tx(sl, "記入者にセミナー資料＋質問集＋100人図鑑をお届けします", CX, Inches(6.5), CW, Inches(0.6),
   font_size=20, color=ORANGE, bold=True)

# Q&A title
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
accent_bar_h(sl, Inches(2.8), Inches(2), ORANGE)
tx(sl, "質疑応答", CX, Inches(3.2), CW, Inches(1),
   font_size=44, bold=True, color=WHITE)

# CTA slides
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "今日の話を聞いただけでは", "size": 28, "color": MID_GRAY},
    {"text": "正直、まだ動けない方がほとんどだと思います", "size": 28, "color": MID_GRAY},
    "",
    {"text": "・何から手をつければいいかわからない", "size": 24, "color": MID_GRAY},
    {"text": "・自己分析のやり方がわからない", "size": 24, "color": MID_GRAY},
    {"text": "・自分の場合はどうなのか聞きたい", "size": 24, "color": MID_GRAY},
], CX, Inches(1.5), CW, Inches(5))

# Main CTA
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
rect(sl, Inches(0), Emu(0), FULL_W, Inches(0.08), ORANGE)
rect(sl, Inches(1), Inches(0.5), Inches(11.333), Inches(6.5), NAVY, corner=0.03)
multi_tx(sl, [
    {"text": "今回ご参加いただいた方限定で", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": '"あなたに合ったキャリア" を見つけるための', "size": 28, "color": WHITE, "bold": True},
    {"text": "マンツーマン・キャリア面談を", "size": 40, "color": ORANGE, "bold": True},
    {"text": "無料でご提供しています", "size": 40, "color": ORANGE, "bold": True},
    "",
    {"text": "元医療資格者がお悩みに1対1でお応えします", "size": 20, "color": LIGHT_GRAY},
], Inches(2), Inches(1.0), Inches(9.333), Inches(4))
rect(sl, Inches(3), Inches(5.5), Inches(7.333), Inches(1.0), ORANGE, corner=0.5)
tx(sl, "お手元の公式LINEからお申し込みください ▶", Inches(3), Inches(5.5), Inches(7.333), Inches(1.0),
   font_size=26, color=WHITE, bold=True)

# What you get
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "無料面談でできること", Inches(3.667), Inches(0.4), Inches(6), ORANGE)
consult_items = [
    "今のあなたの状態に合わせたアドバイス",
    "転職すべきかどうかの見極め",
    "あなたの強みの初期分析",
    "次にやるべきことの明確化",
]
for i, item in enumerate(consult_items):
    y = Inches(1.3) + Emu(int(Inches(1.3).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(1.0), NAVY)
    tx(sl, f"✔  {item}", Inches(2.5), y, Inches(8.5), Inches(1.0),
       font_size=24, color=NAVY, bold=True, alignment=PP_ALIGN.LEFT)

# Urgency
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "応募者が一定数に達した場合", "size": 30, "color": LIGHT_GRAY},
    {"text": "無料での提供は終了となります", "size": 38, "color": ORANGE, "bold": True},
], CX, Inches(2.5), CW, Inches(3))

# Closing
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "あなたのキャリアが変わる", "size": 34, "color": NAVY, "bold": True},
    {"text": "最初の一歩は", "size": 34, "color": NAVY, "bold": True},
    {"text": "この面談から始まります", "size": 38, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))

sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
accent_bar_h(sl, Inches(2.8), Inches(2.5), ORANGE)
tx(sl, "もう1人で悩まないでください", CX, Inches(3.2), CW, Inches(1.2),
   font_size=44, bold=True, color=WHITE)

# Summary
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
rect(sl, Inches(0), Inches(0.06), FULL_W, Inches(1.0), NAVY)
tx(sl, "本日のまとめ", Inches(0), Inches(0.15), FULL_W, Inches(0.8),
   font_size=28, color=WHITE, bold=True)
summary = [
    "① 医療職の年収には天井がある、でも選択肢は広い",
    "② 逃げの転職は繰り返す。土台が全ての基盤",
    "③ エージェントは使いこなす側になる",
    "④ 国家資格は最強の保険。今しかできないことを今やる",
]
for i, txt in enumerate(summary):
    y = Inches(1.5) + Emu(int(Inches(1.3).emu * i))
    card(sl, Inches(1.5), y, Inches(10.333), Inches(1.0), ORANGE)
    tx(sl, txt, Inches(2), y, Inches(9.5), Inches(1.0),
       font_size=22, color=NAVY, bold=True, alignment=PP_ALIGN.LEFT)

# Thank you
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
tx(sl, "本日はお忙しい中\n最後までご参加いただき\nありがとうございました！", CX, Inches(2.0), CW, Inches(4),
   font_size=38, bold=True, color=WHITE)
tx(sl, "メディキャリ", CX, Inches(6.0), CW, Inches(0.6),
   font_size=18, color=LIGHT_GRAY)

# Next events
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "お知らせ", Inches(5.167), Inches(0.5), Inches(3), NAVY)
multi_tx(sl, [
    {"text": "今後の勉強会", "size": 28, "color": NAVY, "bold": True},
    "",
    {"text": "・「副業」についての勉強会", "size": 24, "color": MID_GRAY},
    {"text": "・「自己分析・キャリアデザイン」の勉強会", "size": 24, "color": MID_GRAY},
    "",
    {"text": "興味がある方はぜひご参加ください", "size": 26, "color": ORANGE, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# Exit slide
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
tx(sl, "それでは随時退室をお願いいたします\nありがとうございました！", CX, Inches(2.5), CW, Inches(3),
   font_size=36, bold=True, color=WHITE)


# =========================================================
output_path = "/Users/masashi/Desktop/cursor/マーケ/メディキャリ/セミナー原稿/メディキャリ_リアルセミナー.pptx"
prs.save(output_path)
print(f"Saved: {output_path}")
print(f"Total slides: {len(prs.slides)}")
