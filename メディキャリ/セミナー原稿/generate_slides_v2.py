from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# --- LP-inspired Color Palette ---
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


def circle_number(slide, num, cx, cy, size=Inches(0.7), bg_color=ORANGE, text_color=WHITE):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, cx - size // 2, cy - size // 2, size, size)
    shape.fill.solid()
    shape.fill.fore_color.rgb = bg_color
    shape.line.fill.background()
    tf = shape.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.text = str(num)
    p.font.size = Pt(24)
    p.font.color.rgb = text_color
    p.font.bold = True
    p.font.name = "Noto Sans JP"
    p.alignment = PP_ALIGN.CENTER


def top_accent_line(slide, color=ORANGE, y=Emu(0)):
    rect(slide, Emu(0), y, FULL_W, Inches(0.06), color)


# =========================================================
# SLIDE 1 — Title
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
rect(sl, Inches(3.5), Inches(1.6), Inches(6.333), Inches(0.5), ORANGE, corner=0.5)
tx(sl, "15分でわかる！", Inches(3.5), Inches(1.6), Inches(6.333), Inches(0.5),
   font_size=20, color=WHITE, bold=True)
multi_tx(sl, [
    {"text": "医療職が", "size": 46, "color": WHITE, "bold": True},
    {"text": '"自分らしいキャリア"', "size": 48, "color": ORANGE, "bold": True},
    {"text": "を見つける方法", "size": 46, "color": WHITE, "bold": True},
], CX, Inches(2.5), CW, Inches(4))
tx(sl, "メディキャリ", Inches(4.5), Inches(6.2), Inches(4.333), Inches(0.6),
   font_size=18, color=LIGHT_GRAY)

# =========================================================
# SLIDE 2
# =========================================================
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
notes(sl, "皆さん、本日はお忙しい中ご参加いただきありがとうございます。早速ですが、ちょっと考えてみてください。5年後、どんな生活を送っていたいですか？")

# =========================================================
# SLIDE 3
# =========================================================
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
notes(sl, "もしこんなふうに感じていたとしても、全く恥ずかしいことではありません。実は当社にご相談いただく方の9割以上が、最初はまさにこの状態なんです。")

# =========================================================
# SLIDE 4
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
accent_bar_h(sl, Inches(3.0), Inches(2), ORANGE)
tx(sl, "実は、私自身がそうでした", CX, Inches(3.3), CW, Inches(1.2),
   font_size=44, bold=True, color=WHITE)
notes(sl, "私自身も医療の国家資格を持っています。臨床も研究もやってきました。でも、このまま臨床だけを続けていくことに、ずっと漠然とした不安を抱えていました。")

# =========================================================
# SLIDE 5 — Self-intro
# =========================================================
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
notes(sl, "簡単に自己紹介をさせてください。私は視能訓練士という眼科の国家資格を持っています。養成校で学び、大学院で研究もしました。でも同時に、医療系のIT企業で一般企業にも勤めていました。その経験から、「医療職でも、キャリアの選択肢はもっと広い」ということを身をもって知りました。今は、医療職の皆さんのキャリアを徹底的にサポートするメディキャリというサービスを運営しています。")

# =========================================================
# SLIDE 6
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "医療職って", "size": 34, "color": LIGHT_GRAY},
    {"text": "高校生の時に", "size": 46, "color": WHITE, "bold": True},
    {"text": "人生が決まってしまう", "size": 46, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))
notes(sl, "皆さん、考えてみてください。高校生の時に「医療職になろう」と決めて、養成校に入り、国家試験を受けて、そのまま病院やクリニックに就職する。一般の大学生のように「どの業界に行こうかな」「どの職種が向いてるかな」と考える機会が、ほぼなかったんです。")

# =========================================================
# SLIDE 7
# =========================================================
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
notes(sl, "一般企業に行った同級生は、大学3年で就活を始めて、何十社もエントリーして、自己分析をして、面接で落ちて、悔しい思いをしながら成長していくんですね。でも医療職の皆さんは、そのプロセスを一切経験していない。")

# =========================================================
# SLIDE 8
# =========================================================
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
notes(sl, "でもこれ、皆さんが悪いわけじゃないんです。そういう仕組みの中で生きてきたから当然なんです。大事なのは、今この瞬間に「気づいた」ということなんですね。")

# =========================================================
# SLIDE 9
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
tx(sl, "「転職」が頭をよぎっても…", CX, Inches(3.0), CW, Inches(1.2),
   font_size=42, bold=True, color=WHITE)

# =========================================================
# SLIDE 10
# =========================================================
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
notes(sl, "当社にご相談いただくほとんどの方がおっしゃるのが、「何をしたらいいかわからない」ということ。周りに聞いても全員医療職だから、一般企業のことは誰も教えてくれない。")

# =========================================================
# SLIDE 11
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "でも、安心してください", "size": 28, "color": ORANGE, "bold": True},
    "",
    {"text": "この講座が", "size": 36, "color": WHITE, "bold": True},
    {"text": "今まさに悩んでいる皆さんの", "size": 36, "color": WHITE, "bold": True},
    {"text": "「最初の一歩」になれば嬉しいです", "size": 36, "color": WHITE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# =========================================================
# SLIDE 12 — Agenda
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
rect(sl, Inches(0), Inches(0.06), FULL_W, Inches(1.0), NAVY)
tx(sl, "本講座の流れ", Inches(0), Inches(0.15), FULL_W, Inches(0.8),
   font_size=28, color=WHITE, bold=True)

for i, (num, txt) in enumerate([
    ("①", '医療職のキャリアに潜む "3つの落とし穴"'),
    ("②", "転職サイト・エージェントだけでは失敗する理由"),
    ("③", '医療職が "失敗しないキャリア" を手に入れる方法'),
]):
    y = Inches(1.8) + Emu(int(Inches(1.5).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(1.2), ORANGE)
    tx(sl, num, Inches(2.3), y, Inches(0.8), Inches(1.2),
       font_size=30, color=ORANGE, bold=True, alignment=PP_ALIGN.CENTER)
    tx(sl, txt, Inches(3.2), y, Inches(7.8), Inches(1.2),
       font_size=26, color=NAVY, bold=True, alignment=PP_ALIGN.LEFT)

# =========================================================
# SLIDE 13 — Goal
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
badge(sl, "セミナーのゴール", Inches(4.667), Inches(1.5), Inches(4), ORANGE)
multi_tx(sl, [
    {"text": "「自分に合ったキャリアの見つけ方」と", "size": 34, "color": WHITE, "bold": True},
    {"text": "「今すぐやるべきこと」が", "size": 34, "color": WHITE, "bold": True},
    {"text": "ハッキリとわかっている状態", "size": 38, "color": ORANGE, "bold": True},
], CX, Inches(2.8), CW, Inches(3))

# =========================================================
# SLIDE 14 — Section 1 Title
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY_DEEP)
top_accent_line(sl, ORANGE)
rect(sl, Inches(4.5), Inches(1.2), Inches(4.333), Inches(0.7), ORANGE, corner=0.5)
tx(sl, "SECTION 01", Inches(4.5), Inches(1.2), Inches(4.333), Inches(0.7),
   font_size=22, color=WHITE, bold=True)
multi_tx(sl, [
    {"text": "医療職のキャリアに潜む", "size": 40, "color": WHITE, "bold": True},
    {"text": '"3つの落とし穴"', "size": 46, "color": ORANGE, "bold": True},
], CX, Inches(2.5), CW, Inches(3.5))

# =========================================================
# SLIDE 15 — Pitfall 1 title
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "落とし穴 ①", Inches(4.667), Inches(2.0), Inches(4), NAVY)
tx(sl, '年収に "天井" がある', CX, Inches(3.2), CW, Inches(1.5),
   font_size=46, bold=True, color=NAVY)

# =========================================================
# SLIDE 16
# =========================================================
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
notes(sl, "リハ職の場合、1単位あたりの診療報酬が決まっています。どんなに腕が良くても、1時間に生み出せる売上は約5,000円。制度で決まっているので個人の努力では変えられません。")

# =========================================================
# SLIDE 17
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "PT・OTの平均年収：約350〜430万円", "size": 30, "color": LIGHT_GRAY},
    "",
    {"text": "10年働いても、20年働いても", "size": 36, "color": WHITE, "bold": True},
    {"text": "年収はほとんど上がらない", "size": 42, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))
notes(sl, "PT・OTの平均年収は350万〜430万円あたりで、ほぼ横ばいです。20代で300万、10年後の30代でも400万ちょっと。一般企業だと30歳で500万、40歳で700万も普通にある世界です。")

# =========================================================
# SLIDE 18
# =========================================================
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
notes(sl, "一般企業は成果が売上に直結し、年収が上がる。医療職は制度の中で働いているので、この仕組みがそもそもありません。")

# =========================================================
# SLIDE 19 — Pitfall 2 title
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "落とし穴 ②", Inches(4.667), Inches(2.0), Inches(4), NAVY)
tx(sl, "「3年は続けろ」の罠", CX, Inches(3.2), CW, Inches(1.5),
   font_size=46, bold=True, color=NAVY)

# =========================================================
# SLIDE 20
# =========================================================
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
notes(sl, "先輩や教授からこう言われた方、多いんじゃないでしょうか。当社に相談に来てくれる方の大半がこの言葉に縛られています。")

# =========================================================
# SLIDE 21
# =========================================================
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
notes(sl, "未経験での転職は26歳前後が一つの大きな壁になります。書類選考の通過率がガクッと下がります。")

# =========================================================
# SLIDE 22
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
tx(sl, "企業の採用担当の本音", CX, Inches(0.6), CW, Inches(0.8),
   font_size=20, color=MID_GRAY)
multi_tx(sl, [
    {"text": "「22歳の未経験」 と 「28歳の未経験」", "size": 34, "color": NAVY, "bold": True},
    "",
    {"text": "どちらを採用したいですか？", "size": 38, "color": NAVY, "bold": True},
    "",
    {"text": "→ 答えは明白です", "size": 32, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))
notes(sl, "企業側から見ると、同じ未経験であれば22歳を採ります。「3年頑張った後に考えよう」では、最も動けるはずの時間を失ってしまいます。")

# =========================================================
# SLIDE 23
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "3年待つ → 25〜26歳", "size": 30, "color": LIGHT_GRAY},
    {"text": "5年待つ → 27〜28歳", "size": 30, "color": LIGHT_GRAY},
    "",
    {"text": "一般企業への扉が", "size": 38, "color": WHITE, "bold": True},
    {"text": "どんどん閉じていく", "size": 38, "color": ORANGE, "bold": True},
    "",
    {"text": "「石の上にも3年」は", "size": 24, "color": LIGHT_GRAY},
    {"text": "医療職のキャリアにおいて", "size": 24, "color": LIGHT_GRAY},
    {"text": "最大の落とし穴かもしれません", "size": 30, "color": WHITE, "bold": True},
], CX, Inches(1.0), CW, Inches(5.5))
notes(sl, "臨床3年やって一般企業に行こうとしても、その3年が企業で評価されるかというとそうではない。ビジネスの基礎力がゼロのまま年齢だけ上がって不利になる。")

# =========================================================
# SLIDE 24 — Pitfall 3 title
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "落とし穴 ③", Inches(4.667), Inches(2.0), Inches(4), NAVY)
multi_tx(sl, [
    {"text": "「転職＝病院を変えること」", "size": 42, "color": NAVY, "bold": True},
    {"text": "という思い込み", "size": 42, "color": NAVY, "bold": True},
], CX, Inches(3.2), CW, Inches(2.5))

# =========================================================
# SLIDE 25
# =========================================================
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
notes(sl, "医療職の転職は、A病院からB病院に移るだけ。仕事も年収もほぼ同じ。逃げの転職は繰り返してしまいます。")

# =========================================================
# SLIDE 26
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "「環境を変えたくて転職」", "size": 28, "color": LIGHT_GRAY},
    {"text": "「給料が上がらなくて転職」", "size": 28, "color": LIGHT_GRAY},
    {"text": "「人間関係が嫌で転職」", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "↓", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": '"逃げの転職" は繰り返す', "size": 38, "color": ORANGE, "bold": True},
    {"text": "ずっと同じ悩みを抱え続ける", "size": 30, "color": WHITE, "bold": True},
], CX, Inches(1.0), CW, Inches(5.5))

# =========================================================
# SLIDE 27
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "あなたのキャリア、こうなっていませんか？", "size": 32, "color": NAVY, "bold": True},
    "",
    "",
    {"text": "土台がない積み木の上に", "size": 30, "color": MID_GRAY},
    {"text": "何を積んでも崩れる", "size": 38, "color": RED_ACCENT, "bold": True},
], CX, Inches(1.5), CW, Inches(5))
notes(sl, "土台——自分が何を大事にしたいのか、どこに向かいたいのか——が決まっていなければ、またすぐ崩れるんです。")

# =========================================================
# SLIDE 28 — Summary
# =========================================================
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

# =========================================================
# SLIDE 29
# =========================================================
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

# =========================================================
# SLIDE 30
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "「自分の市場価値は有限」", "size": 38, "color": NAVY, "bold": True},
    {"text": "ということだけは忘れないでください", "size": 28, "color": MID_GRAY},
    "",
    {"text": "今日この時点から、何かを始めてください", "size": 34, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))
notes(sl, "26歳の壁のように、年齢が上がるほど選択肢は狭まっていきます。「いつかやろう」では間に合わない可能性がある。")

# =========================================================
# SLIDE 31 — Section 2 Title
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY_DEEP)
top_accent_line(sl, ORANGE)
rect(sl, Inches(4.5), Inches(1.2), Inches(4.333), Inches(0.7), ORANGE, corner=0.5)
tx(sl, "SECTION 02", Inches(4.5), Inches(1.2), Inches(4.333), Inches(0.7),
   font_size=22, color=WHITE, bold=True)
multi_tx(sl, [
    {"text": "転職サイト・エージェントだけでは", "size": 38, "color": WHITE, "bold": True},
    {"text": "失敗する理由", "size": 44, "color": ORANGE, "bold": True},
], CX, Inches(2.5), CW, Inches(3.5))

# =========================================================
# SLIDE 32
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "「転職しよう」と思ったとき", "size": 38, "color": WHITE, "bold": True},
    {"text": "皆さんは何をしますか？", "size": 38, "color": WHITE, "bold": True},
], CX, Inches(2.5), CW, Inches(3))

# =========================================================
# SLIDE 33
# =========================================================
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

# =========================================================
# SLIDE 34
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "転職サイト・エージェントの仕組み", Inches(3.667), Inches(0.6), Inches(6), NAVY)
multi_tx(sl, [
    {"text": "皆さんの転職1件 ＝", "size": 30, "color": NAVY},
    {"text": "手数料 100〜200万円", "size": 48, "color": RED_ACCENT, "bold": True},
    "",
    {"text": "あなた → 転職先 ← エージェント ← 手数料", "size": 22, "color": MID_GRAY},
], CX, Inches(2.0), CW, Inches(4))
notes(sl, "転職サイトやエージェントは、皆さんを転職させることで手数料をもらっています。年収の20〜35％。年収400万で転職したら100万〜150万の手数料が発生します。")

# =========================================================
# SLIDE 35
# =========================================================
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

# =========================================================
# SLIDE 36
# =========================================================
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
    {"text": "手数料が高い転職先を", "size": 26, "color": MID_GRAY},
    {"text": "推奨されるケースがほとんど", "size": 26, "color": MID_GRAY},
], CX, Inches(1.3), CW, Inches(5.5))
notes(sl, "全てのエージェントがそうとは言いませんが、「あなたが5年後どうなりたいか」を本気で考えてくれるエージェントはほんの一握りです。")

# =========================================================
# SLIDE 37
# =========================================================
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
notes(sl, "医療系の転職サイトは病院→病院の転職しか扱っていません。一般企業の求人はほぼない。")

# =========================================================
# SLIDE 38
# =========================================================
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
notes(sl, "全く同じスキル・年齢なら、直接応募の方が採用ハードルは低い。この仕組みを知っておくべきです。")

# =========================================================
# SLIDE 39
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "でも、一番の問題は…", "size": 22, "color": MID_GRAY},
    "",
    {"text": "土台ができていないのに", "size": 36, "color": NAVY, "bold": True},
    {"text": "転職活動を始めてしまうこと", "size": 36, "color": RED_ACCENT, "bold": True},
    "",
    {"text": "自分が何をしたいかわからないまま", "size": 24, "color": MID_GRAY},
    {"text": "エージェントに言われるがまま転職", "size": 24, "color": MID_GRAY},
    {"text": "→ また失敗 → また転職 → …", "size": 24, "color": MID_GRAY},
], CX, Inches(1.3), CW, Inches(5.5))

# =========================================================
# SLIDE 40
# =========================================================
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

# =========================================================
# SLIDE 41
# =========================================================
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

# =========================================================
# SLIDE 42
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
accent_bar_h(sl, Inches(2.8), Inches(2), ORANGE)
multi_tx(sl, [
    {"text": "もう1人で悩まないでください", "size": 40, "color": WHITE, "bold": True},
    "",
    {"text": "医療職のキャリアを知り尽くした", "size": 28, "color": LIGHT_GRAY},
    {"text": "プロに相談するところから始めましょう", "size": 28, "color": LIGHT_GRAY},
], CX, Inches(3.2), CW, Inches(3.5))

# =========================================================
# SLIDE 43 — Mid CTA
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
rect(sl, Inches(0), Emu(0), FULL_W, Inches(0.08), ORANGE)
rect(sl, Inches(1.5), Inches(1.0), Inches(10.333), Inches(5.5), NAVY, corner=0.03)
multi_tx(sl, [
    {"text": "メディキャリでは", "size": 22, "color": LIGHT_GRAY},
    {"text": "今回ご参加いただいた方限定で", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": '"あなたに合ったキャリア" を見つけるための', "size": 28, "color": WHITE, "bold": True},
    {"text": "マンツーマン・キャリア面談を", "size": 38, "color": ORANGE, "bold": True},
    {"text": "無料でご提供しています", "size": 38, "color": ORANGE, "bold": True},
    "",
    {"text": "ご興味のある方は", "size": 20, "color": LIGHT_GRAY},
], Inches(2.5), Inches(1.5), Inches(8.333), Inches(4))
rect(sl, Inches(3.5), Inches(5.5), Inches(6.333), Inches(0.8), ORANGE, corner=0.5)
tx(sl, "お手元の公式LINEからお申し込みください ▶", Inches(3.5), Inches(5.5), Inches(6.333), Inches(0.8),
   font_size=22, color=WHITE, bold=True)
notes(sl, "ここで一旦ご案内です。無料のマンツーマンキャリア面談を実施しています。医療職から一般企業に転職した経験者が、1対1で皆さんのお悩みに答えます。")

# =========================================================
# SLIDE 44 — Section 3 Title
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY_DEEP)
top_accent_line(sl, ORANGE)
rect(sl, Inches(4.5), Inches(1.2), Inches(4.333), Inches(0.7), ORANGE, corner=0.5)
tx(sl, "SECTION 03", Inches(4.5), Inches(1.2), Inches(4.333), Inches(0.7),
   font_size=22, color=WHITE, bold=True)
multi_tx(sl, [
    {"text": "医療職が", "size": 38, "color": WHITE, "bold": True},
    {"text": '"失敗しないキャリア" を手に入れる方法', "size": 42, "color": ORANGE, "bold": True},
], CX, Inches(2.5), CW, Inches(3.5))

# =========================================================
# SLIDE 45
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "結論から言います", "size": 22, "color": MID_GRAY},
    "",
    {"text": "キャリアの土台づくり ＝ 自己分析", "size": 38, "color": ORANGE, "bold": True},
    "",
    {"text": "「自分の強み・弱み」", "size": 28, "color": MID_GRAY},
    {"text": "「本当は何を大事にしたいのか」", "size": 28, "color": MID_GRAY},
    {"text": "「5年後、どうなっていたいのか」", "size": 28, "color": MID_GRAY},
    "",
    {"text": "これを言語化するところから始まります", "size": 28, "color": NAVY, "bold": True},
], CX, Inches(1.0), CW, Inches(5.5))

# =========================================================
# SLIDE 46
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "でも正直、自己分析だけじゃ足りない", "size": 36, "color": WHITE, "bold": True},
    "",
    {"text": "医療職が一般企業に行くためには", "size": 28, "color": LIGHT_GRAY},
    {"text": "もっとやるべきことがあります", "size": 32, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))

# =========================================================
# SLIDE 47
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "医療職が一般企業に行くために必要なこと", Inches(2.667), Inches(0.5), Inches(8), NAVY)
items = [
    "自己分析（価値観・強み・弱みの言語化）",
    "業界・職種研究（選択肢を知る）",
    "ビジネス基礎力（話し方・メール・PC）",
    "書類対策（職務経歴書をビジネス言語に翻訳）",
    '面接対策（経験を企業に "刺さる" 形で伝える）',
]
for i, item in enumerate(items):
    y = Inches(1.4) + Emu(int(Inches(1.05).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(0.85), ORANGE)
    tx(sl, "✔", Inches(2.3), y, Inches(0.5), Inches(0.85),
       font_size=24, color=ORANGE, bold=True, alignment=PP_ALIGN.CENTER)
    tx(sl, item, Inches(2.9), y, Inches(8.2), Inches(0.85),
       font_size=22, color=NAVY, bold=False, alignment=PP_ALIGN.LEFT)
notes(sl, "一般企業に転職するには、自己分析だけでは足りません。業界・職種の知識、ビジネス基礎力、書類対策、面接対策が必要です。面接も2〜3回あるのが普通です。")

# =========================================================
# SLIDE 48
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "しかも、一般企業の転職は", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "10社応募して、1〜2社受かれば上出来", "size": 36, "color": WHITE, "bold": True},
    "",
    {"text": "対策なしだと", "size": 24, "color": LIGHT_GRAY},
    {"text": "60社応募しても書類すら通らない", "size": 32, "color": ORANGE, "bold": True},
    "",
    {"text": "医療と一般企業の転職は", "size": 26, "color": LIGHT_GRAY},
    {"text": "全く別のゲームです", "size": 34, "color": WHITE, "bold": True},
], CX, Inches(1.0), CW, Inches(5.5))
notes(sl, "医療職の転職はほぼ落ちない。でも一般企業は10社出して1〜2社内定もらえたら上出来。対策なしだと全敗もあります。")

# =========================================================
# SLIDE 49
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
tx(sl, "とはいえ", CX, Inches(2.3), CW, Inches(0.8), font_size=26, color=MID_GRAY)
tx(sl, "1人でやるのはオススメしません", CX, Inches(3.2), CW, Inches(1.2),
   font_size=44, bold=True, color=NAVY)

# =========================================================
# SLIDE 50
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
tx(sl, "なぜかわかりますか？", CX, Inches(3.0), CW, Inches(1.2),
   font_size=44, bold=True, color=WHITE)

# =========================================================
# SLIDE 51
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "挫折する人がとても多いからです", Inches(3.167), Inches(0.5), Inches(7), RED_ACCENT)
items = [
    "何から手をつけていいかわからず挫折",
    "弱みばかり目について自信をなくし挫折",
    "周りに相談相手がいなくて孤独で挫折",
    "仕事をしながらだと時間がなくて挫折",
]
for i, item in enumerate(items):
    y = Inches(1.5) + Emu(int(Inches(1.2).emu * i))
    card(sl, Inches(2.5), y, Inches(8.333), Inches(0.9), RED_ACCENT)
    tx(sl, f"・{item}", Inches(3), y, Inches(7.5), Inches(0.9),
       font_size=24, color=NAVY, alignment=PP_ALIGN.LEFT)

# =========================================================
# SLIDE 52
# =========================================================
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
notes(sl, "同僚に相談しても「やめない方がいいよ」。先輩は「3年は頑張れ」。家族は「せっかく資格取ったのに」。誰も本当の意味で皆さんのキャリアに向き合ってくれません。")

# =========================================================
# SLIDE 53
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "だからこそ", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "医療職から一般企業への転職を", "size": 30, "color": WHITE, "bold": True},
    {"text": "知り尽くしたプロと一緒に", "size": 36, "color": ORANGE, "bold": True},
    "",
    {"text": "「自分の強みや弱み」", "size": 26, "color": LIGHT_GRAY},
    {"text": "「本当は何を大事にしたいのか」", "size": 26, "color": LIGHT_GRAY},
    {"text": "「どの業界・職種に向いているか」", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "を考えることが最善の方法です", "size": 28, "color": WHITE, "bold": True},
], CX, Inches(0.8), CW, Inches(5.5))

# =========================================================
# SLIDE 54
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "ここで皆さんに", "size": 30, "color": MID_GRAY},
    {"text": "一つ、大事なことをお伝えします", "size": 38, "color": NAVY, "bold": True},
], CX, Inches(2.5), CW, Inches(3))

# =========================================================
# SLIDE 55 — Insurance card ★
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "医療の国家資格は", "size": 30, "color": LIGHT_GRAY},
    {"text": '"最強の保険" です', "size": 48, "color": ORANGE, "bold": True},
    "",
    {"text": "どこに行っても", "size": 28, "color": WHITE},
    {"text": "年収300〜400万は絶対に稼げる", "size": 34, "color": WHITE, "bold": True},
    "",
    {"text": "このカードを持っている人は", "size": 24, "color": LIGHT_GRAY},
    {"text": "世の中にほとんどいません", "size": 24, "color": LIGHT_GRAY},
], CX, Inches(1.0), CW, Inches(5.5))
notes(sl, "皆さんの国家資格は「最強の保険」です。全国どこに行っても、すぐに年収300〜400万で雇ってもらえる。一般企業に挑戦して合わなかったら戻ればいい。")

# =========================================================
# SLIDE 56
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
top_accent_line(sl, NAVY)
badge(sl, "つまり", Inches(5.667), Inches(0.5), Inches(2), ORANGE)
items_56 = [
    "一般企業に挑戦 → 合わなかったら戻れる",
    "ビジネススキル + 医療資格 → 事務長ルートも開ける",
    "年齢が若い今 → 最も選択肢が広い",
]
for i, item in enumerate(items_56):
    y = Inches(1.4) + Emu(int(Inches(1.1).emu * i))
    card(sl, Inches(2), y, Inches(9.333), Inches(0.85), NAVY)
    tx(sl, item, Inches(2.5), y, Inches(8.5), Inches(0.85),
       font_size=24, color=NAVY, bold=True, alignment=PP_ALIGN.LEFT)
multi_tx(sl, [
    {"text": '"今しかできないこと" を、今やる', "size": 38, "color": ORANGE, "bold": True},
    {"text": "それが最善の戦略です", "size": 30, "color": NAVY, "bold": True},
], CX, Inches(5.0), CW, Inches(2))
notes(sl, "一般企業にチャレンジできるのは20代だけ。でも医療職に戻れるカードはずっとある。今動くことにリスクはほとんどない。動かないことの方がリスクです。")

# =========================================================
# SLIDE 57 — 事務長ルート
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
badge(sl, "事務長ルートとは？", Inches(4.667), Inches(0.5), Inches(4), NAVY)
multi_tx(sl, [
    {"text": "医療資格 ＋ ビジネススキル ＝ 事務長", "size": 32, "color": NAVY, "bold": True},
    "",
    {"text": "PT/OTの年収上限：約400〜500万円", "size": 26, "color": MID_GRAY},
    {"text": "＋ 事務長としての管理業務", "size": 26, "color": MID_GRAY},
    "",
], CX, Inches(1.5), CW, Inches(4))
rect(sl, Inches(3), Inches(4.5), Inches(7.333), Inches(1.2), ORANGE, corner=0.05)
multi_tx(sl, [
    {"text": "＝ 年収600〜700万円も可能", "size": 40, "color": WHITE, "bold": True},
], Inches(3), Inches(4.6), Inches(7.333), Inches(1))
tx(sl, "ドクターと対等に話せる存在になる", CX, Inches(6.0), CW, Inches(0.8),
   font_size=26, color=ORANGE, bold=True)
notes(sl, "事務長はクリニック経営を支えるポジション。PTの仕事も事務長もできれば、人件費が浮く分を年収に還元してもらえます。")

# =========================================================
# SLIDE 58
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
badge(sl, "まとめると", Inches(5.167), Inches(0.5), Inches(3), ORANGE)
multi_tx(sl, [
    {"text": "20代 → 一般企業でビジネススキルを身につける", "size": 28, "color": WHITE, "bold": True},
    "",
    {"text": "30代 → 選択肢が広がる", "size": 28, "color": ORANGE, "bold": True},
    {"text": "  ・企業でそのままキャリアアップ", "size": 22, "color": LIGHT_GRAY},
    {"text": "  ・事務長として医療に復帰", "size": 22, "color": LIGHT_GRAY},
    {"text": "  ・訪問リハステーション開業", "size": 22, "color": LIGHT_GRAY},
    {"text": "  ・副業×本業のハイブリッド", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "順番が大事なんです", "size": 40, "color": WHITE, "bold": True},
], CX, Inches(1.3), CW, Inches(5.5))
notes(sl, "キャリアは順番が大事。20代でビジネススキルを身につけておけば、30代で選択肢が一気に広がる。")

# =========================================================
# SLIDE 59
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "でも、この土台づくりを", "size": 28, "color": MID_GRAY},
    {"text": "自分1人でやるのは", "size": 38, "color": NAVY, "bold": True},
    {"text": "本当にオススメしません", "size": 38, "color": RED_ACCENT, "bold": True},
    "",
    {"text": "パーソナルトレーナーなしで", "size": 24, "color": MID_GRAY},
    {"text": "ダイエットするのと同じです", "size": 24, "color": MID_GRAY},
], CX, Inches(1.8), CW, Inches(4.5))
notes(sl, "キャリアは年収に直結するので、筋トレ以上にプロに頼るべきだと思っています。")

# =========================================================
# SLIDE 60
# =========================================================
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

# =========================================================
# SLIDE 61 — MediCareer intro
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY_DEEP)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "この講座を提供する", "size": 26, "color": LIGHT_GRAY},
    {"text": "「メディキャリ」について", "size": 42, "color": ORANGE, "bold": True},
    {"text": "もう少しだけお話しさせてください", "size": 26, "color": LIGHT_GRAY},
], CX, Inches(2.3), CW, Inches(3.5))

# =========================================================
# SLIDE 62
# =========================================================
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
notes(sl, "メディキャリはエージェントではありません。キャリアの土台づくりを徹底的にサポートする「コーチング型のトレーニングサービス」です。")

# =========================================================
# SLIDE 63
# =========================================================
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

# =========================================================
# SLIDE 64 — Steps
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
badge(sl, "コーチングの流れ", Inches(4.667), Inches(0.4), Inches(4), ORANGE)
steps = [
    ("STEP 1", "キャリア設計", "自己分析・価値観・強み弱みの言語化 / 業界・職種研究 / 5年先までのアクションプラン"),
    ("STEP 2", "ビジネス基礎力", "ビジネスマナー・PC・話し方 / 面接・書類対策 / 8,500本の動画から個別カリキュラム"),
    ("STEP 3", "転職サポート", "書類添削・面接練習 / 企業紹介・選考同行"),
]
for i, (step, title, desc) in enumerate(steps):
    y = Inches(1.3) + Emu(int(Inches(1.8).emu * i))
    rect(sl, Inches(2), y, Inches(9.333), Inches(1.5), SOFT_BLUE, corner=0.03)
    accent_bar_left(sl, Inches(2), y, Inches(1.5), ORANGE, Inches(0.07))
    tx(sl, step, Inches(2.3), y + Inches(0.05), Inches(2), Inches(0.5),
       font_size=16, color=ORANGE, bold=True, alignment=PP_ALIGN.LEFT)
    tx(sl, title, Inches(2.3), y + Inches(0.35), Inches(3), Inches(0.6),
       font_size=26, color=WHITE, bold=True, alignment=PP_ALIGN.LEFT)
    tx(sl, desc, Inches(2.3), y + Inches(0.9), Inches(8.5), Inches(0.5),
       font_size=16, color=LIGHT_GRAY, alignment=PP_ALIGN.LEFT)
notes(sl, "3つのステップ：自分を知る→ビジネス基礎力を上げる→転職活動をサポート。3ヶ月〜6ヶ月で徹底的にやります。")

# =========================================================
# SLIDE 65
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "メディキャリが", "size": 26, "color": MID_GRAY},
    {"text": "エージェントと決定的に違うこと", "size": 34, "color": NAVY, "bold": True},
    "",
    {"text": "エージェント → あなたの転職で利益を得る", "size": 26, "color": RED_ACCENT},
    {"text": "メディキャリ → あなたの成功で一緒に喜ぶ", "size": 26, "color": ORANGE, "bold": True},
    "",
    {"text": "転職を確約するサービスではなく", "size": 22, "color": MID_GRAY},
    {"text": 'あなたの人生を根本から変える "トレーニング" です', "size": 28, "color": NAVY, "bold": True},
], CX, Inches(1.5), CW, Inches(5))

# =========================================================
# SLIDE 66
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
accent_bar_h(sl, Inches(2.8), Inches(2), ORANGE)
tx(sl, "実際にご利用いただいた方の声", CX, Inches(3.2), CW, Inches(1),
   font_size=38, bold=True, color=WHITE)

# =========================================================
# SLIDE 67 — Testimonial 1
# =========================================================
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
    {"text": "  面接のとき、", "size": 28, "color": NAVY},
    {"text": "  その引き出しを色々なところから", "size": 28, "color": NAVY},
    {"text": "  出せたので、すごく良かったです」", "size": 28, "color": ORANGE, "bold": True},
], Inches(2.5), Inches(1.5), Inches(8.5), Inches(4.5), alignment=PP_ALIGN.LEFT)

# =========================================================
# SLIDE 68 — Testimonial 2
# =========================================================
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

# =========================================================
# SLIDE 69 — Testimonial 3
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "「もし出会わなければ", "size": 36, "color": WHITE},
    {"text": "  前の仕事を辞められていなかったと思う」", "size": 36, "color": WHITE},
    "",
    {"text": "——全員がそう答えてくださいました", "size": 28, "color": ORANGE, "bold": True},
], CX, Inches(2.0), CW, Inches(4))

# =========================================================
# SLIDE 70
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "ただ、申し訳ございません", "size": 30, "color": MID_GRAY},
    "",
    {"text": "この講座では", "size": 34, "color": NAVY, "bold": True},
    {"text": "ひとりひとりのお悩みに合わせた", "size": 34, "color": NAVY, "bold": True},
    {"text": "サポートができません", "size": 36, "color": RED_ACCENT, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5))

# =========================================================
# SLIDE 71 — Final CTA
# =========================================================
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
    {"text": "医療職→一般企業を経験した", "size": 20, "color": LIGHT_GRAY},
    {"text": "プロのコーチがあなたのお悩みに1対1でお応えします", "size": 20, "color": LIGHT_GRAY},
], Inches(2), Inches(1.0), Inches(9.333), Inches(4))
rect(sl, Inches(3), Inches(5.5), Inches(7.333), Inches(1.0), ORANGE, corner=0.5)
tx(sl, "お手元の公式LINEからお申し込みください ▶", Inches(3), Inches(5.5), Inches(7.333), Inches(1.0),
   font_size=26, color=WHITE, bold=True)

# =========================================================
# SLIDE 72
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
multi_tx(sl, [
    {"text": "応募者が一定数に達した場合", "size": 30, "color": LIGHT_GRAY},
    {"text": "無料での提供は終了となります", "size": 38, "color": ORANGE, "bold": True},
], CX, Inches(2.5), CW, Inches(3))

# =========================================================
# SLIDE 73
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, WHITE)
top_accent_line(sl, NAVY)
multi_tx(sl, [
    {"text": "あなたのキャリアが変わる", "size": 34, "color": NAVY, "bold": True},
    {"text": "最初の一歩は", "size": 34, "color": NAVY, "bold": True},
    {"text": "この面談から始まります", "size": 38, "color": ORANGE, "bold": True},
    "",
    {"text": "無料マンツーマン・キャリア面談で", "size": 26, "color": MID_GRAY},
    {"text": "お待ちしております", "size": 26, "color": MID_GRAY},
], CX, Inches(1.8), CW, Inches(4.5))

# =========================================================
# SLIDE 74
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
accent_bar_h(sl, Inches(2.8), Inches(2.5), ORANGE)
tx(sl, "もう1人で悩まないでください", CX, Inches(3.2), CW, Inches(1.2),
   font_size=44, bold=True, color=WHITE)

# =========================================================
# SLIDE 75 — End
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl, ORANGE)
tx(sl, "ご覧いただきありがとうございました！", CX, Inches(3.0), CW, Inches(1.2),
   font_size=38, bold=True, color=WHITE)
tx(sl, "メディキャリ", CX, Inches(5.5), CW, Inches(0.6),
   font_size=18, color=LIGHT_GRAY)

# =========================================================
output_path = "/Users/masashi/Desktop/cursor/マーケ/メディキャリ/セミナー原稿/メディキャリセミナー_v2.pptx"
prs.save(output_path)
print(f"Saved: {output_path}")
print(f"Total slides: {len(prs.slides)}")
