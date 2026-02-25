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
RED_BG = RGBColor(0xC0, 0x22, 0x22)
GREEN_CHECK = RGBColor(0x2E, 0x8B, 0x57)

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


def accent_bar_h(slide, y, width=Inches(2), color=ORANGE):
    cx = Inches(6.667) - width // 2
    rect(slide, cx, y, width, Inches(0.06), color)


def badge(slide, text, left, top, width=Inches(4), bg_color=BADGE_BLUE,
          text_color=WHITE, font_size=16):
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
    rect(slide, left, top, Inches(0.07), height, border_color)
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


def part_title_slide(label, title):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg(sl, NAVY_DEEP)
    top_accent_line(sl)
    badge(sl, label, Inches(4.667), Inches(2.2), Inches(4), ORANGE)
    tx(sl, title, CX, Inches(3.2), CW, Inches(2),
       font_size=44, color=WHITE, bold=True)
    return sl


def simple_slide(title, body_lines, note=""):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg(sl, NAVY)
    top_accent_line(sl)
    tx(sl, title, CX, Inches(0.5), CW, Inches(1),
       font_size=32, color=ORANGE, bold=True, alignment=PP_ALIGN.LEFT)
    accent_bar_h(sl, Inches(1.35), Inches(9.5), ORANGE)
    multi_tx(sl, body_lines, CX, Inches(1.7), CW, Inches(5),
             font_size=26, color=WHITE, alignment=PP_ALIGN.LEFT)
    if note:
        notes(sl, note)
    return sl


def impact_slide(lines, bg_color=NAVY, note=""):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bg(sl, bg_color)
    multi_tx(sl, lines, CX, Inches(1.5), CW, Inches(5),
             font_size=36, color=WHITE, bold=True)
    if note:
        notes(sl, note)
    return sl


# =============================================================
# SLIDE 1 - Title
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
accent_bar_h(sl, Inches(2.0), Inches(3))
multi_tx(sl, [
    {"text": '医療職が"本当のキャリア"を', "size": 28},
    {"text": "手に入れるための", "size": 28},
    {"text": "完全ロードマップ", "size": 52, "bold": True, "color": ORANGE},
], CX, Inches(2.3), CW, Inches(3.5), alignment=PP_ALIGN.CENTER)
tx(sl, "〜資格に頼るだけの人生から抜け出す90分〜",
   CX, Inches(5.5), CW, Inches(0.7), font_size=20, color=LIGHT_GRAY)

# =============================================================
# SLIDE 2 - Thank you
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
multi_tx(sl, [
    "本日はお忙しい中",
    "ご参加いただき",
    {"text": "ありがとうございます", "bold": True, "size": 40},
], CX, Inches(2), CW, Inches(4), font_size=32)
notes(sl, "皆さん、今日は貴重なお時間をいただきありがとうございます。約90分間お時間をいただきます。")

# =============================================================
# SLIDE 3 - Rules
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
tx(sl, "【お約束】", CX, Inches(0.6), CW, Inches(0.8),
   font_size=32, color=ORANGE, bold=True)
multi_tx(sl, [
    {"text": '✅ 音声はミュートでお願いします', "size": 28},
    {"text": '✅ メモは「気になったこと」だけでOK', "size": 28},
    {"text": '✅ 質問は最後にまとめてお答えします', "size": 28},
    {"text": '✅ 途中で「ワーク」があります', "size": 28},
], CX, Inches(1.8), CW, Inches(4.5), font_size=28, alignment=PP_ALIGN.LEFT)

# =============================================================
# SLIDE 4 - Incentive
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
tx(sl, "途中のワークに取り組んでいただいた方に",
   CX, Inches(0.8), CW, Inches(0.7), font_size=26, color=LIGHT_GRAY)
multi_tx(sl, [
    {"text": "① 本日のセミナー資料（全スライド）", "size": 28},
    {"text": "② 医療職のためのキャリア設計テンプレート", "size": 28},
    {"text": "③ 年収交渉で使えるチェックリスト", "size": 28},
], CX, Inches(2.0), CW, Inches(3), font_size=28, alignment=PP_ALIGN.LEFT)
tx(sl, "を無料でプレゼントします",
   CX, Inches(5.2), CW, Inches(0.7), font_size=30, color=ORANGE, bold=True)

# =============================================================
# SLIDE 5 - Goal
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
tx(sl, "今日のゴール", CX, Inches(0.8), CW, Inches(0.7),
   font_size=24, color=ORANGE, bold=True)
multi_tx(sl, [
    "セミナーが終わった時に",
    "",
    {"text": '「自分のキャリアの"現在地"と', "size": 36, "bold": True},
    {"text": '　"次の一手"がわかっている」', "size": 36, "bold": True},
    "",
    "状態を目指します",
], CX, Inches(1.8), CW, Inches(4.5), font_size=28)

# =============================================================
# SLIDE 6 - Action pledge
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
tx(sl, "ひとつだけお願いがあります", CX, Inches(0.6), CW, Inches(0.7),
   font_size=28, color=ORANGE, bold=True)
multi_tx(sl, [
    "今日の話を聞いた後",
    {"text": '必ず「行動」に結びつけてください', "bold": True, "size": 32},
    "",
    "医療職の方は情報収集が得意です",
    'でも、情報を集めて"安心"して終わる方が',
    "本当に多い",
    "",
    {"text": '「知っている」と「やっている」は', "size": 30, "bold": True, "color": ORANGE},
    {"text": 'まったく別物です', "size": 30, "bold": True, "color": ORANGE},
], CX, Inches(1.5), CW, Inches(5), font_size=24, alignment=PP_ALIGN.CENTER)

# =============================================================
# SLIDE 7 - Agenda
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
tx(sl, "【本日の流れ】", CX, Inches(0.5), CW, Inches(0.7),
   font_size=28, color=ORANGE, bold=True)
multi_tx(sl, [
    {"text": "PART 1：今のキャリア、このままで大丈夫？", "size": 26},
    {"text": "PART 2：医療職のキャリア \"3つの罠\"", "size": 26},
    {"text": "PART 3：転職業界の \"不都合な真実\"", "size": 26},
    {"text": "PART 4：失敗しないキャリアの作り方", "size": 26},
    {"text": "PART 5：メディキャリのご紹介", "size": 26},
    "",
    {"text": "＋ ワーク・質疑応答", "size": 22, "color": LIGHT_GRAY},
], CX, Inches(1.5), CW, Inches(5), font_size=26, alignment=PP_ALIGN.LEFT)

# =============================================================
# PART 1: Question + Empathy
# =============================================================
part_title_slide("PART 1", "今のキャリア\nこのままで大丈夫？")

# Slide 9 - Question
impact_slide([
    "質問です",
    "",
    {"text": "あなたは5年後", "size": 40, "bold": True},
    {"text": "どんな生活をしていますか？", "size": 40, "bold": True},
])

# Slide 10 - Empathy
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
multi_tx(sl, [
    {"text": "「正直、今の延長線上にしか見えない」", "size": 26},
    "",
    {"text": "「転職したいけど、医療しか知らない」", "size": 26},
    "",
    {"text": "「資格があるから何とかなると思ってる…", "size": 26},
    {"text": "　でも本当にそうなのかな」", "size": 26},
    "",
    {"text": "「夜勤がなくなれば年収が下がる。", "size": 26},
    {"text": "　でも夜勤はもう限界」", "size": 26},
    "",
    {"text": "こんなふうに感じている方", "size": 24, "color": LIGHT_GRAY},
    {"text": "安心してください。あなただけではありません", "size": 28, "bold": True, "color": ORANGE},
], CX, Inches(0.5), CW, Inches(6.5), font_size=26)

# Slide 11 - Transition
impact_slide([
    {"text": "実は、私自身がそうでした", "size": 44, "bold": True},
])

# Slide 12 - Self intro
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
tx(sl, "【自己紹介】", CX, Inches(0.4), CW, Inches(0.6),
   font_size=24, color=ORANGE, bold=True)
multi_tx(sl, [
    {"text": "○○○○（講師名）", "size": 32, "bold": True},
    "",
    {"text": "元 医療資格者（視能訓練士 / 国家資格）", "size": 24},
    "",
    {"text": "養成校 → 大学院（眼科疾患の研究）", "size": 22},
    {"text": "→ 医療系IT企業 → ヘルスケア事業立ち上げ", "size": 22},
    {"text": "→ キャリア支援事業を創業", "size": 22},
    "",
    {"text": '「臨床だけが正解」だと思っていた自分が', "size": 24, "color": ORANGE},
    {"text": '資格を活かしながらビジネスの世界に出て', "size": 24, "color": ORANGE},
    {"text": '人生が180度変わった', "size": 24, "color": ORANGE},
], CX, Inches(1.1), CW, Inches(5.5), font_size=24, alignment=PP_ALIGN.LEFT)

# Slide 13 - Insurance card concept
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
tx(sl, "私がキャリアを変えて気づいたこと", CX, Inches(0.5), CW, Inches(0.7),
   font_size=24, color=LIGHT_GRAY)
multi_tx(sl, [
    {"text": '「医療資格は"足かせ"ではなく', "size": 36, "bold": True, "color": ORANGE},
    {"text": '　人生最強の"保険証"だった」', "size": 36, "bold": True, "color": ORANGE},
    "",
    "資格があるからこそ",
    "挑戦できる。失敗しても戻れる。",
    "",
    {'text': 'この"安全装置"を持っているのに', "size": 26},
    {'text': '使わないのはもったいない', "size": 26},
], CX, Inches(1.5), CW, Inches(5), font_size=26)

# Slide 14 - Most don't use it
impact_slide([
    "でも、ほとんどの医療職は",
    {"text": 'この"保険証"を使わないまま', "size": 38, "bold": True},
    "定年を迎えます",
    "",
    {"text": "なぜか？", "size": 40, "bold": True, "color": ORANGE},
    "",
    {"text": '「知らない」からです', "size": 40, "bold": True, "color": ORANGE},
])

# Slide 15 - Multiplication concept
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
tx(sl, "今日、一つだけ覚えて帰ってほしいこと", CX, Inches(0.5), CW, Inches(0.7),
   font_size=24, color=LIGHT_GRAY)
multi_tx(sl, [
    {"text": '「医療資格 × ビジネススキル」', "size": 44, "bold": True, "color": ORANGE},
    "",
    "この掛け算が、あなたの市場価値を",
    {"text": "2倍にも3倍にもする", "size": 36, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), font_size=28)

# Slide 16 - Medical only salary
simple_slide("医療資格だけの世界", [
    {"text": "看護師　年収450万 → 500万 → 520万", "size": 28},
    {"text": "PT/OT　年収380万 → 400万 → 420万", "size": 28},
    "",
    {"text": "ここが天井", "size": 32, "bold": True, "color": RED_ACCENT},
    "",
    "一方、同世代の企業勤務者は",
    "30代後半で600〜800万に到達する人も多い",
])

# Slide 17 - Multiplication salary
simple_slide('「医療資格 × ビジネススキル」の世界', [
    {"text": "医療系IT企業　　年収500〜800万", "size": 26},
    {"text": "治験業界（CRA/CRC）　年収500〜700万", "size": 26},
    {"text": "医療コンサル　　年収600〜1000万", "size": 26},
    {"text": "事務長ルート　　年収600〜900万", "size": 26},
    {"text": "ヘルスケア起業　青天井", "size": 26},
    "",
    {"text": '選択肢が"桁違い"に広がる', "size": 32, "bold": True, "color": ORANGE},
])

# Slide 18 - But there are traps
impact_slide([
    "ただし、この道には",
    {"text": '"3つの罠"があります', "size": 44, "bold": True, "color": ORANGE},
    "",
    "ほとんどの医療職が",
    "この罠にハマって",
    "動けなくなっています",
])

# =============================================================
# PART 2: 3 Traps
# =============================================================
part_title_slide("PART 2", '医療職のキャリア\n"3つの罠"')

# Trap 1 title
impact_slide([
    {"text": '罠①', "size": 28, "color": RED_ACCENT},
    {"text": '"年収の天井"を知らずに過ごす', "size": 40, "bold": True},
])

# Trap 1 detail
simple_slide("医療職の年収推移", [
    {"text": "1〜3年目：300〜400万", "size": 26},
    {"text": "4〜7年目：400〜500万", "size": 26},
    {"text": "8〜15年目：480〜550万", "size": 26},
    {"text": "管理職：550〜650万", "size": 26},
    "",
    {"text": "← ここが天井", "size": 28, "bold": True, "color": RED_ACCENT},
    "",
    "一方、同世代の企業勤務者は",
    "30代後半で600〜800万に到達する人も多い",
])

# 3 year myth
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
multi_tx(sl, [
    {"text": '「3年我慢すれば給料上がる」', "size": 36, "bold": True},
    "",
    "↓",
    "",
    "上がります",
    {"text": "でも、年10万円程度です", "size": 28, "bold": True, "color": RED_ACCENT},
    "",
    "10年我慢して年収100万アップ",
    {"text": 'それは"最適解"ですか？', "size": 30, "bold": True, "color": ORANGE},
], CX, Inches(1), CW, Inches(5.5), font_size=26)

# Trap 2 title
impact_slide([
    {"text": '罠②', "size": 28, "color": RED_ACCENT},
    {"text": '"26歳の壁"を知らない', "size": 40, "bold": True},
])

# Trap 2 detail
simple_slide("未経験からのキャリアチェンジ ── 年齢による難易度", [
    {"text": "〜25歳：最も有利 ★★★★★", "size": 26},
    {"text": "26〜29歳：まだ間に合う ★★★★", "size": 26},
    {"text": "30〜32歳：壁が出始める ★★★", "size": 26},
    {"text": "33〜35歳：かなり厳しくなる ★★", "size": 26},
    {"text": "36歳〜：専門性がないと困難 ★", "size": 26},
    "",
    {"text": '「いつかやろう」は', "size": 30, "bold": True, "color": ORANGE},
    {"text": '「いつまでもやらない」と同じ', "size": 30, "bold": True, "color": ORANGE},
])

# Trap 3 title
impact_slide([
    {"text": '罠③', "size": 28, "color": RED_ACCENT},
    {"text": '"逃避型転職"を繰り返す', "size": 40, "bold": True},
])

# Trap 3 detail
simple_slide("こんな経験、ありませんか？", [
    {"text": "「人間関係が合わない…辞めたい」", "size": 24},
    {"text": "「夜勤がキツすぎる…楽なところに移りたい」", "size": 24},
    {"text": "「給料が上がらない…もっと高いところに」", "size": 24},
    "",
    {"text": "→ 転職サイトに登録", "size": 24, "color": LIGHT_GRAY},
    {"text": "→ 条件で求人を比較", "size": 24, "color": LIGHT_GRAY},
    {"text": '→ 「ここなら今よりマシかも」で転職', "size": 24, "color": LIGHT_GRAY},
    "",
    {"text": "→ また同じ悩みが出る → また転職…", "size": 26, "bold": True, "color": RED_ACCENT},
])

# Loop explanation
simple_slide("逃避型転職 ＝ 永遠のループ", [
    "今が嫌 → 条件で選ぶ → また嫌になる",
    "→ また条件で選ぶ → また嫌になる…",
    "",
    "しかも、日本では",
    {"text": "転職回数が増えるほど", "bold": True},
    {"text": 'あなたの「市場価値」は下がります', "bold": True},
    "",
    {"text": "20代で3社以上 / 30代で4社以上", "size": 28, "bold": True, "color": RED_ACCENT},
    {"text": "→ 書類選考で落ちる確率が急上昇", "size": 28, "bold": True, "color": RED_ACCENT},
])

# =============================================================
# CHECKLIST WORK
# =============================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY_DEEP)
top_accent_line(sl)
multi_tx(sl, [
    {"text": "ここで、皆さんに", "size": 30},
    {"text": "セルフチェックをしていただきます", "size": 36, "bold": True, "color": ORANGE},
], CX, Inches(2.5), CW, Inches(3))

# Checklist slide
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, LIGHT_BG)
tx(sl, "【キャリア危険度チェックリスト】", Inches(1), Inches(0.3), Inches(11), Inches(0.7),
   font_size=28, color=DARK_TEXT, bold=True)
tx(sl, "当てはまるものにチェックしてください",
   Inches(1), Inches(0.9), Inches(11), Inches(0.5),
   font_size=20, color=MID_GRAY)
items = [
    "□ 求人は転職サイトでしか探したことがない",
    "□ 「給料」「勤務地」「休日」が転職の最優先条件",
    "□ 5年後の自分のキャリアが具体的に描けない",
    "□ 「資格があるから食いっぱぐれない」と思っている",
    "□ 転職 ＝ 病院を変えること、だと思っている",
    "□ エージェントに紹介された求人だけを見ている",
    "□ 「もう少し経験を積んでから」が口癖",
    "□ 夜勤を辞めたいが年収が下がるので動けない",
]
multi_tx(sl, [{"text": it, "size": 24, "color": DARK_TEXT} for it in items],
         Inches(1.5), Inches(1.5), Inches(10), Inches(5.5),
         font_size=24, color=DARK_TEXT, alignment=PP_ALIGN.LEFT)

# Result 1
impact_slide([
    "チェックはつきましたか？",
    "",
    {"text": "いくつ当てはまりましたか？", "size": 40, "bold": True},
])

# Result 2
simple_slide("結果発表", [
    {"text": "0個 ：素晴らしい。今日の話は確認です", "size": 26},
    {"text": "1個 ：注意が必要です", "size": 26},
    {"text": "2〜3個：黄色信号。今のまま動くと失敗します", "size": 26, "color": ORANGE_LIGHT},
    {"text": "4個以上：赤信号", "size": 26, "color": RED_ACCENT, "bold": True},
])

# Red alert
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, RED_BG)
multi_tx(sl, [
    {"text": "4つ以上チェックがついた方", "size": 30},
    "",
    {"text": "今すぐ転職活動を", "size": 48, "bold": True},
    {"text": "しないでください", "size": 48, "bold": True},
    "",
    {"text": "準備が整っていない状態で動くと", "size": 26},
    {"text": '"逃避型転職"を繰り返すだけです', "size": 26},
], CX, Inches(1), CW, Inches(5.5))

# Danger items
simple_slide("特に危険なのはこの3つ", [
    {"text": '❌ 「資格があるから食いっぱぐれない」', "size": 26, "bold": True, "color": RED_ACCENT},
    {"text": "　→ 資格だけでは年収は上がらない", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": '❌ 「転職 ＝ 病院を変えること」', "size": 26, "bold": True, "color": RED_ACCENT},
    {"text": "　→ 病院以外の選択肢を知らない", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": '❌ 「もう少し経験を積んでから」', "size": 26, "bold": True, "color": RED_ACCENT},
    {"text": "　→ 気づいた時には手遅れ", "size": 22, "color": LIGHT_GRAY},
])

# But changeable
impact_slide([
    "でも、逆に言えば",
    "",
    "これらは全て",
    {"text": '「知らなかっただけ」で', "size": 36, "bold": True, "color": ORANGE},
    {"text": '「今日から」変えられます', "size": 36, "bold": True, "color": ORANGE},
])

# Summary of traps
simple_slide("3つの罠 まとめ", [
    {"text": "罠①：年収の天井を知らずに時間を浪費", "size": 26},
    {"text": "罠②：年齢の壁を知らずにチャンスを逃す", "size": 26},
    {"text": "罠③：逃避型転職で市場価値を下げる", "size": 26},
    "",
    {"text": "これらに共通する根本原因は…", "size": 24, "color": LIGHT_GRAY},
])

# Root cause
impact_slide([
    {"text": '「キャリアを"設計"していない」', "size": 44, "bold": True, "color": ORANGE},
    "",
    {"text": "これに尽きます", "size": 32},
    "",
    "目標がないまま転職しても条件で選ぶしかない",
    "条件で選ぶと逃避型になる",
    "逃避型を繰り返すと市場価値が下がる",
    "",
    {"text": "この負のループを断ち切るには", "size": 28, "bold": True},
    {"text": '「キャリアを設計する」しかありません', "size": 28, "bold": True},
])

# Transition to break
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
multi_tx(sl, [
    "でもキャリアを設計する前に",
    "知っておくべきことがあります",
    "",
    "皆さんが当たり前に使っている",
    {"text": '「あのサービス」の裏側です', "size": 32, "bold": True, "color": ORANGE},
], CX, Inches(2), CW, Inches(4), font_size=26)

# Break
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY_DEEP)
multi_tx(sl, [
    {"text": "ここで少し休憩しましょう", "size": 36, "bold": True},
    "",
    "水分補給をしながら",
    "さっきのチェックリストの結果を",
    "手元にメモしておいてください",
    "",
    {"text": "後半に使います", "size": 24, "color": ORANGE},
], CX, Inches(1.5), CW, Inches(5), font_size=26)

# =============================================================
# PART 3: Inconvenient Truth
# =============================================================
part_title_slide("PART 3", '転職業界の\n"不都合な真実"')

# What do you do first
impact_slide([
    "転職を考えた時",
    "最初にやることは何ですか？",
    "",
    "ほとんどの人がこう答えます",
    "",
    {"text": '「転職サイトに登録する」', "size": 32, "bold": True},
    {"text": '「転職エージェントに相談する」', "size": 32, "bold": True},
])

# Agent model
simple_slide("転職サイト・エージェントの仕組み", [
    {"text": "　　　　転職サイト / エージェント", "size": 24},
    {"text": "　登録 ↗　　　　　　　　↘ 紹介", "size": 24},
    {"text": "求職者　　　　　　　　　病院・企業", "size": 24},
    {"text": "　　　　　← 入社 ←", "size": 24},
    "",
    '求職者は「無料」で使える',
    "",
    {"text": "では、お金はどこから？", "size": 30, "bold": True, "color": ORANGE},
])

# Referral fee
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
tx(sl, "紹介料", CX, Inches(0.8), CW, Inches(0.7),
   font_size=24, color=LIGHT_GRAY)
multi_tx(sl, [
    {"text": "1人あたり", "size": 28},
    {"text": "100万〜200万円", "size": 56, "bold": True, "color": ORANGE},
    {"text": "（年収の20〜40%）", "size": 24, "color": LIGHT_GRAY},
    "",
    "あなたが1人転職するだけで",
    "これだけのお金が動きます",
], CX, Inches(1.8), CW, Inches(4.5))

# Agent = not career designer
impact_slide([
    "つまり",
    "",
    "エージェントは",
    {"text": '「あなたのキャリアを設計するプロ」', "size": 28, "color": LIGHT_GRAY},
    "ではなく",
    {"text": '「あなたを転職させるプロ」です', "size": 34, "bold": True, "color": ORANGE},
    "",
    {"text": "目的が違います", "size": 30, "bold": True},
])

# Behind the scenes
simple_slide('エージェントの"もう一つの裏側"', [
    {"text": 'なぜ「3ヶ月以内の転職」を勧めるのか？', "size": 26, "bold": True},
    {"text": "→ 成功報酬の期限があるから", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": 'なぜ「同じような求人」ばかり紹介されるのか？', "size": 26, "bold": True},
    {"text": "→ 企業との契約に偏りがあるから", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": 'なぜ「深掘り」してくれないのか？', "size": 26, "bold": True},
    {"text": '→ 担当者のKPIは"紹介件数"だから', "size": 22, "color": LIGHT_GRAY},
])

# Agent merits
simple_slide("一方で、エージェントにはメリットもあります", [
    {"text": "✅ 非公開求人にアクセスできる", "size": 26},
    {"text": "✅ 書類添削・面接対策してくれる", "size": 26},
    {"text": "✅ 年収交渉を代行してくれる", "size": 26},
    {"text": "✅ 大手企業はエージェント経由が必須な場合も", "size": 26},
    "",
    "大事なのは",
    {"text": '「エージェントを"使いこなす"」こと', "size": 30, "bold": True, "color": ORANGE},
])

# Direct application
simple_slide("直接応募のメリット", [
    {"text": "エージェント経由 → 採用コスト150万", "size": 28},
    {"text": "直接応募 → 採用コスト0円", "size": 28, "bold": True, "color": ORANGE},
    "",
    "同じスキルの2人がいたら",
    {"text": "どちらを採用したいですか？", "size": 28, "bold": True},
])

# How to find jobs
simple_slide("求人の探し方はエージェントだけではない", [
    {"text": "✅ 企業の採用ページに直接応募", "size": 26},
    {"text": "✅ スカウト型サービス", "size": 26},
    {"text": "✅ 採用SNS（LinkedIn等）", "size": 26},
    {"text": "✅ 知人・先輩からの紹介", "size": 26},
    {"text": "✅ 業界イベント・勉強会", "size": 26},
    "",
    {"text": "日本には約400万社の企業があります", "size": 24, "color": LIGHT_GRAY},
    {"text": "転職サイトに載っているのは、その数%", "size": 24, "color": LIGHT_GRAY},
])

# Part 3 summary
simple_slide("ここまでのまとめ", [
    {"text": '① 年収の天井は「自分で変えられる」', "size": 26},
    {"text": '② 年齢の壁は「今動くこと」でクリアできる', "size": 26},
    {"text": '③ 逃避型転職は「キャリア設計」で防げる', "size": 26},
    {"text": '④ エージェントは「使いこなす」もの', "size": 26},
    "",
    {"text": "では、具体的にどうすればいいのか？", "size": 30, "bold": True, "color": ORANGE},
])

# =============================================================
# PART 4: How to build career
# =============================================================
part_title_slide("PART 4", '"失敗しない"\nキャリアの作り方')

# 4 steps overview
simple_slide("キャリア設計の全体像", [
    {"text": "STEP 1：自己分析（自分を知る）", "size": 28, "bold": True},
    {"text": "STEP 2：キャリアデザイン（目標を決める）", "size": 28, "bold": True},
    {"text": "STEP 3：ルート選択（道を選ぶ）", "size": 28, "bold": True},
    {"text": "STEP 4：転職対策（準備する）", "size": 28, "bold": True},
    "",
    {"text": "この順番を守ることが", "size": 26, "color": ORANGE},
    {"text": "失敗しない唯一の方法です", "size": 26, "color": ORANGE},
])

# STEP 1
impact_slide([
    {"text": "STEP 1：自己分析", "size": 28, "color": ORANGE},
    {"text": '「自分を知る」', "size": 44, "bold": True},
    "",
    '"看護師資格やスキルを取っ払って"',
    {"text": "あなたには何が残りますか？", "size": 32, "bold": True},
])

simple_slide("自己分析で掘り下げること", [
    {"text": "✅ 得意なこと（資質）", "size": 26, "bold": True},
    {"text": "　→ コミュニケーション？分析？管理？", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "✅ やりがいを感じる瞬間", "size": 26, "bold": True},
    {"text": "　→ 患者の回復？後輩の成長？業務改善？", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "✅ 性格・価値観", "size": 26, "bold": True},
    {"text": "　→ チームワーク派？個人作業派？", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "✅ 理想のライフスタイル", "size": 26, "bold": True},
    {"text": "　→ 家族との時間？経済的自立？自己実現？", "size": 22, "color": LIGHT_GRAY},
])

simple_slide("なぜ自己分析が重要か", [
    '自分の「得意」と仕事の「求めるスキル」をマッチングさせるため',
    "",
    {"text": "例：", "size": 22, "color": LIGHT_GRAY},
    {"text": "社交性が高い × 人の話を聞くのが得意", "size": 24},
    {"text": "→ コミュニケーション力 × 傾聴力", "size": 24, "color": ORANGE},
    {"text": "→ 営業職 / カウンセラー職 にマッチ", "size": 24, "color": ORANGE},
    "",
    {"text": "分析力が高い × コツコツ作業が得意", "size": 24},
    {"text": "→ データ分析 × 正確性", "size": 24, "color": ORANGE},
    {"text": "→ CRA / 品質管理 にマッチ", "size": 24, "color": ORANGE},
])

# STEP 2
impact_slide([
    {"text": "STEP 2：キャリアデザイン", "size": 28, "color": ORANGE},
    {"text": '「目標を決める」', "size": 44, "bold": True},
    "",
    "目標から逆算して",
    {"text": '今回の転職を"設計"する', "size": 32, "bold": True},
])

# Sequence strategy
simple_slide("キャリアの時間軸 ── シークエンス戦略", [
    {"text": '20代：幅広く経験を積む期間', "size": 26, "bold": True},
    {"text": '→ 企業で"ビジネスの基礎"を学ぶ', "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": '30代：専門性を深める期間', "size": 26, "bold": True},
    {"text": '→ 選んだ領域で実績を作る', "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": '40代：掛け合わせで勝負する期間', "size": 26, "bold": True},
    {"text": '→ 医療 × ビジネス × マネジメント', "size": 22, "color": LIGHT_GRAY},
])

simple_slide("20代で企業に出ることの意味", [
    {"text": '「20代はビジネスの"見習い期間"」', "size": 28, "bold": True},
    "",
    {"text": "✅ ビジネスマナー・PC・論理的思考を習得", "size": 24},
    {"text": "✅ 医療以外の業界知識を得る", "size": 24},
    {"text": "✅ 失敗しても「若さ」でリカバリーできる", "size": 24},
    {"text": '✅ 医療に戻りたくなったらいつでも戻れる', "size": 24, "bold": True, "color": ORANGE},
    "",
    {"text": 'この4番目が"保険証"の最大の価値', "size": 26, "color": ORANGE},
])

# STEP 3
impact_slide([
    {"text": "STEP 3：ルート選択", "size": 28, "color": ORANGE},
    {"text": '「道を選ぶ」', "size": 44, "bold": True},
    "",
    "医療職のキャリアルートは",
    {"text": '"臨床を続ける"だけではありません', "size": 30, "bold": True},
])

# 4 routes
simple_slide("医療職から広がるキャリアルート", [
    {"text": "ルート①：医療系企業への転職", "size": 26, "bold": True},
    {"text": "　治験、医療IT、医療機器、コンサル等", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "ルート②：事務長ルート", "size": 26, "bold": True, "color": ORANGE},
    {"text": "　医療 × マネジメントの専門職", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "ルート③：医療 × 副業", "size": 26, "bold": True},
    {"text": "　臨床を続けながら収入源を増やす", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "ルート④：ヘルスケア起業", "size": 26, "bold": True},
    {"text": "　資格と経験を活かして独立", "size": 22, "color": LIGHT_GRAY},
])

# Route 1 - Qualification as weapon
simple_slide("ルート① 医療系企業への転職", [
    '看護師の資格（経験）を活かすとは？',
    "",
    {"text": '企業においては、資格は「チケット」ではなく「武器」', "size": 26, "bold": True},
    "",
    "企業が医療資格者を評価する3つのポイント：",
    {"text": "① 患者コミュニケーション力", "size": 24},
    {"text": "② 医療者との共通言語", "size": 24},
    {"text": "③ 医療の専門知識", "size": 24},
    "",
    {"text": "業界100種類 × 職種330種類 × 企業400万社", "size": 24, "color": ORANGE},
])

# Route 2 - Jimucho
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
tx(sl, "ルート② 事務長ルート", CX, Inches(0.5), CW, Inches(0.7),
   font_size=28, color=ORANGE, bold=True, alignment=PP_ALIGN.LEFT)
accent_bar_h(sl, Inches(1.15), Inches(9.5), ORANGE)
multi_tx(sl, [
    {"text": '「医療 × マネジメント」の専門職', "size": 28, "bold": True},
    "",
    "事務長とは？",
    "→ 病院やクリニックの経営管理を担う",
    "→ 医療の現場を知りつつ、経営を回す人",
    "",
    {"text": "年収：600〜900万", "size": 26, "bold": True, "color": ORANGE},
    "需要：全国の病院・クリニックで慢性的に不足",
    "参入障壁：医療資格＋ビジネススキルの両方が必要",
    "",
    {"text": "だからこそ、医療資格者がビジネススキルを身につければ", "size": 22},
    {"text": "独占的なポジションが取れる", "size": 24, "bold": True, "color": ORANGE},
], CX, Inches(1.4), CW, Inches(5.5), font_size=22, alignment=PP_ALIGN.LEFT)

# Route 3 - Side business
simple_slide("ルート③ 医療 × 副業", [
    "臨床を続けながら収入源を増やす",
    "",
    {"text": "✅ 医療ライター（月5〜20万）", "size": 26},
    {"text": "✅ 健康相談サービス", "size": 26},
    {"text": "✅ 医療系SNS発信", "size": 26},
    {"text": "✅ 医療系教育コンテンツ制作", "size": 26},
    "",
    {"text": '「転職しない」という選択肢もある', "size": 24, "color": LIGHT_GRAY},
    {"text": 'でも「何もしない」はない', "size": 26, "bold": True, "color": ORANGE},
])

# Route 4 - Entrepreneurship
simple_slide("ルート④ ヘルスケア起業", [
    "医療の知識と経験を活かして自分のサービスを作る",
    "",
    {"text": "✅ 医療系コンサルティング", "size": 26},
    {"text": "✅ 訪問看護ステーション設立", "size": 26},
    {"text": "✅ ヘルスケアアプリ開発", "size": 26},
    {"text": "✅ 医療者向けコミュニティ運営", "size": 26},
    "",
    {"text": "ゴールデンルート：", "size": 24, "color": ORANGE},
    {"text": "20代で企業経験 → 30代で専門性 → 40代で独立", "size": 24, "bold": True, "color": ORANGE},
])

# STEP 4
impact_slide([
    {"text": "STEP 4：転職対策", "size": 28, "color": ORANGE},
    {"text": '「準備する」', "size": 44, "bold": True},
])

# Comparison table
simple_slide("転職の具体的なフロー", [
    {"text": "STEP 1　求人を探す", "size": 24},
    {"text": "STEP 2　書類作成・応募", "size": 24},
    {"text": "STEP 3　面接", "size": 24},
    {"text": "STEP 4　内定", "size": 24},
    "",
    {"text": "　　　　　　　医療機関　　　　一般企業", "size": 22, "bold": True},
    {"text": "書類　　　履歴書のみ　　　履歴書＋職務経歴書", "size": 22},
    {"text": "面接　　　1回　　　　　　2〜3回", "size": 22},
    {"text": "期間　　　3週間〜1ヶ月　2〜3ヶ月", "size": 22},
])

# Document tips
simple_slide("書類作成のポイント", [
    '医療職の経験を「企業が分かる言葉」に翻訳する',
    "",
    {"text": "プリセプター → 新人教育担当", "size": 24},
    {"text": "カンファレンス → チームミーティング", "size": 24},
    {"text": "委員会活動 → プロジェクト参画", "size": 24},
    "",
    {"text": '業務内容を書くのではなく「成果」と「工夫」を書く', "size": 24, "bold": True, "color": ORANGE},
    "",
    {"text": "✕ 採血を担当しました", "size": 22, "color": LIGHT_GRAY},
    {"text": "○ 採血の所要時間を半分に短縮する業務改善を実施", "size": 22, "color": ORANGE},
])

# Interview tips
simple_slide('面接で必ず聞かれること', [
    {"text": '「なぜ医療職から企業へ？」', "size": 32, "bold": True},
    "",
    {"text": "NG回答：", "size": 22, "color": RED_ACCENT},
    {"text": '「夜勤が嫌だから」「給料を上げたいから」', "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "OK回答：", "size": 22, "color": GREEN_CHECK},
    {"text": '「医療現場で感じた課題を', "size": 24},
    {"text": '　もっと広い視点で解決したいと思った」', "size": 24},
    "",
    {"text": "未来の目標と今回の転職が", "size": 24, "bold": True, "color": ORANGE},
    {"text": "一直線に繋がっていることが重要", "size": 24, "bold": True, "color": ORANGE},
])

# Honest statement
impact_slide([
    "ここで正直にお伝えします",
    "",
    {"text": "STEP 1（自己分析）が終わっていない人は", "size": 28},
    {"text": "STEP 4（転職対策）をやっても", "size": 28},
    {"text": "受かりません", "size": 40, "bold": True, "color": RED_ACCENT},
    "",
    {"text": '面接の「なぜ？」に答えられないからです', "size": 26},
])

# Self-analysis is hard alone
impact_slide([
    {"text": '「でも、自己分析って', "size": 32},
    {"text": '　一人でやるのは難しい…」', "size": 32},
    "",
    {"text": "その通りです", "size": 40, "bold": True, "color": ORANGE},
    "",
    "なぜなら",
    "自分のことは自分が一番見えないから",
])

# 5 things you need
simple_slide("皆さんに足りていないもの", [
    {"text": "① 自分の強みの言語化 → 自己分析", "size": 26},
    {"text": "② キャリアの目標設定 → キャリアデザイン", "size": 26},
    {"text": "③ 医療以外の仕事の知識 → ロールモデル", "size": 26},
    {"text": "④ 正しい転職の進め方 → 転職対策", "size": 26},
    {"text": "⑤ キャリアを一緒に考えるパートナー → ？", "size": 26, "bold": True, "color": ORANGE},
])

# =============================================================
# PART 5: MediCareer Introduction
# =============================================================
part_title_slide("PART 5", "メディキャリのご紹介")

# What is MediCareer
simple_slide("メディキャリとは", [
    {"text": "医療職専門の", "size": 28},
    {"text": "キャリア設計 × 転職支援サービス", "size": 32, "bold": True},
    "",
    {"text": '「転職させる」のではなく', "size": 26},
    {"text": '「キャリアを一緒に設計する」', "size": 28, "bold": True, "color": ORANGE},
    "",
    "転職しないほうがいい人には",
    '正直に「今は転職しないでください」と伝えます',
])

# Services
simple_slide("メディキャリが提供すること", [
    {"text": "① 自己分析・自己理解サポート", "size": 24, "bold": True},
    {"text": "② キャリアデザイン（目標設定から逆算）", "size": 24, "bold": True},
    {"text": "③ ルート選択サポート（企業/事務長/副業/起業）", "size": 24, "bold": True},
    {"text": "④ 転職対策（書類・面接・年収交渉）", "size": 24, "bold": True},
    {"text": "⑤ 入社後フォロー", "size": 24, "bold": True},
])

# Strengths
simple_slide("メディキャリの強み", [
    {"text": "✅ 講師が元医療資格者", "size": 26, "bold": True},
    {"text": '→ 皆さんの悩みを"経験"として理解できる', "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": '✅ 「事務長ルート」など独自のキャリアパス', "size": 26, "bold": True},
    {"text": '→ 他社にない選択肢を提案', "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": '✅ 転職だけでなく副業・起業まで対応', "size": 26, "bold": True},
    {"text": '→ 全ての選択肢をフラットに比較', "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": '✅ 転職エージェントではない', "size": 26, "bold": True},
    {"text": '→ 中立的な立場でアドバイス', "size": 22, "color": LIGHT_GRAY},
])

# Testimonials
simple_slide("卒業生の声", [
    {"text": "Aさん（28歳・元看護師）", "size": 22, "bold": True, "color": ORANGE},
    {"text": '「メディキャリで初めて"自分が何をしたいか"が見えました」', "size": 22},
    {"text": "→ 医療系IT企業 年収550万（＋120万UP）", "size": 22, "color": ORANGE},
    "",
    {"text": "Bさん（32歳・元理学療法士）", "size": 22, "bold": True, "color": ORANGE},
    {"text": '「事務長ルートという選択肢を知って希望が持てました」', "size": 22},
    {"text": "→ クリニック事務長 年収650万", "size": 22, "color": ORANGE},
])

# Free consultation CTA
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
tx(sl, 'まずは「無料面談」から', CX, Inches(0.5), CW, Inches(0.7),
   font_size=30, color=ORANGE, bold=True)
accent_bar_h(sl, Inches(1.15), Inches(9.5), ORANGE)
multi_tx(sl, [
    {"text": "無料面談でお話しすること", "size": 26, "bold": True},
    "",
    {"text": '✅ あなたのキャリアの"現在地"の整理', "size": 24},
    {"text": "✅ あなたに合ったルートの提案", "size": 24},
    {"text": "✅ 今後のスケジュール感の共有", "size": 24},
    "",
    {"text": "面談を受けたからといって", "size": 22, "color": LIGHT_GRAY},
    {"text": "入会する必要はありません", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": '「まず話を聞いてみたい」だけでOKです', "size": 26, "bold": True},
], CX, Inches(1.5), CW, Inches(5), font_size=24, alignment=PP_ALIGN.LEFT)

# Schedule
simple_slide("無料面談の日程", [
    {"text": "① 平日 10:00〜17:00 / 20:00〜22:00", "size": 28},
    {"text": "② 土曜日 10:00〜18:00", "size": 28},
    {"text": "③ 日祝 不定期開催", "size": 28},
    "",
    {"text": "この後のワークで希望日程を入力できます", "size": 24, "color": ORANGE},
])

# =============================================================
# WORK 2: Learning Record
# =============================================================
impact_slide([
    {"text": '「学びの記録」ワーク', "size": 36, "bold": True, "color": ORANGE},
    "",
    "LINEに届いている",
    "フォームを開いてください",
], bg_color=NAVY_DEEP)

simple_slide('「学びの記録」に書いていただくこと', [
    {"text": "① 今日のセミナーの満足度（10段階）", "size": 26},
    {"text": "② 最も印象に残った内容", "size": 26},
    {"text": "③ 今のキャリアの悩み", "size": 26},
    {"text": "④ 無料面談の希望日程（任意）", "size": 26},
    "",
    {"text": "記入いただいた方に本日の資料＋特典を配布します", "size": 22, "color": ORANGE},
    "",
    {"text": "※ 5分間お時間を取ります", "size": 20, "color": LIGHT_GRAY},
])

impact_slide([
    "ワーク中…",
    "",
    "入力が終わった方は",
    "少し休憩してお待ちください",
    "",
    {"text": "この後、質疑応答に移ります", "size": 24, "color": ORANGE},
], bg_color=NAVY_DEEP)

# =============================================================
# Q&A
# =============================================================
impact_slide([
    {"text": "質疑応答", "size": 44, "bold": True, "color": ORANGE},
    "",
    "いただいた質問に",
    "リアルタイムでお答えします",
])

# =============================================================
# CLOSING
# =============================================================
simple_slide("本日のまとめ", [
    {"text": '① 医療資格は"保険証"。挑戦しても戻れるから、挑戦できる', "size": 24},
    "",
    {"text": "② 年収の天井・年齢の壁・逃避型転職 ── この3つの罠を避ける", "size": 24},
    "",
    {"text": '③ エージェントは"使いこなす"もの', "size": 24},
    "",
    {"text": "④ 自己分析 → 目標設定 → ルート選択 → 対策の順番を守る", "size": 24},
    "",
    {"text": "⑤ 一人で悩まない。パートナーを見つける", "size": 24},
])

impact_slide([
    "最後にもう一度",
    "",
    {"text": '「知っている」と「やっている」は', "size": 36, "bold": True, "color": ORANGE},
    {"text": 'まったく別物です', "size": 36, "bold": True, "color": ORANGE},
    "",
    "今日の話を聞いて",
    '「勉強になった」で終わらせないでください',
    "",
    {"text": '明日からの"一歩"を今、決めてください', "size": 30, "bold": True},
])

# Final CTA
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
tx(sl, "無料面談のご案内", CX, Inches(0.5), CW, Inches(0.7),
   font_size=30, color=ORANGE, bold=True)
accent_bar_h(sl, Inches(1.15), Inches(9.5), ORANGE)
multi_tx(sl, [
    {"text": '✅ あなたの"現在地"と"次の一手"を整理', "size": 26},
    {"text": "✅ 所要時間：60分", "size": 26},
    {"text": "✅ 完全無料・入会義務なし", "size": 26},
    "",
    {"text": "面談を受けた方にプレゼント", "size": 24, "color": LIGHT_GRAY},
    {"text": '「キャリア形成ロードマップ」', "size": 28, "bold": True, "color": ORANGE},
    "",
    {"text": "LINEからお申し込みください", "size": 26, "bold": True},
], CX, Inches(1.5), CW, Inches(5), font_size=26, alignment=PP_ALIGN.LEFT)

# Thank you
sl = prs.slides.add_slide(prs.slide_layouts[6])
bg(sl, NAVY)
top_accent_line(sl)
accent_bar_h(sl, Inches(2.0), Inches(3))
multi_tx(sl, [
    "本日はご参加いただき",
    {"text": "ありがとうございました", "size": 40, "bold": True},
    "",
    "皆さんのキャリアが",
    "より豊かなものになることを",
    "心から願っています",
    "",
    {"text": "メディキャリ", "size": 24, "color": ORANGE},
], CX, Inches(2.3), CW, Inches(4.5), font_size=28)

# =============================================================
# SAVE
# =============================================================
out = "/Users/masashi/Desktop/cursor/マーケ/メディキャリ/セミナー原稿/メディキャリ_リアルセミナーv2.pptx"
prs.save(out)
print(f"Saved: {out}")
print(f"Total slides: {len(prs.slides)}")
