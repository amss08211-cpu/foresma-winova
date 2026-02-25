from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# --- Color Palette ---
BG_DARK = RGBColor(0x0D, 0x1B, 0x2A)
BG_ACCENT = RGBColor(0x1B, 0x2A, 0x4A)
TEAL = RGBColor(0x00, 0xC9, 0xA7)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GRAY = RGBColor(0xCC, 0xCC, 0xCC)
MUTED = RGBColor(0x99, 0xAA, 0xBB)
CORAL = RGBColor(0xFF, 0x6B, 0x6B)
GOLD = RGBColor(0xFF, 0xD9, 0x3D)
SOFT_WHITE = RGBColor(0xF0, 0xF4, 0xF8)


def add_bg(slide, color=BG_DARK):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_shape_bg(slide, color):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Emu(0), Emu(0),
        prs.slide_width, prs.slide_height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()


def add_accent_bar(slide, y=Inches(3.4), width=Inches(1.5)):
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(6.667) - width / 2, y,
        width, Inches(0.06)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = TEAL
    bar.line.fill.background()


def tx(slide, text, left, top, width, height,
       font_size=28, color=WHITE, bold=False, alignment=PP_ALIGN.CENTER,
       font_name="Noto Sans JP", line_spacing=1.5):
    txbox = slide.shapes.add_textbox(left, top, width, height)
    tf = txbox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    p.space_after = Pt(0)
    tf.auto_size = None
    return txbox


def multi_tx(slide, lines, left, top, width, height,
             font_size=24, color=WHITE, bold=False, alignment=PP_ALIGN.CENTER,
             line_spacing=1.6, font_name="Noto Sans JP"):
    txbox = slide.shapes.add_textbox(left, top, width, height)
    tf = txbox.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    for i, line in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        c = color
        b = bold
        sz = font_size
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
        p.space_before = Pt(int(sz * (line_spacing - 1)))
        p.space_after = Pt(0)
    return txbox


def add_notes(slide, text):
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = text


CX = Inches(1.5)
CW = Inches(10.333)
FULL_W = Inches(13.333)
FULL_H = Inches(7.5)

# =========================================================
# SLIDE 1 — Title
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
add_accent_bar(sl, y=Inches(2.2), width=Inches(2))
multi_tx(sl, [
    {"text": "15分でわかる！", "size": 22, "color": TEAL, "bold": True},
    {"text": "医療職が", "size": 44, "color": WHITE, "bold": True},
    {"text": '"自分らしいキャリア"', "size": 44, "color": TEAL, "bold": True},
    {"text": "を見つける方法", "size": 44, "color": WHITE, "bold": True},
], CX, Inches(2.5), CW, Inches(4), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 2
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "まず初めに", "size": 20, "color": MUTED},
    "",
    {"text": "あなたは5年後", "size": 40, "color": WHITE, "bold": True},
    {"text": "どんな生活をしていたいですか？", "size": 40, "color": WHITE, "bold": True},
], CX, Inches(2.0), CW, Inches(4), alignment=PP_ALIGN.CENTER)
add_notes(sl, "皆さん、本日はお忙しい中ご参加いただきありがとうございます。早速ですが、ちょっと考えてみてください。5年後、どんな生活を送っていたいですか？どんな仕事をして、どのくらいの年収で、どんな暮らしをしていたいですか？")

# =========================================================
# SLIDE 3
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "「正直、今の延長線上にしか想像できない…」", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "「このまま臨床を続けるしかないのかな」", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "「転職したいけど、医療しか知らない」", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "そう感じている方、実は多いんです", "size": 28, "color": WHITE, "bold": True},
], CX, Inches(1.5), CW, Inches(5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "もしこんなふうに感じていたとしても、全く恥ずかしいことではありません。実は当社にご相談いただく方の9割以上が、最初はまさにこの状態なんです。")

# =========================================================
# SLIDE 4
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
add_accent_bar(sl, y=Inches(3.2))
tx(sl, "実は、私自身がそうでした", CX, Inches(3.4), CW, Inches(1.5),
   font_size=40, bold=True, color=WHITE)
add_notes(sl, "私自身も医療の国家資格を持っています。臨床も研究もやってきました。でも、このまま臨床だけを続けていくことに、ずっと漠然とした不安を抱えていました。")

# =========================================================
# SLIDE 5 — Self-introduction
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "【自己紹介】", CX, Inches(0.8), CW, Inches(0.8),
   font_size=20, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "○○（名前）", "size": 36, "color": WHITE, "bold": True},
    "",
    {"text": "・元 視能訓練士（眼科の国家資格）", "size": 22, "color": LIGHT_GRAY},
    {"text": "・養成校 → 大学院（眼科疾患の研究）", "size": 22, "color": LIGHT_GRAY},
    {"text": "・医療系IT企業での勤務経験", "size": 22, "color": LIGHT_GRAY},
    {"text": "・ヘルスケアビジネスコンテスト入賞", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "→ 臨床 × ビジネス × 研究 の3軸でキャリアを構築", "size": 24, "color": TEAL, "bold": True},
], CX, Inches(1.5), CW, Inches(5), alignment=PP_ALIGN.LEFT)
add_notes(sl, "簡単に自己紹介をさせてください。私は視能訓練士という眼科の国家資格を持っています。養成校で学び、大学院で研究もしました。でも同時に、医療系のIT企業で一般企業にも勤めていました。その経験から、「医療職でも、キャリアの選択肢はもっと広い」ということを身をもって知りました。今は、医療職の皆さんのキャリアを徹底的にサポートするメディキャリというサービスを運営しています。")

# =========================================================
# SLIDE 6
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "医療職って", "size": 36, "color": LIGHT_GRAY},
    {"text": "高校生の時に", "size": 44, "color": WHITE, "bold": True},
    {"text": "人生が決まってしまう", "size": 44, "color": CORAL, "bold": True},
], CX, Inches(2.2), CW, Inches(3.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "皆さん、考えてみてください。高校生の時に「医療職になろう」と決めて、養成校に入り、国家試験を受けて、そのまま病院やクリニックに就職する。一般の大学生のように「どの業界に行こうかな」「どの職種が向いてるかな」と考える機会が、ほぼなかったんです。")

# =========================================================
# SLIDE 7
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "高校 → 養成校 → 国試 → 病院", "size": 32, "color": TEAL, "bold": True},
    "",
    {"text": "ずっとレールの上を走ってきた", "size": 34, "color": WHITE, "bold": True},
    "",
    {"text": "就活も、自己分析も、業界研究も", "size": 26, "color": LIGHT_GRAY},
    {"text": "経験したことがない", "size": 30, "color": CORAL, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "一般企業に行った同級生は、大学3年で就活を始めて、何十社もエントリーして、自己分析をして、面接で落ちて、悔しい思いをしながら成長していくんですね。でも医療職の皆さんは、そのプロセスを一切経験していない。これが後から大きな差になってくるんです。")

# =========================================================
# SLIDE 8
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "だから", "size": 26, "color": MUTED},
    {"text": "「自分が何をしたいのか」", "size": 36, "color": WHITE, "bold": True},
    {"text": "「何ができるのか」", "size": 36, "color": WHITE, "bold": True},
    {"text": "考えたことすらない", "size": 36, "color": WHITE, "bold": True},
    "",
    {"text": "それは当然のことです", "size": 28, "color": TEAL, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "でもこれ、皆さんが悪いわけじゃないんです。そういう仕組みの中で生きてきたから当然なんです。大事なのは、今この瞬間に「気づいた」ということなんですね。")

# =========================================================
# SLIDE 9
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "「転職」が頭をよぎっても…", CX, Inches(3.0), CW, Inches(1.5),
   font_size=40, bold=True, color=WHITE)

# =========================================================
# SLIDE 10
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "✕  何をすればいいかわからない", "size": 26, "color": CORAL},
    {"text": "✕  周りに相談できる人がいない", "size": 26, "color": CORAL},
    {"text": "✕  同僚も先輩も全員医療職", "size": 26, "color": CORAL},
    {"text": "✕  「3年は続けろ」と言われる", "size": 26, "color": CORAL},
    "",
    {"text": "結局、何も変わらないまま", "size": 30, "color": WHITE, "bold": True},
    {"text": "気づけば \"もう1年\" が過ぎていく", "size": 30, "color": WHITE, "bold": True},
], CX, Inches(1.5), CW, Inches(5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "当社にご相談いただくほとんどの方がおっしゃるのが、「何をしたらいいかわからない」ということ。周りに聞いても全員医療職だから、一般企業のことは誰も教えてくれない。「3年は続けた方がいい」と言われて、動けなくなる。")

# =========================================================
# SLIDE 11
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "でも、安心してください", "size": 28, "color": TEAL, "bold": True},
    "",
    {"text": "この講座が", "size": 34, "color": WHITE, "bold": True},
    {"text": "今まさに悩んでいる皆さんの", "size": 34, "color": WHITE, "bold": True},
    {"text": "「最初の一歩」になれば嬉しいです", "size": 34, "color": WHITE, "bold": True},
], CX, Inches(2.0), CW, Inches(4), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 12 — Agenda
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "本講座の流れ", CX, Inches(1.0), CW, Inches(0.8),
   font_size=22, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "①  医療職のキャリアに潜む \"3つの落とし穴\"", "size": 30, "color": WHITE, "bold": True},
    "",
    {"text": "②  転職サイト・エージェントだけでは", "size": 30, "color": WHITE, "bold": True},
    {"text": "    失敗する理由", "size": 30, "color": WHITE, "bold": True},
    "",
    {"text": "③  医療職が \"失敗しないキャリア\" を", "size": 30, "color": WHITE, "bold": True},
    {"text": "    手に入れる方法", "size": 30, "color": WHITE, "bold": True},
], CX, Inches(2.0), CW, Inches(4.5), alignment=PP_ALIGN.LEFT)

# =========================================================
# SLIDE 13 — Goal
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "【セミナーのゴール】", CX, Inches(1.8), CW, Inches(0.8),
   font_size=22, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "「自分に合ったキャリアの見つけ方」と", "size": 34, "color": WHITE, "bold": True},
    {"text": "「今すぐやるべきこと」が", "size": 34, "color": WHITE, "bold": True},
    {"text": "ハッキリとわかっている状態", "size": 36, "color": TEAL, "bold": True},
], CX, Inches(2.8), CW, Inches(3), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 14 — Section 1 title
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, BG_ACCENT)
tx(sl, "①", CX, Inches(2.0), CW, Inches(1),
   font_size=48, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "医療職のキャリアに潜む", "size": 38, "color": WHITE, "bold": True},
    {"text": '"3つの落とし穴"', "size": 42, "color": CORAL, "bold": True},
], CX, Inches(3.2), CW, Inches(2.5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 15 — Pitfall 1 title
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "落とし穴 ①", CX, Inches(2.2), CW, Inches(0.8),
   font_size=24, color=TEAL, bold=True)
tx(sl, "年収に \"天井\" がある", CX, Inches(3.2), CW, Inches(1.2),
   font_size=44, bold=True, color=WHITE)

# =========================================================
# SLIDE 16
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "理学療法士の場合", CX, Inches(0.8), CW, Inches(0.8),
   font_size=20, color=MUTED, bold=True)
multi_tx(sl, [
    {"text": "1単位 ＝ 20分 ＝ 約1,800円", "size": 30, "color": LIGHT_GRAY},
    {"text": "↓", "size": 28, "color": MUTED},
    {"text": "1時間の売上 ≒ 約5,000円", "size": 30, "color": LIGHT_GRAY},
    {"text": "↓", "size": 28, "color": MUTED},
    {"text": "どれだけ頑張っても", "size": 32, "color": WHITE, "bold": True},
    {"text": "売上の上限が \"制度\" で決まっている", "size": 34, "color": CORAL, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "これ、ご存じの方も多いと思うんですが、リハ職の場合、1単位あたりの診療報酬が決まっています。つまり、どんなに腕が良くても、どれだけ患者さんに感謝されても、1時間に生み出せる売上は約5,000円。これは制度で決まっているので、個人の努力では変えられないんです。")

# =========================================================
# SLIDE 17
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "結果として…", CX, Inches(1.0), CW, Inches(0.8),
   font_size=22, color=MUTED)
multi_tx(sl, [
    {"text": "PT・OTの平均年収：約350〜430万円", "size": 32, "color": LIGHT_GRAY},
    "",
    {"text": "10年働いても、20年働いても", "size": 34, "color": WHITE, "bold": True},
    {"text": "年収はほとんど上がらない", "size": 38, "color": CORAL, "bold": True},
], CX, Inches(2.2), CW, Inches(3.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "実際のデータを見ると、PT・OTの平均年収は350万〜430万円あたりで、ほぼ横ばいです。20代で300万、10年後の30代でも400万ちょっと。20年働いて30万円しか上がらないというケースも珍しくありません。一般企業だと30歳で500万、40歳で700万も普通にある世界なのに、です。")

# =========================================================
# SLIDE 18
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "一般企業の場合", CX, Inches(1.0), CW, Inches(0.8),
   font_size=22, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "商品が良くなれば → 値上げできる", "size": 28, "color": LIGHT_GRAY},
    {"text": "会社の業績が上がれば → 給料が上がる", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "「頑張り」が年収に反映される", "size": 34, "color": WHITE, "bold": True},
    "",
    {"text": "医療職にはこの仕組みがない", "size": 30, "color": CORAL, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "一般企業って、自分の成果が会社の売上に直結するので、成長すればするほど年収が上がっていくんですね。医療職は制度の中で働いているので、この仕組みがそもそもないんです。")

# =========================================================
# SLIDE 19 — Pitfall 2 title
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "落とし穴 ②", CX, Inches(2.2), CW, Inches(0.8),
   font_size=24, color=TEAL, bold=True)
tx(sl, "「3年は続けろ」の罠", CX, Inches(3.2), CW, Inches(1.2),
   font_size=44, bold=True, color=WHITE)

# =========================================================
# SLIDE 20
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "「まだ1年目でしょ？」", "size": 30, "color": LIGHT_GRAY},
    {"text": "「石の上にも3年だよ」", "size": 30, "color": LIGHT_GRAY},
    {"text": "「まずは臨床をしっかりやりなさい」", "size": 30, "color": LIGHT_GRAY},
    "",
    {"text": "↑ よく言われませんか？", "size": 28, "color": WHITE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "先輩や教授からこう言われた方、多いんじゃないでしょうか。実は、当社に相談に来てくれる方の大半がこの言葉に縛られています。")

# =========================================================
# SLIDE 21
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "でも、知っていますか？", "size": 28, "color": MUTED},
    "",
    {"text": "一般企業への未経験転職は", "size": 34, "color": WHITE, "bold": True},
    {"text": "26歳前後を境に", "size": 40, "color": CORAL, "bold": True},
    {"text": "急激に難しくなる", "size": 40, "color": CORAL, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "実はこれ、一般企業の採用市場の現実なんですが、未経験での転職は26歳前後が一つの大きな壁になります。書類選考の通過率がガクッと下がるんですね。")

# =========================================================
# SLIDE 22
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "企業の採用担当の本音", CX, Inches(1.0), CW, Inches(0.8),
   font_size=22, color=MUTED)
multi_tx(sl, [
    {"text": "「22歳の未経験」 と 「28歳の未経験」", "size": 32, "color": LIGHT_GRAY},
    "",
    {"text": "どちらを採用したいですか？", "size": 36, "color": WHITE, "bold": True},
    "",
    {"text": "→ 答えは明白です", "size": 30, "color": TEAL, "bold": True},
], CX, Inches(2.0), CW, Inches(4), alignment=PP_ALIGN.CENTER)
add_notes(sl, "採用する企業側から見ると、同じ未経験であれば、22歳と28歳なら22歳を採りますよね。吸収力があって、伸びしろがある。これが企業の現実です。つまり、「3年頑張った後に考えよう」では、最も動けるはずの時間を失ってしまう可能性があるんです。")

# =========================================================
# SLIDE 23
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "3年待つ → 25〜26歳", "size": 28, "color": LIGHT_GRAY},
    {"text": "5年待つ → 27〜28歳", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "一般企業への扉が", "size": 36, "color": WHITE, "bold": True},
    {"text": "どんどん閉じていく", "size": 36, "color": CORAL, "bold": True},
    "",
    {"text": "「石の上にも3年」は", "size": 26, "color": MUTED},
    {"text": "医療職のキャリアにおいて", "size": 26, "color": MUTED},
    {"text": "最大の落とし穴かもしれません", "size": 30, "color": WHITE, "bold": True},
], CX, Inches(1.2), CW, Inches(5.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "もちろん臨床経験は大切です。でも、臨床3年やって一般企業に行こうとした時に、その3年が企業で評価されるかというと、そうではないんです。なぜなら、ビジネスの基礎力がゼロのままだから。むしろ年齢だけ上がって不利になってしまう。")

# =========================================================
# SLIDE 24 — Pitfall 3 title
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "落とし穴 ③", CX, Inches(2.0), CW, Inches(0.8),
   font_size=24, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "「転職＝病院を変えること」", "size": 40, "color": WHITE, "bold": True},
    {"text": "という思い込み", "size": 40, "color": WHITE, "bold": True},
], CX, Inches(3.2), CW, Inches(2), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 25
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "医療職の \"転職\"", CX, Inches(0.8), CW, Inches(0.8),
   font_size=22, color=MUTED)
multi_tx(sl, [
    {"text": "A病院 → B病院", "size": 32, "color": LIGHT_GRAY},
    {"text": "B病院 → Cクリニック", "size": 32, "color": LIGHT_GRAY},
    "",
    {"text": "仕事内容は変わらない", "size": 28, "color": CORAL},
    {"text": "年収もほぼ変わらない", "size": 28, "color": CORAL},
    {"text": "根本的な問題は解決しない", "size": 32, "color": WHITE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "医療職の方が「転職しよう」と思うと、だいたいA病院からB病院に移るだけなんですね。でもそれって、やってる仕事は同じだし、年収もほぼ同じ。「人間関係が嫌だ」「給料が安い」で転職しても、次の病院で同じ不満が出てくる。これ、まさに逃げの転職で、繰り返してしまうんです。")

# =========================================================
# SLIDE 26
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "「環境を変えたくて転職」", "size": 28, "color": LIGHT_GRAY},
    {"text": "「給料が上がらなくて転職」", "size": 28, "color": LIGHT_GRAY},
    {"text": "「人間関係が嫌で転職」", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "↓", "size": 28, "color": MUTED},
    "",
    {"text": '"逃げの転職" は繰り返す', "size": 36, "color": CORAL, "bold": True},
    {"text": "ずっと同じ悩みを抱え続ける", "size": 30, "color": WHITE, "bold": True},
], CX, Inches(1.2), CW, Inches(5.5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 27
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "あなたのキャリア、こうなっていませんか？", "size": 30, "color": WHITE, "bold": True},
    "",
    "",
    {"text": "土台がない積み木の上に", "size": 32, "color": LIGHT_GRAY},
    {"text": "何を積んでも崩れる", "size": 36, "color": CORAL, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "転職って、積み木に例えるとわかりやすいんです。土台がグラついている状態で、その上に何を乗せても崩れますよね。今の職場が嫌だからって別の病院に移る。でも土台ーー自分が何を大事にしたいのか、どこに向かいたいのかーーが決まっていなければ、またすぐ崩れるんです。")

# =========================================================
# SLIDE 28 — Summary of 3 pitfalls
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "まとめ：3つの落とし穴", CX, Inches(0.8), CW, Inches(0.8),
   font_size=22, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "①  年収に制度上の天井がある", "size": 28, "color": LIGHT_GRAY},
    {"text": "②  「3年待つ」うちに転職の扉が閉じる", "size": 28, "color": LIGHT_GRAY},
    {"text": "③  病院間の転職では根本解決しない", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "でも、大丈夫です", "size": 34, "color": TEAL, "bold": True},
    {"text": "知っていれば、対策ができます", "size": 34, "color": WHITE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 29
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "大事なのは――", "size": 26, "color": MUTED},
    "",
    {"text": "「本当は何を大事にしたいのか」", "size": 32, "color": WHITE, "bold": True},
    {"text": "「自分の強みや弱み」", "size": 32, "color": WHITE, "bold": True},
    "",
    {"text": "をしっかりと考え", "size": 28, "color": LIGHT_GRAY},
    {"text": "キャリアの \"土台\" をつくること", "size": 36, "color": TEAL, "bold": True},
], CX, Inches(1.5), CW, Inches(5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 30
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "でも", "size": 26, "color": MUTED},
    {"text": "「自分の市場価値は有限」", "size": 36, "color": WHITE, "bold": True},
    {"text": "ということだけは忘れないでください", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "今日この時点から、何かを始めてください", "size": 32, "color": TEAL, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "先ほどお伝えした26歳の壁のように、年齢が上がるほど選択肢は狭まっていきます。「いつかやろう」では間に合わない可能性がある。だからこそ、今日この講座を聞いたこの瞬間から、何かを始めてほしいんです。")

# =========================================================
# SLIDE 31 — Section 2 title
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, BG_ACCENT)
tx(sl, "②", CX, Inches(2.0), CW, Inches(1),
   font_size=48, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "転職サイト・エージェントだけでは", "size": 36, "color": WHITE, "bold": True},
    {"text": "失敗する理由", "size": 42, "color": CORAL, "bold": True},
], CX, Inches(3.2), CW, Inches(2.5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 32
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "「転職しよう」と思ったとき", "size": 34, "color": WHITE, "bold": True},
    {"text": "皆さんは何をしますか？", "size": 34, "color": WHITE, "bold": True},
], CX, Inches(2.5), CW, Inches(3), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 33
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "転職サイトに登録", "size": 34, "color": LIGHT_GRAY},
    {"text": "エージェントに相談", "size": 34, "color": LIGHT_GRAY},
    "",
    {"text": "↑ ほとんどの方がこれだと思います", "size": 24, "color": MUTED},
    "",
    {"text": "でもちょっと待ってください", "size": 36, "color": WHITE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 34
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "転職サイト・エージェントの仕組み", CX, Inches(1.0), CW, Inches(0.8),
   font_size=22, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "皆さんの転職1件 ＝", "size": 30, "color": LIGHT_GRAY},
    {"text": "手数料 100〜200万円", "size": 44, "color": CORAL, "bold": True},
    "",
    {"text": "あなた → 転職先 ← エージェント ← 手数料", "size": 24, "color": MUTED},
], CX, Inches(2.2), CW, Inches(3.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "転職サイトやエージェントは、皆さんを転職させることで転職先から手数料をもらっています。大体年収の20〜35％。つまり年収400万で転職したら、100万〜150万の手数料が発生する。これ、悪いことではないんですが、この仕組みを知っておくことがすごく大事なんです。")

# =========================================================
# SLIDE 35
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "つまり…", "size": 24, "color": MUTED},
    "",
    {"text": "あなたが転職すればするほど", "size": 30, "color": LIGHT_GRAY},
    {"text": "エージェントは儲かる", "size": 34, "color": WHITE, "bold": True},
    "",
    {"text": "あなたがまた転職に失敗しても", "size": 30, "color": LIGHT_GRAY},
    {"text": "また手数料が入る", "size": 34, "color": CORAL, "bold": True},
], CX, Inches(1.5), CW, Inches(5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "極端な話、皆さんがA社に転職して、合わなくてまたB社に転職する。その度にエージェントには手数料が入る。つまり、皆さんが失敗を繰り返してくれた方が、ビジネスとしては儲かるんですね。")

# =========================================================
# SLIDE 36
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "さらに問題なのは…", "size": 24, "color": MUTED},
    "",
    {"text": "エージェントは", "size": 30, "color": LIGHT_GRAY},
    {"text": "あなたの人生を最優先にはしてくれない", "size": 34, "color": CORAL, "bold": True},
    {"text": "ことが多い", "size": 30, "color": LIGHT_GRAY},
    "",
    {"text": "手数料が高い転職先を", "size": 28, "color": WHITE},
    {"text": "推奨されるケースがほとんど", "size": 28, "color": WHITE},
], CX, Inches(1.3), CW, Inches(5.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "全てのエージェントがそうだとは言いません。でも、ただ希望条件を聞いて、求人をマッチングするだけのエージェントが圧倒的に多い。「あなたが5年後どうなりたいか」を本気で考えてくれるエージェントは、ほんの一握りです。")

# =========================================================
# SLIDE 37
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "特に医療職の場合…", CX, Inches(1.0), CW, Inches(0.8),
   font_size=22, color=MUTED)
multi_tx(sl, [
    {"text": "✕  医療業界のことしか知らない担当者が多い", "size": 28, "color": CORAL},
    "",
    {"text": "✕  一般企業への転職ノウハウがない", "size": 28, "color": CORAL},
    "",
    {"text": '✕  「またクリニック紹介しときますね」で終わる', "size": 28, "color": CORAL},
], CX, Inches(2.0), CW, Inches(4), alignment=PP_ALIGN.LEFT)
add_notes(sl, "医療系の転職サイトって、基本的に病院→病院の転職しか扱っていないんですよね。一般企業の求人なんてほぼない。だから「一般企業に興味があります」と言っても、対応できないんです。")

# =========================================================
# SLIDE 38
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "もう一つ、知っておいてほしいこと", CX, Inches(0.8), CW, Inches(0.8),
   font_size=22, color=MUTED)
multi_tx(sl, [
    {"text": "一般企業に応募する場合", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "エージェント経由 → 採用コスト150万", "size": 28, "color": CORAL},
    {"text": "直接応募 → 採用コスト 0円", "size": 28, "color": TEAL},
    "",
    {"text": "企業はどちらを採用したいですか？", "size": 34, "color": WHITE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "これ、採用する企業側の立場で考えてみてください。全く同じスキル・同じ年齢の人が2人いて、1人はエージェント経由で150万かかる、もう1人は直接応募でコストゼロ。当然、直接応募の方が採用ハードルは低いんです。もちろんエージェントにしかない求人もありますが、この仕組みは知っておくべきです。")

# =========================================================
# SLIDE 39
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "でも、一番の問題は…", "size": 24, "color": MUTED},
    "",
    {"text": "土台ができていないのに", "size": 34, "color": WHITE, "bold": True},
    {"text": "転職活動を始めてしまうこと", "size": 34, "color": CORAL, "bold": True},
    "",
    {"text": "自分が何をしたいかわからないまま", "size": 26, "color": LIGHT_GRAY},
    {"text": "エージェントに言われるがまま転職", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "→ また失敗 → また転職 → …", "size": 28, "color": MUTED},
], CX, Inches(1.3), CW, Inches(5.5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 40
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": 'エージェントは "道具" です', "size": 34, "color": WHITE, "bold": True},
    "",
    {"text": "自分のキャリアの土台を作った上で", "size": 28, "color": LIGHT_GRAY},
    {"text": '"使いこなす側" になる必要がある', "size": 32, "color": TEAL, "bold": True},
    "",
    {"text": "使われる側になってはいけない", "size": 28, "color": CORAL},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 41
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "だからこそ", "size": 28, "color": MUTED},
    {"text": "まずは", "size": 28, "color": MUTED},
    "",
    {"text": "「キャリアの土台づくり」", "size": 42, "color": TEAL, "bold": True},
    "",
    {"text": "から始めませんか？", "size": 34, "color": WHITE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 42
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
add_accent_bar(sl, y=Inches(2.8))
multi_tx(sl, [
    {"text": "もう1人で悩まないでください", "size": 36, "color": WHITE, "bold": True},
    "",
    {"text": "医療職のキャリアを知り尽くした", "size": 28, "color": LIGHT_GRAY},
    {"text": "プロに相談するところから始めましょう", "size": 28, "color": LIGHT_GRAY},
], CX, Inches(3.1), CW, Inches(4), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 43 — Mid CTA
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, RGBColor(0x00, 0x3D, 0x33))
multi_tx(sl, [
    {"text": "メディキャリでは", "size": 24, "color": LIGHT_GRAY},
    {"text": "今回ご参加いただいた方限定で", "size": 24, "color": LIGHT_GRAY},
    "",
    {"text": '"あなたに合ったキャリア" を見つけるための', "size": 30, "color": WHITE, "bold": True},
    {"text": "マンツーマン・キャリア面談を", "size": 34, "color": TEAL, "bold": True},
    {"text": "無料でご提供しています", "size": 34, "color": TEAL, "bold": True},
    "",
    {"text": "ご興味のある方は", "size": 22, "color": LIGHT_GRAY},
    {"text": "お手元の公式LINEからお申し込みください", "size": 24, "color": WHITE, "bold": True},
], CX, Inches(1.2), CW, Inches(5.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "ここで一旦ご案内です。今回セミナーにご参加いただいた方限定で、無料のマンツーマンキャリア面談を実施しています。医療職から一般企業に転職した経験者が、1対1で皆さんのキャリアのお悩みに答えます。気になる方はぜひ、お手元の公式LINEからお申し込みください。では、続きをお話しします。")

# =========================================================
# SLIDE 44 — Section 3 title
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, BG_ACCENT)
tx(sl, "③", CX, Inches(2.0), CW, Inches(1),
   font_size=48, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "医療職が", "size": 36, "color": WHITE, "bold": True},
    {"text": '"失敗しないキャリア" を手に入れる方法', "size": 38, "color": TEAL, "bold": True},
], CX, Inches(3.2), CW, Inches(2.5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 45
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "結論から言います", "size": 24, "color": MUTED},
    "",
    {"text": "キャリアの土台づくり ＝ 自己分析", "size": 36, "color": TEAL, "bold": True},
    "",
    {"text": "「自分の強み・弱み」", "size": 28, "color": LIGHT_GRAY},
    {"text": "「本当は何を大事にしたいのか」", "size": 28, "color": LIGHT_GRAY},
    {"text": "「5年後、どうなっていたいのか」", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "これを言語化するところから始まります", "size": 28, "color": WHITE, "bold": True},
], CX, Inches(1.0), CW, Inches(5.5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 46
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "でも正直、自己分析だけじゃ足りない", "size": 34, "color": WHITE, "bold": True},
    "",
    {"text": "医療職が一般企業に行くためには", "size": 28, "color": LIGHT_GRAY},
    {"text": "もっとやるべきことがあります", "size": 30, "color": CORAL, "bold": True},
], CX, Inches(2.2), CW, Inches(3.5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 47
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "医療職が一般企業に行くために必要なこと", CX, Inches(0.8), CW, Inches(0.8),
   font_size=22, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "✔  自己分析（価値観・強み・弱みの言語化）", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "✔  業界・職種研究（選択肢を知る）", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "✔  ビジネス基礎力（話し方・メール・PC）", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "✔  書類対策（職務経歴書をビジネス言語に翻訳）", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "✔  面接対策（経験を企業に \"刺さる\" 形で伝える）", "size": 26, "color": LIGHT_GRAY},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.LEFT)
add_notes(sl, "一般企業に転職する場合、自己分析だけでは足りません。そもそもどんな業界・職種があるのかを知らないと選べない。ビジネスの基礎力、例えば結論から話すとか、端的に伝えるといった基本スキルも必要。さらに、職務経歴書を企業の採用担当に伝わる言葉で書き直さないといけない。面接も病院の面接とは全く違って、2〜3回あるのが普通です。")

# =========================================================
# SLIDE 48
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "しかも、一般企業の転職は", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "10社応募して、1〜2社受かれば上出来", "size": 34, "color": WHITE, "bold": True},
    "",
    {"text": "対策なしだと", "size": 26, "color": MUTED},
    {"text": "60社応募しても書類すら通らない", "size": 30, "color": CORAL, "bold": True},
    "",
    {"text": "医療と一般企業の転職は", "size": 26, "color": LIGHT_GRAY},
    {"text": "全く別のゲームです", "size": 32, "color": WHITE, "bold": True},
], CX, Inches(1.2), CW, Inches(5.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "医療職の転職だと、ほぼ落ちることはないですよね。人手不足なので。でも一般企業は全然違います。10社出して1〜2社内定もらえたら上出来。何の対策もなく応募したら、60〜70社出しても全敗ということもあります。")

# =========================================================
# SLIDE 49
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "とはいえ", CX, Inches(2.5), CW, Inches(1),
   font_size=28, color=MUTED)
tx(sl, "1人でやるのはオススメしません", CX, Inches(3.3), CW, Inches(1.2),
   font_size=40, bold=True, color=WHITE)

# =========================================================
# SLIDE 50
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "なぜかわかりますか？", CX, Inches(3.0), CW, Inches(1.2),
   font_size=40, bold=True, color=WHITE)

# =========================================================
# SLIDE 51
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "挫折する人がとても多いからです", CX, Inches(1.0), CW, Inches(1),
   font_size=36, bold=True, color=CORAL)
multi_tx(sl, [
    {"text": "・何から手をつけていいかわからず挫折", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "・弱みばかり目について自信をなくし挫折", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "・周りに相談相手がいなくて孤独で挫折", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "・仕事をしながらだと時間がなくて挫折", "size": 26, "color": LIGHT_GRAY},
], CX, Inches(2.5), CW, Inches(4.5), alignment=PP_ALIGN.LEFT)

# =========================================================
# SLIDE 52
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "しかも、相談相手を間違えると逆効果", CX, Inches(0.8), CW, Inches(0.8),
   font_size=24, color=MUTED)
multi_tx(sl, [
    {"text": '✕  同僚 → 「辞めない方がいいよ」', "size": 28, "color": CORAL},
    "",
    {"text": '✕  先輩 → 「3年は頑張れ」', "size": 28, "color": CORAL},
    "",
    {"text": '✕  家族 → 「せっかく資格取ったのに」', "size": 28, "color": CORAL},
    "",
    {"text": '✕  エージェント → 「この病院どうですか？」', "size": 28, "color": CORAL},
], CX, Inches(2.0), CW, Inches(4.5), alignment=PP_ALIGN.LEFT)
add_notes(sl, "同僚に相談しても「やめない方がいいよ」と言われる。先輩は「3年は頑張れ」。家族は「せっかく資格取ったのに」。エージェントは「じゃあこの病院どうですか？」。誰も、本当の意味で皆さんのキャリアに向き合ってくれないんですね。")

# =========================================================
# SLIDE 53
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "だからこそ", "size": 24, "color": MUTED},
    "",
    {"text": "医療職から一般企業への転職を", "size": 30, "color": WHITE, "bold": True},
    {"text": "知り尽くしたプロと一緒に", "size": 34, "color": TEAL, "bold": True},
    "",
    {"text": "「自分の強みや弱み」", "size": 26, "color": LIGHT_GRAY},
    {"text": "「本当は何を大事にしたいのか」", "size": 26, "color": LIGHT_GRAY},
    {"text": "「どの業界・職種に向いているか」", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "を考えることが最善の方法です", "size": 28, "color": WHITE, "bold": True},
], CX, Inches(1.0), CW, Inches(5.5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 54
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "ここで皆さんに", "size": 30, "color": LIGHT_GRAY},
    {"text": "一つ、大事なことをお伝えします", "size": 36, "color": WHITE, "bold": True},
], CX, Inches(2.5), CW, Inches(3), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 55 — Insurance card
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "医療の国家資格は", "size": 30, "color": LIGHT_GRAY},
    {"text": '"最強の保険" です', "size": 44, "color": GOLD, "bold": True},
    "",
    {"text": "どこに行っても", "size": 28, "color": WHITE},
    {"text": "年収300〜400万は絶対に稼げる", "size": 32, "color": WHITE, "bold": True},
    "",
    {"text": "このカードを持っている人は", "size": 26, "color": MUTED},
    {"text": "世の中にほとんどいません", "size": 26, "color": MUTED},
], CX, Inches(1.3), CW, Inches(5.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "これ、当社が一番お伝えしたいことの一つなんですが、皆さんの国家資格って、実は「最強の保険」なんです。全国どこに行っても、すぐに年収300〜400万で雇ってもらえる。これ、普通の人には絶対にないカードなんですよ。だから、一般企業に挑戦して、もし合わなかったら戻ればいい。このカードがある限り、皆さんは「失敗しない」んです。")

# =========================================================
# SLIDE 56
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "つまり", CX, Inches(0.8), CW, Inches(0.8),
   font_size=22, color=MUTED)
multi_tx(sl, [
    {"text": "一般企業に挑戦 → 合わなかったら戻れる", "size": 26, "color": LIGHT_GRAY},
    {"text": "ビジネススキル + 医療資格 → 事務長ルートも開ける", "size": 26, "color": LIGHT_GRAY},
    {"text": "年齢が若い今 → 最も選択肢が広い", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": '"今しかできないこと" を、今やる', "size": 36, "color": TEAL, "bold": True},
    {"text": "それが最善の戦略です", "size": 30, "color": WHITE, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "一般企業にチャレンジできるのは20代のうちだけ。でも医療職に戻れるカードはずっと持っている。しかも一般企業でビジネスを学んでから医療に戻ると、「事務長」として年収600〜700万も目指せるようになる。つまり、今動くことにリスクはほとんどなくて、動かないことの方がリスクなんです。")

# =========================================================
# SLIDE 57 — 事務長ルート
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "事務長ルートとは？", CX, Inches(0.8), CW, Inches(0.8),
   font_size=24, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "医療資格 ＋ ビジネススキル ＝ 事務長", "size": 30, "color": WHITE, "bold": True},
    "",
    {"text": "PT/OTの年収上限：約400〜500万円", "size": 26, "color": LIGHT_GRAY},
    {"text": "＋ 事務長としての管理業務", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "＝ 年収600〜700万円も可能", "size": 36, "color": GOLD, "bold": True},
    "",
    {"text": "ドクターと対等に話せる存在になる", "size": 28, "color": TEAL, "bold": True},
], CX, Inches(1.5), CW, Inches(5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "事務長って何？と思われた方もいると思うんですが、クリニックの経営を支えるポジションなんですね。通常、院長はドクターで、その右腕として事務長がいる。採用、広告、経営戦略…これができるPTって、実はものすごく価値が高い。普通なら事務長を別に雇うところ、PTの仕事も事務長もできる人がいたら、人件費が浮くわけですから、その分を年収に還元してもらえるんです。")

# =========================================================
# SLIDE 58
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "まとめると", CX, Inches(0.5), CW, Inches(0.8),
   font_size=22, color=MUTED)
multi_tx(sl, [
    {"text": "20代 → 一般企業でビジネススキルを身につける", "size": 26, "color": WHITE, "bold": True},
    "",
    {"text": "30代 → 選択肢が広がる", "size": 26, "color": TEAL, "bold": True},
    {"text": "  ・企業でそのままキャリアアップ", "size": 22, "color": LIGHT_GRAY},
    {"text": "  ・事務長として医療に復帰", "size": 22, "color": LIGHT_GRAY},
    {"text": "  ・訪問リハステーション開業", "size": 22, "color": LIGHT_GRAY},
    {"text": "  ・副業×本業のハイブリッド", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "順番が大事なんです", "size": 36, "color": WHITE, "bold": True},
], CX, Inches(1.5), CW, Inches(5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "キャリアは順番が大事です。20代でビジネススキルを身につけておけば、30代で選択肢が一気に広がる。企業にいてもいいし、事務長として戻ってもいい。自分でリハステーションを開業することだってできる。逆に、30代で一般企業に行こうとしても、もう扉は閉じてしまっている。だから「今」なんです。")

# =========================================================
# SLIDE 59
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "でも", "size": 24, "color": MUTED},
    {"text": "この土台づくりを", "size": 30, "color": LIGHT_GRAY},
    {"text": "自分1人でやるのは", "size": 36, "color": WHITE, "bold": True},
    {"text": "本当にオススメしません", "size": 36, "color": CORAL, "bold": True},
    "",
    {"text": "パーソナルトレーナーなしで", "size": 26, "color": MUTED},
    {"text": "ダイエットするのと同じです", "size": 26, "color": MUTED},
], CX, Inches(1.5), CW, Inches(5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "筋トレやダイエット、自分でやろうとして挫折した経験ありませんか？パーソナルトレーナーをつけると結果が出やすいですよね。キャリアも同じなんです。しかもキャリアは年収に直結するので、筋トレ以上にプロに頼るべきだと思っています。")

# =========================================================
# SLIDE 60
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
add_accent_bar(sl, y=Inches(2.2), width=Inches(2))
multi_tx(sl, [
    {"text": "失敗しないキャリアを手に入れるには", "size": 28, "color": LIGHT_GRAY},
    "",
    {"text": "医療職の現場もビジネスの世界も", "size": 32, "color": WHITE, "bold": True},
    {"text": "両方知っているプロと一緒に", "size": 32, "color": TEAL, "bold": True},
    "",
    {"text": "あなただけのキャリアを", "size": 28, "color": LIGHT_GRAY},
    {"text": "設計していくことが", "size": 28, "color": LIGHT_GRAY},
    {"text": "一番の近道です", "size": 34, "color": WHITE, "bold": True},
], CX, Inches(2.5), CW, Inches(4), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 61 — MediCareer intro
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, BG_ACCENT)
multi_tx(sl, [
    {"text": "この講座を提供する", "size": 26, "color": LIGHT_GRAY},
    {"text": "「メディキャリ」について", "size": 40, "color": TEAL, "bold": True},
    {"text": "もう少しだけお話しさせてください", "size": 26, "color": LIGHT_GRAY},
], CX, Inches(2.5), CW, Inches(3), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 62
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "メディキャリとは", CX, Inches(0.8), CW, Inches(0.8),
   font_size=22, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "医療職専門のキャリアコーチングサービス", "size": 32, "color": WHITE, "bold": True},
    "",
    {"text": "お客様の人生だけを考えた", "size": 26, "color": LIGHT_GRAY},
    {"text": "「失敗しないキャリア設計」と", "size": 26, "color": LIGHT_GRAY},
    {"text": "「一般企業への転職サポート」を", "size": 26, "color": LIGHT_GRAY},
    {"text": "マンツーマンで提供する", "size": 26, "color": LIGHT_GRAY},
    {"text": "実践型トレーニングです", "size": 30, "color": TEAL, "bold": True},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.CENTER)
add_notes(sl, "メディキャリは、エージェントではありません。皆さんの転職で手数料をもらうビジネスではなく、皆さんのキャリアの土台づくりを徹底的にサポートする「コーチング型のトレーニングサービス」です。")

# =========================================================
# SLIDE 63
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "メディキャリの3つの特徴", CX, Inches(0.8), CW, Inches(0.8),
   font_size=22, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "① コーチは全員「医療職→一般企業」経験者", "size": 28, "color": WHITE, "bold": True},
    "",
    {"text": "② 8,500本以上の動画教材で", "size": 28, "color": WHITE, "bold": True},
    {"text": "   自分に足りないスキルをピンポイント学習", "size": 26, "color": LIGHT_GRAY},
    "",
    {"text": "③ あなた専用のキャリアプランを", "size": 28, "color": WHITE, "bold": True},
    {"text": "   プロが徹底的に設計", "size": 26, "color": LIGHT_GRAY},
], CX, Inches(1.8), CW, Inches(4.5), alignment=PP_ALIGN.LEFT)

# =========================================================
# SLIDE 64 — Steps
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "コーチングの流れ", CX, Inches(0.5), CW, Inches(0.8),
   font_size=22, color=TEAL, bold=True)
multi_tx(sl, [
    {"text": "STEP 1：キャリア設計", "size": 26, "color": WHITE, "bold": True},
    {"text": "  自己分析・価値観・強み弱みの言語化", "size": 20, "color": LIGHT_GRAY},
    {"text": "  業界・職種の研究 / 5年先までのアクションプラン", "size": 20, "color": LIGHT_GRAY},
    "",
    {"text": "STEP 2：ビジネス基礎力トレーニング", "size": 26, "color": WHITE, "bold": True},
    {"text": "  ビジネスマナー・PC・話し方 / 面接・書類対策", "size": 20, "color": LIGHT_GRAY},
    {"text": "  8,500本の動画から個別カリキュラム", "size": 20, "color": LIGHT_GRAY},
    "",
    {"text": "STEP 3：転職サポート", "size": 26, "color": WHITE, "bold": True},
    {"text": "  書類添削・面接練習 / 企業紹介・選考同行", "size": 20, "color": LIGHT_GRAY},
], CX, Inches(1.5), CW, Inches(5), alignment=PP_ALIGN.LEFT)
add_notes(sl, "サービスの流れとしては3つのステップに分かれています。まず自分を知るところから始めて、次にビジネスの基礎力を上げて、最後に実際の転職活動をサポートする。この3つを3ヶ月〜6ヶ月かけて徹底的にやっていきます。")

# =========================================================
# SLIDE 65
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "メディキャリが", "size": 26, "color": LIGHT_GRAY},
    {"text": "エージェントと決定的に違うこと", "size": 32, "color": WHITE, "bold": True},
    "",
    {"text": "エージェント → あなたの転職で利益を得る", "size": 26, "color": CORAL},
    {"text": "メディキャリ → あなたの成功で一緒に喜ぶ", "size": 26, "color": TEAL, "bold": True},
    "",
    {"text": "転職を確約するサービスではなく", "size": 24, "color": MUTED},
    {"text": 'あなたの人生を根本から変える "トレーニング" です', "size": 28, "color": WHITE, "bold": True},
], CX, Inches(1.5), CW, Inches(5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 66
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, BG_ACCENT)
add_accent_bar(sl, y=Inches(3.0))
tx(sl, "実際にご利用いただいた方の声", CX, Inches(3.3), CW, Inches(1),
   font_size=36, bold=True, color=WHITE)

# =========================================================
# SLIDE 67 — Testimonial 1
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": '「自己分析で "なんで？なんで？" と', "size": 28, "color": WHITE},
    {"text": "  深掘りされたおかげで、", "size": 28, "color": WHITE},
    {"text": "  本当に自分がどう思っているのか", "size": 28, "color": WHITE},
    {"text": "  心の底まで突き止められました。", "size": 28, "color": WHITE},
    "",
    {"text": "  面接のとき、", "size": 28, "color": WHITE},
    {"text": "  その引き出しを色々なところから", "size": 28, "color": WHITE},
    {"text": "  出せたので、すごく良かったです」", "size": 28, "color": TEAL, "bold": True},
], CX, Inches(1.5), CW, Inches(5), alignment=PP_ALIGN.LEFT)

# =========================================================
# SLIDE 68 — Testimonial 2
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "「受講後、本当に自信がついて", "size": 30, "color": WHITE},
    {"text": "  笑顔が増えました。", "size": 30, "color": WHITE},
    "",
    {"text": '  友人からも "すごく明るくなったね" と', "size": 30, "color": WHITE},
    {"text": "  言ってもらえるようになりました」", "size": 30, "color": TEAL, "bold": True},
], CX, Inches(2.0), CW, Inches(4), alignment=PP_ALIGN.LEFT)

# =========================================================
# SLIDE 69 — Testimonial 3
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "「もし出会わなければ", "size": 34, "color": WHITE},
    {"text": "  前の仕事を辞められていなかったと思う」", "size": 34, "color": WHITE},
    "",
    {"text": "——全員がそう答えてくださいました", "size": 28, "color": TEAL, "bold": True},
], CX, Inches(2.2), CW, Inches(3.5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 70
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "ただ、申し訳ございません", "size": 30, "color": LIGHT_GRAY},
    "",
    {"text": "この講座では", "size": 32, "color": WHITE, "bold": True},
    {"text": "ひとりひとりのお悩みに合わせた", "size": 32, "color": WHITE, "bold": True},
    {"text": "サポートができません", "size": 34, "color": CORAL, "bold": True},
], CX, Inches(2.0), CW, Inches(4), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 71 — Final CTA
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl, RGBColor(0x00, 0x3D, 0x33))
multi_tx(sl, [
    {"text": "今回ご参加いただいた方限定で", "size": 24, "color": LIGHT_GRAY},
    "",
    {"text": '"あなたに合ったキャリア" を見つけるための', "size": 28, "color": WHITE, "bold": True},
    {"text": "マンツーマン・キャリア面談を", "size": 36, "color": TEAL, "bold": True},
    {"text": "無料でご提供しています", "size": 36, "color": TEAL, "bold": True},
    "",
    {"text": "医療職→一般企業を経験した", "size": 22, "color": LIGHT_GRAY},
    {"text": "プロのコーチがあなたのお悩みに1対1でお応えします", "size": 22, "color": LIGHT_GRAY},
    "",
    {"text": "お手元の公式LINEからお申し込みください", "size": 26, "color": WHITE, "bold": True},
], CX, Inches(1.0), CW, Inches(5.5), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 72
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "応募者が一定数に達した場合", "size": 30, "color": LIGHT_GRAY},
    {"text": "無料での提供は終了となります", "size": 34, "color": CORAL, "bold": True},
], CX, Inches(2.8), CW, Inches(3), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 73
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
multi_tx(sl, [
    {"text": "あなたのキャリアが変わる", "size": 32, "color": WHITE, "bold": True},
    {"text": "最初の一歩は", "size": 32, "color": WHITE, "bold": True},
    {"text": "この面談から始まります", "size": 36, "color": TEAL, "bold": True},
    "",
    {"text": "無料マンツーマン・キャリア面談で", "size": 26, "color": LIGHT_GRAY},
    {"text": "お待ちしております", "size": 26, "color": LIGHT_GRAY},
], CX, Inches(2.0), CW, Inches(4), alignment=PP_ALIGN.CENTER)

# =========================================================
# SLIDE 74
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
add_accent_bar(sl, y=Inches(3.0))
tx(sl, "もう1人で悩まないでください", CX, Inches(3.3), CW, Inches(1.2),
   font_size=42, bold=True, color=WHITE)

# =========================================================
# SLIDE 75 — End
# =========================================================
sl = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(sl)
tx(sl, "ご覧いただきありがとうございました！", CX, Inches(3.2), CW, Inches(1.2),
   font_size=36, bold=True, color=WHITE)

# =========================================================
# SAVE
# =========================================================
output_path = "/Users/masashi/Desktop/cursor/マーケ/メディキャリ/セミナー原稿/メディキャリセミナー.pptx"
prs.save(output_path)
print(f"Saved: {output_path}")
print(f"Total slides: {len(prs.slides)}")
