from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import pptx.util as util

prs = Presentation()
prs.slide_width = Inches(13.33)
prs.slide_height = Inches(7.5)

# Azerbaijan flag colors
AZ_BLUE   = RGBColor(0x00, 0x9D, 0xD9)
AZ_RED    = RGBColor(0xEF, 0x37, 0x2E)
AZ_GREEN  = RGBColor(0x00, 0xAD, 0x4E)
GOLD      = RGBColor(0xFF, 0xD7, 0x00)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
DARK      = RGBColor(0x1A, 0x1A, 0x2E)
LIGHT_BG  = RGBColor(0xF0, 0xF8, 0xFF)


def add_rect(slide, left, top, width, height, color, transparency=0):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def add_text_box(slide, text, left, top, width, height,
                 font_size=24, bold=False, color=DARK,
                 align=PP_ALIGN.LEFT, italic=False):
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txBox


def add_bullet_slide(prs, title_text, bullets, bg_color=LIGHT_BG,
                     accent=AZ_BLUE, emoji_prefix=""):
    slide_layout = prs.slide_layouts[6]  # blank
    slide = prs.slides.add_slide(slide_layout)

    # Background
    add_rect(slide, 0, 0, 13.33, 7.5, bg_color)

    # Top stripe (accent)
    add_rect(slide, 0, 0, 13.33, 1.2, accent)

    # Title
    add_text_box(slide, title_text, 0.3, 0.1, 12.5, 1.0,
                 font_size=36, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    # Bullets
    y = 1.45
    for b in bullets:
        add_rect(slide, 0.4, y + 0.05, 0.12, 0.42, accent)
        add_text_box(slide, b, 0.7, y, 11.8, 0.6,
                     font_size=22, color=DARK)
        y += 0.7

    return slide


# ─────────────────────────────────────────────
# SLIDE 1 — Kapak
# ─────────────────────────────────────────────
slide1 = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide1, 0, 0, 13.33, 2.5, AZ_BLUE)
add_rect(slide1, 0, 2.5, 13.33, 2.5, AZ_RED)
add_rect(slide1, 0, 5.0, 13.33, 2.5, AZ_GREEN)

# Semi-transparent white overlay
add_rect(slide1, 1.2, 0.5, 10.9, 6.5, WHITE)

add_text_box(slide1, "🇦🇿  AZERBAYCAN", 1.3, 0.7, 10.7, 1.2,
             font_size=52, bold=True, color=AZ_BLUE, align=PP_ALIGN.CENTER)
add_text_box(slide1, "Ateşin Diyarı", 1.3, 1.9, 10.7, 0.8,
             font_size=30, bold=False, color=AZ_RED, align=PP_ALIGN.CENTER, italic=True)
add_text_box(slide1, "4. Sınıf Sosyal Bilgiler Sunumu", 1.3, 2.7, 10.7, 0.6,
             font_size=22, color=DARK, align=PP_ALIGN.CENTER)
add_text_box(slide1, "🌍  Bayrak  •  Yemekler  •  Kültür  •  Doğa", 1.3, 3.5, 10.7, 0.6,
             font_size=20, color=AZ_GREEN, align=PP_ALIGN.CENTER, bold=True)

# ─────────────────────────────────────────────
# SLIDE 2 — Azerbaycan Nerede?
# ─────────────────────────────────────────────
slide2 = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide2, 0, 0, 13.33, 7.5, LIGHT_BG)
add_rect(slide2, 0, 0, 13.33, 1.2, AZ_BLUE)
add_text_box(slide2, "🌍 Azerbaycan Nerede?", 0.3, 0.1, 12.5, 1.0,
             font_size=36, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

info = [
    ("📍 Konum:", "Güney Kafkasya'da yer alır. Hazar Denizi kıyısındadır."),
    ("🏙️ Başkent:", "Bakü — ülkenin en büyük şehridir."),
    ("👥 Nüfus:", "Yaklaşık 10 milyon kişi yaşar."),
    ("🗣️ Dil:", "Resmi dili Azerbaycan Türkçesidir."),
    ("🏳️ Komşular:", "Türkiye, İran, Rusya, Gürcistan ve Ermenistan."),
    ("🌡️ İklim:", "Dört mevsim yaşanır; Bakü rüzgarlıyla ünlüdür."),
]

y = 1.4
for label, val in info:
    add_rect(slide2, 0.4, y + 0.07, 0.08, 0.35, AZ_BLUE)
    add_text_box(slide2, label, 0.65, y, 3.2, 0.5, font_size=19, bold=True, color=AZ_BLUE)
    add_text_box(slide2, val,   3.85, y, 9.0, 0.5, font_size=19, color=DARK)
    y += 0.62

# ─────────────────────────────────────────────
# SLIDE 3 — Bayrak
# ─────────────────────────────────────────────
slide3 = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide3, 0, 0, 13.33, 7.5, WHITE)
add_rect(slide3, 0, 0, 13.33, 1.2, AZ_RED)
add_text_box(slide3, "🚩 Azerbaycan Bayrağı", 0.3, 0.1, 12.5, 1.0,
             font_size=36, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

# Flag drawing
add_rect(slide3, 1.0, 1.5, 5.5, 1.5, AZ_BLUE)
add_rect(slide3, 1.0, 3.0, 5.5, 1.5, AZ_RED)
add_rect(slide3, 1.0, 4.5, 5.5, 1.5, AZ_GREEN)

# Star & crescent as text (Unicode)
add_text_box(slide3, "☽★", 2.5, 2.8, 2.5, 1.0,
             font_size=54, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

# Explanations
lines = [
    ("🔵 Mavi şerit:",  "Türk dünyasını ve gökyüzünü simgeler."),
    ("🔴 Kırmızı şerit:", "Modernleşmeyi ve ilerlemeyi simgeler."),
    ("🟢 Yeşil şerit:", "İslam dinini simgeler."),
    ("☽  Hilal ve Yıldız:", "Türk-İslam geleneğini temsil eder.\n8 köşeli yıldız 8 Türk boyunu simgeler."),
]
y = 1.5
for label, val in lines:
    add_text_box(slide3, label, 7.0, y, 3.5, 0.5, font_size=19, bold=True, color=AZ_RED)
    add_text_box(slide3, val,   10.5, y, 2.6, 0.7, font_size=17, color=DARK)
    y += 1.15

# ─────────────────────────────────────────────
# SLIDE 4 — Bakü Şehri
# ─────────────────────────────────────────────
add_bullet_slide(
    prs,
    "🏙️ Başkent: BAKÜ",
    [
        "Bakü, Hazar Denizi kıyısında kurulmuş antik bir şehirdir.",
        "Nüfusu yaklaşık 3,5 milyondur — Türkiye'nin büyük şehirleri gibi!",
        "Alev Kuleleri (Flame Towers) sembolik gökdelenlerdir.",
        "Şehrin içinde 2.000 yıllık İçerişehir (tarihi surlar) bulunur.",
        "İçerişehir, UNESCO Dünya Mirası listesindedir.",
        "F1 Azerbaycan Grand Prix yarışı Bakü sokaklarında düzenlenir! 🏎️",
    ],
    bg_color=RGBColor(0xE8, 0xF4, 0xFF),
    accent=AZ_BLUE,
)

# ─────────────────────────────────────────────
# SLIDE 5 — Geleneksel Yemekler
# ─────────────────────────────────────────────
slide5 = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide5, 0, 0, 13.33, 7.5, RGBColor(0xFF, 0xF8, 0xE7))
add_rect(slide5, 0, 0, 13.33, 1.2, AZ_GREEN)
add_text_box(slide5, "🍽️ Geleneksel Azerbaycan Yemekleri", 0.3, 0.1, 12.5, 1.0,
             font_size=32, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

yemekler = [
    ("🍢 Plov",        "Safranla boyanmış pilav — en özel yemektir. Bayramlarda mutlaka yapılır."),
    ("🥙 Düşbara",     "Küçük mantı çorbası. Kış günlerinin vazgeçilmezidir."),
    ("🫔 Lahmacun",    "İnce hamurlu et böreği — Türkiye'deki lahmacuna benzer."),
    ("🥗 Qutab",       "İçi peynir, et veya sebze dolu ince gözleme."),
    ("🍖 Tika Kebabı", "Şişe geçirilmiş ızgara et parçaları — BBQ geleneği."),
    ("🍵 Çay",         "Azerbaycanlılar çok çay içer! İnce belli bardakta servis edilir."),
]

y = 1.35
for emoji_name, aciklama in yemekler:
    add_rect(slide5, 0.3, y + 0.06, 0.08, 0.38, AZ_GREEN)
    add_text_box(slide5, emoji_name, 0.55, y, 3.0, 0.5, font_size=20, bold=True, color=AZ_GREEN)
    add_text_box(slide5, aciklama,   3.55, y, 9.4, 0.55, font_size=18, color=DARK)
    y += 0.66

# ─────────────────────────────────────────────
# SLIDE 6 — Kültür & Gelenekler
# ─────────────────────────────────────────────
add_bullet_slide(
    prs,
    "🎭 Kültür ve Gelenekler",
    [
        "Novruz Bayramı: Türklerin Nevruz'u gibi 21 Mart'ta kutlanır. 🌸",
        "Halı dokumacılığı ülkenin simgesidir; her bölgenin deseni farklıdır. 🪡",
        "Mugam müziği: geleneksel Azerbaycan ezgisi (UNESCO listesinde). 🎶",
        "Narın coğrafyaya göre nar mevsiminde özel şenlikler düzenlenir. 🍎",
        "Çocuklar bayramlarda büyüklerinin elini öperek saygı gösterir. 🤝",
        "Misafirperverlik çok önemlidir; gelen misafire mutlaka çay sunulur. ☕",
    ],
    bg_color=RGBColor(0xF0, 0xFF, 0xF0),
    accent=AZ_GREEN,
)

# ─────────────────────────────────────────────
# SLIDE 7 — Novruz Bayramı
# ─────────────────────────────────────────────
slide7 = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide7, 0, 0, 13.33, 7.5, RGBColor(0xFF, 0xF0, 0xE0))
add_rect(slide7, 0, 0, 13.33, 1.2, GOLD)
add_text_box(slide7, "🌸 Novruz Bayramı", 0.3, 0.1, 12.5, 1.0,
             font_size=38, bold=True, color=DARK, align=PP_ALIGN.CENTER)

novruz = [
    "Novruz, baharın başlangıcını kutlayan en önemli bayramdır.",
    "21 Mart'ta kutlanır — ilkbahar ekinoksu günüdür.",
    "Bayram öncesi 4 Çərşənbə (Çarşamba) ateş yakılarak atlanır. 🔥",
    "Semeni (buğday filizi) evlere süs olarak konur. 🌱",
    "Şekerbura ve Pakhlava tatlıları yapılır. 🍬",
    "Aileler bir araya gelir, hediyeler verilir, şarkılar söylenir.",
    "Türkiye'deki Nevruz kutlamalarına çok benzer!",
]

y = 1.4
for item in novruz:
    add_rect(slide7, 0.4, y + 0.07, 0.08, 0.35, GOLD)
    add_text_box(slide7, item, 0.65, y, 12.0, 0.5, font_size=20, color=DARK)
    y += 0.58

# ─────────────────────────────────────────────
# SLIDE 8 — Doğa ve Coğrafya
# ─────────────────────────────────────────────
add_bullet_slide(
    prs,
    "🏔️ Azerbaycan'ın Doğası",
    [
        "Büyük Kafkas Dağları ülkenin kuzeyinde yükselir (4.466 m). ⛰️",
        "Hazar Denizi dünyanın en büyük iç denizidir! 🌊",
        "Abşeron Yarımadası'nda yer altından doğal gaz çıkar ve yerde ateş yanar! 🔥",
        "Gobustan'da 6.000 yıllık kaya resimleri (petroglifler) bulunur. 🗿",
        "Ülkede 9 farklı iklim bölgesi vardır — tropikal orman da var! 🌴",
        "Kura ve Araz nehirleri tarıma hayat verir. 🌾",
    ],
    bg_color=RGBColor(0xE8, 0xFF, 0xE8),
    accent=AZ_GREEN,
)

# ─────────────────────────────────────────────
# SLIDE 9 — Azerbaycan'da Petrol
# ─────────────────────────────────────────────
add_bullet_slide(
    prs,
    "⛽ Petrol: Azerbaycan'ın Hazinesi",
    [
        "Azerbaycan dünyanın ilk petrol kuyusunun açıldığı ülkedir (1846)! 🏆",
        "Bakü'nün çevresindeki Hazar Denizi'nde büyük petrol rezervleri var.",
        "Petrol sayesinde Azerbaycan hızla gelişmiş ve zenginleşmiştir.",
        "Bakü'deki modern gökdelenler ve köprüler petrol gelirleriyle yapılmıştır.",
        "Azerbaycan aynı zamanda doğal gaz da ihraç etmektedir.",
        "'Ateş Diyarı' lakabı hem petrolden hem de yer altı ateşlerinden gelir. 🔥",
    ],
    bg_color=RGBColor(0xFF, 0xF5, 0xE0),
    accent=AZ_RED,
)

# ─────────────────────────────────────────────
# SLIDE 10 — Dil ve Alfabesi
# ─────────────────────────────────────────────
slide10 = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide10, 0, 0, 13.33, 7.5, RGBColor(0xF5, 0xF0, 0xFF))
add_rect(slide10, 0, 0, 13.33, 1.2, AZ_BLUE)
add_text_box(slide10, "🗣️ Azerbaycan Türkçesi", 0.3, 0.1, 12.5, 1.0,
             font_size=36, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_text_box(slide10, "Türkçe'ye çok benzer — bazı kelimelere bir göz at!", 0.5, 1.3, 12.3, 0.5,
             font_size=22, bold=True, color=AZ_BLUE, align=PP_ALIGN.CENTER)

kelimeler = [
    ("Merhaba",     "Salam",     "صالام"),
    ("Teşekkürler", "Sağ ol",    "ساغ اول"),
    ("Evet",        "Bəli",      "بله"),
    ("Hayır",       "Xeyr",      "خیر"),
    ("Güzel",       "Gözəl",     "گؤزل"),
    ("Ekmek",       "Çörək",     "چؤرک"),
    ("Su",          "Su",        "سو"),
    ("Arkadaş",     "Dost",      "دوست"),
]

# Header
add_text_box(slide10, "Türkçe", 1.0, 1.85, 3.5, 0.45, font_size=18, bold=True, color=AZ_RED, align=PP_ALIGN.CENTER)
add_text_box(slide10, "Azerbaycanca", 4.5, 1.85, 4.0, 0.45, font_size=18, bold=True, color=AZ_GREEN, align=PP_ALIGN.CENTER)

y = 2.35
for turk, azer, _ in kelimeler:
    add_rect(slide10, 0.8, y + 0.04, 3.5, 0.42, RGBColor(0xDC, 0xEB, 0xFF))
    add_rect(slide10, 4.5, y + 0.04, 4.0, 0.42, RGBColor(0xDC, 0xFF, 0xDC))
    add_text_box(slide10, turk, 0.8,  y, 3.5, 0.45, font_size=18, color=AZ_RED,   align=PP_ALIGN.CENTER)
    add_text_box(slide10, azer, 4.5,  y, 4.0, 0.45, font_size=18, color=AZ_GREEN, align=PP_ALIGN.CENTER)
    y += 0.52

# ─────────────────────────────────────────────
# SLIDE 11 — Türkiye ile Bağlar
# ─────────────────────────────────────────────
slide11 = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide11, 0, 0, 13.33, 7.5, RGBColor(0xFF, 0xF0, 0xF0))
add_rect(slide11, 0, 0, 6.5, 7.5, RGBColor(0xFF, 0xE8, 0xE8))
add_rect(slide11, 6.83, 0, 6.5, 7.5, RGBColor(0xE8, 0xF0, 0xFF))
add_rect(slide11, 0, 0, 13.33, 1.2, AZ_RED)

add_text_box(slide11, "🇹🇷 Türkiye ile Azerbaycan 🇦🇿", 0.3, 0.1, 12.5, 1.0,
             font_size=34, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

add_text_box(slide11, "\"Bir millet, iki devlet\"", 0.3, 1.25, 12.5, 0.55,
             font_size=26, bold=True, color=AZ_RED, align=PP_ALIGN.CENTER, italic=True)

ortak = [
    "Ortak dil (Türkçe ailesinden)",
    "Ortak din (İslam)",
    "Ortak müzik ve sanat",
    "Ortak yemek kültürü",
    "Kardeş ülke anlaşmaları",
    "TürkSat uydusu paylaşımı",
]

farkli = [
    "Farklı alfabe (Kiril → Latin geçişi)",
    "Farklı coğrafya (Kafkasya)",
    "Farklı tarihsel süreçler",
    "Farklı ağız/şive özellikleri",
    "Hazar Denizi'ne kıyısı var",
    "Petrol ekonomisi ön planda",
]

add_text_box(slide11, "Ortak Yönler", 0.5, 1.9, 5.7, 0.5, font_size=20, bold=True, color=AZ_RED)
add_text_box(slide11, "Farklı Yönler", 7.1, 1.9, 5.7, 0.5, font_size=20, bold=True, color=AZ_BLUE)

y = 2.5
for o, f in zip(ortak, farkli):
    add_text_box(slide11, "✔ " + o, 0.5, y, 5.8, 0.48, font_size=17, color=DARK)
    add_text_box(slide11, "• " + f, 7.1, y, 5.8, 0.48, font_size=17, color=DARK)
    y += 0.52

# ─────────────────────────────────────────────
# SLIDE 12 — Özet & Eğlenceli Bilgiler
# ─────────────────────────────────────────────
slide12 = prs.slides.add_slide(prs.slide_layouts[6])
add_rect(slide12, 0, 0, 13.33, 7.5, WHITE)
add_rect(slide12, 0, 0, 13.33, 0.5, AZ_BLUE)
add_rect(slide12, 0, 0.5, 13.33, 0.5, AZ_RED)
add_rect(slide12, 0, 1.0, 13.33, 0.4, AZ_GREEN)

add_text_box(slide12, "🌟 Eğlenceli Bilgiler & Özet", 0.3, 1.5, 12.5, 0.7,
             font_size=34, bold=True, color=AZ_BLUE, align=PP_ALIGN.CENTER)

bilgiler = [
    "🔥 Bakü'nün adı 'rüzgar şehri' anlamına gelir.",
    "🎯 Dünyada ilk petrol kuyusu Azerbaycan'da açıldı (1846)!",
    "🎾 Azerbaycanlı tenisçiler dünya sıralamalarında yer alır.",
    "🌹 Ülke çiçeği: Lotus (Güloğlan).",
    "🦅 Azerbaycan Hava Yolları (AZAL) Türkiye'ye de uçar.",
    "📚 Okuryazarlık oranı %100'e yakın — eğitime çok önem verirler!",
    "🏅 Azerbaycan olimpiyatlarda güreş, judo ve boksta altın madalya kazandı.",
]

y = 2.35
for b in bilgiler:
    add_rect(slide12, 0.4, y + 0.07, 0.08, 0.32, GOLD)
    add_text_box(slide12, b, 0.65, y, 12.0, 0.48, font_size=19, color=DARK)
    y += 0.56

add_text_box(slide12, "Azerbaycan: Ateş, Kültür ve Kardeşliğin Ülkesi! 🇦🇿❤️🇹🇷",
             0.3, 7.0, 12.5, 0.42,
             font_size=18, bold=True, color=AZ_RED, align=PP_ALIGN.CENTER, italic=True)

# ─────────────────────────────────────────────
# Save
# ─────────────────────────────────────────────
output_path = "/home/user/Claude/Azerbaycan_4Sinif_Sunumu.pptx"
prs.save(output_path)
print(f"Saved: {output_path}")
