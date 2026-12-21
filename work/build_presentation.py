# -*- coding: utf-8 -*-
"""
Сборка годовой презентации Мрия: Lobby Bar, Room Service, Cigar
Образец: квартальная презентация (Забегаловка + Банкетная служба)
Источник цифр: PnL FnB 11.2026 без субсидий, лист «Данные», янв-ноя 2026.
"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
import copy

# ---------- palette ----------
BG       = RGBColor(0xFA, 0xF7, 0xF2)
INK      = RGBColor(0x23, 0x27, 0x2E)
NAVY     = RGBColor(0x1F, 0x4E, 0x6B)
LIGHTBL  = RGBColor(0xCF, 0xE3, 0xF2)
CARD     = RGBColor(0xF1, 0xEC, 0xE3)
CARD2    = RGBColor(0xF4, 0xF0, 0xE9)
BROWN    = RGBColor(0x7A, 0x66, 0x50)
TAN      = RGBColor(0xB9, 0xA4, 0x8D)
SAGE     = RGBColor(0x7F, 0x8A, 0x7E)
SLATE    = RGBColor(0x4A, 0x5A, 0x6A)
BRICK    = RGBColor(0xA8, 0x5B, 0x3F)
GREY     = RGBColor(0x5F, 0x64, 0x6C)
WHITE    = RGBColor(0xFF, 0xFF, 0xFF)
LINE     = RGBColor(0xD8, 0xD2, 0xC4)

FONT = "Calibri"

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
SW, SH = 13.333, 7.5

def slide():
    s = prs.slides.add_slide(BLANK)
    r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    r.fill.solid(); r.fill.fore_color.rgb = BG
    r.line.fill.background()
    r.shadow.inherit = False
    return s

def _set_run(run, text, size=14, bold=False, color=INK, italic=False):
    run.text = text
    f = run.font
    f.name = FONT; f.size = Pt(size); f.bold = bold; f.italic = italic
    f.color.rgb = color
    # ensure east-asian / cs fonts too
    rPr = run._r.get_or_add_rPr()
    for tag in ("latin", "ea", "cs"):
        el = rPr.find(qn(f"a:{tag}"))
        if el is None:
            el = rPr.makeelement(qn(f"a:{tag}"), {}); rPr.append(el)
        el.set("typeface", FONT)

def txt(s, x, y, w, h, text, size=14, bold=False, color=INK, align=PP_ALIGN.LEFT,
        italic=False, line_spacing=1.0, anchor=MSO_ANCHOR.TOP, space_after=0):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    lines = text.split("\n")
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        if space_after: p.space_after = Pt(space_after)
        _set_run(p.add_run(), ln, size=size, bold=bold, color=color, italic=italic)
    return tb

def rich(s, x, y, w, h, paras, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.08):
    """paras: list of (segments, size, space_after) ; segment=(text,bold,color) or (text,bold,color,size)"""
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, (segs, size, sa) in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align; p.line_spacing = line_spacing
        if sa: p.space_after = Pt(sa)
        for seg in segs:
            t, b, c = seg[0], seg[1], seg[2]
            sz = seg[3] if len(seg) > 3 else size
            _set_run(p.add_run(), t, size=sz, bold=b, color=c)
    return tb

def rect(s, x, y, w, h, fill=CARD, line_color=None, shape=MSO_SHAPE.RECTANGLE, radius=None):
    r = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        r.fill.background()
    else:
        r.fill.solid(); r.fill.fore_color.rgb = fill
    if line_color is None:
        r.line.fill.background()
    else:
        r.line.color.rgb = line_color; r.line.width = Pt(0.75)
    r.shadow.inherit = False
    if radius is not None:
        try: r.adjustments[0] = radius
        except Exception: pass
    return r

def header(s, left="Мрия. Департамент питания", right=None):
    txt(s, 0.55, 0.30, 6.5, 0.3, left, size=12.5, color=GREY)
    if right:
        txt(s, 6.8, 0.30, 6.0, 0.3, right, size=12.5, bold=True, color=INK, align=PP_ALIGN.RIGHT)
    rect(s, 0.55, 0.62, 12.23, 0.012, fill=LINE)

def title_block(s, text, y=0.78, underline_w=12.23, size=40, x=0.55):
    # light-blue underline behind baseline
    rect(s, x, y + size/72*1.18 - 0.16, underline_w, 0.17, fill=LIGHTBL)
    txt(s, x, y, 12.3, 1.0, text, size=size, bold=True, color=INK)

_PAGE = [1]
def footer(s, n=None, label="МРИЯ • ЛОББИ-БАР, РУМ-СЕРВИС, СИГАРНЫЙ БАР И FOSTER • ИТОГИ 2026"):
    _PAGE[0] += 1
    n = _PAGE[0]
    rect(s, 0.55, 7.08, 12.23, 0.012, fill=LINE)
    txt(s, 0.55, 7.16, 9.5, 0.25, label, size=8.5, color=GREY)
    txt(s, 12.2, 7.16, 0.6, 0.25, f"{n:02d}", size=10, color=GREY, align=PP_ALIGN.RIGHT)

def kpi_card(s, x, y, w, h, label, value, sub, value_size=30, sub_color=GREY):
    rect(s, x, y, w, h, fill=CARD)
    txt(s, x+0.25, y+0.18, w-0.5, 0.3, label, size=13.5, bold=True, color=INK)
    txt(s, x+0.25, y+0.50, w-0.45, 0.62, value, size=value_size, bold=True, color=INK)
    txt(s, x+0.25, y+h-0.42, w-0.45, 0.35, sub, size=12.5, color=sub_color)

def note(s, text, y=6.78):
    txt(s, 0.55, y, 12.2, 0.3, text, size=9.5, color=GREY, italic=True)

def grouped_bars(s, x, y_top, w, h_base, labels, fact, budget, max_v, fmt,
                 fact_color=BROWN, bar_w=0.30, val_size=10.5):
    """Grouped vertical bars per category: brown bar = fact, navy diamond = budget."""
    n = len(labels)
    group_w = w / n
    base_y = y_top + h_base
    # baseline
    rect(s, x, base_y, w, 0.016, fill=LINE)
    for i in range(n):
        gx = x + i*group_w
        cx = gx + group_w/2
        fh = (fact[i]/max_v) * h_base if max_v else 0
        bx = cx - bar_w/2
        rect(s, bx, base_y - fh, bar_w, fh, fill=fact_color)
        txt(s, bx-0.22, base_y - fh - 0.27, bar_w+0.44, 0.24, fmt(fact[i]),
            size=val_size, bold=True, color=INK, align=PP_ALIGN.CENTER)
        if budget is not None and budget[i] is not None:
            bh = (budget[i]/max_v) * h_base if max_v else 0
            d = s.shapes.add_shape(MSO_SHAPE.DIAMOND, Inches(cx-0.07), Inches(base_y-bh-0.07),
                                   Inches(0.14), Inches(0.14))
            d.fill.solid(); d.fill.fore_color.rgb = NAVY; d.line.fill.background(); d.shadow.inherit = False
        txt(s, gx, base_y + 0.07, group_w, 0.25, labels[i], size=11, color=INK, align=PP_ALIGN.CENTER)

def legend_fact_budget(s, x, y):
    rect(s, x, y+0.03, 0.22, 0.16, fill=BROWN)
    txt(s, x+0.30, y, 0.9, 0.24, "факт", size=10.5, color=GREY)
    d = s.shapes.add_shape(MSO_SHAPE.DIAMOND, Inches(x+1.15), Inches(y+0.04), Inches(0.15), Inches(0.15))
    d.fill.solid(); d.fill.fore_color.rgb = NAVY; d.line.fill.background(); d.shadow.inherit = False
    txt(s, x+1.38, y, 1.1, 0.24, "бюджет", size=10.5, color=GREY)

def ww_slide(header_left, title, ok_items, bad_items, plan_items):
    s = slide()
    header(s, left=header_left)
    title_block(s, title, size=34)
    rect(s, 0.55, 1.95, 6.0, 4.65, fill=CARD2)
    rect(s, 6.78, 1.95, 6.0, 4.65, fill=CARD2)
    txt(s, 0.95, 2.18, 5.3, 0.4, "Что получилось", size=19, bold=True, color=NAVY)
    txt(s, 7.18, 2.18, 5.3, 0.4, "Что не получилось", size=19, bold=True, color=NAVY)
    def bullets(items):
        return [([("•  " + lead + "  ", True, INK), (rest, False, INK)], 13, 6) for lead, rest in items]
    rich(s, 0.95, 2.68, 5.25, 3.8, bullets(ok_items))
    rich(s, 7.18, 2.68, 5.25, 1.85, bullets(bad_items))
    rect(s, 7.18, 4.62, 5.25, 0.012, fill=LINE)
    txt(s, 7.18, 4.74, 5.3, 0.35, "Планы и задачи", size=16, bold=True, color=NAVY)
    rich(s, 7.18, 5.14, 5.25, 1.35, bullets(plan_items))
    footer(s)
    return s


# =========================================================
# 1 COVER
# =========================================================
s = slide()
txt(s, 0.65, 0.62, 8, 0.35, "ОТЧЁТ ПО ПОКАЗАТЕЛЯМ", size=14, color=GREY)
rect(s, 0.65, 2.92, 12.03, 0.20, fill=LIGHTBL)
rich(s, 0.65, 1.28, 9.8, 2.0, [
    ([("ЛОББИ-БАР, РУМ-СЕРВИС", True, INK)], 43, 0),
    ([("СИГАРНЫЙ БАР И", True, INK)], 43, 0),
    ([("НОЧНОЙ КЛУБ FOSTER", True, INK)], 43, 0),
], line_spacing=1.03)
txt(s, 10.55, 2.30, 2.15, 0.7, "2026", size=48, bold=True, color=TAN, align=PP_ALIGN.RIGHT)
rect(s, 0.65, 3.40, 12.03, 0.014, fill=LINE)
txt(s, 0.65, 3.75, 10, 0.45, "Итоги 2026 года   |   январь — ноябрь", size=19, color=INK)
txt(s, 0.65, 4.38, 10, 0.4, "Управленческий обзор результатов и приоритетов", size=16, color=GREY)
txt(s, 0.65, 6.55, 10, 0.3, "Мрия. Департамент питания", size=12.5, color=GREY)

# =========================================================
# 2 SUMMARY (Banquet style)
# =========================================================
s = slide()
header(s, left="01 • СВОДНЫЙ ОБЗОР")
title_block(s, "Итоги года: ключевые показатели")
cw, ch, cy = 2.95, 1.72, 2.02
kpi_card(s, 0.55, cy, cw, ch, "Выручка — факт", "107,3 млн ₽", "три точки, янв–ноя", value_size=26)
kpi_card(s, 3.68, cy, cw, ch, "Выручка — бюджет", "104,0 млн ₽", "103,2% выполнения*", value_size=26)
kpi_card(s, 6.81, cy, cw, ch, "Опер. результат — факт", "+5,94 млн ₽", "5,5% от выручки", value_size=26)
kpi_card(s, 9.94, cy, cw, ch, "Опер. результат — бюджет", "−0,49 млн ₽", "+6,43 млн к бюджету", value_size=26)
rect(s, 6.55, 4.15, 0.014, 2.35, fill=LINE)
txt(s, 0.55, 4.15, 5.7, 0.35, "Ключевые выводы года", size=16, bold=True, color=NAVY)
rich(s, 0.55, 4.62, 5.75, 1.9, [
    ([("•  Lobby Bar — драйвер года: ", True, INK), ("опер. результат +5,07 млн ₽, в плюсе в каждом квартале.", False, INK)], 14.5, 8),
    ([("•  Room Service ушёл в минус из-за ноября: ", True, INK), ("−2,30 млн ₽ за месяц на материальных затратах.", False, INK)], 14.5, 8),
    ([("•  Cigar за два месяца продаж дал ", False, INK), ("+2,13 млн ₽", True, INK), (" опер. результата.", False, INK)], 14.5, 0),
])
txt(s, 6.85, 4.15, 5.9, 0.35, "Главные факторы результата", size=16, bold=True, color=NAVY)
rich(s, 6.85, 4.62, 5.9, 1.9, [
    ([("Лето не состоялось по гостевому потоку: ", False, INK), ("Room Service в III квартале — только 69,3% бюджета.", False, INK)], 14.5, 8),
    ([("Восстановление в октябре–ноябре: ", False, INK), ("Lobby Bar — 200% бюджета выручки*, Room Service — 130%*.", False, INK)], 14.5, 8),
    ([("Запуск Cigar сдвинулся: ", False, INK), ("бюджет ждал продажи с августа, факт — с октября.", False, INK)], 14.5, 0),
])
note(s, "* Бюджет янв–мая в файле равен факту; Foster в сводку не входит (точка не работала, выручка 0). Детали — приложение B.", y=6.72)
footer(s, 2)

# =========================================================
# 3 THREE POINTS AT A GLANCE
# =========================================================
s = slide()
header(s, left="02 • СРАВНЕНИЕ ТОЧЕК")
title_block(s, "Три точки в одном взгляде")
rows = [
    # name, rev fact mln, rev budg mln, exec%, opres mln, margin%, foodcost%, fot%
    ("Lobby Bar", 53.51, 44.43, 120.5, 5.07, 9.5, 26.0, 48.2, BROWN),
    ("Room Service", 50.53, 55.43, 91.2, -1.03, -2.0, 28.5, 53.9, SAGE),
    ("Сигарный бар (Cigar)", 3.26, 4.10, 79.5, 1.90, 58.2, 4.7, 29.1, NAVY),
]
y = 2.05
for (name, f, b, ex, op, mg, fc, fot, col) in rows:
    rect(s, 0.55, y, 12.23, 1.28, fill=CARD2)
    txt(s, 0.85, y+0.14, 3.4, 0.35, name, size=17, bold=True, color=INK)
    txt(s, 0.85, y+0.55, 3.4, 0.55, f"{f:,.2f}".replace(",", " ").replace(".", ",") + " млн ₽",
        size=20, bold=True, color=col)
    txt(s, 0.85, y+0.98, 3.4, 0.25, f"бюджет {b:,.2f}".replace(",", " ").replace(".", ",") + f" млн ₽  •  {ex:,.1f}%".replace(".", ","),
        size=11.5, color=GREY)
    # horizontal fact bar scaled to 55.5 max, budget marker
    bx, bw_max = 4.55, 4.35
    rect(s, bx, y+0.34, bw_max, 0.20, fill=RGBColor(0xE7,0xE0,0xD2))
    rect(s, bx, y+0.34, bw_max * f/55.5, 0.20, fill=col)
    my = bx + bw_max * b/55.5
    rect(s, my-0.012, y+0.26, 0.025, 0.36, fill=NAVY)
    txt(s, bx, y+0.60, bw_max, 0.25, "выручка, факт / бюджет", size=10, color=GREY)
    # opres
    op_txt = f"+{op:,.2f}".replace(",", " ").replace(".", ",") if op >= 0 else f"−{abs(op):,.2f}".replace(",", " ").replace(".", ",")
    txt(s, 9.25, y+0.14, 1.65, 0.3, "Опер. результат", size=11, bold=True, color=GREY)
    txt(s, 9.25, y+0.42, 1.85, 0.4, op_txt + " млн", size=17, bold=True, color=INK)
    txt(s, 9.25, y+0.86, 1.85, 0.3, f"{mg:,.1f}% выручки".replace(".", ","), size=11.5, color=GREY)
    txt(s, 11.15, y+0.14, 1.45, 0.85, f"Food Cost\n{fc:,.1f}%".replace(".", ","), size=12.5, bold=True, color=INK, line_spacing=1.05)
    txt(s, 11.15, y+0.78, 1.45, 0.4, f"ФОТ {fot:,.1f}%".replace(".", ","), size=12.5, color=GREY)
    y += 1.48
note(s, "Cigar: бюджет — за авг–ноя; за окт–ноя — 159,1%. Foster: выручка 0, расходы −0,12 млн ₽ (отдельный слайд).", y=6.70)
footer(s, 3)

# =========================================================
# 4 LOBBY — year results (Olivo style + structure)
# =========================================================
s = slide()
header(s)
title_block(s, "Lobby Bar — итоги 2026 года")
kpi_card(s, 0.55, 2.00, 3.95, 1.95, "Выручка", "53,51 млн ₽", "План 44,43 млн ₽*")
kpi_card(s, 4.70, 2.00, 3.95, 1.95, "Выполнение плана", "120,5%", "Отклонение +9,09 млн ₽")
kpi_card(s, 8.85, 2.00, 3.95, 1.95, "Опер. результат", "+5,07 млн ₽", "9,5% выручки  •  план +0,43 млн ₽")
# rows
ry = 4.35
for i, (lab, body) in enumerate([
    ("Структура выручки", "Основная выручка — 45,72 млн ₽ (85,5%), ВГО — 7,74 млн ₽ (14,5%). Точка живёт прямыми продажами бара."),
    ("Главный фактор затрат", "Порча и потери — 2,85 млн ₽ (5,3% выручки) при бюджете 1,39 млн ₽. С июня факт стабильно выше бюджета."),
    ("Результат по кварталам", "Опер. результат рос весь год: Q1 +0,10 → Q2 +1,07 → Q3 +1,54 → окт–ноя +2,36 млн ₽."),
]):
    yy = ry + i*0.82
    rect(s, 0.55, yy, 12.23, 0.012, fill=LINE)
    txt(s, 0.55, yy+0.16, 2.9, 0.55, lab, size=15.5, bold=True, color=NAVY, line_spacing=1.0)
    txt(s, 3.65, yy+0.13, 9.1, 0.62, body, size=14.5, color=INK, line_spacing=1.08)
note(s, "* План за январь–май в файле равен факту; за июн–ноя выполнение выручки Lobby Bar — 142,3%.", y=6.72)
footer(s, 4)

# =========================================================
# 5 LOBBY — quarters dynamics
# =========================================================
s = slide()
header(s, left="Lobby Bar • динамика")
title_block(s, "Lobby Bar — год по кварталам")
qs = ["Кв. 1", "Кв. 2", "Кв. 3", "Кв. 4*"]
# panel 1 foodcost
rect(s, 0.55, 1.95, 6.0, 3.55, fill=CARD2)
txt(s, 0.55, 2.12, 6.0, 0.35, "Food Cost, % выручки", size=16, bold=True, color=INK, align=PP_ALIGN.CENTER)
grouped_bars(s, 0.85, 2.72, 5.4, 1.95, qs, [24.7,25.1,27.2,27.0], [26.0,24.9,20.9,20.3], 32,
             lambda v: f"{v:,.1f}%".replace(".", ","))
legend_fact_budget(s, 2.55, 5.14)
# panel 2 FOT
rect(s, 6.78, 1.95, 6.0, 3.55, fill=CARD2)
txt(s, 6.78, 2.12, 6.0, 0.35, "ФОТ, % выручки", size=16, bold=True, color=INK, align=PP_ALIGN.CENTER)
grouped_bars(s, 7.08, 2.72, 5.4, 1.95, qs, [56.7,47.8,50.4,36.5], [57.3,54.0,60.3,76.3], 85,
             lambda v: f"{v:,.0f}%".replace(".", ","))
legend_fact_budget(s, 8.78, 5.14)
# callouts
txt(s, 0.55, 5.75, 12.2, 0.9,
    "Food Cost вырос с 24,7% в I квартале до ~27% во II полугодии — драйвер: порча (2,85 млн ₽ за год) и Экстра-Продукты в ноябре (858 тыс. ₽, максимум года).   "
    "ФОТ снизился с 56,7% до 36,5% в окт–ноя на росте выручки и экономии к бюджету (−0,76 млн ₽ за год).",
    size=13.5, color=INK, line_spacing=1.12)
note(s, "* Кв. 4 — только октябрь–ноябрь (2 месяца), декабрь не входит в файл P&L.", y=6.80)
footer(s, 5)

ww_slide("Lobby Bar • итоги года", "Lobby Bar — что получилось и что не получилось",
    ok_items=[
        ("Команда.", "Собрали сильную команду в течение года, закрыли ключевые ставки на всех точках."),
        ("Витрина.", "Добавили новые позиции и начали их продавать: продукция Винного парка, брендированная икра."),
        ("Плюс и рентабельность.", "Вывели точку в плюс: опер. результат +5,07 млн ₽ (9,5% выручки), в плюсе каждый квартал."),
        ("Выездные мероприятия.", "Проводили на высоком уровне выездные мероприятия на территории Мрии."),
        ("Переговорные.", "Выстроили тщательную проверку переговорных комнат — зона ответственности Lobby Bar."),
        ("Велком.", "Качественно выставляем велком — у гостей только положительная обратная связь."),
    ],
    bad_items=[
        ("Форма команды.", "Не переодели команду в новую форму под концепцию лобби. Референсы уже подобраны, формируется ТЗ."),
    ],
    plan_items=[
        ("Форма.", "Завершить переодевание команды в I полугодии 2027 года."),
        ("Кейтеринг.", "Активно заниматься кейтерингом в рамках отеля."),
    ])


# =========================================================
# 6 ROOM — year results
# =========================================================
s = slide()
header(s)
title_block(s, "Room Service — итоги 2026 года")
kpi_card(s, 0.55, 2.00, 3.95, 1.95, "Выручка", "50,53 млн ₽", "План 55,43 млн ₽")
kpi_card(s, 4.70, 2.00, 3.95, 1.95, "Выполнение плана", "91,2%", "Отклонение −4,90 млн ₽")
kpi_card(s, 8.85, 2.00, 3.95, 1.95, "Опер. результат — 2 варианта", "−1,03 / +1,95", "млн ₽  •  с ноябрьскими мат. затратами / без них", value_size=27)
ry = 4.35
for i, (lab, body) in enumerate([
    ("Структура выручки", "ВГО — 34,52 млн ₽ (68,3%), основная — 14,83 млн ₽ (29,3%), пакет — 1,18 млн ₽ (2,3%). Прямые продажи из номера — меньшинство."),
    ("Лето", "III квартал провален: выручка 12,70 млн ₽ при плане 18,33 млн ₽ (69,3%) — низкая загрузка номерного фонда в сезон."),
    ("Ноябрь", "Мат. затраты — 2,98 млн ₽ (инвентарь 1,84 млн ₽). С ними ноябрь −2,30 млн ₽, год −1,03 млн ₽; без них ноябрь +0,68 млн ₽, год +1,95 млн ₽ — в плюс точка вышла только в ноябре."),
]):
    yy = ry + i*0.82
    rect(s, 0.55, yy, 12.23, 0.012, fill=LINE)
    txt(s, 0.55, yy+0.16, 2.9, 0.55, lab, size=15.5, bold=True, color=NAVY, line_spacing=1.0)
    txt(s, 3.65, yy+0.13, 9.1, 0.62, body, size=14.5, color=INK, line_spacing=1.08)
note(s, "Варианты Room Service: с ноябрьскими мат. затратами год −1,03 млн ₽; без статьи ноября (2,98 млн ₽) — ноябрь +0,68 млн ₽, год +1,95 млн ₽.", y=6.72)
footer(s, 6)

# =========================================================
# 7 ROOM — quarters dynamics (3 panels)
# =========================================================
s = slide()
header(s, left="Room Service • динамика")
title_block(s, "Room Service — год по кварталам")
qs = ["Кв. 1", "Кв. 2", "Кв. 3", "Кв. 4*"]
panels = [
    (0.55, "Выручка, млн ₽", [14.74,13.85,12.70,9.23], [14.74,15.26,18.33,7.10], 20, lambda v: f"{v:,.1f}".replace(".", ",")),
    (4.72, "Food Cost, % выручки", [29.0,27.7,28.1,29.2], [33.0,32.2,34.4,32.0], 38, lambda v: f"{v:,.0f}%".replace(".", ",")),
    (8.89, "Материальные, % выручки", [8.6,14.3,8.7,37.4], [4.5,10.9,6.4,5.6], 42, lambda v: f"{v:,.0f}%".replace(".", ",")),
]
for (x, ttl, fcts, bnds, mx, fmt) in panels:
    rect(s, x, 1.95, 3.95, 3.55, fill=CARD2)
    txt(s, x, 2.12, 3.95, 0.35, ttl, size=15.5, bold=True, color=INK, align=PP_ALIGN.CENTER)
    grouped_bars(s, x+0.28, 2.78, 3.4, 1.82, qs, fcts, bnds, mx, fmt, bar_w=0.26, val_size=10)
    legend_fact_budget(s, x+1.05, 5.14)
txt(s, 0.55, 5.75, 12.2, 0.9,
    "В III квартале выручка просела к плану на 5,63 млн ₽, а ФОТ остался на уровне 60,7% выручки (бюджет 48,9%).   "
    "В окт–ноя выручка вернулась к плану (130%*), но ноябрьские материальные затраты (37,4% выручки за квартал) увели точку в минус.",
    size=13.5, color=INK, line_spacing=1.12)
note(s, "Экстра-Напитки Room Service: факт 4 тыс. ₽ при бюджете 8 017 тыс. ₽ — Food Cost без сверки классификации с бюджетом не сравнивать.", y=6.74)
footer(s, 7)

ww_slide("Room Service • итоги года", "Room Service — что получилось и что не получилось",
    ok_items=[
        ("Ноябрь в плюсе.", "Без ноябрьских мат. затрат ноябрь дал +0,68 млн ₽, год — +1,95 млн ₽ (с затратами год −1,03 млн ₽)."),
        ("Удалённые заказы в клубе.", "Гости в ночном клубе Foster могут дистанционно заказывать через Room Service."),
        ("Кофе-брейки в клубе.", "Room Service начал проводить кофе-брейки на локации Foster."),
        ("Фотосессия для «Мой отдых».", "Сняли позиции витрины Lobby Bar (Винный парк, икра) и позиции Yosa для добавления в приложение."),
        ("Заказ из номера работает.", "Гости делают заказы из номера через «Мой отдых» — канал прямых продаж включён."),
    ],
    bad_items=[
        ("Год в минус с учётом ноября.", "Летняя низкая загрузка номерного фонда: III квартал — 69,3% бюджета выручки."),
        ("Переговорные в «Мой отдых».", "Подключение переговорных комнат к приложению не завершено."),
    ],
    plan_items=[
        ("Расширение доставки.", "Зона доставки Room Service — яхты, Винная башня и другие локации отеля."),
        ("Наполнение приложения.", "Добавлять фотосессии и меню в «Мой отдых» для роста продаж в номера."),
    ])


# =========================================================
# 8 CIGAR — launch
# =========================================================
s = slide()
header(s, left="Сигарный бар • запуск")
title_block(s, "Сигарный бар — запуск и первые продажи")
# left chart card
rect(s, 0.55, 1.95, 6.3, 3.85, fill=CARD2)
txt(s, 0.55, 2.12, 6.3, 0.35, "Выручка по месяцам, млн ₽", size=16, bold=True, color=INK, align=PP_ALIGN.CENTER)
months_c = ["Сент*", "Окт", "Ноя"]
grouped_bars(s, 1.55, 2.80, 4.3, 2.05, months_c, [0.0,1.07,2.19], [0.0,1.04,1.01], 2.6,
             lambda v: f"{v:,.2f}".replace(".", ","), fact_color=NAVY, bar_w=0.42, val_size=12)
legend_fact_budget(s, 2.95, 5.42)
# right texts
txt(s, 7.25, 2.00, 5.5, 0.4, "Что произошло", size=17, bold=True, color=NAVY)
rich(s, 7.25, 2.48, 5.55, 2.25, [
    ([("•  Подготовка и открытие — ", False, INK), ("III квартал", True, INK), (": расходы на команду с сентября, продажи — с октября.", False, INK)], 13, 6),
    ([("•  Ноябрь — ", False, INK), ("2,19 млн ₽, вдвое выше октября", True, INK), (" (1,07 млн ₽).", False, INK)], 13, 6),
    ([("•  Окт–ноя: ", False, INK), ("159,1% бюджета", True, INK), (" выручки; опер. результат ", False, INK), ("+2,13 млн ₽", True, INK), (".", False, INK)], 13, 6),
    ([("•  События: ", True, INK), ("караоке-формат протестирован — выручка выросла; дегустация с представителем Павла Швеца проведена и заработала.", False, INK)], 13, 0),
])
rect(s, 7.25, 4.85, 5.53, 1.05, fill=CARD)
txt(s, 7.50, 4.97, 5.05, 0.3, "Требует сверки с бухгалтерией", size=13.5, bold=True, color=NAVY)
txt(s, 7.50, 5.27, 5.05, 0.60,
    "Food Cost окт–ноя — 4,0%: Экстра-Напитки всего 129 тыс. ₽ на 3,26 млн ₽ выручки. Себестоимость сигар в P&L отражена не полностью.",
    size=12.5, color=INK, line_spacing=1.1)
txt(s, 0.55, 6.05, 12.2, 0.55,
    "Годовой итог Cigar против бюджета (79,5%) целиком объясняется авг–сен: бюджет 2,05 млн ₽, факт 0 до открытия. С момента продаж точка выше бюджета оба месяца; 29.12 — событие с «Доктор Виски».",
    size=13.5, color=INK, line_spacing=1.12)
note(s, "* Сентябрь — последний месяц подготовки (ФОТ −191 тыс. ₽), выручки ещё нет.", y=6.78)
footer(s, 8)

ww_slide("Сигарный бар • итоги года", "Сигарный бар — что получилось и что не получилось",
    ok_items=[
        ("Запуск дважды — и в плюс.", "Провели мягкий и официальный запуски; опер. результат года +1,90 млн ₽, окт–ноя +2,13 млн ₽."),
        ("Ассортимент сигар.", "Сформировали широкий ассортимент под любой вкус гостя."),
        ("Караоке.", "Протестировали формат караоке — выручка локации выросла: ноябрь ×2 к октябрю."),
        ("Дегустация Швеца.", "Провели дегустацию с представителем Павла Швеца — заработали на мероприятии."),
        ("29.12 — «Доктор Виски».", "Готовим мероприятие с рестораном «Доктор Виски» на локации 29 декабря."),
    ],
    bad_items=[
        ("Форма бара.", "Форму под формат сигарного бара не пошили."),
        ("Меню стартовое.", "Меню сформировано на запуске и требует обновления по запросам гостей."),
    ],
    plan_items=[
        ("Доставка на виллы.", "Реализовать доставку сигар гостям на виллы."),
        ("Кейтеринг вне отеля.", "Реализовать кейтеринг сигар за пределами отеля."),
        ("Меню.", "Обновить меню по предпочтениям и запросам гостей."),
    ])

s = slide()
header(s, left="Ночной клуб Foster • статус")
title_block(s, "Ночной клуб Foster — статус и управление")
kpi_card(s, 0.55, 2.00, 3.95, 1.95, "Выручка 2026", "0 ₽", "точка не работала по профилю")
kpi_card(s, 4.70, 2.00, 3.95, 1.95, "Опер. расходы", "−0,12 млн ₽", "коммуналка 122 тыс. ₽ за год")
kpi_card(s, 8.85, 2.00, 3.95, 1.95, "Амортизация", "−1,02 млн ₽", "неоперационная статья P&L")
rect(s, 0.55, 4.25, 6.0, 2.35, fill=CARD2)
rect(s, 6.78, 4.25, 6.0, 2.35, fill=CARD2)
txt(s, 0.95, 4.42, 5.3, 0.4, "Что не получилось", size=17, bold=True, color=NAVY)
txt(s, 7.18, 4.42, 5.3, 0.4, "Управление и планы", size=17, bold=True, color=NAVY)
rich(s, 0.95, 4.90, 5.25, 1.6, [
    ([("•  Простой весь год.  ", True, INK), ("Foster в нерабочем состоянии по профилю: выручки нет.", False, INK)], 13, 6),
    ([("•  Содержание без выручки.  ", True, INK), ("Коммуналка −122 тыс. ₽ при бюджете −46 тыс. ₽ (дизель −84 тыс. ₽ при бюджете −10 тыс. ₽).", False, INK)], 13, 0),
])
rich(s, 7.18, 4.90, 5.25, 1.65, [
    ([("•  Outlook с 10.01.  ", True, INK), ("Бронирование — только команды направления и Геннадия Осипова.", False, INK)], 12.5, 5),
    ([("•  Новогодние праздники.  ", True, INK), ("Точечно — бар в отдельные дни; направлением курирует Room Service.", False, INK)], 12.5, 5),
    ([("•  Февраль 2027.  ", True, INK), ("Вечеринка с подрядчиками «Макао» — ведём коммуникацию по вложениям.", False, INK)], 12.5, 5),
    ([("•  Контроль посещений.  ", True, INK), ("Аллокация коммунальных услуг подразделениям, при участии команды — арендная плата.", False, INK)], 12.5, 0),
])
footer(s)


# =========================================================
# 9 VS 2025
# =========================================================
s = slide()
header(s, left="03 • КОНТЕКСТ ГОДА")
title_block(s, "Выручка к прошлому году")
data25 = [
    ("Lobby Bar", 78.57, 53.51, "−31,9%"),
    ("Room Service", 94.37, 50.53, "−46,4%"),
    ("Департамент питания в целом", 2602.73, 1901.42, "−27,0%"),
]
def fmt_mln(v):
    return f"{v:,.2f}".replace(",", " ").replace(".", ",") + " млн ₽"
y = 2.00
for (name, v25, v26, delta) in data25:
    txt(s, 0.55, y, 7.5, 0.35, name, size=16, bold=True, color=INK)
    txt(s, 10.85, y-0.02, 1.95, 0.45, delta, size=21, bold=True,
        color=BRICK if "Департамент" not in name else INK, align=PP_ALIGN.RIGHT)
    txt(s, 10.85, y+0.34, 1.95, 0.25, "к 2025", size=10.5, color=GREY, align=PP_ALIGN.RIGHT)
    txt(s, 0.55, y+0.36, 0.75, 0.24, "2025", size=10.5, color=GREY)
    rect(s, 1.35, y+0.38, 7.55, 0.24, fill=TAN)
    txt(s, 9.02, y+0.37, 1.75, 0.26, fmt_mln(v25), size=11.5, color=INK)
    txt(s, 0.55, y+0.70, 0.75, 0.24, "2026", size=10.5, bold=True, color=INK)
    rect(s, 1.35, y+0.72, 7.55 * v26/v25, 0.24, fill=BROWN)
    txt(s, 1.35 + 7.55 * v26/v25 + 0.12, y+0.71, 1.75, 0.26, fmt_mln(v26), size=11.5, bold=True, color=INK)
    y += 1.35
txt(s, 0.55, 6.02, 12.2, 0.65,
    "Три точки падали быстрее департамента (−38% суммарно против −27%). Сильнее всех — Room Service (−46,4%): его выручка в решающем III квартале 2025 года была 35,21 млн ₽ против 12,70 млн ₽ в 2026 году.",
    size=13.5, color=INK, line_spacing=1.12, anchor=MSO_ANCHOR.TOP)
note(s, "Сравнение с Фактом 2025 из того же файла P&L (янв–ноя). Периметр точек мог меняться — цифра ориентировочная, не бюджетная.", y=6.78)
footer(s, 9)

# =========================================================

# =========================================================
# 11 PRIORITIES 2027 (Banquet style)
# =========================================================
s = slide()
header(s, left="04 • ПРИОРИТЕТЫ 2027")
title_block(s, "Приоритеты и план действий на 2027 год")
rect(s, 0.55, 2.00, 5.9, 4.35, fill=CARD)
rich(s, 0.95, 2.30, 5.2, 3.9, [
    ([("Room Service — доставка шире.  ", True, NAVY), ("Яхты, Винная башня, «Мой отдых» в переговорных; удалённые заказы и кофе-брейки в Foster.", False, INK)], 13.5, 9),
    ([("Сигарный бар — виллы и кейтеринг.  ", True, NAVY), ("Доставка сигар на виллы, кейтеринг вне отеля, караоке и дегустации (29.12 — «Доктор Виски»).", False, INK)], 13.5, 9),
    ([("Lobby Bar — кейтеринг и форма.  ", True, NAVY), ("Кейтеринг в рамках отеля; новая форма команды в I полугодии 2027.", False, INK)], 13.5, 9),
    ([("Foster — запуск в праздники.  ", True, NAVY), ("Новогодний бар (курирует Room Service), февраль с «Макао», контроль посещений и аллокация затрат.", False, INK)], 13.5, 9),
    ([("Электрокар — один на всех.  ", True, NAVY), ("Десерты в Lobby Bar, выездные мероприятия, доставка Room Service по территории отеля.", False, INK)], 13.5, 0),
])
txt(s, 6.95, 2.00, 5.8, 0.4, "Ожидаемый эффект", size=19, bold=True, color=NAVY)
rect(s, 6.95, 2.55, 5.83, 0.012, fill=LINE)
txt(s, 6.95, 2.75, 5.85, 2.8,
    "Рост прямой выручки Room Service за счёт «Мой отдых» и расширения доставки, загрузка Cigar вне сезона (виллы и кейтеринг) и запуск Foster в новогодние дни. "
    "Условие скорости — один электрокар на все локации: без него не масштабируются ни доставка, ни выездной кейтеринг. "
    "Цели по цифрам зафиксировать после сверки учёта напитков Room Service и себестоимости Cigar.",
    size=15, color=INK, line_spacing=1.18)
footer(s)


# =========================================================
# 12 DECISIONS (Banquet final style)
# =========================================================
s = slide()
header(s, left="05 • ПОТРЕБНОСТЬ ЛОКАЦИЙ")
title_block(s, "Потребность: электрокар — один на все локации", size=34)
txt(s, 0.55, 1.92, 12.2, 0.4, "Одна машина на Lobby Bar, Room Service, сигарный бар и ночной клуб Foster закрывает ежедневную операционную логистику всех точек.",
    size=15, color=INK)
car_cards = [
    ("01 — Десерты в Lobby Bar", BROWN, "Ежедневная доставка десертов в лобби-бар: витрина пополняется каждый день, логистика должна быть быстрой и предсказуемой."),
    ("02 — Операционная деятельность", SAGE, "Обслуживание всех точек и выездные мероприятия Lobby Bar на территории Мрии: продукция, оборудование и команда перемещаются между локациями."),
    ("03 — Доставка Room Service", NAVY, "Доставка заказов по территории отеля: номера и виллы, удалённые заказы в ночном клубе Foster, расширение зоны — яхты и Винная башня."),
]
for idx, (ttl, col, body) in enumerate(car_cards):
    x = 0.55 + idx * 4.18
    rect(s, x, 2.55, 3.95, 2.50, fill=CARD2)
    rect(s, x, 2.55, 3.95, 0.09, fill=col)
    txt(s, x+0.25, 2.85, 3.5, 0.65, ttl, size=16, bold=True, color=INK, line_spacing=1.05)
    txt(s, x+0.25, 3.55, 3.45, 1.35, body, size=13, color=INK, line_spacing=1.12)
rect(s, 0.55, 5.35, 12.23, 0.95, fill=CARD)
txt(s, 0.85, 5.62, 11.7, 0.45, "Просьба согласовать: покупка или выделение одного электрокара для Lobby Bar, Room Service, сигарного бара и ночного клуба Foster.",
    size=15, bold=True, color=NAVY)
footer(s)

s = slide()
txt(s, 0.55, 0.35, 8, 0.32, "ИТОГИ И РЕШЕНИЯ", size=12.5, color=GREY)
# two-line title
rect(s, 0.55, 0.80+0.98, 11.2, 0.17, fill=LIGHTBL)
rich(s, 0.55, 0.80, 12.2, 1.15, [
    ([("Результаты 2026 года — ", True, INK)], 38, 0),
    ([("основа для роста в 2027 году", True, INK)], 38, 0),
], line_spacing=1.02)
rect(s, 0.55, 2.50, 12.23, 2.55, fill=CARD)
txt(s, 0.95, 2.70, 11.4, 0.4, "Ключевые решения, требующие согласования", size=18, bold=True, color=NAVY)
rich(s, 0.95, 3.22, 11.4, 1.75, [
    ([("•  Электрокар для всех локаций: ", True, INK), ("десерты в Lobby Bar, выездные мероприятия, доставка Room Service по отелю.", False, INK)], 14, 5),
    ([("•  Сверка учёта ", True, INK), ("напитков Room Service и себестоимости Cigar с бухгалтерией.", False, INK)], 14, 5),
    ([("•  Ноябрьский «Рабочий инвентарь» Room Service (1,84 млн ₽): ", True, INK), ("подтвердить разовый характер статьи.", False, INK)], 14, 5),
    ([("•  Foster: ", True, INK), ("аллокация коммунальных услуг посещающим подразделениям и арендной платы при участии команды.", False, INK)], 14, 0),
])
txt(s, 0.55, 5.32, 12.2, 0.65,
    "Три операционные точки дали за 11 месяцев 107,3 млн ₽ выручки и +5,94 млн ₽ операционного результата, а Room Service без ноябрьских материальных затрат — +1,95 млн ₽. Foster запускаем в новогодние дни под кураторством Room Service.",
    size=14.5, color=INK, line_spacing=1.15)
txt(s, 0.55, 6.75, 6, 0.3, "МРИЯ", size=12, color=GREY)
_PAGE[0] += 1
txt(s, 12.2, 6.75, 0.6, 0.3, f"{_PAGE[0]:02d}", size=10, color=GREY, align=PP_ALIGN.RIGHT)

# =========================================================
# 13 APPENDIX A — P&L table
# =========================================================
s = slide()
header(s, left="ПРИЛОЖЕНИЕ A • P&L, ЯНВ–НОЯ 2026")
title_block(s, "P&L трёх точек: факт, тыс. ₽", size=34)
headers = ["Показатель", "Lobby Bar", "Room Service", "Cigar", "Foster"]
rows_data = [
    ("Выручка", "53 513", "50 530", "3 261", "0"),
    ("Расходы службы питания (Food Cost)", "−13 914  •  26,0%", "−14 392  •  28,5%", "−154  •  4,7%", "−2  •  —"),
    ("ФОТ", "−25 802  •  48,2%", "−27 213  •  53,9%", "−948  •  29,1%", "0"),
    ("Расходы на персонал", "−1 738  •  3,2%", "−1 419  •  2,8%", "−66  •  2,0%", "0"),
    ("Материальные затраты", "−5 049  •  9,4%", "−7 810  •  15,5%", "−90  •  2,8%", "0"),
    ("Прочие операционные расходы*", "−1 939  •  3,6%", "−725  •  1,4%", "−105  •  3,2%", "−122  •  —"),
    ("Операционный результат", "+5 071  •  9,5%", "−1 030  •  −2,0%", "+1 897  •  58,2%", "−124  •  —"),
]
tbl_shape = s.shapes.add_table(len(rows_data)+1, 5, Inches(0.55), Inches(2.00), Inches(12.23), Inches(3.55))
tbl = tbl_shape.table
tbl.first_row = False
tbl.horz_banding = False
tbl.columns[0].width = Inches(3.55)
for c in (1,2,3,4): tbl.columns[c].width = Inches(2.17)
def style_cell(cell, text, size=13, bold=False, color=INK, fill=None, align=PP_ALIGN.LEFT):
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.14); cell.margin_right = Inches(0.10)
    cell.margin_top = Inches(0.02); cell.margin_bottom = Inches(0.02)
    if fill is not None:
        cell.fill.solid(); cell.fill.fore_color.rgb = fill
    else:
        cell.fill.background()
    tf = cell.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = align
    _set_run(p.add_run(), text, size=size, bold=bold, color=color)
for j, htxt in enumerate(headers):
    style_cell(tbl.cell(0, j), htxt, size=12, bold=True, color=WHITE, fill=BROWN,
               align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER)
for i, (lab, a, b, cc, d) in enumerate(rows_data, start=1):
    last = (i == len(rows_data))
    fill = CARD if last else (CARD2 if i % 2 == 0 else BG)
    style_cell(tbl.cell(i, 0), lab, size=13, bold=last, fill=fill)
    for j, v in enumerate((a, b, cc, d), start=1):
        style_cell(tbl.cell(i, j), v, size=12, bold=last, fill=fill, align=PP_ALIGN.CENTER)
for row in tbl.rows: row.height = Inches(0.45)
tbl.rows[0].height = Inches(0.50)
txt(s, 0.55, 5.80, 12.2, 0.75,
    "Бюджет (тыс. ₽): выручка — Lobby 44 426, Room 55 433, Cigar 4 099, Foster 0;  операционный результат — Lobby +427, Room −623, Cigar −291, Foster −80.  "
    "Выполнение выручки: Lobby 120,5%, Room 91,2%, Cigar 79,5% (окт–ноя — 159,1%).",
    size=12.5, color=INK, line_spacing=1.12)
note(s, "* Коммунальные, сторонние услуги, маркетинг, эксплуатация, продажа, прочее. Проценты — доля от выручки точки.", y=6.72)
footer(s, 13)

# =========================================================
# 14 APPENDIX B — methodology
# =========================================================
s = slide()
header(s, left="ПРИЛОЖЕНИЕ B • МЕТОДОЛОГИЯ")
title_block(s, "Источник цифр и ограничения", size=34)
items = [
    ("Источник", "Файл «PnL FnB 11.2026_без субсидий.xlsx», лист «Данные»: факт, бюджет и факт 2025 по Lobby Bar, Room Service, Cigar и Foster. Качественные факты года — от руководителя направления."),
    ("Период", "Январь–ноябрь 2026 (11 месяцев). Декабря в файле нет — «Кв. 4» на слайдах означает только октябрь–ноябрь. Полный год закроется после появления декабрьского P&L."),
    ("Бюджет января–мая", "В файле бюджет за янв–май по выручке и многим статьям равен факту — план за эти месяцы не загружен. Поэтому годовое «выполнение бюджета» завышено у Lobby Bar (120,5%): корректный ориентир — июн–ноя (Lobby 142,3%, Room 84,0%, Cigar 79,5% к бюджету авг–ноя)."),
    ("Нет среднего чека и гостей", "В P&L нет количества гостей и чеков (как в слайде «Забегаловки» про средний чек 1 281 ₽). Для следующего отчёта нужны данные POS по трём точкам."),
    ("Классификация напитков", "Room Service: Экстра-Напитки факт 4 тыс. ₽ при бюджете 8 017 тыс. ₽; Cigar: Food Cost 4,7%. По Room Service два варианта: с ноябрьскими мат. затратами −1,03 млн ₽ за год, без них +1,95 млн ₽."),
    ("Сравнение с 2025 годом", "Факт 2025 — из того же листа «Данные» (янв–ноя). Учитывайте возможную смену периметра точек и отсутствие субсидий в цифре 2026 года."),
]
y = 1.95
for (lab, body) in items:
    txt(s, 0.55, y, 2.75, 0.7, lab, size=14.5, bold=True, color=NAVY, line_spacing=1.05)
    txt(s, 3.45, y, 9.3, 0.75, body, size=12.5, color=INK, line_spacing=1.12)
    y += 0.80
    if lab != "Сравнение с 2025 годом":
        rect(s, 0.55, y-0.10, 12.23, 0.010, fill=LINE)
footer(s, 14)

out = "Mriya_Lobby-Room-Cigar_Itogi2026.pptx"
prs.save(out)
print("saved", out, "slides:", len(prs.slides.__iter__.__self__._sldIdLst))
