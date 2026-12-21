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
txt(s, 0.65, 4.95, 11, 0.4, "Управляющий точек питания — Хусаинов Навруз Рустемович", size=15, bold=True, color=NAVY)
txt(s, 0.65, 6.55, 10, 0.3, "Мрия. Департамент питания", size=12.5, color=GREY)


# =========================================================
# 2 LOBBY BAR — merged: results + worked/not + plans
# =========================================================
s = slide()
header(s)
title_block(s, "Lobby Bar — итоги года")
kpi_card(s, 0.55, 1.62, 3.95, 1.45, "Выручка", "53,51 млн ₽", "План 44,43 млн ₽*  •  120,5%", value_size=25)
kpi_card(s, 4.70, 1.62, 3.95, 1.45, "Опер. результат", "+5,07 млн ₽", "9,5% выручки  •  план +0,43 млн ₽", value_size=25)
kpi_card(s, 8.85, 1.62, 3.95, 1.45, "Food Cost / ФОТ", "26,0% / 48,2%", "бюджет 23,5% / 59,8% от выручки", value_size=25)
rect(s, 6.90, 3.32, 0.014, 2.28, fill=LINE)
txt(s, 0.55, 3.22, 5.5, 0.35, "Что получилось", size=16, bold=True, color=NAVY)
rich(s, 0.55, 3.60, 6.05, 2.15, [
    ([("•  В плюс каждый квартал: ", True, INK), ("выручка 53,51 млн ₽, опер. результат +5,07 млн ₽ (окт–ноя +2,36 млн ₽).", False, INK)], 12, 4),
    ([("•  Сильная команда ", True, INK), ("собрана в течение года.", False, INK)], 12, 4),
    ([("•  Витрина продаёт: ", True, INK), ("новые позиции и продажи — продукция Винного парка, брендированная икра.", False, INK)], 12, 4),
    ([("•  Выездные мероприятия ", True, INK), ("на территории Мрии — на высоком уровне.", False, INK)], 12, 4),
    ([("•  Переговорные и велком: ", True, INK), ("проверка переговорных комнат выстроена, велком — только положительные отзывы гостей.", False, INK)], 12, 0),
])
txt(s, 7.18, 3.22, 5.5, 0.35, "Что не получилось", size=16, bold=True, color=NAVY)
rich(s, 7.18, 3.60, 5.60, 1.15, [
    ([("•  Форма команды ", True, INK), ("под концепцию лобби не готова: референсы подобраны, ТЗ формируется.", False, INK)], 12, 4),
    ([("•  Переговорные в «Мой отдых»: ", True, INK), ("подключение комнат к приложению не завершено (ответственность Lobby Bar).", False, INK)], 12, 0),
])
txt(s, 7.18, 4.68, 5.5, 0.35, "Планы", size=16, bold=True, color=NAVY)
rich(s, 7.18, 5.02, 5.60, 0.85, [
    ([("•  Форма ", True, INK), ("— переодевание команды в I полугодии 2027 года; кейтеринг в рамках отеля.", False, INK)], 12, 4),
    ([("•  Мероприятия и шоу-подачи ", True, INK), ("для привлечения внешних гостей.", False, INK)], 12, 0),
])
rect(s, 0.55, 5.82, 12.23, 1.02, fill=CARD)
rich(s, 0.85, 5.96, 11.7, 0.8, [
    ([("Порча и потери — это продукция витрины.  ", True, NAVY), ("Списания 2,85 млн ₽ (5,3% выручки) — готовая выкладка после срока годности: десерты и выпечка 43%, сэндвичи и роллы 14%, круассаны 5%, свежая ягода и фрукты 10%; доля барных напитков — лишь 4%. Food Cost по кварталам: 24,7% → 27,0%, ФОТ: 56,7% → 36,5% (окт–ноя).", False, INK)], 12.5, 0),
], line_spacing=1.12)
footer(s)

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



ww_slide("Room Service • итоги года", "Room Service — что получилось и что не получилось",
    ok_items=[
        ("Ноябрь в плюсе.", "Без ноябрьских мат. затрат ноябрь дал +0,68 млн ₽, год — +1,95 млн ₽ (с затратами год −1,03 млн ₽)."),
        ("Удалённые заказы в клубе.", "Гости в ночном клубе Foster могут дистанционно заказывать через Room Service."),
        ("Кофе-брейки в клубе.", "Room Service начал проводить кофе-брейки на локации Foster."),
        ("Фотосессия для «Мой отдых».", "Сняли позиции витрины Lobby Bar (Винный парк, икра) и позиции Yosa для добавления в приложение."),
        ("Заказ из номера работает.", "Гости делают заказы из номера через «Мой отдых» — канал прямых продаж включён."),
    ],
    bad_items=[
        ("Год в минус с учётом ноября.", "−1,03 млн ₽ при бюджете −0,62 млн ₽ (без ноябрьских мат. затрат — +1,95 млн ₽)."),
        ("Лето — низкая загрузка.", "III квартал: выручка 69,3% бюджета из-за низкой загрузки номерного фонда."),
    ],
    plan_items=[
        ("Расширение доставки.", "Зона доставки Room Service — яхты, Винная башня и другие локации отеля."),
        ("Наполнение приложения.", "Добавлять фотосессии и меню в «Мой отдых» для роста продаж в номера."),
    ])


# =========================================================
# 5 CIGAR — merged launch + worked/not + plans (no accounting caveat plate)
# =========================================================
s = slide()
header(s, left="Сигарный бар • запуск и итоги")
title_block(s, "Сигарный бар — запуск и события", size=34)
rect(s, 0.55, 1.95, 6.0, 4.0, fill=CARD2)
txt(s, 0.55, 2.12, 6.0, 0.35, "Выручка по месяцам, млн ₽", size=16, bold=True, color=INK, align=PP_ALIGN.CENTER)
grouped_bars(s, 1.30, 2.75, 4.5, 1.95, ["Сент*", "Окт", "Ноя"], [0.0, 1.07, 2.19], [0.0, 1.04, 1.01], 2.6,
             lambda v: f"{v:,.2f}".replace(".", ","), fact_color=NAVY, bar_w=0.42, val_size=12)
legend_fact_budget(s, 2.85, 5.12)
txt(s, 0.55, 5.48, 6.0, 0.35, "Окт–ноя: 159,1% бюджета  •  опер. результат +2,13 млн ₽", size=13, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
txt(s, 6.85, 1.98, 5.9, 0.4, "Что получилось", size=17, bold=True, color=NAVY)
rich(s, 6.85, 2.42, 5.95, 2.3, [
    ([("•  Запуск дважды — и в хороший плюс: ", True, INK), ("опер. результат года +1,90 млн ₽, окт–ноя +2,13 млн ₽.", False, INK)], 12.5, 6),
    ([("•  Ассортимент и меню: ", True, INK), ("широкий выбор сигар под любой вкус; меню обновили, добавили новые позиции, включая китайский чай.", False, INK)], 12.5, 6),
    ([("•  Караоке протестировано ", True, INK), ("— выручка локации выросла (ноябрь ×2 к октябрю).", False, INK)], 12.5, 6),
    ([("•  Дегустация с представителем Павла Швеца ", True, INK), ("проведена и заработала на мероприятии.", False, INK)], 12.5, 0),
])
txt(s, 6.85, 4.72, 5.9, 0.4, "Не получилось и планы", size=17, bold=True, color=NAVY)
rich(s, 6.85, 5.12, 5.95, 0.85, [
    ([("•  Не получилось: ", True, INK), ("форму под формат сигарного бара не пошили.", False, INK)], 12.5, 5),
    ([("•  Планы: ", True, INK), ("доставка сигар на виллы; кейтеринг сигар вне отеля.", False, INK)], 12.5, 0),
])
txt(s, 0.55, 6.12, 12.2, 0.6,
    "29.12 — мероприятие с рестораном «Доктор Виски» на локации. Год против бюджета — 79,5% выручки: план ждал продажи с августа, факт — с октября; с момента продаж точка выше бюджета оба месяца.",
    size=13.5, color=INK, line_spacing=1.12)
footer(s)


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
header(s, left="01 • КОНТЕКСТ ГОДА")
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


s = slide()
header(s, left="03 • ПОТРЕБНОСТЬ ЛОКАЦИЙ")
title_block(s, "Потребность: электрокар — один на все локации", size=34)
txt(s, 0.55, 1.92, 12.2, 0.55, "Одна машина на Lobby Bar, Room Service, сигарный бар и ночной клуб Foster закрывает ежедневную операционную логистику всех точек.",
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
title_block(s, "P&L точек: факт, тыс. ₽", size=34)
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
print("saved", out)
