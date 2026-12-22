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
txt(s, 0.65, 5.40, 11, 0.4, "Шеф-повар — Вихарев Иван Сергеевич", size=15, bold=True, color=NAVY)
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
# 3 ROOM SERVICE — merged: results + worked/not + plans
# =========================================================
s = slide()
header(s)
title_block(s, "Room Service — итоги года")
kpi_card(s, 0.55, 1.62, 3.95, 1.25, "Выручка", "50,53 млн ₽", "План 55,43 млн ₽  •  91,2%", value_size=25)
kpi_card(s, 4.70, 1.62, 3.95, 1.25, "Опер. результат", "−1,03 / +1,95 млн ₽", "с ноябрьскими мат. затратами / без них", value_size=23)
kpi_card(s, 8.85, 1.62, 3.95, 1.25, "Окт–ноя к бюджету", "130,0%", "выручка 9,23 млн ₽ при плане 7,10 млн ₽", value_size=25)
rect(s, 6.90, 3.08, 0.014, 2.52, fill=LINE)
txt(s, 0.55, 3.02, 5.5, 0.35, "Что получилось", size=16, bold=True, color=NAVY)
rich(s, 0.55, 3.38, 6.05, 2.35, [
    ([("•  Ноябрь в плюсе.  ", True, INK), ("Без ноябрьских мат. затрат ноябрь дал +0,68 млн ₽, год — +1,95 млн ₽ (с затратами год −1,03 млн ₽).", False, INK)], 12, 4),
    ([("•  Удалённые заказы в клубе.  ", True, INK), ("Гости в ночном клубе Foster могут дистанционно заказывать через Room Service.", False, INK)], 12, 4),
    ([("•  Кофе-брейки в клубе.  ", True, INK), ("Room Service начал проводить кофе-брейки на локации Foster.", False, INK)], 12, 4),
    ([("•  Фотосессия для «Мой отдых».  ", True, INK), ("Сняли позиции витрины Lobby Bar (Винный парк, икра) и позиции Yosa для добавления в приложение.", False, INK)], 12, 4),
    ([("•  Заказ из номера работает.  ", True, INK), ("Гости делают заказы из номера через «Мой отдых» — канал прямых продаж включён.", False, INK)], 12, 0),
])
txt(s, 7.18, 3.02, 5.5, 0.35, "Что не получилось", size=16, bold=True, color=NAVY)
rich(s, 7.18, 3.38, 5.60, 1.15, [
    ([("•  Год в минус с учётом ноября.  ", True, INK), ("−1,03 млн ₽ при бюджете −0,62 млн ₽ (без ноябрьских мат. затрат — +1,95 млн ₽).", False, INK)], 12, 4),
    ([("•  Лето — низкая загрузка.  ", True, INK), ("III квартал: выручка 12,70 млн ₽ при плане 18,33 млн ₽ (69,3%) — низкая загрузка номерного фонда в сезон.", False, INK)], 12, 0),
])
txt(s, 7.18, 4.62, 5.5, 0.35, "Планы", size=16, bold=True, color=NAVY)
rich(s, 7.18, 4.96, 5.60, 0.85, [
    ([("•  Расширение доставки.  ", True, INK), ("Зона доставки Room Service — яхты, Винная башня и другие локации отеля.", False, INK)], 12, 4),
    ([("•  Наполнение приложения.  ", True, INK), ("Добавлять фотосессии и меню в «Мой отдых» для роста продаж в номера.", False, INK)], 12, 0),
])
rect(s, 0.55, 5.82, 12.23, 1.02, fill=CARD)
rich(s, 0.85, 5.96, 11.7, 0.8, [
    ([("Структура выручки:  ", True, NAVY), ("ВГО — 34,52 млн ₽ (68,3%), основная — 14,83 млн ₽ (29,3%), пакет — 1,18 млн ₽ (2,3%). Ноябрь: мат. затраты 2,98 млн ₽ (инвентарь 1,84 млн ₽) — с ними ноябрь −2,30 млн ₽, без них +0,68 млн ₽.", False, INK)], 12.5, 0),
], line_spacing=1.12)
footer(s)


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


out = "Mriya_Lobby-Room-Cigar_Itogi2026.pptx"
prs.save(out)
print("saved", out)
