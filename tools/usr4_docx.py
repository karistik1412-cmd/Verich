# -*- coding: utf-8 -*-
"""Сборка отчёта по УСР №4 (Word). Задачи 4.6 (е) и 4.10."""
import os
import re
import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_LINE_SPACING, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import omml
import word_toc
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ASSETS = os.path.join(ROOT, "assets")
FN = os.path.join(ROOT, "Эконометрика УСР 4.docx")

FONT = "Times New Roman"
DARK = RGBColor(0x00, 0x00, 0x00)
RED = RGBColor(0xC0, 0x00, 0x00)
GREY = RGBColor(0x59, 0x59, 0x59)
HDR_FILL = "DEEAF6"
ALT_FILL = "F2F6FC"

doc = Document()


# ----------------------------------------------------------------- утилиты
def setup_styles():
    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(14)
    st._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    st._element.rPr.rFonts.set(qn("w:cs"), FONT)
    pf = st.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after = Pt(0)
    pf.space_before = Pt(0)
    pf.first_line_indent = Cm(1.25)
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    # поля страницы
    s = doc.sections[0]
    s.page_width = Cm(21)
    s.page_height = Cm(29.7)
    s.left_margin = Cm(3)
    s.right_margin = Cm(1.5)
    s.top_margin = Cm(2)
    s.bottom_margin = Cm(2)
    s.footer_distance = Cm(1.0)


def run(p, text, size=14, bold=False, italic=False, color=None, sub=False, sup=False):
    r = p.add_run(text)
    r.font.name = FONT
    r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    if sub:
        r.font.subscript = True
    if sup:
        r.font.superscript = True
    if color is not None:
        r.font.color.rgb = color
    return r


TOKEN = re.compile(r"(_\{[^}]*\}|\^\{[^}]*\}|\*[^*]+\*)")
NBSP = "\u00a0"


def rich(p, text, size=14, bold=False, italic=False, color=None):
    """Разметка: _{sub}, ^{sup}, *курсив*."""
    for part in TOKEN.split(text):
        if not part:
            continue
        if part.startswith("_{"):
            run(p, part[2:-1], size, bold, italic, color, sub=True)
        elif part.startswith("^{"):
            run(p, part[2:-1], size, bold, italic, color, sup=True)
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            run(p, part[1:-1], size, bold, True, color)
        else:
            part = part.replace(" · ", NBSP + "·" + NBSP).replace(" = ", NBSP + "=" + NBSP)
            part = re.sub(r"\[[^\]]*\]", lambda m: m.group(0).replace(" ", NBSP), part)
            run(p, part, size, bold, italic, color)


def P(text="", indent=True, align=None, size=14, bold=False, italic=False, color=None,
      space_before=0, space_after=0, keep=False):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Cm(1.25) if indent else Cm(0)
    pf.alignment = align if align is not None else WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = 1.5
    pf.keep_with_next = keep
    if text:
        rich(p, text, size, bold, italic, color)
    return p


_FIRST_H1 = [True]


def H1(text, page_break=True, bookmark=None):
    if len(doc.paragraphs) == 0 and len(doc.tables) == 0:
        page_break = False
    if page_break:
        doc.add_page_break()
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(12)
    p.paragraph_format.space_before = Pt(0)
    rich(p, text, 16, bold=True)
    if bookmark:
        word_toc.bookmark(p, bookmark)
    return p


def H2(text, space_before=14, size=14, bookmark=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(4)
    pf.keep_with_next = True
    rich(p, text, size, bold=True)
    if bookmark:
        word_toc.bookmark(p, bookmark)
    return p


def FCAP(text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf.space_before = Pt(4)
    pf.space_after = Pt(10)
    rich(p, text, 12, bold=True)
    return p


def TCAP(text, keep=True):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.space_before = Pt(10)
    pf.space_after = Pt(4)
    pf.keep_with_next = keep
    rich(p, text, 13)
    return p


def formula(text, number=None, size=14):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(4)
    pf.space_after = Pt(4)
    pf.line_spacing = 1.15
    if number is None:
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rich(p, text, size, italic=True)
        return p
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    ts = pf.tab_stops
    ts.add_tab_stop(Cm(8.0), WD_TAB_ALIGNMENT.CENTER)
    ts.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT)
    run(p, "\t", size)
    rich(p, text, size, italic=True)
    run(p, "\t(" + number + ")", size)
    return p


def figure(fname, width_cm, caption):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(os.path.join(ASSETS, fname), width=Cm(width_cm))
    FCAP(caption)


def shade(cell, color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def set_cell(cell, text, size=11, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, italic=False,
             color=None):
    cell.text = ""
    p = cell.paragraphs[0]
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.line_spacing = 1.25
    pf.space_before = Pt(1)
    pf.space_after = Pt(1)
    pf.alignment = align
    rich(p, str(text), size, bold, italic, color)


def table(rows, widths, font=11, header_rows=1, align=None, highlight=None, bold_rows=(),
          caption=None, center_table=True):
    if caption:
        TCAP(caption)
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    tblPr = t._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    keep = len(rows) <= (header_rows + 9)
    for r_i, row in enumerate(rows):
        tr = t.rows[r_i]
        if r_i < header_rows:
            trPr = tr._tr.get_or_add_trPr()
            th = OxmlElement("w:tblHeader")
            trPr.append(th)
        for c_i, val in enumerate(row):
            cell = t.cell(r_i, c_i)
            cell.width = Cm(widths[c_i])
            is_head = r_i < header_rows
            al = WD_ALIGN_PARAGRAPH.CENTER
            if align and not is_head:
                al = align[c_i]
            set_cell(cell, val, font, bold=is_head or (r_i in bold_rows), align=al)
            if is_head:
                shade(cell, HDR_FILL)
            elif highlight and (r_i, c_i) in highlight:
                shade(cell, highlight[(r_i, c_i)])
            elif r_i % 2 == 0:
                shade(cell, ALT_FILL)
            if keep and r_i < len(rows) - 1:
                for cp in cell.paragraphs:
                    cp.paragraph_format.keep_with_next = True
    for c_i, w in enumerate(widths):
        for row in t.rows:
            row.cells[c_i].width = Cm(w)
    return t


def bullets(items, size=14):
    for it in items:
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.first_line_indent = Cm(1.25)
        pf.left_indent = Cm(0)
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        rich(p, "– " + it, size)


def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    run(p, "", 12)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:ascii"), FONT)
    rf.set(qn("w:hAnsi"), FONT)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "24")
    rPr.append(rf)
    rPr.append(sz)
    r.append(rPr)
    t = OxmlElement("w:t")
    t.text = "1"
    r.append(t)
    fld.append(r)
    p._p.append(fld)




def title_page():
    def tp(text, size=14, bold=False, before=0, after=0, color=None,
           align=WD_ALIGN_PARAGRAPH.CENTER, indent=0.0, tabs=None):
        p = doc.add_paragraph()
        pf = p.paragraph_format
        pf.first_line_indent = Cm(0)
        pf.left_indent = Cm(indent)
        pf.alignment = align
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        pf.line_spacing = 1.0
        if tabs:
            for pos in tabs:
                pf.tab_stops.add_tab_stop(Cm(pos), WD_TAB_ALIGNMENT.RIGHT)
        rich(p, text, size, bold=bold, color=color)

    tp("МИНИСТЕРСТВО ОБРАЗОВАНИЯ РЕСПУБЛИКИ БЕЛАРУСЬ", 16, False, 0, 0)
    tp("УО «ПОЛЕССКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ»", 16, False, 0, 12)
    tp("Инженерный факультет", 14, False, 12, 0)
    tp("Кафедра информационных технологий и интеллектуальных систем", 14, False, 0, 0)
    tp("ОТЧЁТ", 16, True, 72, 6)
    tp("УСР №4", 16, True, 0, 18)
    tp("по дисциплине: «Эконометрика и исследование операций в экономике»", 16, False, 0, 6)
    tp("на тему: «Модели теории игр»", 16, False, 0, 0)
    L = WD_ALIGN_PARAGRAPH.LEFT
    tp("Выполнил:", 16, False, 80, 0, None, L)
    tp("студент", 16, False, 0, 0, None, L)
    tp("группы 24ИТ-3\tИльич Э.С.", 16, False, 0, 0, None, L, 0.0, [16.5])
    tp("Проверил:", 16, False, 16, 0, None, L)
    tp("Ассистент\tВерич А.И.", 16, False, 0, 0, None, L, 0.0, [16.5])
    tp("ПИНСК 2026", 16, False, 36, 0)


TOC_ITEMS = [
    ("ЗАДАЧИ", 0, "toc_zad"),
    ("Задача 4.6 (е). Сезонная продукция", 1, "toc_46"),
    ("Задача 4.10. Технологические способы", 1, "toc_410"),
    ("ПРИЛОЖЕНИЕ А", 0, "toc_a"),
    ("ПРИЛОЖЕНИЕ Б", 0, "toc_b"),
]


def toc(pages=None):
    H1("ОГЛАВЛЕНИЕ", page_break=True)
    word_toc.fill_toc(doc, TOC_ITEMS, lambda p, t, s, bold=False: run(p, t, s, bold=bold))


def tasks():
    H1("ЗАДАЧА", page_break=True, bookmark="toc_zad")
    P("Решение – как на занятии: платёжная матрица и критерии игр с природой. "
      "Скриншоты Excel – в приложении А.")

    H2("ЗАДАЧА 4.6 (е)", bookmark="toc_46")
    P("Предприятие планирует выпуск сезонной продукции П_{1}, П_{2}, П_{3}. "
      "Непроданное в сезон реализуется по сниженной цене. Вариант е табл. 4.2:")
    table(
        [["Показатель", "П_{1}", "П_{2}", "П_{3}"],
         ["Себестоимость d", "1,8", "2,5", "0,9"],
         ["Цена в сезон p", "2,7", "3,8", "1,5"],
         ["Цена после уценки q", "1,4", "2,6", "0,8"],
         ["Спрос повышенный a, тыс. ед.", "24", "24", "41"],
         ["Спрос средний b, тыс. ед.", "17", "14", "22"],
         ["Спрос пониженный c, тыс. ед.", "9", "7", "9"]],
        [6.4, 3.2, 3.2, 3.2], font=11,
        caption="Таблица 1 – Исходные данные (вариант е)")
    P("Игрок A – предприятие: стратегия A_{1} – выпуск под повышенный спрос, "
      "A_{2} – под средний, A_{3} – под пониженный. «Природа» П: состояния спроса "
      "П_{1}, П_{2}, П_{3}. Прибыль по виду k при выпуске x и спросе y:")
    formula("π = p·min(x,y) + q·max(x−y, 0) − d·x.", "4.1")
    P("Суммируя по трём видам, получаем платёжную матрицу (тыс. ден. ед.):")
    table(
        [["A \\\\ П", "П_{1} (повыш.)", "П_{2} (средн.)", "П_{3} (пониж.)", "min"],
         ["A_{1} (a)", "77,4", "43,0", "15,1", "15,1"],
         ["A_{2} (b)", "46,7", "46,7", "18,8", "18,8"],
         ["A_{3} (c)", "22,6", "22,6", "22,6", "22,6"]],
        [3.2, 3.4, 3.4, 3.6, 2.4], font=11,
        caption="Таблица 2 – Платёжная матрица задачи 4.6 (е)")
    P("Нижняя цена α = max min a_{ij} = 22,6 (A_{3}); верхняя β = min max a_{ij} = 22,6. "
      "α = β, седловая точка (A_{3}, П_{3}), чистая цена v = 22,6.")
    P("Критерии игр с природой (вероятности спроса не заданы):")
    table(
        [["Критерий", "A_{1}", "A_{2}", "A_{3}", "Оптимум"],
         ["Вальд (maxmin)", "15,1", "18,8", "22,6", "A_{3}"],
         ["Лаплас (равные q)", "45,17", "37,40", "22,60", "A_{1}"],
         ["Сэвидж (minmax r)", "7,5", "30,7", "54,8", "A_{1}"],
         ["Гурвиц, α = 0,5", "46,25", "32,75", "22,60", "A_{1}"]],
        [4.4, 2.8, 2.8, 2.8, 2.6], font=11,
        caption="Таблица 3 – Критерии")
    P("Матрица рисков r_{ij} = max_i a_{ij} − a_{ij}:")
    table(
        [["", "П_{1}", "П_{2}", "П_{3}", "max r"],
         ["A_{1}", "0", "3,7", "7,5", "7,5"],
         ["A_{2}", "30,7", "0", "3,8", "30,7"],
         ["A_{3}", "54,8", "24,1", "0", "54,8"]],
        [2.6, 3.2, 3.2, 3.2, 2.8], font=11,
        caption="Таблица 4 – Риски")
    P("По Вальду (крайняя осторожность) выпускать объёмы пониженного спроса "
      "(9; 7; 9) тыс. ед., гарантированная прибыль 22,6. По Лапласу, Сэвиджу и Гурвицу "
      "лучше A_{1}: выпуск (24; 24; 41). При отсутствии сведений о спросе разумна "
      "осторожная A_{3}; если допустим риск недопродажи – A_{1}.")

    H2("ЗАДАЧА 4.10", bookmark="toc_410")
    P("Четыре технологических способа, сырьё двух сортов. Затраты на единицу продукции:")
    table(
        [["Способ", "Сорт 1", "Сорт 2"],
         ["T_{1}", "7", "9"],
         ["T_{2}", "6", "4"],
         ["T_{3}", "5", "9"],
         ["T_{4}", "8", "7"]],
        [4.0, 4.0, 4.0], font=12,
        caption="Таблица 5 – Матрица затрат C")
    P("Цена при состоянии рынка R_{1} – 15 ден. ед., при R_{2} – 17. "
      "Вероятности сортов 0,4 и 0,6; рынков 0,3 и 0,7. Для Гурвица α = 0,7.")
    P("Игрок A – выбор способа T_{1}…T_{4}. Природа: пары (сорт, рынок). "
      "Выигрыш – прибыль p − c_{is}. Четыре состояния:")
    bullets([
        "П_{1}: сорт 1 и R_{1}, вероятность 0,4·0,3 = 0,12;",
        "П_{2}: сорт 1 и R_{2}, 0,4·0,7 = 0,28;",
        "П_{3}: сорт 2 и R_{1}, 0,6·0,3 = 0,18;",
        "П_{4}: сорт 2 и R_{2}, 0,6·0,7 = 0,42.",
    ])
    table(
        [["", "П_{1}", "П_{2}", "П_{3}", "П_{4}"],
         ["T_{1}", "8", "10", "6", "8"],
         ["T_{2}", "9", "11", "11", "13"],
         ["T_{3}", "10", "12", "6", "8"],
         ["T_{4}", "7", "9", "8", "10"],
         ["q_j", "0,12", "0,28", "0,18", "0,42"]],
        [2.6, 2.8, 2.8, 2.8, 2.8], font=11,
        caption="Таблица 6 – Платёжная матрица (прибыль)")
    P("Критерий Байеса a_i^Б = Σ a_{ij} q_j:")
    formula("a_{1}^Б = 8,20;   a_{2}^Б = 11,60;   a_{3}^Б = 9,00;   a_{4}^Б = 9,00.", None)
    P("Лаплас (равные веса 1/4): средние 8,00; 11,00; 9,00; 8,50. "
      "Вальд: min по строкам 6; 9; 6; 7, maxmin = 9 (T_{2}). "
      "Гурвиц α = 0,7: g_i = 0,7 min + 0,3 max → 7,20; 10,20; 7,80; 7,90.")
    table(
        [["Критерий", "T_{1}", "T_{2}", "T_{3}", "T_{4}", "Оптимум"],
         ["Байес", "8,20", "11,60", "9,00", "9,00", "T_{2}"],
         ["Лаплас", "8,00", "11,00", "9,00", "8,50", "T_{2}"],
         ["Вальд", "6", "9", "6", "7", "T_{2}"],
         ["Гурвиц α=0,7", "7,20", "10,20", "7,80", "7,90", "T_{2}"]],
        [3.6, 2.4, 2.4, 2.4, 2.4, 2.6], font=10.5,
        caption="Таблица 7 – Критерии задачи 4.10")
    P("Способ T_{2} доминирует по всем критериям (затраты 6 и 4). "
      "Рекомендация: производить по второму технологическому способу, "
      "ожидаемая прибыль по Байесу 11,60 ден. ед. на единицу.")


def appendix_a():
    H1("ПРИЛОЖЕНИЕ А", bookmark="toc_a")
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rich(p, "Расчёты в Excel", 14, bold=True)
    P("Файл «Эконометрика Верич УСР 4.xlsx»: лист «Задание» – формулировки; "
      "«4.6» – прибыль по (4.1) и критерии; «4.10» – платёжная матрица и Байес.")
    for fn, cap, w in [
        ("xl4_task.png", "Рисунок А.1 – Формулировки задач", 14.6),
        ("xl4_61.png", "Рисунок А.2 – Исходные данные задачи 4.6 (е)", 14.6),
        ("xl4_62.png", "Рисунок А.3 – Платёжная матрица и критерии 4.6", 14.6),
        ("xl4_101.png", "Рисунок А.4 – Затраты и состояния природы, задача 4.10", 14.6),
        ("xl4_102.png", "Рисунок А.5 – Прибыль и критерии задачи 4.10", 14.6),
    ]:
        figure(fn, w, cap)


def appendix_b():
    H1("ПРИЛОЖЕНИЕ Б", bookmark="toc_b")
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rich(p, "Конспект теоретических вопросов", 14, bold=True)

    H2("4.1 Предмет и основные понятия теории игр")
    P("Теория игр изучает модели конфликтных ситуаций. Игра – модель конфликта: "
      "есть стороны (игроки), множества стратегий и функции выигрыша. "
      "Парная конечная игра с нулевой суммой задаётся платёжной матрицей A = [a_{ij}]: "
      "элемент a_{ij} – выигрыш игрока A (проигрыш B) при стратегиях A_i и B_j.")
    P("Чистая стратегия выбирается с вероятностью 1. Нижняя цена "
      "α = max_i min_j a_{ij} (максимин), верхняя β = min_j max_i a_{ij} (минимакс), α ≤ β. "
      "Если α = β = v, есть седловая точка и решение в чистых стратегиях. "
      "Иначе ищут смешанные стратегии p, q (вероятности чистых ходов), цена v лежит между α и β.")
    P("Игра с природой: второй «игрок» безразличен к нашему выигрышу. "
      "Используют критерии Вальда (maxmin), Сэвиджа (минимакс риска), Гурвица "
      "(взвесь min и max), Байеса (среднее с известными вероятностями) и Лапласа "
      "(равновероятные состояния).")

    H2("4.4 Сведение матричной игры к задаче линейного программирования")
    P("Если все a_{ij} > 0 (иначе сдвигают матрицу на d > 0), оптимальные смешанные "
      "стратегии находятся из пары взаимно двойственных задач. Для игрока A полагают "
      "x_i = p_i / v:")
    omml.add_eqarr(doc, [["min f = x_1 + … + x_m"]])
    omml.add_brace_system(doc, [
        ["Σ_i a_{ij} x_i ≥ 1,   j = 1,…,n"],
        ["x_i ≥ 0"],
    ])
    P("Для игрока B: y_j = q_j / v, max φ = Σ y_j при Σ_j a_{ij} y_j ≤ 1, y_j ≥ 0. "
      "Тогда v = 1 / f* = 1 / φ*, p_i* = v x_i*, q_j* = v y_j*. "
      "Перед ЛП матрицу упрощают, отбрасывая доминируемые строки и столбцы.")


SECTIONS = [
    ("title", title_page),
    ("toc", None),
    ("tasks", tasks),
    ("appA", appendix_a),
    ("appB", appendix_b),
]


def build(pages=None, skip=(), out=FN):
    global doc
    doc = Document()
    setup_styles()
    word_toc.enable_update_fields(doc)
    add_page_number_footer(doc.sections[0])
    doc.sections[0].different_first_page_header_footer = True
    mapping = dict(SECTIONS)
    for k, _ in SECTIONS:
        if k in skip:
            continue
        if k == "toc":
            toc(pages)
        else:
            mapping[k]()
    doc.core_properties.author = "Ильич Э. С."
    doc.core_properties.title = "УСР № 4. Модели теории игр"
    doc.save(out)
    return out


if __name__ == "__main__":
    print(build())
