# -*- coding: utf-8 -*-
"""Excel УСР №4: задачи 4.6 (е) и 4.10. Обычный ввод в ячейки."""
import os
from openpyxl import Workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FN = os.path.join(ROOT, "Эконометрика Верич УСР 4.xlsx")


def put(ws, r, c, v):
    ws.cell(row=r, column=c, value=v)


def sheet_task(wb):
    ws = wb.active
    ws.title = "Задание"
    put(ws, 1, 1, "УСР 4. Модели теории игр")
    put(ws, 2, 1, "Задача 4.6 (вариант е) и задача 4.10")
    put(ws, 4, 1, "4.6. Сезонная продукция П1, П2, П3. Непроданное реализуется по сниженной цене.")
    put(ws, 5, 1, "Дать рекомендации об объёмах выпуска. Данные – лист 4.6, вариант е табл. 4.2.")
    put(ws, 7, 1, "4.10. Четыре технологических способа, сырьё двух сортов, два состояния рынка.")
    put(ws, 8, 1, "Составить платёжную матрицу и выбрать способ по критериям (Гурвиц α = 0,7).")


def sheet_46(wb):
    ws = wb.create_sheet("4.6")
    put(ws, 1, 1, "4.6 (е). Сезонная продукция")
    put(ws, 2, 1, "Прибыль вида: p*MIN(x;y)+q*MAX(x-y;0)-d*x")
    put(ws, 4, 1, "Показатель")
    put(ws, 4, 2, "П1")
    put(ws, 4, 3, "П2")
    put(ws, 4, 4, "П3")
    rows = [
        (5, "Себестоимость d", 1.8, 2.5, 0.9),
        (6, "Цена сезона p", 2.7, 3.8, 1.5),
        (7, "Цена уценки q", 1.4, 2.6, 0.8),
        (8, "Спрос повышенный a", 24, 24, 41),
        (9, "Спрос средний b", 17, 14, 22),
        (10, "Спрос пониженный c", 9, 7, 9),
    ]
    for r, name, *vals in rows:
        put(ws, r, 1, name)
        for i, v in enumerate(vals):
            put(ws, r, 2 + i, v)

    # programs x: A1 uses row 8, A2 row 9, A3 row 10
    # nature y: same
    put(ws, 12, 1, "Платёжная матрица (сумма прибыли трёх видов)")
    put(ws, 13, 1, "A \\ П")
    put(ws, 13, 2, "П1")
    put(ws, 13, 3, "П2")
    put(ws, 13, 4, "П3")
    put(ws, 13, 5, "min строки")
    put(ws, 14, 1, "A1 выпуск a")
    put(ws, 15, 1, "A2 выпуск b")
    put(ws, 16, 1, "A3 выпуск c")

    def pi(xr, yc):
        # profit one product: p*MIN(x,y)+q*MAX(x-y,0)-d*x
        # columns 2,3,4 products; d row5 p6 q7
        parts = []
        for col in "BCD":
            x = f"{col}{xr}"
            y = f"{col}{yc}"
            parts.append(
                f"({col}$6*MIN({x},{y})+{col}$7*MAX({x}-{y},0)-{col}$5*{x})"
            )
        return "=" + "+".join(parts)

    # A1 xr=8 vs y 8,9,10
    for i, xr in enumerate((8, 9, 10)):
        r = 14 + i
        for j, yc in enumerate((8, 9, 10)):
            put(ws, r, 2 + j, pi(xr, yc))
        put(ws, r, 5, f"=MIN(B{r}:D{r})")

    put(ws, 17, 1, "max столбца")
    put(ws, 17, 2, "=MAX(B14:B16)")
    put(ws, 17, 3, "=MAX(C14:C16)")
    put(ws, 17, 4, "=MAX(D14:D16)")
    put(ws, 18, 1, "Вальд maxmin")
    put(ws, 18, 2, "=MAX(E14:E16)")
    put(ws, 19, 1, "Лаплас среднее")
    put(ws, 19, 2, "=AVERAGE(B14:D14)")
    put(ws, 19, 3, "=AVERAGE(B15:D15)")
    put(ws, 19, 4, "=AVERAGE(B16:D16)")

    put(ws, 21, 1, "Риски r = max столбца − a")
    put(ws, 22, 1, "A1")
    put(ws, 23, 1, "A2")
    put(ws, 24, 1, "A3")
    for i in range(3):
        r = 22 + i
        src = 14 + i
        put(ws, r, 2, f"=B17-B{src}")
        put(ws, r, 3, f"=C17-C{src}")
        put(ws, r, 4, f"=D17-D{src}")
        put(ws, r, 5, f"=MAX(B{r}:D{r})")
    put(ws, 25, 1, "Сэвидж min max r")
    put(ws, 25, 2, "=MIN(E22:E24)")
    put(ws, 27, 1, "Гурвиц 0,5")
    put(ws, 27, 2, "=0.5*MIN(B14:D14)+0.5*MAX(B14:D14)")
    put(ws, 27, 3, "=0.5*MIN(B15:D15)+0.5*MAX(B15:D15)")
    put(ws, 27, 4, "=0.5*MIN(B16:D16)+0.5*MAX(B16:D16)")


def sheet_410(wb):
    ws = wb.create_sheet("4.10")
    put(ws, 1, 1, "4.10. Технологические способы")
    put(ws, 3, 1, "Затраты C")
    put(ws, 3, 2, "Сорт 1")
    put(ws, 3, 3, "Сорт 2")
    for i, (c1, c2) in enumerate(((7, 9), (6, 4), (5, 9), (8, 7)), start=4):
        put(ws, i, 1, f"T{i-3}")
        put(ws, i, 2, c1)
        put(ws, i, 3, c2)
    put(ws, 9, 1, "Цена R1")
    put(ws, 9, 2, 15)
    put(ws, 10, 1, "Цена R2")
    put(ws, 10, 2, 17)
    put(ws, 11, 1, "Вероятность сорта 1")
    put(ws, 11, 2, 0.4)
    put(ws, 12, 1, "Вероятность сорта 2")
    put(ws, 12, 2, 0.6)
    put(ws, 13, 1, "Вероятность R1")
    put(ws, 13, 2, 0.3)
    put(ws, 14, 1, "Вероятность R2")
    put(ws, 14, 2, 0.7)
    put(ws, 15, 1, "Гурвиц альфа")
    put(ws, 15, 2, 0.7)

    put(ws, 17, 1, "Вероятности состояний")
    put(ws, 18, 1, "П1 сорт1 R1")
    put(ws, 18, 2, "=$B$11*$B$13")
    put(ws, 19, 1, "П2 сорт1 R2")
    put(ws, 19, 2, "=$B$11*$B$14")
    put(ws, 20, 1, "П3 сорт2 R1")
    put(ws, 20, 2, "=$B$12*$B$13")
    put(ws, 21, 1, "П4 сорт2 R2")
    put(ws, 21, 2, "=$B$12*$B$14")

    put(ws, 23, 1, "Прибыль p − c")
    put(ws, 23, 2, "П1")
    put(ws, 23, 3, "П2")
    put(ws, 23, 4, "П3")
    put(ws, 23, 5, "П4")
    put(ws, 23, 6, "Байес")
    put(ws, 23, 7, "min")
    put(ws, 23, 8, "max")
    put(ws, 23, 9, "Гурвиц")
    for i in range(4):
        r = 24 + i
        put(ws, r, 1, f"T{i+1}")
        cr = 4 + i
        put(ws, r, 2, f"=$B$9-B{cr}")
        put(ws, r, 3, f"=$B$10-B{cr}")
        put(ws, r, 4, f"=$B$9-C{cr}")
        put(ws, r, 5, f"=$B$10-C{cr}")
        put(ws, r, 6, f"=B{r}*$B$18+C{r}*$B$19+D{r}*$B$20+E{r}*$B$21")
        put(ws, r, 7, f"=MIN(B{r}:E{r})")
        put(ws, r, 8, f"=MAX(B{r}:E{r})")
        put(ws, r, 9, f"=$B$15*G{r}+(1-$B$15)*H{r}")
    put(ws, 28, 1, "Лаплас")
    put(ws, 28, 2, "=AVERAGE(B24:E24)")
    put(ws, 28, 3, "=AVERAGE(B25:E25)")
    put(ws, 28, 4, "=AVERAGE(B26:E26)")
    put(ws, 28, 5, "=AVERAGE(B27:E27)")
    put(ws, 29, 1, "Вальд maxmin")
    put(ws, 29, 2, "=MAX(G24:G27)")
    put(ws, 30, 1, "Байес max")
    put(ws, 30, 2, "=MAX(F24:F27)")


def main():
    wb = Workbook()
    sheet_task(wb)
    sheet_46(wb)
    sheet_410(wb)
    wb.save(FN)
    print(FN)


if __name__ == "__main__":
    main()
