# -*- coding: utf-8 -*-
"""
Создание файла "РАСЧЕТ ..." (лист "расчет") по словарю с товарами.
Структура, формулы, оформление — как в файле-образце "РАСЧЕТ Витя (4).xlsx".

    pip install openpyxl
"""
from __future__ import annotations

import re
import textwrap
from typing import Any, Mapping

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------- #
#  Константы шаблона (взяты из файла-образца)
# --------------------------------------------------------------------------- #
TNR = "Times New Roman"
CAL = "Calibri"

ACC_FMT = '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-'          # "бухгалтерский"
RUB_FMT = '_-* #,##0.00\\ _₽_-;\\-* #,##0.00\\ _₽_-;_-* "-"??\\ _₽_-;_-@_-'
NUM_FMT = "#,##0.00"

THIN = Side(style="thin")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

YELLOW = PatternFill("solid", fgColor="FFFFFF00")
ORANGE = PatternFill("solid", fgColor="FFFFC000")
GREEN = PatternFill("solid", fgColor="FF92D050")
WHITE = PatternFill("solid", fgColor="FFFFFFFF")

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center")

# ширины колонок A..AC как в образце
WIDTHS = {
    "A": 4.43, "B": 37.14, "C": 48.0, "D": 48.0, "E": 25.86, "F": 5.29,
    "G": 14.29, "H": 8.57, "I": 9.29, "J": 7.86, "K": 11.57, "L": 11.0,
    "M": 14.43, "N": 14.43, "O": 10.0, "P": 7.0, "Q": 10.43, "R": 10.71,
    "S": 10.43, "T": 7.29, "U": 10.43, "V": 7.29, "W": 10.43, "X": 10.43,
    "Y": 10.43, "Z": 6.71, "AA": 10.0, "AB": 14.29, "AC": 20.43,
}

FIRST_ROW = 7                                # первая строка товаров
OFFER_COLS = ["O", "Q", "S", "U", "W", "Y"]  # цены предложений 1..6 (ссылка — след. колонка)


# --------------------------------------------------------------------------- #
#  Вспомогательные функции
# --------------------------------------------------------------------------- #
def _num(value: Any):
    """'1 234,56' / '345' / 345 -> float; пустое -> None."""
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return value
    s = str(value).strip().replace("\u00a0", "").replace(" ", "").replace(",", ".")
    s = re.sub(r"[^0-9.\-]", "", s)
    try:
        return float(s)
    except ValueError:
        return None


def _chars_text(chars: Any, quotes: bool = False) -> str:
    """{'Материал': 'Пластик', ...} -> 'Материал: Пластик\n...' (по одному в строке)."""
    if chars is None:
        return ""
    if isinstance(chars, str):
        return chars
    if isinstance(chars, Mapping):
        if quotes:
            return "\n".join(f'"{k}": "{v}"' for k, v in chars.items())
        return "\n".join(f"{k}: {v}" for k, v in chars.items())
    return "\n".join(str(x) for x in chars)


def _height(text: str, width_chars: float, min_h: float = 30.0, line_h: float = 15.0) -> float:
    """Прикидка высоты строки под переносы текста в колонке заданной ширины."""
    if not text:
        return min_h
    lines = 0
    for part in str(text).split("\n"):
        lines += max(1, len(textwrap.wrap(part, width=int(width_chars))))
    return max(min_h, lines * line_h + 6)


def _split_data(data: Mapping[str, Any]):
    """Отделяет позиции товаров от служебных полей (место/срок/ссылка и т.п.)."""
    items, meta = [], {}
    for key, val in data.items():
        if isinstance(val, Mapping) and (
            "Наименование товара" in val or "Характеристики" in val or "нмцк" in val
        ):
            items.append(val)
        elif isinstance(val, (list, tuple)) and val and all(isinstance(v, Mapping) for v in val):
            items.extend(val)                       # вариант {'Товары': [ {...}, {...} ]}
        else:
            meta[str(key).strip().lower()] = val
    return items, meta


def _meta(meta: dict, *names, default=None):
    for n in names:
        if n.lower() in meta and meta[n.lower()] not in (None, ""):
            return meta[n.lower()]
    return default


def _offers(item: Mapping[str, Any]):
    """[(цена, ссылка), ...] длиной 6 — из 'Предложение N' / 'предложения'."""
    res = [(None, None)] * 6
    seq = item.get("предложения") or item.get("Предложения")
    if seq:
        for i, o in enumerate(list(seq)[:6]):
            res[i] = (o.get("цена"), o.get("ссылка")) if isinstance(o, Mapping) else (o, None)
    for i in range(1, 7):
        o = item.get(f"Предложение {i}") or item.get(f"предложение {i}")
        if o is None:
            continue
        res[i - 1] = (o.get("цена"), o.get("ссылка")) if isinstance(o, Mapping) else (o, None)
    return [(_num(p), l) for p, l in res]


# --------------------------------------------------------------------------- #
#  Основная функция
# --------------------------------------------------------------------------- #
def create_raschet_xlsx(
    data: Mapping[str, Any],
    filename: str = "РАСЧЕТ.xlsx",
    *,
    sheet_name: str = "расчет",
    transport: Any = None,          # транспортные расходы (ячейка "Транспортные")
    char_quotes: bool = False,      # True -> "параметр": "значение" (в кавычках)
    iferror: bool = False,          # True -> пустые предложения не дают #NUM!
    max_purchase_k: float = 0.7,    # коэффициент "Максимальная закупочная цена"
    bid_markup: float = 1.3,        # коэффициент "Подача"
) -> str:
    """Строит xlsx-расчет по словарю и возвращает путь к сохраненному файлу."""
    items, meta = _split_data(data)
    if not items:
        raise ValueError("В словаре не найдено ни одной позиции товара")

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name

    # ---------------- шапка (строки 3-6) ---------------- #
    ws["A3"], ws["B3"] = "№ п/п", "Наименование"
    ws["F3"], ws["G3"] = "Ед. изм.", "Кол-во"
    ws["H3"], ws["I3"] = "Ед. изм.", "Кол-во"
    ws["J3"], ws["K3"] = "Ед. изм.", "Количество"
    for col, title in (("C", "Характеристики"), ("D", "Характеристики факт"), ("E", "Статус"),
                       ("L", "нмцк"), ("M", "Сумма"), ("N", "Максимальная закупочная цена")):
        ws[f"{col}4"] = title
    ws["F4"], ws["H4"] = "ВЕС", "ОБЪЕМ"
    ws["F6"], ws["G6"], ws["H6"], ws["I6"] = "Ед.", "всего", "Ед.", "всего"
    for i, col in enumerate(OFFER_COLS, start=1):
        nxt = get_column_letter(ws[f"{col}4"].column + 1)
        ws[f"{col}4"] = f"Предложение {i}"
        ws.merge_cells(f"{col}4:{nxt}4")
        ws.merge_cells(f"{col}5:{nxt}5")
        ws[f"{col}6"], ws[f"{nxt}6"] = "Цена", "Ссылка"
    ws["AA4"] = "Выбранное предложение"
    ws["AA6"], ws["AB6"] = "Цена", "Сумма"

    for rng in ("A3:A6", "B3:B6", "C4:C6", "D4:D6", "E4:E6", "J3:J6", "K3:K6",
                "L4:L6", "M4:M6", "N4:N6", "F4:G5", "H4:I5", "AA4:AB4", "AA5:AB5"):
        ws.merge_cells(rng)

    for row in ws.iter_rows(min_row=3, max_row=6, min_col=1, max_col=28):
        for c in row:
            c.border, c.alignment = BOX, CENTER
            c.font = Font(name=CAL if c.column >= 15 else TNR, size=11)
    for col in ("L", "M", "N", "O", "Q", "S", "U", "W", "Y", "AA", "AB"):
        for r in (4, 5, 6):
            ws[f"{col}{r}"].number_format = NUM_FMT

    for r, h in ((3, 30.0), (4, 15.0), (5, 36.95), (6, 15.0)):
        ws.row_dimensions[r].height = h

    # ---------------- товары ---------------- #
    for i, item in enumerate(items):
        r = FIRST_ROW + i
        chars = _chars_text(item.get("Характеристики"), char_quotes)
        fact = _chars_text(item.get("Характеристики факт"), char_quotes)

        ws[f"A{r}"] = i + 1
        ws[f"B{r}"] = item.get("Наименование товара") or item.get("наименование") or ""
        ws[f"C{r}"] = chars
        ws[f"D{r}"] = fact
        ws[f"E{r}"] = item.get("Статус") or item.get("статус")
        ws[f"F{r}"] = _num(item.get("вес") or item.get("ВЕС") or item.get("вес ед."))
        ws[f"G{r}"] = f"=F{r}*K{r}"
        ws[f"H{r}"] = _num(item.get("объем") or item.get("ОБЪЕМ") or item.get("объем ед."))
        ws[f"I{r}"] = f"=H{r}*K{r}"
        ws[f"J{r}"] = item.get("единица измерения") or item.get("ед. изм.") or "шт"
        ws[f"K{r}"] = _num(item.get("количество") or item.get("Количество"))
        ws[f"L{r}"] = _num(item.get("нмцк") or item.get("НМЦК"))
        ws[f"M{r}"] = f"=K{r}*L{r}"
        ws[f"N{r}"] = f"=L{r}*{max_purchase_k}"

        for (price, link), col in zip(_offers(item), OFFER_COLS):
            nxt = get_column_letter(ws[f"{col}{r}"].column + 1)
            ws[f"{col}{r}"] = price
            if link:
                ws[f"{nxt}{r}"] = link
                ws[f"{nxt}{r}"].hyperlink = link
                ws[f"{nxt}{r}"].font = Font(name=CAL, size=11, color="FF0000FF", underline="single")

        small = f'SMALL(O{r}:Y{r},COUNTIF(O{r}:Y{r},"<=0")+1)'
        ws[f"AA{r}"] = f'=IFERROR({small},"")' if iferror else f"={small}"
        ws[f"AB{r}"] = f'=IFERROR(AA{r}*K{r},"")' if iferror else f"=AA{r}*K{r}"

        for c in ws[r][:28]:
            c.border = BOX
            c.font = Font(name=TNR, size=11)
            c.alignment = CENTER
        for col in ("B", "C", "D"):
            ws[f"{col}{r}"].alignment = LEFT
        ws[f"G{r}"].font = Font(name=CAL, size=11, bold=True)
        ws[f"H{r}"].number_format = "0.000"
        ws[f"I{r}"].font = Font(name=TNR, size=12)
        ws[f"I{r}"].number_format = "0.00"
        ws[f"L{r}"].font = Font(name=TNR, size=10)
        ws[f"L{r}"].number_format = NUM_FMT
        for col in ("M", "N"):
            ws[f"{col}{r}"].number_format = ACC_FMT
        for col in OFFER_COLS:
            nxt = get_column_letter(ws[f"{col}{r}"].column + 1)
            ws[f"{col}{r}"].font = Font(name=CAL, size=11)
            ws[f"{col}{r}"].alignment = Alignment(horizontal="right", vertical="center")
            ws[f"{col}{r}"].number_format = NUM_FMT
            ws[f"{nxt}{r}"].alignment = CENTER
        for col in ("AA", "AB"):
            ws[f"{col}{r}"].font = Font(name=CAL, size=11)
            ws[f"{col}{r}"].number_format = NUM_FMT

        ws.row_dimensions[r].height = max(_height(chars, WIDTHS["C"] * 0.95, 45),
                                          _height(fact, WIDTHS["D"] * 0.95, 0))

    last = FIRST_ROW + len(items) - 1
    t = last + 1                                   # строка ИТОГО

    # ---------------- итоги и расчет подачи ---------------- #
    ws[f"F{t}"], ws[f"H{t}"] = "кг", "м3"
    ws[f"G{t}"] = f"=SUM(G{FIRST_ROW}:G{last})"
    ws[f"I{t}"] = f"=SUM(I{FIRST_ROW}:I{last})"
    ws[f"M{t}"] = f"=SUM(M{FIRST_ROW}:M{last})"
    ws[f"AA{t}"] = "ИТОГО:"
    ws[f"AB{t}"] = f"=SUM(AB{FIRST_ROW}:AB{last})"

    ws[f"AA{t+1}"] = "Комиссия площадки:"
    ws[f"AB{t+1}"] = f"=IF(M{t}*0.01>2000,2000,M{t}*0.01)"
    ws[f"AA{t+2}"] = "Транспортные:"
    ws[f"AB{t+2}"] = _num(transport if transport is not None else _meta(meta, "Транспортные"))
    ws[f"AA{t+3}"] = "ВСЕГО:"
    ws[f"AB{t+3}"] = f"=AB{t}+AB{t+1}+AB{t+2}"
    ws[f"AA{t+4}"] = "Разница"
    ws[f"AB{t+4}"] = f"=AB{t+5}-AB{t+3}"
    ws[f"AC{t+4}"] = f"=AC{t+5}-AB{t+3}"
    ws[f"AA{t+5}"] = "Подача"
    ws[f"AB{t+5}"] = f"=AB{t+3}*{bid_markup}"
    ws[f"AC{t+5}"] = f"=IF(AB{t+5}>M{t},M{t},AB{t+5})"
    ws[f"AC{t+6}"] = (f'=IFERROR(AC{t+5}/AB{t+3}-100%,"")' if iferror
                      else f"=AC{t+5}/AB{t+3}-100%")
    ws.merge_cells(f"Y{t+7}:AA{t+7}")
    ws[f"Y{t+7}"] = "Налог на прибыль и 50% итого"
    ws[f"AB{t+7}"] = f"=AB{t+4}*0.9/2"
    ws[f"AC{t+7}"] = f"=AC{t+4}*0.9/2"

    for r in range(t, t + 8):
        for col in ("AA", "AB", "AC"):
            c = ws[f"{col}{r}"]
            c.font = Font(name=CAL, size=11, bold=(r in (t, t + 3) and col in ("AA", "AB")))
            c.number_format = NUM_FMT
            if col == "AA":
                c.alignment = RIGHT
    for col in ("F", "H"):
        ws[f"{col}{t}"].font = Font(name=CAL, size=11)
        ws[f"{col}{t}"].alignment = Alignment(horizontal="center")
    for col in ("G", "I", "M"):
        ws[f"{col}{t}"].font = Font(name=CAL, size=11, bold=True)
    ws[f"H{t}"].number_format = "0.000"
    ws[f"I{t}"].number_format = "0.00"
    ws[f"M{t}"].number_format = NUM_FMT
    ws[f"AC{t+4}"].number_format = RUB_FMT
    ws[f"AC{t+5}"].number_format = ACC_FMT
    ws[f"AC{t+6}"].number_format = "0%"
    for r in (t + 3, t + 4, t + 5, t + 6, t + 7):
        for col in ("AA", "AB"):
            ws[f"{col}{r}"].border = BOX
    ws[f"AC{t+7}"].border = BOX
    ws[f"AA{t+5}"].fill = GREEN
    ws[f"Y{t+7}"].alignment = RIGHT
    ws[f"Y{t+7}"].border = BOX

    # ---------------- левый блок (сроки, место, ссылка) ---------------- #
    def _block(row, title, value, fill, bold=False, span=1, height=None):
        ws.merge_cells(f"B{row}:C{row+span-1}")
        ws[f"B{row}"] = title
        if span > 1:
            ws.merge_cells(f"D{row}:D{row+span-1}")
        ws[f"D{row}"] = value
        for r in range(row, row + span):
            for col in ("B", "C", "D"):
                c = ws[f"{col}{r}"]
                c.border = BOX
                c.fill = fill
                c.font = Font(name=CAL, size=12, bold=bold)
                c.alignment = LEFT
        if height:
            ws.row_dimensions[row].height = height

    deadline = _meta(meta, "Срок поставки", "Срок поставки Товара", default="")
    place = _meta(meta, "Место поставки", "Место поставки Товара", default="")
    link = _meta(meta, "Ссылка", "Ссылка закупки", default="")
    contract = _meta(meta, "Дата и номер заключения контракта", default="")

    _block(t + 3, "Срок поставки:", deadline, YELLOW, span=2,
           height=_height(str(deadline), 60, 30))
    _block(t + 5, "Место поставки:", place, ORANGE, span=2,
           height=_height(str(place), 60, 60))
    _block(t + 7, "Ссылка", link, WHITE, bold=True, height=30)
    if link:
        ws[f"D{t+7}"].hyperlink = link
        ws[f"D{t+7}"].font = Font(name=CAL, size=12, color="FF0000FF", underline="single")
        ws[f"D{t+7}"].alignment = CENTER
    _block(t + 8, "", "", YELLOW)
    _block(t + 9, "Дата и номер заключения контракта:", contract, ORANGE, bold=True, height=30)

    # ---------------- общие настройки листа ---------------- #
    for col, w in WIDTHS.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = f"D{FIRST_ROW}"
    ws.sheet_view.zoomScale = 85
    ws.sheet_view.zoomScaleNormal = 85
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(filename)
    return filename


def dict_to_text(data: dict,
                 skip_keys=("нмцк",),
                 money_keys=("максимальная закупочная стоимость",)) -> str:
    """Преобразует словарь с товарами в удобочитаемый текст."""

    def flatten(d: dict):
        # Разворачивает вложенные словари ('Характеристики' и т.п.) в плоский список пар
        for k, v in d.items():
            if k in skip_keys:
                continue
            if isinstance(v, dict):
                yield from flatten(v)
            else:
                if k in money_keys and not str(v).strip().endswith("руб"):
                    v = f"{v} руб"
                yield k, v

    blocks, info = [], []
    for key, value in data.items():
        if isinstance(value, dict):          # это товар
            lines = [f"{key}:"]
            lines += [f"{k}: {v}" for k, v in flatten(value)]
            blocks.append("\n".join(lines))
        else:                                # место/срок поставки, ссылка и т.п.
            info.append(f"{key}: {value}")
    if info:
        blocks.append("\n".join(info))
    return "\n\n".join(blocks)