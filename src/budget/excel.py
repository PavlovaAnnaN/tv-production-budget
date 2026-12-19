"""Сборка сметы в Excel с живыми формулами.

Структура книги:
  Сводная          — города: мероприятия, общая сумма затрат, контроль лимита
  Аналитика        — структура расходов, календарь по месяцам, графики
  Детальная смета  — статьи × города (SUMIF по листам городов)
  Мероприятия      — реестр всех мероприятий сезона с бюджетами
  <Город> …        — статьи × мероприятия города
  Проверки         — контрольные сверки формулами + результат проверок Python
  Параметры        — налоговая нагрузка, лимиты (единственное место для их правки)
  Справочник       — группы и статьи
"""
from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col
from openpyxl.worksheet.worksheet import Worksheet

from .calc import MONTHS
from .model import Project
from .validate import Issue

# --- оформление -------------------------------------------------------------
NAVY = "1F3A5F"
F_HEADER = PatternFill("solid", fgColor=NAVY)
F_GROUP = PatternFill("solid", fgColor="DCE6F1")
F_TOTAL = PatternFill("solid", fgColor="FFF2CC")
F_INPUT = PatternFill("solid", fgColor="F7FBFF")
F_OK = PatternFill("solid", fgColor="D9F2D9")
F_BAD = PatternFill("solid", fgColor="F8D7DA")
WHITE_B = Font(bold=True, color="FFFFFF")
BOLD = Font(bold=True)
TITLE = Font(bold=True, size=14, color=NAVY)
MUTED = Font(italic=True, color="7F7F7F")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="center")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
MONEY = '#,##0;-#,##0;"–"'
PCT = "0.0%"

TAX = "Параметры!$B$6"
NET_LABEL, TAX_LABEL, GROSS_LABEL = "Сумма", "Налоги", "Бюджет"

# Цвета блоков «Сводной»: (шапка, заливка данных)
BAND_CITY = ("1F3A5F", "FFFFFF")
BAND_LIMIT = ("9C5B1B", "FDF5EC")
THICK = Side(style="medium", color="1F3A5F")


def q(name: str) -> str:
    """Имя листа в кавычках для формул."""
    return "'" + name.replace("'", "''") + "'"


def header(ws: Worksheet, row: int, values: list[str], start: int = 1) -> None:
    for i, v in enumerate(values):
        c = ws.cell(row, start + i, v)
        c.fill, c.font, c.alignment, c.border = F_HEADER, WHITE_B, CENTER, BOX


def style_row(ws: Worksheet, row: int, c1: int, c2: int, fill=None, font=None, fmt=None) -> None:
    for c in range(c1, c2 + 1):
        cell = ws.cell(row, c)
        cell.border = BOX
        if fill:
            cell.fill = fill
        if font:
            cell.font = font
        if fmt and c > 1:
            cell.number_format = fmt


def sheet_title(ws: Worksheet, title: str, subtitle: str) -> None:
    ws["A1"] = title
    ws["A1"].font = TITLE
    ws["A2"] = subtitle
    ws["A2"].font = MUTED
    ws.sheet_view.showGridLines = False


# --- листы ------------------------------------------------------------------
def build_params(wb: Workbook, p: Project) -> None:
    ws = wb.create_sheet("Параметры")
    sheet_title(ws, p.name, "Действуют во всей книге")
    rows = [("Сезон", p.season), ("Валюта", p.currency), ("Налоговая нагрузка", p.tax_rate)]
    for i, (k, v) in enumerate(rows, start=4):
        ws.cell(i, 1, k).font = BOLD
        ws.cell(i, 2, v).fill = F_INPUT
        style_row(ws, i, 1, 2)
    ws["B6"].number_format = PCT
    ws["C6"] = "Бюджет = Сумма / (1 − B6)"
    ws["C6"].font = MUTED
    header(ws, 10, ["Город", "Лимит"])
    for i, (city, limit) in enumerate(p.limits.items(), start=11):
        ws.cell(i, 1, city)
        ws.cell(i, 2, limit).number_format = MONEY
        ws.cell(i, 2).fill = F_INPUT
        style_row(ws, i, 1, 2)
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 30


def build_reference(wb: Workbook, p: Project) -> None:
    ws = wb.create_sheet("Справочник")
    sheet_title(ws, p.name, "Порядок строк — как в смете")
    header(ws, 4, ["Раздел", "Статья"])
    r = 5
    for g in p.groups:
        for a in g.articles:
            ws.cell(r, 1, g.name)
            ws.cell(r, 2, a)
            style_row(ws, r, 1, 2)
            r += 1
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 32
    ws.auto_filter.ref = f"A4:B{r - 1}"


def article_rows(p: Project, first_row: int) -> tuple[list[tuple[int, str, str]], dict[str, int], int]:
    """Раскладка строк: [(row, kind, label)], строки групп, номер последней строки."""
    layout, group_rows, r = [], {}, first_row
    for g in p.groups:
        layout.append((r, "group", g.name))
        group_rows[g.name] = r
        r += 1
        for a in g.articles:
            layout.append((r, "article", a))
            r += 1
    return layout, group_rows, r - 1


def build_city(wb: Workbook, p: Project, city) -> dict:
    ws = wb.create_sheet(city.name[:31])
    n = len(city.events)
    c_first, c_last = 4, 3 + max(n, 1)
    L_first, L_last = col(c_first), col(c_last)
    sheet_title(ws, p.name, f"{city.name} · сезон {p.season} · {p.currency}")

    header(ws, 4, ["Статья / мероприятие", "Итого", "Доля"] + [e.name for e in city.events])
    meta = [("ID", lambda e: e.id), ("Дата", lambda e: e.date), ("Площадка", lambda e: e.venue)]
    for i, (label, get) in enumerate(meta, start=5):
        ws.cell(i, 1, label).font = BOLD
        for j, e in enumerate(city.events):
            c = ws.cell(i, c_first + j, get(e))
            c.alignment = CENTER
            if label == "Дата":
                c.number_format = "DD.MM.YYYY"
        style_row(ws, i, 1, c_last)
    ws.row_dimensions[7].height = 30

    layout, group_rows, last = article_rows(p, first_row=10)
    net_row, tax_row, gross_row = last + 2, last + 3, last + 4

    for r, kind, label in layout:
        ws.cell(r, 1, label)
        if kind == "group":
            g = next(g for g in p.groups if g.name == label)
            a1, a2 = r + 1, r + len(g.articles)
            for c in range(c_first, c_last + 1):
                ws.cell(r, c, f"=SUM({col(c)}{a1}:{col(c)}{a2})")
            style_row(ws, r, 1, c_last, F_GROUP, BOLD, MONEY)
        else:
            ws.cell(r, 1).alignment = Alignment(indent=1)
            for j, e in enumerate(city.events):
                v = e.costs.get(label)
                cell = ws.cell(r, c_first + j, v if v else None)
                cell.fill = F_INPUT
            style_row(ws, r, 1, c_last, fmt=MONEY)
        ws.cell(r, 2, f"=SUM({L_first}{r}:{L_last}{r})")
        ws.cell(r, 3, f"=IF($B${net_row}=0,0,B{r}/$B${net_row})").number_format = PCT

    group_sum = lambda L: "=" + "+".join(f"{L}{group_rows[g.name]}" for g in p.groups)
    ws.cell(net_row, 1, NET_LABEL)
    ws.cell(tax_row, 1, TAX_LABEL)
    ws.cell(gross_row, 1, GROSS_LABEL)
    for c in [2] + list(range(c_first, c_last + 1)):
        L = col(c)
        ws.cell(net_row, c, group_sum(L))
        ws.cell(tax_row, c, f"={L}{gross_row}-{L}{net_row}")
        ws.cell(gross_row, c, f"={L}{net_row}/(1-{TAX})")
    ws.cell(net_row, 3, f"=IF($B${net_row}=0,0,B{net_row}/$B${net_row})").number_format = PCT
    for r in (net_row, tax_row):
        style_row(ws, r, 1, c_last, F_TOTAL, BOLD, MONEY)
    style_row(ws, gross_row, 1, c_last, F_HEADER, WHITE_B, MONEY)
    ws.cell(net_row, 3).number_format = PCT

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 17
    ws.column_dimensions["C"].width = 8
    for c in range(c_first, c_last + 1):
        ws.column_dimensions[col(c)].width = 17
    ws.row_dimensions[4].height = 46
    ws.freeze_panes = "D10"
    return {"ws": ws, "net_row": net_row, "tax_row": tax_row, "gross_row": gross_row,
            "c_first": c_first, "c_last": c_last}


def build_detail(wb: Workbook, p: Project) -> dict:
    ws = wb.create_sheet("Детальная смета")
    sheet_title(ws, p.name, f"Сезон {p.season} · {p.currency}")
    cities = [c.name for c in p.cities]
    n = len(cities)
    c_tot, c_share = 2 + n, 3 + n
    header(ws, 4, ["Статья"] + cities + ["ИТОГО", "Доля"])
    ws.cell(5, 1, "Количество мероприятий").font = BOLD
    for j, name in enumerate(cities):
        ws.cell(5, 2 + j, f"=COUNTA({q(name)}!$D$5:$AZ$5)")
    ws.cell(5, c_tot, f"=SUM(B5:{col(c_tot - 1)}5)")
    style_row(ws, 5, 1, c_share)

    layout, group_rows, last = article_rows(p, first_row=7)
    net_row, tax_row, gross_row = last + 2, last + 3, last + 4
    rows = layout + [(net_row, "net", NET_LABEL), (tax_row, "tax", TAX_LABEL), (gross_row, "gross", GROSS_LABEL)]
    for r, kind, label in rows:
        ws.cell(r, 1, label)
        for j, name in enumerate(cities):
            ws.cell(r, 2 + j, f"=SUMIF({q(name)}!$A:$A,$A{r},{q(name)}!$B:$B)")
        ws.cell(r, c_tot, f"=SUM(B{r}:{col(c_tot - 1)}{r})")
        if kind in ("group", "article", "net"):
            ws.cell(r, c_share, f"=IF(${col(c_tot)}${net_row}=0,0,{col(c_tot)}{r}/${col(c_tot)}${net_row})")
        if kind == "group":
            style_row(ws, r, 1, c_share, F_GROUP, BOLD, MONEY)
        elif kind == "article":
            ws.cell(r, 1).alignment = Alignment(indent=1)
            style_row(ws, r, 1, c_share, fmt=MONEY)
        elif kind == "gross":
            style_row(ws, r, 1, c_share, F_HEADER, WHITE_B, MONEY)
        else:
            style_row(ws, r, 1, c_share, F_TOTAL, BOLD, MONEY)
        ws.cell(r, c_share).number_format = PCT

    ws.column_dimensions["A"].width = 30
    for c in range(2, c_share + 1):
        ws.column_dimensions[col(c)].width = 17
    ws.column_dimensions[col(c_share)].width = 8
    ws.row_dimensions[4].height = 32
    ws.freeze_panes = "B6"
    return {"ws": ws, "net_row": net_row, "tax_row": tax_row, "gross_row": gross_row,
            "group_rows": group_rows, "c_tot": c_tot}


def build_events(wb: Workbook, p: Project, city_info: dict) -> dict:
    ws = wb.create_sheet("Мероприятия")
    sheet_title(ws, p.name, f"Сезон {p.season} · {p.currency}")
    cols = ["№", "Город", "ID", "Мероприятие", "Дата", "Месяц", "Площадка", NET_LABEL, TAX_LABEL, GROSS_LABEL]
    header(ws, 4, cols)
    rows = []
    for city in p.cities:
        info = city_info[city.name]
        for j, e in enumerate(city.events):
            rows.append((e.date, city.name, e, col(info["c_first"] + j), info))
    rows.sort(key=lambda x: (x[0], x[1]))
    r = 5
    for i, (_, cname, e, L, info) in enumerate(rows, start=1):
        sh = q(cname)
        vals = [i, cname, e.id, e.name, e.date, f"=IF(E{r}=\"\",\"\",MONTH(E{r}))", e.venue,
                f"={sh}!{L}{info['net_row']}", f"={sh}!{L}{info['tax_row']}", f"={sh}!{L}{info['gross_row']}"]
        for c, v in enumerate(vals, start=1):
            ws.cell(r, c, v)
        style_row(ws, r, 1, len(cols), fmt=MONEY)
        ws.cell(r, 1).number_format = "0"
        ws.cell(r, 5).number_format = "DD.MM.YYYY"
        ws.cell(r, 6).number_format = "0"
        r += 1
    first, last = 5, r - 1
    ws.cell(r, 1, "ИТОГО")
    for c in (8, 9, 10):
        ws.cell(r, c, f"=SUBTOTAL(9,{col(c)}{first}:{col(c)}{last})")
    style_row(ws, r, 1, len(cols), F_TOTAL, BOLD, MONEY)
    ws.auto_filter.ref = f"A4:{col(len(cols))}{last}"
    for c, w in zip(range(1, 11), [5, 18, 9, 26, 12, 9, 30, 15, 13, 15]):
        ws.column_dimensions[col(c)].width = w
    ws.freeze_panes = "A5"
    return {"first": first, "last": last, "total_row": r}


def build_summary(wb: Workbook, p: Project, detail: dict, events: dict) -> dict:
    """«Сводная» — минимальная таблица: города, мероприятия, общая сумма затрат и контроль лимита.
    Детализация по разделам и статьям — на листе «Детальная смета»."""
    ws = wb.create_sheet("Сводная", 0)
    sheet_title(ws, p.name, f"Сезон {p.season} · {p.currency}")
    D = q("Детальная смета")
    c_city, c_ev, c_gross, c_lim, c_left, c_stat = 1, 2, 3, 4, 5, 6
    bands = [(c_city, c_gross, "Смета", BAND_CITY),
             (c_lim, c_stat, "Контроль", BAND_LIMIT)]
    band_of = {c: b for b in bands for c in range(b[0], b[1] + 1)}
    band_starts = {b[0] for b in bands}
    last_col = c_stat

    hr, hc = 4, 5
    for b1, b2, title, (dark, _) in bands:
        ws.merge_cells(start_row=hr, start_column=b1, end_row=hr, end_column=b2)
        ws.cell(hr, b1, title)
        for c in range(b1, b2 + 1):
            x = ws.cell(hr, c)
            x.fill, x.font, x.alignment = PatternFill("solid", fgColor=dark), WHITE_B, CENTER
    titles = ["Город", "Количество\nмероприятий", "Бюджет", "Лимит", "Остаток", "Статус"]
    for c, t in enumerate(titles, start=1):
        x = ws.cell(hc, c, t)
        x.fill = PatternFill("solid", fgColor=band_of[c][3][0])
        x.font, x.alignment = WHITE_B, CENTER
    ws.row_dimensions[hr].height = 22
    ws.row_dimensions[hc].height = 30

    first = hc + 1
    r = first
    for j, city in enumerate(p.cities):
        L = col(2 + j)
        ws.cell(r, c_city, city.name)
        ws.cell(r, c_ev, f"={D}!{L}5")
        ws.cell(r, c_gross, f"={D}!{L}{detail['gross_row']}")
        ws.cell(r, c_lim, f"=IFERROR(VLOOKUP(A{r},Параметры!$A$11:$B$60,2,0),\"\")")
        ws.cell(r, c_left, f"=IF(D{r}=\"\",\"\",D{r}-C{r})")
        ws.cell(r, c_stat, f"=IF(D{r}=\"\",\"—\",IF(C{r}>D{r},\"Превышен\",\"В лимите\"))")
        r += 1
    last, tot = r - 1, r
    ws.cell(tot, c_city, "ИТОГО")
    for c in (c_ev, c_gross, c_lim, c_left):
        ws.cell(tot, c, f"=SUM({col(c)}{first}:{col(c)}{last})")
    ws.cell(tot, c_stat, f"=IF(COUNTIF(F{first}:F{last},\"Превышен\")>0,"
                         f"\"Превышений: \"&COUNTIF(F{first}:F{last},\"Превышен\"),\"Все в лимите\")")

    for rr in range(first, tot + 1):
        is_tot = rr == tot
        ws.row_dimensions[rr].height = 24
        for c in range(1, last_col + 1):
            x = ws.cell(rr, c)
            x.fill = F_TOTAL if is_tot else PatternFill("solid", fgColor=band_of[c][3][1] if c > c_gross or (rr - first) % 2 == 0 else "EEF2F7")
            x.font = BOLD if is_tot or c == c_city else Font()
            x.border = Border(left=THICK if c in band_starts else THIN,
                              right=THICK if c == last_col else THIN,
                              top=THICK if is_tot else THIN,
                              bottom=THICK if is_tot else THIN)
            x.alignment = Alignment(horizontal="center" if c in (c_ev, c_stat) else None, vertical="center")
            if c in (c_gross, c_lim, c_left):
                x.number_format = MONEY
        ws.cell(rr, c_gross).font = Font(bold=True, color=NAVY)

    stat = f"F{first}:F{tot}"
    ws.conditional_formatting.add(stat, FormulaRule(formula=[f'OR(F{first}="Превышен",LEFT(F{first},10)="Превышений")'],
                                                    fill=F_BAD, font=Font(bold=True, color="9C0006")))
    ws.conditional_formatting.add(stat, FormulaRule(formula=[f'OR(F{first}="В лимите",F{first}="Все в лимите")'],
                                                    fill=F_OK, font=Font(color="1E6B1E")))
    ws.conditional_formatting.add(f"E{first}:E{tot}",
                                  CellIsRule(operator="lessThan", formula=["0"], font=Font(color="C00000", bold=True)))


    for c, w in zip("ABCDEF", [24, 18, 22, 16, 15, 21]):
        ws.column_dimensions[c].width = w
    ws.freeze_panes = ws.cell(first, 1)
    return {"city_first": first, "city_last": last, "city_total": tot,
            "col_gross": "C", "col_status": "F"}


def build_analytics(wb: Workbook, p: Project, detail: dict, events: dict, summ: dict) -> dict:
    """«Аналитика» — структура расходов, календарь по месяцам и графики."""
    ws = wb.create_sheet("Аналитика", 1)
    sheet_title(ws, p.name, f"Сезон {p.season} · {p.currency}")
    D = q("Детальная смета")
    E = "Мероприятия"
    ev_rng = lambda c: f"{E}!${c}${events['first']}:${c}${events['last']}"
    T = col(detail["c_tot"])

    t2 = 5
    header(ws, t2, ["Раздел", NET_LABEL, "Доля"])
    r = t2 + 1
    for g in p.groups:
        gr = detail["group_rows"][g.name]
        ws.cell(r, 1, g.name)
        ws.cell(r, 2, f"={D}!{T}{gr}")
        ws.cell(r, 3, f"=IF({D}!{T}{detail['net_row']}=0,0,B{r}/{D}!{T}{detail['net_row']})")
        style_row(ws, r, 1, 3, fmt=MONEY)
        ws.cell(r, 3).number_format = PCT
        r += 1
    g_first, g_last = t2 + 1, r - 1
    ws.cell(r, 1, "ИТОГО")
    ws.cell(r, 2, f"=SUM(B{g_first}:B{g_last})")
    ws.cell(r, 3, f"=SUM(C{g_first}:C{g_last})")
    style_row(ws, r, 1, 3, F_TOTAL, BOLD, MONEY)
    ws.cell(r, 3).number_format = PCT

    header(ws, t2, ["Месяц", "Количество мероприятий", GROSS_LABEL], start=5)
    for m in range(12):
        rr = t2 + 1 + m
        ws.cell(rr, 5, MONTHS[m])
        ws.cell(rr, 6, f"=COUNTIFS({ev_rng('F')},{m + 1})")
        ws.cell(rr, 7, f"=SUMIFS({ev_rng('J')},{ev_rng('F')},{m + 1})")
        style_row(ws, rr, 5, 7, fmt=MONEY)
        ws.cell(rr, 6).number_format = "0"
    m_first, m_last = t2 + 1, t2 + 12
    ws.cell(m_last + 1, 5, "ИТОГО")
    ws.cell(m_last + 1, 6, f"=SUM(F{m_first}:F{m_last})")
    ws.cell(m_last + 1, 7, f"=SUM(G{m_first}:G{m_last})")
    style_row(ws, m_last + 1, 5, 7, F_TOTAL, BOLD, MONEY)
    ws.cell(m_last + 1, 6).number_format = "0"

    # график по городам строится по данным «Сводной»
    sm = wb["Сводная"]
    gcol = sm[f"{summ['col_gross']}1"].column
    ch = BarChart()
    ch.type, ch.style, ch.title = "bar", 10, "По городам"
    ch.add_data(Reference(sm, min_col=gcol, min_row=summ["city_first"], max_row=summ["city_last"]))
    ch.set_categories(Reference(sm, min_col=1, min_row=summ["city_first"], max_row=summ["city_last"]))
    ch.legend, ch.height, ch.width = None, 7.5, 16
    ch.y_axis.numFmt = "#,##0"
    ws.add_chart(ch, "I4")

    ch2 = BarChart()
    ch2.type, ch2.style, ch2.title = "col", 10, "По месяцам"
    ch2.add_data(Reference(ws, min_col=7, min_row=t2, max_row=m_last), titles_from_data=True)
    ch2.set_categories(Reference(ws, min_col=5, min_row=m_first, max_row=m_last))
    ch2.legend, ch2.height, ch2.width = None, 7.5, 16
    ch2.y_axis.numFmt = "#,##0"
    ws.add_chart(ch2, "I21")

    for c, w in zip("ABCDEFG", [26, 16, 9, 3, 10, 17, 18]):
        ws.column_dimensions[c].width = w
    return {"ws": ws, "month_first": m_first, "month_last": m_last}


def build_checks(wb: Workbook, p: Project, detail: dict, events: dict, summ: dict, an: dict,
                 city_info: dict, issues: list[Issue]) -> None:
    ws = wb.create_sheet("Проверки")
    sheet_title(ws, p.name, "Пересчитываются при любом изменении")
    header(ws, 4, ["Лист", "Сверка", "Факт", "Ожидается", "Результат"])
    D, T = q("Детальная смета"), col(detail["c_tot"])
    ev = lambda c: f"Мероприятия!${c}${events['first']}:${c}${events['last']}"
    gross_total = f"=Сводная!{summ['col_gross']}{summ['city_total']}"
    S = summ["col_status"]
    mismatches = "+".join(
        f"(ABS({q(c.name)}!B{city_info[c.name]['net_row']}-SUM({q(c.name)}!"
        f"{col(city_info[c.name]['c_first'])}{city_info[c.name]['net_row']}:"
        f"{col(city_info[c.name]['c_last'])}{city_info[c.name]['net_row']}))>=1)"
        for c in p.cities)
    checks = [
        ("Сводная", "Реестр", gross_total, f"=SUM({ev('J')})"),
        ("Детальная смета", "Разделы",
         f"={D}!{T}{detail['net_row']}", "=" + "+".join(f"{D}!{T}{r}" for r in detail["group_rows"].values())),
        ("Аналитика", "Месяцы", f"=SUM(Аналитика!G{an['month_first']}:G{an['month_last']})", gross_total),
        ("Города", "Сумма столбцов", f"={mismatches}", 0, "count"),
        ("Мероприятия", "Даты", f"=COUNT({ev('E')})", f"=COUNTA({ev('C')})", "count"),
        ("Параметры", "Лимиты",
         f"=COUNTIF(Сводная!{S}{summ['city_first']}:{S}{summ['city_last']},\"Превышен\")", 0, "count", "warn"),
    ]
    r = 5
    for sheet, what, a, b, *kind in checks:
        bad = "ВНИМАНИЕ" if "warn" in kind else "ОШИБКА"
        for c, v in enumerate([sheet, what, a, b, f"=IF(ABS(C{r}-D{r})<1,\"OK\",\"{bad}\")"], start=1):
            ws.cell(r, c, v)
        style_row(ws, r, 1, 5, fmt="0" if kind else MONEY)
        ws.cell(r, 5).alignment = CENTER
        r += 1
    rng = f"E5:E{r - 1}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"OK"'], fill=F_OK))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"ОШИБКА"'], fill=F_BAD))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"ВНИМАНИЕ"'], fill=F_TOTAL))

    r += 2
    ws.cell(r, 1, "Исходные данные").font = BOLD
    ws.cell(r + 1, 1, f"Собрано {datetime.now():%d.%m.%Y %H:%M}").font = MUTED
    r += 2
    if not issues:
        ws.cell(r, 1, "✔ Замечаний нет").font = Font(color="2E7D32", bold=True)
    for it in issues:
        ws.cell(r, 1, str(it)).font = Font(color="C00000" if it.level == "error" else "B26A00")
        r += 1
    for c, w in zip("ABCDE", [20, 26, 16, 16, 14]):
        ws.column_dimensions[c].width = w


def build_workbook(p: Project, issues: list[Issue], out: str | Path) -> Path:
    wb = Workbook()
    wb.remove(wb.active)
    city_info = {c.name: build_city(wb, p, c) for c in p.cities}
    detail = build_detail(wb, p)
    events = build_events(wb, p, city_info)
    summ = build_summary(wb, p, detail, events)
    an = build_analytics(wb, p, detail, events, summ)
    build_checks(wb, p, detail, events, summ, an, city_info, issues)
    build_params(wb, p)
    build_reference(wb, p)

    order = ["Сводная", "Детальная смета", "Мероприятия", "Аналитика"] + [c.name for c in p.cities] + ["Проверки", "Параметры", "Справочник"]
    wb._sheets = [wb[n] for n in order]
    wb.active = 0
    for ws in wb.worksheets:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToHeight = 0
    wb["Сводная"].sheet_properties.tabColor = NAVY
    wb["Проверки"].sheet_properties.tabColor = "2E7D32"
    wb["Параметры"].sheet_properties.tabColor = "B26A00"
    wb.calculation.fullCalcOnLoad = True

    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out
