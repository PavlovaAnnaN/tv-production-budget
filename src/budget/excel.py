"""Сборка сметы в Excel с живыми формулами.

Структура книги:
  Сводная          — итоги по городам, разделам и месяцам, лимиты, графики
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
NET_LABEL, TAX_LABEL, GROSS_LABEL = "Итого без налогов", "Налоги", "Бюджет с налогами"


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
    sheet_title(ws, "Параметры проекта", "Меняйте значения только здесь — формулы во всей книге ссылаются на этот лист")
    rows = [("Проект", p.name), ("Сезон", p.season), ("Валюта", p.currency), ("Налоговая нагрузка", p.tax_rate)]
    for i, (k, v) in enumerate(rows, start=3):
        ws.cell(i, 1, k).font = BOLD
        ws.cell(i, 2, v).fill = F_INPUT
        style_row(ws, i, 1, 2)
    ws["B6"].number_format = PCT
    ws["C6"] = "Бюджет с налогами = Итого / (1 − нагрузка)"
    ws["C6"].font = MUTED
    header(ws, 10, ["Город", "Лимит бюджета (с налогами)"])
    for i, (city, limit) in enumerate(p.limits.items(), start=11):
        ws.cell(i, 1, city)
        ws.cell(i, 2, limit).number_format = MONEY
        ws.cell(i, 2).fill = F_INPUT
        style_row(ws, i, 1, 2)
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 30


def build_reference(wb: Workbook, p: Project) -> None:
    ws = wb.create_sheet("Справочник")
    sheet_title(ws, "Справочник статей", "Группы и статьи расходов. Порядок задаёт порядок строк во всех листах")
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
    sheet_title(ws, f"Смета: {city.name}", f"{p.name} · сезон {p.season} · суммы в {p.currency}")

    header(ws, 4, ["Статья / мероприятие", "Итого по городу", "Доля"] + [e.name for e in city.events])
    meta = [("ID", lambda e: e.id), ("Дата", lambda e: e.date), ("Формат", lambda e: e.type), ("Площадка", lambda e: e.venue)]
    for i, (label, get) in enumerate(meta, start=5):
        ws.cell(i, 1, label).font = BOLD
        for j, e in enumerate(city.events):
            c = ws.cell(i, c_first + j, get(e))
            c.alignment = CENTER
            if label == "Дата":
                c.number_format = "DD.MM.YYYY"
        style_row(ws, i, 1, c_last)
    ws.row_dimensions[8].height = 30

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
    sheet_title(ws, "Детальная смета по городам", "Статьи × города. Значения подтягиваются с листов городов через SUMIF")
    cities = [c.name for c in p.cities]
    n = len(cities)
    c_tot, c_share = 2 + n, 3 + n
    header(ws, 4, ["Статья"] + cities + ["ИТОГО", "Доля"])
    ws.cell(5, 1, "Мероприятий").font = BOLD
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
    sheet_title(ws, "Реестр мероприятий сезона", "Бюджеты подтягиваются с листов городов. Используйте фильтр по городу, формату или месяцу")
    cols = ["№", "Город", "ID", "Мероприятие", "Формат", "Дата", "Месяц", "Площадка",
            "Без налогов", "Налоги", "С налогами"]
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
        vals = [i, cname, e.id, e.name, e.type, e.date, f"=IF(F{r}=\"\",\"\",MONTH(F{r}))", e.venue,
                f"={sh}!{L}{info['net_row']}", f"={sh}!{L}{info['tax_row']}", f"={sh}!{L}{info['gross_row']}"]
        for c, v in enumerate(vals, start=1):
            ws.cell(r, c, v)
        style_row(ws, r, 1, len(cols), fmt=MONEY)
        ws.cell(r, 1).number_format = "0"
        ws.cell(r, 6).number_format = "DD.MM.YYYY"
        ws.cell(r, 7).number_format = "0"
        r += 1
    first, last = 5, r - 1
    ws.cell(r, 1, "ИТОГО")
    for c in (9, 10, 11):
        ws.cell(r, c, f"=SUBTOTAL(9,{col(c)}{first}:{col(c)}{last})")
    style_row(ws, r, 1, len(cols), F_TOTAL, BOLD, MONEY)
    ws.auto_filter.ref = f"A4:{col(len(cols))}{last}"
    for c, w in zip(range(1, 12), [5, 18, 9, 22, 20, 12, 8, 30, 15, 13, 15]):
        ws.column_dimensions[col(c)].width = w
    ws.freeze_panes = "A5"
    return {"first": first, "last": last, "total_row": r}


def build_summary(wb: Workbook, p: Project, detail: dict, events: dict) -> dict:
    ws = wb.create_sheet("Сводная", 0)
    sheet_title(ws, p.name, f"Сводная смета производства · сезон {p.season} · суммы в {p.currency}")
    D = q("Детальная смета")
    E = "Мероприятия"
    ev_rng = lambda c: f"{E}!${c}${events['first']}:${c}${events['last']}"

    # KPI
    kpis = [("Бюджет с налогами", f"={D}!{col(detail['c_tot'])}{detail['gross_row']}", MONEY),
            ("Без налогов", f"={D}!{col(detail['c_tot'])}{detail['net_row']}", MONEY),
            ("Мероприятий", f"=COUNTA({ev_rng('C')})", "0"),
            ("Городов", len(p.cities), "0"),
            ("Налоговая нагрузка", f"={TAX}", PCT)]
    for i, (label, f, fmt) in enumerate(kpis):
        c = 1 + i * 2
        ws.merge_cells(start_row=4, start_column=c, end_row=4, end_column=c + 1)
        ws.merge_cells(start_row=5, start_column=c, end_row=5, end_column=c + 1)
        ws.cell(4, c, label).font = Font(color="7F7F7F", size=9)
        v = ws.cell(5, c, f)
        v.font, v.number_format = Font(bold=True, size=16, color=NAVY), fmt
        v.alignment = Alignment(horizontal="left")

    # Таблица 1 — города
    t1 = 8
    ws.cell(t1 - 1, 1, "Бюджет по городам").font = BOLD
    header(ws, t1, ["Город", "Мероприятий", "Без налогов", "Налоги", "Бюджет с налогами", "Доля", "Лимит", "Остаток лимита", "Статус"])
    r = t1 + 1
    for j, city in enumerate(p.cities):
        L = col(2 + j)
        vals = [city.name, f"={D}!{L}5", f"={D}!{L}{detail['net_row']}", f"={D}!{L}{detail['tax_row']}",
                f"={D}!{L}{detail['gross_row']}", None,
                f"=IFERROR(VLOOKUP(A{r},Параметры!$A$11:$B$60,2,0),\"\")",
                f"=IF(G{r}=\"\",\"\",G{r}-E{r})",
                f"=IF(G{r}=\"\",\"—\",IF(E{r}>G{r},\"Превышен\",\"В лимите\"))"]
        for c, v in enumerate(vals, start=1):
            ws.cell(r, c, v)
        style_row(ws, r, 1, 9, fmt=MONEY)
        ws.cell(r, 2).number_format = "0"
        ws.cell(r, 9).alignment = CENTER
        r += 1
    c_first, c_last, tot = t1 + 1, r - 1, r
    for j in range(c_first, c_last + 1):
        ws.cell(j, 6, f"=IF($E${tot}=0,0,E{j}/$E${tot})").number_format = PCT
    ws.cell(tot, 1, "ИТОГО")
    for c in (2, 3, 4, 5, 7, 8):
        ws.cell(tot, c, f"=SUM({col(c)}{c_first}:{col(c)}{c_last})")
    ws.cell(tot, 6, f"=SUM(F{c_first}:F{c_last})")
    ws.cell(tot, 9, f"=IF(COUNTIF(I{c_first}:I{c_last},\"Превышен\")>0,\"Есть превышения\",\"Все в лимите\")")
    style_row(ws, tot, 1, 9, F_TOTAL, BOLD, MONEY)
    ws.cell(tot, 2).number_format = "0"
    ws.cell(tot, 6).number_format = PCT
    status = f"I{c_first}:I{tot}"
    ws.conditional_formatting.add(status, FormulaRule(formula=[f'OR(I{c_first}="Превышен",I{c_first}="Есть превышения")'], fill=F_BAD))
    ws.conditional_formatting.add(status, FormulaRule(formula=[f'OR(I{c_first}="В лимите",I{c_first}="Все в лимите")'], fill=F_OK))
    ws.conditional_formatting.add(f"H{c_first}:H{c_last}", CellIsRule(operator="lessThan", formula=["0"], font=Font(color="C00000", bold=True)))

    # Таблица 2 — разделы
    t2 = tot + 3
    ws.cell(t2 - 1, 1, "Структура расходов по разделам").font = BOLD
    header(ws, t2, ["Раздел", "Без налогов", "Доля"])
    r = t2 + 1
    T = col(detail["c_tot"])
    for g in p.groups:
        gr = detail["group_rows"][g.name]
        ws.cell(r, 1, g.name)
        ws.cell(r, 2, f"={D}!{T}{gr}")
        ws.cell(r, 3, f"=IF({D}!{T}{detail['net_row']}=0,0,B{r}/{D}!{T}{detail['net_row']})").number_format = PCT
        style_row(ws, r, 1, 3, fmt=MONEY)
        ws.cell(r, 3).number_format = PCT
        r += 1
    g_first, g_last = t2 + 1, r - 1
    ws.cell(r, 1, "ИТОГО")
    ws.cell(r, 2, f"=SUM(B{g_first}:B{g_last})")
    ws.cell(r, 3, f"=SUM(C{g_first}:C{g_last})")
    style_row(ws, r, 1, 3, F_TOTAL, BOLD, MONEY)
    ws.cell(r, 3).number_format = PCT

    # Таблица 3 — месяцы (справа от таблицы 2)
    ws.cell(t2 - 1, 5, "Календарь бюджета по месяцам").font = BOLD
    header(ws, t2, ["Месяц", "Мероприятий", "Бюджет с налогами"], start=5)
    for m in range(12):
        rr = t2 + 1 + m
        ws.cell(rr, 5, MONTHS[m])
        ws.cell(rr, 6, f"=COUNTIFS({ev_rng('G')},{m + 1})")
        ws.cell(rr, 7, f"=SUMIFS({ev_rng('K')},{ev_rng('G')},{m + 1})")
        style_row(ws, rr, 5, 7, fmt=MONEY)
        ws.cell(rr, 6).number_format = "0"
    m_first, m_last = t2 + 1, t2 + 12
    ws.cell(m_last + 1, 5, "ИТОГО")
    ws.cell(m_last + 1, 6, f"=SUM(F{m_first}:F{m_last})")
    ws.cell(m_last + 1, 7, f"=SUM(G{m_first}:G{m_last})")
    for c in range(5, 8):
        ws.cell(m_last + 1, c).fill, ws.cell(m_last + 1, c).font, ws.cell(m_last + 1, c).border = F_TOTAL, BOLD, BOX
    ws.cell(m_last + 1, 6).number_format = "0"
    ws.cell(m_last + 1, 7).number_format = MONEY

    # Графики
    ch = BarChart()
    ch.type, ch.style, ch.title = "bar", 10, "Бюджет с налогами по городам"
    ch.add_data(Reference(ws, min_col=5, min_row=t1, max_row=c_last), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=c_first, max_row=c_last))
    ch.legend, ch.height, ch.width = None, 7.5, 16
    ch.y_axis.numFmt = "#,##0"
    ws.add_chart(ch, "K7")

    ch2 = BarChart()
    ch2.type, ch2.style, ch2.title = "col", 10, "Бюджет по месяцам"
    ch2.add_data(Reference(ws, min_col=7, min_row=t2, max_row=m_last), titles_from_data=True)
    ch2.set_categories(Reference(ws, min_col=5, min_row=m_first, max_row=m_last))
    ch2.legend, ch2.height, ch2.width = None, 7.5, 16
    ch2.y_axis.numFmt = "#,##0"
    ws.add_chart(ch2, "K23")

    for c, w in zip("ABCDEFGHI", [26, 14, 16, 14, 18, 13, 18, 16, 18]):
        ws.column_dimensions[c].width = w
    ws.row_dimensions[t1].height = 32
    return {"city_first": c_first, "city_last": c_last, "city_total": tot,
            "month_first": m_first, "month_last": m_last}


def build_checks(wb: Workbook, p: Project, detail: dict, events: dict, summ: dict,
                 city_info: dict, issues: list[Issue]) -> None:
    ws = wb.create_sheet("Проверки")
    sheet_title(ws, "Контрольные проверки", "Сверки считаются формулами и обновляются при любом изменении сметы")
    header(ws, 4, ["Проверка", "Значение", "Ожидается", "Результат"])
    D, T = q("Детальная смета"), col(detail["c_tot"])
    ev = lambda c: f"Мероприятия!${c}${events['first']}:${c}${events['last']}"
    checks = [
        ("Сводная: бюджет = сумма бюджетов мероприятий",
         f"=Сводная!E{summ['city_total']}", f"=SUM({ev('K')})"),
        ("Детальная смета: итог = сумма разделов",
         f"={D}!{T}{detail['net_row']}", "=" + "+".join(f"{D}!{T}{r}" for r in detail["group_rows"].values())),
        ("Календарь: бюджет по месяцам = общий бюджет",
         f"=SUM(Сводная!G{summ['month_first']}:G{summ['month_last']})", f"=Сводная!E{summ['city_total']}"),
    ]
    for city in p.cities:
        i = city_info[city.name]
        sh = q(city.name)
        checks.append((f"{city.name}: итог = сумма мероприятий",
                       f"={sh}!B{i['net_row']}",
                       f"=SUM({sh}!{col(i['c_first'])}{i['net_row']}:{col(i['c_last'])}{i['net_row']})"))
    checks += [
        ("У всех мероприятий указана дата", f"=COUNT({ev('F')})", f"=COUNTA({ev('C')})"),
        ("Города с превышением лимита", f"=COUNTIF(Сводная!I{summ['city_first']}:I{summ['city_last']},\"Превышен\")", 0, "warn"),
    ]
    r = 5
    for name, a, b, *kind in checks:
        bad = "ВНИМАНИЕ" if kind else "ОШИБКА"
        ws.cell(r, 1, name)
        ws.cell(r, 2, a)
        ws.cell(r, 3, b)
        ws.cell(r, 4, f"=IF(ABS(B{r}-C{r})<1,\"OK\",\"{bad}\")")
        style_row(ws, r, 1, 4, fmt=MONEY)
        ws.cell(r, 4).alignment = CENTER
        r += 1
    rng = f"D5:D{r - 1}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"OK"'], fill=F_OK))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"ОШИБКА"'], fill=F_BAD))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"ВНИМАНИЕ"'], fill=F_TOTAL))

    r += 2
    ws.cell(r, 1, "Проверки исходных данных при сборке (Python)").font = BOLD
    ws.cell(r + 1, 1, f"Собрано: {datetime.now():%d.%m.%Y %H:%M}").font = MUTED
    r += 2
    if not issues:
        ws.cell(r, 1, "✔ Ошибок и предупреждений нет").font = Font(color="2E7D32", bold=True)
    for it in issues:
        ws.cell(r, 1, str(it)).font = Font(color="C00000" if it.level == "error" else "B26A00")
        r += 1
    ws.column_dimensions["A"].width = 52
    for c in "BCD":
        ws.column_dimensions[c].width = 18


def build_workbook(p: Project, issues: list[Issue], out: str | Path) -> Path:
    wb = Workbook()
    wb.remove(wb.active)
    city_info = {c.name: build_city(wb, p, c) for c in p.cities}
    detail = build_detail(wb, p)
    events = build_events(wb, p, city_info)
    summ = build_summary(wb, p, detail, events)
    build_checks(wb, p, detail, events, summ, city_info, issues)
    build_params(wb, p)
    build_reference(wb, p)

    order = ["Сводная", "Детальная смета", "Мероприятия"] + [c.name for c in p.cities] + ["Проверки", "Параметры", "Справочник"]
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
