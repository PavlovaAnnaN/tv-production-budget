"""Тесты: загрузка данных, проверки, расчёты и сверка формул Excel с эталоном Python."""
from __future__ import annotations

import copy
import shutil
import subprocess
from datetime import date
from pathlib import Path

import openpyxl
import pytest

from budget.calc import summary
from budget.excel import build_workbook
from budget.model import Event, load_project
from budget.validate import validate

DATA = Path(__file__).resolve().parents[1] / "data"


@pytest.fixture(scope="module")
def project():
    return load_project(DATA)


def test_load(project):
    assert len(project.cities) >= 2
    assert all(c.events for c in project.cities)
    # события внутри города отсортированы по дате
    for c in project.cities:
        dates = [e.date for e in c.events]
        assert dates == sorted(dates)


def test_demo_data_is_valid(project):
    errors = [i for i in validate(project) if i.level == "error"]
    assert errors == [], "\n".join(map(str, errors))


def test_validation_catches_bad_data(project):
    p = copy.deepcopy(project)
    city = p.cities[0]
    city.events.append(Event(id=city.events[0].id, name="Дубль", type="Кастинг", date=None, venue="",
                             costs={"Несуществующая статья": 100, "Монтаж": -5, "Ведущий": "много"}))
    messages = " | ".join(i.message for i in validate(p))
    for expected in ("повторяется", "не указана дата", "нет в справочнике", "отрицательная", "должна быть числом"):
        assert expected in messages


def test_validation_catches_group_article_clash(project):
    p = copy.deepcopy(project)
    p.groups[0].name = p.groups[1].articles[0]
    assert any("совпадает" in i.message for i in validate(p))


def test_out_of_season_date(project):
    p = copy.deepcopy(project)
    p.cities[0].events[0].date = date(p.season - 1, 12, 31)
    assert any("вне сезона" in i.message for i in validate(p))


def test_summary_consistency(project):
    s = summary(project)
    assert s["total_gross"] == pytest.approx(s["total_net"] / (1 - project.tax_rate))
    assert sum(c["gross"] for c in s["cities"]) == pytest.approx(s["total_gross"])
    assert sum(m["gross"] for m in s["months"]) == pytest.approx(s["total_gross"])
    assert sum(g["net"] for g in s["groups"]) == pytest.approx(s["total_net"])
    assert sum(e["gross"] for e in s["events"]) == pytest.approx(s["total_gross"])
    assert sum(c["share"] for c in s["cities"]) == pytest.approx(1.0)


def test_workbook_structure(project, tmp_path):
    out = build_workbook(project, [], tmp_path / "s.xlsx")
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames[:4] == ["Сводная", "Детальная смета", "Мероприятия", "Аналитика"]
    for c in project.cities:
        assert c.name in wb.sheetnames
    assert {"Проверки", "Параметры", "Справочник"} <= set(wb.sheetnames)


SOFFICE = shutil.which("soffice") or shutil.which("libreoffice")


@pytest.mark.skipif(not SOFFICE, reason="LibreOffice не установлен — сверка формул пропущена")
def test_excel_formulas_match_python(project, tmp_path):
    """Пересчитываем книгу в LibreOffice и сверяем каждую формулу с расчётом в Python."""
    src = build_workbook(project, [], tmp_path / "src" / "smeta.xlsx")
    outdir = tmp_path / "calc"
    subprocess.run([SOFFICE, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", str(outdir), str(src)],
                   check=True, capture_output=True, timeout=180)
    wb = openpyxl.load_workbook(outdir / "smeta.xlsx", data_only=True)
    s = summary(project)

    # нет ячеек с ошибками формул
    bad = [(ws.title, c.coordinate, c.value) for ws in wb.worksheets for row in ws.iter_rows() for c in row
           if isinstance(c.value, str) and c.value.startswith(("#", "Err:"))]
    assert bad == []

    # бюджеты городов на «Сводной» совпадают с Python
    ws = wb["Сводная"]
    head = [c.value for c in ws[5]]
    i_net = head.index("Без налогов")
    i_gross = head.index("Бюджет\nс налогами")
    i_stat = head.index("Статус")
    rows = {r[0]: r for r in ws.iter_rows(min_row=6, values_only=True) if r[0]}
    for c in s["cities"]:
        row = rows[c["city"]]
        assert row[1] == c["events"]
        assert row[i_net] == pytest.approx(c["net"])
        assert row[i_gross] == pytest.approx(c["gross"])
        # суммы по разделам совпадают с Python
        for k, g in enumerate(project.groups):
            assert row[2 + k] == pytest.approx(c["groups"][g.name])
        expected = "Превышен" if c["limit"] and c["gross"] > c["limit"] else "В лимите"
        assert row[i_stat] == expected
    assert rows["ИТОГО"][i_gross] == pytest.approx(s["total_gross"])

    # все контрольные сверки (кроме лимитов) проходят
    results = [r for r in wb["Проверки"].iter_rows(min_row=5, max_col=4, values_only=True) if r[3]]
    assert results and all(r[3] in ("OK", "ВНИМАНИЕ") for r in results), results
