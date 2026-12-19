"""Командная строка: python -m budget build|check."""
from __future__ import annotations

import argparse
import shutil
import sys
from pathlib import Path

from .calc import summary
from .dashboard import build_dashboard
from .excel import build_workbook
from .model import load_project
from .validate import validate


def _fmt(v: float) -> str:
    return f"{v:,.0f}".replace(",", " ")


def write_markdown(s: dict, path: Path) -> None:
    lines = [f"# {s['project']} — смета сезона {s['season']}", "",
             f"**Бюджет с налогами:** {_fmt(s['total_gross'])} {s['currency']}  ",
             f"**Без налогов:** {_fmt(s['total_net'])} {s['currency']} · "
             f"**Городов:** {s['cities_count']} · **Мероприятий:** {s['events_count']}", "",
             "| Город | Мероприятий | Без налогов | С налогами | Лимит | Остаток |",
             "|---|---:|---:|---:|---:|---:|"]
    for c in s["cities"]:
        lines.append(f"| {c['city']} | {c['events']} | {_fmt(c['net'])} | {_fmt(c['gross'])} | "
                     f"{_fmt(c['limit']) if c['limit'] else '—'} | {_fmt(c['left']) if c['left'] is not None else '—'} |")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="budget", description="Сборка сметы ТВ-проекта")
    ap.add_argument("command", choices=["build", "check"])
    ap.add_argument("--data", default="data", help="папка с исходными данными")
    ap.add_argument("--out", default="output", help="папка для результатов")
    ap.add_argument("--site", default=None, help="папка для сайта GitHub Pages")
    args = ap.parse_args(argv)

    project = load_project(args.data)
    issues = validate(project)
    for it in issues:
        print(it)
    errors = [i for i in issues if i.level == "error"]
    if errors:
        print(f"\nНайдено ошибок: {len(errors)}. Смета не собрана.", file=sys.stderr)
        return 1
    print(f"Проверки пройдены: {len(project.cities)} городов, "
          f"{sum(len(c.events) for c in project.cities)} мероприятий, предупреждений: {len(issues)}")
    if args.command == "check":
        return 0

    out = Path(args.out)
    name = f"smeta_{project.season}.xlsx"
    xlsx = build_workbook(project, issues, out / name)
    s = summary(project)
    write_markdown(s, out / "summary.md")
    print(f"Смета: {xlsx}\nИтого с налогами: {_fmt(s['total_gross'])} {s['currency']}")

    if args.site:
        site = Path(args.site)
        site.mkdir(parents=True, exist_ok=True)
        shutil.copy(xlsx, site / "smeta.xlsx")
        build_dashboard(s, site / "index.html", "smeta.xlsx")
        print(f"Дашборд: {site / 'index.html'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
