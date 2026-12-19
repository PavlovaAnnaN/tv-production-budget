"""Модель данных сметы и загрузка из YAML."""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import yaml


@dataclass
class Group:
    name: str
    articles: list[str]


@dataclass
class Event:
    id: str
    name: str
    type: str
    date: date | None
    venue: str
    costs: dict[str, float]

    @property
    def subtotal(self) -> float:
        return float(sum(self.costs.values()))


@dataclass
class City:
    name: str
    code: str
    events: list[Event]
    source: str = ""


@dataclass
class Project:
    name: str
    season: int
    currency: str
    tax_rate: float
    limits: dict[str, float]
    groups: list[Group]
    cities: list[City] = field(default_factory=list)

    @property
    def articles(self) -> list[str]:
        return [a for g in self.groups for a in g.articles]

    def gross(self, net: float) -> float:
        """Сумма с налогами: net / (1 - tax_rate)."""
        return net / (1.0 - self.tax_rate)


def _parse_date(value) -> date | None:
    if value in (None, ""):
        return None
    if isinstance(value, date):
        return value
    return date.fromisoformat(str(value))


# Порядок городов в отчёте: по порядку лимитов в project.yaml, остальные — по алфавиту
def load_project(data_dir: str | Path) -> Project:
    data_dir = Path(data_dir)
    meta = yaml.safe_load((data_dir / "project.yaml").read_text(encoding="utf-8"))
    arts = yaml.safe_load((data_dir / "articles.yaml").read_text(encoding="utf-8"))

    project = Project(
        name=meta["project"],
        season=int(meta["season"]),
        currency=meta.get("currency", "₽"),
        tax_rate=float(meta.get("tax_rate", 0.0)),
        limits={k: float(v) for k, v in (meta.get("limits") or {}).items()},
        groups=[Group(g["name"], list(g["articles"])) for g in arts["groups"]],
    )

    cities = []
    for path in sorted((data_dir / "cities").glob("*.yaml")):
        doc = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
        events = [
            Event(
                id=str(e.get("id", "")),
                name=str(e.get("name", "")),
                type=str(e.get("type", "")),
                date=_parse_date(e.get("date")),
                venue=str(e.get("venue", "")),
                costs={str(k): v for k, v in (e.get("costs") or {}).items()},
            )
            for e in doc.get("events") or []
        ]
        events.sort(key=lambda ev: (ev.date or date.max, ev.id))
        cities.append(City(doc.get("city", path.stem), doc.get("code", ""), events, path.name))

    order = list(project.limits)
    cities.sort(key=lambda c: (order.index(c.name) if c.name in order else len(order), c.name))
    project.cities = cities
    return project
