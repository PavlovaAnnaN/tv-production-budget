"""Расчёты сметы в Python. Служат эталоном для формул в Excel и источником для дашборда."""
from __future__ import annotations

from collections import defaultdict

from .model import City, Project

MONTHS = ["Янв", "Фев", "Мар", "Апр", "Май", "Июн", "Июл", "Авг", "Сен", "Окт", "Ноя", "Дек"]


def city_net(city: City) -> float:
    return sum(e.subtotal for e in city.events)


def city_gross(project: Project, city: City) -> float:
    return project.gross(city_net(city))


def summary(project: Project) -> dict:
    """Все агрегаты, которые нужны отчёту и дашборду."""
    group_of = {a: g.name for g in project.groups for a in g.articles}

    cities = []
    by_group: dict[str, float] = defaultdict(float)
    by_month = [0.0] * 12
    events = []
    for city in project.cities:
        city_groups: dict[str, float] = defaultdict(float)
        for ev in city.events:
            for art, v in ev.costs.items():
                city_groups[group_of.get(art, "?")] += v
                by_group[group_of.get(art, "?")] += v
            if ev.date:
                by_month[ev.date.month - 1] += project.gross(ev.subtotal)
            events.append({
                "city": city.name, "id": ev.id, "name": ev.name, "type": ev.type,
                "date": ev.date.isoformat() if ev.date else "", "venue": ev.venue,
                "net": ev.subtotal, "gross": project.gross(ev.subtotal),
            })
        net = city_net(city)
        gross = project.gross(net)
        limit = project.limits.get(city.name)
        cities.append({
            "city": city.name, "events": len(city.events), "net": net,
            "tax": gross - net, "gross": gross, "limit": limit,
            "left": (limit - gross) if limit else None,
            "groups": {g.name: city_groups.get(g.name, 0.0) for g in project.groups},
        })

    total_net = sum(c["net"] for c in cities)
    total_gross = project.gross(total_net)
    for c in cities:
        c["share"] = c["gross"] / total_gross if total_gross else 0.0

    return {
        "project": project.name, "season": project.season, "currency": project.currency,
        "tax_rate": project.tax_rate,
        "total_net": total_net, "total_tax": total_gross - total_net, "total_gross": total_gross,
        "events_count": len(events), "cities_count": len(cities),
        "cities": cities,
        "groups": [{"group": g.name, "net": by_group.get(g.name, 0.0)} for g in project.groups],
        "months": [{"month": m, "gross": v} for m, v in zip(MONTHS, by_month)],
        "events": sorted(events, key=lambda e: e["date"]),
    }
