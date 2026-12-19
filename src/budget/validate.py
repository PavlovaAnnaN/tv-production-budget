"""Проверки исходных данных до сборки сметы."""
from __future__ import annotations

from dataclasses import dataclass

from .calc import city_gross
from .model import Project


@dataclass
class Issue:
    level: str  # "error" | "warning"
    where: str
    message: str

    def __str__(self) -> str:
        icon = "✖" if self.level == "error" else "⚠"
        return f"{icon} {self.where}: {self.message}"


def validate(project: Project) -> list[Issue]:
    issues: list[Issue] = []
    known = set(project.articles)

    if len(known) != len(project.articles):
        issues.append(Issue("error", "articles.yaml", "статьи в справочнике повторяются"))
    clash = known & {g.name for g in project.groups}
    if clash:
        issues.append(Issue("error", "articles.yaml",
                            f"название раздела совпадает с названием статьи: {', '.join(sorted(clash))}"))
    if not 0 <= project.tax_rate < 1:
        issues.append(Issue("error", "project.yaml", f"tax_rate={project.tax_rate} вне диапазона [0; 1)"))

    seen_ids: set[str] = set()
    for city in project.cities:
        if not city.events:
            issues.append(Issue("warning", city.name, "нет ни одного мероприятия"))
        for ev in city.events:
            where = f"{city.name} / {ev.id or ev.name}"
            if not ev.id:
                issues.append(Issue("error", where, "не указан id мероприятия"))
            elif ev.id in seen_ids:
                issues.append(Issue("error", where, "id мероприятия повторяется"))
            seen_ids.add(ev.id)

            if ev.date is None:
                issues.append(Issue("error", where, "не указана дата"))
            elif ev.date.year != project.season:
                issues.append(Issue("error", where, f"дата {ev.date} вне сезона {project.season}"))

            for art, value in ev.costs.items():
                if art not in known:
                    issues.append(Issue("error", where, f"статьи «{art}» нет в справочнике"))
                if not isinstance(value, (int, float)) or isinstance(value, bool):
                    issues.append(Issue("error", where, f"«{art}»: сумма должна быть числом, а не {value!r}"))
                elif value < 0:
                    issues.append(Issue("error", where, f"«{art}»: отрицательная сумма {value}"))
            if not ev.costs:
                issues.append(Issue("warning", where, "смета мероприятия пустая"))

        limit = project.limits.get(city.name)
        if limit and all(isinstance(v, (int, float)) for e in city.events for v in e.costs.values()):
            total = city_gross(project, city)
            if total > limit:
                issues.append(Issue("warning", city.name,
                                    f"бюджет {total:,.0f} превышает лимит {limit:,.0f}".replace(",", " ")))
    return issues
