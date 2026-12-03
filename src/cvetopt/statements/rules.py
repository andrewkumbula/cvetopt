"""Правила: какая операция в какую статью. Хранятся в statements_rules.yaml."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import yaml
from pydantic import BaseModel, Field

from cvetopt.statements.parser import Operation


class Organization(BaseModel):
    inn: str
    name: str
    accounts: list[str] = Field(default_factory=list)   # по счёту в имени файла узнаём пустую выписку
    managers_report: bool = False


class ManagersConfig(BaseModel):
    exclude_payer_inn: list[str] = Field(default_factory=list)
    exclude_purpose_contains: list[str] = Field(default_factory=list)


class TableConfig(BaseModel):
    name: str
    title: str
    summary_by: str = "article"   # article | kind
    rows: list[str] = Field(default_factory=list)


class When(BaseModel):
    payee_inn: list[str] | None = None
    purpose_contains: list[str] | None = None
    kbk_prefix: str | None = None
    kbk_present: bool | None = None

    def matches(self, op: Operation) -> bool:
        if self.payee_inn is not None and op.payee_inn not in self.payee_inn:
            return False
        if self.purpose_contains is not None:
            text = op.purpose.lower()
            if not any(s.lower() in text for s in self.purpose_contains):
                return False
        if self.kbk_prefix is not None and not op.kbk.startswith(self.kbk_prefix):
            return False
        if self.kbk_present is not None and bool(op.kbk) != self.kbk_present:
            return False
        return True


class ExpenseRule(BaseModel):
    when: When
    table: str | None = None
    article: str | None = None
    kind: str | None = None
    ignore: bool = False


class Rules(BaseModel):
    alfa_inn: str
    organizations: list[Organization]
    managers: ManagersConfig = Field(default_factory=ManagersConfig)
    monthly_tables: list[TableConfig]
    expense_rules: list[ExpenseRule]

    def org_name(self, inn: str) -> str | None:
        for o in self.organizations:
            if o.inn == inn:
                return o.name
        return None

    def account_inn(self) -> dict[str, str]:
        return {acc: o.inn for o in self.organizations for acc in o.accounts}

    def managers_orgs(self) -> list[Organization]:
        return [o for o in self.organizations if o.managers_report]

    def is_for_managers(self, op: Operation) -> bool:
        if op.d_c != "C" or op.payer_inn in self.managers.exclude_payer_inn:
            return False
        text = op.purpose.lower()
        return not any(s.lower() in text for s in self.managers.exclude_purpose_contains)


UNKNOWN = "Не разобрано"


@dataclass(frozen=True)
class Placement:
    table: str      # таблица месячного файла или UNKNOWN
    article: str
    kind: str


def load_rules(path: Path) -> Rules:
    data = yaml.safe_load(Path(path).read_text(encoding="utf-8"))
    rules = Rules.model_validate(data)
    tables = {t.name for t in rules.monthly_tables}
    for i, r in enumerate(rules.expense_rules, 1):
        if r.ignore:
            continue
        if not (r.table and r.article and r.kind):
            raise ValueError(f"{path.name}: правило №{i} — нужны table, article и kind (или ignore: true)")
        if r.table not in tables:
            raise ValueError(f"{path.name}: правило №{i} — нет таблицы «{r.table}» в monthly_tables")
    return rules


def place(op: Operation, rules: Rules) -> Placement | None:
    """Куда относится списание. None — не входит в отчёт; UNKNOWN — правила нет."""
    if op.d_c != "D":
        return None
    for r in rules.expense_rules:
        if r.when.matches(op):
            if r.ignore:
                return None
            return Placement(r.table, r.article, r.kind)  # type: ignore[arg-type]
    return Placement(UNKNOWN, UNKNOWN, "")
