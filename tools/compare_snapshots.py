#!/usr/bin/env python3
"""Сравнивает два снимка схемы v1: эталон и выгрузку макроса.

Сравнение не зависит от порядка сотрудников, порядка обучений и документов
и от порядка ключей в JSON. Поле generated_at игнорируется.

Значения кодов доступа не выводятся: если коды различаются, печатается
только факт различия.

Запуск:
    python tools/compare_snapshots.py эталон.json выгрузка.json

Код возврата: 0 — различий нет, 1 — есть различия, 2 — ошибка чтения.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

TRAINING_FIELDS = (
    "name",
    "perpetual",
    "passed",
    "last_date",
    "valid_until",
    "threshold_days",
    "needs_clarification",
    "scheduled_date",
    "scheduled_place",
)

DOCUMENT_FIELDS = ("name", "number", "acknowledged", "ack_date", "due_date")

EMPLOYEE_FIELDS = ("id", "name", "position", "email")

SETTINGS_TEXT_FIELDS = ("site_url",)
SETTINGS_NUMBER_FIELDS = ("default_threshold", "stale_days")
RESPONSIBLE_FIELDS = ("name", "email", "phone")


def load(path: Path) -> dict[str, Any]:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except OSError as error:
        raise SystemExit(f"Не удалось прочитать {path}: {error}") from error
    except json.JSONDecodeError as error:
        raise SystemExit(f"Файл {path} — не JSON: {error}") from error


def index_by(elements: list[dict[str, Any]], key: str) -> dict[str, dict[str, Any]]:
    result: dict[str, dict[str, Any]] = {}
    for element in elements:
        result[element.get(key, "")] = element
    return result


def show(value: Any) -> str:
    if value is None:
        return "null"
    if value is True:
        return "true"
    if value is False:
        return "false"
    if value == "":
        return "пусто"
    return f"«{value}»"


def compare_settings(reference: dict[str, Any], actual: dict[str, Any]) -> list[str]:
    differences: list[str] = []

    if reference.get("schema_version") != actual.get("schema_version"):
        differences.append(
            f"Снимок: schema_version {show(reference.get('schema_version'))} ≠ {show(actual.get('schema_version'))}"
        )

    reference_settings = reference.get("settings", {})
    actual_settings = actual.get("settings", {})

    for field in SETTINGS_NUMBER_FIELDS + SETTINGS_TEXT_FIELDS:
        left = reference_settings.get(field)
        right = actual_settings.get(field)
        if left != right:
            differences.append(f"Настройки: {field} {show(left)} ≠ {show(right)}")

    reference_responsible = reference_settings.get("responsible", {})
    actual_responsible = actual_settings.get("responsible", {})
    for field in RESPONSIBLE_FIELDS:
        left = reference_responsible.get(field)
        right = actual_responsible.get(field)
        if left != right:
            differences.append(f"Настройки: responsible.{field} {show(left)} ≠ {show(right)}")

    return differences


def compare_items(
    title: str,
    reference_items: list[dict[str, Any]],
    actual_items: list[dict[str, Any]],
    fields: tuple[str, ...],
) -> list[str]:
    differences: list[str] = []

    reference_index = index_by(reference_items, "name")
    actual_index = index_by(actual_items, "name")

    for name in sorted(set(reference_index) - set(actual_index)):
        differences.append(f"{title} «{name}»: есть в эталоне, нет в выгрузке")
    for name in sorted(set(actual_index) - set(reference_index)):
        differences.append(f"{title} «{name}»: есть в выгрузке, нет в эталоне")

    for name in sorted(set(reference_index) & set(actual_index)):
        left = reference_index[name]
        right = actual_index[name]
        for field in fields:
            if left.get(field) != right.get(field):
                differences.append(
                    f"{title} «{name}», поле {field}: {show(left.get(field))} ≠ {show(right.get(field))}"
                )

    return differences


def compare_employees(reference: dict[str, Any], actual: dict[str, Any]) -> list[str]:
    differences: list[str] = []

    reference_employees = index_by(reference.get("employees", []), "id")
    actual_employees = index_by(actual.get("employees", []), "id")

    for employee_id in sorted(set(reference_employees) - set(actual_employees)):
        differences.append(f"Сотрудник {employee_id}: есть в эталоне, нет в выгрузке")
    for employee_id in sorted(set(actual_employees) - set(reference_employees)):
        differences.append(f"Сотрудник {employee_id}: есть в выгрузке, нет в эталоне")

    for employee_id in sorted(set(reference_employees) & set(actual_employees)):
        left = reference_employees[employee_id]
        right = actual_employees[employee_id]

        for field in EMPLOYEE_FIELDS:
            if left.get(field) != right.get(field):
                differences.append(
                    f"Сотрудник {employee_id}, поле {field}: {show(left.get(field))} ≠ {show(right.get(field))}"
                )

        # Коды доступа сравниваем без вывода значений.
        if left.get("code") != right.get("code"):
            differences.append(f"Сотрудник {employee_id}: код доступа различается (значения намеренно не печатаются)")

        differences.extend(
            compare_items(
                f"Сотрудник {employee_id}, обучение",
                left.get("trainings", []),
                right.get("trainings", []),
                TRAINING_FIELDS,
            )
        )
        differences.extend(
            compare_items(
                f"Сотрудник {employee_id}, документ",
                left.get("documents", []),
                right.get("documents", []),
                DOCUMENT_FIELDS,
            )
        )

    return differences


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Сравнивает два снимка схемы v1.")
    parser.add_argument("reference", type=Path, help="эталонный JSON")
    parser.add_argument("actual", type=Path, help="JSON, полученный из выгрузки макроса")
    args = parser.parse_args(argv)

    reference = load(args.reference)
    actual = load(args.actual)

    differences = compare_settings(reference, actual) + compare_employees(reference, actual)

    print(f"Эталон:  {args.reference}")
    print(f"Выгрузка: {args.actual}")

    if not differences:
        print("Различий нет: снимки совпадают по составу и полям.")
        return 0

    print(f"Найдено различий: {len(differences)}")
    for difference in differences:
        print(f"  — {difference}")
    return 1


if __name__ == "__main__":
    sys.exit(main())
