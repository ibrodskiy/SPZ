#!/usr/bin/env python3
"""Собирает эталонный снимок схемы v1 из шаблона Excel.

Правила повторяют лист «Инструкция» и формулы шаблона:

* сотрудники берутся только действующие: ФИО заполнено, статус заполнен и не «Уволен»;
* обучение сотрудника = обязательные по должности (вид с «Актуально» = «Да»)
  плюс записи, у которых «Публиковать» = «Да»;
* документ сотрудника = обязательные (актуальные и «Для всех должностей» или
  по паре в «Документ_Должности») плюс строки «Ознакомления» с «Публиковать» = «Да»;
* «Действует до» = дата последней проверки + периодичность месяцев,
  для бессрочных — null;
* порог = свой порог вида обучения, иначе общий порог из «Настроек».

Колонки «Публиковать» в шаблоне — формулы. Если файл пересчитан в Excel,
скрипт берёт готовые значения; иначе повторяет правило сам.

Запуск:
    python tools/build_reference_snapshot.py
    python tools/build_reference_snapshot.py --workbook путь.xlsx --out путь.json
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import sys
import warnings
from pathlib import Path
from typing import Any

import openpyxl

# Excel хранит часть выпадающих списков в расширении x14, которое openpyxl не
# разбирает. Для чтения значений это не важно: книгу мы не пересохраняем.
warnings.filterwarnings("ignore", message="Data Validation extension is not supported")

PROJECT_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_WORKBOOK = PROJECT_ROOT / "excel" / "template" / "Учет_обучения_шаблон.xlsx"
DEFAULT_OUTPUT = PROJECT_ROOT / "tests" / "fixtures" / "snapshot.template-reference.json"

CODE_ALPHABET = "ABCDEFGHJKMNPQRSTUVWXYZ23456789"
SCHEMA_VERSION = 1
DISMISSED_STATUS = "Уволен"
SHEET_SETTINGS = "Настройки"
SHEET_KINDS = "Виды_обучения"
SHEET_POSITIONS_TRAININGS = "Должность_Обучения"
SHEET_DOCUMENTS = "Документы"
SHEET_DOCUMENT_POSITIONS = "Документ_Должности"
SHEET_EMPLOYEES = "Сотрудники"
SHEET_RECORDS = "Записи"
SHEET_ACKS = "Ознакомление"


def text(value: Any) -> str:
    """Приводит значение ячейки к строке без пробелов по краям."""
    if value is None:
        return ""
    if isinstance(value, str):
        return value.strip()
    return str(value).strip()


def as_date(value: Any) -> dt.date | None:
    """Возвращает дату из ячейки или None, если там пусто."""
    if value is None or value == "":
        return None
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    return None


def as_int(value: Any) -> int | None:
    """Возвращает целое число из ячейки или None."""
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return int(value) if float(value).is_integer() else None
    if isinstance(value, str):
        try:
            number = float(value.strip().replace(",", "."))
        except ValueError:
            return None
        return int(number) if number.is_integer() else None
    return None


def is_yes(value: Any) -> bool:
    return text(value).lower() == "да"


def normalize_code(value: str) -> str:
    return "".join(ch for ch in value if not ch.isspace() and ch != "-").upper()


def is_valid_code(value: str) -> bool:
    normalized = normalize_code(value)
    return len(normalized) == 10 and all(ch in CODE_ALPHABET for ch in normalized)


def add_months(start: dt.date, months: int) -> dt.date:
    """Прибавляет месяцы, подрезая день до конца месяца (как EDATE)."""
    month_index = start.month - 1 + months
    year = start.year + month_index // 12
    month = month_index % 12 + 1
    # последний день нужного месяца
    if month == 12:
        last_day = 31
    else:
        last_day = (dt.date(year, month + 1, 1) - dt.timedelta(days=1)).day
    return dt.date(year, month, min(start.day, last_day))


def iso_date(value: dt.date | None) -> str | None:
    return value.isoformat() if value else None


class Workbook:
    """Значения шаблона, собранные по листам."""

    def __init__(self, path: Path) -> None:
        self.values_book = openpyxl.load_workbook(path, data_only=True)
        self.formulas_book = openpyxl.load_workbook(path, data_only=False)

    def rows(self, sheet: str) -> list[tuple]:
        return list(self.values_book[sheet].iter_rows(min_row=2, values_only=True))

    def publish_flag(self, sheet: str, row: int, column: int) -> str:
        """Готовое значение колонки «Публиковать» (если файл пересчитан) или пустая строка."""
        return text(self.values_book[sheet].cell(row=row, column=column).value)


def read_settings(book: Workbook) -> dict[str, Any]:
    sheet = book.values_book[SHEET_SETTINGS]
    return {
        "default_threshold": as_int(sheet["B2"].value),
        "stale_days": as_int(sheet["B7"].value),
        "schema_version": as_int(sheet["B8"].value),
        "responsible": {
            "name": text(sheet["B3"].value),
            "email": text(sheet["B4"].value),
            "phone": text(sheet["B5"].value),
        },
        "site_url": text(sheet["B6"].value),
    }


def read_kinds(book: Workbook) -> dict[str, dict[str, Any]]:
    """Справочник видов обучения: периодичность, бессрочность, порог, актуальность."""
    kinds: dict[str, dict[str, Any]] = {}
    for index, row in enumerate(book.rows(SHEET_KINDS), start=2):
        name = text(row[0])
        if not name:
            continue
        kinds[name] = {
            "row": index,
            "period_months": as_int(row[1]),
            "perpetual": is_yes(row[2]),
            "threshold_days": as_int(row[3]),
            "actual": is_yes(row[4]),
        }
    return kinds


def read_documents(book: Workbook) -> dict[str, dict[str, Any]]:
    documents: dict[str, dict[str, Any]] = {}
    for index, row in enumerate(book.rows(SHEET_DOCUMENTS), start=2):
        name = text(row[0])
        if not name:
            continue
        documents[name] = {
            "row": index,
            "number": text(row[1]),
            "for_all": is_yes(row[2]),
            "actual": is_yes(row[3]),
            "due_date": as_date(row[4]),
        }
    return documents


def read_position_trainings(book: Workbook) -> list[tuple[str, str]]:
    pairs: list[tuple[str, str]] = []
    for row in book.rows(SHEET_POSITIONS_TRAININGS):
        position, kind = text(row[0]), text(row[1])
        if position and kind:
            pairs.append((position, kind))
    return pairs


def read_document_positions(book: Workbook) -> list[tuple[str, str]]:
    pairs: list[tuple[str, str]] = []
    for row in book.rows(SHEET_DOCUMENT_POSITIONS):
        document, position = text(row[0]), text(row[1])
        if document and position:
            pairs.append((document, position))
    return pairs


def read_employees(book: Workbook) -> list[dict[str, Any]]:
    employees: list[dict[str, Any]] = []
    for index, row in enumerate(book.rows(SHEET_EMPLOYEES), start=2):
        name = text(row[2])
        if not name:
            continue
        employees.append(
            {
                "row": index,
                "id": text(row[0]),
                "code": text(row[1]),
                "name": name,
                "position": text(row[3]),
                "status": text(row[5]),
                "email": text(row[6]),
            }
        )
    return employees


def read_records(book: Workbook, employees_by_id: dict[str, dict[str, Any]], kinds: dict[str, dict[str, Any]]) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    for index, row in enumerate(book.rows(SHEET_RECORDS), start=2):
        employee_id = text(row[0])
        kind_name = text(row[2])
        if not employee_id:
            continue
        employee = employees_by_id.get(employee_id)
        kind = kinds.get(kind_name)
        publish = book.publish_flag(SHEET_RECORDS, index, 16)
        if not publish:
            publish = "Да" if (employee and employee["status"] and employee["status"] != DISMISSED_STATUS and kind and kind["actual"]) else "Нет"
        records.append(
            {
                "row": index,
                "employee_id": employee_id,
                "kind": kind_name,
                "passed": is_yes(row[5]),
                "last_date": as_date(row[6]),
                "needs_clarification": is_yes(row[11]),
                "scheduled_date": as_date(row[13]),
                "scheduled_place": text(row[14]),
                "publish": publish == "Да",
            }
        )
    return records


def read_acks(book: Workbook, employees_by_id: dict[str, dict[str, Any]], documents: dict[str, dict[str, Any]]) -> list[dict[str, Any]]:
    acks: list[dict[str, Any]] = []
    for index, row in enumerate(book.rows(SHEET_ACKS), start=2):
        employee_id = text(row[0])
        document_name = text(row[2])
        if not employee_id:
            continue
        employee = employees_by_id.get(employee_id)
        document = documents.get(document_name)
        publish = book.publish_flag(SHEET_ACKS, index, 8)
        if not publish:
            publish = "Да" if (employee and employee["status"] and employee["status"] != DISMISSED_STATUS and document and document["actual"]) else "Нет"
        acks.append(
            {
                "row": index,
                "employee_id": employee_id,
                "document": document_name,
                "acknowledged": is_yes(row[3]),
                "ack_date": as_date(row[4]),
                "publish": publish == "Да",
            }
        )
    return acks


def build_trainings(
    employee: dict[str, Any],
    kinds: dict[str, dict[str, Any]],
    position_trainings: list[tuple[str, str]],
    records: list[dict[str, Any]],
    default_threshold: int,
) -> list[dict[str, Any]]:
    """Обучения сотрудника: обязательные по должности + записи, отмеченные «Публиковать»."""
    order: list[str] = []

    for position, kind_name in position_trainings:
        if position != employee["position"]:
            continue
        kind = kinds.get(kind_name)
        if kind and kind["actual"] and kind_name not in order:
            order.append(kind_name)

    records_by_kind: dict[str, dict[str, Any]] = {}
    for record in records:
        if record["employee_id"] != employee["id"] or not record["publish"]:
            continue
        if record["kind"] not in kinds:
            continue
        records_by_kind.setdefault(record["kind"], record)
        if record["kind"] not in order:
            order.append(record["kind"])

    trainings: list[dict[str, Any]] = []
    for kind_name in order:
        kind = kinds[kind_name]
        record = records_by_kind.get(kind_name)
        perpetual = kind["perpetual"]

        last_date = record["last_date"] if record else None
        valid_until = None
        if not perpetual and last_date and kind["period_months"]:
            valid_until = add_months(last_date, kind["period_months"])

        threshold = kind["threshold_days"] if kind["threshold_days"] is not None else default_threshold

        trainings.append(
            {
                "name": kind_name,
                "perpetual": perpetual,
                "passed": bool(record and record["passed"]) if perpetual else False,
                "last_date": iso_date(last_date),
                "valid_until": iso_date(valid_until),
                "threshold_days": threshold,
                "needs_clarification": bool(record and record["needs_clarification"]),
                "scheduled_date": iso_date(record["scheduled_date"] if record else None),
                "scheduled_place": record["scheduled_place"] if record else "",
            }
        )
    return trainings


def build_documents(
    employee: dict[str, Any],
    documents: dict[str, dict[str, Any]],
    document_positions: list[tuple[str, str]],
    acks: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """Документы сотрудника: обязательные + те, где есть строка «Ознакомления» с публикацией."""
    order: list[str] = []

    for document_name, position in document_positions:
        if position != employee["position"]:
            continue
        document = documents.get(document_name)
        if document and document["actual"] and not document["for_all"] and document_name not in order:
            order.append(document_name)

    for document_name, document in documents.items():
        if document["actual"] and document["for_all"] and document_name not in order:
            order.append(document_name)

    acks_by_document: dict[str, dict[str, Any]] = {}
    for ack in acks:
        if ack["employee_id"] != employee["id"] or not ack["publish"]:
            continue
        if ack["document"] not in documents:
            continue
        acks_by_document.setdefault(ack["document"], ack)
        if ack["document"] not in order:
            order.append(ack["document"])

    result: list[dict[str, Any]] = []
    for document_name in order:
        document = documents[document_name]
        ack = acks_by_document.get(document_name)
        result.append(
            {
                "name": document_name,
                "number": document["number"],
                "acknowledged": bool(ack and ack["acknowledged"]),
                "ack_date": iso_date(ack["ack_date"] if ack else None),
                "due_date": iso_date(document["due_date"]),
            }
        )
    return result


def build_snapshot(book: Workbook) -> dict[str, Any]:
    settings = read_settings(book)
    kinds = read_kinds(book)
    documents = read_documents(book)
    position_trainings = read_position_trainings(book)
    document_positions = read_document_positions(book)
    employees = read_employees(book)
    employees_by_id = {employee["id"]: employee for employee in employees}
    records = read_records(book, employees_by_id, kinds)
    acks = read_acks(book, employees_by_id, documents)

    snapshot_employees: list[dict[str, Any]] = []
    for employee in employees:
        if not employee["status"] or employee["status"] == DISMISSED_STATUS:
            continue
        snapshot_employees.append(
            {
                "id": employee["id"],
                "code": employee["code"],
                "name": employee["name"],
                "position": employee["position"],
                "email": employee["email"],
                "trainings": build_trainings(
                    employee, kinds, position_trainings, records, settings["default_threshold"]
                ),
                "documents": build_documents(employee, documents, document_positions, acks),
            }
        )

    return {
        "schema_version": SCHEMA_VERSION,
        "generated_at": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "settings": {
            "default_threshold": settings["default_threshold"],
            "stale_days": settings["stale_days"],
            "responsible": settings["responsible"],
            "site_url": settings["site_url"],
        },
        "employees": snapshot_employees,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Собирает эталонный снимок схемы v1 из шаблона Excel.")
    parser.add_argument("--workbook", type=Path, default=DEFAULT_WORKBOOK, help="путь к книге Excel")
    parser.add_argument("--out", type=Path, default=DEFAULT_OUTPUT, help="куда записать JSON")
    args = parser.parse_args(argv)

    if not args.workbook.exists():
        print(f"Не найдена книга: {args.workbook}", file=sys.stderr)
        return 1

    snapshot = build_snapshot(Workbook(args.workbook))

    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(snapshot, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    employees = snapshot["employees"]
    trainings = sum(len(employee["trainings"]) for employee in employees)
    documents = sum(len(employee["documents"]) for employee in employees)
    print(f"Книга:      {args.workbook}")
    print(f"Файл:       {args.out}")
    print(f"Сотрудников: {len(employees)}")
    print(f"Обучений:    {trainings}")
    print(f"Документов:  {documents}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
