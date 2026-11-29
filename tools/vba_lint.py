#!/usr/bin/env python3
"""Статическая проверка модуля VBA без компилятора.

Проверяет то, из-за чего Excel выдаёт «Compile error» или «User-defined type
not defined», но что не видно при простом чтении кода:

  * Option Explicit стоит до первой процедуры;
  * Type/Enum/Const/Declare — в разделе объявлений, до первой процедуры;
  * все типы в «As ...» объявлены в модуле или встроены в VBA;
  * нет повторяющихся имён процедур, типов и переменных;
  * в Public-процедурах не используются пользовательские типы;
  * зарезервированные слова VBA не используются как имена;
  * каждая функция присваивает возвращаемое значение;
  * все переменные, которым присваивается значение, объявлены;
  * процедуры вызываются с верным числом аргументов.

Запуск:
    python tools/vba_lint.py
    python tools/vba_lint.py --module vba/SnapshotExport.bas
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_MODULE = PROJECT_ROOT / "vba" / "SnapshotExport.bas"

BUILTIN_TYPES = {
    "any", "application", "boolean", "byte", "chart", "collection", "currency",
    "date", "decimal", "dictionary", "double", "font", "integer", "long",
    "object", "range", "shape", "single", "string", "variant", "vbmsgboxresult",
    "workbook", "worksheet", "worksheetfunction",
}

# Типы, значения которых присваиваются только через Set.
OBJECT_TYPES = {"collection", "dictionary", "object", "range", "workbook", "worksheet", "application"}

# Зарезервированные слова и встроенные функции VBA: их нельзя использовать
# как имена переменных, параметров и процедур.
RESERVED = {
    "and", "as", "byref", "byval", "call", "case", "close", "const",
    "currency", "date", "decimal", "declare", "dim", "do", "double", "each",
    "else", "elseif", "empty", "end", "endif", "enum", "eqv", "erase",
    "error", "event", "exit", "false", "for", "friend", "function", "get",
    "global", "gosub", "goto", "if", "imp", "implements", "in", "input",
    "integer", "is", "let", "lib", "like", "long", "loop", "lset", "me",
    "mod", "new", "next", "not", "nothing", "null", "name", "object", "on",
    "option", "optional", "or", "paramarray", "preserve", "print", "private",
    "property", "public", "raiseevent", "random", "redim", "rem", "resume",
    "return",
    "rset", "select", "set", "single", "static", "step", "stop", "string",
    "sub", "then", "time", "to", "true", "type", "typeof", "until", "variant",
    "wend", "while", "with", "withevents", "write", "xor",
    # имена встроенных функций: тоже лучше не перекрывать
    "abs", "array", "asc", "ascw", "cbool", "cbyte", "ccur", "cdate", "cdbl",
    "cdec", "chdir", "choose", "chr", "chrw", "cint", "clng", "csng", "cstr",
    "cvar", "dateadd", "datediff", "datepart", "dateserial", "datevalue",
    "day", "dir", "doevents", "fix", "format", "hex", "hour", "iif", "instr",
    "instrrev", "int", "isarray", "isdate", "isempty", "iserror", "isnull",
    "isnumeric", "isobject", "join", "lbound", "lcase", "left", "len", "mid",
    "minute", "month", "now", "oct", "replace", "right", "round", "second",
    "sgn", "space", "split", "str", "strcomp", "strreverse", "timevalue",
    "trim", "ubound", "ucase", "val", "weekday", "year",
}

PROCEDURE_START = re.compile(r"^(\s*)(?:(Public|Private)\s+)?(Sub|Function)\s+(\w+)\s*\(", re.IGNORECASE)
TYPE_START = re.compile(r"^\s*(?:(?:Public|Private)\s+)?Type\s+(\w+)", re.IGNORECASE)
ENUM_START = re.compile(r"^\s*(?:(?:Public|Private)\s+)?Enum\s+(\w+)", re.IGNORECASE)
DECLARE_START = re.compile(r"^\s*(?:(?:Public|Private)\s+)?Declare\b", re.IGNORECASE)
CONST_START = re.compile(r"^\s*(?:(?:Public|Private)\s+)?Const\s+(\w+)", re.IGNORECASE)
TYPE_END = re.compile(r"^\s*End Type\s*$", re.IGNORECASE)
ENUM_END = re.compile(r"^\s*End Enum\s*$", re.IGNORECASE)
PROCEDURE_END = re.compile(r"^\s*End\s+(Sub|Function)\s*$", re.IGNORECASE)


class Finding:
    def __init__(self, check: str, message: str, line: int, severity: str = "error") -> None:
        self.check = check
        self.message = message
        self.line = line
        self.severity = severity

    def __str__(self) -> str:
        mark = "ОШИБКА" if self.severity == "error" else "ВНИМАНИЕ"
        return f"{mark} [{self.check}] строка {self.line}: {self.message}"


def split_comment(line: str) -> str:
    """Возвращает строку без комментария (кавычки учитываются)."""
    in_string = False
    index = 0
    while index < len(line):
        char = line[index]
        if in_string:
            if char == '"':
                if index + 1 < len(line) and line[index + 1] == '"':
                    index += 2
                    continue
                in_string = False
        elif char == '"':
            in_string = True
        elif char == "'":
            return line[:index]
        index += 1
    return line


def mask_strings(line: str) -> str:
    """Заменяет содержимое строковых литералов пробелами, сохраняя длину."""
    result = []
    in_string = False
    index = 0
    while index < len(line):
        char = line[index]
        if in_string:
            if char == '"':
                if index + 1 < len(line) and line[index + 1] == '"':
                    result.append("  ")
                    index += 2
                    continue
                in_string = False
                result.append('"')
                index += 1
                continue
            result.append(" ")
        else:
            if char == '"':
                in_string = True
                result.append('"')
            else:
                result.append(char)
        index += 1
    return "".join(result)


def masked_lines(text: str) -> list[str]:
    lines = []
    for line in text.splitlines():
        if line.lstrip().startswith("'"):
            lines.append("")
            continue
        lines.append(mask_strings(split_comment(line)))
    return lines


def match_close(masked: list[str], start_line: int, start_column: int) -> tuple[int, int] | None:
    """Ищет закрывающую скобку, начиная с позиции открывающей."""
    depth = 0
    line_index = start_line
    column = start_column
    while line_index < len(masked):
        line = masked[line_index]
        while column < len(line):
            char = line[column]
            if char == "(":
                depth += 1
            elif char == ")":
                depth -= 1
                if depth == 0:
                    return line_index, column
            column += 1
        line_index += 1
        column = 0
    return None


def split_top_level(text: str) -> list[str]:
    parts = []
    depth = 0
    current = []
    for char in text:
        if char == "(":
            depth += 1
        elif char == ")":
            depth -= 1
        if char == "," and depth == 0:
            parts.append("".join(current))
            current = []
        else:
            current.append(char)
    parts.append("".join(current))
    return parts


def parse_parameters(signature: str) -> list[dict]:
    parameters = []
    for part in split_top_level(signature):
        text = part.strip()
        if not text:
            continue
        parameter = {
            "name": "",
            "type": "",
            "optional": bool(re.search(r"\bOptional\b", text, re.IGNORECASE)),
            "byref": not bool(re.search(r"\bByVal\b", text, re.IGNORECASE)),
            "paramarray": bool(re.search(r"\bParamArray\b", text, re.IGNORECASE)),
        }
        cleaned = re.sub(r"\b(Optional|ByVal|ByRef|ParamArray)\b", " ", text, flags=re.IGNORECASE)
        type_match = re.search(r"\bAs\s+([A-Za-z_][\w.]*)", cleaned, re.IGNORECASE)
        if type_match:
            parameter["type"] = type_match.group(1)
            cleaned = cleaned[: type_match.start()]
        name_match = re.search(r"([A-Za-z]\w*)", cleaned)
        if name_match:
            parameter["name"] = name_match.group(1)
        if parameter["name"]:
            parameters.append(parameter)
    return parameters


def parse_procedures(masked: list[str]) -> tuple[list[dict], list[int]]:
    procedures = []
    procedure_lines: set[int] = set()
    index = 0
    while index < len(masked):
        match = PROCEDURE_START.match(masked[index])
        if not match:
            index += 1
            continue

        open_column = match.end() - 1
        close = match_close(masked, index, open_column)
        if close is None:
            index += 1
            continue
        close_line, close_column = close

        signature_parts = []
        for line_number in range(index, close_line + 1):
            start = open_column + 1 if line_number == index else 0
            end = close_column if line_number == close_line else len(masked[line_number])
            signature_parts.append(masked[line_number][start:end])
        signature = "".join(signature_parts)

        tail = masked[close_line][close_column + 1:]
        return_type_match = re.search(r"\bAs\s+([A-Za-z_][\w.]*)", tail, re.IGNORECASE)

        end_index = close_line
        while end_index + 1 < len(masked) and not PROCEDURE_END.match(masked[end_index + 1]):
            end_index += 1

        procedure = {
            "name": match.group(4),
            "kind": match.group(3).lower(),
            "visibility": (match.group(2) or "Public").lower(),
            "start": index,
            "end": end_index,
            "parameters": parse_parameters(signature),
            "return_type": return_type_match.group(1) if return_type_match else "",
        }
        procedures.append(procedure)
        procedure_lines.update(range(index, end_index + 2))
        index = end_index + 2
    return procedures, sorted(procedure_lines)


def declared_types(masked: list[str]) -> dict[str, int]:
    types: dict[str, int] = {}
    index = 0
    while index < len(masked):
        match = TYPE_START.match(masked[index]) or ENUM_START.match(masked[index])
        if match:
            name = match.group(1)
            types.setdefault(name.lower(), index + 1)
        index += 1
    return types


def structural_errors(text: str) -> list[str]:
    """Проверки, без которых модуль не компилируется. Возвращают текст ошибок."""
    masked = masked_lines(text)
    procedures, procedure_lines = parse_procedures(masked)
    errors: list[str] = []

    if not procedures:
        return ["в модуле не найдено ни одной процедуры"]

    first_procedure = procedures[0]["start"]
    option_line = next((i for i, line in enumerate(masked) if line.strip().lower() == "option explicit"), None)
    if option_line is None:
        errors.append("нет строки Option Explicit")
    elif option_line > first_procedure:
        errors.append(f"Option Explicit стоит после первой процедуры (строка {option_line + 1})")

    for label, pattern in (
        ("Type", TYPE_START),
        ("Enum", ENUM_START),
        ("Declare", DECLARE_START),
        ("Const", CONST_START),
    ):
        for index, line in enumerate(masked):
            if index in procedure_lines:
                continue
            if pattern.match(line) and index > first_procedure:
                errors.append(
                    f"{label} объявлен после первой процедуры (строка {index + 1}); "
                    f"первая процедура — строка {first_procedure + 1}"
                )

    type_names = declared_types(masked)
    seen: set[str] = set()
    for index, line in enumerate(masked):
        match = TYPE_START.match(line) or ENUM_START.match(line)
        if match and index not in procedure_lines:
            name = match.group(1)
            if name.lower() in seen:
                errors.append(f"тип {name} объявлен дважды (строка {index + 1})")
            seen.add(name.lower())

    for procedure in procedures:
        if procedure["name"].lower() in type_names:
            errors.append(
                f"имя процедуры {procedure['name']} совпадает с именем типа (строка {procedure['start'] + 1})"
            )

    known = set(BUILTIN_TYPES) | set(type_names)
    for index, line in enumerate(masked):
        for match in re.finditer(r"\bAs\s+(?:New\s+)?([A-Za-z_][\w.]*)", line, re.IGNORECASE):
            type_name = match.group(1)
            if type_name.lower() not in known:
                errors.append(f"неизвестный тип «{type_name}» в «As» (строка {index + 1})")

    return errors


def audit(text: str) -> list[Finding]:
    masked = masked_lines(text)
    procedures, procedure_lines = parse_procedures(masked)
    findings: list[Finding] = []

    for message in structural_errors(text):
        findings.append(Finding("структура", message, 0))

    # --- повторяющиеся имена процедур ---
    seen_procedures: dict[str, int] = {}
    for procedure in procedures:
        key = procedure["name"].lower()
        if key in seen_procedures:
            findings.append(Finding("дубли", f"процедура {procedure['name']} объявлена дважды", procedure["start"] + 1))
        seen_procedures[key] = procedure["start"]

    # --- объявления модуля: Dim/Const/Private name As ... — дубли и совпадения с типами/процедурами ---
    module_names: dict[str, int] = {}
    inside_type = False
    module_pattern = re.compile(
        r"^\s*(?:(?:Public|Private)\s+)?(?:(?:Dim|Const)\s+)?([A-Za-z_]\w*)\s*(?:\(\))?\s*(?:As\b|=)",
        re.IGNORECASE,
    )
    for index, line in enumerate(masked):
        if TYPE_START.match(line) or ENUM_START.match(line):
            inside_type = True
            continue
        if inside_type:
            if TYPE_END.match(line) or ENUM_END.match(line):
                inside_type = False
            continue
        if index in procedure_lines:
            continue
        match = module_pattern.match(line)
        if match:
            name = match.group(1)
            if name.lower() in module_names:
                findings.append(Finding("дубли", f"переменная модуля {name} объявлена дважды", index + 1))
            module_names[name.lower()] = index + 1

    type_names = declared_types(masked)
    for name in module_names:
        if name in type_names:
            findings.append(Finding("дубли", f"переменная {name} совпадает по имени с типом", module_names[name]))
    for name in type_names:
        if name in seen_procedures:
            findings.append(Finding("дубли", f"тип {name} совпадает с именем процедуры", type_names[name]))

    # --- зарезервированные слова как имена ---
    for name, line in list(module_names.items()) + [(n, l) for n, l in type_names.items()]:
        if name in RESERVED:
            findings.append(Finding("резерв", f"имя {name} — зарезервированное слово VBA", line))
    for procedure in procedures:
        if procedure["name"].lower() in RESERVED:
            findings.append(Finding("резерв", f"процедура {procedure['name']} названа зарезервированным словом", procedure["start"] + 1))

    # --- типы в полях Type ---
    for index, line in enumerate(masked):
        field = re.match(r"^\s*([A-Za-z_]\w*)\s+As\s+", line)
        if field and field.group(1).lower() in RESERVED and index not in procedure_lines:
            findings.append(Finding("резерв", f"поле типа {field.group(1)} — зарезервированное слово", index + 1))

    # --- процедуры: дубли в области видимости, резерв, возврат, присваивания ---
    for procedure in procedures:
        scope: dict[str, int] = {}
        for parameter in procedure["parameters"]:
            name = parameter["name"]
            if name.lower() in RESERVED:
                findings.append(Finding("резерв", f"параметр {name} в {procedure['name']} — зарезервированное слово", procedure["start"] + 1))
            if name.lower() in scope:
                findings.append(Finding("дубли", f"параметр {name} в {procedure['name']} объявлен дважды", procedure["start"] + 1))
            scope[name.lower()] = procedure["start"] + 1

        if procedure["visibility"] == "public":
            used_types = [p["type"] for p in procedure["parameters"] if p["type"]]
            if procedure["return_type"]:
                used_types.append(procedure["return_type"])
            for type_name in used_types:
                if type_name.lower() in type_names:
                    findings.append(
                        Finding(
                            "public-тип",
                            f"Public-процедура {procedure['name']} использует пользовательский тип {type_name}",
                            procedure["start"] + 1,
                        )
                    )

        body_lines = range(procedure["start"] + 1, procedure["end"] + 1)
        scope[procedure["name"].lower()] = procedure["start"] + 1
        for index in body_lines:
            line = masked[index]
            declaration = re.match(r"^\s*(?:Dim|Static|Const)\s+(.+)$", line, re.IGNORECASE)
            if declaration:
                for part in split_top_level(declaration.group(1)):
                    cleaned = re.sub(r"\bAs\b.*$", "", part)
                    cleaned = cleaned.split("=")[0]
                    name_match = re.search(r"([A-Za-z_]\w*)", cleaned)
                    if not name_match:
                        continue
                    name = name_match.group(1)
                    if name.lower() in scope:
                        findings.append(Finding("дубли", f"переменная {name} в {procedure['name']} объявлена дважды", index + 1))
                    scope[name.lower()] = index + 1
                    if name.lower() in RESERVED:
                        findings.append(Finding("резерв", f"переменная {name} в {procedure['name']} — зарезервированное слово", index + 1))

        # функция должна присваивать результат
        if procedure["kind"] == "function":
            assigned = False
            needs_set = procedure["return_type"].lower() in OBJECT_TYPES
            set_prefix = r"(?:Set\s+)?" if not needs_set else r"Set\s+"
            pattern = re.compile(r"^\s*" + set_prefix + re.escape(procedure["name"]) + r"\s*=", re.IGNORECASE)
            for index in body_lines:
                if pattern.match(masked[index]):
                    assigned = True
                    break
            if not assigned:
                suffix = " (возвращается объект — нужно Set)" if needs_set else ""
                findings.append(
                    Finding("возврат", f"функция {procedure['name']} не присваивает результат{suffix}", procedure["start"] + 1)
                )

        # присваивания необъявленным переменным и счётчики For
        for index in body_lines:
            line = masked[index]
            assignment = re.match(r"^\s*(?:Set\s+)?([A-Za-z_]\w*)\s*=(?!=)", line, re.IGNORECASE)
            if assignment and assignment.group(1).lower() not in scope and assignment.group(1).lower() not in module_names:
                findings.append(Finding("объявление", f"в {procedure['name']} не объявлена переменная {assignment.group(1)}", index + 1))
            for_pattern = re.match(r"^\s*For\s+([A-Za-z_]\w*)\s*=", line, re.IGNORECASE)
            if for_pattern and for_pattern.group(1).lower() not in scope:
                findings.append(Finding("объявление", f"в {procedure['name']} не объявлен счётчик {for_pattern.group(1)}", index + 1))
            each_pattern = re.match(r"^\s*For\s+Each\s+([A-Za-z_]\w*)\s+In\b", line, re.IGNORECASE)
            if each_pattern and each_pattern.group(1).lower() not in scope:
                findings.append(Finding("объявление", f"в {procedure['name']} не объявлена переменная {each_pattern.group(1)}", index + 1))

    # --- вызовы процедур с неверным числом аргументов ---
    callables = {
        p["name"].lower(): (
            p["name"],
            sum(1 for x in p["parameters"] if not x["optional"] and not x["paramarray"]),
            None if any(x["paramarray"] for x in p["parameters"]) else len(p["parameters"]),
        )
        for p in procedures
    }
    declaration_starts = {p["start"] for p in procedures}

    for index, line in enumerate(masked):
        if index in declaration_starts:
            continue
        for name, (display, minimum, maximum) in callables.items():
            for match in re.finditer(r"(?<![\w.])" + re.escape(name) + r"\b", line, re.IGNORECASE):
                rest = line[match.end():]
                stripped = rest.lstrip()
                if stripped.startswith("="):
                    continue  # присваивание результата, не вызов
                if stripped.startswith("("):
                    open_index = match.end() + (len(rest) - len(stripped))
                    close = match_close([line], 0, open_index)
                    if close is None:
                        continue
                    inner = line[open_index + 1:close[1]]
                    count = 0 if inner.strip() == "" else len(split_top_level(inner))
                elif stripped == "":
                    count = 0
                else:
                    count = len(split_top_level(stripped))
                if count < minimum or (maximum is not None and count > maximum):
                    findings.append(
                        Finding(
                            "аргументы",
                            f"вызов {display} с {count} аргументами, ожидается {minimum}"
                            + (f"..{maximum}" if maximum is not None and maximum != minimum else ""),
                            index + 1,
                        )
                    )

    return findings


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Статическая проверка модуля VBA.")
    parser.add_argument("--module", type=Path, default=DEFAULT_MODULE, help="проверяемый .bas")
    args = parser.parse_args(argv)

    if not args.module.exists():
        print(f"Не найден модуль: {args.module}", file=sys.stderr)
        return 2

    text = args.module.read_text(encoding="ascii")
    findings = audit(text)

    print(f"Модуль: {args.module}")
    print(f"Строк: {len(text.splitlines())}, процедур: {len(parse_procedures(masked_lines(text))[0])}")

    if not findings:
        print("Проблем не найдено.")
        return 0

    errors = [f for f in findings if f.severity == "error"]
    print(f"Найдено замечаний: {len(findings)} (ошибок: {len(errors)})")
    for finding in findings:
        print(f"  {finding}")
    return 1 if errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
