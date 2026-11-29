#!/usr/bin/env python3
"""Собирает ASCII-версию модуля VBA из русского исходника.

Редактор VBA в Windows не поддерживает Unicode: кириллица при импорте или
вставке превращается в «?». Поэтому рабочая копия модуля должна состоять
только из символов ASCII, а русские строки собираются в момент выполнения
функцией R из 16-ричных кодов UTF-16 (ChrW).

Как это работает:

* исходник `vba/src/SnapshotExport.src.bas` написан по-русски и читаем;
* каждая русская строка в нём стоит аргументом функции R, например R("Да");
* сборка заменяет аргумент на его коды: R("0414 0430") -> R("04140430");
* комментарии переводятся в транслит (тоже ASCII);
* результат пишется в `vba/SnapshotExport.bas` с переводами строк CRLF.

Сборка сама себя проверяет: результат обязан быть ASCII, обратное
декодирование кодов обязано дать исходные строки, число процедур и
закрывающих End должно совпадать с исходником.

Запуск:
    python tools/build_vba.py            # пересобрать модуль
    python tools/build_vba.py --check    # только проверить, что файл актуален
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
TOOLS_DIR = Path(__file__).resolve().parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

from vba_lint import structural_errors  # noqa: E402  (нужен путь к tools/)

DEFAULT_SOURCE = PROJECT_ROOT / "vba" / "src" / "SnapshotExport.src.bas"
DEFAULT_OUTPUT = PROJECT_ROOT / "vba" / "SnapshotExport.bas"

# Вызов функции R со строковым аргументом. Внутри кавычек не может быть кавычек:
# русские тексты пишутся с «ёлочками», иначе сборка выдаст ошибку.
CALL = re.compile(r'R\("([^"]*)"\)')

PROCEDURE_START = re.compile(r"^\s*(?:Public |Private )?(?:Sub|Function)\s+\w+", re.M)
PROCEDURE_END = re.compile(r"^\s*End (?:Sub|Function)\s*$", re.M)

LETTERS = {
    "а": "a", "б": "b", "в": "v", "г": "g", "д": "d", "е": "e", "ё": "e",
    "ж": "zh", "з": "z", "и": "i", "й": "y", "к": "k", "л": "l", "м": "m",
    "н": "n", "о": "o", "п": "p", "р": "r", "с": "s", "т": "t", "у": "u",
    "ф": "f", "х": "h", "ц": "c", "ч": "ch", "ш": "sh", "щ": "sch",
    "ъ": "", "ы": "y", "ь": "", "э": "e", "ю": "yu", "я": "ya",
}

PUNCTUATION = {
    "«": '"',
    "»": '"',
    "—": "-",
    "–": "-",
    "…": "...",
    "№": "N",
    "\u00a0": " ",
}


def transliteration_table() -> dict[str, str]:
    table = dict(PUNCTUATION)
    for lower, latin in LETTERS.items():
        table[lower] = latin
        table[lower.upper()] = latin.capitalize()
    return table


TRANSLIT = transliteration_table()


def transliterate(text: str) -> str:
    """Переводит текст в ASCII: русские буквы — латиницей, остальное — как есть."""
    result = []
    for char in text:
        if ord(char) < 128:
            result.append(char)
        else:
            result.append(TRANSLIT.get(char, "?"))
    return "".join(result)


def split_code_and_comment(line: str) -> tuple[str, str]:
    """Делит строку на код и комментарий, учитывая кавычки строк VBA."""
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
            return line[:index], line[index:]
        index += 1
    return line, ""


def to_hex(text: str) -> str:
    """Кодирует строку в последовательность 16-ричных кодов UTF-16."""
    for char in text:
        if ord(char) > 0xFFFF:
            raise ValueError(f"символ вне BMP не поддерживается: {char!r}")
    return "".join(f"{ord(char):04X}" for char in text)


def from_hex(hex_text: str) -> str:
    """Обратное преобразование: коды UTF-16 -> строка (как делает VBA-функция R)."""
    if len(hex_text) % 4 != 0:
        raise ValueError("длина кодов должна быть кратна 4")
    return "".join(chr(int(hex_text[index:index + 4], 16)) for index in range(0, len(hex_text), 4))


BANNER = [
    "' ============================================================================",
    "'  GENERATED FILE - DO NOT EDIT.",
    "'  Source: vba/src/SnapshotExport.src.bas (Russian, readable).",
    "'  Rebuild: python tools/build_vba.py",
    "'  Russian strings inside R(...) are UTF-16 hex codes decoded by ChrW.",
    "' ============================================================================",
]

BUILD_NOTE_START = ">>> СБОРКА"
BUILD_NOTE_END = "<<< СБОРКА"


def build(source_text: str) -> tuple[str, list[str]]:
    """Собирает ASCII-модуль. Возвращает текст и список исходных строк по порядку."""
    strings: list[str] = []
    lines: list[str] = []
    skipping_build_note = False

    for number, line in enumerate(source_text.splitlines(), start=1):
        if BUILD_NOTE_START in line:
            skipping_build_note = True
            continue
        if BUILD_NOTE_END in line:
            skipping_build_note = False
            continue
        if skipping_build_note:
            continue

        if line.lstrip().startswith("'"):
            lines.append(transliterate(line))
            continue

        code, comment = split_code_and_comment(line)

        def replace(match: re.Match[str]) -> str:
            value = match.group(1)
            strings.append(value)
            return 'R("' + to_hex(value) + '")'

        code = CALL.sub(replace, code)

        try:
            code.encode("ascii")
        except UnicodeEncodeError as error:
            raise SystemExit(
                f"строка {number}: вне функции R остались не-ASCII символы "
                f"({code.strip()[error.start:]!r})"
            ) from error

        lines.append(code + transliterate(comment))

    if lines and lines[0].startswith("Attribute "):
        # Шапку ставим после Attribute и Option Explicit: так модуль выглядит
        # привычно и точно компилируется.
        insert_at = 1
        for index, line in enumerate(lines[:6]):
            if line.strip().startswith("Option Explicit"):
                insert_at = index + 1
                break
        lines[insert_at:insert_at] = [""] + BANNER
    else:
        lines[0:0] = BANNER + [""]

    return "\r\n".join(lines) + "\r\n", strings


def count_procedures(text: str) -> tuple[int, int]:
    return len(PROCEDURE_START.findall(text)), len(PROCEDURE_END.findall(text))


def verify(source_text: str, built_text: str, strings: list[str]) -> None:
    """Проверки, без которых сборку нельзя отдавать людям."""
    try:
        built_text.encode("ascii")
    except UnicodeEncodeError as error:
        raise SystemExit(f"в собранном файле остался не-ASCII символ на позиции {error.start}") from error

    built_strings = [from_hex(value) for value in CALL.findall(built_text)]
    if built_strings != strings:
        raise SystemExit(
            f"строки не совпали: в исходнике {len(strings)}, после сборки {len(built_strings)}; "
            f"первое расхождение: {next((i for i, (a, b) in enumerate(zip(strings, built_strings)) if a != b), 'нет')}"
        )

    source_counts = count_procedures(source_text)
    built_counts = count_procedures(built_text)
    if source_counts != built_counts:
        raise SystemExit(f"число процедур не совпало: исходник {source_counts}, сборка {built_counts}")

    if built_text.count("\n") != built_text.count("\r\n"):
        raise SystemExit("в собранном файле есть переводы строк не CRLF")

    structure = structural_errors(built_text)
    if structure:
        raise SystemExit("собранный модуль не скомпилируется:\n  " + "\n  ".join(structure))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Собирает ASCII-версию модуля VBA.")
    parser.add_argument("--source", type=Path, default=DEFAULT_SOURCE, help="русский исходник")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="куда писать ASCII-модуль")
    parser.add_argument("--check", action="store_true", help="только проверить, что файл актуален")
    args = parser.parse_args(argv)

    if not args.source.exists():
        print(f"Не найден исходник: {args.source}", file=sys.stderr)
        return 2

    source_text = args.source.read_text(encoding="utf-8")
    built_text, strings = build(source_text)
    verify(source_text, built_text, strings)

    procedures, ends = count_procedures(built_text)
    data = built_text.encode("ascii")

    if args.check:
        if not args.output.exists():
            print(f"Файл ещё не собран: {args.output}", file=sys.stderr)
            return 1
        current = args.output.read_bytes()
        if current != data:
            print(f"Файл устарел: {args.output}. Запустите python tools/build_vba.py", file=sys.stderr)
            return 1
        print(f"Файл актуален: {args.output}")
    else:
        args.output.write_bytes(data)
        print(f"Собрано: {args.output}")

    print(f"Русских строк закодировано: {len(strings)}")
    print(f"Процедур: {procedures}, закрывающих End: {ends}")
    print(f"Размер: {len(data)} байт, только ASCII, переводы строк CRLF")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
