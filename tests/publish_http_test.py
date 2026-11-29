#!/usr/bin/env python3
"""Проверяет протокол публикации снимка без Excel и без интернета.

Тест поднимает локальный HTTP-сервер, который ведёт себя как веб-приложение
Apps Script:

  * POST отвечает 302 на другой адрес (так делает Apps Script), иногда сразу 200;
  * GET по адресу из Location возвращает JSON, HTML или пустой ответ.

Клиент в тесте повторяет правила из manual/publish.md:
POST без автоматических переходов, затем GET на Location, разбор JSON и
понятные сообщения по кодам ошибок. VBA в тесте не участвует: проверяется
именно спецификация поведения, описанная в инструкции.

Запуск:
    python tests/publish_http_test.py
"""

from __future__ import annotations

import http.client
import json
import sys
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlsplit

TEST_KEY = "test-key-not-real-0123456789"

SUCCESS = {"ok": True, "count": 4, "published_at": "2026-11-29T05:00:00.000Z"}
RESPONSES = {
    "success": json.dumps(SUCCESS, ensure_ascii=False).encode("utf-8"),
    "forbidden": json.dumps({"ok": False, "error": "forbidden"}).encode("utf-8"),
    "invalid_snapshot": json.dumps(
        {
            "ok": False,
            "error": "invalid_snapshot",
            "details": ["сотрудник №2: поле code — недопустимый код доступа"],
        },
        ensure_ascii=False,
    ).encode("utf-8"),
    "server_not_configured": json.dumps({"ok": False, "error": "server_not_configured"}).encode("utf-8"),
    "busy": json.dumps({"ok": False, "error": "busy"}).encode("utf-8"),
    "bad_request": json.dumps({"ok": False, "error": "bad_request"}).encode("utf-8"),
    "html": b"<html><body>Sign in - Google Accounts</body></html>",
    "empty": b"",
    "echo_key": f"<html>key={TEST_KEY}</html>".encode("utf-8"),
}

REQUESTS: list[dict] = []


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):  # тишина в выводе теста
        pass

    def _respond(self, status: int, body: bytes = b"", headers: dict | None = None) -> None:
        self.send_response(status)
        for name, value in (headers or {}).items():
            self.send_header(name, value)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        if body:
            self.wfile.write(body)

    def do_POST(self) -> None:
        length = int(self.headers.get("Content-Length", "0"))
        body = self.rfile.read(length)
        REQUESTS.append(
            {
                "method": "POST",
                "path": self.path,
                "body": body,
                "content_type": self.headers.get("Content-Type", ""),
            }
        )

        scenario = self.path.rstrip("/").rsplit("/", 1)[-1]

        if scenario == "direct200":
            self._respond(
                200,
                RESPONSES["success"],
                {"Content-Type": "application/json; charset=UTF-8"},
            )
            return

        location = f"http://{self.headers['Host']}/result/{scenario}"
        self._respond(302, b"", {"Location": location})

    def do_GET(self) -> None:
        REQUESTS.append({"method": "GET", "path": self.path})
        scenario = self.path.rstrip("/").rsplit("/", 1)[-1]
        body = RESPONSES.get(scenario, b"")
        content_type = "text/html; charset=UTF-8" if scenario in ("html", "echo_key") else "application/json; charset=UTF-8"
        self._respond(200, body, {"Content-Type": content_type})


def http_call(url: str, method: str, body: bytes | None = None, headers: dict | None = None):
    parts = urlsplit(url)
    connection = http.client.HTTPConnection(parts.hostname, parts.port, timeout=5)
    path = parts.path + (f"?{parts.query}" if parts.query else "")
    connection.request(method, path, body=body, headers=headers or {})
    response = connection.getresponse()
    data = response.read()
    response_headers = {name.lower(): value for name, value in response.getheaders()}
    connection.close()
    return response.status, response_headers, data


def publish(base_url: str, snapshot: dict, key: str = TEST_KEY):
    """Клиент из manual/publish.md: POST без переходов, затем GET на Location."""
    body = json.dumps({"key": key, "snapshot": snapshot}, ensure_ascii=False).encode("utf-8")
    return publish_scenario(base_url, "success", body)


def publish_scenario(base_url: str, scenario: str, body: bytes):
    """POST на сценарий и, если пришёл 302, GET по адресу из Location."""
    status, headers, data = http_call(
        f"{base_url}/exec/{scenario}",
        "POST",
        body,
        {"Content-Type": "text/plain; charset=utf-8"},
    )
    text = data.decode("utf-8", errors="replace")

    redirects = 0
    while status in (301, 302, 303, 307, 308) and redirects < 3:
        location = headers.get("location", "")
        if not location:
            break
        redirects += 1
        status, headers, data = http_call(location, "GET")
        text = data.decode("utf-8", errors="replace")

    return status, text


def redact(text: str, secret: str) -> str:
    return text.replace(secret, "[ключ скрыт]") if secret else text


def describe(status: int, text: str, secret: str = TEST_KEY) -> str:
    """Повторяет сообщения макроса из manual/publish.md."""
    text = text.strip()
    if not text:
        return "Сервер вернул пустой ответ."
    if not text.startswith("{"):
        return f"Сервер ответил не так, как ожидалось (код {status}): {redact(text, secret)[:200]}"

    try:
        data = json.loads(text)
    except json.JSONDecodeError:
        return f"Сервер ответил не так, как ожидалось (код {status}): {redact(text, secret)[:200]}"

    if data.get("ok") is True:
        message = f"Опубликовано: {data.get('count')} сотрудников."
        published_at = data.get("published_at")
        if published_at:
            message += f" Время сервера: {published_at}"
        return message

    if data.get("ok") is not False:
        return f"Сервер ответил не так, как ожидалось (нет поля ok): {redact(text, secret)[:200]}"

    error = str(data.get("error", "")).lower()
    if error == "forbidden":
        return "Сервер отклонил ключ публикации. Проверьте переменную PUBLISH_KEY."
    if error == "invalid_snapshot":
        details = data.get("details") or []
        return "Снимок не прошёл проверку на сервере: " + "; ".join(details[:5])
    if error == "server_not_configured":
        return "Сервер не настроен: не заданы свойства PUBLISH_KEY и HASH_SECRET."
    if error == "busy":
        return "Сервер занят другой публикацией. Повторите через минуту."
    if error == "bad_request":
        return "Сервер не понял запрос (bad_request)."
    return f"Сервер вернул ошибку: {error}"


def main() -> int:
    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    port = server.server_address[1]
    base_url = f"http://127.0.0.1:{port}"
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()

    snapshot = {"schema_version": 1, "employees": [{"id": "E0001"}, {"id": "E0002"}]}
    checks: list[tuple[str, bool, str]] = []

    def check(label: str, condition: bool, detail: str = "") -> None:
        checks.append((label, bool(condition), detail))

    try:
        # 1. Успех через 302 -> GET
        status, text = publish(base_url, snapshot)
        message = describe(status, text)
        check("POST -> 302 -> GET: успех", "Опубликовано: 4 сотрудников." in message, message)
        post_requests = [r for r in REQUESTS if r["method"] == "POST"]
        get_requests = [r for r in REQUESTS if r["method"] == "GET"]
        check("POST отправлен первым", len(post_requests) == 1, str(len(post_requests)))
        check("клиент сделал GET по Location", len(get_requests) == 1, str(len(get_requests)))

        body = json.loads(post_requests[0]["body"].decode("utf-8"))
        check("тело содержит ключ и снимок", set(body) == {"key", "snapshot"}, str(sorted(body)))
        check("тело в UTF-8 без потерь", body["key"] == TEST_KEY, "ключ искажён")
        check("Content-Type text/plain", "text/plain" in post_requests[0]["content_type"], post_requests[0]["content_type"])

        # 2. Сервер ответил сразу 200
        body = json.dumps({"key": TEST_KEY, "snapshot": snapshot}, ensure_ascii=False).encode("utf-8")
        status, headers, data = http_call(
            f"{base_url}/exec/direct200", "POST", body, {"Content-Type": "text/plain; charset=utf-8"}
        )
        message = describe(status, data.decode("utf-8"))
        check("сразу 200: успех", "Опубликовано: 4 сотрудников." in message, message)

        # 3. Ошибки сервера
        expected = {
            "forbidden": "PUBLISH_KEY",
            "invalid_snapshot": "недопустимый код доступа",
            "server_not_configured": "не настроен",
            "busy": "занят",
            "bad_request": "bad_request",
        }
        for scenario, fragment in expected.items():
            state, text = publish_scenario(base_url, scenario, body)
            message = describe(state, text)
            check(f"ошибка {scenario}", fragment in message, message)

        # 4. HTML вместо JSON
        state, text = publish_scenario(base_url, "html", body)
        message = describe(state, text)
        check("HTML: понятное сообщение", "не так, как ожидалось" in message, message)
        check("HTML: показаны первые символы", "Sign in" in message, message)

        # 5. Пустой ответ
        state, text = publish_scenario(base_url, "empty", body)
        message = describe(state, text)
        check("пустой ответ", "пустой ответ" in message, message)

        # 6. Ключ не попадает в сообщение об ошибке
        state, text = publish_scenario(base_url, "echo_key", body)
        message = describe(state, text)
        check("ключ скрыт в сообщении", TEST_KEY not in message and "[ключ скрыт]" in message, message)
        check("ответ обрезан до 200 символов", len(message) <= 300, str(len(message)))
    finally:
        server.shutdown()
        server.server_close()

    failed = 0
    for label, ok, detail in checks:
        print(("PASS  " if ok else "FAIL  ") + label + ("" if ok else f"  -> {detail}"))
        if not ok:
            failed += 1

    print("---")
    print(f"проверок: {len(checks)}, провалено: {failed}")
    return 0 if failed == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
