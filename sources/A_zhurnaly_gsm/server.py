# -*- coding: utf-8 -*-
"""Локальный сервер журналов ГСМ.

Работает на Python 3.8 — это последняя версия Python для Windows 7.
Страницу открывайте в Firefox 115 ESR или Chrome 109. Internet Explorer не подходит.
"""
from __future__ import annotations

import json
import os
import re
import sys
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, unquote, urlparse

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(ROOT, "vendor"))
sys.path.insert(0, ROOT)

from gsm_journal.errors import ImportRejected  # noqa: E402
from gsm_journal.export_departure import build_departure_workbook  # noqa: E402
from gsm_journal.export_waybill import build_waybill_workbook  # noqa: E402
from gsm_journal.format import content_disposition, period_label  # noqa: E402
from gsm_journal.store import (  # noqa: E402
    add_driver,
    add_vehicle,
    delete_driver,
    delete_upload,
    delete_vehicle,
    departures_for_period,
    add_notice,
    import_workbook,
    list_state,
    update_driver,
    update_month_rows,
    update_vehicle,
    waybills_for_period,
)

HOST = os.environ.get("HOST", "0.0.0.0")
PORT = int(os.environ.get("PORT", "38471"))
STATIC = os.path.join(ROOT, "static")
SAMPLES = {
    "gsm-july": ("samples/gsm-daily-july.xlsx", "7.НОВЫЙ ГСМ ежедневный июль.xlsx"),
    "gsm-august": ("samples/gsm-daily-august.xlsx", "8.НОВЫЙ ГСМ ежедневный август.xlsx"),
    "departure-july": ("samples/departure-journal-july.xlsx", "7. журнал регистрации выхода (возврата) за июль.xlsx"),
    "waybill-july": ("samples/waybill-journal-july.xlsx", "Журнал учета движения путевых листов — июль 2026.xlsx"),
}
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def log(message):
    try:
        sys.stdout.write(message + "\n")
        sys.stdout.flush()
    except UnicodeError:
        sys.stdout.buffer.write((message + "\n").encode("utf-8", "replace"))
        sys.stdout.flush()


def parse_multipart(content_type, body):
    match = re.search(r'boundary=(?:"([^"]+)"|([^;]+))', content_type or "")
    if not match:
        return None
    boundary = (match.group(1) or match.group(2) or "").strip()
    if not boundary:
        return None
    marker = ("--" + boundary).encode("utf-8", "replace")
    for part in body.split(marker):
        if not part or part.startswith(b"--"):
            continue
        if part.startswith(b"\r\n"):
            part = part[2:]
        header_blob, sep, data = part.partition(b"\r\n\r\n")
        if not sep:
            continue
        if data.endswith(b"\r\n"):
            data = data[:-2]
        try:
            headers = header_blob.decode("utf-8")
        except UnicodeError:
            headers = header_blob.decode("latin-1")
        if 'name="file"' not in headers and "name=file" not in headers:
            continue
        filename = ""
        star = re.search(r"filename\*=UTF-8''([^\r\n;]+)", headers, flags=re.IGNORECASE)
        quoted = re.search(r'filename="([^"]*)"', headers)
        if star:
            filename = unquote(star.group(1))
        elif quoted:
            filename = quoted.group(1)
        return {"filename": filename or "ежедневник.xlsx", "data": data}
    return None


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt, *args):
        log("%s %s" % (self.address_string(), fmt % args))

    def _send(self, status, body, content_type, extra=None):
        if isinstance(body, str):
            payload = body.encode("utf-8")
        else:
            payload = body
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(payload)))
        self.send_header("Cache-Control", "no-store")
        if extra:
            for key, value in extra.items():
                self.send_header(key, value)
        self.end_headers()
        self.wfile.write(payload)

    def _json(self, status, payload):
        self._send(status, json.dumps(payload, ensure_ascii=False), "application/json; charset=utf-8")

    def _file(self, path, content_type, download_name=None):
        if not os.path.isfile(path):
            self._json(404, {"error": "Такого образца нет."})
            return
        with open(path, "rb") as handle:
            data = handle.read()
        extra = {}
        if download_name:
            extra["Content-Disposition"] = content_disposition(download_name)
        self._send(200, data, content_type, extra)

    def do_GET(self):
        try:
            parsed = urlparse(self.path)
            path = unquote(parsed.path)
            if path in ("/", "/index.html"):
                self._file(os.path.join(STATIC, "index.html"), "text/html; charset=utf-8")
                return
            if path == "/app.css":
                self._file(os.path.join(STATIC, "app.css"), "text/css; charset=utf-8")
                return
            if path == "/app.js":
                self._file(os.path.join(STATIC, "app.js"), "text/javascript; charset=utf-8")
                return
            if path == "/favicon.ico":
                self._send(204, b"", "text/plain")
                return
            if path == "/api/state":
                self._json(200, list_state())
                return
            if path == "/api/export/waybills":
                self._export(parsed.query, "waybills")
                return
            if path == "/api/export/departures":
                self._export(parsed.query, "departures")
                return
            if path == "/download/zhurnaly-gsm.zip":
                self._file(
                    os.path.join(ROOT, "dist", "zhurnaly-gsm.zip"),
                    "application/zip",
                    "Журналы-ГСМ-Оборонэнерго.zip",
                )
                return
            if path.startswith("/api/sample/"):
                name = path[len("/api/sample/") :]
                item = SAMPLES.get(name)
                if not item:
                    self._json(404, {"error": "Такого образца нет."})
                    return
                self._file(os.path.join(ROOT, item[0]), XLSX, item[1])
                return
            self._json(404, {"error": "Страница не найдена."})
        except ImportRejected as error:
            self._json(422, {"error": str(error)})
        except Exception:
            log("GET failed")
            self._json(500, {"error": "Не удалось открыть базу журналов."})

    def _export(self, query, kind):
        params = parse_qs(query)
        period = (params.get("period") or [""])[0]
        if not re.match(r"^\d{4}-\d{2}$", period or ""):
            self._json(422, {"error": "Укажите месяц выгрузки. Журнал скачивается за один месяц, в базе хранится весь период."})
            return
        if kind == "waybills":
            rows = waybills_for_period(period)["rows"]
            data = build_waybill_workbook(period, rows)
            filename = "8. Журнал учета движения путевых листов — %s.xlsx" % period_label(period)
        else:
            rows = departures_for_period(period)["rows"]
            data = build_departure_workbook(period, rows)
            filename = "7. Журнал регистрации выхода (возврата) — %s.xlsx" % period_label(period)
        self._send(200, data, XLSX, {"Content-Disposition": content_disposition(filename)})

    def _read_json(self):
        length = int(self.headers.get("Content-Length") or "0")
        raw = self.rfile.read(length) if length else b""
        if not raw:
            return {}
        try:
            payload = json.loads(raw.decode("utf-8"))
        except (UnicodeError, ValueError):
            raise ImportRejected("Не удалось прочитать данные формы.")
        if not isinstance(payload, dict):
            raise ImportRejected("Не удалось прочитать данные формы.")
        return payload

    def do_POST(self):
        try:
            parsed = urlparse(self.path)
            path = unquote(parsed.path)
            if path == "/api/drivers/save":
                result = update_driver(self._read_json())
                payload = {"ok": True}
                payload.update(result)
                self._json(200, payload)
                return
            if path == "/api/vehicles/save":
                result = update_vehicle(self._read_json())
                payload = {"ok": True}
                payload.update(result)
                self._json(200, payload)
                return
            if path == "/api/drivers":
                result = add_driver(self._read_json())
                payload = {"ok": True}
                payload.update(result)
                self._json(200, payload)
                return
            if path == "/api/vehicles":
                result = add_vehicle(self._read_json())
                payload = {"ok": True}
                payload.update(result)
                self._json(200, payload)
                return
            if path.startswith("/api/months/"):
                period = path[len("/api/months/") :]
                body = self._read_json()
                result = update_month_rows(period, body.get("rows") or [], body.get("kind") or "departures")
                payload = {"ok": True}
                payload.update(result)
                self._json(200, payload)
                return
            if path != "/api/upload":
                self._json(404, {"error": "Страница не найдена."})
                return
            length = int(self.headers.get("Content-Length") or "0")
            if length > 21 * 1024 * 1024:
                self._json(422, {"ok": False, "error": "Загрузка отклонена: файл больше 20 МБ."})
                return
            body = self.rfile.read(length) if length else b""
            part = parse_multipart(self.headers.get("Content-Type"), body)
            if not part:
                self._json(422, {"ok": False, "error": "Загрузка отклонена: выберите файл ежедневника .xlsx."})
                return
            name = part["filename"] or "ежедневник.xlsx"
            if not name.lower().endswith(".xlsx"):
                self._json(
                    422,
                    {
                        "ok": False,
                        "error": "Загрузка отклонена: нужен файл Excel .xlsx. «%s» — другой формат. Книгу .xls сохраните как .xlsx и загрузите снова."
                        % name,
                    },
                )
                return
            if not part["data"]:
                self._json(422, {"ok": False, "error": "Загрузка отклонена: файл пустой."})
                return
            if len(part["data"]) > 20 * 1024 * 1024:
                self._json(422, {"ok": False, "error": "Загрузка отклонена: файл больше 20 МБ."})
                return
            result = import_workbook(name, part["data"])
            payload = {"ok": True}
            payload.update(result)
            self._json(200, payload)
        except ImportRejected as error:
            add_notice("error", str(error))
            self._json(422, {"ok": False, "error": str(error)})
        except Exception as error:
            log("upload failed: %s" % error)
            self._json(500, {"ok": False, "error": "Не удалось записать журнал. Файл не проведён, база не изменилась."})

    def do_DELETE(self):
        try:
            parsed = urlparse(self.path)
            path = unquote(parsed.path)
            if path.startswith("/api/drivers/"):
                result = delete_driver(path[len("/api/drivers/") :])
            elif path.startswith("/api/vehicles/"):
                result = delete_vehicle(path[len("/api/vehicles/") :])
            elif path.startswith("/api/uploads/") and path != "/api/uploads/":
                result = delete_upload(path[len("/api/uploads/") :])
            else:
                self._json(404, {"error": "Страница не найдена."})
                return
            payload = {"ok": True}
            payload.update(result)
            self._json(200, payload)
        except ImportRejected as error:
            self._json(422, {"ok": False, "error": str(error)})
        except Exception as error:
            log("delete failed: %s" % error)
            self._json(500, {"ok": False, "error": "Не удалось удалить загрузку."})


def main():
    if sys.version_info < (3, 8):
        log("Нужен Python 3.8 или новее. На Windows 7 поставьте Python 3.8.10.")
        return 1
    server = ThreadingHTTPServer((HOST, PORT), Handler)
    log("Журналы ГСМ: http://127.0.0.1:%s" % PORT)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        log("остановка")
    finally:
        server.server_close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
