# -*- coding: utf-8 -*-
"""VK-бот «Учёт механика»: телефон → локальный агент → ежедневник.

Работает без VPN, без сервера и без входящих портов: ПК сам опрашивает
Long Poll API VK. Токен и ID сообщества лежат в ``agent/config.json``
(файл не входит в git).

Запуск:
    start_vk_agent.bat
или:
    runtime\\python.exe agent\\vk_agent.py
"""

from __future__ import annotations

import datetime
import json
import os
import random
import sys
import time
import traceback
import urllib.error
import urllib.parse
import urllib.request

BASE = "https://api.vk.com/method/"
VK_VERSION = "5.199"
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)
os.environ.setdefault("UCHET_ROOT", ROOT)

from core import db as core_db  # noqa: E402
from core import remote_agent as agent  # noqa: E402


def log(message):
    line = "[%s] %s" % (datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), message)
    try:
        with open(os.path.join(HERE, "vk_agent.log"), "a", encoding="utf-8") as handle:
            handle.write(line + "\n")
    except OSError:
        pass


def load_config():
    path = os.environ.get("UCHET_AGENT_CONFIG") or os.path.join(HERE, "config.json")
    if not os.path.isfile(path):
        raise SystemExit(
            "Не найден %s.\nСкопируйте agent\\config.example.json в agent\\config.json "
            "и впишите токен сообщества VK, group_id и свой VK ID." % path
        )
    with open(path, "r", encoding="utf-8") as handle:
        data = json.load(handle)
    token = str(data.get("vk_token") or "").strip()
    group_id = data.get("group_id")
    allowed = data.get("allowed_user_ids") or []
    if not token or not group_id:
        raise SystemExit("В agent\\config.json нужны vk_token и group_id.")
    allowed = [int(x) for x in allowed if str(x).strip()]
    return {
        "token": token,
        "group_id": int(group_id),
        "allowed": allowed,
        "wait": int(data.get("wait") or 25),
    }


def vk(method, params, token, post=False, timeout=40):
    data = dict(params)
    data["access_token"] = token
    data["v"] = VK_VERSION
    encoded = urllib.parse.urlencode(data).encode("utf-8")
    if post:
        request = urllib.request.Request(
            BASE + method,
            data=encoded,
            headers={"Content-Type": "application/x-www-form-urlencoded"},
        )
    else:
        request = urllib.request.Request(BASE + method + "?" + encoded.decode("utf-8"))
    with urllib.request.urlopen(request, timeout=timeout) as response:
        payload = json.loads(response.read().decode("utf-8"))
    if "error" in payload:
        error = payload["error"]
        raise RuntimeError("VK API %s: %s" % (method, error.get("error_msg") or error))
    return payload.get("response")


def send(config, peer_id, text):
    text = str(text or "").strip()
    if not text:
        return
    # VK ограничивает длину сообщения; режем аккуратно.
    for start in range(0, len(text), 4000):
        chunk = text[start:start + 4000]
        try:
            vk(
                "messages.send",
                {
                    "peer_id": int(peer_id),
                    "message": chunk,
                    "random_id": random.randint(-2 ** 31, 2 ** 31 - 1),
                },
                config["token"],
                post=True,
            )
        except Exception as exc:  # noqa: BLE001
            log("send failed: %s" % exc)


def get_message(update):
    obj = update.get("object") or {}
    if isinstance(obj, dict) and "message" in obj:
        return obj.get("message") or {}
    return obj if isinstance(obj, dict) else {}


def process(conn, config, pending, user_id, text):
    """Обработать одно сообщение. Возвращает текст ответа."""
    text = str(text or "").strip()
    if not text:
        return ""
    low = text.lower().replace("ё", "е").strip()
    state = pending.get(user_id)
    if state is not None:
        if low in ("да", "да.", "подтверждаю", "запиши", "записать", "ок", "ok", "+"):
            pending.pop(user_id, None)
            try:
                return agent.apply_update(conn, state, user="Телефон (VK)")
            except Exception as exc:  # noqa: BLE001
                return "Не записал: %s" % exc
        if low in ("нет", "нет.", "отмена", "отмени", "не надо", "-"):
            pending.pop(user_id, None)
            return "Хорошо, не записываю."
        # Новая команда вместо старой — старую забываем.
        pending.pop(user_id, None)
    try:
        if low in ("/start", "start", "привет", "здравствуйте"):
            return (
                "Здравствуйте! Я помощник «Учёт механика».\n"
                "Напишите или надиктуйте: «сегодня выезд 316, проедет 78 км, залито 50 литров».\n"
                + agent.help_text()
            )
        parsed = agent.parse(conn, text)
        action = parsed.get("action")
        if action == "help":
            return agent.help_text()
        if action == "undo":
            try:
                return agent.undo_last(conn, user="Телефон (VK)")
            except Exception as exc:  # noqa: BLE001
                return str(exc)
        if action == "summary":
            return agent.summary_text(conn, parsed)
        if action == "clarify":
            return parsed.get("question") or "Уточните команду."
        if action == "update":
            preview = agent.preview_text(conn, parsed)
            pending[user_id] = parsed
            return preview
        return "Не понял команду. Напишите «помощь»."
    except Exception as exc:  # noqa: BLE001
        log("process error: %s\n%s" % (exc, traceback.format_exc()))
        return "Ошибка: %s" % exc


def poll_once(config, ts):
    server = vk(
        "groups.getLongPollServer",
        {"group_id": config["group_id"]},
        config["token"],
    )
    if not server:
        return None, []
    url = server["server"] + "?" + urllib.parse.urlencode(
        {
            "act": "a_check",
            "key": server["key"],
            "ts": ts or server["ts"],
            "wait": config["wait"],
        }
    )
    with urllib.request.urlopen(url, timeout=config["wait"] + 15) as response:
        payload = json.loads(response.read().decode("utf-8"))
    if "failed" in payload:
        raise RuntimeError("Long Poll failed: %s" % payload.get("failed"))
    return payload.get("ts"), payload.get("updates") or []


def main():
    try:
        sys.stdout.reconfigure(errors="replace")
        sys.stderr.reconfigure(errors="replace")
    except Exception:
        pass
    config = load_config()
    conn = core_db.shared_connection()
    pending = {}
    ts = None
    log("started; group=%s allowed=%s" % (config["group_id"], config["allowed"]))
    print("VK-агент запущен. Пишите боту в VK. Ctrl+C — выход.")
    while True:
        try:
            ts, updates = poll_once(config, ts)
            for update in updates:
                if update.get("type") not in ("message_new", "message_reply"):
                    continue
                message = get_message(update)
                from_id = message.get("from_id")
                peer_id = message.get("peer_id") or from_id
                text = message.get("text") or ""
                if from_id is None or peer_id is None:
                    continue
                if config["allowed"] and int(from_id) not in config["allowed"]:
                    log("ignored message from %s" % from_id)
                    send(
                        config,
                        peer_id,
                        "Доступ не настроен. Ваш VK ID: %s. Добавьте его в allowed_user_ids в agent\\config.json и перезапустите агента." % from_id,
                    )
                    continue
                if not config["allowed"]:
                    send(
                        config,
                        peer_id,
                        "Агент ещё не привязан. Ваш VK ID: %s. Добавьте его в allowed_user_ids в agent\\config.json и перезапустите агента." % from_id,
                    )
                    continue
                log("message from %s: %s" % (from_id, text[:120]))
                reply = process(conn, config, pending, int(from_id), text)
                if reply:
                    send(config, peer_id, reply)
        except KeyboardInterrupt:
            break
        except Exception as exc:  # noqa: BLE001
            log("poll error: %s" % exc)
            print("Ошибка опроса VK: %s. Повтор через 10 с." % exc)
            time.sleep(10)
    try:
        conn.close()
    except Exception:
        pass


if __name__ == "__main__":
    main()
