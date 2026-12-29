# -*- coding: utf-8 -*-
"""Локальная проверка удалённого агента без VK.

Пример:
    runtime\\python.exe agent\\cli.py "сегодня выезд 316, проедет 78 км, залито 50 литров"
    runtime\\python.exe agent\\cli.py --yes "сегодня выезд 316, проедет 78 км, залито 50 литров"
    runtime\\python.exe agent\\cli.py "сводка 316"
"""

from __future__ import annotations

import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)
os.environ.setdefault("UCHET_ROOT", ROOT)

from core import db as core_db  # noqa: E402
from core import remote_agent as agent  # noqa: E402


def main(argv=None):
    try:
        sys.stdout.reconfigure(errors="replace")
        sys.stderr.reconfigure(errors="replace")
    except Exception:
        pass
    args = list(sys.argv[1:] if argv is None else argv)
    auto_yes = False
    if "--yes" in args:
        auto_yes = True
        args.remove("--yes")
    text = " ".join(args).strip()
    if not text:
        print('Укажите фразу: cli.py "сегодня 316, 78 км, залито 50 л"')
        return 2
    conn = core_db.shared_connection()
    try:
        parsed = agent.parse(conn, text)
        action = parsed.get("action")
        if action == "help":
            print(agent.help_text())
        elif action == "undo":
            print(agent.undo_last(conn, user="Локальный CLI"))
        elif action == "summary":
            print(agent.summary_text(conn, parsed))
        elif action == "clarify":
            print(parsed.get("question"))
        elif action == "update":
            print(agent.preview_text(conn, parsed))
            if auto_yes:
                print()
                print(agent.apply_update(conn, parsed, user="Локальный CLI"))
            else:
                print('\n(добавьте --yes, чтобы действительно записать)')
        else:
            print("Не понял команду.")
    except Exception as exc:  # noqa: BLE001
        print("Ошибка: %s" % exc)
        return 1
    finally:
        conn.close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
