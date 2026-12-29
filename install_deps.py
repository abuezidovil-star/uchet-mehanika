# -*- coding: utf-8 -*-
"""Офлайн-установка зависимостей из vendor/wheels (Python 3.8)."""

import os
import sys
import traceback


def _emergency_log(text):
    # type: (str) -> None
    """Журнал без импорта core: сработает, даже если пакеты ещё не видны."""
    path = os.environ.get("UCHET_INSTALL_LOG")
    if not path:
        local = os.environ.get("LOCALAPPDATA")
        folder = os.path.join(local, "UchetATGSM") if local else ""
        if folder:
            try:
                os.makedirs(folder, exist_ok=True)
            except OSError:
                folder = ""
        if folder and os.path.isdir(folder):
            path = os.path.join(folder, "install.log")
        else:
            path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "install.log")
    try:
        parent = os.path.dirname(path)
        if parent and not os.path.isdir(parent):
            os.makedirs(parent)
        with open(path, "a", encoding="utf-8") as handle:
            handle.write(text)
            if not text.endswith("\n"):
                handle.write("\n")
    except OSError as exc:
        sys.stderr.write("Не удалось записать журнал %s: %s\n" % (path, exc))
    print("Журнал: %s" % path)


def main(argv=None):
    # type: (object) -> int
    del argv
    from core import deps, paths

    paths.set_project_root(paths.project_root())
    paths.ensure_dirs()
    print("Журнал: %s" % deps.install_log_path())
    problem = deps.pth_site_disabled()
    if problem:
        print(problem)
        deps.write_install_log(problem)
        if deps.rewrite_python_pth():
            print("Файл runtime\\python38._pth исправлен. Закройте окно и запустите программу ещё раз.")
        return 1
    report = deps.ensure_ready(install=True, check_windows=True)
    text = report.as_text()
    print(text)
    if report.errors:
        return 1
    if report.missing:
        return 2
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except Exception:
        details = traceback.format_exc()
        sys.stderr.write(details + "\n")
        _emergency_log(details)
        sys.exit(1)
