# -*- coding: utf-8 -*-
"""Резервные копии ``data/uchet.db`` через ``sqlite3.Connection.backup()``.

Исходники копируют **живой файл** базы байт в байт:
``B_shiny_akb/app/database.py:285`` (``dest.write_bytes(db.read_bytes())``) и
``C_uchet_at/fleet/backup.py:45`` (``shutil.copy2``). Если в этот момент есть
незакоммиченная транзакция, копия получается несогласованной (V-08.7). На общей
базе четырёх разделов вероятность этого выше, поэтому здесь используется
штатный онлайновый backup SQLite, а каждая копия сразу проверяется
``PRAGMA integrity_check``.

Что делает модуль:

* :func:`backup_database` — копия в ``backup/<вид>/uchet_<метка>.db`` с проверкой;
* :func:`backup_before_migration` — обязательная копия **до** миграции схемы;
* :func:`daily_backup` — одна копия в сутки;
* :class:`BackupScheduler` — фоновые копии по расписанию (по умолчанию
  каждые 30 минут и ежедневно в 00:00) в выбранную пользователем папку;
  авто- и дневная копии перезаписываются поверх (одна актуальная копия
  каждого вида), новая записывается во временный файл и заменяет старую
  только после проверки целостности;
* :class:`AutoBackup` — прежний простой таймер (оставлен для совместимости).

Python 3.8, только стандартная библиотека.
"""

import os
import shutil
import sqlite3
import threading
import time
from datetime import datetime
from typing import List, Optional, Tuple

from . import db as core_db
from . import log as core_log
from . import paths

__all__ = [
    "AUTO_INTERVAL_SECONDS",
    "AutoBackup",
    "BackupScheduler",
    "BackupError",
    "BACKUP_DEFAULTS",
    "KIND_LABELS",
    "apply_pending_restore",
    "backup_before_migration",
    "backup_database",
    "backup_root",
    "backup_status",
    "daily_backup",
    "default_backup_root",
    "integrity_check",
    "list_backups",
    "migrate_local_backups",
    "read_config",
    "save_config",
    "schedule_restore",
]


#: Прежний интервал автосохранения (совместимость).
AUTO_INTERVAL_SECONDS = 300

#: Настройки резервного копирования по умолчанию.
BACKUP_DEFAULTS = {
    "configured": False,
    "root": "",
    "interval_minutes": 30,
    "daily_time": "00:00",
    "auto_enabled": True,
    "daily_enabled": True,
    "keep_auto": 48,
    "keep_daily": 30,
}

#: Сколько копий хранить по видам.
KEEP = {
    "auto": 48,
    "daily": 30,
    "manual": 30,
    "pre_migration": 20,
    "pre_restore": 10,
}

KIND_LABELS = {
    "auto": "Автосохранение",
    "daily": "За день",
    "manual": "Вручную",
    "pre_migration": "Перед обновлением",
    "pre_restore": "Перед восстановлением",
}

_PREFIX = "uchet_"
_SUFFIX = ".db"

#: Авто- и дневная копии всегда лежат в одном файле и перезаписываются.
FIXED_FILES = {
    "auto": "uchet_auto.db",
    "daily": "uchet_daily.db",
}

_CONFIG_PREFIX = "backup."


class BackupError(RuntimeError):
    """Не удалось создать или проверить резервную копию."""


def default_backup_root():
    # type: () -> str
    """Папка для копий по умолчанию (рядом с «Документами»)."""
    documents = os.path.join(
        os.path.expanduser("~"), "Documents", "Учёт механика",
        "Резервные копии",
    )
    return os.path.abspath(documents)


def _flag(value):
    return str(value or "").strip().lower() in ("1", "true", "yes", "да")


def read_config(source_path=None, conn=None):
    # type: (Optional[str], object) -> dict
    """Прочитать настройки резервного копирования из ``app_state``.

    Если база ещё не создана или таблицы нет — возвращаются значения по
    умолчанию (резервное копирование считается ненастроенным).
    """
    config = dict(BACKUP_DEFAULTS)
    values = {}
    try:
        if conn is not None:
            for key in (
                "configured", "root", "interval_minutes", "daily_time",
                "auto_enabled", "daily_enabled", "keep_auto", "keep_daily",
            ):
                values[key] = core_db.get_state(conn, _CONFIG_PREFIX + key)
        else:
            path = source_path or core_db.db_path()
            if path and os.path.isfile(path):
                uri = "file:%s?mode=ro" % os.path.abspath(path).replace("\\", "/")
                db = sqlite3.connect(uri, uri=True, timeout=5)
                try:
                    rows = db.execute(
                        "SELECT key, value FROM app_state WHERE key LIKE ?",
                        (_CONFIG_PREFIX + "%",),
                    ).fetchall()
                finally:
                    db.close()
                for key, value in rows:
                    values[key[len(_CONFIG_PREFIX):]] = value
    except (sqlite3.Error, OSError):
        return config
    config["configured"] = _flag(values.get("configured"))
    root = str(values.get("root") or "").strip()
    if root:
        config["root"] = os.path.abspath(os.path.expanduser(root))
    try:
        config["interval_minutes"] = max(
            1, int(values.get("interval_minutes") or config["interval_minutes"])
        )
    except (TypeError, ValueError):
        pass
    daily_time = str(values.get("daily_time") or config["daily_time"]).strip()
    if _valid_time(daily_time):
        config["daily_time"] = daily_time
    for key in ("auto_enabled", "daily_enabled"):
        if values.get(key) is not None:
            config[key] = _flag(values.get(key))
    for key in ("keep_auto", "keep_daily"):
        if values.get(key) is not None:
            try:
                config[key] = max(1, int(values[key]))
            except (TypeError, ValueError):
                pass
    return config


def _valid_time(text):
    try:
        parts = str(text).strip().split(":")
        if len(parts) != 2:
            return False
        hour, minute = int(parts[0]), int(parts[1])
        return 0 <= hour <= 23 and 0 <= minute <= 59
    except (TypeError, ValueError):
        return False


def save_config(
    conn,
    root,
    interval_minutes=30,
    daily_time="00:00",
    auto_enabled=True,
    daily_enabled=True,
    keep_auto=48,
    keep_daily=30,
    migrate_local=True,
):
    # type: (object, str, int, str, bool, bool, int, int, bool) -> dict
    """Сохранить настройки копирования и подготовить папку."""
    root = os.path.abspath(os.path.expanduser(str(root or "").strip()))
    if not root:
        raise BackupError("Не указана папка для резервных копий.")
    interval_minutes = max(1, int(interval_minutes or 30))
    if not _valid_time(daily_time):
        raise BackupError("Неверное время ежедневной копии (нужно ЧЧ:ММ).")
    try:
        for kind in ("auto", "daily", "manual", "pre_migration", "pre_restore"):
            os.makedirs(os.path.join(root, kind), exist_ok=True)
        probe = os.path.join(root, ".write_test")
        with open(probe, "w", encoding="utf-8") as handle:
            handle.write("ok")
        os.remove(probe)
    except OSError as exc:
        raise BackupError("Папка недоступна для записи: %s" % exc)
    previous = read_config(conn=conn)
    values = {
        "root": root,
        "configured": "1",
        "interval_minutes": str(interval_minutes),
        "daily_time": str(daily_time),
        "auto_enabled": "1" if auto_enabled else "0",
        "daily_enabled": "1" if daily_enabled else "0",
        "keep_auto": str(max(1, int(keep_auto or 48))),
        "keep_daily": str(max(1, int(keep_daily or 30))),
    }
    for key, value in values.items():
        core_db.set_state(conn, _CONFIG_PREFIX + key, value)
    try:
        conn.commit()
    except Exception:
        pass
    if migrate_local and not previous.get("configured"):
        migrate_local_backups(root)
    return read_config(conn=conn)


def backup_root(source_path=None, conn=None, root=None):
    # type: (Optional[str], object, Optional[str]) -> str
    """Куда складывать копии: выбранная папка или локальный backup/."""
    if root:
        return os.path.abspath(os.path.expanduser(str(root)))
    config = read_config(source_path=source_path, conn=conn)
    if config.get("configured") and config.get("root"):
        return config["root"]
    return paths.backup_dir()


def migrate_local_backups(new_root):
    # type: (str) -> int
    """Перенести старые локальные копии в выбранную папку (копированием)."""
    local = paths.backup_dir()
    target = os.path.abspath(os.path.expanduser(str(new_root)))
    if not os.path.isdir(local):
        return 0
    if os.path.realpath(local) == os.path.realpath(target):
        return 0
    copied = 0
    for name in os.listdir(local):
        source = os.path.join(local, name)
        if not os.path.isdir(source):
            continue
        destination = os.path.join(target, name)
        os.makedirs(destination, exist_ok=True)
        for filename in os.listdir(source):
            src_file = os.path.join(source, filename)
            dst_file = os.path.join(destination, filename)
            if os.path.isfile(src_file) and not os.path.exists(dst_file):
                try:
                    shutil.copy2(src_file, dst_file)
                    copied += 1
                except OSError:
                    pass
    return copied


def _kind_dir(kind, root=None, source_path=None):
    # type: (str, Optional[str], Optional[str]) -> str
    base = backup_root(source_path=source_path, root=root)
    if kind == "auto":
        directory = os.path.join(base, "auto")
    elif kind == "daily":
        directory = os.path.join(base, "daily")
    else:
        directory = os.path.join(base, kind)
    directory = os.path.abspath(directory)
    if not os.path.isdir(directory):
        os.makedirs(directory)
    return directory


def integrity_check(path):
    # type: (str) -> Tuple[bool, str]
    """``PRAGMA integrity_check`` для файла базы.

    Возвращает ``(ok, сообщение)``; сообщение — то, что вернул SQLite.
    """
    conn = sqlite3.connect(str(path))
    try:
        try:
            row = conn.execute("PRAGMA integrity_check").fetchone()
        except sqlite3.DatabaseError as exc:
            return (False, str(exc))
    finally:
        conn.close()
    result = "" if row is None else str(row[0])
    return (result.lower() == "ok", result)


def backup_database(
    kind="manual", source_path=None, dest_path=None, label=None, root=None,
):
    # type: (str, Optional[str], Optional[str], Optional[str]) -> str
    """Создаёт копию базы онлайновым backup-ом SQLite и проверяет её.

    :param kind: ``manual`` | ``auto`` | ``daily`` | ``pre_migration``.
    :returns: путь к созданной копии.
    :raises BackupError: если копия не прошла ``integrity_check``.
    """
    logger = core_log.get_logger("backup")
    source = source_path or core_db.db_path()
    if not os.path.isfile(source):
        raise BackupError("База данных не найдена: %s" % source)
    if dest_path is None:
        directory = _kind_dir(kind, root=root, source_path=source_path)
        if kind in FIXED_FILES:
            dest_path = os.path.join(directory, FIXED_FILES[kind])
        else:
            stamp = label or datetime.now().strftime("%Y%m%d_%H%M%S")
            dest_path = os.path.join(
                directory, "%s%s%s" % (_PREFIX, stamp, _SUFFIX)
            )
    dest_path = os.path.abspath(dest_path)
    destination_dir = os.path.dirname(dest_path)
    if destination_dir:
        os.makedirs(destination_dir, exist_ok=True)
    # Пишем во временный файл рядом с целевым и заменяем старую копию
    # только после успешного backup и integrity_check. Пока новая копия
    # не готова, предыдущая остаётся на месте.
    temp_path = "%s.tmp-%s" % (
        dest_path, datetime.now().strftime("%Y%m%d%H%M%S%f")
    )
    if os.path.exists(temp_path):
        os.remove(temp_path)

    src_conn = sqlite3.connect(str(source))
    dst_conn = sqlite3.connect(str(temp_path))
    try:
        src_conn.execute("PRAGMA busy_timeout = %d" % core_db.BUSY_TIMEOUT_MS)
        src_conn.backup(dst_conn)
    except sqlite3.Error as exc:
        try:
            os.remove(temp_path)
        except OSError:
            pass
        raise BackupError("Не удалось создать резервную копию: %s" % exc)
    finally:
        dst_conn.close()
        src_conn.close()

    ok, message = integrity_check(temp_path)
    if not ok:
        try:
            os.remove(temp_path)
        except OSError:
            pass
        raise BackupError(
            "Резервная копия повреждена (integrity_check: %s). Копия удалена." % message
        )
    os.replace(temp_path, dest_path)
    base = backup_root(source_path=source_path, root=root)
    if kind in FIXED_FILES:
        # После успешной замены убираем старые копии этого вида, чтобы
        # оставалась одна актуальная авто-/дневная копия.
        _cleanup_kind(destination_dir, os.path.basename(dest_path))
    elif paths.is_inside(destination_dir, base):
        _rotate(destination_dir, KEEP.get(kind, 30))
    logger.info("Резервная копия создана: %s", dest_path)
    return dest_path


def backup_before_migration(version_from=None, version_to=None, source_path=None):
    # type: (Optional[int], Optional[int], Optional[str]) -> str
    """Обязательная копия перед изменением схемы.

    Вызывается до любой миграции: на общей базе откатить неудачную миграцию
    иначе нечем (ср. ``fleet/db.py:199``, где файл базы просто удалялся).
    """
    parts = [datetime.now().strftime("%Y%m%d_%H%M%S")]
    if version_from is not None:
        parts.append("v%s" % version_from)
    if version_to is not None:
        parts.append("to%s" % version_to)
    return backup_database(
        kind="pre_migration", source_path=source_path, label="_".join(parts)
    )


def daily_backup(source_path=None, today=None, root=None):
    # type: (Optional[str], Optional[str]) -> Optional[str]
    """Одна копия в сутки. Если сегодняшняя уже есть — ничего не делает."""
    stamp = today or datetime.now().strftime("%Y-%m-%d")
    dest = os.path.join(
        _kind_dir("daily", root=root, source_path=source_path),
        FIXED_FILES["daily"],
    )
    if os.path.isfile(dest):
        try:
            existing = datetime.fromtimestamp(os.path.getmtime(dest)).strftime(
                "%Y-%m-%d"
            )
        except OSError:
            existing = ""
        if existing == stamp:
            return None
    return backup_database(
        kind="daily", source_path=source_path, dest_path=dest, root=root
    )


def list_backups(kind=None, root=None, source_path=None):
    # type: (Optional[str]) -> List[str]
    """Пути к копиям (свежие первыми)."""
    kinds = (
        [kind]
        if kind
        else ["auto", "daily", "manual", "pre_migration", "pre_restore"]
    )
    found = []  # type: List[str]
    for item in kinds:
        directory = _kind_dir(item, root=root, source_path=source_path)
        for name in os.listdir(directory):
            if name.startswith(_PREFIX) and name.endswith(_SUFFIX):
                found.append(os.path.join(directory, name))
    found.sort(key=lambda path: os.path.getmtime(path), reverse=True)
    return found


def pending_restore_path(source_path=None):
    # type: (Optional[str]) -> str
    """Путь, куда кладётся копия для восстановления при следующем запуске."""
    return (source_path or core_db.db_path()) + ".pending_restore"


def schedule_restore(source_path):
    # type: (str) -> str
    """Подготовить восстановление базы из копии (применится при запуске).

    Текущая база сразу сохраняется в ``backup/pre_restore``. Файл копии
    копируется рядом с базой; при следующем запуске он заменит её до
    открытия соединений — это безопаснее, чем подменять файл под работающим
    приложением.
    """
    source = os.path.abspath(str(source_path))
    if not os.path.isfile(source):
        raise BackupError("Файл копии не найден: %s" % source)
    ok, message = integrity_check(source)
    if not ok:
        raise BackupError(
            "Копия повреждена (integrity_check: %s)." % message
        )
    try:
        test = sqlite3.connect(source)
        tables = {
            row[0]
            for row in test.execute(
                "SELECT name FROM sqlite_master WHERE type = 'table'"
            )
        }
        test.close()
    except sqlite3.Error as exc:
        raise BackupError("Не удалось прочитать копию: %s" % exc)
    if "daily_months" not in tables or "master_vehicles" not in tables:
        raise BackupError(
            "Это не база «Учёт механика»: в файле нет нужных таблиц."
        )
    current = core_db.db_path()
    if os.path.abspath(current) == source:
        raise BackupError("Нельзя восстановить базу из неё же.")
    backup_database(kind="pre_restore", source_path=current)
    target = pending_restore_path()
    try:
        shutil.copy2(source, target)
    except OSError as exc:
        raise BackupError("Не удалось подготовить восстановление: %s" % exc)
    return target


def apply_pending_restore(source_path=None):
    # type: (Optional[str]) -> Optional[str]
    """Заменить базу подготовленной копией до открытия соединений.

    Вызывается из ``configure_unified_app``. Возвращает путь к базе, если
    восстановление выполнено, иначе ``None``.
    """
    current = source_path or core_db.db_path()
    pending = pending_restore_path(current)
    if not os.path.isfile(pending):
        return None
    ok, message = integrity_check(pending)
    if not ok:
        bad = pending + ".bad"
        try:
            os.replace(pending, bad)
        except OSError:
            pass
        core_log.get_logger("backup").error(
            "Отложенная копия повреждена (%s), восстановление отменено.", message
        )
        return None
    try:
        if os.path.isfile(current):
            backup_database(kind="pre_restore", source_path=current)
        for suffix in ("-wal", "-shm", "-journal"):
            extra = current + suffix
            if os.path.exists(extra):
                os.remove(extra)
        shutil.copy2(pending, current)
        os.remove(pending)
    except (OSError, BackupError) as exc:
        core_log.get_logger("backup").error(
            "Не удалось применить отложенную копию: %s", exc
        )
        return None
    try:
        conn = sqlite3.connect(current)
        conn.execute(
            "INSERT OR REPLACE INTO app_state (key, value) VALUES (?, ?)",
            (
                "backup_restored_at",
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            ),
        )
        conn.commit()
        conn.close()
    except sqlite3.Error:
        pass
    core_log.get_logger("backup").info(
        "База восстановлена из отложенной копии: %s", current
    )
    return current


def _rotate(directory, keep):
    # type: (str, int) -> None
    if keep <= 0:
        return
    names = [
        os.path.join(directory, name)
        for name in os.listdir(directory)
        if name.startswith(_PREFIX) and name.endswith(_SUFFIX)
    ]
    if len(names) <= keep:
        return
    names.sort(key=lambda path: os.path.getmtime(path), reverse=True)
    for path in names[keep:]:
        try:
            os.remove(path)
        except OSError as exc:  # копию мог занять антивирус — это не повод падать
            core_log.get_logger("backup").warning(
                "Не удалось удалить старую копию %s: %s", path, exc
            )


class AutoBackup(object):
    """Фоновое автосохранение базы каждые ``interval`` секунд.

    Поток не демонический по смыслу работы, но помечен ``daemon=True``, чтобы
    не держать закрытие окна; текущая копия при этом уже либо создана целиком,
    либо не начата — ``sqlite3.backup()`` атомарен на уровне файла-назначения.
    """

    def __init__(self, interval=AUTO_INTERVAL_SECONDS, source_path=None):
        # type: (int, Optional[str]) -> None
        self.interval = int(interval)
        self.source_path = source_path
        self._stop = threading.Event()
        self._thread = None  # type: Optional[threading.Thread]
        self.last_path = None  # type: Optional[str]
        self.last_error = None  # type: Optional[str]

    def start(self):
        # type: () -> None
        if self._thread is not None and self._thread.is_alive():
            return
        self._stop.clear()
        self._thread = threading.Thread(
            target=self._run, name="uchet-autobackup", daemon=True
        )
        self._thread.start()

    def stop(self, timeout=5.0):
        # type: (float) -> None
        self._stop.set()
        thread = self._thread
        if thread is not None:
            thread.join(timeout)
        self._thread = None

    def run_once(self):
        # type: () -> Optional[str]
        """Одно автосохранение; ошибки пишутся в журнал, но не всплывают."""
        try:
            self.last_path = backup_database(kind="auto", source_path=self.source_path)
            self.last_error = None
        except (BackupError, OSError, paths.PathError) as exc:
            self.last_error = str(exc)
            core_log.get_logger("backup").error("Автосохранение не удалось: %s", exc)
            return None
        return self.last_path

    def _run(self):
        # type: () -> None
        while not self._stop.wait(self.interval):
            started = time.time()
            self.run_once()
            elapsed = time.time() - started
            if elapsed > self.interval:  # pragma: no cover - очень медленный диск
                core_log.get_logger("backup").warning(
                    "Автосохранение заняло %.1f с — дольше интервала.", elapsed
                )


def _latest_mtime(root, kind):
    directory = os.path.join(root, kind)
    if not os.path.isdir(directory):
        return None
    latest = None
    for name in os.listdir(directory):
        if not (name.startswith(_PREFIX) and name.endswith(_SUFFIX)):
            continue
        try:
            stamp = os.path.getmtime(os.path.join(directory, name))
        except OSError:
            continue
        if latest is None or stamp > latest:
            latest = stamp
    return datetime.fromtimestamp(latest) if latest is not None else None


def _daily_exists(root, day=None):
    day = day or datetime.now().strftime("%Y-%m-%d")
    path = os.path.join(root, "daily", FIXED_FILES["daily"])
    if not os.path.isfile(path):
        return False
    try:
        return datetime.fromtimestamp(os.path.getmtime(path)).strftime("%Y-%m-%d") == day
    except OSError:
        return False


def _cleanup_kind(directory, keep_name):
    """Удалить старые копии вида, кроме актуального файла."""
    if not os.path.isdir(directory):
        return
    for name in os.listdir(directory):
        if name == keep_name:
            continue
        if not (name.startswith(_PREFIX) and name.endswith(_SUFFIX)):
            continue
        try:
            os.remove(os.path.join(directory, name))
        except OSError:
            pass


def backup_due(config, root, now=None):
    # type: (dict, str, Optional[datetime]) -> dict
    """Что пора сделать: ежедневную и/или авто-копию."""
    now = now or datetime.now()
    result = {"daily": False, "auto": False}
    if not config.get("configured") or not root:
        return result
    if config.get("daily_enabled"):
        try:
            hour, minute = [int(part) for part in str(config.get("daily_time") or "00:00").split(":")]
            due_time = now.replace(hour=hour, minute=minute, second=0, microsecond=0)
        except (TypeError, ValueError):
            due_time = now.replace(hour=0, minute=0, second=0, microsecond=0)
        if now >= due_time and not _daily_exists(root, now.strftime("%Y-%m-%d")):
            result["daily"] = True
    if config.get("auto_enabled"):
        latest = _latest_mtime(root, "auto")
        interval = max(1, int(config.get("interval_minutes") or 30))
        if latest is None or (now - latest).total_seconds() >= interval * 60:
            result["auto"] = True
    return result


def backup_status(conn=None, source_path=None):
    # type: (object, Optional[str]) -> dict
    """Сводка для окна «Админ → Резервное копирование»."""
    config = read_config(source_path=source_path, conn=conn)
    root = backup_root(source_path=source_path, conn=conn)
    status = {
        "config": config,
        "root": root,
        "last_auto": _latest_mtime(root, "auto"),
        "last_daily": _latest_mtime(root, "daily"),
        "last_manual": _latest_mtime(root, "manual"),
        "auto_count": 0,
        "daily_count": 0,
        "manual_count": 0,
        "total_size": 0,
        "db_size": 0,
    }
    for kind, key in (("auto", "auto_count"), ("daily", "daily_count"), ("manual", "manual_count")):
        directory = os.path.join(root, kind)
        if os.path.isdir(directory):
            for name in os.listdir(directory):
                if not (name.startswith(_PREFIX) and name.endswith(_SUFFIX)):
                    continue
                status[key] += 1
                try:
                    status[key + "_bytes"] = status.get(key + "_bytes", 0) + os.path.getsize(
                        os.path.join(directory, name)
                    )
                except OSError:
                    pass
    for name in os.listdir(root) if os.path.isdir(root) else []:
        path = os.path.join(root, name)
        if os.path.isdir(path):
            for filename in os.listdir(path):
                try:
                    status["total_size"] += os.path.getsize(os.path.join(path, filename))
                except OSError:
                    pass
    db_path = source_path or core_db.db_path()
    if db_path and os.path.isfile(db_path):
        status["db_size"] = os.path.getsize(db_path)
    return status


class BackupScheduler(object):
    """Фоновые копии: ежедневно в заданное время и каждые N минут.

    Поток не трогает интерфейс; SQLite-копия небольшой базы занимает
    миллисекунды. Настройки читаются из ``app_state`` на каждом шаге,
    поэтому изменения в «Админ → Резервное копирование» применяются сразу.
    """

    def __init__(self, source_path=None, poll_seconds=20):
        # type: (Optional[str], int) -> None
        self.source_path = source_path
        self.poll_seconds = max(5, int(poll_seconds))
        self._stop = threading.Event()
        self._thread = None  # type: Optional[threading.Thread]
        self.last_path = None  # type: Optional[str]
        self.last_error = None  # type: Optional[str]
        self.last_action = ""
        self._retry_after = 0.0

    def start(self):
        if self._thread is not None and self._thread.is_alive():
            return
        self._stop.clear()
        self._thread = threading.Thread(
            target=self._run, name="uchet-backup-scheduler", daemon=True
        )
        self._thread.start()

    def stop(self, timeout=5.0):
        self._stop.set()
        thread = self._thread
        if thread is not None:
            thread.join(timeout)
        self._thread = None

    def wake(self):
        """Разбудить планировщик после смены настроек."""
        self._retry_after = 0.0
        self._stop.wait(0.1)

    def _run(self):
        logger = core_log.get_logger("backup")
        while not self._stop.is_set():
            try:
                config = read_config(source_path=self.source_path)
                root = backup_root(
                    source_path=self.source_path,
                    root=config.get("root") if config.get("configured") else None,
                )
                due = backup_due(config, root)
                now = time.time()
                if now >= self._retry_after:
                    if due["daily"]:
                        path = daily_backup(
                            source_path=self.source_path, root=root
                        )
                        if path:
                            self.last_path = path
                            self.last_action = "daily"
                            self.last_error = None
                            logger.info("Ежедневная копия: %s", path)
                    if due["auto"]:
                        path = backup_database(
                            kind="auto",
                            source_path=self.source_path,
                            root=root,
                        )
                        self.last_path = path
                        self.last_action = "auto"
                        self.last_error = None
                        logger.info("Автокопия: %s", path)
            except (BackupError, OSError, paths.PathError) as exc:
                self.last_error = str(exc)
                self._retry_after = time.time() + 60.0
                logger.error("Фоновая резервная копия не удалась: %s", exc)
            self._stop.wait(self.poll_seconds)
