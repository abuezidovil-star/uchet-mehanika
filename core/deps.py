# -*- coding: utf-8 -*-
"""Проверка и офлайн-установка зависимостей при первом запуске.

Сеть не используется вообще: всё ставится из ``vendor/wheels/`` по
``requirements.txt`` (хеши sha256 там же — их проверяем до установки, V-13).
Дополнительно проверяются два требования Windows 7, которых в исходных
проектах не было (V-12): обновление KB2533623 и распространяемый пакет
Visual C++ (`D_gsm_report/Start.bat:11-16` рассчитывал на него, но наличие не
проверял).

Порядок поиска интерпретатора и состав проверок описаны в
``docs/offline_deps.md``. Лог установки — ``%LOCALAPPDATA%\\UchetATGSM\\install.log``
(если каталог ещё не создан — рядом со скриптом или ``runtime/install.log``).

Python 3.8, только стандартная библиотека.
"""

import datetime
import hashlib
import os
import platform
import re
import shutil
import subprocess
import sys
import zipfile
from typing import Dict, List, Optional, Tuple

from . import log as core_log
from . import paths as core_paths

__all__ = [
    "DepsReport",
    "REQUIRED_IMPORTS",
    "check_imports",
    "ensure_ready",
    "find_python",
    "PTH_LINES",
    "RUNTIME_DIST_NAMES",
    "install_log_path",
    "install_offline",
    "install_kb",
    "install_vc_redist",
    "install_wheel_file",
    "is_windows7",
    "kb_installed",
    "parse_requirements",
    "pth_site_disabled",
    "python_version_ok",
    "rewrite_python_pth",
    "vcruntime_present",
    "verify_wheels",
    "write_install_log",
]


#: Импорт → название дистрибутива в ``requirements.txt``.
#: Имена расходятся (``docx`` ставится из ``python-docx``), поэтому таблица явная.
REQUIRED_IMPORTS = (
    ("PyQt5", "PyQt5"),
    ("openpyxl", "openpyxl"),
    ("xlrd", "xlrd"),
    ("pyxlsb", "pyxlsb"),
    ("docx", "python-docx"),
)

#: Обновление, без которого PyQt5 не запускается на Windows 7 SP1.
KB_NUMBER = "KB2533623"

#: Библиотека из состава Visual C++ 2015-2022, нужная Python 3.8 и Qt.
VCRUNTIME_DLL = "vcruntime140_1.dll"

#: Рядом с python.exe и с Qt5Core.dll. Колёса PyQt5 уже кладут их в Qt\\bin;
#: дублируем в runtime, чтобы загрузчик нашёл DLL и без прав администратора.
VC_DLL_NAMES = (
    "vcruntime140.dll",
    "vcruntime140_1.dll",
    "msvcp140.dll",
    "msvcp140_1.dll",
    "msvcp140_2.dll",
    "concrt140.dll",
)

#: Пакеты, без которых окно программы не откроется. PyInstaller в этот список
#: не входит: в портативном комплекте его wheel нет, и для запуска он не нужен.
RUNTIME_DIST_NAMES = (
    "PyQt5",
    "PyQt5-sip",
    "openpyxl",
    "et-xmlfile",
    "xlrd",
    "pyxlsb",
    "python-docx",
    "lxml",
    "typing-extensions",
)

#: ``runtime/python38._pth``. Строка ``import site`` обязана быть без «#»,
#: иначе встраиваемый Python не видит site-packages и PyQt5.
PTH_LINES = (
    "..",
    ".",
    "Lib",
    "DLLs",
    "Lib\\site-packages",
    "import site",
)

_REQ_LINE = re.compile(r"^\s*([A-Za-z0-9][A-Za-z0-9._-]*)\s*==\s*([^\s\\;#]+)")
_REQ_HASH = re.compile(r"--hash=sha256:([0-9a-fA-F]{64})")

_CREATE_NO_WINDOW = 0x08000000


def _logger():
    return core_log.get_logger("deps")


def _install_log_path():
    # type: () -> str
    """Журнал, который остаётся после закрытия окна.

    Сначала ``UCHET_INSTALL_LOG``, затем ``%LOCALAPPDATA%\\UchetATGSM\\install.log``.
    Если каталог установки создать нельзя — ``runtime/install.log``.
    """
    env = os.environ.get("UCHET_INSTALL_LOG")
    if env:
        parent = os.path.dirname(env)
        if parent:
            try:
                os.makedirs(parent, exist_ok=True)
            except OSError:
                pass
        return env
    local = os.environ.get("LOCALAPPDATA")
    if local:
        folder = os.path.join(local, "UchetATGSM")
        try:
            os.makedirs(folder, exist_ok=True)
        except OSError:
            folder = ""
        if folder and os.path.isdir(folder):
            return os.path.join(folder, "install.log")
    try:
        core_paths.ensure_dirs()
    except OSError:
        return os.path.join(os.getcwd(), "install.log")
    return os.path.join(core_paths.runtime_dir(), "install.log")


def _write_install_log(text):
    # type: (str) -> None
    stamp = datetime.datetime.now().isoformat(timespec="seconds")
    line = "[%s] %s" % (stamp, text.rstrip("\n"))
    try:
        with open(_install_log_path(), "a", encoding="utf-8") as handle:
            handle.write(line + "\n")
    except OSError as exc:
        _logger().error("Не удалось записать install.log: %s", exc)


def write_install_log(text):
    # type: (str) -> None
    """Публичная запись в тот же журнал, что и установка зависимостей."""
    _write_install_log(text)


def install_log_path():
    # type: () -> str
    return _install_log_path()


def _run(command, timeout=900):
    # type: (List[str], int) -> Tuple[int, str]
    """Запускает команду без консольного окна и возвращает код и вывод."""
    kwargs = {}
    if os.name == "nt":
        kwargs["creationflags"] = _CREATE_NO_WINDOW
    try:
        process = subprocess.Popen(
            command,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            **kwargs
        )
    except OSError as exc:
        return 1, "Не удалось запустить %s: %s" % (command[0], exc)
    try:
        output = process.communicate(timeout=timeout)[0]
    except subprocess.TimeoutExpired:
        process.kill()
        return 1, "Команда %s не ответила за %d с." % (command[0], timeout)
    text = (output or b"").decode("utf-8", "replace")
    return int(process.returncode or 0), text


# --- интерпретатор ----------------------------------------------------------


def _runtime_python():
    # type: () -> Optional[str]
    """``runtime/python.exe`` рядом с программой — приоритетный интерпретатор."""
    for name in ("pythonw.exe", "python.exe", "python"):
        candidate = os.path.join(core_paths.runtime_dir(), name)
        if os.path.isfile(candidate):
            return candidate
    return None


def python_version(executable):
    # type: (str) -> Optional[str]
    """Версия интерпретатора вида ``3.8.10`` или None, если не отвечает."""
    if executable == sys.executable:
        return "%d.%d.%d" % sys.version_info[:3]
    code, out = _run([executable, "-c", "import sys;print('%d.%d.%d'%sys.version_info[:3])"], timeout=30)
    if code != 0:
        return None
    text = out.strip().splitlines()
    return text[-1].strip() if text else None


def python_version_ok(version, wanted=(3, 8)):
    # type: (Optional[str], Tuple[int, int]) -> bool
    """True для 3.8.x — версии, на которой собран офлайн-комплект."""
    if not version:
        return False
    parts = version.split(".")
    try:
        return (int(parts[0]), int(parts[1])) == wanted
    except (IndexError, ValueError):
        return False


def find_python():
    # type: () -> List[Dict[str, object]]
    """Кандидаты в порядке приоритета: ``runtime/``, текущий, PATH, ``py -3.8``.

    Системный 3.9+ намеренно уступает встроенному ``runtime/``: комплект
    wheel-файлов собран под cp38 и на 3.9 не встанет.
    """
    candidates = []  # type: List[Dict[str, object]]
    seen = set()

    def add(executable, source):
        if not executable or executable in seen:
            return
        seen.add(executable)
        version = python_version(executable)
        candidates.append(
            {
                "executable": executable,
                "source": source,
                "version": version,
                "suitable": python_version_ok(version),
            }
        )

    add(_runtime_python(), "runtime/")
    add(sys.executable, "текущий процесс")
    for name in ("python", "python3", "python3.8"):
        found = _which(name)
        if found:
            add(found, "PATH")
    launcher = _which("py")
    if launcher:
        code, out = _run([launcher, "-3.8", "-c", "import sys;print(sys.executable)"], timeout=30)
        if code == 0:
            lines = [line.strip() for line in out.strip().splitlines() if line.strip()]
            if lines:
                add(lines[-1], "py -3.8")
    candidates.sort(key=lambda item: (not item["suitable"],))
    return candidates


def _which(name):
    # type: (str) -> Optional[str]
    try:
        from shutil import which
    except ImportError:  # pragma: no cover - Python 3.8 всегда имеет which
        return None
    return which(name)


# --- зависимости ------------------------------------------------------------


def parse_requirements(path=None):
    # type: (Optional[str]) -> List[Dict[str, object]]
    """Разбирает ``requirements.txt``: имя, версия и список sha256."""
    target = path or os.path.join(core_paths.project_root(), "requirements.txt")
    if not os.path.isfile(target):
        return []
    items = []  # type: List[Dict[str, object]]
    current = None  # type: Optional[Dict[str, object]]
    with open(target, encoding="utf-8") as handle:
        for raw in handle:
            line = raw.strip()
            if not line or line.startswith("#"):
                continue
            match = _REQ_LINE.match(raw)
            if match:
                current = {
                    "name": match.group(1),
                    "version": match.group(2),
                    "hashes": [],
                }
                items.append(current)
            if current is not None:
                for digest in _REQ_HASH.findall(raw):
                    current["hashes"].append(digest.lower())  # type: ignore[union-attr]
    return items


def check_imports():
    # type: () -> List[Dict[str, object]]
    """Пробует импортировать нужные пакеты и вернуть их версии."""
    result = []  # type: List[Dict[str, object]]
    for module_name, dist_name in REQUIRED_IMPORTS:
        entry = {"module": module_name, "package": dist_name, "ok": False, "version": None}
        try:
            module = __import__(module_name)
        except Exception as exc:  # ImportError и ошибки бинарной загрузки Qt
            entry["error"] = str(exc)
        else:
            entry["ok"] = True
            entry["version"] = _module_version(module, module_name)
        result.append(entry)
    return result


def _module_version(module, module_name):
    # type: (object, str) -> Optional[str]
    if module_name == "PyQt5":
        try:
            from PyQt5.QtCore import QT_VERSION_STR  # type: ignore

            return str(QT_VERSION_STR)
        except Exception:
            return None
    for attribute in ("__version__", "version", "VERSION"):
        value = getattr(module, attribute, None)
        if isinstance(value, str):
            return value
    return None


def missing_packages(requirements=None):
    # type: (Optional[List[Dict[str, object]]]) -> List[str]
    """Пакеты, которых нет или версия которых расходится с requirements.txt."""
    wanted = dict(
        (str(item["name"]).lower(), str(item["version"]))
        for item in (requirements if requirements is not None else parse_requirements())
    )
    missing = []
    for entry in check_imports():
        package = str(entry["package"])
        if not entry["ok"]:
            missing.append(package)
            continue
        expected = wanted.get(package.lower())
        version = entry["version"]
        if expected and version and not str(version).startswith(expected):
            missing.append(package)
    return missing


def sha256_file(path, chunk=1024 * 1024):
    # type: (str, int) -> str
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        while True:
            block = handle.read(chunk)
            if not block:
                break
            digest.update(block)
    return digest.hexdigest()


def verify_wheels(wheels_dir=None, requirements=None):
    # type: (Optional[str], Optional[List[Dict[str, object]]]) -> Dict[str, object]
    """Проверяет целостность wheel-файлов по хешам из ``requirements.txt``.

    Возвращает отчёт: сколько файлов совпало, какие не найдены и какие
    испорчены. Испорченный файл ставить нельзя — это V-13 из аудита.
    """
    folder = wheels_dir or core_paths.wheels_dir()
    items = requirements if requirements is not None else parse_requirements()
    known = {}  # type: Dict[str, List[str]]
    for item in items:
        for digest in item["hashes"]:  # type: ignore[union-attr]
            known.setdefault(str(digest), []).append(str(item["name"]))
    report = {
        "folder": folder,
        "checked": 0,
        "matched": [],
        "unknown": [],
        "missing_packages": [],
        "corrupted": [],
    }  # type: Dict[str, object]
    if not os.path.isdir(folder):
        report["missing_packages"] = sorted(set(str(item["name"]) for item in items))
        return report
    seen_packages = set()
    for name in sorted(os.listdir(folder)):
        if not name.lower().endswith(".whl"):
            continue
        full = os.path.join(folder, name)
        report["checked"] = int(report["checked"]) + 1
        try:
            digest = sha256_file(full)
        except OSError as exc:
            report["corrupted"].append((name, "не читается: %s" % exc))  # type: ignore[union-attr]
            continue
        if digest in known:
            report["matched"].append(name)  # type: ignore[union-attr]
            seen_packages.update(known[digest])
        elif known:
            report["unknown"].append(name)  # type: ignore[union-attr]
    if known:
        report["missing_packages"] = sorted(
            set(str(item["name"]) for item in items) - seen_packages
        )
    return report


def _norm_dist_name(name):
    # type: (str) -> str
    return re.sub(r"[-_.]+", "-", name).lower()


def _dist_info(dist_name, site_packages):
    # type: (str, str) -> Optional[Tuple[str, str]]
    """Каталог ``*.dist-info`` и версия из его имени, либо None."""
    if not site_packages or not os.path.isdir(site_packages):
        return None
    wanted = _norm_dist_name(dist_name)
    for entry in os.listdir(site_packages):
        if not entry.lower().endswith(".dist-info"):
            continue
        base = entry[: -len(".dist-info")]
        if "-" not in base:
            continue
        pkg, version = base.rsplit("-", 1)
        if _norm_dist_name(pkg) == wanted:
            return os.path.join(site_packages, entry), version
    return None


def _safe_wheel_parts(member):
    # type: (str) -> Optional[List[str]]
    """Относительный путь внутри site-packages или None, если файл пропускаем.

    ``*.data/purelib`` и ``platlib`` разворачиваются в корень site-packages.
    ``scripts``, абсолютные пути и ``..`` не ставятся.
    """
    name = member.replace("\\", "/")
    if name.startswith("/") or re.match(r"^[A-Za-z]:", name):
        return None
    raw = []  # type: List[str]
    for part in name.split("/"):
        if part in ("", "."):
            continue
        if part == "..":
            return None
        raw.append(part)
    if not raw:
        return None
    for index, part in enumerate(raw):
        if part.endswith(".data") and index + 1 < len(raw):
            kind = raw[index + 1]
            rest = raw[index + 2 :]
            if kind in ("purelib", "platlib") and rest:
                return rest
            return None
    return raw


def install_wheel_file(wheel_path, target):
    # type: (str, str) -> None
    """Распаковывает один wheel в ``target`` без pip.

    Встраиваемый Python 3.8 не содержит pip, а ``python -m pip`` на нём
    сразу завершается ошибкой. Wheel — это zip; для запуска программы
    достаточно разложить файлы в site-packages.
    """
    if not os.path.isdir(target):
        os.makedirs(target)
    with zipfile.ZipFile(wheel_path) as archive:
        for info in archive.infolist():
            parts = _safe_wheel_parts(info.filename)
            if not parts:
                continue
            dest = os.path.join(target, *parts)
            if info.is_dir() or info.filename.endswith("/"):
                if not os.path.isdir(dest):
                    os.makedirs(dest)
                continue
            parent = os.path.dirname(dest)
            if parent and not os.path.isdir(parent):
                os.makedirs(parent)
            with archive.open(info, "r") as source, open(dest, "wb") as handle:
                shutil.copyfileobj(source, handle)


def bundled_site_packages():
    # type: () -> str
    """Куда ставить пакеты для того интерпретатора, который сейчас запущен."""
    runtime = os.path.realpath(core_paths.runtime_dir())
    exe_dir = os.path.realpath(os.path.dirname(sys.executable))
    if exe_dir == runtime:
        path = os.path.join(runtime, "Lib", "site-packages")
    else:
        path = _writable_site_packages() or os.path.join(runtime, "Lib", "site-packages")
    if not os.path.isdir(path):
        os.makedirs(path)
    return path


def _writable_site_packages():
    # type: () -> Optional[str]
    try:
        import site
    except ImportError:
        return None
    candidates = []  # type: List[str]
    getter = getattr(site, "getsitepackages", None)
    if getter is not None:
        try:
            candidates.extend(getter())
        except Exception:
            pass
    user_getter = getattr(site, "getusersitepackages", None)
    if user_getter is not None:
        try:
            candidates.append(user_getter())
        except Exception:
            pass
    for candidate in candidates:
        if not candidate:
            continue
        try:
            if not os.path.isdir(candidate):
                os.makedirs(candidate)
            probe = os.path.join(candidate, ".uchet-write-probe")
            with open(probe, "w", encoding="ascii") as handle:
                handle.write("ok")
            os.remove(probe)
        except OSError:
            continue
        return candidate
    return None


def _wheels_for_runtime(folder, requirements):
    # type: (str, List[Dict[str, object]]) -> Tuple[Dict[str, str], List[str]]
    """Имя пакета → путь к wheel, чей sha256 есть в requirements.txt."""
    by_hash = {}  # type: Dict[str, str]
    for item in requirements:
        by_hash.setdefault(_norm_dist_name(str(item["name"])), str(item["name"]))
        for digest in item["hashes"]:  # type: ignore[union-attr]
            by_hash[str(digest)] = str(item["name"])
    found = {}  # type: Dict[str, str]
    if not os.path.isdir(folder):
        return found, ["Каталог с wheel-файлами не найден: %s" % folder]
    errors = []  # type: List[str]
    for name in sorted(os.listdir(folder)):
        if not name.lower().endswith(".whl"):
            continue
        full = os.path.join(folder, name)
        try:
            digest = sha256_file(full)
        except OSError as exc:
            errors.append("%s не читается: %s" % (name, exc))
            continue
        dist_name = by_hash.get(digest)
        if not dist_name:
            continue
        found[_norm_dist_name(dist_name)] = full
    return found, errors


def _remember_site_packages(path):
    # type: (str) -> None
    if path and path not in sys.path:
        sys.path.insert(0, path)


def deploy_vc_dlls(site_packages=None):
    # type: (Optional[str]) -> List[str]
    """Копирует DLL Visual C++ рядом с python.exe и с Qt5Core.dll.

    На Windows 7 без KB2533623 загрузчик ищет зависимости DLL только в
    каталоге самой DLL. Колесо PyQt5 уже содержит msvcp140 рядом с Qt5Core;
    копирование в ``runtime\\`` закрывает и сам python.exe.
    """
    copied = []  # type: List[str]
    runtime = core_paths.runtime_dir()
    folders = []  # type: List[str]
    if site_packages and os.path.isdir(site_packages):
        for root, _dirs, files in os.walk(site_packages):
            lowered = [item.lower() for item in files]
            if "qt5core.dll" in lowered:
                folders.append(root)
    sources = {}  # type: Dict[str, str]
    search_dirs = [runtime, os.path.join(core_paths.vendor_dir(), "vc_redist")]
    search_dirs.extend(folders)
    for folder in search_dirs:
        if not os.path.isdir(folder):
            continue
        try:
            names = os.listdir(folder)
        except OSError:
            continue
        by_lower = dict((item.lower(), item) for item in names)
        for dll in VC_DLL_NAMES:
            if dll in sources:
                continue
            real = by_lower.get(dll.lower())
            if real:
                sources[dll] = os.path.join(folder, real)
    targets = [runtime]
    targets.extend(folders)
    for dll, source in sources.items():
        for folder in targets:
            dest = os.path.join(folder, dll)
            if os.path.isfile(dest):
                continue
            try:
                if not os.path.isdir(folder):
                    os.makedirs(folder)
                shutil.copy2(source, dest)
            except OSError as exc:
                _write_install_log("Не скопирован %s → %s: %s" % (dll, dest, exc))
                continue
            copied.append(dest)
            _write_install_log("VC DLL %s" % dest)
    return copied


def _dll_on_disk(dll):
    # type: (str) -> bool
    runtime = core_paths.runtime_dir()
    for folder in (core_paths.project_root(), runtime):
        if os.path.isfile(os.path.join(folder, dll)):
            return True
    site_packages = os.path.join(runtime, "Lib", "site-packages")
    if os.path.isdir(site_packages):
        for root, _dirs, files in os.walk(site_packages):
            if dll.lower() in [item.lower() for item in files]:
                return True
    if os.name != "nt":
        return False
    root = os.environ.get("SystemRoot", r"C:\Windows")
    for folder in ("System32", "SysWOW64"):
        if os.path.isfile(os.path.join(root, folder, dll)):
            return True
    return False


def pth_site_disabled():
    # type: () -> Optional[str]
    """Текст ошибки, если ``import site`` в python38._pth закомментирован."""
    path = os.path.join(core_paths.runtime_dir(), "python38._pth")
    if not os.path.isfile(path):
        return None
    try:
        with open(path, "r", encoding="utf-8", errors="replace") as handle:
            lines = [line.strip() for line in handle.read().splitlines()]
    except OSError as exc:
        return "Не прочитан python38._pth: %s" % exc
    if "import site" in lines:
        return None
    return (
        "В runtime\\python38._pth строка import site выключена. "
        "Без неё PyQt5 и пакеты из site-packages не загружаются."
    )


def rewrite_python_pth():
    # type: () -> bool
    """Пишет рабочий python38._pth (CRLF, ``import site`` без решётки)."""
    runtime = core_paths.runtime_dir()
    if not os.path.isdir(runtime):
        return False
    path = os.path.join(runtime, "python38._pth")
    text = "\r\n".join(PTH_LINES) + "\r\n"
    try:
        with open(path, "w", encoding="ascii", newline="") as handle:
            handle.write(text)
    except OSError as exc:
        _write_install_log("Не удалось записать python38._pth: %s" % exc)
        return False
    _write_install_log("python38._pth обновлён: import site включён")
    return True


def install_offline(executable=None, wheels_dir=None, requirements_path=None, target=None):
    # type: (Optional[str], Optional[str], Optional[str], Optional[str]) -> Tuple[bool, str]
    """Ставит зависимости из ``vendor/wheels`` без сети и без pip.

    ``executable`` сохранён в сигнатуре для старых вызовов: распаковка идёт
    в site-packages текущего процесса (его и запускает Start.bat).
    PyInstaller и прочие пакеты только для сборки exe пропускаются, если
    их wheel нет в комплекте.
    """
    del executable  # распаковка не вызывает второй интерпретатор
    folder = wheels_dir or core_paths.wheels_dir()
    requirements_file = requirements_path or os.path.join(
        core_paths.project_root(), "requirements.txt"
    )
    if not os.path.isdir(folder):
        message = "Каталог с wheel-файлами не найден: %s" % folder
        _write_install_log(message)
        return False, message
    if not os.path.isfile(requirements_file):
        message = "Файл requirements.txt не найден: %s" % requirements_file
        _write_install_log(message)
        return False, message
    requirements = parse_requirements(requirements_file)
    found, errors = _wheels_for_runtime(folder, requirements)
    if errors:
        message = "\n".join(errors)
        _write_install_log(message)
        return False, message
    if target is None:
        if os.name != "nt" and os.path.realpath(os.path.dirname(sys.executable)) != os.path.realpath(
            core_paths.runtime_dir()
        ):
            message = (
                "Офлайн-установка из win_amd64 wheel выполняется на Windows "
                "через runtime\\python.exe."
            )
            _write_install_log(message)
            return False, message
        target = bundled_site_packages()
    elif not os.path.isdir(target):
        os.makedirs(target)
    missing = []  # type: List[str]
    for dist_name in RUNTIME_DIST_NAMES:
        if _norm_dist_name(dist_name) not in found:
            missing.append(dist_name)
    if missing:
        message = "В %s нет нужных wheel: %s" % (folder, ", ".join(missing))
        _write_install_log(message)
        return False, message
    installed = []  # type: List[str]
    wanted_version = dict(
        (_norm_dist_name(str(item["name"])), str(item["version"])) for item in requirements
    )
    for dist_name in RUNTIME_DIST_NAMES:
        key = _norm_dist_name(dist_name)
        info = _dist_info(dist_name, target)
        expected = wanted_version.get(key)
        if info is not None and expected and info[1] == expected:
            continue
        wheel_path = found[key]
        _write_install_log("Распаковка %s" % wheel_path)
        try:
            install_wheel_file(wheel_path, target)
        except (OSError, zipfile.BadZipFile) as exc:
            message = "Не удалось распаковать %s: %s" % (wheel_path, exc)
            _write_install_log(message)
            return False, message
        installed.append(os.path.basename(wheel_path))
    _remember_site_packages(target)
    deploy_vc_dlls(target)
    if installed:
        message = "Установлены пакеты: %s" % ", ".join(installed)
    else:
        message = "Нужные пакеты уже распакованы в %s" % target
    _write_install_log(message)
    return True, message


# --- требования Windows -----------------------------------------------------


def windows_release():
    # type: () -> Tuple[int, int]
    """Версия Windows как ``(6, 1)`` для «семёрки»; ``(0, 0)`` вне Windows."""
    if os.name != "nt":
        return (0, 0)
    try:
        parts = platform.version().split(".")
        return (int(parts[0]), int(parts[1]))
    except (IndexError, ValueError):
        return (0, 0)


def is_windows7():
    # type: () -> bool
    return windows_release() == (6, 1)


def kb_installed(kb=KB_NUMBER):
    # type: (str) -> Optional[bool]
    """Установлено ли обновление. None — проверить не удалось.

    Различать «нет обновления» и «не смогли проверить» важно: во втором случае
    запускать установщик наугад не надо, достаточно предупредить.
    """
    if os.name != "nt":
        return None
    code, out = _run(["wmic", "qfe", "get", "hotfixid"], timeout=120)
    if code == 0 and out.strip():
        return kb.upper() in out.upper()
    code, out = _run(
        ["powershell", "-NoProfile", "-Command", "Get-HotFix | Select-Object -ExpandProperty HotFixID"],
        timeout=180,
    )
    if code == 0 and out.strip():
        return kb.upper() in out.upper()
    return None


def kb_package(kb=KB_NUMBER, bits=None):
    # type: (str, Optional[int]) -> Optional[str]
    """Путь к ``.msu`` в комплекте или None, если файла нет."""
    arch = bits or (64 if sys.maxsize > 2 ** 32 else 32)
    name = "Windows6.1-%s-%s.msu" % (kb, "x64" if arch == 64 else "x86")
    candidate = os.path.join(core_paths.vendor_dir(), "kb", name)
    return candidate if os.path.isfile(candidate) else None


def install_kb(kb=KB_NUMBER):
    # type: (str) -> Tuple[bool, str]
    """Устанавливает обновление через ``wusa.exe /quiet /norestart``."""
    package = kb_package(kb)
    if package is None:
        return False, (
            "Файл обновления %s не найден в vendor/kb. Установите обновление вручную: "
            "без него PyQt5 на Windows 7 не запустится." % kb
        )
    code, output = _run(["wusa.exe", package, "/quiet", "/norestart"], timeout=1800)
    _write_install_log("wusa %s → код %d\n%s" % (package, code, output))
    # 3010 — успешно, требуется перезагрузка; 2359302 — уже установлено.
    if code in (0, 3010, 2359302):
        return True, output.strip()
    return False, output.strip() or "wusa.exe завершился с кодом %d" % code


def vcruntime_present(dll=VCRUNTIME_DLL):
    # type: (str) -> bool
    """Есть ли библиотека Visual C++ рядом с программой, в Qt или в системе."""
    return _dll_on_disk(dll)


def vc_redist_package(bits=None):
    # type: (Optional[int]) -> Optional[str]
    arch = bits or (64 if sys.maxsize > 2 ** 32 else 32)
    name = "vc_redist.%s.exe" % ("x64" if arch == 64 else "x86")
    candidate = os.path.join(core_paths.vendor_dir(), "vc_redist", name)
    return candidate if os.path.isfile(candidate) else None


def install_vc_redist():
    # type: () -> Tuple[bool, str]
    """Ставит Visual C++ Redistributable в тихом режиме."""
    package = vc_redist_package()
    if package is None:
        return False, "Установщик Visual C++ не найден в vendor/vc_redist."
    code, output = _run([package, "/install", "/quiet", "/norestart"], timeout=1800)
    _write_install_log("vc_redist %s → код %d\n%s" % (package, code, output))
    # 1638 — установлена более новая версия, 3010 — нужна перезагрузка.
    if code in (0, 1638, 3010):
        return True, output.strip()
    return False, output.strip() or "Установщик завершился с кодом %d" % code


# --- общий отчёт ------------------------------------------------------------


class DepsReport(object):
    """Результат проверки: что готово, что поставлено, о чём предупредить."""

    def __init__(self):
        # type: () -> None
        self.python = None  # type: Optional[Dict[str, object]]
        self.missing = []  # type: List[str]
        self.installed = False
        self.wheels = {}  # type: Dict[str, object]
        self.warnings = []  # type: List[str]
        self.errors = []  # type: List[str]

    @property
    def ready(self):
        # type: () -> bool
        return not self.missing and not self.errors

    def as_text(self):
        # type: () -> str
        lines = []
        if self.python:
            lines.append(
                "Python %s (%s)" % (self.python.get("version"), self.python.get("source"))
            )
        lines.append("Не хватает пакетов: %s" % (", ".join(self.missing) if self.missing else "нет"))
        if self.installed:
            lines.append("Зависимости установлены из vendor/wheels.")
        for warning in self.warnings:
            lines.append("Предупреждение: %s" % warning)
        for error in self.errors:
            lines.append("Ошибка: %s" % error)
        return "\n".join(lines)


def ensure_ready(install=True, check_windows=True):
    # type: (bool, bool) -> DepsReport
    """Полная проверка перед запуском приложения.

    Порядок: интерпретатор → пакеты → целостность wheel-файлов → установка →
    требования Windows 7. Ничего не скачивает; если чего-то нет в комплекте,
    пишет предупреждение, а не падает.
    """
    report = DepsReport()
    candidates = find_python()
    if candidates:
        report.python = candidates[0]
        if not candidates[0]["suitable"]:
            report.warnings.append(
                "Найден Python %s, а комплект собран под 3.8. Положите встроенный "
                "интерпретатор в runtime/ или установите Python 3.8.10."
                % candidates[0].get("version")
            )
    else:
        report.errors.append("Не найден ни один интерпретатор Python.")

    requirements = parse_requirements()
    report.missing = missing_packages(requirements)
    if report.missing:
        report.wheels = verify_wheels(requirements=requirements)
        corrupted = report.wheels.get("corrupted") or []
        if corrupted:
            report.errors.append(
                "Испорчены wheel-файлы: %s"
                % ", ".join("%s (%s)" % (name, reason) for name, reason in corrupted)
            )
        elif install:
            executable = str(report.python["executable"]) if report.python else None
            ok, output = install_offline(executable=executable)
            report.installed = ok
            if ok:
                report.missing = missing_packages(requirements)
            else:
                report.errors.append(output)
        if report.missing:
            details = []  # type: List[str]
            for entry in check_imports():
                if not entry["ok"]:
                    details.append(
                        "%s: %s" % (entry["package"], entry.get("error") or "не импортируется")
                    )
            if details:
                report.errors.append("Пакеты не загружаются:\n" + "\n".join(details))

    if check_windows and os.name == "nt":
        site_packages = os.path.join(core_paths.runtime_dir(), "Lib", "site-packages")
        deploy_vc_dlls(site_packages if os.path.isdir(site_packages) else None)
        needed = ("vcruntime140.dll", "vcruntime140_1.dll", "msvcp140.dll")
        if not all(_dll_on_disk(name) for name in needed):
            ok, output = install_vc_redist()
            if not ok:
                report.warnings.append(
                    "Visual C++: нет msvcp140/vcruntime рядом с программой (%s)" % output
                )
        if is_windows7():
            state = kb_installed()
            if state is False:
                ok, output = install_kb()
                if not ok:
                    report.warnings.append(output)
            elif state is None:
                report.warnings.append(
                    "Не удалось проверить наличие обновления %s — если программа не "
                    "запустится, установите его вручную." % KB_NUMBER
                )
    _write_install_log(report.as_text())
    return report
