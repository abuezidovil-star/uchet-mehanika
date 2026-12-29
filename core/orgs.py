# -*- coding: utf-8 -*-
"""Реквизиты организации — один источник для всех печатных форм.

Раньше название организации жило в ``data/settings.json`` проекта C одной
строкой ``org`` (`C_uchet_at/fleet/db.py:137-139`), а остальные реквизиты
вписывались в шаблоны руками. Набор полей здесь выведен из самих бланков:

* ``{{ORG}}`` и ``{{PERIOD}}`` — метки в ``templates/forma_6.xlsx``,
  ``templates/svodnaya_vedomost.xlsx``, ``templates/passport.docx``,
  ``templates/karta_akb.docx`` (подстановка — `fleet/reports.py:230,252`);
* блок «УТВЕРЖДАЮ» с должностью и подписью, «Наименование собственника»,
  «ОЭН/МО» и базирование — из бланка
  ``sources/D_gsm_report/бланки/…`` (официальный бланк).

Хранится всё в ``app_state`` с префиксом ``org.``; редактирует админ-панель.

Python 3.8, только стандартная библиотека.
"""

import sqlite3
from typing import Dict, List, Optional, Tuple

from . import actions as core_actions
from . import db as core_db

__all__ = [
    "FIELDS",
    "OrgError",
    "get_org",
    "organization_name",
    "placeholders",
    "set_org",
    "validate_org",
]

PREFIX = "org."

#: Поля реквизитов: ключ, подпись для админ-панели, длина строки ввода.
#: Порядок задаёт порядок полей в форме.
FIELDS = (
    ("name", "Полное наименование", "Организация"),
    ("short_name", "Краткое наименование", ""),
    ("branch", "Филиал, подразделение", ""),
    ("inn", "ИНН", ""),
    ("kpp", "КПП", ""),
    ("ogrn", "ОГРН", ""),
    ("address", "Юридический адрес", ""),
    ("phone", "Телефон", ""),
    ("email", "Электронная почта", ""),
    ("head_position", "Должность руководителя", "Руководитель"),
    ("head_name", "Руководитель (ФИО)", ""),
    ("approver_position", "«УТВЕРЖДАЮ»: должность", ""),
    ("approver_name", "«УТВЕРЖДАЮ»: ФИО", ""),
    ("accountant_name", "Главный бухгалтер (ФИО)", ""),
    ("mechanic_name", "Механик, ответственный за ТС", ""),
    ("base_location", "Фактическое базирование", ""),
)

#: Подпись, которая подставляется в ``{{ORG}}``, если реквизиты не заполнены.
#: Совпадает с поведением `fleet/db.py:139`, иначе форма 6 уедет с пустой шапкой.
FALLBACK_NAME = "Организация"

_DIGIT_LENGTHS = {
    "inn": (10, 12),
    "kpp": (9,),
    "ogrn": (13, 15),
}


class OrgError(ValueError):
    """Реквизит заполнен неверно."""


def _key(name):
    # type: (str) -> str
    return PREFIX + str(name)


def _labels():
    # type: () -> Dict[str, str]
    return dict((key, label) for key, label, _hint in FIELDS)


def get_org(conn):
    # type: (sqlite3.Connection) -> Dict[str, str]
    """Все реквизиты; отсутствующие — пустой строкой."""
    stored = core_db.state_items(conn, PREFIX)
    result = dict((key, "") for key, _label, _hint in FIELDS)
    for key, value in stored.items():
        result[key[len(PREFIX):]] = "" if value is None else str(value)
    return result


def organization_name(conn):
    # type: (sqlite3.Connection) -> str
    """Название для шапки документов: полное, иначе краткое, иначе заглушка."""
    org = get_org(conn)
    for key in ("name", "short_name"):
        value = org.get(key, "").strip()
        if value:
            return value
    return FALLBACK_NAME


def validate_org(values):
    # type: (Dict[str, str]) -> List[Tuple[str, str]]
    """Проверяет реквизиты, возвращает список ошибок ``(поле, сообщение)``.

    Пустое поле ошибкой не считается: программа должна работать и у тех, кто
    заполнил только название. Заполненный ИНН, КПП или ОГРН обязан состоять
    из цифр и иметь допустимую длину — иначе он бессмысленен в документе.
    """
    errors = []  # type: List[Tuple[str, str]]
    labels = _labels()
    known = set(labels)
    for key, raw in values.items():
        if key not in known:
            errors.append((key, "Неизвестный реквизит «%s»." % key))
            continue
        text = "" if raw is None else str(raw).strip()
        if not text:
            continue
        if key in _DIGIT_LENGTHS:
            digits = text.replace(" ", "")
            lengths = _DIGIT_LENGTHS[key]
            if not digits.isdigit():
                errors.append((key, "%s должен состоять только из цифр." % labels[key]))
            elif len(digits) not in lengths:
                errors.append(
                    (
                        key,
                        "%s должен содержать %s цифр, а не %d."
                        % (labels[key], " или ".join(str(n) for n in lengths), len(digits)),
                    )
                )
        elif len(text) > 300:
            errors.append((key, "%s слишком длинное (более 300 символов)." % labels[key]))
    return errors


def set_org(conn, values, strict=True):
    # type: (sqlite3.Connection, Dict[str, str], bool) -> List[Tuple[str, str]]
    """Сохраняет реквизиты.

    При ``strict`` неверное значение не записывается и поднимается
    :class:`OrgError`; иначе ошибки возвращаются списком, а корректные поля
    сохраняются — так админ-панель может показать замечания, не теряя ввод.
    """
    errors = validate_org(values)
    if errors and strict:
        raise OrgError("; ".join(message for _key_name, message in errors))
    bad = set(key for key, _message in errors)
    known = set(_labels())
    for key, raw in values.items():
        if key in bad or key not in known:
            continue
        text = "" if raw is None else str(raw).strip()
        if text:
            core_db.set_state(conn, _key(key), text)
        else:
            core_db.delete_state(conn, _key(key))
    core_actions.log_action(
        conn,
        "изменение реквизитов организации",
        detail=", ".join(sorted(key for key in values if key in known and key not in bad)),
    )
    return errors


def placeholders(conn, period=""):
    # type: (sqlite3.Connection, str) -> Dict[str, str]
    """Метки для подстановки в шаблоны: ``{{ORG}}``, ``{{PERIOD}}`` и остальные.

    Ключи совпадают с тем, что ищут `fleet/reports.py` и бланки проекта D,
    поэтому существующий код подстановки менять не нужно.
    """
    org = get_org(conn)
    result = {
        "{{ORG}}": organization_name(conn),
        "{{PERIOD}}": "" if period is None else str(period),
    }
    for key, _label, _hint in FIELDS:
        result["{{%s}}" % key.upper()] = org.get(key, "")
    return result


def hints():
    # type: () -> Dict[str, str]
    """Подсказки-примеры для полей админ-панели."""
    return dict((key, hint) for key, _label, hint in FIELDS)
