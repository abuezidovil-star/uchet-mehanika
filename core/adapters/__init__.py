# -*- coding: utf-8 -*-
"""Регистрация импортёров вокруг разборщиков проектов A/B/C/D (правило R1)."""

from core import autoload

from . import a_gsm, b_tire

_REGISTERED = False


def register_all():
    # type: () -> None
    global _REGISTERED
    if _REGISTERED:
        return
    a_gsm.register()
    b_tire.register()
    _REGISTERED = True


__all__ = ["register_all"]
