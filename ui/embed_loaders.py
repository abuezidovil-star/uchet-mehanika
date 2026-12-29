# -*- coding: utf-8 -*-
"""Загрузка вкладок A/B/C без конфликта пакета ``ui`` с корневым ``ui/``."""

import importlib.util
import os
import sys

from core.bootstrap import source_root

_GsmPage = None
_TiresPage = None
_FleetPage = None


def _stash_repo_ui():
    saved = {}
    for key in list(sys.modules):
        if key == "ui" or key.startswith("ui."):
            saved[key] = sys.modules.pop(key)
    return saved


def _restore_repo_ui(saved):
    for key, module in saved.items():
        sys.modules[key] = module


def _load_from(source_dir, module_name, class_name):
    path = os.path.join(source_dir, "%s.py" % module_name)
    spec = importlib.util.spec_from_file_location(
        "%s_%s" % (module_name, os.path.basename(source_dir)),
        path,
    )
    if spec is None or spec.loader is None:
        raise ImportError("Не найден модуль %s в %s" % (module_name, source_dir))
    saved_path = list(sys.path)
    saved_ui = _stash_repo_ui()
    try:
        sys.path[:] = [source_dir] + [p for p in saved_path if p not in (source_dir,)]
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        return getattr(module, class_name)
    finally:
        sys.path[:] = saved_path
        _restore_repo_ui(saved_ui)


def gsm_page_class():
    global _GsmPage
    if _GsmPage is None:
        _GsmPage = _load_from(
            source_root("A_zhurnaly_gsm"),
            "embed_gsm_page",
            "GsmJournalPage",
        )
    return _GsmPage


def tires_page_class():
    global _TiresPage
    if _TiresPage is None:
        _TiresPage = _load_from(
            source_root("B_shiny_akb"),
            "embed_tires_page",
            "TiresPage",
        )
    return _TiresPage


def fleet_page_class():
    global _FleetPage
    if _FleetPage is None:
        _FleetPage = _load_from(
            source_root("C_uchet_at"),
            "embed_fleet_page",
            "FleetPage",
        )
    return _FleetPage
