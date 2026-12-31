"""Vercel FastAPI entrypoint.

This file is named app.py (what Vercel loads), which would shadow the
engine's ``app`` package, so the engine package is loaded under the
alias ``engine_app`` via importlib instead of a plain import.
"""
import importlib
import importlib.util
import os
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG_DIR = os.path.join(_HERE, "apps", "engine", "app")

_spec = importlib.util.spec_from_file_location(
    "engine_app", os.path.join(_PKG_DIR, "__init__.py"),
    submodule_search_locations=[_PKG_DIR])
_pkg = importlib.util.module_from_spec(_spec)
sys.modules["engine_app"] = _pkg
_spec.loader.exec_module(_pkg)

_main = importlib.import_module("engine_app.main")
app = _main.app
