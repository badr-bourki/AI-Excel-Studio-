"""Vercel FastAPI entrypoint: exposes the engine app unchanged.

Vercel's Python/FastAPI runtime loads the top-level ``app`` from this
file and routes requests with their original paths (``/health``,
``/api/...``), so no rewrites are needed.
"""
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                "apps", "engine"))

from app.main import app  # noqa: E402,F401
