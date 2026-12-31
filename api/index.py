"""Vercel Python serverless entry point for the FastAPI engine.

The engine project on Vercel uses the repository root as its root
directory; this file exposes the existing FastAPI app unchanged.
"""
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..",
                                "apps", "engine"))

from app.main import app  # noqa: E402,F401  (ASGI app Vercel serves)
