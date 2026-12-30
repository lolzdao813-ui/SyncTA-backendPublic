"""Vercel Python Function entry point for the SyncTA Flask application."""
import sys
from pathlib import Path

# Make the repository root importable so the existing app.py and requirements
# remain the single source of truth.
ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from app import app  # noqa: E402,F401
