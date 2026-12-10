"""Dynamic path SSOT — zero hardcoded drive paths (ADR-007 / CODE-01)."""
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[2]
DOCS_DIR = PROJECT_ROOT / "docs"
ASSETS_DIR = DOCS_DIR / "assets"
LOGS_DIR = PROJECT_ROOT / "logs"
