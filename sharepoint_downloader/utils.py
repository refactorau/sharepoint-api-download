import os
from pathlib import Path


def ensure_directory(path: Path) -> None:
    path.mkdir(parents=True, exist_ok=True)


def env_str(key: str, default: str | None = None) -> str | None:
    value = os.environ.get(key)
    return value if value else default


def normalize_site_url(url: str) -> str:
    return url.rstrip("/")

