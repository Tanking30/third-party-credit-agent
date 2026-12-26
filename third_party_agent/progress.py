"""Small stdout progress helper."""

from __future__ import annotations

from datetime import datetime


def progress(message: str, step: int | None = None, total: int | None = None) -> None:
    """Print an immediately flushed progress message."""
    prefix = datetime.now().strftime("%H:%M:%S")
    if step is not None and total is not None:
        print(f"[{prefix}] [{step}/{total}] {message}", flush=True)
    else:
        print(f"[{prefix}] {message}", flush=True)
