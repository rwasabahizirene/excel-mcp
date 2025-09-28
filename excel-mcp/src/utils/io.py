from __future__ import annotations

import os
import shutil
import time
from pathlib import Path
from typing import Iterable, List

from models.common import ALLOWLIST_ROOT, BACKUP_RETENTION
from models.errors import E_AUTHZ, E_IO


def _expanded_allowlist_root() -> Path:
    return Path(os.path.expanduser(ALLOWLIST_ROOT)).resolve()


def ensure_in_allowlist(path: str | os.PathLike) -> Path:
    try:
        root = _expanded_allowlist_root()
        p = Path(os.path.expanduser(str(path))).resolve()
        # Must be within root
        try:
            p.relative_to(root)
        except ValueError:
            raise E_AUTHZ(f"Path not allowed: {p}")
        return p
    except E_AUTHZ:
        raise
    except Exception as e:
        raise E_IO(f"Failed to resolve path: {path}: {e}")


def list_xlsx(dir_path: str | os.PathLike) -> List[str]:
    d = ensure_in_allowlist(dir_path)
    if not d.exists() or not d.is_dir():
        return []
    return sorted([str(p) for p in d.iterdir() if p.suffix.lower() in {".xlsx"}])


def ensure_dirs(path: str | os.PathLike) -> None:
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)


def atomic_write(tmp_path: Path, final_path: Path) -> None:
    try:
        ensure_dirs(final_path)
        os.replace(tmp_path, final_path)  # atomic on same filesystem
    except Exception as e:
        raise E_IO(f"Atomic write failed: {e}")


def backup_file(file_path: str | os.PathLike) -> str:
    src = ensure_in_allowlist(file_path)
    ts = time.strftime("%Y%m%d-%H%M%S")
    backups_dir = src.parent / ".backups"
    backups_dir.mkdir(parents=True, exist_ok=True)
    dst = backups_dir / f"{src.name}.{ts}.bak"
    try:
        shutil.copy2(src, dst)
    except Exception as e:
        raise E_IO(f"Backup failed: {e}")
    # enforce retention
    keep = BACKUP_RETENTION
    backups = sorted(backups_dir.glob(f"{src.name}.*.bak"))
    for old in backups[:-keep]:
        try:
            old.unlink()
        except Exception:
            pass
    return str(dst)
