from __future__ import annotations

from typing import Dict, List

from models.common import ALLOWLIST_ROOT
from utils.io import list_xlsx


def fs_allowlist_get() -> Dict[str, List[str]]:
    return {"roots": [ALLOWLIST_ROOT]}


def fs_list_dir(path: str) -> Dict[str, List[str]]:
    files = list_xlsx(path)
    return {"files": files}
