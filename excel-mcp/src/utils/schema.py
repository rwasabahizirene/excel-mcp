from __future__ import annotations

import unicodedata
from typing import Dict, Iterable, List

import pandas as pd


NORMALIZE_CASE = True


def normalize_header(name: str) -> str:
    # Trim, collapse spaces, case-insensitive, Unicode NFC
    s = unicodedata.normalize("NFC", str(name)).strip()
    s = " ".join(s.split())
    if NORMALIZE_CASE:
        s = s.lower()
    return s


def normalize_headers(headers: Iterable[str]) -> List[str]:
    return [normalize_header(h) for h in headers]


def infer_types(df: pd.DataFrame) -> Dict[str, str]:
    types: Dict[str, str] = {}
    for col, dtype in df.dtypes.items():
        if pd.api.types.is_integer_dtype(dtype):
            types[col] = "int"
        elif pd.api.types.is_float_dtype(dtype):
            types[col] = "float"
        elif pd.api.types.is_bool_dtype(dtype):
            types[col] = "bool"
        elif pd.api.types.is_datetime64_any_dtype(dtype):
            types[col] = "date"
        else:
            types[col] = "string"
    return types
