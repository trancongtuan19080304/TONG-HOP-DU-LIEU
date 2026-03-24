"""Gộp nhiều file Excel (cùng cấu trúc cột) thành một DataFrame."""
from __future__ import annotations

from typing import Iterable

import pandas as pd


def merge_excel_files(files: Iterable) -> pd.DataFrame:
    frames = []
    for f in files:
        frames.append(pd.read_excel(f))
    return pd.concat(frames, ignore_index=True)
