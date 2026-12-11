"""Chunked Excel reading and multiprocessing utilities."""

from __future__ import annotations

from pathlib import Path

import pandas as pd


def read_sheet(file_path: Path, sheet_name: str) -> pd.DataFrame:
    """Read a single sheet from an Excel file."""
    return pd.read_excel(file_path, sheet_name=sheet_name, engine="openpyxl")


def read_sheet_chunked(file_path: Path, sheet_name: str, chunk_size: int = 50_000) -> pd.DataFrame:
    """Read a large sheet in chunks and concatenate."""
    # openpyxl doesn't natively support chunked reads through pandas, so we
    # read with skiprows/nrows in increments.
    header_df = pd.read_excel(file_path, sheet_name=sheet_name, engine="openpyxl", nrows=0)
    columns = header_df.columns.tolist()

    frames: list[pd.DataFrame] = []
    skip = 1  # skip header row (row 0 is header)
    while True:
        chunk = pd.read_excel(
            file_path,
            sheet_name=sheet_name,
            engine="openpyxl",
            header=None,
            skiprows=skip,
            nrows=chunk_size,
        )
        if chunk.empty:
            break
        chunk.columns = columns
        frames.append(chunk)
        skip += chunk_size
    if not frames:
        return pd.DataFrame(columns=columns)
    return pd.concat(frames, ignore_index=True)
