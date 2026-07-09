from __future__ import annotations

import logging
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import pandas as pd


SUPPORTED_EXTENSIONS = {".csv", ".xlsx", ".xlsm"}


@dataclass(frozen=True)
class LoadResult:
    data: pd.DataFrame
    errors: pd.DataFrame
    loaded_files: list[Path]


class DataLoadError(RuntimeError):
    """Raised when no input data can be loaded."""


def discover_input_files(input_dir: Path, patterns: Iterable[str] | None = None) -> list[Path]:
    patterns = list(patterns or ["*.csv", "*.xlsx", "*.xlsm"])
    files: list[Path] = []
    for pattern in patterns:
        files.extend(input_dir.glob(pattern))
    return sorted({p.resolve() for p in files if p.is_file() and p.suffix.lower() in SUPPORTED_EXTENSIONS})


def _read_csv(path: Path, encodings: list[str]) -> pd.DataFrame:
    last_error: Exception | None = None
    for encoding in encodings:
        try:
            return pd.read_csv(path, encoding=encoding, dtype=str, keep_default_na=False)
        except UnicodeDecodeError as exc:
            last_error = exc
    raise last_error or UnicodeDecodeError("unknown", b"", 0, 0, "unable to decode csv")


def _read_excel(path: Path, sheet_name: str | int | None) -> pd.DataFrame:
    # dtype=str keeps validation deterministic and prevents Excel-looking codes from losing leading zeros.
    return pd.read_excel(path, sheet_name=sheet_name if sheet_name is not None else 0, dtype=str, keep_default_na=False)


def load_files(
    input_dir: Path,
    *,
    csv_encodings: list[str],
    excel_sheet_name: str | int | None,
    logger: logging.Logger,
) -> LoadResult:
    """Load all CSV/XLSX files from input_dir and return a single concatenated DataFrame."""
    if not input_dir.exists():
        raise DataLoadError(f"Input directory does not exist: {input_dir}")

    files = discover_input_files(input_dir)
    logger.info("Discovered %d input file(s) in %s", len(files), input_dir)

    frames: list[pd.DataFrame] = []
    load_errors: list[dict[str, str]] = []
    loaded_files: list[Path] = []

    for path in files:
        try:
            logger.info("Loading file: %s", path.name)
            if path.suffix.lower() == ".csv":
                df = _read_csv(path, csv_encodings)
                source_sheet = ""
            else:
                df = _read_excel(path, excel_sheet_name)
                source_sheet = str(excel_sheet_name if excel_sheet_name is not None else 0)

            df = df.copy()
            df["source_file"] = path.name
            df["source_sheet"] = source_sheet
            df["source_row"] = range(2, len(df) + 2)  # row 1 is header in source files
            frames.append(df)
            loaded_files.append(path)
            logger.info("Loaded %d row(s): %s", len(df), path.name)
        except Exception as exc:  # noqa: BLE001 - batch tool should keep file-level errors in report
            logger.exception("Failed to load %s", path)
            load_errors.append(
                {
                    "source_file": path.name,
                    "source_sheet": "",
                    "source_row": "",
                    "column": "",
                    "error_type": "file_load_error",
                    "message": str(exc),
                    "raw_value": "",
                }
            )

    if not frames:
        if load_errors:
            return LoadResult(pd.DataFrame(), pd.DataFrame(load_errors), loaded_files)
        raise DataLoadError(f"No supported input files found in {input_dir}")

    combined = pd.concat(frames, ignore_index=True, sort=False)
    errors = pd.DataFrame(load_errors)
    logger.info("Combined data rows: %d", len(combined))
    return LoadResult(combined, errors, loaded_files)
