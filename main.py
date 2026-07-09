from __future__ import annotations

import argparse
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
import yaml

from src.aggregator import build_summaries
from src.data_loader import DataLoadError, load_files
from src.logger import setup_logger
from src.report_writer import write_report
from src.validator import ERROR_COLUMNS, validate_transactions


PROJECT_ROOT = Path(__file__).resolve().parent


def load_config(path: Path) -> dict[str, Any]:
    if not path.exists():
        raise FileNotFoundError(f"Config file not found: {path}")
    with path.open("r", encoding="utf-8") as f:
        return yaml.safe_load(f) or {}


def resolve_path(value: str | Path, base_dir: Path = PROJECT_ROOT) -> Path:
    path = Path(value)
    return path if path.is_absolute() else (base_dir / path).resolve()


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Excel/CSV files in input/ are validated, aggregated, and exported to a formatted Excel report.",
    )
    parser.add_argument("--config", default="config.yaml", help="Path to config.yaml")
    parser.add_argument("--input-dir", help="Override input directory")
    parser.add_argument("--output", help="Override output Excel path")
    parser.add_argument("--log-level", choices=["DEBUG", "INFO", "WARNING", "ERROR"], help="Override log level")
    parser.add_argument("--fail-on-validation-errors", action="store_true", help="Exit with code 2 if validation errors exist")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    config_path = resolve_path(args.config)

    try:
        config = load_config(config_path)
        paths_config = config.get("paths", {})
        validation_config = config.get("validation", {})
        input_config = config.get("input", {})
        report_config = config.get("report", {})
        logging_config = config.get("logging", {})

        log_dir = resolve_path(paths_config.get("logs_dir", "logs"))
        logger = setup_logger(log_dir, level=args.log_level or logging_config.get("level", "INFO"))
        logger.info("Using config: %s", config_path)

        input_dir = resolve_path(args.input_dir or paths_config.get("input_dir", "input"))
        default_output = paths_config.get("output_file", f"output/report_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
        output_path = resolve_path(args.output or default_output)

        load_result = load_files(
            input_dir,
            csv_encodings=input_config.get("csv_encodings", ["utf-8-sig", "utf-8", "cp932"]),
            excel_sheet_name=input_config.get("excel_sheet_name"),
            logger=logger,
        )

        validation_result = validate_transactions(
            load_result.data,
            required_columns=validation_config.get("required_columns", []),
            date_column=validation_config.get("date_column", "日付"),
            amount_columns=validation_config.get("amount_columns", ["売上金額", "入金金額", "経費"]),
            valid_statuses=validation_config.get("valid_statuses", []),
            valid_categories=validation_config.get("valid_categories", []),
            logger=logger,
        )

        # Add file-load errors to the same error_log sheet.
        error_log = validation_result.error_log
        if not load_result.errors.empty:
            error_log = pd.concat([error_log, load_result.errors], ignore_index=True)
        if error_log.empty:
            error_log = pd.DataFrame(columns=ERROR_COLUMNS)

        summaries = build_summaries(validation_result.valid_data, logger)
        write_report(
            output_path=output_path,
            raw_data=validation_result.valid_data,
            summaries=summaries,
            error_log=error_log,
            logger=logger,
        )

        logger.info("Completed. loaded_files=%d, valid_rows=%d, error_rows=%d", len(load_result.loaded_files), len(validation_result.valid_data), len(error_log))
        if (args.fail_on_validation_errors or report_config.get("fail_on_validation_errors", False)) and not error_log.empty:
            logger.error("Validation errors exist. See error_log sheet: %s", output_path)
            return 2
        return 0
    except DataLoadError as exc:
        print(f"Data load error: {exc}", file=sys.stderr)
        return 1
    except Exception as exc:  # noqa: BLE001 - CLI entry point should return clean error code
        print(f"Unexpected error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
