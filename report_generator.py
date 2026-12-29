"""
Oscilloscope Evaluation Report Generator

Generates an Excel evaluation report (.xlsx) from an Oscilloscope Acquisition App
folder containing:
  - Measurement log workbook (e.g., measurement_log.xlsx with Measurement_Log sheet)
  - Acquisition manifest JSON (e.g., acquisition_manifest.json)
  - Oscilloscope screenshot image files referenced by the manifest

Features:
  - Auto-discovers log file and manifest JSON inside a single folder.
  - Associates measurement values and oscilloscope screenshots by Run number
    via the acquisition manifest.
  - Places measured values in a formatted table, editable Judgment Criteria
    below the table, and formula-driven Judgment Result (OK / NG) below that
    with dynamic conditional formatting.
  - Embeds oscilloscope screenshots in rows of two side-by-side below the table.
  - Writes a "Review Notes" sheet when any measurement or screenshot warnings occur.
  - Supports both interactive terminal prompts and scriptable CLI flags.
  - Never modifies the original acquisition files.
"""

from __future__ import annotations

import argparse
import json
import math
import sys
from collections import defaultdict
from dataclasses import dataclass, replace
from math import isfinite
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.properties import PageSetupProperties

# ============================================================
# REPORT COLUMN CONFIGURATION
# ============================================================


@dataclass(frozen=True)
class ReportColumn:
    """Definition of one measurement column in the evaluation table."""

    header: str
    role: str  # "vo" or "io"
    measurement_type: str  # Must match Measurement_Log from Oscilloscope Acquisition App
    comparison: str | None = None  # "upper", "lower", or None (no judgment)
    default_unit: str = ""


COLUMNS: tuple[ReportColumn, ...] = (
    ReportColumn("Vo Max", "vo", "Maximum", comparison="upper", default_unit="V"),
    ReportColumn("Vo Min", "vo", "Minimum", comparison="lower", default_unit="V"),
    ReportColumn("Io Max", "io", "Maximum", comparison="upper", default_unit="A"),
    ReportColumn("Io Rated", "io", "Mean", comparison="upper", default_unit="A"),
    ReportColumn("Io RMS", "io", "RMS", comparison=None, default_unit="A"),
)

IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg"}

# Color palette (consistent navy/slate engineering report theme)
COLOR_HEADER_BG = "17365D"
COLOR_HEADER_FG = "FFFFFF"
COLOR_META_BG = "F2F5F9"
COLOR_TABLE_HEADER_BG = "DCEAF7"
COLOR_ZEBRA_BG = "F9FBFD"
COLOR_CRITERIA_BG = "FFF9E6"
COLOR_CRITERIA_FG = "003399"
COLOR_RESULT_BG = "EEF3F8"
COLOR_OK_BG = "E2EFDA"
COLOR_OK_FG = "1F6F3D"
COLOR_NG_BG = "FCE4D6"
COLOR_NG_FG = "9C0006"
COLOR_BORDER = "8093A8"
COLOR_BORDER_LIGHT = "C8D3DF"
COLOR_WARN_FG = "9C0006"

# Column widths tuned so:
#   - Data table fits cleanly on 1 landscape/portrait page wide.
#   - Left image anchor span (A:D = 63 chars ≈ 456 px) and right image anchor
#     span (E:G = 57 chars ≈ 414 px) both fit a 405 px wide screenshot cleanly.
COLUMN_WIDTHS: dict[str, float] = {
    "A": 7,
    "B": 22,
    "C": 17,
    "D": 17,
    "E": 19,
    "F": 19,
    "G": 19,
}

DEFAULT_REPORT_TITLE = "Load Current and Output Voltage Evaluation Result"

# Target screenshot bounding box (pixels)
MAX_SCREENSHOT_WIDTH = 440
MAX_SCREENSHOT_HEIGHT = 270
SCREENSHOTS_PER_ROW = 2
EXCEL_ROW_HEIGHT_PT = 15.0
EXCEL_ROW_HEIGHT_PX = 20.0  # 15 pt at 96 DPI


# ============================================================
# DATA STRUCTURES
# ============================================================


@dataclass(frozen=True)
class MeasurementRecord:
    value: Any
    unit: str
    status: str


@dataclass
class MeasurementDataset:
    records: dict[tuple[int, str, str], list[MeasurementRecord]]
    channels: set[str]
    runs: list[int]
    metadata: dict[str, str]
    conditions_by_run: dict[int, str]
    labels_by_channel: dict[str, tuple[str, ...]]


@dataclass(frozen=True)
class ChannelInfo:
    """Available channel and measurement information from the acquisition log."""

    channel: str
    label: str
    report_name: str
    measurement_types: tuple[str, ...]


@dataclass(frozen=True)
class DynamicReportColumn:
    """
    Configuration for one dynamically selected report column.

    channel:
        Original oscilloscope channel identifier.

    measurement_type:
        Measurement type from Measurement_Log.

    header:
        User-defined Excel report column header.

    comparison:
        None, "upper", "lower", or "range".

    lower_limit:
        Lower judgment limit, if applicable.

    upper_limit:
        Upper judgment limit, if applicable.
    """

    channel: str
    measurement_type: str
    header: str

    comparison: str | None = None

    lower_limit: float | None = None
    upper_limit: float | None = None


@dataclass(frozen=True)
class RunAssignment:
    run: int
    condition: str


@dataclass
class ManifestData:
    screenshots_by_run: dict[int, list[Path]]
    saved_at_by_run: dict[int, str]
    manifest_id: str | None
    conditions_by_run: dict[int, str]


def _condition_from_mapping(data: dict[str, Any]) -> str:
    """Extract the Load/Condition metadata from Acquiscope."""

    valid_keys = {
        "load/condition",
        "loadcondition",
        "condition/load",
        "conditionload",
        "condition",
        "load",
    }

    for key, value in data.items():
        normalized = (
            str(key)
            .strip()
            .lower()
            .replace("_", "")
            .replace(" ", "")
        )

        if (
            normalized in valid_keys
            and value is not None
            and str(value).strip()
        ):
            return str(value).strip()

    return ""


def condition_for_run(
    run: int, dataset: MeasurementDataset, manifest: ManifestData
) -> str:
    """Prefer manifest metadata, then measurement log; support older files."""
    return (
        manifest.conditions_by_run.get(run)
        or dataset.conditions_by_run.get(run)
        or f"Run {run}"
    )


# ============================================================
# FOLDER AUTO-DISCOVERY
# ============================================================


def _find_log_in_dir(folder: Path) -> Path | None:
    """Return the measurement log workbook directly inside `folder`, if unique."""
    preferred_log = folder / "measurement_log.xlsx"
    if preferred_log.is_file():
        return preferred_log.resolve()

    candidates: list[Path] = []
    for path in sorted(folder.glob("*.xlsx")):
        if path.name.startswith("~$"):
            continue
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            try:
                if "Measurement_Log" in wb.sheetnames:
                    candidates.append(path.resolve())
            finally:
                wb.close()
        except (OSError, ValueError, TypeError, KeyError, EOFError) as exc:
            print(f"Skipping unreadable workbook {path.name}: {exc}", file=sys.stderr)
            continue

    if len(candidates) == 1:
        return candidates[0]
    if len(candidates) > 1:
        names = ", ".join(p.name for p in candidates)
        raise ValueError(
            f"Multiple measurement log workbooks found in {folder}: {names}. "
            "Specify one explicitly with --log."
        )
    return None


def _find_manifest_in_dir(folder: Path) -> Path | None:
    """Return the acquisition manifest JSON directly inside `folder`, if unique."""
    preferred_manifest = folder / "acquisition_manifest.json"
    if preferred_manifest.is_file():
        return preferred_manifest.resolve()

    manifest_candidates: list[Path] = []
    for path in sorted(folder.glob("*.json")):
        try:
            with path.open("r", encoding="utf-8") as fh:
                payload = json.load(fh)
            if isinstance(payload, dict) and "save_events" in payload:
                manifest_candidates.append(path.resolve())
        except (OSError, json.JSONDecodeError):
            continue

    if len(manifest_candidates) == 1:
        return manifest_candidates[0]
    if len(manifest_candidates) > 1:
        names = ", ".join(p.name for p in manifest_candidates)
        raise ValueError(
            f"Multiple manifest JSON files found in {folder}: {names}. "
            "Specify one explicitly with --manifest."
        )
    return None


def discover_acquisition_files(folder: Path) -> tuple[Path, Path | None]:
    """
    Discover the measurement log (.xlsx) and acquisition manifest (.json)
    inside the given folder.

    If no log is found directly in `folder`, checks immediate subfolders and
    auto-selects when exactly one subfolder contains a measurement log.
    Ignores Excel temporary lock files starting with '~$'.
    """
    if not folder.is_dir():
        raise NotADirectoryError(f"Folder does not exist: {folder}")

    log_path = _find_log_in_dir(folder)
    if log_path is not None:
        return log_path, _find_manifest_in_dir(folder)

    # Fallback: check immediate child directories (common when a user selects
    # the parent directory in a file browser dialog instead of e.g. 'output/').
    sub_matches: list[Path] = []
    for child in sorted(folder.iterdir()):
        if not child.is_dir() or child.name.startswith(".") or child.name == "__pycache__":
            continue
        if _find_log_in_dir(child) is not None:
            sub_matches.append(child)

    if len(sub_matches) == 1:
        target = sub_matches[0]
        target_log = _find_log_in_dir(target)
        assert target_log is not None
        return target_log, _find_manifest_in_dir(target)

    if len(sub_matches) > 1:
        names = ", ".join(p.name for p in sub_matches)
        raise FileNotFoundError(
            f"No measurement log workbook found directly in {folder}, "
            f"but found logs in multiple subfolders: {names}. "
            "Please select one of those subfolders."
        )

    raise FileNotFoundError(
        f"No measurement log workbook (with a 'Measurement_Log' sheet) found in {folder}."
    )


# ============================================================
# MEASUREMENT LOG READER
# ============================================================


def load_measurements(path: Path) -> MeasurementDataset:
    """
    Read Measurement_Log (and optional Metadata sheet) from the Oscilloscope Acquisition App.

    Measurements are indexed by:
        (run, source_channel_upper, measurement_type_casefold)
    """
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        metadata: dict[str, str] = {}
        if "Metadata" in wb.sheetnames:
            meta_ws = wb["Metadata"]
            meta_rows = meta_ws.iter_rows(values_only=True)
            next(meta_rows, None)  # Header row (Field, Value)
            for row in meta_rows:
                if not row or len(row) < 2 or row[0] is None:
                    continue
                key = str(row[0]).strip()
                val = "" if row[1] is None else str(row[1]).strip()
                if key:
                    metadata[key] = val

        if "Measurement_Log" not in wb.sheetnames:
            raise ValueError(f"Workbook has no Measurement_Log sheet: {path}")

        ws = wb["Measurement_Log"]
        rows = ws.iter_rows(values_only=True)
        headers = next(rows, None)
        if not headers:
            raise ValueError("Measurement_Log sheet is empty.")

        lookup = {
            str(value).strip(): index
            for index, value in enumerate(headers)
            if value is not None
        }

        required = {"Run", "Source 1", "Measurement Type", "Value", "Unit", "Status"}
        missing = required - lookup.keys()
        if missing:
            raise ValueError(
                "Missing required log columns: " + ", ".join(sorted(missing))
            )

        def cell(row: tuple[Any, ...], name: str) -> Any:
            idx = lookup[name]
            return row[idx] if idx < len(row) else None

        records: dict[tuple[int, str, str], list[MeasurementRecord]] = defaultdict(list)
        channels: set[str] = set()
        conditions_by_run: dict[int, str] = {}
        labels_by_channel: dict[str, list[str]] = defaultdict(list)
        for row in rows:
            run_value = cell(row, "Run")
            source = cell(row, "Source 1")
            measurement_type = cell(row, "Measurement Type")

            if run_value is None or source is None or measurement_type is None:
                continue
            if isinstance(run_value, bool) or not isinstance(
                run_value, (int, float, str)
            ):
                continue

            try:
                run = int(float(run_value)) if isinstance(run_value, str) else int(run_value)
            except (ValueError, TypeError):
                continue

            condition = _condition_from_mapping(
                {name: row[idx] for name, idx in lookup.items() if idx < len(row)}
            )
            if condition:
                conditions_by_run.setdefault(run, condition)

            # Extract channel labels from Acquiscope measurement log.
            for source_column, label_column in (
                ("Source 1", "Label 1"),
                ("Source 2", "Label 2"),
            ):
                if source_column not in lookup or label_column not in lookup:
                    continue

                channel_value = cell(row, source_column)
                label_value = cell(row, label_column)

                if channel_value is None or label_value is None:
                    continue

                channel = str(channel_value).strip().upper()
                label = str(label_value).strip()

                if channel and label and label not in labels_by_channel[channel]:
                    labels_by_channel[channel].append(label)

            source_name = str(source).strip().upper()
            measurement_name = str(measurement_type).strip().casefold()
            if not source_name or not measurement_name:
                continue

            channels.add(source_name)
            value = cell(row, "Value")
            unit = str(cell(row, "Unit") or "").strip()
            status = str(cell(row, "Status") or "").strip()

            key = (run, source_name, measurement_name)
            records[key].append(MeasurementRecord(value=value, unit=unit, status=status))

        if not records:
            raise ValueError("No measurement records found in Measurement_Log.")

        runs = sorted({key[0] for key in records})
        return MeasurementDataset(
            records=dict(records),
            channels=channels,
            runs=runs,
            metadata=metadata,
            conditions_by_run=conditions_by_run,
            labels_by_channel={
                channel: tuple(labels)
                for channel, labels in labels_by_channel.items()
            },
        )
    finally:
        wb.close()


def discover_channels(
    dataset: MeasurementDataset,
    channel_labels: dict[str, str] | None = None,
) -> list[ChannelInfo]:
    """
    Discover available oscilloscope channels and measurement types.

    Discovery uses all measurement records in the acquisition log,
    regardless of which Runs will be selected for the report.

    Args:
        dataset:
            Measurement data loaded using load_measurements().

        channel_labels:
            Optional mapping of channel identifiers to user-defined
            labels, for example {"CH1": "VOUT", "CH2": "IOUT"}.

    Returns:
        List of ChannelInfo objects, sorted by channel identifier.
    """

    # Use the latest non-empty label discovered in the measurement log.
    labels = {
        channel: values[-1]
        for channel, values in dataset.labels_by_channel.items()
        if values
    }

    # Explicit user-defined labels override automatically discovered labels.
    labels.update(
        {
            channel.strip().upper(): label.strip()
            for channel, label in (channel_labels or {}).items()
        }
    )

    measurements_by_channel: dict[str, set[str]] = {}

    for _, channel, measurement_type in dataset.records:
        measurements_by_channel.setdefault(channel, set()).add(
            measurement_type
        )

    discovered: list[ChannelInfo] = []

    for channel in sorted(measurements_by_channel):
        label = labels.get(channel, "")

        report_name = label if label else channel

        measurement_types = tuple(
            sorted(measurements_by_channel[channel])
        )

        discovered.append(
            ChannelInfo(
                channel=channel,
                label=label,
                report_name=report_name,
                measurement_types=measurement_types,
            )
        )

    return discovered


def build_dynamic_columns(
    dataset: MeasurementDataset,
    selections: list[tuple[str, str, str]],
) -> tuple[DynamicReportColumn, ...]:
    """
    Build and validate dynamic report column configuration.

    Each selection contains:
        (channel, measurement_type, report_header)

    Example:
        ("CH1", "Maximum", "Vo Max")

    The order of selections determines the Excel column order.

    All available channel measurements are discovered from the
    complete measurement log, regardless of selected Runs.
    """

    if not selections:
        raise ValueError(
            "At least one measurement column must be selected."
        )

    # Discover all available channel/measurement combinations.
    available_measurements = {
        (channel, measurement_type)
        for _, channel, measurement_type in dataset.records
    }

    configured_columns: list[DynamicReportColumn] = []

    used_measurements: set[tuple[str, str]] = set()
    used_headers: set[str] = set()

    for channel, measurement_type, header in selections:

        # Normalize channel and measurement identifiers.
        normalized_channel = channel.strip().upper()
        normalized_measurement = measurement_type.strip().casefold()
        normalized_header = header.strip()

        # Validate channel.
        if not normalized_channel:
            raise ValueError(
                "Channel identifier cannot be empty."
            )

        # Validate measurement type.
        if not normalized_measurement:
            raise ValueError(
                f"Measurement type cannot be empty for {normalized_channel}."
            )

        # Validate report header.
        if not normalized_header:
            raise ValueError(
                f"Report header cannot be empty for "
                f"{normalized_channel} {measurement_type}."
            )

        measurement_key = (
            normalized_channel,
            normalized_measurement,
        )

        # Verify the measurement exists in the acquisition log.
        if measurement_key not in available_measurements:
            raise ValueError(
                f"Measurement '{measurement_type}' is not available "
                f"for channel {normalized_channel}."
            )

        # Prevent selecting the same measurement twice.
        if measurement_key in used_measurements:
            raise ValueError(
                f"Duplicate measurement selection: "
                f"{normalized_channel} {measurement_type}."
            )

        # Prevent duplicate Excel column headers.
        header_key = normalized_header.casefold()

        if header_key in used_headers:
            raise ValueError(
                f"Duplicate report column header: {normalized_header}."
            )

        configured_columns.append(
            DynamicReportColumn(
                channel=normalized_channel,
                measurement_type=normalized_measurement,
                header=normalized_header,
            )
        )

        used_measurements.add(measurement_key)
        used_headers.add(header_key)

    return tuple(configured_columns)


def configure_dynamic_judgments(
    columns: tuple[DynamicReportColumn, ...],
    judgments: dict[str, tuple[str | None, float | None, float | None]],
) -> tuple[DynamicReportColumn, ...]:
    """
    Configure judgment settings for dynamic report columns.

    judgments format:
        {
            "Vo Max": ("upper", None, 44.1),
            "Vo Min": ("lower", -20.0, None),
            "Io Max": ("upper", None, 1.3),
            "Io Rated": ("upper", None, 0.36),
            "Io RMS": (None, None, None),
        }

    Each tuple contains:
        (comparison, lower_limit, upper_limit)

    Supported comparisons:
        None
        "upper"
        "lower"
        "range"

    Criteria values may be None, allowing users to enter
    the limits directly in Excel later.
    """

    valid_comparisons = {
        None,
        "upper",
        "lower",
        "range",
    }

    configured: list[DynamicReportColumn] = []

    available_headers = {
        column.header for column in columns
    }

    # Reject judgment settings for nonexistent columns.
    unknown_headers = set(judgments) - available_headers

    if unknown_headers:
        raise ValueError(
            "Judgment configuration contains unknown columns: "
            + ", ".join(sorted(unknown_headers))
        )

    for column in columns:

        comparison, lower_limit, upper_limit = judgments.get(
            column.header,
            (None, None, None),
        )

        # Normalize comparison.
        if comparison is not None:
            comparison = comparison.strip().lower()

            if comparison == "none":
                comparison = None

        if comparison not in valid_comparisons:
            raise ValueError(
                f"Invalid judgment type for '{column.header}': "
                f"{comparison!r}"
            )

        # Validate numeric limits.
        for limit_name, limit_value in (
            ("lower", lower_limit),
            ("upper", upper_limit),
        ):
            if (
                limit_value is not None
                and (
                    isinstance(limit_value, bool)
                    or not isinstance(limit_value, (int, float))
                )
            ):
                raise ValueError(
                    f"{column.header}: {limit_name} limit "
                    "must be numeric."
                )

            if limit_value is not None and not isfinite(limit_value):
                raise ValueError(
                    f"{column.header}: {limit_name} limit "
                    "must be finite."
                )

        # --------------------------------------------------
        # No Judgment
        # --------------------------------------------------

        if comparison is None and (
            lower_limit is not None or upper_limit is not None
        ):
            raise ValueError(
                f"{column.header}: limits must be empty "
                "when judgment is None."
            )

        # --------------------------------------------------
        # Upper Limit
        # --------------------------------------------------

        elif comparison == "upper":

            if lower_limit is not None:
                raise ValueError(
                    f"{column.header}: upper judgment "
                    "must not have a lower limit."
                )

        # --------------------------------------------------
        # Lower Limit
        # --------------------------------------------------

        elif comparison == "lower":

            if upper_limit is not None:
                raise ValueError(
                    f"{column.header}: lower judgment "
                    "must not have an upper limit."
                )

        # --------------------------------------------------
        # Range
        # --------------------------------------------------

        elif (
            comparison == "range"
            and lower_limit is not None
            and upper_limit is not None
            and lower_limit > upper_limit
        ):
            raise ValueError(
                f"{column.header}: lower limit cannot "
                "exceed upper limit."
            )

        configured.append(
            replace(
                column,
                comparison=comparison,
                lower_limit=lower_limit,
                upper_limit=upper_limit,
            )
        )

    return tuple(configured)


# ============================================================
# SCREENSHOT MANIFEST READER
# ============================================================


def read_manifest(manifest_path: Path | None) -> ManifestData:
    """
    Read oscilloscope screenshot associations from the Oscilloscope Acquisition App
    acquisition manifest JSON.

    Prevents path traversal outside the manifest's directory and deduplicates
    repeated screenshot paths per run while preserving event order.
    """
    if manifest_path is None:
        return ManifestData(screenshots_by_run={}, saved_at_by_run={}, manifest_id=None, conditions_by_run={})

    with manifest_path.open("r", encoding="utf-8") as fh:
        manifest = json.load(fh)

    if not isinstance(manifest, dict):
        raise TypeError(f"Manifest JSON must be an object: {manifest_path}")

    base_dir = manifest_path.parent.resolve()
    screenshots: dict[int, list[Path]] = defaultdict(list)
    seen_per_run: dict[int, set[Path]] = defaultdict(set)
    saved_at_by_run: dict[int, str] = {}
    conditions_by_run: dict[int, str] = {}

    for event in manifest.get("save_events", []):
        if not isinstance(event, dict):
            continue
        try:
            run = int(event["run"])
        except (KeyError, ValueError, TypeError):
            continue

        condition = _condition_from_mapping(event)
        for nested_key in ("run_metadata", "metadata"):
            nested = event.get(nested_key)
            if not condition and isinstance(nested, dict):
                condition = _condition_from_mapping(nested)
        if condition:
            conditions_by_run[run] = condition
        saved_at = event.get("saved_at")
        if saved_at and run not in saved_at_by_run:
            saved_at_by_run[run] = str(saved_at)

        for entry in event.get("files", []):
            if not isinstance(entry, dict) or entry.get("type") != "screenshot":
                continue

            raw_rel = str(entry.get("path", "")).strip()
            if not raw_rel:
                continue

            relative = Path(raw_rel)
            if relative.is_absolute() or ".." in relative.parts:
                continue

            image_path = (base_dir / relative).resolve()
            try:
                image_path.relative_to(base_dir)
            except ValueError:
                continue

            if (
                image_path.is_file()
                and image_path.suffix.lower() in IMAGE_SUFFIXES
                and image_path not in seen_per_run[run]
            ):
                screenshots[run].append(image_path)
                seen_per_run[run].add(image_path)

    return ManifestData(
        screenshots_by_run=dict(screenshots),
        saved_at_by_run=saved_at_by_run,
        manifest_id=manifest.get("manifest_id"),
        conditions_by_run=conditions_by_run,
    )


# ============================================================
# MEASUREMENT VALUE LOOKUP & FORMATTING
# ============================================================


def lookup_value(
    dataset: MeasurementDataset,
    run: int,
    channel: str,
    measurement_type: str,
    warnings: list[str],
) -> tuple[int | float | None, str]:
    """
    Retrieve a single numeric measurement matching (run, channel, measurement_type).

    Original numerical values (including oscilloscope sentinel values like 9.9E+37)
    are preserved. Missing, duplicate, non-OK, or nonnumeric entries are left blank
    and recorded in `warnings`.
    """
    key = (run, channel.upper(), measurement_type.casefold())
    matches = dataset.records.get(key, [])

    if not matches:
        warnings.append(f"Run {run}, {channel} {measurement_type}: missing")
        return None, ""

    if len(matches) != 1:
        warnings.append(
            f"Run {run}, {channel} {measurement_type}: "
            f"{len(matches)} matching records found; left blank"
        )
        return None, ""

    rec = matches[0]

    if rec.status.upper() != "OK":
        warnings.append(
            f"Run {run}, {channel} {measurement_type}: "
            f"status {rec.status!r}; left blank"
        )
        return None, ""

    if isinstance(rec.value, bool) or not isinstance(rec.value, (int, float)):
        warnings.append(
            f"Run {run}, {channel} {measurement_type}: "
            f"nonnumeric value {rec.value!r}; left blank"
        )
        return None, ""

    return rec.value, rec.unit


def build_number_format(value: float | None, unit: str) -> str:
    """
    Build an Excel number format preserving unit labels cleanly.

    Uses scientific notation for extreme values (e.g., Yokogawa 9.9E+37 sentinel)
    so the cell displays legibly instead of overflowing to '###'.
    """
    escaped_unit = unit.replace('"', '""') if unit else ""
    suffix = f' "{escaped_unit}"' if escaped_unit else ""

    if value is not None and (abs(value) >= 1e9 or (0 < abs(value) < 1e-4)):
        return f"0.00E+00{suffix}"

    return f"0.###{suffix}"


def detect_best_runs(
    dataset: MeasurementDataset,
    sources: dict[str, str],
    columns: tuple[ReportColumn, ...] = COLUMNS,
) -> list[int]:
    """
    Return runs that have at least one measurement matching any configured
    (channel, measurement_type). If none match all, returns runs with the most matches.
    """
    scored: list[tuple[int, int]] = []
    for run in dataset.runs:
        hits = sum(
            1
            for col in columns
            if (run, sources[col.role].upper(), col.measurement_type.casefold())
            in dataset.records
        )
        if hits > 0:
            scored.append((run, hits))

    if not scored:
        return []

    max_hits = max(hits for _, hits in scored)
    return [run for run, hits in scored if hits == max_hits]


# ============================================================
# EXCEL REPORT GENERATOR
# ============================================================


def generate_report(
    log_path: Path,
    output_path: Path,
    sources: dict[str, str],
    assignments: list[RunAssignment],
    criteria: dict[str, float | None] | None = None,
    manifest_path: Path | None = None,
    *,
    columns: tuple[ReportColumn, ...] = COLUMNS,
    overwrite: bool = False,
    screenshots_per_row: int = SCREENSHOTS_PER_ROW,
    title: str = DEFAULT_REPORT_TITLE,
) -> list[str]:
    """
    Generate the Excel evaluation report workbook.

    Args:
        log_path: Path to measurement_log.xlsx.
        output_path: Target .xlsx report path.
        sources: Mapping {"vo": "CH1", "io": "CH2"}.
        assignments: Ordered list of RunAssignment(run, condition).
        criteria: Optional dict mapping column header -> numeric limit (or None to leave blank).
        manifest_path: Optional path to acquisition_manifest.json.
        columns: Report column configuration tuple.
        overwrite: Allow replacing an existing output file.
        screenshots_per_row: Number of screenshots per row (default 2).
        title: Report title banner text.

    Returns:
        List of warning strings (also written to "Review Notes" sheet if non-empty).
    """
    if not assignments:
        raise ValueError("At least one run assignment is required.")
    if screenshots_per_row < 1:
        raise ValueError("screenshots_per_row must be >= 1.")
    if output_path.suffix.lower() != ".xlsx":
        raise ValueError("Output file must have .xlsx extension.")
    if output_path.exists() and not overwrite:
        raise FileExistsError(
            f"Output already exists: {output_path}. Pass --overwrite to replace it."
        )

    normalized_sources = {k: v.strip().upper() for k, v in sources.items()}
    criteria = criteria or {}

    dataset = load_measurements(log_path)
    unknown = [a.run for a in assignments if a.run not in dataset.runs]
    if unknown:
        raise ValueError(f"Runs not found in measurement log: {unknown}")

    manifest_data = read_manifest(manifest_path)
    assignments = [
        RunAssignment(a.run, a.condition.strip() or condition_for_run(a.run, dataset, manifest_data))
        for a in assignments
    ]
    warnings: list[str] = []

    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Evaluation Results"
    ws.sheet_view.showGridLines = False

    total_cols = 2 + len(columns)
    #last_col_letter = get_column_letter(total_cols)

    thin_side = Side(style="thin", color=COLOR_BORDER)
    light_side = Side(style="thin", color=COLOR_BORDER_LIGHT)
    med_side = Side(style="medium", color=COLOR_HEADER_BG)

    # --------------------------------------------------------
    # Title Banner (Row 1)
    # --------------------------------------------------------
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    title_cell = ws.cell(row=1, column=1, value=title)
    title_cell.font = Font(name="Calibri", size=16, bold=True, color=COLOR_HEADER_FG)
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(1, total_cols + 1):
        ws.cell(row=1, column=c).fill = PatternFill(
            fill_type="solid", fgColor=COLOR_HEADER_BG
        )
    ws.row_dimensions[1].height = 32

    # --------------------------------------------------------
    # Metadata Bar (Row 2)
    # --------------------------------------------------------
    maker = dataset.metadata.get("Maker", "")
    model = dataset.metadata.get("Model", "")
    serial = dataset.metadata.get("Serial Number", "")
    instrument = " ".join(part for part in (maker, model) if part).strip()
    if serial:
        instrument = f"{instrument} (S/N: {serial})" if instrument else f"S/N: {serial}"

    meta_items = [
        (1, 2, f"Vo: {normalized_sources['vo']}   |   Io: {normalized_sources['io']}"),
        (3, 5, f"Instrument: {instrument}" if instrument else "Source: Measurement_Log"),
        (6, total_cols, f"Log: {log_path.name}"),
    ]
    for start_c, end_c, text in meta_items:
        if start_c <= total_cols:
            clamped_end = min(end_c, total_cols)
            if clamped_end > start_c:
                ws.merge_cells(
                    start_row=2, start_column=start_c, end_row=2, end_column=clamped_end
                )
            cell = ws.cell(row=2, column=start_c, value=text)
            cell.font = Font(name="Calibri", size=10, color="334155")
            cell.alignment = Alignment(
                horizontal="left" if start_c < 6 else "right", vertical="center"
            )
    for c in range(1, total_cols + 1):
        meta_cell = ws.cell(row=2, column=c)
        meta_cell.fill = PatternFill(fill_type="solid", fgColor=COLOR_META_BG)
        meta_cell.border = Border(bottom=light_side)
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 10

    # --------------------------------------------------------
    # Table Headers (Row 4)
    # --------------------------------------------------------
    header_row = 4
    headers = ["No.", "Evaluation Condition"] + [col.header for col in columns]
    for col_idx, label in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=label)
        cell.fill = PatternFill(fill_type="solid", fgColor=COLOR_TABLE_HEADER_BG)
        cell.font = Font(name="Calibri", size=11, bold=True, color=COLOR_HEADER_BG)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(
            top=med_side,
            bottom=med_side,
            left=light_side if col_idx > 1 else thin_side,
            right=thin_side if col_idx == total_cols else light_side,
        )
    ws.row_dimensions[header_row].height = 26

    # --------------------------------------------------------
    # Measurement Rows (Rows 5 .. 4 + N)
    # --------------------------------------------------------
    first_data_row = header_row + 1
    detected_units: dict[int, str] = {}

    for number, assignment in enumerate(assignments, start=1):
        excel_row = first_data_row + number - 1
        row_fill = PatternFill(
            fill_type="solid",
            fgColor=COLOR_ZEBRA_BG if number % 2 == 0 else "FFFFFF",
        )

        no_cell = ws.cell(row=excel_row, column=1, value=number)
        no_cell.alignment = Alignment(horizontal="center", vertical="center")
        no_cell.font = Font(name="Calibri", size=10)
        no_cell.fill = row_fill

        cond_cell = ws.cell(row=excel_row, column=2, value=assignment.condition)
        cond_cell.alignment = Alignment(horizontal="left", vertical="center")
        cond_cell.font = Font(name="Calibri", size=10)
        cond_cell.fill = row_fill

        for offset, col_def in enumerate(columns):
            col_idx = 3 + offset
            channel = normalized_sources[col_def.role]
            value, unit = lookup_value(
                dataset=dataset,
                run=assignment.run,
                channel=channel,
                measurement_type=col_def.measurement_type,
                warnings=warnings,
            )

            if unit and col_idx not in detected_units:
                detected_units[col_idx] = unit

            val_cell = ws.cell(row=excel_row, column=col_idx, value=value)
            val_cell.font = Font(name="Calibri", size=10)
            val_cell.fill = row_fill
            val_cell.alignment = Alignment(horizontal="right", vertical="center")

            if value is not None:
                val_cell.number_format = build_number_format(
                    value, unit or col_def.default_unit
                )

        for col_idx in range(1, total_cols + 1):
            ws.cell(row=excel_row, column=col_idx).border = Border(
                bottom=light_side,
                left=light_side if col_idx > 1 else thin_side,
                right=thin_side if col_idx == total_cols else light_side,
            )
        ws.row_dimensions[excel_row].height = 22

    last_data_row = first_data_row + len(assignments) - 1
    criteria_row = last_data_row + 1
    judgment_row = last_data_row + 2

    # --------------------------------------------------------
    # Judgment Criteria Row (Editable user input)
    # --------------------------------------------------------
    ws.cell(row=criteria_row, column=1, value="").fill = PatternFill(
        fill_type="solid", fgColor=COLOR_CRITERIA_BG
    )
    crit_label = ws.cell(row=criteria_row, column=2, value="Judgment Criteria")
    crit_label.font = Font(name="Calibri", size=10, bold=True, color=COLOR_HEADER_BG)
    crit_label.alignment = Alignment(horizontal="left", vertical="center")
    crit_label.fill = PatternFill(fill_type="solid", fgColor=COLOR_CRITERIA_BG)

    # --------------------------------------------------------
    # Judgment Result Row (Excel formula comparing data vs criteria)
    # --------------------------------------------------------
    ws.cell(row=judgment_row, column=1, value="").fill = PatternFill(
        fill_type="solid", fgColor=COLOR_RESULT_BG
    )
    judg_label = ws.cell(row=judgment_row, column=2, value="Judgment Result")
    judg_label.font = Font(name="Calibri", size=10, bold=True, color=COLOR_HEADER_BG)
    judg_label.alignment = Alignment(horizontal="left", vertical="center")
    judg_label.fill = PatternFill(fill_type="solid", fgColor=COLOR_RESULT_BG)

    expected_count = len(assignments)
    judged_col_letters: list[str] = []

    for offset, col_def in enumerate(columns):
        col_idx = 3 + offset
        col_letter = get_column_letter(col_idx)
        crit_cell = ws.cell(row=criteria_row, column=col_idx)
        res_cell = ws.cell(row=judgment_row, column=col_idx)

        crit_cell.fill = PatternFill(fill_type="solid", fgColor=COLOR_CRITERIA_BG)
        res_cell.fill = PatternFill(fill_type="solid", fgColor=COLOR_RESULT_BG)

        if col_def.comparison is None:
            crit_cell.value = None
            res_cell.value = None
            crit_cell.alignment = Alignment(horizontal="center", vertical="center")
            res_cell.alignment = Alignment(horizontal="center", vertical="center")
            continue

        unit = detected_units.get(col_idx, col_def.default_unit)
        limit_value = criteria.get(col_def.header)
        if limit_value is not None:
            ws.cell(
                row=criteria_row,
                column=col_idx,
                value=limit_value,
            )
        crit_cell.number_format = build_number_format(limit_value, unit)
        crit_cell.font = Font(name="Calibri", size=10, bold=True, color=COLOR_CRITERIA_FG)
        crit_cell.alignment = Alignment(horizontal="right", vertical="center")

        data_range = f"{col_letter}{first_data_row}:{col_letter}{last_data_row}"
        crit_ref = f"{col_letter}{criteria_row}"

        if col_def.comparison == "lower":
            compare_expr = f"MIN({data_range})>={crit_ref}"
        else:
            compare_expr = f"MAX({data_range})<={crit_ref}"

        # Leave result blank if the user has not yet entered a criteria value.
        formula = (
            f'=IF({crit_ref}="","",'
            f'IF(COUNT({data_range})<>{expected_count},"NG",'
            f'IF({compare_expr},"OK","NG")))'
        )
        ws.cell(
            row=judgment_row,
            column=col_idx,
            value=formula,
        )
        res_cell.font = Font(name="Calibri", size=10, bold=True)
        res_cell.alignment = Alignment(horizontal="center", vertical="center")
        judged_col_letters.append(col_letter)

    # Borders for criteria & result rows
    for row_num, top_side, bottom_side in (
        (criteria_row, thin_side, light_side),
        (judgment_row, light_side, med_side),
    ):
        ws.row_dimensions[row_num].height = 24
        for col_idx in range(1, total_cols + 1):
            ws.cell(row=row_num, column=col_idx).border = Border(
                top=top_side,
                bottom=bottom_side,
                left=light_side if col_idx > 1 else thin_side,
                right=thin_side if col_idx == total_cols else light_side,
            )

    # Conditional formatting for OK / NG dynamic coloring
    if judged_col_letters:
        first_j = judged_col_letters[0]
        last_j = judged_col_letters[-1]
        judg_range = f"{first_j}{judgment_row}:{last_j}{judgment_row}"
        ws.conditional_formatting.add(
            judg_range,
            CellIsRule(
                operator="equal",
                formula=['"OK"'],
                fill=PatternFill(fill_type="solid", fgColor=COLOR_OK_BG),
                font=Font(name="Calibri", size=10, bold=True, color=COLOR_OK_FG),
            ),
        )
        ws.conditional_formatting.add(
            judg_range,
            CellIsRule(
                operator="equal",
                formula=['"NG"'],
                fill=PatternFill(fill_type="solid", fgColor=COLOR_NG_BG),
                font=Font(name="Calibri", size=10, bold=True, color=COLOR_NG_FG),
            ),
        )

    # Helper note right below the judgment table
    note_row = judgment_row + 1
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=total_cols)
    note_text = (
        "Note: Enter or edit yellow cells in 'Judgment Criteria' to update 'Judgment Result' automatically. "
        "Upper limits pass when MAX < Criteria; Vo Min passes when MIN > Criteria."
    )
    note_cell = ws.cell(row=note_row, column=1, value=note_text)
    note_cell.font = Font(name="Calibri", size=8.5, italic=True, color="64748B")
    note_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[note_row].height = 16

    # --------------------------------------------------------
    # Column Widths & Print Setup
    # --------------------------------------------------------
    for col_letter, width in COLUMN_WIDTHS.items():
        ws.column_dimensions[col_letter].width = width
    # Default width for any extra columns beyond G
    for col_idx in range(8, total_cols + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 17

    ws.print_options.horizontalCentered = True

    ws.sheet_properties.pageSetUpPr = PageSetupProperties(
        fitToPage=True
    )

    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    # Narrow print margins (inches)
    ws.page_margins = PageMargins(
        left=0.20,
        right=0.20,
        top=0.25,
        bottom=0.25,
        header=0.10,
        footer=0.10,
    )

    # --------------------------------------------------------
    # Oscilloscope Screenshots (2 per row below the table)
    # --------------------------------------------------------
    if manifest_path is not None:
        image_row = judgment_row + 3
        ws.merge_cells(
            start_row=image_row,
            start_column=1,
            end_row=image_row,
            end_column=total_cols,
        )
        section_cell = ws.cell(row=image_row, column=1, value="Evaluation Waveforms")
        section_cell.font = Font(name="Calibri", size=13, bold=True, color=COLOR_HEADER_BG)
        section_cell.alignment = Alignment(horizontal="left", vertical="center")
        for c in range(1, total_cols + 1):
            ws.cell(row=image_row, column=c).border = Border(bottom=med_side)
        ws.row_dimensions[image_row].height = 24

        image_row += 2

        screenshot_items: list[tuple[int, str, Path]] = []
        for assignment in assignments:
            candidates = manifest_data.screenshots_by_run.get(assignment.run, [])
            if not candidates:
                warnings.append(
                    f"Run {assignment.run} ({assignment.condition}): "
                    "no screenshot associated in manifest"
                )
                continue
            for img_path in candidates:
                screenshot_items.append((assignment.run, assignment.condition, img_path))

        anchor_columns = [1, 5] if screenshots_per_row == 2 else [
            1 + i * max(1, total_cols // screenshots_per_row)
            for i in range(screenshots_per_row)
        ]

        if not screenshot_items:
            ws.cell(
                row=image_row,
                column=1,
                value="No oscilloscope screenshots found in manifest for the selected runs.",
            ).font = Font(name="Calibri", size=10, italic=True, color="64748B")
        else:
            fig_number = 0

            for start_idx in range(0, len(screenshot_items), screenshots_per_row):
                row_group = screenshot_items[start_idx : start_idx + screenshots_per_row]
                max_height = 0
                pending_captions: list[tuple[int, int, str]] = []

                for pos, (run, condition, img_path) in enumerate(row_group):
                    col_num = anchor_columns[pos]
                    col_letter = get_column_letter(col_num)
                    if screenshots_per_row == 2:
                        end_col = 4 if pos == 0 else total_cols
                    else:
                        end_col = (
                            anchor_columns[pos + 1] - 1
                            if pos + 1 < len(anchor_columns)
                            else total_cols
                        )

                    try:
                        xl_img = ExcelImage(str(img_path))
                        scale = min(
                            MAX_SCREENSHOT_WIDTH / xl_img.width,
                            MAX_SCREENSHOT_HEIGHT / xl_img.height,
                            1.0,
                        )
                        xl_img.width = max(1, round(xl_img.width * scale))
                        xl_img.height = max(1, round(xl_img.height * scale))
                        ws.add_image(xl_img, f"{col_letter}{image_row}")
                        max_height = max(max_height, xl_img.height)
                    except (OSError, ValueError, TypeError) as exc:
                        warnings.append(f"Could not embed {img_path.name}: {exc}")
                        continue

                    fig_number += 1
                    pending_captions.append(
                        (col_num, end_col, f"Fig {fig_number}. {condition}")
                    )

                # Reserve explicit row heights so captions sit consistently below
                # the screenshots in both Excel and LibreOffice Calc.
                if max_height > 0:
                    img_row_span = math.ceil(max_height / EXCEL_ROW_HEIGHT_PX)
                    for r in range(image_row, image_row + img_row_span):
                        ws.row_dimensions[r].height = EXCEL_ROW_HEIGHT_PT
                    caption_row = image_row + img_row_span
                else:
                    caption_row = image_row

                ws.row_dimensions[caption_row].height = 20
                for start_col, end_col, caption_text in pending_captions:
                    if end_col > start_col:
                        ws.merge_cells(
                            start_row=caption_row,
                            start_column=start_col,
                            end_row=caption_row,
                            end_column=end_col,
                        )
                    caption_cell = ws.cell(
                        row=caption_row,
                        column=start_col,
                        value=caption_text,
                    )
                    caption_cell.font = Font(
                        name="Calibri", size=10, bold=True, color=COLOR_HEADER_BG
                    )
                    caption_cell.alignment = Alignment(
                        horizontal="center", vertical="center"
                    )

                image_row = caption_row + 2

    # --------------------------------------------------------
    # Review Notes Sheet (only created when warnings exist)
    # --------------------------------------------------------
    if warnings:
        notes_ws = wb.create_sheet("Review Notes")
        notes_ws.column_dimensions["A"].width = 110
        title_note = notes_ws.cell(
            row=1, column=1, value="Review before using this report"
        )
        title_note.font = Font(name="Calibri", size=12, bold=True, color=COLOR_WARN_FG)
        title_note.fill = PatternFill(fill_type="solid", fgColor=COLOR_NG_BG)
        notes_ws.row_dimensions[1].height = 24
        for row_idx, warning in enumerate(warnings, start=2):
            notes_ws.cell(row=row_idx, column=1, value=warning).font = Font(
                name="Calibri", size=10
            )

    # --------------------------------------------------------
    # Save Workbook
    # --------------------------------------------------------
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return warnings


# ============================================================
# INTERACTIVE TERMINAL HELPERS
# ============================================================


def ask_path(prompt: str, *, must_be_dir: bool = False, suffix: str | None = None) -> Path:
    while True:
        raw = input(prompt).strip().strip('"').strip("'")
        path = Path(raw).expanduser()
        if must_be_dir and path.is_dir():
            return path.resolve()
        if not must_be_dir and path.is_file() and (
            suffix is None or path.suffix.lower() == suffix
        ):
            return path.resolve()
        if must_be_dir:
            print("Please enter an existing directory path.")
        else:
            print(f"Please enter an existing {suffix or ''} file path.")


def ask_channel(label: str, available: set[str], default: str | None = None) -> str:
    sorted_ch = sorted(available)
    channel_list = ", ".join(sorted_ch)
    hint = f" [{default}]" if default and default in available else ""
    while True:
        raw = input(f"{label} source ({channel_list}){hint}: ").strip().upper()
        if not raw and default and default in available:
            return default
        if raw in available:
            return raw
        print("Select one of the channels listed above.")


def ask_assignments(
    runs: list[int], suggested_runs: list[int] | None = None,
    conditions: dict[int, str] | None = None,
) -> list[RunAssignment]:
    print("\nAvailable runs:", ", ".join(map(str, runs)))
    if suggested_runs:
        print(
            "Runs matching Vo/Io columns:",
            ", ".join(map(str, suggested_runs)),
        )
    print("Enter one evaluation condition per run. Press Enter on blank run to finish.")

    selected: list[RunAssignment] = []
    used: set[int] = set()

    while True:
        raw = input("\nRun number (blank to finish): ").strip()
        if not raw:
            if selected:
                return selected
            print("Assign at least one run.")
            continue

        try:
            run = int(raw)
        except ValueError:
            print("Run must be an integer.")
            continue

        if run not in runs:
            print("Run is not available.")
            continue
        if run in used:
            print("Run is already assigned.")
            continue

        default_condition = (conditions or {}).get(run, f"Run {run}")
        condition = input(f"Evaluation condition [{default_condition}]: ").strip()
        condition = condition or default_condition

        selected.append(RunAssignment(run=run, condition=condition))
        used.add(run)


def ask_optional_float(prompt: str) -> float | None:
    while True:
        raw = input(prompt).strip()
        if not raw:
            return None
        try:
            return float(raw)
        except ValueError:
            print("Enter a number or leave blank to fill in Excel later.")


# ============================================================
# CLI PARSING
# ============================================================


def parse_assignment_arg(raw: str) -> RunAssignment:
    """Parse 'RUN:CONDITION' (e.g., '24:Ready Mode')."""
    if ":" not in raw:
        raise ValueError(f"Invalid --run format {raw!r}; expected RUN:CONDITION.")
    run_str, condition = raw.split(":", 1)
    run = int(run_str.strip())
    condition = condition.strip()
    if not condition:
        raise ValueError(f"Condition cannot be empty in --run {raw!r}.")
    return RunAssignment(run=run, condition=condition)


def parse_criteria_arg(raw: str) -> tuple[str, float]:
    """Parse 'COLUMN=VALUE' (e.g., 'Vo Max=44.1')."""
    if "=" not in raw:
        raise ValueError(f"Invalid --criteria format {raw!r}; expected COLUMN=VALUE.")
    name, val_str = raw.split("=", 1)
    return name.strip(), float(val_str.strip())


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Generate an Excel evaluation report from Oscilloscope Acquisition App files."
    )
    parser.add_argument(
        "folder",
        nargs="?",
        type=Path,
        help="Folder containing measurement_log.xlsx, acquisition_manifest.json, and screenshots.",
    )
    parser.add_argument("--log", type=Path, help="Explicit path to measurement log (.xlsx).")
    parser.add_argument(
        "--manifest", type=Path, help="Explicit path to acquisition manifest (.json)."
    )
    parser.add_argument(
        "--no-manifest", action="store_true", help="Skip reading manifest and screenshots."
    )
    parser.add_argument("--output", "-o", type=Path, help="Output Excel file path (.xlsx).")
    parser.add_argument("--vo", help="Oscilloscope channel for Vo (e.g., CH1).")
    parser.add_argument("--io", help="Oscilloscope channel for Io (e.g., CH2).")
    parser.add_argument(
        "--run",
        dest="runs",
        action="append",
        help="Run assignment in RUN:CONDITION format (repeatable).",
    )
    parser.add_argument(
        "--criteria",
        action="append",
        help="Judgment criteria in COLUMN=VALUE format (repeatable, optional).",
    )
    parser.add_argument(
        "--title",
        default=DEFAULT_REPORT_TITLE,
        help="Report title shown in the banner row.",
    )
    parser.add_argument(
        "--overwrite", action="store_true", help="Overwrite output file if it exists."
    )
    parser.add_argument(
        "--gui", action="store_true", help="Launch the desktop UI (Tkinter)."
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.gui:
        import report_generator_gui

        return report_generator_gui.main(initial_folder=args.folder)

    interactive = args.runs is None or args.vo is None or args.io is None

    if interactive:
        print("\n=== Oscilloscope Evaluation Report Generator ===\n")

    # 1. Resolve log & manifest paths
    if args.log is not None:
        log_path = args.log.expanduser().resolve()
        manifest_path: Path | None = (
            None
            if args.no_manifest
            else (
                args.manifest.expanduser().resolve()
                if args.manifest is not None
                else None
            )
        )
        if manifest_path is None and not args.no_manifest:
            sibling = log_path.parent / "acquisition_manifest.json"
            if sibling.is_file():
                manifest_path = sibling
    elif args.folder is not None:
        folder = args.folder.expanduser().resolve()
        log_path, discovered_manifest = discover_acquisition_files(folder)
        manifest_path = (
            None
            if args.no_manifest
            else (
                args.manifest.expanduser().resolve()
                if args.manifest is not None
                else discovered_manifest
            )
        )
    else:
        folder = ask_path("Acquisition folder path: ", must_be_dir=True)
        log_path, manifest_path = discover_acquisition_files(folder)
        print(f"Found measurement log: {log_path.name}")
        if manifest_path:
            print(f"Found manifest JSON:   {manifest_path.name}")
        else:
            print("No manifest JSON found (screenshots will be skipped).")

    if manifest_path is not None and (
        not manifest_path.is_file() or manifest_path.suffix.lower() != ".json"
    ):
        raise FileNotFoundError(f"Invalid manifest path: {manifest_path}")

    dataset = load_measurements(log_path)

    # 2. Resolve channel sources
    vo = (
        args.vo.strip().upper()
        if args.vo
        else ask_channel("Vo", dataset.channels, default="CH1")
    )
    io = (
        args.io.strip().upper()
        if args.io
        else ask_channel("Io", dataset.channels, default="CH2")
    )
    sources = {"vo": vo, "io": io}

    # 3. Resolve run assignments
    if args.runs:
        manifest_data = read_manifest(manifest_path)
        assignments = [parse_assignment_arg(item) for item in args.runs]
    else:
        suggested = detect_best_runs(dataset, sources)
        manifest_data = read_manifest(manifest_path)
        defaults = {run: condition_for_run(run, dataset, manifest_data) for run in dataset.runs}
        assignments = ask_assignments(dataset.runs, suggested_runs=suggested, conditions=defaults)

    # 4. Resolve judgment criteria (optional — blank leaves editable cells for Excel)
    criteria: dict[str, float | None] = {}
    if args.criteria:
        valid_headers = {c.header for c in COLUMNS if c.comparison is not None}
        for item in args.criteria:
            name, value = parse_criteria_arg(item)
            if name not in valid_headers:
                raise ValueError(
                    f"Unknown criteria column {name!r}. "
                    f"Valid choices: {', '.join(sorted(valid_headers))}"
                )
            criteria[name] = value
    elif interactive:
        print("\n=== Judgment Criteria (press Enter to leave blank for Excel input) ===")
        for col in COLUMNS:
            if col.comparison is None:
                continue
            limit_kind = "lower limit" if col.comparison == "lower" else "upper limit"
            criteria[col.header] = ask_optional_float(
                f"{col.header} {limit_kind} ({col.default_unit}): "
            )

    # 5. Resolve output path
    if args.output is not None:
        output_path = args.output.expanduser().resolve()
    elif interactive:
        default_out = log_path.with_name("evaluation_report.xlsx")
        raw_out = input(
            f"\nOutput Excel path [blank = {default_out.name} beside log]: "
        ).strip().strip('"').strip("'")
        output_path = Path(raw_out).expanduser().resolve() if raw_out else default_out
    else:
        output_path = log_path.with_name("evaluation_report.xlsx")

    overwrite = args.overwrite
    if interactive and output_path.exists() and not overwrite:
        ans = input(
            f"\n{output_path.name} already exists. Overwrite? [y/N]: "
        ).strip().lower()
        if ans == "y":
            overwrite = True
        else:
            print("Report generation cancelled.")
            return 0

    # 6. Confirm in interactive mode
    if interactive:
        print("\n=== Report Configuration ===")
        print(f"Measurement Log: {log_path}")
        print(f"Manifest JSON:   {manifest_path or '(skipped)'}")
        print(f"Vo Source: {vo}   |   Io Source: {io}")
        print("Run Associations:")
        for item in assignments:
            print(f"  Run {item.run} -> {item.condition}")
        print(f"Output: {output_path}")
        if input("\nGenerate report? [y/N]: ").strip().lower() != "y":
            print("Report generation cancelled.")
            return 0

    # 7. Generate report
    warnings = generate_report(
        log_path=log_path,
        output_path=output_path,
        sources=sources,
        assignments=assignments,
        criteria=criteria,
        manifest_path=manifest_path,
        overwrite=overwrite,
        title=args.title,
    )

    print("\n=== Report Generation Complete ===")
    print(f"Report created: {output_path}")
    print(f"Review notes:   {len(warnings)}")
    for warning in warnings:
        print(f" - {warning}")

    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (OSError, ValueError, KeyError, json.JSONDecodeError) as exc:
        print(f"\nError: {exc}", file=sys.stderr)
        raise SystemExit(1) from exc

# ============================================================
# DYNAMIC REPORT PATH (standalone GUI and future Acquiscope UI)
# ============================================================

def valid_measurement_count(dataset: MeasurementDataset, run: int) -> int:
    """Count distinct, usable numeric channel/measurement combinations."""
    return sum(
        1 for (r, _channel, _measurement), matches in dataset.records.items()
        if r == run and len(matches) == 1 and matches[0].status.upper() == "OK"
        and isinstance(matches[0].value, (int, float))
        and not isinstance(matches[0].value, bool)
        and math.isfinite(matches[0].value)
    )


def preview_measurement(dataset: MeasurementDataset, run: int,
                        column: DynamicReportColumn) -> tuple[int | float | None, str]:
    """Return the same usable numeric value and unit used by the Excel export."""
    value, unit = lookup_value(dataset, run, column.channel, column.measurement_type, [])
    if value is not None and not math.isfinite(value):
        return None, ""
    return value, unit


def preview_judgment(dataset: MeasurementDataset, assignments: list[RunAssignment],
                     column: DynamicReportColumn) -> str:
    """Preview judgment, or blank if no judgment or incomplete criteria."""
    if column.comparison is None:
        return ""
    if column.comparison == "upper" and column.upper_limit is None:
        return ""
    if column.comparison == "lower" and column.lower_limit is None:
        return ""
    if column.comparison == "range" and (column.lower_limit is None or column.upper_limit is None):
        return ""
    lower_limit = column.lower_limit
    upper_limit = column.upper_limit
    values = [preview_measurement(dataset, a.run, column)[0] for a in assignments]
    if not values or any(v is None for v in values):
        return "NG"
    numeric = [float(v) for v in values if v is not None]
    if column.comparison == "upper" and upper_limit is not None:
        ok = max(numeric) <= upper_limit
    elif column.comparison == "lower" and lower_limit is not None:
        ok = min(numeric) >= lower_limit
    elif column.comparison == "range" and lower_limit is not None and upper_limit is not None:
        ok = min(numeric) >= lower_limit and max(numeric) <= upper_limit
    else:
        raise ValueError(f"Invalid judgment: {column.comparison!r}")
    return "OK" if ok else "NG"


def discover_table_title_values(
    log_path: Path, manifest_path: Path | None = None,
) -> dict[str, list[str]]:
    """Collect distinct nonblank DUT, Temperature and Vin from saved run metadata."""
    values: dict[str, list[str]] = {"dut": [], "temperature": [], "vin": [], "phase": []}

    def collect(mapping: dict[str, Any]) -> None:
        for key, value in mapping.items():
            normalized = str(key).strip().lower().replace("_", "").replace(" ", "")
            if normalized in values and value is not None:
                text = str(value).strip()
                if text and text not in values[normalized]:
                    values[normalized].append(text)

    workbook = load_workbook(log_path, read_only=True, data_only=True)
    try:
        if "Run_Metadata" in workbook.sheetnames:
            rows = workbook["Run_Metadata"].iter_rows(values_only=True)
            headers = next(rows, None)
            if headers:
                for row in rows:
                    collect({str(k): v for k, v in zip(headers, row) if k is not None})
    finally:
        workbook.close()

    if manifest_path is not None and manifest_path.is_file():
        with manifest_path.open("r", encoding="utf-8") as file:
            payload = json.load(file)
        if isinstance(payload, dict):
            for event in payload.get("save_events", []):
                if not isinstance(event, dict):
                    continue
                collect(event)
                for field in ("metadata", "run_metadata"):
                    nested = event.get(field)
                    if isinstance(nested, dict):
                        collect(nested)
    return values


def format_table_title(
    number: str, dut: str, temperature: str, vin: str, phase: str, report_title: str,
) -> str:
    """Compose the printed title without empty placeholders or double spacing."""
    number = number.strip()
    if not number:
        raise ValueError("Table Number cannot be empty.")
    details = " ".join(part.strip() for part in (dut, temperature, vin, report_title) if part.strip())
    return f"Table {number}. {details}" if details else f"Table {number}."


def generate_dynamic_report(
    log_path: Path, output_path: Path, assignments: list[RunAssignment],
    columns: tuple[DynamicReportColumn, ...], manifest_path: Path | None = None,
    *, overwrite: bool = False, title: str = DEFAULT_REPORT_TITLE,
    include_screenshots: bool = True,
    table_number: str = "1",
    table_dut: str = "",
    table_temperature: str = "",
    table_vin: str = "",
    table_phase: str = "",
) -> list[str]:
    """Export the same ordered rows, columns, limits and judgments as the GUI preview."""
    if not assignments:
        raise ValueError("Select at least one Run.")
    if not columns:
        raise ValueError("Configure at least one measurement column.")
    if output_path.suffix.lower() != ".xlsx":
        raise ValueError("Output file must end in .xlsx.")
    if output_path.exists() and not overwrite:
        raise FileExistsError(f"Output already exists: {output_path}")
    dataset = load_measurements(log_path)
    manifest = read_manifest(manifest_path)
    validated = build_dynamic_columns(dataset, [
        (c.channel, c.measurement_type, c.header) for c in columns
    ])
    columns = configure_dynamic_judgments(validated, {
        c.header: (c.comparison, c.lower_limit, c.upper_limit) for c in columns
    })
    if any(a.run not in dataset.runs for a in assignments):
        raise ValueError("Selected Runs must exist in the measurement log.")
    if len({a.run for a in assignments}) != len(assignments):
        raise ValueError("Duplicate Run selection.")
    assignments = [RunAssignment(a.run, a.condition.strip() or condition_for_run(a.run, dataset, manifest))
                   for a in assignments]
    warnings: list[str] = []
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Evaluation Results"
    ws.sheet_view.showGridLines = False
    ncols = 2 + len(columns)
    navy, pale, yellow, result_bg = "17365D", "DCEAF7", "FFF4D6", "E9F1F7"
    edge = Side(style="thin", color="CBD5E1")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    cell = ws.cell(1, 1, title)
    cell.fill = PatternFill("solid", fgColor=navy)
    cell.font = Font(name="Aptos", size=15, bold=True, color="FFFFFF")
    cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 34
    # Keep the report title banner unchanged in row 1.
    # Row 2 intentionally has no instrument, log, or channel information.
    ws.row_dimensions[2].height = 7
    # Separate table title immediately above the table header (row 4).
    table_title = format_table_title(
        table_number, table_dut, table_temperature, table_vin, table_phase, title
    )
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=ncols)
    title_cell = ws.cell(3, 1, table_title)
    title_cell.font = Font(name="Aptos", size=11, bold=True, color=navy)
    title_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[3].height = 36
    headers = ["No.", "Evaluation Condition"] + [c.header for c in columns]
    for idx, header in enumerate(headers, 1):
        cell = ws.cell(4, idx, header)
        cell.fill = PatternFill("solid", fgColor=pale)
        cell.font = Font(name="Aptos", bold=True, color=navy)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=Side(style="medium", color=navy), left=edge, right=edge)
    ws.row_dimensions[4].height = 30
    for pos, assignment in enumerate(assignments, 1):
        row = 4 + pos
        ws.cell(row, 1, pos)
        ws.cell(row, 2, assignment.condition)
        for j, col in enumerate(columns, 3):
            value, unit = lookup_value(dataset, assignment.run, col.channel, col.measurement_type, warnings)
            if value is not None and not math.isfinite(value):
                warnings.append(f"Run {assignment.run}, {col.channel} {col.measurement_type}: nonfinite value")
                value = None
            cell = ws.cell(row, j, value)
            if value is not None:
                cell.number_format = build_number_format(value, unit)
            cell.alignment = Alignment(horizontal="right")
        for j in range(1, ncols + 1):
            cell = ws.cell(row, j)
            cell.font = Font(name="Aptos", size=10)
            cell.border = Border(bottom=edge, left=edge, right=edge)
            if pos % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="F6F9FC")
        ws.row_dimensions[row].height = 22
    last_data = 4 + len(assignments)
    lower_row, upper_row, judgment_row = last_data + 1, last_data + 2, last_data + 3
    for row, label, color in ((lower_row, "Lower limit", yellow),
                              (upper_row, "Upper limit", yellow),
                              (judgment_row, "Judgment", result_bg)):
        ws.cell(row, 2, label)
        for j in range(1, ncols + 1):
            cell = ws.cell(row, j)
            cell.fill = PatternFill("solid", fgColor=color)
            cell.border = Border(bottom=edge, left=edge, right=edge)
            cell.font = Font(name="Aptos", size=10, bold=True,
                             color="003399" if row != judgment_row else navy)
        ws.row_dimensions[row].height = 24
    for j, col in enumerate(columns, 3):
        letter = get_column_letter(j)
        if col.comparison in ("lower", "range") and col.lower_limit is not None:
            ws.cell(lower_row, j, col.lower_limit)
        if col.comparison in ("upper", "range") and col.upper_limit is not None:
            ws.cell(upper_row, j, col.upper_limit)
        if col.comparison is None:
            continue
        data_range = f"{letter}5:{letter}{last_data}"
        lo, hi = f"{letter}{lower_row}", f"{letter}{upper_row}"
        if col.comparison == "upper":
            blank = f'{hi}=""'
            check = f'MAX({data_range})<={hi}'
        elif col.comparison == "lower":
            blank = f'{lo}=""'
            check = f'MIN({data_range})>={lo}'
        else:
            blank = f'OR({lo}="",{hi}="")'
            check = f'AND(MIN({data_range})>={lo},MAX({data_range})<={hi})'
        formula = (f'=IF({blank},"",IF(COUNT({data_range})<>{len(assignments)},"NG",'
                   f'IF({check},"OK","NG")))')
        ws.cell(judgment_row, j, formula)
        target = f"{letter}{judgment_row}"
        for word, bg, fg in (("OK", "E2EFDA", "1F6F3D"), ("NG", "FCE4D6", "9C0006")):
            ws.conditional_formatting.add(target, CellIsRule(
                operator="equal", formula=[f'"{word}"'],
                fill=PatternFill("solid", fgColor=bg),
                font=Font(bold=True, color=fg)))
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 25
    for j in range(3, ncols + 1):
        ws.column_dimensions[get_column_letter(j)].width = 18
    ws.freeze_panes = None
    ws.print_title_rows = "4:4"
    for page_start in range(21, len(assignments) + 1, 20):
        ws.row_breaks.append(Break(id=4 + page_start - 1))
    ws.print_options.horizontalCentered = True
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.orientation = "landscape" if ncols > 7 else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins = PageMargins(left=.2, right=.2, top=.25, bottom=.25,
                                   header=.1, footer=.1)
    # Screenshots are on a separate worksheet, independent of table pagination.
    if include_screenshots and manifest_path is not None:
        shots = [
            (assignment, image_path)
            for assignment in assignments
            for image_path in manifest.screenshots_by_run.get(assignment.run, [])
        ]
        for assignment in assignments:
            if not manifest.screenshots_by_run.get(assignment.run):
                warnings.append(f"Run {assignment.run}: no screenshot associated in manifest")

        wave = wb.create_sheet("Evaluation Waveforms", 1)
        wave.sheet_view.showGridLines = False
        wave.freeze_panes = None
        wave.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        wave.page_setup.orientation = "portrait"
        wave.page_setup.paperSize = wave.PAPERSIZE_A4
        wave.page_setup.fitToWidth = 1
        wave.page_setup.fitToHeight = 0
        wave.page_margins = PageMargins(
            left=0.20, right=0.20, top=0.25, bottom=0.25,
            header=0.10, footer=0.10,
        )
        for col_num in range(1, 11):
            wave.column_dimensions[get_column_letter(col_num)].width = 11.5
        # Fixed layout: 2 images across, 4 rows per A4 page = 8 screenshots.
        # Each image fits within a reserved 11-row band (165 pt at 15 pt/row).
        # This prevents image anchors from crossing our explicit page breaks.
        images_per_page = 6
        groups_per_page = 3
        band_rows = 18
        page_rows = groups_per_page * band_rows
        for index, (assignment, path) in enumerate(shots):
            page_index, within_page = divmod(index, images_per_page)
            group_index, side = divmod(within_page, 2)
            image_row = 2 + page_index * page_rows + group_index * band_rows
            image_col = 1 if side == 0 else 6
            for row_num in range(image_row, image_row + band_rows):
                wave.row_dimensions[row_num].height = 15
            try:
                image = ExcelImage(str(path))
                scale = min(430 / image.width, 290 / image.height, 1.0)
                image.width = max(1, round(image.width * scale))
                image.height = max(1, round(image.height * scale))
                wave.add_image(image, f"{get_column_letter(image_col)}{image_row}")
                caption = wave.cell(
                    image_row + 15, image_col,
                    f"Fig {index + 1}. {assignment.condition}",
                )
                caption.font = Font(name="Aptos", size=9, bold=True, color=navy)
                caption.alignment = Alignment(horizontal="left")
            except (OSError, ValueError, TypeError) as exc:
                warnings.append(f"Could not embed {path.name}: {exc}")
        total_pages = max(1, math.ceil(len(shots) / images_per_page))
        for page in range(total_pages):
            first_row = 1 + page * page_rows
            wave.cell(first_row, 1, "Evaluation Waveforms").font = Font(
                name="Aptos", size=12, bold=True, color=navy,
            )
            if page > 0:
                wave.row_breaks.append(Break(id=first_row - 1))
        wave.print_area = f"A1:J{total_pages * page_rows}"

    ws.print_area = f"A1:{get_column_letter(ncols)}{judgment_row}"
    if warnings:
        notes = wb.create_sheet("Review Notes")
        notes.column_dimensions["A"].width = 110
        notes.cell(1, 1, "Review before using this report")
        for i, warning in enumerate(warnings, 2):
            notes.cell(i, 1, warning)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return warnings
