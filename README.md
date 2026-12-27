# Oscilloscope Evaluation Report Generator

Generates formatted Excel evaluation reports (`.xlsx`) from an Oscilloscope Acquisition App folder containing:

- Measurement log workbook (`measurement_log.xlsx` with a `Measurement_Log` sheet, and optional `Metadata` sheet)
- Acquisition manifest JSON (`acquisition_manifest.json`)
- Oscilloscope screenshot images referenced by the manifest (`.png`, `.jpg`, `.jpeg`)

Original acquisition files are never modified.

## Installation

```bash
pip install -r requirements.txt
```

## Usage

### Desktop UI (Recommended)

```bash
python3 report_generator_gui.py
```

Or launch via the main script:

```bash
python3 report_generator.py --gui
```

You can also pass a folder path to open it automatically:

```bash
python3 report_generator_gui.py /path/to/output
```

In the UI you can:
1. Browse to the folder containing `measurement_log.xlsx`, `acquisition_manifest.json`, and screenshots.
2. Select `Vo` and `Io` source channels (live match counts update immediately).
3. Check the runs you want to include, type a custom name (**Evaluation Condition**) for each run, filter to matched runs, and reorder rows with `▲` / `▼`.
4. Optionally enter Judgment Criteria limits (or leave blank to input directly in Excel).
5. Click **Generate Report** to export the Excel workbook.

### Interactive CLI Mode

```bash
python3 report_generator.py
```

The tool will prompt for the acquisition folder path, automatically locate `measurement_log.xlsx` and `acquisition_manifest.json` (ignoring `~$` Excel temp files), suggest runs matching the configured `Vo`/`Io` measurements, accept optional judgment criteria (press **Enter** to leave blank and enter directly in Excel later), and generate the report.

### Scriptable CLI Mode

```bash
python3 report_generator.py /path/to/output \
  --vo CH1 \
  --io CH2 \
  --run 24:"test1" \
  --run 25:"test2" \
  --criteria "Vo Max=44.1" \
  --criteria "Vo Min=39.9" \
  --criteria "Io Max=1.3" \
  --criteria "Io Rated=0.36" \
  --output /path/to/evaluation_report.xlsx \
  --overwrite
```

Leave out any `--criteria` flags if you prefer to fill in judgment criteria directly inside Excel — the `Judgment Result` cells stay blank until a criterion is entered, then evaluate automatically.

### All Options

- `folder` — folder containing log, manifest JSON, and screenshots (auto-discovered)
- `--log PATH` — explicit path to measurement log workbook
- `--manifest PATH` — explicit path to acquisition manifest JSON
- `--no-manifest` — skip screenshot lookup and embedding
- `--vo CH` / `--io CH` — oscilloscope source channels (e.g., `CH1`, `CH2`)
- `--run RUN:CONDITION` — repeatable run-to-condition assignment
- `--criteria COLUMN=VALUE` — repeatable judgment limit (optional)
- `--title TEXT` — custom report banner title
- `--output, -o PATH` — destination `.xlsx` path (defaults to `evaluation_report.xlsx` beside the log)
- `--overwrite` — replace an existing output file

## Report Layout

1. **Header & Metadata**: Report title banner, `Vo`/`Io` source channels, instrument metadata from the `Metadata` sheet, and log filename.
2. **Evaluation Table**: One row per assigned run with measured values formatted with units (extreme sentinel values like `9.9E+37` are preserved and shown in scientific notation).
3. **Judgment Criteria**: Yellow editable input row directly beneath the table.
4. **Judgment Result**: Formula-driven `OK` / `NG` row directly beneath criteria, with conditional formatting (green for `OK`, red for `NG`):
   - Upper limits (`Vo Max`, `Io Max`, `Io Rated`): `=IF(C7="","",IF(COUNT(C5:C6)<>2,"NG",IF(MAX(C5:C6)<C7,"OK","NG")))`
   - Lower limit (`Vo Min`): `=IF(D7="","",IF(COUNT(D5:D6)<>2,"NG",IF(MIN(D5:D6)>D7,"OK","NG")))`
5. **Evaluation Waveforms**: Associated oscilloscope screenshots embedded two per row below the table with run condition captions.
6. **Review Notes** (created only if needed): Lists missing, duplicate, non-OK, or nonnumeric measurements and missing screenshot files.

## Customizing Columns

Edit the `COLUMNS` tuple near the top of `report_generator.py`. Each `ReportColumn` defines `(header, role, measurement_type, comparison, default_unit)` where `comparison` is `"upper"`, `"lower"`, or `None`.

## Tests

```bash
python3 -m unittest discover -s tests -v
```
