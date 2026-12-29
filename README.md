# Oscilloscope Evaluation Report Generator

<p align="center">
  <img
    src="assets/ui.png"
    alt="ReportGenerator UI"
    width="800"
  >
</p>

**Version: 0.1**  
Standalone desktop application for generating Excel evaluation reports from saved Acquiscope acquisition data.

The Report Generator reads acquisition files without modifying them. It is designed to remain usable independently, with possible future launch from Acquiscope.

## Requirements and installation

- Python 3.10 or newer (project development environment may use a newer version)
- `openpyxl`, `Pillow`, and `customtkinter`
- A saved Acquiscope acquisition folder containing `measurement_log.xlsx` with `Measurement_Log`; `acquisition_manifest.json` and screenshot images are used when available.

From your activated virtual environment:

```powershell
pip install -r requirements.txt
python report_generator_gui.py
```

If using the separate requirements file supplied with this project, run `pip install -r requirements_report_generator.txt` instead.

To open a specific acquisition folder at startup:

```powershell
python report_generator_gui.py "C:\Project\output"
```

## Desktop workflow (recommended)

1. **Load acquisition folder.** The application discovers the measurement log, optional manifest, Runs, channels, measurements, labels, and saved run metadata.
2. **Set Report Options.** Enter the Report Title and output path, and choose whether to include screenshots or overwrite an existing output.
3. **Configure the separate Table Title.** Enter a **Table No.** (default `1`). Choose **DUT**, **Temperature**, **Vin**, and **Phase** from editable dropdowns populated by the `Run_Metadata` worksheet and manifest save-event metadata. You can type custom values; empty values are omitted.
4. **Select Runs & Review Conditions.** Each Run has an inclusion checkbox, editable Evaluation Condition (initially taken from `Load/Condition` or manifest `metadata.load_condition`), count of valid measurements, and screenshot thumbnail when available. **Select complete data** selects Runs having at least one valid measurement and a screenshot. Click a Run row to highlight it and use **Up/Down** to reorder. Hover highlights the row separately from inclusion.
5. **Name channels.** Available channels are discovered from the entire log, independently of selected Runs. The latest nonempty Acquiscope channel label is suggested as the editable report name. The original CH identifier is retained for data lookup.
6. **Configure measurement columns.** Select a channel and one of its discovered measurement types. The default header is *Channel Report Name + Measurement*; it can be edited. Add, update, remove, or reorder columns. Clicking a preview measurement header loads its configuration.
7. **Configure judgment per column.** Choose **None**, **Upper limit (≤)**, **Lower limit (≥)**, or **Range** (inclusive at both ends). Criteria may be left blank for later Excel entry. Changing judgment type clears the previous limit inputs.
8. **Review the interactive table preview.** Selected Runs become rows; configured measurements become columns. The preview uses saved measurement values. It has vertical and horizontal scrolling, with Run number and Evaluation Condition fixed at the left of the preview.
9. **Generate Report.** The output is an `.xlsx` workbook with the configured columns, Run order, judgments, and optional screenshots.

The GUI uses CustomTkinter with a blue light theme and amber-accented dark theme. The initial appearance follows the Windows app theme; users can switch themes. The two workspaces use a draggable `tk.PanedWindow` divider with minimum widths of **550 px** for Select Runs and **750 px** for Configure Measurements. The window minimum size is **1350 × 640 px**.

## Excel workbook (version 0.1)

### `Evaluation Results`

- **Row 1:** The original **Report Title** in a navy banner, unchanged.
- **Row 2:** Blank spacing. Instrument, log filename, and channel details are intentionally omitted; a cover page is planned for a later release.
- **Row 3:** Separate **Table Title** in the format `Table [Number]. [DUT] [Temperature] [Vin] [Phase] [Report Title]`.
- **Row 4:** Dynamic column headers: `No.`, `Evaluation Condition`, then the user-selected measurement columns.
- **Rows 5 onward:** One row per selected Run, in user-defined order. Measurement values retain Excel numeric formatting and units.
- **Below the data:** `Lower limit`, `Upper limit`, and `Judgment` rows. Criteria can be edited in Excel; judgment formulas evaluate **OK/NG**, or stay blank if no criterion or judgment is configured. Missing required values produce NG when criteria are present.

Upper-limit judgment uses `MAX(values) <= upper`; lower-limit judgment uses `MIN(values) >= lower`; Range requires both inclusive bounds. Judgment criteria and result cells have distinct formatting. No frozen panes are used.

The measurement table uses A4 print settings, narrow margins, one-page width, repeated column headers, and manual breaks targeting at most **20 measurement rows per printed page**. Actual printer scaling may reduce the number of rows that fit.

### `Evaluation Waveforms`

When screenshots are included and a manifest is available, screenshots appear on their **own worksheet**, not below the measurement table. The fixed A4 portrait layout uses **2 screenshots per row and 6 per page**, with captions `Fig N. [Evaluation Condition]`. Images preserve aspect ratio and are limited to **430 × 290 px** in the current backend; captions are placed at `image_row + 15`. Explicit breaks separate screenshot pages. Verify Excel Print Preview with your printer before final printing.

### `Review Notes`

Created when necessary to list missing, duplicate, non-OK, or nonnumeric measurements, nonfinite values, missing screenshots, and image embedding errors.

## Legacy command-line mode

`report_generator.py` still contains the original fixed Vo/Io command-line workflow for backward compatibility. **It is not the dynamic GUI configuration interface.**

```powershell
python report_generator.py --help
python report_generator.py "C:\Project\output" --vo CH1 --io CH2 --run "1:Ready" --output "C:\Project\output\evaluation_report.xlsx"
```

Legacy flags include `--log`, `--manifest`, `--no-manifest`, `--vo`, `--io`, repeated `--run RUN:CONDITION`, repeated `--criteria COLUMN=VALUE`, `--title`, `--output`/`-o`, `--overwrite`, and `--gui`. For new dynamic reports, use `report_generator_gui.py`.

## Source files and design

- `report_generator.py`: log/manifest reading, channel discovery, dynamic column and judgment validation, preview helpers, Excel generation, and legacy CLI.
- `report_generator_gui.py`: standalone CustomTkinter UI, Run selection, column editor, live preview, themes, and output options.
- `requirements.txt` or `requirements_report_generator.txt`: dependencies, depending on the project package.

The reporting backend reads **saved acquisition files**, not the live oscilloscope state. This supports future Acquiscope integration through a **Generate Report** button while preserving standalone use.

## Testing

Recommended manual checks after changes:

1. Load a folder containing labeled and unlabeled Runs, multiple DUT/Temperature/Vin/Phase metadata values, and screenshots.
2. Confirm editable metadata dropdowns, channel labels, Run counts, and Evaluation Conditions.
3. Select Runs, add/reorder columns, and verify inclusive judgments and missing-value behavior in the preview.
4. Drag the divider fully left and right, confirming the 550 px and 750 px pane minimums. Resize the window and switch Light → Dark → Light, confirming selections, inputs, and divider behavior remain usable.
5. Generate the workbook; compare the preview with `Evaluation Results`, inspect the separate table title, and check `Evaluation Waveforms` in Excel Print Preview for image clipping.

If the repository includes automated tests, run:

```powershell
python -m unittest discover -s tests -v
```

## Version history

### 0.1 — Initial dynamic Report Generator release

- Standalone CustomTkinter GUI with Windows-aware light/dark themes.
- Automatic channel, measurement, label, and Run metadata discovery.
- Dynamic measurement columns, ordering, and per-column inclusive judgments.
- Interactive Run selection and measurement preview.
- Separate Report Title and metadata-driven Table Title, including optional Phase.
- Adjustable `tk.PanedWindow` workspaces with native minimum pane widths (550 px left, 750 px right).
- Separate Excel table and waveform worksheets, six screenshots per A4 page, and no frozen panes.
- Legacy fixed Vo/Io CLI retained for compatibility.

## Planned, not implemented in 0.1

- Cover page with oscilloscope, acquisition log, and channel information.
- Optional launch from Acquiscope while retaining standalone operation.
- Further print-layout refinements after physical print testing.
