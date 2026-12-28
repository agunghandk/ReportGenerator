"""
Oscilloscope Evaluation Report Generator - Desktop UI

Tkinter/ttk desktop interface wrapping report_generator.py.

Workflow:
  1. Select the acquisition folder containing measurement_log.xlsx,
     acquisition_manifest.json, and oscilloscope screenshots.
  2. Choose Vo and Io oscilloscope source channels.
  3. Check which runs to include in the report, give each run a name
     (Evaluation Condition), and optionally reorder them.
  4. Optionally enter Judgment Criteria limits (or leave blank to fill in Excel).
  5. Click "Generate Report" to export the formatted Excel workbook.
"""

from __future__ import annotations

import os
import subprocess
import sys
import tkinter as tk
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Literal

import report_generator as rg

# ============================================================
# PURE STATE & VALIDATION HELPERS (testable without display)
# ============================================================


@dataclass(frozen=True)
class RunRowInfo:
    """Computed metadata for one run shown in the UI table."""

    run: int
    matched_count: int
    total_columns: int
    screenshot_names: tuple[str, ...]
    timestamp: str | None
    condition: str


@dataclass
class LoadedAcquisition:
    """Loaded folder, measurement log, and manifest state."""

    folder: Path
    log_path: Path
    manifest_path: Path | None
    dataset: rg.MeasurementDataset
    manifest: rg.ManifestData


def load_acquisition_folder(folder: Path) -> LoadedAcquisition:
    """Auto-discover and load measurement log + manifest from `folder`."""
    resolved = folder.expanduser().resolve()
    log_path, manifest_path = rg.discover_acquisition_files(resolved)
    dataset = rg.load_measurements(log_path)
    manifest = rg.read_manifest(manifest_path)
    return LoadedAcquisition(
        folder=log_path.parent,
        log_path=log_path,
        manifest_path=manifest_path,
        dataset=dataset,
        manifest=manifest,
    )


def build_run_rows(
    loaded: LoadedAcquisition,
    vo_channel: str,
    io_channel: str,
    columns: tuple[rg.ReportColumn, ...] = rg.COLUMNS,
) -> list[RunRowInfo]:
    """Compute match counts and screenshot names for every run in `loaded`."""
    sources = {"vo": vo_channel.strip().upper(), "io": io_channel.strip().upper()}
    rows: list[RunRowInfo] = []

    for run in loaded.dataset.runs:
        matched = sum(
            1
            for col in columns
            if (run, sources[col.role], col.measurement_type.casefold())
            in loaded.dataset.records
        )
        shots = tuple(p.name for p in loaded.manifest.screenshots_by_run.get(run, []))
        rows.append(
            RunRowInfo(
                run=run,
                matched_count=matched,
                total_columns=len(columns),
                screenshot_names=shots,
                timestamp=loaded.manifest.saved_at_by_run.get(run),
                condition=rg.condition_for_run(run, loaded.dataset, loaded.manifest),
            )
        )
    return rows


def collect_assignments(
    entries: list[tuple[int, bool, str]],
) -> list[rg.RunAssignment]:
    """
    Validate and build ordered RunAssignment list from UI rows.

    Each entry is (run_number, is_selected, condition_name).
    """
    assignments: list[rg.RunAssignment] = []
    for run, selected, raw_name in entries:
        if not selected:
            continue
        name = raw_name.strip()
        if not name:
            raise ValueError(f"Run {run} is selected but has no name.")
        assignments.append(rg.RunAssignment(run=run, condition=name))

    if not assignments:
        raise ValueError("Select at least one run to include in the report.")

    return assignments


def parse_criteria_inputs(
    raw_values: dict[str, str],
) -> dict[str, float | None]:
    """Parse optional numeric criteria strings from UI entry boxes."""
    parsed: dict[str, float | None] = {}
    for col_name, raw in raw_values.items():
        text = raw.strip()
        if not text:
            parsed[col_name] = None
            continue
        try:
            parsed[col_name] = float(text)
        except ValueError as exc:
            raise ValueError(
                f"Criteria for '{col_name}' must be a number (or blank), got {raw!r}."
            ) from exc
    return parsed


def open_file_externally(path: Path) -> None:
    """Open a generated file using the OS default application."""
    if sys.platform.startswith("win"):
        os.startfile(str(path))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


# ============================================================
# TKINTER UI ROW WIDGET STATE
# ============================================================


@dataclass
class RunRowState:
    """Live Tk variables backing one row in the run assignment table."""

    run: int
    selected: tk.BooleanVar
    name: tk.StringVar
    matched_count: int
    total_columns: int
    screenshot_label: str


# ============================================================
# MAIN APPLICATION WINDOW
# ============================================================


class ReportGeneratorApp:
    """Desktop GUI for generating Excel evaluation reports from an Oscilloscope Acquisition App."""

    def __init__(self, root: tk.Tk, initial_folder: Path | None = None) -> None:
        self.root = root
        self.root.title("Oscilloscope Evaluation Report Generator")

        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        win_w = min(1000, max(780, screen_w - 40))
        win_h = min(620, max(500, screen_h - 100))
        self.root.geometry(f"{win_w}x{win_h}")
        self.root.minsize(780, 480)

        self.loaded: LoadedAcquisition | None = None
        self.row_states: list[RunRowState] = []
        self._name_entries: dict[int, ttk.Entry] = {}

        # Variables
        self.folder_var = tk.StringVar(
            value=str(initial_folder) if initial_folder else ""
        )
        self.status_var = tk.StringVar(
            value="Select an acquisition folder to load runs and screenshots."
        )
        self.vo_var = tk.StringVar(value="CH1")
        self.io_var = tk.StringVar(value="CH2")
        self.title_var = tk.StringVar(value=rg.DEFAULT_REPORT_TITLE)
        self.output_var = tk.StringVar(value="")
        self.include_screenshots_var = tk.BooleanVar(value=True)
        self.overwrite_var = tk.BooleanVar(value=False)
        self.show_matched_only_var = tk.BooleanVar(value=False)
        self.criteria_vars: dict[str, tk.StringVar] = {
            col.header: tk.StringVar(value="")
            for col in rg.COLUMNS
            if col.comparison is not None
        }
        self.summary_var = tk.StringVar(value="Selected runs: 0")

        self._configure_styles()
        self._build_layout()

        if initial_folder and initial_folder.is_dir():
            self.load_folder()

    def _configure_styles(self) -> None:
        style = ttk.Style(self.root)
        available = style.theme_names()
        for theme in ("clam", "vista", "aqua", "default"):
            if theme in available:
                style.theme_use(theme)
                break

        style.configure("Header.TLabel", font=("Segoe UI", 12, "bold"), foreground="#17365D")
        style.configure("Section.TLabelframe.Label", font=("Segoe UI", 9, "bold"), foreground="#17365D")
        style.configure("Muted.TLabel", foreground="#526071", font=("Segoe UI", 9))
        style.configure("Good.TLabel", foreground="#1F6F3D", font=("Segoe UI", 9, "bold"))
        style.configure("Warn.TLabel", foreground="#9C0006", font=("Segoe UI", 9))
        style.configure("ColHead.TLabel", font=("Segoe UI", 9, "bold"), foreground="#17365D", background="#DCEAF7")
        style.configure("Compact.TButton", padding=(6, 2))
        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"), padding=(12, 4))

    def _build_layout(self) -> None:
        main = ttk.Frame(self.root, padding=(10, 6))
        main.pack(fill="both", expand=True)
        main.columnconfigure(0, weight=1)
        # Only Section 3 (row 3: runs list) expands/shrinks vertically so that
        # Section 4 (Criteria) and Footer (Generate Report) always stay visible.
        main.rowconfigure(3, weight=1)

        # --- Title (Row 0) ---
        ttk.Label(
            main, text="Oscilloscope Evaluation Report Generator", style="Header.TLabel"
        ).grid(row=0, column=0, sticky="w", pady=(0, 4))

        # --- 1. Folder Selection (Row 1) ---
        folder_box = ttk.LabelFrame(
            main,
            text="1. Acquisition Folder",
            padding=(8, 4),
            style="Section.TLabelframe",
        )
        folder_box.grid(row=1, column=0, sticky="ew", pady=(0, 5))

        row = ttk.Frame(folder_box)
        row.pack(fill="x")
        ttk.Label(row, text="Folder:").pack(side="left", padx=(0, 6))
        folder_entry = ttk.Entry(row, textvariable=self.folder_var)
        folder_entry.pack(side="left", fill="x", expand=True, padx=(0, 6))
        folder_entry.bind("<Return>", lambda _e: self.load_folder())
        ttk.Button(
            row, text="Browse...", style="Compact.TButton", command=self._browse_folder
        ).pack(side="left", padx=(0, 4))
        ttk.Button(
            row, text="Load", style="Compact.TButton", command=self.load_folder
        ).pack(side="left")

        self.status_label = ttk.Label(
            folder_box, textvariable=self.status_var, style="Muted.TLabel"
        )
        self.status_label.pack(anchor="w", pady=(3, 0))

        # --- 2. Channel & Report Options (Row 2) ---
        cfg_box = ttk.LabelFrame(
            main,
            text="2. Channel Mapping & Report",
            padding=(8, 4),
            style="Section.TLabelframe",
        )
        cfg_box.grid(row=2, column=0, sticky="ew", pady=(0, 5))

        cfg_top = ttk.Frame(cfg_box)
        cfg_top.pack(fill="x", pady=(0, 4))

        ttk.Label(cfg_top, text="Vo:").pack(side="left", padx=(0, 3))
        self.vo_combo = ttk.Combobox(
            cfg_top, textvariable=self.vo_var, state="readonly", width=7
        )
        self.vo_combo.pack(side="left", padx=(0, 12))
        self.vo_combo.bind("<<ComboboxSelected>>", lambda _e: self._refresh_matches())

        ttk.Label(cfg_top, text="Io:").pack(side="left", padx=(0, 3))
        self.io_combo = ttk.Combobox(
            cfg_top, textvariable=self.io_var, state="readonly", width=7
        )
        self.io_combo.pack(side="left", padx=(0, 14))
        self.io_combo.bind("<<ComboboxSelected>>", lambda _e: self._refresh_matches())

        ttk.Label(cfg_top, text="Report Title:").pack(side="left", padx=(0, 4))
        ttk.Entry(cfg_top, textvariable=self.title_var).pack(
            side="left", fill="x", expand=True
        )

        cfg_bot = ttk.Frame(cfg_box)
        cfg_bot.pack(fill="x")
        ttk.Label(cfg_bot, text="Output:").pack(side="left", padx=(0, 4))
        ttk.Entry(cfg_bot, textvariable=self.output_var).pack(
            side="left", fill="x", expand=True, padx=(0, 6)
        )
        ttk.Button(
            cfg_bot, text="Save As...", style="Compact.TButton", command=self._browse_output
        ).pack(side="left", padx=(0, 8))
        ttk.Checkbutton(
            cfg_bot, text="Include screenshots", variable=self.include_screenshots_var
        ).pack(side="left", padx=(0, 8))
        ttk.Checkbutton(
            cfg_bot, text="Overwrite", variable=self.overwrite_var
        ).pack(side="left")

        # --- 3. Run Assignments (Row 3, expandable) ---
        runs_box = ttk.LabelFrame(
            main,
            text="3. Select Runs & Review Conditions",
            padding=(8, 4),
            style="Section.TLabelframe",
        )
        runs_box.grid(row=3, column=0, sticky="nsew", pady=(0, 5))
        runs_box.columnconfigure(0, weight=1)
        runs_box.rowconfigure(1, weight=1)

        toolbar = ttk.Frame(runs_box)
        toolbar.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        ttk.Button(
            toolbar,
            text="Select Matched",
            style="Compact.TButton",
            command=self._select_matched,
        ).pack(side="left", padx=(0, 4))
        ttk.Button(
            toolbar,
            text="Select All",
            style="Compact.TButton",
            command=self._select_all,
        ).pack(side="left", padx=(0, 4))
        ttk.Button(
            toolbar,
            text="Clear Selection",
            style="Compact.TButton",
            command=self._clear_selection,
        ).pack(side="left", padx=(0, 12))
        ttk.Checkbutton(
            toolbar,
            text="Show only runs matching Vo/Io",
            variable=self.show_matched_only_var,
            command=self._render_run_rows,
        ).pack(side="left")
        ttk.Label(toolbar, textvariable=self.summary_var, style="Good.TLabel").pack(
            side="right"
        )

        # Scrollable table container (explicit modest height so Canvas never
        # pushes Criteria or Footer off 720p screens)
        table_container = ttk.Frame(runs_box, relief="solid", borderwidth=1)
        table_container.grid(row=1, column=0, sticky="nsew")

        self.canvas = tk.Canvas(
            table_container,
            highlightthickness=0,
            background="#FFFFFF",
            height=120,
        )
        scrollbar = ttk.Scrollbar(
            table_container, orient="vertical", command=self.canvas.yview
        )
        self.rows_frame = ttk.Frame(self.canvas)
        self.rows_frame.bind(
            "<Configure>",
            lambda _e: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self._canvas_window = self.canvas.create_window(
            (0, 0), window=self.rows_frame, anchor="nw"
        )
        self.canvas.bind(
            "<Configure>",
            lambda e: self.canvas.itemconfigure(self._canvas_window, width=e.width),
        )
        self.canvas.configure(yscrollcommand=scrollbar.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # Mouse wheel scrolling
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)
        self.canvas.bind_all("<Button-4>", lambda _e: self.canvas.yview_scroll(-1, "units"))
        self.canvas.bind_all("<Button-5>", lambda _e: self.canvas.yview_scroll(1, "units"))

        self._render_empty_runs_placeholder()

        # --- 4. Optional Judgment Criteria (Row 4) ---
        crit_box = ttk.LabelFrame(
            main,
            text="4. Judgment Criteria (Optional — leave blank to enter directly in Excel)",
            padding=(8, 4),
            style="Section.TLabelframe",
        )
        crit_box.grid(row=4, column=0, sticky="ew", pady=(0, 6))

        crit_grid = ttk.Frame(crit_box)
        crit_grid.pack(fill="x")
        col_pos = 0
        for col in rg.COLUMNS:
            if col.comparison is None:
                continue
            op = ">" if col.comparison == "lower" else "<"
            label_text = f"{col.header} ({op} {col.default_unit})"
            ttk.Label(crit_grid, text=label_text).grid(
                row=0, column=col_pos, sticky="w", padx=(0 if col_pos == 0 else 12, 4)
            )
            ttk.Entry(
                crit_grid, textvariable=self.criteria_vars[col.header], width=9
            ).grid(row=0, column=col_pos + 1, sticky="w")
            col_pos += 2

        # --- Footer / Generate (Row 5) ---
        footer = ttk.Frame(main)
        footer.grid(row=5, column=0, sticky="ew")
        self.generate_btn = ttk.Button(
            footer,
            text="Generate Report",
            style="Primary.TButton",
            command=self._generate,
            state="disabled",
        )
        self.generate_btn.pack(side="right", padx=(6, 0))
        ttk.Button(
            footer, text="Close", style="Compact.TButton", command=self.root.destroy
        ).pack(side="right")

    # --------------------------------------------------------
    # EVENT HANDLERS
    # --------------------------------------------------------

    def _on_mousewheel(self, event: tk.Event) -> None:
        if self.canvas.winfo_height() < self.rows_frame.winfo_reqheight():
            delta = -1 if event.delta > 0 else 1
            self.canvas.yview_scroll(delta, "units")

    def _browse_folder(self) -> None:
        initial = self.folder_var.get().strip() or str(Path.home())
        selected = filedialog.askdirectory(
            title="Select Acquisition Folder", initialdir=initial
        )
        if selected:
            self.folder_var.set(selected)
            self.load_folder()

    def _browse_output(self) -> None:
        current = Path(self.output_var.get()) if self.output_var.get().strip() else None
        initial_dir = str(current.parent) if current else str(Path.home())
        initial_file = current.name if current else "evaluation_report.xlsx"
        selected = filedialog.asksaveasfilename(
            title="Save Evaluation Report As",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
            initialdir=initial_dir,
            initialfile=initial_file,
        )
        if selected:
            self.output_var.set(selected)

    def load_folder(self) -> None:
        raw_folder = self.folder_var.get().strip().strip('"').strip("'")
        if not raw_folder:
            messagebox.showwarning("Missing Folder", "Please select an acquisition folder.")
            return

        try:
            loaded = load_acquisition_folder(Path(raw_folder))
        except (OSError, ValueError, TypeError, KeyError) as exc:
            self.loaded = None
            self.row_states = []
            self._render_empty_runs_placeholder()
            self.generate_btn.configure(state="disabled")
            self.status_var.set(f"Error: {exc}")
            self.status_label.configure(style="Warn.TLabel")
            messagebox.showerror("Could Not Load Folder", str(exc))
            return

        self.loaded = loaded
        if loaded.folder != Path(raw_folder).expanduser().resolve():
            self.folder_var.set(str(loaded.folder))
        channels = sorted(loaded.dataset.channels)
        self.vo_combo.configure(values=channels)
        self.io_combo.configure(values=channels)

        if "CH1" in channels:
            self.vo_var.set("CH1")
        elif channels:
            self.vo_var.set(channels[0])

        if "CH2" in channels:
            self.io_var.set("CH2")
        elif len(channels) > 1:
            self.io_var.set(channels[1])
        elif channels:
            self.io_var.set(channels[0])

        if not self.output_var.get().strip() or Path(
            self.output_var.get()
        ).name == "evaluation_report.xlsx":
            self.output_var.set(str(loaded.log_path.with_name("evaluation_report.xlsx")))

        # Populate status summary
        meta = loaded.dataset.metadata
        inst = " ".join(p for p in (meta.get("Maker", ""), meta.get("Model", "")) if p)
        manifest_info = (
            loaded.manifest_path.name if loaded.manifest_path else "none (no screenshots)"
        )
        status_parts = [
            f"Log: {loaded.log_path.name}",
            f"Manifest: {manifest_info}",
            f"Runs: {len(loaded.dataset.runs)}",
        ]
        if inst:
            status_parts.append(f"Instrument: {inst}")
        self.status_var.set("   |   ".join(status_parts))
        self.status_label.configure(style="Good.TLabel")

        self._build_initial_row_states()
        self._render_run_rows()
        self.generate_btn.configure(state="normal")

    def _build_initial_row_states(self) -> None:
        assert self.loaded is not None
        infos = build_run_rows(self.loaded, self.vo_var.get(), self.io_var.get())
        self.row_states = []
        for info in infos:
            shot_text = ", ".join(info.screenshot_names) if info.screenshot_names else "—"
            state = RunRowState(
                run=info.run,
                selected=tk.BooleanVar(value=False),
                name=tk.StringVar(value=info.condition),
                matched_count=info.matched_count,
                total_columns=info.total_columns,
                screenshot_label=shot_text,
            )
            state.selected.trace_add("write", lambda *_a: self._update_selected_count())
            self.row_states.append(state)
        self._update_selected_count()

    def _refresh_matches(self) -> None:
        """Update match counts when Vo or Io source channel changes."""
        if self.loaded is None:
            return
        info_map = {
            info.run: info
            for info in build_run_rows(self.loaded, self.vo_var.get(), self.io_var.get())
        }
        for state in self.row_states:
            info = info_map.get(state.run)
            if info:
                state.matched_count = info.matched_count
                state.total_columns = info.total_columns
        self._render_run_rows()

    def _render_empty_runs_placeholder(self) -> None:
        for child in self.rows_frame.winfo_children():
            child.destroy()
        ttk.Label(
            self.rows_frame,
            text="No folder loaded yet. Browse to your acquisition folder and click Load.",
            style="Muted.TLabel",
            padding=10,
        ).pack(anchor="center")

    def _render_run_rows(self) -> None:
        for child in self.rows_frame.winfo_children():
            child.destroy()
        self._name_entries.clear()

        if not self.row_states:
            self._render_empty_runs_placeholder()
            return

        # Configure grid columns
        self.rows_frame.columnconfigure(0, weight=0, minsize=58)   # Add
        self.rows_frame.columnconfigure(1, weight=0, minsize=62)   # Run
        self.rows_frame.columnconfigure(2, weight=2, minsize=220)  # Condition Name
        self.rows_frame.columnconfigure(3, weight=0, minsize=100)  # Matches
        self.rows_frame.columnconfigure(4, weight=1, minsize=160)  # Screenshot
        self.rows_frame.columnconfigure(5, weight=0, minsize=66)   # Order

        headers: list[tuple[str, Literal["center", "w"]]] = [
            ("Add", "center"),
            ("Run", "center"),
            ("Evaluation Condition (auto-filled, editable)", "w"),
            ("Values", "center"),
            ("Screenshot", "w"),
            ("Order", "center"),
        ]
        for col_idx, (text, anchor) in enumerate(headers):
            lbl = ttk.Label(
                self.rows_frame,
                text=text,
                style="ColHead.TLabel",
                anchor=anchor,
                padding=(6, 3),
            )
            lbl.grid(row=0, column=col_idx, sticky="ew")

        matched_only = self.show_matched_only_var.get()
        visible_indices = [
            idx
            for idx, st in enumerate(self.row_states)
            if (not matched_only) or st.matched_count > 0
        ]

        if not visible_indices:
            ttk.Label(
                self.rows_frame,
                text="No runs match the selected Vo/Io channels.",
                style="Muted.TLabel",
                padding=14,
            ).grid(row=1, column=0, columnspan=6)
            return

        for grid_row, state_idx in enumerate(visible_indices, start=1):
            st = self.row_states[state_idx]

            chk = ttk.Checkbutton(self.rows_frame, variable=st.selected)
            chk.grid(row=grid_row, column=0, pady=2)

            ttk.Label(self.rows_frame, text=f"Run {st.run}", anchor="center").grid(
                row=grid_row, column=1, padx=4, pady=2, sticky="ew"
            )

            name_entry = ttk.Entry(self.rows_frame, textvariable=st.name)
            name_entry.grid(row=grid_row, column=2, padx=6, pady=2, sticky="ew")
            # Auto-check row when user starts typing a name
            name_entry.bind(
                "<KeyRelease>",
                lambda _e, s=st: s.selected.set(True) if s.name.get().strip() else None,
            )
            self._name_entries[st.run] = name_entry

            match_text = f"{st.matched_count}/{st.total_columns}"
            if st.matched_count == st.total_columns:
                match_style = "Good.TLabel"
            elif st.matched_count == 0:
                match_style = "Muted.TLabel"
            else:
                match_style = "TLabel"
            ttk.Label(
                self.rows_frame, text=match_text, style=match_style, anchor="center"
            ).grid(row=grid_row, column=3, padx=4, pady=2, sticky="ew")

            ttk.Label(
                self.rows_frame,
                text=st.screenshot_label,
                style="Muted.TLabel" if st.screenshot_label == "—" else "TLabel",
                anchor="w",
            ).grid(row=grid_row, column=4, padx=6, pady=2, sticky="ew")

            order_frame = ttk.Frame(self.rows_frame)
            order_frame.grid(row=grid_row, column=5, padx=2, pady=1)
            prev_target = visible_indices[grid_row - 2] if grid_row > 1 else None
            next_target = (
                visible_indices[grid_row] if grid_row < len(visible_indices) else None
            )
            ttk.Button(
                order_frame,
                text="▲",
                width=2,
                command=lambda i=state_idx, t=prev_target: self._swap_rows(i, t),
                state="disabled" if prev_target is None else "normal",
            ).pack(side="left", padx=1)
            ttk.Button(
                order_frame,
                text="▼",
                width=2,
                command=lambda i=state_idx, t=next_target: self._swap_rows(i, t),
                state="disabled" if next_target is None else "normal",
            ).pack(side="left", padx=1)

        self._update_selected_count()

    def _swap_rows(self, index: int, target: int | None) -> None:
        if target is not None and 0 <= index < len(self.row_states) and 0 <= target < len(self.row_states):
            self.row_states[index], self.row_states[target] = (
                self.row_states[target],
                self.row_states[index],
            )
            self._render_run_rows()

    def _select_matched(self) -> None:
        if not self.row_states:
            return
        max_match = max(st.matched_count for st in self.row_states)
        if max_match == 0:
            messagebox.showinfo(
                "No Matching Runs",
                "No runs have measurements matching the selected Vo/Io channels.",
            )
            return
        for st in self.row_states:
            st.selected.set(st.matched_count == max_match)

    def _select_all(self) -> None:
        for st in self.row_states:
            st.selected.set(True)

    def _clear_selection(self) -> None:
        for st in self.row_states:
            st.selected.set(False)

    def _update_selected_count(self) -> None:
        count = sum(1 for st in self.row_states if st.selected.get())
        self.summary_var.set(f"Selected runs: {count}")

    def _generate(self) -> None:
        if self.loaded is None:
            messagebox.showwarning("No Folder Loaded", "Load an acquisition folder first.")
            return

        # 1. Validate run assignments
        raw_entries = [
            (st.run, st.selected.get(), st.name.get()) for st in self.row_states
        ]
        try:
            assignments = collect_assignments(raw_entries)
        except ValueError as exc:
            # Focus first selected row missing a name if applicable
            for st in self.row_states:
                if st.selected.get() and not st.name.get().strip():
                    entry = self._name_entries.get(st.run)
                    if entry is not None:
                        entry.focus_set()
                    break
            messagebox.showwarning("Incomplete Run Selection", str(exc))
            return

        # 2. Validate criteria
        raw_criteria = {k: v.get() for k, v in self.criteria_vars.items()}
        try:
            criteria = parse_criteria_inputs(raw_criteria)
        except ValueError as exc:
            messagebox.showwarning("Invalid Criteria", str(exc))
            return

        # 3. Validate output path & overwrite
        raw_out = self.output_var.get().strip().strip('"').strip("'")
        if not raw_out:
            output_path = self.loaded.log_path.with_name("evaluation_report.xlsx")
            self.output_var.set(str(output_path))
        else:
            output_path = Path(raw_out).expanduser().resolve()

        if output_path.suffix.lower() != ".xlsx":
            messagebox.showwarning(
                "Invalid Output Path", "Output file must have an .xlsx extension."
            )
            return

        overwrite = self.overwrite_var.get()
        if output_path.exists() and not overwrite:
            if messagebox.askyesno(
                "Overwrite Existing File?",
                f"{output_path.name} already exists.\n\nDo you want to overwrite it?",
            ):
                overwrite = True
            else:
                return

        manifest_path = (
            self.loaded.manifest_path if self.include_screenshots_var.get() else None
        )

        # 4. Generate workbook
        try:
            warnings = rg.generate_report(
                log_path=self.loaded.log_path,
                output_path=output_path,
                sources={"vo": self.vo_var.get(), "io": self.io_var.get()},
                assignments=assignments,
                criteria=criteria,
                manifest_path=manifest_path,
                overwrite=overwrite,
                title=self.title_var.get().strip() or rg.DEFAULT_REPORT_TITLE,
            )
        except (OSError, ValueError, TypeError, KeyError, RuntimeError) as exc:
            messagebox.showerror("Report Generation Failed", str(exc))
            return

        note_line = (
            f"\nReview notes: {len(warnings)} (see 'Review Notes' sheet)"
            if warnings
            else "\nReview notes: 0"
        )
        open_now = messagebox.askyesno(
            "Report Generated",
            f"Report saved successfully:\n{output_path}{note_line}\n\n"
            "Do you want to open it now?",
        )
        if open_now:
            try:
                open_file_externally(output_path)
            except OSError as exc:
                messagebox.showwarning(
                    "Could Not Open File",
                    f"Report was saved, but could not be opened automatically:\n{exc}",
                )


def main(initial_folder: Path | None = None) -> int:
    root = tk.Tk()
    ReportGeneratorApp(root, initial_folder=initial_folder)
    root.mainloop()
    return 0


if __name__ == "__main__":
    arg_folder = Path(sys.argv[1]).expanduser() if len(sys.argv) > 1 else None
    raise SystemExit(main(initial_folder=arg_folder))
