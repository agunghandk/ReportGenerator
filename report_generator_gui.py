"""Standalone CustomTkinter UI for dynamic Evaluation Reports Generator.

The ReportGeneratorApp can also be hosted in an existing Acquiscope window.
"""
from __future__ import annotations

import tkinter as tk
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import customtkinter as ctk
from PIL import Image

import report_generator as rg


def default_windows_theme() -> str:
    """Read the Windows app color preference, falling back to CTk detection."""
    import sys
    if sys.platform == "win32":
        try:
            import winreg
            with winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
            ) as key:
                value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
            return "Light" if int(value) else "Dark"
        except (OSError, ValueError, TypeError):
            pass
    return "Dark" if ctk.get_appearance_mode() == "Dark" else "Light"


@dataclass
class RunState:
    run: int
    selected: tk.BooleanVar
    condition: tk.StringVar


class ReportGeneratorApp(ctk.CTkFrame):
    """Single-window, resizeable report editor. No additional Tk root."""

    def __init__(self, master: tk.Misc, initial_folder: Path | None = None) -> None:
        super().__init__(master, fg_color="transparent")
        self.pack(fill="both", expand=True)
        self.dataset: rg.MeasurementDataset | None = None
        self.manifest = rg.read_manifest(None)
        self.log_path: Path | None = None
        self.manifest_path: Path | None = None
        self.available: list[rg.ChannelInfo] = []
        self.columns: list[rg.DynamicReportColumn] = []
        self.runs: list[RunState] = []
        self.selected_column: int | None = None
        self._thumbnail_refs: list[ctk.CTkImage] = []
        self._loading_editor = False
        self._header_auto = True
        self._setting_judgment = False
        self._run_row_widgets: dict[int, ctk.CTkFrame] = {}
        self._hover_run: int | None = None
        self._run_refresh_pending = False
        self.folder_var = tk.StringVar(value=str(initial_folder or ""))
        self.output_var = tk.StringVar()
        self.title_var = tk.StringVar(value=rg.DEFAULT_REPORT_TITLE)
        self.table_number_var = tk.StringVar(value="1")
        self.table_dut_var = tk.StringVar()
        self.table_temperature_var = tk.StringVar()
        self.table_vin_var = tk.StringVar()
        self.table_phase_var = tk.StringVar()
        self.screenshots_var = tk.BooleanVar(value=True)
        self.overwrite_var = tk.BooleanVar(value=False)
        self.theme_var = tk.StringVar(value=default_windows_theme())
        self.channel_var = tk.StringVar()
        self.measurement_var = tk.StringVar()
        self.header_var = tk.StringVar()
        self.judgment_var = tk.StringVar(value="None")
        self.lower_var = tk.StringVar()
        self.upper_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Load an Acquiscope acquisition folder.")
        self.footer_var = tk.StringVar(value="0 runs selected  |  0 report columns")
        ctk.set_appearance_mode(self.theme_var.get())
        self._palette()
        self._build()
        self._apply_theme()
        if initial_folder and initial_folder.is_dir():
            self.after(50, self.load_folder)

    def _palette(self) -> None:
        dark = self.theme_var.get() == "Dark"
        self.bg = "#1B1D21" if dark else "#F3F6FA"
        self.panel = "#25282E" if dark else "#FFFFFF"
        self.input_bg = "#17191D" if dark else "#FFFFFF"
        self.text = "#E8E9EC" if dark else "#1D2939"
        self.muted = "#A9ADB5" if dark else "#52647A"
        self.accent = "#E2A64C" if dark else "#1765B5"
        self.hover = "#B98332" if dark else "#12518F"
        self.soft = "#51402B" if dark else "#DDECFB"
        self.border = "#444850" if dark else "#CED8E4"

    def _button(self, parent: tk.Misc, text: str, command, primary: bool = False, width: int = 88):
        return ctk.CTkButton(parent, text=text, command=command, width=width, height=29,
                             corner_radius=5, fg_color=self.accent if primary else self.soft,
                             hover_color=self.hover, text_color="#101820" if primary and self.theme_var.get() == "Dark" else
                             ("#FFFFFF" if primary else self.text))

    def _entry(self, parent: tk.Misc, variable: tk.StringVar, width: int = 100):
        return ctk.CTkEntry(parent, textvariable=variable, width=width, height=29,
                            fg_color=self.input_bg, text_color=self.text,
                            border_color=self.border, corner_radius=5)

    def _label(self, parent: tk.Misc, text: str, bold: bool = False):
        return ctk.CTkLabel(parent, text=text, text_color=self.text,
                            font=("Segoe UI", 12, "bold" if bold else "normal"))

    def _section(self, parent: tk.Misc, title: str):
        box = ctk.CTkFrame(parent, fg_color=self.panel, border_color=self.border,
                           border_width=1, corner_radius=7)
        self._label(box, title, True).pack(anchor="w", padx=12, pady=(6, 3))
        return box

    def _build(self) -> None:
        self.configure(fg_color=self.bg)
        top = ctk.CTkFrame(self, fg_color="transparent")
        top.pack(fill="x", padx=10, pady=(6, 3))
        self._label(top, "Eval Re-Gen  |  Evaluation Report Generator", True).pack(side="left")
        ctk.CTkOptionMenu(top, values=["Light", "Dark"], variable=self.theme_var,
                          command=lambda _v: self._switch_theme(), width=92, height=27,
                          fg_color=self.accent, button_color=self.accent, text_color="#000000" if self.theme_var.get() == "Dark" else "#FFFFFF",
                          button_hover_color=self.hover).pack(side="right")
        self._label(top, "Theme:").pack(side="right", padx=8)
        folder = self._section(self, "1. Acquisition Folder")
        folder.pack(fill="x", padx=10, pady=3)
        line = ctk.CTkFrame(folder, fg_color="transparent")
        line.pack(fill="x", padx=10, pady=(0, 5))
        self._label(line, "Folder:").pack(side="left", padx=(0, 40))
        self._entry(line, self.folder_var).pack(side="left", fill="x", expand=True)
        self._button(line, "Browse", self._browse).pack(side="left", padx=5)
        self._button(line, "Load", self.load_folder, True).pack(side="left")
        ctk.CTkLabel(folder, textvariable=self.status_var, text_color=self.muted,
                     anchor="w", height=18).pack(fill="x", padx=12, pady=(0, 5))
        opts = self._section(self, "2. Report Options")
        opts.pack(fill="x", padx=10, pady=3)
        a = ctk.CTkFrame(opts, fg_color="transparent")
        a.pack(fill="x", padx=10, pady=2)
        self._label(a, "Report Title:").pack(side="left", padx=(0, 15))
        self._entry(a, self.title_var).pack(side="left", fill="x", expand=True)
        # Table title inputs are separate from the Report Title above.
        table_options = ctk.CTkFrame(opts, fg_color="transparent")
        table_options.pack(fill="x", padx=10, pady=2)
        self._label(table_options, "Table No.").pack(side="left", padx=(0, 27))
        self._entry(table_options, self.table_number_var, 65).pack(side="left", padx=(0, 12))
        self._label(table_options, "Table Name: ").pack(side="left", padx=(0, 10))
        self.table_combos: dict[str, ctk.CTkComboBox] = {}
        for field, label, variable, width in (
            ("dut", "DUT", self.table_dut_var, 120),
            ("temperature", "Temperature", self.table_temperature_var, 120),
            ("vin", "Vin", self.table_vin_var, 120),
            ("phase", "Phase", self.table_phase_var, 120),
        ):
            self._label(table_options, label).pack(side="left", padx=(0, 4))
            combo = ctk.CTkComboBox(
                table_options, values=[""], variable=variable, width=width,
                height=29, fg_color=self.input_bg, text_color=self.text,
                border_color=self.border, button_color=self.accent,
                button_hover_color=self.hover,
                dropdown_fg_color=self.panel, dropdown_text_color=self.text,
            )
            combo.pack(side="left", padx=(0, 12))
            self.table_combos[field] = combo

        b = ctk.CTkFrame(opts, fg_color="transparent")
        b.pack(fill="x", padx=10, pady=(2, 6))
        self._label(b, "Output:").pack(side="left", padx=(0, 37))
        self._entry(b, self.output_var).pack(side="left", fill="x", expand=True)
        self._button(b, "Save As...", self._save_as).pack(side="left", padx=5)
        ctk.CTkCheckBox(b, text="Screenshots", variable=self.screenshots_var, width=105,
                        fg_color=self.accent, text_color=self.text).pack(side="left", padx=5)
        ctk.CTkCheckBox(b, text="Overwrite", variable=self.overwrite_var, width=90,
                        fg_color=self.accent, text_color=self.text).pack(side="left", padx=5)
        # Reserve the bottom action bar BEFORE the expanding panes.
        # Otherwise the panes may consume all vertical space and hide Generate.
        foot = ctk.CTkFrame(self, fg_color="transparent", height=42)
        foot.pack(side="bottom", fill="x", padx=10, pady=(2, 8))
        foot.pack_propagate(False)
        ctk.CTkLabel(foot, textvariable=self.footer_var, text_color=self.muted).pack(side="left")
        self._button(foot, "Generate Report", self.generate, True, 140).pack(side="right", padx=(6, 0))
        self._button(foot, "Close", self.winfo_toplevel().destroy).pack(side="right")
        # Adjustable panels with native minimum widths
        self.panes = tk.PanedWindow(
            self,
            orient=tk.HORIZONTAL,
            sashwidth=8,
            sashrelief=tk.FLAT,
            bg=self.border,
            bd=0,
            relief=tk.FLAT,
            showhandle=False,
            opaqueresize=True,
        )

        self.panes.pack(
            fill="both",
            expand=True,
            padx=10,
            pady=4,
        )

        self.left = self._section(
            self.panes,
            "3. Select Runs & Review Conditions",
        )

        self.right = self._section(
            self.panes,
            "4. Configure Measurements & Preview",
        )

        # Minimum widths enforced by Tkinter
        self.panes.add(
            self.left,
            minsize=550,
            stretch="always",
        )

        self.panes.add(
            self.right,
            minsize=750,
            stretch="always",
        )

        self._build_runs()
        self._build_config()


    def _build_runs(self) -> None:
        tools = ctk.CTkFrame(self.left, fg_color="transparent")
        tools.pack(fill="x", padx=8, pady=3)
        self._button(tools, "Select complete data", self.select_complete, width=135).pack(side="left", padx=2)
        self._button(tools, "Select all", lambda: self._select_all(True), width=70).pack(side="left", padx=2)
        self._button(tools, "Clear", lambda: self._select_all(False), width=60).pack(side="left", padx=2)
        ctk.CTkLabel(self.left, text="Complete = valid measurement(s) and screenshot(s).",
                     text_color=self.muted, height=20).pack(anchor="w", padx=12)
        header = ctk.CTkFrame(self.left, fg_color=self.soft, height=27)
        header.pack(fill="x", padx=7)
        for text, width in (("Add", 38), ("Run", 45), ("Evaluation Condition", 145),
                            ("Values", 48), ("Screenshot", 135)):
            self._label(header, text, True).pack(side="left", padx=3)
        self.run_scroll = ctk.CTkScrollableFrame(self.left, fg_color="transparent")
        self.run_scroll.pack(fill="both", expand=True, padx=7, pady=2)
        order = ctk.CTkFrame(self.left, fg_color="transparent")
        order.pack(fill="x", padx=8, pady=6)
        self._button(order, "Up", lambda: self._move_run(-1), width=58).pack(side="left", padx=3)
        self._button(order, "Down", lambda: self._move_run(1), width=65).pack(side="left", padx=3)
        self.run_choice = tk.IntVar(value=-1)

    def _build_config(self) -> None:
        self._label(self.right, "A. Channel naming", True).pack(anchor="w", padx=10)
        # Fixed-height viewport: scrolling never pushes the column editor down.
        channel_viewport = ctk.CTkFrame(self.right, fg_color="transparent", height=110)
        channel_viewport.pack(fill="x", padx=9, pady=2)
        channel_viewport.pack_propagate(False)
        self.channel_scroll = ctk.CTkScrollableFrame(
            channel_viewport, height=100, fg_color="transparent")
        self.channel_scroll.pack(fill="both", expand=True)
        self.channel_names: dict[str, tk.StringVar] = {}
        self._label(self.right, "B. Report column editor", True).pack(anchor="w", padx=10, pady=(4, 1))
        edit1 = ctk.CTkFrame(self.right, fg_color="transparent")
        edit1.pack(fill="x", padx=10, pady=2)
        self._label(edit1, "Channel").pack(side="left", padx=(0, 8))
        self.channel_menu = ctk.CTkOptionMenu(edit1, values=["Load folder"], variable=self.channel_var,
                                               command=lambda _v: self._channel_changed(), width=125,
                                               fg_color=self.accent, button_color=self.accent, 
                                               text_color="#000000" if self.theme_var.get() == "Dark" else "#FFFFFF",)
        self.channel_menu.pack(side="left", padx=5)
        self._label(edit1, "Measurement").pack(side="left")
        self.measure_menu = ctk.CTkOptionMenu(edit1, values=["-"], variable=self.measurement_var,
                                               width=125, command=lambda _v: self._suggest_header(),
                                               fg_color=self.accent, button_color=self.accent, 
                                               text_color="#000000" if self.theme_var.get() == "Dark" else "#FFFFFF",)
        self.measure_menu.pack(side="left", padx=5)
        self._label(edit1, "Header").pack(side="left")
        header_entry = self._entry(edit1, self.header_var, 125)
        header_entry.pack(side="left", fill="x", expand=True, padx=4)
        header_entry.bind("<KeyRelease>", lambda _e: self._mark_custom_header())
        edit2 = ctk.CTkFrame(self.right, fg_color="transparent")
        edit2.pack(fill="x", padx=10, pady=2)
        self._label(edit2, "Judgment").pack(side="left")
        self.judgment_menu = ctk.CTkOptionMenu(edit2, values=["None", "Upper limit (≤)", "Lower limit (≥)", "Range"],
                                                variable=self.judgment_var, command=lambda _v: self._judgment_changed(),
                                                width=125, fg_color=self.accent, button_color=self.accent, 
                                                text_color="#000000" if self.theme_var.get() == "Dark" else "#FFFFFF",)
        self.judgment_menu.pack(side="left", padx=5)
        self._label(edit2, "Lower").pack(side="left", padx=(0, 40))
        self.lower_entry = self._entry(edit2, self.lower_var, 125)
        self.lower_entry.pack(side="left", padx=4)
        self._label(edit2, "Upper").pack(side="left", padx=(0, 8))
        self.upper_entry = self._entry(edit2, self.upper_var, 125)
        self.upper_entry.pack(side="left", padx=4)
        self._button(edit2, "Add", self.add_column, width=55).pack(side="left", padx=3)
        self._button(edit2, "Update", self.update_column, width=70).pack(side="left", padx=3)
        self._limits_state()
        preview_bar = ctk.CTkFrame(self.right, fg_color="transparent")
        preview_bar.pack(fill="x", padx=10, pady=(8, 3))
        self._label(preview_bar, "C. Report table preview", True).pack(side="left")
        self._button(preview_bar, "Remove", self.remove_column, width=67).pack(side="right", padx=2)
        self._button(preview_bar, "Right", lambda: self.move_column(1), width=57).pack(side="right", padx=2)
        self._button(preview_bar, "Left", lambda: self.move_column(-1), width=53).pack(side="right", padx=2)
        ctk.CTkLabel(self.right, text="Click a measurement header to edit. Preview uses selected Runs.",
                     text_color=self.muted, height=18).pack(anchor="w", padx=12)
        # Two synchronized treeviews keep No. and Condition visible while horizontal
        # scrolling affects only dynamic measurement columns.
        area = ctk.CTkFrame(self.right, fg_color="transparent")
        area.pack(fill="both", expand=True, padx=10, pady=4)
        area.rowconfigure(0, weight=1)
        area.columnconfigure(1, weight=1)
        self.fixed_tree = ttk.Treeview(area, columns=("no", "condition"), show="headings", selectmode="browse")
        self.fixed_tree.heading("no", text="No.")
        self.fixed_tree.heading("condition", text="Evaluation Condition")
        self.fixed_tree.column("no", width=44, minwidth=44, stretch=False)
        self.fixed_tree.column("condition", width=145, minwidth=100, stretch=False)
        self.fixed_tree.grid(row=0, column=0, sticky="nsew")
        self.data_tree = ttk.Treeview(area, show="headings", selectmode="browse")
        self.data_tree.grid(row=0, column=1, sticky="nsew")
        yscroll = ttk.Scrollbar(area, orient="vertical", command=self._preview_yview)
        yscroll.grid(row=0, column=2, sticky="ns")
        xscroll = ttk.Scrollbar(area, orient="horizontal", command=self.data_tree.xview)
        xscroll.grid(row=1, column=1, sticky="ew")
        self.data_tree.configure(xscrollcommand=xscroll.set, yscrollcommand=lambda a,b: yscroll.set(a,b))
        self.fixed_tree.configure(yscrollcommand=lambda a,b: yscroll.set(a,b))
        for tree in (self.fixed_tree, self.data_tree):
            tree.bind("<MouseWheel>", self._preview_wheel)
            tree.bind("<Button-4>", lambda e: self._preview_yview("scroll", -1, "units"))
            tree.bind("<Button-5>", lambda e: self._preview_yview("scroll", 1, "units"))
        self.data_tree.bind("<ButtonRelease-1>", self._click_preview_header)
        self.data_tree.bind("<KeyRelease>", self._sync_preview_selection)
        self.fixed_tree.bind("<ButtonRelease-1>", self._sync_preview_selection)

    def _preview_yview(self, *args) -> None:
        self.fixed_tree.yview(*args)
        self.data_tree.yview(*args)

    def _preview_wheel(self, event: tk.Event) -> str:
        self._preview_yview("scroll", -1 if event.delta > 0 else 1, "units")
        return "break"

    def _sync_preview_selection(self, _event=None) -> None:
        # Selection is informational; both views show the same row order.
        pass

    def _switch_theme(self) -> None:
        """Recreate theme-dependent widgets, avoiding mixed old/new colors.

        Acquisition data, selections, column configuration and entry variables
        are preserved; only the widget hierarchy is rebuilt.
        """
        current_run = self.run_choice.get()
        previous_names = self.channel_names.copy()
        previous_channel = self.channel_var.get()
        previous_measurement = self.measurement_var.get()
        previous_title_choices = {
            field: combo.cget("values") for field, combo in self.table_combos.items()
        }
        self._palette()
        ctk.set_appearance_mode(self.theme_var.get())
        for child in self.winfo_children():
            child.destroy()
        self._run_row_widgets.clear()
        self._build()
        for field, values in previous_title_choices.items():
            self.table_combos[field].configure(values=values)
        self.channel_names = previous_names
        self.run_choice.set(current_run)
        if self.dataset is not None:
            self._render_channels()
            channels = [info.channel for info in self.available]
            self.channel_menu.configure(values=channels or ["-"])
            self.channel_var.set(previous_channel if previous_channel in channels else (channels[0] if channels else "-"))
            self._update_measurement_menu()
            info = next((c for c in self.available if c.channel == self.channel_var.get()), None)
            if info and previous_measurement in info.measurement_types:
                self.measurement_var.set(previous_measurement)
            self._render_runs()
        self._apply_theme()

    def _apply_theme(self) -> None:
        """Style native ttk components consistently with the CTk palette."""
        self.configure(fg_color=self.bg)
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Treeview", background=self.panel, foreground=self.text,
                        fieldbackground=self.panel, borderwidth=0, rowheight=28)
        style.configure("Treeview.Heading", background=self.soft, foreground=self.text,
                        relief="flat", borderwidth=0,
                        font=("Segoe UI", 10, "bold"))
        style.map("Treeview", background=[("selected", self.soft)],
                  foreground=[("selected", self.text)])
        style.configure("TPanedwindow", background=self.border)
        style.configure("Sash", background=self.border)
        for orientation in ("Vertical", "Horizontal"):
            style.configure(f"{orientation}.TScrollbar", background=self.soft,
                            troughcolor=self.panel, bordercolor=self.border,
                            arrowcolor=self.text, relief="flat")
            style.map(f"{orientation}.TScrollbar", background=[("active", self.accent)])
        for run in self._run_row_widgets:
            self._paint_run(run)
        self._refresh_preview()

    def _browse(self) -> None:
        path = filedialog.askdirectory(parent=self.winfo_toplevel())
        if path:
            self.folder_var.set(path)
            self.load_folder()

    def _save_as(self) -> None:
        path = filedialog.asksaveasfilename(parent=self.winfo_toplevel(), defaultextension=".xlsx",
                                            filetypes=[("Excel workbook", "*.xlsx")])
        if path:
            self.output_var.set(path)

    def load_folder(self) -> None:
        try:
            folder = Path(self.folder_var.get().strip().strip('"')).expanduser().resolve()
            log, manifest_path = rg.discover_acquisition_files(folder)
            dataset = rg.load_measurements(log)
            manifest = rg.read_manifest(manifest_path)
        except (OSError, ValueError, TypeError, KeyError) as exc:
            messagebox.showerror("Load acquisition", str(exc), parent=self.winfo_toplevel())
            return
        self.log_path, self.manifest_path = log, manifest_path
        self.dataset, self.manifest = dataset, manifest
        try:
            choices = rg.discover_table_title_values(log, manifest_path)
        except (OSError, ValueError, TypeError, KeyError) as exc:
            messagebox.showwarning("Title metadata", str(exc), parent=self.winfo_toplevel())
            choices = {"dut": [], "temperature": [], "vin": []}
        for field, variable in (
            ("dut", self.table_dut_var),
            ("temperature", self.table_temperature_var),
            ("vin", self.table_vin_var),
            ("phase", self.table_phase_var),
        ):
            found = choices[field]
            self.table_combos[field].configure(values=found or [""])
            variable.set(found[-1] if found else "")

        self.available = rg.discover_channels(dataset)
        self.columns.clear()
        self.selected_column = None
        self.runs = [RunState(r, tk.BooleanVar(value=False),
                              tk.StringVar(value=rg.condition_for_run(r, dataset, manifest)))
                     for r in dataset.runs]
        for state in self.runs:
            state.selected.trace_add("write", lambda *_: self._schedule_run_refresh())
            state.condition.trace_add("write", lambda *_: self._schedule_run_refresh())
        self.channel_names = {info.channel: tk.StringVar(value=info.report_name) for info in self.available}
        for var in self.channel_names.values():
            var.trace_add("write", lambda *_: (self._suggest_header(), self._refresh_preview()))
        self._render_channels()
        choices = [info.channel for info in self.available]
        self.channel_menu.configure(values=choices or ["-"])
        self.channel_var.set(choices[0] if choices else "-")
        self._update_measurement_menu()
        self._header_auto = True
        self._suggest_header()
        self.run_choice.set(-1)
        self._render_runs()
        self._refresh_preview()
        self.status_var.set(f"{log.name}  |  {manifest_path.name if manifest_path else 'No manifest'}  |  {len(dataset.runs)} Runs")
        self.output_var.set(str(log.with_name("evaluation_report.xlsx")))
        self.folder_var.set(str(log.parent))

    def _render_channels(self) -> None:
        for child in self.channel_scroll.winfo_children():
            child.destroy()
        headings = ("Channel", "Acquiscope label", "Report name (editable)")
        for j, heading in enumerate(headings):
            self._label(self.channel_scroll, heading, True).grid(row=0, column=j, sticky="w", padx=6)
        self.channel_scroll.grid_columnconfigure(2, weight=1)
        for i, info in enumerate(self.available, 1):
            self._label(self.channel_scroll, info.channel).grid(row=i, column=0, sticky="w", padx=6)
            self._label(self.channel_scroll, info.label or "-").grid(row=i, column=1, sticky="w", padx=6)
            self._entry(self.channel_scroll, self.channel_names[info.channel]).grid(
                row=i, column=2, sticky="ew", padx=6, pady=2)

    def _schedule_run_refresh(self) -> None:
        if not self._run_refresh_pending:
            self._run_refresh_pending = True
            self.after_idle(self._run_refresh)

    def _run_refresh(self) -> None:
        self._run_refresh_pending = False
        self._refresh_preview()

    def _run_colors(self) -> tuple[str, str]:
        if self.theme_var.get() == "Dark":
            return "#59452A", "#A07134"
        return "#D0E6FA", "#88BFF0"

    def _paint_run(self, run: int) -> None:
        row = self._run_row_widgets.get(run)
        if row is None:
            return
        selected_color, hover_color = self._run_colors()
        selected = self.run_choice.get() == run
        hovering = self._hover_run == run
        row.configure(fg_color=hover_color if hovering else selected_color if selected else self.panel,
                      border_width=2 if selected else 0,
                      border_color=self.accent)

    def _choose_run(self, run: int) -> None:
        previous = self.run_choice.get()
        self.run_choice.set(run)
        self._paint_run(previous)
        self._paint_run(run)

    def _hover_run_row(self, run: int) -> None:
        previous = self._hover_run
        self._hover_run = run
        if previous is not None and previous != run:
            self._paint_run(previous)
        self._paint_run(run)

    def _leave_run_row(self, run: int) -> None:
        row = self._run_row_widgets.get(run)
        if row is None:
            return
        # Moving between children of the same row must not clear its hover.
        x, y = row.winfo_pointerxy()
        if (row.winfo_rootx() <= x < row.winfo_rootx() + row.winfo_width()
                and row.winfo_rooty() <= y < row.winfo_rooty() + row.winfo_height()):
            return
        if self._hover_run == run:
            self._hover_run = None
            self._paint_run(run)

    def _render_runs(self) -> None:
        for child in self.run_scroll.winfo_children():
            child.destroy()
        self._thumbnail_refs.clear()
        self._run_row_widgets.clear()
        self._hover_run = None
        for state in self.runs:
            row = ctk.CTkFrame(self.run_scroll, fg_color=self.panel, height=64,
                               corner_radius=5)
            row.pack(fill="x", pady=2)
            self._run_row_widgets[state.run] = row
            ctk.CTkCheckBox(row, text="", variable=state.selected, width=24,
                            fg_color=self.accent).pack(side="left", padx=4)
            self._label(row, f"{state.run}").pack(side="left", padx=3)
            self._entry(row, state.condition, 105).pack(
                side="left",
                fill="x",
                expand=True,
                padx=3,
            )
            count = rg.valid_measurement_count(self.dataset, state.run) if self.dataset else 0
            self._label(row, str(count)).pack(side="left", padx=5)
            shots = self.manifest.screenshots_by_run.get(state.run, [])
            if shots:
                try:
                    with Image.open(shots[0]) as img:
                        thumb = ctk.CTkImage(light_image=img.copy(), dark_image=img.copy(), size=(80, 46))
                    self._thumbnail_refs.append(thumb)
                    ctk.CTkLabel(row, text="", image=thumb, width=80).pack(side="left", padx=3)
                except (OSError, ValueError):
                    self._label(row, "Image unavailable").pack(side="left")
                ctk.CTkLabel(row, text=shots[0].name, text_color=self.muted,
                             font=("Segoe UI", 10)).pack(side="left", padx=2)
            else:
                self._label(row, "-").pack(side="left", padx=8)
            # Clicking anywhere in the row selects the Run for Up / Down.
            # Bind children too, without blocking checkbox toggles or entry editing.
            for widget in (row, *row.winfo_children()):
                widget.bind(
                    "<Button-1>",
                    lambda _e, r=state.run: self._choose_run(r),
                    add=True,
                )

                widget.bind(
                    "<Enter>",
                    lambda _e, r=state.run: self._hover_run_row(r),
                    add=True,
                )

                widget.bind(
                    "<Leave>",
                    lambda _e, r=state.run: self.after_idle(
                        lambda: self._leave_run_row(r)
                    ),
                    add=True,
                )
            self._paint_run(state.run)

    def select_complete(self) -> None:
        if self.dataset is None:
            return
        for state in self.runs:
            has_value = rg.valid_measurement_count(self.dataset, state.run) > 0
            has_shot = bool(self.manifest.screenshots_by_run.get(state.run))
            state.selected.set(has_value and has_shot)

    def _select_all(self, selected: bool) -> None:
        for state in self.runs:
            state.selected.set(selected)

    def _move_run(self, direction: int) -> None:
        if not self.runs:
            return
        target_run = self.run_choice.get()
        if target_run < 0:
            chosen = next((s.run for s in self.runs if s.selected.get()), self.runs[0].run)
            target_run = chosen
        idx = next((i for i, s in enumerate(self.runs) if s.run == target_run), -1)
        nxt = idx + direction
        if idx < 0 or not 0 <= nxt < len(self.runs):
            return
        self.runs[idx], self.runs[nxt] = self.runs[nxt], self.runs[idx]
        self.run_choice.set(target_run)
        self._render_runs()
        self._refresh_preview()

    def _mark_custom_header(self) -> None:
        self._header_auto = False

    def _suggest_header(self) -> None:
        if not self._header_auto:
            return
        channel = self.channel_var.get()
        measurement = self.measurement_var.get()
        if channel in self.channel_names and measurement and measurement != "-":
            name = self.channel_names[channel].get().strip() or channel
            self.header_var.set(f"{name} {measurement.title()}")

    def _channel_changed(self) -> None:
        self._update_measurement_menu()
        self._suggest_header()

    def _update_measurement_menu(self) -> None:
        channel = self.channel_var.get()
        info = next((c for c in self.available if c.channel == channel), None)
        choices = list(info.measurement_types) if info else []
        self.measure_menu.configure(values=choices or ["-"])
        self.measurement_var.set(choices[0] if choices else "-")

    def _judgment_changed(self) -> None:
        # Clear stale criteria whenever the user changes judgment type.
        if not self._setting_judgment:
            self.lower_var.set("")
            self.upper_var.set("")
        self._limits_state()

    def _limits_state(self) -> None:
        choice = self.judgment_var.get()
        self.lower_entry.configure(state="normal" if choice in ("Lower limit (≥)", "Range") else "disabled")
        self.upper_entry.configure(state="normal" if choice in ("Upper limit (≤)", "Range") else "disabled")

    def _column_from_editor(self) -> rg.DynamicReportColumn:
        if self.dataset is None:
            raise ValueError("Load a folder first.")
        channel = self.channel_var.get()
        measurement = self.measurement_var.get()
        name = self.channel_names[channel].get().strip() or channel
        header = self.header_var.get().strip() or f"{name} {measurement.title()}"
        kind = {"None": None, "Upper limit (≤)": "upper", "Lower limit (≥)": "lower", "Range": "range"}[self.judgment_var.get()]
        lower = float(self.lower_var.get()) if kind in ("lower", "range") and self.lower_var.get().strip() else None
        upper = float(self.upper_var.get()) if kind in ("upper", "range") and self.upper_var.get().strip() else None
        base = rg.build_dynamic_columns(self.dataset, [(channel, measurement, header)])
        return rg.configure_dynamic_judgments(base, {header: (kind, lower, upper)})[0]

    def _validate_columns(self, columns: list[rg.DynamicReportColumn]) -> None:
        assert self.dataset is not None
        rg.build_dynamic_columns(self.dataset, [(c.channel, c.measurement_type, c.header) for c in columns])

    def add_column(self) -> None:
        try:
            candidate = self._column_from_editor()
            self._validate_columns([*self.columns, candidate])
        except (ValueError, KeyError) as exc:
            messagebox.showwarning("Column configuration", str(exc), parent=self.winfo_toplevel())
            return
        self.columns.append(candidate)
        self.selected_column = len(self.columns) - 1
        self._header_auto = True
        self._suggest_header()
        self._refresh_preview()

    def update_column(self) -> None:
        if self.selected_column is None:
            messagebox.showinfo("Select column", "Click a measurement header in the preview first.")
            return
        try:
            candidate = self._column_from_editor()
            updated = self.columns.copy()
            updated[self.selected_column] = candidate
            self._validate_columns(updated)
        except (ValueError, KeyError) as exc:
            messagebox.showwarning("Column configuration", str(exc), parent=self.winfo_toplevel())
            return
        self.columns = updated
        self._refresh_preview()

    def remove_column(self) -> None:
        if self.selected_column is None:
            return
        self.columns.pop(self.selected_column)
        self.selected_column = None
        self._refresh_preview()

    def move_column(self, direction: int) -> None:
        i = self.selected_column
        if i is None or not 0 <= i + direction < len(self.columns):
            return
        self.columns[i], self.columns[i + direction] = self.columns[i + direction], self.columns[i]
        self.selected_column = i + direction
        self._refresh_preview()

    def _click_preview_header(self, event: tk.Event) -> None:
        if self.data_tree.identify_region(event.x, event.y) != "heading":
            return
        identifier = self.data_tree.identify_column(event.x)
        try:
            idx = int(identifier.lstrip("#")) - 1
        except ValueError:
            return
        if 0 <= idx < len(self.columns):
            self.selected_column = idx
            col = self.columns[idx]
            self.channel_var.set(col.channel)
            self._update_measurement_menu()
            self.measurement_var.set(col.measurement_type)
            self.header_var.set(col.header)
            self._header_auto = False
            self._setting_judgment = True
            self.judgment_var.set({None: "None", "upper": "Upper limit (≤)",
                                   "lower": "Lower limit (≥)", "range": "Range"}[col.comparison])
            self.lower_var.set("" if col.lower_limit is None else str(col.lower_limit))
            self.upper_var.set("" if col.upper_limit is None else str(col.upper_limit))
            self._setting_judgment = False
            self._limits_state()
            self._refresh_preview()

    def _assignments(self) -> list[rg.RunAssignment]:
        return [rg.RunAssignment(s.run, s.condition.get().strip() or f"Run {s.run}")
                for s in self.runs if s.selected.get()]

    def _refresh_preview(self) -> None:
        if not hasattr(self, "data_tree"):
            return
        assignments = self._assignments()
        self.footer_var.set(f"{len(assignments)} runs selected  |  {len(self.columns)} report columns")
        for tree in (self.fixed_tree, self.data_tree):
            for item in tree.get_children():
                tree.delete(item)
        keys = [f"m{i}" for i in range(len(self.columns))]
        self.data_tree.configure(columns=keys)
        for i, col in enumerate(self.columns):
            key = keys[i]
            self.data_tree.heading(key, text=("● " if i == self.selected_column else "") + col.header)
            self.data_tree.column(key, width=max(100, len(col.header) * 9 + 20), minwidth=90, stretch=False, anchor="e")
        dataset = self.dataset

        if dataset is None:
            return

        for pos, assignment in enumerate(assignments, 1):
            self.fixed_tree.insert("", "end", iid=f"row{pos}", values=(pos, assignment.condition))
            values = []
            for col in self.columns:
                value, _unit = rg.preview_measurement(
                    dataset, assignment.run, col
                )
                values.append("" if value is None else f"{value:.6g}")
            self.data_tree.insert("", "end", iid=f"row{pos}", values=values)
        for label, getter in (("Lower limit", lambda c: c.lower_limit if c.comparison in ("lower", "range") else None),
                              ("Upper limit", lambda c: c.upper_limit if c.comparison in ("upper", "range") else None),
                              (
                                    "Judgment",
                                    lambda c: rg.preview_judgment(dataset, assignments, c)
                                    if assignments
                                    else "",
                                )):
            iid = label.replace(" ", "_")
            self.fixed_tree.insert("", "end", iid=iid, values=("", label))
            self.data_tree.insert("", "end", iid=iid, values=["" if getter(c) is None else getter(c) for c in self.columns])

    def generate(self) -> None:
        if self.dataset is None or self.log_path is None:
            messagebox.showwarning("No data", "Load an acquisition folder first.")
            return
        assignments = self._assignments()
        if not assignments or not self.columns:
            messagebox.showwarning("Incomplete configuration", "Select Runs and configure at least one column.")
            return
        raw = self.output_var.get().strip()
        output = Path(raw).expanduser().resolve() if raw else self.log_path.with_name("evaluation_report.xlsx")
        overwrite = self.overwrite_var.get()
        if output.exists() and not overwrite:
            overwrite = messagebox.askyesno("Overwrite?", f"Replace {output.name}?", parent=self.winfo_toplevel())
            if not overwrite:
                return
        try:
            warnings = rg.generate_dynamic_report(
                log_path=self.log_path, output_path=output,
                assignments=assignments, columns=tuple(self.columns),
                manifest_path=self.manifest_path,
                include_screenshots=self.screenshots_var.get(), overwrite=overwrite,
                title=self.title_var.get().strip() or rg.DEFAULT_REPORT_TITLE,
                table_number=self.table_number_var.get(),
                table_dut=self.table_dut_var.get(),
                table_temperature=self.table_temperature_var.get(),
                table_vin=self.table_vin_var.get(),
                table_phase=self.table_phase_var.get(),
            )
        except (OSError, ValueError, TypeError, KeyError) as exc:
            messagebox.showerror("Report generation failed", str(exc), parent=self.winfo_toplevel())
            return
        messagebox.showinfo("Report generated", f"Saved: {output}\nReview notes: {len(warnings)}",
                            parent=self.winfo_toplevel())


def main(initial_folder: Path | None = None) -> int:
    ctk.set_appearance_mode("System")
    root = ctk.CTk()
    root.title("Eval Re-Gen | Evaluation Report Generator")
    root.geometry("1440x810")
    root.minsize(1350, 640)
    ReportGeneratorApp(root, initial_folder=initial_folder)
    root.mainloop()
    return 0


if __name__ == "__main__":
    import sys
    raise SystemExit(main(Path(sys.argv[1]) if len(sys.argv) > 1 else None))
