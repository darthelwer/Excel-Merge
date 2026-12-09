"""Excel Merge v0.9
Install: py -m pip install ttkbootstrap openpyxl pillow
Run: py excel_merge_v0_9.py
"""

import csv
import datetime as dt
import io
import os
import queue
import re
import sys
import threading
import tempfile
import webbrowser
import time
import tkinter as tk
from copy import copy, deepcopy
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

import ttkbootstrap as tb
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.styles import Font
from openpyxl.worksheet.cell_range import MultiCellRange, CellRange
from openpyxl.utils.exceptions import InvalidFileException

APP_NAME = "Excel Merge"
APP_VERSION = "0.9"
GITHUB_URL = "https://github.com/darthelwer"
VENMO_HANDLE = "@darthelwer"
VENMO_URL = "https://venmo.com/darthelwer"

EXTENSIONS = {".xlsx", ".xlsm", ".csv"}
# High-contrast companion colors to the SQL tool's ttkbootstrap darkly theme.
# Darkly was a little TOO dark for usability.
# Someday i will teach my self a better GUI than TKinter :)
WHITE = "#F2F2F2"
WARNING = "#F3C46A"
SUCCESS = "#69C88E"
INFO = "#75CFF0"
DANGER = "#FF777E"

INVALID = re.compile(r"[\\/*?:\[\]]")


# CALPADS report identifiers are *sections*, not decimal fractions.
# E.g. 1.2 precedes 1.11; unlettered 1.1 precedes 1.1a / 1.1b.
# The optional suffix is adjacent to the second number, and must be
# followed by punctuation/whitespace or the end, so report titles such as
# "1.1Absences" are not mistaken for a suffix.
CALPADS_PREFIX = re.compile(r"^\s*(\d+)\.(\d+)([a-zA-Z]?)(?=$|[^a-zA-Z0-9])")


def calpads_sort_key(filename):
    """Natural CALPADS sort: major, minor, letter suffix, filename.

    Non-CALPADS filenames remain available and sort alphabetically *after*
    report-numbered files, to avoid mixing nonreports into numbered runs.
    """
    name = Path(filename).name
    match = CALPADS_PREFIX.match(name)
    if match:
        major, minor, letter = match.groups()
        return (0, int(major), int(minor), letter.casefold(), name.casefold(), name)
    return (1, 0, 0, "", name.casefold(), name)


def tab_default(stem):
    return INVALID.sub("_", stem).strip(" '")[:31] or "Sheet"


def validate_names(rows, include_index=False):
    seen = {"start here"} if include_index else set()
    for row in rows:
        name = row["tab"].strip()
        if (
            not name
            or len(name) > 31
            or INVALID.search(name)
            or name.startswith("'")
            or name.endswith("'")
        ):
            raise ValueError(
                f"Invalid tab name for {row['path'].name}: {name!r}\nUse 1-31 characters without \\ / * ? : [ ]."
            )
        if name.casefold() in seen:
            if include_index and name.casefold() == "start here":
                raise ValueError(
                    "The worksheet name 'Start Here' is reserved while the index tab is enabled. Rename that file's tab or turn off the index."
                )
            raise ValueError(f"Duplicate worksheet name: {name}")
        seen.add(name.casefold())


def csv_encoding(path):
    with path.open("rb") as handle:
        sample = handle.read(65536)
    if sample.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig"
    if sample.startswith((b"\xff\xfe", b"\xfe\xff")):
        return "utf-16"
    try:
        sample.decode("utf-8")
        return "utf-8-sig"
    except UnicodeDecodeError:
        return "cp1252"


def copy_images(source, target):
    """Preserve openpyxl-supported floating and cell-anchored images.

    Read image bytes before closing the source workbook. Copying only the
    openpyxl Image object would leave its data tied to the source archive.
    """
    for number, source_image in enumerate(source._images, 1):
        try:
            data = source_image._data()
            new_image = ExcelImage(io.BytesIO(data))
            new_image.width = source_image.width
            new_image.height = source_image.height
            new_image.anchor = deepcopy(source_image.anchor)
            target.add_image(new_image)
        except Exception as exc:
            raise ValueError(
                f"Unable to preserve image #{number} on worksheet {source.title!r}: {exc}"
            ) from exc


def add_start_here(book, items, created_at):
    """Create a plain, linked source index, in Aptos Narrow 11 throughout.

    There are intentionally no title banners, merged cells, colored links,
    bold headers, fills, borders, filters, or striped rows.
    """
    sheet = book["Start Here"]
    normal_font = Font(name="Aptos Narrow", size=11)
    headers = ["Worksheet", "Original file", "Source file path", "Imported on"]

    for col, label in enumerate(headers, 1):
        cell = sheet.cell(1, col, label)
        cell.font = copy(normal_font)

    for index, item in enumerate(items, 2):
        path = item["path"]
        name = item["tab"]
        escaped = name.replace("'", "''")
        values = (name, path.name, str(path.resolve()), item["imported_at"])
        for col, value in enumerate(values, 1):
            cell = sheet.cell(index, col, value)
            cell.font = copy(normal_font)

        link = sheet.cell(index, 1)
        link.hyperlink = Hyperlink(
            ref=link.coordinate,
            location=f"'{escaped}'!A1",
            display=name,
            tooltip="Open this worksheet",
        )
        # Explicitly suppress Excel's colored/underlined hyperlink appearance.
        link.font = copy(normal_font)
        sheet.cell(index, 4).number_format = "m/d/yyyy h:mm AM/PM"

    # Widths improve readability without adding decorative formatting.
    for col, width in {"A": 31, "B": 34, "C": 75, "D": 25}.items():
        sheet.column_dimensions[col].width = width


def safe_csv_append(sheet, values):
    """Append literal CSV text in O(columns), not O(all previous rows).

    Recomputing sheet.max_row for every appended record is quadratic for long
    CSVs. openpyxl records the latest append row in _current_row already.
    """
    sheet.append([str(value) for value in values])
    current_row = sheet._current_row
    for column in range(1, len(values) + 1):
        cell = sheet._cells[(current_row, column)]
        cell.data_type = "s"  # CSV text beginning with '=' must not become a formula.
        cell.number_format = "@"


def copy_sheet(source, target, on_progress=None, on_phase=None):
    """Efficiently copy the occupied cells, styling, layout, merges, and images.

    openpyxl's public merge_cells() rechecks all existing merges for each new
    range, which can become very slow for thousands of merged headings. The
    source is already normalized on load, so we copy its normalized cells and
    register ranges in bulk instead of repeating that expensive work.

    Style arrays contain workbook-local IDs, so assigning a source _style
    directly to a different workbook is incorrect. Instead we translate each
    distinct style once through openpyxl's public properties, and then reuse
    the translated destination style for cells with the same source style.
    """
    timings = {}
    started = time.perf_counter()
    row_count = max(1, source.max_row)
    report_interval = max(100, row_count // 100)
    style_cache = {}
    copied_cells = 0
    last_row_reported = 0

    # iter_rows() materializes every coordinate in a rectangular grid. Sparse
    # formatted reports can have many thousands of empty positions; use only
    # actual source cells. Sorted coordinates preserve row-wise progress.
    for (r, c), cell in sorted(source._cells.items()):
        if r - last_row_reported >= report_interval and on_progress:
            on_progress(min(98, int(r * 98 / row_count)), f"{r:,} / {row_count:,} rows")
            last_row_reported = r
        if cell.value is None and not cell.has_style and not cell.comment and not cell.hyperlink:
            continue
        dest = target.cell(r, c)
        dest.value = cell.value
        if cell.has_style:
            # Cache by the entire style array, not just source style_id.
            key = tuple(cell._style)
            converted = style_cache.get(key)
            if converted is None:
                dest.font = copy(cell.font)
                dest.fill = copy(cell.fill)
                dest.border = copy(cell.border)
                dest.alignment = copy(cell.alignment)
                dest.number_format = cell.number_format
                dest.protection = copy(cell.protection)
                converted = dest._style
                style_cache[key] = converted
            else:
                dest._style = converted
        if cell.comment:
            dest.comment = copy(cell.comment)
        if cell.hyperlink:
            dest.hyperlink = copy(cell.hyperlink)
        copied_cells += 1

    if on_progress:
        on_progress(98, f"{row_count:,} / {row_count:,} rows")
    timings["cells"] = time.perf_counter() - started

    if on_phase:
        on_phase("Copying worksheet layout")
    started = time.perf_counter()
    for key, dim in source.column_dimensions.items():
        d = target.column_dimensions[key]
        d.width, d.hidden, d.bestFit = dim.width, dim.hidden, dim.bestFit
        d.min, d.max, d.collapsed = dim.min, dim.max, dim.collapsed
    for key, dim in source.row_dimensions.items():
        d = target.row_dimensions[key]
        d.height, d.hidden, d.collapsed = dim.height, dim.hidden, dim.collapsed
    target.freeze_panes = source.freeze_panes
    target.sheet_view.showGridLines = source.sheet_view.showGridLines
    target.sheet_format = copy(source.sheet_format)
    target.sheet_properties = copy(source.sheet_properties)
    target.print_options = copy(source.print_options)
    target.page_margins = copy(source.page_margins)
    target.page_setup = copy(source.page_setup)
    if source.auto_filter.ref:
        target.auto_filter.ref = source.auto_filter.ref
    if source.print_title_rows:
        target.print_title_rows = source.print_title_rows
    if source.print_title_cols:
        target.print_title_cols = source.print_title_cols
    timings["layout"] = time.perf_counter() - started

    # Copy the merge definitions in one operation. Avoids the quadratic
    # membership check inside Worksheet.merge_cells() for each of many ranges.
    if on_phase:
        on_phase(f"Preserving {len(source.merged_cells.ranges):,} merged ranges")
    started = time.perf_counter()
    target.merged_cells = MultiCellRange(
        {CellRange(str(region)) for region in source.merged_cells.ranges}
    )
    timings["merges"] = time.perf_counter() - started

    if on_phase:
        on_phase(f"Copying {len(source._images):,} embedded images")
    started = time.perf_counter()
    copy_images(source, target)
    timings["images"] = time.perf_counter() - started
    timings["copied_cells"] = copied_cells
    timings["styles"] = len(style_cache)
    timings["merged_ranges"] = len(source.merged_cells.ranges)
    return timings


def combine(rows, output, report, include_index=True):
    """Build a combined XLSX atomically; report detailed per-source progress.

    All reports are sent via callback, so Tk widgets are never touched by the
    worker thread. Existing callers can still ignore the extra event types.
    """
    validate_names(rows, include_index=include_index)
    book = Workbook()
    book.remove(book.active)
    created_at = dt.datetime.now()
    imported = []
    try:
        if include_index:
            book.create_sheet("Start Here", 0)
        for file_index, row in enumerate(rows):
            path = row["path"]
            report(("progress", file_index, len(rows), path.name))
            report(("file_start", file_index, path.name))
            dest = book.create_sheet(row["tab"])
            file_started = time.perf_counter()
            stages = {}
            if path.suffix.lower() == ".csv":
                report(("file_phase", file_index, "Reading CSV"))
                byte_size = max(path.stat().st_size, 1)
                with path.open("r", encoding=csv_encoding(path), newline="") as stream:
                    reader = csv.reader(stream)
                    count = 0
                    for values in reader:
                        safe_csv_append(dest, values)
                        count += 1
                        if count % 300 == 0:
                            # TextIOWrapper read-ahead makes this approximate,
                            # so never show 100% until the sheet is finished.
                            estimate = min(99, int(stream.buffer.tell() * 100 / byte_size))
                            report(("file_progress", file_index, estimate, f"{count:,} CSV rows"))
                    report(("file_progress", file_index, 99, f"{count:,} CSV rows"))
            else:
                report(("file_phase", file_index, "Opening Excel workbook"))
                opening_started = time.perf_counter()
                source_book = load_workbook(path, data_only=False, keep_links=False)
                stages["opening"] = time.perf_counter() - opening_started
                try:
                    if len(source_book.worksheets) != 1:
                        raise ValueError(
                            f"{path.name} contains {len(source_book.worksheets)} worksheets; expected exactly one."
                        )
                    report(("file_phase", file_index, "Copying worksheet"))
                    stages.update(
                        copy_sheet(
                            source_book.worksheets[0],
                            dest,
                            on_progress=lambda pct, detail, i=file_index: report(
                                ("file_progress", i, pct, detail)
                            ),
                            on_phase=lambda stage, i=file_index: report(("file_phase", i, stage)),
                        )
                    )
                finally:
                    source_book.close()
            imported.append({"path": path, "tab": row["tab"], "imported_at": dt.datetime.now()})
            report(
                ("file_finished", file_index, path.name, time.perf_counter() - file_started, stages)
            )
            report(("progress", file_index + 1, len(rows), path.name))
        if include_index:
            report(("preparing_index",))
            add_start_here(book, imported, created_at)
        book.calculation.fullCalcOnLoad = True
        book.calculation.forceFullCalc = True
        # Save into a temporary file first. Existing output is replaced only
        # if the entire XLSX has been successfully written.
        fd, temp_name = tempfile.mkstemp(prefix=".excel-merge-", suffix=".xlsx", dir=output.parent)
        os.close(fd)
        temporary = Path(temp_name)
        try:
            report(("saving_output",))
            book.save(temporary)
            os.replace(temporary, output)
        finally:
            temporary.unlink(missing_ok=True)
    finally:
        book.close()


class App:
    def __init__(self):
        self.root = tb.Window(themename="darkly")
        self.root.title(f"{APP_NAME} v{APP_VERSION}")
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        width = min(1120, max(720, screen_width - 100))
        height = min(740, max(490, screen_height - 120))
        self.root.geometry(
            f"{width}x{height}+{max(0, (screen_width - width) // 2)}+"
            f"{max(0, (screen_height - height) // 2 - 30)}"
        )
        self.min_width = min(770, max(600, screen_width - 70))
        self.min_height = min(520, max(420, screen_height - 100))
        self.root.minsize(self.min_width, self.min_height)
        self.root.overrideredirect(True)
        self._drag_origin = None
        self._resize_origin = None
        self._restore_geometry = None
        self._maximized = False
        self.rows = []
        self.about_window = None
        self.folder = tk.StringVar()
        self.status = tk.StringVar(value="Choose a folder to begin")
        self.include_index = tk.BooleanVar(value=True)
        self.jobs = queue.Queue()
        self.busy = False
        self.selected_index = None
        self.job_rows = []
        self.file_timings = []
        self.active_file = None
        self.active_started = None
        self.active_phase = ""
        self.active_detail = ""
        self.active_percent = None
        self.save_started = None
        self.configure_button_styles()
        self.build_ui()
        self.root.after(100, self.poll)
        self.root.after(350, self.tick)
        self.root.bind("<Map>", self.on_map, add="+")
        self.root.bind("<Alt-F4>", lambda e: self.close(), add="+")
        self.root.protocol("WM_DELETE_WINDOW", self.close)
        # Bind globally to catch wheel events over entries, labels and buttons.
        self.root.bind_all("<MouseWheel>", self.on_mousewheel, add="+")
        self.root.bind_all("<Button-4>", self.on_mousewheel, add="+")
        self.root.bind_all("<Button-5>", self.on_mousewheel, add="+")

    def configure_button_styles(self):
        """Keep disabled button captions readable without enabling their actions.

        ttkbootstrap's default disabled colors can be nearly invisible on darkly.
        Using named ttk styles ensures a disabled button stays visibly inactive,
        but its caption remains white instead of charcoal gray.
        """
        style = ttk.Style(self.root)
        style.configure(
            "ExcelMergeOutline.TButton",
            font=("Segoe UI", 10),
            foreground=WHITE,
            background="#343A40",
            borderwidth=1,
            bordercolor="#7F8A93",
            padding=(11, 6),
        )
        style.map(
            "ExcelMergeOutline.TButton",
            foreground=[("disabled", WHITE), ("active", "#FFFFFF"), ("pressed", "#FFFFFF")],
            background=[("disabled", "#30363B"), ("pressed", "#42515B"), ("active", "#48535B")],
            bordercolor=[("disabled", "#58646F"), ("active", INFO)],
        )
        style.configure(
            "ExcelMergePrimary.TButton",
            font=("Segoe UI", 10, "bold"),
            foreground="#FFFFFF",
            background="#008C70",
            borderwidth=1,
            bordercolor="#00BC8C",
            padding=(12, 7),
        )
        style.map(
            "ExcelMergePrimary.TButton",
            foreground=[("disabled", WHITE), ("active", "#FFFFFF"), ("pressed", "#FFFFFF")],
            background=[("disabled", "#34574F"), ("pressed", "#006D58"), ("active", "#00A987")],
            bordercolor=[("disabled", "#51776E"), ("active", SUCCESS)],
        )

    def set_status(self, message, color=INFO):
        """Update the status message and its semantic color together."""
        self.status.set(message)
        self.status_label.configure(foreground=color)

    def header_button(self, parent, symbol, command, fg, hover):
        widget = tk.Label(
            parent,
            text=symbol,
            font=("Segoe UI Symbol", 12),
            bg="#444c54",
            fg=fg,
            width=3,
            cursor="hand2",
            bd=0,
            highlightthickness=0,
        )
        widget.pack(side="right")
        widget.bind("<Button-1>", lambda e: command())
        widget.bind("<Enter>", lambda e: widget.configure(bg=hover))
        widget.bind("<Leave>", lambda e: widget.configure(bg="#444c54"))
        return widget

    @staticmethod
    def configure_columns(frame):
        """One column specification for BOTH headings and every data row."""
        frame.columnconfigure(0, minsize=84, weight=0)
        frame.columnconfigure(1, minsize=95, weight=1)
        frame.columnconfigure(2, minsize=267, weight=0)
        frame.columnconfigure(3, minsize=186, weight=0)

    def build_ui(self):
        # The file-list row is the ONLY row allowed to expand. This prevents
        # controls and progress/status from disappearing on short displays.
        self.root.grid_columnconfigure(0, weight=1)
        self.root.grid_rowconfigure(4, weight=1, minsize=65)

        header = tk.Frame(self.root, bg="#444c54", height=42)
        header.grid(row=0, column=0, sticky="ew")
        header.grid_propagate(False)
        self.header_button(header, "×", self.close, "#ff777e", "#983b43")
        self.max_button = self.header_button(
            header, "□", self.toggle_maximize, "#69c88e", "#37654d"
        )
        self.header_button(header, "−", self.minimize, "#f3c46a", "#6b5736")
        self.header_button(header, "⚙", self.open_about, "#e4e9ec", "#59636c")
        tk.Label(header, text="▦", bg="#444c54", fg="#69c88e", font=("Segoe UI", 17, "bold")).pack(
            side="left", padx=(12, 7)
        )
        drag = tk.Label(
            header,
            text=f"{APP_NAME}  |  v{APP_VERSION}",
            bg="#444c54",
            fg="#f2f2f2",
            font=("Segoe UI", 11, "bold"),
            anchor="w",
        )
        drag.pack(side="left", fill="both", expand=True)
        for widget in (header, drag):
            widget.bind("<ButtonPress-1>", self.begin_drag)
            widget.bind("<B1-Motion>", self.drag)
            widget.bind("<ButtonRelease-1>", lambda e: setattr(self, "_drag_origin", None))
            widget.bind("<Double-Button-1>", lambda e: self.toggle_maximize())

        top = tb.Frame(self.root, padding=(14, 10, 20, 7))
        top.grid(row=1, column=0, sticky="ew")
        tb.Label(top, text="Source folder", font=("", 11, "bold")).pack(anchor="w", pady=(0, 5))
        folder_row = tb.Frame(top)
        folder_row.pack(fill="x")
        tb.Entry(folder_row, textvariable=self.folder, state="readonly").pack(
            side="left", fill="x", expand=True, padx=(0, 8)
        )
        self.browse_button = tb.Button(
            folder_row,
            text="Browse...",
            style="ExcelMergeOutline.TButton",
            command=self.choose_folder,
        )
        self.browse_button.pack(side="right")

        bar = tb.Frame(self.root, padding=(14, 2, 20, 5))
        bar.grid(row=2, column=0, sticky="ew")
        tb.Label(bar, text="Files / Worksheet order", font=("", 11, "bold")).pack(side="left")
        self.count_label = tb.Label(
            bar, text="0 of 0 selected", foreground=WARNING, font=("Segoe UI", 10, "bold")
        )
        self.count_label.pack(side="left", padx=12)
        self.clear_button = tb.Button(
            bar,
            text="Clear",
            style="ExcelMergeOutline.TButton",
            command=lambda: self.set_all(False),
        )
        self.clear_button.pack(side="right", padx=(6, 0))
        self.select_all_button = tb.Button(
            bar,
            text="Select All",
            style="ExcelMergeOutline.TButton",
            command=lambda: self.set_all(True),
        )
        self.select_all_button.pack(side="right")

        sort_row = tb.Frame(self.root, padding=(14, 0, 20, 5))
        sort_row.grid(row=3, column=0, sticky="ew")
        tb.Label(sort_row, text="Sort by:", foreground=INFO).pack(side="left", padx=(0, 8))
        self.sort_alpha_button = tb.Button(
            sort_row,
            text="Alphabetical (A-Z)",
            style="ExcelMergeOutline.TButton",
            command=lambda: self.sort_rows("alphabetical"),
        )
        self.sort_alpha_button.pack(side="left", padx=(0, 7))
        self.sort_calpads_button = tb.Button(
            sort_row,
            text="CALPADS Numeric",
            style="ExcelMergeOutline.TButton",
            command=lambda: self.sort_rows("calpads"),
        )
        self.sort_calpads_button.pack(side="left")
        tb.Label(sort_row, text="Then fine-tune with Move Up / Down", foreground=INFO).pack(
            side="left", padx=(14, 0)
        )

        content = tb.Frame(self.root, padding=(14, 0, 20, 2))
        content.grid(row=4, column=0, sticky="nsew")
        content.columnconfigure(0, weight=1)
        content.rowconfigure(1, weight=1)
        labels = tb.Frame(content)
        labels.grid(row=0, column=0, sticky="ew", pady=(0, 3))
        self.configure_columns(labels)
        for col, name in enumerate(
            ("Include", "Source filename", "Output tab name", "File progress")
        ):
            tb.Label(labels, text=name, font=("", 10, "bold")).grid(
                row=0, column=col, sticky="w", padx=(10, 0) if col == 0 else (7, 0)
            )
        self.canvas = tk.Canvas(
            content, bg="#222222", highlightthickness=0, borderwidth=0, yscrollincrement=20
        )
        self.canvas.grid(row=1, column=0, sticky="nsew")
        scroll = tb.Scrollbar(content, orient="vertical", command=self.canvas.yview)
        scroll.grid(row=1, column=1, sticky="ns")
        self.canvas.configure(yscrollcommand=scroll.set)
        self.inner = tb.Frame(self.canvas)
        self.inner.columnconfigure(0, weight=1)
        self.window_id = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.inner.bind(
            "<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        )
        self.canvas.bind(
            "<Configure>", lambda e: self.canvas.itemconfigure(self.window_id, width=e.width)
        )

        actions = tb.Frame(self.root, padding=(14, 5, 22, 3))
        actions.grid(row=5, column=0, sticky="ew")
        self.down_button = tb.Button(
            actions,
            text="Move Down ↓",
            style="ExcelMergeOutline.TButton",
            command=lambda: self.move(1),
        )
        self.down_button.pack(side="right", padx=(7, 0))
        self.up_button = tb.Button(
            actions,
            text="Move Up ↑",
            style="ExcelMergeOutline.TButton",
            command=lambda: self.move(-1),
        )
        self.up_button.pack(side="right")
        # Pack buttons before the hint so long filenames cannot push buttons offscreen.
        self.action_hint = tb.Label(
            actions, text="Choose a folder to load files.", foreground=WARNING, anchor="w"
        )
        self.action_hint.pack(side="left", fill="x", expand=True)

        options = tb.Frame(self.root, padding=(14, 4, 20, 5))
        options.grid(row=6, column=0, sticky="ew")
        self.index_check = tb.Checkbutton(
            options,
            text='Include "Start Here" index (worksheet links, source paths, import dates)',
            variable=self.include_index,
            bootstyle="success-round-toggle",
        )
        self.index_check.pack(side="left")

        bottom = tb.Frame(self.root, padding=(14, 6, 22, 12))
        bottom.grid(row=7, column=0, sticky="ew")
        self.progress = tb.Progressbar(bottom, bootstyle="success-striped", mode="determinate")
        self.progress.pack(fill="x", pady=(0, 7))
        footer = tb.Frame(bottom)
        footer.pack(fill="x")
        self.state_dot = tb.Label(footer, text="●", bootstyle="warning")
        self.save_button = tb.Button(
            footer,
            text="Save Combined Workbook...",
            style="ExcelMergePrimary.TButton",
            command=self.save,
        )
        self.save_button.pack(side="right")
        self.state_dot.pack(side="left")
        self.status_label = tb.Label(
            footer, textvariable=self.status, foreground=WARNING, anchor="w"
        )
        self.status_label.pack(side="left", padx=7, fill="x", expand=True)
        # The resize strip gets its own grid row to avoid covering the footer.
        resize_strip = tk.Frame(self.root, bg="#30363b", height=9)
        resize_strip.grid(row=8, column=0, sticky="ew")
        resize_strip.grid_propagate(False)
        resize_strip.bind("<ButtonPress-1>", lambda e: self.begin_resize(e, "y"))
        resize_strip.bind("<B1-Motion>", self.resize)
        resize_strip.bind("<ButtonRelease-1>", self.end_resize)
        resize_strip.configure(cursor="size_ns" if sys.platform == "win32" else "sb_v_double_arrow")
        self.right_grip = tk.Frame(
            self.root,
            bg="#394048",
            width=7,
            cursor="size_we" if sys.platform == "win32" else "sb_h_double_arrow",
        )
        self.right_grip.place(relx=1, x=-7, y=42, relheight=1, height=-65)
        self.right_grip.bind("<ButtonPress-1>", lambda e: self.begin_resize(e, "x"))
        self.right_grip.bind("<B1-Motion>", self.resize)
        self.right_grip.bind("<ButtonRelease-1>", self.end_resize)
        self.corner_grip = tk.Label(
            self.root,
            text="◢",
            bg="#444c54",
            fg="#e4e9ec",
            font=("Segoe UI Symbol", 14),
            cursor="size_nw_se" if sys.platform == "win32" else "bottom_right_corner",
            bd=0,
            highlightthickness=0,
        )
        self.corner_grip.place(relx=1, rely=1, anchor="se", width=24, height=23)
        self.corner_grip.bind("<ButtonPress-1>", lambda e: self.begin_resize(e, "xy"))
        self.corner_grip.bind("<B1-Motion>", self.resize)
        self.corner_grip.bind("<ButtonRelease-1>", self.end_resize)
        self.corner_grip.lift()
        self.update_buttons()

    def open_about(self):
        """Show the About page; keep the Close control visible on small screens."""
        if self.about_window is not None and self.about_window.winfo_exists():
            self.about_window.lift()
            self.about_window.focus_force()
            return

        dialog = tb.Toplevel(self.root)
        self.about_window = dialog
        dialog.title(f"About {APP_NAME}")
        dialog.resizable(False, False)
        dialog.transient(self.root)

        outer = tb.Frame(dialog)
        outer.pack(fill="both", expand=True)
        viewport = tb.Frame(outer)
        viewport.pack(side="top", fill="both", expand=True)
        canvas = tk.Canvas(viewport, bg="#222222", highlightthickness=0, borderwidth=0)
        canvas.pack(side="left", fill="both", expand=True)
        scroll = tb.Scrollbar(viewport, orient="vertical", command=canvas.yview)
        scroll.pack(side="right", fill="y")
        canvas.configure(yscrollcommand=scroll.set)
        body = tb.Frame(canvas, padding=(22, 18, 22, 12))
        body_window = canvas.create_window((0, 0), window=body, anchor="nw")
        body.bind("<Configure>", lambda event: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind(
            "<Configure>", lambda event: canvas.itemconfigure(body_window, width=event.width)
        )

        tb.Label(body, text=APP_NAME, font=("Segoe UI", 20, "bold"), foreground=SUCCESS).pack(
            anchor="w"
        )
        tb.Label(body, text=f"Version {APP_VERSION}", foreground=INFO, font=("Segoe UI", 10)).pack(
            anchor="w", pady=(1, 12)
        )
        tb.Label(
            body,
            text=(
                "A simple utility for combining multiple Excel and CSV files into "
                "a single, organized workbook."
            ),
            wraplength=490,
            justify="left",
        ).pack(anchor="w", pady=(0, 8))
        tb.Label(
            body,
            text=(
                "Originally developed to simplify working with CALPADS reports and "
                "other school data exports, Excel Merge supports both Excel and CSV "
                "file formats, custom worksheet names, numerical sorting, formatting "
                "preservation, and automatic source documentation."
            ),
            wraplength=490,
            justify="left",
        ).pack(anchor="w", pady=(0, 12))

        tb.Separator(body).pack(fill="x", pady=(0, 10))
        tb.Label(body, text="About the Developer", font=("Segoe UI", 12, "bold")).pack(
            anchor="w", pady=(0, 5)
        )
        tb.Label(
            body, text="Developed by DarthElwer", foreground=SUCCESS, font=("Segoe UI", 10, "bold")
        ).pack(anchor="w", pady=(0, 8))
        tb.Label(
            body,
            text=(
                "I'm an IT and database specialist who enjoys building practical "
                "tools to simplify repetitive tasks, improve workflows, and make "
                "working with data a little less painful."
            ),
            wraplength=490,
            justify="left",
        ).pack(anchor="w", pady=(0, 8))
        tb.Label(
            body,
            text=(
                "Excel Merge is one of those tools \u2014 created to solve a problem "
                "I kept running into."
            ),
            wraplength=490,
            justify="left",
        ).pack(anchor="w", pady=(0, 8))

        github = tb.Label(
            body,
            text=f"GitHub: {GITHUB_URL}",
            foreground=INFO,
            cursor="hand2",
            font=("Segoe UI", 10, "underline"),
        )
        github.pack(anchor="w", pady=(0, 10))
        github.bind("<Button-1>", lambda event: webbrowser.open_new_tab(GITHUB_URL))

        tb.Separator(body).pack(fill="x", pady=(0, 10))
        tb.Label(body, text="Keep the Developer Fueled \u2615", font=("Segoe UI", 12, "bold")).pack(
            anchor="w", pady=(0, 7)
        )
        tb.Label(
            body,
            text=(
                "If you find this tool useful and would like to support the "
                "development of more free utilities, consider keeping DarthElwer "
                "supplied with Dr Pepper Zero and snacks!"
            ),
            wraplength=490,
            justify="left",
        ).pack(anchor="w", pady=(0, 7))
        venmo = tb.Label(
            body,
            text=f"Venmo: {VENMO_HANDLE}",
            foreground=INFO,
            cursor="hand2",
            font=("Segoe UI", 10, "underline"),
        )
        venmo.pack(anchor="w", pady=(0, 7))
        venmo.bind("<Button-1>", lambda event: webbrowser.open_new_tab(VENMO_URL))
        tb.Label(
            body,
            text=(
                "No pressure, of course \u2014 caffeine and snacks just help keep the code flowing."
            ),
            wraplength=490,
            justify="left",
        ).pack(anchor="w", pady=(0, 12))

        tb.Separator(body).pack(fill="x", pady=(0, 10))
        tb.Label(
            body,
            text=(
                "An independently developed utility. Not affiliated with "
                "CALPADS, Aeries, or Microsoft."
            ),
            foreground="#B9C0C5",
            font=("Segoe UI", 9),
            wraplength=490,
            justify="left",
        ).pack(anchor="w", pady=(0, 5))

        # Fixed footer: the Close button never scrolls off-screen.
        footer = tb.Frame(outer, padding=(22, 8, 22, 12))
        footer.pack(side="bottom", fill="x")
        tb.Separator(footer).pack(fill="x", pady=(0, 9))
        tb.Button(
            footer, text="Close", style="ExcelMergeOutline.TButton", command=dialog.destroy
        ).pack(anchor="e")

        def scroll_about(event):
            if getattr(event, "num", None) == 4:
                steps = -3
            elif getattr(event, "num", None) == 5:
                steps = 3
            elif event.delta:
                steps = -int(event.delta / 120)
                if steps == 0:
                    steps = -1 if event.delta > 0 else 1
            else:
                return
            canvas.yview_scroll(steps, "units")
            return "break"

        # Toplevel bindings also receive events from labels and links inside it.
        dialog.bind("<MouseWheel>", scroll_about)
        dialog.bind("<Button-4>", scroll_about)
        dialog.bind("<Button-5>", scroll_about)
        dialog.bind("<Escape>", lambda event: dialog.destroy())
        dialog.update_idletasks()
        width = 575
        requested_height = body.winfo_reqheight() + footer.winfo_reqheight() + 12
        max_height = max(430, self.root.winfo_screenheight() - 110)
        height = min(max_height, max(500, requested_height))
        parent_x = self.root.winfo_rootx()
        parent_y = self.root.winfo_rooty()
        x = max(0, parent_x + (self.root.winfo_width() - width) // 2)
        y = max(0, parent_y + (self.root.winfo_height() - height) // 2)
        dialog.geometry(f"{width}x{height}+{x}+{y}")
        dialog.grab_set()
        dialog.focus_force()
        dialog.bind(
            "<Destroy>",
            lambda event: setattr(self, "about_window", None) if event.widget is dialog else None,
        )

    def begin_drag(self, event):
        if not self._maximized:
            self._drag_origin = (
                event.x_root,
                event.y_root,
                self.root.winfo_x(),
                self.root.winfo_y(),
            )

    def drag(self, event):
        if self._drag_origin and not self._maximized:
            mx, my, x, y = self._drag_origin
            self.root.geometry(f"+{x + event.x_root - mx}+{y + event.y_root - my}")

    def begin_resize(self, event, axis):
        if not self._maximized:
            self._resize_origin = (
                event.x_root,
                event.y_root,
                self.root.winfo_width(),
                self.root.winfo_height(),
                axis,
            )

    def resize(self, event):
        if not self._resize_origin or self._maximized:
            return
        x, y, w, h, axis = self._resize_origin
        new_w = max(self.min_width, w + event.x_root - x) if "x" in axis else w
        new_h = max(self.min_height, h + event.y_root - y) if "y" in axis else h
        self.root.geometry(f"{new_w}x{new_h}")

    def end_resize(self, event=None):
        self._resize_origin = None

    def minimize(self):
        self.root.overrideredirect(False)
        self.root.iconify()

    def on_map(self, event):
        if event.widget is self.root and not self.root.overrideredirect():
            self.root.after_idle(lambda: self.root.overrideredirect(True))

    def toggle_maximize(self):
        if self._maximized:
            if self._restore_geometry:
                self.root.geometry(self._restore_geometry)
            self.max_button.configure(text="□")
        else:
            self._restore_geometry = self.root.geometry()
            # Keep space for the Windows taskbar (works with custom title bar).
            self.root.geometry(
                f"{self.root.winfo_screenwidth()}x"
                f"{max(self.min_height, self.root.winfo_screenheight() - 55)}+0+0"
            )
            self.max_button.configure(text="❐")
        self._maximized = not self._maximized

    def on_mousewheel(self, event):
        try:
            if event.widget.winfo_toplevel() is not self.root:
                return
            if getattr(event, "num", None) == 4:
                direction = -3
            elif getattr(event, "num", None) == 5:
                direction = 3
            elif event.delta:
                direction = -int(event.delta / 120)
                if direction == 0:
                    direction = -1 if event.delta > 0 else 1
            else:
                return
            self.canvas.yview_scroll(direction, "units")
            return "break"
        except tk.TclError:
            return

    def choose_folder(self):
        if self.busy:
            return
        folder = filedialog.askdirectory(
            parent=self.root, title="Select folder containing Excel and CSV files"
        )
        if not folder:
            return
        self.folder.set(folder)
        paths = sorted(
            (
                p
                for p in Path(folder).iterdir()
                if p.is_file() and p.suffix.lower() in EXTENSIONS and not p.name.startswith("~$")
            ),
            key=lambda p: p.name.casefold(),
        )
        self.rows = [
            dict(
                path=p,
                tab=tk.StringVar(value=tab_default(p.stem)),
                include=tk.BooleanVar(value=True),
            )
            for p in paths
        ]
        self.selected_index = None
        self.active_file = None
        self.reset_overall_progress()
        self.render_rows()
        if paths:
            self.state_dot.configure(bootstyle="success")
            self.set_status(f"Loaded {len(paths)} source files - ready to combine", SUCCESS)
        else:
            self.state_dot.configure(bootstyle="warning")
            self.set_status("No .xlsx, .xlsm, or .csv files found in this folder", WARNING)

    def render_rows(self):
        for child in self.inner.winfo_children():
            child.destroy()
        for index, row in enumerate(self.rows):
            bg = "#343a40" if index == self.selected_index else "#222222"
            holder = tk.Frame(self.inner, bg=bg, highlightthickness=0, cursor="hand2")
            holder.grid(row=index, column=0, sticky="ew", pady=2)
            self.configure_columns(holder)
            checkbox = tb.Checkbutton(
                holder,
                variable=row["include"],
                bootstyle="success-round-toggle",
                command=self.update_buttons,
            )
            checkbox.grid(row=0, column=0, sticky="w", padx=(12, 5), pady=5)
            # width=1 prevents long filenames from changing row-specific
            # grid column widths. All output entries now share an X coordinate.
            name = tk.Label(
                holder,
                text=row["path"].name,
                width=1,
                anchor="w",
                bg=bg,
                fg="#f2f2f2",
                font=("Segoe UI", 10),
            )
            name.grid(row=0, column=1, sticky="ew", padx=(7, 6))
            entry = tb.Entry(holder, textvariable=row["tab"], width=1)
            entry.grid(row=0, column=2, sticky="ew", padx=(7, 9), pady=5)
            progress_box = tk.Frame(holder, bg=bg)
            progress_box.grid(row=0, column=3, sticky="ew", padx=(7, 8))
            progress_box.columnconfigure(0, weight=1)
            file_bar = tb.Progressbar(
                progress_box, mode="determinate", bootstyle="success-striped", maximum=100, value=0
            )
            file_bar.grid(row=0, column=0, sticky="ew")
            state = tk.Label(
                progress_box,
                text="Ready",
                width=15,
                anchor="w",
                bg=bg,
                fg=INFO,
                font=("Segoe UI", 9),
            )
            state.grid(row=1, column=0, sticky="w", pady=(2, 0))
            row["ui"] = {"checkbox": checkbox, "entry": entry, "bar": file_bar, "state": state}
            for widget in (holder, name):
                widget.bind("<Button-1>", lambda event, i=index: self.select(i))
            if self.busy:
                checkbox.configure(state="disabled")
                entry.configure(state="disabled")
        self.update_buttons()

    def select(self, index):
        if self.busy:
            return
        self.selected_index = index
        self.render_rows()

    def move(self, direction):
        if self.busy:
            return
        i = self.selected_index
        if i is None or not 0 <= i + direction < len(self.rows):
            return
        self.rows[i], self.rows[i + direction] = self.rows[i + direction], self.rows[i]
        self.selected_index += direction
        self.render_rows()
        self.canvas.yview_moveto(max(0.0, (self.selected_index - 2) / max(len(self.rows), 1)))

    def sort_rows(self, mode):
        """Sort existing rows without losing tab edits, checks, or selection.

        Sorting is explicitly user-initiated: manually adjusted tab order is
        never silently reset during a save or checkbox change.
        """
        if self.busy or not self.rows:
            return
        selected = self.rows[self.selected_index] if self.selected_index is not None else None
        if mode == "alphabetical":
            self.rows.sort(key=lambda r: (r["path"].name.casefold(), r["path"].name))
            label = "alphabetically (A-Z)"
        elif mode == "calpads":
            self.rows.sort(key=lambda r: calpads_sort_key(r["path"].name))
            label = "by CALPADS report number"
        else:
            raise ValueError(f"Unsupported sort mode: {mode}")
        self.selected_index = (
            next((i for i, r in enumerate(self.rows) if r is selected), None)
            if selected is not None
            else None
        )
        self.render_rows()
        self.canvas.yview_moveto(0)
        self.set_status(f"Sorted {len(self.rows)} files {label}", SUCCESS)

    def set_all(self, enabled):
        if self.busy:
            return
        for row in self.rows:
            row["include"].set(enabled)
        self.update_buttons()

    def update_buttons(self):
        selected = sum(r["include"].get() for r in self.rows)
        self.count_label.configure(
            text=f"{selected} of {len(self.rows)} selected",
            foreground=SUCCESS if selected else WARNING,
        )
        if self.busy:
            self.action_hint.configure(
                text="Combining files - tab order is locked during import", foreground=WARNING
            )
        elif not self.rows:
            self.action_hint.configure(
                text="Choose a folder to load files before arranging tabs", foreground=WARNING
            )
        elif self.selected_index is None:
            self.action_hint.configure(
                text="Click a filename to select it, then use Move Up / Move Down", foreground=INFO
            )
        else:
            filename = self.rows[self.selected_index]["path"].name
            if len(filename) > 40:
                filename = filename[:37] + "..."
            self.action_hint.configure(
                text=f"Selected: {filename} - use Move Up / Move Down", foreground=SUCCESS
            )
        if not self.busy:
            for row in self.rows:
                ui = row.get("ui")
                if ui:
                    state = ui["state"].cget("text")
                    if state in ("Ready", "Excluded"):
                        included = row["include"].get()
                        ui["state"].configure(
                            text="Ready" if included else "Excluded",
                            fg=INFO if included else WARNING,
                        )
        self.save_button.configure(state="normal" if selected and not self.busy else "disabled")
        self.browse_button.configure(state="disabled" if self.busy else "normal")
        sort_state = "normal" if self.rows and not self.busy else "disabled"
        self.sort_alpha_button.configure(state=sort_state)
        self.sort_calpads_button.configure(state=sort_state)
        self.select_all_button.configure(state="disabled" if self.busy else "normal")
        self.clear_button.configure(state="disabled" if self.busy else "normal")
        self.index_check.configure(state="disabled" if self.busy else "normal")
        self.up_button.configure(
            state="normal"
            if not self.busy and self.selected_index is not None and self.selected_index > 0
            else "disabled"
        )
        self.down_button.configure(
            state="normal"
            if not self.busy
            and self.selected_index is not None
            and self.selected_index < len(self.rows) - 1
            else "disabled"
        )

    def reset_overall_progress(self):
        self.progress.stop()
        self.progress.configure(mode="determinate", maximum=100, value=0)
        self.state_dot.configure(bootstyle="warning")

    def set_row_state(self, row, label, color=WARNING, percent=None, pulse=False):
        ui = row["ui"]
        bar = ui["bar"]
        bar.stop()
        if pulse:
            bar.configure(mode="indeterminate", maximum=100, value=0)
            bar.start(12)
        else:
            bar.configure(mode="determinate", maximum=100, value=percent or 0)
        ui["state"].configure(text=label, fg=color)

    def save(self):
        if self.busy:
            return
        self.job_rows = [r for r in self.rows if r["include"].get()]
        self.file_timings = []
        rows = [{"path": r["path"], "tab": r["tab"].get().strip()} for r in self.job_rows]
        if not rows:
            return
        try:
            validate_names(rows, include_index=self.include_index.get())
        except ValueError as exc:
            messagebox.showerror("Worksheet names", str(exc), parent=self.root)
            return
        output = filedialog.asksaveasfilename(
            parent=self.root,
            title="Save combined workbook",
            defaultextension=".xlsx",
            initialfile="Excel Merge Output.xlsx",
            filetypes=[("Excel workbook", "*.xlsx")],
        )
        if not output:
            return
        output = Path(output)
        if output.resolve() in {r["path"].resolve() for r in self.rows}:
            messagebox.showerror(
                "Output file",
                "The output cannot overwrite a file from the source folder.",
                parent=self.root,
            )
            return
        include_index = self.include_index.get()
        self.busy = True
        self.active_file = None
        self.save_started = None
        self.progress.stop()
        self.progress.configure(mode="determinate", maximum=len(rows), value=0)
        self.state_dot.configure(bootstyle="warning")
        self.set_status("Starting workbook import...", WARNING)
        for row in self.rows:
            self.set_row_state(row, "Queued" if row in self.job_rows else "Skipped")
            row["ui"]["checkbox"].configure(state="disabled")
            row["ui"]["entry"].configure(state="disabled")
        self.update_buttons()

        def worker():
            try:
                combine(rows, output, self.jobs.put, include_index=include_index)
                self.jobs.put(("done", str(output), len(rows), include_index))
            except Exception as exc:
                self.jobs.put(("error", str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def tick(self):
        """Elapsed time updates even while openpyxl is busy parsing a large file."""
        if self.busy:
            if self.active_file is not None and self.active_started is not None:
                seconds = int(time.monotonic() - self.active_started)
                row = self.job_rows[self.active_file]
                if self.active_percent is None:
                    row["ui"]["state"].configure(text=f"{self.active_phase[:10]} {seconds}s")
                self.set_status(
                    f"{self.active_file + 1}/{len(self.job_rows)}  |  "
                    f"{row['path'].name}  |  {self.active_phase}"
                    f"  |  {seconds}s elapsed"
                    + (f"  |  {self.active_detail}" if self.active_detail else ""),
                    WARNING,
                )
            elif self.save_started is not None:
                seconds = int(time.monotonic() - self.save_started)
                self.set_status(f"Writing combined XLSX... {seconds}s elapsed", WARNING)
        try:
            self.root.after(350, self.tick)
        except tk.TclError:
            pass

    def poll(self):
        try:
            # Max per-poll work avoids hanging Tk while CSVs generate events.
            for _ in range(350):
                try:
                    job = self.jobs.get_nowait()
                except queue.Empty:
                    break
                kind = job[0]
                if kind == "progress":
                    _, completed, total, _ = job
                    if self.progress.cget("mode") == "determinate":
                        self.progress.configure(maximum=total, value=completed)
                elif kind == "file_start":
                    _, index, filename = job
                    self.active_file = index
                    self.active_started = time.monotonic()
                    self.active_phase = "Starting"
                    self.active_detail = ""
                    self.active_percent = None
                    self.set_row_state(
                        self.job_rows[index], "Opening...", color="#f3c46a", pulse=True
                    )
                    self.set_status(
                        f"{index + 1}/{len(self.job_rows)}  |  {filename}  |  Starting", WARNING
                    )
                elif kind == "file_phase":
                    _, index, stage = job
                    self.active_phase = stage
                    self.active_percent = None
                    self.active_detail = ""
                    self.set_row_state(
                        self.job_rows[index], "Working...", color="#f3c46a", pulse=True
                    )
                elif kind == "file_progress":
                    _, index, percent, detail = job
                    self.active_percent = percent
                    self.active_detail = detail
                    self.set_row_state(
                        self.job_rows[index],
                        f"{percent}%  |  {detail[:10]}",
                        color="#f2f2f2",
                        percent=percent,
                    )
                elif kind == "file_finished":
                    _, index, filename, elapsed, stages = job
                    self.file_timings.append((filename, elapsed, stages))
                    self.set_row_state(
                        self.job_rows[index], f"Done {elapsed:.1f}s  ✓", color=SUCCESS, percent=100
                    )
                    self.active_file = None
                    self.active_started = None
                    self.active_detail = ""
                    self.set_status(
                        f"{index + 1}/{len(self.job_rows)}  |  Completed {filename}"
                        f" in {elapsed:.1f}s",
                        SUCCESS,
                    )
                elif kind == "preparing_index":
                    self.set_status("Building Start Here index...", WARNING)
                elif kind == "saving_output":
                    self.active_file = None
                    self.save_started = time.monotonic()
                    self.progress.configure(mode="indeterminate", value=0)
                    self.progress.start(12)
                    self.set_status("Writing final combined workbook...", WARNING)
                elif kind == "done":
                    self.busy = False
                    self.active_file = None
                    self.save_started = None
                    self.progress.stop()
                    self.progress.configure(
                        mode="determinate", maximum=max(1, job[2]), value=job[2]
                    )
                    self.state_dot.configure(bootstyle="success")
                    self.set_status(
                        f"Saved {job[2]} imported worksheets" + (" + Start Here" if job[3] else ""),
                        SUCCESS,
                    )
                    for row in self.rows:
                        row["ui"]["checkbox"].configure(state="normal")
                        row["ui"]["entry"].configure(state="normal")
                    self.update_buttons()
                    slowest = sorted(self.file_timings, key=lambda record: record[1], reverse=True)[
                        :3
                    ]
                    detail_lines = []
                    for filename, elapsed, stages in slowest:
                        parts = [f"{filename}: {elapsed:.1f}s"]
                        for key in ("opening", "cells", "layout", "merges", "images"):
                            if key in stages:
                                parts.append(f"{key} {stages[key]:.1f}s")
                        detail_lines.append("  |  ".join(parts))
                    messagebox.showinfo(
                        "Workbook saved",
                        f"Combined {job[2]} source worksheets"
                        + (" and added Start Here." if job[3] else ".")
                        + f"\n\n{job[1]}"
                        + (
                            "\n\nSlowest source files / stages:\n" + "\n".join(detail_lines)
                            if detail_lines
                            else ""
                        ),
                        parent=self.root,
                    )
                elif kind == "error":
                    self.busy = False
                    self.progress.stop()
                    self.progress.configure(mode="determinate")
                    if self.active_file is not None:
                        self.set_row_state(
                            self.job_rows[self.active_file], "ERROR", color="#ff777e", percent=0
                        )
                    self.active_file = None
                    self.save_started = None
                    self.state_dot.configure(bootstyle="danger")
                    self.set_status("Save failed", DANGER)
                    for row in self.rows:
                        row["ui"]["checkbox"].configure(state="normal")
                        row["ui"]["entry"].configure(state="normal")
                    self.update_buttons()
                    messagebox.showerror("Save failed", job[1], parent=self.root)
        except tk.TclError:
            return
        self.root.after(100, self.poll)

    def close(self):
        if self.busy and not messagebox.askyesno(
            "Combining files", "A workbook is being created. Exit anyway?", parent=self.root
        ):
            return
        self.root.destroy()

    def start(self):
        self.root.mainloop()


if __name__ == "__main__":
    App().start()
