"""registrarY GUI — a Tkinter interface for registrarY's existing files.

Storage compatibility:
- Database: <name>.eL (JSON object)
- Custom schema: custom_schema-<name>.eLs (JSON object)
- Excel export: <name>.xlsx

The CLI source is not imported or modified. Reads are validated before any
write, and JSON writes use a temporary file plus os.replace() to avoid
partially-written database/schema files.
"""
from __future__ import annotations

import json
import math
import os
import re
import string
import tempfile
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Any

APP_TITLE = "registrarY | Records Workspace"
BG = "#0B1220"
SIDEBAR = "#101A2D"
PANEL = "#142238"
PANEL_ALT = "#192B45"
BORDER = "#263A58"
TEXT = "#E8EEF8"
MUTED = "#91A3BC"
ACCENT = "#6697FF"
ACCENT_HOVER = "#80A9FF"
GREEN = "#37C995"
RED = "#FF6B7D"
YELLOW = "#F4C46B"
FONT = ("Inter", 10)
FONT_BOLD = ("Inter", 10, "bold")
FONT_TITLE = ("Inter", 22, "bold")

DEFAULT_FIELDS = [
    ("Name", "str"),
    ("date_of_birth", "str"),
    ("father_name", "str"),
    ("mother_name", "str"),
]
VALID_TYPES = {"str", "int", "float"}
INVALID_NAME_CHARS = set('/\\:*?"<>|')


def validate_database_name(name: str) -> str:
    name = name.strip()
    if (
        not name
        or name in {".", ".."}
        or any(ch in INVALID_NAME_CHARS or ord(ch) < 32 for ch in name)
        or name.endswith(".")
    ):
        raise ValueError("Use a simple database name without path separators or special characters.")
    return name


def atomic_json_write(path: Path, payload: Any) -> None:
    """Write JSON safely without truncating the existing file on failure."""
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, temp_name = tempfile.mkstemp(prefix=f".{path.name}.", suffix=".tmp", dir=path.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as stream:
            json.dump(payload, stream, ensure_ascii=False, indent=4)
            stream.write("\n")
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temp_name, path)
    except Exception:
        try:
            os.unlink(temp_name)
        except OSError:
            pass
        raise


def read_json_object(path: Path, *, missing_ok: bool = False) -> dict[str, Any]:
    try:
        with path.open("r", encoding="utf-8") as stream:
            value = json.load(stream)
    except FileNotFoundError:
        if missing_ok:
            return {}
        raise
    if value is None:
        return {}
    if not isinstance(value, dict):
        raise ValueError(f"{path.name} must contain a JSON object.")
    return value


def infer_type(value: Any) -> str:
    if isinstance(value, bool):
        return "str"
    if isinstance(value, int):
        return "int"
    if isinstance(value, float):
        return "float"
    return "str"


def make_table(database: dict[str, Any], schema: dict[str, Any]) -> tuple[list[str], list[list[Any]]]:
    """Match registrarY's table_loader column-selection behavior."""
    field_names: list[str] = []
    for record in database.values():
        if isinstance(record, dict):
            for field in record:
                if field not in field_names:
                    field_names.append(field)

    schema_key = next(iter(schema), "Primary Key")
    schema_fields = list(schema.get(schema_key, {}).keys()) if isinstance(schema.get(schema_key, {}), dict) else []
    if schema_fields and any(field in field_names for field in schema_fields):
        headers = [schema_key] + schema_fields
    else:
        headers = ["Primary Key"] + field_names

    rows = []
    for key, record in database.items():
        record = record if isinstance(record, dict) else {}
        rows.append([key] + [record.get(field, "") for field in headers[1:]])
    return headers, rows


class RegistrarYApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1280x790")
        self.minsize(900, 620)
        self.configure(bg=BG)

        self.data_dir = Path.cwd()
        self.database_name: str | None = None
        self.search_var = tk.StringVar()
        self.db_label_var = tk.StringVar(value="No database selected")
        self.location_var = tk.StringVar(value=str(self.data_dir))
        self.status_var = tk.StringVar(value="Ready")
        self._visible_keys: list[str] = []
        self.records_tree: ttk.Treeview | None = None
        self.field_rows: list[tuple[ttk.Entry, ttk.Combobox]] = []

        self._style()
        self._build_shell()
        self.show_page("Dashboard")
        self.refresh_database_badge()

    # ---------------- UI shell ----------------
    def _style(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TLabel", background=BG, foreground=TEXT, font=FONT)
        style.configure("TButton", font=FONT_BOLD, padding=(11, 8), background=PANEL_ALT, foreground=TEXT, borderwidth=0)
        style.map("TButton", background=[("active", BORDER), ("disabled", PANEL)])
        style.configure("Accent.TButton", background=ACCENT, foreground="#081323", padding=(13, 9))
        style.map("Accent.TButton", background=[("active", ACCENT_HOVER)])
        style.configure("Danger.TButton", background="#542638", foreground="#FFDDE2")
        style.map("Danger.TButton", background=[("active", "#713044")])
        style.configure("Nav.TButton", anchor="w", background=SIDEBAR, foreground=MUTED, padding=(15, 11))
        style.map("Nav.TButton", background=[("active", PANEL_ALT)], foreground=[("active", TEXT)])
        style.configure("Treeview", background=PANEL, fieldbackground=PANEL, foreground=TEXT,
                        borderwidth=0, rowheight=33, font=FONT)
        style.configure("Treeview.Heading", background=PANEL_ALT, foreground=MUTED,
                        relief="flat", font=("Inter", 9, "bold"), padding=(9, 9))
        style.map("Treeview", background=[("selected", "#29456F")],
                  foreground=[("selected", "#FFFFFF")])
        style.configure("TEntry", padding=8, fieldbackground="#0E1A2C", foreground=TEXT)
        style.configure("TCombobox", padding=7, fieldbackground="#0E1A2C", foreground=TEXT)
        style.configure("Vertical.TScrollbar", background=PANEL_ALT, troughcolor=BG,
                        bordercolor=BG, arrowcolor=MUTED)
        style.configure("Horizontal.TScrollbar", background=PANEL_ALT, troughcolor=BG,
                        bordercolor=BG, arrowcolor=MUTED)

    def _build_shell(self) -> None:
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        sidebar = tk.Frame(self, bg=SIDEBAR, width=225, highlightthickness=1, highlightbackground=BORDER)
        sidebar.grid(row=0, column=0, sticky="nsew")
        sidebar.grid_propagate(False)

        brand = tk.Frame(sidebar, bg=SIDEBAR)
        brand.pack(fill="x", padx=20, pady=(24, 27))
        mark = tk.Canvas(brand, width=40, height=40, bg=SIDEBAR, highlightthickness=0)
        mark.pack(side="left")
        mark.create_rectangle(2, 2, 38, 38, fill=ACCENT, outline="")
        mark.create_text(20, 20, text="rY", fill="#081323", font=("Inter", 14, "bold"))
        tk.Label(brand, text="registrarY\nRECORDS WORKSPACE", bg=SIDEBAR, fg=TEXT,
                 justify="left", font=("Inter", 13, "bold")).pack(side="left", padx=10)

        tk.Label(sidebar, text="WORKSPACE", bg=SIDEBAR, fg="#607591",
                 font=("Inter", 8, "bold")).pack(anchor="w", padx=22, pady=(0, 8))
        self.nav_buttons: dict[str, ttk.Button] = {}
        for page, glyph in [("Dashboard", "◫"), ("Records", "▤"), ("Add record", "+"), ("Schema", "⌘"), ("Help", "?")]:
            button = ttk.Button(sidebar, text=f"  {glyph}   {page}", style="Nav.TButton",
                                command=lambda p=page: self.show_page(p))
            button.pack(fill="x", padx=11, pady=3)
            self.nav_buttons[page] = button

        tk.Frame(sidebar, bg=BORDER, height=1).pack(fill="x", padx=20, pady=(20, 16))
        tk.Label(sidebar, text="DATABASE", bg=SIDEBAR, fg="#607591",
                 font=("Inter", 8, "bold")).pack(anchor="w", padx=22, pady=(0, 7))
        ttk.Button(sidebar, text="＋   New database", style="Accent.TButton",
                   command=self.new_database).pack(fill="x", padx=15, pady=4)
        ttk.Button(sidebar, text="↗   Open database", style="Nav.TButton",
                   command=self.open_database).pack(fill="x", padx=11, pady=3)
        ttk.Button(sidebar, text="▣   Change folder", style="Nav.TButton",
                   command=self.change_folder).pack(fill="x", padx=11, pady=3)
        bottom = tk.Frame(sidebar, bg=SIDEBAR)
        bottom.pack(side="bottom", fill="x", padx=18, pady=18)
        tk.Frame(bottom, bg=BORDER, height=1).pack(fill="x", pady=(0, 11))
        tk.Label(bottom, text="LOCAL JSON STORAGE", bg=SIDEBAR, fg="#607591",
                 font=("Inter", 8, "bold")).pack(anchor="w")
        tk.Label(bottom, text="Your data stays on this device.", bg=SIDEBAR,
                 fg=MUTED, font=("Inter", 8)).pack(anchor="w", pady=(4, 0))

        main = tk.Frame(self, bg=BG)
        main.grid(row=0, column=1, sticky="nsew")
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(1, weight=1)
        header = tk.Frame(main, bg=BG)
        header.grid(row=0, column=0, sticky="ew", padx=30, pady=(23, 15))
        header.grid_columnconfigure(0, weight=1)
        self.page_title = tk.Label(header, text="Dashboard", bg=BG, fg=TEXT, font=FONT_TITLE)
        self.page_title.grid(row=0, column=0, sticky="w")
        self.page_subtitle = tk.Label(header, text="A clear view of your active records.",
                                       bg=BG, fg=MUTED, font=("Inter", 10))
        self.page_subtitle.grid(row=1, column=0, sticky="w", pady=(4, 0))
        dbbox = tk.Frame(header, bg=PANEL, padx=12, pady=8,
                         highlightthickness=1, highlightbackground=BORDER)
        dbbox.grid(row=0, column=1, rowspan=2, sticky="e")
        tk.Label(dbbox, text="ACTIVE DATABASE", bg=PANEL, fg=MUTED,
                 font=("Inter", 7, "bold")).pack(anchor="w")
        tk.Label(dbbox, textvariable=self.db_label_var, bg=PANEL, fg=TEXT,
                 font=FONT_BOLD).pack(anchor="w", pady=(3, 0))

        self.content = tk.Frame(main, bg=BG)
        self.content.grid(row=1, column=0, sticky="nsew", padx=30, pady=(0, 14))
        self.content.grid_columnconfigure(0, weight=1)
        self.content.grid_rowconfigure(0, weight=1)
        footer = tk.Frame(main, bg=BG)
        footer.grid(row=2, column=0, sticky="ew", padx=30, pady=(0, 13))
        tk.Frame(footer, bg=BORDER, height=1).pack(fill="x", pady=(0, 8))
        tk.Label(footer, textvariable=self.location_var, bg=BG, fg="#71839D",
                 font=("Inter", 8)).pack(side="left")
        tk.Label(footer, textvariable=self.status_var, bg=BG, fg=GREEN,
                 font=("Inter", 8, "bold")).pack(side="right")

    # ---------------- storage layer ----------------
    def db_path(self) -> Path:
        if not self.database_name:
            raise RuntimeError("No database is currently open.")
        return self.data_dir / f"{self.database_name}.eL"

    def schema_path(self) -> Path:
        if not self.database_name:
            raise RuntimeError("No database is currently open.")
        return self.data_dir / f"custom_schema-{self.database_name}.eLs"

    def load_db(self) -> dict[str, Any]:
        # Missing files are not silently treated as empty: that could cause data loss.
        return read_json_object(self.db_path())

    def save_db(self, data: dict[str, Any]) -> None:
        if not isinstance(data, dict):
            raise ValueError("Database data must be a JSON object.")
        atomic_json_write(self.db_path(), data)

    def load_schema(self) -> dict[str, Any]:
        path = self.schema_path()
        if not path.exists():
            return {}
        schema = read_json_object(path)
        if not schema:
            return {}
        if len(schema) != 1:
            raise ValueError("The custom schema must contain exactly one primary-key definition.")
        key, fields = next(iter(schema.items()))
        if not isinstance(key, str) or not key.strip() or not isinstance(fields, dict):
            raise ValueError("The custom schema has an invalid structure.")
        for field, dtype in fields.items():
            if not isinstance(field, str) or not field.strip() or dtype not in VALID_TYPES:
                raise ValueError(f"Invalid schema field or type: {field!r} / {dtype!r}")
        return schema

    def get_fields(self, database: dict[str, Any] | None = None) -> tuple[str, list[tuple[str, str]]]:
        schema = self.load_schema()
        if schema:
            primary, definitions = next(iter(schema.items()))
            fields = [(name, dtype) for name, dtype in definitions.items()]
            # Include fields already present in records but no longer listed in the schema.
            data = database if database is not None else self.load_db()
            for record in data.values():
                if isinstance(record, dict):
                    for name, value in record.items():
                        if name not in definitions and all(name != old for old, _ in fields):
                            fields.append((name, infer_type(value)))
            return primary, fields

        data = database if database is not None else self.load_db()
        names: list[str] = []
        for record in data.values():
            if isinstance(record, dict):
                for name in record:
                    if name not in names:
                        names.append(name)
        if not names:
            names = [name for name, _ in DEFAULT_FIELDS]
        sample = next((r for r in data.values() if isinstance(r, dict)), {})
        return "Roll Number", [(name, infer_type(sample.get(name, ""))) for name in names]

    def require_database(self) -> bool:
        if self.database_name:
            return True
        messagebox.showinfo("Choose a database", "Create a database or open an existing .eL file first.", parent=self)
        return False

    def refresh_database_badge(self) -> None:
        self.db_label_var.set(self.database_name or "No database selected")
        self.location_var.set(str(self.data_dir))

    # ---------------- shared UI helpers ----------------
    def panel(self, parent: tk.Widget, **kwargs: Any) -> tk.Frame:
        return tk.Frame(parent, bg=PANEL, highlightthickness=1, highlightbackground=BORDER, **kwargs)

    def clear_content(self) -> None:
        for child in self.content.winfo_children():
            child.destroy()

    def empty_state(self, parent: tk.Widget, title: str, detail: str) -> None:
        box = self.panel(parent, padx=25, pady=30)
        box.pack(fill="both", expand=True)
        tk.Label(box, text="▤", bg=PANEL, fg=ACCENT, font=("Inter", 32)).pack(pady=(0, 10))
        tk.Label(box, text=title, bg=PANEL, fg=TEXT, font=("Inter", 16, "bold")).pack()
        tk.Label(box, text=detail, bg=PANEL, fg=MUTED, font=FONT,
                 justify="center", wraplength=600).pack(pady=(8, 18))
        actions = tk.Frame(box, bg=PANEL)
        actions.pack()
        ttk.Button(actions, text="＋ Create database", style="Accent.TButton",
                   command=self.new_database).pack(side="left", padx=5)
        ttk.Button(actions, text="Open existing", command=self.open_database).pack(side="left", padx=5)

    def show_page(self, page: str) -> None:
        self.clear_content()
        subtitles = {
            "Dashboard": "A clear view of your active records.",
            "Records": "Browse, search, update and remove entries.",
            "Add record": "Add a new entry using the active database structure.",
            "Schema": "Define the fields and data types for a custom database.",
            "Help": "A quick guide to the registrarY workspace.",
        }
        self.page_title.configure(text=page)
        self.page_subtitle.configure(text=subtitles.get(page, "Manage your records."))
        for name, button in self.nav_buttons.items():
            button.configure(style="Accent.TButton" if name == page else "Nav.TButton")
        try:
            {"Dashboard": self.dashboard_page, "Records": self.records_page,
             "Add record": self.add_page, "Schema": self.schema_page,
             "Help": self.help_page}.get(page, self.help_page)()
        except (OSError, ValueError, json.JSONDecodeError) as exc:
            messagebox.showerror("Unable to display page", str(exc), parent=self)
            self.status_var.set("An error occurred")

    def build_table(self, parent: tk.Widget, database: dict[str, Any], height: int = 13) -> ttk.Treeview:
        wrap = self.panel(parent, padx=1, pady=1)
        wrap.pack(fill="both", expand=True)
        schema = self.load_schema() if self.database_name else {}
        headers, rows = make_table(database, schema)
        tree = ttk.Treeview(wrap, columns=headers, show="headings", height=height)
        for column in headers:
            tree.heading(column, text=column)
            tree.column(column, width=150, minwidth=95, stretch=True)
        ybar = ttk.Scrollbar(wrap, orient="vertical", command=tree.yview)
        xbar = ttk.Scrollbar(wrap, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=ybar.set, xscrollcommand=xbar.set)
        tree.grid(row=0, column=0, sticky="nsew", padx=(7, 0), pady=(7, 0))
        ybar.grid(row=0, column=1, sticky="ns", padx=(0, 7), pady=(7, 0))
        xbar.grid(row=1, column=0, sticky="ew", padx=(7, 0), pady=(0, 7))
        wrap.grid_rowconfigure(0, weight=1)
        wrap.grid_columnconfigure(0, weight=1)
        tree.tag_configure("odd", background="#172841")
        tree.tag_configure("even", background=PANEL)
        for index, row in enumerate(rows):
            display = [self.display_value(value) for value in row]
            tree.insert("", "end", iid=str(index), values=display,
                        tags=("odd" if index % 2 else "even",))
        return tree

    @staticmethod
    def display_value(value: Any) -> str:
        text = str(value)
        return text if len(text) <= 110 else text[:107] + "..."

    @staticmethod
    def coerce(raw: str, dtype: str) -> Any:
        if dtype == "int":
            return int(raw)
        if dtype == "float":
            value = float(raw)
            if not math.isfinite(value):
                raise ValueError("Float values must be finite numbers.")
            return value
        return raw

    @staticmethod
    def next_roll_number(existing: dict[str, Any]) -> str:
        for index in range(26 * 1000):
            candidate = string.ascii_uppercase[index // 1000] + f"{index % 1000 + 1:04d}"
            if candidate not in existing:
                return candidate
        raise ValueError("The A0001 roll-number format supports at most 26,000 records.")

    def add_form_fields(self, parent: tk.Widget, fields: list[tuple[str, str]],
                        initial: dict[str, Any] | None = None) -> dict[str, ttk.Entry]:
        entries: dict[str, ttk.Entry] = {}
        for field, dtype in fields:
            line = tk.Frame(parent, bg=PANEL)
            line.pack(fill="x", pady=6)
            tk.Label(line, text=field, bg=PANEL, fg=TEXT, font=FONT_BOLD,
                     width=22, anchor="w").pack(side="left")
            entry = ttk.Entry(line)
            entry.pack(side="left", fill="x", expand=True, ipady=3)
            if initial is not None and field in initial:
                entry.insert(0, str(initial[field]))
            entry._registrary_dtype = dtype  # type: ignore[attr-defined]
            entries[field] = entry
        return entries

    def selected_key(self) -> str | None:
        tree = self.records_tree
        if tree is None or not tree.winfo_exists() or not tree.selection():
            messagebox.showinfo("Select a record", "Select a record in the table first.", parent=self)
            return None
        try:
            index = int(tree.selection()[0])
            return self._visible_keys[index]
        except (ValueError, IndexError):
            messagebox.showerror("Selection changed", "Refresh the records list and try again.", parent=self)
            return None

    # ---------------- dashboard and records ----------------
    def dashboard_page(self) -> None:
        if not self.database_name:
            self.empty_state(self.content, "Welcome to registrarY",
                             "Create a database or open an existing .eL file. The GUI uses the same JSON file formats as the original CLI.")
            return
        database = self.load_db()
        _, fields = self.get_fields(database)
        top = tk.Frame(self.content, bg=BG)
        top.pack(fill="x", pady=(0, 16))
        cards = [
            ("TOTAL RECORDS", f"{len(database):,}", "Saved entries"),
            ("DATA FIELDS", str(len(fields)), "Active columns"),
            ("DATABASE TYPE", "CUSTOM" if self.load_schema() else "STANDARD", "Current structure"),
        ]
        for index, (label, value, note) in enumerate(cards):
            card = self.panel(top, padx=18, pady=15)
            card.pack(side="left", fill="both", expand=True, padx=(0 if index == 0 else 9, 0))
            tk.Label(card, text=label, bg=PANEL, fg=MUTED, font=("Inter", 8, "bold")).pack(anchor="w")
            tk.Label(card, text=value, bg=PANEL, fg=TEXT, font=("Inter", 23, "bold")).pack(anchor="w", pady=(6, 1))
            tk.Label(card, text=note, bg=PANEL, fg="#7287A4", font=("Inter", 8)).pack(anchor="w")

        section = tk.Frame(self.content, bg=BG)
        section.pack(fill="both", expand=True)
        heading = tk.Frame(section, bg=BG)
        heading.pack(fill="x", pady=(0, 9))
        tk.Label(heading, text="Recent records", bg=BG, fg=TEXT,
                 font=("Inter", 14, "bold")).pack(side="left")
        ttk.Button(heading, text="Export Excel", command=self.export_excel).pack(side="right")
        ttk.Button(heading, text="Create default students", command=self.create_default_wizard).pack(side="right", padx=6)
        ttk.Button(heading, text="View all records →",
                   command=lambda: self.show_page("Records")).pack(side="right", padx=6)
        recent = dict(list(database.items())[-10:])
        self.build_table(section, recent, height=9)

    def records_page(self) -> None:
        if not self.require_database():
            self.empty_state(self.content, "No database open", "Open a database to view its records.")
            return
        bar = tk.Frame(self.content, bg=BG)
        bar.pack(fill="x", pady=(0, 11))
        search = ttk.Entry(bar, textvariable=self.search_var, width=32)
        search.pack(side="left", ipady=3)
        search.bind("<Return>", lambda _event: self.refresh_records())
        ttk.Button(bar, text="Search", style="Accent.TButton", command=self.refresh_records).pack(side="left", padx=6)
        ttk.Button(bar, text="Clear", command=self.clear_search).pack(side="left")
        ttk.Button(bar, text="＋ Add record", command=lambda: self.show_page("Add record")).pack(side="right")
        ttk.Button(bar, text="Delete selected", style="Danger.TButton", command=self.delete_selected).pack(side="right", padx=6)
        ttk.Button(bar, text="Edit selected", command=self.edit_selected).pack(side="right", padx=6)
        self.records_host = tk.Frame(self.content, bg=BG)
        self.records_host.pack(fill="both", expand=True)
        self.refresh_records()

    def refresh_records(self) -> None:
        if not hasattr(self, "records_host") or not self.records_host.winfo_exists():
            return
        for child in self.records_host.winfo_children():
            child.destroy()
        database = self.load_db()
        query = self.search_var.get().strip().casefold()
        if query:
            database = {
                key: value for key, value in database.items()
                if query in str(key).casefold()
                or (isinstance(value, dict) and any(query in str(item).casefold() for item in value.values()))
            }
        self._visible_keys = list(database.keys())
        self.records_tree = None
        if not database:
            self.empty_state(self.records_host, "No matching records",
                             "Try a different search, or add a new record.")
            return
        self.records_tree = self.build_table(self.records_host, database, height=15)
        self.records_tree.bind("<Double-1>", lambda _event: self.edit_selected())

    def clear_search(self) -> None:
        self.search_var.set("")
        self.refresh_records()

    # ---------------- CRUD ----------------
    def add_page(self) -> None:
        if not self.require_database():
            self.empty_state(self.content, "No database open", "Create or open a database before adding records.")
            return
        database = self.load_db()
        primary_name, fields = self.get_fields(database)
        custom = bool(self.load_schema())
        outer = self.panel(self.content, padx=23, pady=20)
        outer.pack(fill="both", expand=True)
        tk.Label(outer, text="New record", bg=PANEL, fg=TEXT,
                 font=("Inter", 16, "bold")).pack(anchor="w")
        description = f"Enter a unique {primary_name}, then complete the fields." if custom else "The roll number is generated automatically in A0001 format."
        tk.Label(outer, text=description, bg=PANEL, fg=MUTED, font=FONT).pack(anchor="w", pady=(5, 15))
        key_entry = None
        if custom:
            line = tk.Frame(outer, bg=PANEL)
            line.pack(fill="x", pady=(0, 7))
            tk.Label(line, text=primary_name, bg=PANEL, fg=TEXT,
                     font=FONT_BOLD, width=22, anchor="w").pack(side="left")
            key_entry = ttk.Entry(line)
            key_entry.pack(side="left", fill="x", expand=True, ipady=3)
        entries = self.add_form_fields(outer, fields)

        def save() -> None:
            try:
                current = self.load_db()
                if custom:
                    assert key_entry is not None
                    key = key_entry.get().strip()
                    if not key:
                        raise ValueError(f"{primary_name} cannot be empty.")
                else:
                    key = self.next_roll_number(current)
                if key in current:
                    raise ValueError(f"Record {key} already exists.")
                record = {
                    field: self.coerce(entry.get().strip(), getattr(entry, "_registrary_dtype", "str"))
                    for field, entry in entries.items()
                }
                current[key] = record
                self.save_db(current)
                self.status_var.set(f"Saved record {key}")
                messagebox.showinfo("Record saved", f"Record {key} was saved successfully.", parent=self)
                self.show_page("Records")
            except (ValueError, OSError, RuntimeError) as exc:
                messagebox.showerror("Unable to save record", str(exc), parent=self)

        actions = tk.Frame(outer, bg=PANEL)
        actions.pack(fill="x", pady=(18, 0))
        ttk.Button(actions, text="Save record", style="Accent.TButton", command=save).pack(side="left")
        ttk.Button(actions, text="Cancel", command=lambda: self.show_page("Records")).pack(side="left", padx=7)

    def edit_selected(self) -> None:
        key = self.selected_key()
        if key is None:
            return
        try:
            database = self.load_db()
            record = database.get(key)
            if not isinstance(record, dict):
                raise ValueError("This record does not contain a valid object and cannot be edited.")
            _, fields = self.get_fields(database)
            # Include schema fields absent from this older record; retain unknown legacy fields too.
            dialog_fields = list(fields)
            for name, value in record.items():
                if all(name != existing for existing, _ in dialog_fields):
                    dialog_fields.append((name, infer_type(value)))
            dialog = tk.Toplevel(self)
            dialog.title(f"Edit record · {key}")
            dialog.configure(bg=BG)
            dialog.geometry("590x590")
            dialog.minsize(470, 400)
            dialog.transient(self)
            dialog.grab_set()
            body = self.panel(dialog, padx=22, pady=18)
            body.pack(fill="both", expand=True, padx=15, pady=15)
            tk.Label(body, text=f"Edit record  {key}", bg=PANEL, fg=TEXT,
                     font=("Inter", 16, "bold")).pack(anchor="w")
            tk.Label(body, text="The primary key stays unchanged.", bg=PANEL,
                     fg=MUTED, font=FONT).pack(anchor="w", pady=(4, 12))

            # A scrollable form keeps large custom schemas usable.
            canvas = tk.Canvas(body, bg=PANEL, highlightthickness=0)
            scrollbar = ttk.Scrollbar(body, orient="vertical", command=canvas.yview)
            fields_frame = tk.Frame(canvas, bg=PANEL)
            fields_frame.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
            canvas.create_window((0, 0), window=fields_frame, anchor="nw")
            canvas.configure(yscrollcommand=scrollbar.set)
            canvas.pack(side="left", fill="both", expand=True)
            scrollbar.pack(side="right", fill="y")
            entries = self.add_form_fields(fields_frame, dialog_fields, record)

            def save() -> None:
                try:
                    latest = self.load_db()
                    if key not in latest:
                        raise ValueError("This record was removed by another action.")
                    updated = dict(latest[key]) if isinstance(latest[key], dict) else {}
                    for field, entry in entries.items():
                        updated[field] = self.coerce(entry.get().strip(), getattr(entry, "_registrary_dtype", "str"))
                    latest[key] = updated
                    self.save_db(latest)
                    dialog.destroy()
                    self.status_var.set(f"Updated record {key}")
                    self.refresh_records()
                except (ValueError, OSError, RuntimeError) as exc:
                    messagebox.showerror("Unable to update record", str(exc), parent=dialog)

            ttk.Button(body, text="Save changes", style="Accent.TButton", command=save).pack(anchor="w", pady=(10, 0))
        except (ValueError, OSError, RuntimeError) as exc:
            messagebox.showerror("Unable to edit record", str(exc), parent=self)

    def delete_selected(self) -> None:
        key = self.selected_key()
        if key is None:
            return
        if not messagebox.askyesno("Delete record", f"Permanently delete record {key}?",
                                   icon="warning", parent=self):
            return
        try:
            database = self.load_db()
            if key not in database:
                raise ValueError("The selected record no longer exists.")
            del database[key]
            self.save_db(database)
            self.status_var.set(f"Deleted record {key}")
            self.refresh_records()
        except (ValueError, OSError, RuntimeError) as exc:
            messagebox.showerror("Unable to delete record", str(exc), parent=self)

    # ---------------- schema editor ----------------
    def schema_page(self) -> None:
        if not self.require_database():
            self.empty_state(self.content, "No database open", "Open or create a database to define its custom schema.")
            return
        existing = self.load_schema()
        outer = self.panel(self.content, padx=23, pady=19)
        outer.pack(fill="both", expand=True)
        tk.Label(outer, text="Custom schema designer", bg=PANEL, fg=TEXT,
                 font=("Inter", 16, "bold")).pack(anchor="w")
        tk.Label(outer, text="Saved in the original custom_schema-<database>.eLs format.",
                 bg=PANEL, fg=MUTED, font=FONT).pack(anchor="w", pady=(5, 14))
        key_line = tk.Frame(outer, bg=PANEL)
        key_line.pack(fill="x", pady=(0, 12))
        tk.Label(key_line, text="Primary key", bg=PANEL, fg=TEXT,
                 font=FONT_BOLD, width=18, anchor="w").pack(side="left")
        key_entry = ttk.Entry(key_line)
        key_entry.pack(side="left", fill="x", expand=True, ipady=3)
        if existing:
            key_entry.insert(0, next(iter(existing)))
        tk.Frame(outer, bg=BORDER, height=1).pack(fill="x", pady=(0, 10))
        tk.Label(outer, text="FIELDS", bg=PANEL, fg=MUTED,
                 font=("Inter", 8, "bold")).pack(anchor="w", pady=(0, 5))
        rows_host = tk.Frame(outer, bg=PANEL)
        rows_host.pack(fill="both", expand=True)
        self.field_rows = []

        def remove_row(row: tk.Widget, entry: ttk.Entry) -> None:
            self.field_rows = [(e, c) for e, c in self.field_rows if e is not entry]
            row.destroy()

        def add_field(name: str = "", dtype: str = "str") -> None:
            row = tk.Frame(rows_host, bg=PANEL)
            row.pack(fill="x", pady=3)
            entry = ttk.Entry(row)
            entry.pack(side="left", fill="x", expand=True, ipady=3)
            entry.insert(0, name)
            combo = ttk.Combobox(row, values=("str", "int", "float"), state="readonly", width=9)
            combo.set(dtype if dtype in VALID_TYPES else "str")
            combo.pack(side="left", padx=8)
            ttk.Button(row, text="Remove", command=lambda: remove_row(row, entry)).pack(side="left")
            self.field_rows.append((entry, combo))

        if existing:
            for field, dtype in next(iter(existing.values())).items():
                add_field(field, dtype)
        else:
            add_field("name", "str")
            add_field("age", "int")

        tools = tk.Frame(outer, bg=PANEL)
        tools.pack(fill="x", pady=(12, 0))
        ttk.Button(tools, text="＋ Add field", command=add_field).pack(side="left")

        def save_schema() -> None:
            primary = key_entry.get().strip()
            if not primary:
                messagebox.showerror("Invalid schema", "Primary key name cannot be empty.", parent=self)
                return
            definitions: dict[str, str] = {}
            try:
                for entry, combo in self.field_rows:
                    field, dtype = entry.get().strip(), combo.get()
                    if not field:
                        raise ValueError("Field names cannot be empty.")
                    if field == primary:
                        raise ValueError("A field cannot have the same name as the primary key.")
                    if field in definitions:
                        raise ValueError(f"Duplicate field name: {field}")
                    if dtype not in VALID_TYPES:
                        raise ValueError(f"Unsupported data type: {dtype}")
                    definitions[field] = dtype
                if not definitions:
                    raise ValueError("Add at least one field.")
                schema = {primary: definitions}
                atomic_json_write(self.schema_path(), schema)
                self.status_var.set("Custom schema saved")
                messagebox.showinfo("Schema saved", f"Saved {self.schema_path().name}.", parent=self)
                self.show_page("Dashboard")
            except (ValueError, OSError) as exc:
                messagebox.showerror("Unable to save schema", str(exc), parent=self)

        ttk.Button(tools, text="Save schema", style="Accent.TButton",
                   command=save_schema).pack(side="right")
        if existing:
            tk.Label(outer, text="Existing records are not rewritten when the schema changes.",
                     bg=PANEL, fg=YELLOW, font=("Inter", 8)).pack(anchor="w", pady=(12, 0))

    # ---------------- database management ----------------
    def activate_database(self, path: Path) -> None:
        # Validate before changing the active database or folder.
        read_json_object(path)
        self.data_dir = path.parent.resolve()
        self.database_name = path.stem
        self.refresh_database_badge()
        self.status_var.set(f"Opened {path.name}")
        self.show_page("Dashboard")

    def new_database(self) -> None:
        raw = simpledialog.askstring("New database", "Enter a database name (without .eL):", parent=self)
        if raw is None:
            return
        try:
            name = validate_database_name(raw)
            path = self.data_dir / f"{name}.eL"
            if path.exists():
                # Validate the existing file; never silently replace it.
                read_json_object(path)
                if not messagebox.askyesno("Database exists", f"{path.name} already exists. Open it?", parent=self):
                    return
            else:
                atomic_json_write(path, {})
            self.activate_database(path)
        except (ValueError, OSError) as exc:
            messagebox.showerror("Cannot create/open database", str(exc), parent=self)

    def open_database(self) -> None:
        selected = filedialog.askopenfilename(
            parent=self, title="Open registrarY database", initialdir=str(self.data_dir),
            filetypes=[("registrarY databases (*.eL)", "*.eL")],
        )
        if not selected:
            return
        try:
            self.activate_database(Path(selected))
        except (ValueError, OSError, json.JSONDecodeError) as exc:
            messagebox.showerror("Cannot open database", str(exc), parent=self)

    def change_folder(self) -> None:
        folder = filedialog.askdirectory(parent=self, title="Choose folder containing .eL databases",
                                         initialdir=str(self.data_dir))
        if not folder:
            return
        self.data_dir = Path(folder).resolve()
        self.database_name = None
        self.refresh_database_badge()
        self.status_var.set("Database folder changed")
        self.show_page("Dashboard")

    # ---------------- default student wizard / export ----------------
    def create_default_wizard(self) -> None:
        if not self.require_database():
            return
        try:
            if self.load_schema():
                messagebox.showwarning("Custom schema is active",
                    "This database has a custom schema. Use a separate standard database for default student records.",
                    parent=self)
                return
            count = simpledialog.askinteger("Create default student records",
                "How many student records should be created?", minvalue=1, maxvalue=26000, parent=self)
            if count is None:
                return
            dialog = tk.Toplevel(self)
            dialog.title("Default student records")
            dialog.configure(bg=BG)
            dialog.geometry("570x510")
            dialog.transient(self)
            dialog.grab_set()
            panel = self.panel(dialog, padx=22, pady=20)
            panel.pack(fill="both", expand=True, padx=15, pady=15)
            state = {"index": 0, "records": []}
            progress = tk.Label(panel, text=f"Student 1 of {count}", bg=PANEL,
                                fg=ACCENT, font=FONT_BOLD)
            progress.pack(anchor="w")
            tk.Label(panel, text="Create default student records", bg=PANEL, fg=TEXT,
                     font=("Inter", 16, "bold")).pack(anchor="w", pady=(8, 5))
            tk.Label(panel, text="Each student receives the original sequential A0001-style roll number.",
                     bg=PANEL, fg=MUTED, font=FONT, wraplength=470).pack(anchor="w", pady=(0, 13))
            entries = self.add_form_fields(panel, DEFAULT_FIELDS)
            actions = tk.Frame(panel, bg=PANEL)
            actions.pack(fill="x", pady=(17, 0))

            def next_student() -> None:
                try:
                    record = {name: entry.get().strip() for name, entry in entries.items()}
                    if any(not value for value in record.values()):
                        raise ValueError("Complete all four student fields before continuing.")
                    state["records"].append(record)
                    state["index"] += 1
                    if state["index"] < count:
                        progress.configure(text=f"Student {state['index'] + 1} of {count}")
                        for entry in entries.values():
                            entry.delete(0, "end")
                        return
                    database = self.load_db()
                    # Preflight all keys before writing anything.
                    for item in state["records"]:
                        key = self.next_roll_number(database)
                        database[key] = item
                    self.save_db(database)
                    dialog.destroy()
                    self.status_var.set(f"Created {count} student record(s)")
                    messagebox.showinfo("Records created", f"Saved {count} student record(s).", parent=self)
                    self.show_page("Dashboard")
                except (ValueError, OSError, RuntimeError) as exc:
                    messagebox.showerror("Unable to create records", str(exc), parent=dialog)

            ttk.Button(actions, text="Save student & continue", style="Accent.TButton",
                       command=next_student).pack(side="left")
            ttk.Button(actions, text="Cancel", command=dialog.destroy).pack(side="left", padx=8)
        except (ValueError, OSError) as exc:
            messagebox.showerror("Unable to start wizard", str(exc), parent=self)

    def export_excel(self) -> None:
        if not self.require_database():
            return
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font
            database = self.load_db()
            headers, rows = make_table(database, self.load_schema())
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = self.database_name[:31]
            if headers:
                sheet.append(headers)
                for cell in sheet[1]:
                    cell.font = Font(bold=True)
            for row in rows:
                sheet.append(row)
            output = self.data_dir / f"{self.database_name}.xlsx"
            workbook.save(output)
            self.status_var.set(f"Exported {output.name}")
            messagebox.showinfo("Export complete", f"Excel file saved to:\n{output}", parent=self)
        except ImportError:
            messagebox.showerror("openpyxl is required",
                "Install it with: python -m pip install openpyxl", parent=self)
        except (OSError, ValueError, RuntimeError) as exc:
            messagebox.showerror("Export failed", str(exc), parent=self)

    # ---------------- help ----------------
    def help_page(self) -> None:
        panel = self.panel(self.content, padx=23, pady=20)
        panel.pack(fill="both", expand=True)
        tk.Label(panel, text="Built for registrarY's existing data files", bg=PANEL,
                 fg=TEXT, font=("Inter", 16, "bold")).pack(anchor="w")
        tk.Label(panel,
                 text="The GUI reads and writes the same JSON file formats as the CLI. It does not import or start the CLI menu.",
                 bg=PANEL, fg=MUTED, font=FONT, wraplength=760, justify="left").pack(anchor="w", pady=(7, 16))
        items = [
            ("Database", "<name>.eL — JSON object containing the records."),
            ("Custom schema", "custom_schema-<name>.eLs — primary key and field data types."),
            ("Default records", "Name, date_of_birth, father_name and mother_name with A0001-style keys."),
            ("Supported types", "str, int and float for custom fields."),
            ("Excel export", "Exports the active database to <name>.xlsx; requires openpyxl."),
            ("Data safety", "Malformed database JSON is rejected. Writes use a temporary file and atomic replacement."),
        ]
        for title, detail in items:
            row = tk.Frame(panel, bg=PANEL_ALT, padx=13, pady=10)
            row.pack(fill="x", pady=4)
            tk.Label(row, text=title, bg=PANEL_ALT, fg=ACCENT_HOVER, font=FONT_BOLD).pack(anchor="w")
            tk.Label(row, text=detail, bg=PANEL_ALT, fg=TEXT, font=FONT,
                     justify="left", wraplength=760).pack(anchor="w", pady=(3, 0))
        actions = tk.Frame(panel, bg=PANEL)
        actions.pack(fill="x", pady=(15, 0))
        ttk.Button(actions, text="Export current database", style="Accent.TButton",
                   command=self.export_excel).pack(side="left")
        ttk.Button(actions, text="Create default student records",
                   command=self.create_default_wizard).pack(side="left", padx=8)


def main() -> None:
    app = RegistrarYApp()
    app.mainloop()


if __name__ == "__main__":
    main()
