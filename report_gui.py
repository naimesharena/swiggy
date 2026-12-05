"""Explorer-style file picker for the Swiggy annexure reports.

Double-click `build_reports.py` (or `run_reports.pyw`) and a normal desktop
window opens with a folder tree on the left and the files of the selected
folder on the right — exactly like picking files in Windows Explorer:

  * walk to any folder (drives, home, the project folder), type a path, or
    go up a level; double-click a folder to open it;
  * select one or several workbooks (Ctrl/Shift-click) and press
    "Add selected" (or just double-click a file);
  * the chosen files collect in the "Selected annexures" list, which shows
    the outlet, payout period, orders and net payout for each one, so the
    right weeks are easy to spot before you build anything;
  * duplicates (the same annexure kept in two folders) are marked and read
    once, so totals are never counted twice;
  * choose the GST rate and output folder, press Generate reports.

Tkinter ships with the standard Python installers on Windows and macOS, so
there is nothing extra to install.  If it is missing (some Linux systems
split it into python3-tk) the tool falls back to the terminal menu; `--ui`
still serves the browser version.
"""
import os
import queue
import re
import subprocess
import sys
import threading
from datetime import datetime

import build_reports as core

APP_TITLE = "Swiggy payout reports"
EXCEL_SUFFIXES = (".xlsx", ".xlsm", ".xls")
FOLDER_ICON = "\U0001F4C1"      # open file folder
IGNORED_DIRS = {"__pycache__", "node_modules", ".venv", "venv", "env",
                "System Volume Information", "$RECYCLE.BIN", "site-packages"}


# --------------------------------------------------------------------------
# Small pure helpers (also used by the tests)
# --------------------------------------------------------------------------
def money(value):
    try:
        return "\u20b9{:,.2f}".format(float(value))
    except (TypeError, ValueError):
        return ""


def human_size(size):
    try:
        size = float(size)
    except (TypeError, ValueError):
        return ""
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024 or unit == "GB":
            return "{:,.0f} {}".format(size, unit) if unit == "B" else "{:,.1f} {}".format(size, unit)
        size /= 1024.0
    return ""


def quick_meta(name):
    """Outlet id and cycle date read from 'invoice_Annexure_<id>_<ddmmyyyy>_…'.

    Cheap enough to run for every file in a folder (no workbook is opened);
    the authoritative period, orders and payout arrive when the file is
    added to the selection.
    """
    match = re.match(r"invoice[_\-\s]*annexure[_\-\s]*(\d{6,})[_\-\s]*(\d{8})", name, re.I)
    if not match:
        return "", ""
    outlet, stamp = match.group(1), match.group(2)
    try:
        when = datetime.strptime(stamp, "%d%m%Y")
        return outlet, when.strftime("%d %b %Y")
    except ValueError:
        return outlet, ""


def is_folder_name(name):
    return not name.startswith(".") and name not in IGNORED_DIRS


def describe(paths):
    """Read the Summary sheet of each file (slow - call it on a worker)."""
    return core.describe_files(list(paths))


def selectable(row):
    return bool(row.get("ok")) and not row.get("dup_of")


def duplicate_signature(row):
    return (row.get("gstin"), str(row.get("period") or "").strip().lower(),
            str(row.get("orders")), round(float(row.get("payout") or 0), 2))


def summarise(rows, paths):
    """Orders and payout for the given paths, counting a duplicate once."""
    orders = 0.0
    payout = 0.0
    seen = set()
    for row in rows:
        if row["path"] not in paths or not row.get("ok"):
            continue
        key = duplicate_signature(row)
        if key in seen:
            continue
        seen.add(key)
        orders += float(row.get("orders") or 0)
        payout += float(row.get("payout") or 0)
    return int(orders), payout


def open_path(path):
    """Open a file or folder with the operating system's default program."""
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # noqa: S606 - the normal Windows way
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
        return True
    except Exception:  # noqa: BLE001 - never let a viewer error break the app
        return False


def _roots():
    """Starting points for the folder tree."""
    roots = []
    if os.name == "nt":
        try:
            drives = list(os.listdrives())          # Python 3.12+
        except AttributeError:
            import string
            drives = [letter + ":\\" for letter in string.ascii_uppercase
                      if os.path.exists(letter + ":\\")]
        roots.extend((drive, drive) for drive in drives)
    else:
        roots.append(("/", "/"))
        home = os.path.expanduser("~")
        if home not in ("/", ""):
            roots.append(("Home", home))
    roots.append(("Project folder", core.BASE_DIR))
    seen, unique = set(), []
    for label, path in roots:
        if path not in seen:
            seen.add(path)
            unique.append((label, path))
    return unique


# --------------------------------------------------------------------------
# The window
# --------------------------------------------------------------------------
def run(folder=None, outdir=None, gst_rate=None):
    """Open the picker.  Returns False when there is no display / no tkinter."""
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox, ttk
        from tkinter import font as tkfont
    except Exception:  # noqa: BLE001 - tkinter is optional
        return False

    try:
        root = tk.Tk()
    except Exception:  # noqa: BLE001 - e.g. a headless server, no DISPLAY
        return False

    folder = os.path.abspath(folder or core.BASE_DIR)
    outdir = os.path.abspath(outdir or core.OUT_DIR)
    display_outdir = outdir
    try:
        if os.path.commonpath([outdir, core.BASE_DIR]) == core.BASE_DIR:
            display_outdir = os.path.relpath(outdir, core.BASE_DIR)
    except ValueError:  # different drive on Windows
        pass

    try:
        base = tkfont.nametofont("TkDefaultFont")
        base.configure(size=10)
        family = base.actual("family")
        bold = tkfont.Font(family=family, size=10, weight="bold")
        small = tkfont.Font(family=family, size=9)
        title_font = tkfont.Font(family=family, size=14, weight="bold")
    except Exception:  # noqa: BLE001
        bold = small = title_font = None

    root.title(APP_TITLE)
    root.minsize(940, 640)
    try:
        width, height = 1160, 820
        x = max(0, (root.winfo_screenwidth() - width) // 2)
        y = max(0, (root.winfo_screenheight() - height) // 3)
        root.geometry("{}x{}+{}+{}".format(width, height, x, y))
    except Exception:  # noqa: BLE001
        root.geometry("1160x820")

    app = App(root, folder, display_outdir, gst_rate, ttk, tk, filedialog, messagebox,
              bold=bold, small=small, title_font=title_font)
    app.start()
    root.mainloop()
    return True


class App:
    """Folder tree + file list + a basket of chosen annexures."""

    def __init__(self, root, folder, outdir, gst_rate, ttk, tk, filedialog,
                 messagebox, bold=None, small=None, title_font=None):
        self.root = root
        self.folder = os.path.abspath(folder)
        self.ttk = ttk
        self.tk = tk
        self.filedialog = filedialog
        self.messagebox = messagebox
        self.bold = bold
        self.small = small
        self.title_font = title_font

        self.added = {}                 # path -> {"row": described row or None, "dup": bool}
        self.info_cache = {}            # path -> described row
        self.reading = 0
        self.pending = set()
        self.busy = False
        self.revealing = False
        self.loaded_once = False
        self.last_outdir = ""
        self.events = queue.Queue()

        self.path_var = tk.StringVar(value=self.folder)
        self.status_var = tk.StringVar(value="")
        self.count_var = tk.StringVar(value="Nothing selected")
        self.outdir_var = tk.StringVar(value=outdir)
        initial_rate = "auto"
        if gst_rate not in (None, "", "auto"):
            try:
                initial_rate = "{:g}".format(float(gst_rate))
            except (TypeError, ValueError):
                initial_rate = "auto"
        self.rate_var = tk.StringVar(value=initial_rate)
        self.csv_var = tk.BooleanVar(value=True)
        self.filter_var = tk.StringVar(value="Excel workbooks")

        self._build()

    # -- layout ------------------------------------------------------------
    def _build(self):
        ttk, tk = self.ttk, self.tk
        try:
            style = ttk.Style()
            style.configure("Treeview", rowheight=24)
            style.configure("Accent.TButton", padding=(12, 6))
        except Exception:  # noqa: BLE001 - styling must never break the window
            pass

        outer = ttk.Frame(self.root, padding=(14, 12, 14, 10))
        outer.pack(fill="both", expand=True)

        head = ttk.Frame(outer)
        head.pack(fill="x", pady=(0, 10))
        headline = ttk.Label(head, text="Swiggy payout reports")
        if self.title_font:
            headline.configure(font=self.title_font)
        headline.pack(anchor="w")
        ttk.Label(head, text="Choose the weekly annexures from any folder, then build the reports.",
                  foreground="#555555").pack(anchor="w", pady=(2, 0))

        # ---- toolbar: up / home / path / filter --------------------------
        toolbar = ttk.Frame(outer)
        toolbar.pack(fill="x", pady=(0, 8))
        ttk.Button(toolbar, text="\u2191 Up", width=7, command=self.go_up).pack(side="left")
        ttk.Button(toolbar, text="\U0001F3E0 Project", width=11,
                   command=lambda: self.navigate(core.BASE_DIR)).pack(side="left", padx=(6, 0))
        self.path_entry = ttk.Entry(toolbar, textvariable=self.path_var)
        self.path_entry.pack(side="left", fill="x", expand=True, padx=(10, 6))
        self.path_entry.bind("<Return>", self._on_path_enter)
        ttk.Button(toolbar, text="Go", width=5,
                   command=lambda: self.navigate(self.path_var.get())).pack(side="left")
        self.type_box = ttk.Combobox(toolbar, textvariable=self.filter_var, state="readonly",
                                     width=17, values=("Excel workbooks", "All files"))
        self.type_box.pack(side="left", padx=(8, 0))
        self.type_box.bind("<<ComboboxSelected>>", lambda e: self.list_files())

        # ---- explorer: folders | files -----------------------------------
        paned = ttk.Panedwindow(outer, orient="horizontal")
        paned.pack(fill="both", expand=True)

        left = ttk.Frame(paned)
        ttk.Label(left, text="Folders").pack(anchor="w", pady=(0, 4))
        tree_wrap = ttk.Frame(left)
        tree_wrap.pack(fill="both", expand=True)
        self.folders = ttk.Treeview(tree_wrap, show="tree", selectmode="browse", height=12)
        self.folders.column("#0", width=250, minwidth=160)
        folder_scroll = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.folders.yview)
        self.folders.configure(yscrollcommand=folder_scroll.set)
        self.folders.pack(side="left", fill="both", expand=True)
        folder_scroll.pack(side="right", fill="y")
        self.folders.bind("<<TreeviewOpen>>", self._on_folder_open)
        self.folders.bind("<<TreeviewSelect>>", self._on_folder_select)
        paned.add(left, weight=1)

        right = ttk.Frame(paned)
        ttk.Label(right, text="Files").pack(anchor="w", pady=(0, 4))
        file_wrap = ttk.Frame(right)
        file_wrap.pack(fill="both", expand=True)
        self.files = ttk.Treeview(
            file_wrap, show="headings", selectmode="extended",
            columns=("name", "modified", "size", "outlet", "period"))
        for column, label, width, anchor in (
                ("name", "Name", 330, "w"),
                ("modified", "Modified", 120, "w"),
                ("size", "Size", 80, "e"),
                ("outlet", "Outlet ID", 80, "center"),
                ("period", "Cycle (from file name)", 140, "w")):
            self.files.heading(column, text=label, anchor=anchor)
            self.files.column(column, width=width, minwidth=60,
                              anchor=anchor, stretch=(column == "name"))
        self.files.tag_configure("dir", foreground="#1f4e8c")
        file_scroll = ttk.Scrollbar(file_wrap, orient="vertical", command=self.files.yview)
        self.files.configure(yscrollcommand=file_scroll.set)
        self.files.pack(side="left", fill="both", expand=True)
        file_scroll.pack(side="right", fill="y")
        self.files.bind("<Double-1>", self._on_file_double)
        self.files.bind("<Return>", lambda e: self.add_selected())
        self.files.bind("<Control-a>", self._select_all_files)
        paned.add(right, weight=3)

        # ---- add to the basket -------------------------------------------
        addbar = ttk.Frame(outer)
        addbar.pack(fill="x", pady=(8, 6))
        self.add_btn = ttk.Button(addbar, text="Add selected files  \u2192",
                                  command=self.add_selected, style="Accent.TButton")
        self.add_btn.pack(side="left")
        ttk.Label(addbar, text="select one or more files (Ctrl/Shift-click), or double-click a file",
                  foreground="#666666").pack(side="left", padx=(10, 0))

        # ---- the basket ---------------------------------------------------
        basket = ttk.LabelFrame(outer, text="Selected annexures", padding=(10, 8))
        basket.pack(fill="x")
        basket_wrap = ttk.Frame(basket)
        basket_wrap.pack(fill="x")
        self.chosen = ttk.Treeview(
            basket_wrap, show="headings", selectmode="extended", height=5,
            columns=("name", "outlet", "period", "orders", "payout", "note"))
        for column, label, width, anchor in (
                ("name", "File", 330, "w"),
                ("outlet", "Outlet", 130, "w"),
                ("period", "Payout period", 170, "w"),
                ("orders", "Orders", 70, "e"),
                ("payout", "Net payout", 110, "e"),
                ("note", "Note", 210, "w")):
            self.chosen.heading(column, text=label, anchor=anchor)
            self.chosen.column(column, width=width, minwidth=50, anchor=anchor,
                               stretch=(column == "name"))
        self.chosen.tag_configure("dup", foreground="#8a6d1f")
        chosen_scroll = ttk.Scrollbar(basket_wrap, orient="vertical", command=self.chosen.yview)
        self.chosen.configure(yscrollcommand=chosen_scroll.set)
        self.chosen.pack(side="left", fill="x", expand=True)
        chosen_scroll.pack(side="right", fill="y")
        self.chosen.bind("<Delete>", lambda e: self.remove_selected())

        basket_bar = ttk.Frame(basket)
        basket_bar.pack(fill="x", pady=(6, 0))
        ttk.Button(basket_bar, text="Remove", command=self.remove_selected).pack(side="left")
        ttk.Button(basket_bar, text="Clear all", command=self.clear_selected).pack(side="left", padx=(6, 0))
        ttk.Label(basket_bar, textvariable=self.count_var,
                  foreground="#444444").pack(side="left", padx=(14, 0))

        # ---- options ------------------------------------------------------
        options = ttk.Frame(outer)
        options.pack(fill="x", pady=(10, 0))
        ttk.Label(options, text="GST rate").pack(side="left")
        self.rate_box = ttk.Combobox(options, textvariable=self.rate_var, state="readonly",
                                     width=6, values=("auto", "5", "18"))
        self.rate_box.pack(side="left", padx=(6, 16))
        ttk.Label(options, text="Output folder").pack(side="left")
        ttk.Entry(options, textvariable=self.outdir_var, width=30).pack(side="left", padx=(6, 4))
        ttk.Button(options, text="\u2026", width=3,
                   command=self._choose_outdir).pack(side="left", padx=(0, 16))
        ttk.Checkbutton(options, text="CSV", variable=self.csv_var).pack(side="left", padx=(0, 16))
        self.generate_btn = ttk.Button(options, text="Generate reports",
                                       command=self.generate, style="Accent.TButton")
        self.generate_btn.pack(side="left")
        self.open_btn = ttk.Button(options, text="Open output folder",
                                   command=self._open_outdir, state="disabled")
        self.open_btn.pack(side="left", padx=(8, 0))

        # ---- progress / status / log -------------------------------------
        status_row = ttk.Frame(outer)
        status_row.pack(fill="x", pady=(8, 4))
        self.progress = ttk.Progressbar(status_row, mode="indeterminate", length=180)
        self.progress.pack(side="left")
        ttk.Label(status_row, textvariable=self.status_var, foreground="#444444").pack(
            side="left", padx=(10, 0))

        log_wrap = ttk.Frame(outer)
        log_wrap.pack(fill="both", expand=False)
        self.log = tk.Text(log_wrap, height=5, wrap="word", relief="flat",
                           background="#fbfbfc", foreground="#222222",
                           font=self.small, padx=6, pady=4)
        self.log.pack(side="left", fill="both", expand=True)
        log_scroll = ttk.Scrollbar(log_wrap, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=log_scroll.set)
        log_scroll.pack(side="right", fill="y")
        self.log.configure(state="disabled")

        self.root.bind("<F5>", lambda e: self.refresh())
        self.root.bind("<Alt-Up>", lambda e: self.go_up())
        self.root.bind("<Control-Return>", lambda e: self.generate())

    # -- start -------------------------------------------------------------
    def start(self):
        if self.bold:
            try:
                self.generate_btn.configure(font=self.bold)
            except Exception:  # noqa: BLE001
                pass
        if self.small:
            try:
                self.log.configure(font=self.small)
            except Exception:  # noqa: BLE001
                pass
        self._build_folder_tree()
        self.navigate(self.folder)
        self.root.after(120, self._poll)
        self.root.after(250, self._offer_files_if_empty)

    def _offer_files_if_empty(self):
        if not self.added and not os.path.isdir(self.folder):
            self._pick_files_dialog()

    # -- navigation --------------------------------------------------------
    def _build_folder_tree(self):
        for label, path in _roots():
            if not os.path.isdir(path) or self.folders.exists(path):
                continue
            self.folders.insert("", "end", iid=path, text=label, open=False)
            self._add_placeholder(path)
        for root_path in [core.BASE_DIR]:
            self._reveal(root_path)

    def _add_placeholder(self, node):
        if self._has_subfolder(node):
            self.folders.insert(node, "end", iid=node + "||more", text="\u2026")

    def _has_subfolder(self, path):
        try:
            with os.scandir(path) as entries:
                for entry in entries:
                    try:
                        if entry.is_dir(follow_symlinks=False) and is_folder_name(entry.name):
                            return True
                    except OSError:
                        continue
        except OSError:
            return False
        return False

    def _fill_folder_node(self, node):
        for child in self.folders.get_children(node):
            self.folders.delete(child)
        entries = []
        try:
            with os.scandir(node) as scanned:
                for entry in scanned:
                    try:
                        if entry.is_dir(follow_symlinks=False) and is_folder_name(entry.name):
                            entries.append(entry)
                    except OSError:      # a broken link or a protected entry
                        continue
        except OSError:
            return
        entries.sort(key=lambda e: e.name.lower())
        for entry in entries[:400]:
            path = entry.path
            if self.folders.exists(path):
                continue
            try:
                self.folders.insert(node, "end", iid=path, text=entry.name)
            except Exception:  # noqa: BLE001 - a name Tk cannot show
                continue
            self._add_placeholder(path)

    def _on_folder_open(self, _event=None):
        node = self.folders.focus()
        if node:
            self._fill_folder_node(node)

    def _on_folder_select(self, _event=None):
        if self.revealing:
            return
        node = self.folders.focus()
        if node and os.path.isdir(node) and node != self.folder:
            self.navigate(node)

    def _reveal(self, path):
        path = os.path.abspath(path)
        chain = []
        current = path
        while True:
            chain.append(current)
            parent = os.path.dirname(current)
            if parent == current:
                break
            current = parent
        for node in reversed(chain):
            if not self.folders.exists(node):
                parent = os.path.dirname(node)
                if self.folders.exists(parent):
                    self._fill_folder_node(parent)
                elif parent == node:
                    break
            if self.folders.exists(node):
                try:
                    self.folders.item(node, open=True)
                except Exception:  # noqa: BLE001
                    pass
                self._fill_folder_node(node)
        if self.folders.exists(path):
            self.folders.selection_set(path)

    def navigate(self, path):
        path = os.path.abspath(os.path.expanduser(str(path).strip().strip('"').strip("'")))
        if os.path.isfile(path):
            path = os.path.dirname(path)
        if not os.path.isdir(path):
            self.status_var.set("That folder does not exist: {}".format(path))
            return
        self.folder = path
        self.path_var.set(path)
        self.revealing = True
        try:
            self._reveal(path)
        finally:
            self.revealing = False
        self.list_files()

    def go_up(self):
        parent = os.path.dirname(self.folder)
        if parent and parent != self.folder:
            self.navigate(parent)

    def refresh(self):
        self.list_files()

    def _on_path_enter(self, _event=None):
        self.navigate(self.path_var.get())
        return "break"

    # -- the file list -----------------------------------------------------
    def _accepts(self, name):
        if self.filter_var.get() == "All files":
            return True
        return name.lower().endswith(EXCEL_SUFFIXES) and not name.startswith("~$")

    def list_files(self):
        tree = self.files
        tree.delete(*tree.get_children(""))
        try:
            entries = list(os.scandir(self.folder))
        except OSError as exc:
            self.status_var.set("Cannot read that folder: {}".format(exc))
            return

        dirs = []
        files = []
        for entry in entries:
            try:
                if entry.is_dir(follow_symlinks=False):
                    if is_folder_name(entry.name):
                        dirs.append(entry)
                elif entry.is_file(follow_symlinks=False) and self._accepts(entry.name):
                    files.append(entry)
            except OSError:
                continue
        dirs.sort(key=lambda e: e.name.lower())
        files.sort(key=lambda e: e.name.lower())

        for entry in dirs:
            tree.insert("", "end", iid=entry.path,
                        values=(FOLDER_ICON + "  " + entry.name, "", "", "", ""),
                        tags=("dir",))
        for entry in files:
            try:
                stat = entry.stat()
                modified = datetime.fromtimestamp(stat.st_mtime).strftime("%d-%m-%Y %H:%M")
                size = human_size(stat.st_size)
            except OSError:
                modified, size = "", ""
            outlet, cycle = quick_meta(entry.name)
            tree.insert("", "end", iid=entry.path,
                        values=(entry.name, modified, size, outlet, cycle))

        self.status_var.set("{} folder(s), {} file(s) in {}".format(
            len(dirs), len(files), self.folder))
        self._update_count()

    def _select_all_files(self, _event=None):
        items = [iid for iid in self.files.get_children("") if os.path.isfile(iid)]
        if items:
            self.files.selection_set(items)
        return "break"

    def _on_file_double(self, _event=None):
        selection = self.files.selection()
        focus = self.files.focus()
        target = focus or (selection[0] if selection else "")
        if not target:
            return "break"
        if os.path.isdir(target):
            self.navigate(target)
        elif os.path.isfile(target):
            self._add_paths([target])
        return "break"

    # -- the basket --------------------------------------------------------
    def add_selected(self):
        paths = [p for p in self.files.selection() if os.path.isfile(p)]
        if not paths and os.path.isfile(self.files.focus()):
            paths = [self.files.focus()]
        if not paths:
            self.status_var.set("Select a file first (or double-click it).")
            return
        self._add_paths(paths)

    def _add_paths(self, paths):
        fresh = [p for p in paths if p not in self.added]
        if not fresh:
            self.status_var.set("Already in the selection.")
            return
        for path in fresh:
            cached = self.info_cache.get(path)
            self.added[path] = {"row": cached, "dup": False}
        self._render_basket()
        todo = [p for p in fresh if self.info_cache.get(p) is None]
        if todo:
            self.pending.update(todo)
            self.reading = len(self.pending)
            self.status_var.set("Reading {} file(s)\u2026".format(len(todo)))
            threading.Thread(target=self._describe_worker, args=(todo,), daemon=True).start()
        else:
            self.status_var.set("{} file(s) selected.".format(len(self.added)))

    def _describe_worker(self, paths):
        try:
            rows = describe(paths)
            error = ""
        except Exception as exc:  # noqa: BLE001
            rows, error = [], str(exc)
        self.events.put(("described", {"paths": paths, "rows": rows}, error))

    def _apply_described(self, payload, error):
        asked = list(payload.get("paths") or [])
        by_path = {row["path"]: row for row in (payload.get("rows") or [])}
        for path in asked:
            item = self.added.get(path)
            if not item:
                continue
            if path in by_path:
                item["row"] = by_path[path]
                self.info_cache[path] = by_path[path]
            elif item["row"] is None:
                item["row"] = {
                    "path": path, "ok": False, "dup_of": None,
                    "why": error or "could not read this file",
                    "restaurant": "", "rest_id": "", "gstin": "",
                    "period": "", "orders": "", "payout": "",
                }
        self.pending.difference_update(asked)
        self.reading = len(self.pending)
        self._render_basket()
        if error:
            self.status_var.set("Could not read the file details: {}".format(error))
        elif self.reading:
            self.status_var.set("Reading {} file(s)\u2026".format(self.reading))
        else:
            self.status_var.set("Ready \u2014 press Generate reports.")

    def _mark_duplicates(self):
        seen = {}
        for path, item in self.added.items():
            row = item["row"]
            item["dup"] = False
            if not row or not row.get("ok"):
                continue
            key = duplicate_signature(row)
            if key in seen:
                item["dup"] = True
            else:
                seen[key] = path

    def _render_basket(self):
        self._mark_duplicates()
        tree = self.chosen
        tree.delete(*tree.get_children(""))
        for path, item in self.added.items():
            row = item["row"]
            name = os.path.basename(path)
            if row is None:
                values = (name, "", "reading\u2026", "", "", "")
                tags = ()
            elif not row.get("ok"):
                values = (name, "", "", "", "", row.get("why") or "not an annexure")
                tags = ("dup",)
            else:
                note = "duplicate \u2014 read once" if item["dup"] else ""
                outlet = "{} ({})".format(row.get("restaurant") or "", row.get("rest_id") or "").strip()
                values = (name, outlet, row.get("period") or "",
                          "{:g}".format(float(row.get("orders") or 0)),
                          money(row.get("payout")), note)
                tags = ("dup",) if item["dup"] else ()
            tree.insert("", "end", iid=path, values=values, tags=tags)
        self._update_count()

    def _update_count(self):
        rows = [item["row"] for item in self.added.values() if item["row"]]
        paths = {row["path"] for row in rows if row.get("ok")}
        for path, item in self.added.items():
            if item["dup"]:
                paths.discard(path)
        if not self.added:
            self.count_var.set("Nothing selected")
        else:
            orders, payout = summarise(rows, paths)
            self.count_var.set("{} file(s) selected \u00b7 {} orders \u00b7 {} net payout".format(
                len(paths), orders, money(payout)))

    def remove_selected(self):
        for path in self.chosen.selection():
            self.added.pop(path, None)
        self._render_basket()

    def clear_selected(self):
        self.added.clear()
        self._render_basket()

    # -- options / generate ------------------------------------------------
    def _choose_outdir(self):
        chosen = self.filedialog.askdirectory(
            parent=self.root, title="Where should the reports go?",
            initialdir=self.outdir_var.get() or self.folder)
        if chosen:
            self.outdir_var.set(chosen)

    def _open_outdir(self):
        if self.last_outdir and os.path.isdir(self.last_outdir):
            open_path(self.last_outdir)

    def _generate_paths(self):
        paths = []
        for path, item in self.added.items():
            row = item["row"]
            if row and row.get("ok") and not item["dup"]:
                paths.append(path)
        return paths

    def generate(self):
        if self.busy:
            return
        if self.reading:
            self.status_var.set("Still reading the selected files \u2014 one moment\u2026")
            return
        paths = self._generate_paths()
        if not paths:
            self.messagebox.showinfo(APP_TITLE, "Select at least one readable annexure.",
                                     parent=self.root)
            return

        outdir = self.outdir_var.get().strip() or "reports"
        if not os.path.isabs(outdir):
            outdir = os.path.join(core.BASE_DIR, outdir)
        rate_text = self.rate_var.get()
        gst_rate = None
        if rate_text not in ("", "auto"):
            try:
                gst_rate = float(rate_text) / 100.0
            except ValueError:
                self.messagebox.showerror(APP_TITLE, "GST rate must be 5 or 18.", parent=self.root)
                return

        self.busy = True
        self.generate_btn.state(["disabled"])
        self.progress.start(14)
        self.status_var.set("Building the reports\u2026")
        self._write_log([], clear=True)

        def work():
            try:
                result = core.generate_reports(paths, outdir, gst_rate=gst_rate,
                                               write_csv=self.csv_var.get())
                error = ""
            except Exception as exc:  # noqa: BLE001
                result, error = None, str(exc)
            self.events.put(("result", result, error))

        threading.Thread(target=work, daemon=True).start()

    def _finish(self, result, error):
        self.busy = False
        self.generate_btn.state(["!disabled"])
        self.progress.stop()

        if error:
            self.status_var.set("Failed \u2014 see the message")
            self.messagebox.showerror(APP_TITLE, error, parent=self.root)
            return
        if not result or not result["groups"]:
            self.status_var.set("No readable annexures in the selection")
            self.messagebox.showinfo(APP_TITLE, "No readable Swiggy annexures in the selection.",
                                     parent=self.root)
            return

        lines = []
        for group in result["groups"]:
            if group.get("error"):
                lines.append("{} \u2014 FAILED: {}".format(group["label"], group["error"]))
                continue
            lines.append(group["label"])
            lines.append("   {} orders \u00b7 {} billed \u00b7 {} reportable \u00b7 {} net".format(
                group["orders"], money(group["billed"]), money(group["reportable"]),
                money(group["net_payout"])))
            lines.append("   {}".format(group["path"]))
            for output in group["outputs"]:
                lines.append("      {}".format(os.path.basename(output)))
            lines.append("")
        if result["index"]:
            lines.append("Index: {}".format(result["index"]))

        self._write_log(lines, clear=True)
        self.last_outdir = result["outdir"]
        self.open_btn.state(["!disabled"])
        self.status_var.set("Done \u2014 {} order(s) in {} report(s)".format(
            result["orders"], len(result["groups"])))
        self.messagebox.showinfo(
            APP_TITLE,
            "Reports written to:\n{}\n\n{} order(s) across {} outlet(s).".format(
                result["outdir"], result["orders"], len(result["groups"])),
            parent=self.root)

    # -- worker results ----------------------------------------------------
    def _poll(self):
        while True:
            try:
                kind, payload, error = self.events.get_nowait()
            except queue.Empty:
                break
            if kind == "described":
                self._apply_described(payload, error)
            elif kind == "result":
                self._finish(payload, error)
        self.root.after(120, self._poll)

    # -- log ---------------------------------------------------------------
    def _write_log(self, lines, clear=False):
        self.log.configure(state="normal")
        if clear:
            self.log.delete("1.0", "end")
        if lines:
            self.log.insert("end", "\n".join(lines) + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    # -- kept for the old "Add files…" shortcut ----------------------------
    def _pick_files_dialog(self):
        chosen = self.filedialog.askopenfilenames(
            parent=self.root, title="Choose Swiggy annexures", initialdir=self.folder,
            filetypes=[("Excel workbooks", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")])
        if chosen:
            self._add_paths([os.path.abspath(p) for p in chosen])
