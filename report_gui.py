"""Desktop file-selection menu for the Swiggy annexure reports.

Run it by double-clicking `build_reports.py` (or this file), or with
`python build_reports.py`.  No browser, no terminal questions: a normal
window lists the annexures, you tick the ones you want and press
Generate.

Tkinter ships with the standard Python installers on Windows and macOS,
so there is nothing extra to install.  If it is missing (some Linux
distributions split it into python3-tk), the tool falls back to the
terminal menu and to `--ui`.
"""
import os
import queue
import subprocess
import sys
import threading

import build_reports as core

APP_TITLE = "Swiggy payout reports"
CHECKED = "\u2611"      # ballot box with check
UNCHECKED = "\u2610"    # empty ballot box


# --------------------------------------------------------------------------
# Pure helpers (also used by the tests)
# --------------------------------------------------------------------------
def collect_rows(paths):
    """Describe the files for display: one dict per annexure, as read."""
    return core.describe_files(paths)


def money(value):
    try:
        return "\u20b9{:,.2f}".format(float(value))
    except (TypeError, ValueError):
        return ""


def selectable(row):
    """Files that can be ticked (readable and not a duplicate)."""
    return bool(row.get("ok")) and not row.get("dup_of")


def summarise(rows, checked):
    """Orders and payout for the ticked rows, counting duplicates once."""
    orders = 0.0
    payout = 0.0
    seen = set()
    for row in rows:
        path = row["path"]
        if path not in checked or not row.get("ok"):
            continue
        if row.get("dup_of"):
            continue
        key = (row.get("gstin"), str(row.get("period")), str(row.get("orders")), row.get("payout"))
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


# --------------------------------------------------------------------------
# The window
# --------------------------------------------------------------------------
def run(folder=None, outdir=None, gst_rate=None):
    """Open the window.  Returns False when there is no display / no tkinter."""
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox, ttk
        from tkinter import font as tkfont
    except Exception:  # noqa: BLE001 - tkinter is optional
        return False

    try:
        root = tk.Tk()
    except Exception:  # noqa: BLE001 - no display, e.g. a headless server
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
        family = tkfont.nametofont("TkDefaultFont").actual("family")
        base = tkfont.nametofont("TkDefaultFont")
        base.configure(size=10)
        bold = tkfont.Font(family=family, size=10, weight="bold")
        small = tkfont.Font(family=family, size=9)
        title_font = tkfont.Font(family=family, size=15, weight="bold")
    except Exception:  # noqa: BLE001
        bold = small = title_font = None

    root.title(APP_TITLE)
    root.minsize(880, 620)
    try:  # open in the middle of the screen
        width, height = 1040, 760
        x = max(0, (root.winfo_screenwidth() - width) // 2)
        y = max(0, (root.winfo_screenheight() - height) // 3)
        root.geometry("{}x{}+{}+{}".format(width, height, x, y))
    except Exception:  # noqa: BLE001
        root.geometry("1040x760")

    app = App(root, folder, display_outdir, gst_rate, ttk, tk, filedialog, messagebox,
              bold=bold, small=small, title_font=title_font)
    app.start()
    root.mainloop()
    return True


class App:
    """The window: a file list on the left, options and log on the right."""

    def __init__(self, root, folder, outdir, gst_rate, ttk, tk, filedialog,
                 messagebox, bold=None, small=None, title_font=None):
        self.root = root
        self.folder = folder
        self.extra_paths = []
        self.rows = []
        self.checked = set()
        self.last_outdir = ""
        self.ttk = ttk
        self.tk = tk
        self.filedialog = filedialog
        self.messagebox = messagebox
        self.bold = bold
        self.small = small
        self.title_font = title_font

        self.status = tk.StringVar(value="Looking for annexures…")
        self.count = tk.StringVar(value="")
        self.outdir_var = tk.StringVar(value=outdir)
        initial_rate = "auto"
        if gst_rate not in (None, "", "auto"):
            try:
                initial_rate = "{:g}".format(float(gst_rate))
            except (TypeError, ValueError):
                initial_rate = "auto"
        self.rate_var = tk.StringVar(value=initial_rate)
        self.csv_var = tk.BooleanVar(value=True)
        self.busy = False
        self.loaded_once = False
        self.events = queue.Queue()

        self._build()

    # -- layout ------------------------------------------------------------
    def _build(self):
        ttk, tk = self.ttk, self.tk
        try:
            style = ttk.Style()
            style.configure("Treeview", rowheight=26)
            style.configure("Accent.TButton", padding=(10, 6))
        except Exception:  # noqa: BLE001 - styling must never break the window
            pass
        outer = ttk.Frame(self.root, padding=(18, 16, 18, 14))
        outer.pack(fill="both", expand=True)

        head = ttk.Frame(outer)
        head.pack(fill="x", pady=(0, 14))
        ttk.Label(head, text="Swiggy payout reports", font=self.title_font).pack(anchor="w")
        ttk.Label(
            head,
            text="Tick the annexures to include, then press Generate.  "
                 "One folder per outlet is written to the output folder.",
            foreground="#555555").pack(anchor="w", pady=(3, 0))

        body = ttk.Frame(outer)
        body.pack(fill="both", expand=True)

        # ---- left: the file list -----------------------------------------
        left = ttk.Frame(body)
        left.pack(side="left", fill="both", expand=True)

        bar = ttk.Frame(left)
        bar.pack(fill="x", pady=(0, 8))
        ttk.Button(bar, text="Select all", command=lambda: self._check_all(True)).pack(side="left")
        ttk.Button(bar, text="Clear", command=lambda: self._check_all(False)).pack(side="left", padx=(6, 0))
        ttk.Button(bar, text="Add files\u2026", command=self._add_files).pack(side="left", padx=(18, 0))
        ttk.Button(bar, text="Add folder\u2026", command=self._add_folder).pack(side="left", padx=(6, 0))
        ttk.Button(bar, text="Refresh", command=self.scan).pack(side="left", padx=(6, 0))

        tree_wrap = ttk.Frame(left)
        tree_wrap.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(
            tree_wrap, columns=("check", "period", "orders", "payout"),
            show="tree headings", selectmode="browse", height=16)
        self.tree.heading("#0", text="Annexure / outlet", anchor="w")
        self.tree.heading("check", text="")
        self.tree.heading("period", text="Payout period", anchor="w")
        self.tree.heading("orders", text="Orders", anchor="e")
        self.tree.heading("payout", text="Net payout", anchor="e")
        self.tree.column("#0", width=420, minwidth=260, stretch=True)
        self.tree.column("check", width=34, minwidth=34, stretch=False, anchor="center")
        self.tree.column("period", width=170, minwidth=120, stretch=False, anchor="w")
        self.tree.column("orders", width=64, minwidth=54, stretch=False, anchor="e")
        self.tree.column("payout", width=110, minwidth=90, stretch=False, anchor="e")
        if self.small:
            self.tree.tag_configure("group", font=self.bold)
            self.tree.tag_configure("bad", foreground="#9a9a9a")
            self.tree.tag_configure("dupe", foreground="#8a6d1f")

        scroll = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        self.tree.bind("<Button-1>", self._on_click)
        self.tree.bind("<space>", self._on_space)
        self.tree.bind("<Double-1>", self._on_double)

        self.count_label = ttk.Label(left, textvariable=self.count, foreground="#555555")
        self.count_label.pack(anchor="w", pady=(8, 0))

        # ---- right: options ----------------------------------------------
        right = ttk.Frame(body, width=300)
        right.pack(side="right", fill="y", padx=(18, 0))
        right.pack_propagate(False)

        box = ttk.LabelFrame(right, text="Options", padding=12)
        box.pack(fill="x")

        ttk.Label(box, text="GST rate").pack(anchor="w")
        self.rate_box = ttk.Combobox(
            box, textvariable=self.rate_var, state="readonly",
            values=("auto", "5", "18"), width=26)
        self.rate_box.pack(fill="x", pady=(3, 12))

        ttk.Label(box, text="Output folder").pack(anchor="w")
        row = ttk.Frame(box)
        row.pack(fill="x", pady=(3, 12))
        ttk.Entry(row, textvariable=self.outdir_var).pack(side="left", fill="x", expand=True)
        ttk.Button(row, text="\u2026", width=3, command=self._choose_outdir).pack(side="left", padx=(4, 0))

        ttk.Checkbutton(box, text="Also write the order-level CSV",
                        variable=self.csv_var).pack(anchor="w", pady=(0, 12))

        self.generate_btn = ttk.Button(box, text="Generate reports",
                                       command=self.generate, style="Accent.TButton")
        self.generate_btn.pack(fill="x", ipady=4)
        self.progress = ttk.Progressbar(box, mode="indeterminate")
        self.progress.pack(fill="x", pady=(12, 0))
        ttk.Label(box, textvariable=self.status, foreground="#555555",
                  wraplength=260, justify="left").pack(anchor="w", pady=(8, 0))

        actions = ttk.Frame(right)
        actions.pack(fill="x", pady=(12, 0))
        self.open_btn = ttk.Button(actions, text="Open output folder",
                                   command=self._open_outdir, state="disabled")
        self.open_btn.pack(fill="x")

        logbox = ttk.LabelFrame(right, text="What was written", padding=8)
        logbox.pack(fill="both", expand=True, pady=(12, 0))
        self.log = self.tk.Text(logbox, height=10, wrap="word", relief="flat",
                                background="#fbfbfc", foreground="#222222",
                                font=self.small, padx=6, pady=6)
        self.log.pack(side="left", fill="both", expand=True)
        log_scroll = ttk.Scrollbar(logbox, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=log_scroll.set)
        log_scroll.pack(side="right", fill="y")
        self.log.configure(state="disabled")

        self.root.bind("<Control-Return>", lambda e: self.generate())
        self.root.bind("<F5>", lambda e: self.scan())

    # -- scanning ----------------------------------------------------------
    def start(self):
        self._apply_font_to_buttons()
        self.scan()
        self.root.after(120, self._poll)

    def _poll(self):
        """Drain worker results on the Tk thread, then check again shortly."""
        while True:
            try:
                kind, payload, error = self.events.get_nowait()
            except queue.Empty:
                break
            if kind == "rows":
                self._apply_rows(payload, error)
            elif kind == "result":
                self._finish(payload, error)
        self.root.after(120, self._poll)

    def _apply_font_to_buttons(self):
        if not self.bold:
            return
        try:
            self.generate_btn.configure(font=self.bold)
        except Exception:  # noqa: BLE001
            pass

    def scan(self):
        if self.busy:
            return
        self.status.set("Reading the folder\u2026")
        self.count.set("")
        self.progress.start(14)
        folder = self.folder
        extra = list(self.extra_paths)

        def work():
            try:
                paths = core.expand_inputs([folder]) + extra
                seen, unique = set(), []
                for path in paths:
                    if path not in seen:
                        seen.add(path)
                        unique.append(path)
                rows = collect_rows(unique)
                error = ""
            except Exception as exc:  # noqa: BLE001
                rows, error = [], str(exc)
            self.events.put(("rows", rows, error))

        threading.Thread(target=work, daemon=True).start()

    def _apply_rows(self, rows, error):
        self.progress.stop()
        self.rows = rows
        # keep the ticks that still exist; freshly found usable files are ticked
        known = {row["path"] for row in rows}
        self.checked &= known
        first_load = not self.loaded_once
        if first_load:
            for row in rows:
                if selectable(row):
                    self.checked.add(row["path"])
            self.loaded_once = True
        self._populate()
        if first_load and not rows:
            # nothing next to the script: ask for the files straight away
            self.root.after(250, self._add_files)
        if error:
            self.status.set("Could not read the folder")
            self.messagebox.showerror(APP_TITLE, error, parent=self.root)
        elif not rows:
            self.status.set("No annexures found \u2014 use Add files\u2026")
        else:
            self.status.set("Ready.")

    def _populate(self):
        tree = self.tree
        tree.delete(*tree.get_children(""))
        if not self.rows:
            tree.insert("", "end", iid="empty", text="No annexures found in this folder",
                        values=("", "", "", ""), tags=("bad",))
            self._update_count()
            return

        groups = {}
        order = []
        for row in self.rows:
            if row.get("ok"):
                key = (row.get("restaurant") or "Unknown outlet",
                       str(row.get("rest_id") or row.get("gstin") or ""))
            else:
                key = ("Other files \u2014 not annexures", "")
            if key not in groups:
                groups[key] = []
                order.append(key)
            groups[key].append(row)
        order.sort(key=lambda k: (not k[1], k[0], k[1]))

        for name, ident in order:
            files = groups[(name, ident)]
            usable = [f for f in files if selectable(f)]
            ticked = [f for f in usable if f["path"] in self.checked]
            total_orders = sum(float(f.get("orders") or 0) for f in usable if not f.get("dup_of"))
            total_payout = sum(float(f.get("payout") or 0) for f in usable if not f.get("dup_of"))
            label = name + ("  (ID {})".format(ident) if ident else "")
            group_iid = "g|" + name + "|" + ident
            tree.insert(
                "", "end", iid=group_iid, text=label, open=True,
                values=(CHECKED if usable and len(ticked) == len(usable) else
                        (UNCHECKED if not ticked else CHECKED),
                        "\u2014", "{:g}".format(total_orders), money(total_payout)),
                tags=("group",))

            for row in files:
                path = row["path"]
                name_text = os.path.basename(path)
                if row.get("dup_of"):
                    period = "duplicate \u2014 read once"
                    tags = ("dupe",)
                elif not row.get("ok"):
                    period = row.get("why") or "not a Swiggy annexure"
                    tags = ("bad",)
                elif str(path).lower().endswith(".xls"):
                    period = "open in Excel and save as .xlsx"
                    tags = ("bad",)
                else:
                    period = str(row.get("period") or "")
                    tags = ()
                tree.insert(
                    group_iid, "end", iid=path, text=name_text,
                    values=(CHECKED if path in self.checked else UNCHECKED,
                            period,
                            "{:g}".format(float(row.get("orders") or 0)) if row.get("orders") not in ("", None) else "",
                            money(row.get("payout"))),
                    tags=tags)
        self._update_count()

    # -- selection ---------------------------------------------------------
    @property
    def rows_by_path(self):
        return {row["path"]: row for row in self.rows}

    def _toggle(self, path):
        row = self.rows_by_path.get(path)
        if not row or not selectable(row):
            return
        if path in self.checked:
            self.checked.discard(path)
        else:
            self.checked.add(path)
        self._refresh_row(path)
        parent = self.tree.parent(path)
        if parent:
            self._refresh_group(parent)
        self._update_count()

    def _toggle_group(self, group_iid):
        children = [p for p in self.tree.get_children(group_iid)
                    if p in self.rows_by_path and selectable(self.rows_by_path[p])]
        turn_on = not all(p in self.checked for p in children)
        for path in children:
            if turn_on:
                self.checked.add(path)
            else:
                self.checked.discard(path)
            self._refresh_row(path)
        self._refresh_group(group_iid)
        self._update_count()

    def _refresh_row(self, path):
        if not self.tree.exists(path):
            return
        values = list(self.tree.item(path, "values"))
        values[0] = CHECKED if path in self.checked else UNCHECKED
        self.tree.item(path, values=values)

    def _refresh_group(self, group_iid):
        children = [p for p in self.tree.get_children(group_iid)
                    if p in self.rows_by_path and selectable(self.rows_by_path[p])]
        if not children:
            return
        ticked = [p for p in children if p in self.checked]
        values = list(self.tree.item(group_iid, "values"))
        values[0] = CHECKED if len(ticked) == len(children) else UNCHECKED
        self.tree.item(group_iid, values=values)

    def _check_all(self, value):
        for row in self.rows:
            if selectable(row):
                if value:
                    self.checked.add(row["path"])
                else:
                    self.checked.discard(row["path"])
        self._populate()

    def _update_count(self):
        selected = [row for row in self.rows if row["path"] in self.checked and row.get("ok")]
        orders, payout = summarise(self.rows, self.checked)
        if selected:
            self.count.set("{} file(s) selected \u00b7 {} orders \u00b7 {} net payout".format(
                len(selected), orders, money(payout)))
        else:
            self.count.set("Nothing selected")

    # -- events ------------------------------------------------------------
    def _on_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region not in ("cell", "tree"):
            return None
        iid = self.tree.identify_row(event.y)
        if not iid or iid == "empty":
            return None
        column = self.tree.identify_column(event.x)
        if iid.startswith("g|"):
            self._toggle_group(iid)
            return "break"
        if column == "#1" or region == "tree":
            self._toggle(iid)
            return "break"
        return None

    def _on_space(self, _event):
        iid = self.tree.focus()
        if not iid:
            return None
        if iid.startswith("g|"):
            self._toggle_group(iid)
        else:
            self._toggle(iid)
        return "break"

    def _on_double(self, event):
        iid = self.tree.identify_row(event.y)
        if not iid or iid == "empty":
            return None
        if iid.startswith("g|"):
            self._toggle_group(iid)
            return "break"
        self._toggle(iid)
        return "break"

    # -- buttons -----------------------------------------------------------
    def _add_files(self):
        chosen = self.filedialog.askopenfilenames(
            parent=self.root, title="Choose Swiggy annexures",
            initialdir=self.folder,
            filetypes=[("Excel workbooks", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")])
        if not chosen:
            return
        for path in chosen:
            path = os.path.abspath(path)
            if path not in self.extra_paths:
                self.extra_paths.append(path)
            self.checked.add(path)
        self.scan()

    def _add_folder(self):
        chosen = self.filedialog.askdirectory(
            parent=self.root, title="Choose the folder with the annexures",
            initialdir=self.folder)
        if not chosen:
            return
        found = core.expand_inputs([chosen])
        if not found:
            self.messagebox.showinfo(APP_TITLE,
                                     "No Excel files found in that folder.", parent=self.root)
            return
        for path in found:
            if path not in self.extra_paths:
                self.extra_paths.append(path)
        self.scan()

    def _choose_outdir(self):
        chosen = self.filedialog.askdirectory(
            parent=self.root, title="Where should the reports go?",
            initialdir=self.outdir_var.get() or self.folder)
        if chosen:
            self.outdir_var.set(chosen)

    def _open_outdir(self):
        if self.last_outdir and os.path.isdir(self.last_outdir):
            open_path(self.last_outdir)

    # -- generate ----------------------------------------------------------
    def generate(self):
        if self.busy:
            return
        paths = [row["path"] for row in self.rows
                 if row["path"] in self.checked and row.get("ok") and not row.get("dup_of")]
        if not paths:
            self.messagebox.showinfo(APP_TITLE,
                                     "Tick at least one annexure first.", parent=self.root)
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
        self.status.set("Building the reports\u2026")
        self._write_log([], clear=True)

        def work():
            try:
                result = core.generate_reports(
                    paths, outdir, gst_rate=gst_rate, write_csv=self.csv_var.get())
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
            self.status.set("Failed \u2014 see the message")
            self.messagebox.showerror(APP_TITLE, error, parent=self.root)
            return
        if not result or not result["groups"]:
            self.status.set("No readable annexures in the selection")
            self.messagebox.showinfo(APP_TITLE,
                                     "No readable Swiggy annexures in the selection.",
                                     parent=self.root)
            return

        lines = []
        for group in result["groups"]:
            if group.get("error"):
                lines.append("{} \u2014 FAILED: {}".format(group["label"], group["error"]))
                continue
            lines.append("{}".format(group["label"]))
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
        self.status.set("Done \u2014 {} order(s) in {} report(s)".format(
            result["orders"], len(result["groups"])))

        self.messagebox.showinfo(
            APP_TITLE,
            "Reports written to:\n{}\n\n{} order(s) across {} outlet(s).".format(
                result["outdir"], result["orders"], len(result["groups"])),
            parent=self.root)

    # -- log ---------------------------------------------------------------
    def _write_log(self, lines, clear=False):
        self.log.configure(state="normal")
        if clear:
            self.log.delete("1.0", "end")
        if lines:
            self.log.insert("end", "\n".join(lines) + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")
