"""Headless test of the Explorer-style picker.

Uses tests/fake_tk.py instead of a real display, so it runs anywhere:
    .venv/bin/python tests/test_gui_window.py
"""
import os
import shutil
import sys
import tempfile
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)
sys.path.insert(0, HERE)

import fake_tk  # noqa: E402

tk, ttk, filedialog, messagebox, fontmod = fake_tk.install()

import build_reports as core  # noqa: E402
import report_gui  # noqa: E402


def make_folder():
    base = tempfile.mkdtemp(prefix="picker_")
    for name in ("a.xlsx", "b.xlsx", "dup.xlsx"):
        open(os.path.join(base, name), "w").close()
    open(os.path.join(base, "notes.txt"), "w").close()
    os.makedirs(os.path.join(base, "sub"))
    open(os.path.join(base, "sub", "c.xlsx"), "w").close()
    return base


def fake_describe(paths):
    out = []
    for path in paths:
        name = os.path.basename(path)
        if name == "a.xlsx":
            row = dict(path=path, ok=True, why="", restaurant="Cheesecake Mills", rest_id="544662",
                       gstin="24AAQFC3084Q1ZT", period="01 September - 05 September",
                       orders=19, payout=6845.46, dup_of=None)
        elif name == "b.xlsx":
            row = dict(path=path, ok=True, why="", restaurant="Cheesecake Mills", rest_id="544662",
                       gstin="24AAQFC3084Q1ZT", period="06 September - 12 September",
                       orders=25, payout=7479.09, dup_of=None)
        elif name == "dup.xlsx":
            row = dict(path=path, ok=True, why="", restaurant="Cheesecake Mills", rest_id="544662",
                       gstin="24AAQFC3084Q1ZT", period="01 September - 05 September",
                       orders=19, payout=6845.46, dup_of=None)
        elif name == "c.xlsx":
            row = dict(path=path, ok=True, why="", restaurant="Cheesecake Mills", rest_id="833170",
                       gstin="24GJOPA4594Q1ZE", period="01 September - 05 September",
                       orders=9, payout=3480.16, dup_of=None)
        else:
            row = dict(path=path, ok=False, why="not a Swiggy annexure", restaurant="",
                       rest_id="", gstin="", period="", orders="", payout="", dup_of=None)
        out.append(row)
    return out


def build_app(folder):
    root = tk.Tk()
    app = report_gui.App(
        root, folder, os.path.join(ROOT, "reports"), None, ttk, tk, filedialog, messagebox,
        bold=fontmod.Font(weight="bold"), small=fontmod.Font(size=9),
        title_font=fontmod.Font(size=14, weight="bold"))
    return app


def pump(app, condition, tries=250):
    for _ in range(tries):
        app.root.pump(4)
        if condition():
            return True
        time.sleep(0.01)
    return condition()


def test_explorer_lists_folders_and_excel_files():
    folder = make_folder()
    try:
        app = build_app(folder)
        app.start()
        assert pump(app, lambda: len(app.files.get_children("")) >= 4)

        rows = {os.path.basename(iid): iid for iid in app.files.get_children("")}
        assert "sub" in rows, rows                      # folder shown
        assert "a.xlsx" in rows and "b.xlsx" in rows
        assert "notes.txt" not in rows                  # filtered out
        assert app.files.item(rows["sub"])["values"][0].startswith(report_gui.FOLDER_ICON)

        # the project folder is in the folder tree as a shortcut
        labels = [app.folders.item(iid)["text"] for iid in app.folders.get_children("")]
        assert "Project folder" in labels, labels
    finally:
        shutil.rmtree(folder, ignore_errors=True)


def test_adding_files_and_duplicates():
    folder = make_folder()
    original = report_gui.describe
    report_gui.describe = fake_describe
    try:
        app = build_app(folder)
        app.start()
        assert pump(app, lambda: len(app.files.get_children("")) >= 4)

        a = os.path.join(folder, "a.xlsx")
        b = os.path.join(folder, "b.xlsx")
        dup = os.path.join(folder, "dup.xlsx")

        app.files.selection_set([a, b])
        app.add_selected()
        assert pump(app, lambda: app.reading == 0 and len(app.chosen.get_children("")) == 2)

        chosen = {os.path.basename(iid): app.chosen.item(iid)["values"] for iid in app.chosen.get_children("")}
        assert chosen["a.xlsx"][2] == "01 September - 05 September"
        assert chosen["a.xlsx"][3] == "19"
        assert chosen["a.xlsx"][4] == "\u20b96,845.46"
        assert "2 file(s) selected" in app.count_var.get()
        assert "44 orders" in app.count_var.get()

        # the same annexure under another name is marked and not counted twice
        app.files.selection_set([dup])
        app.add_selected()
        assert pump(app, lambda: app.reading == 0 and len(app.chosen.get_children("")) == 3)
        assert "duplicate" in str(app.chosen.item(dup)["values"][5])
        assert "2 file(s) selected" in app.count_var.get(), app.count_var.get()
        assert "44 orders" in app.count_var.get()
        assert dup not in app._generate_paths()

        # remove and clear
        app.chosen.selection_set([dup])
        app.remove_selected()
        assert dup not in app.added
        app.clear_selected()
        assert not app.added and app.count_var.get() == "Nothing selected"
    finally:
        report_gui.describe = original
        shutil.rmtree(folder, ignore_errors=True)


def test_navigate_into_subfolder():
    folder = make_folder()
    original = report_gui.describe
    report_gui.describe = fake_describe
    try:
        app = build_app(folder)
        app.start()
        assert pump(app, lambda: len(app.files.get_children("")) >= 4)

        app.navigate(os.path.join(folder, "sub"))
        assert app.folder == os.path.join(folder, "sub")
        listed = [os.path.basename(i) for i in app.files.get_children("")]
        assert listed == ["c.xlsx"], listed
        assert app.path_var.get() == os.path.join(folder, "sub")

        app.files.selection_set([os.path.join(folder, "sub", "c.xlsx")])
        app.add_selected()
        assert pump(app, lambda: app.reading == 0 and len(app.chosen.get_children("")) == 1)
        assert "9 orders" in app.count_var.get()

        app.go_up()
        assert app.folder == folder
        app.navigate(os.path.join(folder, "nope"))
        assert app.folder == folder                     # unchanged for a bad path
    finally:
        report_gui.describe = original
        shutil.rmtree(folder, ignore_errors=True)


def test_generate_passes_the_selected_files():
    folder = make_folder()
    original_describe = report_gui.describe
    original_generate = core.generate_reports
    report_gui.describe = fake_describe
    calls = {}

    def fake_generate(paths, outdir, gst_rate=None, write_csv=True, on_group=None):
        calls["paths"] = list(paths)
        calls["outdir"] = outdir
        return {
            "files_read": len(paths), "orders": 44, "outdir": outdir, "index": "",
            "groups": [{
                "label": "Cheesecake Mills (544662)", "restaurant": "Cheesecake Mills",
                "rest_id": "544662", "gstin": "24AAQFC3084Q1ZT", "files": [],
                "period": "September 2026", "span": "01 Sep \u2013 30 Sep 2026",
                "orders": 44, "billed": 100.0, "reportable": 100.0, "net_payout": 80.0,
                "rate_pct": "5%", "channels": [], "path": outdir,
                "outputs": [os.path.join(outdir, "Swiggy_Consolidated_Report.xlsx")], "error": "",
            }],
            "failures": [], "skipped": [],
        }

    core.generate_reports = fake_generate
    try:
        app = build_app(folder)
        app.start()
        assert pump(app, lambda: len(app.files.get_children("")) >= 4)

        a = os.path.join(folder, "a.xlsx")
        app.files.selection_set([a])
        app.add_selected()
        assert pump(app, lambda: app.reading == 0 and len(app.chosen.get_children("")) == 1)

        app.outdir_var.set("/tmp/some-out")
        app.generate()
        assert pump(app, lambda: not app.busy and app.log.content)
        assert calls["paths"] == [a], calls
        assert calls["outdir"] == "/tmp/some-out"
        assert "44 orders" in app.log.content
        assert app.status_var.get().startswith("Done")
    finally:
        report_gui.describe = original_describe
        core.generate_reports = original_generate
        shutil.rmtree(folder, ignore_errors=True)


def test_helpers():
    assert report_gui.quick_meta("invoice_Annexure_544662_09092026_1788952060819.xlsx") == \
        ("544662", "09 Sep 2026")
    assert report_gui.quick_meta("random.xlsx") == ("", "")
    assert report_gui.human_size(2048) == "2.0 KB"
    assert report_gui.money(1234.5) == "\u20b91,234.50"
    assert report_gui.selectable({"ok": True}) is True
    assert report_gui.selectable({"ok": True, "dup_of": 1}) is False


def main():
    test_helpers()
    test_explorer_lists_folders_and_excel_files()
    test_adding_files_and_duplicates()
    test_navigate_into_subfolder()
    test_generate_passes_the_selected_files()
    print("gui checks passed: explorer, selection, duplicates, navigation, generate")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
