"""Headless test of the desktop picker's window logic.

Uses tests/fake_tk.py instead of a real display, so it runs anywhere:
    .venv/bin/python tests/test_gui_window.py
"""
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)
sys.path.insert(0, HERE)

import fake_tk  # noqa: E402

tk, ttk, filedialog, messagebox, fontmod = fake_tk.install()

import build_reports as core  # noqa: E402
import report_gui  # noqa: E402

ROWS = [
    {"path": "/x/a1.xlsx", "ok": True, "why": "", "restaurant": "Cheesecake Mills",
     "rest_id": "544662", "gstin": "24AAQFC3084Q1ZT", "period": "01 September - 05 September",
     "orders": 19, "payout": 6845.46, "dup_of": None},
    {"path": "/x/a2.xlsx", "ok": True, "why": "", "restaurant": "Cheesecake Mills",
     "rest_id": "544662", "gstin": "24AAQFC3084Q1ZT", "period": "06 September - 12 September",
     "orders": 25, "payout": 7479.09, "dup_of": None},
    {"path": "/x/copy/a1.xlsx", "ok": True, "why": "", "restaurant": "Cheesecake Mills",
     "rest_id": "544662", "gstin": "24AAQFC3084Q1ZT", "period": "01 September - 05 September",
     "orders": 19, "payout": 6845.46, "dup_of": 1},
    {"path": "/x/b1.xlsx", "ok": True, "why": "", "restaurant": "Cheesecake Mills",
     "rest_id": "833170", "gstin": "24GJOPA4594Q1ZE", "period": "01 September - 05 September",
     "orders": 9, "payout": 3480.16, "dup_of": None},
    {"path": "/x/notes.xlsx", "ok": False, "why": "not a Swiggy annexure", "restaurant": "",
     "rest_id": "", "gstin": "", "period": "", "orders": "", "payout": "", "dup_of": None},
]


def build_app(rows=None):
    rows = ROWS if rows is None else rows
    root = tk.Tk()
    app = report_gui.App(
        root, "/x", os.path.join(ROOT, "reports"), None, ttk, tk, filedialog, messagebox,
        bold=fontmod.Font(size=10, weight="bold"), small=fontmod.Font(size=9),
        title_font=fontmod.Font(size=15, weight="bold"))
    app.rows = rows
    app.checked = {row["path"] for row in rows if report_gui.selectable(row)}
    app._populate()
    return app


def test_grouping_and_selection():
    app = build_app()
    groups = app.tree.get_children("")
    assert len(groups) == 3, groups                    # two outlets + the non-annexure
    assert "Other files" in app.tree.item(groups[-1])["text"]

    first, second = groups[0], groups[1]
    assert "544662" in app.tree.item(first)["text"]
    kids = app.tree.get_children(first)
    assert len(kids) == 3, kids                       # two files + the duplicate
    assert "duplicate" in str(app.tree.item(kids[2])["values"][1])

    # three selectable files (the duplicate and the bad file cannot be ticked)
    assert len(app.checked) == 3
    assert "3 file(s) selected" in app.count.get()
    assert "53 orders" in app.count.get()             # 19 + 25 + 9, duplicate not counted
    assert app.tree.item(first)["values"][0] == report_gui.CHECKED

    # untick one file -> the group shows a partial state
    app._toggle(kids[0])
    assert kids[0] not in app.checked
    assert app.tree.item(first)["values"][0] == report_gui.UNCHECKED
    assert "2 file(s) selected" in app.count.get()

    # tick it back, then clear via the group row
    app._toggle(kids[0])
    app._toggle_group(first)
    assert not any(p in app.checked for p in app.tree.get_children(first))
    app._toggle_group(first)
    assert all(p in app.checked for p in app.tree.get_children(first)
               if report_gui.selectable(app.rows_by_path[p]))

    # clicking the check column toggles the row
    app.tree._kw["_identify_row"] = kids[0]
    app.tree._kw["_identify_col"] = "#1"
    event = type("Event", (), {"x": 10, "y": 10})()
    app._on_click(event)
    assert kids[0] not in app.checked

    # select all / clear
    app._check_all(False)
    assert not app.checked and app.count.get() == "Nothing selected"
    app._check_all(True)
    assert len(app.checked) == 3


def test_bad_files_are_not_selectable():
    assert report_gui.selectable(ROWS[0]) is True
    assert report_gui.selectable(ROWS[2]) is False     # duplicate
    assert report_gui.selectable(ROWS[4]) is False     # not an annexure


def test_summary_money():
    orders, payout = report_gui.summarise(ROWS, {ROWS[0]["path"], ROWS[2]["path"]})
    assert orders == 19, orders                        # duplicate does not double count
    assert abs(payout - 6845.46) < 0.005
    assert report_gui.money(1234.5) == "\u20b91,234.50"


def test_finish_renders_results():
    app = build_app()
    result = {
        "files_read": 3, "orders": 57, "outdir": "/tmp/out", "index": "/tmp/out/index.txt",
        "groups": [{
            "label": "Cheesecake Mills (544662)", "restaurant": "Cheesecake Mills",
            "rest_id": "544662", "gstin": "24AAQFC3084Q1ZT", "files": [],
            "period": "September 2026", "span": "01 Sep \u2013 30 Sep 2026",
            "orders": 44, "billed": 100.0, "reportable": 100.0, "net_payout": 80.0,
            "rate_pct": "5%", "channels": [], "path": "/tmp/out",
            "outputs": ["/tmp/out/Swiggy_Consolidated_Report.xlsx"], "error": "",
        }],
        "failures": [], "skipped": [],
    }
    app._finish(result, "")
    assert "Cheesecake Mills (544662)" in app.log.content
    assert "44 orders" in app.log.content
    assert app.last_outdir == "/tmp/out"
    assert app.status.get().startswith("Done")


def test_async_scan_and_generate():
    """The real flow: worker threads -> queue -> main-thread polling."""
    original_rows = report_gui.collect_rows
    original_generate = core.generate_reports
    calls = {}

    report_gui.collect_rows = lambda paths: [dict(row) for row in ROWS]

    def fake_generate(paths, outdir, gst_rate=None, write_csv=True, on_group=None):
        calls["paths"] = list(paths)
        calls["outdir"] = outdir
        calls["csv"] = write_csv
        return {
            "files_read": len(paths), "orders": 44, "outdir": outdir, "index": "",
            "groups": [{
                "label": "Cheesecake Mills (544662)", "restaurant": "Cheesecake Mills",
                "rest_id": "544662", "gstin": "24AAQFC3084Q1ZT", "files": [],
                "period": "September 2026", "span": "01 Sep \u2013 30 Sep 2026",
                "orders": 44, "billed": 100.0, "reportable": 100.0, "net_payout": 80.0,
                "rate_pct": "5%", "channels": [], "path": outdir,
                "outputs": [], "error": "",
            }],
            "failures": [], "skipped": [],
        }

    core.generate_reports = fake_generate
    try:
        app = report_gui.App(
            tk.Tk(), "/x", os.path.join(ROOT, "reports"), None, ttk, tk, filedialog,
            messagebox, bold=None, small=None, title_font=None)
        app.start()
        for _ in range(200):
            app.root.pump(4)
            if app.rows:
                break
            time.sleep(0.01)
        assert len(app.rows) == len(ROWS), app.rows
        assert app.checked, "usable files should start ticked"

        app.checked = {ROWS[0]["path"]}
        app.generate()
        assert app.busy is True
        for _ in range(200):
            app.root.pump(4)
            if not app.busy:
                break
            time.sleep(0.01)
        assert calls["paths"] == [ROWS[0]["path"]], calls
        assert calls["outdir"] == os.path.join(ROOT, "reports")
        assert "44 orders" in app.log.content
        assert app.status.get().startswith("Done")
    finally:
        report_gui.collect_rows = original_rows
        core.generate_reports = original_generate


def main():
    test_grouping_and_selection()
    test_bad_files_are_not_selectable()
    test_summary_money()
    test_finish_renders_results()
    test_async_scan_and_generate()
    print("gui checks passed: grouping, ticking, duplicates, counts, results")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
