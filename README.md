# Swiggy payout annexures — consolidation & GST return working

This folder holds the weekly Swiggy payout annexures for **01–30 September 2026** and the
workbooks built from them, for two outlets of the same brand:

| Annexures | Outlet | Restaurant ID | GSTIN | Orders | Net payout |
|---|---|---|---|---|---|
| the five files in this folder | Cheesecake Mills, **Vesu**, Surat | 544662 | 24AAQFC3084Q1ZT | 95 | ₹30,139.91 |
| the five files in `creamy/` | Cheesecake Mills, **Adajan**, Surat | 833170 | 24GJOPA4594Q1ZE | 78 | ₹25,416.90 |

## Deliverables (`reports/`)

One folder per outlet, with a small `index.txt` listing what was produced where:

| File | What it is |
|---|---|
| `Cheesecake_Mills_544662/Swiggy_Consolidated_Report.xlsx` | **Consolidated data report** — all 5 payout cycles merged into one data set |
| `Cheesecake_Mills_544662/Swiggy_GST_Return_Working.xlsx` | **GST return filing working** — period-wise tax working, GSTR-1/GSTR-3B support, Sec 9(5) and TCS/TDS reconciliation |
| `Cheesecake_Mills_544662/Swiggy_Order_Level_All_Periods.csv` | Flat CSV of all 95 orders (for Tally / Excel / BI) |
| `Cheesecake_Mills_833170/…` | The same three files for the Adajan outlet (78 orders) |
| `index.txt` | Which outlet is in which folder, with order counts and net payouts |

The whole tool is **one file — `build_reports.py`**. The policy engine, both report builders, the GST working
and the file chooser all live inside it, so there is nothing else to copy, install or import. Double-click it
(or run it with no arguments) and the Explorer-style window opens — see [Re-running](#re-running).

### 1. Consolidation report — sheets

- **Cover** — scope, source files, basis of preparation
- **Period Summary** — one line per payout cycle: orders, sales, fees, ads, taxes and net payout, with grand totals
- **Payout Breakup** — Swiggy's full payout-breakup structure (lines A→G with all sub-lines) side by side for every cycle
- **Delivered vs Cancelled** — how each cycle's net payout splits between delivered orders, cancelled orders and ads
- **Order Level (All Periods)** — every order in one filterable table, tagged with its payout cycle (cancelled rows in amber), with a `GST-reportable value` column
- **Cancelled Orders** — the compensation policy in full (100% / 80% / 40% / nil) with the orders each rule caught, every compensated order worked at its own rate, plus restaurant cancellations and cancellations made after pickup, and their effect on the month's GST
- **Channel Split** — only when the annexures carry more than one platform (Swiggy / Toing): orders, sales and tax by channel
- **Ads & Adjustments** — growth investments / adjustments deducted at restaurant level
- **Discounts**, **Complaints** — campaign and complaint buckets reported by Swiggy
- **Reconciliation** — 81 automated tie-out checks with status and exceptions
- **Field Definitions** — glossary plus notes on the sign conventions

### 2. GST working — sheets

- **Read Me** — basis, legal position, and the two reporting views
- **GST Snapshot** — the month's position on one page
- **Period-wise GST** — the same numbers split by payout cycle
- **GSTR-1 Working** — rate-wise outward supply working on the reportable value (Table 14 / B2CS)
- **GSTR-3B Working** — Table 3.1.1(ii) working, ITC position, and an annexure-to-return reconciliation
- **Sec 9(5) Reconciliation** — GST billed vs GST actually discharged by Swiggy, with the cancellation adjustment and order-wise exceptions
- **TCS & TDS** — why TCS is nil and the Sec 194-O income-tax TDS reconciliation
- **Order-wise GST Register** — all 95 orders with taxable value, CGST/SGST split and tax discharged
- **Checks & Caveats** — 14 tie-outs performed and points to confirm with your CA

## Headline figures (01–30 Sep 2026)

| | |
|---|---|
| Orders | 95 (92 delivered, 3 cancelled) across 5 payout cycles |
| Taxable value (item total + packaging − discounts) | ₹46,236.33 |
| Billed value (all orders) | ₹46,236.33 |
| Less: un-compensated 20% of the pre-pickup cancellation | ₹118.00 |
| **GST-reportable value** | **₹46,118.33** |
| GST discharged by Swiggy u/s 9(5) @5% | ₹2,305.92 (CGST ₹1,152.96 + SGST ₹1,152.96) |
| GST billed to customers on the full value (memo) | ₹2,311.94 |
| TCS u/s 52 | Nil (not applicable to Sec 9(5) supplies) |
| TDS u/s 194-O | ₹46.14 (0.1% of item total) |
| Gross collected from customers | ₹48,548.27 |
| GST on the un-compensated 20% (deducted, not payable) | ₹5.90 |
| **Net payouts credited by Swiggy** | **₹30,139.91** |

### Headline figures — Cheesecake Mills, Adajan (833170)

| | |
|---|---|
| Orders | 78 (76 delivered, 2 cancelled) across 5 payout cycles |
| Sales channels | Swiggy 77 orders · Toing 1 order (one annexure covers both) |
| Billed / GST-reportable value | ₹36,567.28 (no compensated pre-pickup cancellation, so no adjustment) |
| GST discharged by Swiggy u/s 9(5) @5% | ₹1,828.37 (CGST ₹914.18 + SGST ₹914.19) |
| GST billed to customers | ₹1,828.52 — ₹0.15 paise rounding, no policy difference |
| TCS u/s 52 | Nil (not applicable to Sec 9(5) supplies) |
| TDS u/s 194-O | ₹36.63 |
| **Net payouts credited by Swiggy** | **₹25,416.90** |

## The cancellation-compensation policy (explains the GST difference)

The rate is **not always 80%**. Swiggy's policy decides the rate order by order:

| Policy rule | Compensation payable |
|---|---|
| Buyer cancels within **1 minute** of placing the order | **Nil** — the order is not paid for |
| Accepted, prepared **and picked up** by the delivery partner | **100%** of the gross value, after service fee and other deductibles |
| Accepted but **not picked up**, MFR compliant, **food marked ready** | **80%** of the gross value, after service fee and other deductibles |
| Accepted but **not picked up**, MFR compliant, **food not marked ready** | **40% of the net value** (order value excluding tax) |
| Accepted but **not picked up**, **MFR not compliant** in the previous week | **40% of the net value** (order value excluding tax) |
| Cancelled before the restaurant accepted / confirmed the order | **Nil** — not eligible |
| Pre-packaged items cancelled before pickup | **Nil** — not eligible (the item can be sold again) |

The restaurant is taxed on the compensation it actually receives, so the same arithmetic works at every rate:

```
reportable value        = rate × net bill value
GST discharged u/s 9(5) = 5% × reportable value
un-compensated balance  = (1 − rate) × net bill value
deducted from the payout = un-compensated balance + its 5% GST
```

### Worked example — 80% (food marked ready)

Order `247576408124202`, 01–05 Sep, cancelled by Swiggy 52.25 minutes after ordering, not picked up, MFR
pressed = Yes:

| Basis | Value | GST @5% | Total |
|---|---|---|---|
| Net bill value of the order | ₹590.00 | ₹29.50 | ₹619.50 paid by the customer |
| **Compensation side** — 80% | ₹472.00 | ₹23.60 | ₹495.60 credited |
| **Un-compensated side** — 20% | ₹118.00 | ₹5.90 | **₹123.90 deducted** |

Every rupee closes, three ways: value ₹472.00 + ₹118.00 = ₹590.00; cash ₹495.60 + ₹123.90 = ₹619.50;
GST ₹23.60 discharged + ₹5.90 not payable = ₹29.50 collected.

### Worked example — 40% (food not marked ready)

Order `253342321136817`, cancelled by the customer 4.62 minutes after ordering, not picked up, MFR pressed =
**No** — so the 40% rule applies instead of the 80% one:

| Basis | Value | GST @5% | Total |
|---|---|---|---|
| Net bill value of the order | ₹2,180.00 | ₹109.00 | ₹2,289.00 paid by the customer |
| **Compensation side** — 40% | ₹872.00 | ₹43.60 | ₹915.60 credited |
| **Un-compensated side** — 60% | ₹1,308.00 | ₹65.40 | **₹1,373.40 deducted** |

This is exactly what the annexure shows: *Customer Cancellations* / *Complaint & Cancellation Charges
[18+19]* = **₹1,373.40**, *GST Deduction* = **₹43.60**, and *Net Payout* = **₹872.00**. Applying the 80% rule
here would have deducted ₹436.00 instead of ₹1,308.00 and overstated the GST-reportable value by ₹872.00.

### How the tool decides, and what it checks

- The rate is read off each order's `Cancelled By?`, `Pick Up Status`, `MFR Pressed?`, `MFR Accurate?` and
  `Cancellation time` (stored in minutes), so one annexure can mix 80% and 40% orders.
- `MFR Accurate?` is the only MFR-compliance signal in the annexure, so it stands in for "MFR compliant in
  the previous week". Rules 6 and 7 (cancelled before acceptance, pre-packaged items) cannot be detected —
  the annexure carries no acceptance timestamp and no pre-packaged flag — and are disclosed as caveats.
- All three annexure columns are tied back order by order: the compensation + the un-compensated balance =
  the net bill value; the GST-inclusive deduction = line C; and GST discharged = 5% × the compensation.
- The **Cancelled Orders** sheet lists the policy in full with the number of orders each rule caught in the
  selection, then shows every compensated order with its rate, cancellation time and the clause applied.

Applied to the whole Vesu month: ₹46,236.33 billed − ₹118.00 (the un-compensated 20% of its one 80% order)
= **₹46,118.33** × 5% = **₹2,305.92**, exactly the GST Swiggy discharged. The ₹6.02 difference between the GST
billed to customers and the GST discharged is fully explained — **₹5.90 policy + ₹0.12 paise rounding**.

Orders cancelled **by the restaurant** are the opposite case: no compensation and no supply, so no GST arises
on the food at all — only the cancellation charge, which is quoted *exclusive* of GST with 18% added on top
(₹82.50 + ₹14.86 and ₹252.25 + ₹45.40, both recovered through "Total Swiggy Fees").

A third case appears in the Adajan data: an order cancelled **after it had been picked up** (cancelled by
Swiggy, but the food was already on its way). The supply stands, so the **full** order value is taxable and the
5% GST is discharged on it — under the policy that is the 100% rate, and no cancellation deduction is made.
The cases are separated on the **Cancelled Orders** sheet of the consolidated report:

| Case | Policy rate | GST-reportable value | Where |
|---|---|---|---|
| Cancelled before pickup, not by the restaurant | 80% / 40% / nil | rate × billed value | section A |
| Cancelled by the restaurant | none | nil on the food (charge + 18% GST only) | section B |
| Cancelled after pickup | 100% | the full billed value | section B2 |

Both workbooks and the CSV carry this logic: a `GST-reportable value` column (rate × billed value for a
pre-pickup cancellation, full value otherwise), a dedicated **Cancelled Orders** sheet in the consolidation
report (policy table, section A compensated orders, section B restaurant-cancelled orders, section B2
after-pickup orders, section C annexure-column mapping, section D month effect), and a compensation-adjusted
Section 9(5) reconciliation in the GST working.

## Things worth acting on

1. **Ads deductions** — ₹170.21 (Top Picks ₹110.62 + Ads Offers ₹59.59) was recovered in 4 of the 5 cycles,
   ₹680.84 for the month, against "Aug-26" packs.
2. **Discount details missing** — every annexure says *"Unable to fetch Campaign Details"*, even though
   75 orders carried a discount code. Worth chasing.
3. **Direct sales are not in the annexures** — add dine-in / takeaway / own-delivery figures before filing
   GSTR-1 Table 7 and GSTR-3B Table 3.1(a).
4. **Check the customer's invoice for the cancelled order** — the customer was billed GST on ₹590.00 while only
   ₹472.00 of value was taxed. Keep this working as the explanation for the difference.
5. **Paise differences** — a few cycles show ₹0.01–0.17 differences between their own columns; these are inside
   Swiggy's annexures and are disclosed, not adjusted.

## Re-running

`build_reports.py` is the **only** file you need. It uses nothing but the Python standard library plus
`openpyxl` (for the Excel files). If `openpyxl` is missing, the tool says so in a dialog and offers to install
it for you — say **Yes** and it restarts itself.

```bash
python build_reports.py                      # the window (or simply double-click the file)
python build_reports.py --all                # every annexure in this folder, no menu
python build_reports.py --term               # the terminal menu
python build_reports.py --list               # just show what would be read
```

Windows: double-clicking a `.py` file uses whichever Python is registered for it, which is fine — the window
opens on top of a console that prints any error message instead of vanishing. If your Python is a Microsoft
Store install and the file does nothing, run `python build_reports.py` from a Command Prompt instead.

### Desktop file picker (Explorer-style)

Double-click **`build_reports.py`**. A normal window appears with a folder tree and a file list, like
Windows Explorer:

```
┌ Swiggy payout reports ───────────────────────────────────────────────────────────────────┐
│ [↑ Up]  [🏠 Project]  [ C:\Users\…\swiggy                              ]  [Go]  [Excel ▾] │
│ ┌ Folders ─────────────┐ ┌ Files ─────────────────────────────────────────────────────┐ │
│ │ ▾ C:\                │ │ 📁  creamy               —            —      —       —     │ │
│ │   ▾ Users            │ │    invoice_Annexure_544662_09092026_…  01-09-2026  19  544662│ │
│ │     ▾ naimesh        │ │    invoice_Annexure_544662_16092026_…  06-09-2026  25  544662│ │
│ │       ▸ swiggy       │ │    invoice_Annexure_544662_23092026_…  13-09-2026  24  544662│ │
│ │       ▸ Documents    │ │    …                                                       │ │
│ └──────────────────────┘ └────────────────────────────────────────────────────────────┘ │
│ [ Add selected files → ]   select one or more (Ctrl/Shift-click), or double-click a file │
│ ┌ Selected annexures ───────────────────────────────────────────────────────────────────┐ │
│ │ File                          Outlet                 Payout period        Orders  Net │ │
│ │ invoice_Annexure_…_09092026…  Cheesecake Mills (544662) 01–05 Sep         19   ₹6,845.46│
│ │ invoice_Annexure_…_16092026…  Cheesecake Mills (544662) 06–12 Sep         25   ₹7,479.09│
│ └───────────────────────────────────────────────────────────────────────────────────────┘ │
│ GST rate [auto ▾]  Output [reports          ] […]  ☑ CSV  [Generate reports] [Open folder]│
└───────────────────────────────────────────────────────────────────────────────────────────┘
```

- **Browse anywhere.** The left pane is the folder tree (all drives on Windows, `/` and home elsewhere,
  plus a *Project* shortcut). Double-click a folder in the right pane to open it, press **↑ Up**, type a
  path in the box and press Enter, or press F5 to refresh. Only Excel workbooks are listed by default;
  switch the drop-down to *All files* if needed.
- **Pick the files.** Select one or more with Ctrl/Shift-click (Ctrl+A selects the whole folder) and press
  **Add selected files →**, or simply double-click a file. Files can come from different folders — the
  list builds up as you go.
- **Check before you build.** Every added file is read once in the background and shown with its outlet,
  payout period, order count and net payout, so the right weeks are easy to confirm.
- **Duplicates are caught.** The same annexure kept in two folders is marked *"duplicate — read once"* and
  left out of the totals, so nothing is counted twice.
- Choose the GST rate, output folder and CSV option, then **Generate reports** (or Ctrl+Enter). The log
  at the bottom shows what was written and **Open output folder** takes you there.

Tkinter ships with the standard Python installers on Windows and macOS. On Linux it is often a separate
package (`sudo apt install python3-tk`). Without it the window cannot open: the tool says so in the console
and, if you are in a terminal, shows the menu there instead — or use `--term` / `--all` directly.

The policy rules and the picker are covered by two plain-Python tests (no test framework needed):

```bash
.venv/bin/python tests/test_policy.py
# policy checks passed: 80% / 40% / nil / 100% all tie to the annexure
.venv/bin/python tests/test_gui_window.py
# gui checks passed: explorer, selection, duplicates, navigation, generate
```

### Terminal menu

`python build_reports.py --term` shows what it found and asks which files to use (this is also what runs if
the machine has no Tkinter, e.g. a bare Linux server):

```
  #   File                                            Restaurant (ID)             Payout period           Orders   Payout (Rs)
  ----------------------------------------------------------------------------------------------------------------------------
  1   invoice_Annexure_544662_01102026_1790849827...  Cheesecake Mills (544662)   20 September - 26 Sep   10        2,972.66
  2   invoice_Annexure_544662_03102026_1791048772...  Cheesecake Mills (544662)   27 September - 30 Sep   17        4,819.24
  3   invoice_Annexure_544662_09092026_1788952060...  Cheesecake Mills (544662)   01 September - 05 Sep   19        6,845.46
  4   invoice_Annexure_544662_16092026_1789552968...  Cheesecake Mills (544662)   06 September - 12 Sep   25        7,479.09
  5   invoice_Annexure_544662_23092026_1790175033...  Cheesecake Mills (544662)   13 September - 19 Sep   24        8,023.46

  Select the files to include:
      all            every valid annexure listed above
      1 3 5          particular numbers (spaces or commas)
      1-3            a range of numbers
      <path>         a file, folder or glob (e.g. D:/annexures/*.xlsx)
      f              change the folder to scan
      q              quit
```

Any file that is not a Swiggy annexure (a previous report, a template) is shown as
`-- not an annexure --` with the reason, and is simply left out.

### Command line

| Option | Effect |
|---|---|
| `files …` | annexure files, folders or globs (`a.xlsx`, `D:/annexures`, `D:/annexures/*.xlsx`) |
| `--dir FOLDER` / `-d` | folder to scan for annexures (default: the script's folder) |
| `--all` / `-a` | use every annexure found, no menu |
| `--list` / `-l` | show what would be read, then exit |
| `--outdir DIR` / `-o` | where to write the reports (default: `reports/`) |
| `--gst-rate N` | force the GST rate instead of auto-detecting it |
| `--no-csv` | skip the order-level CSV |
| `--term` | use the terminal menu instead of the desktop window |

Examples:

```bash
python build_reports.py --list                                   # what is in this folder?
python build_reports.py --all                                    # all 5 cycles -> reports/
python build_reports.py --dir "D:/Swiggy Oct" --all --outdir out # another month
python build_reports.py invoice_Annexure_*_09092026_*.xlsx       # just one week
```

### Two outlets, one command

Running the tool from the project root picks up both outlets' annexures (the five here and the five in
`creamy/`) and writes one folder per outlet:

```bash
.venv/bin/python build_reports.py --all
```

```
  Cheesecake Mills (544662)   95 orders   net payout Rs 30,139.91   ->  reports/Cheesecake_Mills_544662
  Cheesecake Mills (833170)   78 orders   net payout Rs 25,416.90   ->  reports/Cheesecake_Mills_833170
```

Because both outlets trade under the same name, the restaurant ID is added to the folder name so that one
outlet's reports can never overwrite the other's.

### Using it for other restaurants

The tool does not hard-code this restaurant. For every file it reads the identity from the **Summary** sheet
(restaurant name, outlet, Restaurant ID, GSTIN), takes the period from the file name
(`invoice_Annexure_<id>_<ddmmyyyy>_<…>.xlsx`) and the year from the Summary sheet, and works out the GST rate
from the annexure data (falling back to 5%). Nothing else is assumed.

- One restaurant selected → outputs go straight into `reports/` (as here).
- Several restaurants selected → each gets its own folder `reports/<Restaurant_Name>_<ID>/`, plus a small
  `reports/index.txt` listing what was produced where.
- The GSTIN's state code drives the state name and place of supply on every sheet (Gujarat 24, Maharashtra 27 …),
  so an outlet in another state is labelled correctly without any code change.
- The Order Level sheet is read by **column heading**, not by column position, so a client file with an extra
  column inserted, a column renamed, or an optional column missing still reads correctly. If a column the
  reports genuinely need is absent, the file is reported as skipped with the column names listed instead of
  producing wrong figures.
- The same annexure kept in two folders (for example `creamy/` and the project root) is detected as a
  duplicate and read **once**, so totals are never double-counted. Duplicates are shown in the file list as
  `duplicate of #N`, and reported when the run starts.
- The **Payout Breakup** sheet is read by its column headings, not by fixed columns. Some annexures print a
  single Delivered / Cancelled / Total block; the newer ones print one block **per sales channel**
  (Swiggy and Toing) followed by a Total column. Both shapes are summed into the same figures, and a
  **Channel Split** sheet is added to the consolidated report when more than one channel is present.
- The **Summary** sheet is read with the tightest label match, so a file that lists "Total orders on Swiggy",
  "Total orders on Toing" *and* "Total Orders (Delivered + Cancelled)" reports the combined count, not the
  Swiggy-only one.
- Cancellations are classified three ways — compensated before pickup (80%), cancelled by the restaurant
  (no supply), and cancelled after pickup (supply stands, full value taxed) — instead of assuming every
  non-compensated cancellation was the restaurant's.
- A file that cannot be read is reported (with the missing sheets) and skipped; the other restaurants are
  still processed.

Inputs are always read **by column and label, never by fixed row**, and the Order Level columns are matched
by heading, so Swiggy can change the annexure layout slightly (or a client can be on a newer template) without
breaking anything.

> **Keeping one copy of each annexure.** If the same weekly file is stored twice, put both copies in the
> selection and the tool will read one and say which file it treated as the duplicate. Removing one of the
> two copies keeps the folder tidy, but it is not necessary.

> Food delivery through Swiggy is a local (intra-state) supply, so the tax is split CGST/SGST on the restaurant's
> own state code. The annexures do not carry the customer's delivery state; if you ever need IGST treatment for
> an inter-state delivery, that split has to be made outside this working.

> The GST workbook is a data-preparation aid built from Swiggy's data. It is not tax advice —
> confirm the reporting treatment with your CA before filing.
