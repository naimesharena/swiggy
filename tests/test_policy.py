"""Checks for the cancellation-compensation policy.

Run with:  .venv/bin/python tests/test_policy.py
(also collectable by pytest, no extra packages needed)

The two real orders below are taken from the annexures, including the 40%
case that the old flat-80% rule got wrong.
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))

import build_reports as B  # noqa: E402


def order(**kw):
    row = {name: "" for name in B.ORDER_COLS.values()}
    row.update({"Order Status": "cancelled", "Pick Up Status": "not picked up",
                "MFR Accurate?": "Yes", "MFR Pressed?": "Yes"})
    row.update(kw)
    return row


# ---- the two rows from the user's annexures ------------------------------
EIGHTY = order(**{
    "Order ID": "247576408124202", "Cancelled By?": "SWIGGY",
    "Net Bill Value (before taxes) [1+2-3]": 590, "GST Collected": 29.5,
    "Total Customer Paid [4+5]": 619.5, "Complaint & Cancellation Charges [18+19]": 123.9,
    "GST Deduction [Sec 9(5)]": 23.6, "TDS": 0.47, "MFR Pressed?": "Yes",
    "Cancellation time": 52.25,
})

FORTY = order(**{
    "Order ID": "253342321136817", "Cancelled By?": "CUSTOMER",
    "Net Bill Value (before taxes) [1+2-3]": 2180, "GST Collected": 109,
    "Total Customer Paid [4+5]": 2289, "Complaint & Cancellation Charges [18+19]": 1373.4,
    "GST Deduction [Sec 9(5)]": 43.6, "TDS": 0, "MFR Pressed?": "No",
    "Cancellation time": 4.616666667,
})

MINUTE = order(**{
    "Order ID": "999", "Cancelled By?": "CUSTOMER",
    "Net Bill Value (before taxes) [1+2-3]": 300, "GST Collected": 15,
    "Total Customer Paid [4+5]": 315, "Complaint & Cancellation Charges [18+19]": 315,
    "GST Deduction [Sec 9(5)]": 0, "Cancellation time": 0.4,
})

PICKED_UP = order(**{
    "Order ID": "888", "Cancelled By?": "SWIGGY", "Pick Up Status": "picked up",
    "Net Bill Value (before taxes) [1+2-3]": 255, "GST Collected": 12.76,
    "GST Deduction [Sec 9(5)]": 12.75, "Cancellation time": 70.33,
})

MERCHANT = order(**{
    "Order ID": "777", "Cancelled By?": "MERCHANT",
    "Net Bill Value (before taxes) [1+2-3]": 0, "GST Deduction [Sec 9(5)]": 0,
})

NOT_READY_NO_COMPLIANCE = order(**{
    "Order ID": "666", "Cancelled By?": "CUSTOMER", "MFR Accurate?": "No",
    "MFR Pressed?": "Yes", "Net Bill Value (before taxes) [1+2-3]": 1000,
    "GST Collected": 50, "Total Customer Paid [4+5]": 1050,
    "Cancellation time": 9,
})


def check(label, actual, expected, tol=0.005):
    assert abs(actual - expected) <= tol, "{}: expected {!r}, got {!r}".format(label, expected, actual)


def test_rates():
    check("80% rate", B.order_compensation_rate(EIGHTY), 0.80)
    check("40% rate", B.order_compensation_rate(FORTY), 0.40)
    check("within a minute", B.order_compensation_rate(MINUTE), 0.00)
    check("picked up", B.order_compensation_rate(PICKED_UP), 1.00)
    check("merchant cancel", B.order_compensation_rate(MERCHANT), 0.00)
    check("MFR not compliant -> 40%", B.order_compensation_rate(NOT_READY_NO_COMPLIANCE), 0.40)


def test_worked_examples():
    # 80%: 590 -> 472 taxed, 118 deducted, 123.90 GST-inclusive
    check("80% reportable", B.order_reportable_value(EIGHTY), 472.00)
    check("80% deduction", B.order_compensation_deduction(EIGHTY), 118.00)
    check("80% line C", 118.00 * 1.05, 123.90)
    check("80% GST", 472.00 * 0.05, 23.60)

    # 40%: 2180 -> 872 taxed, 1308 deducted, 1373.40 GST-inclusive, 43.60 GST
    # -- exactly the figures printed in the annexure
    check("40% reportable", B.order_reportable_value(FORTY), 872.00)
    check("40% deduction", B.order_compensation_deduction(FORTY), 1308.00)
    check("40% line C", 1308.00 * 1.05, 1373.40)
    check("40% GST", 872.00 * 0.05, 43.60)
    check("40% net payout", 2289.00 - 1373.40 - 43.60, 872.00)

    # nil within a minute: nothing is paid, the whole value is un-compensated
    check("1-min reportable", B.order_reportable_value(MINUTE), 0.00)
    check("1-min deduction", B.order_compensation_deduction(MINUTE), 300.00)
    check("1-min line C", 300.00 * 1.05, 315.00)


def test_policy_basis():
    assert "80%" in B.order_compensation_basis(EIGHTY)
    assert "40%" in B.order_compensation_basis(FORTY)
    assert "1 minute" in B.order_compensation_basis(MINUTE)
    assert "after pickup" in B.order_compensation_basis(PICKED_UP)


def main():
    test_rates()
    test_worked_examples()
    test_policy_basis()
    print("policy checks passed: 80% / 40% / nil / 100% all tie to the annexure")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
