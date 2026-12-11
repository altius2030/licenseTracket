# -*- coding: utf-8 -*-
"""Custom date-range filter for «Срок ID» (id_expiry): Свой период…."""
import datetime as dt
import os
import shutil
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import main as m
from database import Database

tmpdir = tempfile.mkdtemp(prefix="lt_idrange_")
db = Database(os.path.join(tmpdir, "test.db"))

# (name, id_expiry) — boundary values must be included
specs = [
    ("before", "2026-01-10"),
    ("start", "2026-03-01"),
    ("mid", "2026-03-15"),
    ("end", "2026-03-31"),
    ("after", "2026-04-05"),
    ("nodate", None),
]
ids = {}
for name, exp in specs:
    data = {"full_name": name, "category": "GBS-market", "sheet_name": "GBS"}
    if exp:
        data["id_expiry"] = exp
    ids[name] = db.create_license(data)

app = m.LicenseTrackerApp()
app.withdraw()
app.db = db
app.current_category = "GBS-market"
app.current_sheet = ""

# --- direct matcher: inclusive bounds, both formats, missing values ---
F, T = dt.date(2026, 3, 1), dt.date(2026, 3, 31)
assert app._matches_date_range("2026-03-15", F, T)
assert app._matches_date_range("2026-03-01", F, T), "start boundary must be included"
assert app._matches_date_range("2026-03-31", F, T), "end boundary must be included"
assert app._matches_date_range("01.03.2026", F, T), "DD.MM.YYYY must parse"
assert not app._matches_date_range("2026-02-28", F, T)
assert not app._matches_date_range("2026-04-01", F, T)
assert not app._matches_date_range(None, F, T), "missing date must not match a range"
assert app._matches_date_range(None, None, None), "empty range matches everything"
print("MATCHER OK")


def visible_names():
    return [app.tree.item(i, "values")[0] for i in app.tree.get_children()]


# --- full range ---
app.days_filter = "Свой период…"
app.id_from, app.id_to = F, T
app._refresh_data()
app.update()
names = visible_names()
assert set(names) == {"start", "mid", "end"}, names
assert "Срок ID:" in app.info_label.cget("text"), app.info_label.cget("text")
print("FULL RANGE OK:", names)

# --- only start bound ---
app.id_from, app.id_to = F, None
app._refresh_data()
app.update()
assert set(visible_names()) == {"start", "mid", "end", "after"}
print("ONLY FROM OK")

# --- only end bound ---
app.id_from, app.id_to = None, T
app._refresh_data()
app.update()
assert set(visible_names()) == {"before", "start", "mid", "end"}
print("ONLY TO OK")

# --- empty range behaves like no filter ---
app.id_from = app.id_to = None
app._refresh_data()
app.update()
assert set(visible_names()) == set(ids.keys())
print("EMPTY RANGE OK")

# --- reset clears the custom range ---
app.id_from, app.id_to = F, T
app._reset_filters()
assert app.id_from is None and app.id_to is None
assert app.days_filter == "Все"
app.update()
assert set(visible_names()) == set(ids.keys())
print("RESET OK")

# --- dropdown contains the new option ---
opts = app.days_filter_menu._values if hasattr(app.days_filter_menu, "_values") else None
if opts is None:
    # fall back to the stored option list
    opts = app.days_filter_menu._options
assert "Свой период…" in opts, opts
print("DROPDOWN OPTION OK")

app.destroy()
shutil.rmtree(tmpdir, ignore_errors=True)
print("ALL ID-RANGE TESTS PASSED")
