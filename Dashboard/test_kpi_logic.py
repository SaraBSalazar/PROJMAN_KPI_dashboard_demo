"""Unit tests for the pure, Streamlit-free decision logic in kpi_data.py, kpi_activity.py and
kpi_charts.py (also Streamlit-free -- it only takes already-filtered data and builds Plotly
figures, so its own non-rendering logic, like fig_cv_skill_matrix's eras union, is just as
testable here), plus the handful of helpers in kpi_gains_editor.py that decide WHAT an editor
writes before any widget is involved (_parent_carryover, _save_delivered). The
exceptions are the tests that use a _Sandbox: most of them run a page on made-up data.

Different job from test_dashboard.py: that one is a smoke test -- it loads the real ../Data
and checks every page still runs, but says nothing about whether any particular number or
decision is actually correct. This file never touches ../Data at all. Every test builds its
own tiny DataFrame/dict by hand and calls one function directly, so a failure here points at
one specific documented rule rather than "something, somewhere, broke".

Run from the Dashboard folder:

    python test_kpi_logic.py

Plain script, no pytest/unittest -- same shape as test_dashboard.py: a check() helper that
prints OK/FAIL, a main() that calls it, sys.exit(main()) at the bottom.
"""

import copy
import importlib
import json
import os
import re
import shutil
import stat
import sys
import tempfile
from contextlib import contextmanager
from pathlib import Path
from types import SimpleNamespace

import openpyxl
import pandas as pd
from datetime import date, datetime, timedelta

import kpi_activity as ka
import kpi_charts as kc
import kpi_calendar as kcal
import kpi_data as kd
import kpi_gains_editor as kge


def check(name, got, want):
    ok = got == want
    print(f"{'OK' if ok else 'FAIL'}: {name}" + ("" if ok else f" -- got {got!r}, want {want!r}"))
    return ok


# --- _decide_state: the Delivered / In use / Potential call ------------------------------

def test_decide_state():
    results = []

    # A Special Project's own Completed date (goals_by_name) makes it Delivered.
    state = kd._decide_state("Special Project", "SP01", "In development",
                              goals_by_name={"sp01": True}, tools_by_name=None,
                              served_ids=[], is_parent=False)
    results.append(check("decide_state: finished Special Project -> Delivered/ratings",
                          state, ("Delivered", "ratings")))

    # Trigger 1: served_ids alone is enough, even with no live-table match at all (base
    # status falls all the way through to the unverified Status-column fallback).
    state = kd._decide_state("Special Project", "Nobody Rated This", "Unclear",
                              goals_by_name={}, tools_by_name={},
                              served_ids=["GEN_001"], is_parent=False)
    results.append(check("decide_state: served_ids alone -> In use/status",
                          state, ("In use", "status")))

    # Trigger 2: is_parent alone is enough -- no served project required.
    state = kd._decide_state("Special Project", "Nobody Rated This Either", "Unclear",
                              goals_by_name={}, tools_by_name={},
                              served_ids=[], is_parent=True)
    results.append(check("decide_state: is_parent alone -> In use/status",
                          state, ("In use", "status")))

    # Trigger 3: a matched Tool whose live Status isn't a retirement tag.
    state = kd._decide_state("Tools", "ToolX", "Unclear",
                              goals_by_name=None, tools_by_name={"toolx": ""},
                              served_ids=[], is_parent=False)
    results.append(check("decide_state: live Tool, not retired -> In use/tools",
                          state, ("In use", "tools")))

    # Same tool match, but Deprecated: none of the three triggers fire -> Potential.
    state = kd._decide_state("Tools", "DeprecatedTool", "Unclear",
                              goals_by_name=None, tools_by_name={"deprecatedtool": "deprecated"},
                              served_ids=[], is_parent=False)
    results.append(check("decide_state: deprecated Tool, nothing else -> Potential/tools",
                          state, ("Potential", "tools")))

    # The other retirement tag reads exactly the same way -- "Evolved to other tool" is just
    # as much a retirement as "Deprecated" for this call.
    state = kd._decide_state("Tools", "EvolvedTool", "Unclear",
                              goals_by_name=None, tools_by_name={"evolvedtool": "evolved to other tool"},
                              served_ids=[], is_parent=False)
    results.append(check("decide_state: evolved-tagged Tool, nothing else -> Potential/tools",
                          state, ("Potential", "tools")))

    # Delivered is now an independent flag (tools_delivered_by_name), not a Status word -- a
    # Tool whose own flag is True reaches Delivered directly through the tools_by_name match,
    # same as a finished Special Project does through goals_by_name. "Delivered to" (who) plays
    # no part in this decision at all (see _decide_state's own docstring); only the flag does.
    state = kd._decide_state("Tools", "DeliveredTool", "Unclear",
                              goals_by_name=None, tools_by_name={"deliveredtool": ""},
                              served_ids=[], is_parent=False,
                              tools_delivered_by_name={"deliveredtool": True})
    results.append(check("decide_state: live Tool, Delivered flag True -> Delivered/tools",
                          state, ("Delivered", "tools")))

    # Delivered and the retirement tag are independent: a Tool can be BOTH Deprecated
    # internally AND have its Delivered flag True (handed off externally) at once --
    # Delivered still wins the return outright, same as it always has.
    state = kd._decide_state("Tools", "DeliveredAndDeprecated", "Unclear",
                              goals_by_name=None, tools_by_name={"deliveredanddeprecated": "deprecated"},
                              served_ids=[], is_parent=False,
                              tools_delivered_by_name={"deliveredanddeprecated": True})
    results.append(check("decide_state: Delivered flag True AND Deprecated tag -> Delivered/tools",
                          state, ("Delivered", "tools")))

    # Nothing matches any live table, and the Status column doesn't say anything useful
    # either -- the plain Potential case.
    state = kd._decide_state("Special Project", "Mystery", "Idea stage",
                              goals_by_name={}, tools_by_name={},
                              served_ids=[], is_parent=False)
    results.append(check("decide_state: no match anywhere -> Potential/status",
                          state, ("Potential", "status")))

    # Status-column fallback, delivered branch: goals_by_name is None (no live ratings
    # table loaded at all), so Status="Completed" is the only thing deciding it.
    state = kd._decide_state("Special Project", "OldSP", "Completed",
                              goals_by_name=None, tools_by_name=None,
                              served_ids=[], is_parent=False)
    results.append(check("decide_state: Status fallback, Completed -> Delivered/status",
                          state, ("Delivered", "status")))

    # Status-column fallback, in-use branch: tools_by_name is None (no live tools table).
    state = kd._decide_state("Tools", "SomeTool", "In use",
                              goals_by_name=None, tools_by_name=None,
                              served_ids=[], is_parent=False)
    results.append(check("decide_state: Status fallback, In use -> In use/status",
                          state, ("In use", "status")))

    return results


# --- cv_role_trend: cv_role_metrics' per-period rows, reshaped for charting --------------

def test_cv_role_trend():
    results = []

    # cv_role_metrics' own order is newest-first (discover_periods' order) -- Y2 before Y1.
    # Y2 also carries an unmatched tool name (no row in gains_developments at all), to check
    # the "not yet catalogued -> Potential" default.
    metrics = {"periods": [
        {"label": "Y2", "projects_total": 5, "delivered": 3,
         "tools": ["ToolA", "ToolUnknown"], "specials": ["SpecialX"],
         "bands": [{"label": "Small", "range_label": "under 10 h", "n": 2, "median_days": 5.0},
                   {"label": "Medium", "range_label": "10-30 h", "n": 1, "median_days": 12.0},
                   {"label": "Large", "range_label": "over 30 h", "n": 0, "median_days": None}]},
        {"label": "Y1", "projects_total": 4, "delivered": 2,
         "tools": [], "specials": ["SpecialY"],
         "bands": [{"label": "Small", "range_label": "under 10 h", "n": 1, "median_days": 7.0},
                   {"label": "Medium", "range_label": "10-30 h", "n": 0, "median_days": None},
                   {"label": "Large", "range_label": "over 30 h", "n": 1, "median_days": 40.0}]},
    ], "totals": {"projects_total": 8}}  # one of the 5 + 4 is in both years
    trend = kd.cv_role_trend(metrics)
    subtitle = kc.fig_cv_projects_trend(trend).layout.title.subtitle.text
    results.append(check("fig_cv_projects_trend: a carried project counts once in the total",
                          "5 delivered of 8" in subtitle, True))

    results.append(check("cv_role_trend: flips to oldest-first for a left-to-right trend",
                          trend["labels"], ["Y1", "Y2"]))
    results.append(check("cv_role_trend: every per-period column flips the same way",
                          trend["delivered"], [2, 3]))
    results.append(check("cv_role_trend: band medians line up oldest-first, None kept as a gap",
                          trend["bands"][1]["median_days"], [None, 12.0]))
    results.append(check("cv_role_trend: band label/range carried through from the first period",
                          (trend["bands"][2]["label"], trend["bands"][2]["range_label"]),
                          ("Large", "over 30 h")))
    results.append(check("cv_role_trend: no gains_developments passed -> no portfolio column",
                          "portfolio" in trend, False))
    results.append(check("cv_role_trend: no periods -> nothing to chart",
                          kd.cv_role_trend({"periods": []}), {}))

    gains_developments = pd.DataFrame({
        "Project": ["ToolA", "SpecialX", "SpecialY"],
        "Category": ["Tools", "Special Project", "Special Project"],
        "state": ["Delivered", "In use", "Potential"],
    })
    joined = kd.cv_role_trend(metrics, gains_developments)
    results.append(check(
        "cv_role_trend: portfolio joins tools+specials to gains state, oldest-first, "
        "unmatched name -> Potential",
        [(p["delivered"], p["in_use"], p["potential"]) for p in joined["portfolio"]],
        [(0, 0, 1), (1, 1, 1)]))
    results.append(check(
        "cv_role_trend: a time-log project name with no gains row is left out",
        kd.cv_role_trend(metrics, gains_developments[
            gains_developments["Project"] != "SpecialX"])["portfolio"][1]["names"],
        ["ToolA", "ToolUnknown"]))

    return results


def test_cv_portfolio_promoted():
    """A promoted project is one development in the CV's by-year portfolio."""
    results = []
    band = {"label": "b", "range_label": "r", "median_days": 1, "n": 1}

    def portfolio(promoted, tools, specials, rows):
        """tools / specials / rows are Y1 and Y2 name lists, and the gains rows' names."""
        periods = [{"label": label, "projects_total": 1, "delivered": 1, "bands": [band],
                    "tools": tools[i], "specials": specials[i]}
                   for i, label in enumerate(("Y1", "Y2"))]
        developments = pd.DataFrame({"Project": rows, "state": ["In use"] * len(rows)})
        out = kd.cv_role_trend({"periods": periods[::-1], "promoted": promoted,
                                "totals": {"projects_total": 2}}, developments)
        return [p["names"] for p in out["portfolio"]]

    pair = [("Pair", "Pair")]
    results.append(check("cv portfolio: not promoted, each listed in its own year",
                         portfolio([], ([], ["Tool"]), (["Proj"], []), ["Proj", "Tool"]),
                         [["Proj"], ["Tool"]]))
    results.append(check("cv portfolio: promoted counts once, in the year the project started",
                         portfolio(pair, ([], ["Pair"]), (["Pair"], []), ["Pair"]),
                         [["Pair"], []]))
    results.append(check("cv portfolio: ... even when the tool is dated earlier",
                         portfolio(pair, (["Pair"], []), ([], ["Pair"]), ["Pair"]),
                         [[], ["Pair"]]))
    results.append(check("cv portfolio: promoted with no hours counts in the Built in year",
                         portfolio(pair, ([], ["Pair"]), ([], []), ["Pair"]),
                         [[], ["Pair"]]))
    results.append(check("cv portfolio: promoted then renamed, the old name is not a second one",
                         portfolio([("New", "New")], ([], ["New"]), (["Old"], []), ["New"]),
                         [[], ["New"]]))
    results.append(check("cv portfolio: a tool renamed by hand still counts once, under its tag",
                         portfolio([("Gadget", "Pair")], ([], ["Gadget"]), (["Pair"], []), ["Pair"]),
                         [["Pair"], []]))

    results.append(check("cv portfolio: a deleted project's tool, renamed since, counts once, "
                         "under the name its gains row has",
                         portfolio([("Gadget", "Pair")], ([], ["Gadget"]), (["Pair"], []),
                                   ["Gadget"]),
                         [["Gadget"], []]))

    tools = pd.DataFrame({"Name": ["Gadget", "Plain", "Alone"], "Built in": ["", "", ""],
                          kd.PROMOTED_FROM_COL: ["Pair", "", ""],
                          kd.HOURS_FROM_COL: ["", "", "Deleted"]})
    metrics = kd.cv_role_metrics([], tools_df=tools, all_pubs=[], all_outputs={})
    results.append(check("cv_role_metrics: lists the promoted pairs, project deleted or not",
                         metrics["promoted"], [("Gadget", "Pair"), ("Alone", "Deleted")]))
    return results


def test_hours_charts_shared_time_note():
    """Both hours charts warn when the same time is on each of them."""
    results = []
    cols = ["Tool/AI name", "Special project name", "Hours (exact)", "Project",
            "Major task name (chart)"]

    def subtitles(rows):
        log = pd.DataFrame(rows, columns=cols)
        return [fig(log).layout.title.subtitle.text
                for fig in (kc.fig_hours_by_tool, kc.fig_hours_by_special_project)]

    results.append(check("hours charts: no row tagged with both -> no note",
                         subtitles([["T", "", 1.0, "p", ""], ["", "S", 1.0, "p", ""]]),
                         [None, None]))
    results.append(check(
        "hours charts: a row tagged with both -> each names the other",
        subtitles([["T", "S", 1.0, "p", ""]]),
        ["Overlaps Hours by special project: don't add the two",
         "Overlaps Hours by tool: don't add the two"]))
    both = pd.DataFrame([["T", "S", 1.0, "p", ""]], columns=cols)
    results.append(check("hours charts: the snapshot's tools chart names no chart it lacks",
                         kc.fig_hours_by_tool(both, overlap_note=False).layout.title.subtitle.text,
                         None))
    return results


# --- is_preprint / cv_publications: the Preprint flag carried into the CV's pub list ------

def test_is_preprint():
    results = []

    results.append(check("is_preprint: explicit tick wins even with a plain journal venue",
                          kd.is_preprint({"preprint": True, "venue": "Nature Methods"}), True))
    results.append(check("is_preprint: unticked, no 'preprint' in venue -> not a preprint",
                          kd.is_preprint({"preprint": False, "venue": "bioRxiv"}), False))
    results.append(check(
        "is_preprint: no checkbox at all (older row) falls back to the word in Venue",
        kd.is_preprint({"venue": "bioRxiv preprint"}), True))
    results.append(check("is_preprint: neither the flag nor the word -> not a preprint",
                          kd.is_preprint({"venue": "bioRxiv"}), False))

    return results


def test_cv_publications():
    results = []

    # "Example Paper..." ticked Preprint on the Publications & Courses page but its Venue is
    # just "bioRxiv" (no literal word "preprint") -- the explicit flag has to be what makes
    # it show up as a preprint on the CV, not the venue text.
    all_pubs = {"2026": [
        {"title": "Example preprint paper", "venue": "bioRxiv",
         "date": "2026-12-01", "preprint": True, "projects": "GEN_007"},
        {"title": "Age-dependent disease tolerance", "venue": "bioRxiv preprint",
         "date": "2026-06-30", "projects": "PROT_036"},
        {"title": "A published paper", "venue": "Nature Methods", "date": "2026-01-15"},
    ]}
    merged = kd.cv_publications({"publications": []}, all_pubs)
    types = {r["title"]: r["type"] for r in merged}

    results.append(check(
        "cv_publications: the explicit Preprint checkbox tags it as a preprint on the CV",
        types["Example preprint paper"], "preprint"))
    results.append(check(
        "cv_publications: an older row with no checkbox still reads 'preprint' from Venue",
        types["Age-dependent disease tolerance"], "preprint"))
    results.append(check("cv_publications: a plain journal paper stays an article",
                          types["A published paper"], "article"))
    results.append(check("cv_publications: every ADA row is tagged for the CV's own badge",
                          all(r.get("ada") for r in merged), True))

    return results


# --- The editor round-trip helpers behind Publications & Courses (and the CV editors) ----

def test_content_sig():
    results = []
    rows = [{"title": "A", "projects": ["DNA_001", "STAT_002"]},
            {"title": "B", "projects": []}]
    added = rows + [{"title": "C", "projects": []}]
    changed = [rows[0], {"title": "B2", "projects": []}]
    retagged = [{"title": "A", "projects": ["DNA_001"]}, rows[1]]

    for name, make in (("list", list), ("DataFrame", pd.DataFrame)):
        sig = kd.content_sig(make(rows))
        results.append(check(f"content_sig ({name}, list cells): same rows, same signature",
                             kd.content_sig(make([dict(r) for r in rows])), sig))
        for what, other in (("changed", changed), ("retagged", retagged), ("added", added),
                            ("removed", rows[:1]), ("reordered", rows[::-1])):
            results.append(check(f"content_sig ({name}): a {what} row changes it",
                                 kd.content_sig(make(other)) != sig, True))

    # A set isn't JSON: it must be stringified, not raise.
    results.append(check("content_sig: a cell json can't serialise still signs",
                         len(kd.content_sig([{"projects": {"DNA_001"}}])), 12))
    return results


def test_duration_and_scale_bits():
    results = []
    for name, entry, want in (
            ("days only", {"days": 3, "hours": ""}, ["3 days"]),
            ("one day", {"days": 1}, ["1 day"]),
            ("hours only", {"days": "", "hours": 7}, ["7h"]),
            ("both", {"days": 4, "hours": 2.5}, ["4 days", "2h30min"]),
            ("neither, blank", {"days": "", "hours": ""}, []),
            ("neither, older row without the keys", {}, []),
            ("fractional days are not rounded", {"days": 2.5}, ["2.5 days"]),
            ("unparsable text is left out", {"days": "3 Weeks"}, [])):
        results.append(check(f"duration_bits: {name}", kd.duration_bits(entry), want))

    taught = "Course taught"
    for name, entry, want in (
            ("a taught course counts students", {"kind": taught, "scale": "20"},
             "20 students"),
            ("one student", {"kind": taught, "scale": "1"}, "1 student"),
            ("worded text is shown as typed", {"kind": taught, "scale": "20 people"},
             "20 people"),
            ("another kind gets no suffix", {"kind": "Conference poster", "scale": "20"}, "20"),
            ("no kind gets no suffix", {"scale": "20"}, "20"),
            ("blank", {"kind": taught, "scale": ""}, ""),
            ("None", {"kind": taught, "scale": None}, "")):
        results.append(check(f"scale_bit: {name}", kd.scale_bit(entry), want))
    return results


def test_table_frame_and_rows():
    results = []
    columns = ["title", "preprint", "days", "note"]
    rows = [{"title": "  A  ", "preprint": False, "days": 3, "note": "x"},
            {"title": "B", "preprint": True, "days": 2.5},
            {"title": "C", "days": "", "note": None}]
    frame = kd.table_frame(rows, columns)
    results.append(check("table_frame: a tick column stays boolean, a missing tick is False",
                         (frame["preprint"].dtype == bool, frame["preprint"].tolist()),
                         (True, [False, True, False])))
    results.append(check("table_frame: a numeric column with a blank stays numeric",
                         (pd.api.types.is_numeric_dtype(frame["days"]),
                          bool(pd.isna(frame["days"][2]))), (True, True)))
    results.append(check("table_frame: missing and None text read blank",
                         frame["note"].tolist(), ["x", "", ""]))

    back = kd.table_rows(frame, columns, required="title")
    results.append(check(
        "table_rows: round-trip keeps booleans, strips text, blanks stay blank",
        back, [{"title": "A", "preprint": False, "days": 3, "note": "x"},
               {"title": "B", "preprint": True, "days": 2.5, "note": ""},
               {"title": "C", "preprint": False, "days": "", "note": ""}]))
    results.append(check("table_rows: a whole number comes back an int, not 3.0",
                         type(back[0]["days"]), int))
    results.append(check("table_rows: an unticked row never reads as a preprint afterwards",
                         [kd.is_preprint(r) for r in back], [False, True, False]))

    dropped = pd.DataFrame([{"title": "", "venue": ""},
                            {"title": "   ", "venue": "Nature"},
                            {"title": None, "venue": float("nan")},
                            {"title": "Kept", "venue": ""}])
    results.append(check("table_rows: blank rows and rows without `required` are dropped",
                         kd.table_rows(dropped, ["title", "venue"], required="title"),
                         [{"title": "Kept", "venue": ""}]))
    results.append(check("table_rows: `required` defaults to the first column",
                         kd.table_rows(dropped, ["venue", "title"]),
                         [{"venue": "Nature", "title": ""}]))
    results.append(check("table_frame: no rows still gives every column",
                         list(kd.table_frame([], columns).columns), columns))
    return results


def test_date_and_tag_cells():
    results = []
    for text, want in (("2026-03-15", date(2026, 3, 15)), ("2026", date(2026, 1, 1)),
                       ("2026-03", date(2026, 3, 1)), ("", None), ("  ", None), (None, None),
                       ("nan", None), ("NaT", None), ("March sometime", None),
                       ("2026-13-01", None)):
        results.append(check(f"date_to_cell({text!r})", kd.date_to_cell(text), want))
    for cell, want in ((date(2026, 3, 15), "2026-03-15"),
                       (datetime(2026, 3, 15, 9, 30), "2026-03-15"),
                       (pd.Timestamp("2026-03-15"), "2026-03-15"),
                       (None, ""), (float("nan"), ""), (pd.NaT, ""),
                       (" 2026-03 ", "2026-03")):
        results.append(check(f"date_from_cell({cell!r})", kd.date_from_cell(cell), want))

    for text, want in (("", []), (None, []), (float("nan"), []), ("DNA_001", ["DNA_001"]),
                       (" DNA_001 ,STAT_002, ", ["DNA_001", "STAT_002"])):
        results.append(check(f"tags_to_cell({text!r})", kd.tags_to_cell(text), want))
    for cell, want in ((None, ""), (float("nan"), ""), ([], ""), (["DNA_001"], "DNA_001"),
                       (["DNA_001", " ", "STAT_002 "], "DNA_001, STAT_002"),
                       (" DNA_001, STAT_002 ", "DNA_001, STAT_002")):
        results.append(check(f"tags_from_cell({cell!r})", kd.tags_from_cell(cell), want))
    return results


def test_tagged_editor_frame_and_rows():
    results = []
    columns = ["title", "date", "preprint", "days", "hours", "projects"]
    rows = [{"title": "A", "date": "2026-03", "days": 3, "hours": "",
             "projects": "DNA_001, STAT_002"},
            {"title": "B", "date": "", "preprint": True, "days": "", "hours": 2.5,
             "projects": ""}]
    frame = kd.tagged_editor_frame(rows, columns)
    n = kd.N_BLANK_ROWS
    results.append(check("tagged_editor_frame: a delete column, then the fields",
                         list(frame.columns), ["🗑"] + columns))
    results.append(check("tagged_editor_frame: the blank rows follow the stored ones",
                         (len(frame), frame.index.tolist()), (2 + n, list(range(2 + n)))))
    results.append(check("tagged_editor_frame: cells are a date, a list and a real tick",
                         (frame["date"][0], frame["projects"][0],
                          frame["preprint"].tolist()[:3]),
                         (date(2026, 3, 1), ["DNA_001", "STAT_002"], [False, True, False])))
    results.append(check("tagged_editor_frame: days/hours stay numeric",
                         [pd.api.types.is_float_dtype(frame[c]) for c in ("days", "hours")],
                         [True, True]))

    typed = [{"title": "C", "date": "", "days": "", "hours": "2,5", "projects": ""}]
    typed_frame = kd.tagged_editor_frame(typed, columns)
    kept, _ = kd.tagged_editor_rows(typed_frame, columns, required="title", originals=typed)
    typed_frame.loc[0, "hours"] = 4.0
    fixed, _ = kd.tagged_editor_rows(typed_frame, columns, required="title", originals=typed)
    results.append(check("tagged_editor_rows: unreadable hours kept until a number replaces it",
                         (kept[0]["hours"], fixed[0]["hours"]), ("2,5", 4)))

    dated = [{"title": t, "date": d} for t, d in (
        ("Unreadable", "Spring 2026"), ("Month", "2026-03"), ("Changed", "2026-03"),
        ("Cleared", "2026-03"), ("Deleted", "2026"), ("After", "2026"))]
    dated_frame = kd.tagged_editor_frame(dated, ["title", "date"])
    dated_frame.at[2, "date"] = date(2026, 4, 2)
    dated_frame.at[3, "date"] = None
    dated_frame.loc[4, "🗑"] = True
    kept, _ = kd.tagged_editor_rows(dated_frame, ["title", "date"], required="title",
                                    originals=dated)
    results.append(check("tagged_editor_rows: a date nobody changed keeps its stored text",
                         {r["title"]: r["date"] for r in kept},
                         {"Unreadable": "Spring 2026", "Month": "2026-03",
                          "Changed": "2026-04-02", "Cleared": "", "After": "2026"}))
    results.append(check("unreadable_cells: text dates and lengths, not partial dates",
                         kd.unreadable_cells(dated + typed),
                         {(0, "date"): "Spring 2026", (6, "hours"): "2,5"}))

    saved, untitled = kd.tagged_editor_rows(frame, columns, required="title")
    results.append(check(
        "tagged_editor_rows: round-trip, blank rows gone and blank numbers not 0",
        saved,
        [{"title": "A", "date": "2026-03-01", "preprint": False, "days": 3, "hours": "",
          "projects": "DNA_001, STAT_002"},
         {"title": "B", "date": "", "preprint": True, "days": "", "hours": 2.5,
          "projects": ""}]))
    results.append(check("tagged_editor_rows: untouched blank rows are not 'untitled'",
                         untitled, 0))

    ticked = frame.copy()
    ticked.loc[0, "🗑"] = True
    saved, untitled = kd.tagged_editor_rows(ticked, columns, required="title")
    results.append(check("tagged_editor_rows: a ticked row is deleted, only that one",
                         ([r["title"] for r in saved], untitled), (["B"], 0)))

    for column, value in (("date", date(2026, 1, 2)), ("preprint", True), ("days", 1.0),
                          ("hours", 0.0), ("projects", ["DNA_001"])):
        filled = frame.copy()
        filled.at[2, column] = value
        results.append(check(f"tagged_editor_rows: only {column} filled in counts as untitled",
                             kd.tagged_editor_rows(filled, columns, required="title")[1], 1))

    cleared = frame.copy()
    cleared.loc[0, "title"] = "  "
    results.append(check("tagged_editor_rows: a cleared title is counted",
                         kd.tagged_editor_rows(cleared, columns, required="title")[1], 1))
    cleared.loc[0, "🗑"] = True
    results.append(check("tagged_editor_rows: unless that row is ticked for deletion",
                         kd.tagged_editor_rows(cleared, columns, required="title")[1], 0))
    results.append(check("tagged_editor_rows: the edited frame is left as it was",
                         "🗑" in cleared.columns, True))
    return results


# --- category_share_trend: category-hours share, reshaped across every period -----------

def test_category_share_trend():
    results = []

    # Y0 predates anything in the time log -- the time log not yet covering that far back,
    # not "nothing happened that year" -- so it should be dropped from the trend rather than
    # charted as an empty bar.
    periods = [
        {"label": "Y2", "start": pd.Timestamp("2025-10-15"), "end": pd.Timestamp("2026-10-15")},
        {"label": "Y1", "start": pd.Timestamp("2024-10-15"), "end": pd.Timestamp("2025-10-15")},
        {"label": "Y0", "start": pd.Timestamp("2023-10-15"), "end": pd.Timestamp("2024-10-15")},
    ]
    df = pd.DataFrame({
        "Category": ["Projects", "Tools", "Projects", "Tools", "Projects"],
        "Hours (exact)": [8.0, 2.0, 1.0, 9.0, 5.0],
        "_week_sort": [pd.Timestamp("2024-11-01"), pd.Timestamp("2024-11-01"),
                       pd.Timestamp("2025-11-01"), pd.Timestamp("2025-11-01"),
                       pd.Timestamp("2027-01-01")],  # after Y2 ends -- outside every period
    })
    trend = kd.category_share_trend(df, periods, ["Projects", "Tools", "Admin"])

    results.append(check("category_share_trend: flips to oldest-first for a left-to-right trend",
                          trend["labels"], ["Y1", "Y2"]))
    results.append(check("category_share_trend: an all-zero period is dropped, not charted empty",
                          trend["dropped"], ["Y0"]))
    results.append(check("category_share_trend: per-category hours line up oldest-first",
                          [c["hours"] for c in trend["categories"] if c["name"] == "Projects"][0],
                          [8.0, 1.0]))
    results.append(check("category_share_trend: a category never logged gets 0, not dropped",
                          [c["hours"] for c in trend["categories"] if c["name"] == "Admin"][0],
                          [0.0, 0.0]))
    results.append(check("category_share_trend: shares are a percent of that period's own total",
                          [round(c["pct"][1], 1) for c in trend["categories"] if c["name"] == "Tools"][0],
                          90.0))
    results.append(check("category_share_trend: a row outside every period is left out",
                          sum(c["hours"][0] + c["hours"][1] for c in trend["categories"]),
                          20.0))
    results.append(check("category_share_trend: no all-zero periods -> nothing dropped",
                          kd.category_share_trend(df, periods[:2], ["Projects", "Tools"])["dropped"],
                          []))
    results.append(check("category_share_trend: no periods -> nothing to chart",
                          kd.category_share_trend(df, [], ["Projects"]), {}))
    results.append(check("category_share_trend: every period all-zero -> nothing to chart",
                          kd.category_share_trend(pd.DataFrame({
                              "Category": pd.Series([], dtype=str),
                              "Hours (exact)": pd.Series([], dtype=float),
                              "_week_sort": pd.Series([], dtype="datetime64[ns]"),
                          }), periods, ["Projects"]), {}))

    return results


# --- specials_started_by_period: the time log's stand-in for tools.xlsx's "Built in" -----

def test_specials_started_by_period():
    results = []

    periods = [
        {"label": "Y1", "start": pd.Timestamp("2024-10-15"), "end": pd.Timestamp("2025-10-15")},
        {"label": "Y2", "start": pd.Timestamp("2025-10-15"), "end": pd.Timestamp("2026-10-15")},
    ]
    timelog = pd.DataFrame({
        "Special project name": ["SpecialY", "SpecialY", "SpecialX", "", "SpecialZero"],
        "Hours (exact)": [2.0, 3.0, 1.5, 4.0, 0.0],
        "_week_sort": [pd.Timestamp("2024-11-01"), pd.Timestamp("2025-11-01"),
                       pd.Timestamp("2025-12-01"), pd.Timestamp("2025-11-01"),
                       pd.Timestamp("2025-11-01")],
    })
    started = kd.specials_started_by_period(timelog, periods)

    results.append(check("specials_started_by_period: counted once, at its EARLIEST period",
                          started.get("Y1"), ["SpecialY"]))
    results.append(check("specials_started_by_period: a later-starting one lands in its own period",
                          started.get("Y2"), ["SpecialX"]))
    results.append(check("specials_started_by_period: a zero-hour row doesn't count as started",
                          "SpecialZero" in (started.get("Y2") or []), False))
    results.append(check("specials_started_by_period: no time log -> nothing started",
                          kd.specials_started_by_period(None, periods), {}))

    return results


# --- lead_time_coverage: measured + flagged + consulting + undated == total --------------

def test_lead_time_coverage():
    results = []

    # Set A: a bit of everything -- 5 tagged projects, 1 consulting (never charted at all),
    # 3 charted (2 clean + 1 flagged), leaving 1 "just registered, no dates yet" (undated).
    projects_a = pd.DataFrame({
        "Project tag": ["GEN_001", "GEN_002", "GEN_003", "GEN_004", "GEN_005"],
        "Project Trigger": ["First User Meeting", "First User Meeting", "Consulting",
                             "First User Meeting", "First User Meeting"],
    })
    lead_df_a = pd.DataFrame(index=range(3))  # charted = 3 (2 clean + 1 flagged)
    stats_a = {"n_internal": 0, "forgiven_days": 0, "n_flagged": 1, "n_shown": 2}
    cov_a = kd.lead_time_coverage(projects_a, lead_df_a, stats_a)
    results.append(check("lead_time_coverage A: reconciled tile counts", cov_a, {
        "total": 5, "charted": 3, "consulting": 1, "undated": 1,
        "internal": 0, "forgiven_days": 0, "flagged": 1, "measured": 2,
    }))
    results.append(check(
        "lead_time_coverage A: measured+flagged+consulting+undated == total",
        cov_a["measured"] + cov_a["flagged"] + cov_a["consulting"] + cov_a["undated"],
        cov_a["total"]))

    # Set B: the clean case -- everything charted, nothing consulting/flagged/undated.
    projects_b = pd.DataFrame({
        "Project tag": ["GEN_010", "GEN_011", "GEN_012"],
        "Project Trigger": ["First User Meeting"] * 3,
    })
    lead_df_b = pd.DataFrame(index=range(3))
    stats_b = {"n_internal": 0, "forgiven_days": 0, "n_flagged": 0, "n_shown": 3}
    cov_b = kd.lead_time_coverage(projects_b, lead_df_b, stats_b)
    results.append(check("lead_time_coverage B: reconciled tile counts", cov_b, {
        "total": 3, "charted": 3, "consulting": 0, "undated": 0,
        "internal": 0, "forgiven_days": 0, "flagged": 0, "measured": 3,
    }))
    results.append(check(
        "lead_time_coverage B: measured+flagged+consulting+undated == total",
        cov_b["measured"] + cov_b["flagged"] + cov_b["consulting"] + cov_b["undated"],
        cov_b["total"]))

    return results


# --- apply_week_edits: merging a week editor's result back into the raw frame ------------

def test_zero_hour_rows_are_not_activity():
    mondays = [pd.Timestamp("2026-01-05") + pd.Timedelta(7 * i, "D") for i in range(3)]
    df = pd.DataFrame({"Project": ["DNA_A"] * 3 + ["DNA_B"], "Hours (exact)": [2.0, 0.0, 1.0, 0.0],
                       "_week_sort": mondays + mondays[:1]})
    df["_week_end"] = df["_week_sort"] + pd.Timedelta(6, "D")
    activity = kd.project_activity(df)
    projects = pd.DataFrame({"Project tag": ["DNA_A"], "Begining": [mondays[0]]})
    flagged = kd.project_attention(projects, df[df["_week_sort"] < mondays[2]], quiet_days=14,
                                   today=pd.Timestamp("2026-01-26"))
    return [
        check("zero_hours: not an active week", activity["DNA_A"]["n_active"], 2),
        check("zero_hours: does not hide a pause", len(activity["DNA_A"]["gaps"]), 1),
        check("zero_hours: a project with nothing else has no activity", "DNA_B" in activity, False),
        check("zero_hours: does not reset 'quiet'",
              flagged[["kind", "days"]].values.tolist(), [["quiet", 15]]),
    ]


def test_apply_week_edits():
    results = []

    raw_cols = ["Weekly entry name (chart)", "Category", "Major task name (chart)",
                "Hrs", "Min", "Tool/AI name", "Special project name",
                "Notes", "Hours (exact)"]
    raw_df = pd.DataFrame({
        "Weekly entry name (chart)": ["ProjA", "ProjB", "ProjC"],
        "Category": ["Cat1", "Cat1", "Cat1"],
        "Major task name (chart)": ["TaskA", "TaskB", "TaskC"],
        "Hrs": [1, 2, 0], "Min": [0, 0, 30],
        "Tool/AI name": ["", "", ""], "Special project name": ["", "", ""],
        "Notes": ["orig A", "orig B", "orig C"],
        "Hours (exact)": [1.0, 2.0, 0.5],
    }, index=[10, 20, 30])[raw_cols]
    orig_index = [10, 20, 30]  # editor position i came from raw_df label orig_index[i]

    edited = pd.DataFrame({
        "Weekly entry name (chart)": ["ProjA", "ProjC", "ProjD", "ProjE"],
        "Category": ["Cat1", "Cat1", "Cat2", ""],
        "Major task name (chart)": ["TaskA", "TaskC", "TaskD", "TaskE"],
        "Hrs": [3, 0, 1, 0], "Min": [15, 30, 0, 0],
        "Tool/AI name": ["", "", "", ""], "Special project name": ["", "", "", ""],
        "Notes": ["orig A edited", "orig C", "new D", "new E"],
    }, index=[0, 2, 3, 4])
    # position 1 (ProjB, label 20) is missing -> deleted; positions 3/4 (>= n_orig=3) are new

    week_start = pd.Timestamp("2026-01-05")
    updated = kd.apply_week_edits(raw_df, orig_index, edited, week_start)
    # A new row got appended, and apply_week_edits concats with ignore_index=True, so the
    # whole frame's index is fresh afterwards -- look rows up by content, not by old label.
    by_name = {n: r for n, r in updated.set_index("Weekly entry name (chart)").iterrows()}

    row_a = by_name["ProjA"]
    results.append(check("apply_week_edits: edited row's hours recomputed",
                          (row_a["Hrs"], row_a["Min"], row_a["Hours (exact)"]),
                          (3, 15, 3.25)))
    results.append(check("apply_week_edits: deleted row (ProjB) is gone",
                          "ProjB" in by_name, False))

    new_row = updated[updated["Weekly entry name (chart)"] == "ProjD"]
    results.append(check("apply_week_edits: new, fully-filled row appended", len(new_row), 1))
    if len(new_row):
        row = new_row.iloc[0]
        results.append(check(
            "apply_week_edits: new row's hours/category/month filled in",
            (row["Category"], row["Hrs"], row["Min"], row["Hours (exact)"], row["Month"]),
            ("Cat2", 1, 0, 1.0, "January")))

    # ProjE has a Project but a blank Category -- every chart that colors by category
    # assumes it's never blank, so this row must be held back, not written half-filled.
    results.append(check("apply_week_edits: incomplete new row not written",
                          "ProjE" in set(updated["Weekly entry name (chart)"]), False))
    results.append(check("apply_week_edits: incomplete new row reported back",
                          list(edited.loc[kd.incomplete_new_rows(orig_index, edited),
                                          "Weekly entry name (chart)"]), ["ProjE"]))
    results.append(check("apply_week_edits: final row count (2 survivors + 1 new)",
                          len(updated), 3))

    # Entry is the file's second project column. It follows a changed project; a row whose
    # project is unchanged keeps whatever it held, mismatched or not.
    log = raw_df.assign(Entry=["ProjA", "StaleB", "StaleC"])
    grid = log.drop(columns=["Entry", "Hours (exact)"]).reset_index(drop=True)
    grid.loc[[0, 2], "Weekly entry name (chart)"] = ["ProjX", "ProjC"]
    grid.loc[1, "Notes"] = "edited"
    after = kd.apply_week_edits(log, orig_index, grid, week_start)
    results += [
        check("apply_week_edits: changed project sets Entry and the chart name",
              (after.loc[10, "Entry"], after.loc[10, "Weekly entry name (chart)"]),
              ("ProjX", "ProjX")),
        check("apply_week_edits: unchanged project leaves a mismatched Entry alone",
              list(after.loc[[20, 30], "Entry"]), ["StaleB", "StaleC"]),
        check("apply_week_edits: no Entry column is added to a log without one",
              "Entry" in kd.apply_week_edits(raw_df, orig_index, edited.loc[[0, 2]], week_start),
              False),
    ]

    return results


# --- timelog_push_preview: new / changed / same / duplicate ------------------------------

def test_accepted_push_rows():
    proposals = [{"project": name} for name in ("A", "B", "C", "D")]
    # What st.data_editor hands back after cells are cleared: an int or bool column with a
    # blanked cell comes back holding NaN, a text one holding None.
    nan = float("nan")
    edited = pd.DataFrame({
        "Send": pd.Series([True, True, nan, False], dtype=object),
        "Hrs": [nan, 2.0, 1.0, 1.0],
        "Min": [30.0, nan, 0.0, 0.0],
        "Notes": ["n", None, "", ""],
    })
    try:
        accepted = kd.accepted_push_rows(proposals, edited)
    except ValueError as exc:
        return [check(f"push_grid: a cleared Hrs/Min doesn't raise ({exc})", False, True)]
    by_project = {p["project"]: p for p in accepted}
    return [
        check("push_grid: a cleared Hrs means zero",
              (by_project["A"]["hrs"], by_project["A"]["min"]) == (0, 30), True),
        check("push_grid: a cleared Min means zero",
              (by_project["B"]["hrs"], by_project["B"]["min"]) == (2, 0), True),
        check("push_grid: a cleared or unticked Send is not written",
              sorted(by_project), ["A", "B"]),
        check("push_grid: a cleared Notes stays blank, not 'None'",
              by_project["B"]["notes"] == "", True),
    ]


def test_timelog_push_preview():
    results = []
    week_start = pd.Timestamp("2026-01-05")

    segments = pd.DataFrame([
        dict(project="ProjA", category="Cat1", major_task="Task1", tool="",
             special_project="", description="work A", hours=2.5, running=False, day=0),
        dict(project="ProjB", category="Cat1", major_task="Task2", tool="",
             special_project="", description="work B", hours=1.0, running=False, day=1),
        dict(project="ProjC", category="Cat1", major_task="Task3", tool="",
             special_project="", description="work C", hours=0.75, running=False, day=2),
        dict(project="ProjD", category="Cat1", major_task="Task4", tool="",
             special_project="", description="work D", hours=1.5, running=False, day=3),
        # Category left blank -- an entry started before it was labelled.
        dict(project="ProjE", category="", major_task="Task5", tool="",
             special_project="", description="work E", hours=1.0, running=False, day=4),
        # Still running: time that hasn't stopped yet is not time you can report.
        dict(project="ProjF", category="Cat1", major_task="Task6", tool="",
             special_project="", description="still going", hours=3.0, running=True, day=5),
    ])

    timelog_df = pd.DataFrame({
        "_week_sort": [week_start] * 4,
        "Project": ["ProjA", "ProjB", "ProjD", "ProjD"],
        "Category": ["Cat1", "Cat1", "Cat1", "Cat1"],
        "Major task name (chart)": ["Task1", "Task2", "Task4", "Task4"],
        "Tool/AI name": ["", "", "", ""],
        "Special project name": ["", "", "", ""],
        "Hours (exact)": [2.0, 1.0, 1.5, 1.5],  # ProjD logged twice -> ambiguous to update
    }, index=[0, 1, 2, 3])
    timelog_raw = pd.DataFrame({
        "Notes": ["existing note A", "note B", "dup1", "dup2"],
    }, index=[0, 1, 2, 3])

    proposals = kd.timelog_push_preview(timelog_df, timelog_raw, segments, week_start)
    by_project = {p["project"]: p for p in proposals}

    results.append(check("push_preview: more hours than logged -> changed",
                          (by_project["ProjA"]["status"], by_project["ProjA"]["current_hours"],
                           by_project["ProjA"]["hrs"], by_project["ProjA"]["min"]),
                          ("changed", 2.0, 2, 30)))
    results.append(check("push_preview: same hours, to the minute -> same",
                          by_project["ProjB"]["status"], "same"))
    results.append(check("push_preview: nothing logged yet -> new",
                          (by_project["ProjC"]["status"], by_project["ProjC"]["row_index"]),
                          ("new", None)))
    results.append(check("push_preview: two log rows for one key -> duplicate",
                          (by_project["ProjD"]["status"], by_project["ProjD"]["row_index"]),
                          ("duplicate", None)))
    results.append(check("push_preview: blank Category flagged unfiled",
                          by_project["ProjE"]["unfiled"], True))
    results.append(check("push_preview: a filled-in row is not unfiled",
                          by_project["ProjA"]["unfiled"], False))
    results.append(check("push_preview: still-running block excluded entirely",
                          "ProjF" in by_project, False))

    return results


# --- pack_lanes: side-by-side lanes for blocks overlapping within a day ------------------

def test_push_blank_cells_round_trip():
    week_start = pd.Timestamp("2026-01-05")
    base = dict(category="Cat1", tool="", special_project="", description="", running=False,
                day=0)

    def send(raw, segments):
        df = kd.load_timelog()[0]
        proposals = kd.timelog_push_preview(df, raw, segments, week_start)
        updated, n_up, n_new = kd.apply_timelog_push(raw, proposals, week_start)
        kd.save_timelog(updated)
        return proposals, n_up, n_new

    real_path = kd.TIMELOG_PATH
    with tempfile.TemporaryDirectory() as tmp:
        kd.TIMELOG_PATH = Path(tmp) / "track_time.csv"
        try:
            row = kd.new_timelog_row(week_start, project="ProjA", category="Cat1",
                                     major_task="Task1", hrs=1, mins=0, notes="")
            kd.save_timelog(pd.DataFrame([row]))

            # A blank note, sent again with more time.
            segments = pd.DataFrame([dict(base, project="ProjA", major_task="Task1", hours=2.0)])
            noted, _, _ = send(kd.load_timelog()[4], segments)
            notes_on_disk = kd.load_timelog()[4]["Notes"]

            # A blank project, sent twice.
            segments = pd.DataFrame([dict(base, project="", major_task="Task2", hours=1.0)])
            send(kd.load_timelog()[4], segments)
            again, n_up, n_new = send(kd.load_timelog()[4], segments)
            n_rows = len(kd.load_timelog()[4])
        finally:
            kd.TIMELOG_PATH = real_path

    return [
        check("push_round_trip: a blank note is offered back blank",
              noted[0]["current_notes"], ""),
        check("push_round_trip: a blank note is not written as 'nan'",
              notes_on_disk.fillna("").tolist(), [""]),
        check("push_round_trip: a blank-project row matches itself on the second send",
              (again[0]["status"], n_up, n_new), ("same", 1, 0)),
        check("push_round_trip: ...so it is not appended again", n_rows, 2),
    ]


def test_push_send_default():
    week_start = pd.Timestamp("2026-01-05")
    # Two stretches, 0h40 then 0h45: 1h25 tracked against whatever the log holds.
    base = dict(project="ProjA", category="Cat1", major_task="Task1", tool="",
                special_project="", description="", running=False, day=0)
    segments = pd.DataFrame([dict(base, hours=40 / 60), dict(base, hours=45 / 60)])

    def preview(logged, segments=segments):
        rows = [] if logged is None else [logged]
        timelog_df = pd.DataFrame({
            "_week_sort": [week_start] * len(rows), "Project": ["ProjA"] * len(rows),
            "Category": ["Cat1"] * len(rows), "Major task name (chart)": ["Task1"] * len(rows),
            "Tool/AI name": [""] * len(rows), "Special project name": [""] * len(rows),
            "Hours (exact)": rows,
        })
        timelog_raw = pd.DataFrame({"Notes": [""] * len(rows)})
        p, = kd.timelog_push_preview(timelog_df, timelog_raw, segments, week_start)
        return p["status"], p["send"]

    unfiled = segments.assign(category="")
    return [
        check("push_send: first send is ticked", preview(None), ("new", True)),
        check("push_send: log corrected down is not ticked", preview(1.0), ("changed", False)),
        check("push_send: log corrected up is not ticked", preview(3.0), ("changed", False)),
        check("push_send: with no record of a send, extra tracked time is offered unticked",
              preview(40 / 60), ("changed", False)),
        check("push_send: an agreeing row is not ticked", preview(85 / 60), ("same", False)),
        check("push_send: an unfiled new row is not ticked",
              preview(None, unfiled), ("new", False)),
    ]


def test_push_status():
    def row(status, unfiled=False, recorded=False):
        return dict(status=status, unfiled=unfiled,
                    send=not unfiled and (status == "new" or recorded))

    return [
        check("push_status: an unfiled new row is not 'to write'",
              kd.push_status([row("new", True)]), "1 needs filing"),
        check("push_status: a changed row with no send on record is not 'to write'",
              kd.push_status([row("changed")]), "1 differs from the log"),
        check("push_status: ...one with a record starts ticked, so it is",
              kd.push_status([row("changed", recorded=True)]), "1 row(s) to write"),
        check("push_status: each kind named once",
              kd.push_status([row("new"), row("new"), row("changed"), row("changed"),
                              row("changed", True), row("duplicate"), row("same")]),
              "2 row(s) to write, 2 differ from the log, 1 needs filing, "
              "1 duplicated in the log"),
        check("push_status: matching rows, unfiled or not, are up to date",
              kd.push_status([row("same"), row("same", True)]), "up to date"),
    ]


def test_push_record():
    week_start = pd.Timestamp("2026-01-05")
    key = ("ProjA", "Cat1", "Task1", "", "")

    def preview(logged, tracked, sent, task="Task1", log_task=None, category="Cat1"):
        """All times in minutes; logged None = no log row, tracked 0 = no entries."""
        rows = [] if logged is None else [logged / 60]
        n = len(rows)
        timelog_df = pd.DataFrame({
            "_week_sort": [week_start] * n, "Project": ["ProjA"] * n,
            "Category": [category] * n, "Major task name (chart)": [log_task or task] * n,
            "Tool/AI name": [""] * n, "Special project name": [""] * n,
            "Hours (exact)": rows,
        })
        timelog_raw = pd.DataFrame({"Notes": [""] * n})
        segments = pd.DataFrame(
            [dict(project="ProjA", category=category, major_task=task, tool="",
                  special_project="", description="", running=False, day=0,
                  hours=tracked / 60)] if tracked else [],
            columns=["project", "category", "major_task", "tool", "special_project",
                     "description", "running", "day", "hours"])
        return kd.timelog_push_preview(timelog_df, timelog_raw, segments, week_start,
                                       sent=sent)

    def row(*args, **kwargs):
        p, = preview(*args, **kwargs)
        return p["status"], p["hrs"] * 60 + p["min"], p["send"]

    sent = {key: (85, 85)}
    results = [
        check("push_record: log corrected to a figure later tracked -> still added",
              row(115, 115, {key: (85, 115)}), ("changed", 145, True)),
        check("push_record: ...and the same with time removed",
              row(60, 60, {key: (85, 60)}), ("changed", 35, True)),
        check("push_record: new time typed into the log by hand -> not added again",
              row(115, 115, sent), ("same", 115, False)),
        check("push_record: a record from before the log figure was kept",
              row(115, 115, {key: (85, None)}), ("same", 115, False)),
        check("push_record: corrected log, nothing new -> already matches",
              row(60, 85, sent), ("same", 60, False)),
        check("push_record: corrected log plus new time -> correction kept, ticked",
              row(60, 115, sent), ("changed", 90, True)),
        check("push_record: untouched log plus new time -> tracked total, ticked",
              row(85, 115, sent), ("changed", 115, True)),
        check("push_record: log corrected up plus new time -> added on top",
              row(180, 115, sent), ("changed", 210, True)),
        check("push_record: time removed after a send -> lowered, ticked",
              row(60, 65, sent), ("changed", 40, True)),
        check("push_record: a drop never goes below zero",
              row(10, 25, sent), ("changed", 0, True)),
        check("push_record: log equal to tracked matches, whatever was sent",
              row(60, 60, sent), ("same", 60, False)),
        check("push_record: all of a sent row's time gone -> still proposed, lowered",
              row(100, 0, sent), ("changed", 15, True)),
        check("push_record: ...but not once that is recorded", preview(15, 0, {key: (0, 15)}), []),
        check("push_record: ...nor when the log row is gone too", preview(None, 0, sent), []),
        check("push_record: a row removed from the log is not added back",
              row(None, 85, sent), ("removed", 85, False)),
        check("push_record: ...only the time tracked since is offered",
              row(None, 115, sent), ("new", 30, True)),
        check("push_record: an unfiled row is never ticked",
              row(60, 115, {("ProjA", "", "Task1", "", ""): (85, 85)}, category=""),
              ("changed", 90, False)),
        check("push_record: no record, log differs -> tracked figure, unticked",
              row(60, 115, {}), ("changed", 115, False)),
        check("push_record: no record, first send -> ticked",
              row(None, 85, {}), ("new", 85, True)),
    ]

    # A renamed major task: the record and the log row still carry the old name.
    old_name, new_name = next(iter(kd.MAJOR_TASK_RENAMES.items()))
    real_path = kd.PUSH_RECORD_PATH
    with tempfile.TemporaryDirectory() as tmp:
        kd.PUSH_RECORD_PATH = Path(tmp) / "time_log_sent.json"
        try:
            empty = kd.load_push_record(week_start)
            first, = preview(None, 85, {}, task=old_name, log_task=new_name)
            kd.save_push_record(week_start, [{**first, "major_task": old_name}])
            renamed = kd.load_push_record(week_start)
            results += [
                check("push_record: no file yet reads as nothing sent", empty, {}),
                check("push_record: a record under the old task name is found under the new",
                      row(60, 115, renamed, task=new_name), ("changed", 90, True)),
                check("push_record: ...also when the entries still carry the old name",
                      row(60, 115, renamed, task=old_name, log_task=new_name),
                      ("changed", 90, True)),
                check("push_record: another week is unaffected",
                      kd.load_push_record(week_start + pd.Timedelta(7, "D")), {}),
            ]

            # What is recorded is the tracked time, not a figure typed into the send table.
            offered = preview(None, 85, {})
            typed = pd.DataFrame([{"Send": True, "Hrs": 1, "Min": 0, "Notes": ""}])
            kd.save_push_record(week_start, kd.accepted_push_rows(offered, typed))
            results.append(check(
                "push_record: a figure typed in the send table counts as a correction",
                row(60, 85, kd.load_push_record(week_start)), ("same", 60, False)))

            # A row that agrees with the log is noted without a send; a corrected one is not.
            kd.PUSH_RECORD_PATH.unlink()
            kd.save_push_record(week_start, kd.agreeing_push_rows(preview(60, 85, {})))
            untouched = kd.PUSH_RECORD_PATH.exists()
            kd.save_push_record(week_start, kd.agreeing_push_rows(preview(85, 85, {})))
            results += [
                check("push_record: a differing row with no record is not guessed at",
                      untouched, False),
                check("push_record: an agreeing row is recorded",
                      kd.load_push_record(week_start), {key: (85, 85)}),
            ]

            # Sent, then taken out of the log: the record follows the tracked time down, so
            # time tracked later under the same tags is new.
            for label, left, later, want in (("all of it refiled", 0, 60, 60),
                                             ("part of it deleted", 60, 90, 30)):
                kd.PUSH_RECORD_PATH.unlink(missing_ok=True)
                kd.save_push_record(week_start, preview(None, 120, {}))
                before = kd.load_push_record(week_start)
                kd.save_push_record(week_start, kd.agreeing_push_rows(
                    preview(None, left, before), before))
                noted = kd.load_push_record(week_start)
                results += [
                    check(f"push_record: {label} -> the record follows", noted, {key: (left, 0)}),
                    check(f"push_record: {label}, then more tracked -> offered, ticked",
                          row(None, later, noted), ("new", want, True)),
                    check(f"push_record: {label} -> nothing left to note",
                          kd.agreeing_push_rows(preview(None, 0, {key: (0, 0)}), {key: (0, 0)}),
                          []),
                ]
            kd.PUSH_RECORD_PATH.unlink()
            kd.save_push_record(week_start, preview(None, 120, {}))
            kept = kd.load_push_record(week_start)
            results.append(check(
                "push_record: a row only taken out of the log keeps its record",
                kd.agreeing_push_rows(preview(None, 120, kept), kept), []))
            kd.PUSH_RECORD_PATH.unlink()

            # Send 2h, correct the log to 3h, then track a third hour.
            kd.save_push_record(week_start, preview(None, 120, {}))
            kd.save_push_record(week_start, kd.agreeing_push_rows(
                preview(180, 120, kd.load_push_record(week_start))))
            corrected = kd.load_push_record(week_start)
            pending = preview(180, 180, corrected)
            results += [
                check("push_record: a correction is noted before more is tracked",
                      corrected, {key: (120, 180)}),
                check("push_record: ...so the new hour is added to it",
                      row(180, 180, corrected), ("changed", 240, True)),
                check("push_record: ...and is not recorded until it is sent",
                      kd.agreeing_push_rows(pending), []),
            ]

            # An unreadable record is an error, and is never written over.
            for name, content in (
                    ("broken", '{"2026-01-05": ['), ("not an object", "[]"),
                    ("null-week", '{"2026-01-05": null}'),
                    ("odd-row", '{"2026-01-05": [{"project": "A", "tracked_min": "x"}]}')):
                kd.PUSH_RECORD_PATH.write_text(content, encoding="utf-8")
                raised = 0
                for call in (lambda: kd.load_push_record(week_start),
                             lambda: kd.save_push_record(week_start, preview(None, 85, {}))):
                    try:
                        call()
                    except OSError:
                        raised += 1
                results.append(check(
                    f"push_record: {name} file raises and is left as it was",
                    (raised, kd.PUSH_RECORD_PATH.read_text(encoding="utf-8")), (2, content)))
            kd.PUSH_RECORD_PATH.write_text("{}", encoding="utf-8-sig")
            results.append(check("push_record: a byte-order mark is tolerated",
                                 kd.load_push_record(week_start), {}))
        finally:
            kd.PUSH_RECORD_PATH = real_path

    return results


def test_unsent_weeks():
    monday = pd.Timestamp("2026-01-05")
    today = pd.Timestamp("2026-01-21 12:00")

    def entries(*stretches, project="ProjA", category="Cat1"):
        """(start, minutes) pairs; minutes None = still running."""
        starts = [pd.Timestamp(s) for s, _ in stretches]
        frame = pd.DataFrame({
            "id": [str(i) for i in range(len(stretches))], "start_dt": starts,
            "end_dt": [pd.NaT if m is None else s + pd.Timedelta(m, "min")
                       for s, (_, m) in zip(starts, stretches)],
            "project": project, "category": category, "major_task": "Task1",
            "tool": "", "special_project": "", "description": "",
            "running": [m is None for _, m in stretches]})
        for col in ("start", "end"):
            frame[col] = frame[f"{col}_dt"].map(lambda t: "" if pd.isna(t) else t.isoformat())
        return frame

    def run(logged=(), tracked=entries(("2026-01-05 09:00", 90)), sent=None, key=None):
        n = len(logged)
        timelog_df = pd.DataFrame({
            "_week_sort": [monday] * n, "Project": ["ProjA"] * n, "Category": ["Cat1"] * n,
            "Major task name (chart)": ["Task1"] * n, "Tool/AI name": [""] * n,
            "Special project name": [""] * n, "Hours (exact)": [m / 60 for m in logged]})
        timelog_raw = pd.DataFrame({"Notes": [""] * n})
        kd.PUSH_RECORD_PATH.unlink(missing_ok=True)
        if sent is not None:
            tags = dict(project="ProjA", category="Cat1", major_task="Task1", tool="",
                        special_project="")
            kd.save_push_record(monday, [{**tags, "tracked_min": sent, "hrs": 0, "min": sent,
                                          "status": "new"}])
        weeks = kd.unsent_weeks(timelog_df, timelog_raw, tracked, today)
        if key:
            return [w[key] for w in weeks]
        return [(w["week_start"], round(w["hours"] * 60), w["status"]) for w in weeks]

    real_path = kd.PUSH_RECORD_PATH
    with tempfile.TemporaryDirectory() as tmp:
        kd.PUSH_RECORD_PATH = Path(tmp) / "time_log_sent.json"
        try:
            return [
                check("unsent: a week never sent", run(), [(monday, 90, "1 row(s) to write")]),
                check("unsent: log agrees", run([90]), []),
                check("unsent: log rounded up", run([120]), []),
                check("unsent: log rounded down, no record", run([60]),
                      [(monday, 30, "1 differs from the log")]),
                check("unsent: log corrected down after a send", run([60], sent=90), []),
                check("unsent: time tracked since a send", run([60], sent=75),
                      [(monday, 15, "1 row(s) to write")]),
                check("unsent: time removed after a send", run([90], sent=120), []),
                check("unsent: row deleted from the log after a send", run(sent=90), []),
                check("unsent: unfiled time",
                      run(tracked=entries(("2026-01-05 09:00", 90), category="")),
                      [(monday, 90, "1 needs filing")]),
                check("unsent: duplicated rows that add up to enough", run([60, 30]), []),
                check("unsent: duplicated rows that fall short", run([30, 30]),
                      [(monday, 30, "1 duplicated in the log")]),
                check("unsent: rows a send would skip are counted",
                      (run([30, 30], key="duplicates"), run([60], key="duplicates")), ([1], [0])),
                check("unsent: duplicated rows lowered after a send", run([30, 30], sent=90), []),
                check("unsent: ...are short only by the time tracked since",
                      run([30, 30], sent=80), [(monday, 10, "1 duplicated in the log")]),
                check("unsent: the current week and a running timer are left out",
                      run(tracked=entries(("2026-01-19 09:00", 60), ("2026-01-12 09:00", None))),
                      []),
                check("unsent: a stretch over Sunday midnight flags both weeks",
                      [w for w, *_ in run(tracked=entries(("2026-01-04 23:00", 120)))],
                      [monday - pd.Timedelta(7, "D"), monday]),
            ]
        finally:
            kd.PUSH_RECORD_PATH = real_path


def test_pack_lanes():
    results = []
    segments = pd.DataFrame([
        # Day 0: two blocks with a gap between them -- neither ever overlaps the other.
        dict(id="n1", day=0, start_min=0, end_min=60),
        dict(id="n2", day=0, start_min=120, end_min=180),
        # Day 1: a plain double-booking -- one pair, two lanes.
        dict(id="o1", day=1, start_min=0, end_min=60),
        dict(id="o2", day=1, start_min=30, end_min=90),
        # Day 2: the chained-cluster case from pack_lanes' own docstring. A(0-2) truly ends
        # before C(5-20) starts -- they don't touch -- but A is shorter than
        # MIN_DRAWN_MINUTES (7), so its PACKING width is floored out to minute 7, past
        # C's start. B(1-6) bridges A and C, so all three land in one cluster, and A's
        # lane isn't free yet when C arrives -> a 3rd lane, not the 2 true overlap alone
        # would need.
        dict(id="c_a", day=2, start_min=0, end_min=2),
        dict(id="c_b", day=2, start_min=1, end_min=6),
        dict(id="c_c", day=2, start_min=5, end_min=20),
    ])

    packed = kd.pack_lanes(segments).set_index("id")

    results.append(check("pack_lanes: non-overlapping blocks both lane 0 / lanes 1",
                          (packed.loc["n1", "lane"], packed.loc["n1", "lanes"],
                           packed.loc["n2", "lane"], packed.loc["n2", "lanes"]),
                          (0, 1, 0, 1)))
    results.append(check("pack_lanes: overlapping pair takes lanes 0 and 1, lanes==2",
                          (packed.loc["o1", "lane"], packed.loc["o2", "lane"],
                           packed.loc["o1", "lanes"], packed.loc["o2", "lanes"]),
                          (0, 1, 2, 2)))
    results.append(check("pack_lanes: chained cluster (A-B-C) all share lanes==3",
                          (packed.loc["c_a", "lane"], packed.loc["c_b", "lane"],
                           packed.loc["c_c", "lane"],
                           packed.loc["c_a", "lanes"], packed.loc["c_b", "lanes"],
                           packed.loc["c_c", "lanes"]),
                          (0, 1, 2, 3, 3, 3)))

    return results


# --- gap_weeks: splitting a detected pause into its individual 7-day weeks ---------------

def test_default_week():
    """The week the Overview opens on, around the start of a year."""
    results = []
    log = pd.DataFrame({"Week": [], "_week_sort": pd.to_datetime([])})
    period = {"start": pd.Timestamp("2027-01-01"), "end": pd.Timestamp("2028-01-01")}
    for day, expected in (("2027-01-01", "2027-01-04"), ("2027-01-03", "2027-01-04"),
                          ("2027-01-04", "2027-01-04"), ("2027-01-13", "2027-01-11")):
        today = pd.Timestamp(day)
        weeks = kd.selectable_weeks(log, period, today)
        results.append(check(f"default_week: {day} opens on the week of {expected}",
                              kd.default_week(weeks, today), pd.Timestamp(expected)))
    past = [(pd.Timestamp("2025-03-03"), ""), (pd.Timestamp("2025-03-10"), "")]
    results.append(check("default_week: a closed year opens on its last logged week",
                          kd.default_week(past, pd.Timestamp("2027-06-01")),
                          pd.Timestamp("2025-03-10")))
    kept = [pd.Timestamp("2025-01-06"), pd.Timestamp("2027-08-02")]
    weeks = kd.selectable_weeks(log, period, pd.Timestamp("2027-02-01"), keep=kept)
    results.append(check("selectable_weeks: keeps an empty week of this period, not another's",
                          [s for s, _ in weeks if s in kept], kept[1:]))
    results.append(check("default_week: no weeks, no default",
                          kd.default_week([], pd.Timestamp("2027-06-01")), None))
    return results


def test_gap_weeks():
    results = []

    gap_1wk = {"start": pd.Timestamp("2026-01-05"), "end": pd.Timestamp("2026-01-11"),
               "weeks": 1}
    results.append(check("gap_weeks: 1-week gap is identical to the gap",
                          kd.gap_weeks(gap_1wk),
                          [{"start": pd.Timestamp("2026-01-05"),
                            "end": pd.Timestamp("2026-01-11")}]))

    gap_3wk = {"start": pd.Timestamp("2026-01-05"), "end": pd.Timestamp("2026-01-20"),
               "weeks": 3}
    results.append(check(
        "gap_weeks: 3-week gap splits in 3, last one clipped to gap end",
        kd.gap_weeks(gap_3wk),
        [{"start": pd.Timestamp("2026-01-05"), "end": pd.Timestamp("2026-01-11")},
         {"start": pd.Timestamp("2026-01-12"), "end": pd.Timestamp("2026-01-18")},
         # Uncut this would run to 2026-01-25, past the gap's actual end.
         {"start": pd.Timestamp("2026-01-19"), "end": pd.Timestamp("2026-01-20")}]))

    return results


# --- split_hm / format_hm: hours <-> the (Hrs, Min) pair the time log stores -------------

def test_split_and_format_hm():
    results = []

    # The whole reason split_hm rounds the TOTAL minutes, not Hrs and Min separately: naive
    # rounding would give (1, 60), an invalid Min value the file was never meant to hold.
    results.append(check("split_hm: 1.9999h rounds to (2, 0), never (1, 60)",
                          kd.split_hm(1.9999), (2, 0)))

    results.append(check("format_hm: 3.9166 -> '3h55min'", kd.format_hm(3.9166), "3h55min"))
    results.append(check("format_hm: 4.0 -> '4h' (no minutes shown)",
                          kd.format_hm(4.0), "4h"))
    results.append(check("format_hm: -1.1 -> '-1h06min'", kd.format_hm(-1.1), "-1h06min"))
    results.append(check("format_hm: signed=True adds '+' for a positive value",
                          kd.format_hm(2.5, signed=True), "+2h30min"))

    return results


# --- strip_lineage_relation: a "Came from" cell written while the relation was typed -----------

def test_strip_lineage_relation():
    return [
        check("strip_lineage_relation: an old relation word is dropped",
              [kd.strip_lineage_relation(t) for t in ("SP01 (output)", "SP01 (evolved)", "SP01")],
              ["SP01", "SP01", "SP01"]),
        # "templates" is part of the development's own NAME -- stripping it would break the
        # name match that resolves this token to a node.
        check("strip_lineage_relation: any other bracket stays part of the name",
              kd.strip_lineage_relation("Snippet Library (templates)"),
              "Snippet Library (templates)"),
    ]


def _write_test_gains_workbook(path, overview_rows, came_from_by_id, status_by_id=None,
                                use_pattern_by_id=None, served_list_by_id=None,
                                served_n_by_id=None, skip_reuse_ids=frozenset()):
    """A minimal gains.xlsx-shaped file: just enough columns for load_expected_gains to read
    without raising, with every value this test doesn't care about left blank.

    The by-id dicts (all optional, default blank) exist for the handful of tests that need a
    specific cell on a specific row rather than every row blank -- `status_by_id` is Overview's
    own "Status" column (e.g. a Tool/Special Project read straight off the fallback, with no
    goals_df/tools_df passed at all), `use_pattern_by_id` is Overview's "Use pattern",
    `served_list_by_id`/`served_n_by_id` are the Reuse sheet's "User projects served: list" /
    "(n)" cells. `skip_reuse_ids` drops a row from the Reuse sheet entirely for the one ID it
    names -- the "no Reuse row in the workbook at all" edge case, only reachable by
    hand-editing the real workbook, reproduced here by hand instead."""
    status_by_id = status_by_id or {}
    use_pattern_by_id = use_pattern_by_id or {}
    served_list_by_id = served_list_by_id or {}
    served_n_by_id = served_n_by_id or {}
    overview = pd.DataFrame([{
        "ID": r["ID"], "Category": "Special Project", "Goal": "", "Project": r["Project"],
        "Status": status_by_id.get(r["ID"], ""), "Output level": "", "Expected gains": "",
        "Internal users": "", "External users": "", "Facility use / collaboration": "",
        "Publication potential": "", "Market-equivalent value": "",
        "Use pattern": use_pattern_by_id.get(r["ID"], ""),
    } for r in overview_rows])
    # One real gain column (+ its "Gain types (n)" boundary marker), with at least one actual
    # "x" mark, so gain_columns/gain_summary don't end up empty -- that's not what this test is
    # about, but an empty gain_columns list trips sort_values("n_total") on a columnless
    # DataFrame downstream, and an all-blank one trips a pandas dtype quirk on an empty
    # boolean mask the same way.
    gains = pd.DataFrame([{
        "ID": r["ID"], "Project": r["Project"],
        "Faster project completion": "x" if i == 0 else "",
        "Gain types (n)": "",
    } for i, r in enumerate(overview_rows)])
    reuse = pd.DataFrame([{
        "ID": r["ID"], "Development / tool": r["Project"], "Came from (n)": "",
        "Came from: user projects": came_from_by_id.get(r["ID"], ""),
        "User projects served (n)": served_n_by_id.get(r["ID"], ""),
        "User projects served: list": served_list_by_id.get(r["ID"], ""),
    } for r in overview_rows if r["ID"] not in skip_reuse_ids])
    value = pd.DataFrame([{
        "ID": r["ID"], "Project": r["Project"], "Audience": "", "Value basis": "",
        "Unit price (€)": None, "Unit": "",
    } for r in overview_rows])
    notes = pd.DataFrame({"Note": ["placeholder"]})
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        overview.to_excel(writer, sheet_name="Overview", index=False)
        gains.to_excel(writer, sheet_name="Gains", index=False)
        reuse.to_excel(writer, sheet_name="Reuse", index=False)
        value.to_excel(writer, sheet_name="Value", index=False)
        notes.to_excel(writer, sheet_name="Notes", index=False)


# --- load_expected_gains: growing out of something never retires it, only its tag does -------
def test_load_expected_gains_only_a_tag_retires_a_parent():
    overview_rows = [
        {"ID": "SP01", "Project": "Child Dev A"},
        {"ID": "SP02", "Project": "Child Dev B"},
    ]
    came_from_by_id = {"SP01": "ghost-tool-retired", "SP02": "ghost-tool-live (evolved)"}
    tools_df = pd.DataFrame({
        "Name": ["ghost-tool-retired", "ghost-tool-live"],
        "Status": ["Deprecated", ""],
    })

    with tempfile.TemporaryDirectory() as tmp:
        gains_path = Path(tmp) / "gains_test.xlsx"
        _write_test_gains_workbook(gains_path, overview_rows, came_from_by_id)
        old_path = kd.GAINS_PATH
        kd.GAINS_PATH = gains_path
        try:
            result = kd.load_expected_gains(goals_df=None, tools_df=tools_df, project_lookup=None)
        finally:
            kd.GAINS_PATH = old_path

    return [
        check("load_expected_gains: a retired parent was replaced, a live one led to its child",
              list(result["reuse"]["came_from_relations"]),
              [{"ghost-tool-retired": "replaced"}, {"ghost-tool-live": "led to"}]),
        check("load_expected_gains: the live parent still needs its own gains row",
              result["unmatched_tools"], ["ghost-tool-live"]),
        check("load_expected_gains: ...and is not described as retired",
              "ghost-tool-live" in result["lineage_parent_status"], False),
    ]


# --- load_expected_gains: the independent Delivered flag (handed off externally) is
# independent of the retirement tag -- a lineage parent can have a child AND have been delivered
# to someone outside this workflow without either one retiring it. Also covers Special
# Projects' own Status column getting the same retirement-tag treatment as tools.xlsx's, and
# the "Evolved to other tool" tag. ----------------------------------------------------------

def test_load_expected_gains_delivered_is_independent_of_retirement():
    results = []

    overview_rows = [
        {"ID": "SP01", "Project": "Child Dev A"},   # came from an evolved + Delivered tool
        {"ID": "SP02", "Project": "Child Dev B"},   # came from a Deprecated Special Project
        {"ID": "SP03", "Project": "Child Dev C"},   # came from an explicitly Evolved-tagged tool
    ]
    came_from_by_id = {
        "SP01": "ghost-tool-evolved-delivered",
        "SP02": "ghost-sp-deprecated",
        "SP03": "ghost-tool-tagged-evolved",
    }
    tools_df = pd.DataFrame({
        "Name": ["ghost-tool-evolved-delivered", "ghost-tool-tagged-evolved"],
        "Status": ["", "Evolved to other tool"],
        "Delivered": [True, False],
        "Delivered to": ["Intake Team -- Example Contact", ""],
    })
    goals_df = pd.DataFrame({
        "Project": ["ghost-sp-deprecated"],
        "_finished": [False],
        "Status": ["Deprecated"],
        "Delivered to": [""],
    })

    with tempfile.TemporaryDirectory() as tmp:
        gains_path = Path(tmp) / "gains_test2.xlsx"
        _write_test_gains_workbook(gains_path, overview_rows, came_from_by_id)
        old_path = kd.GAINS_PATH
        kd.GAINS_PATH = gains_path
        try:
            result = kd.load_expected_gains(goals_df=goals_df, tools_df=tools_df, project_lookup=None)
        finally:
            kd.GAINS_PATH = old_path

    # Delivered never counts as a retirement reason: with no tag, only the "Delivered to" fact
    # is said, and the tool still needs a gains row.
    results.append(check(
        "load_expected_gains: a Delivered parent with no tag only says who it went to",
        result["lineage_parent_status"].get("ghost-tool-evolved-delivered"),
        "Delivered to Intake Team -- Example Contact"))
    results.append(check(
        "load_expected_gains: ...and is still missing its gains row",
        "ghost-tool-evolved-delivered" in result["unmatched_tools"], True))

    # A Special Project's own explicit Deprecated gets the same lineage_parent_status
    # treatment a Tool's always has, and the same unmatched_projects exemption.
    results.append(check(
        "load_expected_gains: explicit Deprecated Special Project gets a lineage_parent_status",
        result["lineage_parent_status"].get("ghost-sp-deprecated"),
        "Deprecated -- see the Special Projects page for why"))
    results.append(check(
        "load_expected_gains: explicit Deprecated Special Project is exempt from unmatched_projects",
        "ghost-sp-deprecated" in result["unmatched_projects"], False))

    # A tool tagged "Evolved to other tool" reads just like an explicit Deprecated -- its own
    # text, and the same unmatched_tools exemption.
    results.append(check(
        "load_expected_gains: explicit Evolved-to-other-tool tag gets its own lineage_parent_status",
        result["lineage_parent_status"].get("ghost-tool-tagged-evolved"),
        "Evolved to another tool -- see the Tools page for why"))
    results.append(check(
        "load_expected_gains: explicit Evolved-to-other-tool tag is exempt from unmatched_tools",
        "ghost-tool-tagged-evolved" in result["unmatched_tools"], False))

    # "lineage_parent_state" is what lets the lineage chart FILL an untracked node instead of
    # leaving it hollow -- only ever when the independent Delivered flag is True (a plain-enough
    # fact to trust with no reuse computation at all). A retirement tag stays hollow, same as
    # always, so it must NOT appear in this dict.
    results.append(check(
        "load_expected_gains: Delivered tool gets a lineage_parent_state of Delivered",
        result["lineage_parent_state"].get("ghost-tool-evolved-delivered"), "Delivered"))
    results.append(check(
        "load_expected_gains: Deprecated Special Project gets NO lineage_parent_state (stays hollow)",
        "ghost-sp-deprecated" in result["lineage_parent_state"], False))

    return results


# --- load_expected_gains: developments["constant_use"] reads the Reuse sheet's own flag (what
# kpi_gains_editor's "Constant use" checkbox actually writes), not the stale Overview "Use
# pattern" column nothing revisits after a development's creation. Ticking the checkbox wrote
# to Reuse, never to Overview, so reuse_coverage's "absent, constant-use" count (which used to
# read Overview) silently never moved. Three shapes, one workbook: a Reuse row that agrees with
# a blank Overview cell, a Reuse row that DISAGREES with Overview (Overview must lose), and the
# one legitimate fallback case -- no Reuse row in the workbook at all. ----------------------

def test_load_expected_gains_constant_use_reads_reuse_sheet_not_overview():
    results = []

    overview_rows = [
        {"ID": "SP01", "Project": "Checkbox Ticked"},       # Reuse says constant, Overview blank
        {"ID": "SP02", "Project": "Stale Overview Only"},    # Overview says constant, Reuse says no
        {"ID": "SP03", "Project": "No Reuse Row At All"},    # Overview says constant, no Reuse row
    ]

    with tempfile.TemporaryDirectory() as tmp:
        gains_path = Path(tmp) / "gains_test3.xlsx"
        _write_test_gains_workbook(
            gains_path, overview_rows, came_from_by_id={},
            use_pattern_by_id={"SP02": "Constant use", "SP03": "Constant use"},
            served_n_by_id={"SP01": "Constant use"},
            skip_reuse_ids={"SP03"},
        )
        old_path = kd.GAINS_PATH
        kd.GAINS_PATH = gains_path
        try:
            result = kd.load_expected_gains(goals_df=None, tools_df=None, project_lookup=None)
        finally:
            kd.GAINS_PATH = old_path

    const_by_id = dict(zip(result["developments"]["ID"], result["developments"]["constant_use"]))
    results.append(check(
        "constant_use: Reuse sheet's own flag counts even with a blank Overview cell",
        const_by_id.get("SP01"), True))
    results.append(check(
        "constant_use: a disagreeing Reuse row overrules a stale Overview 'Use pattern'",
        const_by_id.get("SP02"), False))
    results.append(check(
        "constant_use: Overview is still the fallback when there is no Reuse row at all",
        const_by_id.get("SP03"), True))

    # Current contract: reuse_coverage drops a constant-use row that lists no project
    # (SP01, SP03 are constant_use=True per const_by_id above; SP02 is constant_use=False).
    subtitle, detail = kd.reuse_coverage(result["reuse"], result["developments"])
    results.append(check(
        "reuse_coverage: constant-use developments with no listed projects (SP01, SP03) are excluded",
        "of 1 drawn" in subtitle, True))
    results.append(check(
        "reuse_coverage: no stale 'of those' constant-use footnote remains in the detail text",
        "of those" in detail, False))

    return results


def test_reuse_coverage_retired_and_constant_use():
    # A live, an evolved, a deprecated and three constant-use rows (projects listed, none,
    # and only a typed count).
    ids = ["live", "evolved", "deprecated", "const-with", "const-without", "const-typed"]
    developments = pd.DataFrame({
        "ID": ids,
        "retired": [False, True, True, False, False, False],
        "constant_use": [False, False, False, True, True, True],
    })
    reuse = pd.DataFrame({
        "ID": ids,
        "Development / tool": ids,
        "came_from_projects": [["P1"], ["P2"], ["P3"], [], [], []],
        "serves_project_ids": [[], [], [], ["P4"], [], []],
        "came_from_n": [1, 1, 1, None, None, 3],
    })
    subtitle, detail = kd.reuse_coverage(reuse, developments)
    live_subtitle, _ = kd.reuse_coverage(reuse.iloc[[0]], developments.iloc[[0]])
    return [
        check("reuse_coverage: retired rows are not counted, constant-use with projects is",
              subtitle, "2 of 3 drawn  ·  1 not listed  ·  2 retired, not counted"),
        check("reuse_coverage: retired rows are named in the detail text",
              "(evolved, deprecated)" in detail, True),
        check("reuse_coverage: nothing said about retired ones when there are none",
              "retired" in live_subtitle, False),
    ]


# --- _delivered_still_in_use: a Delivered development that's ALSO still being actively used --
# additive on top of the 3-state Delivered/In use/Potential split, never a 4th state. Same
# "pure function of plain values" shape as _decide_state above, so every branch is directly
# testable without a workbook. --------------------------------------------------------------

def test_delivered_still_in_use():
    results = []

    # Status -> Delivered, Benefits (served_ids) left empty, Constant use ticked (the FIXED
    # signal, from the fix above).
    results.append(check(
        "delivered_still_in_use: Delivered + constant_use (no served projects) -> True",
        kd._delivered_still_in_use("Delivered", served_ids=[], constant_use=True), True))

    results.append(check(
        "delivered_still_in_use: Delivered + a served project (no constant_use) -> True",
        kd._delivered_still_in_use("Delivered", served_ids=["GEN_001"], constant_use=False), True))

    results.append(check(
        "delivered_still_in_use: Delivered with neither signal -> False",
        kd._delivered_still_in_use("Delivered", served_ids=[], constant_use=False), False))

    # Not Delivered at all -- even with both "still in use" signals present, it's moot: "In
    # use"/"Potential" already say that on their own, this annotation only ever qualifies
    # Delivered.
    results.append(check(
        "delivered_still_in_use: In use, not Delivered -> False regardless of the signals",
        kd._delivered_still_in_use("In use", served_ids=["GEN_001"], constant_use=True), False))
    results.append(check(
        "delivered_still_in_use: Potential, not Delivered -> False regardless of the signals",
        kd._delivered_still_in_use("Potential", served_ids=[], constant_use=True), False))

    return results


# --- load_tools / load_goals: a genuinely all-blank Status/Delivered to/Why deprecated
# column must never come back as float64 -- Streamlit's data_editor hard-errors trying to
# edit a float64 column through a TextColumn/SelectboxColumn config, and pandas defaults an
# all-NaN column to float64 the moment nobody has set any of these on any row yet (the real
# state Special_Projects_Ratings.xlsx was in until the first project ever got one). ---------

def test_load_tools_and_goals_never_return_float64_status_columns():
    results = []
    status_cols = ("Status", "Delivered to", "Why deprecated")

    with tempfile.TemporaryDirectory() as tmp:
        tools_path = Path(tmp) / "tools_test.xlsx"
        pd.DataFrame({
            "Name": ["ToolA", "ToolB"],
            "Description": ["desc A", "desc B"],
        }).to_excel(tools_path, sheet_name="Tools", index=False)
        old_tools_path = kd.TOOLS_PATH
        kd.TOOLS_PATH = tools_path
        try:
            tools_df = kd.load_tools()
        finally:
            kd.TOOLS_PATH = old_tools_path
        for col in status_cols:
            results.append(check(
                f"load_tools: all-blank {col!r} column is never float64",
                tools_df[col].dtype == object, True))

        goals_path = Path(tmp) / "goals_test.xlsx"
        pd.DataFrame({
            "Project": ["ProjX"],
            "Goal": ["01 - Reach more research groups"],
            "Development": [1], "Impact": [1], "Maintenance": [1], "Visibility": [1],
        }).to_excel(goals_path, sheet_name="Special Projects Ratings", index=False)
        old_goals_path = kd.GOALS_PATH
        kd.GOALS_PATH = goals_path
        try:
            goals_df = kd.load_goals()
        finally:
            kd.GOALS_PATH = old_goals_path
        for col in status_cols:
            results.append(check(
                f"load_goals: all-blank {col!r} column is never float64",
                goals_df[col].dtype == object, True))

    return results


# --- load_tools: "Available internally" / "How to get it" ---------------------------------

def test_load_tools_available_internally():
    results = []
    with tempfile.TemporaryDirectory() as tmp:
        old_tools_path, kd.TOOLS_PATH = kd.TOOLS_PATH, Path(tmp) / "tools_test.xlsx"
        try:
            pd.DataFrame({"Name": ["ToolA", "ToolB"]}).to_excel(kd.TOOLS_PATH, index=False)
            df = kd.load_tools()
            results.append(check(
                "load_tools: a sheet without the availability columns defaults to not available",
                (list(df["Available internally"]), df["Available internally"].dtype == bool,
                 list(df["How to get it"]), df["How to get it"].dtype == object),
                ([False, False], True, ["", ""], True)))
            df.loc[0, "Available internally"] = True
            df.loc[0, "How to get it"] = "shared folder"
            df.loc[1, "How to get it"] = "planned: repo"
            kd.save_tools(df)
            df = kd.load_tools()
            results.append(check(
                "save_tools: availability round-trips, and the text is kept when unticked",
                (list(df["Available internally"]), list(df["How to get it"])),
                ([True, False], ["shared folder", "planned: repo"])))
            df["How to get it"] = ""
            kd.save_tools(df)
            results.append(check(
                "load_tools: an all-blank 'How to get it' column is never float64",
                kd.load_tools()["How to get it"].dtype == object, True))
        finally:
            kd.TOOLS_PATH = old_tools_path
    return results


# --- order_project_options: dropdown ordering rules --------------------------------------

def test_order_project_options():
    results = []

    options = ["P1", "P2", "P3", "P4", "P5"]
    pinned = ["P3"]
    finished = ["P2", "P3", "P5"]
    keep = ["P2"]  # simulates: this row's own current value is P2

    result = kd.order_project_options(options, pinned=pinned, finished=finished,
                                       hide_finished=True, keep=keep)
    # One call exercises all four rules at once:
    #  - P3 is pinned AND finished -> still shown, and shown first (pinning outranks hiding)
    #  - P2 is finished but in `keep` -> never dropped (it's the row's own value)
    #  - P5 is finished, not pinned, not kept -> dropped, proving "finished dropped" still
    #    holds for everything that isn't specially protected
    #  - P1/P4 are plain untouched options -> pass through in their original order
    results.append(check("order_project_options: pinned-first, finished-dropped, keep-wins",
                          result, ["P3", "P1", "P2", "P4"]))

    return results


# --- kpi_activity.away_periods: idle vs unwatched stretches ------------------------------

def _iso(dt):
    return dt.strftime("%Y-%m-%dT%H:%M:%S")


def test_away_periods():
    results = []

    # A watcher that hasn't run yet (just after a restart) must already hold its own span, or
    # the previous session's last span is stretched over the time the dashboard was shut.
    real_load = ka.load_state
    before = datetime.now() - timedelta(hours=10)
    old = {"watch": [{"from": _iso(before), "to": _iso(before + timedelta(hours=1))}],
           "idle": [], "acknowledged_until": None}
    ka.load_state = lambda: copy.deepcopy(old)
    try:
        watcher = ka.ActivityWatcher()
        periods = ka.away_periods(before, datetime.now(), state=watcher.snapshot(),
                                  min_minutes=5, watcher_started=watcher.started_at)
    finally:
        ka.load_state = real_load
    results.append(check("away_periods: the shut stretch shows before the first poll",
                         [(p["kind"], round(p["minutes"] / 60)) for p in periods],
                         [("unwatched", 9)]))

    # Case 1: an idle stretch inside a fully-watched window is reported as "idle".
    base = datetime(2026, 2, 2, 9, 0, 0)
    end = base + timedelta(hours=8)
    idle_start, idle_end = base + timedelta(hours=1), base + timedelta(hours=1, minutes=20)
    state = {"watch": [{"from": _iso(base), "to": _iso(end)}],
              "idle": [{"from": _iso(idle_start), "to": _iso(idle_end)}],
              "acknowledged_until": None}
    periods = ka.away_periods(base, end, state=state, min_minutes=5)
    results.append(check("away_periods: idle stretch inside watched window -> reported",
                          [(p["kind"], p["from"], p["to"], p["minutes"]) for p in periods],
                          [("idle", idle_start, idle_end, 20.0)]))

    # Case 2: a gap between two watch spans comes back as "unwatched" -- the laptop-was-shut
    # case, which must never be silently read as either work or plain idleness.
    base = datetime(2026, 2, 3, 9, 0, 0)
    end = base + timedelta(hours=8)
    watch = [{"from": _iso(base), "to": _iso(base + timedelta(hours=1))},
             {"from": _iso(base + timedelta(hours=3)), "to": _iso(end)}]
    state = {"watch": watch, "idle": [], "acknowledged_until": None}
    periods = ka.away_periods(base, end, state=state, min_minutes=5)
    results.append(check("away_periods: gap between watch spans -> unwatched",
                          [(p["kind"], p["from"], p["to"], p["minutes"]) for p in periods],
                          [("unwatched", base + timedelta(hours=1),
                            base + timedelta(hours=3), 120.0)]))

    # Case 3: an idle stretch that falls entirely inside an unwatched gap is "one fact, not
    # two" -- it must show up ONLY as the unwatched period, not also as a separate idle one.
    base = datetime(2026, 2, 4, 9, 0, 0)
    end = base + timedelta(hours=8)
    watch = [{"from": _iso(base), "to": _iso(base + timedelta(hours=1))},
             {"from": _iso(base + timedelta(hours=3)), "to": _iso(end)}]
    idle = [{"from": _iso(base + timedelta(hours=1, minutes=30)),
             "to": _iso(base + timedelta(hours=1, minutes=50))}]
    state = {"watch": watch, "idle": idle, "acknowledged_until": None}
    periods = ka.away_periods(base, end, state=state, min_minutes=5)
    results.append(check("away_periods: idle fully inside unwatched -> one period, not two",
                          [(p["kind"], p["from"], p["to"]) for p in periods],
                          [("unwatched", base + timedelta(hours=1), base + timedelta(hours=3))]))

    # Case 4: acknowledged_until suppresses anything before it -- an idle stretch before the
    # cutoff vanishes, one after it still shows up normally.
    base = datetime(2026, 2, 5, 9, 0, 0)
    end = base + timedelta(hours=8)
    before = (base + timedelta(minutes=30), base + timedelta(minutes=50))     # before ack
    after = (base + timedelta(hours=3), base + timedelta(hours=3, minutes=25))  # after ack
    state = {"watch": [{"from": _iso(base), "to": _iso(end)}],
              "idle": [{"from": _iso(before[0]), "to": _iso(before[1])},
                       {"from": _iso(after[0]), "to": _iso(after[1])}],
              "acknowledged_until": _iso(base + timedelta(hours=2))}
    periods = ka.away_periods(base, end, state=state, min_minutes=5)
    results.append(check("away_periods: acknowledged_until drops the earlier idle stretch",
                          [(p["kind"], p["from"], p["to"], p["minutes"]) for p in periods],
                          [("idle", after[0], after[1], 25.0)]))

    # Case 5: the dashboard process (and so the watcher) started well before a real sleep
    # gap -- the overnight case: left running, machine slept, woke up hours later. Passing
    # watcher_started must not paper over that gap; it should only cover the live tail after
    # the last recorded watch span. Regression test for a bug where it bridged the whole
    # thing back to watcher_started and the gap vanished entirely.
    base = datetime(2026, 2, 6, 9, 0, 0)
    end = base + timedelta(hours=8)
    watch = [{"from": _iso(base), "to": _iso(base + timedelta(hours=1))},
             {"from": _iso(base + timedelta(hours=3)), "to": _iso(base + timedelta(hours=3, minutes=5))}]
    state = {"watch": watch, "idle": [], "acknowledged_until": None}
    periods = ka.away_periods(base, end, state=state, min_minutes=5, watcher_started=base)
    results.append(check(
        "away_periods: watcher_started doesn't bridge a real gap since process start",
        [(p["kind"], p["from"], p["to"]) for p in periods],
        [("unwatched", base + timedelta(hours=1), base + timedelta(hours=3))]))

    return results


# --- kpi_activity.active_stretches: what's left once away time is cut out ---------------

def test_active_stretches():
    results = []

    # Cutting a stretch out of the middle leaves one stretch on either side of it.
    results.append(check("active_stretches: cut from the middle -> two stretches",
                          ka.active_stretches(0, 100, [{"from": 40, "to": 60}]),
                          [(0, 40), (60, 100)]))

    # Cutting a stretch flush against the end leaves just the one stretch before it.
    results.append(check("active_stretches: cut from the end -> one stretch",
                          ka.active_stretches(0, 100, [{"from": 80, "to": 100}]),
                          [(0, 80)]))

    # Cutting the whole window leaves nothing -- a day that was entirely away time.
    results.append(check("active_stretches: cut the whole window -> no stretches",
                          ka.active_stretches(0, 100, [{"from": 0, "to": 100}]),
                          []))

    return results


# --- kd.add_cv_skill_era: inserting/appending an era column across every row --------------

def test_add_cv_skill_era():
    results = []

    # before=None (a new, more recent era) is appended after every existing key, defaulted
    # for every row -- a skill that predates the era still gets an explicit "not used"
    # rather than silently having no value for it.
    cv = {"skill_matrix": [{"skill": "A", "Era1": "used"}, {"skill": "B", "Era1": "not used"}]}
    kd.add_cv_skill_era(cv, "Era2")
    results.append(check("add_cv_skill_era: appended era added to every row, in order",
                          [list(r.keys()) for r in cv["skill_matrix"]],
                          [["skill", "Era1", "Era2"], ["skill", "Era1", "Era2"]]))
    results.append(check("add_cv_skill_era: appended era defaults to 'not used'",
                          [r["Era2"] for r in cv["skill_matrix"]], ["not used", "not used"]))

    # before=<existing era> inserts immediately ahead of it (for an era that comes earlier
    # than what's already there), rather than at the end.
    cv2 = {"skill_matrix": [{"skill": "A", "Era1": "used", "Era2": "basic"}]}
    kd.add_cv_skill_era(cv2, "Era1.5", before="Era2")
    results.append(check("add_cv_skill_era: inserted era lands directly before the named one",
                          list(cv2["skill_matrix"][0].keys()),
                          ["skill", "Era1", "Era1.5", "Era2"]))

    # A row that never got the `before` era (an older hand-edit) has no sensible insertion
    # point, so it falls back to being appended instead of erroring or being skipped.
    cv3 = {"skill_matrix": [
        {"skill": "A", "Era1": "used", "Era2": "basic"},
        {"skill": "B", "Era1": "used"},
    ]}
    kd.add_cv_skill_era(cv3, "Era1.5", before="Era2")
    results.append(check("add_cv_skill_era: insert target absent on a row -> appended there instead",
                          list(cv3["skill_matrix"][1].keys()),
                          ["skill", "Era1", "Era1.5"]))

    # A caller-chosen default (rather than the usual "not used") is honored.
    cv4 = {"skill_matrix": [{"skill": "A", "Era1": "used"}]}
    kd.add_cv_skill_era(cv4, "Era2", default="basic")
    results.append(check("add_cv_skill_era: custom default is used instead of 'not used'",
                          cv4["skill_matrix"][0]["Era2"], "basic"))

    return results


# --- kc.fig_cv_skill_matrix: era columns are a union across every row, not just row 0 -----

def test_fig_cv_skill_matrix_eras_union():
    results = []

    # Era2 only exists on the second row -- a row-0-only reading of the columns would drop
    # it from the chart entirely instead of drawing it (blank) for Skill A too.
    skill_matrix = [
        {"skill": "Skill A", "Era1": "used"},
        {"skill": "Skill B", "Era1": "not used", "Era2": "used"},
    ]
    fig = kc.fig_cv_skill_matrix(skill_matrix)

    eras = list(fig.layout.xaxis.categoryarray)
    results.append(check("fig_cv_skill_matrix: era axis is the union of every row's eras, "
                          "first-seen order", eras, ["Era1", "Era2"]))

    traces = {t.name: t for t in fig.data}
    used_points = set(zip(traces["used"].x, traces["used"].y))
    results.append(check("fig_cv_skill_matrix: Skill A used at Era1",
                          ("Era1", "Skill A") in used_points, True))
    results.append(check("fig_cv_skill_matrix: Skill B used at Era2 (an era absent from row 0)",
                          ("Era2", "Skill B") in used_points, True))

    not_used_points = set(zip(traces["not used"].x, traces["not used"].y))
    results.append(check("fig_cv_skill_matrix: a row missing an era key defaults to 'not used' "
                          "for it rather than being left out", ("Era2", "Skill A") in not_used_points, True))

    return results


# --- kd.cv_html_to_pdf: call wiring to Playwright, mocked -- no real browser needed -------

def test_cv_html_to_pdf_wiring():
    """Launching a real headless Chromium belongs with the manual PDF check, not here -- but
    the wiring around it (what gets handed to Playwright, and that the browser is always
    closed) is plain Python and worth pinning down without paying for a browser launch."""
    results = []
    import playwright.sync_api as pw_sync_api

    class FakePage:
        def __init__(self):
            self.set_content_calls = []
            self.pdf_calls = []

        def emulate_media(self, **kwargs):
            pass

        def set_content(self, html, **kwargs):
            self.set_content_calls.append((html, kwargs))

        def pdf(self, **kwargs):
            self.pdf_calls.append(kwargs)
            return b"FAKE-PDF-BYTES"

    class FakeBrowser:
        def __init__(self, page):
            self._page = page
            self.closed = False

        def new_page(self):
            return self._page

        def close(self):
            self.closed = True

    class FakeP:
        def __init__(self, browser):
            self.chromium = type("_C", (), {"launch": staticmethod(lambda: browser)})()

    class FakeSyncPlaywrightCM:
        def __init__(self, p):
            self._p = p

        def __enter__(self):
            return self._p

        def __exit__(self, *exc_info):
            return False

    page = FakePage()
    browser = FakeBrowser(page)
    p_obj = FakeP(browser)

    original_sync_playwright = pw_sync_api.sync_playwright
    pw_sync_api.sync_playwright = lambda: FakeSyncPlaywrightCM(p_obj)
    try:
        pdf_bytes = kd.cv_html_to_pdf("<html><body>hi</body></html>")
    finally:
        pw_sync_api.sync_playwright = original_sync_playwright

    results.append(check("cv_html_to_pdf: returns page.pdf()'s bytes untouched",
                          pdf_bytes, b"FAKE-PDF-BYTES"))
    results.append(check("cv_html_to_pdf: hands the exact html straight to set_content",
                          page.set_content_calls[0][0], "<html><body>hi</body></html>"))
    results.append(check("cv_html_to_pdf: renders backgrounds (card fills/badges would be "
                          "invisible in the PDF otherwise)",
                          page.pdf_calls[0].get("print_background"), True))
    results.append(check("cv_html_to_pdf: closes the browser after rendering",
                          browser.closed, True))

    return results



# --- kpi_gains_editor: what an EVOLVED parent hands down to the child that replaced it ------
# The "Copy the parent's facts into this row" button (render_reuse_editor) is a one-off
# snapshot, so everything it decides happens in these two pure helpers -- the widgets only
# display the result. Two parent shapes matter, and the second is the common one:
#   - a parent the gains store TRACKS -> its own Reuse row supplies both project lists;
#   - a parent with no row at all (variant-highlighter-skill) -> only its live tools.xlsx /
#     ratings Delivered facts, since there is no Reuse row to read lists from.
# Delivered comes from the live table either way: it is a tools.xlsx column, never a gains
# one (see kd.TOOL_STATUS_OPTIONS).

def test_parent_carryover():
    results = []

    overview = pd.DataFrame([
        {"ID": "SP01", "Project": "Tracked Parent"},
        {"ID": "SP02", "Project": "Poor Parent"},
    ])
    reuse = pd.DataFrame([
        # A lineage parent sits in the same "Came from" cell as the project ids, exactly as
        # _save_reuse writes it -- it must NOT be carried down as a grandparent.
        {"ID": "SP01", "Came from: user projects": "GEN_001, GEN_002, ghost-grandparent",
         "User projects served: list": "GEN_003"},
        {"ID": "SP02", "Came from: user projects": "", "User projects served: list": ""},
    ])
    tools_df = pd.DataFrame({
        "Name": ["ghost-untracked-tool", "Tracked Parent"],
        "Delivered": [True, False],
        "Delivered to": ["Intake Team -- Example Contact", ""],
    })
    goals_df = pd.DataFrame({
        "Project": ["Poor Parent"], "Delivered": [False], "Delivered to": [""],
    })

    def carry(tokens):
        return kge._parent_carryover(tokens, overview, reuse, tools_df, goals_df)

    tracked = carry(["SP01"])
    results.append(check(
        "_parent_carryover: a tracked parent hands down its own user projects, both sides",
        (tracked["projects"], tracked["serves"]), (["GEN_001", "GEN_002"], ["GEN_003"])))
    results.append(check(
        "_parent_carryover: a lineage grandparent in the same cell is NOT carried down",
        "ghost-grandparent" in tracked["projects"], False))

    untracked = carry(["ghost-untracked-tool"])
    results.append(check(
        "_parent_carryover: an untracked parent still hands down its live Delivered facts",
        (untracked["delivered"], untracked["delivered_to"]),
        (True, "Intake Team -- Example Contact")))
    results.append(check(
        "_parent_carryover: an untracked parent has no Reuse row, so no lists to hand down",
        (untracked["projects"], untracked["serves"]), ([], [])))
    results.append(check(
        "_parent_carryover: an untracked parent is named by its own token",
        untracked["names"], ["ghost-untracked-tool"]))

    results.append(check(
        "_parent_carryover: a tracked parent's name comes from Overview, not the id",
        tracked["names"], ["Tracked Parent"]))

    nothing = carry(["SP02"])
    results.append(check(
        "_parent_carryover: a parent with nothing recorded hands down nothing",
        (nothing["projects"], nothing["serves"], nothing["delivered"]), ([], [], False)))
    results.append(check(
        "_parent_carryover: a token neither table knows hands down nothing either",
        carry(["ghost-nowhere"])["delivered"], False))

    both = carry(["SP01", "ghost-untracked-tool"])
    results.append(check(
        "_parent_carryover: several parents merge, and the Delivered fact comes from whichever has it",
        (both["projects"], both["delivered_to"]),
        (["GEN_001", "GEN_002"], "Intake Team -- Example Contact")))

    # A "Delivered to" with the box unticked is only a planned recipient.
    delivered_to_only = pd.DataFrame({
        "Name": ["ghost-told-not-ticked"], "Delivered": [False], "Delivered to": ["Some Group"],
    })
    results.append(check(
        "_parent_carryover: a 'Delivered to' with the box unticked hands down no delivery",
        [kge._parent_carryover(["ghost-told-not-ticked"], overview, reuse,
                                delivered_to_only, goals_df)[k]
         for k in ("delivered", "delivered_to")], [False, ""]))

    return results


# --- kpi_gains_editor._save_delivered: the Delivered half of that copy, written on save ----
# Delivered lives in tools.xlsx / Special_Projects_Ratings.xlsx, not the gains store, so this
# is the one place an editor on a card writes a LIVE tracker file. Non-destructive by design:
# Delivered is only ever set True, and the parent's "Delivered to" only fills a cell that is
# still blank -- a child handed off to someone of its own keeps its own text.

def test_save_delivered():
    results = []

    tools_df = pd.DataFrame({
        "Name": ["Child Tool", "Child With Own Owner"],
        "Delivered": [False, False],
        "Delivered to": ["", "Its Own Group"],
    })
    goals_df = pd.DataFrame({
        "Project": ["Child Project"], "Delivered": [False], "Delivered to": [""],
    })

    captured = {}
    old_save_tools, old_save_goals = kd.save_tools, kd.save_goals
    old_session_state = getattr(kge.st, "session_state", None)
    kd.save_tools = lambda df: captured.__setitem__("tools", df)
    kd.save_goals = lambda df: captured.__setitem__("goals", df)
    kge.st.session_state = {}  # no ScriptRunContext here; only the grid-key pop touches it
    try:
        written = kge._save_delivered("Child Tool", "Parent Group", tools_df, goals_df)
        tools_out = captured.get("tools")
        results.append(check("_save_delivered: a tool's row is written to tools.xlsx",
                             written, "tools.xlsx"))
        results.append(check(
            "_save_delivered: the child's Delivered box is ticked and a blank 'Delivered to' filled",
            tools_out.loc[tools_out["Name"] == "Child Tool",
                          ["Delivered", "Delivered to"]].to_dict("records"),
            [{"Delivered": True, "Delivered to": "Parent Group"}]))
        results.append(check(
            "_save_delivered: no other row is touched",
            tools_out.loc[tools_out["Name"] == "Child With Own Owner", "Delivered"].tolist(),
            [False]))

        captured.clear()
        kge._save_delivered("Child With Own Owner", "Parent Group", tools_df, goals_df)
        tools_out = captured["tools"]
        results.append(check(
            "_save_delivered: a child's OWN 'Delivered to' is never overwritten by the parent's",
            tools_out.loc[tools_out["Name"] == "Child With Own Owner",
                          ["Delivered", "Delivered to"]].to_dict("records"),
            [{"Delivered": True, "Delivered to": "Its Own Group"}]))

        captured.clear()
        written = kge._save_delivered("Child Project", "Parent Group", tools_df, goals_df)
        results.append(check(
            "_save_delivered: a Special Project's row is written to the ratings sheet instead",
            (written, "tools" in captured), ("Special_Projects_Ratings.xlsx", False)))
        goals_out = captured["goals"]
        results.append(check(
            "_save_delivered: the Special Project's own row is the one ticked",
            goals_out.loc[goals_out["Project"] == "Child Project",
                          ["Delivered", "Delivered to"]].to_dict("records"),
            [{"Delivered": True, "Delivered to": "Parent Group"}]))

        captured.clear()
        results.append(check(
            "_save_delivered: a name neither table knows writes nothing and says so",
            (kge._save_delivered("ghost-child", "Parent Group", tools_df, goals_df),
             dict(captured)), (None, {})))

        # The caller only ever passes the parent's text; a parent with no "Delivered to" at
        # all must still tick the box without writing an empty string over anything.
        captured.clear()
        kge._save_delivered("Child With Own Owner", "", tools_df, goals_df)
        tools_out = captured["tools"]
        results.append(check(
            "_save_delivered: an empty 'Delivered to' leaves the existing text alone",
            tools_out.loc[tools_out["Name"] == "Child With Own Owner",
                          ["Delivered", "Delivered to"]].to_dict("records"),
            [{"Delivered": True, "Delivered to": "Its Own Group"}]))
    finally:
        kd.save_tools, kd.save_goals = old_save_tools, old_save_goals
        if old_session_state is not None:
            kge.st.session_state = old_session_state

    return results


# --- kc._calendar_label / _truncate: what a tracked calendar block prints on its face ------

def test_calendar_label():
    results = []

    # Project-only: no description, so no second line regardless of how tall the block is.
    results.append(check(
        "_calendar_label: project alone, no description to add",
        kc._calendar_label({"project": "GEN_031", "description": ""}, 20, 60, 30),
        "GEN_031"))

    # Project + description, block drawn tall enough (drawn_minutes >= two_line_minutes):
    # project leads, description joins as a second line.
    results.append(check(
        "_calendar_label: project + description, past the two-line threshold",
        kc._calendar_label({"project": "GEN_031", "description": "metadata parser"},
                           20, 60, 30),
        "GEN_031<br>metadata parser"))

    # Same project + description, but the block is too short for a second line -- only the
    # project shows, same as the project-only case.
    results.append(check(
        "_calendar_label: project + description, below the two-line threshold -> one line",
        kc._calendar_label({"project": "GEN_031", "description": "metadata parser"},
                           20, 10, 30),
        "GEN_031"))

    # No project: falls back to the description.
    results.append(check(
        "_calendar_label: no project falls back to the description",
        kc._calendar_label({"project": "", "description": "metadata parser"}, 20, 60, 30),
        "metadata parser"))

    # No project AND no description: falls back to the major task.
    results.append(check(
        "_calendar_label: no project, no description -> major task",
        kc._calendar_label({"project": "", "description": "", "major_task": "Admin"},
                           20, 60, 30),
        "Admin"))

    # Truncation: a label past max_chars is cut with an ellipsis, one short of the cap so
    # the ellipsis itself fits inside it.
    results.append(check(
        "_truncate: text longer than max_chars is cut with a trailing ellipsis",
        kc._truncate("A Rather Long Project Name", 10), "A Rather…"))
    results.append(check(
        "_truncate: text that already fits is returned untouched",
        kc._truncate("Short", 10), "Short"))
    results.append(check(
        "_truncate: a lane too narrow even for one character returns nothing",
        kc._truncate("Anything", 2), ""))

    # calendar_label_lead_field must name the column _calendar_label ACTUALLY draws first, for
    # every shape of block. Both come from _calendar_label_fields, and these cases are what
    # keeps that true -- calendar_label_lead_field itself has no production caller any more
    # (the Planner's done-mark uses _calendar_label's own `_done` flag instead, which avoids
    # mutating a tag column at all -- mutating the lead field directly would be a different bug
    # for a project-only block, since `project` is the very column fig_week_calendar's
    # color_by="project" groups traces by), but it's kept, public and tested, for a future
    # caller that needs to know which field a face will show first.
    LEAD_SHAPES = [
        ("lead-only, special", dict(special_project="FT Motif"), "special_project"),
        ("lead-only, tool", dict(tool="Plan"), "tool"),
        ("special beats tool when both set",
         dict(special_project="FT Motif", tool="Plan"), "special_project"),
        ("project-only", dict(project="ADAorg"), "project"),
        ("description-only", dict(description="write up"), "description"),
        ("major task is the last resort", dict(major_task="QC"), "major_task"),
        ("special leads over project and description",
         dict(special_project="FT Motif", project="Special Projects",
              description="d"), "special_project"),
        ("tool leads over project when there's no special project",
         dict(tool="Plan", project="ADAorg", description="d"), "tool"),
        ("project leads over description",
         dict(project="ADAorg", description="write up"), "project"),
        ("all five set -> still the special project",
         dict(special_project="FT Motif", tool="Plan", project="ADAorg",
              description="d", major_task="QC"), "special_project"),
        ("a whitespace-only field counts as blank",
         dict(special_project="   ", project="ADAorg"), "project"),
    ]
    for name, row, want in LEAD_SHAPES:
        results.append(check(
            f"calendar_label_lead_field: {name}",
            kc.calendar_label_lead_field(row), want))
        # ...and the field it names is genuinely the one the done-mark lands on. The mark is
        # an opt-in `_done` flag on the ROW, never a mutation of the text itself -- so this
        # marks the row as done, not the field, and asserts the "✓ " shows up on the right
        # line regardless, at any height and with no room for a second line.
        marked = dict(row)
        marked["_done"] = True
        results.append(check(
            f"calendar_label_lead_field: marking the ROW done shows '✓ ' on the face -- {name}",
            kc._calendar_label(marked, 40, 10, 999).startswith("✓ "), True))
        # And the UNMARKED row (the Time Tracker's own shape -- no "_done" column at all)
        # draws no mark, proving the flag is genuinely opt-in rather than always-on.
        results.append(check(
            f"calendar_label_lead_field: no _done flag -> no mark -- {name}",
            kc._calendar_label(dict(row), 40, 10, 999).startswith("✓ "), False))
    results.append(check(
        "calendar_label_lead_field: a block with nothing to say has no lead field",
        kc.calendar_label_lead_field({"project": "", "description": "", "major_task": ""}),
        None))

    return results


# --- kc.calendar_selection: resolving a plotly click back to ("tracked", id) or None -------

def test_calendar_selection():
    results = []

    def event_with_customdata(customdata):
        return {"selection": {"points": [{"customdata": customdata}]}}

    results.append(check(
        "calendar_selection: a well-formed tracked point resolves to ('tracked', id)",
        kc.calendar_selection(event_with_customdata(["tracked", "e42"])),
        ("tracked", "e42")))

    # A lookalike "planned" tag -- the planned layer is drawn as shapes and carries no
    # customdata at all, but if anything claimed that tag anyway it must not resolve.
    results.append(check(
        "calendar_selection: a 'planned'-tagged payload resolves to no selection",
        kc.calendar_selection(event_with_customdata(["planned", "evt-1"])),
        None))

    results.append(check(
        "calendar_selection: customdata with an empty id resolves to no selection",
        kc.calendar_selection(event_with_customdata(["tracked", ""])),
        None))

    results.append(check(
        "calendar_selection: missing customdata resolves to no selection",
        kc.calendar_selection({"selection": {"points": [{}]}}),
        None))

    results.append(check(
        "calendar_selection: no points at all resolves to no selection",
        kc.calendar_selection({"selection": {"points": []}}),
        None))

    results.append(check(
        "calendar_selection: a falsy/empty event resolves to no selection",
        kc.calendar_selection(None), None))
    results.append(check(
        "calendar_selection: an empty dict resolves to no selection",
        kc.calendar_selection({}), None))

    # A "planner"-tagged point is the Planner page's own block -- it must resolve, same as
    # "tracked", now that fig_week_calendar can draw either kind.
    results.append(check(
        "calendar_selection: a well-formed planner point resolves to ('planner', id)",
        kc.calendar_selection(event_with_customdata(["planner", "pb7"])),
        ("planner", "pb7")))
    results.append(check(
        "calendar_selection: customdata with an unknown kind resolves to no selection",
        kc.calendar_selection(event_with_customdata(["bogus", "e42"])),
        None))

    return results


# --- kc.fig_week_calendar: the week/day calendar grid, over a tiny synthetic input ----------

def _tiny_segments():
    """A minimal, validly-shaped `entry_segments` output: every TIME_ENTRY_COL plus the
    day/start_min/end_min/hours/running/lane/lanes columns fig_week_calendar reads."""
    rows = [
        dict(id="e1", start="", end="", project="GEN_031", category="Analysis",
             major_task="QC", description="metadata parser",
             notes="", day=0, start_min=9 * 60, end_min=10 * 60, hours=1.0, running=False),
        dict(id="e2", start="", end="", project="ADAorg", category="Admin",
             major_task="Planning", description="",
             notes="", day=1, start_min=10 * 60, end_min=11 * 60, hours=1.0, running=False),
    ]
    return kd.pack_lanes(pd.DataFrame(rows))


def test_fig_week_calendar():
    results = []
    segments = _tiny_segments()

    fig = kc.fig_week_calendar(segments, "2026-12-07", color_by="category")
    results.append(check(
        "fig_week_calendar: one trace per distinct category group",
        len(fig.data), 2))
    non_empty_labels = [t for t in fig.data if any(str(x) for x in t.text)]
    results.append(check(
        "fig_week_calendar: every drawn block's label is non-empty for this roomy case",
        len(non_empty_labels), 2))
    results.append(check(
        "fig_week_calendar: full week x-range spans Monday..Sunday",
        list(fig.layout.xaxis.range), [-0.5, 6.5]))

    # days=[0]: a single-day view. The x-range collapses to that one column, and only that
    # day's segment is drawn.
    fig_day = kc.fig_week_calendar(segments, "2026-12-07", color_by="category", days=[0])
    results.append(check(
        "fig_week_calendar: days=[0] narrows the x-range to that single column",
        list(fig_day.layout.xaxis.range), [-0.5, 0.5]))
    results.append(check(
        "fig_week_calendar: days=[0] only draws the one group that has a day-0 block",
        len(fig_day.data), 1))

    # The empty-input case: no segments, no planned events -- still returns a figure (with
    # the "nothing tracked" placeholder) rather than raising.
    empty_fig = kc.fig_week_calendar(kd.pack_lanes(pd.DataFrame(columns=segments.columns)),
                                     "2026-12-07")
    results.append(check(
        "fig_week_calendar: an empty week still returns a figure with no traces",
        len(empty_fig.data), 0))

    # The time window: always 08:00-20:00, wider when content falls outside it. The y-axis is
    # reversed, so the range reads [bottom, top] in minutes.
    def _window(spans):
        entries = pd.DataFrame(
            [_entry_row(f"w{i}", f"2026-12-07T{a}:00", f"2026-12-07T{b}:00")
             for i, (a, b) in enumerate(spans)])
        fig_w = kc.fig_week_calendar(kd.entry_segments(entries, "2026-12-07"), "2026-12-07")
        return list(fig_w.layout.yaxis.range)

    for label, spans, want in (
            ("one mid-afternoon hour still shows 08:00-20:00",
             [("14:00", "15:00")], [1200, 480]),
            ("an 06:30 start widens the top", [("06:30", "07:00")], [1200, 330]),
            ("a 22:00 finish widens the bottom", [("21:00", "22:00")], [1350, 480]),
            ("content at both ends of the day clamps to 00:00-24:00",
             [("00:10", "00:40"), ("23:10", "23:50")], [1440, 0])):
        results.append(check(f"fig_week_calendar: {label}", _window(spans), want))

    # kind="planner": every drawn bar's own customdata is tagged "planner" instead of the
    # default "tracked", so a click on a Planner-drawn block resolves through the same
    # calendar_selection() whitelist as a Time Tracker block.
    fig_planner = kc.fig_week_calendar(segments, "2026-12-07", color_by="category",
                                       kind="planner")
    planner_tags = {cd[0] for trace in fig_planner.data for cd in trace.customdata}
    results.append(check(
        "fig_week_calendar: kind='planner' tags every bar's customdata as 'planner'",
        planner_tags, {"planner"}))

    # show_title=False: a caller drawing its own heading (the Planner's week view) suppresses
    # the in-figure title+subtitle entirely and shrinks the top margin to just what the day
    # headers need (MARGIN_TOP_NO_TITLE), instead of the title-sized MARGIN_TOP.
    fig_no_title = kc.fig_week_calendar(segments, "2026-12-07", color_by="category",
                                        show_title=False)
    results.append(check(
        "fig_week_calendar: show_title=False draws no title text",
        fig_no_title.layout.title.text, ""))
    results.append(check(
        "fig_week_calendar: show_title=False draws no subtitle either",
        fig_no_title.layout.title.subtitle.text, None))
    results.append(check(
        "fig_week_calendar: show_title=False shrinks margin.t to MARGIN_TOP_NO_TITLE",
        fig_no_title.layout.margin.t, kc.MARGIN_TOP_NO_TITLE))
    results.append(check(
        "fig_week_calendar: show_title default (True) keeps the title and MARGIN_TOP",
        (fig.layout.title.text != "", fig.layout.margin.t), (True, kc.MARGIN_TOP)))

    # The empty-week placeholder respects show_title too -- no title there either, and a
    # smaller top margin than the title-case placeholder since there are no day headers to
    # reserve room for (the axes are hidden in this branch regardless).
    empty_no_title = kc.fig_week_calendar(
        kd.pack_lanes(pd.DataFrame(columns=segments.columns)), "2026-12-07", show_title=False)
    results.append(check(
        "fig_week_calendar: the empty-week placeholder also suppresses the title when asked",
        empty_no_title.layout.title.text, ""))
    results.append(check(
        "fig_week_calendar: the empty-week placeholder's margin.t shrinks too",
        empty_no_title.layout.margin.t < empty_fig.layout.margin.t, True))

    # kind="planner": the day header counts a meeting's own hours too -- the Planner's week
    # view wants "already spoken for", not "tracked". kind="tracked" (the Time Tracker's own
    # calls, untouched) must keep ignoring them -- this is the acceptance test for that.
    meeting_only = [{"day": 2, "start_min": 9 * 60, "end_min": 10 * 60 + 30, "hours": 1.5,
                     "title": "Team sync"}]
    fig_tracked_meeting = kc.fig_week_calendar(segments, "2026-12-07", color_by="category",
                                               planned=meeting_only, kind="tracked")
    fig_planner_meeting = kc.fig_week_calendar(segments, "2026-12-07", color_by="category",
                                               planned=meeting_only, kind="planner")
    # A third header line (kind="tracked" only): the day's own planned total -- the whole
    # wash summed regardless of kind -- so a meeting-only day still shows its TRACKED line at
    # '—' (unaffected) but now also draws a dimmer third line with the meeting's own hours.
    tracked_meeting_lines = fig_tracked_meeting.layout.xaxis.ticktext[2].split("<br>")
    results.append(check(
        "fig_week_calendar: kind='tracked' leaves a meeting-only day's TRACKED line at '—'",
        tracked_meeting_lines[1].endswith(">—</span>"), True))
    results.append(check(
        "fig_week_calendar: kind='tracked' ALSO draws a third line with that day's planned "
        "hours (the meeting, even though nothing was tracked that day)",
        len(tracked_meeting_lines) == 3 and "1h30min" in tracked_meeting_lines[2], True))
    results.append(check(
        "fig_week_calendar: a day with NOTHING planned stays two lines even in a figure "
        "where another day draws a third -- the line is per-day, omitted rather than drawn "
        "as a '0h' row",
        len(fig_tracked_meeting.layout.xaxis.ticktext[0].split("<br>")), 2))
    results.append(check(
        "fig_week_calendar: kind='planner' counts a meeting's hours into a day header even "
        "with no planner block of its own that day",
        "1h30min" in fig_planner_meeting.layout.xaxis.ticktext[2], True))
    results.append(check(
        "fig_week_calendar: kind='planner' never draws the separate third line -- its header "
        "stays two lines, the combined number is the second line itself",
        len(fig_planner_meeting.layout.xaxis.ticktext[2].split("<br>")), 2))
    results.append(check(
        "fig_week_calendar: the planned line reads as secondary -- dimmer (TL_INK_MUTED) and "
        "smaller (PLANNED_HEADER_FONT_SIZE) than the tracked line's own 11px, so it is not "
        "mistaken for a second tracked total",
        (f"color:{kc.TL_INK_MUTED}" in tracked_meeting_lines[2],
         f"font-size:{kc.PLANNED_HEADER_FONT_SIZE}px" in tracked_meeting_lines[2],
         kc.PLANNED_HEADER_FONT_SIZE < 11),
        (True, True, True)))

    # A day carrying BOTH a segment and a meeting sums the two -- kind='planner' only.
    meeting_same_day = [{"day": 0, "start_min": 11 * 60, "end_min": 12 * 60 + 30, "hours": 1.5,
                         "title": "Team sync"}]
    fig_planner_both = kc.fig_week_calendar(segments, "2026-12-07", color_by="category",
                                            planned=meeting_same_day, kind="planner")
    fig_tracked_both = kc.fig_week_calendar(segments, "2026-12-07", color_by="category",
                                            planned=meeting_same_day, kind="tracked")
    results.append(check(
        "fig_week_calendar: kind='planner' sums a day's own segment and meeting hours together",
        "2h30min" in fig_planner_both.layout.xaxis.ticktext[0], True))
    results.append(check(
        "fig_week_calendar: kind='tracked' (ACCEPTANCE TEST) -- the TRACKED line itself is "
        "untouched by the wash: just its own segment hours, the meeting excluded",
        "2h30min" not in fig_tracked_both.layout.xaxis.ticktext[0]
        and "1h</span>" in fig_tracked_both.layout.xaxis.ticktext[0], True))
    results.append(check(
        "fig_week_calendar: kind='tracked' still draws its OWN third line for the same day, "
        "with the meeting's hours -- a second, separate number, never folded into the first",
        "1h30min" in fig_tracked_both.layout.xaxis.ticktext[0].split("<br>")[2], True))

    # The header's own top margin: a third line needs more room than the two-line
    # MARGIN_TOP/MARGIN_TOP_NO_TITLE pair was measured for, so the figure picks the taller
    # constant whenever ANY day draws it -- but only for kind="tracked" (the only kind that
    # ever draws a third line at all).
    results.append(check(
        "fig_week_calendar: a populated planned day under kind='tracked' grows margin.t to "
        "MARGIN_TOP_3LINE (show_title default True)",
        fig_tracked_both.layout.margin.t, kc.MARGIN_TOP_3LINE))
    results.append(check(
        "fig_week_calendar: same, with show_title=False, grows margin.t to "
        "MARGIN_TOP_NO_TITLE_3LINE instead of MARGIN_TOP_NO_TITLE",
        kc.fig_week_calendar(segments, "2026-12-07", color_by="category",
                             planned=meeting_same_day, kind="tracked", show_title=False
                             ).layout.margin.t,
        kc.MARGIN_TOP_NO_TITLE_3LINE))
    results.append(check(
        "fig_week_calendar: kind='planner' never draws a third line, so margin.t stays at the "
        "two-line MARGIN_TOP even over the same populated planned list",
        fig_planner_both.layout.margin.t, kc.MARGIN_TOP))

    # kind="planner" + show_title=True (unreachable from today's UI -- the Planner always
    # passes show_title=False -- but the populated subtitle has to be correct regardless of
    # who calls it): the subtitle must say "planned", never "tracked", and must not double-
    # count a calendar block's hours (once into the day-header total via day_totals, again
    # by summing the whole `planned` list unconditionally the way the kind="tracked" branch
    # does).
    fig_planner_titled = kc.fig_week_calendar(segments, "2026-12-07", color_by="category",
                                              planned=meeting_same_day, kind="planner",
                                              show_title=True)
    planner_subtitle = fig_planner_titled.layout.title.subtitle.text
    results.append(check(
        "fig_week_calendar: kind='planner' + show_title=True never says 'tracked'",
        "tracked" in planner_subtitle, False))
    results.append(check(
        "fig_week_calendar: kind='planner' subtitle leads with the blocks' own hours "
        "(segments), not the day-header total that already folds the meeting in",
        f"{kd.format_hm(float(segments['hours'].sum()))} planned" in planner_subtitle, True))
    results.append(check(
        "fig_week_calendar: kind='planner' subtitle names the calendar's own hours once, "
        "not added a second time on top of an already-combined total",
        planner_subtitle.count("1h30min"), 1))
    results.append(check(
        "fig_week_calendar: kind='planner' subtitle names the calendar hours as 'from your "
        "calendar', in planner vocabulary",
        "from your calendar" in planner_subtitle, True))
    # The kind="tracked" subtitle (the only path this used to run through) must be completely
    # unchanged by any of the above -- re-assert its exact pre-existing shape.
    tracked_subtitle = fig.layout.title.subtitle.text
    results.append(check(
        "fig_week_calendar: kind='tracked' (default) subtitle is untouched -- still "
        "'X tracked · N entries', no 'planned' block count language",
        ("tracked" in tracked_subtitle, "entries" in tracked_subtitle), (True, True)))

    # ACCEPTANCE TEST for the colour bug found by /code-review: a done block with a blank
    # lead field has `project` as its own face lead field -- the very column color_by="project"
    # groups traces by. Marking it done (via the page's own `_done` flag, never a tag-column
    # mutation) must not rename its colour GROUP, change its mapped hue, or spawn a stray
    # legend/trace -- only the drawn FACE TEXT should carry "✓ ".
    done_seg = segments.copy()
    done_seg["_done"] = [True, False]  # e1 (project=GEN_031) marked done, e2 untouched
    project_colors = {"GEN_031": "#1f5c99", "ADAorg": "#aa5500"}
    fig_done = kc.fig_week_calendar(done_seg, "2026-12-07", color_by="project",
                                    colors=project_colors)
    fig_plain = kc.fig_week_calendar(segments, "2026-12-07", color_by="project",
                                     colors=project_colors)
    done_trace = next(t for t in fig_done.data if any("GEN_031" in str(x) for x in t.text))
    plain_trace = next(t for t in fig_plain.data if t.name == "GEN_031")
    results.append(check(
        "fig_week_calendar: marking a block done never renames its colour GROUP",
        done_trace.name, "GEN_031"))
    results.append(check(
        "fig_week_calendar: ...nor changes its mapped hue away from colors['GEN_031']",
        done_trace.marker.color, plain_trace.marker.color))
    results.append(check(
        "fig_week_calendar: ...and that hue is the REAL mapped one, not the muted fallback "
        "a renamed group would have fallen back to",
        done_trace.marker.color, "#1f5c99"))
    results.append(check(
        "fig_week_calendar: ...nor spawns a stray extra trace (one per group, same as before)",
        len(fig_done.data), len(fig_plain.data)))
    results.append(check(
        "fig_week_calendar: the done mark still shows on the drawn FACE text itself",
        any("✓ GEN_031" in str(x) for t in fig_done.data for x in t.text), True))

    return results


# --- the planned wash, now carrying two kinds -----------------------------------------------
# The grey wash behind the tracked blocks draws the work calendar's own events AND the
# Planner's own timed blocks, from ONE list, told apart by an optional "kind" on each block.
# Three things have to hold: a block that doesn't say is still read as a calendar event (that
# is every block kpi_calendar.planned_blocks has ever produced), the two kinds are visibly
# distinct, and -- the reason they share a list at all -- they lane-pack AGAINST each other.

def _wash(day, h0, h1, title, kind=None):
    b = {"day": day, "start_min": h0 * 60, "end_min": h1 * 60,
         "hours": h1 - h0, "title": title}
    if kind is not None:
        b["kind"] = kind
    return b


def _wash_shapes(fig):
    """Only the wash's own rects -- fig_week_calendar also adds day-separator line shapes."""
    return [sh for sh in fig.layout.shapes if sh.type == "rect"]


def test_planned_wash_kinds():
    results = []

    results.append(check(
        "_planned_kind: a block with no 'kind' key reads as 'calendar'",
        kc._planned_kind(_wash(0, 9, 10, "x")), "calendar"))
    results.append(check(
        "_planned_kind: an explicit kind is read back verbatim",
        kc._planned_kind(_wash(0, 9, 10, "x", kind="planner")), "planner"))
    results.append(check(
        "_planned_kind: None is as safe as a block with no 'kind' key",
        kc._planned_kind(None), "calendar"))
    results.append(check(
        "_planned_kinds: no wash at all contributes no swatch",
        kc._planned_kinds([]), set()))
    results.append(check(
        "_planned_kinds: a block with no 'kind' reads as a calendar event",
        kc._planned_kinds([_wash(0, 9, 10, "Group meeting")]), {"calendar"}))
    results.append(check(
        "_planned_kinds: a mixed list reports both",
        kc._planned_kinds([_wash(0, 9, 10, "Group meeting"),
                           _wash(1, 9, 10, "Write-up", kind="planner")]),
        {"calendar", "planner"}))
    results.append(check(
        "_planned_kinds: an unknown kind is reported as itself, not silently folded away",
        kc._planned_kinds([_wash(0, 9, 10, "x", kind="something-else")]), {"something-else"}))

    segments = _tiny_segments()
    mixed = [_wash(0, 14, 15, "Group meeting"),
             _wash(0, 16, 17, "Write the report", kind="planner")]
    fig = kc.fig_week_calendar(segments, "2026-12-07", color_by="category", planned=mixed)
    shapes = _wash_shapes(fig)
    results.append(check(
        "wash: one shape per planned block, whatever its kind",
        len(shapes), 2))

    # ONE swatch per kind -- not one for the whole layer (which is what showlegend=(i == 0)
    # gave when the wash only ever drew calendar events, so whichever kind happened to be
    # drawn first would have named both).
    named = [(sh.name, sh.legendgroup) for sh in shapes if sh.showlegend]
    results.append(check(
        "wash: exactly one legend swatch per kind, each in its own legendgroup",
        sorted(named),
        sorted([("Planned (calendar)", "__planned_calendar__"),
                ("Planned (your plan)", "__planned_planner__")])))
    results.append(check(
        "wash: the calendar's swatch still sorts ahead of the planner's",
        [sh.legendrank for sh in shapes if sh.showlegend], [500, 501]))

    # A second block of a kind already in the legend joins silently rather than adding a
    # duplicate swatch.
    two_each = mixed + [_wash(1, 14, 15, "Another meeting"),
                        _wash(1, 16, 17, "More writing", kind="planner")]
    fig_two = kc.fig_week_calendar(segments, "2026-12-07", color_by="category",
                                   planned=two_each)
    results.append(check(
        "wash: four blocks of two kinds still draw only two swatches",
        sum(1 for sh in _wash_shapes(fig_two) if sh.showlegend), 2))

    # Told apart by FILL and EDGE, not by two low-opacity greys.
    cal_sh = next(sh for sh in shapes if sh.name == "Planned (calendar)")
    plan_sh = next(sh for sh in shapes if sh.name == "Planned (your plan)")
    results.append(check(
        "wash: the two kinds do not share a fill",
        cal_sh.fillcolor != plan_sh.fillcolor, True))
    results.append(check(
        "wash: the calendar's edge stays solid",
        cal_sh.line.dash, "solid"))
    results.append(check(
        "wash: a planner block's edge is dashed",
        plan_sh.line.dash, kc.PLANNER_EDGE_DASH))
    results.append(check(
        "wash: a planner block's label takes the accent ink, not the calendar's grey",
        (plan_sh.label.font.color, cal_sh.label.font.color),
        (kc.TL_ACCENT, kc.TL_INK_SECONDARY)))

    # A block with no "kind" at all -- every block kpi_calendar.planned_blocks produces --
    # must still be styled and named as a calendar event, and so must an unknown one.
    for label, blocks in (("no 'kind' key", [_wash(0, 14, 15, "Group meeting")]),
                          ("an unknown kind", [_wash(0, 14, 15, "?", kind="mystery")])):
        only = _wash_shapes(kc.fig_week_calendar(segments, "2026-12-07",
                                                 color_by="category", planned=blocks))[0]
        results.append(check(
            f"wash: {label} falls back to the calendar's own styling",
            (only.fillcolor, only.line.dash), (cal_sh.fillcolor, "solid")))

    # The whole reason the two kinds share ONE list rather than taking a parameter each: a
    # planner block and a meeting at the same hour have to lane-pack against each other, or
    # they paint over one another.
    clash = [_wash(2, 10, 11, "Group meeting"),
             _wash(2, 10, 11, "Write the report", kind="planner")]
    packed = kd.pack_lanes(pd.DataFrame(clash))
    results.append(check(
        "wash: a planner block and a meeting at the same hour take different lanes",
        (sorted(packed["lane"]), list(packed["lanes"])), ([0, 1], [2, 2])))
    clash_shapes = _wash_shapes(kc.fig_week_calendar(segments, "2026-12-07",
                                                    color_by="category", planned=clash))
    results.append(check(
        "wash: and so are drawn side by side, not stacked on the same x",
        clash_shapes[0].x0 != clash_shapes[1].x0, True))

    # A list mixing an unlabelled block (what kpi_calendar.planned_blocks produces) with an
    # explicitly-tagged planner one is the case that caught the nan bug: pandas fills the
    # missing "kind" with NaN, and `nan or ""` is the nan itself, so the fallback has to be
    # pd.isna rather than truthiness or those blocks group under a literal "nan".
    results.append(check(
        "wash: an unlabelled block in a MIXED list still groups as 'calendar', not 'nan'",
        sorted(sh.legendgroup for sh in shapes),
        ["__planned_calendar__", "__planned_planner__"]))
    both_spellings = [_wash(0, 14, 15, "Group meeting"),
                      _wash(1, 14, 15, "Another meeting", kind="calendar"),
                      _wash(2, 14, 15, "Write the report", kind="planner")]
    results.append(check(
        "wash: an unlabelled block and an explicit kind='calendar' one share ONE swatch",
        sorted(sh.name for sh in _wash_shapes(
            kc.fig_week_calendar(segments, "2026-12-07", color_by="category",
                                 planned=both_spellings)) if sh.showlegend),
        ["Planned (calendar)", "Planned (your plan)"]))

    # showlegend has to count SWATCHES, not "is there a wash at all". With one tracked colour
    # group this made no difference (1 + 1 and 1 + True both clear the > 1 bar, and HEAD drew
    # the legend here too) -- the case it changes is a week with NO tracked blocks at all,
    # where the wash is the only thing on screen and used to count as a single item.
    one_group = _tiny_segments().iloc[:1]
    results.append(check(
        "wash: one colour group plus a wash draws the legend, as it always has",
        kc.fig_week_calendar(one_group, "2026-12-07", color_by="category",
                             planned=[_wash(0, 14, 15, "Group meeting")]).layout.showlegend,
        True))
    empty = _tiny_segments().iloc[:0]
    results.append(check(
        "wash: nothing tracked and BOTH wash kinds on screen earns a legend",
        kc.fig_week_calendar(empty, "2026-12-07", color_by="category",
                             planned=mixed).layout.showlegend, True))
    results.append(check(
        "wash: nothing tracked and only one wash kind does not",
        kc.fig_week_calendar(empty, "2026-12-07", color_by="category",
                             planned=[_wash(0, 14, 15, "Group meeting")]).layout.showlegend,
        False))

    # kind="planner" day-total: a MIXED planned list (both kinds, per fig_week_calendar's own
    # contract) must count a "calendar"-kind block's hours into the day header, but SKIP a
    # "planner"-kind one -- that one is already in `segments`, so adding it again here would
    # double it. Day 0 already carries 1h of segment (_tiny_segments' e1); a 1h calendar event
    # plus a 1h planner-kind block on the same day must total 2h, never 3h.
    mixed_day0 = [_wash(0, 11, 12, "Group meeting"),
                 _wash(0, 14, 15, "Planner block", kind="planner")]
    fig_mixed_planner = kc.fig_week_calendar(segments, "2026-12-07", color_by="category",
                                             planned=mixed_day0, kind="planner")
    results.append(check(
        "fig_week_calendar: kind='planner' day header counts a calendar-kind block once and "
        "skips a planner-kind one entirely (already counted via segments)",
        fig_mixed_planner.layout.xaxis.ticktext[0].endswith("2h</span>"), True))
    results.append(check(
        "fig_week_calendar: kind='planner' day header does NOT double it to 3h",
        "3h" in fig_mixed_planner.layout.xaxis.ticktext[0], False))
    results.append(check(
        "fig_week_calendar: kind='planner' still draws only two header lines -- its own "
        "combined number IS the second line, there is no separate third one",
        len(fig_mixed_planner.layout.xaxis.ticktext[0].split("<br>")), 2))
    # kind="tracked" over the SAME mixed list -- its TRACKED line must stay completely
    # unaffected: day_totals never adds any planned hours into it regardless of kind (the
    # whole day_totals block above is gated on kind == "planner"). It DOES now draw its OWN
    # third line with the day's full planned total (planned_day_hours), summed regardless of
    # kind -- unlike day_totals' kind="planner" branch, which deliberately skips a
    # planner-kind block to avoid double-counting it against `segments`, the third line has
    # no such double-count risk (it never reads `segments` at all), so it reads 2h (the
    # calendar block's 1h plus the planner-kind block's 1h), not a kind-filtered 1h.
    fig_mixed_tracked = kc.fig_week_calendar(segments, "2026-12-07", color_by="category",
                                             planned=mixed_day0, kind="tracked")
    tracked_mixed_lines = fig_mixed_tracked.layout.xaxis.ticktext[0].split("<br>")
    results.append(check(
        "fig_week_calendar: kind='tracked' (ACCEPTANCE TEST) -- the TRACKED line itself "
        "stays just the day's own segment hours, the mixed planned list excluded",
        tracked_mixed_lines[1].endswith("1h</span>"), True))
    results.append(check(
        "fig_week_calendar: kind='tracked' draws a third line summing the WHOLE mixed list "
        "(calendar AND planner-kind together, unfiltered) -- 2h, not the 1h a kind-filtered "
        "sum (day_totals' own rule) would give",
        len(tracked_mixed_lines) == 3 and tracked_mixed_lines[2].endswith("2h</span>"), True))

    return results


# --- kc.fig_planner_month: the Planner's month grid ----------------------------------------
# Three things decide what a month cell shows, and all three are pure: how the 6x7 grid is
# padded out around a month that does not start on a Monday, how a day's five kinds of content
# (her own TIMED blocks, her UNTIMED ones, task dates, a predicted end, calendar events) are
# ordered into chips, and where the per-cell cap cuts that list. Each is tested on its own
# here; the rendering itself (does a chip overflow its box, is the predicted mark telling apart
# from a due mark) is a looking-at-pixels question and was checked by rendering.

def test_month_grid_days():
    results = []

    # December 2026 starts on a TUESDAY -- one leading blank, 31 days, 5 rows.
    dec = kc.month_grid_days("2026-12-01")
    results.append(check("month_grid_days: Dec 2026 is 5 rows", len(dec), 5))
    results.append(check("month_grid_days: Dec 2026 has 1 leading blank",
                         dec[0].index(date(2026, 12, 1)), 1))
    results.append(check("month_grid_days: Dec 2026's last row trails 3 blanks",
                         dec[-1].count(None), 3))

    # January 2027 starts on a FRIDAY -- four leading blanks, still 5 rows.
    jan = kc.month_grid_days("2027-01-01")
    results.append(check("month_grid_days: Jan 2027 is 5 rows", len(jan), 5))
    results.append(check("month_grid_days: Jan 2027 has 4 leading blanks",
                         jan[0][:4], [None] * 4))

    # August 2027 starts on a SUNDAY -- the worst case: six leading blanks push a 31-day month
    # into a SIXTH row, which is what the chart's own height has to be computed from.
    aug = kc.month_grid_days("2027-08-01")
    results.append(check("month_grid_days: a Sunday-start month needs 6 rows", len(aug), 6))
    results.append(check("month_grid_days: a Sunday-start month has 6 leading blanks",
                         aug[0][:6], [None] * 6))
    results.append(check("month_grid_days: the 1st lands in the last column",
                         aug[0][6], date(2027, 8, 1)))

    # Every row is exactly seven slots, every real day appears exactly once and in order, and
    # nothing from a neighbouring month leaks in.
    flat = [d for row in aug for d in row]
    real = [d for d in flat if d is not None]
    results.append(check("month_grid_days: every row is 7 slots",
                         {len(row) for row in aug}, {7}))
    results.append(check("month_grid_days: holds the month's days once each, in order",
                         real, [date(2027, 8, i) for i in range(1, 32)]))

    # Any date INSIDE the month gives the same grid as the 1st -- planner_month_cells takes
    # "any date inside that month" the same way, and the two must not disagree.
    results.append(check("month_grid_days: a mid-month date gives the same grid",
                         kc.month_grid_days("2027-01-19"), jan))

    # A February with no padding at all on the left (2027-02-01 is a Monday).
    feb = kc.month_grid_days(date(2027, 2, 1))
    results.append(check("month_grid_days: a Monday-start month has no leading blank",
                         feb[0][0], date(2027, 2, 1)))

    return results


def _cell(**kw):
    base = {"date": date(2027, 1, 7), "timed_hours": 0.0, "block_count": 0, "untimed": []}
    base.update(kw)
    return base


def _untimed(text, project="", special_project="", category="", done=False):
    return {"id": "pb" + text[:2], "text": text, "project": project, "category": category,
            "major_task": "", "tool": "", "special_project": special_project,
            "sp_task_id": "", "done_entry_id": "", "done": done}


def _timed_item(text, time, project="", special_project="", category="", done=False):
    return {"id": "pb" + text[:2], "text": text, "time": time, "project": project,
            "category": category, "major_task": "", "tool": "", "special_project": special_project,
            "sp_task_id": "", "done_entry_id": "", "done": done}


def _marker(kind, text, project="FT Motif Search"):
    return {"date": date(2027, 1, 7), "kind": kind, "project": project,
            "task_id": "" if kind == "predicted" else "t1", "text": text}


def test_month_cell_chips():
    results = []

    # The order IS the drop priority: her own blocks -- TIMED and UNTIMED, neither outranking
    # the other -- come first, then her task dates, then a project's predicted end, then other
    # people's calendar events last. Fed in deliberately scrambled relative to that.
    cell = _cell(untimed=[_untimed("draft the deck", special_project="FT Motif Search")],
                timed=[_timed_item("read thesis", "10:00", special_project="FT Motif Search")])
    markers = [_marker("due", "finish the draft"), _marker("predicted", "FT Motif Search"),
               _marker("start", "begin the draft")]
    chips = kc._month_cell_chips(cell, markers, ["Group meeting"])
    results.append(check(
        "_month_cell_chips: her timed block first, then untimed, then task dates, then "
        "predicted end, then events",
        [c["kind"] for c in chips],
        ["timed", "untimed", "due", "start", "predicted", "event"]))
    results.append(check(
        "_month_cell_chips: a timed chip's own text carries its clock time",
        chips[0]["text"], "10:00 read thesis"))
    results.append(check(
        "_month_cell_chips: a predicted chip is labelled with the PROJECT, not a task",
        chips[4]["text"], "FT Motif Search"))
    # Dues ahead of starts, in task_markers' own incoming order -- when the cap bites it is the
    # kick-off that gets deferred, not the deadline.
    results.append(check(
        "_month_cell_chips: each task-date chip carries its own glyph",
        [c["glyph"] for c in chips[2:4]],
        [kc.MONTH_GLYPH_DUE, kc.MONTH_GLYPH_START]))
    results.append(check(
        "_month_cell_chips: neither a timed nor an untimed block carries a glyph (their own "
        "fill is the mark)",
        [chips[0]["glyph"], chips[1]["glyph"]], ["", ""]))
    results.append(check(
        "_month_cell_chips: a calendar event has no project, so it gets no project hue",
        chips[5]["project"], ""))

    # Hue follows the RAW tag named by `field` ("project" by default) -- NO "special project
    # leads" fallback -- matching fig_week_calendar's own color_by grouping exactly
    # (segments[color_by], read directly, with no special_project substitution at all). That
    # fallback is a different function's job (_calendar_label_fields, deciding a block's FACE
    # text); the two used to share one function here (_month_project_of, since replaced by
    # _month_item_field) which is why the month grid could colour the very same block
    # differently from the week grid. Holds for a TIMED item exactly the same as an untimed one.
    both = kc._month_cell_chips(
        _cell(untimed=[_untimed("a", project="ADAorg", special_project="FT Motif Search"),
                       _untimed("b", project="ADAorg")],
             timed=[_timed_item("c", "09:00", project="ADAorg", special_project="FT Motif Search")]),
        [], [])
    results.append(check(
        "_month_cell_chips: the raw project tag is the hue key by default, not the special "
        "project, even when both are set",
        [c["project"] for c in both], ["ADAorg", "ADAorg", "ADAorg"]))

    # field="category": the same block tier keys off `category` instead -- a block with no
    # category set comes back untagged (""), which is what makes it fall back to the neutral
    # colour on screen, while one WITH a category keys off that instead of its project.
    by_category = kc._month_cell_chips(
        _cell(untimed=[_untimed("a", project="ADAorg", category="Development"),
                       _untimed("b", project="ADAorg")],
             timed=[_timed_item("c", "09:00", project="ADAorg", category="Development")]),
        [_marker("due", "finish")], [], field="category")
    results.append(check(
        "_month_cell_chips: field='category' keys a block's chip off its category instead, "
        "an unset one coming back untagged",
        [c["project"] for c in by_category if c["kind"] in ("timed", "untimed")],
        ["Development", "Development", ""]))
    # A task-date marker is UNAFFECTED by `field` either way -- it always carries its own
    # Special Project name (the only project-like thing it has; it has no category at all),
    # so under field="category" it still shows that name here, even though a category-keyed
    # colour map will never have an entry for it (which is what makes it read as untagged on
    # screen -- see fig_planner_month's own per-chip hue lookup).
    results.append(check(
        "_month_cell_chips: a task-date chip's own colour key is untouched by field=",
        next(c["project"] for c in by_category if c["kind"] == "due"), "FT Motif Search"))

    # A day with only timed blocks (no untimed) still draws them, in the order they were given
    # -- planner_month_cells itself is what sorts them chronologically before they get here.
    timed_only = kc._month_cell_chips(
        _cell(timed=[_timed_item("standup", "09:00"), _timed_item("retro", "16:00")]), [], [])
    results.append(check(
        "_month_cell_chips: a day with only timed blocks draws them, in the order given",
        [c["text"] for c in timed_only], ["09:00 standup", "16:00 retro"]))

    results.append(check("_month_cell_chips: a day with nothing on it has no chips",
                         kc._month_cell_chips(_cell(), [], []), []))

    # A day whose only content is the AGGREGATE timed total has no chips either -- the day's
    # total timed load is drawn as a number, never as a chip, so it must not consume a chip row
    # on its own; only an actual item in cell["timed"] does that (see the case just above).
    results.append(check(
        "_month_cell_chips: timed_hours/block_count alone (no timed items) produce no chip",
        kc._month_cell_chips(_cell(timed_hours=2.5, block_count=1), [], []), []))

    # A 'done' marker sits in the SAME tier as start/due (after untimed, before events) and
    # carries its own glyph -- a done task reads as completed, not as a still-live due date.
    done_chips = kc._month_cell_chips(_cell(), [_marker("due", "finish"), _marker("done", "wrap up")],
                                      ["Group meeting"])
    results.append(check(
        "_month_cell_chips: a 'done' marker sits alongside start/due, ahead of events",
        [c["kind"] for c in done_chips], ["due", "done", "event"]))
    results.append(check(
        "_month_cell_chips: a 'done' chip carries its own check-mark glyph",
        done_chips[1]["glyph"], kc.MONTH_GLYPH_DONE))

    # A DONE BLOCK (her own, already logged as tracked time) reads "✓ " onto its own chip text
    # -- the month view's own version of the week view's done mark. This is a DIFFERENT "✓"
    # from the 'done' MARKER kind above: a done block stays a timed/untimed chip at full
    # project hue (not the muted 'done' tier), told apart by fill and by carrying no glyph of
    # its own.
    done_block_chips = kc._month_cell_chips(
        _cell(untimed=[_untimed("draft the deck", done=True), _untimed("plain one")],
             timed=[_timed_item("read thesis", "10:00", done=True),
                    _timed_item("standup", "09:00")]),
        [], [])
    results.append(check(
        "_month_cell_chips: a done TIMED block's chip text is prefixed with a check mark",
        done_block_chips[0]["text"], "✓ 10:00 read thesis"))
    results.append(check(
        "_month_cell_chips: a not-done timed block's chip text carries no check mark",
        done_block_chips[1]["text"], "09:00 standup"))
    results.append(check(
        "_month_cell_chips: a done UNTIMED block's chip text is prefixed with a check mark",
        done_block_chips[2]["text"], "✓ draft the deck"))
    results.append(check(
        "_month_cell_chips: a not-done untimed block's chip text carries no check mark",
        done_block_chips[3]["text"], "plain one"))
    results.append(check(
        "_month_cell_chips: a done block's chip KIND/glyph are unaffected -- still a plain "
        "timed/untimed chip, not the muted 'done' task-date kind",
        [(c["kind"], c["glyph"]) for c in done_block_chips],
        [("timed", ""), ("timed", ""), ("untimed", ""), ("untimed", "")]))

    # A block whose done_entry_id used to point at an entry that no longer exists is NOT
    # done -- kd.load_planner_blocks' own derivation (done_entry_id non-blank AND still a real
    # row in time_entries.csv) is what decides this, upstream of this function; a plain dict
    # with no "done" key at all (the field simply missing, as a hand-built row might be) must
    # also read as not-done rather than erroring.
    stale_chips = kc._month_cell_chips(
        _cell(untimed=[{"id": "pbx", "text": "stale", "project": "", "category": "",
                       "major_task": "", "tool": "", "special_project": "",
                       "sp_task_id": "", "done_entry_id": "te_deleted"}]),
        [], [])
    results.append(check(
        "_month_cell_chips: a block with no 'done' key at all (e.g. a stale done_entry_id "
        "already resolved to not-done upstream) carries no check mark",
        stale_chips[0]["text"], "stale"))

    return results


def test_month_chip_cap():
    results = []

    chips = [{"kind": "untimed", "text": str(i), "glyph": "", "project": ""} for i in range(8)]

    shown, dropped = kc._month_chip_cap(chips[:3], cap=4)
    results.append(check("_month_chip_cap: under the cap, everything is shown",
                         (len(shown), dropped), (3, 0)))

    shown, dropped = kc._month_chip_cap(chips[:4], cap=4)
    results.append(check("_month_chip_cap: exactly at the cap, nothing is deferred",
                         (len(shown), dropped), (4, 0)))

    # Over the cap, the last chip ROW is given up to the "+k more" line itself -- so 5 chips
    # at a cap of 4 draws 3 and defers 2, not 4 and 1.
    shown, dropped = kc._month_chip_cap(chips[:5], cap=4)
    results.append(check("_month_chip_cap: over the cap, a row is given up to the '+k more'",
                         (len(shown), dropped), (3, 2)))
    shown, dropped = kc._month_chip_cap(chips, cap=4)
    results.append(check("_month_chip_cap: shown + deferred always accounts for every chip",
                         len(shown) + dropped, len(chips)))
    results.append(check("_month_chip_cap: what is shown is the FRONT of the list",
                         [c["text"] for c in shown], ["0", "1", "2"]))

    # The two together are what makes the drop order real: a crowded day keeps her own untimed
    # blocks and defers other people's calendar events, never the other way round.
    crowded = kc._month_cell_chips(
        _cell(untimed=[_untimed("mine 1"), _untimed("mine 2"), _untimed("mine 3")]),
        [_marker("due", "a deadline")],
        ["Group meeting", "Seminar"])
    shown, dropped = kc._month_chip_cap(crowded)
    results.append(check(
        "chip cap: a crowded day keeps her own blocks and defers the calendar events",
        ([c["kind"] for c in shown], dropped), (["untimed"] * 3, 3)))

    # Same drop order holds when the three surviving blocks are a MIX of timed and untimed, not
    # only untimed -- her timed blocks are no less "hers" than her untimed ones and must survive
    # the cap the same way, ahead of her own task date and both calendar events.
    mixed_crowded = kc._month_cell_chips(
        _cell(untimed=[_untimed("mine 1"), _untimed("mine 2")],
             timed=[_timed_item("standup", "09:00")]),
        [_marker("due", "a deadline")],
        ["Group meeting", "Seminar"])
    shown, dropped = kc._month_chip_cap(mixed_crowded)
    results.append(check(
        "chip cap: a crowded day keeps a MIX of her timed and untimed blocks over the rest",
        ([c["kind"] for c in shown], dropped), (["timed", "untimed", "untimed"], 3)))

    return results


def test_month_selection():
    results = []

    def event_with_customdata(customdata):
        return {"selection": {"points": [{"customdata": customdata}]}}

    results.append(check(
        "month_selection: a well-formed month_day point resolves to that date",
        kc.month_selection(event_with_customdata(["month_day", "2027-01-15"])),
        date(2027, 1, 15)))

    # The week calendar's own kinds must NOT resolve here -- month_selection is a sibling of
    # calendar_selection, not a widening of it.
    results.append(check(
        "month_selection: a 'tracked' payload resolves to no selection",
        kc.month_selection(event_with_customdata(["tracked", "e42"])), None))
    results.append(check(
        "month_selection: a 'planner' payload resolves to no selection",
        kc.month_selection(event_with_customdata(["planner", "pb7"])), None))

    # Strict ISO only: pandas would read a bare "2027" as 1 January, which is a guess, and a
    # guess here opens the wrong day and whatever is planned lands on it.
    results.append(check(
        "month_selection: a bare year is not guessed at as 1 January",
        kc.month_selection(event_with_customdata(["month_day", "2027"])), None))
    results.append(check(
        "month_selection: an unparseable date resolves to no selection",
        kc.month_selection(event_with_customdata(["month_day", "not-a-date"])), None))
    results.append(check(
        "month_selection: an empty date resolves to no selection",
        kc.month_selection(event_with_customdata(["month_day", ""])), None))
    results.append(check(
        "month_selection: missing customdata resolves to no selection",
        kc.month_selection({"selection": {"points": [{}]}}), None))
    results.append(check(
        "month_selection: no points at all resolves to no selection",
        kc.month_selection({"selection": {"points": []}}), None))
    results.append(check(
        "month_selection: a falsy event resolves to no selection", kc.month_selection(None), None))

    return results


def test_fig_planner_month():
    results = []

    # No planner blocks at all -- which is also the live state of the store today, so this is
    # the shape the chart is first seen in rather than a contrived one.
    cells = kd.planner_month_cells(None, "2027-01-01")
    results.append(check("fig_planner_month: the fixture month has 31 day cells",
                         len(cells), 31))

    markers = [_marker("due", "finish the draft"), _marker("predicted", "FT Motif Search")]

    # The empty case first, because it is the one anyone sees on day one: planner_blocks.csv
    # starts out with no rows at all, and the grid still has to draw.
    blank = kc.fig_planner_month(cells, [], "2027-01-01")
    day_points = [t for t in blank.data if t.customdata is not None]
    results.append(check("fig_planner_month: an empty month still draws one point per day",
                         len(day_points[0].x), 31))
    results.append(check("fig_planner_month: an empty month draws no legend swatches",
                         blank.layout.showlegend, False))
    results.append(check("fig_planner_month: the title names the month",
                         blank.layout.title.text, "January 2027"))

    fig = kc.fig_planner_month(cells, markers, "2027-01-01",
                               events={"2027-01-07": ["Group meeting"]})
    bar = [t for t in fig.data if t.customdata is not None][0]

    # Every clickable point is a REAL day of the month, tagged for month_selection, and the
    # padding cells contribute none of them.
    kinds = {cd[0] for cd in bar.customdata}
    results.append(check("fig_planner_month: every clickable point is tagged 'month_day'",
                         kinds, {"month_day"}))
    results.append(check("fig_planner_month: the clickable points are the month's own days",
                         [cd[1] for cd in bar.customdata],
                         [date(2027, 1, i).isoformat() for i in range(1, 32)]))

    # A click on one of those points resolves back to the day it was drawn for -- the two
    # halves of the contract, checked against each other rather than separately.
    results.append(check(
        "fig_planner_month: a point's own customdata round-trips through month_selection",
        kc.month_selection({"selection": {"points": [{"customdata": list(bar.customdata[6])}]}}),
        date(2027, 1, 7)))

    # x spans Monday..Sunday and y spans exactly the rows the padding calculation asked for.
    results.append(check("fig_planner_month: the x-range spans Monday..Sunday",
                         list(fig.layout.xaxis.range), [-0.5, 6.5]))
    results.append(check("fig_planner_month: the y-range is the row count, top-down",
                         list(fig.layout.yaxis.range), [5, 0]))

    # --- subtitle: split by MARKER KIND, not one combined "task date" count --------------------
    # A predicted end is a DERIVED project date, not a task date -- a single combined count
    # silently folded it in, overcounting by exactly however many predicted-end markers were in
    # the month. A fixture carrying all four kinds at once (plus a timed block, an untimed one,
    # and two calendar events) exercises every part of the subtitle together, the shape a dense
    # real month actually produces.
    all_kinds = [_marker("start", "begin the draft"), _marker("start", "begin another"),
                 _marker("due", "finish the draft"), _marker("due", "finish another"),
                 _marker("due", "finish a third"), _marker("done", "wrapped up"),
                 _marker("predicted", "FT Motif Search")]
    rich_cells = [dict(c) for c in cells]
    for cell in rich_cells:
        if cell["date"] == date(2027, 1, 7):
            cell["timed"] = [_timed_item("read thesis", "10:00")]
            cell["block_count"] = 1
            cell["untimed"] = [_untimed("draft the deck")]
    rich = kc.fig_planner_month(rich_cells, all_kinds, "2027-01-01",
                                events={"2027-01-07": ["Group meeting", "Another meeting"]})
    rich_subtitle = rich.layout.title.subtitle.text
    results.append(check(
        "fig_planner_month subtitle: a timed block is its own counted part",
        "1 timed planned block" in rich_subtitle, True))
    results.append(check(
        "fig_planner_month subtitle: an untimed block is its own counted part",
        "1 untimed planned block" in rich_subtitle, True))
    results.append(check(
        "fig_planner_month subtitle: task starts are counted and worded as asked "
        "(2 Special Project task starts)",
        "2 Special Project task starts" in rich_subtitle, True))
    results.append(check(
        "fig_planner_month subtitle: task dues are counted and worded as asked "
        "(3 Special Project task dues, not 'task due's')",
        "3 Special Project task dues" in rich_subtitle, True))
    results.append(check(
        "fig_planner_month subtitle: a DONE marker gets its own part too -- a month whose ONLY "
        "markers are done ones would otherwise have nothing tallied at all, reading 'Nothing "
        "planned this month yet' even though the grid draws a real ✓ chip",
        "1 Special Project task completed" in rich_subtitle, True))
    results.append(check(
        "fig_planner_month subtitle: a predicted end is its own part, with NO 'Special "
        "Project' prefix (a project-level fact, not a per-task one)",
        "1 predicted end" in rich_subtitle, True))
    results.append(check(
        "fig_planner_month subtitle: the old combined wording is gone entirely",
        "task date" in rich_subtitle, False))
    results.append(check(
        "fig_planner_month subtitle: calendar events still counted, unaffected by the split",
        "2 calendar events" in rich_subtitle, True))
    # Singular wording, each kind on its own (one of each, no predicted this time so the
    # "no Special Project prefix" rule for predicted doesn't accidentally mask a plural bug
    # on the other two). A 'done' marker is in the mix too, to confirm it stays silent even
    # when it is the ONLY other kind present alongside start/due.
    singular = kc.fig_planner_month(
        cells, [_marker("start", "a"), _marker("due", "b"), _marker("done", "c")],
        "2027-01-01")
    singular_subtitle = singular.layout.title.subtitle.text
    results.append(check(
        "fig_planner_month subtitle: singular wording for one of each task-level kind",
        ("1 Special Project task start" in singular_subtitle,
         "1 Special Project task due" in singular_subtitle),
        (True, True)))
    results.append(check(
        "fig_planner_month subtitle: singular due does not read 'task dues' for exactly one",
        "1 Special Project task dues" in singular_subtitle, False))
    results.append(check(
        "fig_planner_month subtitle: a done marker alongside start/due reads singular too "
        "('1 Special Project task completed', not 'tasks')",
        "1 Special Project task completed" in singular_subtitle, True))

    # The actual bug this restores: a month whose markers are ONLY done ones -- every other
    # count (start/due/predicted) at zero, no blocks, no events -- used to fall through every
    # `if` with nothing appended, leaving the subtitle "Nothing planned this month yet" even
    # though the grid draws a real ✓ chip for it.
    only_done = kc.fig_planner_month([], [_marker("done", "wrapped up")], "2027-01-01")
    only_done_subtitle = only_done.layout.title.subtitle.text
    results.append(check(
        "fig_planner_month subtitle: a month with ONLY a done marker does not fall back to "
        "'Nothing planned this month yet'",
        "Nothing planned" in only_done_subtitle, False))
    results.append(check(
        "fig_planner_month subtitle: that same month reads its done count",
        only_done_subtitle, "1 Special Project task completed"))
    # A genuinely empty month (no markers, no cells, no events at all) is unaffected --
    # confirms the fallback itself still exists for the case it's actually for.
    truly_empty = kc.fig_planner_month([], [], "2027-01-01")
    results.append(check(
        "fig_planner_month subtitle: a genuinely empty month still falls back correctly",
        truly_empty.layout.title.subtitle.text, "Nothing planned this month yet"))

    # Padding cells are shapes with no label and no fill -- structurally incapable of
    # reporting a click, which is the point.
    padding = [s for s in fig.layout.shapes if s.fillcolor == "rgba(0,0,0,0)"
               and s.label.text in (None, "")]
    # Jan 2027 is 4 + 31 = exactly 35 slots, so it has four leading blanks and NO trailing one.
    results.append(check("fig_planner_month: Jan 2027 draws its 4 leading blanks and no more",
                         len(padding), 4))
    # August 2027 is the other end of the same calculation -- a Sunday start pushes it to six
    # rows, so it draws six leading blanks and five trailing ones.
    aug = kc.fig_planner_month(kd.planner_month_cells(None, "2027-08-01"), [], "2027-08-01")
    aug_padding = [s for s in aug.layout.shapes if s.fillcolor == "rgba(0,0,0,0)"
                   and s.label.text in (None, "")]
    results.append(check("fig_planner_month: a Sunday-start month draws 6 + 5 blanks",
                         len(aug_padding), 11))
    results.append(check("fig_planner_month: a six-row month is a row taller",
                         aug.layout.height - fig.layout.height, kc.MONTH_CELL_PX))

    # A day past the cap gets a "+k more" annotation rather than silently losing anything.
    crowded_cells = [dict(c) for c in cells]
    for cell in crowded_cells:
        if cell["date"] == date(2027, 1, 7):
            cell["untimed"] = [_untimed(f"block {i}") for i in range(6)]
    crowded = kc.fig_planner_month(crowded_cells, markers, "2027-01-01")
    more = [a for a in crowded.layout.annotations if str(a.text).startswith("+")]
    # 1 predicted + 6 untimed + 1 due = 8 chips on that day; 3 are drawn and 5 deferred.
    results.append(check("fig_planner_month: an over-capped day gets one '+k more' line",
                         [a.text for a in more], ["+5 more"]))

    # This same fixture is also the one place in this suite where THREE chips of the SAME
    # legend key actually get drawn (the cap keeps her 3 highest-priority untimed blocks, all
    # "untimed") -- the real test of "the rest join silently" the single-chip-per-group
    # fixture above could not exercise.
    untimed_shapes = [s for s in crowded.layout.shapes
                      if s.label and s.label.text and s.legendgroup == "__month_untimed__"]
    results.append(check(
        "fig_planner_month: a crowded day draws 3 same-kind chips sharing ONE legendgroup",
        len({s.legendgroup for s in untimed_shapes}), 1))
    results.append(check(
        "fig_planner_month: of those 3, exactly the FIRST carries showlegend=True",
        [bool(s.showlegend) for s in untimed_shapes], [True, False, False]))

    # Both accepted `events` shapes reach the same place, and events=None is fine.
    as_list = kc.fig_planner_month(cells, markers, "2027-01-01",
                                   events=[{"date": "2027-01-07", "title": "Group meeting"}])
    event_chips = lambda f: sorted(s.label.text for s in f.layout.shapes
                                   if s.label.text and s.label.text.startswith(kc.MONTH_GLYPH_EVENT))
    results.append(check("fig_planner_month: a list of {date,title} draws the same event chip",
                         event_chips(as_list), event_chips(fig)))
    results.append(check("fig_planner_month: events=None simply draws no event chips",
                         event_chips(kc.fig_planner_month(cells, markers, "2027-01-01")), []))

    # --- legend: driven by the chip SHAPES themselves, not a parallel set of dummy Scatter
    # traces -- a legend that LOOKS complete but toggles nothing was the exact bug this round
    # fixed (see _add_planned_layer's own identical mechanism, already verified to toggle for
    # real). One shape per legend key carries showlegend=True and the swatch's name/colour; the
    # rest of that key's chips join its legendgroup silently, so a click on the ONE visible
    # swatch hides every chip sharing the group -- across the WHOLE figure, not just one cell.
    chip_shapes = [s for s in fig.layout.shapes if s.label and s.label.text]
    results.append(check(
        "fig_planner_month: no dummy legend-only trace remains -- fig.data is only the "
        "clickable day trace",
        len(fig.data), 1))
    results.append(check(
        "fig_planner_month: every drawn chip shape carries a legendgroup",
        all(s.legendgroup for s in chip_shapes), True))
    by_group = {}
    for s in chip_shapes:
        by_group.setdefault(s.legendgroup, []).append(s)
    results.append(check(
        "fig_planner_month: exactly one shape per legendgroup is showlegend=True -- the rest "
        "join it silently rather than each claiming their own swatch",
        {group: sum(1 for s in shapes if s.showlegend) for group, shapes in by_group.items()},
        {group: 1 for group in by_group}))
    # This fixture draws a due, a predicted end and an event chip -- three distinct legend
    # groups, which is what makes the "exactly one true per group" check above non-trivial
    # (a single-group fixture could pass it by accident).
    results.append(check(
        "fig_planner_month: this fixture actually exercises more than one legend group",
        len(by_group) > 1, True))

    # --- selected=: lives on the ONE clickable trace, as [index] or UNSET (never []) --------
    # This trace draws one point per real day, in the SAME order the grid is walked (row-major,
    # Monday-first) -- so index 6 is the 7th real day drawn, which is 2027-01-07 (there is no
    # padding ahead of it this month -- Jan 2027 opens on a Friday, so day 1 is index 0's x/base
    # position, not the array index; what matters here is that the list itself has 31 entries,
    # one per actual day, and the 7th entry is the 7th).
    no_sel = kc.fig_planner_month(cells, markers, "2027-01-01")
    bar_none = [t for t in no_sel.data if t.customdata is not None][0]
    results.append(check("fig_planner_month: selected=None leaves selectedpoints unset",
                         bar_none.selectedpoints, None))

    picked = kc.fig_planner_month(cells, markers, "2027-01-01", selected=date(2027, 1, 7))
    bar_picked = [t for t in picked.data if t.customdata is not None][0]
    jan7_index = [cd[1] for cd in bar_picked.customdata].index(date(2027, 1, 7).isoformat())
    results.append(check(
        "fig_planner_month: a selected date IN the month sets selectedpoints=[its own index]",
        bar_picked.selectedpoints, (jan7_index,)))

    # A date belonging to a DIFFERENT month (the ordinary case when paging) must leave
    # selectedpoints UNSET -- never [] , which on the one clickable trace means "everything
    # here is deliberately unselected" and dims the whole grid.
    stale = kc.fig_planner_month(cells, markers, "2027-01-01", selected=date(2027, 2, 7))
    bar_stale = [t for t in stale.data if t.customdata is not None][0]
    results.append(check(
        "fig_planner_month: a selected date NOT in this month leaves selectedpoints unset",
        bar_stale.selectedpoints, None))

    # --- the selection RING: the dim alone barely moves a pixel (the cell fill is a 5% tint,
    # and the chips the eye actually reads are shapes that take no part in selection at all),
    # so a selected day also gets a positive mark -- a layout shape identified here by its own
    # distinguishing line width, not by position, since that is the one property nothing else
    # on this chart shares.
    def _ring_shapes(fig):
        return [s for s in fig.layout.shapes if s.line.width == kc.MONTH_SELECTED_RING_WIDTH]

    results.append(check(
        "fig_planner_month: selected=None draws no selection ring at all",
        len(_ring_shapes(no_sel)), 0))
    results.append(check(
        "fig_planner_month: a selected date IN the month draws exactly one ring",
        len(_ring_shapes(picked)), 1))
    results.append(check(
        "fig_planner_month: the ring sits in TL_INK_PRIMARY, matching the week calendar's own",
        _ring_shapes(picked)[0].line.color, kd.TL_INK_PRIMARY))
    results.append(check(
        "fig_planner_month: a stale out-of-month selection draws no ring either",
        len(_ring_shapes(stale)), 0))

    # A caller may hand over anything _as_date can read, not only a bare datetime.date.
    as_timestamp = kc.fig_planner_month(cells, markers, "2027-01-01",
                                        selected=pd.Timestamp("2027-01-07"))
    bar_ts = [t for t in as_timestamp.data if t.customdata is not None][0]
    results.append(check(
        "fig_planner_month: selected= also accepts a pd.Timestamp, not only a bare date",
        bar_ts.selectedpoints, (jan7_index,)))

    # --- colors=: a supplied {project: hex} map wins; an absent name falls back ------------
    def _chips_in_cell(fig, grid_month, target_date):
        """Every chip SHAPE drawn in one specific day's own cell -- located by grid position
        (row/col), not by parsing label text, so this doesn't accidentally pick up another
        day's chip that happens to start with the same glyph."""
        grid = kc.month_grid_days(grid_month)
        row = col = None
        for r, week in enumerate(grid):
            for c, d in enumerate(week):
                if d == target_date:
                    row, col = r, c
        half = kc.MONTH_CELL_WIDTH / 2
        out = []
        for s in fig.layout.shapes:
            if not (s.label and s.label.text):
                continue
            same_col = round(float(s.x0) + half - kc.MONTH_CHIP_INSET) == col
            same_row = row <= float(s.y0) < row + 1
            if same_col and same_row:
                out.append(s)
        return out

    # This function's own `markers` fixture is both for 2027-01-07, one predicted-end and one
    # due, both "FT Motif Search". A task marker's own "project" is its Special Project NAME,
    # which never appears in a real colour map -- so `colors=` (even one that coincidentally
    # carries a matching key, as this test used to rely on) must NOT colour a due/start/done
    # chip at all any more; only `marker_color` does, and it does so regardless of which
    # project the marker names. SUPERSEDES the two tests that used to live here (one expecting
    # colors= to colour the due chip via its project name, one expecting a colors=-absent
    # project to fall back differently from a colors=-present one) -- both encoded the exact
    # bug this fixes, since a synthetic fixture happening to put "FT Motif Search" in the
    # colors= map is not how real data ever looks.
    mapped = {"FT Motif Search": "#ff00ff"}
    no_marker_color = kc.fig_planner_month(cells, markers, "2027-01-01", colors=mapped)
    jan7_due_edges = {s.line.color
                      for s in _chips_in_cell(no_marker_color, "2027-01-01", date(2027, 1, 7))
                      if s.label.text.startswith(kc.MONTH_GLYPH_DUE)}
    results.append(check(
        "fig_planner_month: with no marker_color, a colors= map does NOT colour a due chip, "
        "even one that coincidentally carries the marker's own project name as a key",
        jan7_due_edges, {kd.TL_INK_MUTED}))

    # A SECOND marker, a DIFFERENT Special Project, on the same day -- with marker_color set,
    # BOTH due chips take the exact same hue, regardless of project, and regardless of colors=
    # (still passed here, still containing "FT Motif Search" as a key, and still ignored for
    # marker chips). The predicted-end chip on the same day stays its own dedicated
    # TL_INK_SECONDARY grey throughout -- distinct from the marker hue, confirmed rather than
    # assumed since an untracked project's due chip and a genuinely DERIVED predicted-end chip
    # could otherwise collide on the exact same fallback colour in one cell.
    other_markers = markers + [_marker("due", "a different project's deadline",
                                       project="Some Other Project")]
    with_marker_color = kc.fig_planner_month(cells, other_markers, "2027-01-01", colors=mapped,
                                             marker_color="#ff00ff")
    mc_chips = _chips_in_cell(with_marker_color, "2027-01-01", date(2027, 1, 7))
    mc_due_edges = {s.line.color for s in mc_chips if s.label.text.startswith(kc.MONTH_GLYPH_DUE)}
    mc_predicted_edges = {s.line.color for s in mc_chips
                          if s.label.text.startswith(kc.MONTH_GLYPH_PREDICTED)}
    results.append(check(
        "fig_planner_month: marker_color gives EVERY due chip the same hue, regardless of "
        "which Special Project it names",
        mc_due_edges, {"#ff00ff"}))
    results.append(check(
        "fig_planner_month: the predicted-end chip keeps its own dedicated grey even when "
        "marker_color is set and matches none of it",
        mc_predicted_edges, {kd.TL_INK_SECONDARY}))

    # marker_color applies in BOTH colour modes -- it is not gated on color_by at all, since a
    # task marker's own "project" never matches either live colour map regardless of which one
    # is active.
    by_category = kc.fig_planner_month(cells, markers, "2027-01-01", color_by="category",
                                       marker_color="#ff00ff")
    cat_due_edges = {s.line.color for s in _chips_in_cell(by_category, "2027-01-01",
                                                          date(2027, 1, 7))
                     if s.label.text.startswith(kc.MONTH_GLYPH_DUE)}
    results.append(check(
        "fig_planner_month: marker_color colours a due chip the same way under "
        "color_by='category' as under 'project' -- it is not gated on color_by",
        cat_due_edges, {"#ff00ff"}))

    # A done marker shares the exact same hue as a live start/due chip (same marker_color), told
    # apart only by ink and glyph, never by colour -- confirmed by reading the built shapes.
    done_fixture = kc.fig_planner_month(
        cells, [_marker("done", "wrapped up"), _marker("due", "still open")], "2027-01-01",
        marker_color="#ff00ff")
    done_chips = _chips_in_cell(done_fixture, "2027-01-01", date(2027, 1, 7))
    done_edge = next(s.line.color for s in done_chips
                     if s.label.text.startswith(kc.MONTH_GLYPH_DONE))
    due_edge = next(s.line.color for s in done_chips
                    if s.label.text.startswith(kc.MONTH_GLYPH_DUE))
    results.append(check(
        "fig_planner_month: a done marker takes the same marker_color hue as a due marker",
        (done_edge, due_edge), ("#ff00ff", "#ff00ff")))

    # --- blank-key regression: a colors= map carrying a "" key (which kd.build_category_palette
    # can emit for a blank-Category row) must NOT match an untimed/timed block whose own
    # project/category is blank -- fig_week_calendar's own lookup never reaches a "" key either
    # (its _group is normalised to "(unlabelled)" first), so without the same normalisation
    # here the two charts would disagree about an unlabelled block's colour again.
    blank_cells = [dict(c) for c in cells]
    for cell in blank_cells:
        if cell["date"] == date(2027, 1, 7):
            cell["untimed"] = [_untimed("no category set", project="", category="")]
    blank_key_map = {"": "#ff0000", "Some Real Category": "#00ff00"}
    blank_fig = kc.fig_planner_month(blank_cells, [], "2027-01-01", colors=blank_key_map,
                                     color_by="category")
    blank_edges = {s.line.color
                  for s in _chips_in_cell(blank_fig, "2027-01-01", date(2027, 1, 7))}
    results.append(check(
        "fig_planner_month: a colors= map carrying a '' key does not match an untimed block "
        "whose own tag is blank -- it falls back to the neutral, like fig_week_calendar's own "
        "lookup does",
        blank_edges, {kd.TL_INK_MUTED}))

    # The default (colors=None) is unaffected -- every chip's own colour, not just the
    # figure's shape, matches a call made with no `colors=` argument at all (the exact
    # pre-existing behaviour this parameter must not disturb).
    no_arg = kc.fig_planner_month(cells, markers, "2027-01-01")
    explicit_none = kc.fig_planner_month(cells, markers, "2027-01-01", colors=None)
    chip_edges_all = lambda f: [s.line.color for s in f.layout.shapes if s.label.text]
    results.append(check(
        "fig_planner_month: colors=None draws every chip in the same colour as no argument",
        chip_edges_all(explicit_none), chip_edges_all(no_arg)))
    # SUPERSEDES the old assertion here: _month_hue_map no longer folds marker project names in
    # at all -- `cells` in this fixture has no untimed/timed block named "FT Motif Search", only
    # `markers` does, so the fallback must NOT grow a hue for it any more. A task marker's
    # colour now comes from fig_planner_month's own `marker_color` parameter instead.
    results.append(check(
        "_month_hue_map: no longer folds in a marker's own project name (a Special Project "
        "name never matches a real colour group; markers consult marker_color instead)",
        "FT Motif Search" in kc._month_hue_map(cells, markers), False))

    # color_by="category" threads all the way through fig_planner_month: a block's chip keys
    # off its category instead of its project -- the SAME parameter, same name, same raw-field
    # semantics fig_week_calendar's own color_by already has, which is the whole point (so the
    # week grid and this month grid can no longer disagree about the same block's colour).
    cat_cells = [dict(c) for c in cells]
    for cell in cat_cells:
        if cell["date"] == date(2027, 1, 7):
            cell["untimed"] = [_untimed("plan the deck", project="ADAorg", category="Development")]
    cat_colors = {"Development": "#00ff00"}
    fig_by_category = kc.fig_planner_month(cat_cells, [], "2027-01-01", colors=cat_colors,
                                           color_by="category")
    cat_chip = next(s for s in fig_by_category.layout.shapes
                    if s.label and s.label.text and "plan the deck" in s.label.text)
    results.append(check(
        "fig_planner_month: color_by='category' keys a block's chip off its category",
        cat_chip.line.color, "#00ff00"))
    results.append(check(
        "_month_hue_map: field='category' derives hues from category names, not projects",
        "Development" in kc._month_hue_map(cat_cells, [], field="category"), True))

    # A project appearing ONLY via a TIMED item (never an untimed one, never a task marker)
    # must still get its own derived hue -- missing this was a real bug caught by rendering the
    # real planner store: a timed block's project fell back to TL_INK_SECONDARY regardless of
    # what colour the SAME project's untimed blocks got, breaking the "same project, same
    # colour" promise this function exists to keep.
    timed_only_cells = [dict(c) for c in cells]
    for cell in timed_only_cells:
        if cell["date"] == date(2027, 1, 7):
            cell["timed"] = [_timed_item("standup", "09:00", project="Only Timed Project")]
    results.append(check(
        "_month_hue_map: also derives a hue for a project appearing only via a TIMED item",
        "Only Timed Project" in kc._month_hue_map(timed_only_cells, markers), True))

    # --- today=: a tinted background + bolder day number, DISTINCT from the selection ring ---
    # Identified the same way the ring is -- by its own distinguishing line width, which is
    # deliberately a DIFFERENT number from MONTH_SELECTED_RING_WIDTH so the two can never be
    # confused with one another, by a test or by a glance.
    results.append(check(
        "fig_planner_month: the today mark's own ring width differs from the selection ring's",
        kc.MONTH_TODAY_RING_WIDTH == kc.MONTH_SELECTED_RING_WIDTH, False))

    def _today_shapes(fig):
        return [s for s in fig.layout.shapes if s.line.width == kc.MONTH_TODAY_RING_WIDTH]

    no_today = kc.fig_planner_month(cells, markers, "2027-01-01", today=date(2027, 2, 7))
    results.append(check(
        "fig_planner_month: a today= NOT in this month (the ordinary case when paging) draws "
        "no today mark at all",
        len(_today_shapes(no_today)), 0))

    with_today = kc.fig_planner_month(cells, markers, "2027-01-01", today=date(2027, 1, 7))
    results.append(check(
        "fig_planner_month: a today= IN this month draws exactly one today mark",
        len(_today_shapes(with_today)), 1))
    results.append(check(
        "fig_planner_month: the today mark's colour is TL_ACCENT, not TL_INK_PRIMARY",
        _today_shapes(with_today)[0].line.color, kc._rgba(kc.TL_ACCENT, 0.55)))

    # The day number itself is bolder and accent-coloured on today, same size/colour as any
    # other day everywhere else -- checked against the very next day (Jan 8), which has none
    # of the marks above.
    def _day_number(fig, day_text):
        return next(a for a in fig.layout.annotations if a.text == f"<b>{day_text}</b>")

    today_num, plain_num = _day_number(with_today, 7), _day_number(with_today, 8)
    results.append(check(
        "fig_planner_month: today's own day number is drawn in TL_ACCENT",
        today_num.font.color, kc.TL_ACCENT))
    results.append(check(
        "fig_planner_month: a plain day's number stays TL_INK_SECONDARY",
        plain_num.font.color, kd.TL_INK_SECONDARY))
    results.append(check(
        "fig_planner_month: today's own day number draws larger than a plain day's",
        today_num.font.size > plain_num.font.size, True))

    # Today AND selected on the SAME day: both marks draw, distinguishably -- "where I am" and
    # "what I clicked" are different facts and must not collapse into one.
    both = kc.fig_planner_month(cells, markers, "2027-01-01", today=date(2027, 1, 7),
                                selected=date(2027, 1, 7))
    results.append(check(
        "fig_planner_month: today AND selected on the same day draws exactly one of each mark",
        (len(_today_shapes(both)), len(_ring_shapes(both))), (1, 1)))

    # A month that does NOT contain the real current date (the default today=None) draws
    # nothing extra -- confirmed against the live clock rather than assumed, since every other
    # fixture in this function already lives in 2027, nowhere near the real date this suite
    # runs on.
    default_today = kc.fig_planner_month(cells, markers, "2027-01-01")
    results.append(check(
        "fig_planner_month: today=None (the default) draws no today mark for a month that "
        "doesn't contain the real current date",
        len(_today_shapes(default_today)), 0))

    return results


# --- update_project_row: set / change / clear a cell against a temp workbook -- regression
# test for the silent-no-op bug (ws.cell(..., value=None) is indistinguishable from "no
# value passed" in openpyxl, so a cleared field never actually wrote). -------------------

def test_update_project_row_set_change_clear():
    results = []

    proj = pd.DataFrame([
        {"Project tag": "STAT_001", "Short Description": "", "Begining": None,
         "Register Project": pd.Timestamp("2026-01-01"), "Closing Day": None},
        {"Project tag": "STAT_002", "Short Description": "old desc", "Begining": pd.Timestamp("2026-01-05"),
         "Register Project": pd.Timestamp("2026-01-01"), "Closing Day": None},
    ])
    with tempfile.TemporaryDirectory() as tmp:
        xlsx_path = Path(tmp) / "projects_test.xlsx"
        with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
            proj.to_excel(writer, sheet_name="Projects", index=False)

        # SET: a genuinely blank cell gets a real value written.
        kd.update_project_row(xlsx_path, "Projects", "STAT_001",
                               {"Begining": pd.Timestamp("2026-02-10")})
        after_set = kd.load_projects(xlsx_path, "Projects")
        row = after_set[after_set["Project tag"] == "STAT_001"].iloc[0]
        results.append(check("update_project_row: set a blank date",
                              pd.Timestamp(row["Begining"]).date(), pd.Timestamp("2026-02-10").date()))

        # CHANGE: an already-populated cell gets overwritten with a new value.
        kd.update_project_row(xlsx_path, "Projects", "STAT_002",
                               {"Short Description": "new desc"})
        after_change = kd.load_projects(xlsx_path, "Projects")
        row = after_change[after_change["Project tag"] == "STAT_002"].iloc[0]
        results.append(check("update_project_row: change an existing value",
                              row["Short Description"], "new desc"))

        # CLEAR: an already-populated date cell set to None must actually become blank --
        # the bug this test exists to catch (it used to silently keep the old date).
        kd.update_project_row(xlsx_path, "Projects", "STAT_002", {"Begining": None})
        after_clear = kd.load_projects(xlsx_path, "Projects")
        row = after_clear[after_clear["Project tag"] == "STAT_002"].iloc[0]
        results.append(check("update_project_row: clear a populated date",
                              pd.isna(row["Begining"]), True))

        # A field blanked to "" (not None) still writes fine -- unaffected by this fix.
        # (pandas' own read_excel reads a written "" back as NaN, same as any other blank
        # cell in this codebase -- that's a read-side convention, not part of this bug.)
        kd.update_project_row(xlsx_path, "Projects", "STAT_002", {"Short Description": ""})
        after_blank = kd.load_projects(xlsx_path, "Projects")
        row = after_blank[after_blank["Project tag"] == "STAT_002"].iloc[0]
        results.append(check("update_project_row: blank a text field to empty string",
                              pd.isna(row["Short Description"]), True))

    return results

# --- kd.entry_segments: which WEEK (and day) an hour lands in -----------------------------

def _entry_row(id, start, end, **fields):
    row = {c: "" for c in kd.TIME_ENTRY_COLS}
    row.update(id=id, start=start, end=end, **fields)
    return row


def test_entry_segments():
    results = []
    week_start = pd.Timestamp("2026-01-05")  # Monday

    entries = pd.DataFrame([
        # Wholly inside the week (Tuesday).
        _entry_row("a1", "2026-01-06T10:00:00", "2026-01-06T12:00:00", project="A"),
        # Crosses midnight Tue -> Wed: one segment per day touched.
        _entry_row("b1", "2026-01-06T23:00:00", "2026-01-07T01:00:00", project="B"),
        # Crosses the Sunday -> Monday WEEK boundary: only the Monday portion is this week's.
        _entry_row("c1", "2026-01-04T23:00:00", "2026-01-05T01:00:00", project="C"),
        # Still running, started Tuesday.
        _entry_row("d1", "2026-01-06T09:00:00", "", project="D"),
        # Entirely outside the week (weeks earlier).
        _entry_row("e1", "2025-12-20T09:00:00", "2025-12-20T10:00:00", project="E"),
    ], columns=kd.TIME_ENTRY_COLS)

    now = pd.Timestamp("2026-01-06T11:00:00")
    seg_now = kd.entry_segments(entries, week_start, now=now)
    by_id_day = {(r["id"], r["day"]): r for _, r in seg_now.iterrows()}

    row = by_id_day[("a1", 1)]
    results.append(check(
        "entry_segments: wholly-inside entry lands on its own day with its own exact span",
        (row["start_min"], row["end_min"], row["hours"]), (600.0, 720.0, 2.0)))

    results.append(check(
        "entry_segments: a midnight-crossing entry draws one segment per day touched",
        sorted(k for k in by_id_day if k[0] == "b1"), [("b1", 1), ("b1", 2)]))
    results.append(check(
        "entry_segments: the midnight-crossing entry's Tuesday half runs to day's end",
        (by_id_day[("b1", 1)]["start_min"], by_id_day[("b1", 1)]["end_min"]), (1380.0, 1440.0)))
    results.append(check(
        "entry_segments: the midnight-crossing entry's Wednesday half starts at 00:00",
        (by_id_day[("b1", 2)]["start_min"], by_id_day[("b1", 2)]["end_min"]), (0.0, 60.0)))

    row = by_id_day[("c1", 0)]
    results.append(check(
        "entry_segments: an entry crossing the Sun->Mon week boundary keeps only the "
        "Monday portion, clipped to week_start",
        (row["start_min"], row["end_min"], row["hours"]), (0.0, 60.0, 1.0)))
    results.append(check(
        "entry_segments: no segment is drawn for the Sunday (previous-week) portion",
        ("c1", -1) in by_id_day, False))

    row = by_id_day[("d1", 1)]
    results.append(check(
        "entry_segments: a running entry with now= set is drawn up to now, marked running",
        (row["start_min"], row["end_min"], row["hours"], bool(row["running"])),
        (540.0, 660.0, 2.0, True)))

    results.append(check(
        "entry_segments: an entirely-outside-the-week entry never appears",
        any(k[0] == "e1" for k in by_id_day), False))

    seg_no_now = kd.entry_segments(entries, week_start, now=None)
    ids_no_now = set(seg_no_now["id"])
    results.append(check(
        "entry_segments: now=None excludes a still-running entry entirely -- it keeps the "
        "unstopped time out of what the push can write",
        "d1" in ids_no_now, False))
    results.append(check(
        "entry_segments: now=None still draws every finished entry normally",
        {"a1", "b1", "c1"} <= ids_no_now, True))

    # --- the three tolerances the vectorised rewrite initially lost -----------------------
    # Parsing is done for the whole column at once for speed, which makes pandas infer ONE
    # format and coerce everything else to NaT. A row saved in another shape (a hand-edit of
    # time_entries.csv written back by Excel) must still be drawn, not silently dropped.
    # Day 15 so the day-first reading is the only possible one -- a 06/01 would be read as
    # 6 January or 1 June depending on the parser's mood, which is a separate question from
    # the one this check is about.
    mixed_week = pd.Timestamp("2026-01-12")  # Monday
    mixed = pd.DataFrame([
        _entry_row("iso", "2026-01-15T09:00:00", "2026-01-15T10:00:00"),
        _entry_row("odd", "15/01/2026 11:00", "15/01/2026 12:00"),
    ])
    results.append(check(
        "entry_segments: a row whose timestamps are in a different format than the rest of "
        "the column is still drawn, not coerced away by the vectorised parse",
        set(kd.entry_segments(mixed, mixed_week)["id"]), {"iso", "odd"}))

    # iterrows() (what the vectorised version replaced) never minded a repeated index label;
    # looking rows up by label would return a frame instead of a row and blow up.
    dup = pd.DataFrame([
        _entry_row("d_a", "2026-01-06T09:00:00", "2026-01-06T10:00:00"),
        _entry_row("d_b", "2026-01-06T11:00:00", "2026-01-06T12:00:00"),
    ], index=[0, 0])
    results.append(check(
        "entry_segments: a duplicated index is iterated by position, not label",
        set(kd.entry_segments(dup, week_start)["id"]), {"d_a", "d_b"}))

    # e.get("start") used to return None and skip the row; entries["start"] would raise.
    results.append(check(
        "entry_segments: a frame with no start/end columns yields no segments rather than "
        "raising",
        len(kd.entry_segments(pd.DataFrame({"id": ["x"]}), week_start)), 0))

    # --- a timer started this instant -----------------------------------------------------
    # The Start button writes `start` and snapshots the chart's `now` in the same second, so
    # the entry has no extent yet. It must still come back, or the calendar shows nothing.
    fresh = pd.DataFrame([_entry_row("j1", "2026-01-06T11:05:00", "")])
    for label, at in (("now == start", "2026-01-06T11:05:00"),
                      ("now before start", "2026-01-06T11:04:00")):
        seg = kd.entry_segments(fresh, week_start, now=pd.Timestamp(at))
        results.append(check(
            f"entry_segments: a just-started entry ({label}) gets one zero-hour segment",
            [(r["day"], r["start_min"], r["end_min"], r["hours"], bool(r["running"]))
             for _, r in seg.iterrows()],
            [(1, 665.0, 665.0, 0.0, True)]))
    results.append(check(
        "entry_segments: a just-started segment is drawn at MIN_DRAWN_MINUTES",
        list(kd.drawn_minutes(seg)), [float(kd.MIN_DRAWN_MINUTES)]))
    monday = pd.DataFrame([_entry_row("j2", "2026-01-05T00:00:00", "")])
    results.append(check(
        "entry_segments: a timer started on the stroke of Monday 00:00 is in that week",
        list(kd.entry_segments(monday, week_start, now=week_start)["day"]), [0]))
    results.append(check(
        "entry_segments: ...and not in the week before",
        len(kd.entry_segments(monday, week_start - pd.Timedelta(7, "D"), now=week_start)), 0))
    results.append(check(
        "entry_segments: now=None still leaves a just-started entry out",
        len(kd.entry_segments(fresh, week_start, now=None)), 0))

    return results


# --- kd.drawn_minutes: padded drawing height, per its own five documented cases -----------

def test_drawn_minutes():
    results = []

    segments = pd.DataFrame([
        # Day 0: no neighbour at all -- pads to the full MIN_DRAWN_MINUTES (7).
        dict(id="solo", day=0, start_min=0, end_min=5),
        # Day 1: a genuine overlap (next block's start falls strictly before this one's TRUE
        # end) -- full pad, unchanged, same as if there were no neighbour.
        dict(id="ov_a", day=1, start_min=0, end_min=2),
        dict(id="ov_b", day=1, start_min=1, end_min=6),
        # Day 2: a true gap the full pad would spill past -- capped at the neighbour's start.
        dict(id="gap_a", day=2, start_min=0, end_min=2),
        dict(id="gap_b", day=2, start_min=5, end_min=10),
        # Day 3: a gap-capped height below MIN_DRAWN_GAP_MINUTES (0.1, lowered from 2 on
        # 2026-12-18) -- falls back to the full pad rather than drawing an unreadably thin
        # sliver. 0.05min (3s) is below the floor; real back-to-back entries rarely get
        # this thin, which is exactly why the floor could be lowered this far.
        dict(id="thin_a", day=3, start_min=0, end_min=0.02),
        dict(id="thin_b", day=3, start_min=0.05, end_min=10),
        # Day 4: an EXACT touch (next block starts the same instant this one ends) -- zero
        # overlap, so it's capped at the neighbour's own start like any other gap, not given
        # the full pad as a "genuine overlap" would be (2026-12-18 fix: `next_start <= true_end`
        # used to treat this boundary case as overlap and spill the pad past the touching
        # neighbour).
        dict(id="touch_a", day=4, start_min=0, end_min=5),
        dict(id="touch_b", day=4, start_min=5, end_min=10),
    ]).set_index("id")

    drawn = kd.drawn_minutes(segments)

    results.append(check("drawn_minutes: no neighbour -> pads to MIN_DRAWN_MINUTES",
                          drawn.loc["solo"], 7.0))
    results.append(check("drawn_minutes: genuine overlap -> full pad, unchanged",
                          drawn.loc["ov_a"], 7.0))
    results.append(check("drawn_minutes: true gap the pad would spill past -> capped at "
                          "the neighbour's own start",
                          drawn.loc["gap_a"], 5.0))
    results.append(check("drawn_minutes: gap-capped height below MIN_DRAWN_GAP_MINUTES -> "
                          "falls back to the full pad",
                          drawn.loc["thin_a"], 7.0))
    results.append(check("drawn_minutes: exact touch -> capped at the neighbour's own start, "
                          "not given the full pad as a genuine overlap would be",
                          drawn.loc["touch_a"], 5.0))

    return results


# --- kd.clip_segments: the Breakdown tab's day/time slicer, clipping not filtering --------

def test_clip_segments():
    results = []

    # The docstring's own example: a 13:00-16:00 Friday block under a "Friday after 14:00"
    # filter must yield two hours, not three (overlap) and not zero (containment).
    segments = pd.DataFrame([
        dict(id="f1", day=4, start_min=13 * 60, end_min=16 * 60, hours=3.0),
    ])
    clipped = kd.clip_segments(segments, days=[4], from_min=14 * 60, to_min=1440)
    results.append(check(
        "clip_segments: a 13:00-16:00 Friday block after 14:00 clips to exactly 2 hours",
        (len(clipped), float(clipped.iloc[0]["hours"]),
         clipped.iloc[0]["start_min"], clipped.iloc[0]["end_min"]),
        (1, 2.0, 840.0, 960.0)))

    # An inverted/empty time window has nothing in it -- comes back empty, not everything.
    empty_window = kd.clip_segments(segments, days=[4], from_min=800, to_min=700)
    results.append(check("clip_segments: an empty time window returns nothing",
                          len(empty_window), 0))

    # A day filter excluding the block's own day returns nothing either.
    wrong_day = kd.clip_segments(segments, days=[0], from_min=0, to_min=1440)
    results.append(check("clip_segments: a day filter excluding the block's day returns nothing",
                          len(wrong_day), 0))

    return results


# --- kd.tracker_breakdown: two-level grouping, both levels ordered by hours descending ----

def test_tracker_breakdown():
    results = []

    segments = pd.DataFrame([
        dict(project="ProjA", category="Cat1", day=0, hours=3.0),
        dict(project="ProjA", category="Cat2", day=1, hours=1.0),
        dict(project="ProjB", category="Cat1", day=2, hours=5.0),
        dict(project="", category="Cat1", day=3, hours=2.0),  # blank tag
    ])

    result = kd.tracker_breakdown(segments, "project", "category")
    results.append(check(
        "tracker_breakdown: groups ordered by hours descending, blank project -> '(unlabelled)'",
        [g["label"] for g in result["groups"]], ["ProjB", "ProjA", "(unlabelled)"]))

    proj_a = next(g for g in result["groups"] if g["label"] == "ProjA")
    results.append(check("tracker_breakdown: children ordered by hours descending too",
                          [c["label"] for c in proj_a["children"]], ["Cat1", "Cat2"]))
    results.append(check("tracker_breakdown: total is the sum of every segment's hours",
                          result["total"], 11.0))

    result_no_l2 = kd.tracker_breakdown(segments, "project")
    results.append(check("tracker_breakdown: no level2 -> every group's children stays empty",
                          all(g["children"] == [] for g in result_no_l2["groups"]), True))
    results.append(check("tracker_breakdown: no segments at all -> an empty result",
                          kd.tracker_breakdown(pd.DataFrame(), "project"),
                          {"groups": [], "day_totals": [0.0] * 7, "total": 0.0}))

    return results


# --- The entry mutators: start_entry / stop_entry / add_entry / split_entry ---------------

def test_entry_mutators():
    results = []

    # start_entry stops whatever was running before appending the new one -- one timer at a
    # time, the way a stopwatch works.
    running = pd.DataFrame([_entry_row("run1", "2026-01-06T09:00:00", "", project="Old")],
                           columns=kd.TIME_ENTRY_COLS)
    now = pd.Timestamp("2026-01-06T10:00:00")
    after_start = kd.start_entry(running, now, project="New")
    old_row = after_start[after_start["id"] == "run1"].iloc[0]
    results.append(check("start_entry: stops whatever was running, at `now`",
                          old_row["end"], kd.iso_stamp(now)))
    new_running = kd.running_entry(after_start)
    results.append(check("start_entry: the new entry is the one left running",
                          new_running["project"], "New"))

    # stop_entry never writes an end before the start -- a `now` earlier than the start is
    # clamped to the start rather than stored as a negative span.
    late_start = pd.DataFrame([_entry_row("e2", "2026-01-06T10:00:00", "")],
                              columns=kd.TIME_ENTRY_COLS)
    earlier_now = pd.Timestamp("2026-01-06T09:00:00")
    stopped = kd.stop_entry(late_start, earlier_now)
    results.append(check("stop_entry: a `now` before the start is clamped to the start",
                          stopped.iloc[0]["end"], kd.iso_stamp(pd.Timestamp("2026-01-06T10:00:00"))))

    # add_entry: end <= start reads as crossing midnight, pushed to the next day.
    added = kd.add_entry(pd.DataFrame(columns=kd.TIME_ENTRY_COLS),
                         "2026-01-06T22:30:00", "2026-01-06T00:15:00", project="Night")
    results.append(check("add_entry: end <= start is read as crossing midnight",
                          added.iloc[-1]["end"], kd.iso_stamp(pd.Timestamp("2026-01-07T00:15:00"))))

    # split_entry: the first piece keeps the original id; the last piece is left open when
    # keep_running=True; every piece keeps the original's own tags.
    whole = pd.DataFrame([_entry_row("s1", "2026-01-06T09:00:00", "2026-01-06T12:00:00",
                                      project="Split")], columns=kd.TIME_ENTRY_COLS)
    stretches = [(pd.Timestamp("2026-01-06T09:00:00"), pd.Timestamp("2026-01-06T10:00:00")),
                 (pd.Timestamp("2026-01-06T11:00:00"), pd.Timestamp("2026-01-06T12:00:00"))]
    split = kd.split_entry(whole, "s1", stretches, keep_running=True)
    results.append(check("split_entry: one piece per surviving stretch", len(split), 2))
    results.append(check("split_entry: the first piece keeps the original id",
                          split.iloc[0]["id"], "s1"))
    results.append(check("split_entry: the second piece gets a fresh id",
                          split.iloc[1]["id"] != "s1", True))
    results.append(check("split_entry: keep_running leaves the LAST piece open",
                          split.iloc[-1]["end"], ""))
    results.append(check("split_entry: the first (non-running) piece still has a real end",
                          split.iloc[0]["end"] != "", True))
    results.append(check("split_entry: every piece keeps the original's own tags",
                          list(split["project"]), ["Split", "Split"]))

    # No stretches at all -- nothing survived, so the entry is removed entirely.
    removed = kd.split_entry(whole, "s1", [], keep_running=False)
    results.append(check("split_entry: no stretches at all removes the entry",
                          "s1" in set(removed["id"]), False))

    return results


# --- kpi_calendar's hand-rolled ICS parser: parse_calendar / events_in_week / planned_blocks --

def test_ics_parser():
    results = []
    week_start = pd.Timestamp("2026-01-05")  # Monday, week runs Jan 5-11 2026

    # A plain timed event, mid-week.
    ics_plain = (
        "BEGIN:VCALENDAR\n"
        "BEGIN:VEVENT\n"
        "UID:plain-1\n"
        "SUMMARY:Plain Meeting\n"
        "DTSTART:20260106T100000\n"
        "DTEND:20260106T110000\n"
        "END:VEVENT\n"
        "END:VCALENDAR\n"
    )
    timed, all_day = kcal.events_in_week(ics_plain, week_start)
    results.append(check(
        "events_in_week: a plain timed event is drawn as its one occurrence",
        [(e["title"], e["from"], e["to"]) for e in timed],
        [("Plain Meeting", datetime(2026, 1, 6, 10, 0), datetime(2026, 1, 6, 11, 0))]))
    results.append(check("events_in_week: a plain timed event is never also listed all-day",
                          all_day, []))

    # An all-day event: goes to all_day, never to the drawn week.
    ics_allday = (
        "BEGIN:VCALENDAR\n"
        "BEGIN:VEVENT\n"
        "UID:allday-1\n"
        "SUMMARY:Holiday\n"
        "DTSTART;VALUE=DATE:20260107\n"
        "DTEND;VALUE=DATE:20260108\n"
        "END:VEVENT\n"
        "END:VCALENDAR\n"
    )
    timed, all_day = kcal.events_in_week(ics_allday, week_start)
    results.append(check("events_in_week: an all-day event is NOT drawn as a timed block",
                          timed, []))
    results.append(check("events_in_week: an all-day event's title is listed separately",
                          [e["title"] for e in all_day], ["Holiday"]))
    results.append(check(
        "events_in_week: a one-day all-day event gets a single day index",
        [e["day"] for e in all_day], [2]))  # Jan 7 2026, two days after the Monday week_start

    # A multi-day all-day event: DTEND is EXCLUSIVE, so Jan 5 (Mon) .. Jan 8 (Thu) touches
    # Monday, Tuesday and Wednesday -- not Thursday -- and gets one entry per day touched.
    ics_allday_multi = (
        "BEGIN:VCALENDAR\n"
        "BEGIN:VEVENT\n"
        "UID:allday-multi-1\n"
        "SUMMARY:Holidays\n"
        "DTSTART;VALUE=DATE:20260105\n"
        "DTEND;VALUE=DATE:20260108\n"
        "END:VEVENT\n"
        "END:VCALENDAR\n"
    )
    _, all_day_multi = kcal.events_in_week(ics_allday_multi, week_start)
    results.append(check(
        "events_in_week: a multi-day all-day event gets one entry per day touched, "
        "not the exclusive DTEND day",
        [(e["day"], e["title"]) for e in all_day_multi],
        [(0, "Holidays"), (1, "Holidays"), (2, "Holidays")]))
    results.append(check(
        "events_in_week: a multi-day all-day event's per-day entries share one occurrence_key",
        len({e["key"] for e in all_day_multi}), 1))

    # A zero-length all-day event (DTEND == DTSTART -- a malformed/imported entry some
    # exporters emit) used to vanish entirely: day = max(start, week_start), stop =
    # min(end, week_end) landed equal, so `while day < stop` never ran even once. It should
    # still get its own single day instead of disappearing from the week.
    ics_allday_zero = (
        "BEGIN:VCALENDAR\n"
        "BEGIN:VEVENT\n"
        "UID:allday-zero-1\n"
        "SUMMARY:Zero-length\n"
        "DTSTART;VALUE=DATE:20260106\n"
        "DTEND;VALUE=DATE:20260106\n"
        "END:VEVENT\n"
        "END:VCALENDAR\n"
    )
    _, all_day_zero = kcal.events_in_week(ics_allday_zero, week_start)
    results.append(check(
        "events_in_week: a zero-length all-day event (DTEND == DTSTART) still gets its own "
        "single day, rather than vanishing",
        [(e["day"], e["title"]) for e in all_day_zero], [(1, "Zero-length")]))
    results.append(check(
        "events_in_week: the multi-day case right above still touches only Mon/Tue/Wed, not "
        "the exclusive DTEND day -- the zero-length fix doesn't widen a real span",
        [(e["day"], e["title"]) for e in all_day_multi],
        [(0, "Holidays"), (1, "Holidays"), (2, "Holidays")]))

    # The same multi-day event, but starting before the week and ending after it -- only the
    # days actually inside the week get an entry.
    ics_allday_overhang = (
        "BEGIN:VCALENDAR\n"
        "BEGIN:VEVENT\n"
        "UID:allday-overhang-1\n"
        "SUMMARY:Long break\n"
        "DTSTART;VALUE=DATE:20260102\n"
        "DTEND;VALUE=DATE:20260113\n"
        "END:VEVENT\n"
        "END:VCALENDAR\n"
    )
    _, all_day_overhang = kcal.events_in_week(ics_allday_overhang, week_start)
    results.append(check(
        "events_in_week: a multi-day all-day event spanning past both ends of the week only "
        "gets entries for the days actually inside it",
        [e["day"] for e in all_day_overhang], [0, 1, 2, 3, 4, 5, 6]))

    # RRULE expanding to several occurrences in one week, each its OWN occurrence_key.
    ics_daily = (
        "BEGIN:VCALENDAR\n"
        "BEGIN:VEVENT\n"
        "UID:daily-1\n"
        "SUMMARY:Standup\n"
        "DTSTART:20260105T090000\n"
        "DTEND:20260105T093000\n"
        "RRULE:FREQ=DAILY;COUNT=3\n"
        "END:VEVENT\n"
        "END:VCALENDAR\n"
    )
    timed, _ = kcal.events_in_week(ics_daily, week_start)
    results.append(check(
        "events_in_week: RRULE expands to 3 occurrences inside the week",
        [e["from"] for e in timed],
        [datetime(2026, 1, 5, 9, 0), datetime(2026, 1, 6, 9, 0), datetime(2026, 1, 7, 9, 0)]))
    results.append(check("events_in_week: every expanded occurrence gets its own occurrence_key",
                          len({e["key"] for e in timed}), 3))
    results.append(check(
        "occurrence_key: the same uid at two different starts is two different keys",
        kcal.occurrence_key("daily-1", datetime(2026, 1, 5, 9, 0))
        != kcal.occurrence_key("daily-1", datetime(2026, 1, 6, 9, 0)), True))

    # A RECURRENCE-ID override REPLACING the generated instance, not joining it.
    ics_override = ics_daily.replace(
        "END:VEVENT\nEND:VCALENDAR\n",
        "END:VEVENT\n"
        "BEGIN:VEVENT\n"
        "UID:daily-1\n"
        "SUMMARY:Standup (moved)\n"
        "DTSTART:20260106T140000\n"
        "DTEND:20260106T143000\n"
        "RECURRENCE-ID:20260106T090000\n"
        "END:VEVENT\n"
        "END:VCALENDAR\n")
    timed, _ = kcal.events_in_week(ics_override, week_start)
    at = {(e["from"], e["title"]) for e in timed}
    results.append(check(
        "events_in_week: a RECURRENCE-ID override replaces the generated instance, not joins it",
        (datetime(2026, 1, 6, 9, 0), "Standup") in at, False))
    results.append(check("events_in_week: the override's own moved time is drawn instead",
                          (datetime(2026, 1, 6, 14, 0), "Standup (moved)") in at, True))
    results.append(check("events_in_week: the other, un-overridden occurrences are untouched",
                          sum(1 for e in timed if e["title"] == "Standup"), 2))

    # EXDATE removes one occurrence from the series.
    ics_exdate = (
        "BEGIN:VCALENDAR\n"
        "BEGIN:VEVENT\n"
        "UID:exdate-1\n"
        "SUMMARY:Standup2\n"
        "DTSTART:20260105T090000\n"
        "DTEND:20260105T093000\n"
        "RRULE:FREQ=DAILY;COUNT=3\n"
        "EXDATE:20260106T090000\n"
        "END:VEVENT\n"
        "END:VCALENDAR\n"
    )
    timed, _ = kcal.events_in_week(ics_exdate, week_start)
    results.append(check(
        "events_in_week: EXDATE drops that one occurrence from the series",
        [e["from"] for e in timed],
        [datetime(2026, 1, 5, 9, 0), datetime(2026, 1, 7, 9, 0)]))

    # A CANCELLED event is dropped entirely.
    ics_cancelled = (
        "BEGIN:VCALENDAR\n"
        "BEGIN:VEVENT\n"
        "UID:cancelled-1\n"
        "SUMMARY:Cancelled Meeting\n"
        "DTSTART:20260106T100000\n"
        "DTEND:20260106T110000\n"
        "STATUS:CANCELLED\n"
        "END:VEVENT\n"
        "END:VCALENDAR\n"
    )
    timed, _ = kcal.events_in_week(ics_cancelled, week_start)
    results.append(check("events_in_week: a CANCELLED event is dropped entirely",
                          timed, []))

    # A declined attendee is skipped when skip_declined is on, shown when it's off.
    ics_declined = (
        "BEGIN:VCALENDAR\n"
        "BEGIN:VEVENT\n"
        "UID:declined-1\n"
        "SUMMARY:Declined Meeting\n"
        "DTSTART:20260106T100000\n"
        "DTEND:20260106T110000\n"
        "ATTENDEE;PARTSTAT=DECLINED:mailto:sara@example.com\n"
        "END:VEVENT\n"
        "END:VCALENDAR\n"
    )
    timed, _ = kcal.events_in_week(
        ics_declined, week_start, settings={"email": "sara@example.com", "skip_declined": True})
    results.append(check("events_in_week: a declined event is skipped when skip_declined is on",
                          timed, []))
    timed_shown, _ = kcal.events_in_week(
        ics_declined, week_start, settings={"email": "sara@example.com", "skip_declined": False})
    results.append(check("events_in_week: skip_declined off still shows the declined event",
                          len(timed_shown), 1))

    # An event crossing midnight splits into two planned_blocks, one per day touched.
    ics_midnight = (
        "BEGIN:VCALENDAR\n"
        "BEGIN:VEVENT\n"
        "UID:midnight-1\n"
        "SUMMARY:Overnight\n"
        "DTSTART:20260106T230000\n"
        "DTEND:20260107T010000\n"
        "END:VEVENT\n"
        "END:VCALENDAR\n"
    )
    timed, _ = kcal.events_in_week(ics_midnight, week_start)
    blocks = kcal.planned_blocks(timed, week_start)
    results.append(check(
        "planned_blocks: an event crossing midnight splits into 2 blocks, one per day",
        [(b["day"], b["start_min"], b["end_min"]) for b in blocks],
        [(1, 23 * 60, 1440), (2, 0, 60)]))

    return results


def test_subtree_end():
    """Where the page's "add a sub-task" inserts, and how much its delete removes."""
    tasks = [kd.new_task(level=lvl) for lvl in (0, 1, 2, 2, 1, 0)]
    return [check(f"subtree_end: {label}", kd.subtree_end(tasks, idx), want)
            for label, idx, want in (
                ("a top-level task ends at the next top-level one", 0, 5),
                ("a nested parent ends at its next sibling", 1, 4),
                ("a task with no children ends right after itself", 2, 3),
                ("the last task ends at the end of the list", 5, 6))]


# --- kd's new PLANNER store: planner_blocks.csv ------------------------------------------

def _planner_row(id, start, end, all_day=False, **fields):
    row = {col: "" for col in kd.PLANNER_BLOCK_COLS}
    row.update(id=id, start=start, end=end, all_day=all_day, **fields)
    return row


def test_planner_store_round_trip():
    results = []
    with tempfile.TemporaryDirectory() as tmp:
        old_planner, old_entries = kd.PLANNER_PATH, kd.TIME_ENTRIES_PATH
        kd.PLANNER_PATH = Path(tmp) / "planner_blocks.csv"
        kd.TIME_ENTRIES_PATH = Path(tmp) / "time_entries.csv"
        try:
            # A missing file is an empty planner, never an error -- same stance as
            # load_time_entries, and the whole reason it's safe to never create this file
            # by hand.
            empty = kd.load_planner_blocks()
            results.append(check("load_planner_blocks: a missing file is an empty planner, "
                                  "not an error", len(empty), 0))
            results.append(check("load_planner_blocks: a missing file still carries every "
                                  "PLANNER_BLOCK_COLS column",
                                  all(c in empty.columns for c in kd.PLANNER_BLOCK_COLS), True))

            blocks = pd.DataFrame([
                _planner_row("pb_timed", "2026-02-02T09:00:00", "2026-02-02T10:00:00",
                             all_day=False, project="A"),
                _planner_row("pb_untimed", "2026-02-03T00:00:00", "",
                             all_day=True, project="B"),
            ], columns=kd.PLANNER_BLOCK_COLS)
            kd.save_planner_blocks(blocks)
            reloaded = kd.load_planner_blocks()
            by_id = {r["id"]: r for _, r in reloaded.iterrows()}

            results.append(check("planner store round-trip: all_day column is a real bool "
                                  "dtype, not text", reloaded["all_day"].dtype == bool, True))
            results.append(check("planner store round-trip: a timed block's all_day is False",
                                  bool(by_id["pb_timed"]["all_day"]), False))
            results.append(check("planner store round-trip: an untimed block's all_day is True",
                                  bool(by_id["pb_untimed"]["all_day"]), True))
            results.append(check("planner store round-trip: start/end text is preserved "
                                  "exactly",
                                  (by_id["pb_timed"]["start"], by_id["pb_timed"]["end"]),
                                  ("2026-02-02T09:00:00", "2026-02-02T10:00:00")))
            results.append(check("planner store round-trip: an untimed block's end stays "
                                  "blank", by_id["pb_untimed"]["end"], ""))
        finally:
            kd.PLANNER_PATH, kd.TIME_ENTRIES_PATH = old_planner, old_entries
    return results


def test_planner_done_derivation():
    results = []
    with tempfile.TemporaryDirectory() as tmp:
        old_planner, old_entries = kd.PLANNER_PATH, kd.TIME_ENTRIES_PATH
        kd.PLANNER_PATH = Path(tmp) / "planner_blocks.csv"
        kd.TIME_ENTRIES_PATH = Path(tmp) / "time_entries.csv"
        try:
            entries = pd.DataFrame(
                [_entry_row("te_real", "2026-02-02T09:00:00", "2026-02-02T10:00:00")],
                columns=kd.TIME_ENTRY_COLS)
            kd.save_time_entries(entries)

            blocks = pd.DataFrame([
                _planner_row("pb_done", "2026-02-02T09:00:00", "2026-02-02T10:00:00",
                             done_entry_id="te_real"),
                _planner_row("pb_not_done", "2026-02-03T09:00:00", "2026-02-03T10:00:00",
                             done_entry_id="te_missing"),
                _planner_row("pb_blank", "2026-02-04T09:00:00", "2026-02-04T10:00:00",
                             done_entry_id=""),
            ], columns=kd.PLANNER_BLOCK_COLS)
            kd.save_planner_blocks(blocks)

            reloaded = kd.load_planner_blocks()
            by_id = {r["id"]: r for _, r in reloaded.iterrows()}
            results.append(check(
                "load_planner_blocks: done_entry_id pointing at a REAL entry reads as done",
                bool(by_id["pb_done"]["done"]), True))
            results.append(check(
                "load_planner_blocks: done_entry_id pointing at a MISSING entry reads as "
                "not-done -- deleting the tracked entry un-marks the block, not a lie",
                bool(by_id["pb_not_done"]["done"]), False))
            results.append(check(
                "load_planner_blocks: a blank done_entry_id reads as not-done",
                bool(by_id["pb_blank"]["done"]), False))

            # End-to-end through planner_month_cells and the chart's own chip builder: a block
            # whose done_entry_id has gone stale (points at an entry that's since been deleted,
            # or never existed) must NOT read as done on the month grid -- deleting the tracked
            # entry un-marks the block, and that has to hold all the way to the chip's own text,
            # not just at load_planner_blocks' own boundary.
            cells = kd.planner_month_cells(reloaded, "2026-02-02")
            by_date = {c["date"]: c for c in cells}
            done_chips = kc._month_cell_chips(by_date[date(2026, 2, 2)], [], [])
            not_done_chips = kc._month_cell_chips(by_date[date(2026, 2, 3)], [], [])
            results.append(check(
                "planner_month_cells -> _month_cell_chips: a REAL done_entry_id's chip reads "
                "'done' through the whole chain, text prefixed with a check mark",
                done_chips[0]["text"].startswith("✓ "), True))
            results.append(check(
                "planner_month_cells -> _month_cell_chips: a STALE done_entry_id (points at a "
                "deleted/missing entry) carries no check mark, end to end",
                not_done_chips[0]["text"].startswith("✓ "), False))
        finally:
            kd.PLANNER_PATH, kd.TIME_ENTRIES_PATH = old_planner, old_entries
    return results


def test_planner_segments():
    results = []
    week_start = pd.Timestamp("2026-01-05")  # Monday

    blocks = pd.DataFrame([
        # Timed, crosses midnight Tue -> Wed.
        _planner_row("pb_mid", "2026-01-06T23:00:00", "2026-01-07T01:00:00",
                     all_day=False, sp_task_id="tsk123", done_entry_id="te_xyz"),
        # Timed, entirely outside the week.
        _planner_row("pb_out", "2025-12-20T09:00:00", "2025-12-20T10:00:00", all_day=False),
        # Untimed -- must never appear in planner_segments (timed-only).
        _planner_row("pb_untimed", "2026-01-06T00:00:00", "", all_day=True),
    ], columns=kd.PLANNER_BLOCK_COLS)

    seg = kd.planner_segments(blocks, week_start)
    by_id_day = {(r["id"], r["day"]): r for _, r in seg.iterrows()}

    results.append(check(
        "planner_segments: a midnight-crossing timed block draws one segment per day touched",
        sorted(k for k in by_id_day if k[0] == "pb_mid"), [("pb_mid", 1), ("pb_mid", 2)]))
    results.append(check(
        "planner_segments: a block entirely outside the week never appears",
        any(k[0] == "pb_out" for k in by_id_day), False))
    results.append(check(
        "planner_segments: an untimed (all_day) block never appears -- timed only",
        any(k[0] == "pb_untimed" for k in by_id_day), False))

    row1 = by_id_day[("pb_mid", 1)]
    results.append(check(
        "planner_segments: sp_task_id/done_entry_id survive the TIME_ENTRY_COLS projection "
        "(merged back on by id, since entry_segments itself drops them)",
        (row1["sp_task_id"], row1["done_entry_id"]), ("tsk123", "te_xyz")))
    row2 = by_id_day[("pb_mid", 2)]
    results.append(check(
        "planner_segments: sp_task_id/done_entry_id carry onto EVERY day a split block "
        "touches, not just the first",
        (row2["sp_task_id"], row2["done_entry_id"]), ("tsk123", "te_xyz")))

    return results


def test_planner_all_day_items():
    results = []
    week_start = pd.Timestamp("2026-01-05")  # Monday

    blocks = pd.DataFrame([
        _planner_row("pb_untimed", "2026-01-07T00:00:00", "", all_day=True,
                     description="Conference", project="Outreach"),
        _planner_row("pb_timed", "2026-01-06T09:00:00", "2026-01-06T10:00:00", all_day=False),
        _planner_row("pb_other_week", "2025-12-29T00:00:00", "", all_day=True),
    ], columns=kd.PLANNER_BLOCK_COLS)

    items = kd.planner_all_day_items(blocks, week_start)
    by_id = {i["id"]: i for i in items}

    results.append(check(
        "planner_all_day_items: an untimed block appears, day-indexed Monday-first",
        by_id["pb_untimed"]["day"], 2))
    results.append(check(
        "planner_all_day_items: its text falls back through description first",
        by_id["pb_untimed"]["text"], "Conference"))
    results.append(check(
        "planner_all_day_items: a TIMED block never appears here (planner_segments' own)",
        "pb_timed" in by_id, False))
    results.append(check(
        "planner_all_day_items: a block outside the week never appears",
        "pb_other_week" in by_id, False))

    return results


def test_planner_wash_blocks():
    results = []
    week_start = pd.Timestamp("2026-01-05")  # Monday
    blocks = pd.DataFrame([
        _planner_row("pb_w1", "2026-01-06T09:00:00", "2026-01-06T10:00:00",
                     all_day=False, project="Washed"),
        _planner_row("pb_untimed", "2026-01-06T00:00:00", "", all_day=True),
    ], columns=kd.PLANNER_BLOCK_COLS)

    wash = kd.planner_wash_blocks(blocks, week_start)
    results.append(check("planner_wash_blocks: one dict per TIMED block, untimed excluded",
                          [b["id"] for b in wash], ["pb_w1"]))
    results.append(check("planner_wash_blocks: every block is tagged kind='planner'",
                          all(b["kind"] == "planner" for b in wash), True))
    results.append(check(
        "planner_wash_blocks: day/start_min/end_min/title match kpi_calendar.planned_blocks' "
        "own shape",
        (wash[0]["day"], wash[0]["start_min"], wash[0]["end_min"], wash[0]["title"]),
        (1, 540.0, 600.0, "Washed")))
    return results


def test_convert_planner_block_to_entry():
    """Replicates pages/10_Planner.py's own _log_block_as_entry step by step (that function
    can't be imported here -- it's page-local, written over st.* calls/session_state -- so
    this exercises the exact same kd calls in the exact same order: add_entry + save_time_
    entries first, then update_planner_block(done_entry_id=...) + save_planner_blocks second)."""
    results = []
    with tempfile.TemporaryDirectory() as tmp:
        old_planner, old_entries = kd.PLANNER_PATH, kd.TIME_ENTRIES_PATH
        kd.PLANNER_PATH = Path(tmp) / "planner_blocks.csv"
        kd.TIME_ENTRIES_PATH = Path(tmp) / "time_entries.csv"
        try:
            pre_existing = pd.DataFrame(
                [_entry_row("te_pre", "2026-03-01T08:00:00", "2026-03-01T09:00:00")],
                columns=kd.TIME_ENTRY_COLS)
            kd.save_time_entries(pre_existing)

            blocks = pd.DataFrame([
                _planner_row("pb_a", "2026-03-02T09:00:00", "2026-03-02T09:30:00"),
                _planner_row("pb_convert", "2026-03-02T10:00:00", "2026-03-02T11:30:00",
                             project="GEN_031", category="Analysis", major_task="QC",
                             tool="Plan", special_project="FT Motif Search",
                             description="Clean up the sample sheet", sp_task_id="t_7"),
                _planner_row("pb_c", "2026-03-02T13:00:00", "2026-03-02T13:30:00"),
            ], columns=kd.PLANNER_BLOCK_COLS)
            kd.save_planner_blocks(blocks)

            # Step 1: the entry, with the block's own start/end and every tag -- a fixed id
            # so step 2 can point done_entry_id at it directly, same as the page's own
            # kd.new_entry_id() does before the two writes. Note: this demo's own
            # kd.add_entry filters **fields down to TIME_ENTRY_COLS, which has no tool/
            # special_project column -- so those two kwargs are silently dropped here, same
            # as every other place in this codebase that passes them to a demo entry write.
            new_id = "te_converted"
            live = kd.load_time_entries()
            updated_entries = kd.add_entry(
                live, "2026-03-02T10:00:00", "2026-03-02T11:30:00", id=new_id,
                project="GEN_031", category="Analysis", major_task="QC", tool="Plan",
                special_project="FT Motif Search", description="Clean up the sample sheet")
            kd.save_time_entries(updated_entries)

            entries_after = kd.load_time_entries()
            results.append(check(
                "convert: exactly ONE new entry appended (pre-existing + converted)",
                len(entries_after), 2))
            new_row = entries_after[entries_after["id"] == new_id].iloc[0]
            results.append(check(
                "convert: the new entry carries the block's own start/end to the second",
                (new_row["start"], new_row["end"]),
                ("2026-03-02T10:00:00", "2026-03-02T11:30:00")))
            results.append(check(
                "convert: the project/category/major_task/description tags carried over "
                "unchanged (tool/special_project have no column on this demo's time entries "
                "and are silently dropped, not an error)",
                (new_row["project"], new_row["category"], new_row["major_task"],
                 new_row["description"]),
                ("GEN_031", "Analysis", "QC", "Clean up the sample sheet")))

            # Step 2: mark the block done -- by id, not by position, so the OTHER two blocks
            # (and this one's own sp_task_id) are untouched.
            updated_blocks = kd.update_planner_block(blocks, "pb_convert", done_entry_id=new_id)
            kd.save_planner_blocks(updated_blocks)

            reloaded = kd.load_planner_blocks()
            by_id = {r["id"]: r for _, r in reloaded.iterrows()}
            results.append(check(
                "convert: the converted block stays on the planner and reads done",
                bool(by_id["pb_convert"]["done"]), True))
            results.append(check(
                "convert: the OTHER two blocks are untouched and still read not-done",
                (bool(by_id["pb_a"]["done"]), bool(by_id["pb_c"]["done"])), (False, False)))
            results.append(check(
                "convert: the converted block's own tags/sp_task_id survive the mark-done "
                "write unchanged",
                (by_id["pb_convert"]["project"], by_id["pb_convert"]["sp_task_id"]),
                ("GEN_031", "t_7")))
            results.append(check(
                "convert: row order/count on the planner is unchanged -- marking done is a "
                "field update, not a reorder",
                list(reloaded["id"]), ["pb_a", "pb_convert", "pb_c"]))

            # Un-marking is automatic: delete the tracked entry and the block reads not-done
            # again on the next load, with no stored boolean to clean up (Rule: done is
            # ALWAYS derived from done_entry_id, never stored).
            kd.save_time_entries(kd.delete_entries(kd.load_time_entries(), [new_id]))
            reloaded_after_delete = kd.load_planner_blocks()
            by_id2 = {r["id"]: r for _, r in reloaded_after_delete.iterrows()}
            results.append(check(
                "convert: deleting the tracked entry un-marks the block (done is derived, "
                "never stored)",
                bool(by_id2["pb_convert"]["done"]), False))
        finally:
            kd.PLANNER_PATH, kd.TIME_ENTRIES_PATH = old_planner, old_entries
    return results


def test_planner_month_cells():
    results = []
    blocks = pd.DataFrame([
        _planner_row("pb_m1", "2026-02-10T09:00:00", "2026-02-10T11:00:00", all_day=False,
                    description="Standup"),
        _planner_row("pb_m2", "2026-02-15T00:00:00", "", all_day=True, description="Holiday"),
        # Crosses midnight -- one block, but it has to contribute a TIMED item to EACH day it
        # actually touches, not just a total on the day it started.
        _planner_row("pb_mid", "2026-02-20T23:00:00", "2026-02-21T01:00:00", all_day=False,
                    description="Night shift"),
        # Outside the month (January) -- must not leak into February's cells.
        _planner_row("pb_out", "2026-01-31T09:00:00", "2026-01-31T10:00:00", all_day=False,
                    description="Should not appear"),
    ], columns=kd.PLANNER_BLOCK_COLS)

    # Any day inside February -- the 15th, not the 1st -- still returns the WHOLE month.
    cells = kd.planner_month_cells(blocks, pd.Timestamp("2026-02-15"))
    by_date = {c["date"]: c for c in cells}

    results.append(check(
        "planner_month_cells: spans the whole month regardless of which day was passed",
        (min(by_date), max(by_date)), (date(2026, 2, 1), date(2026, 2, 28))))
    results.append(check("planner_month_cells: a timed block's hours land on its own day",
                          by_date[date(2026, 2, 10)]["timed_hours"], 2.0))
    results.append(check("planner_month_cells: a timed block counts once on its own day",
                          by_date[date(2026, 2, 10)]["block_count"], 1))
    # New: a TIMED block also lands in the day's own "timed" list (not just the aggregate
    # totals above), carrying the clock time of its portion on that day.
    results.append(check(
        "planner_month_cells: a timed block lands in that day's own 'timed' list, with its "
        "own clock time",
        [(i["text"], i["time"]) for i in by_date[date(2026, 2, 10)]["timed"]],
        [("Standup", "09:00")]))
    results.append(check(
        "planner_month_cells: an untimed block lands in that day's own untimed list",
        [i["text"] for i in by_date[date(2026, 2, 15)]["untimed"]], ["Holiday"]))

    # A block crossing midnight: one item per day it touches, each reading THAT day's own
    # portion's clock time -- 23:00 on the day it starts, 00:00 on the day it continues into
    # (the honest reading of a portion that starts at that day's own midnight), and its hours
    # split 1h/1h between the two days rather than landing wholesale on either one.
    results.append(check(
        "planner_month_cells: a block crossing midnight lands on BOTH days it touches",
        ([i["time"] for i in by_date[date(2026, 2, 20)]["timed"]],
         [i["time"] for i in by_date[date(2026, 2, 21)]["timed"]]),
        (["23:00"], ["00:00"])))
    results.append(check(
        "planner_month_cells: the same midnight-crossing block's text is identical on both days",
        (by_date[date(2026, 2, 20)]["timed"][0]["text"],
         by_date[date(2026, 2, 21)]["timed"][0]["text"]),
        ("Night shift", "Night shift")))
    results.append(check(
        "planner_month_cells: a midnight-crossing block's hours split across the two days",
        (by_date[date(2026, 2, 20)]["timed_hours"], by_date[date(2026, 2, 21)]["timed_hours"]),
        (1.0, 1.0)))

    # A block outside the month never leaks in -- neither into the aggregate totals (already
    # checked) nor into the day's own "timed"/"untimed" item lists.
    results.append(check("planner_month_cells: a block outside the month never leaks in",
                          by_date[date(2026, 2, 1)]["timed_hours"], 0.0))
    results.append(check(
        "planner_month_cells: a block outside the month contributes no item to any in-month day",
        all(i["text"] != "Should not appear"
            for c in cells for i in c["timed"] + c["untimed"]),
        True))
    return results


def _planned_event_days(blocks):
    """Replicates pages/10_Planner.py's own _planned_event_days -- a {(event_key, date)} set
    read off a planner block's own `from_event_key` + its `start` date. Page-local (not
    kpi_data.py), so it can't be imported here (the page needs a live Streamlit script
    context, same reason test_convert_planner_block_to_entry replicates _log_block_as_entry
    rather than importing it) -- re-implemented verbatim so a change to the real one that
    isn't mirrored here shows up as a drift, not a silent pass."""
    out = set()
    if blocks is None or not len(blocks) or "from_event_key" not in blocks.columns:
        return out
    keys = blocks["from_event_key"].fillna("").astype(str).str.strip()
    if not keys.any():
        return out
    starts = pd.to_datetime(blocks["start"], errors="coerce")
    for key, start in zip(keys, starts):
        if key and pd.notna(start):
            out.add((key, start.normalize().date()))
    return out


def test_planned_event_filter():
    """The Week view's "already planned, drop the row" matching logic -- see from_event_key's
    own comment in PLANNER_BLOCK_COLS and _planned_event_days'/'_unscheduled_items' in
    pages/10_Planner.py."""
    results = []

    # An UNTIMED block's start is normalized to the day it was added for.
    untimed = pd.DataFrame([
        _planner_row("pb_u1", "2026-12-21T00:00:00", "", all_day=True,
                     from_event_key="evt-a@2026-12-21T00:00:00"),
    ], columns=kd.PLANNER_BLOCK_COLS)
    results.append(check(
        "_planned_event_days: an untimed block's own start date is the matching date",
        _planned_event_days(untimed), {("evt-a@2026-12-21T00:00:00", date(2026, 12, 21))}))

    # A TIMED block's start is a real timestamp that same day -- same date, different precision.
    timed = pd.DataFrame([
        _planner_row("pb_t1", "2026-12-23T14:00:00", "2026-12-23T15:00:00", all_day=False,
                     from_event_key="evt-b@2026-12-23T00:00:00"),
    ], columns=kd.PLANNER_BLOCK_COLS)
    results.append(check(
        "_planned_event_days: a timed block's own start date (not its time-of-day) is what "
        "matches",
        _planned_event_days(timed), {("evt-b@2026-12-23T00:00:00", date(2026, 12, 23))}))

    # A block with no from_event_key at all (the ordinary case -- most blocks were never
    # planned from a calendar event) contributes nothing to the set.
    no_key = pd.DataFrame([
        _planner_row("pb_n1", "2026-12-21T00:00:00", "", all_day=True, from_event_key=""),
    ], columns=kd.PLANNER_BLOCK_COLS)
    results.append(check(
        "_planned_event_days: a block with a blank from_event_key contributes nothing",
        _planned_event_days(no_key), set()))

    # A multi-day event shares ONE key across every day it touches (events_in_week's own
    # contract) -- planning work on ONE of those days must only ever produce ONE (key, date)
    # pair, for that day alone, never for the event's other days too.
    multi_day_one_action = pd.DataFrame([
        _planner_row("pb_m1", "2026-12-24T00:00:00", "", all_day=True,
                     from_event_key="evt-ferias@2026-12-23T00:00:00"),
    ], columns=kd.PLANNER_BLOCK_COLS)
    planned = _planned_event_days(multi_day_one_action)
    results.append(check(
        "_planned_event_days: planning one day of a multi-day event only blocks that one day",
        (("evt-ferias@2026-12-23T00:00:00", date(2026, 12, 24)) in planned,
         ("evt-ferias@2026-12-23T00:00:00", date(2026, 12, 23)) in planned,
         ("evt-ferias@2026-12-23T00:00:00", date(2026, 12, 25)) in planned),
        (True, False, False)))

    # An empty planner store (the common first-run case) is a no-op, not an error.
    empty = pd.DataFrame(columns=kd.PLANNER_BLOCK_COLS)
    results.append(check("_planned_event_days: an empty store returns an empty set",
                          _planned_event_days(empty), set()))

    return results


def test_task_markers():
    results = []

    goals_df = pd.DataFrame({
        "Project": ["Active Project", "Finished Project"],
        "_finished": [False, True],
    })
    all_tasks = {
        "Active Project": [
            kd.new_task(level=0, text="Kickoff", start="2026-02-01", due=None),
            kd.new_task(level=0, text="Deliver", start=None, due="2026-02-10"),
        ],
        "Finished Project": [
            kd.new_task(level=0, text="Old task", start="2026-01-01", due="2026-01-05"),
        ],
    }
    all_tasks["Finished Project"][0]["done"] = True
    # Set even though the window below would otherwise catch it -- proving the project-level
    # exclusion wins over a "done" marker just as it already wins over start/due/predicted.
    all_tasks["Finished Project"][0]["done_on"] = "2026-02-01"

    markers = kd.task_markers(all_tasks, goals_df, "2026-02-01", "2026-02-28")
    by_project = {}
    for m in markers:
        by_project.setdefault(m["project"], []).append(m)

    results.append(check(
        "task_markers: a FINISHED project contributes nothing at all -- not its task dates, "
        "not a 'done' marker for its done task (done_on 2026-02-01 is well inside the window), "
        "not its predicted end",
        "Finished Project" in by_project, False))

    kinds = sorted(m["kind"] for m in by_project.get("Active Project", []))
    results.append(check(
        "task_markers: a start-only task yields 'start', a due-only task yields 'due', and "
        "the project's own predicted_end (which lands on that same due date here) yields "
        "'predicted'",
        kinds, ["due", "predicted", "start"]))

    start_marker = next(m for m in by_project["Active Project"] if m["kind"] == "start")
    results.append(check("task_markers: the start marker's date is the task's own start",
                          start_marker["date"], date(2026, 2, 1)))

    # Date-range clip: narrow the window to exclude the due/predicted date (Feb 10).
    narrow = kd.task_markers(all_tasks, goals_df, "2026-02-01", "2026-02-05")
    narrow_kinds = sorted(m["kind"] for m in narrow if m["project"] == "Active Project")
    results.append(check(
        "task_markers: a date outside [first_day, last_day] is dropped",
        narrow_kinds, ["start"]))

    # --- a DONE task: no start/due marker, a 'done' marker instead when done_on is in range ---
    done_tasks = {
        "Done Project": [
            kd.new_task(level=0, text="Draft", start="2026-03-01", due="2026-03-05",
                       done_on="2026-03-04"),
        ],
    }
    done_tasks["Done Project"][0]["done"] = True
    done_goals = pd.DataFrame({"Project": ["Done Project"], "_finished": [False]})
    done_markers = kd.task_markers(done_tasks, done_goals, "2026-03-01", "2026-03-31")
    # This project's own predicted_end ALSO fires here (its only task is done, so predicted_end
    # falls back to that task's due date, 2026-03-05, which lands in this window too) -- that is
    # predicted_end's own pre-existing, unrelated rule, untouched by this prompt's scope fence.
    # Filtering on task_id isolates the per-TASK markers this change is actually about.
    results.append(check(
        "task_markers: a done task yields no 'start'/'due' marker from the task, only 'done' "
        "(a separate 'predicted' marker is the project's own unrelated predicted_end fact)",
        sorted(m["kind"] for m in done_markers if m["task_id"]), ["done"]))
    done_marker = next(m for m in done_markers if m["task_id"])
    results.append(check(
        "task_markers: the 'done' marker's date is the task's own done_on, not its due date",
        done_marker["date"], date(2026, 3, 4)))
    results.append(check(
        "task_markers: the 'done' marker carries the task text, like start/due do",
        done_marker["text"], "Draft"))

    # A window excluding BOTH done_on (Mar 4) and the due date predicted_end would otherwise
    # fall back to (Mar 5) yields nothing at all -- isolates the done_on filtering itself from
    # predicted_end's own separate, unrelated fallback.
    narrow_done = kd.task_markers(done_tasks, done_goals, "2026-03-10", "2026-03-20")
    results.append(check(
        "task_markers: a done task outside the window yields no marker of any kind",
        narrow_done, []))

    # A task marked done before done_on existed (None, same as new_task's own default) yields
    # no 'done' marker (and no 'start'/'due' either) -- the same 'no record, no guess' stance
    # task_done_on_date itself takes, rather than falling back to its due date. The project
    # still gets its own 'predicted' marker here, UNCHANGED and untouched by this prompt's
    # scope fence: predicted_end's pre-existing "every task done -> fall back to the latest
    # planned date overall" rule (see that function) fires regardless of done_on, since it
    # reads each task's own due date, not this new field.
    legacy_done = {"Legacy Project": [kd.new_task(level=0, text="Old done", due="2026-03-04")]}
    legacy_done["Legacy Project"][0]["done"] = True
    legacy_goals = pd.DataFrame({"Project": ["Legacy Project"], "_finished": [False]})
    legacy_markers = kd.task_markers(legacy_done, legacy_goals, "2026-03-01", "2026-03-31")
    results.append(check(
        "task_markers: a done task with no recorded done_on yields no 'start'/'due'/'done' "
        "marker of its own",
        [m["kind"] for m in legacy_markers if m["task_id"]], []))
    results.append(check(
        "task_markers: the project's own predicted_end marker still fires -- that fallback is "
        "unchanged and belongs to predicted_end, not to this done_on handling",
        [m["kind"] for m in legacy_markers], ["predicted"]))

    return results


def test_project_tasks_for():
    results = []

    goals_df = pd.DataFrame({
        "Project": ["Active Project", "Finished Project"],
        "_finished": [False, True],
    })
    all_tasks = {
        "Active Project": [
            kd.new_task(level=0, text="Todo 1"),
            kd.new_task(level=0, text="Todo 2"),
        ],
        "Finished Project": [kd.new_task(level=0, text="Old task")],
    }
    all_tasks["Active Project"][1]["done"] = True

    results.append(check("project_tasks_for: a blank tag returns nothing",
                          kd.project_tasks_for(all_tasks, goals_df, ""), []))
    results.append(check(
        "project_tasks_for: a tag that isn't in the ratings sheet returns nothing",
        kd.project_tasks_for(all_tasks, goals_df, "Nobody Rated This"), []))
    results.append(check(
        "project_tasks_for: a FINISHED project returns nothing, even though it has an "
        "undone task of its own",
        kd.project_tasks_for(all_tasks, goals_df, "Finished Project"), []))

    real = kd.project_tasks_for(all_tasks, goals_df, "Active Project")
    results.append(check(
        "project_tasks_for: a real, unfinished project returns only its UNFINISHED tasks, "
        "as (id, text) pairs",
        [text for _, text in real], ["Todo 1"]))

    return results


# --- code-review pass over the colour/planner round: four more page-local findings ------------

def _missed_tasks(all_tasks, goals_df, today=None):
    """Replicates pages/10_Planner.py's own _render_missed_tasks filtering (post-fix) -- a
    page-local function that can't be imported here (it needs a live Streamlit script context,
    same reason test_convert_planner_block_to_entry replicates _log_block_as_entry rather than
    importing it): re-implemented verbatim so a change to the real one that isn't mirrored here
    shows up as a drift, not a silent pass.

    The finding this fixes: the real function took `goals_df` as a parameter and never used
    it, so kd.task_schedule's own two buckets (which have no finished-project exclusion of
    their own) left a closed project's unticked dated tasks nagging here FOREVER -- the same
    `_finished` column/set construction kd.task_markers already uses closes that gap."""
    finished = set()
    if goals_df is not None and "Project" in getattr(goals_df, "columns", []) \
            and "_finished" in getattr(goals_df, "columns", []):
        finished = {str(p).strip() for p, f in zip(goals_df["Project"], goals_df["_finished"]) if f}
    upcoming, overdue = kd.task_schedule(all_tasks, today=today)
    due_today = [e for e in upcoming if e["days"] == 0]
    return [e for e in (overdue + due_today) if e["project"] not in finished]


def test_missed_tasks_excludes_finished_projects():
    results = []
    today = pd.Timestamp("2026-12-23")
    goals_df = pd.DataFrame({
        "Project": ["Active Project", "Finished Project"],
        "_finished": [False, True],
    })
    all_tasks = {
        "Active Project": [
            kd.new_task(level=0, text="Still open", due="2026-12-20"),  # overdue
            kd.new_task(level=0, text="Due today", due="2026-12-23"),  # due today
        ],
        "Finished Project": [
            kd.new_task(level=0, text="Old task", due="2026-12-01"),  # overdue too
        ],
    }
    missed = _missed_tasks(all_tasks, goals_df, today=today)
    results.append(check(
        "_missed_tasks: a finished project's overdue task never appears, even though it IS "
        "overdue by task_schedule's own date math",
        any(e["project"] == "Finished Project" for e in missed), False))
    results.append(check(
        "_missed_tasks: an active project's overdue AND due-today tasks both still appear",
        sorted(e["text"] for e in missed if e["project"] == "Active Project"),
        ["Due today", "Still open"]))
    # task_schedule itself -- what _missed_tasks is built on -- does NOT do this exclusion,
    # confirming the gap this fix closes lives in the page, not the data layer.
    _, all_overdue = kd.task_schedule(all_tasks, today=today)
    results.append(check(
        "_missed_tasks: kd.task_schedule itself has no finished-project exclusion of its own "
        "(the gap closed here is page-local, not in task_schedule)",
        any(e["project"] == "Finished Project" for e in all_overdue), True))
    # No goals_df at all (defensive, matches the real function's None-tolerant guard) --
    # nothing is excluded rather than raising.
    no_goals = _missed_tasks(all_tasks, None, today=today)
    results.append(check(
        "_missed_tasks: with no goals_df at all, nothing is excluded",
        any(e["project"] == "Finished Project" for e in no_goals), True))
    return results


def _resolve_from_event_key(parked, current_description):
    """Replicates render_week_add_form's own from_event_key resolution at "➕ Add" time
    (pages/10_Planner.py, post-fix): a parked {"key", "desc"} dict -- _consume_plan_prefill's
    own snapshot of the description a "📌 Plan work on this" click just set -- is honoured only
    if the CURRENT description still reads exactly that. Editing the description since (to
    describe something else, or clearing it) is the signal the form moved on to something
    unrelated, so a later, unrelated Add through the same form gets no from_event_key even
    though one is still sitting parked. The finding this fixes: the pre-fix code read
    (and popped) the parked key unconditionally, so an abandoned click leaked its event's key
    onto whatever was added next through the same form, however unrelated."""
    if parked and current_description == parked.get("desc"):
        return parked.get("key", "") or ""
    return ""


def test_resolve_from_event_key():
    results = []
    parked = {"key": "evt-a@2026-12-21T00:00:00", "desc": "Event A"}
    results.append(check(
        "_resolve_from_event_key: description unchanged since the click -> the parked key "
        "is used",
        _resolve_from_event_key(parked, "Event A"), "evt-a@2026-12-21T00:00:00"))
    results.append(check(
        "_resolve_from_event_key: description edited since parking -> treated as an unrelated "
        "add, no key attached even though one is still parked (the finding)",
        _resolve_from_event_key(parked, "Something else entirely"), ""))
    results.append(check(
        "_resolve_from_event_key: nothing parked at all -> blank",
        _resolve_from_event_key(None, "anything"), ""))
    # Replace, not accumulate: a second event's own prefill simply overwrites the parked dict
    # (a plain assignment in _consume_plan_prefill, not tested here directly since that
    # function needs a live st.session_state -- confirmed instead via a real AppTest session
    # against an isolated copy: clicking event A then event B before Adding leaves ONLY B's key
    # parked, never both).
    replaced = {"key": "evt-b@2026-12-22T00:00:00", "desc": "Event B"}
    results.append(check(
        "_resolve_from_event_key: a freshly-replaced parked dict resolves to the NEW event's "
        "own key once its own description matches",
        _resolve_from_event_key(replaced, "Event B"), "evt-b@2026-12-22T00:00:00"))
    return results


def test_week_add_from_event_key_survives_a_failed_save():
    """Replicates render_week_add_form's own write order at "➕ Add" time, post-fix (the exact
    kd calls in the exact order, since the handler itself is page-local and can't be imported
    here -- same reason test_convert_planner_block_to_entry exists): the parked from_event_key
    must be POPPED only once kd.save_planner_blocks has actually succeeded, in save_blocks'
    own new on_success callback, never before. The finding this fixes: the pre-fix code popped
    it unconditionally BEFORE the save, so a PermissionError (planner_blocks.csv open elsewhere)
    lost it outright -- the retried Add then wrote a block with no from_event_key at all, and
    the calendar event it came from never left "Unscheduled this week" again."""
    results = []
    with tempfile.TemporaryDirectory() as tmp:
        old_planner = kd.PLANNER_PATH
        kd.PLANNER_PATH = Path(tmp) / "planner_blocks.csv"
        try:
            kd.save_planner_blocks(pd.DataFrame(columns=kd.PLANNER_BLOCK_COLS))
            parked = {"key": "evt-a@2026-12-21T00:00:00", "desc": "Event A"}

            def do_add(description, save_fn):
                current = kd.load_planner_blocks()
                from_event_key = _resolve_from_event_key(parked, description)
                updated = kd.add_planner_block(
                    current, "2026-12-21T09:00:00", "2026-12-21T10:00:00",
                    from_event_key=from_event_key, description=description)
                save_fn(updated)
                return from_event_key

            # First attempt: the write itself fails. The real page's save_blocks catches
            # PermissionError and returns WITHOUT running on_success, so `parked` must stay
            # exactly as it was -- it is a PLAIN dict here, so nothing pops it unless something
            # explicitly does; the real bug was popping it unconditionally BEFORE this point.
            def flaky_save(df):
                raise PermissionError("simulated: locked elsewhere")

            try:
                do_add("Event A", flaky_save)
            except PermissionError:
                pass
            results.append(check(
                "finding 4: the parked key is untouched after a failed save attempt",
                parked, {"key": "evt-a@2026-12-21T00:00:00", "desc": "Event A"}))
            results.append(check(
                "finding 4: nothing was actually written by the failed attempt",
                len(kd.load_planner_blocks()), 0))

            # Retry: same parked dict, same description, this time the save succeeds.
            fek = do_add("Event A", kd.save_planner_blocks)
            results.append(check(
                "finding 4: the retried, successful add carries the SAME event key the first "
                "(failed) attempt would have used -- nothing was lost by the failure",
                fek, "evt-a@2026-12-21T00:00:00"))
            written = kd.load_planner_blocks()
            results.append(check(
                "finding 4: the written block's own from_event_key matches",
                written.iloc[0]["from_event_key"], "evt-a@2026-12-21T00:00:00"))
        finally:
            kd.PLANNER_PATH = old_planner
    return results


def _timed_item_starts_here_replica(blocks, item_id, selected_day):
    """Replicates pages/10_Planner.py's own _timed_item_starts_here, post-fix: reads a block's
    own start through kd._parse_stamps over the SAME blocks[~blocks["all_day"]] subset
    planner_month_cells itself uses, rather than a bare pd.Timestamp() on a single string
    pulled out with .loc[...] -- the two must never disagree about which day a block's chip
    belongs to. Page-local, so replicated rather than imported (same reason as every other
    page-local replica in this file)."""
    timed_rows = blocks.loc[~blocks["all_day"]]
    starts = kd._parse_stamps(timed_rows, "start")
    pos = timed_rows.index[timed_rows["id"] == item_id]
    if len(pos) == 0:
        return False
    start = starts.loc[pos[0]]
    return pd.notna(start) and start.normalize().date() == selected_day


def test_timed_item_starts_here_agrees_with_the_grid():
    """The finding this fixes: a hand-edited non-ISO start used to be read by
    _timed_item_starts_here/render_scheduled_item via a bare pd.Timestamp() on the raw string
    pulled out of `blocks` -- which can silently DISAGREE with planner_month_cells' own
    tolerant parse (kd._parse_stamps) for a genuinely ambiguous date: the grid reads non-ISO
    text day-first, a bare scalar pd.Timestamp() month-first. Confirmed here: a column of ["21/12/2026 09:00", "03/04/2026 09:00"]
    parses the second row as 2026-04-03 in batch (what the grid draws) and 2026-03-04 as a bare
    scalar (what the pre-fix panel read) -- this pins that exact divergence and confirms the
    fixed, _parse_stamps-routed logic agrees with the grid instead."""
    results = []
    blocks = pd.DataFrame([
        _planner_row("pb_ref", "21/12/2026 09:00", "21/12/2026 10:00", all_day=False),
        _planner_row("pb_amb", "03/04/2026 09:00", "03/04/2026 10:00", all_day=False),
    ], columns=kd.PLANNER_BLOCK_COLS)

    # The data layer's own placement for the ambiguous block: April 3 (day-first), not March 4.
    cells = kd.planner_month_cells(blocks, "2026-04-01")
    april_cell = next(c for c in cells if c["date"] == date(2026, 4, 3))
    results.append(check(
        "planner_month_cells: the ambiguous block lands on April 3, not March 4",
        [i["id"] for i in april_cell["timed"]], ["pb_amb"]))

    results.append(check(
        "_timed_item_starts_here (fixed): agrees with the grid -- True on April 3",
        _timed_item_starts_here_replica(blocks, "pb_amb", date(2026, 4, 3)), True))
    results.append(check(
        "_timed_item_starts_here (fixed): and NOT on March 4, the day a bare pd.Timestamp() "
        "would have placed it",
        _timed_item_starts_here_replica(blocks, "pb_amb", date(2026, 3, 4)), False))

    # Pin the divergence itself, so a future pandas upgrade that changes this default
    # behaviour shows up as a loud test failure here rather than a silently different bug.
    bare = pd.Timestamp(blocks.loc[blocks["id"] == "pb_amb", "start"].iloc[0])
    results.append(check(
        "the divergence this fix closes: a bare pd.Timestamp() on the identical raw string "
        "reads a DIFFERENT day (month-first default) than the grid's own parse",
        bare.normalize().date(), date(2026, 3, 4)))

    results.append(check(
        "_timed_item_starts_here (fixed): an id not found in blocks reads as 'not here', not "
        "a crash",
        _timed_item_starts_here_replica(blocks, "pb_missing", date(2026, 4, 3)), False))
    return results


# --- Special Projects data layer: task store, ratings sheet, and their charts -------------
# Everything that reads or writes a file runs inside a _Sandbox, so no path constant is patched
# by hand. Entering one purges the app's modules from sys.modules, so these run LAST in main().

class _Sandbox:
    """A temporary copy of Dashboard/ next to an EMPTY Data/, deleted on exit.

    A copy because kd.DATA_DIR is derived from kpi_data.py's own location. LOCALAPPDATA is
    redirected before anything is imported, because kpi_activity and kpi_calendar fix their
    paths at import time, and the calendar is stubbed, so a page can't reach a real one."""

    def __enter__(self):
        self.path = Path(tempfile.mkdtemp(prefix="kpi_sb_")).resolve()
        self.dashboard = self.path / "Dashboard"
        shutil.copytree(Path(__file__).resolve().parent, self.dashboard,
                        ignore=shutil.ignore_patterns("__pycache__", "*.pyc"))
        (self.path / "Data").mkdir()
        self._saved_env = os.environ.get("LOCALAPPDATA")
        self._saved_syspath = list(sys.path)
        os.environ["LOCALAPPDATA"] = str(self.path / "localappdata")
        self._purge()
        sys.path.insert(0, str(self.dashboard))
        return self

    @staticmethod
    def _purge():
        for name in [n for n in sys.modules if n.startswith(("kpi_", "export_snapshot"))]:
            del sys.modules[name]

    def imports(self, *names):
        """Import app modules from the copy, failing if any came from anywhere else."""
        importlib.import_module("kpi_calendar").load_calendar = lambda url=None: {
            "ics": "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR\r\n",
            "fetched_at": datetime.now(), "stale": False, "error": None}
        mods = [importlib.import_module(name) for name in names]
        for mod in mods:
            if self.path not in Path(mod.__file__).resolve().parents:
                raise RuntimeError(f"{mod.__name__} loaded from {mod.__file__}, not the sandbox")
        return mods[0] if len(mods) == 1 else tuple(mods)

    def __exit__(self, *exc):
        if self._saved_env is None:
            os.environ.pop("LOCALAPPDATA", None)
        else:
            os.environ["LOCALAPPDATA"] = self._saved_env
        sys.path[:] = self._saved_syspath
        self._purge()
        # A copy made from a synced folder can carry its read-only flag, which blocks deletion.
        for folder, _, _ in os.walk(self.path):
            os.chmod(folder, stat.S_IRWXU)
        shutil.rmtree(self.path, ignore_errors=True)
        return False


@contextmanager
def _sandboxed_kd():
    with _Sandbox() as sb:
        yield sb.imports("kpi_data")


def _task(text="t", **fields):
    return {**kd.new_task(text=text), **fields}


def _rating_row(project, **fields):
    row = {"Goal": "01 - goal", "Project": project, "Type": "", "Field": "", "Description": "",
           "Advantages": "", "Limitations": "", "Future gain": "", "Development": 3,
           "Impact": 3, "Maintenance": 1, "Visibility": 1, "Completed": "",
           "Last Updated": "", "Status": "", "Delivered": False, "Delivered to": "",
           "Why deprecated": "", "Active": True, "Years": ""}
    row.update(fields)
    return row


def test_normalize_task_keys():
    results = []
    out = kd._normalize_task_keys({"Alpha ": [_task("stranded")], "Alpha": [_task("current")],
                                   "Beta": [], "  ": []})
    results.append(check("_normalize_task_keys: whitespace variants fold into one stripped key",
                          list(out), ["Alpha"]))
    # Order within the merged list is deliberately not pinned.
    results.append(check("_normalize_task_keys: the fold keeps both sides' tasks",
                          sorted(t["text"] for t in out["Alpha"]), ["current", "stranded"]))
    out = kd._normalize_task_keys({"A": [_task("")], "A ": [_task("real")]})
    results.append(check("_normalize_task_keys: a merge drops the blank placeholder rows",
                          [t["text"] for t in out["A"]], ["real"]))
    out = kd._normalize_task_keys({"A": [_task("")]})
    results.append(check("_normalize_task_keys: a lone blank row (no merge) is kept -- it's "
                          "the row just added by 'Add task'", len(out["A"]), 1))
    results.append(check("_normalize_task_keys: an empty checklist is dropped",
                          kd._normalize_task_keys({"Empty": []}), {}))
    return results


def test_task_store_and_excel_mirror():
    results = []
    with _sandboxed_kd() as k:
        results.append(check("load_project_tasks: no file yet -> {}", k.load_project_tasks(), {}))
        results.append(check("sync_tasks_excel: no JSON yet -> nothing to mirror",
                              (k.sync_tasks_excel(), k.TASKS_XLSX_PATH.exists()), (None, False)))

        warning = k.save_project_tasks({"A ": [_task("first")], "Gone": []})
        stored = json.loads(k.TASKS_PATH.read_text(encoding="utf-8"))
        results.append(check("save_project_tasks: JSON is written with normalised keys and no "
                              "empty lists", (warning, list(stored)), (None, ["A"])))
        results.append(check("save_project_tasks: a missing mirror is created on the first save",
                              k.TASKS_XLSX_PATH.exists(), True))

        def mirror_tasks():
            wb = openpyxl.load_workbook(k.TASKS_XLSX_PATH)
            return [ws.cell(2, 1).value for ws in wb.worksheets]

        def age_mirror(seconds):
            t = k.TASKS_PATH.stat().st_mtime - seconds
            os.utime(k.TASKS_XLSX_PATH, (t, t))

        age_mirror(k.TASKS_MIRROR_MAX_LAG - 60)
        k.TASKS_PATH.write_text(json.dumps({"A": [_task("second")]}), encoding="utf-8")
        age_mirror(k.TASKS_MIRROR_MAX_LAG - 60)
        k.sync_tasks_excel(max_lag=k.TASKS_MIRROR_MAX_LAG)
        results.append(check("sync_tasks_excel: within max_lag the mirror is left stale",
                              mirror_tasks(), ["first"]))
        k.save_project_tasks({"A": [_task("third")]})
        results.append(check("save_project_tasks: within TASKS_MIRROR_MAX_LAG the save is "
                              "throttled, the mirror not rewritten", mirror_tasks(), ["first"]))
        age_mirror(k.TASKS_MIRROR_MAX_LAG + 60)
        k.sync_tasks_excel(max_lag=k.TASKS_MIRROR_MAX_LAG)
        results.append(check("sync_tasks_excel: past max_lag the mirror catches up from the JSON",
                              mirror_tasks(), ["third"]))

        # A read-only workbook makes the real openpyxl save raise PermissionError, the same
        # exception Excel/OneDrive holding the file open produces.
        age_mirror(k.TASKS_MIRROR_MAX_LAG + 60)
        os.chmod(k.TASKS_XLSX_PATH, stat.S_IREAD)
        try:
            warning = k.save_project_tasks({"A": [_task("fourth")]})
        finally:
            os.chmod(k.TASKS_XLSX_PATH, stat.S_IWRITE | stat.S_IREAD)
        results.append(check("save_project_tasks: a locked mirror returns a warning naming the "
                              "workbook", k.TASKS_XLSX_PATH.name in (warning or ""), True))
        results.append(check("save_project_tasks: a locked mirror never loses the JSON edit",
                              k.load_project_tasks()["A"][0]["text"], "fourth"))
        k.sync_tasks_excel()
        results.append(check("sync_tasks_excel: max_lag=0 catches up once the lock is gone",
                              mirror_tasks(), ["fourth"]))
    return results


def test_rename_project_tasks():
    results = []
    with _sandboxed_kd() as k:
        k.save_project_tasks({"Old": [_task("moved")], "Taken": [_task("already there")]})
        k.rename_project_tasks(" Old ", "New ")
        stored = k.load_project_tasks()
        results.append(check("rename_project_tasks: tasks follow the stripped new name",
                              (sorted(stored), stored["New"][0]["text"]),
                              (["New", "Taken"], "moved")))
        k.rename_project_tasks("New", "Taken")
        results.append(check("rename_project_tasks: onto an existing checklist appends, never "
                              "overwrites",
                              [t["text"] for t in k.load_project_tasks()["Taken"]],
                              ["already there", "moved"]))
        before = k.TASKS_PATH.read_bytes()
        noops = [k.rename_project_tasks("Taken", " Taken "), k.rename_project_tasks("Taken", "  "),
                 k.rename_project_tasks("Nobody", "Somebody")]
        results.append(check("rename_project_tasks: same name / blank name / unknown old name "
                              "are all no-ops",
                              (noops, k.TASKS_PATH.read_bytes() == before),
                              ([None, None, None], True)))
    return results


def test_json_stores_refuse_an_unreadable_file():
    """An unreadable store must never read as an empty one: the next save would write that
    emptiness, plus the new edit, over the real file."""
    results = []
    with _sandboxed_kd() as k:
        no_tags = {kind: [] for kind in k._TAG_KINDS}
        no_cv = {"meta": {}, **{section: [] for section in k.CV_SECTIONS}}
        card = {"2026-2027": [{"title": "t", "value": "1", "color": "#000000",
                               "description": "d"}]}
        note = {"A": {"2026-01-05": {"note": "n", "forgive_working": True,
                                     "forgive_total": False}}}
        contact = {"A": [{"date": "2026-01-05", "note": "n"}]}
        # name, loader, path, what a missing file reads as, save, what to save and read back
        stores = [
            ("custom_tags", k.load_custom_tags, k.CUSTOM_TAGS_PATH, no_tags,
             lambda v: k.add_custom_tags(projects=v["projects"]), {**no_tags, "projects": ["A"]}),
            ("project_tasks", k.load_project_tasks, k.TASKS_PATH, {},
             k.save_project_tasks, {"A": [_task("t")]}),
            ("beyond_projects", k.load_beyond_projects, k.BEYOND_PATH, k._BEYOND_SEED,
             k.save_beyond_projects, card),
            ("publications", k.load_publications, k.PUBLICATIONS_PATH, k._PUBLICATIONS_SEED,
             k.save_publications, {"2026-2027": [{"title": "t"}]}),
            ("cv", k.load_cv, k.CV_PATH, no_cv,
             lambda v: k.save_cv(v, stamp_today=False), {**no_cv, "awards": [{"award": "a"}]}),
            ("cv_outputs", k.load_cv_outputs, k.CV_OUTPUTS_PATH, {},
             k.save_cv_outputs, {"2026-2027": [{"title": "t"}]}),
            ("pause_notes", k.load_pause_notes, k.PAUSE_NOTES_PATH, {},
             k.save_pause_notes, note),
            ("contact_log", k.load_contact_log, k.CONTACT_LOG_PATH, {},
             k.save_contact_log, contact),
        ]

        def raised(call):
            try:
                call()
            except OSError as exc:
                return str(exc)
            return ""

        for name, load, path, missing, save, value in stores:
            results.append(check(f"{name}: no file yet reads as empty or seeded", load(), missing))
            save(value)
            results.append(check(f"{name}: a save reads back, leaving no temp file",
                                  (load(), list(path.parent.glob("*.tmp"))), (value, [])))
            for label, content in (("cut-off JSON", b'{"A": '), ("an empty file", b""),
                                   ("a list", b"[]"), ("not UTF-8", b'{"A": "\xff"}')):
                path.write_bytes(content)
                message = raised(load)
                results.append(check(f"{name}: {label} raises, naming the file, and is left "
                                      "as it was",
                                      (path.name in message, path.read_bytes() == content),
                                      (True, True)))
            path.write_text(json.dumps(value), encoding="utf-8-sig")
            results.append(check(f"{name}: a file saved with a BOM still reads", load(), value))

        k.CUSTOM_TAGS_PATH.write_bytes(b"{")
        results.append(check("add_custom_tags: unreadable tags raise and nothing is written",
                              (bool(raised(lambda: k.add_custom_tags(projects=["B"]))),
                               k.CUSTOM_TAGS_PATH.read_bytes()), (True, b"{")))
        k.TASKS_PATH.write_bytes(b"{")
        k.TASKS_XLSX_PATH.unlink(missing_ok=True)
        results.append(check("sync_tasks_excel: unreadable tasks raise, no empty mirror written",
                              (bool(raised(k.sync_tasks_excel)), k.TASKS_XLSX_PATH.exists()),
                              (True, False)))
        results.append(check("rename_project_tasks: unreadable tasks raise and are left as they "
                              "were",
                              (bool(raised(lambda: k.rename_project_tasks("A", "B"))),
                               k.TASKS_PATH.read_bytes()), (True, b"{")))
        k.PAUSE_NOTES_PATH.write_text(json.dumps(
            {"A": {"w1": "old note", "w2": {"note": "n", "forgive": True}}}), encoding="utf-8")
        results.append(check("load_pause_notes: both older formats are still read",
                              k.load_pause_notes(), {"A": {
                                  "w1": {"note": "old note", "forgive_working": False,
                                         "forgive_total": False},
                                  "w2": {"note": "n", "forgive_working": True,
                                         "forgive_total": True}}}))
    return results


def test_task_date_helpers():
    results = []
    both = _task(start="2026-01-02", due="2026-01-05", done_on="2026-01-06")
    results.append(check("task_span: (start, finish) as dates", kd.task_span(both),
                          (date(2026, 1, 2), date(2026, 1, 5))))
    results.append(check("task_span: unset and unparseable both read as None",
                          kd.task_span(_task(start="not a date")), (None, None)))
    results.append(check("task_done_on_date: the stamped date", kd.task_done_on_date(both),
                          date(2026, 1, 6)))
    results.append(check("task_done_on_date: a task done before the field existed -> None",
                          kd.task_done_on_date({"done": True}), None))
    results.append(check(
        "task_dates_inconsistent: only start after finish counts (not same day, not one-sided)",
        [kd.task_dates_inconsistent(_task(start=s, due=d)) for s, d in (
            ("2026-01-05", "2026-01-02"), ("2026-01-02", "2026-01-02"),
            ("2026-01-05", None), (None, "2026-01-02"))],
        [True, False, False, False]))
    return results


def test_task_schedule_cutoffs():
    results = []
    today = pd.Timestamp("2026-06-10")
    tasks = {"P": [_task("today", due="2026-06-10"), _task("edge", due="2026-06-17"),
                   _task("beyond", due="2026-06-18"), _task("long overdue", due="2025-01-01"),
                   _task("done upcoming", due="2026-06-11", done=True),
                   _task("done late", due="2026-06-01", done=True),
                   _task("start only", start="2026-06-11"), _task("undated")]}
    upcoming, overdue = kd.task_schedule(tasks, today=today, within_days=7)
    results.append(check("task_schedule: within_days is inclusive; done, undated and "
                          "start-only tasks are left out",
                          [e["text"] for e in upcoming], ["today", "edge"]))
    results.append(check("task_schedule: within_days never caps the overdue list",
                          [e["text"] for e in overdue], ["long overdue"]))
    return results


def test_predicted_end_fallback_order():
    results = []
    done_late = _task(due="2026-12-01", done=True)
    results.append(check(
        "predicted_end: the latest NOT-DONE due date wins over a later done one",
        kd.predicted_end([done_late, _task(due="2026-03-01"), _task(due="2026-05-01")]),
        date(2026, 5, 1)))
    results.append(check(
        "predicted_end: no pending task is dated -> latest due overall",
        kd.predicted_end([done_late, _task(due="2026-02-01", done=True), _task()]),
        date(2026, 12, 1)))
    results.append(check("predicted_end: no due date anywhere (start-only counts as none) -> None",
                          kd.predicted_end([_task(start="2026-01-01"), _task()]), None))
    results.append(check("predicted_end: no tasks -> None", kd.predicted_end([]), None))
    return results


def test_export_tasks_to_excel():
    results = []
    with _sandboxed_kd() as k:
        long_name = "x" * 40
        k.export_tasks_to_excel({
            "A/B": [_task("parent", start="2026-01-01", due="2026-01-02",
                          done=True, done_on="2026-01-03"), _task("child", level=1)],
            "a-b": [_task()], long_name + "1": [_task()], long_name + "2": [_task()],
            "[]:*?/\\": [_task()], "   ": [_task()],
        })
        wb = openpyxl.load_workbook(k.TASKS_XLSX_PATH)
        results.append(check(
            "export_tasks_to_excel: one sheet per project; invalid chars replaced, 31-char "
            "cap, case-insensitive collisions suffixed, blank name -> 'Project'",
            wb.sheetnames,
            ["A-B", "a-b (2)", "x" * 31, "x" * 27 + " (2)", "-------", "Project"]))
        rows = [list(r) for r in wb["A-B"].iter_rows(min_row=2, values_only=True)]
        results.append(check(
            "export_tasks_to_excel: nesting indent, level, done flag and all three dates",
            [[v or "" if i > 2 else v for i, v in enumerate(r)] for r in rows],
            [["parent", 0, "Yes", "2026-01-01", "2026-01-02", "2026-01-03"],
             ["    child", 1, "No", "", "", ""]]))
        k.export_tasks_to_excel({})
        results.append(check("export_tasks_to_excel: nothing to export still writes a valid book",
                              openpyxl.load_workbook(k.TASKS_XLSX_PATH).sheetnames,
                              ["No projects yet"]))
    return results


def test_save_goals():
    results = []
    with _sandboxed_kd() as k:
        frame = pd.DataFrame([
            _rating_row(" A ", Development=None, Impact=0, Maintenance="x", Visibility="4",
                        Completed=pd.Timestamp("2026-03-01 14:30"),
                        **{"Last Updated": "15 April 2026"}),
            _rating_row("B", Completed=date(2026, 4, 2)),
            _rating_row("C", Completed="", **{"Last Updated": None}),
            _rating_row("  "), _rating_row(None), _rating_row(float("nan")),
        ])
        frame["_x"] = 1.0
        k.save_goals(frame)
        out = pd.read_excel(k.GOALS_PATH, sheet_name="Special Projects Ratings").fillna("")
        results.append(check("save_goals: nameless rows dropped, names stripped",
                              list(out["Project"]), ["A", "B", "C"]))
        results.append(check("save_goals: blank / zero / non-numeric ratings clamp up to 1",
                              [int(out.loc[0, c]) for c in k.GOALS_RATING_COLS], [1, 1, 1, 4]))
        results.append(check("save_goals: Completed written as plain ISO text or blank",
                              list(out["Completed"]), ["2026-03-01", "2026-04-02", ""]))
        results.append(check("save_goals: Last Updated normalised the same way",
                              list(out["Last Updated"]), ["2026-04-15", "", ""]))
        results.append(check("save_goals: derived columns never reach the sheet",
                              list(out.columns), k.GOALS_EDIT_COLS))

        # Mixed formats in one column, in both orders: neither may decide how the other reads.
        for label, typed, expected in (
            ("ISO first", ["2026-03-01", "15/04/2026", "03/04/2026", "not a date"],
             ["2026-03-01", "2026-04-15", "2026-04-03", "not a date"]),
            ("day-first first", ["15/04/2026", "2026-03-01", " 2026-05-02", "1 June 2026"],
             ["2026-04-15", "2026-03-01", "2026-05-02", "2026-06-01"]),
        ):
            frame = pd.DataFrame([
                _rating_row(name, Completed=value, **{"Last Updated": value})
                for name, value in zip("ABCD", typed)
            ])
            k.save_goals(frame)
            out = pd.read_excel(k.GOALS_PATH, sheet_name="Special Projects Ratings").fillna("")
            results.append(check(f"save_goals: mixed date formats, {label}",
                                  [list(out["Completed"]), list(out["Last Updated"])],
                                  [expected, expected]))
            # The same text typed into the sheet by hand, read back without a save in between.
            frame.to_excel(k.GOALS_PATH, sheet_name="Special Projects Ratings", index=False)
            goals = k.load_goals()
            results.append(check(f"load_goals: mixed date formats, {label}",
                                  [list(goals["Completed"]), list(goals["Last Updated"])],
                                  [expected, expected]))

        # Stars run 1-5: a 9 would put its bubble off the chart's axis. Both directions, on
        # the way out and for a sheet already edited by hand.
        typed = pd.DataFrame([_rating_row("A", Development=9, Impact=-3, Maintenance=5,
                                          Visibility=1)])
        k.save_goals(typed)
        out = pd.read_excel(k.GOALS_PATH, sheet_name="Special Projects Ratings")
        results.append(check("save_goals: ratings clamp to 1-5 at both ends",
                              [int(out.loc[0, c]) for c in k.GOALS_RATING_COLS], [5, 1, 5, 1]))
        typed.to_excel(k.GOALS_PATH, sheet_name="Special Projects Ratings", index=False)
        goals = k.load_goals()
        results.append(check("load_goals: ratings clamp to 1-5 at both ends",
                              [int(goals.loc[0, c]) for c in k.GOALS_RATING_COLS], [5, 1, 5, 1]))
    return results


def test_stored_stamps_not_in_iso():
    """A hand-edited or Excel-rewritten row next to ISO ones: kept, and read day-first."""
    results = []
    with _sandboxed_kd() as k:
        rows = [dict.fromkeys(k.TIME_ENTRY_COLS, "") for _ in range(3)]
        rows[0].update(id="iso", start="2026-03-01T09:00:00", end="2026-03-01T10:00:00")
        rows[1].update(id="ambiguous", start="03/04/2026 10:00", end="03/04/2026 11:30")
        rows[2].update(id="running", start="15/04/2026 09:00")
        k.save_time_entries(pd.DataFrame(rows))
        loaded = k.load_time_entries()
        results.append(check("load_time_entries: non-ISO rows are kept, not dropped",
                              list(loaded["id"]), ["iso", "ambiguous", "running"]))
        results.append(check("load_time_entries: and read day-first",
                              list(loaded["start_dt"].dt.strftime("%Y-%m-%d %H:%M")),
                              ["2026-03-01 09:00", "2026-04-03 10:00", "2026-04-15 09:00"]))
        results.append(check("load_time_entries: hours of a non-ISO row",
                              list(loaded["hours"]), [1.0, 1.5, 0.0]))
        k.save_time_entries(loaded)
        results.append(check("save_time_entries: every row survives a load/save round trip",
                              list(k.load_time_entries()["id"]),
                              ["iso", "ambiguous", "running"]))
        stopped = k.stop_entry(loaded, pd.Timestamp("2026-04-15 12:00"))
        results.append(check("stop_entry: a day-first start is not mistaken for a later one",
                              stopped.loc[stopped["id"] == "running", "end"].iloc[0],
                              "2026-04-15T12:00:00"))

        # Starts nothing can read: left out of the frame, never out of the file.
        rows = [dict.fromkeys(k.TIME_ENTRY_COLS, "") for _ in range(6)]
        rows[0].update(id="good", start="2026-03-01T09:00:00", end="2026-03-01T10:00:00")
        rows[1].update(id="no-such-day", start="31/02/2026 10:00", description="NA")
        rows[2].update(id="words", start="soon", end="later")
        rows[3].update(id="no-start", notes="typed by hand")
        rows[4].update(id="utc", start="2026-03-02T09:00:00Z")
        pd.DataFrame(rows).to_csv(k.TIME_ENTRIES_PATH, sep=";", index=False,
                                  encoding="utf-8-sig")  # rows[5] is an entirely blank line
        loaded = k.load_time_entries()
        results.append(check("load_time_entries: unreadable starts are left out, a timezone "
                              "suffix is not one of them",
                              list(loaded["id"]), ["good", "utc"]))
        results.append(check("load_time_entries: and the frame still does date arithmetic",
                              pd.api.types.is_datetime64_dtype(loaded["start_dt"]), True))
        held = k.unreadable_time_entries()
        results.append(check("unreadable_time_entries: names them, not the blank line",
                              list(held["id"]), ["no-such-day", "words", "no-start"]))
        k.save_time_entries(loaded)
        k.save_time_entries(k.load_time_entries())
        results.append(check("save_time_entries: unreadable rows kept verbatim, once each",
                              k.unreadable_time_entries().to_dict("records"),
                              held.to_dict("records")))
        k.save_time_entries(k.delete_entries(k.load_time_entries(), ["good"]))
        results.append(check("save_time_entries: deleting a readable entry still deletes it",
                              list(k.load_time_entries()["id"]), ["utc"]))

        block = dict.fromkeys(k.PLANNER_BLOCK_COLS, "")
        block.update(id="pb", start="2026-03-03T09:00:00", done_entry_id="words",
                     all_day=False)
        k.save_planner_blocks(pd.DataFrame([block]))
        results.append(check("load_planner_blocks: a block logged to an unreadable entry "
                              "stays done", bool(k.load_planner_blocks()["done"].iloc[0]), True))
    return results


def test_unreadable_goal_dates_survive_a_save():
    results = []
    with _sandboxed_kd() as k:
        k.save_goals(pd.DataFrame([
            _rating_row("A", Completed="TBD", **{"Last Updated": "soon"}),
            _rating_row("B", Completed="2026-03-01")]))
        goals = k.load_goals()
        results.append(check("load_goals: unreadable Completed keeps its text, not finished",
                              (list(goals["Completed"]), list(goals["_finished"])),
                              (["TBD", "2026-03-01"], [False, True])))
        # What the grid hands back: DateColumns, so the unreadable cells arrive as NaT.
        grid = goals[k.GOALS_EDIT_COLS].copy()
        for col in ("Completed", "Last Updated"):
            grid[col] = pd.to_datetime(grid[col], errors="coerce")
        k.save_goals(k.keep_unreadable_goal_dates(grid, goals, {1: {"Goal": "x"}}))
        saved = k.load_goals()
        results.append(check("keep_unreadable_goal_dates: untouched text survives a grid save",
                              (list(saved["Completed"]), saved.loc[0, "Last Updated"]),
                              (["TBD", "2026-03-01"], "soon")))
        grid.loc[0, "Completed"] = pd.Timestamp("2026-05-06")
        k.save_goals(k.keep_unreadable_goal_dates(grid, goals, {0: {"Completed": "2026-05-06"}}))
        results.append(check("keep_unreadable_goal_dates: a date picked over it wins",
                              k.load_goals().loc[0, "Completed"], "2026-05-06"))
    return results


def test_grid_name_problem():
    orig = ["A", "B", "C"]
    cases = [
        ("plain rename", ["X", "B", "C"], [("A", "X")], True),
        ("case-only rename", ["a", "B", "C"], [("A", "a")], True),
        ("blank rows ignored", ["A", "B", "C", None, float("nan"), " "], [], True),
        ("repeated name", ["A", "B", "C", "b "], [], False),
        ("swap", ["B", "A", "C"], [("A", "B"), ("B", "A")], False),
        ("chain", ["B", "D", "C"], [("A", "B"), ("B", "D")], False),
    ]
    return [check(f"grid_name_problem: {label}",
                  kd.grid_name_problem(orig, names, renames) is None, ok)
            for label, names, renames, ok in cases]


def test_similar_names():
    cases = [
        ("case and punctuation", ["qc-dashboard", "QC Dashboard"], [], True),
        ("a known alias", ["Toolkit", "Open Toolkit"], [], True),
        ("a near spelling", ["Report Builder", "Report Build"], [], True),
        ("unrelated names", ["Report Builder", "intake-formatter-agent", "", None], [], False),
        ("a new version", ["variant-highlighter", "variant-highlighter-v2"], [], False),
        ("another year", ["Report builder 2026", "Report builder 2027"], [], False),
        ("a retired predecessor", ["Report Builder", "Report Build"], ["Report Build"], False),
        ("a retired tool of the same name", ["Foo", "foo"], ["foo"], True),
    ]
    kd.NAME_ALIASES["toolkit"] = "open toolkit"  # the app ships with no aliases of its own
    try:
        return [check(f"similar_names: {label}", bool(kd.similar_names(names, retired)), found)
                for label, names, retired, found in cases]
    finally:
        del kd.NAME_ALIASES["toolkit"]


def test_grid_has_unsaved_edits():
    real = kge.st
    results = []
    cases = [
        ("no grid drawn", {"other": {"edited_rows": {0: {}}}}, False),
        ("untouched", {"grid_a": {"edited_rows": {}, "added_rows": [], "deleted_rows": []}}, False),
        ("an edited cell", {"grid_a": {"edited_rows": {0: {"Name": "x"}}}}, True),
        ("a deleted row", {"grid_a": {"deleted_rows": [0]}}, True),
        ("a new row", {"grid_a": {"added_rows": [{"Description": "x"}]}}, True),
    ]
    try:
        for label, state, expected in cases:
            kge.st = SimpleNamespace(session_state=state)
            results.append(check(f"grid_has_unsaved_edits: {label}",
                                  bool(kge.grid_has_unsaved_edits("grid_")), expected))
        state = {"grid_a": {"deleted_rows": [0]}, "show": False}
        kge.st = SimpleNamespace(session_state=state)
        kge.guard_grid_toggle("show", "grid_")
        results.append(check("guard_grid_toggle: hiding a grid with unsaved edits is undone",
                              (state["show"], state["_show_blocked"]), (True, True)))
    finally:
        kge.st = real
    return results


def test_name_taken_and_open_project_tasks():
    results = [check("name_taken: ignores case and surrounding spaces",
                     [kd.name_taken(n, ["Alpha", "Beta "]) for n in ("ALPHA", " beta", "Gamma")],
                     [True, True, False])]
    goals = pd.DataFrame({"Project": ["Open ", "Done"], "_finished": [False, True]})
    results.append(check("open_project_tasks: finished and no-longer-listed projects are out",
                          list(kd.open_project_tasks({"Open": [], "Done": [], "Gone": []}, goals)),
                          ["Open"]))
    return results


def test_rename_development():
    results = []
    with _Sandbox() as sb:
        k, g = sb.imports("kpi_data", "kpi_gains_editor")
        _write_test_gains_workbook(k.GAINS_PATH, [
            {"ID": "SP01", "Project": "Old"}, {"ID": "SP02", "Project": "Other"}], {})
        done = g.rename_development("old ", " New")
        sheets = k.load_gains_sheets()
        results.append(check("rename_development: same id, new name on every sheet, others alone",
                              (done, list(sheets["Overview"]["Project"]),
                               list(sheets["Gains"]["Project"]),
                               list(sheets["Reuse"]["Development / tool"]),
                               list(sheets["Overview"]["ID"])),
                              (True, ["New", "Other"], ["New", "Other"], ["New", "Other"],
                               ["SP01", "SP02"])))
        before = k.GAINS_PATH.read_bytes()
        results.append(check("rename_development: no row, blank or unchanged name -> no write",
                              ([g.rename_development(*names) for names in (
                                  ("Nobody", "X"), ("New", " "), ("New", "New "))],
                               k.GAINS_PATH.read_bytes() == before), ([False] * 3, True)))
    return results


def _write_empty_timelog(k):
    k.TIMELOG_PATH.write_text(
        'Entry;Category;Hours (exact);Major task name (chart);Hrs;Min;Month;Month and year (chart);Notes;Tool/AI name;Special project name;Week;Weekly entry name (chart);Year;Unnamed: 13'
        "\n", encoding="utf-8-sig")


def test_tools_page():
    """The Tools card form's own wiring, same setup as test_special_projects_page."""
    results = []
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k, g, _ = sb.imports("kpi_data", "kpi_gains_editor", "kpi_cache")
        tools = pd.DataFrame([{**dict.fromkeys(k.TOOLS_COLS, ""), "Name": name,
                               "Delivered": False, "Active": True} for name in ("Alpha", "Beta")])
        k.save_tools(tools)
        _write_test_gains_workbook(k.GAINS_PATH, [
            {"ID": "T01", "Project": "Alpha"}, {"ID": "T02", "Project": "Beta"}], {})
        _write_empty_timelog(k)

        def open_alpha():
            """The page with Alpha's edit form switched on."""
            at = AppTest.from_file(str(sb.dashboard / "pages" / "3_Tools.py"),
                                   default_timeout=60).run()
            next(t for t in at.toggle if (t.key or "").startswith("edit_tool_toggle_0_")).set_value(True)
            return at.run()

        def rename_alpha(new):
            at = open_alpha()
            next(w for w in at.text_input if w.key.startswith("tname_Alpha_0_")).set_value(new)
            return next(b for b in at.button if b.label == "💾 Save tool").click().run()

        def stored():
            return (list(k.load_tools()["Name"]), list(k.load_gains_sheets()["Overview"]["Project"]))

        at = rename_alpha("BETA")
        results.append(check("Tools page: a name differing only in case is refused",
                              (len(at.exception), len(at.error), stored()),
                              (0, 1, (["Alpha", "Beta"], ["Alpha", "Beta"]))))
        real = g.rename_development

        def locked(*_):
            raise PermissionError("open in Excel")

        g.rename_development = locked
        at = rename_alpha("Alpha 2")
        results.append(check("Tools page: a rename gains.xlsx blocks saves nothing and says so",
                              (stored(), any("nothing was changed" in e.value for e in at.error)),
                              ((["Alpha", "Beta"], ["Alpha", "Beta"]), True)))
        g.rename_development = real
        k.save_tools(tools)
        rename_alpha("ALPHA")
        results.append(check("Tools page: a tool can still change its own name's capitals, and "
                              "gains.xlsx follows", stored(), (["ALPHA", "Beta"], ["ALPHA", "Beta"])))

        def cell(col):
            return k.load_tools()[col].iloc[0]

        def change(col, value):
            edited = k.load_tools()
            edited.loc[0, col] = value
            k.save_tools(edited)

        def widget(at, kind, prefix):
            return next(w for w in getattr(at, kind) if (w.key or "").startswith(f"{prefix}Alpha_0_"))

        def save_card(at):
            next(b for b in at.button if b.label == "💾 Save tool").click().run()

        k.save_tools(tools)
        at = open_alpha()
        change("Description", "changed elsewhere")
        at.run()
        save_card(at)
        results.append(check("Tools page: saving a card keeps a change made under it",
                              cell("Description"), "changed elsewhere"))
        widget(at, "checkbox", "tdelivered_").check()
        widget(at, "text_input", "tdelto_").set_value("Lab X")
        save_card(at)
        ticked = cell("Delivered to")
        widget(at, "checkbox", "tdelivered_").uncheck()
        save_card(at)
        results.append(check("Tools page: unticking Delivered keeps who it was for",
                              (ticked, cell("Delivered to")), ("Lab X", "Lab X")))
        change("Delivered to", "Lab Y")
        at.run()
        results.append(check("Tools page: no hand-off line on a tool that isn't Delivered",
                              any("Lab Y" in c.value for c in at.caption), False))

        def card_bit(at):
            return [c.value for c in at.caption if "Available to internal users" in c.value]

        k.save_tools(tools)
        at = open_alpha()
        widget(at, "text_input", "thow_").set_value("shared folder")
        save_card(at)
        at.run()
        unticked = (cell("How to get it"), card_bit(at))
        widget(at, "checkbox", "tavail_").check()
        save_card(at)
        at.run()
        results.append(check("Tools page: the availability line shows only once ticked",
                              (unticked, bool(cell("Available internally")), card_bit(at)),
                              (("shared folder", []), True,
                               ["🔑 Available to internal users — shared folder"])))

        es = sb.imports("export_snapshot")
        row = k.load_tools().iloc[0]
        off = row.copy()
        off["Available internally"] = False
        results.append(check("snapshot: the tool card carries the availability line only when ticked",
                              ("🔑 Available to internal users — shared folder" in es.tool_card(row),
                               "Available to internal users" in es.tool_card(off)),
                              (True, False)))
        change("Description", "changed elsewhere")

        real, g.grid_has_unsaved_edits = g.grid_has_unsaved_edits, lambda _: True
        try:
            at = open_alpha()
            widget(at, "text_area", "tdesc_").set_value("typed in the card")
            save_card(at)
        finally:
            g.grid_has_unsaved_edits = real
        results.append(check("Tools page: a card isn't saved over unsaved grid edits",
                              ([e.value for e in at.error], cell("Description")),
                              ([g.UNSAVED_GRID_MSG], "changed elsewhere")))

        # AppTest can't type in a grid, so hand the page what one with a nameless row returns.
        import streamlit as st
        real, config = st.data_editor, {}

        def nameless_row(df, **kwargs):
            config.update(kwargs["column_config"])
            return pd.concat([df, pd.DataFrame([{"Name": None, "Description": "half typed"}])],
                             ignore_index=True)

        st.data_editor = nameless_row
        try:
            at = AppTest.from_file(str(sb.dashboard / "pages" / "3_Tools.py"), default_timeout=60)
            at.session_state["show_tools_table"] = True
            at.run()
            next(b for b in at.button if b.label == "💾 Save changes to tools.xlsx").click().run()
        finally:
            st.data_editor = real
        results.append(check("Tools page: a grid row with no name is refused, and the browser is "
                              "not told to hold it back",
                              (any("empty name" in e.value for e in at.error), len(k.load_tools()),
                               bool(config["Name"].get("required"))), (True, 2, False)))
    return results


def test_promote_project_to_tool():
    """The promotion form, renames from all four places with each file locked in turn, and
    deleting a promoted project, run through AppTest on made-up data in a sandbox."""
    results = []
    import streamlit as st
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k, g, _ = sb.imports("kpi_data", "kpi_gains_editor", "kpi_cache")
        _write_empty_timelog(k)
        files = [k.GOALS_PATH, k.TOOLS_PATH, k.GAINS_PATH, k.TASKS_PATH]

        def reset():
            k.save_goals(pd.DataFrame([
                _rating_row("Alpha", Description="does a; does b", Limitations="slow",
                            Status="Deprecated", Active=False, Delivered=True,
                            **{"Future gain": "faster", "Delivered to": "Lab X",
                               "Why deprecated": "old"}),
                _rating_row("Beta"), _rating_row("Gamma")]))
            k.save_tools(pd.DataFrame([_tool_row(
                k, "Solo", **{"Type of tool": "Tool", "Built in": "2026/2027", "Use": "User"})]))
            _write_test_gains_workbook(k.GAINS_PATH, [
                {"ID": "SP01", "Project": "Alpha"}, {"ID": "SP02", "Project": "Beta"},
                {"ID": "T01", "Project": "Solo"}], {})
            k.write_json_store(k.TASKS_PATH, {"Alpha": [_task("alpha task")],
                                              "Beta": [_task("beta task")]})

        def on_disk():
            return [p.read_bytes() for p in files]

        def state():
            """(projects, [(tool, tag)], gains rows, checklists) as the files have them."""
            tools = k.load_tools()
            return (list(k.load_goals()["Project"]),
                    list(zip(tools["Name"], tools[k.PROMOTED_FROM_COL])),
                    list(k.load_gains_sheets()["Overview"]["Project"]),
                    sorted(k.load_project_tasks()))

        def developments():
            data = k.load_expected_gains(k.load_goals(), k.load_tools(), {})
            return (data["developments"],
                    (data["unmatched_tools"], data["rowless_tools"]))

        @contextmanager
        def locked(path):
            os.chmod(path, stat.S_IREAD)
            try:
                yield
            finally:
                os.chmod(path, stat.S_IREAD | stat.S_IWRITE)

        def page(name, **session):
            at = AppTest.from_file(str(sb.dashboard / "pages" / name), default_timeout=60)
            for key, value in session.items():
                at.session_state[key] = value
            return at.run()

        def press(at, label):
            return next(b for b in at.button if b.label == label).click().run()

        def said(at, text):
            return any(text in e.value for e in at.error)

        def project_card(name):
            at = page("2_Special_Projects.py", selected_project_name=name)
            return at.toggle(key=f"edit_goal_toggle_{name}").set_value(True).run()

        def tool_card_of(name):
            at = page("3_Tools.py", tools_selected=name)
            next(t for t in at.toggle if (t.key or "").startswith("edit_tool_toggle_")).set_value(True)
            return at.run()

        def grid(name, toggle, save, edited=None, deleted=()):
            """What the grid returns, and leaves in session_state, after those edits."""
            real, edited = st.data_editor, edited or {}

            def typed(df, **kwargs):
                out = df.copy()
                for pos, changes in edited.items():
                    for col, value in changes.items():
                        out.loc[pos, col] = value
                st.session_state[kwargs["key"]] = {
                    "edited_rows": edited, "added_rows": [], "deleted_rows": list(deleted)}
                return out.drop(index=list(deleted), errors="ignore")  # drawn again after the save

            st.data_editor = typed
            try:
                return press(page(name, **{toggle: True}), save)
            finally:
                st.data_editor = real

        def project_grid(**edits):
            return grid("2_Special_Projects.py", "show_ratings_table",
                        "💾 Save changes to Special_Projects_Ratings.xlsx", **edits)

        def tool_grid(**edits):
            return grid("3_Tools.py", "show_tools_table", "💾 Save changes to tools.xlsx", **edits)

        def promote(name, fill=("Tool", "2026/2027", "User"), prefilled=False, **optional):
            """Unless `prefilled`, the tool is left undelivered whatever its project says."""
            if not prefilled:
                optional = {"delivered": False, "delto": "", **optional}
            at = project_card(name)
            at.checkbox(key=f"gpromote_{name}").check().run()
            for col, value in zip(("Type of tool", "Built in", "Use"), fill):
                if value:
                    at.selectbox(key=f"gpromote_{col}_{name}").set_value(value)
            for key, value in optional.items():
                kind = at.checkbox if isinstance(value, bool) else at.text_input
                kind(key=f"gpromote_{key}_{name}").set_value(value)
            return press(at, "Create the tool")

        # --- The form -----------------------------------------------------------------------
        reset()
        untouched = on_disk()
        at = project_card("Alpha")
        at.checkbox(key="gpromote_Alpha").check().run()
        results.append(check(
            "promotion: ticking alone saves nothing; the form starts empty but for Delivered, as on "
            "the project, and Active",
            (len(at.exception), on_disk() == untouched,
             [at.selectbox(key=f"gpromote_{c}_Alpha").value
              for c in ("Type of tool", "Built in", "Use")],
             [at.checkbox(key=f"gpromote_{c}_Alpha").value
              for c in ("delivered", "active", "avail")],
             at.text_input(key="gpromote_delto_Alpha").value),
            (0, True, [None, None, None], [True, True, False], "Lab X")))
        at = promote("Alpha", fill=("Tool", "", "User"))
        results.append(check("promotion: a missing required field saves nothing",
                              (said(at, "fill in Built in."), on_disk() == untouched), (True, True)))

        ratings = k.GOALS_PATH.read_bytes()
        gains = k.GAINS_PATH.read_bytes()
        at = promote("Alpha", prefilled=True)
        blank = dict.fromkeys(k.TOOLS_COLS, "")
        results.append(check(
            "promotion, minimum: only the descriptive text is copied from the project",
            (len(at.exception), k.load_tools().iloc[-1].to_dict()),
            (0, {**blank, "Name": "Alpha", "Description": "does a; does b", "Limitations": "slow",
                 "Future gain": "faster", "Type of tool": "Tool", "Built in": "2026/2027",
                 "Use": "User", "Delivered": True, "Delivered to": "Lab X", "Active": True,
                 "Available internally": False, k.PROMOTED_FROM_COL: "Alpha"})))
        results.append(check(
            "promotion: the ratings sheet stays byte-identical, and a gains row that exists is "
            "left alone", (k.GOALS_PATH.read_bytes() == ratings, k.GAINS_PATH.read_bytes() == gains),
            (True, True)))
        box = at.checkbox(key="gpromoted_Alpha")
        results.append(check("promotion: the box then shows ticked and can't be unticked",
                              (box.value, box.disabled, "retire it" in box.help), (True, True, True)))
        results.append(check("promotion: the project card says it is also a tool",
                              any("Also a tool" in c.value for c in at.caption), True))
        rows, missing = developments()
        results.append(check("promotion: still one development for the pair",
                              (int((rows["Project"] == "Alpha").sum()), missing), (1, ([], []))))

        at = promote("Gamma", fill=("Tool", "2026/2027", "User"), delivered=True, delto="Lab G",
                     active=False, avail=True, how="shared folder")
        tool = k.load_tools().iloc[-1]
        overview = k.load_gains_sheets()["Overview"]
        results.append(check(
            "promotion, every field: saved as typed, and a project with no gains row gets one",
            (len(at.exception),
             [tool[c] for c in ("Delivered", "Delivered to", "Active", "Available internally",
                                "How to get it")],
             overview.loc[overview["Project"] == "Gamma", ["ID", "Category"]].values.tolist(),
             k.GOALS_PATH.read_bytes() == ratings),
            (0, [True, "Lab G", False, True, "shared folder"], [["SP03", "Special Project"]], True)))

        at = page("3_Tools.py", tools_selected="Alpha")
        results.append(check("Tools card: the same name is left out of \"From special project\"",
                              [c.value for c in at.caption if "From special project" in c.value],
                              ["📦 Delivered to Lab X · From special project"]))
        es = sb.imports("export_snapshot")
        row = k.load_tools().set_index("Name", drop=False).loc["Alpha"]
        drifted = row.copy()
        drifted["Name"] = "Drifted"
        solo = k.load_tools().iloc[0]
        results.append(check(
            "snapshot: the tool card carries the tag, with the project's name only if it differs",
            ("From special project<" in es.tool_card(row),
             "From special project Alpha<" in es.tool_card(drifted),
             "From special project" in es.tool_card(solo)), (True, True, False)))
        results.append(check("snapshot: both promoted project cards say so, the other doesn't",
                              es.special_panel().count("Also a tool"),
                              # "All projects" plus each project's own view
                              4))

        for label, setup, said_so in (
                ("a tool already has the name",
                 lambda: k.save_tools(pd.concat([k.load_tools(), pd.DataFrame([_tool_row(k, "beta")])])),
                 "already has a tool"),
                ("a promoted tool's project is missing and this one has no gains row",
                 lambda: k.save_tools(pd.concat([k.load_tools(),
                                                 pd.DataFrame([_tool_row(k, "Old", "Old")])])),
                 "Fix the link")):
            reset()
            setup()
            name = "Beta" if "name" in label else "Gamma"
            at = project_card(name)
            at.checkbox(key=f"gpromote_{name}").check().run()
            results.append(check(f"promotion: refused when {label}",
                                  ([b for b in at.button if b.label == "Create the tool"],
                                   any(said_so in w.value for w in at.warning)), ([], True)))

        for path in (k.TOOLS_PATH, k.GAINS_PATH):
            reset()
            untouched = on_disk()
            with locked(path):
                # Gamma has no gains row, so the save writes both files.
                at = promote("Gamma")
                got = (len(at.exception), said(at, path.name), on_disk() == untouched)
            results.append(check(f"promotion: nothing saved while {path.name} is locked", got,
                                  (0, True, True)))

        # --- Renames ------------------------------------------------------------------------
        def card_rename(card, label, save):
            def rename(old, new):
                at = card(old)
                next(w for w in at.text_input if w.label == label).set_value(new)
                return press(at, save)
            return rename

        places = (
            ("project card", card_rename(project_card, "Project name", "💾 Save project")),
            ("tool card", card_rename(tool_card_of, "Name", "💾 Save tool")),
            ("ratings table", lambda old, new: project_grid(edited={0: {"Project": new}})),
            ("tools table", lambda old, new: tool_grid(edited={1: {"Name": new}})))
        for where, rename in places:
            reset()
            promote("Alpha")
            paired = state()
            for path in files:
                untouched = on_disk()
                with locked(path):
                    at = rename("Alpha", "Delta")
                    got = (len(at.exception), said(at, path.name), on_disk() == untouched)
                results.append(check(f"rename on the {where}: nothing changes while {path.name} "
                                      "is locked, and it is named", got, (0, True, True)))
            at = rename("Alpha", "Delta")
            results.append(check(
                f"rename on the {where}: project, tool, tag, gains row and checklist all follow",
                (len(at.exception), len(at.error), paired, state()),
                (0, 0,
                 (["Alpha", "Beta", "Gamma"], [("Solo", ""), ("Alpha", "Alpha")],
                  ["Alpha", "Beta", "Solo"], ["Alpha", "Beta"]),
                 (["Delta", "Beta", "Gamma"], [("Solo", ""), ("Delta", "Delta")],
                  ["Delta", "Beta", "Solo"], ["Beta", "Delta"]))))

        for where, kwargs, key, new in (
                ("project card", {"selected_project_name": "Alpha", "tools_selected": "Alpha"},
                 "tools_selected", "Delta"),
                ("tool card", {"selected_project_name": "Alpha", "tools_selected": "Alpha"},
                 "selected_project_name", "Delta")):
            reset()
            promote("Alpha")
            if where == "project card":
                at = page("2_Special_Projects.py", **kwargs)
                at.toggle(key="edit_goal_toggle_Alpha").set_value(True).run()
                next(w for w in at.text_input if w.label == "Project name").set_value(new)
                at = press(at, "💾 Save project")
                pending = at.session_state["_renamed_tool"]
            else:
                at = page("3_Tools.py", **kwargs)
                next(t for t in at.toggle
                     if (t.key or "").startswith("edit_tool_toggle_")).set_value(True)
                at.run()
                next(w for w in at.text_input if w.label == "Name").set_value(new)
                at = press(at, "💾 Save tool")
                pending = at.session_state["_renamed_to"]
            results.append(check(f"rename on the {where}: the other page's selected card follows",
                                  pending, new))

        for where, rename, expected in (
                ("an ordinary tool", lambda: tool_grid(edited={0: {"Name": "Solo 2"}}),
                 (["Alpha", "Beta", "Gamma"], [("Solo 2", "")], ["Alpha", "Beta", "Solo 2"],
                  ["Alpha", "Beta"])),
                ("an ordinary project", lambda: project_grid(edited={1: {"Project": "Beta 2"}}),
                 (["Alpha", "Beta 2", "Gamma"], [("Solo", "")], ["Alpha", "Beta 2", "Solo"],
                  ["Alpha", "Beta 2"]))):
            reset()
            rename()
            results.append(check(f"rename: {where} takes its gains row and checklist along",
                                  state(), expected))
        reset()
        k.GAINS_PATH.unlink()
        at = places[0][1]("Beta", "Beta 2")
        results.append(check("rename: still works with no gains.xlsx, and doesn't create one",
                              (len(at.exception), list(k.load_goals()["Project"])[1],
                               sorted(k.load_project_tasks()), k.GAINS_PATH.exists()),
                              (0, "Beta 2", ["Alpha", "Beta 2"], False)))

        reset()
        promote("Alpha")
        untouched = on_disk()
        import ctypes
        for path, save in (
                (k.TOOLS_PATH, lambda: g.save_project_sheet(
                    k.load_goals()[k.GOALS_EDIT_COLS], [("Alpha", "Delta")])),
                (k.GAINS_PATH, lambda: g.save_project_sheet(
                    k.load_goals()[k.GOALS_EDIT_COLS], [("Alpha", "Delta")]))):
            create = ctypes.windll.kernel32.CreateFileW
            create.restype = ctypes.c_void_p
            handle = create(str(path), 0x80000000, 0, None, 3, 0, None)  # no sharing at all
            try:
                save()
                got = None
            except PermissionError as exc:
                got = [p.name for p in getattr(exc, "files", [])]
            finally:
                ctypes.windll.kernel32.CloseHandle(ctypes.c_void_p(handle))
            results.append(check(f"a rename with {path.name} unreadable raises FilesLockedError "
                                  "naming it, and writes nothing", (got, on_disk() == untouched),
                                  ([path.name], True)))

        # --- Deleting a promoted project ----------------------------------------------------
        for path in (k.GOALS_PATH, k.TOOLS_PATH, k.GAINS_PATH):
            reset()
            promote("Alpha")
            untouched = on_disk()
            with locked(path):
                at = project_grid(deleted=[0])
                got = (len(at.exception), said(at, path.name), on_disk() == untouched)
            results.append(check(f"delete: nothing changes while {path.name} is locked", got,
                                  (0, True, True)))

        for tool_name in ("Alpha", "Drifted"):
            reset()
            promote("Alpha")
            tools = k.load_tools()
            tools.loc[1, "Name"] = tool_name
            k.save_tools(tools)
            before, _ = developments()
            at = project_grid(deleted=[0])
            after, missing = developments()
            overview = k.load_gains_sheets()["Overview"]
            results.append(check(
                f"delete a promoted project (tool \"{tool_name}\"): the tool carries on alone, "
                "with the same gains ID, now a Tools row",
                (len(at.exception), len(at.error), state()[:3],
                 overview.loc[overview["ID"] == "SP01", "Category"].tolist()),
                (0, 0, (["Beta", "Gamma"], [("Solo", ""), (tool_name, "")],
                        [tool_name, "Beta", "Solo"]), ["Tools"])))
            mine = after[after["ID"] == "SP01"]
            results.append(check(
                f"delete (tool \"{tool_name}\"): the development stays live and is counted once",
                (len(before), len(after), mine["state"].tolist(), mine["retired"].tolist(),
                 missing),
                (3, 3, ["Delivered"], [False], ([], []))))
            tool = k.load_tools().iloc[1]
            results.append(check(
                f"delete (tool \"{tool_name}\"): the project's Delivered tick passes to the tool",
                (bool(tool["Delivered"]), tool["Delivered to"]), (True, "Lab X")))
        reset()
        promote("Alpha", delto="Lab Y")
        promote("Beta")
        project_grid(deleted=[0, 1])
        results.append(check(
            "delete: the tool keeps its own recipient, and an unticked project passes nothing",
            list(zip(k.load_tools()["Delivered"], k.load_tools()["Delivered to"])),
            [(False, ""), (True, "Lab Y"), (False, "")]))

        # A project removed by hand in Excel, put right the way Data Health says.
        for tool_name in ("Beta", "Drifted"):
            reset()
            promote("Beta")
            tools, ratings = k.load_tools(), k.load_goals()[k.GOALS_EDIT_COLS]
            tools.loc[1, "Name"] = tool_name
            k.save_tools(tools)
            k.save_goals(ratings.drop(index=1))
            refusal = k.shared_name_problem(projects=[("Beta", "")])
            k.save_goals(ratings)
            row_id = g.add_development("Beta", "Special Project", "", "", "")
            g.save_project_sheet(ratings.drop(index=1), deleted=["Beta"])
            rows, missing = developments()
            mine = rows[rows["ID"] == "SP02"]
            results.append(check(
                f"a project gone by hand (tool \"{tool_name}\"): added again, then deleted, the "
                "tool carries on alone and is still in use",
                (refusal, row_id, len(rows), mine["Project"].tolist(), mine["Category"].tolist(),
                 mine["state"].tolist(), missing,
                 k.broken_promotions(k.load_tools(), k.load_goals())),
                (None, "SP02", 3, [tool_name], ["Tools"], ["In use"], ([], []), ([], []))))
        # ... and its hours, in the CV and on the tools chart.
        import kpi_charts as kc
        log = pd.DataFrame([["", "Alpha", 3.0, "p", "code", pd.Timestamp("2026-11-02")]],
                           columns=["Tool/AI name", "Special project name", "Hours (exact)",
                                    "Project", "Major task name (chart)", "_week_sort"])
        period = {"label": "Y", "start": pd.Timestamp("2026-10-01"),
                  "end": pd.Timestamp("2027-10-01")}

        def counted():
            tools, (rows, _) = k.load_tools(), developments()
            trend = k.cv_role_trend(
                {"periods": [{"label": "Y", "projects_total": 0, "delivered": 0, "bands": [],
                              "tools": k.tools_built_by_period(tools).get("2026–2027", []),
                              "specials": k.specials_started_by_period(log, [period])["Y"]}],
                 "promoted": k.promoted_pairs(tools), "totals": {"projects_total": 0}}, rows)
            fig = kc.fig_hours_by_tool(log, promoted=k.promoted_pairs(tools))
            return (sorted(trend["portfolio"][0]["names"]),
                    {x: float(y) for t in fig.data for x, y in zip(t.x, t.y) if y})

        reset()
        promote("Alpha")
        paired = counted()
        project_grid(deleted=[0])
        alone = counted()
        at = tool_card_of("Alpha")
        next(w for w in at.text_input if w.label == "Name").set_value("Delta")
        press(at, "💾 Save tool")
        results.append(check(
            "delete: the CV still counts the pair once and the tool keeps the project's hours, "
            "also once the tool is renamed", (paired, alone, counted()),
            ((["Alpha", "Solo"], {"Alpha": 3.0}), (["Alpha", "Solo"], {"Alpha": 3.0}),
             (["Delta", "Solo"], {"Delta": 3.0}))))
        at = tool_grid(deleted=[1])
        results.append(check("delete a tool: once its project is gone it can go too",
                              (len(at.error), list(k.load_tools()["Name"])), (0, ["Solo"])))

        # --- Deleting a promoted tool ---------------------------------------------------------
        reset()
        promote("Alpha")
        untouched = on_disk()
        at = tool_grid(deleted=[1])
        results.append(check("delete a promoted tool: refused while its project is listed",
                              (len(at.exception), said(at, "retire a tool"),
                               on_disk() == untouched), (0, True, True)))
        at = tool_grid(deleted=[0])
        results.append(check("delete an ordinary tool: still works",
                              (len(at.error), list(k.load_tools()["Name"])), (0, ["Alpha"])))
        twice = pd.concat([k.load_tools()] * 2, ignore_index=True)
        results.append(check("delete a promoted tool: an extra row for the project can go, both can't",
                              (k.tool_deletion_problem(twice, [0]),
                               bool(k.tool_deletion_problem(twice, [0, 1]))), (None, True)))
        real_load, k.load_goals = k.load_goals, lambda: (_ for _ in ()).throw(PermissionError("x"))
        try:
            problem = k.tool_deletion_problem(k.load_tools(), [0])
        finally:
            k.load_goals = real_load
        results.append(check("delete a promoted tool: refused while the ratings sheet can't be read",
                              k.GOALS_PATH.name in (problem or ""), True))

        results.append(check("delete: the notice says the tool carries on",
                              any("carries on by itself" in w.value
                                  for w in page("2_Special_Projects.py",
                                                goals_deleted_warning=(["Alpha"], [("Alpha", "Alpha")])).warning),
                              True))
    return results


def _tracker_and_planner_sandbox(sb):
    """kpi_data from `sb`, with the few files the Time Tracker and the Planner need to load."""
    k, _ = sb.imports("kpi_data", "kpi_cache")
    _write_empty_timelog(k)
    k.save_tools(pd.DataFrame([{**dict.fromkeys(k.TOOLS_COLS, ""), "Name": "Alpha",
                                "Delivered": False, "Active": True}]))
    k.save_goals(pd.DataFrame([{"Project": "P", **dict.fromkeys(k.GOALS_RATING_COLS, 3)}]))
    return k


def _asking(at):
    return sum("This can't be undone" in w.value for w in at.warning)


def test_time_tracker_delete():
    """Delete and Discard ask first, same setup as test_special_projects_page."""
    results = []
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k = _tracker_and_planner_sandbox(sb)
        today = pd.Timestamp.now().normalize()
        entries = k.load_time_entries()
        for ident, hour in (("te_a", 9), ("te_b", 11)):
            entries = k.add_entry(entries, today + pd.Timedelta(hour, "h"),
                                  today + pd.Timedelta(hour + 1, "h"), id=ident, description=ident)
        k.save_time_entries(entries)

        def stored():
            return sorted(k.load_time_entries()["description"])

        at = AppTest.from_file(str(sb.dashboard / "pages" / "8_Time_Tracker.py"), default_timeout=60)
        at.session_state["tt_selected"] = ("tracked", "te_a")
        at.run().button(key="tt_sel_delete_te_a").click().run()
        results.append(check("Time Tracker: Delete asks first and removes nothing",
                              (len(at.exception), _asking(at), stored()), (0, 1, ["te_a", "te_b"])))
        at.run()
        results.append(check("Time Tracker: the delete question survives a rerun (the clock "
                              "causes one a minute)", _asking(at), 1))
        at.button(key="tt_sel_ask_keep").click().run()
        results.append(check("Time Tracker: 'Keep it' withdraws the question and keeps the entry",
                              (_asking(at), stored()), (0, ["te_a", "te_b"])))
        at.button(key="tt_sel_delete_te_a").click().run()
        at.button(key="tt_sel_close_te_a").click().run()
        at.session_state["tt_selected"] = ("tracked", "te_a")
        at.run()
        results.append(check("Time Tracker: a reopened block isn't still asking to be deleted",
                              _asking(at), 0))
        at.button(key="tt_sel_delete_te_a").click().run()
        at.button(key="tt_sel_ask_yes").click().run()
        results.append(check("Time Tracker: 'Yes, delete' removes that entry only",
                              (len(at.exception), _asking(at), stored()), (0, 0, ["te_b"])))

        k.save_time_entries(k.start_entry(k.load_time_entries(), pd.Timestamp.now(),
                                          description="first"))
        at.run().button(key="tt_discard").click().run()
        results.append(check("Time Tracker: Discard asks first and removes nothing",
                              (len(at.exception), _asking(at), stored()), (0, 1, ["first", "te_b"])))
        k.save_time_entries(k.start_entry(k.load_time_entries(), pd.Timestamp.now(),
                                          description="second"))
        at.run()
        results.append(check("Time Tracker: a Discard question doesn't carry over to a newer timer",
                              _asking(at), 0))
        at.button(key="tt_discard").click().run()
        at.button(key="tt_ask_discard_yes").click().run()
        results.append(check("Time Tracker: 'Yes, discard' removes the running entry only",
                              (len(at.exception), _asking(at), stored()), (0, 0, ["first", "te_b"])))
    return results


def test_time_tracker_panel_keeps_seconds():
    """Saving from the block panel keeps the seconds of a time whose box wasn't edited."""
    results = []
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k = _tracker_and_planner_sandbox(sb)
        today = pd.Timestamp.now().normalize()

        def at_time(clock, day=today):
            return day + pd.Timedelta(clock)

        entries = k.load_time_entries()
        for ident, start, end in (("te_a", "09:00:17", "10:00:43"),
                                  ("te_short", "11:29:10", "11:29:45"),
                                  ("te_night", "23:50:30", "00:10:20")):
            entries = k.add_entry(entries, at_time(start), at_time(end), id=ident)
        entries = k.start_entry(entries, at_time("00:00:07"))
        running_id = k.running_entry(entries)["id"]
        k.save_time_entries(entries)

        at = AppTest.from_file(str(sb.dashboard / "pages" / "8_Time_Tracker.py"), default_timeout=60)

        def save(ident, start=None, end=None, day=None):
            at.session_state["tt_selected"] = ("tracked", ident)
            at.run()
            if start:
                at.text_input(key=f"tt_sel_start_{ident}").set_value(start)
            if end:
                at.text_input(key=f"tt_sel_end_{ident}").set_value(end)
            if day:
                at.date_input(key=f"tt_sel_date_{ident}").set_value(day.date())
            at.text_input(key=f"tt_sel_e_desc_{ident}").set_value("edited")
            at.button(key=f"tt_sel_save_{ident}").click().run()
            stored = k.load_time_entries().set_index("id").loc[ident]
            return (stored["start"], stored["end"])

        def span(start, end, day=today, end_day=None):
            return (k.iso_stamp(at_time(start, day)),
                    k.iso_stamp(at_time(end, end_day or day)) if end else "")

        tomorrow = today + pd.Timedelta(1, "D")
        yesterday = today - pd.Timedelta(1, "D")
        results.append(check("block panel: saving untouched times keeps their seconds",
                              save("te_a"), span("09:00:17", "10:00:43")))
        results.append(check("block panel: editing End leaves Start's seconds",
                              save("te_a", end="10:30"), span("09:00:17", "10:30:00")))
        results.append(check("block panel: editing Start leaves End's seconds",
                              save("te_short", start="11:00"), span("11:00:00", "11:29:45")))
        k.save_time_entries(k.add_entry(k.delete_entries(k.load_time_entries(), ["te_short"]),
                                        at_time("11:29:10"), at_time("11:29:45"), id="te_short"))
        results.append(check("block panel: a start and end in one minute don't become a day",
                              save("te_short"), span("11:29:10", "11:29:45")))
        results.append(check("block panel: a cross-midnight entry keeps both",
                              save("te_night"), span("23:50:30", "00:10:20", end_day=tomorrow)))
        results.append(check("block panel: changing only the date keeps both",
                              save("te_a", day=yesterday),
                              span("09:00:17", "10:30:00", day=yesterday)))
        results.append(check("block panel: a running entry keeps its start's seconds",
                              save(running_id), span("00:00:07", None)))
        results.append(check("block panel: no page errors", len(at.exception), 0))
    return results


def test_time_tracker_panel_follows_the_entry():
    """An open block panel takes up changes made to its entry from outside it, so Save can't
    write an old value back over them."""
    results = []
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k = _tracker_and_planner_sandbox(sb)
        today = pd.Timestamp.now().normalize()

        def at_time(clock):
            return today + pd.Timedelta(clock)

        def change(**values):
            entries = k.load_time_entries()
            for col, value in values.items():
                entries.loc[entries["id"] == ident, col] = value
            k.save_time_entries(entries)

        def stored():
            row = k.load_time_entries().set_index("id").loc[ident]
            return (row["start"], row["end"], row["description"], row["project"])

        entries = k.start_entry(k.load_time_entries(), at_time("00:00:07"), project="A")
        ident = k.running_entry(entries)["id"]
        k.save_time_entries(entries)

        at = AppTest.from_file(str(sb.dashboard / "pages" / "8_Time_Tracker.py"), default_timeout=60)
        at.session_state["tt_selected"] = ("tracked", ident)
        at.run()
        # Stands in for a panel opened long ago: the disabled End box holds that old reading.
        at.session_state[f"tt_sel_end_{ident}"] = "00:01"
        at.run()
        at.text_input(key=f"tt_sel_e_desc_{ident}").set_value("half typed")
        at.run()
        change(end=k.iso_stamp(at_time("00:30:40")))  # stopped
        at.run()
        results.append(check("block panel: End is refilled when the timer stops",
                              at.text_input(key=f"tt_sel_end_{ident}").value, "00:30"))
        results.append(check("block panel: stopping keeps what is being typed elsewhere",
                              at.text_input(key=f"tt_sel_e_desc_{ident}").value, "half typed"))
        at.button(key=f"tt_sel_save_{ident}").click().run()
        results.append(check("block panel: Save after Stop keeps the stopped End", stored(),
                              (k.iso_stamp(at_time("00:00:07")), k.iso_stamp(at_time("00:30:40")),
                               "half typed", "A")))

        at.session_state["tt_selected"] = ("tracked", ident)
        at.run()
        change(start=k.iso_stamp(at_time("00:05:00")), end=k.iso_stamp(at_time("00:20:00")),
               description="from the table", project="")
        at.run()
        at.button(key=f"tt_sel_save_{ident}").click().run()
        results.append(check("block panel: Save keeps a change made in the week table", stored(),
                              (k.iso_stamp(at_time("00:05:00")), k.iso_stamp(at_time("00:20:00")),
                               "from the table", "")))
        results.append(check("block panel: refilling raises no errors or warnings",
                              (len(at.exception), [w.value for w in at.warning if "Session State" in w.value]), (0, [])))
    return results


def test_time_tracker_tick_column_counts_the_running_timer():
    """A meeting being tracked right now reads as tracked, so it isn't added a second time."""
    results = []
    from datetime import datetime
    from streamlit.testing.v1 import AppTest
    import streamlit
    with _Sandbox() as sb:
        k = _tracker_and_planner_sandbox(sb)
        kcal = sb.imports("kpi_calendar")
        now = pd.Timestamp.now().floor("s")
        start = now - pd.Timedelta(30, "min")
        meeting = {"uid": "u", "title": "Meeting", "key": "u@x", "from": start.to_pydatetime(),
                   "to": (now - pd.Timedelta(1, "min")).to_pydatetime(), "hours": 29 / 60}
        k.save_time_entries(k.start_entry(k.load_time_entries(), start))
        running = k.load_time_entries()
        results.append(check("tracked_overlap: a running entry covers up to now",
                             round(kcal.tracked_overlap(meeting, running, now) * 60), 29))
        results.append(check("tracked_overlap: nothing past now is covered",
                             round(kcal.tracked_overlap(
                                 meeting, running, start + pd.Timedelta(10, "min")) * 60), 10))

        kcal.save_settings(url="https://example.invalid/x.ics")
        kcal.events_in_week = lambda *a, **kw: ([meeting], [])
        shown, real = [], streamlit.data_editor

        def spy(data, *a, **kw):
            if str(kw.get("key", "")).startswith("tt_track_"):
                shown.extend(data["\u2713"])
            return real(data, *a, **kw)

        streamlit.data_editor = spy
        try:
            at = AppTest.from_file(str(sb.dashboard / "pages" / "8_Time_Tracker.py"),
                                   default_timeout=60)
            at.run()
        finally:
            streamlit.data_editor = real
        results.append(check("events table: the meeting being timed is ticked as tracked",
                             (len(at.exception), shown), (0, ["already tracked"])))
    return results


def test_time_tracker_grid_guards():
    """The week table's save: a cleared date doesn't raise, and an End typed before the Start
    isn't saved as a day-long stretch."""
    results = []
    from datetime import time
    from streamlit.testing.v1 import AppTest
    import streamlit
    with _Sandbox() as sb:
        k = _tracker_and_planner_sandbox(sb)
        today = pd.Timestamp.now().normalize()
        week = today - pd.Timedelta(today.weekday(), "D")
        day = today.date()

        def at_time(clock):
            return today + pd.Timedelta(clock)

        def save(changes, seed=(("te_a", "09:00:00", "10:00:00"),)):
            """Save the week table after writing `changes` ({row number: {column: value}})
            into what it returns. Returns (exceptions, stored spans by id, warnings)."""
            entries = k.load_time_entries().iloc[0:0]
            for ident, start, end in seed:
                entries = k.add_entry(entries, at_time(start), at_time(end), id=ident,
                                      description=ident)
            k.save_time_entries(entries)
            real = streamlit.data_editor

            def edit(data, *a, **kw):
                out = real(data, *a, **kw)
                if str(kw.get("key", "")).startswith("tt_editor_"):
                    out = out.copy()
                    for row, values in changes.items():
                        for col, value in values.items():
                            out.at[row, col] = value
                return out

            streamlit.data_editor = edit
            try:
                at = AppTest.from_file(str(sb.dashboard / "pages" / "8_Time_Tracker.py"),
                                       default_timeout=60)
                at.run()
                at.button(key=f"tt_save_{week.date()}").click().run()
            finally:
                streamlit.data_editor = real
            stored = {r["description"]: (r["start"], r["end"])
                      for _, r in k.load_time_entries().iterrows()}
            return len(at.exception), stored, sum("12 hours" in w.value for w in at.warning)

        def span(start, end):
            return (k.iso_stamp(at_time(start)), k.iso_stamp(at_time(end)))

        kept = {"te_a": span("09:00:00", "10:00:00")}
        results.append(check("week table: a cleared (NaT) Date keeps the row's times and warns",
                             save({0: {"Date": pd.NaT}}), (0, kept, 1)))
        results.append(check("week table: a blank row holding only a NaT Date is ignored",
                             save({1: {"Date": pd.NaT}}), (0, kept, 0)))
        results.append(check("week table: an End typed before the Start keeps the times and warns",
                             save({0: {"End": time(8, 0)}}), (0, kept, 1)))
        results.append(check("week table: a new row with that typo is skipped and warns",
                             save({1: {"Date": day, "Start": time(14), "End": time(13),
                                       "Description": "typo"}}), (0, kept, 1)))
        results.append(check("week table: a short stretch over midnight is still saved",
                             save({1: {"Date": day, "Start": time(23), "End": time(1),
                                       "Description": "late"}}),
                             (0, {**kept, "late": span("23:00:00", "25:00:00")}, 0)))
        results.append(check("week table: a long overnight entry left untouched doesn't warn",
                             save({}, seed=(("te_n", "17:00:00", "33:00:00"),)),
                             (0, {"te_n": span("17:00:00", "33:00:00")}, 0)))
    return results


def test_time_tracker_saves_keep_what_they_should():
    """A long entry keeps its real end, a locked file loses nothing typed, and a saved grid
    comes back under a new key (the browser keeps its ticks under the old one)."""
    results = []
    from datetime import time
    from streamlit.testing.v1 import AppTest
    import streamlit
    with _Sandbox() as sb:
        k = _tracker_and_planner_sandbox(sb)
        ka = sb.imports("kpi_activity")
        monday = k.week_start_of(pd.Timestamp.now())
        # Last week, so nothing here depends on the hour the tests run at.
        friday = monday - pd.Timedelta(3, "D")
        week = monday - pd.Timedelta(7, "D")

        def at_time(clock, day=friday):
            return day + pd.Timedelta(clock)

        def seed(*rows):
            entries = k.load_time_entries().iloc[0:0]
            for ident, start, end in rows:
                entries = k.add_entry(entries, at_time(start), at_time(end), id=ident,
                                      description=ident, project="A", category="C",
                                      major_task="T")
            k.save_time_entries(entries)

        def stored(ident):
            row = k.load_time_entries().set_index("id").loc[ident]
            return row["start"], row["end"]

        def span(start, end, day=friday):
            return k.iso_stamp(at_time(start, day)), k.iso_stamp(at_time(end, day))

        def page():
            at = AppTest.from_file(str(sb.dashboard / "pages" / "8_Time_Tracker.py"),
                                   default_timeout=60)
            at.session_state["tt_jump_to"] = friday.date()
            return at

        def panel_save(ident, **typed):
            at = page()
            at.session_state["tt_selected"] = ("tracked", ident)
            at.run()
            for box, value in typed.items():
                if box == "date":
                    at.date_input(key=f"tt_sel_date_{ident}").set_value(value)
                else:
                    at.text_input(key=f"tt_sel_{box}_{ident}").set_value(value)
            at.button(key=f"tt_sel_save_{ident}").click().run()
            return len(at.exception), stored(ident), len(at.error)

        long_rows = (("te_day", "14:00:00", "14:30:00"), ("te_night", "17:00:05", "33:00:07"),
                     ("te_days", "17:00:05", "81:00:07"))  # Friday 17:00 to Monday 09:00
        seed(*long_rows)
        results.append(check("block panel: an End typed before the Start is refused",
                             panel_save("te_day", end="13:00"),
                             (0, span("14:00:00", "14:30:00"), 1)))
        for ident, start, end in long_rows[1:]:
            results.append(check(f"block panel: retagging {ident} keeps its long span",
                                 panel_save(ident, e_desc="edited"), (0, span(start, end), 0)))
        thursday = friday - pd.Timedelta(1, "D")
        results.append(check("block panel: moving a multi-day entry moves both ends",
                             panel_save("te_days", date=thursday.date()),
                             (0, span("17:00:05", "81:00:07", day=thursday), 0)))

        real_editor, keys, edits = streamlit.data_editor, {}, {}

        def editor(data, *a, **kw):
            out = real_editor(data, *a, **kw)
            grid = str(kw.get("key", "")).split("_")[1]
            keys.setdefault(grid, []).append(kw["key"])
            if edits.get(grid):
                out = out.copy()
                for (row, col), value in edits[grid].items():
                    out.at[row, col] = value
            return out

        real_save, real_away, real_ack = k.save_time_entries, ka.away_periods, ka.acknowledge
        acknowledged = []

        def locked(frame):
            raise PermissionError("open in Excel")

        streamlit.data_editor = editor
        try:
            def table_save(changes):
                seed(*long_rows)
                edits["editor"] = changes
                at = page().run()
                before = keys["editor"][-1]
                at.button(key=f"tt_save_{week.date()}").click().run()
                edits.clear()
                return (len(at.exception), [stored(i) for i, *_ in long_rows],
                        keys["editor"][-1] != before)

            day, night, days = (span(s, e) for _, s, e in long_rows)
            results.append(check("week table: editing one row leaves the long ones alone",
                                 table_save({(0, "End"): time(15)}),
                                 (0, [span("14:00:00", "15:00:00"), night, days], True)))
            results.append(check("week table: a new Start leaves a multi-day End where it was",
                                 table_save({(2, "Start"): time(18)}),
                                 (0, [day, night, span("18:00:00", "81:00:07")], True)))
            results.append(check("week table: a new End on a multi-day entry is read from its Date",
                                 table_save({(2, "End"): time(18)}),
                                 (0, [day, night, span("17:00:05", "18:00:00")], True)))

            k.save_planner_blocks(k.add_planner_block(
                k.load_planner_blocks(), at_time("08:00:00"), at_time("09:00:00"), id="pb_a",
                description="planned"))
            at = page().run()
            edits["track"] = {(0, "Track"): True}
            before, n = keys["track"][-1], len(k.load_time_entries())
            at.button(key=f"tt_track_add_{week.date()}").click().run()
            edits.clear()
            results.append(check("calendar grid: adding the ticked rows renews the grid",
                                 (len(k.load_time_entries()) - n,
                                  before.rsplit("_", 1)[1], keys["track"][-1].rsplit("_", 1)[1]),
                                 (1, "0", "1")))
            before = keys["push"][-1]
            at.button(key=f"tt_push_go_{week.date()}").click().run()
            results.append(check("push grid: writing the ticked rows renews the grid",
                                 (len(at.exception), before.rsplit("_", 1)[1],
                                  keys["push"][-1].rsplit("_", 1)[1]), (0, "0", "1")))

            # --- time_entries.csv open in Excel
            at = page()
            at.session_state["tt_selected"] = ("new", "new")
            at.run()
            at.text_input(key="tt_sel_start_new").set_value("10:00")
            at.text_input(key="tt_sel_end_new").set_value("10:20")
            at.text_input(key="tt_sel_e_desc_new").set_value("typed")
            k.save_time_entries = locked
            for button in ("tt_sel_add_new", "tt_sel_again_new"):
                at.button(key=button).click().run()
                errors = len(at.error)
                at.run()
                results.append(check(f"block panel: {button} on a locked file keeps what was typed",
                                     (errors, [at.text_input(key=f"tt_sel_{b}_new").value
                                               for b in ("start", "end", "e_desc")],
                                      "tt_jump_to" in at.session_state),
                                     (1, ["10:00", "10:20", "typed"], False)))
            k.save_time_entries = real_save
            at.button(key="tt_sel_add_new").click().run()
            results.append(check("block panel: once unlocked the entry is added and it closes",
                                 ((k.load_time_entries()["description"] == "typed").sum(),
                                  "tt_selected" in at.session_state), (1, False)))

            for button in ("tt_resume", "tt_start"):
                real_save(k.load_time_entries().iloc[0:0])
                at = page()
                at.session_state["tt_paused"] = {
                    "description": "paused work", "project": "A", "category": "",
                    "major_task": "", "tool": "", "special_project": ""}
                at.run()
                k.save_time_entries = locked
                at.button(key=button).click().run()
                kept = (len(at.exception), len(at.error), "tt_paused" in at.session_state,
                        "tt_jump_to" in at.session_state)
                k.save_time_entries = real_save
                at.button(key=button).click().run()
                results.append(check(f"{button}: the paused card goes only once the timer is saved",
                                     (kept, len(at.exception), "tt_paused" in at.session_state,
                                      k.running_entry(k.load_time_entries()) is not None),
                                     ((0, 1, True, False), 0, False, True)))

            now = pd.Timestamp.now().floor("s")
            real_save(k.start_entry(k.load_time_entries().iloc[0:0], now - pd.Timedelta(3, "h")))
            at = page().run()
            k.save_time_entries = locked
            at.button(key="tt_pause").click().run()
            kept = (len(at.exception), len(at.error), "tt_paused" in at.session_state)
            k.save_time_entries = real_save
            at.button(key="tt_pause").click().run()
            results.append(check("tt_pause: the paused card appears only once the stop is saved",
                                 (kept, len(at.exception), "tt_paused" in at.session_state,
                                  k.running_entry(k.load_time_entries())),
                                 ((0, 1, False), 0, True, None)))

            real_save(k.start_entry(k.load_time_entries().iloc[0:0], now - pd.Timedelta(3, "h")))
            gap = {"kind": "idle", "minutes": 60,
                   "from": (now - pd.Timedelta(2, "h")).to_pydatetime(),
                   "to": (now - pd.Timedelta(1, "h")).to_pydatetime()}
            ka.away_periods = lambda *a, **kw: [] if acknowledged else [gap]
            ka.acknowledge = acknowledged.append
            at = page().run()
            k.save_time_entries = locked
            at.button(key="tt_away_cut_stop").click().run()
            results.append(check("away cut: a locked file leaves the question open",
                                 (len(at.exception), len(at.error), len(acknowledged)), (0, 1, 0)))
            k.save_time_entries = real_save
            at.button(key="tt_away_cut_stop").click().run()
            results.append(check("away cut: once written it is acknowledged",
                                 (len(at.exception), len(acknowledged),
                                  k.running_entry(k.load_time_entries())), (0, 1, None)))
        finally:
            streamlit.data_editor = real_editor
            k.save_time_entries = real_save
            ka.away_periods, ka.acknowledge = real_away, real_ack
    return results


def test_activity_recording_starts_with_the_dashboard():
    """Any page starts the activity recorder, not only the Time Tracker, and a stretch nobody
    recorded is offered unticked: it can hold hours of real work."""
    results = []
    import threading
    import time
    from streamlit.testing.v1 import AppTest
    import streamlit

    def watchers():
        return [t for t in threading.enumerate() if t.name == "kpi-activity-watcher"]

    with _Sandbox() as sb:
        shutil.copytree(Path(__file__).resolve().parent.parent / "Data", sb.path / "Data",
                        dirs_exist_ok=True)
        k, ka = sb.imports("kpi_data", "kpi_activity")
        k.create_current_year = lambda today=None: None
        streamlit.cache_resource.clear()  # an earlier test's recorder would be handed back
        before = watchers()
        now = pd.Timestamp.now().floor("s")

        def ago(hours):
            return k.iso_stamp(now - pd.Timedelta(int(hours * 60), "min"))

        ka.save_state({"idle_minutes": 5, "acknowledged_until": None,
                       "watch": [{"from": ago(14), "to": ago(13)}],
                       "idle": [{"from": ago(13.8), "to": ago(13.6)}]})
        entries = k.load_time_entries()
        k.save_time_entries(k.start_entry(entries[~entries["running"]],
                                          now - pd.Timedelta(14, "h"), description="overnight"))
        try:
            at = AppTest.from_file(str(sb.dashboard / "KPI_Report.py"),
                                   default_timeout=60).run()
            time.sleep(0.5)
            results.append(check("activity recorder: running after a page that isn't the tracker",
                                 (len(at.exception), len(watchers()) - len(before),
                                  len(ka.load_state()["watch"])), (0, 1, 2)))
            at.switch_page("pages/8_Time_Tracker.py").run()
            cuts = [list(d.value["Cut"]) for d in at.data_editor if "Cut" in d.value.columns]
            results.append(check("away panel: idle ticked, unrecorded time not",
                                 (len(at.exception), cuts), (0, [[True, False]])))
        finally:
            for t in watchers():
                if t not in before:
                    t.stop()
            streamlit.cache_resource.clear()
    return results


def test_time_tracker_panel_adds_a_backdated_entry():
    """"Add as new entry" writes the boxes' date and times under the clicked block's tags, as a
    second entry, and never touches the block that was clicked."""
    results = []
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k = _tracker_and_planner_sandbox(sb)
        today = pd.Timestamp.now().normalize()
        earlier = today - pd.Timedelta(8, "D")  # always a week before this one

        def at_time(clock, day=today):
            return day + pd.Timedelta(clock)

        tags = dict(description="report", project="A", category="C", major_task="T",
                    tool="Alpha", special_project="S")
        entries = k.add_entry(k.load_time_entries(), at_time("09:00:17"), at_time("10:00:43"),
                              id="te_a", notes="only on the original", **tags)
        k.save_time_entries(entries)
        original = k.load_time_entries().set_index("id").loc["te_a", k.TIME_ENTRY_COLS[1:]]

        at = AppTest.from_file(str(sb.dashboard / "pages" / "8_Time_Tracker.py"), default_timeout=60)

        def add(start=None, end=None, day=None):
            """Open te_a, type into its boxes, press the button. Returns (the entries it
            added, whether te_a is unchanged, the refusals shown)."""
            before = set(k.load_time_entries()["id"])
            at.session_state["tt_selected"] = ("tracked", "te_a")
            at.run()
            if start:
                at.text_input(key="tt_sel_start_te_a").set_value(start)
            if end:
                at.text_input(key="tt_sel_end_te_a").set_value(end)
            if day:
                at.date_input(key="tt_sel_date_te_a").set_value(day.date())
            at.button(key="tt_sel_add_te_a").click().run()
            stored = k.load_time_entries().set_index("id")
            new = stored.loc[[i for i in stored.index if i not in before]]
            untouched = stored.loc["te_a", k.TIME_ENTRY_COLS[1:]].equals(original)
            refused = [e.value for e in at.error]
            if refused:  # close, so the next call starts from the block's own times
                at.button(key="tt_sel_close_te_a").click().run()
            return new, untouched, refused

        def span(start, end, day=today, end_day=None):
            return (k.iso_stamp(at_time(start, day)), k.iso_stamp(at_time(end, end_day or day)))

        def outcome(result):
            new, untouched, refused = result
            return [(r["start"], r["end"]) for _, r in new.iterrows()], untouched, len(refused)

        results.append(check("add as new: unchanged date and times are refused",
                             outcome(add()), ([], True, 1)))
        results.append(check("add as new: an unreadable time is refused",
                             outcome(add(start="soon")), ([], True, 1)))
        results.append(check("add as new: an End typed before the Start is refused",
                             outcome(add(start="14:00", end="13:00")), ([], True, 1)))
        results.append(check("add as new: the same day at other times",
                             outcome(add(start="10:30", end="10:40")),
                             ([span("10:30:00", "10:40:00")], True, 0)))
        results.append(check("add as new: a short stretch over midnight",
                             outcome(add(start="23:50", end="00:10")),
                             ([span("23:50:00", "00:10:00",
                                    end_day=today + pd.Timedelta(1, "D"))], True, 0)))

        new, untouched, refused = add(day=earlier)
        results.append(check("add as new: another day keeps the block's own times",
                             outcome((new, untouched, refused)),
                             ([span("09:00:17", "10:00:43", day=earlier)], True, 0)))
        results.append(check("add as new: the tags and description come along, the note doesn't",
                             {c: new.iloc[0][c] for c in [*tags, "notes"]}, {**tags, "notes": ""}))
        results.append(check("add as new: the new entry has its own id",
                             new.index[0].startswith("te_") and new.index[0] != "te_a", True))
        results.append(check("add as new: the calendar moves to the new entry's week",
                             k.week_start_of(at.date_input(key="tt_week_pick").value),
                             k.week_start_of(earlier)))

        k.save_time_entries(k.start_entry(k.load_time_entries(), pd.Timestamp.now()))
        running_id = k.running_entry(k.load_time_entries())["id"]
        at = AppTest.from_file(str(sb.dashboard / "pages" / "8_Time_Tracker.py"), default_timeout=60)
        at.session_state["tt_selected"] = ("tracked", running_id)
        at.run()
        results.append(check("add as new: off for the running timer, whose End can't be typed",
                             (len(at.exception), at.button(key=f"tt_sel_add_{running_id}").disabled),
                             (0, True)))
    return results


def test_time_tracker_panel_opens_empty():
    """"Add an entry" opens the block panel with no block behind it, and a calendar click then
    replaces it outright. AppTest can't click a chart, so the click stands in at
    kc.calendar_selection and the page's own click handling runs from there."""
    results = []
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k = _tracker_and_planner_sandbox(sb)
        charts = sb.imports("kpi_charts")
        click = []
        charts.calendar_selection = lambda event: click[0] if click else None
        today = pd.Timestamp.now().normalize()
        k.save_time_entries(k.add_entry(
            k.load_time_entries(), today + pd.Timedelta("09:00:17"),
            today + pd.Timedelta("10:00:43"), id="te_a", description="report", project="A"))

        at = AppTest.from_file(str(sb.dashboard / "pages" / "8_Time_Tracker.py"), default_timeout=60)

        def keys():
            return {b.key for b in at.button}

        def boxes(ident):
            return tuple(at.text_input(key=f"tt_sel_{f}_{ident}").value
                         for f in ("start", "end", "e_desc"))

        at.run()
        at.button(key="tt_add_open").click().run()
        results.append(check("empty panel: opens with blank times and description, on today",
                             (boxes("new"), at.date_input(key="tt_sel_date_new").value),
                             (("", "", ""), today.date())))
        results.append(check("empty panel: no Save or Delete, and the open button is off",
                             ("tt_sel_save_new" in keys(), "tt_sel_delete_new" in keys(),
                              at.button(key="tt_add_open").disabled), (False, False, True)))
        results.append(check("empty panel: untouched boxes aren't flagged as errors",
                             sum("Not a time" in c.value for c in at.caption), 0))
        at.button(key="tt_sel_add_new").click().run()
        results.append(check("empty panel: adding without times writes nothing",
                             (len(at.error), len(k.load_time_entries())), (1, 1)))

        at.text_input(key="tt_sel_start_new").set_value("14:00")
        at.text_input(key="tt_sel_end_new").set_value("14:10")
        at.text_input(key="tt_sel_e_desc_new").set_value("forgot the clock")
        at.button(key="tt_sel_add_new").click().run()
        stored = k.load_time_entries()
        new = stored[stored["id"] != "te_a"]
        results.append(check("empty panel: adds what was typed, as its own entry",
                             [(r["start"], r["end"], r["description"]) for _, r in new.iterrows()],
                             [(k.iso_stamp(today + pd.Timedelta("14:00:00")),
                               k.iso_stamp(today + pd.Timedelta("14:10:00")), "forgot the clock")]))
        results.append(check("empty panel: closes once the entry is added",
                             "tt_sel_add_new" in keys(), False))

        at.button(key="tt_add_open").click().run()
        results.append(check("empty panel: reopens empty after an add", boxes("new"), ("", "", "")))
        at.text_input(key="tt_sel_start_new").set_value("15:00")
        at.text_input(key="tt_sel_e_desc_new").set_value("half typed").run()
        click[:] = [("tracked", "te_a")]
        at.run()
        results.append(check("empty panel: a click swaps in that block and nothing typed stays",
                             (boxes("te_a"), "tt_sel_add_new" in keys()),
                             (("09:00", "10:00", "report"), False)))
        click[:] = []
        at.button(key="tt_add_open").click().run()
        results.append(check("empty panel: opening it from a block starts blank again",
                             (boxes("new"), "tt_sel_save_te_a" in keys()), (("", "", ""), False)))

        at.text_input(key="tt_sel_e_desc_new").set_value("from nothing")
        at.button(key="tt_sel_again_new").click().run()
        running = k.running_entry(k.load_time_entries())
        results.append(check("empty panel: can start a timer from the typed fields",
                             (len(at.exception), running["description"]), (0, "from nothing")))

        at.segmented_control(key="tt_cal_view").set_value("Day").run()
        at.segmented_control(key="tt_cal_day").set_value(2).run()
        at.button(key="tt_add_open").click().run()
        results.append(check("empty panel: in Day view it opens on the day shown",
                             at.date_input(key="tt_sel_date_new").value,
                             (k.week_start_of(today) + pd.Timedelta(2, "D")).date()))
    return results


def test_planner_delete():
    """Both Planner deletes ask first, same setup as test_special_projects_page."""
    results = []
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k = _tracker_and_planner_sandbox(sb)
        today = pd.Timestamp.now().normalize()
        blocks = k.load_planner_blocks()
        for ident, start, end in (("pb_a", 9, 10), ("pb_b", 11, 12), ("pb_c", 0, None)):
            blocks = k.add_planner_block(
                blocks, today + pd.Timedelta(start, "h"),
                None if end is None else today + pd.Timedelta(end, "h"), id=ident, description=ident)
        k.save_planner_blocks(blocks)

        def stored():
            return sorted(k.load_planner_blocks()["id"])

        page = str(sb.dashboard / "pages" / "10_Planner.py")
        at = AppTest.from_file(page, default_timeout=60)
        at.session_state["pl_view"] = "Week"
        at.session_state["pl_block_selected"] = ("planner", "pb_a")
        at.run().button(key="pl_blk_delete_pb_a").click().run()
        results.append(check("Planner week: Delete asks first and removes nothing",
                              (len(at.exception), _asking(at), stored()),
                              (0, 1, ["pb_a", "pb_b", "pb_c"])))
        at.button(key="pl_blk_close_pb_a").click().run()
        at.session_state["pl_block_selected"] = ("planner", "pb_a")
        at.run()
        results.append(check("Planner week: a reopened block isn't still asking to be deleted",
                              _asking(at), 0))
        at.button(key="pl_blk_delete_pb_a").click().run()
        at.button(key="pl_ask_block_yes").click().run()
        results.append(check("Planner week: 'Yes, delete' removes that block only",
                              (len(at.exception), _asking(at), stored()), (0, 0, ["pb_b", "pb_c"])))

        at = AppTest.from_file(page, default_timeout=60)
        at.session_state["pl_month_selected"] = today.date()
        at.run().button(key="pl_item_delete_pb_b").click().run()
        results.append(check("Planner month: Delete asks once, not on every item, and removes "
                              "nothing", (len(at.exception), _asking(at), stored()),
                              (0, 1, ["pb_b", "pb_c"])))
        at.button(key="pl_day_close").click().run()
        at.session_state["pl_month_selected"] = today.date()
        at.run()
        results.append(check("Planner month: a reopened day isn't still asking to delete",
                              _asking(at), 0))
        at.button(key="pl_item_delete_pb_c").click().run()
        at.button(key="pl_ask_item_keep").click().run()
        results.append(check("Planner month: 'Keep it' withdraws the question and keeps the item",
                              (_asking(at), stored()), (0, ["pb_b", "pb_c"])))
        at.button(key="pl_item_delete_pb_b").click().run()
        at.button(key="pl_ask_item_yes").click().run()
        results.append(check("Planner month: 'Yes, delete' removes that item only",
                              (len(at.exception), _asking(at), stored()), (0, 0, ["pb_c"])))
    return results


def test_pages_with_an_unreadable_store():
    """A page that can't read a JSON store says so, keeps working and leaves the file alone,
    same setup as test_special_projects_page."""
    results = []
    import json
    from streamlit.proto.WidgetStates_pb2 import WidgetState
    from streamlit.testing.v1 import AppTest
    cut_off = b'{"Alpha": ['
    with _Sandbox() as sb:
        k = _tracker_and_planner_sandbox(sb)
        sb.imports("kpi_gains_editor")
        k.save_goals(pd.DataFrame([_rating_row("Alpha"), _rating_row("Beta")]))
        _write_test_gains_workbook(k.GAINS_PATH, [{"ID": "SP01", "Project": "Alpha"}], {})

        def page(name):
            return AppTest.from_file(str(sb.dashboard / "pages" / name), default_timeout=60)

        def named(at, path):
            return any(path.name in e.value for e in at.error)

        def run_sending(at, widget_id, value):
            """Run with a value AppTest can't type itself (a new tag, a grid edit), sent the
            way the browser would, along with whatever else was set or clicked."""
            states = at._tree.get_widget_states()
            for state in [s for s in states.widgets if s.id == widget_id]:
                states.widgets.remove(state)
            states.widgets.append(WidgetState(id=widget_id, string_value=value))
            return at._run(states)

        k.CUSTOM_TAGS_PATH.write_bytes(cut_off)
        at = page("8_Time_Tracker.py").run()
        at.text_input(key="tt_desc").set_value("still timed")
        at.button(key="tt_start").click()
        run_sending(at, at.selectbox(key="tt_tool").id, "A tool typed just now")
        running = k.running_entry(k.load_time_entries())
        results.append(check("Time Tracker: unreadable custom tags don't block the timer",
                              (len(at.exception), named(at, k.CUSTOM_TAGS_PATH),
                               None if running is None else (running["description"], running["tool"]),
                               k.CUSTOM_TAGS_PATH.read_bytes()),
                              (0, True, ("still timed", "A tool typed just now"), cut_off)))
        k.CUSTOM_TAGS_PATH.unlink()

        k.TASKS_PATH.write_bytes(cut_off)
        today = pd.Timestamp.now().normalize()
        k.save_planner_blocks(k.add_planner_block(
            k.load_planner_blocks(), today + pd.Timedelta(9, "h"), today + pd.Timedelta(10, "h"),
            id="pb_a", special_project="Alpha", sp_task_id="task-1"))
        at = page("10_Planner.py")
        at.session_state["pl_view"] = "Week"
        at.session_state["pl_block_selected"] = ("planner", "pb_a")
        at.run().button(key="pl_blk_save_pb_a").click().run()
        results.append(check("Planner: saving a block keeps its task link while the task list "
                              "can't be read",
                              (len(at.exception), named(at, k.TASKS_PATH),
                               list(k.load_planner_blocks()["sp_task_id"]),
                               k.TASKS_PATH.read_bytes()),
                              (0, True, ["task-1"], cut_off)))

        def stored():
            return (sorted(k.load_goals()["Project"]),
                    list(k.load_gains_sheets()["Overview"]["Project"]), k.TASKS_PATH.read_bytes())

        unchanged = (["Alpha", "Beta"], ["Alpha"], cut_off)

        def refused(at):
            return sum("renaming would leave the checklist behind" in e.value for e in at.error)

        at = page("2_Special_Projects.py")
        at.session_state["selected_project_name"] = "Alpha"
        at.run().toggle(key="edit_goal_toggle_Alpha").set_value(True).run()
        next(w for w in at.text_input if w.label == "Project name").set_value("Gamma")
        next(b for b in at.button if b.label == "💾 Save project").click().run()
        results.append(check("Special Projects: a rename is refused while the task list can't "
                              "be read", (len(at.exception), refused(at), stored()),
                              (0, 1, unchanged)))

        at = page("2_Special_Projects.py")
        at.session_state["show_ratings_table"] = True
        at.run()
        grid = next(e for e in at.dataframe if "goals_editor" in e.proto.id)
        next(b for b in at.button
             if b.label == "💾 Save changes to Special_Projects_Ratings.xlsx").click()
        run_sending(at, grid.proto.id, json.dumps(
            {"edited_rows": {"0": {"Project": "Gamma"}}, "added_rows": [], "deleted_rows": []}))
        results.append(check("Special Projects: the ratings table refuses a rename too",
                              (len(at.exception), refused(at), stored()), (0, 1, unchanged)))
    return results


def test_cache_keeps_no_failed_read():
    """kpi_cache: what was read while a file was locked, or on another day, or from another
    calendar address, isn't served afterwards."""
    results = []
    import json
    from datetime import timedelta
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k = _tracker_and_planner_sandbox(sb)
        kcache, cal = sb.imports("kpi_cache", "kpi_calendar")

        # --- a workbook locked for one read, its mtime unchanged ---
        k.load_publications()  # its first load writes the seed file, which would change the CV key
        period = {"label": "P1", "file": "wb.xlsx", "sheet": "s", "meetings_sheet": "m",
                  "start": pd.Timestamp("2026-10-15"), "end": pd.Timestamp("2027-10-15")}
        projects = pd.DataFrame({"Project tag": ["DNA_001"], "Closing Day": [pd.NaT]})
        reads, failure = [], [PermissionError(13, "locked")]

        def load_projects(path, sheet):
            reads.append(path)
            if failure[0]:
                raise failure[0]
            return projects

        real = (k.discover_periods, k.load_projects, k.load_expected_gains, k.cv_role_metrics)
        k.discover_periods, k.load_projects = lambda: [period], load_projects
        k.load_expected_gains = lambda goals, tools, lookup: sorted(lookup)

        def cv_role_metrics(periods, load_projects_fn=load_projects, **_):
            try:
                return len(load_projects_fn(periods[0]["file"], periods[0]["sheet"]))
            except Exception:
                return 0

        k.cv_role_metrics = cv_role_metrics
        real_date = kcache.date
        try:
            for name, call, partial, whole in (
                    ("build_project_lookup", lambda: sorted(kcache.build_project_lookup()),
                     [], ["DNA_001"]),
                    ("load_expected_gains", kcache.load_expected_gains, [], ["DNA_001"]),
                    ("cv_role_metrics", kcache.cv_role_metrics, 0, 1)):
                kcache.st.cache_data.clear()
                failure[0] = PermissionError(13, "locked")
                while_locked = call()
                failure[0] = None
                after = call()
                reads.clear()
                results.append(check(f"kcache.{name}: a locked workbook is skipped but not "
                                      "remembered; the full result is",
                                      (while_locked, after, call(), reads),
                                      (partial, whole, whole, [])))
            tomorrow = real_date.today() + timedelta(1)
            kcache.date = type("Tomorrow", (), {"today": staticmethod(lambda: tomorrow)})
            kcache.cv_role_metrics()
            results.append(check("kcache.cv_role_metrics: worked out again on a new day",
                                  len(reads), 1))
            failure[0] = KeyError("Closing Day")
            kcache.st.cache_data.clear()
            kcache.build_project_lookup()
            reads.clear()
            kcache.build_project_lookup()
            results.append(check("kcache.build_project_lookup: a malformed sheet isn't re-read "
                                  "every time", reads, []))
        finally:
            (k.discover_periods, k.load_projects, k.load_expected_gains,
             k.cv_role_metrics) = real
            kcache.date = real_date
            kcache.st.cache_data.clear()

        # --- the pins ---
        k.add_custom_tags(projects=["DNA_001", "DNA_002"])
        k.save_tracker_prefs(pinned_projects=["DNA_001"], hide_finished=False)
        good = k.TRACKER_PREFS_PATH.read_bytes()
        at = AppTest.from_file(str(sb.dashboard / "pages" / "8_Time_Tracker.py"),
                               default_timeout=60).run()
        shown = [at.multiselect(key="tt_pins").value]
        k.TRACKER_PREFS_PATH.write_bytes(b'{"pinned')
        at.run()
        results.append(check("Time Tracker: unreadable prefs are named, the pin controls are "
                              "withheld and the file is left alone",
                              (len(at.exception),
                               any(k.TRACKER_PREFS_PATH.name in e.value for e in at.error),
                               [m.key for m in at.multiselect if m.key == "tt_pins"],
                               k.TRACKER_PREFS_PATH.read_bytes()), (0, True, [], b'{"pinned')))
        k.TRACKER_PREFS_PATH.write_bytes(good)
        at.run()
        shown.append(at.multiselect(key="tt_pins").value)
        results.append(check("Time Tracker: the pins come back once the file can be read",
                              (len(at.exception), shown, at.checkbox(key="tt_hide_finished").value,
                               json.loads(k.TRACKER_PREFS_PATH.read_text(encoding="utf-8"))),
                              (0, [["DNA_001"]] * 2, False,
                               {"pinned_projects": ["DNA_001"], "hide_finished": False})))

        # --- the calendar ---
        fetches = []

        def unreachable(url):
            fetches.append(url)
            raise cal.CalendarError("offline")

        stub, cal.load_calendar = cal.load_calendar, unreachable
        try:
            answers = [kcache.fetch_calendar("https://a/x.ics") for _ in range(3)]
            results.append(check("kcache.fetch_calendar: an unreachable calendar is asked once",
                                  (answers, len(fetches)), ([(None, "offline")] * 3, 1)))
            cal.save_settings(url="https://a/x.ics")
            planner = AppTest.from_file(str(sb.dashboard / "pages" / "10_Planner.py"),
                                        default_timeout=60).run()
            fetches.clear()
            planner.run()
            before = len(fetches)
            planner.button(key="pl_cal_refresh").click().run()
            results.append(check("Planner: only Refresh asks an unreachable calendar again",
                                  (len(planner.exception), before, len(fetches),
                                   any("offline" in w.value for w in planner.warning)),
                                  (0, 0, 1, True)))
        finally:
            cal.load_calendar = stub
            kcache.fetch_calendar.clear()

        cal.CACHE_PATH.write_text("BEGIN:VCALENDAR", encoding="utf-8")
        cal.save_settings(url="https://a/x.ics", email="me@example.org")
        kept = cal.CACHE_PATH.exists()
        cal.save_settings(url="https://b/y.ics")
        results.append(check("save_settings: the offline copy goes when the address changes, "
                              "not before", (kept, cal.CACHE_PATH.exists()), (True, False)))
    return results


def test_data_health_page():
    """One unreadable file costs Data Health only the checks that need it, and each hint names a
    place that has the fix. Same setup as test_special_projects_page."""
    results = []
    from streamlit.testing.v1 import AppTest
    today = pd.Timestamp.now().normalize()
    begun = today - pd.Timedelta(200, "D")
    label = str(today.year)
    with _Sandbox() as sb:
        k, g, _ = sb.imports("kpi_data", "kpi_gains_editor", "kpi_cache")
        _write_empty_timelog(k)
        k.save_tools(pd.DataFrame([{**dict.fromkeys(k.TOOLS_COLS, ""), "Name": "Lonely tool",
                                    "Delivered": False, "Active": True}]))
        k.save_goals(pd.DataFrame([
            _rating_row("Alpha"), _rating_row("Closed", Completed="2026-01-01")]))
        _write_test_gains_workbook(k.GAINS_PATH, [
            {"ID": "SP01", "Project": "Alpha"}, {"ID": "SP02", "Project": "Closed"}], {})
        k.save_project_tasks({name: [_task(f"{name} task", due="2020-01-01")]
                              for name in ("Alpha", "Closed", "Deleted")})
        workbook = k.DATA_DIR / f"KPI_{label}.xlsx"
        with pd.ExcelWriter(workbook) as writer:
            pd.DataFrame([{
                "Project tag": "STAT_001", "Project Trigger": "User Request",
                "Short Description": "d", "Register Project": begun, "Begining": begun,
                "First User Meeting/Shared Data": begun + pd.Timedelta(9, "D"),
                "Final Report Sent": None, "Closing Day": None, "Hours in Timesheet": 5,
                "Number of Meetings": 1, "Number of Reports": 1,
            }]).to_excel(writer, sheet_name=f"{label}_CALENDAR", index=False)
            pd.DataFrame({"Grupo": [], "Meeting Outputs": []}).to_excel(
                writer, sheet_name=f"{label}_CALENDAR_meetings", index=False)

        def page():
            return AppTest.from_file(str(sb.dashboard / "pages" / "9_Data_Health.py"),
                                     default_timeout=60).run()

        def seen(at):
            """Which checks found their planted problem, then how many read "Not checked"."""
            text = " ".join(m.value for m in at.markdown)
            return (len(at.exception),
                    [name for name, planted in (
                        ("dates", "work started before first contact"),
                        ("attention", "no hours ever logged"), ("tasks", "Alpha task"),
                        ("gains", "Lonely tool")) if planted in text],
                    sum(c.value.startswith("Not checked") for c in at.caption))

        every = ["dates", "attention", "tasks", "gains"]
        at = page()
        results.append(check("Data Health: every planted problem is listed",
                              (seen(at), len(at.error)), ((0, every, 0), 0)))
        results.append(check("Data Health: tasks of a finished or deleted project are left out",
                              [name for name in ("Closed task", "Deleted task")
                               if any(name in m.value for m in at.markdown)], []))

        for what, path, junk, expected in (
                ("an ANSI time log", k.TIMELOG_PATH,
                 k.TIMELOG_PATH.read_bytes() + "é".encode("cp1252"),
                 (0, ["dates", "tasks", "gains"], 2)),
                ("a damaged period workbook", workbook, b"junk", (0, ["tasks"], 2)),
                ("a damaged ratings sheet", k.GOALS_PATH, b"junk",
                 (0, ["dates", "attention"], 1)),
                ("a damaged gains.xlsx", k.GAINS_PATH, b"junk",
                 (0, ["dates", "attention", "tasks"], 0)),
                ("an ANSI time_entries.csv", k.TIME_ENTRIES_PATH, "id;é".encode("cp1252"),
                 (0, every, 0)),
                ("an empty time_entries.csv", k.TIME_ENTRIES_PATH, b"", (0, every, 0))):
            before = path.read_bytes() if path.exists() else None
            path.write_bytes(junk)
            at = page()
            told = [e.value for e in at.error] + [
                m.value for m in at.markdown if m.value.startswith("- Couldn't read")]
            results.append(check(f"Data Health: {what} costs only the checks that need it",
                                  (seen(at), any(path.name in t or "KPI workbooks" in t for t in told),
                                   len(at.success)), (expected, True, 0)))
            if before is None:
                path.unlink()
            else:
                path.write_bytes(before)

        real_projects = k.load_projects

        def locked(*args, **kwargs):
            raise PermissionError(13, "Permission denied")

        import streamlit as st
        k.load_projects = locked
        st.cache_data.clear()
        try:
            at = page()
        finally:
            k.load_projects = real_projects
            st.cache_data.clear()
        results.append(check("Data Health: a period workbook locked after its sheets were found",
                              (seen(at), [workbook.name in e.value for e in at.error]),
                              ((0, ["tasks", "gains"], 2), [True])))

        def add_all(at):
            return next(b for b in at.button if "Add a gains-store row" in b.label).click().run()

        real_save, k.save_gains_sheets = k.save_gains_sheets, locked
        try:
            at = add_all(page())
        finally:
            k.save_gains_sheets = real_save
        results.append(check("Data Health: a locked gains.xlsx is reported after the button",
                              (len(at.exception), sum("weren't added: Lonely tool" in w.value
                                                      for w in at.warning)), (0, 1)))
        at = add_all(page())
        results.append(check("Data Health: ...and so is a row that was added",
                              (len(at.exception), [s.value for s in at.success],
                               "Lonely tool" in list(k.load_gains_sheets()["Overview"]["Project"])),
                              (0, ["Added a gains-store row for 1 development."], True)))
        results.append(check("Data Health: the message is shown once",
                              len(at.run().success), 0))

        import kpi_cache as kcache
        real_weeks = kcache.unsent_weeks
        merge = []
        try:
            for n in (0, 1):
                kcache.unsent_weeks = lambda now, n=n: [
                    {"week_start": pd.Timestamp("2026-01-05"), "hours": 1.0, "status": "s",
                     "duplicates": n}]
                merge.append(any("merge them first" in c.value for c in page().caption))
        finally:
            kcache.unsent_weeks = real_weeks
        results.append(check("Data Health: only a duplicated log row brings the merge hint",
                              merge, [False, True]))
    return results


def test_special_projects_page():
    """The page's own wiring, run through AppTest on made-up projects in a sandbox. AppTest
    always runs the whole page, so this can show WHICH rerun an edit asks for, not that the
    browser redrew the right parts."""
    results = []
    import streamlit as st
    from streamlit.testing.v1 import AppTest
    real_rerun, scopes = st.rerun, []

    def rerun(*args, **kwargs):
        scopes.append(kwargs.get("scope", "app"))
        return real_rerun(*args, **kwargs)

    with _Sandbox() as sb:
        k, g, _ = sb.imports("kpi_data", "kpi_gains_editor", "kpi_cache")
        k.save_goals(pd.DataFrame([
            _rating_row("Alpha"), _rating_row("Beta"),
            _rating_row("Closed", Completed="2026-01-01")]))
        _write_test_gains_workbook(k.GAINS_PATH, [
            {"ID": "SP01", "Project": "Alpha"}, {"ID": "SP02", "Project": "Beta"}], {})
        _write_empty_timelog(k)
        parent = _task("parent", due="2020-01-01")
        k.save_project_tasks({
            "Alpha": [parent, _task("child", level=1), _task("sibling")],
            "Beta": [_task("undated")], "Closed": [_task("closed task", due="2020-01-01")],
            "Deleted": [_task("deleted task", due="2020-01-01")]})

        def page(project="Alpha", **state):
            at = AppTest.from_file(str(sb.dashboard / "pages" / "2_Special_Projects.py"),
                                   default_timeout=60)
            at.session_state["selected_project_name"] = project
            for key, value in state.items():
                at.session_state[key] = value
            return at

        def rename(at, new):
            at.toggle(key="edit_goal_toggle_Alpha").set_value(True).run()
            next(w for w in at.text_input if w.label == "Project name").set_value(new)
            return next(b for b in at.button if b.label == "💾 Save project").click().run()

        at = page().run()
        text = " ".join(m.value for m in at.markdown)
        results.append(check("Special Projects page: runs, and Behind lists only open projects "
                              "still on the sheet",
                              (len(at.exception), "#### ⚠️ Behind (1)" in text,
                               "closed task" in text, "deleted task" in text),
                              (0, True, False, False)))

        at = rename(page().run(), "BETA")
        results.append(check("Special Projects page: a name differing only in case is refused",
                              (len(at.error), sorted(k.load_goals()["Project"])),
                              (1, ["Alpha", "Beta", "Closed"])))

        real, g.grid_has_unsaved_edits = g.grid_has_unsaved_edits, lambda _: True
        try:
            at = rename(page().run(), "Gamma")
        finally:
            g.grid_has_unsaved_edits = real
        results.append(check("Special Projects page: a card isn't saved over unsaved grid edits",
                              ([e.value for e in at.error], sorted(k.load_goals()["Project"])),
                              ([g.UNSAVED_GRID_MSG], ["Alpha", "Beta", "Closed"])))

        import streamlit as st
        real = st.data_editor
        st.data_editor = lambda df, **_: df.assign(Project=["  ", *df["Project"][1:]])
        try:
            at = page(show_ratings_table=True).run()
            next(b for b in at.button
                 if b.label == "💾 Save changes to Special_Projects_Ratings.xlsx").click().run()
        finally:
            st.data_editor = real
        results.append(check("Special Projects page: a name blanked in the ratings table is refused",
                              (any("empty project name" in e.value for e in at.error),
                               len(k.load_goals())), (True, 3)))

        at = page().run()
        at.toggle(key="edit_goal_toggle_Alpha").set_value(True).run()
        before = k.load_goals()
        edited = before[k.GOALS_EDIT_COLS].copy()
        edited.loc[edited["Project"] == "Alpha", "Advantages"] = "changed elsewhere"
        k.save_goals(edited)
        at.run()
        next(b for b in at.button if b.label == "💾 Save project").click().run()
        results.append(check("Special Projects page: saving the card keeps a change made under it",
                              k.load_goals().set_index("Project").at["Alpha", "Advantages"],
                              "changed elsewhere"))
        k.save_goals(before[k.GOALS_EDIT_COLS])

        def delivery():
            row = k.load_goals().set_index("Project").loc["Alpha"]
            return bool(row["Delivered"]), row["Delivered to"]

        def save_delivery(ticked):
            at = page().run()
            at.toggle(key="edit_goal_toggle_Alpha").set_value(True).run()
            next(w for w in at.checkbox if w.label == "Delivered").set_value(ticked)
            next(w for w in at.text_input if w.label == "Delivered to").set_value("Lab X")
            next(b for b in at.button if b.label == "💾 Save project").click().run()
            return delivery()

        results.append(check("Special Projects page: unticking Delivered keeps who it was for",
                              (save_delivery(True), save_delivery(False)),
                              ((True, "Lab X"), (False, "Lab X"))))
        stray = before[k.GOALS_EDIT_COLS].copy()
        stray.loc[stray["Project"] == "Alpha", "Delivered to"] = "Lab Y"
        k.save_goals(stray)
        at = page().run()
        results.append(check("Special Projects page: no hand-off line on a project that isn't "
                              "Delivered", any("Lab Y" in c.value for c in at.caption), False))
        at.session_state["show_ratings_table"] = True
        at.run()
        next(b for b in at.button
             if b.label == "💾 Save changes to Special_Projects_Ratings.xlsx").click().run()
        results.append(check("Special Projects page: saving the ratings table keeps it too",
                              delivery(), (False, "Lab Y")))
        k.save_goals(before[k.GOALS_EDIT_COLS])

        st.rerun = rerun
        try:
            first = {}
            for project in ("Alpha", "Beta"):
                at = page(project).run()
                scopes.clear()
                at.button(key=f"add_top_{project}").click().run()
                first[project] = scopes[0]
            results.append(check("Special Projects page: Add task redraws the whole page only "
                                  "when the project is on the timeline", first,
                                  {"Alpha": "app", "Beta": "fragment"}))
            sibling = k.load_project_tasks()["Alpha"][2]["id"]
            at = page(structure_Alpha=True).run()
            moves = []
            for button in ("in", "out"):
                scopes.clear()
                at.button(key=f"{button}_{sibling}").click().run()
                moves.append(scopes[0])
            results.append(check("Special Projects page: moving a task out of or into the top "
                                  "level redraws the whole page", moves, ["app", "app"]))
        finally:
            st.rerun = real_rerun
        at.button(key=f"add_{parent['id']}").click().run()
        results.append(check("Special Projects page: a new sub-task lands after the existing ones",
                              [(t["text"], t["level"]) for t in k.load_project_tasks()["Alpha"]][:4],
                              [("parent", 0), ("child", 1), ("", 1), ("sibling", 0)]))

        at = page(show_ratings_table=True)
        at.query_params["readonly"] = "1"
        at.run()
        table = next(d.value for d in at.dataframe if "Completed" in d.value.columns)
        results.append(check("Special Projects page: the read-only table keeps both dates as text",
                              [pd.api.types.is_datetime64_any_dtype(table[c])
                               for c in ("Completed", "Last Updated")], [False, False]))

        def locked(*_):
            raise PermissionError("open in Excel")

        g.rename_development = locked
        at = rename(page().run(), "Alpha 2")
        results.append(check("Special Projects page: a rename gains.xlsx blocks saves nothing and "
                              "says so",
                              ("Alpha 2" in list(k.load_goals()["Project"]),
                               any("nothing was changed" in e.value for e in at.error)),
                              (False, True)))
    return results


def test_project_years():
    """The "Years" column: how a cell is read, which year is current, and putting one year's
    edited grid back into the whole sheet."""
    results = []
    with _Sandbox() as sb:
        k = sb.imports("kpi_data")
        results.append(check("goal_years: any spacing, or a number from Excel, reads as the same year, sorted",
                              k.goal_years("2027;  2026.0 ; 2026"),
                              ["2026", "2027"]))
        results.append(check("unreadable_years: what isn't a year is kept and reported",
                              (k.unreadable_years("2026–2027; 2026/27"), k.unreadable_years("")),
                              (["2026/27", "2026–2027"], [])))

        # A sheet written before the column existed.
        old = pd.DataFrame([_rating_row("Alpha"), _rating_row("Beta")]).drop(columns="Years")
        old.to_excel(k.GOALS_PATH, sheet_name="Special Projects Ratings", index=False)
        results.append(check("load_goals: no Years column means every project is in the first year",
                              list(k.load_goals()["Years"]), ["2026"] * 2))
        # Typed in Excel a year is a number, and a blank cell makes the column 2026.0.
        typed = pd.DataFrame([_rating_row("Alpha"), _rating_row("Beta"), _rating_row("Both")])
        typed["Years"] = [2026, None, 2027]
        typed.to_excel(k.GOALS_PATH, sheet_name="Special Projects Ratings", index=False)
        results.append(check("load_goals: a year typed in Excel as a number is that year",
                              list(k.load_goals()["Years"]), ["2026", "2026", "2027"]))
        k.save_goals(pd.DataFrame([
            _rating_row("Alpha", Years=""), _rating_row("Beta", Years="2027"),
            _rating_row("Both", Years="2026;2027")]))
        goals = k.load_goals()
        results.append(check("load_goals: a blank Years cell is the first year",
                              list(goals["Years"]),
                              ["2026", "2027", "2026; 2027"]))
        shown = k.goals_for_year(goals, "2027")
        results.append(check("goals_for_year: that year's rows, keeping their labels; "
                              "load_goals keeps all",
                              (list(shown.index), list(shown["Project"]), len(goals),
                               k.project_years(goals)),
                              ([1, 2], ["Beta", "Both"], 3, ["2026", "2027"])))
        # All three share one spot: a year's view spreads only its own.
        results.append(check("goals_for_year: a project alone in its year sits on its stars",
                              k.goals_for_year(goals, "2026").shape[0] == 2 and
                              float(k.goals_for_year(goals.iloc[:2], "2027")["_x"].iloc[0]),
                              3.0))

        periods = [{"label": "2027", "start": pd.Timestamp("2027-01-01")},
                   {"label": "2026", "start": pd.Timestamp("2026-01-01")}]
        results.append(check("current_year: the newest period that has started",
                              [k.current_year(periods, day) for day in
                               ("2026-12-31", "2027-01-01", "2020-01-01")],
                              ["2026", "2027", k.FIRST_PROJECT_YEAR]))

        def gains():
            out = k.load_expected_gains(k.load_goals(), k.load_tools(), {})
            return {key: v.to_csv() if hasattr(v, "to_csv") else repr(v) for key, v in out.items()}

        k.save_tools(pd.DataFrame([_tool_row(k, "Solo")]))
        _write_test_gains_workbook(k.GAINS_PATH, [{"ID": "SP01", "Project": "Alpha"}], {})
        old.to_excel(k.GOALS_PATH, sheet_name="Special Projects Ratings", index=False)
        without = gains()
        k.save_goals(k.load_goals())
        results.append(check("load_expected_gains: the same with and without the Years column",
                              ("Years" in pd.read_excel(k.GOALS_PATH).columns, gains() == without),
                              (True, True)))

        es = sb.imports("export_snapshot")
        now = k.current_year(k.discover_periods())
        k.save_goals(pd.DataFrame([_rating_row("Gamma", Years=now),
                                   _rating_row("Delta", Years="2001")]))
        html = es.special_panel()
        results.append(check("Snapshot: the Special Projects tab says the year and shows only it",
                              (f"Special projects · {now}" in html, "Gamma" in html,
                               "Delta" in html), (True, True, False)))
        k.save_goals(goals)

        # Delete the last shown row and add one: the grid can hand the new row the old label.
        view = goals.loc[[1, 2], k.GOALS_EDIT_COLS].reset_index(drop=True)
        edited = pd.concat([view.iloc[[0]], pd.DataFrame(
            [_rating_row("New", Years="2027")], index=[1])])
        merged = k.merge_year_grid(goals, [1, 2], edited, deleted_rows=[1])
        results.append(check("merge_year_grid: other years untouched, a new row never takes a "
                              "deleted row's label", (list(merged.index), list(merged["Project"]),
                                                      merged.loc[0].fillna("").tolist() ==
                                                      goals.loc[0, k.GOALS_EDIT_COLS].fillna("").tolist()),
                              ([0, 1, 3], ["Alpha", "Beta", "New"], True)))
    return results


def test_special_projects_years():
    """Every save made from one year's view must leave the other year's rows as they were, in
    each year, through AppTest on made-up projects in a sandbox."""
    results = []
    import streamlit as st
    from streamlit.testing.v1 import AppTest
    now, then = "2026", "2025"
    with _Sandbox() as sb:
        k, g, _ = sb.imports("kpi_data", "kpi_gains_editor", "kpi_cache")
        _write_empty_timelog(k)
        k.save_project_tasks({})

        def reset(**years):
            years = years or {"Old": then, "Older": then, "New": now, "Newer": now}
            k.save_goals(pd.DataFrame([_rating_row(n, Years=y, Completed="TBD", Goal=f"g {n}")
                                       for n, y in years.items()]))
            k.save_tools(pd.DataFrame([_tool_row(k, "Solo")]))
            _write_test_gains_workbook(k.GAINS_PATH, [
                {"ID": f"SP0{i}", "Project": n} for i, n in enumerate(years, 1)], {})

        def rows(year=None, but=()):
            """The stored rows of `year` (all of them if None) by name, less those in `but`."""
            goals = k.load_goals()
            if year:
                goals = goals[[year in k.goal_years(v) for v in goals["Years"]]]
            return {r["Project"]: tuple(str(r[c]) for c in k.GOALS_EDIT_COLS)
                    for _, r in goals.iterrows() if r["Project"] not in but}

        def page(year=None, **state):
            at = AppTest.from_file(str(sb.dashboard / "pages" / "2_Special_Projects.py"),
                                   default_timeout=60)
            if year:
                at.session_state["sp_year"] = year
            for key, value in state.items():
                at.session_state[key] = value
            return at.run()

        def button(at, label):
            return next(b for b in at.button if b.label == label)

        def card(year, project, new_name=None, years=None):
            at = page(year, selected_project_name=project)
            at.toggle(key=f"edit_goal_toggle_{project}").set_value(True).run()
            if new_name:
                next(w for w in at.text_input if w.label == "Project name").set_value(new_name)
            if years is not None:
                next(w for w in at.multiselect if w.label == "Years").set_value(years)
            next(w for w in at.text_input if w.label == "Advantages").set_value("card edit")
            return button(at, "💾 Save project").click().run()

        def grid(year, edited=None, added=(), deleted=()):
            """What the grid returns, and leaves in session_state, after those edits."""
            real = st.data_editor
            edited, added, deleted = edited or {}, list(added), list(deleted)

            def typed(df, **kwargs):
                out = df.copy()
                for pos, changes in edited.items():
                    for col, value in changes.items():
                        out.loc[pos, col] = value
                # The rerun after a save draws a shorter table.
                out = out.drop(index=[i for i in deleted if i in out.index])
                if added:
                    out = pd.concat([out, pd.DataFrame(added)], ignore_index=True)
                st.session_state[kwargs["key"]] = {
                    "edited_rows": edited, "added_rows": added, "deleted_rows": deleted}
                return out

            st.data_editor = typed
            try:
                return button(page(year, show_ratings_table=True),
                              "💾 Save changes to Special_Projects_Ratings.xlsx").click().run()
            finally:
                st.data_editor = real

        def said(at, text):
            return any(text in e.value for e in at.error)

        def names_shown(at):
            box = [s for s in at.selectbox if s.label == "Select project"]
            return list(box[0].options) if box else []

        reset()
        at = page()
        results.append(check("Special Projects years: opens on the current year and shows only it",
                              (len(at.exception), names_shown(at),
                               [m.value for m in at.metric][:1], names_shown(page(then))),
                              (0, ["New", "Newer"], ["2"], ["Old", "Older"])))
        results.append(check("Special Projects years: the Planner's link opens the year the "
                              "project is in",
                              names_shown(page(sp_open_project="Older")), ["Old", "Older"]))

        for year, other, first, second in ((now, then, "New", "Newer"),
                                           (then, now, "Old", "Older")):
            def untouched(action):
                reset()
                before = rows(other)
                at = action()
                return len(at.exception), [e.value for e in at.error], rows(other) == before

            fine = (0, [], True)
            results.append(check(f"Special Projects years ({year}): a card save keeps the other "
                                  "year's rows", untouched(lambda: card(year, first)), fine))
            results.append(check(f"Special Projects years ({year}): ...so does a card rename",
                                  (untouched(lambda: card(year, first, new_name="Renamed")),
                                   sorted(rows(year))), (fine, sorted(["Renamed", second]))))
            results.append(check(f"Special Projects years ({year}): ...a table edit and rename",
                                  (untouched(lambda: grid(year, edited={
                                      0: {"Project": "Renamed"}, 1: {"Advantages": "x"}})),
                                   sorted(rows(year))), (fine, sorted(["Renamed", second]))))
            results.append(check(f"Special Projects years ({year}): ...and a delete with a new "
                                  "row, which takes the year shown",
                                  (untouched(lambda: grid(year, deleted=[1],
                                                          added=[{"Project": "Added"}])),
                                   sorted(rows(year))), (fine, sorted(["Added", first]))))

        reset()
        before = rows()
        results.append(check("Special Projects years: another year's name is refused on the card "
                              "and in the table, for a rename and a new row",
                              (said(card(now, "New", new_name="old"), "already called"),
                               said(grid(now, edited={0: {"Project": "OLD"}}), then),
                               said(grid(now, added=[{"Project": "older"}]), then),
                               rows() == before), (True, True, True, True)))
        results.append(check("Special Projects years: a year that isn't one is refused",
                              (said(grid(now, edited={0: {"Years": "2026/27"}}), "2026/27"),
                               said(card(now, "New", years=[]), "at least one year"),
                               rows() == before), (True, True, True)))

        at = card(now, "New", years=[then, "2027"])
        results.append(check("Special Projects years: the card changes a project's years and says "
                              "where it went",
                              (k.load_goals().set_index("Project").at["New", "Years"],
                               names_shown(at), any("New" in i.value for i in at.info)),
                              (f"{then}; 2027", ["Newer"], True)))
        reset()
        grid(now, edited={0: {"Years": "2025;2026"}, 1: {"Years": ""}})
        results.append(check("Special Projects years: the table changes them, and "
                              "a cleared cell takes the year shown",
                              [k.load_goals().set_index("Project").at[n, "Years"]
                               for n in ("New", "Newer")], [f"{then}; {now}", now]))

        both = dict(Old=then, New=now, Both=f"{then}; {now}")
        reset(**both)
        before = rows()
        at = grid(now, deleted=[1])
        results.append(check("Special Projects years: a two-year project isn't deleted from one "
                              "year's table", (said(at, "another year"), rows() == before),
                              (True, True)))
        card(now, "Both", new_name="Twice")
        results.append(check("Special Projects years: ...and a rename renames it in both",
                              (sorted(rows(then)), sorted(rows(now))),
                              (["Old", "Twice"], ["New", "Twice"])))

        # An empty year: the first project can be added, and nothing else moves.
        for empty_state, years in (("a new year", {"Old": then}), ("an empty sheet", {})):
            if years:
                reset(**years)
            else:
                k.save_goals(pd.DataFrame(columns=k.GOALS_EDIT_COLS))
                _write_test_gains_workbook(k.GAINS_PATH, [{"ID": "T01", "Project": "Solo"}], {})
            before = rows()
            # The real grid: the fake one below can't fail on a column's type.
            opened = page(show_ratings_table=True)
            at = grid(now, added=[{"Project": "First", "Development": 3.0}])
            results.append(check(f"Special Projects years: {empty_state} can take its first "
                                  "project",
                                  (len(opened.exception), any(now in i.value for i in opened.info),
                                   len(at.exception), [e.value for e in at.error],
                                   sorted(rows(now)), rows(but=["First"]) == before),
                                  (0, True, 0, [], ["First"], True)))

        reset()
        real, g.grid_has_unsaved_edits = g.grid_has_unsaved_edits, lambda _: True
        try:
            at = page()
            next(w for w in at.button_group if w.label == "Year").set_value(then).run()
        finally:
            g.grid_has_unsaved_edits = real
        results.append(check("Special Projects years: unsaved table edits keep the year where it "
                              "is", (names_shown(at), any("unsaved" in w.value for w in at.warning)),
                              (["New", "Newer"], True)))

        # A promoted tool renamed on the Tools page takes its project with it, years and all.
        reset(**both)
        k.save_tools(pd.DataFrame([_tool_row(k, "Both", "Both")]))
        before = rows(but=["Both"])
        g.save_tool_sheet(k.load_tools().assign(Name="Renamed tool"), k.load_tools(),
                          [(0, "Both", "Renamed tool")])
        results.append(check("Special Projects years: a rename from the Tools page keeps years",
                              (k.load_goals().set_index("Project").at["Renamed tool", "Years"],
                               rows(but=["Renamed tool"]) == before), (f"{then}; {now}", True)))
        # Deleting a promoted project: its own table, one year shown.
        reset()
        k.save_tools(pd.DataFrame([_tool_row(k, "Newer", "Newer")]))
        before = rows(then)
        at = grid(now, deleted=[1])
        results.append(check("Special Projects years: deleting a promoted project keeps the other "
                              "year, and the tool carries on",
                              (len(at.exception), sorted(rows(now)), rows(then) == before,
                               list(k.load_tools()["Name"])), (0, ["New"], True, ["Newer"])))
    return results


def test_close_year():
    """Closing a year, in a sandbox with the clock and a 2027 period faked: what is
    stored, what carries on, and that the closed year never changes afterwards."""
    results = []
    import os
    import stat
    import streamlit as st
    from streamlit.testing.v1 import AppTest
    old, new = "2026", "2027"
    real_now = pd.Timestamp.__dict__["now"]

    def clock(day):
        pd.Timestamp.now = classmethod(lambda cls, tz=None: cls(f"{day} 10:00"))

    with _Sandbox() as sb:
        k, g, _ = sb.imports("kpi_data", "kpi_gains_editor", "kpi_cache")
        k.LAST_SAMPLE_YEAR = "2000"  # these projects stand for real ones
        periods = [{"label": label, "start": pd.Timestamp(f"{label}-01-01"),
                    "end": pd.Timestamp(f"{int(label) + 1}-01-01")} for label in (new, old)]
        k.discover_periods = lambda: periods
        k.build_project_lookup = lambda *a, **kw: {}

        rows = [_rating_row("Open", Years=old), _rating_row("Dropped", Years=old),
                _rating_row("Done", Years=old, Completed="2026-06-01"),
                _rating_row("Retired", Years=old, Status="Deprecated"),
                _rating_row("Tooled", Years=old),
                _rating_row("Already", Years=f"{old}; {new}"), _rating_row("Later", Years=new)]

        def reset():
            k.CLOSED_YEARS_PATH.unlink(missing_ok=True)
            k.save_goals(pd.DataFrame(rows))
            k.save_tools(pd.DataFrame([_tool_row(k, "Tooled", "Tooled")]))
            _write_test_gains_workbook(k.GAINS_PATH, [
                {"ID": f"SP0{i}", "Project": r["Project"]} for i, r in enumerate(rows, 1)], {})
            k.save_project_tasks({"Open": [
                k.new_task(text="done step", due="2026-03-10") | {"done": True},
                k.new_task(text="late step", due="2026-04-10")]})
            _write_empty_timelog(k)
            with open(k.TIMELOG_PATH, "a", encoding="utf-8-sig") as f:
                f.write("x;;Projects;2;Development;2;0;November;;;;Open;2nd week;GEN_1;2026;\n")
            st.cache_data.clear()

        def page(year=None, **state):
            at = AppTest.from_file(str(sb.dashboard / "pages" / "2_Special_Projects.py"),
                                   default_timeout=60)
            if year:
                at.session_state["sp_year"] = year
            for key, value in state.items():
                at.session_state[key] = value
            return at.run()

        def button(at, label):
            return next(b for b in at.button if b.label == label)

        def names(at):
            box = [s for s in at.selectbox if s.label == "Select project"]
            return list(box[0].options) if box else []

        def said(at, text):
            return any(text in e.value for e in at.error)

        def drawn(at):
            """Everything a closed year's view puts on screen."""
            return ([m.value for m in at.markdown], [c.value for c in at.caption],
                    [i.value for i in at.info], [(m.label, m.value) for m in at.metric],
                    [c.proto.spec for c in at.get("plotly_chart")],
                    [d.value.to_csv() for d in at.dataframe],
                    [e.label for e in at.expander])

        def closed_view():
            st.cache_data.clear()
            return {name: drawn(page(old, selected_project_name=name, show_ratings_table=True))
                    for name in ("Open", "Tooled")}

        def disk():
            return tuple(p.read_bytes() if p.exists() else None
                         for p in (k.GOALS_PATH, k.CLOSED_YEARS_PATH))

        def years():
            return dict(zip(*[k.load_goals()[c] for c in ("Project", "Years")]))

        def gains():
            out = k.load_expected_gains(k.load_goals(), k.load_tools(), {})["developments"]
            return sorted(zip(out["Project"], out["state"].astype(str)))

        try:
            clock("2026-12-31")
            reset()
            goals = k.load_goals()
            results.append(check("closable_year: not before the year is over, nor without the "
                                  "next period, nor twice",
                                  (k.closable_year(goals, {}, periods),
                                   k.closable_year(goals, {}, periods[1:], "2027-01-06"),
                                   k.closable_year(goals, {old: {}}, periods, "2027-01-06"),
                                   k.closable_year(goals, {}, periods, "2027-01-01")),
                                  (None, None, None, old)))
            results.append(check("Close: not offered before the year is over",
                                  [t.label for t in page().toggle if "Close" in t.label], []))

            clock("2027-01-06")
            st.cache_data.clear()
            before_close = disk()
            at = page(**{f"sp_close_{old}": True})
            boxes = {c.label.split(" — ")[0]: c.value for c in at.checkbox
                     if str(c.key).startswith("sp_carry_")}
            results.append(check("Close: once projects have moved on, one that isn't in the new "
                                  "year starts unticked; finished and retired have no tick, and "
                                  "opening it writes nothing",
                                  (len(at.exception), boxes, disk() == before_close),
                                  (0, {"Open": False, "Dropped": False, "Tooled": False}, True)))
            goals_before = k.load_goals()
            k.save_goals(goals_before[goals_before["Project"] != "Already"])
            st.cache_data.clear()
            at = page(**{f"sp_close_{old}": True})
            results.append(check("Close: nothing moved on yet, unfinished ones start ticked",
                                  [c.value for c in at.checkbox
                                   if str(c.key).startswith("sp_carry_")], [True] * 3))
            k.GOALS_PATH.write_bytes(before_close[0])
            st.cache_data.clear()
            results.append(check("Close: an ended year can still be edited until it is closed",
                                  any("Edit this project" in t.label
                                      for t in page(old, selected_project_name="Open").toggle),
                                  True))

            # Locked files: the ratings sheet, the JSON, and the JSON failing part-way.
            record = k.year_record(
                goals, old, pd.Timestamp.now().date(), tasks=k.load_project_tasks(),
                tools_df=k.load_tools(), overview=k.load_gains_sheets()["Overview"],
                timelog_df=k.load_timelog()[0], retired={})

            def attempt():
                try:
                    k.close_year(k.load_goals(), old, ["Open"], record)
                except PermissionError:
                    return "refused"
                return "saved"

            def locked(path):
                os.chmod(path, stat.S_IREAD)
                try:
                    return attempt()
                finally:
                    os.chmod(path, stat.S_IWRITE | stat.S_IREAD)

            results.append(check("Close: a locked ratings file changes nothing",
                                  (locked(k.GOALS_PATH), disk() == before_close),
                                  ("refused", True)))
            k.CLOSED_YEARS_PATH.write_text("{}", encoding="utf-8")
            empty = disk()
            results.append(check("Close: a locked JSON changes nothing",
                                  (locked(k.CLOSED_YEARS_PATH), disk() == empty),
                                  ("refused", True)))
            k.CLOSED_YEARS_PATH.unlink()
            real_write = k.write_json_store

            def fails(path, data):
                raise PermissionError(13, "locked", str(path))

            k.write_json_store = fails
            try:
                results.append(check("Close: the JSON failing after the sheet was written puts "
                                      "the sheet back", (attempt(), disk() == before_close),
                                      ("refused", True)))
            finally:
                k.write_json_store = real_write

            gains_before = gains()
            at = page(**{f"sp_close_{old}": True})
            for name in ("Open", "Tooled"):
                at.checkbox(key=f"sp_carry_{old}_open_{name}").set_value(True)
            at = button(at, f"Close {old}").click().run()
            results.append(check("Close: the ticked projects join the next year, the others stay",
                                  (len(at.exception), [e.value for e in at.error], years()),
                                  (0, [], {"Open": f"{old}; {new}", "Dropped": old, "Done": old,
                                           "Retired": old, "Tooled": f"{old}; {new}",
                                           "Already": f"{old}; {new}", "Later": new})))
            stored = k.load_closed_years()[old]
            one = next(p for p in stored["projects"] if p["row"]["Project"] == "Open")
            results.append(check("Close: the copy has every column, the checklist, the closing "
                                  "date and the projects as they were",
                                  (stored["closed_on"], sorted(p["row"]["Project"]
                                                               for p in stored["projects"]),
                                   list(one["row"]) == k.GOALS_EDIT_COLS, one["row"]["Years"],
                                   [t["text"] for t in one["tasks"]],
                                   [r["Hours (exact)"] for r in stored["hours"]["rows"]]),
                                  ("2027-01-06", ["Already", "Done", "Dropped", "Open", "Retired",
                                                  "Tooled"], True, old,
                                   ["done step", "late step"], [2.0])))
            results.append(check("Close: Gains counts are the same before and after",
                                  gains() == gains_before, True))
            written = k.CLOSED_YEARS_PATH.read_bytes()
            after = disk()
            try:
                k.close_year(k.load_goals(), old, ["Dropped"], record)
                again = "written"
            except ValueError:
                again = "refused"
            results.append(check("Close: a year is stored once", (again, disk() == after),
                                  ("refused", True)))

            at = page(old, selected_project_name="Open")
            results.append(check("Closed year: all its projects, the closing date, and nothing "
                                  "to edit",
                                  (len(at.exception), names(at),
                                   any("closed on 06 Jan 2027" in i.value for i in at.info),
                                   [t.label for t in at.toggle], [b.label for b in at.button],
                                   [c.disabled for c in at.checkbox]),
                                  (0, ["Already", "Done", "Dropped", "Open", "Retired", "Tooled"],
                                   True, ["Show the full ratings table"], [], [True, True])))
            now_view = page(new)
            results.append(check("Close: the new year has the carried and its own projects, "
                                  "and no close offer is left",
                                  (names(now_view),
                                   [t.label for t in now_view.toggle if "Close" in t.label]),
                                  (["Already", "Later", "Open", "Tooled"], [])))
            results.append(check("Closed year: the Planner's link to a project left behind "
                                  "opens it", names(page(sp_open_project="Done"))[:2],
                                  ["Already", "Done"]))

            frozen = closed_view()
            results.append(check("Closed year: drawn with charts and checklist",
                                  (len(frozen["Open"][4]) >= 7, len(frozen["Open"][6])),
                                  (True, 2)))

            clock("2030-01-01")
            results.append(check("Closed year: the same years later, late tasks judged at the "
                                  "closing date", closed_view() == frozen, True))
            clock("2027-01-06")

            # Years are locked, from the card and the table.
            def card(project, new_name=None, picked=None, finish=False):
                st.cache_data.clear()
                at = page(new, selected_project_name=project)
                at.toggle(key=f"edit_goal_toggle_{project}").set_value(True).run()
                if new_name:
                    next(w for w in at.text_input
                         if w.label == "Project name").set_value(new_name)
                if picked is not None:
                    next(w for w in at.multiselect if w.label == "Years").set_value(picked)
                if finish:
                    next(w for w in at.checkbox
                         if w.label == "✅ Project finished").set_value(True)
                next(w for w in at.text_input if w.label == "Advantages").set_value("edited")
                return button(at, "💾 Save project").click().run()

            def grid(edited=None, added=(), deleted=()):
                real = st.data_editor
                edited, added, deleted = edited or {}, list(added), list(deleted)

                def typed(df, **kwargs):
                    out = df.copy()
                    for pos, changes in edited.items():
                        for col, value in changes.items():
                            out.loc[pos, col] = value
                    out = out.drop(index=[i for i in deleted if i in out.index])
                    if added:
                        out = pd.concat([out, pd.DataFrame(added)], ignore_index=True)
                    st.session_state[kwargs["key"]] = {
                        "edited_rows": edited, "added_rows": added, "deleted_rows": deleted}
                    return out

                st.cache_data.clear()
                st.data_editor = typed
                try:
                    return button(page(new, show_ratings_table=True),
                                  "💾 Save changes to Special_Projects_Ratings.xlsx").click().run()
                finally:
                    st.data_editor = real

            before = disk()
            results.append(check("Closed years: the card can't take one off or add one",
                                  (said(card("Open", picked=[new]), "is closed"),
                                   said(card("Later", picked=[old, new]), "is closed"),
                                   disk() == before), (True, True, True)))
            # The table's rows in the new year: Open (0), Tooled (1), Already (2), Later (3).
            results.append(check("Closed years: nor can the table, edited or new row",
                                  (said(grid(edited={0: {"Years": new}}), "is closed"),
                                   said(grid(edited={3: {"Years": f"{old}; {new}"}}), "is closed"),
                                   said(grid(added=[{"Project": "Z", "Years": old}]), "is closed"),
                                   disk() == before), (True, True, True, True)))

            at = card("Open", new_name="Renamed", finish=True)
            results.append(check("Carried on: renamed, finished and edited from the new year",
                                  (len(at.exception), [e.value for e in at.error],
                                   years().get("Renamed")), (0, [], f"{old}; {new}")))
            k.save_project_tasks({"Renamed": [k.new_task(text="other")]})
            sheets = k.load_gains_sheets()
            sheets["Overview"][k.GAIN_COLLAB_COL] = "Collaborative"
            k.save_gains_sheets(sheets)
            k.save_tools(pd.DataFrame(columns=k.TOOLS_COLS))
            _write_empty_timelog(k)
            results.append(check("Closed year: later edits to the project, gains, tools and the "
                                  "time log don't change what it shows", closed_view() == frozen,
                                  True))
            positions = {n: i for i, n in enumerate(years()) if n in ("Renamed", "Already")}
            at = grid(deleted=[0, 2])
            results.append(check("Carried on: can be deleted, the closed year not counting as "
                                  "another year",
                                  (len(at.exception), [e.value for e in at.error],
                                   sorted(positions), "Renamed" in years(), "Already" in years()),
                                  (0, [], ["Already", "Renamed"], False, False)))
            results.append(check("Closed year: the stored file is byte-identical after all that",
                                  k.CLOSED_YEARS_PATH.read_bytes() == written, True))

            k.save_goals(k.load_goals().query("Project == 'Later'"))
            st.cache_data.clear()
            results.append(check("Closed year: still offered when no live row has that year",
                                  (k.project_years(k.load_goals()), names(page(old))[:2]),
                                  ([new], ["Already", "Done"])))

            k.CLOSED_YEARS_PATH.write_text("not json", encoding="utf-8")
            st.cache_data.clear()
            at = page(new, show_ratings_table=True)
            results.append(check("Closed years unreadable: said, view-only, file left alone",
                                  (len(at.exception), said(at, "view-only"),
                                   [b.label for b in at.button],
                                   k.CLOSED_YEARS_PATH.read_text(encoding="utf-8")),
                                  (0, True, [], "not json")))
        finally:
            pd.Timestamp.now = real_now
            st.cache_data.clear()
    return results


def test_reuse_count_and_repeat_development():
    results = []
    with _Sandbox() as sb:
        k, g = sb.imports("kpi_data", "kpi_gains_editor")
        _write_test_gains_workbook(k.GAINS_PATH, [
            {"ID": "SP01", "Project": "Listed"}, {"ID": "SP02", "Project": "Typed"}],
            came_from_by_id={"SP01": "GEN_001, IMG_002"})
        sheets = k.load_gains_sheets()
        sheets["Reuse"]["Came from (n)"] = [2, 1]
        k.save_gains_sheets(sheets)
        for dev in ("SP01", "SP02"):
            g._save_reuse(dev, [], [], [], False)
        reuse = k.load_gains_sheets()["Reuse"].set_index("ID")["Came from (n)"]
        results.append(check("_save_reuse: clearing the ids clears their count, a typed-only "
                              "count stays", (bool(pd.isna(reuse["SP01"])), reuse["SP02"]),
                              (True, 1)))
        again = g.add_development("listed", "Special Project", "", "", "")
        results.append(check("add_development: a name already on file keeps its one row",
                              (again, len(k.load_gains_sheets()["Overview"])), ("SP01", 2)))
        opts = g._with_unresolved(["GEN_001", "gone"], {"GEN_001 title": "GEN_001"})
        results.append(check("_with_unresolved: every default is a real option",
                              (g._labels_for(["GEN_001", "gone"], opts), opts["gone"]),
                              (["GEN_001 title", "gone"], "gone")))
    return results


def test_load_goals_migrations():
    results = []
    with _sandboxed_kd() as k:
        def load(rows):
            pd.DataFrame(rows).to_excel(k.GOALS_PATH, sheet_name="Special Projects Ratings",
                                        index=False)
            return k.load_goals()

        # A sheet from before "Active" / "Delivered" / "Completed" were columns.
        old = [{"Goal": "g", "Project": name, "Status": status, "Development": 2, "Impact": 2,
                "Maintenance": 1, "Visibility": 1}
               for name, status in (("Shipped", "Delivered"), ("Retired", "Deprecated"),
                                    ("Plain", None))]
        g = load(old)
        results.append(check("load_goals migration: Status 'Delivered' moves to its own flag",
                              (list(g["Delivered"]), list(g["Status"])),
                              ([True, False, False], ["", "Deprecated", ""])))
        results.append(check("load_goals migration: Active defaults to not-Deprecated",
                              list(g["Active"]), [True, False, True]))

        g = load([_rating_row("Done", Completed="2026-03-01", Status="Delivered"),
                  _rating_row("Open", Active=False), _rating_row("Junk", Completed="soon")])
        results.append(check("load_goals: an already-migrated sheet is not migrated again",
                              (list(g["Delivered"]), g.loc[0, "Status"], list(g["Active"])),
                              ([False, False, False], "Delivered", [True, False, True])))
        results.append(check("load_goals: _completed is a date or None, _finished follows it",
                              (list(g["_completed"]), list(g["_finished"])),
                              ([date(2026, 3, 1), None, None], [True, False, False])))
        results.append(check("load_goals: Completed stays plain text, unparseable kept as typed",
                              list(g["Completed"]), ["2026-03-01", "", "soon"]))
    return results


def test_blank_project_tag():
    """A tracker row with no Project tag stays a row, but is never a project called "nan"."""
    results = []
    base = {"Project Trigger": "User Request", "Short Description": "d",
            "Register Project": pd.Timestamp("2026-01-05"), "Begining": pd.Timestamp("2026-01-12"),
            "First User Meeting/Shared Data": pd.Timestamp("2026-01-05"),
            "Final Report Sent": None, "Closing Day": None, "Hours in Timesheet": 5,
            "Number of Meetings": 1, "Number of Reports": 1}
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "blank_tag.xlsx"
        pd.DataFrame([{"Project tag": "STAT_001", **base}, {"Project tag": None, **base}]).to_excel(
            path, sheet_name="Projects", index=False)
        projects = kd.load_projects(path, "Projects")
    results.append(check("load_projects: a blank tag is '' and the row is kept",
                          list(projects["Project tag"]), ["STAT_001", ""]))
    hours, _ = kd.project_hours_with_source(projects)
    results.append(check("blank tag: no hours entry", sorted(hours), ["STAT_001"]))
    attention = kd.project_attention(projects, today=pd.Timestamp("2026-06-01"))
    results.append(check("blank tag: not flagged for attention",
                          list(attention["Project tag"]), ["STAT_001"]))
    # Consulting rows are skipped by project_attention (as by lead_time_table); an
    # Internal row with the same stalled dates must still be flagged, so the guard is proven.
    stalled = {"Begining": pd.Timestamp("2026-01-12"), "Final Report Sent": None,
               "Closing Day": None}
    consult = kd.project_attention(
        pd.DataFrame([{"Project tag": "CONSULT_A", "Project Trigger": "Consulting", **stalled},
                      {"Project tag": "STAT_002", "Project Trigger": "Internal", **stalled}]),
        today=pd.Timestamp("2026-06-01"))
    results.append(check("consulting: a stalled Consulting row is not flagged, an Internal one is",
                          list(consult["Project tag"]), ["STAT_002"]))
    sent = kd.project_attention(
        pd.DataFrame([{"Project tag": "CONSULT_A", "Project Trigger": "Consulting", **stalled,
                       "Final Report Sent": pd.Timestamp("2026-02-02")}]),
        today=pd.Timestamp("2026-06-01"))
    results.append(check("consulting: a sent report with no Closing Day is still 'to close'",
                          list(sent["kind"]), ["to close"]))
    lead = kd.lead_time_table(projects, period_end=pd.Timestamp("2026-10-15"))
    results.append(check("blank tag: not in the turnaround table",
                          list(lead["Project tag"]), ["STAT_001"]))
    cov = kd.lead_time_coverage(projects, lead, kd.lead_time_summary(lead))
    results.append(check("blank tag: coverage counts add up",
                          (cov["total"], cov["charted"] + cov["consulting"] + cov["undated"]),
                          (1, 1)))
    every = pd.Series(True, index=projects.index)
    bubble = kc.fig_project_complexity(projects).data[0]
    results.append(check("blank tag: the bubble chart labels it (no tag)",
                          sorted(bubble.text), ["(no tag)", "STAT_001"]))
    results.append(check("blank tag: the received/finished hover labels it (no tag)",
                          "• (no tag) — d" in kc._project_bullets(projects, every), True))
    return results


@contextmanager
def _server_already_running():
    """AppTest forgets between runs that st.navigation is in use, which a server never does, so
    ks.inject would restart the page on every run, and a restart drops the button click."""
    from streamlit.runtime.pages_manager import PagesManager
    real = PagesManager.__init__

    def init(self, *args, **kwargs):
        PagesManager.uses_pages_directory = False
        real(self, *args, **kwargs)

    PagesManager.__init__ = init
    try:
        yield
    finally:
        PagesManager.__init__ = real


def test_saved_grids_do_not_reapply_edits():
    """A save that reorders a grid's rows gives it a new key, so the edit just saved isn't
    applied again to whichever row now sits in its place."""
    results = []
    from streamlit.proto.WidgetStates_pb2 import WidgetState
    from streamlit.testing.v1 import AppTest
    today = pd.Timestamp.now().normalize()
    label = str(today.year)
    with _Sandbox() as sb, _server_already_running():
        k = _tracker_and_planner_sandbox(sb)
        with pd.ExcelWriter(k.DATA_DIR / f"KPI_{label}.xlsx") as writer:
            pd.DataFrame([{
                "Project tag": "STAT_001", "Project Trigger": "User Request",
                "Short Description": "d", "Register Project": today, "Begining": today,
                "First User Meeting/Shared Data": today, "Final Report Sent": None,
                "Closing Day": None, "Hours in Timesheet": 5, "Number of Meetings": 1,
                "Number of Reports": 1,
            }]).to_excel(writer, sheet_name=f"{label}_CALENDAR", index=False)
            pd.DataFrame({"Grupo": [], "Meeting Outputs": []}).to_excel(
                writer, sheet_name=f"{label}_CALENDAR_meetings", index=False)
        year_now = k.discover_periods()[0]
        period = year_now["label"]

        def page(name):
            return AppTest.from_file(str(sb.dashboard / "KPI_Report.py"),
                                     default_timeout=60).switch_page(f"pages/{name}")

        def save_twice(at, find, button, edits):
            """Save `edits` the way the browser sends them, then send them again under the same
            widget id and save again. Returns whether the grid was renewed."""
            old = next(e for e in at.dataframe if find in e.proto.id).proto.id
            for _ in range(2):
                next(b for b in at.button if b.label == button).click()
                states = at._tree.get_widget_states()
                for state in [s for s in states.widgets if s.id == old]:
                    states.widgets.remove(state)
                states.widgets.append(WidgetState(id=old, string_value=json.dumps(
                    {"edited_rows": edits, "added_rows": [], "deleted_rows": []})))
                at._run(states)
            return next(e for e in at.dataframe if find in e.proto.id).proto.id != old

        course = {"kind": "Course attended", "where": "x"}
        k.save_cv_outputs({period: [{**course, "title": t, "date": d} for t, d in (
            ("Newest", "2026-12-01"), ("Middle", "2026-11-01"), ("Oldest", "2026-10-20"))]})
        at = page("6_Publications_Courses.py").run()
        renewed = save_twice(at, "outputs_courses", "💾 Save courses & training",
                             {"2": {"date": "2026-12-20"}})
        results.append(check("Publications & Courses: a re-dated course doesn't re-date another",
                              (len(at.exception), renewed,
                               {e["title"]: e["date"] for e in k.load_cv_outputs()[period]}),
                              (0, True, {"Newest": "2026-12-01", "Middle": "2026-11-01",
                                         "Oldest": "2026-12-20"})))

        at = page("6_Publications_Courses.py").run()
        save_twice(at, "outputs_courses", "💾 Save courses & training",
                   {"3": {"title": "No kind"}})
        results.append(check("Publications & Courses: a new row with no Kind blocks the save",
                              (len(at.exception), ["“Kind”" in e.value for e in at.error],
                               len(k.load_cv_outputs()[period])), (0, [True], 3)))

        week = k.week_start_of(today)
        if week < year_now["start"]:  # a year's first days: that week is the year before's
            week += pd.Timedelta(7, "D")
        k.save_timelog(pd.DataFrame([
            k.new_timelog_row(week, "STAT_001", "Projects", task, hrs, 0)
            for task, hrs in (("a", 1), ("b", 2), ("zero", 0))]))
        at = page("0_Overview.py").run()
        tiles = {m.label: m.value for m in at.metric[:4]}
        results.append(check("Overview: a log of whole hours loads, and a 0h row is not an entry",
                              (len(at.exception), tiles["Entries"]), (0, "2")))
        at.selectbox(key="week_sort_col").set_value("Hrs").run()
        renewed = save_twice(at, "editor_", "💾 Save changes to track_time.csv",
                             {"1": {"Hrs": 9}})
        log = k.load_timelog()[0]
        results.append(check("Overview: a sorted week's edit stays on its own row",
                              (len(at.exception), renewed,
                               dict(zip(log["Major task name (chart)"], log["Hrs"]))),
                              (0, True, {"a": 9, "b": 2, "zero": 0})))

        # Pins the project list doesn't offer: only custom_tags.json knew them, and it broke.
        k.add_custom_tags(projects=["ONLY_CUSTOM"])
        k.save_tracker_prefs(pinned_projects=["STAT_001", "ONLY_CUSTOM"], hide_finished=True)
        k.CUSTOM_TAGS_PATH.write_bytes(b"{")
        at = page("8_Time_Tracker.py").run()
        at.checkbox(key="tt_hide_finished").set_value(False).run()
        results.append(check("Time Tracker: a pin survives while its tag list can't be read",
                              (len(at.exception), k.load_tracker_prefs()),
                              (0, {"pinned_projects": ["STAT_001", "ONLY_CUSTOM"],
                                   "hide_finished": False})))
        def add_half_filled(at):
            """Type only a Project into the first blank row of the week editor and save."""
            old = next(e for e in at.dataframe if "editor_" in e.proto.id).proto.id
            next(b for b in at.button if b.label == "💾 Save changes to track_time.csv").click()
            states = at._tree.get_widget_states()
            for state in [s for s in states.widgets if s.id == old]:
                states.widgets.remove(state)
            states.widgets.append(WidgetState(id=old, string_value=json.dumps(
                {"edited_rows": {"3": {"Weekly entry name (chart)": ["HALF_001"]}},
                 "added_rows": [], "deleted_rows": []})))
            at._run(states)

        at = page("0_Overview.py").run()
        rows = len(k.load_timelog()[0])
        add_half_filled(at)
        results.append(check("Overview: a half-filled new row is held back and named",
                              (len(at.exception), len(k.load_timelog()[0]),
                               sum("'HALF_001'" in w.value for w in at.warning)),
                              (0, rows, 1)))
    return results


def test_planner_blank_end():
    """None, "" and NaT all mean "no end" to both planner writers."""
    results = []
    start = pd.Timestamp("2026-03-02 09:30")
    empty = pd.DataFrame(columns=kd.PLANNER_BLOCK_COLS)
    for name, blank in (("None", None), ("empty text", ""), ("NaT", pd.NaT)):
        added = kd.add_planner_block(empty, start, blank, id="a").iloc[0]
        results.append(check(f"add_planner_block: end={name} makes an untimed block",
                              (bool(added["all_day"]), added["start"], added["end"]),
                              (True, "2026-03-02T00:00:00", "")))
        blocks = kd.add_planner_block(empty, start, None, id="a")
        updated = kd.update_planner_block(blocks, "a", start=blank, end=blank).iloc[0]
        results.append(check(f"update_planner_block: {name} blanks the stamps, stays untimed",
                              (bool(updated["all_day"]), updated["start"], updated["end"]),
                              (True, "", "")))
    return results


def test_collaboration_level_by_name():
    results = []
    overview = pd.DataFrame({
        "Project": ["  My Project ", "Open Toolkit", "Solo"],
        kd.GAIN_COLLAB_COL: ["Collaborative", "Minor contribution from me", float("nan")],
    })
    lookup = kd.collaboration_level_by_name(overview)
    results.append(check("collaboration_level_by_name: joined on the normalised name",
                          kd.collaboration_level_for("my project", lookup), "Collaborative"))
    kd.NAME_ALIASES["toolkit"] = "open toolkit"  # the app ships with no aliases of its own
    try:
        by_alias = kd.collaboration_level_for("Toolkit", lookup)
    finally:
        del kd.NAME_ALIASES["toolkit"]
    results.append(check("collaboration_level_by_name: a known alias finds the same row",
                          by_alias, "Minor contribution from me"))
    results.append(check("collaboration_level_by_name: blank cell and unknown name both -> ''",
                          [kd.collaboration_level_for(n, lookup) for n in ("Solo", "Nobody")],
                          ["", ""]))
    return results


def _goals_frame(*rows):
    g = pd.DataFrame(list(rows))
    g["_finished"] = [bool(c) for c in g["Completed"]]
    g["_completed"] = [date.fromisoformat(c) if c else None for c in g["Completed"]]
    g["_x"], g["_y"] = g["Development"], g["Impact"]
    return g


def test_fig_goals_at_a_glance():
    results = []
    empty = _goals_frame(_rating_row("x")).iloc[0:0]
    results.append(check("fig_goals_at_a_glance: no projects -> no traces, no crash",
                          len(kc.fig_goals_at_a_glance(empty).data), 0))

    def bubbles_checks_key(goals):
        fig = kc.fig_goals_at_a_glance(goals)
        bubbles = [t for t in fig.data if t.mode == "markers+text"]
        checks = [t for t in fig.data if t.mode == "text"]
        key = [t.name for t in fig.data if t.legend == "legend2"]
        return (sum(len(t.x) for t in bubbles), sum(len(t.x) for t in checks), len(key))

    results.append(check(
        "fig_goals_at_a_glance: one bubble per project, one check per finished one, and a "
        "Finished key",
        bubbles_checks_key(_goals_frame(_rating_row("a", Completed="2026-01-01"),
                                        _rating_row("b", Type="T"), _rating_row("c"))),
        (3, 1, 1)))
    results.append(check(
        "fig_goals_at_a_glance: nothing finished or faded -> no checks, no key",
        bubbles_checks_key(_goals_frame(_rating_row("a"))), (1, 0, 0)))

    goals = _goals_frame(
        _rating_row("a", Type="T1", Field="Imaging", Completed="2026-01-01"),
        _rating_row("b", Type="T1", Field="Proteomics"),
        _rating_row("c", Type="T2", Field="Imaging"))
    goals["_collab_level"] = ["", "Collaborative", "Minor contribution from me"]

    def parts(color_by):
        data = kc.fig_goals_at_a_glance(goals, color_by=color_by).data
        return ([t for t in data if t.mode == "markers" and t.legend != "legend2"],
                [t for t in data if t.mode == "markers+text"],
                [t for t in data if t.mode == "text"])

    swatches, bubbles, checks = parts("Type")
    opacity = {c[0]: o for t in bubbles for c, o in zip(t.customdata, t.marker.opacity)}
    results.append(check("fig_goals_at_a_glance: opacity steps down with each collaboration level",
                          opacity["a"] > opacity["b"] > opacity["c"], True))
    results.append(check("fig_goals_at_a_glance: a group's swatch, bubbles and checks share one "
                          "legendgroup, so they hide together",
                          ([t.legendgroup for t in swatches], [t.legendgroup for t in bubbles],
                           [t.legendgroup for t in checks]), (["T1", "T2"], ["T1", "T2"], ["T1"])))
    # The app ships with nothing pinned, so this pins two made-up groups for the one call.
    saved = kc.GOAL_PINNED_COLOR_SLOTS, kc.GOAL_LEGEND_ABOVE
    kc.GOAL_PINNED_COLOR_SLOTS = {"Proteomics": 5}
    kc.GOAL_LEGEND_ABOVE = {"Proteomics": "Imaging"}
    try:
        swatches, bubbles, _ = parts("Field")
    finally:
        kc.GOAL_PINNED_COLOR_SLOTS, kc.GOAL_LEGEND_ABOVE = saved
    results.append(check("fig_goals_at_a_glance: color_by='Field' regroups the bubbles, and "
                          "a pinned group is listed above its partner",
                          ([t.legendgroup for t in swatches], sorted(len(t.x) for t in bubbles)),
                          (["Proteomics", "Imaging"], [1, 2])))
    pinned = {t.legendgroup: t.marker.color for t in swatches}
    slot = kd.TL_PALETTE[5]
    results.append(check("fig_goals_at_a_glance: a pinned group keeps its own colour, nobody else's",
                          (pinned["Proteomics"], pinned["Imaging"] == slot),
                          (slot, False)))
    return results


def test_fig_task_timeline():
    results = []
    for label, tasks in (("no tasks", []), ("only undated tasks", [_task()])):
        results.append(check(f"fig_task_timeline: {label} -> no traces",
                              len(kc.fig_task_timeline(tasks, "p").data), 0))
    fig = kc.fig_task_timeline([_task("span", start="2099-01-01", due="2099-01-03"),
                                _task("dot", due="2099-02-01"), _task("undated")], "p")
    results.append(check("fig_task_timeline: a span is a bar, a single date a dot, undated "
                          "skipped", [(t.type, len(t.y)) for t in fig.data],
                          [("bar", 1), ("scatter", 1)]))
    bar = kc.fig_task_timeline([_task(start="2099-01-10", due="2099-01-01")], "p").data[0]
    results.append(check("fig_task_timeline: backwards dates are swapped, width stays positive",
                          (pd.Timestamp(bar.base[0]), bar.x[0] > 0),
                          (pd.Timestamp("2099-01-01"), True)))
    return results


def test_fig_all_projects_timeline():
    results = []
    for label, tasks in (("no projects", {}), ("only undated tasks", {"P": [_task()]})):
        results.append(check(f"fig_all_projects_timeline: {label} -> no traces",
                              len(kc.fig_all_projects_timeline(tasks).data), 0))
    fig = kc.fig_all_projects_timeline({
        "P": [_task(due="2099-01-05", done=True), _task(due="2099-03-05"),
              _task(level=1, due="2099-02-01", done=True),
              _task(level=1, due="2099-02-02", done=True)],
        "Undated": [_task()],
    })
    results.append(check("fig_all_projects_timeline: a track and a fill per status, undated "
                          "project skipped",
                          (len(fig.data), [list(t.customdata[0]) for t in fig.data]),
                          (2, [["P"], ["P"]])))
    results.append(check("fig_all_projects_timeline: done/total counts top-level tasks only",
                          list(fig.data[0].text), ["1/2"]))
    track, fill = fig.data
    results.append(check("fig_all_projects_timeline: and the tooltip says so",
                          "1/2 top-level tasks done" in track.hovertext[0], True))
    results.append(check("fig_all_projects_timeline: the fill is the done share of the track",
                          fill.x[0] / track.x[0], 0.5))
    results.append(check("fig_all_projects_timeline: track and fill share a legendgroup, so a "
                          "legend click hides both",
                          (track.legendgroup, fill.legendgroup), ("On track", "On track")))
    results.append(check("fig_all_projects_timeline: the labelled trace sets selected.textfont "
                          "(Plotly.js throws on a click without it)",
                          track.selected.textfont.color is not None, True))
    # Start planned after the only due date: without the swap the bar would run backwards.
    bar = kc.fig_all_projects_timeline(
        {"P": [_task(start="2099-05-10"), _task(due="2099-01-10")]}).data[0]
    results.append(check("fig_all_projects_timeline: backwards dates are swapped, width stays "
                          "positive", (pd.Timestamp(bar.base[0]), bar.x[0] > 0),
                          (pd.Timestamp("2099-01-01"), True)))

    # Late-task boxes. "On track" (predicted end 2099) with slipped tasks inside it.
    ahead = [_task(f"ahead {i}", start="2000-01-01", due="2099-01-01") for i in range(12)]
    fig = kc.fig_all_projects_timeline({
        "Slipped": ahead + [_task("late span", start="2001-02-10", due="2001-03-04"),
                            _task("late due only", due="2001-04-20"),
                            _task("late start only", start="2001-05-06"),
                            _task("done", due="2001-02-02", done=True),
                            _task("late subtask", level=1, due="2001-02-03")],
        "Fine": [_task(due="2099-01-01"), _task(due="2001-01-01", done=True)],
        "Past": [_task(due="2001-07-02")],
    })
    boxes = {t.legendgroup: t for t in fig.data if t.name == "Late task" and t.type == "bar"}

    def spans(trace):
        day = 86_400_000
        return [(y, str(pd.Timestamp(lo).date()),
                 str((pd.Timestamp(lo) + pd.Timedelta(days=width / day)).date()))
                for y, lo, width in zip(trace.y, trace.base, trace.x)]

    results.append(check(
        "fig_all_projects_timeline: a box over each late not-done top-level task's dates (a "
        "week for a single date, never before the bar starts), none for done, future or "
        "sub-tasks, or a project with nothing late",
        {g: sorted(spans(t)) for g, t in boxes.items()},
        {"On track": [("Slipped", "2001-02-10", "2001-03-04"),
                      ("Slipped", "2001-04-13", "2001-04-20"),
                      ("Slipped", "2001-05-06", "2001-05-13")],
         "Overdue": [("Past", "2001-07-01", "2001-07-08")]}))
    results.append(check(
        "fig_all_projects_timeline: a late box stays off the legend and leaves hover and click "
        "to the bar",
        [(t.showlegend, t.hoverinfo) for t in boxes.values()], [(False, "skip")] * 2))
    hover = next(t for t in fig.data if t.type == "bar" and t.name == "On track"
                 and t.hovertext is not None)
    listed = hover.hovertext[[c[0] for c in hover.customdata].index("Slipped")].split("<br>")[3:]
    results.append(check(
        "fig_all_projects_timeline: late tasks head the tooltip's list, ahead of earlier-"
        "starting ones that would push them past HOVER_TASK_LIMIT",
        [(line[0], "(late)" in line) for line in listed[:4]],
        [("!", True), ("!", True), ("!", True), ("•", False)]))
    key = [t for t in fig.data if t.legend == "legend2"]
    results.append(check(
        "fig_all_projects_timeline: one 'Late task' key, in a legend that ignores clicks",
        ([(t.name, t.marker.color) for t in key], fig.layout.legend2.itemclick,
         fig.layout.legend2.itemdoubleclick), ([("Late task", kd.TL_CRITICAL)], False, False)))
    results.append(check(
        "fig_all_projects_timeline: no late task -> no key",
        [t for t in kc.fig_all_projects_timeline({"P": [_task(due="2099-01-01")]}).data
         if t.legend == "legend2"], []))
    first = kc.fig_all_projects_timeline(
        {"P": [_task(start="2001-03-20", due="2001-04-10"), _task(due="2099-01-01")]})
    box = next(t for t in first.data if t.name == "Late task" and t.type == "bar")
    results.append(check(
        "fig_all_projects_timeline: a late FIRST task starts where the bar does, not mid-month",
        (str(pd.Timestamp(box.base[0]).date()), box.x[0] / 86_400_000), ("2001-03-01", 40)))
    # The bar ends on 30 April, the latest due date; two late tasks only have a later start.
    past_end = kc.fig_all_projects_timeline(
        {"P": [_task(start="2001-04-01", due="2001-04-30", done=True), _task(due="2001-04-30"),
               _task(start="2001-04-30"), _task(start="2001-05-03")]})
    track = past_end.data[0]
    end = pd.Timestamp(track.base[0]) + pd.Timedelta(milliseconds=track.x[0])
    box = next(t for t in past_end.data if t.name == "Late task" and t.type == "bar")
    results.append(check(
        "fig_all_projects_timeline: a late box never passes the bar's end, over its label",
        (str(end.date()), sorted({str((pd.Timestamp(lo) + pd.Timedelta(milliseconds=w)).date())
                                  for lo, w in zip(box.base, box.x)})),
        ("2001-04-30", ["2001-04-30"])))
    return results


def test_fig_tools_counts_and_special_project_hours():
    results = []
    fig = kc.fig_tools_counts(pd.Series([], dtype=object), "t", "#000000")
    results.append(check("fig_tools_counts: empty input -> no traces", len(fig.data), 0))
    fig = kc.fig_tools_counts(pd.Series(["a", "a ", "", None]), "t", "#000000")
    results.append(check("fig_tools_counts: trimmed values count together, blanks share one bar",
                          (len(fig.data), sorted(int(v) for v in fig.data[0].x)), (1, [2, 2])))
    hover = [kc.fig_tools_counts(pd.Series(["a", "a"]), "t", "#000000", **kw).data[0].hovertext[0]
             for kw in ({}, {"noun": "project"})]
    results.append(check("fig_tools_counts: the tooltip counts tools unless told otherwise", hover,
                          ["<b>a</b><br>2 tools", "<b>a</b><br>2 projects"]))

    cols = ["Special project name", "Hours (exact)", "Project", "Major task name (chart)"]
    fig = kc.fig_hours_by_special_project(pd.DataFrame(columns=cols))
    results.append(check("fig_hours_by_special_project: empty log -> no traces",
                          len(fig.data), 0))
    fig = kc.fig_hours_by_special_project(pd.DataFrame(
        [["A", 1.0, "P1", "Maintenance"], ["A", 2.0, "P1", "Tools"],
         ["B", 5.0, "P2", "Tools"], ["", 9.0, "P3", "Tools"]], columns=cols))
    results.append(check(
        "fig_hours_by_special_project: build and Maintenance traces, untagged rows excluded, "
        "ordered by total",
        [(t.name, list(t.x), list(t.y)) for t in fig.data],
        [("Build / development", ["B", "A"], [5.0, 2.0]), ("Maintenance", ["B", "A"], [0.0, 1.0])]))
    results.append(check("fig_hours_by_special_project: the two sit side by side, not stacked",
                          [t.offsetgroup for t in fig.data], ["Build / development", "Maintenance"]))
    tool_cols = ["Tool/AI name"] + cols[1:]
    fig = kc.fig_hours_by_tool(pd.DataFrame(
        [["T", 1.0, "P1", "Maintenance"], ["T", 2.0, "P1", "Tools"]], columns=tool_cols))
    results.append(check("fig_hours_by_tool: splits Maintenance too",
                          [(t.name, list(t.y)) for t in fig.data],
                          [("Build / development", [2.0]), ("Maintenance", [1.0])]))
    results.append(check("fig_hours_by_tool: a pair carries a line over both bars and its total",
                          ([(a.x, a.text) for a in fig.layout.annotations],
                           [(s.x0, s.x1) for s in fig.layout.shapes]),
                          ([("T", "<b>3h</b>")], [(-0.375, 0.375)])))
    fig = kc.fig_hours_by_tool(pd.DataFrame([["T", 2.0, "P1", "Tools"]], columns=tool_cols))
    results.append(check("fig_hours_by_tool: no Maintenance time -> one trace, no legend",
                          (len(fig.data), fig.layout.showlegend), (1, False)))
    sp_cols = tool_cols[:1] + ["Special project name"] + tool_cols[1:]
    log = pd.DataFrame([["old", "", 4.0, "P1", "Tools"], ["old", "New SP", 1.0, "P1", "Tools"],
                        ["gone", "", 2.0, "P1", "Maintenance"], ["heir", "", 3.0, "P1", "Tools"],
                        ["", "New SP", 5.0, "P1", "Tools"]], columns=sp_cols)
    lineage = {"old": {"status": "Evolved to other tool", "tool": "heir", "project": "New SP"},
               "gone": {"status": "Deprecated", "tool": None, "project": None}}
    fig = kc.fig_hours_by_tool(log, lineage)
    results.append(check(
        "fig_hours_by_tool: retired time sits under its successor, the rest in a last bar",
        [(t.name, {x: y for x, y in zip(t.x, t.y) if y}) for t in fig.data],
        [("From retired tools", {"heir": 5.0, "Deprecated": 2.0}),
         ("Build / development", {"heir": 3.0})]))
    fig = kc.fig_hours_by_special_project(log, lineage)
    results.append(check(
        "fig_hours_by_special_project: an hour already on the project's bar is not added again",
        [(t.name, list(t.y)) for t in fig.data],
        [("From retired tools", [4.0]), ("Build / development", [6.0])]))
    tools = pd.DataFrame({"Name": ["a", "b", "c", "d"],
                          "Status": ["Evolved to other tool", "Evolved to other tool", "",
                                     "Deprecated"]})
    gains = {"developments": pd.DataFrame({"ID": ["T1", "T2", "T3", "SP1"],
                                           "Project": ["a", "b", "c", "S"],
                                           "Category": ["Tools"] * 3 + ["Special Project"]}),
             "reuse": pd.DataFrame({"ID": ["T2", "T3", "SP1"], "came_from_relations": [
                 {"T1": "replaced"}, {"b": "replaced"}, {"b": "replaced"}]})}
    lineage = kd.retired_tool_lineage(tools, gains)
    results.append(check(
        "retired_tool_lineage: follows a retired successor on to an active tool and a project",
        (lineage["a"]["tool"], lineage["a"]["project"], lineage["d"]["tool"], sorted(lineage)),
        ("c", "S", None, ["a", "b", "d"])))
    log = pd.DataFrame([["Foo", "", 5.0, "P1", "Tools"], ["bar", "", 2.0, "P1", "Tools"],
                        ["Toolkit", "", 1.0, "P1", "Tools"]], columns=sp_cols)
    tools = pd.DataFrame({"Name": ["Foo", "foo", "Bar", "BAR", "Open Toolkit"],
                          "Status": ["", "Deprecated", "Deprecated", "Deprecated", "Deprecated"]})
    kd.NAME_ALIASES["open toolkit"] = "toolkit"  # the app ships with no aliases of its own
    try:
        fig = kc.fig_hours_by_tool(log, kd.retired_tool_lineage(tools))
    finally:
        del kd.NAME_ALIASES["open toolkit"]
    results.append(check(
        "fig_hours_by_tool: an active tool keeps its time over a retired one of the same name; "
        "retired names count each row once and match known aliases",
        [(t.name, {x: y for x, y in zip(t.x, t.y) if y}) for t in fig.data],
        [("From retired tools", {"Deprecated": 3.0}), ("Build / development", {"Foo": 5.0})]))
    results.append(check("tag_options: Maintenance is pickable before any row uses it",
                          "Maintenance" in kd.tag_options(pd.DataFrame(), {})["major_tasks"], True))
    return results


def test_place_bubble_labels_returns_one_candidate_per_point():
    # What the solver RETURNS only. Where a label ends up drawn is not something this (or the
    # figure object) can show -- that needs the rendered chart.
    results = []
    results.append(check("_place_bubble_labels: no points -> []",
                          kc._place_bubble_labels([], [], 0, 6), []))
    point = dict(x=3, y=3, rx=0.2, ry=0.2, w=1.0, h=0.3)
    positions = kc._place_bubble_labels([point, dict(point), dict(point, x=5)], [], 0, 6)
    results.append(check(
        "_place_bubble_labels: one known position per point, coincident points included",
        (len(positions), set(positions) <= set(kc._GOAL_LABEL_CANDIDATES)), (3, True)))
    return results


def _tool_row(k, name, source="", **fields):
    return {**dict.fromkeys(k.TOOLS_COLS, ""), "Name": name, "Delivered": False, "Active": True,
            "Available internally": False, k.PROMOTED_FROM_COL: source, **fields}


def test_promotion_link():
    """A tool tagged with the Special Project it came from shares that project's gains row,
    whatever the two are called."""
    results = []
    with _Sandbox() as sb:
        k, g = sb.imports("kpi_data", "kpi_gains_editor")
        # The demo ships with no aliases of its own.
        k.NAME_ALIASES["snippet library (templates)"] = "snippet libary"
        k._NAME_ALIASES_REV["snippet libary"] = "snippet library (templates)"
        pd.DataFrame([{"Name": "Old sheet"}]).to_excel(k.TOOLS_PATH, index=False)
        old = k.load_tools()[k.PROMOTED_FROM_COL]
        results.append(check("load_tools: a sheet without the tag column gets it, blank text",
                              (list(old), old.dtype == object), ([""], True)))

        def goals(*names, **fields):
            k.save_goals(pd.DataFrame([_rating_row(n, **fields.get(n, {})) for n in names]))
            return k.load_goals()

        def tools(*rows):
            k.save_tools(pd.DataFrame([_tool_row(k, *row) for row in rows]))
            return k.load_tools()

        _write_test_gains_workbook(k.GAINS_PATH, [
            {"ID": "SP01", "Project": "Alpha"}, {"ID": "SP02", "Project": "Beta"}], {})

        def seen(data):
            dev = data["developments"]
            return (list(zip(dev["Project"], dev["state"], dev["retired"])),
                    data["rowless_tools"], data["unmatched_tools"],
                    data["rowless_projects"], data["unmatched_projects"])

        sheet = goals("Alpha", "Beta")
        linked = seen(k.load_expected_gains(sheet, tools(("Alpha", "Alpha"))))
        renamed = tools(("Alpha tool", "Alpha"))
        results.append(check("load_expected_gains: a promoted tool renamed by hand is still one "
                              "development", seen(k.load_expected_gains(sheet, renamed)), linked))
        results.append(check("load_expected_gains: the caller's tools frame is left alone",
                              list(renamed["Name"]), ["Alpha tool"]))
        results.append(check("load_expected_gains: without the tag the same rename is a missing "
                              "row", k.load_expected_gains(sheet, tools(("Alpha tool",)))
                              ["unmatched_tools"], ["Alpha tool"]))

        sheet = goals("Alpha", "Beta", "Gamma")
        data = k.load_expected_gains(sheet, tools(("Gamma tool", "Gamma"), ("Solo",)))
        results.append(check("load_expected_gains: a promoted project with no row is listed once, "
                              "as the project, and its tool gets no row of its own",
                              seen(data)[1:], (["Solo"], ["Solo"], ["Gamma"], ["Gamma"])))
        sheet = goals("Alpha", "Beta", "Gamma", Gamma={"Status": "Deprecated"})
        data = k.load_expected_gains(sheet, tools(("Gamma", "Gamma")))
        results.append(check("load_expected_gains: a tagged tool is still reported when its "
                              "project is exempt from the list", seen(data)[2:],
                              (["Gamma"], ["Gamma"], [])))

        def broken(tool_rows, projects):
            return k.broken_promotions(tools(*tool_rows), goals(*projects))

        pair = [("Alpha", "Alpha")]
        results.append(check("broken_promotions: linked, capitals only, and untagged are fine",
                              broken([("alpha ", "Alpha"), ("Solo",)], ["Alpha"]), ([], [])))
        results.append(check("broken_promotions: tool renamed by hand",
                              broken([("Alpha tool", "Alpha")], ["Alpha"]),
                              ([], [("Alpha tool", "Alpha")])))
        results.append(check("broken_promotions: project renamed by hand",
                              broken(pair, ["Alpha X"]), ([("Alpha", "Alpha")], [])))
        results.append(check("broken_promotions: a known alias is the same name",
                              broken([("Snippet Library (templates)",
                                       "Snippet Libary")],
                                     ["Snippet Libary"]), ([], [])))

        tools(("Alpha tool", "Alpha"), ("Gamma tool", "Gamma"))
        goals("Alpha", "Beta", "Gamma")

        def overview():
            ov = k.load_gains_sheets()["Overview"]
            return list(zip(ov["ID"], ov["Project"], ov["Category"]))

        before = overview()
        results.append(check("add_development: a promoted tool's name opens its project's row",
                              (g.add_development("Alpha tool", "Tools", "", "", ""),
                               overview() == before,
                               g._project_name("Alpha tool"), g._project_name("Beta")),
                              ("SP01", True, "Alpha", "Beta")))
        new_id = g.add_development("Gamma tool", "Tools", "", "", "")
        results.append(check("add_development: with no row yet, it is made for the project",
                              (new_id, overview()[-1]),
                              ("SP03", ("SP03", "Gamma", "Special Project"))))
    return results


def test_save_all_or_nothing():
    results = []
    with _Sandbox() as sb:
        k = sb.imports("kpi_data")
        k.save_goals(pd.DataFrame([_rating_row("Alpha")]))
        k.save_tools(pd.DataFrame([_tool_row(k, "Alpha")]))
        _write_test_gains_workbook(k.GAINS_PATH, [{"ID": "SP01", "Project": "Alpha"}], {})
        k.write_json_store(k.TASKS_PATH, {"Alpha": []})
        paths = [k.GOALS_PATH, k.TOOLS_PATH, k.GAINS_PATH, k.TASKS_PATH]
        originals = [p.read_bytes() for p in paths]
        ran = []

        def writes(fail_at=None):
            def write(i, path):
                def run():
                    if i == fail_at:
                        path.write_bytes(b"half written")
                        raise PermissionError(13, "locked mid-save", str(path))
                    ran.append(i)
                    path.write_bytes(b"new")
                return run
            return [(p, write(i, p)) for i, p in enumerate(paths)]

        def attempt(pairs):
            ran.clear()
            try:
                k.save_all_or_nothing(pairs)
            except Exception as exc:
                return exc
            return None

        def intact():
            return [p.read_bytes() for p in paths] == originals

        for i, path in enumerate(paths):
            os.chmod(path, stat.S_IREAD)
            try:
                exc = attempt(writes())
                got = (type(exc).__name__, [p.name for p in getattr(exc, "files", [])],
                       isinstance(exc, PermissionError), ran, intact())
            finally:
                os.chmod(path, stat.S_IREAD | stat.S_IWRITE)
            results.append(check(f"save_all_or_nothing: {path.name} locked at the start, "
                                  "nothing is written", got,
                                  ("FilesLockedError", [path.name], True, [], True)))
        for i, path in enumerate(paths):
            exc = attempt(writes(fail_at=i))
            results.append(check(f"save_all_or_nothing: {path.name} failing mid-save puts every "
                                  "file back", (type(exc).__name__, ran, intact()),
                                  ("PermissionError", list(range(i)), True)))

        new_file = k.DATA_DIR / "not_there_yet.json"

        def fail():
            raise ValueError("boom")

        exc = attempt([(new_file, lambda: new_file.write_text("x")), (paths[0], fail)])
        results.append(check("save_all_or_nothing: a file it created is removed again",
                              (type(exc).__name__, new_file.exists(), intact()),
                              ("ValueError", False, True)))

        def lock_the_first_then_fail():
            os.chmod(paths[0], stat.S_IREAD)
            raise ValueError("boom")

        try:
            exc = attempt([writes()[0], writes()[1], (paths[2], lock_the_first_then_fail)])
            got = (type(exc).__name__, [p.name for p in getattr(exc, "files", [])],
                   isinstance(exc, PermissionError), paths[0].name in str(exc),
                   paths[1].read_bytes() == originals[1])
        finally:
            os.chmod(paths[0], stat.S_IREAD | stat.S_IWRITE)
        results.append(check("save_all_or_nothing: a file it can't put back is named, the rest "
                              "are restored", got,
                              ("PartialSaveError", [paths[0].name], False, True, True)))
        paths[0].write_bytes(originals[0])

        results.append(check("save_all_or_nothing: all writes run when none fails",
                              (attempt(writes()), [p.read_bytes() for p in paths]),
                              (None, [b"new"] * 4)))
    return results


def test_shared_names():
    results = []
    with _Sandbox() as sb:
        k = sb.imports("kpi_data")
        # The demo ships with no aliases of its own.
        k.NAME_ALIASES["snippet library (templates)"] = "snippet libary"
        k._NAME_ALIASES_REV["snippet libary"] = "snippet library (templates)"

        def refused(message, said):
            return message is not None and said in message

        results.append(check("tool_name_clash: a project's name is refused, saying it exists",
                              refused(k.tool_name_clash(" alpha", "", ["Alpha"]),
                                      'a special project called "Alpha" already exists'), True))
        results.append(check("tool_name_clash: fine when promoted from it, not from another",
                              (k.tool_name_clash("Alpha", "Alpha", ["Alpha", "Beta"]),
                               refused(k.tool_name_clash("Alpha", "Beta", ["Alpha", "Beta"]),
                                       "Alpha")), (None, True)))
        results.append(check("tool_name_clash: a known alias counts", refused(
            k.tool_name_clash("Snippet Library (templates)", "",
                              ["Snippet Libary"]), "already exists"), True))

        tools = pd.DataFrame([_tool_row(k, "Solo"), _tool_row(k, "Alpha", "Alpha"),
                              _tool_row(k, "Gadget", "Beta")])
        clash = lambda new, old="": k.project_name_clash(new, old, tools)
        results.append(check("project_name_clash: an unrelated tool's name is refused",
                              [refused(clash(*c), 'a tool called "Solo" already exists')
                               for c in (("solo",), ("Solo", "Alpha"))], [True, True]))
        results.append(check("project_name_clash: another project's tool is refused",
                              refused(clash("Alpha", "Gamma"), "Alpha") and
                              refused(clash("Gadget", "Alpha"), "Gadget"), False))
        results.append(check("project_name_clash: its own linked tool is fine",
                              [clash("Alpha"), clash("Alpha", "Alpha X"), clash("Gadget", "Beta")],
                              [None, None, None]))
        results.append(check("project_name_clash: naming a project after a tag repairs the link",
                              clash("Beta", "Beta X"), None))
        tools = pd.DataFrame([_tool_row(k, "Finder", **{k.HOURS_FROM_COL: "Search"})])
        results.append(check("project_name_clash: a deleted project's name is refused while a tool "
                              "keeps its hours", (refused(clash("search"), 'the tool "Finder"'),
                                                  refused(clash("Search", "Alpha"), "Finder"),
                                                  clash("Research")), (True, True, None)))

        k.save_goals(pd.DataFrame([_rating_row("Alpha")]))
        k.save_tools(tools)
        real_goals, real_tools = k.load_goals, k.load_tools

        def locked():
            raise PermissionError(13, "Permission denied")

        k.load_goals, k.load_tools = locked, locked
        try:
            results.append(check("shared_name_problem: an unreadable other sheet refuses, naming "
                                  "it", (refused(k.shared_name_problem(tools=[("New", "")]),
                                                 k.GOALS_PATH.name),
                                         refused(k.shared_name_problem(projects=[("New", "")]),
                                                 k.TOOLS_PATH.name)), (True, True)))
            results.append(check("shared_name_problem: ...but not a save that names nothing new",
                                  k.shared_name_problem(), None))
        finally:
            k.load_goals, k.load_tools = real_goals, real_tools
        k.GOALS_PATH.unlink()
        results.append(check("shared_name_problem: a missing sheet has no names to clash with",
                              k.shared_name_problem(tools=[("Alpha", "")]), None))
    return results


def test_promotion_pages():
    """The name checks from both cards and both grids, the tagged tool's card, and Data Health,
    run through AppTest on made-up data in a sandbox."""
    results = []
    import streamlit as st
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k, g, _ = sb.imports("kpi_data", "kpi_gains_editor", "kpi_cache")
        _write_empty_timelog(k)

        def reset(projects=("Alpha", "Beta"), tools=(("Solo",), ("Gadget", "Beta"))):
            k.save_goals(pd.DataFrame([_rating_row(n) for n in projects]))
            k.save_tools(pd.DataFrame([_tool_row(k, *row) for row in tools]))
            _write_test_gains_workbook(k.GAINS_PATH, [
                {"ID": "SP01", "Project": "Alpha"}, {"ID": "SP02", "Project": "Beta"}], {})

        def stored():
            return (list(k.load_goals()["Project"]), list(k.load_tools()["Name"]),
                    list(k.load_gains_sheets()["Overview"]["Project"]))

        def page(name, **state):
            at = AppTest.from_file(str(sb.dashboard / "pages" / name), default_timeout=60)
            for key, value in state.items():
                at.session_state[key] = value
            return at.run()

        def button(at, label):
            return next(b for b in at.button if b.label == label)

        def tool_card(tool, new):
            at = page("3_Tools.py", tools_selected=tool)
            next(t for t in at.toggle
                 if (t.key or "").startswith("edit_tool_toggle_")).set_value(True)
            at.run()
            next(w for w in at.text_input if w.key.startswith("tname_")).set_value(new)
            return button(at, "💾 Save tool").click().run()

        def project_card(project, new):
            at = page("2_Special_Projects.py", selected_project_name=project)
            at.toggle(key=f"edit_goal_toggle_{project}").set_value(True).run()
            next(w for w in at.text_input if w.label == "Project name").set_value(new)
            return button(at, "💾 Save project").click().run()

        def grid(name, toggle, save, edited=None, added=()):
            """What the grid returns, and leaves in session_state, after those edits -- AppTest
            can't type into one."""
            real = st.data_editor
            edited, added = edited or {}, list(added)

            def typed(df, **kwargs):
                out = df.copy()
                for pos, changes in edited.items():
                    for col, value in changes.items():
                        out.loc[pos, col] = value
                if added:
                    out = pd.concat([out, pd.DataFrame(added)], ignore_index=True)
                st.session_state[kwargs["key"]] = {
                    "edited_rows": edited, "added_rows": added, "deleted_rows": []}
                return out

            st.data_editor = typed
            try:
                return button(page(name, **{toggle: True}), save).click().run()
            finally:
                st.data_editor = real

        def tool_grid(**edits):
            return grid("3_Tools.py", "show_tools_table", "💾 Save changes to tools.xlsx", **edits)

        def project_grid(**edits):
            return grid("2_Special_Projects.py", "show_ratings_table",
                        "💾 Save changes to Special_Projects_Ratings.xlsx", **edits)

        def outcome(at, said):
            return (len(at.exception), any(said in e.value for e in at.error), stored())

        project_taken = 'a special project called "Alpha" already exists'
        tool_taken = 'a tool called "Solo" already exists'
        reset()
        untouched = stored()
        results.append(check("Tools card: an unrelated project's name is refused",
                              outcome(tool_card("Solo", "ALPHA"), project_taken),
                              (0, True, untouched)))
        results.append(check("Tools grid: an unrelated project's name is refused on a rename",
                              outcome(tool_grid(edited={0: {"Name": "Alpha"}}), project_taken),
                              (0, True, untouched)))
        results.append(check("Tools grid: ...and on a new row",
                              outcome(tool_grid(added=[{"Name": "alpha"}]), project_taken),
                              (0, True, untouched)))
        results.append(check("Special Projects card: an unrelated tool's name is refused",
                              outcome(project_card("Alpha", "solo"), tool_taken),
                              (0, True, untouched)))
        results.append(check("Special Projects grid: an unrelated tool's name is refused on a "
                              "rename", outcome(project_grid(edited={0: {"Project": "Solo"}}),
                                                tool_taken), (0, True, untouched)))
        results.append(check("Special Projects grid: ...and on a new row",
                              outcome(project_grid(added=[{"Project": "Solo"}]), tool_taken),
                              (0, True, untouched)))

        at = page("3_Tools.py", tools_selected="Gadget")
        results.append(check("Tools card: a promoted tool opens its project's gains row",
                              ([t.key.split("_tool")[0] for t in at.toggle
                                if (t.key or "").startswith("reuse_toggle_")],
                               any("has no row" in c.value for c in at.caption)),
                              (["reuse_toggle_SP02"], False)))

        linked = (["Alpha", "Beta"], ["Solo", "Beta"], ["Alpha", "Beta"])
        results.append(check("Tools card: a promoted tool can take its project's name",
                              outcome(tool_card("Gadget", "Beta"), "Not saved"),
                              (0, False, linked)))
        reset()
        results.append(check("Tools grid: ...from the table too",
                              outcome(tool_grid(edited={1: {"Name": "Beta"}}), "Not saved"),
                              (0, False, linked)))
        repaired = (["Alpha", "Beta"], ["Solo", "Beta"], ["Alpha", "Beta"])
        broken = dict(projects=("Alpha", "Beta X"), tools=(("Solo",), ("Beta", "Beta")))
        reset(**broken)
        results.append(check("Special Projects card: a project renamed by hand can be named back",
                              outcome(project_card("Beta X", "Beta"), "Not saved"),
                              (0, False, repaired)))
        reset(**broken)
        results.append(check("Special Projects grid: ...from the table too",
                              outcome(project_grid(edited={1: {"Project": "Beta"}}), "Not saved"),
                              (0, False, repaired)))

        reset()
        real = k.load_tools

        def locked():
            raise PermissionError(13, "Permission denied")

        k.load_tools = locked
        st.cache_data.clear()
        try:
            at = page("2_Special_Projects.py", selected_project_name="Alpha")
            at.toggle(key="edit_goal_toggle_Alpha").set_value(True).run()
            next(w for w in at.text_input if w.label == "Project name").set_value("Delta")
            button(at, "💾 Save project").click().run()
            refused = any(k.TOOLS_PATH.name in e.value for e in at.error)
            kept = list(k.load_goals()["Project"])
        finally:
            k.load_tools = real
            st.cache_data.clear()
        results.append(check("Special Projects card: a rename is refused, naming the file, while "
                              "tools.xlsx can't be read", (refused, kept),
                              (True, ["Alpha", "Beta"])))

        def health(**setup):
            reset(**setup)
            at = page("9_Data_Health.py")
            text = " ".join(m.value for m in at.markdown)
            return (len(at.exception),
                    [said for said in ("no special project has that name",
                                       "no longer has that name") if said in text],
                    any("Add a gains-store row" in b.label for b in at.button),
                    next((w.value for w in at.warning if "flagged across" in w.value), ""))

        workbook = k.DATA_DIR / "KPI_2026.xlsx"
        with pd.ExcelWriter(workbook) as writer:
            pd.DataFrame([{
                "Project tag": "PROT_001", "Project Trigger": "User Request",
                "Short Description": "d", "Register Project": pd.Timestamp("2026-11-01"),
                "Begining": pd.Timestamp("2026-11-02"),
                "First User Meeting/Shared Data": pd.Timestamp("2026-11-01"),
                "Final Report Sent": pd.Timestamp("2026-11-03"),
                "Closing Day": pd.Timestamp("2026-11-04"), "Hours in Timesheet": 5,
                "Number of Meetings": 1, "Number of Reports": 1,
            }]).to_excel(writer, sheet_name="2026_CALENDAR", index=False)
            pd.DataFrame({"Grupo": [], "Meeting Outputs": []}).to_excel(
                writer, sheet_name="2026_CALENDAR_meetings", index=False)
        results.append(check("Data Health: linked pairs raise nothing, and the button is offered",
                              health(tools=(("Solo",), ("Beta", "Beta")))[:3], (0, [], True)))
        fine = health(tools=(("Beta", "Beta"),))
        results.append(check("Data Health: nothing at all flagged for a linked pair",
                              (fine[1], fine[3]), ([], "")))
        renamed = health(tools=(("Gadget", "Beta"),))
        results.append(check("Data Health: a tool renamed by hand is listed and counted",
                              (renamed[:2], "**1** thing flagged" in renamed[3]),
                              ((0, ["no longer has that name"]), True)))
        gone = health(**broken)
        results.append(check("Data Health: a project renamed by hand is listed, and the button "
                              "is not offered", gone[:3],
                              (0, ["no special project has that name"], False)))
    return results


def test_promoted_state():
    """A promoted project is decided by its tool, plus the project's finished date."""
    def state(finished, tool_status="", delivered=False, category="Special Project"):
        goals = {} if finished is None else {"alpha": finished}
        return kd._decide_state(category, "Alpha", "Completed", goals, {"alpha": tool_status},
                                [], False, {"alpha": delivered}, promoted=True)[0]

    return [
        check("decide_state promoted: a finished project is Delivered", state(True), "Delivered"),
        check("decide_state promoted: ...so is a tool ticked Delivered",
              state(False, delivered=True), "Delivered"),
        check("decide_state promoted: ...and both, whatever the row's Category",
              (state(True, "deprecated"), state(False, delivered=True, category="Tools")),
              ("Delivered", "Delivered")),
        check("decide_state promoted: else In use while the tool has no retirement tag",
              state(False), "In use"),
        check("decide_state promoted: a retired, undelivered tool is not In use",
              (state(False, "deprecated"), state(False, "evolved to other tool")),
              ("Potential", "Potential")),
        check("decide_state promoted: with the project gone the tool decides alone, not the "
              "workbook's Status",
              (state(None), state(None, delivered=True), state(None, "deprecated")),
              ("In use", "Delivered", "Potential")),
    ]


def test_delivered_while_developing():
    """A project ticked Delivered counts as Delivered, and unfinished as developing too."""
    results = []

    def state(finished, ticked, **kwargs):
        return kd._decide_state("Special Project", "Alpha", "In development", {"alpha": finished},
                                {}, [], False, goals_delivered_by_name={"alpha": ticked},
                                **kwargs)[0]

    results.append(check("decide_state: a project's own Delivered tick is enough",
                         (state(False, True), state(True, False), state(False, False)),
                         ("Delivered", "Delivered", "Potential")))
    results.append(check("decide_state: ...also once promoted, with the tool not ticked",
                         state(False, True, promoted=True), "Delivered"))

    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k, es, _ = sb.imports("kpi_data", "export_snapshot", "kpi_cache")
        _write_empty_timelog(k)
        names = ["Handed over", "Done", "Idea"]
        _write_test_gains_workbook(
            k.GAINS_PATH, [{"ID": f"SP0{i}", "Project": n} for i, n in enumerate(names, 1)], {})
        k.save_goals(pd.DataFrame(
            [_rating_row("Handed over", Delivered=True),
             _rating_row("Done", Delivered=True, Completed="2026-01-05"), _rating_row("Idea")]))
        k.save_tools(pd.DataFrame([_tool_row(k, "Solo", Status="Deprecated")]))
        gains = k.load_expected_gains(k.load_goals(), k.load_tools())
        developments = gains["developments"]
        results.append(check("load_expected_gains: only the unfinished one is still developing",
                             dict(zip(developments["Project"], developments["still_developing"])),
                             {"Handed over": True, "Done": False, "Idea": False}))
        tally = k.cv_delivered_tools(gains)
        results.append(check("cv_delivered_tools: it is in both counts",
                             (tally["delivered"], tally["in_use"], tally["both"],
                              tally["in_use_names"]),
                             (2, 1, 1, [("Handed over", "Special Project")])))
        html = es.gains_panel()
        tiles = dict(re.findall(r'<div class="label">([^<]*)</div><div class="value">([^<]*)<',
                                html))
        results.append(check("snapshot gains: ...also in both tiles, and says so",
                             (tiles["Developments"], tiles["Delivered"],
                              tiles["In use &amp; developing"], "count under both" in html),
                             ("3", "2", "1", True)))
        at = AppTest.from_file(str(sb.dashboard / "pages" / "5_Gains.py"),
                               default_timeout=60).run()
        shown = {m.label: m.value for m in at.metric}
        results.append(check("Gains page: ...and on the page",
                             [shown[label] for label in
                              ("Developments", "Delivered to be used by users",
                               "In use & developing", "Still potential")],
                             ["3", "2", "1", "1"]))
        states = [v for d in at.dataframe if "State" in d.value.columns for v in d.value["State"]]
        results.append(check("Gains page: the grid says it is still developing",
                             "Delivered · still developing" in states, True))
    return results


def test_retirement_rules():
    """Only a retirement tag hides a development, and only the tool's once promoted."""
    results = []
    with _Sandbox() as sb:
        k = sb.imports("kpi_data")
        rows = ["Idle", "Tagged", "Promo", "Retired promo", "By name", "By ID",
                "Child of name", "Child of ID", "Idle tool"]
        ids = [f"SP{i:02d}" for i in range(1, len(rows) + 1)]
        _write_test_gains_workbook(
            k.GAINS_PATH, [{"ID": i, "Project": n} for i, n in zip(ids, rows)],
            {"SP07": "By name", "SP08": "SP06"})
        k.save_goals(pd.DataFrame(
            [_rating_row("Idle", Active=False), _rating_row("Tagged", Status="Deprecated"),
             _rating_row("Promo", Status="Deprecated", Active=False),
             _rating_row("Retired promo"), _rating_row("By name"), _rating_row("By ID"),
             _rating_row("Child of name"), _rating_row("Child of ID"),
             _rating_row("Rowless idle", Active=False),
             _rating_row("Rowless tagged", Status="Deprecated")]))
        k.save_tools(pd.DataFrame([
            _tool_row(k, "Promo", "Promo", Active=False),
            _tool_row(k, "Retired promo", "Retired promo", Status="Evolved to other tool"),
            _tool_row(k, "Idle tool", Active=False),
            _tool_row(k, "Rowless idle tool", Active=False),
            _tool_row(k, "Rowless tagged tool", Status="Deprecated")]))
        data = k.load_expected_gains(k.load_goals(), k.load_tools())
        dev = data["developments"].set_index("Project")
        hidden = dev[dev["retired"]]

        results.append(check("retired: Active unticked hides neither a project nor a tool",
                             [bool(dev.loc[n, "retired"]) for n in ("Idle", "Idle tool")],
                             [False, False]))
        results.append(check("retired: a project's own tag still hides it",
                             bool(dev.loc["Tagged", "retired"]), True))
        results.append(check("retired: once promoted, the project's Status and Active don't count",
                             (bool(dev.loc["Promo", "retired"]), dev.loc["Promo", "state"]),
                             (False, "In use")))
        results.append(check("retired: once promoted, the tool's tag hides it",
                             (bool(dev.loc["Retired promo", "retired"]),
                              "Tools page" in dev.loc["Retired promo", "retired_reason"]),
                             (True, True)))
        results.append(check("retired: evolving from a development hides it neither by name nor "
                             "by ID", list(hidden.index), ["Tagged", "Retired promo"]))
        results.append(check("missing rows: inactive ones are listed, retired ones are not",
                             (data["unmatched_tools"], data["unmatched_projects"]),
                             (["Rowless idle tool"], ["Rowless idle"])))
    return results


def test_promotion_copy_and_parents():
    """Copying a parent's Delivered facts, and never offering a development as its own parent."""
    results = []
    with _Sandbox() as sb:
        k, g = sb.imports("kpi_data", "kpi_gains_editor")

        def tools(*rows):
            return pd.DataFrame([_tool_row(k, *row[:2], **row[2]) for row in rows])

        def goals(**fields):
            return pd.DataFrame([_rating_row("Alpha", **fields)])

        def facts(tool_name, tool, project):
            return g._live_facts("Alpha", tools((tool_name, "Alpha", tool)), goals(**project))

        ticked = {"Delivered": True, "Delivered to": "Project group"}
        planned = {"Delivered to": "Planned"}
        results.append(check("_live_facts: a promoted parent is Delivered if its project says so",
                             facts("Alpha", planned, ticked), (True, "Project group")))
        results.append(check("_live_facts: ...or its tool, renamed by hand or not",
                             (facts("Alpha", {"Delivered": True}, planned),
                              facts("Alpha tool", {"Delivered": True}, planned)),
                             ((True, ""), (True, ""))))
        results.append(check("_live_facts: with both ticked the tool's recipient wins",
                             facts("Alpha", {"Delivered": True, "Delivered to": "Tool group"},
                                   ticked), (True, "Tool group")))

        k.save_tools(tools(("Alpha", "Alpha", {})))
        k.save_goals(goals())
        written = g._save_delivered("Alpha", "Group", k.load_tools(), k.load_goals())
        results.append(check("_save_delivered: a promoted development ticks its tool's row only",
                             (written, bool(k.load_tools().loc[0, "Delivered"]),
                              bool(k.load_goals().loc[0, "Delivered"])),
                             ("tools.xlsx", True, False)))

        k.save_tools(tools(("Alpha tool", "Alpha", {})))
        k.save_goals(goals())
        written = g._save_delivered("Alpha", "Group", k.load_tools(), k.load_goals())
        results.append(check("_save_delivered: ...also when the tool was renamed by hand",
                             (written, bool(k.load_tools().loc[0, "Delivered"]),
                              bool(k.load_goals().loc[0, "Delivered"])),
                             ("tools.xlsx", True, False)))

        overview = pd.DataFrame({"ID": ["SP01", "T01"], "Project": ["Alpha", "Beta"]})
        sheet = tools(("Alpha tool", "Alpha", {}), ("Beta", "", {}), ("Solo", "", {}))

        def offered(dev_id):
            return list(g._parent_options(overview, sheet, dev_id).values())

        results.append(check("_parent_options: a tool is not offered as its own parent",
                             offered("T01"), ["SP01", "Solo"]))
        results.append(check("_parent_options: nor is a promoted one whose name has drifted",
                             offered("SP01"), ["T01", "Solo"]))
    return results


def test_lineage_from_retirement():
    """One "Grew out of" picker; the arrow and the copy button follow the parent's tag."""
    results = []
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k, g, _ = sb.imports("kpi_data", "kpi_gains_editor", "kpi_cache")
        import kpi_charts as kc
        _write_empty_timelog(k)
        names = ["Old tool", "Carries on", "New one"]
        _write_test_gains_workbook(
            k.GAINS_PATH, [{"ID": f"SP0{i}", "Project": n} for i, n in enumerate(names, 1)],
            {"SP01": "GEN_001", "SP02": "GEN_002", "SP03": "SP01, SP02 (output)"},
            # So the card has both ids to offer: the sandbox has no tracker to list them.
            served_list_by_id={"SP03": "GEN_001, GEN_002"})

        def save(**old):
            k.save_goals(pd.DataFrame(
                [_rating_row("Old tool", **old), _rating_row("Carries on", Delivered=True),
                 _rating_row("New one")]))
            k.save_tools(pd.DataFrame([_tool_row(k, "Solo")]))

        def load():
            return k.load_expected_gains(k.load_goals(), k.load_tools())

        def card():
            def draw():
                import kpi_gains_editor
                kpi_gains_editor.render_reuse_editor("New one", "sp")
            at = AppTest.from_function(draw, default_timeout=60).run()
            at.toggle[0].set_value(True).run()
            return at

        def copy(at):
            next(b for b in at.button if b.label.startswith("⤵️")).click()
            at.run()
            return at

        save(Status="Deprecated")
        data = load()
        relations = dict(zip(data["reuse"]["ID"], data["reuse"]["came_from_relations"]))["SP03"]
        results.append(check("lineage: a retired parent was replaced, a live one led to it",
                             relations, {"SP01": "replaced", "SP02": "led to"}))
        results.append(check("evolved_successors: only a retired parent has any",
                             [k.evolved_successors(data, n) for n in names[:2]],
                             [["New one"], []]))
        figure = kc.fig_lineage_tree(data["developments"], data["reuse"],
                                     k.GAIN_STATE_COLORS)
        results.append(check("lineage tree: the arrows say which",
                             [t.name for t in figure.data if t.legendgroup == "edge"],
                             ["replaced by", "led to"]))

        at = card()
        pickers = [m.label.split(" — ")[0] for m in at.multiselect]
        results.append(check("card: one question about where it came from",
                             pickers, ["Built out of", "Grew out of", "Benefits"]))
        results.append(check("card: an old '(output)' entry is still picked",
                             len(at.multiselect[1].value), 2))
        copy(at)
        built = at.multiselect[0].value
        results.append(check("card: the copy takes the retired parent's facts, not the other's",
                             ([v.split()[0] for v in built],
                              any("Delivered" in c.value and "Carries on" in c.value
                                  for c in at.caption)),
                             (["GEN_001"], False)))
        next(b for b in at.button if b.label.startswith("💾")).click()
        at.run()
        cell = k.load_gains_sheets()["Reuse"].set_index("ID")["Came from: user projects"]["SP03"]
        results.append(check("card: saving writes the parents bare",
                             cell, "GEN_001, SP01, SP02"))

        save()
        at = copy(card())
        results.append(check("card: with neither retired there is nothing to copy, and why",
                             any("retired" in w.value for w in at.warning), True))
    return results


def test_add_form_with_a_missing_project():
    """While a promoted tool's project is missing, the add form can't make a second row for it."""
    results = []
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k, g, _ = sb.imports("kpi_data", "kpi_gains_editor", "kpi_cache")
        _write_empty_timelog(k)

        def form(projects, tools):
            k.save_goals(pd.DataFrame([_rating_row(n) for n in projects]))
            k.save_tools(pd.DataFrame([_tool_row(k, *row) for row in tools]))
            _write_test_gains_workbook(k.GAINS_PATH, [
                {"ID": "SP01", "Project": "Alpha"}, {"ID": "SP02", "Project": "Beta"}], {})
            return AppTest.from_file(str(sb.dashboard / "pages" / "5_Gains.py"),
                                     default_timeout=60).run()

        def seen(at):
            return ([list(s.options) for s in at.selectbox if s.label == "Development / tool"],
                    any("Data Health" in w.value for w in at.warning))

        def submit(at):
            next(b for b in at.button if b.label == "➕ Add to the gains store").click()
            at.run()
            return (any(e.value.startswith("Not added") for e in at.error),
                    list(k.load_gains_sheets()["Overview"]["Project"]))

        missing = (("Alpha", "Beta X"), (("Solo",), ("Beta", "Beta")))
        results.append(check("add form: a rowless project is left out while a promotion's project "
                             "is missing, tools stay", seen(form(*missing)), ([["Solo"]], True)))
        results.append(check("add form: ...and that tool can still be added",
                             submit(form(*missing)), (False, ["Alpha", "Beta", "Solo"])))

        at = form(("Alpha", "Beta X"), (("Beta", "Beta"),))
        next(t for t in at.text_input if t.label == "Development / tool").set_value("beta x")
        results.append(check("add form: ...and the project is refused if typed", submit(at),
                             (True, ["Alpha", "Beta"])))

        results.append(check("add form: with the links intact the project is offered",
                             seen(form(("Alpha", "Beta", "Gamma"), (("Beta", "Beta"),))),
                             ([["Gamma"]], False)))
        results.append(check("add form: a renamed tool alone holds nothing back",
                             seen(form(("Alpha", "Beta", "Gamma"), (("Gadget", "Beta"),))),
                             ([["Gamma"]], False)))
    return results


def test_hours_promoted_project_time():
    """A promoted tool's bar takes all its special project's time, each hour once per bar."""
    results = []
    cols = ["Tool/AI name", "Special project name", "Hours (exact)", "Project",
            "Major task name (chart)"]
    log = pd.DataFrame([
        ["Pair", "", 2.0, "p", "code"], ["", "Pair", 3.0, "p", "code"],
        ["", "Pair", 1.0, "p", "Maintenance"], ["Other", "Pair", 4.0, "p", "code"],
        ["", "Plain", 5.0, "p", "code"]], columns=cols)
    pairs = [("Pair", "Pair")]

    def bars(fig):
        return {t.name: {x: float(y) for x, y in zip(t.x, t.y) if y} for t in fig.data}

    fig = kc.fig_hours_by_tool(log, promoted=pairs)
    results.append(check(
        "hours by tool: all the project's time is its own segment, Maintenance with "
        "Maintenance, and another tool's rows stay there too", bars(fig),
        {"From its special project": {"Pair": 7.0},
         "Build / development": {"Other": 4.0, "Pair": 2.0}, "Maintenance": {"Pair": 1.0}}))
    results.append(check("hours by tool: ... and the chart says it overlaps",
                         fig.layout.title.subtitle.text,
                         "Overlaps Hours by special project: don't add the two"))
    results.append(check("hours by tool: the caller's log is not written to",
                         list(log["Tool/AI name"]), ["Pair", "", "", "Other", ""]))
    alone = log.iloc[[1]]
    results.append(check(
        "hours by tool: a tool with only its project's time still gets a bar",
        bars(kc.fig_hours_by_tool(alone, promoted=pairs))["From its special project"],
        {"Pair": 3.0}))
    results.append(check("hours by special project: the same time is flagged there too",
                         kc.fig_hours_by_special_project(alone, promoted=pairs)
                         .layout.title.subtitle.text,
                         "Overlaps Hours by tool: don't add the two"))
    gone = {"Pair": {"status": "Deprecated", "tool": None, "project": None}}
    results.append(check(
        "hours by tool: a retired promoted tool takes its project's time with it",
        bars(kc.fig_hours_by_tool(log, gone, promoted=pairs))["From retired tools"],
        {"Deprecated": 10.0}))

    def hover(fig, trace, slot):
        t = next(t for t in fig.data if t.name == trace)
        return t.hovertext[list(t.x).index(slot)]

    results.append(check("hours by tool: the hover says which part is on another bar",
                         "4h of it is also on the Other bar"
                         in hover(fig, "From its special project", "Pair"), True))
    fig = kc.fig_hours_by_tool(log.assign(**{"Hours (exact)": [2.0, 1.0, 1.0, 9.0, 5.0]}),
                               listed=["pair"])
    results.append(check(
        "hours by tool: a tag that is no listed tool is grey and last, however many its hours",
        (list(fig.data[0].x), {n: v for n, v in bars(fig).items() if v},
         [t.marker.color for t in fig.data if t.name == "Not on the tools list"]),
        (["Pair", "Other"], {"Build / development": {"Pair": 2.0},
                             "Not on the tools list": {"Other": 9.0}}, [kc.TL_INK_MUTED])))
    stray = pd.DataFrame({"Special project name": ["Plan", "Listed", ""],
                          "Hours (exact)": [9.0, 2.0, 1.0], "Project": ["p"] * 3})
    fig = kc.fig_hours_by_special_project(stray, listed=["listed"])
    results.append(check(
        "hours by special project: a tag that is no listed project is grey and last",
        (list(fig.data[0].x), {n: v for n, v in bars(fig).items() if v},
         [t.marker.color for t in fig.data if t.name == "Not on the projects list"]),
        (["Listed", "Plan"], {"Build / development": {"Listed": 2.0},
                              "Not on the projects list": {"Plan": 9.0}}, [kc.TL_INK_MUTED])))
    upkeep = pd.concat([log, pd.DataFrame([["Other", "Pair", 0.5, "p", "Maintenance"]],
                                          columns=cols)])  # repeats index 0
    fig = kc.fig_hours_by_tool(upkeep, promoted=pairs)
    results.append(check(
        "hours by tool: ... Maintenance time too, whatever the log's index",
        (bars(fig)["Maintenance"], bars(fig)["From its special project"],
         "30min of it is also on the Other bar" in hover(fig, "Maintenance", "Pair")),
        ({"Pair": 1.5, "Other": 0.5}, {"Pair": 7.0}, True)))
    into = {"Other": {"status": "Evolved to other tool", "tool": "Pair", "project": "Pair"}}
    results.append(check(
        "hours by tool: time a retired tool already brings to that bar is not added again",
        bars(kc.fig_hours_by_tool(log, into, promoted=pairs)),
        {"From retired tools": {"Pair": 4.0}, "From its special project": {"Pair": 3.0},
         "Build / development": {"Pair": 2.0}, "Maintenance": {"Pair": 1.0}}))
    return results


def test_rename_reaches_time_tags():
    """A project or tool rename saved in the app is carried into every store that tags time by
    name, all or nothing with the rest of the save."""
    results = []
    with _Sandbox() as sb:
        k, g = sb.imports("kpi_data", "kpi_gains_editor")
        files = [k.TIMELOG_PATH, k.TIME_ENTRIES_PATH, k.PLANNER_PATH, k.PUSH_RECORD_PATH,
                 k.CUSTOM_TAGS_PATH, k.GOALS_PATH, k.TOOLS_PATH]
        k.save_goals(pd.DataFrame([_rating_row("Alpha"), _rating_row("Other")]))
        k.save_tools(pd.DataFrame([
            _tool_row(k, "Alpha", "Alpha"), _tool_row(k, "Solo")]))
        _write_empty_timelog(k)
        with open(k.TIMELOG_PATH, "a", encoding="utf-8") as fh:
            fh.write("GEN_1;Yes;Projects;2.0;code;2;0;October;October 2026;NA;Solo;alpha ;"
                     "3rd October;GEN_1;2026;\n")
        k.TIME_ENTRIES_PATH.write_text(
            "id;start;end;tool;special_project\nte_1;2026-10-01T09:00:00;;Solo;Alpha\n",
            encoding="utf-8-sig")
        k.PLANNER_PATH.write_text("id;tool;special_project\npb_1;Solo;Other\n",
                                  encoding="utf-8-sig")
        row = {"project": "GEN_1", "category": "c", "major_task": "m", "tool": "Solo",
               "special_project": "Alpha", "tracked_min": 5, "logged_min": 5}
        k.write_json_store(k.PUSH_RECORD_PATH, {"2026-09-28": [row]})
        k.write_json_store(k.CUSTOM_TAGS_PATH, {"tools": ["Solo"], "special_projects": ["Alpha"],
                                                "projects": ["Alpha"]})

        def tags():
            read = lambda p: pd.read_csv(p, sep=";", encoding="utf-8-sig", dtype=str,
                                         keep_default_na=False)
            log, entries, planner = map(read, files[:3])
            sent = k.read_json_store(k.PUSH_RECORD_PATH)["2026-09-28"][0]
            custom = k.read_json_store(k.CUSTOM_TAGS_PATH)
            return [(log.at[0, "Tool/AI name"], log.at[0, "Special project name"]),
                    (entries.at[0, "tool"], entries.at[0, "special_project"]),
                    (planner.at[0, "tool"], planner.at[0, "special_project"]),
                    (sent["tool"], sent["special_project"]),
                    (custom["tools"][0], custom["special_projects"][0], custom["projects"][0])]

        def rename_project():
            ratings = k.load_goals()[k.GOALS_EDIT_COLS].copy()
            ratings.loc[ratings["Project"] == "Alpha", "Project"] = "Delta"
            g.save_project_sheet(ratings, [("Alpha", "Delta")])

        before = [p.read_bytes() for p in files]
        os.chmod(k.TIMELOG_PATH, stat.S_IREAD)
        try:
            rename_project()
            refused = None
        except k.FilesLockedError as exc:
            refused = [p.name for p in exc.files]
        finally:
            os.chmod(k.TIMELOG_PATH, stat.S_IREAD | stat.S_IWRITE)
        results.append(check("rename: a locked time log stops the whole save",
                             (refused, [p.read_bytes() for p in files] == before),
                             (["track_time.csv"], True)))

        rename_project()
        results.append(check(
            "rename: a project's new name reaches every store, project tags untouched", tags(),
            [("Solo", "Delta"), ("Solo", "Delta"), ("Solo", "Other"), ("Solo", "Delta"),
             ("Solo", "Delta", "Alpha")]))
        results.append(check("rename: the other time-log cells are written back as they were",
                             ";Projects;2.0;code;2;0;October;October 2026;NA;Solo;Delta;"
                             in k.TIMELOG_PATH.read_text(encoding="utf-8-sig"), True))

        tools = k.load_tools()
        edited = tools.copy()
        edited.loc[1, "Name"] = "Duo"
        g.save_tool_sheet(edited, tools, [(1, "Solo", "Duo")])
        results.append(check(
            "rename: a tool's new name reaches every store", tags(),
            [("Duo", "Delta"), ("Duo", "Delta"), ("Duo", "Other"), ("Duo", "Delta"),
             ("Duo", "Delta", "Alpha")]))

        kept = k.CUSTOM_TAGS_PATH.read_bytes()
        os.chmod(k.CUSTOM_TAGS_PATH, stat.S_IREAD)  # Windows then refuses the final replace
        try:
            k.write_json_store(k.CUSTOM_TAGS_PATH, {})
            message = ""
        except PermissionError as exc:
            message = g.save_error_message(exc)
        finally:
            os.chmod(k.CUSTOM_TAGS_PATH, stat.S_IREAD | stat.S_IWRITE)
        results.append(check(
            "write_json_store: a blocked replace names the store, and leaves no .tmp behind",
            ("custom_tags.json if" in message, k.CUSTOM_TAGS_PATH.read_bytes() == kept,
             list(k.DATA_DIR.glob("*.tmp"))), (True, True, [])))

        results.append(check("rename: nothing to carry -> no files listed",
                             k.time_tag_rename_writes([("Nobody", "X")], []), []))
        k.write_json_store(k.PUSH_RECORD_PATH, {"w": [row, {**row, "tool": "Duo"}]})
        k.save_all_or_nothing(k.time_tag_rename_writes([], [("Solo", "Duo")]))
        merged = k.read_json_store(k.PUSH_RECORD_PATH)["w"]
        results.append(check("rename: sent rows that meet under one name are added together",
                             [(r["tool"], r["tracked_min"], r["logged_min"]) for r in merged],
                             [("Duo", 10, 10)]))
    return results


def test_retired_not_counted():
    """The CV and the snapshot's Gains tab leave retired developments out."""
    results = []
    developments = pd.DataFrame({
        "Project": ["Live", "Gone", "Gone special"],
        "Category": ["Tools", "Tools", "Special Project"],
        "state": ["Delivered", "Delivered", "In use"],
        "retired": [False, True, True]})
    tally = kd.cv_delivered_tools({"developments": developments})
    results.append(check("cv_delivered_tools: retired developments are not counted",
                         (tally["delivered"], tally["in_use"], tally["delivered_names"]),
                         (1, 0, [("Live", "Tool / AI Skill")])))
    band = {"label": "b", "range_label": "r", "median_days": 1, "n": 1}
    year = {"label": "Y1", "projects_total": 1, "delivered": 1, "bands": [band],
            "tools": ["Live"], "specials": ["Gone special"]}
    row = kd.cv_role_trend({"periods": [year], "totals": {"projects_total": 1}},
                           developments)["portfolio"][0]
    results.append(check("cv_role_trend: retired developments are not in the portfolio",
                         (row["names"], row["delivered"], row["in_use"], row["potential"]),
                         (["Live"], 1, 0, 0)))

    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k, es, _ = sb.imports("kpi_data", "export_snapshot", "kpi_cache")
        _write_empty_timelog(k)
        names = ["Alpha", "Old", "Moved on"]
        ids = [f"SP0{i}" for i in range(1, len(names) + 1)]
        _write_test_gains_workbook(
            k.GAINS_PATH, [{"ID": i, "Project": n} for i, n in zip(ids, names)], {},
            served_n_by_id=dict.fromkeys(ids, "Constant use"))
        sheets = k.load_gains_sheets()
        for column in ("External users", "Market-equivalent value"):
            sheets["Overview"][column] = "x"
        sheets["Gains"]["Faster project completion"] = "x"
        k.save_gains_sheets(sheets)
        k.save_goals(pd.DataFrame(
            [_rating_row("Alpha"), _rating_row("Old", Status="Deprecated"),
             _rating_row("Moved on", Status="Evolved to other tool")]))
        k.save_tools(pd.DataFrame([_tool_row(k, "Solo", Status="Deprecated")]))

        def tiles_of(html):
            return dict(re.findall(r'<div class="label">([^<]*)</div><div class="value">([^<]*)<',
                                   html))

        html = es.gains_panel()
        results.append(check("snapshot gains: retired developments are not counted",
                             (tiles_of(html)["Developments"], tiles_of(html)["Still potential"]),
                             ("1", "1")))
        results.append(check("snapshot gains: the Deprecated one is kept in its own collapsed "
                             "section", "Retired developments (1)</summary>" in html, True))
        potentials = ("With potential external reach", "With a market equivalent")
        results.append(check("snapshot gains: retired developments are not in the potential tiles",
                             [tiles_of(html)[label] for label in potentials], ["1", "1"]))

        at = AppTest.from_file(str(sb.dashboard / "pages" / "5_Gains.py"),
                               default_timeout=60).run()
        shown = {m.label: m.value for m in at.metric}
        results.append(check("Gains page: nor in its potential and constant-use tiles",
                             [shown[label] for label in (*potentials,
                                                         "Constant use (Project Management)")],
                             ["1", "1", "1"]))
        results.append(check("Gains page: nor in the sentence under the grid",
                             any("Efficiency: 0 delivered, 0 in use & developing, "
                                 "1 potential." in c.value
                                 and "(visibility & reach): no dots." in c.value
                                 for c in at.caption), True))
    return results


def test_snapshot_sheet_missing_columns():
    """A sheet short of a column the Projects tab reads costs that chart, never the export."""
    results = []
    day = datetime(2026, 11, 2)
    row = {**_PAGE_FIELDS, "Project tag": "DNA_001", "Grupo": "A", "Register Project": day,
           "Hours in Timesheet": 4, "Non-quantifiable outputs": "A talk"}
    with _Sandbox() as sb:
        k, es = sb.imports("kpi_data", "export_snapshot")
        _write_empty_timelog(k)
        _write_year(k, 2026, [row])
        df, order, colors, cats, raw = k.load_timelog(dark=False)
        period = k.discover_periods()[0]
        load_projects, load_meetings = k.load_projects, k.load_meetings

        def export(no_project_cols=(), no_meeting_cols=()):
            k.load_projects = lambda *a: load_projects(*a).drop(columns=list(no_project_cols))
            k.load_meetings = lambda *a: pd.DataFrame(
                [{"Grupo": "A", "Time": 1, "Meeting Outputs": "Advice"}]
            ).drop(columns=list(no_meeting_cols))
            html = "".join(es.period_panels("p0", period, df, raw, order, lambda dark: colors,
                                            cats, pd.Timestamp(day), {}, {}, {}, {}))
            k.load_projects, k.load_meetings = load_projects, load_meetings
            return html, re.findall(r"Not drawn: this period's sheet has no (.*?) column", html)

        results.append(check("snapshot Projects tab: a full sheet draws every chart",
                             export()[1], []))
        html, noted = export(
            ["User Location", "Grupo", "Type of Data", "Project Trigger", "Project Outputs"],
            ["Meeting Outputs"])
        results.append(check("snapshot Projects tab: missing columns are named, not raised",
                             noted, ["'Type of Data', 'Project Trigger', 'Project Outputs'",
                                     "'User Location', 'Grupo'", "'Meeting Outputs'"]))
        results.append(check("snapshot Projects tab: the outputs table does without Grupo",
                             "<td>A talk</td>" in html, True))
        results.append(check("snapshot Projects tab: one definition column is enough to draw it",
                             export(["Type of Data", "Project Trigger"])[1], []))
    return results


def test_inherited_value():
    """A development that evolved hands its market price to its successor; Deprecated doesn't."""
    results = []
    from streamlit.testing.v1 import AppTest
    names = ["Evolved", "Heir", "Middle", "End", "Dropped", "After dropped", "Rich old",
             "Rich heir", "Blank heir", "Orphan"]
    ids = {n: f"SP{i:02d}" for i, n in enumerate(names, 1)}
    evolved, dropped = "Evolved to other tool", "Deprecated"
    status = {"Evolved": evolved, "Middle": evolved, "Dropped": dropped, "Rich old": evolved,
              "Orphan": evolved}
    grew_from = {"Heir": "Evolved", "Middle": "Evolved", "End": "Middle",
                 "After dropped": "Dropped", "Rich heir": "Rich old", "Blank heir": "Rich old"}
    prices = {"Evolved": 150, "Dropped": 30, "Rich old": 40, "Rich heir": 99, "Orphan": 7,
              "Blank heir": None}
    with _Sandbox() as sb:
        k, es, _ = sb.imports("kpi_data", "export_snapshot", "kpi_cache")
        _write_empty_timelog(k)
        _write_test_gains_workbook(
            k.GAINS_PATH, [{"ID": i, "Project": n} for n, i in ids.items()],
            {ids[n]: ids[parent] for n, parent in grew_from.items()})
        sheets = k.load_gains_sheets()
        sheets["Value"] = pd.DataFrame([
            {"ID": ids[n], "Project": n, "Audience": "Internal", "Value basis": f"basis {n}",
             "Unit price (€)": p, "Unit": "sample"} for n, p in prices.items()])
        # Else the live and the retired grid are both empty, and Streamlit refuses twin charts.
        sheets["Gains"]["Faster project completion"] = "x"
        k.save_gains_sheets(sheets)
        k.save_goals(pd.DataFrame([_rating_row(n, Status=status.get(n, "")) for n in names]))
        k.save_tools(pd.DataFrame([_tool_row(k, "Solo")]))
        before = k.GAINS_PATH.read_bytes()

        data = k.load_expected_gains(k.load_goals(), k.load_tools())
        value = data["value"]
        live = value[value["retired_as"] == ""]
        results.append(check(
            "inherited value: to the successor, down a chain, over a blank price, never over "
            "its own, never from a Deprecated one",
            sorted(zip(live["Project"], live["unit_price"], live["inherited_from"])),
            [("Blank heir", 40.0, "Rich old"), ("End", 150.0, "Evolved"),
             ("Heir", 150.0, "Evolved"), ("Rich heir", 99.0, "")]))
        results.append(check("inherited value: a retired row nobody took over is named",
                             k.value_not_listed(value), ["Dropped", "Orphan"]))
        flags = data["developments"].set_index("Project")["Market-equivalent value"]
        results.append(check("inherited value: the heir carries the market-equivalent flag",
                             [n for n in names if flags[n]], ["Heir", "End", "Blank heir"]))
        results.append(check("inherited value: nothing is written to gains.xlsx",
                             k.GAINS_PATH.read_bytes() == before, True))
        results.append(check("value_price: the unit reads the same with or without 'per'",
                             [k.value_price({"unit_price": p, "Unit": u}) for p, u in
                              ((150.0, "sample"), (150.0, "per sample"), (None, "sample"))],
                             [("€150", "per sample")] * 2 + [("—", "")]))

        at = AppTest.from_file(str(sb.dashboard / "pages" / "5_Gains.py"),
                               default_timeout=60).run()

        def rows_of(at):
            table = next(h.proto.body for h in at.get("html") if "gv-table" in h.proto.body)
            return re.findall(r'<th scope="row">([^<]*)', table)

        current = rows_of(at)
        results.append(check("Gains page: Current lists live developments only",
                             sorted(current), ["Blank heir", "End", "Heir", "Rich heir"]))
        results.append(check("Gains page: and says what it leaves out",
                             any(c.value == "2 retired and not listed: Dropped, Orphan."
                                 for c in at.caption), True))
        at.segmented_control(key="gains_value_scope").set_value("Include retired").run()
        results.append(check("Gains page: Include retired adds the retired ones",
                             sorted(set(rows_of(at)) - set(current)),
                             ["Dropped", "Evolved", "Orphan", "Rich old"]))
        html = es.gains_panel()
        section = html[html.index("<h3>Value potential</h3>"):html.index("<h3>Reuse")]
        main, retired = section.split("<details>")
        results.append(check("snapshot gains: same split, retired ones collapsed",
                             (re.findall(r"<strong>([^<]*)", main) == current,
                              sorted(re.findall(r"<strong>([^<]*)", retired))),
                             (True, ["Dropped", "Evolved", "Orphan", "Rich old"])))
    return results


# --- The reporting year that creates itself, the unlimited project sheet, all-year hours ------

_YEAR_COLS = ["Project tag", "Short Description", "Grupo", "Register Project", "Begining",
              "Final Report Sent", "Closing Day", "Hours in Timesheet", "Number of Meetings",
              "Hours (auto)"]
# What the pages' charts read besides, for the test that runs them.
_PAGE_FIELDS = {"User Type": "Lab", "User Location": "Oeiras", "User": "X", "Type of Data": "RNA",
                "Project Outputs": "Report", "Project Trigger": "User-Requested",
                "First User Meeting/Shared Data": datetime(2026, 11, 2), "Number of Reports": 1,
                "Price Charged": 0, "Non-quantifiable outputs": "", "Notas": ""}


def _write_year(k, y1, rows):
    """A KPI workbook for the year `y1`, in the sandbox's Data/."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{y1}_CALENDAR"
    cols = _YEAR_COLS + [c for c in _PAGE_FIELDS if any(c in row for row in rows)]
    ws.append(cols)
    ws["A1"].font = openpyxl.styles.Font(bold=True)
    ws.column_dimensions["B"].width = 42
    for row in rows:
        ws.append([row.get(c) for c in cols])
    wb.create_sheet(f"{y1}_CALENDAR_meetings").append(["Grupo", "Time", "Meeting Outputs"])
    path = k.DATA_DIR / f"KPI_{y1}.xlsx"
    wb.save(path)
    return path


def test_create_current_year():
    results = []
    day = datetime(2026, 11, 2)
    closed = {"Project tag": "GEN_001", "Grupo": "A", "Register Project": day, "Begining": day,
              "Final Report Sent": day, "Closing Day": datetime(2026, 12, 1), "Hours in Timesheet": 4}
    open_ = {"Project tag": "GEN_002", "Short Description": "open", "Grupo": "B",
             "Register Project": day, "Hours in Timesheet": "=-5", "Number of Meetings": "=2+1",
             "Hours (auto)": 9}
    sent = {"Project tag": "GEN_003", "Register Project": day, "Final Report Sent": day}
    with _sandboxed_kd() as k:
        k.LAST_SAMPLE_YEAR = "2000"  # these projects stand for real ones
        old = _write_year(k, 2026, [closed, open_, sent])
        before = old.read_bytes()
        new = k.DATA_DIR / "KPI_2027.xlsx"
        files = lambda: sorted(f.name for f in k.DATA_DIR.iterdir()
                               if f.name != k.ROLLOVER_PATH.name)

        results.append(check("new year: nothing on 31 December",
                              (k.create_current_year("2026-12-31"), files()), (None, [old.name])))

        owner = old.with_name(f"~${old.name}")
        owner.write_bytes(b"")
        try:
            k.create_current_year("2027-01-01")
            refused = False
        except PermissionError:
            refused = True
        owner.unlink()
        results.append(check("new year: old workbook open in Excel, nothing created",
                              (refused, files()), (True, [old.name])))

        real_publish = k._publish_new_file

        def fail(tmp, target):
            raise OSError("disk full")

        k._publish_new_file = fail
        try:
            k.create_current_year("2027-01-01")
        except OSError:
            pass
        k._publish_new_file = real_publish
        results.append(check("new year: a failed write leaves nothing behind",
                              (files(), k.ROLLOVER_PATH.exists()), ([old.name], False)))

        real_discover = k.discover_periods
        known = real_discover()  # read before the junk file is there
        new.write_bytes(b"not a workbook")
        k.discover_periods = lambda: known  # the name is taken by a file without the sheet
        try:
            k.create_current_year("2027-01-01")
            refused = False
        except FileExistsError:
            refused = True
        k.discover_periods = real_discover
        results.append(check("new year: an existing file is never overwritten",
                              (refused, new.read_bytes(), files()),
                              (True, b"not a workbook", [old.name, new.name])))
        new.unlink()

        k.discover_periods = lambda: known  # both sessions saw no 2027 sheet
        made = k.create_current_year("2027-01-01")
        stamp = new.read_bytes()
        second = iter([known, real_discover()])
        k.discover_periods = lambda: next(second)
        late = k.create_current_year("2027-01-01")
        k.discover_periods = real_discover
        results.append(check("new year: two sessions at once make one file",
                              (late, new.read_bytes() == stamp, files()),
                              (None, True, [old.name, new.name])))

        results.append(check("new year: open and report-sent projects are carried",
                              (made["label"], made["carried"]),
                              ("2027", ["GEN_002", "GEN_003"])))
        results.append(check("new year: a second load changes nothing",
                              (k.create_current_year("2027-01-01"), new.read_bytes() == stamp),
                              (None, True)))
        results.append(check("new year: the old workbook is byte-identical",
                              old.read_bytes() == before, True))
        wb = openpyxl.load_workbook(new)
        ws = wb["2027_CALENDAR"]
        row = dict(zip(_YEAR_COLS, [c.value for c in ws[2]]))
        results.append(check("new year: headers, style, width and the meetings headers",
                              (wb.sheetnames, [c.value for c in ws[1]] == _YEAR_COLS,
                               ws["A1"].font.bold, ws.column_dimensions["B"].width,
                               [c.value for c in wb["2027_CALENDAR_meetings"][1]]),
                              (["2027_CALENDAR", "2027_CALENDAR_meetings"], True, True, 42.0,
                               ["Grupo", "Time", "Meeting Outputs"])))
        results.append(check("new year: a carried row keeps its details, hours columns blank",
                              (row["Short Description"], row["Grupo"], row["Register Project"],
                               row["Number of Meetings"], row["Hours in Timesheet"], row["Hours (auto)"]),
                              ("open", "B", day, "=2+1", None, None)))
        wb.close()

        newest_first = k.discover_periods()
        results.append(check("new year: a future year isn't the current one",
                              (newest_first[0]["label"],
                               k.current_year(newest_first, "2026-12-27")),
                              ("2027", "2026")))
    return results


def test_new_year_carries_special_projects():
    results = []
    with _sandboxed_kd() as k:
        k.LAST_SAMPLE_YEAR = "2000"  # these projects stand for real ones
        _write_year(k, 2026, [{"Project tag": "GEN_001"}])
        k.save_goals(pd.DataFrame([
            _rating_row("Open", Years="2026"),
            _rating_row("Handed", Years="", Delivered=True),       # delivered, still unfinished
            _rating_row("Done", Years="2026", Completed="2026-11-24"),
            _rating_row("Dropped", Years="2026", Status="Deprecated"),
            _rating_row("Replaced", Years="2026", Status="Evolved to other tool"),
            _rating_row("Promoted", Years="2026"),            # a tool, still unfinished
            _rating_row("Shelved", Years="2026"),             # so is this; its tool is retired
            _rating_row("Older", Years="2025"),
        ]))
        k.save_tools(pd.DataFrame([_tool_row(k, "Promoted", source="Promoted"),
                                   _tool_row(k, "Shelved", source="Shelved", Status="Deprecated")]))
        before = k.GOALS_PATH.read_bytes()
        new = k.DATA_DIR / "KPI_2027.xlsx"

        owner = k.GOALS_PATH.with_name(f"~${k.GOALS_PATH.name}")
        owner.write_bytes(b"")
        try:
            k.create_current_year("2027-01-01")
            refused = False
        except PermissionError:
            refused = True
        owner.unlink()
        results.append(check("new year: ratings open in Excel, neither file is written",
                              (refused, new.exists(), k.GOALS_PATH.read_bytes() == before),
                              (True, False, True)))

        real_publish = k._publish_new_file

        def fail(tmp, target):
            raise OSError("disk full")

        k._publish_new_file = fail
        try:
            k.create_current_year("2027-01-01")
        except OSError:
            pass
        k._publish_new_file = real_publish
        results.append(check("new year: a failed workbook write puts the ratings back",
                              (new.exists(), k.GOALS_PATH.read_bytes() == before), (False, True)))

        made = k.create_current_year("2027-01-01")
        years = dict(zip(k.load_goals()["Project"], k.load_goals()["Years"]))
        both = "2026; 2027"
        results.append(check("new year: only unfinished, unretired Special Projects move on",
                              (made["special"], years["Open"], years["Handed"],
                               years["Promoted"],
                               years["Shelved"],
                               [years[n] for n in ("Done", "Dropped", "Replaced")],
                               years["Older"]),
                              (["Open", "Handed", "Promoted", "Shelved"], both, both, both, both,
                               ["2026"] * 3, "2025")))

        goals = k.load_goals()
        goals.loc[goals["Project"] == "Open", "Years"] = "2026"
        k.save_goals(goals)
        k.create_current_year("2027-01-02")
        results.append(check("new year: a project taken off the new year stays off",
                              k.load_goals().set_index("Project").at["Open", "Years"], "2026"))
    return results


def test_new_year_made_by_hand():
    """A workbook made by hand gets what it lacks, once, and nothing in it is changed."""
    results = []
    day = datetime(2026, 11, 2)
    last_year = [{"Project tag": "GEN_001", "Register Project": day, "Grupo": "A"},
                 {"Project tag": "GEN_002", "Register Project": day, "Grupo": "B", "Hours in Timesheet": 3}]
    sheet = "2027_CALENDAR"
    with _sandboxed_kd() as k:
        k.LAST_SAMPLE_YEAR = "2000"  # these projects stand for real ones
        _write_year(k, 2026, last_year)
        k.save_goals(pd.DataFrame([_rating_row("Open", Years="2026"),
                                   _rating_row("Other", Years="2026")]))
        new = _write_year(k, 2027, [{"Project tag": "gen_001", "Grupo": "mine"},
                                    {"Project tag": "GEN_009", "Grupo": "new"}])
        before = new.read_bytes()

        real_write = k.write_json_store

        def fail(path, data):
            raise OSError("disk full")

        k.write_json_store = fail
        try:
            k.create_current_year("2027-01-01")
        except OSError:
            pass
        k.write_json_store = real_write
        results.append(check("hand-made year: a failure part-way puts both files back",
                              (new.read_bytes() == before, set(k.load_goals()["Years"])),
                              (True, {"2026"})))

        made = k.create_current_year("2027-01-01")
        rows = k.load_projects(new, sheet)
        results.append(check("hand-made year: only what it lacks is added, its own rows stay",
                              (made["created"], made["carried"], made["special"],
                               rows[["Project tag", "Grupo"]].values.tolist(),
                               rows["Hours in Timesheet"].isna().all()),
                              (False, ["GEN_002"], ["Open", "Other"],
                               [["gen_001", "mine"], ["GEN_009", "new"], ["GEN_002", "B"]], True)))

        goals = k.load_goals()
        goals["Years"] = "2026"  # every project taken off the new year again
        k.save_goals(goals)
        stamp = new.read_bytes()
        results.append(check("hand-made year: it happens once",
                              (k.create_current_year("2027-01-02"), new.read_bytes() == stamp,
                               set(k.load_goals()["Years"]), k.load_rollovers()["2027"]["carried"]),
                              (None, True, {"2026"}, ["GEN_002"])))

    with _sandboxed_kd() as k:  # a sheet with nothing in it, not even headers
        k.LAST_SAMPLE_YEAR = "2000"  # these projects stand for real ones
        _write_year(k, 2026, last_year)
        wb = openpyxl.Workbook()
        wb.active.title = sheet
        wb.save(k.DATA_DIR / "KPI_2027.xlsx")
        k.create_current_year("2027-01-01")
        results.append(check("hand-made year: a blank sheet gets the headers and the projects",
                              list(k.load_projects(k.DATA_DIR / "KPI_2027.xlsx",
                                                   sheet)["Project tag"]), ["GEN_001", "GEN_002"]))

    with _sandboxed_kd() as k:  # the sample years: up to FIRST_PROJECT_YEAR nothing is filled in
        _write_year(k, 2025, last_year)
        _write_year(k, 2026, [])
        k.save_goals(pd.DataFrame([_rating_row("Open", Years="2025")]))
        stored = lambda: {f.name: f.read_bytes() for f in k.DATA_DIR.iterdir()}
        before = stored()
        results.append(check("sample years: 2025 and 2026 are left alone, every file unchanged",
                              (k.FIRST_PROJECT_YEAR,
                               [k.create_current_year(day) for day in ("2025-06-01", "2026-12-31")],
                               stored() == before), ("2026", [None, None], True)))

    with _sandboxed_kd() as k:  # 2027 starts empty; from then on projects are carried as usual
        _write_year(k, 2026, last_year)
        k.save_goals(pd.DataFrame([_rating_row("Open", Years="2026")]))
        stored = {f.name: f.read_bytes() for f in k.DATA_DIR.iterdir()}
        made = k.create_current_year("2027-01-01")
        results.append(check("sample years: 2027 gets the headers and nothing else, the sample is untouched",
                              (made["created"], made["carried"], made["special"], made["check"],
                               len(k.load_projects(made["file"], sheet)),
                               [c.value for c in openpyxl.load_workbook(made["file"])[sheet][1]] == _YEAR_COLS,
                               all((k.DATA_DIR / n).read_bytes() == b for n, b in stored.items())),
                              (True, [], [], [], 0, True, True)))
        k.append_project_row(made["file"], sheet, {"Project tag": "GEN_050", "Register Project": day})
        k.save_goals(pd.concat([k.load_goals()[k.GOALS_EDIT_COLS],
                                pd.DataFrame([_rating_row("Mine", Years="2027")])]))
        made = k.create_current_year("2028-01-01")
        results.append(check("sample years: 2027's own projects are carried into 2028",
                              (made["carried"], made["special"]), (["GEN_050"], ["Mine"])))
    return results


def test_new_year_closing_day_typos():
    day = datetime(2026, 11, 2)
    with _sandboxed_kd() as k:
        k.LAST_SAMPLE_YEAR = "2000"  # these projects stand for real ones
        _write_year(k, 2026, [
            {"Project tag": "CLOSED", "Register Project": day, "Closing Day": datetime(2027, 1, 5)},
            {"Project tag": "TYPO", "Register Project": day, "Closing Day": datetime(2026, 1, 5)},
            {"Project tag": "TEXT", "Register Project": day, "Closing Day": "see email"},
            {"Project tag": "OPEN", "Register Project": day}])
        made = k.create_current_year("2027-01-01")
    return [check("new year: a closing date typed too early is closed, text isn't; both are named",
                  (made["carried"], made["check"]), (["TEXT", "OPEN"], ["TYPO", "TEXT"]))]


def test_new_year_two_servers():
    """Two server processes creating the year at the same moment: one does it, all of it."""
    import subprocess
    import time
    child = ("import sys, time, kpi_data as kd\n"
             "kd.LAST_SAMPLE_YEAR = '2000'\n"
             "while time.time() < float(sys.argv[1]): time.sleep(0.0005)\n"
             "print(bool(kd.create_current_year('2027-01-01')))\n")
    with _sandboxed_kd() as k:
        k.LAST_SAMPLE_YEAR = "2000"  # these projects stand for real ones
        _write_year(k, 2026, [{"Project tag": "GEN_001"}])
        k.save_goals(pd.DataFrame([_rating_row("Open", Years="2026")]))
        start = str(time.time() + 4)
        servers = [subprocess.Popen([sys.executable, "-c", child, start], text=True,
                                    cwd=Path(k.__file__).parent, stdout=subprocess.PIPE)
                   for _ in range(2)]
        said = sorted(p.communicate()[0].strip() for p in servers)
        return [check("new year: two servers at once, one creates it and the projects move",
                      (said, k.load_goals().at[0, "Years"]),
                      (["False", "True"], "2026; 2027"))]


def test_add_data_keeps_years_apart():
    """A carried project has the same tag in two years: saving one must not write the other."""
    results = []
    from streamlit.testing.v1 import AppTest
    day = datetime(2026, 11, 2)
    with _Sandbox() as sb:
        k, _ = sb.imports("kpi_data", "kpi_cache")
        y1 = k.reporting_year_start().year
        base = {**_PAGE_FIELDS, "Project tag": "GEN_001", "Register Project": day, "Begining": day}
        old = _write_year(k, y1 - 1, [{**base, "Short Description": "old", "Number of Meetings": 1,
                                       "Grupo": "A", "Notas": "old note"}])
        _write_year(k, y1, [{**base, "Short Description": "new", "Number of Meetings": 9,
                             "Grupo": "B", "Notas": "new note", "Number of Reports": 7,
                             "Price Charged": 240}])
        before = k.load_projects(old, f"{y1 - 1}_CALENDAR").astype(str)
        at = AppTest.from_file(str(sb.dashboard / "pages" / "4_Add_Data.py"), default_timeout=60).run()
        at.selectbox(key="selected_period").set_value(f"{y1 - 1}").run()
        [b for b in at.button if "Save changes" in b.label][0].click().run()
        after = k.load_projects(old, f"{y1 - 1}_CALENDAR").astype(str)
        results.append(check("Add Data: switching year, then saving untouched, changes nothing",
                              (len(at.exception), after.equals(before)), (0, True)))
        kept = []
        k.update_project_row(old, f"{y1 - 1}_CALENDAR", "GEN_001", {"Number of Meetings": None})
        for typed in (None, 0):
            at = AppTest.from_file(str(sb.dashboard / "pages" / "4_Add_Data.py"), default_timeout=60)
            at.session_state["selected_period"] = f"{y1 - 1}"
            at.run()
            at.number_input(key=f"edit_meetings_{y1 - 1}_GEN_001").set_value(typed)
            [b for b in at.button if "Save changes" in b.label][0].click().run()
            count = k.load_projects(old, f"{y1 - 1}_CALENDAR")["Number of Meetings"].iloc[0]
            kept.append((len(at.exception), None if pd.isna(count) else int(count)))
        results.append(check("Add Data: a blank meeting count stays blank, 0 is saved as 0",
                              kept, [(0, None), (0, 0)]))
        at.text_input(key="new_project_tag").set_value(" gen_001 ")
        [b for b in at.button if "Add project" in b.label][0].click().run()
        results.append(check("Add Data: a tag already in the year is refused",
                              (any("already in" in e.value for e in at.error),
                               len(k.load_projects(old, f"{y1 - 1}_CALENDAR"))), (True, 1)))

        # Typed twice in Excel, with no hours in the time log.
        k.append_project_row(old, f"{y1 - 1}_CALENDAR", {**base, "Grupo": "A", "Hours in Timesheet": 4})
        _write_empty_timelog(k)
        broken = []
        for year in (f"{y1 - 1}", f"{y1}"):
            at = AppTest.from_file(str(sb.dashboard / "pages" / "1_Projects_Review.py"), default_timeout=60)
            at.session_state["selected_period"] = year
            broken += [e.message for e in at.run().exception]
        results.append(check("Projects Review: a tag on two rows breaks neither year", broken, []))
    return results


def test_pages_without_the_workbooks():
    """Every page through the router, first request to the server, with a workbook locked."""
    results = []
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k, _ = sb.imports("kpi_data", "kpi_cache")
        _write_empty_timelog(k)
        k.save_tools(pd.DataFrame([_tool_row(k, "Alpha")]))
        k.save_goals(pd.DataFrame([_rating_row("Alpha")]))
        year = k.reporting_year_start().year
        _write_year(k, year - 1, [{"Project tag": "GEN_001"}])

        def open_page(name, readonly=False):
            at = AppTest.from_file(str(sb.dashboard / "KPI_Report.py"), default_timeout=60)
            if readonly:
                at.query_params["readonly"] = "true"
            return at.switch_page(f"pages/{name}.py").run()

        at = open_page("8_Time_Tracker", readonly=True)
        results.append(check("first request, a read-only link to Time Tracker: not offered",
                              ("Time Tracker" in [t.value for t in at.title],
                               any("Start" in b.label for b in at.button),
                               len(list(k.DATA_DIR.glob("KPI*.xlsx")))), (False, False, 1)))
        open_page("3_Tools")
        results.append(check("first request, a link to one page: the year is still created",
                              len(list(k.DATA_DIR.glob("KPI*.xlsx"))), 2))

        def locked():
            raise PermissionError(13, "locked", "KPI_x.xlsx")

        import streamlit as st
        st.cache_data.clear()
        k.discover_periods = locked
        broken = {}
        for path in sorted((sb.dashboard / "pages").glob("*.py")):
            at = open_page(path.stem)
            if at.exception or not any("can't be read" in w.value for w in at.warning):
                broken[path.stem] = [e.message for e in at.exception]
        results.append(check("a locked workbook: every page says so and none crashes", broken, {}))
        st.cache_data.clear()
    return results


def test_project_sheet_has_no_limit():
    results = []
    day = datetime(2026, 11, 2)
    with _sandboxed_kd() as k:
        rows = [{"Project tag": f"PROT_{n:03d}", "Register Project": day, "Hours in Timesheet": 1}
                for n in range(1, 34)]
        rows.insert(10, {})                                            # an empty row
        rows += [{"Grupo": "C", "Register Project": day},              # blank tag, real row
                 {"Number of Meetings": 1}]                            # a stray count
        path = _write_year(k, 2026, rows)
        sheet = "2026_CALENDAR"
        projects = k.load_projects(path, sheet)
        results.append(check("project sheet: 34 projects; empty and number-only rows skipped",
                              (len(projects), list(projects["Project tag"]).count(""),
                               projects.index[-1] + 2), (34, 1, 36)))
        k.append_project_row(path, sheet, {"Project tag": "PROT_034", "Grupo": "D"})
        first_empty = openpyxl.load_workbook(path)[sheet]["A12"].value
        k.append_project_row(path, sheet, {"Project tag": "PROT_035", "Grupo": "D"})
        ws = openpyxl.load_workbook(path)[sheet]
        results.append(check("project sheet: adding fills the empty row, then the end",
                              (first_empty, ws["A38"].value, ws["I37"].value),
                              ("PROT_034", "PROT_035", 1)))
        k.update_project_row(path, sheet, "PROT_035", {"Short Description": "last"})
        projects = k.load_projects(path, sheet)
        k.sync_auto_hours_column(path, sheet, projects)
        projects = k.load_projects(path, sheet)
        last = projects[projects["Project tag"] == "PROT_035"].iloc[0]
        results.append(check("project sheet: edit and Hours (auto) reach the last row",
                              (len(projects), last["Short Description"], last["Hours (auto)"]),
                              (36, "last", 0.0)))
    return results


def test_project_hours_all_years():
    results = []
    periods = [{"label": f"{y}", "file": y, "sheet": "s",
                "start": pd.Timestamp(y, 1, 1), "end": pd.Timestamp(y + 1, 1, 1)}
               for y in (2027, 2026, 2025)]
    books = {2025: [("A", 5), ("B", 3)], 2026: [("A", -5), ("B", None)], 2027: [("A", None)]}

    def load(year, sheet):
        return pd.DataFrame(books[year], columns=["Project tag", "Hours in Timesheet"])

    log = pd.DataFrame({"Project": ["A"], "Hours (exact)": [21.5],
                        "_week_sort": [pd.Timestamp("2026-11-02")]})
    years = kd.project_hours_all_years(periods, log, load)
    results.append(check("all-year hours: each year's own rule, added by tag",
                          years, {"A": {"2025": (5.0, "Timesheet"), "2026": (21.5, "time log")},
                                  "B": {"2025": (3.0, "Timesheet")}}))
    shown = [kd.project_hours_overall(load(y, "s"), kd.filter_to_period(log, p), years)
             for y, p in zip((2027, 2026, 2025), periods)]
    results.append(check("all-year hours: the same total whichever year is shown",
                          [h["A"] for h, _, _ in shown], [26.5, 26.5, 26.5]))
    results.append(check("all-year hours: the split, only for more than one year",
                          shown[0][2], {"A": "26h30min: 5h in 2025, 21h30min in 2026"}))

    books[2026][0] = ("a", 7)
    years = kd.project_hours_all_years(periods, None, load)
    results.append(check("all-year hours: a tag typed in other capitals is the same project",
                          (years["A"], kd.project_hours_overall(load(2026, "s"), None, years)[0]["a"]),
                          ({"2025": (5, "Timesheet"), "2026": (7, "Timesheet")}, 12)))
    books[2026][0] = ("A", -5)

    def locked(year, sheet):
        if year == 2025:
            raise PermissionError("locked")
        return load(year, sheet)

    results.append(check("all-year hours: a locked workbook is skipped",
                          sorted(kd.project_hours_all_years(periods, log, locked)), ["A"]))
    return results


def test_turnaround_row_order():
    """Earliest first by when a project started for Sara, in the table and on the chart."""
    results = []

    def row(tag, register, begun, first=None, trigger="User-Requested"):
        done = pd.Timestamp(begun) + pd.Timedelta(5, "D")
        return {"Project tag": tag, "Project Trigger": trigger,
                "First User Meeting/Shared Data": pd.Timestamp(first or register),
                "Register Project": pd.Timestamp(register), "Begining": pd.Timestamp(begun),
                "Final Report Sent": done, "Closing Day": done, "Hours in Timesheet": 1}

    projects = pd.DataFrame([
        row("LATE", "2026-03-01", "2026-03-02"),
        row("INHERITED", "2025-05-01", "2026-02-01", trigger="Inherited Project"),
        row("NO_REGISTER", None, "2026-04-01", first="2026-01-20"),
        row("EARLY", "2026-01-05", "2026-01-06"),
    ])
    table = kd.lead_time_table(projects, period_end=pd.Timestamp("2026-10-15"))
    order = ["EARLY", "NO_REGISTER", "INHERITED", "LATE"]
    results.append(check("turnaround order: inherited by Begining, blank register by first contact",
                          list(table["Project tag"]), order))
    yaxis = kc.fig_lead_time_stages(table).layout.yaxis
    results.append(check("turnaround order: the chart keeps the table's, top to bottom",
                          (list(yaxis.categoryarray), yaxis.autorange), (order, "reversed")))
    return results


def test_forgiven_pause_hatch():
    """Clear stripes when only working time is forgiven, faint when total turnaround is."""
    results = []
    mondays = list(pd.date_range("2026-01-05", periods=9, freq="7D"))
    log = pd.DataFrame({"Project": "A", "Hours (exact)": 1.0, "_week_sort": mondays[::2]})
    log["_week_end"] = log["_week_sort"] + pd.Timedelta(6, "D")
    report = mondays[-1] + pd.Timedelta(4, "D")
    projects = pd.DataFrame({"Project tag": ["A"], "Register Project": [mondays[0]],
                             "First User Meeting/Shared Data": [mondays[0]],
                             "Begining": [mondays[0]], "Final Report Sent": [report],
                             "Closing Day": [report], "Hours in Timesheet": [0]})
    # The four empty weeks. Total-only comes first: a swatch taken from it would be faint.
    ticks = [(False, True), (True, False), (True, True), (False, False)]
    notes = {"A": {str(week.date()): {"note": "", "forgive_working": w, "forgive_total": t}
                   for week, (w, t) in zip(mondays[1::2], ticks)}}
    table = kd.lead_time_table(projects, log, period_end=pd.Timestamp("2026-10-15"),
                               pause_notes=notes)
    pauses = [t for t in kc.fig_lead_time_stages(table, pause_notes=notes).data
              if t.type == "bar" and str(t.name).startswith("Paused")]
    drawn = [(t.marker.pattern.shape, t.marker.pattern.solidity) for t in pauses if t.base]
    results.append(check("pause hatch: total-only and both faint, working-only clear",
                          [(shape, solid) for shape, solid in drawn[:3]],
                          [("/", 0.12), ("/", 0.35), ("/", 0.12)]))
    results.append(check("pause hatch: an unforgiven week has none",
                          [shape for shape, _ in drawn[3:]], [""]))
    results.append(check("pause hatch: the forgiven legend swatch is the clear one",
                          [t.marker.pattern.solidity for t in pauses
                           if t.name == "Paused (forgiven)" and t.showlegend is not False],
                          [0.35]))
    return results


def test_carried_project_keeps_its_history():
    """In the new year a carried project shows its hours, pauses and forgiven weeks from before."""
    results = []
    real_now = pd.Timestamp.now
    monday = pd.Timestamp("2026-11-23")
    log = pd.DataFrame({"Project": ["A"] * 3, "Hours (exact)": [2.0, 3.0, 1.0],
                        "_week_sort": [monday, monday + pd.Timedelta(21, "D"),
                                       pd.Timestamp("2027-01-04")]})
    log["_week_end"] = log["_week_sort"] + pd.Timedelta(6, "D")
    old = {"start": pd.Timestamp("2026-01-01"), "end": pd.Timestamp("2027-01-01")}
    new = {"start": pd.Timestamp("2027-01-01"), "end": pd.Timestamp("2028-01-01")}
    projects = pd.DataFrame({"Project tag": ["A"], "Register Project": [monday],
                             "First User Meeting/Shared Data": [monday], "Begining": [monday],
                             "Final Report Sent": [pd.NaT], "Closing Day": [pd.NaT],
                             "Hours in Timesheet": [0]})
    notes = {"A": {"2026-11-30": {"note": "", "forgive_working": True, "forgive_total": True}}}

    def row(period, timelog):
        return kd.lead_time_table(projects, kd.filter_to_period(timelog, period),
                                  period_end=period["end"], pause_notes=notes,
                                  timelog=timelog).iloc[0]

    pd.Timestamp.now = classmethod(lambda cls, tz=None: cls("2027-01-06 10:00"))
    try:
        r = row(new, log)
        results.append(check("carried project: first hours, pauses and forgiven days from last year",
                              (r["real_start"], r["weeks_active"], [g["weeks"] for g in r["gaps"]],
                               r["working_days"] - r["working_days_counted"]),
                              (monday, 3, [2, 2], 7)))
        r = row(new, log.iloc[:2])
        results.append(check("carried project: the same before any hours in the new year",
                              (r["real_start"], r["weeks_active"],
                               r["working_days"] - r["working_days_counted"]), (monday, 2, 7)))
        results.append(check("carried project: the old year doesn't see the new year's hours",
                              row(old, log)["weeks_active"], 2))
    finally:
        pd.Timestamp.now = real_now
    results.append(check("needs attention: worked last week, last year, is not 'not started'",
                          len(kd.project_attention(projects, log.iloc[:2],
                                                   today=pd.Timestamp("2027-01-01"))), 0))
    quiet = kd.project_attention(projects, log.iloc[:2], today=pd.Timestamp("2027-02-01"))
    results.append(check("needs attention: later it is 'quiet', from its real last hours",
                          quiet[["kind", "days"]].values.tolist(), [["quiet", 43]]))

    books = {"new": pd.DataFrame({"Project tag": ["A"], "Closing Day": [monday]}),
             "old": pd.DataFrame({"Project tag": ["a", "B", ""], "Closing Day": [pd.NaT] * 3})}
    lookup = kd.build_project_lookup([{"label": y, "file": y, "sheet": "s"} for y in books],
                                     lambda path, sheet: books[path])
    results.append(check("needs attention: a project with a newer row is only checked there",
                          [list(kd.not_carried_on(books[y], lookup, y)["Project tag"])
                           for y in books], [["A"], ["B", ""]]))
    return results


def test_cv_counts_a_carried_project_once():
    results = []
    d = pd.Timestamp
    cols = ["Project tag", "Project Trigger", "First User Meeting/Shared Data", "Begining",
            "Final Report Sent", "Closing Day"]
    sent = ["Sent", "User-Requested", d("2026-03-01"), d("2026-03-01"), d("2026-03-11"), pd.NaT]
    blank = ["", "User-Requested", pd.NaT, pd.NaT, pd.NaT, pd.NaT]
    late = ["Late", "User-Requested", d("2026-11-01"), d("2026-11-01")]
    consult = ["Advice", "Consulting", pd.NaT, pd.NaT, pd.NaT, pd.NaT]
    books = {2026: [sent, [*late, pd.NaT, pd.NaT], consult, blank],
             2027: [sent, [*late, d("2027-01-10"), pd.NaT], consult, blank]}
    periods = [{"label": f"{y}", "file": y, "sheet": "s", "meetings_sheet": "m",
                "start": d(y, 1, 1), "end": d(y + 1, 1, 1)} for y in (2027, 2026)]

    def load(year, sheet):
        return pd.DataFrame(books[year], columns=cols).assign(**{"Hours in Timesheet": 5})

    def metrics():
        return kd.cv_role_metrics(periods, load, lambda *a: pd.DataFrame())

    m = metrics()
    results.append(check("cv: per year, the report counts in the year it was sent",
                          [(p["label"], p["projects_total"], p["delivered"], p["median_working_days"])
                           for p in m["periods"]],
                          [("2027", 4, 1, 70.0), ("2026", 4, 1, 10.0)]))
    results.append(check("cv: totals count a tag once, and each row with no tag",
                          [m["totals"][c] for c in ("projects_total", "delivered", "consulting")],
                          [5, 2, 1]))
    books[2027][0] = ["SENT", *sent[1:]]
    results.append(check("cv: other capitals in the new year are still one project",
                          [metrics()["totals"][c] for c in ("projects_total", "delivered")], [5, 2]))
    books[2026][1] = [*late, d("2027-01-10"), pd.NaT]  # the date typed in both workbooks
    results.append(check("cv: a report date in both sheets still counts in its own year",
                          [p["delivered"] for p in metrics()["periods"]], [1, 1]))
    books[2027] = [consult]                            # never carried
    results.append(check("cv: a late report whose project has no row in that year isn't lost",
                          [p["delivered"] for p in metrics()["periods"]], [0, 2]))

    with _sandboxed_kd() as k:
        k.save_goals(pd.DataFrame([_rating_row("Open"), _rating_row("First", Completed="2026-12-31"),
                                   _rating_row("Second", Completed="2027-01-01")]))
        done = k.completed_special_projects(k.load_goals())
    results.append(check("cv: completed Special Projects, with the reporting year",
                          done, [("Second", "2027"), ("First", "2026")]))
    import kpi_cv_view as cvv
    card = cvv.current_role(m, [], [], str, completed=done)
    results.append(check("cv: the card names each one and its year",
                          ("special projects completed" in card,
                           "<span>First</span><b>2026</b>" in card,
                           "completed" in cvv.current_role(m, [], [], str)), (True, True, False)))
    return results


def test_closing_day_and_duplicate_tags():
    """A sheet with no Closing Day column loads and draws the Year tab's chart, a repeated
    Project tag keeps its first description, and the dates and held rows the Overview uses
    (workload_dates, incomplete_new_rows)."""
    results = []
    base = {"Project Trigger": "User Request", "Short Description": "d",
            "Register Project": pd.Timestamp("2026-01-05"), "Begining": pd.Timestamp("2026-01-12"),
            "First User Meeting/Shared Data": pd.Timestamp("2026-01-05"),
            "Final Report Sent": None, "Hours in Timesheet": 5,
            "Number of Meetings": 1, "Number of Reports": 1}
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "no_closing.xlsx"
        pd.DataFrame([{"Project tag": "STAT_001", **base}]).to_excel(
            path, sheet_name="Projects", index=False)
        projects = kd.load_projects(path, "Projects")
    results.append(check("load_projects: no Closing Day column loads without error",
                          list(projects["Project tag"]), ["STAT_001"]))
    start = pd.Timestamp("2026-01-01")
    fig = kc.fig_received_vs_finished(
        projects, pd.period_range("2026-01", "2027-01", freq="M"), start, None)
    results.append(check("received vs finished: draws for a sheet with no Closing Day column",
                          len(fig.data) > 0, True))
    frame = pd.DataFrame([{"Project tag": "STAT_001", "Short Description": "first"},
                          {"Project tag": "STAT_001", "Short Description": "second"},
                          {"Project tag": "", "Short Description": "blank"}])
    results.append(check("project_descriptions: a repeated tag keeps its first description",
                          kd.project_descriptions(frame).to_dict(), {"STAT_001": "first"}))

    # One project each: report after closing, closed with no report, open, Consulting.
    day = pd.Timestamp
    frame = pd.DataFrame({
        "Project Trigger": ["User Request"] * 3 + ["Consulting"],
        "First User Meeting/Shared Data": [day("2026-01-05")] * 4,
        "Register Project": [day("2026-01-05")] * 4,
        "Final Report Sent": [day("2026-04-02"), pd.NaT, pd.NaT, day("2026-04-02")],
        "Closing Day": [day("2026-03-02"), day("2026-03-02"), pd.NaT, pd.NaT],
    })
    begun, ended = kd.workload_dates(frame)
    results.append(check("workload_dates: a report ends it, even after Closing Day; else Closing Day",
                          list(ended[:3].dt.strftime("%m-%d").fillna("")), ["04-02", "03-02", ""]))
    results.append(check("workload_dates: a Consulting row never counts",
                          list(begun.notna()), [True, True, True, False]))

    edited = pd.DataFrame([
        {"Weekly entry name (chart)": "A", "Category": "", "Major task name (chart)": ""},
        {"Weekly entry name (chart)": "", "Category": "", "Major task name (chart)": "", "Hrs": 2},
        {"Weekly entry name (chart)": "", "Category": "", "Major task name (chart)": ""},
        {"Weekly entry name (chart)": "B", "Category": "Projects", "Major task name (chart)": "Code"},
    ])
    results.append(check("incomplete_new_rows: typed rows missing a tag, never an untouched blank",
                          kd.incomplete_new_rows([], edited), [0, 1]))
    return results


def test_overview_held_rows_and_picks():
    """A row a save couldn't write keeps its week offered and on screen, even once the week's
    last saved row is removed and the default has moved on; a week picked after the default
    moved is the week shown; a row selected for removal locks the week until discarded."""
    results = []
    import streamlit as st
    from streamlit.proto.WidgetStates_pb2 import WidgetState
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb, _server_already_running():
        k = _tracker_and_planner_sandbox(sb)
        k.LAST_SAMPLE_YEAR = "2000"
        k.create_current_year = lambda today=None: None
        st.cache_data.clear()  # an earlier test's list of reporting years would be handed back
        year = k.reporting_year_start().year - 1  # a closed year: it opens on its last logged week
        _write_year(k, year, [{**_PAGE_FIELDS, "Project tag": "GEN_001", "Grupo": "A",
                               "Short Description": "d", "Register Project": datetime(year, 2, 2),
                               "Begining": datetime(year, 2, 2)}])
        first = k.week_start_of(datetime(year, 1, 1)) + pd.Timedelta(14, "D")
        early, last, newer = (first + pd.Timedelta(7 * i, "D") for i in range(3))

        def log(*weeks):
            k.save_timelog(pd.DataFrame([
                k.new_timelog_row(w, "GEN_001", "Projects", "a", 1, 0) for w in weeks]))

        def page():
            return AppTest.from_file(str(sb.dashboard / "KPI_Report.py"),
                                     default_timeout=60).switch_page("pages/0_Overview.py").run()

        def widget_id(at, prefix):
            return next(e for e in at.dataframe if f"-{prefix}_" in e.proto.id).proto.id

        def send(at, *changes):
            states = at._tree.get_widget_states()
            for wid, value in changes:
                states.widgets.append(WidgetState(id=wid, string_value=json.dumps(value)))
            at._run(states)

        def removal(at, rows):
            return widget_id(at, "delrows"), {"selection": {"rows": rows, "columns": [], "cells": []}}

        def shown(at):
            return (len(at.exception), at.selectbox(key="week_select").value,
                    sum("Not saved yet" in w.value for w in at.warning))

        log(early, last)
        at = page()
        at.selectbox(key="week_select").set_value(early).run()
        # Row 0 selected for removal, row 1 (the first blank one) given hours only.
        next(b for b in at.button if b.label == "💾 Save changes to track_time.csv").click()
        send(at, (widget_id(at, "editor"), {"edited_rows": {"1": {"Hrs": 2}},
                                            "added_rows": [], "deleted_rows": []}),
             removal(at, [0]))
        results.append(check("Overview: a held row keeps a week whose last saved row is gone",
                              (shown(at), len(k.load_timelog()[0])), ((0, early, 1), 1)))
        log(last, newer)
        at.run()
        results.append(check("Overview: a held row keeps its week when the default moves on",
                              shown(at), (0, early, 1)))

        log(early, last)
        picking, idle = page(), page()
        log(early, last, newer)
        picking.selectbox(key="week_select").set_value(early).run()
        idle.run()
        results.append(check("Overview: a pick made after the default moved is the week shown",
                              (picking.selectbox(key="week_select").value,
                               idle.selectbox(key="week_select").value), (early, newer)))

        log(early, last)
        at = page()
        at.selectbox(key="week_select").set_value(early).run()
        log(early, last, newer)
        at.button(key="week_select_today").click().run()
        results.append(check("Overview: Today goes to the default as it stands on the click",
                              at.selectbox(key="week_select").value, newer))

        at = page()
        send(at, removal(at, [0]))
        locked = at.button(key="week_select_prev").disabled and at.selectbox(key="week_select").disabled
        next(b for b in at.button if b.label == "↩ Discard unsaved changes").click().run()
        results.append(check("Overview: a row selected for removal locks the week until discarded",
                              (locked, at.button(key="week_select_prev").disabled,
                               len(k.load_timelog()[0])), (True, False, 3)))
    return results


def test_reporting_year_pages():
    """The router creates the year (never read-only) and the selector opens on the current one."""
    results = []
    import streamlit as st
    from streamlit.testing.v1 import AppTest
    with _Sandbox() as sb:
        k, _ = sb.imports("kpi_data", "kpi_cache")
        k.LAST_SAMPLE_YEAR = "2000"  # these projects stand for real ones
        _write_empty_timelog(k)
        k.save_tools(pd.DataFrame([_tool_row(k, "Alpha")]))
        k.save_goals(pd.DataFrame([_rating_row("Alpha")]))
        now = k.reporting_year_start().year
        day = datetime(2026, 11, 2)
        _write_year(k, now - 1, [{**_PAGE_FIELDS, "Project tag": "GEN_001", "Grupo": "A",
                                  "Short Description": "d", "Register Project": day, "Begining": day,
                                  "Number of Meetings": 1, "Hours in Timesheet": 2}])
        files = lambda: sorted(f.name for f in k.DATA_DIR.glob("KPI*.xlsx"))

        def router(readonly=False):
            at = AppTest.from_file(str(sb.dashboard / "KPI_Report.py"), default_timeout=60)
            if readonly:
                at.query_params["readonly"] = "1"
            return at

        at = router(readonly=True).run()
        results.append(check("router: a read-only link creates nothing",
                              (len(at.exception), len(files())), (0, 1)))
        at = router().run()
        message = " ".join(s.value for s in at.success)
        results.append(check("router: the first load creates the year and names what it carried",
                              (len(files()), f"KPI_{now}.xlsx" in message,
                               "GEN_001" in message), (2, True, True)))
        at.run()
        real_discover = k.discover_periods

        def unreadable():
            raise PermissionError(13, "locked", "KPI_old.xlsx")

        st.cache_data.clear()
        k.discover_periods = unreadable
        warned = [w.value for w in router().run().warning]
        k.discover_periods = real_discover
        st.cache_data.clear()
        results.append(check("router: an unreadable workbook isn't reported as a year not created",
                              (any("can't be read" in w and "KPI_old.xlsx" in w for w in warned),
                               any("wasn't created" in w for w in warned)), (True, False)))
        _, kcache = sb.imports("kpi_data", "kpi_cache")
        kcache.discover_periods()  # cached, then the workbooks are locked
        k.discover_periods = unreadable
        try:
            hours = kcache.project_hours_all_years()
        except OSError:
            hours = "raised"
        k.discover_periods = real_discover
        results.append(check("kcache.project_hours_all_years: uses the cached list of years",
                              hours, {"GEN_001": {f"{now - 1}": (2.0, "Timesheet")}}))
        said = lambda: any("Created Data" in s.value for s in at.success)
        still = said()
        at.button(key="new_year_seen").click().run()
        gone = said()
        at.run()
        results.append(check("router: the message stays until it is dismissed",
                              (still, gone, said()), (True, False, False)))

        _write_year(k, now + 1, [])  # a year made before it starts
        current = f"{now}"
        previous = f"{now - 1}"
        shown = []
        for page in ("0_Overview", "1_Projects_Review", "4_Add_Data", "6_Publications_Courses",
                     "9_Data_Health"):
            at = router()
            at.switch_page(f"pages/{page}.py")
            at.run()
            shown.append((len(at.exception), at.selectbox(key="selected_period").value))
        results.append(check("selector: all five pages open on the current year",
                              shown, [(0, current)] * 5))
        at.selectbox(key="selected_period").set_value(previous).run()
        at.switch_page("pages/3_Tools.py").run()
        at.switch_page("pages/1_Projects_Review.py").run()
        results.append(check("selector: a picked year stays picked across pages",
                              at.selectbox(key="selected_period").value, previous))
    return results


def main():
    all_results = []
    all_results += test_decide_state()
    all_results += test_promoted_state()
    all_results += test_cv_role_trend()
    all_results += test_cv_portfolio_promoted()
    all_results += test_hours_charts_shared_time_note()
    all_results += test_hours_promoted_project_time()
    all_results += test_is_preprint()
    all_results += test_cv_publications()
    all_results += test_category_share_trend()
    all_results += test_specials_started_by_period()
    all_results += test_lead_time_coverage()
    all_results += test_zero_hour_rows_are_not_activity()
    all_results += test_apply_week_edits()
    all_results += test_accepted_push_rows()
    all_results += test_timelog_push_preview()
    all_results += test_push_send_default()
    all_results += test_push_record()
    all_results += test_push_status()
    all_results += test_unsent_weeks()
    all_results += test_push_blank_cells_round_trip()
    all_results += test_pack_lanes()
    all_results += test_default_week()
    all_results += test_gap_weeks()
    all_results += test_split_and_format_hm()
    all_results += test_strip_lineage_relation()
    all_results += test_load_expected_gains_only_a_tag_retires_a_parent()
    all_results += test_load_expected_gains_delivered_is_independent_of_retirement()
    all_results += test_load_expected_gains_constant_use_reads_reuse_sheet_not_overview()
    all_results += test_reuse_coverage_retired_and_constant_use()
    all_results += test_delivered_still_in_use()
    all_results += test_parent_carryover()
    all_results += test_save_delivered()
    all_results += test_load_tools_and_goals_never_return_float64_status_columns()
    all_results += test_load_tools_available_internally()
    all_results += test_order_project_options()
    all_results += test_away_periods()
    all_results += test_active_stretches()
    all_results += test_add_cv_skill_era()
    all_results += test_fig_cv_skill_matrix_eras_union()
    all_results += test_cv_html_to_pdf_wiring()
    all_results += test_calendar_label()
    all_results += test_calendar_selection()
    all_results += test_fig_week_calendar()
    all_results += test_planned_wash_kinds()
    all_results += test_update_project_row_set_change_clear()
    all_results += test_entry_segments()
    all_results += test_drawn_minutes()
    all_results += test_clip_segments()
    all_results += test_tracker_breakdown()
    all_results += test_entry_mutators()
    all_results += test_ics_parser()
    all_results += test_subtree_end()
    all_results += test_planner_store_round_trip()
    all_results += test_planner_done_derivation()
    all_results += test_planner_segments()
    all_results += test_planner_all_day_items()
    all_results += test_planner_wash_blocks()
    all_results += test_convert_planner_block_to_entry()
    all_results += test_planner_month_cells()
    all_results += test_planned_event_filter()
    all_results += test_task_markers()
    all_results += test_project_tasks_for()
    all_results += test_month_grid_days()
    all_results += test_month_cell_chips()
    all_results += test_month_chip_cap()
    all_results += test_month_selection()
    all_results += test_fig_planner_month()
    all_results += test_missed_tasks_excludes_finished_projects()
    all_results += test_resolve_from_event_key()
    all_results += test_week_add_from_event_key_survives_a_failed_save()
    all_results += test_timed_item_starts_here_agrees_with_the_grid()
    all_results += test_normalize_task_keys()
    all_results += test_task_store_and_excel_mirror()
    all_results += test_rename_project_tasks()
    all_results += test_json_stores_refuse_an_unreadable_file()
    all_results += test_task_date_helpers()
    all_results += test_task_schedule_cutoffs()
    all_results += test_predicted_end_fallback_order()
    all_results += test_export_tasks_to_excel()
    all_results += test_save_goals()
    all_results += test_unreadable_goal_dates_survive_a_save()
    all_results += test_grid_name_problem()
    all_results += test_similar_names()
    all_results += test_grid_has_unsaved_edits()
    all_results += test_name_taken_and_open_project_tasks()
    all_results += test_rename_development()
    all_results += test_promotion_link()
    all_results += test_save_all_or_nothing()
    all_results += test_promote_project_to_tool()
    all_results += test_shared_names()
    all_results += test_promotion_pages()
    all_results += test_project_years()
    all_results += test_special_projects_years()
    all_results += test_close_year()
    all_results += test_delivered_while_developing()
    all_results += test_retirement_rules()
    all_results += test_promotion_copy_and_parents()
    all_results += test_lineage_from_retirement()
    all_results += test_add_form_with_a_missing_project()
    all_results += test_retired_not_counted()
    all_results += test_rename_reaches_time_tags()
    all_results += test_pages_with_an_unreadable_store()
    all_results += test_cache_keeps_no_failed_read()
    all_results += test_data_health_page()
    all_results += test_special_projects_page()
    all_results += test_tools_page()
    all_results += test_time_tracker_delete()
    all_results += test_time_tracker_panel_keeps_seconds()
    all_results += test_time_tracker_panel_follows_the_entry()
    all_results += test_time_tracker_tick_column_counts_the_running_timer()
    all_results += test_time_tracker_grid_guards()
    all_results += test_time_tracker_saves_keep_what_they_should()
    all_results += test_activity_recording_starts_with_the_dashboard()
    all_results += test_time_tracker_panel_adds_a_backdated_entry()
    all_results += test_time_tracker_panel_opens_empty()
    all_results += test_planner_delete()
    all_results += test_reuse_count_and_repeat_development()
    all_results += test_load_goals_migrations()
    all_results += test_stored_stamps_not_in_iso()
    all_results += test_blank_project_tag()
    all_results += test_saved_grids_do_not_reapply_edits()
    all_results += test_planner_blank_end()
    all_results += test_collaboration_level_by_name()
    all_results += test_fig_goals_at_a_glance()
    all_results += test_fig_task_timeline()
    all_results += test_fig_all_projects_timeline()
    all_results += test_fig_tools_counts_and_special_project_hours()
    all_results += test_place_bubble_labels_returns_one_candidate_per_point()
    all_results += test_create_current_year()
    all_results += test_new_year_carries_special_projects()
    all_results += test_new_year_made_by_hand()
    all_results += test_new_year_closing_day_typos()
    all_results += test_new_year_two_servers()
    all_results += test_add_data_keeps_years_apart()
    all_results += test_pages_without_the_workbooks()
    all_results += test_project_sheet_has_no_limit()
    all_results += test_project_hours_all_years()
    all_results += test_turnaround_row_order()
    all_results += test_forgiven_pause_hatch()
    all_results += test_carried_project_keeps_its_history()
    all_results += test_cv_counts_a_carried_project_once()
    all_results += test_reporting_year_pages()
    all_results += test_closing_day_and_duplicate_tags()
    all_results += test_overview_held_rows_and_picks()
    all_results += test_snapshot_sheet_missing_columns()
    all_results += test_inherited_value()
    all_results += test_content_sig()
    all_results += test_duration_and_scale_bits()
    all_results += test_table_frame_and_rows()
    all_results += test_date_and_tag_cells()
    all_results += test_tagged_editor_frame_and_rows()

    n_ok = sum(1 for r in all_results if r)
    n_total = len(all_results)
    print(f"\n{n_ok}/{n_total} checks passed.")
    return 0 if n_ok == n_total else 1


if __name__ == "__main__":
    sys.exit(main())
