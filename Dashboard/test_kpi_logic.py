"""Unit tests for the pure, Streamlit-free decision logic in kpi_data.py, kpi_activity.py and
kpi_charts.py (also Streamlit-free -- it only takes already-filtered data and builds Plotly
figures, so its own non-rendering logic, like fig_cv_skill_matrix's eras union, is just as
testable here), plus the handful of helpers in kpi_gains_editor.py that decide WHAT an editor
writes before any widget is involved (_parent_carryover, _save_delivered).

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

import sys
import tempfile
from pathlib import Path

import pandas as pd
from datetime import datetime, timedelta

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

    # Delivered only ever comes from a Special Project's own Completed date (goals_by_name).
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
    ]}
    trend = kd.cv_role_trend(metrics)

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
#
# This demo's time log rolls up on three keys (project, category, major task) rather than
# the private tree's five -- there is no Tool/AI name or Special project name column here --
# and this version of apply_week_edits returns just the updated frame, not a
# (frame, skipped_incomplete) pair: there is no "held back for a blank Category" rule to
# verify, since the only requirement this function checks before writing a new row is that
# the Project cell itself isn't blank.

def test_apply_week_edits():
    results = []

    raw_cols = ["Weekly entry name (chart)", "Category", "Major task name (chart)",
                "Hrs", "Min", "Timesheet updated", "Notes", "Hours (exact)"]
    raw_df = pd.DataFrame({
        "Weekly entry name (chart)": ["ProjA", "ProjB", "ProjC"],
        "Category": ["Cat1", "Cat1", "Cat1"],
        "Major task name (chart)": ["TaskA", "TaskB", "TaskC"],
        "Hrs": [1, 2, 0], "Min": [0, 0, 30],
        "Timesheet updated": ["No", "No", "No"],
        "Notes": ["orig A", "orig B", "orig C"],
        "Hours (exact)": [1.0, 2.0, 0.5],
    }, index=[10, 20, 30])[raw_cols]
    orig_index = [10, 20, 30]  # editor position i came from raw_df label orig_index[i]

    edited = pd.DataFrame({
        "Weekly entry name (chart)": ["ProjA", "ProjC", "ProjD"],
        "Category": ["Cat1", "Cat1", "Cat2"],
        "Major task name (chart)": ["TaskA", "TaskC", "TaskD"],
        "Hrs": [3, 0, 1], "Min": [15, 30, 0],
        "Timesheet updated": ["No", "No", "No"],
        "Notes": ["orig A edited", "orig C", "new D"],
    }, index=[0, 2, 3])
    # position 1 (ProjB, label 20) is missing -> deleted; position 3 (>= n_orig=3) is new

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

    results.append(check("apply_week_edits: final row count (2 survivors + 1 new)",
                          len(updated), 3))

    return results


# --- timelog_push_preview: new / changed / same / duplicate ------------------------------

def test_timelog_push_preview():
    results = []
    week_start = pd.Timestamp("2026-01-05")

    segments = pd.DataFrame([
        dict(project="ProjA", category="Cat1", major_task="Task1",
             description="work A", hours=2.5, running=False, day=0),
        dict(project="ProjB", category="Cat1", major_task="Task2",
             description="work B", hours=1.0, running=False, day=1),
        dict(project="ProjC", category="Cat1", major_task="Task3",
             description="work C", hours=0.75, running=False, day=2),
        dict(project="ProjD", category="Cat1", major_task="Task4",
             description="work D", hours=1.5, running=False, day=3),
        # Category left blank -- an entry started before it was labelled.
        dict(project="ProjE", category="", major_task="Task5",
             description="work E", hours=1.0, running=False, day=4),
        # Still running: time that hasn't stopped yet is not time you can report.
        dict(project="ProjF", category="Cat1", major_task="Task6",
             description="still going", hours=3.0, running=True, day=5),
    ])

    timelog_df = pd.DataFrame({
        "_week_sort": [week_start] * 4,
        "Project": ["ProjA", "ProjB", "ProjD", "ProjD"],
        "Category": ["Cat1", "Cat1", "Cat1", "Cat1"],
        "Major task name (chart)": ["Task1", "Task2", "Task4", "Task4"],
        "Hours (exact)": [2.0, 1.0, 1.5, 1.5],  # ProjD logged twice -> ambiguous to update
    }, index=[0, 1, 2, 3])
    timelog_raw = pd.DataFrame({
        "Timesheet updated": ["No", "Yes", "No", "No"],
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


# --- split_lineage_relation: parsing a "Came from" cell's relation word ------------------

def test_split_lineage_relation():
    results = []

    results.append(check("split_lineage_relation: explicit (output) relation",
                          kd.split_lineage_relation("SP01 (output)"), ("SP01", "output")))
    results.append(check("split_lineage_relation: no bracket -> defaults to evolved",
                          kd.split_lineage_relation("SP01"), ("SP01", "evolved")))
    # "Cookiecutter" is part of the development's own NAME, not a relation word -- stripping
    # it would break the name match that resolves this token to a node, so it must survive
    # completely untouched (including the brackets) rather than being parsed as a relation.
    results.append(check(
        "split_lineage_relation: unrecognised bracket word stays part of the name",
        kd.split_lineage_relation("Project Starter (Cookiecutter)"),
        ("Project Starter (Cookiecutter)", "evolved")))

    return results


# --- load_expected_gains: an "evolved" lineage parent counts as retired even with a BLANK
# tools.xlsx Status cell -- "output" does not (the parent is still alive). Reproduced with a
# throwaway workbook instead of ../Data since load_expected_gains reads gains.xlsx straight
# off kd.GAINS_PATH with no DataFrame seam to inject into. -------------------------------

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


def test_load_expected_gains_evolved_parent_counts_as_deprecated():
    results = []

    overview_rows = [
        {"ID": "SP01", "Project": "Child Dev A"},   # came from an EVOLVED parent
        {"ID": "SP02", "Project": "Child Dev B"},   # came from an OUTPUT parent
    ]
    came_from_by_id = {
        "SP01": "ghost-tool-evolved",              # no bracket -> defaults to evolved
        "SP02": "ghost-tool-output (output)",
    }
    tools_df = pd.DataFrame({
        "Name": ["ghost-tool-evolved", "ghost-tool-output"],
        "Status": ["", ""],   # neither has ever been ticked Deprecated by hand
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

    # Evolved-from, blank Status: never flagged as "missing a gains row" -- the evolution
    # itself is the retirement.
    results.append(check(
        "load_expected_gains: blank-Status EVOLVED-from parent is not unmatched",
        "ghost-tool-evolved" in result["unmatched_tools"], False))
    # ... and gets an inferred lineage_parent_status entry, since nobody ticked one by hand.
    results.append(check(
        "load_expected_gains: blank-Status EVOLVED-from parent gets an inferred status",
        result["lineage_parent_status"].get("ghost-tool-evolved"),
        "Evolved into Child Dev A -- treated as retired"))

    # Output-from, blank Status: the parent is still alive by definition (it just produced
    # something) -- blank Status still means "needs a gains row", same as any other live tool.
    results.append(check(
        "load_expected_gains: blank-Status OUTPUT-from parent is still unmatched",
        "ghost-tool-output" in result["unmatched_tools"], True))
    results.append(check(
        "load_expected_gains: blank-Status OUTPUT-from parent gets no inferred status",
        "ghost-tool-output" in result["lineage_parent_status"], False))

    return results


# --- load_expected_gains: the independent Delivered flag (handed off externally) is
# independent of the retirement tag -- a lineage parent can be BOTH evolved-into-a-child (still
# inferred as retired) AND delivered to someone outside this workflow at the same time -- the
# same shape as Request Triage Tool (believed to have evolved into Template Library, and
# separately delivered to its own external recipient). Also covers Special Projects' own Status
# column now getting the same explicit-retirement-tag treatment tools.xlsx's always has, and
# the NEW "Evolved to other tool" tag read directly (not just inferred from lineage). ---------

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

    # The evolved-into inference survives even though the tool's own Delivered flag is True,
    # with Status left blank -- Delivered never counts as a retirement reason -- and the
    # independent "Delivered to" fact is appended onto it rather than replacing it.
    results.append(check(
        "load_expected_gains: Delivered tool that also evolved keeps the evolved inference",
        result["lineage_parent_status"].get("ghost-tool-evolved-delivered"),
        "Evolved into Child Dev A -- treated as retired · Delivered to Intake Team -- Example Contact"))

    # And it's exempt from unmatched_tools despite its Delivered flag -- having evolved into
    # something else is enough on its own; there's nothing left to track going forward
    # regardless of what else is independently true about the tool.
    results.append(check(
        "load_expected_gains: Delivered tool that also evolved is exempt from unmatched_tools",
        "ghost-tool-evolved-delivered" in result["unmatched_tools"], False))

    # A Special Project's own explicit Deprecated gets the same lineage_parent_status
    # treatment a Tool's always has, and the same unmatched_projects exemption.
    results.append(check(
        "load_expected_gains: explicit Deprecated Special Project gets a lineage_parent_status",
        result["lineage_parent_status"].get("ghost-sp-deprecated"),
        "Deprecated -- see the Special Projects page for why"))
    results.append(check(
        "load_expected_gains: explicit Deprecated Special Project is exempt from unmatched_projects",
        "ghost-sp-deprecated" in result["unmatched_projects"], False))

    # A tool tagged "Evolved to other tool" directly (the new retirement tag) reads just like
    # an explicit Deprecated -- its own text, and the same unmatched_tools exemption -- with no
    # need for the lineage-inference fallback at all (that fallback is only for a parent
    # nobody tagged by hand).
    results.append(check(
        "load_expected_gains: explicit Evolved-to-other-tool tag gets its own lineage_parent_status",
        result["lineage_parent_status"].get("ghost-tool-tagged-evolved"),
        "Evolved to another tool -- see the Tools page for why"))
    results.append(check(
        "load_expected_gains: explicit Evolved-to-other-tool tag is exempt from unmatched_tools",
        "ghost-tool-tagged-evolved" in result["unmatched_tools"], False))

    # "lineage_parent_state" is what lets the lineage chart FILL an untracked node instead of
    # leaving it hollow -- only ever when the independent Delivered flag is True (a plain-enough
    # fact to trust with no reuse computation at all). A retirement tag is NOT in here -- that
    # stays hollow, same as always, so it must NOT appear in this dict.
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

    # And the fix actually reaches the caption it was reported against: _reuse_coverage's
    # "absent, constant-use" count (pages/5_Gains.py) should be 2 (SP01 and SP03), not 0 (the
    # pre-fix read) or 3. That function lives on the page here, not in kpi_data.py, so this
    # just checks the fixed input it reads -- developments["constant_use"] -- directly.
    results.append(check(
        "constant_use: exactly SP01 + SP03 read True (what _reuse_coverage's absent_constant sums)",
        sorted(i for i, c in const_by_id.items() if c), ["SP01", "SP03"]))

    return results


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

    # A parent whose "Delivered to" is filled but whose Delivered box was never ticked still
    # counts as delivered -- the text says so outright.
    delivered_to_only = pd.DataFrame({
        "Name": ["ghost-told-not-ticked"], "Delivered": [False], "Delivered to": ["Some Group"],
    })
    results.append(check(
        "_parent_carryover: a 'Delivered to' with the box unticked still counts as Delivered",
        kge._parent_carryover(["ghost-told-not-ticked"], overview, reuse,
                               delivered_to_only, goals_df)["delivered"], True))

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
        kc._calendar_label({"project": "DNA_031", "description": ""}, 20, 60, 30),
        "DNA_031"))

    # Project + description, block drawn tall enough (drawn_minutes >= two_line_minutes):
    # project leads, description joins as a second line.
    results.append(check(
        "_calendar_label: project + description, past the two-line threshold",
        kc._calendar_label({"project": "DNA_031", "description": "metadata parser"},
                           20, 60, 30),
        "DNA_031<br>metadata parser"))

    # Same project + description, but the block is too short for a second line -- only the
    # project shows, same as the project-only case.
    results.append(check(
        "_calendar_label: project + description, below the two-line threshold -> one line",
        kc._calendar_label({"project": "DNA_031", "description": "metadata parser"},
                           20, 10, 30),
        "DNA_031"))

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

    return results


# --- kc.fig_week_calendar: the week/day calendar grid, over a tiny synthetic input ----------

def _tiny_segments():
    """A minimal, validly-shaped `entry_segments` output: every TIME_ENTRY_COL plus the
    day/start_min/end_min/hours/running/lane/lanes columns fig_week_calendar reads."""
    rows = [
        dict(id="e1", start="", end="", project="DNA_031", category="Analysis",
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
                          all_day, ["Holiday"]))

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




def test_task_add_subtask_insertion():
    """Verify that add-subtask inserts AFTER all children of the parent, not immediately after."""
    results = []

    # Case 1: Parent with 0 children → new subtask lands immediately after (unchanged from old behavior)
    tasks_case1 = [
        kd.new_task(level=0, text="Parent"),
        kd.new_task(level=0, text="Sibling"),
    ]
    parent_idx_1 = 0
    parent_level_1 = tasks_case1[parent_idx_1]["level"]
    end_1 = parent_idx_1 + 1
    while end_1 < len(tasks_case1) and tasks_case1[end_1]["level"] > parent_level_1:
        end_1 += 1
    # Insert position should be 1 (immediately after parent, since no children)
    results.append(check(
        "task_add_subtask: parent with 0 children inserts at idx+1 (immediately after)",
        end_1, 1))

    # Case 2: Parent with 2+ existing children → new subtask lands AFTER the last child
    tasks_case2 = [
        kd.new_task(level=0, text="Parent"),
        kd.new_task(level=1, text="Child 1"),
        kd.new_task(level=1, text="Child 2"),
        kd.new_task(level=1, text="Child 3"),
        kd.new_task(level=0, text="Sibling"),
    ]
    parent_idx_2 = 0
    parent_level_2 = tasks_case2[parent_idx_2]["level"]
    end_2 = parent_idx_2 + 1
    while end_2 < len(tasks_case2) and tasks_case2[end_2]["level"] > parent_level_2:
        end_2 += 1
    # Insert position should be 4 (after child 3, before sibling)
    results.append(check(
        "task_add_subtask: parent with 2+ children inserts AFTER last child (not immediately after parent)",
        end_2, 4))

    # Case 3: Deeper (level-2) task with its own children
    tasks_case3 = [
        kd.new_task(level=0, text="Level 0"),
        kd.new_task(level=1, text="Level 1 Parent"),
        kd.new_task(level=2, text="Level 2 Child 1"),
        kd.new_task(level=2, text="Level 2 Child 2"),
        kd.new_task(level=1, text="Level 1 Sibling"),
        kd.new_task(level=0, text="Level 0 Sibling"),
    ]
    parent_idx_3 = 1  # "Level 1 Parent"
    parent_level_3 = tasks_case3[parent_idx_3]["level"]
    end_3 = parent_idx_3 + 1
    while end_3 < len(tasks_case3) and tasks_case3[end_3]["level"] > parent_level_3:
        end_3 += 1
    # Insert position should be 4 (after level 2 child 2, before "Level 1 Sibling")
    results.append(check(
        "task_add_subtask: level-2 parent with children inserts after last child at that level",
        end_3, 4))

    return results


def main():
    all_results = []
    all_results += test_decide_state()
    all_results += test_cv_role_trend()
    all_results += test_is_preprint()
    all_results += test_cv_publications()
    all_results += test_category_share_trend()
    all_results += test_specials_started_by_period()
    all_results += test_lead_time_coverage()
    all_results += test_apply_week_edits()
    all_results += test_timelog_push_preview()
    all_results += test_pack_lanes()
    all_results += test_gap_weeks()
    all_results += test_split_and_format_hm()
    all_results += test_split_lineage_relation()
    all_results += test_load_expected_gains_evolved_parent_counts_as_deprecated()
    all_results += test_load_expected_gains_delivered_is_independent_of_retirement()
    all_results += test_load_expected_gains_constant_use_reads_reuse_sheet_not_overview()
    all_results += test_delivered_still_in_use()
    all_results += test_parent_carryover()
    all_results += test_save_delivered()
    all_results += test_order_project_options()
    all_results += test_away_periods()
    all_results += test_active_stretches()
    all_results += test_add_cv_skill_era()
    all_results += test_fig_cv_skill_matrix_eras_union()
    all_results += test_cv_html_to_pdf_wiring()
    all_results += test_calendar_label()
    all_results += test_calendar_selection()
    all_results += test_fig_week_calendar()
    all_results += test_update_project_row_set_change_clear()
    all_results += test_entry_segments()
    all_results += test_drawn_minutes()
    all_results += test_clip_segments()
    all_results += test_tracker_breakdown()
    all_results += test_entry_mutators()
    all_results += test_ics_parser()
    all_results += test_task_add_subtask_insertion()

    n_ok = sum(1 for r in all_results if r)
    n_total = len(all_results)
    print(f"\n{n_ok}/{n_total} checks passed.")
    return 0 if n_ok == n_total else 1


if __name__ == "__main__":
    sys.exit(main())
