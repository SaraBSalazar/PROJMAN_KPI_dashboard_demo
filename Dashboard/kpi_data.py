"""Data loading and shared computation for the KPI dashboard.

Every reader here reads straight from the Excel/CSV/JSON files in ../Data, with no caching
of its own -- this module is deliberately Streamlit-free (see kpi_cache.py's own docstring),
so the snapshot exporter can import it headless with no `st.cache_data` in the picture at
all. The pages themselves call through kpi_cache's mtime-keyed wrappers instead of these
functions directly, which is what makes "edit a file and rerun" still work: any edit bumps
the file's mtime, which changes the cache key, which transparently reloads.
"""

import contextlib
import copy
import difflib
import hashlib
import itertools
import json
import math
import numbers
import os
import re
import tempfile
import threading
import uuid
import zipfile
from functools import partial
from pathlib import Path

import openpyxl
from openpyxl.formula.translate import Translator
import pandas as pd

DATA_DIR = Path(__file__).resolve().parent.parent / "Data"
TIMELOG_PATH = DATA_DIR / "track_time.csv"
GOALS_PATH = DATA_DIR / "Special_Projects_Ratings.xlsx"
TASKS_PATH = DATA_DIR / "special_project_tasks.json"
TASKS_XLSX_PATH = DATA_DIR / "Special_Projects_Tasks.xlsx"
CLOSED_YEARS_PATH = DATA_DIR / "special_projects_by_year.json"
ROLLOVER_PATH = DATA_DIR / "year_rollovers.json"
BEYOND_XLSX_PATH = DATA_DIR / "Beyond_Projects.xlsx"
PUBLICATIONS_XLSX_PATH = DATA_DIR / "Publications.xlsx"

MONTH_ORDER = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
]

# --- Colors -----------------------------------------------------------------------------
RECEIVED_COLOR = "#1a6090"   # navy — IN
FINISHED_COLOR = "#1f9e8a"   # teal — OUT
WORKLOAD_COLOR = "#c9701e"   # orange — running "real workload" line
INK = "#1a1a1a"
MUTED = "#6b6b6b"
GRID = "#d8d8d8"
BASELINE = "#444444"

TL_INK_PRIMARY = "#0b0b0b"
TL_INK_SECONDARY = "#52514e"
TL_INK_MUTED = "#898781"
TL_GRID = "#e1e0d9"
TL_BASELINE = "#c3c2b7"
TL_SURFACE = "#fcfcfb"
TL_GOOD = "#0ca30c"      # status: increase
TL_CRITICAL = "#d03b3b"  # status: decrease

# A more muted/deeper variant of the dataviz skill's validated default categorical theme
# (same method, re-stepped for a less bright, more "professional" feel) -- re-validated
# with the skill's validator (all 6 checks PASS, both modes, light surface #fcfcfb / dark
# surface #1a1a19): worst adjacent CVD ΔE 8.9 light / 9.2 dark, worst adjacent
# normal-vision ΔE 18.1 light / 17.1 dark, contrast >= 3:1 on all 8 slots in both modes
# (an improvement over the original default, which needed a contrast-relief WARN for 3 slots).
#
# TL_PALETTE[3] (light only) was later swapped from goldenrod "#b8860b" to a cooler, more
# desaturated "dusty mauve-violet" -- the gold read as unprofessional. Re-checked against the
# other 7 light slots with the same _relative_luminance/_contrast_ratio math this module's
# callers already use (kpi_charts._contrast_ratio) plus a Machado-Oliveira-Fernandes CVD
# simulation (deuteranopia/protanopia) rather than the skill's OKLab ΔE validator: worst-case
# RGB separation improved on every axis vs. the gold it replaced (normal-vision 51.0->65.3,
# deutan 32.1->46.9, protan 48.4->57.0) and contrast against the #fcfcfb surface stayed >=3:1
# (3.17->3.43). TL_PALETTE_DARK[3] is untouched -- dark mode keeps the amber "#a87910" -- so the
# "gold dot" wording in pages/1_Projects_Review.py and pages/4_Add_Data.py was generalized to
# "dot" since it's no longer gold in light mode.
TL_PALETTE = ["#1f5c99", "#c1622e", "#1a8f6b", "#9a7fa6", "#b5577a", "#3a7d2c", "#5c4a8f", "#b23a3a"]
TL_PALETTE_DARK = ["#4a84c9", "#c76a35", "#29ab82", "#a87910", "#b2567d", "#5c9c4a", "#7a68b3", "#c75555"]

# Gains & Outputs page: a named maturity/status palette for the 3 ordered states (Potential ->
# In use -> Delivered) -- Delivered green, In use blue, Potential a muted neutral grey, a
# deliberate choice (yellow on Potential was tried first and rejected).
# Deliberately NOT TL_GOOD/TL_CRITICAL-style saturated traffic-light hues (TL_GOOD "#0ca30c"
# was rejected as unprofessional) -- these are the same muted, desaturated family as TL_PALETTE
# (OKLCH L/C checked against it) and TL_BASELINE (Potential's grey is a slightly darker step of
# that same neutral so it still clears 3:1 contrast as a bar fill, not just a gridline). The "/"
# hatch on Potential (see _POTENTIAL_HATCH in kpi_charts.py) stays -- with 3 distinct hues now
# instead of one ramp's light/dark steps, the hatch is what keeps Potential readable to a viewer
# who can't use hue at all, same as before. Both triples re-validated with the dataviz skill's
# validate_palette.js (OKLab CVD + normal-vision + contrast checks) against each other and
# against ADA_PERSONAL_COLOR/_DARK below; the dark triple's own L/C were picked independently
# of the light triple's (not just "the same hue, lighter") specifically so Delivered's green
# stays the most prominent against a dark surface.
GAIN_STATE_COLORS = {"Delivered": "#1a8f6b", "In use": "#1f5c99", "Potential": "#8c8a7a"}
GAIN_STATE_COLORS_DARK = {"Delivered": "#29ab82", "In use": "#4a84c9", "Potential": "#726e66"}

# Gains & Outputs page: one hue per GAIN_GROUPS theme, used ONLY to colour group labels/bands
# (the axis band, bracket and header strip that say "these rows/columns belong together") --
# never the data marks themselves, which must keep reading Delivered/In use/Potential via
# GAIN_STATE_COLORS[_DARK] above. Re-picked from scratch (all 4, not just Efficiency) when the
# state palette moved to green/blue/grey above: the old Efficiency "#1a8f6b" was the exact same
# hex as the new Delivered green, and the old Capability/Innovation/Reach hues (gold/purple/
# pink) turned out -- per validate_palette.js, not by eye -- to sit too close to the new
# Delivered/In use for CVD and even normal vision to tell apart.
#
# Checked ONLY against GAIN_STATE_COLORS[_DARK] (Delivered/In use/Potential) -- NOT against
# ADA_PERSONAL_COLOR[_DARK): ADA/Personal's orange only ever appears in fig_audience_outputs,
# group colours only ever appear in fig_gains_matrix/fig_audience_outputs, and those are
# three different figures -- no render ever puts the two palettes in the same picture, so
# constraining against ADA's orange too was over-constraining the search for no real payoff
# (an earlier pass did include it and it meaningfully shrank the usable hue space, forcing two
# groups into neighbouring violet/magenta shades that were too close to each other).
#
# All 4 are from clearly different families (sienna/burnt-red, violet, gold, rose/magenta),
# every pairwise combination clears validate_palette.js's normal-vision floor (>=15, several
# with 20-30+ to spare) in BOTH themes, and the group->colour assignment itself was chosen so
# the groups that actually sit NEXT TO each other on screen (GAIN_GROUP_ORDER's adjacent pairs:
# Efficiency-Capability, Capability-Innovation, Innovation-Reach) get the MOST distinct pairing
# available, while the single weakest pair in each theme's palette (still >=15, just the
# relative minimum) lands on a NON-adjacent pair instead -- Efficiency sienna sits next to
# Capability violet (light ΔE 22.9 / dark ΔE 25.4), not next to whichever colour happens to be
# its closest match that theme.
GAIN_GROUP_COLORS = {
    "Efficiency": "#e45268",
    "Capability": "#986feb",
    "Innovation & visibility": "#bb8a00",
    "Reach & relationships": "#982480",
}
GAIN_GROUP_COLORS_DARK = {
    "Efficiency": "#c73e1a",
    "Capability": "#6f44bc",
    "Innovation & visibility": "#b08700",
    "Reach & relationships": "#c44a9e",
}

# Gains & Outputs page: label shown to the user for the "In use" state -- the internal value
# (GAIN_STATE_COLORS keys, STATE_ORDER, developments["state"]/gain_summary comparisons) stays
# the plain "In use" string everywhere in the data/logic layer; only the RENDERED text changes,
# so nothing has to migrate and nothing is left half-comparing against an old string. "In use"
# alone reads as "finished and running," which hides exactly what this label makes explicit:
# the state also covers something still being actively built/iterated on. Kept short on purpose -- it still has to fit a legend entry and an axis tick label
# without wrapping or overflowing (checked by rendering, not just by eye).
GAIN_STATE_LABELS = {"Delivered": "Delivered", "In use": "In use & developing", "Potential": "Potential"}

# Gains & Outputs page: the "ADA or Project organization only" audience row (fig_audience_outputs) -- the
# inward-facing counterpart to Internal/External users, built from Output level rather than a
# boolean flag. TL_PALETTE[1]/_DARK[1], named rather than inlined so the one spot that needs an
# "audience" hue distinct from both the state ramp and the group colors above has a single
# source of truth.
ADA_PERSONAL_COLOR = TL_PALETTE[1]
ADA_PERSONAL_COLOR_DARK = TL_PALETTE_DARK[1]

# Historical major-task values renamed on load; saving a row afterwards migrates the file.
MAJOR_TASK_RENAMES = {"AI Agent": "AI Skills", "Study": "Plan/Study"}

# Major tasks offered in the dropdowns before any row uses them. "Maintenance" is what the
# hours-by-tool / special-project charts split on (kc._hours_by_tag).
SEED_MAJOR_TASKS = ("Maintenance",)

# A task that should read as one consistent color on the merged by-month/by-task charts
# even though its real rows legitimately span categories -- see _task_category_priority's
# use of this below. Doesn't touch the rows' own logged Category. Empty here since this
# demo's fake data has no task that genuinely needs the override.
TASK_CATEGORY_COLOR_OVERRIDES = {}

# Shared with both KPI_Report.py's sidebar and the Add Data page -- picking a category or
# major task for a new row is exactly where this reference is most useful.
GLOSSARY_MD = """
**Categories**
- **Projects** — hands-on work tied to a specific tracked project: coding, project-specific
  meetings/comms, project organization, and project-related study or tooling.
- **Projects-Development** — projects centered on building tools or **AI Skills** (e.g. Claude
  Code skills/agents), rather than a specific data/analysis deliverable.
- **Meetings (non-project)** — meetings not tied to a specific tracked project: internal group
  meetings, external meetings whether or not correlated with an active project, or strategic
  meetings (e.g. a cross-team or facility meeting).
- **Org & Admin** — organizational and administrative matters: seminars, bureaucracy, and
  group or personal organization tasks.
- **Trainning** — training attended or given.

**Notable major tasks**
- **Meetings/Comms** — project-specific meetings, but counts as communications as well
  (emails, Slack, async check-ins about the project), not just the meeting itself.
- **Internal org** — communications, emails, and group organization requirements (including
  Timesheet and other time-tracking upkeep).
- **AI Skills** (formerly logged as "AI Agent") — development of AI-based tools/skills as part
  of a Projects-Development initiative.
- **Plan/Study** (formerly logged as "Study") — planning work and studying documentation,
  methods, or background material.
"""

# Shared with both the main page's Year tab (right by the chart) and the Add Data page --
# explains the "Projects received vs finished" chart's bars/line and the different date
# columns behind them, since those don't map one-to-one onto anything in the glossary above.
RECEIVED_FINISHED_GLOSSARY_MD = """
**Bars**
- **Received (navy, top half)** — counted by *received date*: normally Register Project,
  except an Inherited Project, which counts from Begining instead (its registration ran
  under whoever had it before).
- **Finished (teal, bottom half)** — counted by **Closing Day**: the administrative close,
  not the deliverable itself. A project can finish its real work (Final Report Sent) well
  before it's formally closed — hover a bar to see which projects closed the same day
  their report went out vs. later, and by how much.

**Orange dashed line — real workload**
A project counts as *open* for a month if it had already started by that month's end and
hadn't yet ended by then — "started" is first contact (First User Meeting/Shared Data,
or Begining for an Inherited Project), "ended" is Final Report Sent, falling back to
Closing Day if no report was ever sent. Consulting-trigger projects are left off this line
entirely (a standing advisory thread has no start/end to be "open" between).

**Different time tracking, in one place**
Several distinct dates feed this chart, each answering a different question:
- *Register Project* / *Begining* — when the project entered the tracker vs. when work on
  it actually began (not always the same day).
- *Final Report Sent* — the real deliverable going out.
- *Closing Day* — the administrative close, which can lag the report by days or weeks.
- *Register → Closing Day* — the full span Timesheet tracks, used for the effort view on the
  Projects Review page rather than this chart.
"""


def format_hm(hours, signed=False):
    """3.9166 -> '3h55min'; 4.0 -> '4h'; -1.1 -> '-1h06min'; signed=True adds a '+' for > 0."""
    sign = "-" if hours < 0 else ("+" if signed and hours > 0 else "")
    total_minutes = round(abs(hours) * 60)
    h, m = divmod(total_minutes, 60)
    return f"{sign}{h}h" if m == 0 else f"{sign}{h}h{m:02d}min"


def _lighten(hex_color, amount):
    """Blend `hex_color` toward white by `amount` (0 = unchanged, 1 = white)."""
    r, g, b = (int(hex_color[i:i + 2], 16) for i in (1, 3, 5))
    r, g, b = (round(c + (255 - c) * amount) for c in (r, g, b))
    return f"#{r:02x}{g:02x}{b:02x}"


# Categories that are related but don't share a name prefix (so build_category_palette's
# prefix heuristic can't group them on its own): {category: the family it tints toward}.
# Empty here since this demo's fake categories don't need one -- fill in a {category: family}
# pairing if your own data has a related category that isn't already a name prefix match.
CATEGORY_FAMILY_ALIASES = {}


def build_category_palette(df, category_col="Category", value_col="Hours (exact)", dark=False):
    """Category display order and a color per category, both derived from whatever
    categories are actually present in `df`. Related categories (one name a prefix of
    another, e.g. "Projects" / "Projects-Development", or an explicit pairing in
    CATEGORY_FAMILY_ALIASES) get tints of one hue and sit next to each other; every other
    family gets its own palette hue."""
    palette = TL_PALETTE_DARK if dark else TL_PALETTE
    totals = df.groupby(category_col)[value_col].sum()
    names = list(totals.index)

    def family_key(name):
        alias = CATEGORY_FAMILY_ALIASES.get(name)
        if alias and alias in names:
            return alias
        prefixes = [n for n in names if n != name and name.lower().startswith(n.lower())]
        return min(prefixes, key=len) if prefixes else name

    families = {}
    for cat in totals.sort_values(ascending=False).index:
        families.setdefault(family_key(cat), []).append(cat)
    family_order = sorted(families, key=lambda k: -totals[families[k]].max())

    order = []
    colors = {}
    for i, key in enumerate(family_order):
        base = palette[i % len(palette)]
        members = sorted(families[key], key=lambda c: -totals[c])
        for j, cat in enumerate(members):
            order.append(cat)
            colors[cat] = base if j == 0 else _lighten(base, 0.35 * j)
    return order, colors


# Every pd.Timedelta in this codebase is written positionally with an explicit unit --
# pd.Timedelta(6, "D"), never pd.Timedelta(days=6). The keyword form builds a NumPy timedelta
# with the "generic" unit, which NumPy deprecated and says it will eventually raise on; under
# pandas 2.3 / NumPy 2.5 it already emits a DeprecationWarning on every call, and these run on
# every page load. The two forms are exactly equivalent today, so this is purely about not
# shipping a dashboard that stops loading on a future NumPy. Please don't "tidy" it back.
def week_bounds(month_name, year, ordinal):
    """Monday/Sunday bounds of the `ordinal`-th Monday-start week overlapping `month_name year`."""
    month_start = pd.Timestamp(year=int(year), month=MONTH_ORDER.index(month_name) + 1, day=1)
    mondays = pd.date_range(month_start, month_start + pd.offsets.MonthEnd(0), freq="W-MON")
    start = mondays[int(ordinal) - 1]
    return start, start + pd.Timedelta(6, "D")


def format_week_label(start, end):
    """'Oct 5-11', or 'Oct 26 - Nov 1' / 'Dec 28, 2026 - Jan 3, 2027' across a month/year boundary."""
    if start.year != end.year:
        return f"{start.strftime('%b')} {start.day}, {start.year} - {end.strftime('%b')} {end.day}, {end.year}"
    if start.month != end.month:
        return f"{start.strftime('%b')} {start.day} - {end.strftime('%b')} {end.day}"
    return f"{start.strftime('%b')} {start.day}-{end.day}"


def save_timelog(raw_df):
    """Write track_time.csv back in the format load_timelog reads. A locked file raises
    PermissionError, which each caller reports in its own words."""
    raw_df.to_csv(TIMELOG_PATH, sep=";", index=False, encoding="utf-8-sig")


def load_timelog(dark=False):
    """Read track_time.csv and return (df, category_order, category_colors, task_category,
    raw_df). `raw_df` keeps the original columns/row order so edits can be written back
    without reshuffling the file. `dark` picks the light/dark variant of the category
    palette (TL_PALETTE / TL_PALETTE_DARK)."""
    raw_df = pd.read_csv(TIMELOG_PATH, sep=";", encoding="utf-8-sig")
    # Stray all-empty columns (a trailing separator from Excel) would be written back by every
    # save. One holding data is kept.
    raw_df = raw_df.drop(columns=[c for c in raw_df.columns
                                  if c.startswith("Unnamed:") and raw_df[c].isna().all()])
    df = raw_df.rename(columns={"Weekly entry name (chart)": "Project"}).copy()

    df["Hrs"] = pd.to_numeric(df["Hrs"], errors="coerce").fillna(0)
    df["Min"] = pd.to_numeric(df["Min"], errors="coerce").fillna(0)
    df["Hours (exact)"] = df["Hrs"] + df["Min"] / 60

    df["Week"] = df["Week"].astype(str).str.replace(r"\s*\(https?://\S+\)", "", regex=True).str.strip()
    df["Major task name (chart)"] = df["Major task name (chart)"].replace(MAJOR_TASK_RENAMES)
    df["Month"] = pd.Categorical(df["Month"], categories=MONTH_ORDER, ordered=True)

    # Tool/AI name and Special project name tag which tool/AI Skill or which special project a
    # row's hours went toward -- optional on top of the row's own Project/Category/Major task,
    # and blank on most rows. A blank cell round-trips through the CSV as NaN, not "" -- left
    # unnormalized, that NaN would reach _key_text (str(value or "").strip()) as the literal
    # text "nan" (bool(float("nan")) is True), breaking every match against a real, empty-string
    # "" from entry_segments/TIME_ENTRY_COLS. `if col in df.columns else ""` keeps this
    # forward-compatible with a file predating these two columns.
    for col in ("Tool/AI name", "Special project name"):
        df[col] = df[col].fillna("").astype(str).str.strip() if col in df.columns else ""

    week_ordinal = df["Week"].str.extract(r"^(\d+)").astype(int)[0]
    if len(df):
        week_start, week_end = zip(*(
            week_bounds(month, year, ordinal)
            for month, year, ordinal in zip(df["Month"], df["Year"], week_ordinal)
        ))
    else:
        # zip(*()) can't unpack into two names -- an empty log (a brand-new tracker with
        # no entries yet) is valid, not an error. Typed as datetime64, not a bare [], so
        # later Timestamp comparisons (weeks_in_period etc.) don't get a dtype they can't
        # compare against.
        week_start = week_end = pd.Series([], dtype="datetime64[ns]")
    df["_week_sort"] = week_start
    df["_week_end"] = week_end
    df["Week"] = [format_week_label(s, e) for s, e in zip(week_start, week_end)]

    category_order, category_colors = build_category_palette(df, dark=dark)

    def _task_category_priority(categories):
        """A major task name maps to exactly one category for coloring purposes (one
        wedge/bar = one color). Normally that's whichever category the task appears under
        most often, but "Projects-Development" always wins outright, even as a minority of
        that task's rows -- a task logged as Projects-Development even once still gets
        counted there rather than folded into "Projects"."""
        if "Projects-Development" in set(categories):
            return "Projects-Development"
        return categories.mode().iat[0]

    task_category = df.groupby("Major task name (chart)")["Category"].agg(_task_category_priority)
    # TASK_CATEGORY_COLOR_OVERRIDES: some tasks' real rows legitimately span categories (a
    # project-specific "Plan/Study" or "External Meeting" can land under Projects-Development
    # just because that's the project's own category) -- the rows themselves are correct as
    # logged, and this doesn't touch them. It only overrides which single color this task
    # resolves to for the *merged* charts (Major-task hours by month, Major task share of
    # total hours), so one task reads as one consistent color over time instead of flipping
    # to Projects-Development's shade because of a single project's categorization. Charts
    # that split a task by its rows' real Category (the Month donut, hours-by-project-task)
    # are unaffected -- they never consult this map for color, only this one's row order.
    for task, cat in TASK_CATEGORY_COLOR_OVERRIDES.items():
        if task in task_category.index and cat in category_order:
            task_category.loc[task] = cat

    return df, category_order, category_colors, task_category, raw_df


def parse_tracker_date(series):
    """Notion exports these columns as JS `Date.toString()` text (e.g. "Wed Oct 07 2026
    01:00:00 GMT+0100 (British Summer Time)") -- strip the trailing parenthetical and parse
    the fixed JS format explicitly, falling back to the generic parser otherwise."""
    as_str = series.astype(str).str.strip()
    js_format = as_str.str.replace(r"\s*\([^)]*\)\s*$", "", regex=True)
    parsed = pd.to_datetime(js_format, format="%a %b %d %Y %H:%M:%S GMT%z", errors="coerce", utc=True)
    parsed = parsed.dt.tz_localize(None)
    fallback = pd.to_datetime(series, format="mixed", errors="coerce")
    return parsed.fillna(fallback)


DATE_COLS = [
    "First User Meeting/Shared Data", "Register Project", "Begining",
    "Final Report Sent", "Closing Day",
]


def discover_periods():
    """Find every reporting-period sheet pair across every KPI*.xlsx file in ../Data,
    e.g. "2025_CALENDAR" + "2025_CALENDAR_meetings" -> the full calendar year 2025
    (2025-01-01 up to, but not including, 2026-01-01). This demo build uses plain
    calendar years rather than a fiscal year starting mid-month, since there's no
    institutional fiscal date to anchor to here -- swap the regex/dates below for your
    own convention if you have one.
    A period can live in more than one file (e.g. while splitting one workbook into a
    file per period, each copy still carries every sheet for a while) -- the file whose
    name itself starts with that period's year is preferred; otherwise whichever file
    has it first, so nothing breaks mid-split.
    Returns a list of dicts sorted newest-first, each with: label, sheet, meetings_sheet,
    file (Path to read `sheet`/`meetings_sheet` from), start (Timestamp), end (Timestamp)."""
    candidates = {}  # year -> list of (file_path, sheet_names)
    for xlsx_path in sorted(DATA_DIR.glob("KPI*.xlsx")):
        wb = openpyxl.load_workbook(xlsx_path, read_only=True)
        names = wb.sheetnames
        wb.close()
        for name in names:
            m = re.match(r"^(\d{4})_CALENDAR$", name)
            if not m:
                continue
            year = int(m.group(1))
            candidates.setdefault(year, []).append((xlsx_path, names))

    periods = []
    for year, matches in candidates.items():
        preferred = next(
            (fp for fp, _ in matches if fp.stem == f"KPI_{year}"), matches[0][0],
        )
        names = next(names for fp, names in matches if fp == preferred)
        meetings_name = f"{year}_CALENDAR_meetings"
        periods.append({
            "label": f"{year}",
            "sheet": f"{year}_CALENDAR",
            "meetings_sheet": meetings_name if meetings_name in names else None,
            "file": preferred,
            "start": pd.Timestamp(year=year, month=1, day=1),
            "end": pd.Timestamp(year=year + 1, month=1, day=1),
        })
    periods.sort(key=lambda p: p["start"], reverse=True)
    return periods


def reporting_year_start(today=None):
    """1 January of the reporting year `today` falls in."""
    today = pd.Timestamp(today) if today is not None else pd.Timestamp.now()
    return pd.Timestamp(year=today.year, month=1, day=1)


def reporting_year_label(today=None):
    return str(reporting_year_start(today).year)


def _copy_header_row(source, target):
    """Headers, their style and the column widths of `source`, on the empty sheet `target`."""
    for cell in source[1]:
        new = target.cell(row=1, column=cell.column, value=cell.value)
        if cell.has_style:
            for part in ("font", "fill", "border", "alignment", "protection", "number_format"):
                setattr(new, part, copy.copy(getattr(cell, part)))
    for letter, dim in source.column_dimensions.items():
        new_dim = target.column_dimensions[letter]
        new_dim.min, new_dim.max, new_dim.width = dim.min, dim.max, dim.width
    target.row_dimensions[1].height = source.row_dimensions[1].height


def _publish_new_file(tmp, target):
    """Give `tmp` the name `target` in one step, raising FileExistsError rather than
    replacing a file that is already there."""
    if os.name == "nt":
        os.rename(tmp, target)  # on Windows, rename never overwrites
    else:
        os.link(tmp, target)
        os.remove(tmp)


def _special_projects_moving_on(from_year, new_year):
    """(rows to save, or None when nothing changes; names then in both years) for the
    unfinished Special Projects of `from_year`, the ones carry_state calls "open": not
    finished and not retired."""
    if not GOALS_PATH.exists():
        return None, []
    goals_df = load_goals()
    edited, changed, moved = goals_df[GOALS_EDIT_COLS].copy(), False, []
    for label, row in goals_df.iterrows():
        years = goal_years(row["Years"])
        if from_year not in years:
            continue
        state = carry_state(row, new_year)
        if state == "open":
            edited.at[label, "Years"] = join_years([*years, new_year])
            changed = True
        if state in ("open", "already"):
            moved.append(row["Project"])
    return (edited if changed else None), moved


_NEW_YEAR_LOCK = threading.Lock()  # one server's sessions share it


@contextlib.contextmanager
def _one_at_a_time():
    """Hold off other sessions, and other server processes on this computer, while a year is
    set up. The system frees the file lock if its process dies."""
    with _NEW_YEAR_LOCK, open(Path(tempfile.gettempdir()) / "kpi_demo_new_year.lock", "ab") as lock:
        if os.name == "nt":
            import msvcrt
            lock.seek(0)
            msvcrt.locking(lock.fileno(), msvcrt.LK_LOCK, 1)  # waits up to 10 s, then OSError
            try:
                yield
            finally:
                lock.seek(0)
                msvcrt.locking(lock.fileno(), msvcrt.LK_UNLCK, 1)
        else:
            import fcntl
            fcntl.flock(lock, fcntl.LOCK_EX)
            yield


def load_rollovers():
    """{year label: {"on", "from", "created", "carried", "special", "check"}}: what was carried
    into each year, and the mark that it was done, so it is done once."""
    return read_json_store(ROLLOVER_PATH)


def year_is_set_up(periods, rollovers, today=None):
    """Whether the year `today` falls in has its sheet and has had last year's open projects
    carried into it. FIRST_PROJECT_YEAR and older were filled by hand."""
    label = reporting_year_label(today)
    return any(p["label"] == label for p in periods) and (
        label <= FIRST_PROJECT_YEAR or label in rollovers)


def create_current_year(today=None):
    """Set up the reporting year `today` falls in, once. Only that year, never a later one.

    With no sheet for it in any KPI*.xlsx, its workbook is created: the headers, their
    style and the column widths come from the newest earlier year. A workbook made by hand is
    kept, and only gets the rows it lacks. Either way last year's projects with no Closing Day
    are carried over with the two hours columns blank, and its unfinished Special Projects join
    the new year. The old workbook is only read. A project taken off the new year stays off.
    Nothing is carried out of a sample year (LAST_SAMPLE_YEAR).

    Returns {"file", "label", "on", "from", "created", "carried", "special", "check"}, or None
    when there is nothing to do. "check" names the projects whose Closing Day has something in
    it that can't be used. Raises OSError, having written nothing, when a workbook it needs is
    locked or the new name is taken; PartialSaveError leaves nothing the next call won't finish."""
    with _one_at_a_time():
        return _create_year(today)


def _create_year(today):
    start, label = reporting_year_start(today), reporting_year_label(today)
    periods, rollovers = discover_periods(), load_rollovers()
    if year_is_set_up(periods, rollovers, today):
        return None
    earlier = [p for p in periods if p["start"] < start]
    if not earlier:
        return None
    source = earlier[0]
    by_hand = next((p for p in periods if p["start"] == start), None)
    meetings_source = next((p for p in earlier if p["meetings_sheet"]), None)

    # Excel's "~$" owner file: the workbook is open, and may hold edits not yet saved.
    for path in {GOALS_PATH, *(p["file"] for p in (source, meetings_source, by_hand) if p)}:
        if path.with_name(f"~${path.name}").exists():
            raise PermissionError(f"{path.name} is open in Excel")

    old_wb = openpyxl.load_workbook(source["file"])
    old_ws = old_wb[source["sheet"]]
    old_headers = [cell.value for cell in old_ws[1]]
    if by_hand:
        target = by_hand["file"]
        wb = openpyxl.load_workbook(target)
        ws = wb[by_hand["sheet"]]
        there, blank = set(), not any(cell.value for cell in ws[1])
        if not blank:
            there = {tag_key(t) for t in load_projects(target, by_hand["sheet"])["Project tag"]}
        else:
            _copy_header_row(old_ws, ws)
        headers = [cell.value for cell in ws[1]]
        columns = {col: headers.index(h) + 1 for col, h in enumerate(old_headers, start=1)
                   if h in headers and h is not None}
    else:
        target = DATA_DIR / f"KPI_{label}.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = f"{label}_CALENDAR"
        there = set()
        _copy_header_row(old_ws, ws)
        columns = {col: col for col in range(1, len(old_headers) + 1)}
        if meetings_source:
            meetings_wb = openpyxl.load_workbook(meetings_source["file"])
            _copy_header_row(meetings_wb[meetings_source["meetings_sheet"]],
                             wb.create_sheet(f"{label}_CALENDAR_meetings"))
            meetings_wb.close()

    projects = load_projects(source["file"], source["sheet"])
    still_open = projects.loc[projects["Closing Day"].isna(), "Project tag"]
    from_sample = source["label"] <= LAST_SAMPLE_YEAR
    if from_sample:
        still_open = still_open.iloc[:0]
    closing_col = old_headers.index("Closing Day") + 1
    carried, check, new_row = [], [], 2
    for index, tag in still_open.items():
        closing = old_ws.cell(row=index + 2, column=closing_col).value
        if str(closing or "").strip():
            check.append(tag or NO_TAG_LABEL)
            if parse_tracker_date(pd.Series([closing])).notna().all():
                continue  # closed: load_projects drops a date before Register Project, a typo
        if tag_key(tag) in there:
            continue
        while not _row_is_empty(ws, new_row, ws.max_column):
            new_row += 1
        for col, new_col in columns.items():
            old = old_ws.cell(row=index + 2, column=col)  # load_projects keeps the sheet's order
            if old_headers[col - 1] in ("Hours in Timesheet", AUTO_HOURS_COL) or old.value is None:
                continue
            new = ws.cell(row=new_row, column=new_col)
            new.value = (Translator(old.value, origin=old.coordinate).translate_formula(new.coordinate)
                         if isinstance(old.value, str) and old.value.startswith("=") else old.value)
            new.number_format = old.number_format
        carried.append(tag or NO_TAG_LABEL)
    old_wb.close()

    if not by_hand and target.exists():
        if any(p["start"] == start for p in discover_periods()):
            return None  # made by hand a moment ago: the next call fills it
        raise FileExistsError(f"{target.name} is already there, without a {ws.title} sheet")
    goals, special = _special_projects_moving_on(source["label"], label)
    if from_sample or (by_hand and source["label"] in load_closed_years()):
        goals, special = None, []  # for a closed year, what carries on was picked when closing it

    done = {"on": pd.Timestamp(today or pd.Timestamp.now()).date().isoformat(),
            "from": source["label"], "created": not by_hand, "carried": carried,
            "special": special, "check": check}
    rollovers[label] = done
    handle, tmp = tempfile.mkstemp(dir=DATA_DIR, prefix=".new_year_", suffix=".tmp")
    os.close(handle)

    def record():
        write_json_store(ROLLOVER_PATH, rollovers)

    def record_and_publish():
        record()
        _publish_new_file(tmp, target)

    # All or nothing. The step that makes year_is_set_up true comes last, so a set-up cut short
    # (the computer turned off) is finished by the next call.
    writes = [] if goals is None else [(GOALS_PATH, partial(save_goals, goals))]
    if not by_hand:
        writes.append((ROLLOVER_PATH, record_and_publish))
    else:
        if carried or blank:
            writes.append((target, partial(os.replace, tmp, target)))
        writes.append((ROLLOVER_PATH, record))
    try:
        wb.save(tmp)
        save_all_or_nothing(writes)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
    return {"file": target, "label": label, **done}


_SIMPLE_FORMULA_RE = re.compile(r"^[\d\s+\-*/().]+$")


def _eval_simple_formula(formula):
    """Evaluate a simple numeric-only Excel formula (e.g. '=2+1', '=-5') for when no
    cached result is available for pandas/openpyxl to read -- the file hasn't been
    recalculated and saved by actual Excel since the formula was typed, which leaves
    pandas reading a blank. Returns None for anything beyond plain arithmetic on
    literals -- this never evaluates a real formula that references other cells, only a
    self-contained expression, so there's no risk of running arbitrary code."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return None
    body = formula[1:].strip()
    if not body or not _SIMPLE_FORMULA_RE.match(body):
        return None
    try:
        return float(eval(body, {"__builtins__": {}}, {}))
    except Exception:
        return None


def _fill_blank_formula_cells(xlsx_path, sheet_name, df, columns):
    """For any column in `columns` where pandas read a blank (no cached formula result
    yet), try reading the raw formula from the cell directly and evaluating it if it's
    simple arithmetic. Read-only: never writes anything back to the file -- this only
    improves what the dashboard itself sees in memory for this one load."""
    missing_cols = [c for c in columns if c in df.columns and df[c].isna().any()]
    if not missing_cols:
        return df
    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    ws = wb[sheet_name]
    headers = [cell.value for cell in ws[1]]
    for col in missing_cols:
        col_idx = headers.index(col) + 1
        for i in df.index[df[col].isna()]:
            cell = ws.cell(row=i + 2, column=col_idx)  # +2: header row, then 0-based index
            value = _eval_simple_formula(cell.value)
            if value is not None:
                df.loc[i, col] = value
    wb.close()
    return df


NO_TAG_LABEL = "(no tag)"  # what a chart shows for a blank tag; never stored in the data


def _holds_a_project(values):
    """False for a sheet row that is empty or holds only numbers (a stray count below the
    projects). A row with a blank tag but other details is a project."""
    return any(not (isinstance(v, numbers.Number) or pd.isna(v)
                    or (isinstance(v, str) and not v.strip()))
               for v in values)


def load_projects(xlsx_path, sheet_name):
    """The project tracker for one reporting-period sheet, however many rows it has. The
    index stays the sheet's own: row index + 2."""
    projects = pd.read_excel(xlsx_path, sheet_name=sheet_name, header=0, engine="openpyxl")
    is_project = pd.Series([_holds_a_project(row) for row in projects.itertuples(index=False)],
                           index=projects.index, dtype=bool)
    projects = projects.replace("AI Agent", "AI Skills")
    # A blank tag is "", never the text "nan": every per-project view skips "" and keeps the row.
    projects["Project tag"] = projects["Project tag"].fillna("").astype(str).str.strip()

    for col in DATE_COLS:
        if col in projects.columns:
            projects[col] = parse_tracker_date(projects[col])

    # A sheet without the column has nothing closed: every view reads it unguarded.
    if "Closing Day" not in projects.columns:
        projects["Closing Day"] = pd.Series(pd.NaT, index=projects.index, dtype="datetime64[ns]")

    if "Register Project" in projects.columns:
        bad_close = projects["Closing Day"] < projects["Register Project"]
        projects.loc[bad_close, "Closing Day"] = pd.NaT

    projects = _fill_blank_formula_cells(
        xlsx_path, sheet_name, projects, ["Hours in Timesheet", "Number of Meetings", "Number of Reports"],
    )
    # Filtered last: _fill_blank_formula_cells finds each cell from the index.
    return projects.loc[is_project]


def project_descriptions(projects):
    """Short Description by Project tag, a repeated tag keeping its first row; None for a
    sheet without that column."""
    if "Short Description" not in projects.columns:
        return None
    tagged = projects[projects["Project tag"] != ""].drop_duplicates("Project tag")
    return tagged.set_index("Project tag")["Short Description"]


def load_meetings(xlsx_path, meetings_sheet):
    if not meetings_sheet:
        return pd.DataFrame(columns=["Grupo", "Meeting Outputs"])
    return pd.read_excel(xlsx_path, sheet_name=meetings_sheet, header=0, engine="openpyxl")


def tag_key(tag):
    """What a project is matched by across years: its tag, whatever its capitals."""
    return str(tag).strip().upper()


def build_project_lookup(periods, load_projects_fn=load_projects):
    """Project tag ("GEN_014", "PROT_005", ...) -> {"description", "period"} across EVERY
    reporting period, not just the current one -- the Gains page's Reuse/Lineage charts cite
    ids spanning more than one period (e.g. a tag could exist only in one year while another
    spans several), so a lookup scoped to "the current period" would silently go blank for half of
    them. `periods` is normally kd.discover_periods()'s result (newest-first); the first
    period that has a tag wins, so a project keeps whatever its most recent tracker entry
    says even if an older period also used the same tag for something else. `load_projects_fn`
    is injectable (kpi_cache passes its own cached wrapper so this join doesn't mean re-reading
    every period workbook on every rerun) and defaults to this module's own uncached reader for
    headless callers (the snapshot exporter, tests).

    Never raises: a period workbook that's locked/missing/malformed is skipped rather than
    failing the whole lookup -- this is a "nice to have" join, not a required one, and a
    tracker hiccup must never take down the Gains page's Reuse section with it."""
    lookup = {}
    for period in periods:
        try:
            projects = load_projects_fn(period["file"], period["sheet"])
        except Exception:
            continue
        if "Project tag" not in projects.columns:
            continue
        has_desc = "Short Description" in projects.columns
        for _, row in projects.iterrows():
            tag = str(row.get("Project tag") or "").strip()
            if not tag or tag.lower() == "nan":
                continue
            key = tag.upper()
            if key in lookup:
                continue  # a newer period already claimed this tag; keep its info
            desc = row.get("Short Description") if has_desc else None
            desc = str(desc).strip() if pd.notna(desc) and str(desc).strip().lower() != "nan" else ""
            # A Closing Day is the tracker's own statement that a project is done -- the same
            # column year_at_a_glance counts as "concluded". Carried here so a dropdown can
            # put finished work out of the way without asking the workbook a second time.
            closed = row.get("Closing Day") if "Closing Day" in projects.columns else None
            lookup[key] = {"description": desc, "period": period["label"],
                           "finished": bool(pd.notna(closed))}
    return lookup


def finished_projects(project_lookup):
    """The tags the tracker says are closed, upper-cased the way the lookup keys them."""
    return {tag for tag, info in (project_lookup or {}).items() if info.get("finished")}


# --- JSON stores: a file that can't be read must not look like an empty one -----------------
def read_json_store(path):
    """The dict in a JSON store, {} when the file doesn't exist yet. Anything else that stops
    it being read (locked, not valid JSON, not an object) is an OSError: a caller that took it
    for empty would write that emptiness back over the file on its next save."""
    if not path.exists():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except ValueError as exc:
        raise OSError(f"{path.name} is not valid JSON ({exc})") from exc
    if not isinstance(data, dict):
        raise OSError(f"{path.name} does not hold a JSON object")
    return data


def write_json_store(path, data):
    """Rewritten whole through a temp file, so an interrupted write leaves the old one intact."""
    tmp = path.with_name(path.name + ".tmp")
    try:
        tmp.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
        tmp.replace(path)
    except OSError as exc:
        with contextlib.suppress(OSError):
            tmp.unlink(missing_ok=True)
        # The messages built from this name the file to close, which is the store itself.
        exc.filename, exc.filename2 = str(path), None
        raise


def content_sig(rows):
    """A short signature of a table's rows (DataFrame or list of dicts), for the end of a
    st.data_editor key. The editor stores edits by row position, so under a constant key a save
    that reorders the rows leaves the old edits sitting on other rows."""
    text = rows.to_csv() if isinstance(rows, pd.DataFrame) else json.dumps(rows, default=str)
    return hashlib.md5(text.encode("utf-8")).hexdigest()[:12]


# --- Which projects sit at the top of a dropdown ------------------------------------------
# Small enough to live beside custom_tags.json, but deliberately NOT inside it: every caller
# of add_custom_tags rewrites that file from load_custom_tags()'s output, which only carries
# the five tag kinds, so anything else stored there would be dropped the next time a tag was
# typed.
TRACKER_PREFS_PATH = DATA_DIR / "tracker_prefs.json"


def load_tracker_prefs():
    """{"pinned_projects": [...], "hide_finished": bool}, the defaults when there is no file
    yet. OSError if it is there but unreadable (read_json_store): the Time Tracker saves
    whatever its pin controls show, so defaults shown by mistake would replace the real pins."""
    data = read_json_store(TRACKER_PREFS_PATH)
    pinned = data.get("pinned_projects")
    if not isinstance(pinned, list):
        pinned = []
    return {"pinned_projects": [str(v).strip() for v in pinned if str(v).strip()],
            "hide_finished": bool(data.get("hide_finished", True))}


def save_tracker_prefs(pinned_projects=None, hide_finished=None):
    prefs = load_tracker_prefs()
    if pinned_projects is not None:
        prefs["pinned_projects"] = [str(v).strip() for v in pinned_projects if str(v).strip()]
    if hide_finished is not None:
        prefs["hide_finished"] = bool(hide_finished)
    write_json_store(TRACKER_PREFS_PATH, prefs)
    return prefs


def order_project_options(options, pinned=(), finished=(), hide_finished=True, keep=()):
    """Project tags in the order a dropdown should offer them: pinned first, then the rest,
    with finished ones dropped.

    `keep` is whatever must stay selectable whatever the rules say -- the value a row already
    holds, above all. A dropdown that quietly drops the tag its own row is set to would
    either show a blank where a project was, or re-save the row as unfiled.

    A pinned project is never hidden for being finished: pinning is a deliberate act and
    outranks the tracker's own bookkeeping. Hidden tags stay typeable, since every one of
    these dropdowns accepts a new option -- they are out of the list, not out of reach."""
    pinned_set = [p for p in dict.fromkeys(pinned) if p in set(options)]
    finished_set = {str(f).upper() for f in finished}
    keep_set = {str(k).strip() for k in keep if str(k).strip()}
    rest = [o for o in options
            if o not in set(pinned_set)
            and not (hide_finished and str(o).upper() in finished_set and o not in keep_set)]
    return pinned_set + rest


def project_lookup_label(tag, project_lookup):
    """A Reuse-chart user-project id -> what to show on hover: the id alone, or the id plus
    its tracker description/period when `project_lookup` (build_project_lookup's result, or
    None) has a match. Degrades gracefully by design -- an unmatched id, or no lookup at all,
    still renders as a plain id, never a crash and never a literal "nan"."""
    tag = str(tag).strip()
    info = (project_lookup or {}).get(tag.upper())
    if not info:
        return tag
    # Built piece by piece rather than by joining a list: the em-dash belongs between the id
    # and its DESCRIPTION, and only then. A tracker sheet with no Short Description column
    # at all would otherwise join positionally and put the dash in front of the period
    # instead -- "GEN_014 — (2025)", a dash introducing nothing.
    label = tag
    if info.get("description"):
        label += f" — {info['description']}"
    if info.get("period"):
        label += f" ({info['period']})"
    return label


def ordinal_week_label(week_start):
    """Reverse of week_bounds: the 'Nth Month'-style label Notion would give the week
    starting on this Monday (e.g. Timestamp('2026-10-19') -> '4th October')."""
    month_name = week_start.strftime("%B")
    month_start = pd.Timestamp(year=week_start.year, month=week_start.month, day=1)
    mondays = pd.date_range(month_start, month_start + pd.offsets.MonthEnd(0), freq="W-MON")
    ordinal = list(mondays).index(week_start) + 1
    suffix = "th" if 11 <= ordinal % 100 <= 13 else {1: "st", 2: "nd", 3: "rd"}.get(ordinal % 10, "th")
    return f"{ordinal}{suffix} {month_name}"


EDIT_COLS = [
    "Weekly entry name (chart)", "Category", "Major task name (chart)",
    "Hrs", "Min", "Tool/AI name", "Special project name", "Notes",
]


def _row_hours(row):
    hrs = pd.to_numeric(row.get("Hrs"), errors="coerce")
    mins = pd.to_numeric(row.get("Min"), errors="coerce")
    hrs = 0 if pd.isna(hrs) else hrs
    mins = 0 if pd.isna(mins) else mins
    return hrs, mins


def new_timelog_row(week_start, project, category, major_task, hrs, mins,
                    notes="", tool="", special_project=""):
    """One track_time.csv row, with the file's Month / Month-and-year / Week / Year columns
    derived from the week's Monday. Shared by the Week editor's new rows and the time
    tracker's push, so both write exactly the same shape.

    Hrs/Min are normalized through their total: "1h and 90min" is stored as 2h30, and a
    fractional Hrs (2.5) keeps its half hour instead of being truncated to 2 by the int()
    the file's integer columns need."""
    month_name = week_start.strftime("%B")
    hrs, mins = split_hm(float(hrs or 0) + float(mins or 0) / 60)
    return {
        "Entry": project,
        "Category": category,
        "Hours (exact)": hrs + mins / 60,
        "Major task name (chart)": major_task,
        "Hrs": hrs,
        "Min": mins,
        "Month": month_name,
        "Month and year (chart)": f"{month_name} {week_start.year}",
        "Notes": notes,
        "Tool/AI name": tool,
        "Special project name": special_project,
        "Week": ordinal_week_label(week_start),
        "Weekly entry name (chart)": project,
        "Year": week_start.year,
    }


def split_hm(hours):
    """Hours -> the (Hrs, Min) pair the time log stores, rounded to the minute as one
    number so 1.9999 h becomes (2, 0) and never (1, 60)."""
    total_minutes = int(round(float(hours or 0) * 60))
    return divmod(total_minutes, 60)


def incomplete_new_rows(orig_index, edited):
    """Labels in `edited` of new rows (see apply_week_edits) with something typed but no
    Project, Category or Major task yet. An untouched blank row isn't one."""
    needed = ("Weekly entry name (chart)", "Category", "Major task name (chart)")
    typed = needed + ("Tool/AI name", "Special project name", "Notes")
    return [
        i for i, r in edited.iterrows()
        if i >= len(orig_index)
        and not all(_key_text(r.get(col)) for col in needed)
        and (any(_key_text(r.get(col)) for col in typed) or any(_row_hours(r)))
    ]


def apply_week_edits(raw_df, orig_index, edited, week_start):
    """Merge a data_editor result for one week back into the raw time-log frame.

    The editor is fed the week's rows with a 0..n-1 index (orig_index[i] is the raw_df
    label behind editor position i). The page's editor is num_rows="fixed" with blank rows at
    the bottom, and drops the rows selected for removal before calling this: surviving rows
    keep their labels, deleted ones are missing, and new ones have labels >= n. So: surviving
    labels < n overwrite their raw row (Hours (exact) recomputed), labels missing from
    `edited` delete their raw row, and labels >= n append brand-new entries with
    Month/Year/Week filled in from `week_start` -- except the incomplete_new_rows, which are
    held back rather than written half-filled (every chart that colors by category assumes
    neither is ever blank). A row whose project changes has `Entry` (the file's second project
    column) set to match. Returns the updated raw frame -- caller is responsible for writing it
    to disk and keeping the held-back rows on screen."""
    n_orig = len(orig_index)
    updated_raw = raw_df.copy()

    to_delete = []
    for i, idx in enumerate(orig_index):
        if i in edited.index:
            for col in EDIT_COLS:
                updated_raw.loc[idx, col] = edited.loc[i, col]
            hrs, mins = _row_hours(edited.loc[i])
            updated_raw.loc[idx, "Hrs"] = hrs
            updated_raw.loc[idx, "Min"] = mins
            updated_raw.loc[idx, "Hours (exact)"] = hrs + mins / 60
            # Only on a changed project, so saving a week doesn't rewrite old mismatches.
            project = _key_text(edited.loc[i, "Weekly entry name (chart)"])
            if "Entry" in updated_raw.columns and project != _key_text(raw_df.loc[idx, "Weekly entry name (chart)"]):
                updated_raw.loc[idx, "Entry"] = project
        else:
            to_delete.append(idx)
    if to_delete:
        updated_raw = updated_raw.drop(index=to_delete)

    new_rows = edited.loc[[i for i in edited.index if i >= n_orig]]
    rows_to_add = []
    held = set(incomplete_new_rows(orig_index, edited))
    for i, r in new_rows.iterrows():
        project = str(r.get("Weekly entry name (chart)", "") or "").strip()
        if i in held or not project:
            continue
        hrs, mins = _row_hours(r)
        rows_to_add.append(new_timelog_row(
            week_start, project=r.get("Weekly entry name (chart)", ""),
            category=r.get("Category", ""), major_task=r.get("Major task name (chart)", ""),
            hrs=hrs, mins=mins,
            notes=r.get("Notes", ""), tool=r.get("Tool/AI name", ""),
            special_project=r.get("Special project name", ""),
        ))
    if rows_to_add:
        updated_raw = pd.concat([updated_raw, pd.DataFrame(rows_to_add)], ignore_index=True)
    return updated_raw


# --- Tag cells in the week editor ---------------------------------------------------------
# The Project / Category / Major task columns hold one tag each, but the grid renders them
# as MultiselectColumn -- the only st.column_config type that takes accept_new_options, and
# so the only one a brand-new tag can be typed into (SelectboxColumn still has no such
# parameter as of Streamlit 1.68.0). These convert between the stored text and the one-item
# lists the multiselect cells want.
def tag_to_cell(value):
    """Stored tag text -> the list a multiselect cell expects ([] when blank)."""
    text = "" if value is None else str(value).strip()
    return [text] if text and text.lower() != "nan" else []


def tag_from_cell(value):
    """A multiselect cell -> the single tag to store. Keeps the first entry: the column is
    single-valued by convention, but the cell will happily accept several."""
    if value is None or isinstance(value, float):  # float covers NaN on untouched new rows
        return ""
    if isinstance(value, str):
        return value.strip()
    picked = [str(v).strip() for v in value if str(v).strip()]
    return picked[0] if picked else ""


def tag_cell_overfilled(value):
    """True when a multiselect cell holds more than one tag, so the editor can say that
    only the first will be saved."""
    if value is None or isinstance(value, (str, float)):
        return False
    return len([v for v in value if str(v).strip()]) > 1


# Publications & Courses' "Related projects" column is genuinely multi-valued (one output can
# come out of several tracker projects), so unlike tag_to_cell/tag_from_cell above, every tag
# in the cell is kept rather than just the first.
def tags_to_cell(value):
    """Stored comma-separated tag text -> the list a multiselect cell expects ([] when blank)."""
    text = "" if value is None else str(value).strip()
    if not text or text.lower() == "nan":
        return []
    return [t.strip() for t in text.split(",") if t.strip()]


def tags_from_cell(value):
    """A multiselect cell holding one or more tags -> the comma-separated text to store."""
    if value is None or isinstance(value, float):  # float covers NaN on untouched new rows
        return ""
    if isinstance(value, str):
        return value.strip()
    return ", ".join(str(v).strip() for v in value if str(v).strip())


# Same page's date columns used to be free-typed text ("YYYY-MM-DD", "YYYY-MM", or just
# "YYYY"), which could land in any format. A DateColumn cell wants an actual date, so these
# convert both ways -- padding a bare year or year-month out to the first of the period so
# older entries still load into the picker instead of erroring.
def date_to_cell(value):
    """Stored date text -> a python date for a DateColumn cell (None when blank/unparsable)."""
    text = "" if value is None else str(value).strip()
    if not text or text.lower() in ("nan", "none", "nat"):
        return None
    parts = text.split("-")
    if len(parts) == 1:
        text = f"{text}-01-01"
    elif len(parts) == 2:
        text = f"{text}-01"
    parsed = pd.to_datetime(text, errors="coerce")
    return None if pd.isna(parsed) else parsed.date()


def date_from_cell(value):
    """A DateColumn cell -> the ISO date text to store ("" when left blank)."""
    if pd.isna(value):
        return ""
    if hasattr(value, "isoformat"):
        return value.isoformat()[:10]
    return str(value).strip()


# --- Persistent custom tags for the week editor dropdowns ---------------------------------
CUSTOM_TAGS_PATH = DATA_DIR / "custom_tags.json"
_TAG_KINDS = ("projects", "categories", "major_tasks", "tools", "special_projects")


def load_custom_tags():
    """User-added dropdown tags that aren't (yet) used in any saved row, so they survive
    app restarts: {"projects": [...], "categories": [...], "major_tasks": [...],
    "tools": [...], "special_projects": [...]}.
    OSError if the file is there but unreadable (read_json_store)."""
    data = read_json_store(CUSTOM_TAGS_PATH)
    return {k: [str(v) for v in data.get(k, [])] for k in _TAG_KINDS}


def add_custom_tags(projects=(), categories=(), major_tasks=(), tools=(), special_projects=()):
    """Append new tags (deduplicated, blanks dropped) and persist. Returns the list of
    tags actually added."""
    tags = load_custom_tags()
    added = []
    for kind, values in (("projects", projects), ("categories", categories), ("major_tasks", major_tasks),
                         ("tools", tools), ("special_projects", special_projects)):
        for v in values:
            v = str(v).strip()
            if v and v not in tags[kind]:
                tags[kind].append(v)
                added.append(v)
    if added:
        write_json_store(CUSTOM_TAGS_PATH, tags)
    return added


def worked_rows(df):
    """The time-log rows with hours in them. A send leaves a 0h row behind when time is refiled
    under other tags, and that is not a project touched, an entry or a week with entries."""
    return df[df["Hours (exact)"] > 0]


def filter_to_period(df, period):
    """Time-log rows whose week starts within [period.start, period.end)."""
    mask = (df["_week_sort"] >= period["start"]) & (df["_week_sort"] < period["end"])
    return df.loc[mask].copy()


def label_period_months(df_period):
    """Replace the plain 'Month' column with a 'October 2026'-style label, ordered
    chronologically -- needed because a reporting period spans a year boundary (Oct-Oct),
    so the bare month name alone can't tell e.g. Oct 2026 apart from Oct 2027. Returns
    (labeled_df, months_present_in_order)."""
    df_period = df_period.copy()
    pairs = df_period[["Year", "Month"]].drop_duplicates()
    if pairs.empty:
        return df_period, []
    pairs["_period"] = [
        pd.Period(year=int(y), month=MONTH_ORDER.index(str(m)) + 1, freq="M")
        for y, m in zip(pairs["Year"], pairs["Month"])
    ]
    pairs = pairs.sort_values("_period")
    labels_in_order = [f"{row.Month} {row.Year}" for row in pairs.itertuples()]
    label_map = {(int(r.Year), str(r.Month)): f"{r.Month} {r.Year}" for r in pairs.itertuples()}
    df_period["Month"] = pd.Categorical(
        [label_map[(int(y), str(m))] for y, m in zip(df_period["Year"], df_period["Month"])],
        categories=labels_in_order, ordered=True,
    )
    return df_period, labels_in_order


def weeks_in_period(df, period):
    """Distinct (week_start, label) pairs within `period`, oldest first."""
    sub = df.loc[(df["_week_sort"] >= period["start"]) & (df["_week_sort"] < period["end"])]
    pairs = sub[["_week_sort", "Week"]].drop_duplicates().sort_values("_week_sort")
    return list(pairs.itertuples(index=False, name=None))


def selectable_weeks(df, period, today, lookahead=2, keep=()):
    """Weeks with logged entries, plus the current week and a short lookahead window --
    so upcoming weeks are always choosable for pre-filling, even before any hours are
    logged for them. Past/closed periods just get their existing weeks (today won't fall
    inside them, so the lookahead loop below is a no-op there). `keep` adds weeks of this
    period that must stay choosable with nothing logged (a row still held by the editor)."""
    starts = {s for s, _ in weeks_in_period(df, period)}
    starts |= {s for s in keep if period["start"] <= s < period["end"]}
    this_monday = today - pd.Timedelta(today.dayofweek, "D")
    for i in range(lookahead + 1):
        candidate = this_monday + pd.Timedelta(7 * i, "D")
        if period["start"] <= candidate < period["end"]:
            starts.add(candidate)
    ordered = sorted(starts)
    return [(s, format_week_label(s, s + pd.Timedelta(6, "D"))) for s in ordered]


def default_week(weeks, today):
    """Current week if it's in `weeks`, else the most recent one on/before today, else the first
    upcoming one: in a year's first days, its current week still belongs to the year before."""
    this_monday = today - pd.Timedelta(today.dayofweek, "D")
    starts = [w[0] for w in weeks]
    if this_monday in starts:
        return this_monday
    past = [s for s in starts if s <= this_monday]
    if past:
        return max(past)
    return min(starts) if starts else None


def default_month(months, current_label):
    if current_label in months:
        return current_label
    return months[-1] if months else None


def _task_is_blank(task):
    return (not str(task.get("text") or "").strip() and not task.get("due")
            and not task.get("start") and not task.get("done"))


def _normalize_task_keys(all_tasks):
    """Fold project names that differ only by surrounding whitespace into one checklist.

    Checklists are keyed by project name. A name typed into the ratings sheet with a
    trailing space ("Dataset Browser ") used to be stored verbatim, so trimming the
    name later left its tasks stranded under a key nothing looked up any more -- the tasks
    appeared to vanish. Everything is keyed by the stripped name now; this folds any older
    stranded entries back in (merged in the file's own order) and drops the empty placeholder rows a
    merge would otherwise leave behind. A project left with no tasks at all is dropped
    entirely, so an empty checklist is never stored or mirrored to an empty sheet -- on
    every load and save, including any already sitting in the file."""
    merged = {}
    for name, tasks in all_tasks.items():
        key = str(name).strip()
        if key in merged:
            combined = merged[key] + list(tasks)
            if any(not _task_is_blank(t) for t in combined):
                combined = [t for t in combined if not _task_is_blank(t)]
            merged[key] = combined
        else:
            merged[key] = list(tasks)
    return {name: tasks for name, tasks in merged.items() if tasks}


def load_project_tasks():
    """Per-project completion checklists, keyed by (stripped) project name. Lives in its own
    JSON file (not the Excel) since it's dashboard-only state, not part of the ratings data.
    OSError if the file is there but unreadable (read_json_store)."""
    return _normalize_task_keys(read_json_store(TASKS_PATH))


# How far the Excel mirror may trail the JSON while you're editing. Rewriting a workbook
# inside a OneDrive-synced folder stalls the page for seconds (OneDrive locks the file while
# it uploads), so editing never waits on it: the JSON is written immediately and the mirror
# is refreshed when the page is opened, when the snapshot is exported, and -- as a backstop
# for a very long editing session -- at most once per this interval.
TASKS_MIRROR_MAX_LAG = 600.0  # seconds


def sync_tasks_excel(all_tasks=None, max_lag=0.0):
    """Refresh TASKS_XLSX_PATH from the JSON if it has fallen behind by more than
    `max_lag` seconds (0 = always refresh when there is anything to catch up). Returns a
    warning string if the workbook is locked, else None."""
    try:
        json_mtime = TASKS_PATH.stat().st_mtime
    except OSError:
        return None
    xlsx_mtime = TASKS_XLSX_PATH.stat().st_mtime if TASKS_XLSX_PATH.exists() else 0.0
    if json_mtime - xlsx_mtime <= max_lag:
        return None
    try:
        export_tasks_to_excel(load_project_tasks() if all_tasks is None else all_tasks)
    except PermissionError:
        return (f"Saved, but couldn't update {TASKS_XLSX_PATH.name} (close it in Excel to "
                "refresh the mirror on the next edit).")
    return None


def save_project_tasks(all_tasks):
    """Write the JSON source of truth immediately, and refresh the Excel mirror if it has
    fallen more than TASKS_MIRROR_MAX_LAG behind. Returns a warning string if the mirror
    couldn't be written (file open in Excel / locked by OneDrive) -- the JSON save still
    succeeded, so task edits are never lost to a lock."""
    all_tasks = _normalize_task_keys(all_tasks)
    write_json_store(TASKS_PATH, all_tasks)
    return sync_tasks_excel(all_tasks, max_lag=TASKS_MIRROR_MAX_LAG)


def new_task(level=0, text="", start=None, due=None, done_on=None):
    """A blank checklist task. `start` and `due` are the planned start and finish dates --
    `due` keeps its original key so every date already stored stays exactly where it was.
    `done_on` is the ACTUAL completion date, stamped only once `done` is ticked -- a task
    marked done before this field existed has no record of when, so it stays None rather
    than guessing one (see kpi_data.py / render_task_row)."""
    return {"id": uuid.uuid4().hex[:8], "text": text, "level": level, "done": False,
            "start": start, "due": due, "done_on": done_on}


def rename_project_tasks(old_name, new_name):
    """Follow a special project's rename: task checklists are keyed by project name, so
    renaming the project in the ratings sheet without this would orphan its tasks. Returns
    save_project_tasks' Excel-mirror warning (or None); a no-op when the name is unchanged
    or nothing is stored under `old_name`."""
    old_name, new_name = str(old_name).strip(), str(new_name).strip()
    if not new_name or old_name == new_name:
        return None
    all_tasks = load_project_tasks()
    moved = all_tasks.pop(old_name, None)
    if moved is None:
        return None
    all_tasks[new_name] = all_tasks.get(new_name, []) + moved
    return save_project_tasks(all_tasks)


def _task_date(task, key):
    value = task.get(key)
    if not value:
        return None
    parsed = pd.to_datetime(value, errors="coerce")
    return None if pd.isna(parsed) else parsed.date()


def task_due_date(task):
    """The task's planned finish date as a datetime.date, or None if unset/unparseable."""
    return _task_date(task, "due")


def task_start_date(task):
    """The task's planned start date as a datetime.date, or None if unset/unparseable."""
    return _task_date(task, "start")


def task_done_on_date(task):
    """The task's ACTUAL completion date as a datetime.date, or None if unset/unparseable
    (including the tasks already done before this field existed -- see new_task)."""
    return _task_date(task, "done_on")


def task_span(task):
    """(start, finish) for a task, either of which may be None. A task with only a finish
    date is a milestone; one with both is a span that can be drawn as a bar."""
    return task_start_date(task), task_due_date(task)


def task_dates_inconsistent(task):
    """True when both dates are set and the task is planned to finish before it starts."""
    start, due = task_span(task)
    return bool(start and due and start > due)


def task_schedule(all_tasks, today=None, within_days=None):
    """Split every dated, unfinished task across all special projects into (upcoming,
    overdue), each sorted by date -- soonest first for upcoming, most overdue first for
    behind. Entries carry project, text, due, days (days until / days late) and id (the
    task's own id, for a caller that needs to act on it -- e.g. the Planner's missed-tasks
    warning, which offers "plan work on this" against the specific task), so a caller can
    render both lists -- or act on one -- without re-deriving anything. `within_days` caps
    how far ahead "upcoming" looks; overdue is always returned in full."""
    today = (today or pd.Timestamp.now().normalize()).date()
    upcoming, overdue = [], []
    for project, tasks in all_tasks.items():
        for task in tasks:
            if task.get("done"):
                continue
            due = task_due_date(task)
            if due is None:
                continue
            entry = {"project": project, "text": (task.get("text") or "").strip() or "(untitled task)",
                     "due": due, "days": (due - today).days, "id": task.get("id", "")}
            (upcoming if due >= today else overdue).append(entry)
    if within_days is not None:
        upcoming = [e for e in upcoming if e["days"] <= within_days]
    upcoming.sort(key=lambda e: e["due"])
    overdue.sort(key=lambda e: e["due"])
    return upcoming, overdue


def open_project_tasks(all_tasks, goals_df):
    """`all_tasks` cut down to the projects still being worked on: on the ratings sheet, and
    not finished. Deleting a project keeps its checklist, and finishing one leaves any unticked
    task behind, so neither says there is work due."""
    open_names = {str(p).strip() for p, finished in zip(goals_df["Project"], goals_df["_finished"])
                  if not finished}
    return {name: tasks for name, tasks in all_tasks.items() if name in open_names}


def subtree_end(tasks, idx):
    """The index just past `tasks[idx]` and everything nested under it."""
    end = idx + 1
    while end < len(tasks) and tasks[end]["level"] > tasks[idx]["level"]:
        end += 1
    return end


def predicted_end(tasks):
    """Predicted completion date for a project: the latest planned date among its not-done
    tasks (if none are dated, the latest planned date overall; None if no task has one)."""
    pending = [d for t in tasks if not t.get("done") and (d := task_due_date(t))]
    if pending:
        return max(pending)
    all_dates = [d for t in tasks if (d := task_due_date(t))]
    return max(all_dates) if all_dates else None


_INVALID_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")


def _sheet_name(project_name, used):
    """A valid, unique (<=31 char) Excel sheet name derived from a project name."""
    name = _INVALID_SHEET_CHARS.sub("-", project_name).strip() or "Project"
    name = name[:31]
    base, i = name, 2
    while name.lower() in used:
        suffix = f" ({i})"
        name = base[: 31 - len(suffix)] + suffix
        i += 1
    used.add(name.lower())
    return name


def export_tasks_to_excel(all_tasks):
    """Mirror the per-project task checklists (held in TASKS_PATH as the source of truth)
    into TASKS_XLSX_PATH, one sheet per project, so the completion plan -- task, nesting
    level, done flag, planned start/completion dates, and the actual completion date --
    also lives somewhere Excel-readable. Called
    automatically from save_project_tasks on every edit, so the two files never drift."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    used_names = set()

    for project_name, tasks in all_tasks.items():
        ws = wb.create_sheet(_sheet_name(project_name, used_names))
        ws.append(["Task", "Level", "Done", "Planned start date", "Planned completion date",
                    "Actual completion date"])
        for t in tasks:
            indent = "    " * t.get("level", 0)
            ws.append([
                indent + (t.get("text") or ""),
                t.get("level", 0),
                "Yes" if t.get("done") else "No",
                t.get("start") or "",
                t.get("due") or "",
                t.get("done_on") or "",
            ])
        for col, width in zip("ABCDEF", (45, 8, 8, 20, 24, 24)):
            ws.column_dimensions[col].width = width

    if not wb.sheetnames:
        wb.create_sheet("No projects yet")
    wb.save(TASKS_XLSX_PATH)


def _goal_date(value):
    """One "Completed"/"Last Updated" cell -> a datetime.date, or None if blank/unreadable.
    Always one cell at a time, through parse_stamp -- see there for how text is read."""
    parsed = parse_stamp(value)
    return None if pd.isna(parsed) else parsed.date()


def unreadable_goal_date(value):
    """The text of a "Completed"/"Last Updated" cell that isn't a date ("TBD", a typo), or ""
    if the cell is blank or readable. Every save rewrites the whole sheet, so this is what
    keeps such a cell from being erased by a save that was about something else."""
    return _clean_text(value) if _goal_date(value) is None else ""


def _goal_date_text(value):
    """A date cell as stored: ISO when readable, otherwise its own text unchanged."""
    parsed = _goal_date(value)
    return parsed.isoformat() if parsed else unreadable_goal_date(value)


def keep_unreadable_goal_dates(edited_df, goals_df, edited_rows):
    """Put unreadable date text back into the ratings grid's output before it is saved. The
    grid's DateColumns can only show such a cell as blank, so it comes back blank whether or
    not anyone touched it; `edited_rows` (the grid's own state) says which cells were."""
    out = edited_df.copy()
    for col in ("Completed", "Last Updated"):
        out[col] = out[col].astype(object)
        for idx, value in goals_df[col].items():
            text = unreadable_goal_date(value)
            if text and idx in out.index and col not in edited_rows.get(idx, {}):
                out.at[idx, col] = text
    return out


def name_taken(name, others):
    """Whether `name` matches one of `others` the way checklists and gains.xlsx rows are found:
    ignoring case and surrounding spaces. Same test grid_name_problem uses for the grids."""
    return _norm_name(name) in {_norm_name(o) for o in others}


def similar_names(names, retired=(), threshold=0.85):
    """Pairs of `names` that look like one thing entered twice: equal once case, spaces and
    punctuation are ignored, a known alias of each other, or nearly the same spelling. A near
    spelling doesn't count when the numbers differ (a "v2", another year) or when either name
    is in `retired`, since a successor is often named after what it replaced."""
    retired = {_norm_name(n) for n in retired}
    entries = [(n, re.sub(r"[\W_]+", "", _norm_name(n))) for n in map(_clean_text, names) if n]

    def near(a, key_a, b, key_b):
        if {_norm_name(a), _norm_name(b)} & retired or re.findall(r"\d+", a) != re.findall(r"\d+", b):
            return False
        return difflib.SequenceMatcher(None, key_a, key_b).ratio() >= threshold

    return [
        (a, b) for (a, key_a), (b, key_b) in itertools.combinations(entries, 2)
        if _name_variants(a) & _name_variants(b)
        or (key_a and key_b and (key_a == key_b or near(a, key_a, b, key_b)))
    ]


def grid_name_problem(orig_names, edited_names, renames):
    """Why a bulk grid's names can't be saved, as a message, or None if they can.

    Task checklists and gains.xlsx rows follow a name, so two rows can't share one, and a row
    can't take a name another row held before this save: applied one at a time, a swap or a
    chain of `renames` [(old, new), ...] would merge the two rows' checklists."""
    counts = {}
    for name in map(_clean_text, edited_names):
        if name:
            counts.setdefault(_norm_name(name), []).append(name)
    repeated = [names[0] for names in counts.values() if len(names) > 1]
    if repeated:
        return ("Not saved: more than one row is called " + ", ".join(f'"{n}"' for n in repeated)
                + ". Give each row its own name, then save again.")
    before = {_norm_name(n) for n in orig_names}
    taken = [new for old, new in renames
             if _norm_name(new) != _norm_name(old) and _norm_name(new) in before]
    if taken:
        return ("Not saved: " + ", ".join(f'"{n}"' for n in taken) + " was still another row's "
                "name at the last save. Rename or delete that row and save, then reuse the name.")
    return None


def load_goals():
    goals_df = pd.read_excel(GOALS_PATH, sheet_name="Special Projects Ratings")

    # A row saved without a name or star ratings (e.g. added through the editor and left
    # half-filled) must not crash the bubble chart or the project card: drop nameless rows,
    # default blank ratings to 1.
    goals_df = goals_df[goals_df["Project"].astype(str).str.strip().replace({"nan": "", "None": ""}) != ""].copy()
    # Store the trimmed name everywhere: task checklists are keyed by project name, so a
    # stray trailing space in the sheet would file them under a name nothing looks up.
    goals_df["Project"] = goals_df["Project"].astype(str).str.strip()
    for col in ["Development", "Impact", "Maintenance", "Visibility"]:
        goals_df[col] = pd.to_numeric(goals_df[col], errors="coerce").fillna(1).clip(lower=1, upper=5)
    goals_df = goals_df.reset_index(drop=True)

    # "Active" predates no sheet the way "Completed" once did, but gets the same one-time
    # default treatment as load_tools()'s own "Active" migration -- not-Deprecated is the
    # closest existing proxy for a sheet that has no column to read at all yet.
    if "Active" not in goals_df.columns:
        goals_df["Active"] = goals_df["Status"].astype(str).str.strip() != "Deprecated" \
            if "Status" in goals_df.columns else True
    # "Delivered" used to be one of Status's own options (TOOL_STATUS_OPTIONS used to read
    # ["", "Delivered", "Deprecated"]) -- a sheet written before the split still has it sitting
    # in Status, which is no longer a valid value there (Status is now a pure retirement tag,
    # see TOOL_STATUS_OPTIONS' own comment). One-time migration, same shape as "Active" above:
    # move that fact over to its own column and clear Status, the one old word that no longer
    # has a slot ("Deprecated" needed no migration -- it's still a valid tag as-is).
    if "Delivered" not in goals_df.columns:
        was_delivered = goals_df["Status"].astype(str).str.strip() == "Delivered" \
            if "Status" in goals_df.columns else pd.Series(False, index=goals_df.index)
        goals_df["Delivered"] = was_delivered
        if "Status" in goals_df.columns:
            goals_df.loc[was_delivered, "Status"] = ""
    # Any GOALS_EDIT_COLS column missing from a not-yet-migrated sheet -- "Completed" arrived
    # after the sheet did and used to get its own special-cased check here; "Status"/
    # "Delivered to"/"Why deprecated" are the same situation now, so this backfill is generic
    # instead of growing a fourth near-identical check (same pattern as load_tools()'s own
    # backfill loop below).
    for col in GOALS_EDIT_COLS:
        if col not in goals_df.columns:
            goals_df[col] = ""
    # Status/Delivered to/Why deprecated/Type/Field are free text, never numeric -- but a
    # column that's genuinely blank for EVERY row comes back from pandas as float64 (all NaN),
    # and Streamlit's data_editor hard-errors trying to edit a float64 column through a
    # TextColumn/SelectboxColumn config (same issue load_tools() guards against below).
    for col in ("Status", "Delivered to", "Why deprecated", "Type", "Field"):
        goals_df[col] = goals_df[col].astype(object).fillna("")
    # "Active"/"Delivered" are the two real booleans here, same reasoning as load_tools()'s cast.
    goals_df["Active"] = goals_df["Active"].fillna(True).astype(bool)
    goals_df["Delivered"] = goals_df["Delivered"].fillna(False).astype(bool)

    # Completion stamp: a project counts as finished once "Completed" holds a date.
    goals_df["_completed"] = [_goal_date(v) for v in goals_df["Completed"]]
    goals_df["_finished"] = [d is not None for d in goals_df["_completed"]]
    # Keep the source column as plain text, so an editor writing "" back into it (to unmark
    # a project) isn't fighting a datetime64 column.
    goals_df["Completed"] = [_goal_date_text(v) for v in goals_df["Completed"]]

    # "Last Updated" is a plain date stamp, no derived state attached -- same text-column
    # shape as "Completed" above, just without a "_finished"-style flag riding on it.
    goals_df["Last Updated"] = [_goal_date_text(v) for v in goals_df["Last Updated"]]

    goals_df["Years"] = [join_years(goal_years(v) or [FIRST_PROJECT_YEAR]) for v in goals_df["Years"]]
    # A sheet with no projects gives nothing to infer a type from, and the ratings grid can't
    # take text in a number column.
    if not len(goals_df):
        text_cols = [c for c in GOALS_EDIT_COLS if c not in (*GOALS_RATING_COLS, "Delivered", "Active")]
        goals_df = goals_df.astype(dict.fromkeys(text_cols, object))

    # Colour/legend grouping (by Field, or by Type -- caller's choice) is computed inside
    # fig_goals_at_a_glance itself, not here: baking both sets of grouping columns into every
    # load_goals() caller for a choice only the chart itself needs would be the wrong place
    # to carry it.
    _spread_bubbles(goals_df)

    # No "_textpos" column any more: where each bubble's NAME is drawn is decided by
    # kpi_charts._place_bubble_labels, at render time. It has to be -- the choice depends on
    # how wide the label actually draws in PIXELS against the bubbles around it, which is
    # chart geometry (font size, margins, axis range), not data. The old column picked a
    # position from the jitter ANGLE alone, which knew nothing about what the label would
    # land on top of.
    return goals_df


def _spread_bubbles(goals_df):
    """Set the bubble chart's "_x"/"_y": the star ratings, with projects that share a spot
    fanned out around it."""
    coord = pd.Series(list(zip(goals_df["Development"], goals_df["Impact"])), index=goals_df.index)
    group_sizes = coord.map(coord.value_counts())
    group_rank = coord.groupby(coord).cumcount()
    jitter_radius = 0.32
    angle = 2 * math.pi * group_rank / group_sizes.where(group_sizes > 1, 1)
    goals_df["_x"] = goals_df["Development"] + jitter_radius * angle.apply(math.cos) * (group_sizes > 1)
    goals_df["_y"] = goals_df["Impact"] + jitter_radius * angle.apply(math.sin) * (group_sizes > 1)


# --- Special Projects per year -------------------------------------------------------------
# "Years" holds the reporting periods a project belongs to, as discover_periods labels them,
# "; " between two. A project with none gets this one: the sample projects' year. Years up to
# this one are never set up by the app (year_is_set_up).
FIRST_PROJECT_YEAR = "2026"
# The invented projects end with this year: none is carried on, so the next year starts empty.
LAST_SAMPLE_YEAR = FIRST_PROJECT_YEAR
_YEAR_RE = re.compile(r"^(\d{4})(?:\.0)?$")


def _year_label(text):
    """`text` as discover_periods writes a year ("2026"), or None if it isn't one. "2026.0"
    is one too: a year typed in Excel is a number, read as 2026.0 when a cell is blank."""
    m = _YEAR_RE.match(str(text).strip())
    return m[1] if m else None


def goal_years(value):
    """One "Years" cell -> its year labels, oldest first. Text that isn't a year is kept as
    typed, so a hand-edited cell shows up as a year of its own instead of hiding its project."""
    parts = (p.strip() for p in _clean_text(value).split(";"))
    return sorted(dict.fromkeys(_year_label(p) or p for p in parts if p))


def join_years(years):
    """Year labels -> the "Years" cell."""
    return "; ".join(sorted(dict.fromkeys(years)))


def unreadable_years(value):
    """The parts of a "Years" cell that aren't a year, for a save to refuse."""
    return [y for y in goal_years(value) if _year_label(y) is None]


def project_years(goals_df):
    """Every year some project belongs to, oldest first."""
    return sorted({y for value in goals_df["Years"] for y in goal_years(value)})


def goals_for_year(goals_df, label):
    """The rows of `goals_df` belonging to year `label`, keeping their index, with the bubbles
    spread for this year alone. For display: never save it, save_goals rewrites the sheet."""
    year = _year_label(label) or str(label).strip()
    out = goals_df[pd.Series([year in goal_years(v) for v in goals_df["Years"]],
                             index=goals_df.index, dtype=bool)].copy()
    if len(out):
        _spread_bubbles(out)
    return out


def current_year(periods, today=None):
    """The newest of `periods` (discover_periods, newest first) that has started."""
    today = pd.Timestamp(today) if today is not None else pd.Timestamp.now().normalize()
    return next((p["label"] for p in periods if p["start"] <= today), FIRST_PROJECT_YEAR)


def year_period(label):
    """A year label as a period ({label, start, end}, as discover_periods gives), whether or
    not the KPI workbooks have its sheet yet; None for text that isn't a year."""
    year = _year_label(label)
    if year is None:
        return None
    return {"label": year, "start": pd.Timestamp(year=int(year), month=1, day=1),
            "end": pd.Timestamp(year=int(year) + 1, month=1, day=1)}


def merge_year_grid(goals_df, shown, edited, deleted_rows=()):
    """The whole ratings sheet after the bulk grid edited the rows labelled `shown` (one
    year's) of `goals_df`: `edited` is what the grid returned, `deleted_rows` the positions it
    removed. Other years' rows come through as they were, rows keep their place and new ones
    go last. The result keeps `goals_df`'s labels, new rows getting unused ones (the grid's own
    can reuse a deleted row's)."""
    gone = set(deleted_rows)
    kept = [label for pos, label in enumerate(shown) if pos not in gone]
    first_new = max(goals_df.index, default=-1) + 1
    edited = edited.set_axis(kept + list(range(first_new, first_new + len(edited) - len(kept))))
    others = goals_df.drop(index=list(shown))[GOALS_EDIT_COLS]
    return pd.concat([others, edited]).sort_index() if len(others) else edited


# --- Closing a year ------------------------------------------------------------------------
# A closed year is a copy of its projects as they were, in a file of its own: the ratings
# workbook is rewritten whole on every save, so an extra sheet in it would be lost.
_HOURS_KEYS = ["Project", "Tool/AI name", "Special project name", "Major task name (chart)"]


def load_closed_years():
    """{year label: {"closed_on", "projects", "hours"}}, as year_record builds them. OSError if
    the file is there but unreadable (read_json_store)."""
    return read_json_store(CLOSED_YEARS_PATH)


def next_year(label):
    """The year after `label`."""
    return str(int(_year_label(label)) + 1)


def closable_year(goals_df, closed, periods, today=None):
    """The oldest year with projects that can be closed now, or None: not in `closed`, over,
    and with the year after it among `periods` (discover_periods)."""
    today = pd.Timestamp(today) if today is not None else pd.Timestamp.now().normalize()
    labels = {p["label"] for p in periods}
    for year in project_years(goals_df):
        period = year_period(year)
        if year not in closed and period and period["end"] <= today and next_year(year) in labels:
            return year
    return None


def carry_state(row, new_year):
    """What moving a year on does with project `row`: "already" (it is in `new_year` as
    well), "finished", "retired" or "open". Only "open" is carried. Only the project's own
    marks count: tools have no years, so being one, even a retired one, changes nothing."""
    if new_year in goal_years(row["Years"]):
        return "already"
    if row["_finished"]:
        return "finished"
    if _clean_text(row.get("Status")) in TOOL_STATUS_OPTIONS[1:]:
        return "retired"
    return "open"


def closed_years_touched(before, after, closed):
    """The `closed` years that changing a "Years" cell from `before` to `after` would add or
    take off."""
    return sorted((set(goal_years(before)) ^ set(goal_years(after))) & set(closed))


def _json_value(value):
    if pd.isna(value):
        return None
    value = value.item() if hasattr(value, "item") else value
    return value if isinstance(value, (str, int, float, bool)) else str(value)


def year_record(goals_df, year, closed_on, *, tasks, tools_df, overview, timelog_df, retired):
    """Everything the page shows for `year`, to be stored as it is now. What comes from other
    files is copied in too: collaboration level (`overview`, gains.xlsx's sheet, or None),
    "Also a tool", and the year's hours with what the hours chart needs to draw them
    (`retired` is retired_tool_lineage's)."""
    collab = collaboration_level_by_name(overview) if overview is not None else {}
    projects = [{
        "row": {col: _json_value(row[col]) for col in GOALS_EDIT_COLS},
        "tasks": copy.deepcopy(tasks.get(row["Project"], [])),
        "collaboration": collaboration_level_for(row["Project"], collab),
        "also_tool": promoted_tool(tools_df, row["Project"]) is not None,
    } for _, row in goals_for_year(goals_df, year).iterrows()]

    log = filter_to_period(timelog_df, year_period(year))
    log = log[(log["Special project name"] != "") | (log["Tool/AI name"] != "")].copy()
    log[_HOURS_KEYS] = log[_HOURS_KEYS].fillna("").astype(str)
    rows = log.groupby(_HOURS_KEYS, sort=False, as_index=False)["Hours (exact)"].sum()
    return {
        "closed_on": closed_on.isoformat(),
        "projects": projects,
        "hours": {"rows": rows.to_dict("records"), "retired": retired,
                  "promoted": promoted_pairs(tools_df), "listed": list(goals_df["Project"])},
    }


def closed_year_view(record):
    """A stored year as (goals frame, {project: tasks}), shaped like goals_for_year's and
    load_project_tasks' results. For display only."""
    projects = record["projects"]
    df = pd.DataFrame([p["row"] for p in projects], columns=GOALS_EDIT_COLS)
    df = df.where(df.notna(), float("nan"))
    for col in GOALS_RATING_COLS:
        df[col] = pd.to_numeric(df[col])
    df[["Delivered", "Active"]] = df[["Delivered", "Active"]].astype(bool)
    df["_completed"] = [_goal_date(v) for v in df["Completed"]]
    df["_finished"] = [d is not None for d in df["_completed"]]
    df["_collab_level"] = [p["collaboration"] for p in projects]
    _spread_bubbles(df)
    return df, {p["row"]["Project"]: p["tasks"] for p in projects}


def closed_year_hours(record):
    """A stored year's time-log rows, summed, for fig_hours_by_special_project."""
    log = pd.DataFrame(record["hours"]["rows"], columns=[*_HOURS_KEYS, "Hours (exact)"])
    return log.astype({"Hours (exact)": float})


def close_year(goals_df, year, carry, record):
    """Store `record` as the closed `year` and add the next year to the projects named in
    `carry`, both files or neither. A year is stored once: ValueError if it already is."""
    data = load_closed_years()
    if year in data:
        raise ValueError(f"{year} is already closed.")
    edited = goals_df[GOALS_EDIT_COLS].copy()
    for label, name in edited["Project"].items():
        years = goal_years(edited.at[label, "Years"])
        if name in carry and year in years:
            edited.at[label, "Years"] = join_years([*years, next_year(year)])
    data[year] = record
    save_all_or_nothing([(GOALS_PATH, partial(save_goals, edited)),
                         (CLOSED_YEARS_PATH, partial(write_json_store, CLOSED_YEARS_PATH, data))])


GOALS_EDIT_COLS = [
    "Goal", "Project", "Type", "Field", "Description", "Advantages", "Limitations", "Future gain",
    "Development", "Impact", "Maintenance", "Visibility", "Completed", "Last Updated",
    "Status", "Delivered", "Delivered to", "Why deprecated", "Active", "Years",
]


GOALS_RATING_COLS = ["Development", "Impact", "Maintenance", "Visibility"]


def save_goals(edited_df):
    """Overwrite the (only) sheet in Special_Projects_Ratings.xlsx with `edited_df`,
    restricted to the real source columns (drops any derived _x/_y/etc. columns
    a caller might still be carrying). Rows without a project name are dropped and blank
    star ratings default to 1 (all clamped to 1-5) so a freshly added row can't leave NaNs that break the
    bubble chart on the next load."""
    cols = [c for c in GOALS_EDIT_COLS if c in edited_df.columns]
    out = edited_df[cols].copy()
    out["Project"] = out["Project"].astype(str).str.strip()
    out = out[out["Project"].replace({"nan": "", "None": ""}) != ""]
    for col in GOALS_RATING_COLS:
        if col in out.columns:
            out[col] = pd.to_numeric(out[col], errors="coerce").fillna(1).clip(lower=1, upper=5).astype(int)
    for date_col in ("Completed", "Last Updated"):
        if date_col in out.columns:
            # Always written back as a plain ISO date (or blank), whatever the caller passed --
            # a Timestamp, a date, a typed-in string in the ratings grid. Text that isn't a
            # date is written back as it was, not blanked.
            out[date_col] = [_goal_date_text(v) for v in out[date_col]]
    out.to_excel(GOALS_PATH, sheet_name="Special Projects Ratings", index=False)


# --- Tools & AI Skills inventory -----------------------------------------------------------
TOOLS_PATH = DATA_DIR / "tools.xlsx"
TOOLS_COLS = [
    "Name", "Description", "Type of tool", "Built in", "Use", "Project Origin",
    "Limitations", "Future gain", "Status", "Delivered", "Delivered to", "Why deprecated",
    "Steps", "Active", "Available internally", "How to get it", "From special project",
    "Hours from special project",
]
# "From special project" names the Special Project a tool was promoted from, blank for every
# other tool. The project keeps its own row, and this tag (not only the shared name) is what
# joins the tool to that project's gains.xlsx row: see development_name. "Project Origin" is a
# different thing, a category.
PROMOTED_FROM_COL = "From special project"
# Takes over from that tag once the project is deleted (release_promoted): the name its hours
# are logged under, so they stay with the tool. It joins nothing in gains.xlsx, where the row
# is by then the tool's own.
HOURS_FROM_COL = "Hours from special project"
# "Available internally" is whether internal users can actually get and use the tool today,
# and "How to get it" says where (shared folder, repo URL, AI Skill name). Not the same
# as "Delivered", which is a hand-off to someone outside this workflow, nor as "Active",
# which is ADA's own use. Like "Delivered to", the text is saved either way and shown only
# when the box is ticked.
# "Steps" is an optional per-tool breakdown table (e.g. what a multi-step automation creates
# and how), stored as one line per row -- columns separated by a tab (so pasting straight out
# of Excel just works) or, failing that, by "|" (so typing a row by hand in the editor's text
# area works too, since a literal Tab keypress there would just move focus out of the box).
TOOL_STEPS_COLUMNS = ["Step", "How", "AI involved?"]
# "Status" used to be a single mutually-exclusive 3-way field ("", "Delivered", "Deprecated"),
# which couldn't say "Delivered AND internally superseded" even though both are real at once
# (Request Triage Tool: delivered to the intake team, and separately believed to have evolved
# into Template Library). It's now a pure RETIREMENT TAG -- "Delivered" moved out to its own
# independent boolean column below, same shape as "Active".
# "" means still current. "Deprecated" is a tool that's still real and worth keeping on
# record, but no longer the thing to reach for, for whatever reason -- "Why deprecated" is a
# free-text reason, only meaningful once Status is "Deprecated" (it isn't always "folded into
# another tool"; could just as well be "no longer needed" or "replaced by a manual process", so
# it's left open rather than framed as a successor field). "Evolved to other tool" is the same
# retirement, specifically because something else took over -- but deliberately carries no
# "evolved into what" field of its own: that fact already lives on the NEW tool's own Reuse &
# lineage entry (its "Grew out of" picker, kpi_gains_editor.render_reuse_editor), which is where
# the card and the hours charts read the successor from. A second, free-text place to name the
# same tool here would just invite the two to disagree -- tag the retirement here, name the
# successor there.
TOOL_STATUS_OPTIONS = ["", "Deprecated", "Evolved to other tool"]
# Special Projects (kpi_data.GOALS_EDIT_COLS) share this exact same Status/Delivered/Why-
# deprecated/Delivered-to shape -- see pages/2_Special_Projects.py's render_goal_editor for how
# it interacts with that page's separate "Completed"/finished milestone.

# "Delivered" means handed off to someone OUTSIDE this workflow (an external group, another
# facility, a collaborator) -- who, is recorded in "Delivered to". Both are independent of the
# retirement tag above: a tool can be handed off externally and *separately* superseded
# internally by something else entirely (Request Triage Tool: delivered to the intake team,
# and -- independently -- believed to have evolved into Template Library, see the "Came
# from"/lineage comments below). Delivered was briefly one of Status's own options; it wasn't
# actually mutually exclusive with Deprecated the way Deprecated and Evolved to other tool are
# with EACH OTHER, so it never belonged there (see load_tools/load_goals for the one-time
# migration off of the old Status value).
#
# "Active" (in ADA use) is a THIRD, equally independent fact -- not a Status option either,
# for the same reason Delivered isn't: a tool can be handed off externally (Delivered) AND
# still be the thing ADA itself keeps reaching for (Active) at the same time -- Request Triage
# Tool wasn't that case (it was fully superseded internally), but plenty of delivered tools
# are. A bare checkbox, defaulting True for anything not already tagged retired when this
# column is first backfilled (see load_tools/load_goals) -- retired items default to not-Active
# since that's almost always true already, but nothing stops someone ticking both by hand if
# it's genuinely both. It hides nothing: it only says whether ADA uses the thing now. Only a
# retirement tag takes a development off Gains & Outputs or its "missing a gains row" lists.


def load_tools():
    """Read the tools/AI-skills inventory from tools.xlsx (first sheet, whatever its name).
    Headers are stripped, expected columns are added if missing, and rows without a Name
    are dropped. May raise FileNotFoundError / PermissionError -- callers show a friendly
    message (the file is often open in Excel)."""
    tools_df = pd.read_excel(TOOLS_PATH, sheet_name=0)
    tools_df.columns = [str(c).strip() for c in tools_df.columns]
    # "Superseded by" was this column's name before it was generalized -- migrate anything
    # already written under it rather than silently dropping it.
    if "Why deprecated" not in tools_df.columns and "Superseded by" in tools_df.columns:
        tools_df["Why deprecated"] = tools_df["Superseded by"]
    # "Active" is new -- a sheet that predates it has no column to read at all, so its one-time
    # default has to come from somewhere else: not-Deprecated is the closest existing proxy
    # (see TOOL_STATUS_OPTIONS' own comment on why this isn't just folded into Status).
    if "Active" not in tools_df.columns:
        tools_df["Active"] = tools_df["Status"].astype(str).str.strip() != "Deprecated" \
            if "Status" in tools_df.columns else True
    # "Delivered" used to be one of Status's own options (TOOL_STATUS_OPTIONS used to read
    # ["", "Delivered", "Deprecated"]) -- a sheet written before the split still has it sitting
    # in Status, which is no longer a valid value there (Status is now a pure retirement tag,
    # see TOOL_STATUS_OPTIONS' own comment). One-time migration, same shape as "Active" above:
    # move that fact over to its own column and clear Status, the one old word that no longer
    # has a slot ("Deprecated" needed no migration -- it's still a valid tag as-is).
    if "Delivered" not in tools_df.columns:
        was_delivered = tools_df["Status"].astype(str).str.strip() == "Delivered" \
            if "Status" in tools_df.columns else pd.Series(False, index=tools_df.index)
        tools_df["Delivered"] = was_delivered
        if "Status" in tools_df.columns:
            tools_df.loc[was_delivered, "Status"] = ""
    # A sheet that predates "Available internally" has nothing to read: not available until
    # someone says so, the same reasoning as Delivered's default.
    if "Available internally" not in tools_df.columns:
        tools_df["Available internally"] = False
    for col in TOOLS_COLS:
        if col not in tools_df.columns:
            tools_df[col] = ""
    tools_df = tools_df[TOOLS_COLS]
    # Every TOOLS_COLS entry is free text, never numeric -- but a column that's genuinely
    # blank for EVERY row (e.g. "Why deprecated" before any tool has ever been retired) comes
    # back from pandas as float64 (all NaN), and Streamlit's data_editor hard-errors trying to
    # edit a float64 column through a TextColumn/SelectboxColumn config. Cast up front so a
    # column that starts out all-blank doesn't crash the very first time someone opens the
    # full "All tools" table.
    for col in TOOLS_COLS:
        if col not in ("Active", "Delivered", "Available internally"):
            tools_df[col] = tools_df[col].astype(object).fillna("")
    # "Active"/"Delivered"/"Available internally" are the real booleans here (a CheckboxColumn needs an actual
    # bool to render as a tick, not a text column) -- a blank cell in an existing row (added by
    # hand in Excel, with no value typed) defaults True for Active, same reasoning as a freshly
    # added tool, and False for the other two (silence means nothing's been handed off or
    # made available).
    tools_df["Active"] = tools_df["Active"].fillna(True).astype(bool)
    tools_df["Delivered"] = tools_df["Delivered"].fillna(False).astype(bool)
    tools_df["Available internally"] = tools_df["Available internally"].fillna(False).astype(bool)
    tools_df = tools_df[tools_df["Name"].astype(str).str.strip().replace({"nan": "", "None": ""}) != ""]
    return tools_df.reset_index(drop=True)


def save_tools(edited_df):
    """Overwrite tools.xlsx (single sheet) with the edited inventory, restricted to the
    real columns; rows without a Name are dropped."""
    out = edited_df[[c for c in TOOLS_COLS if c in edited_df.columns]].copy()
    out = out[out["Name"].astype(str).str.strip().replace({"nan": "", "None": ""}) != ""]
    out.to_excel(TOOLS_PATH, sheet_name="Tools", index=False)


def development_name(tool):
    """The name a tools.xlsx row's development goes by in gains.xlsx: the project's for a
    promoted tool, its own Name otherwise."""
    return _clean_text(tool.get(PROMOTED_FROM_COL)) or _clean_text(tool["Name"])


def tagged_project_name(name, tools_df, goals_df):
    """`name`, or the project it was promoted from when `name` is a promoted tool's and not
    itself a project's: what gains.xlsx knows that development as."""
    wanted = _name_variants(name)
    if PROMOTED_FROM_COL not in tools_df.columns or any(
            wanted & _name_variants(p) for p in goals_df["Project"]):
        return name
    for tool, source in zip(tools_df["Name"], tools_df[PROMOTED_FROM_COL]):
        if _clean_text(source) and wanted & _name_variants(tool):
            return _clean_text(source)
    return name


def promoted_pairs(tools_df):
    """[(tool name, project)] for every promoted tool in `tools_df`: the project whose logged
    hours are the tool's too, still listed or since deleted (HOURS_FROM_COL)."""
    if tools_df is None:
        return []
    pairs = [(_clean_text(row["Name"]),
              _clean_text(row.get(PROMOTED_FROM_COL)) or _clean_text(row.get(HOURS_FROM_COL)))
             for _, row in tools_df.iterrows()]
    return [(name, project) for name, project in pairs if project]


def broken_promotions(tools_df, goals_df):
    """(no_project, renamed), each [(tool name, tag)]: promoted tools whose tag names no project
    on the ratings sheet, and promoted tools no longer named after their (still listed) project.
    Only a hand edit in Excel can cause either."""
    projects = set().union(*(_name_variants(p) for p in goals_df["Project"]))
    no_project, renamed = [], []
    for name, source in zip(tools_df["Name"], tools_df[PROMOTED_FROM_COL]):
        name, source = _clean_text(name), _clean_text(source)
        if not source:
            continue
        if not _name_variants(source) & projects:
            no_project.append((name, source))
        elif not _name_variants(name) & _name_variants(source):
            renamed.append((name, source))
    return no_project, renamed


def _tagged(tools_df, project):
    """Which tools.xlsx rows were promoted from special project `project`."""
    wanted = _name_variants(project)
    return pd.Series([bool(_clean_text(s)) and bool(_name_variants(s) & wanted)
                      for s in tools_df[PROMOTED_FROM_COL]], index=tools_df.index, dtype=bool)


def promoted_tool(tools_df, project):
    """The tools.xlsx row promoted from special project `project`, or None."""
    rows = tools_df[_tagged(tools_df, project)]
    return rows.iloc[0] if len(rows) else None


def promote_to_tool(tools_df, project, *, type_of_tool, built_in, use, delivered=False,
                    delivered_to="", active=True, available=False, how_to_get=""):
    """`tools_df` with a tool added for special project row `project`, under the same name and
    tagged with it. Only descriptive text is copied from the project."""
    name = _clean_text(project["Project"])
    row = {
        **dict.fromkeys(TOOLS_COLS, ""), "Name": name, PROMOTED_FROM_COL: name,
        **{col: _clean_text(project.get(col)) for col in ("Description", "Limitations", "Future gain")},
        "Type of tool": type_of_tool, "Built in": built_in, "Use": use,
        "Delivered": bool(delivered), "Delivered to": delivered_to, "Active": bool(active),
        "Available internally": bool(available), "How to get it": how_to_get,
    }
    return pd.concat([tools_df, pd.DataFrame([row])], ignore_index=True)


def follow_project_renames(tools_df, renames):
    """`tools_df` with the tools promoted from each renamed project [(old, new)] given the new
    name, in Name and in the tag. Matched on the tag as it was, so renames can't chain."""
    out = tools_df.copy()
    for old, new in renames:
        out.loc[_tagged(tools_df, old), ["Name", PROMOTED_FROM_COL]] = new
    return out


def follow_tool_renames(edited, tools_df, goals_df, renamed):
    """What renaming tools [(row label, old name, new name)] of `tools_df` changes elsewhere.
    `edited` is the inventory about to be saved. Returns (it with the tags following, the
    project renames [(old, new)], the gains-store renames [(old, new)]).

    A promoted tool's development is its project's, so both take the tool's new name. One whose
    tag names no listed project changes only its own Name: the tag still joins it to its row."""
    out = edited.copy()
    projects = [] if goals_df is None else [_clean_text(p) for p in goals_df["Project"]]
    project_renames, other_renames = [], []
    for label, old, new in renamed:
        tag = _clean_text(tools_df.at[label, PROMOTED_FROM_COL])
        if not tag:
            other_renames.append((old, new))
            continue
        project = next((p for p in projects if _name_variants(p) & _name_variants(tag)), None)
        if project is None:
            continue
        out.loc[_tagged(tools_df, tag).reindex(out.index, fill_value=False),
                PROMOTED_FROM_COL] = new
        if project != new:
            project_renames.append((project, new))
    return out, project_renames, other_renames + project_renames


def release_promoted(tools_df, deleted_projects, goals_df=None):
    """For projects deleted from the ratings sheet: (`tools_df` with the tag moved to
    HOURS_FROM_COL on the tools promoted from them, [(project, tool name)]). Those tools carry
    on by themselves. `goals_df`, the sheet that still lists the projects, passes a project's
    Delivered tick on to its tool, and its "Delivered to" if the tool has none."""
    out, released = tools_df.copy(), []
    for project in deleted_projects:
        tool = promoted_tool(tools_df, project)
        if tool is None:
            continue
        mine = _tagged(tools_df, project)
        out.loc[mine, [PROMOTED_FROM_COL, HOURS_FROM_COL]] = ["", project]
        for _, row in (goals_df.iterrows() if goals_df is not None else ()):
            if row["Delivered"] and _name_variants(row["Project"]) & _name_variants(project):
                out.loc[mine, "Delivered"] = True
                blank = mine & (out["Delivered to"].map(_clean_text) == "")
                out.loc[blank, "Delivered to"] = _clean_text(row["Delivered to"])
        released.append((project, _clean_text(tool["Name"])))
    return out, released


def tool_name_clash(name, tag, projects):
    """Why a tool tagged `tag` can't be called `name`, or None. A tool and a project may share
    a name only when the tool was promoted from that project."""
    wanted, linked = _name_variants(name), _name_variants(_clean_text(tag))
    for project in map(_clean_text, projects):
        if wanted & _name_variants(project) and not linked & _name_variants(project):
            return (f"Not saved: a special project called \"{project}\" already exists. Give the "
                    "tool a different name.")
    return None


def project_name_clash(name, old_name, tools_df):
    """Why a project (called `old_name` until now, "" if new) can't be called `name`, or None.
    A tool of that name is allowed only if it was promoted from this project. A tool tagged
    `name` but called something else is no clash: naming the project so repairs the link. A
    deleted project's name stays taken while a tool keeps its hours (HOURS_FROM_COL): the time
    log couldn't tell the two projects apart."""
    wanted = _name_variants(name)
    links = wanted | (_name_variants(old_name) if _clean_text(old_name) else set())
    for tool, source in zip(tools_df["Name"], tools_df[PROMOTED_FROM_COL]):
        if wanted & _name_variants(tool) and not (
                _clean_text(source) and links & _name_variants(source)):
            return (f"Not saved: a tool called \"{_clean_text(tool)}\" already exists. Give the "
                    "project a different name.")
    for tool, source in zip(tools_df["Name"], tools_df[HOURS_FROM_COL]):
        if _clean_text(source) and wanted & _name_variants(source):
            return (f"Not saved: \"{_clean_text(source)}\" was a special project before, and the "
                    f"tool \"{_clean_text(tool)}\" keeps the hours logged under that name. Give "
                    "the project a different name.")
    return None


def shared_name_problem(tools=(), projects=()):
    """tool_name_clash for each (name, tag) in `tools` and project_name_clash for each (name,
    old name) in `projects`, read against the OTHER sheet. Returns the first message, or None.
    A sheet that can't be read refuses the save, since the names can't be checked; a missing
    one has no names to clash with. Pass only rows being added or renamed."""
    for changes, load, path in ((tools, load_goals, GOALS_PATH), (projects, load_tools, TOOLS_PATH)):
        if not changes:
            continue
        try:
            other = load()
        except FileNotFoundError:
            continue
        except (OSError, ValueError, KeyError, zipfile.BadZipFile):
            return (f"Not saved: couldn't check the name against {path.name}. Close it if it's "
                    "open in Excel (or wait for OneDrive), then save again.")
        for change in changes:
            problem = (tool_name_clash(*change, other["Project"]) if path == GOALS_PATH
                       else project_name_clash(*change, other))
            if problem:
                return problem
    return None


def tool_deletion_problem(tools_df, deleted):
    """Why the rows labelled `deleted` can't be deleted from `tools_df`, or None. A promoted tool
    stays while its project is listed: without it the project would be un-promoted. An extra row
    for the same project can go."""
    tags = tools_df[PROMOTED_FROM_COL].map(_clean_text)
    gone = tags.index.isin(list(deleted))
    kept = set().union(*(_name_variants(t) for t in tags[~gone] if t))
    leaving = {label: tag for label, tag in tags[gone].items()
               if tag and not _name_variants(tag) & kept}
    if not leaving:
        return None
    try:
        projects = set().union(*(_name_variants(p) for p in load_goals()["Project"]))
    except FileNotFoundError:
        return None
    except (OSError, ValueError, KeyError, zipfile.BadZipFile):
        return (f"Not saved: couldn't check the deleted rows against {GOALS_PATH.name}. Close it "
                "if it's open in Excel (or wait for OneDrive), then save again.")
    names = [_clean_text(tools_df.at[label, "Name"]) for label, tag in leaving.items()
             if _name_variants(tag) & projects]
    if not names:
        return None
    return ("Not saved: " + ", ".join(f'"{n}"' for n in names) + " can't be deleted while the "
            "special project it was promoted from is still listed. To retire a tool, set its "
            "Status to Deprecated or Evolved to other tool: it keeps its hours. Turn the table "
            "off to discard the deletion.")


class FilesLockedError(PermissionError):
    """save_all_or_nothing couldn't read or write these `files`, and wrote nothing."""

    def __init__(self, files):
        self.files = files
        super().__init__("Can't write to " + ", ".join(p.name for p in files)
                         + " (open in Excel, or locked by OneDrive).")


class PartialSaveError(Exception):
    """A save failed and these `files` could not be put back as they were. Deliberately not a
    PermissionError: a caller's "nothing was saved" message would be untrue."""

    def __init__(self, files):
        self.files = files
        super().__init__("Save failed part-way, and these files are left changed: "
                         + ", ".join(p.name for p in files)
                         + ". Restore them from OneDrive's version history.")


def save_all_or_nothing(writes):
    """Run each write() of `writes` [(path, write), ...], or none of them: on any exception
    every file is put back byte for byte (one that didn't exist is removed) and the exception
    re-raised. A file that is locked at the start raises FilesLockedError before any write."""
    before, locked = {}, []
    for path, _ in writes:
        try:
            before[path] = path.read_bytes() if path.exists() else None
            if before[path] is not None:
                with open(path, "r+b"):
                    pass
        except PermissionError:
            locked.append(path)
    if locked:
        raise FilesLockedError(locked)
    try:
        for _, write in writes:
            write()
    except BaseException as exc:
        left_changed = []
        for path, content in before.items():
            try:
                if content is None:
                    path.unlink(missing_ok=True)
                elif not path.exists() or path.read_bytes() != content:
                    path.write_bytes(content)
            except OSError:
                left_changed.append(path)
        if left_changed:
            raise PartialSaveError(left_changed) from exc
        raise


def _renamer(renames):
    """value -> its new name under renames [(old, new)], or the value unchanged. One pass, so
    renames can't chain."""
    new_for = {v: str(new).strip() for old, new in renames
               if str(old).strip() and str(new).strip() for v in _name_variants(old)}

    def rename(value):
        if not str(value).strip():
            return value
        return next((new_for[v] for v in _name_variants(value) if v in new_for), value)

    return rename


def _retag_csv(path, renamers):
    """The (path, write) that renames the tags in {column: renamer}, or None if nothing in the
    file changes. Every other cell is written back as the text it was read as."""
    if not path.exists():
        return None
    raw = pd.read_csv(path, sep=";", encoding="utf-8-sig", dtype=str, keep_default_na=False)
    changed = False
    for col, rename in renamers.items():
        if col in raw.columns:
            renamed = raw[col].map(rename)
            changed = changed or not renamed.equals(raw[col])
            raw[col] = renamed
    if not changed:
        return None
    return path, lambda: raw.to_csv(path, sep=";", index=False, encoding="utf-8-sig")


def _retag_push_record(renamers):
    """_retag_csv for time_log_sent.json. Two rows of a week that end up with the same five
    tags are added together."""
    data = read_json_store(PUSH_RECORD_PATH)
    changed = False
    for week, rows in data.items():
        merged, others = {}, []
        for row in rows if isinstance(rows, list) else []:
            if not isinstance(row, dict):
                others.append(row)
                continue
            new = {**row, **{k: rename(row[k]) for k, rename in renamers.items() if k in row}}
            changed = changed or new != row
            key = _push_key(new.get(k) for k in ROLLUP_KEYS)
            if key in merged:
                for figure in ("tracked_min", "logged_min"):
                    a, b = merged[key].get(figure), new.get(figure)
                    new[figure] = None if a is None or b is None else a + b
            merged[key] = new
        if isinstance(rows, list):
            data[week] = [*merged.values(), *others]
    if not changed:
        return None
    return PUSH_RECORD_PATH, lambda: write_json_store(PUSH_RECORD_PATH, data)


def _retag_custom_tags(renamers):
    """_retag_csv for the dropdown tags in custom_tags.json."""
    data = read_json_store(CUSTOM_TAGS_PATH)
    changed = False
    for kind, rename in renamers.items():
        old = data.get(kind)
        if isinstance(old, list):
            new = list(dict.fromkeys(map(rename, old)))
            changed = changed or new != old
            data[kind] = new
    if not changed:
        return None
    return CUSTOM_TAGS_PATH, lambda: write_json_store(CUSTOM_TAGS_PATH, data)


def time_tag_rename_writes(project_renames=(), tool_renames=()):
    """The [(path, write)] for save_all_or_nothing that carry renames [(old, new)] into every
    store that tags time by name: the time log, the tracker entries, the planner, the sent
    record and the dropdown tags. Only files that change are listed. One that can't be read
    raises FilesLockedError."""
    if not project_renames and not tool_renames:
        return []
    project, tool = _renamer(project_renames), _renamer(tool_renames)
    fields = {"special_project": project, "tool": tool}
    stores = [
        (TIMELOG_PATH, lambda: _retag_csv(
            TIMELOG_PATH, {"Special project name": project, "Tool/AI name": tool})),
        (TIME_ENTRIES_PATH, lambda: _retag_csv(TIME_ENTRIES_PATH, fields)),
        (PLANNER_PATH, lambda: _retag_csv(PLANNER_PATH, fields)),
        (PUSH_RECORD_PATH, lambda: _retag_push_record(fields)),
        (CUSTOM_TAGS_PATH, lambda: _retag_custom_tags(
            {"special_projects": project, "tools": tool})),
    ]
    writes = []
    for path, plan in stores:
        try:
            write = plan()
        except (OSError, ValueError) as exc:
            raise FilesLockedError([path]) from exc
        if write:
            writes.append(write)
    return writes


def evolved_successors(data, name):
    """Names of the developments that replaced `name`, from load_expected_gains' Reuse
    lineage. Empty unless `name` is retired: otherwise it only led to them."""
    wanted = _name_variants(name)
    names_by_id = dict(zip(data["developments"]["ID"], data["developments"]["Project"]))
    found = [
        str(names_by_id.get(dev_id, dev_id))
        for dev_id, relations in zip(data["reuse"]["ID"], data["reuse"]["came_from_relations"])
        for parent, relation in relations.items()
        # A parent is recorded either by name or by its workbook ID ("T06").
        if relation == LINEAGE_REPLACED and _norm_name(names_by_id.get(parent, parent)) in wanted
    ]
    return list(dict.fromkeys(found))


def retired_tool_lineage(tools_df, data=None):
    """{retired tool name: {"status", "tool", "project"}} for the two hours charts, which count
    a retired tool's time under whatever took over. "tool" is the active tool it evolved into
    and "project" the Special Project, each None when there is none. `data` is
    load_expected_gains' result; without it (workbook locked) nothing has a successor. A
    successor that is itself retired is followed on to its own. A retired tool sharing its name
    with an active one is left out: the log can't tell them apart, so the active one keeps the
    time."""
    names = tools_df["Name"].astype(str).str.strip()
    statuses = tools_df["Status"].astype(str).str.strip()

    def match(name, pool):
        wanted = _name_variants(name)
        return next((p for p in pool if wanted & _name_variants(p)), None)

    active = [n for n, s in zip(names, statuses) if n and s not in TOOL_STATUS_OPTIONS[1:]]
    retired = {n: s for n, s in zip(names, statuses)
               if n and s in TOOL_STATUS_OPTIONS[1:] and not match(n, active)}
    projects = []
    if data:
        developments = data["developments"]
        projects = developments.loc[developments["Category"] == "Special Project",
                                    "Project"].astype(str).tolist()

    lineage = {}
    for name, status in retired.items():
        entry = {"status": status, "tool": None, "project": None}
        queue, seen = [name], {name}
        while queue and data:
            for successor in evolved_successors(data, queue.pop(0)):
                entry["tool"] = entry["tool"] or match(successor, active)
                entry["project"] = entry["project"] or match(successor, projects)
                onward = match(successor, retired)
                if onward and onward not in seen:
                    seen.add(onward)
                    queue.append(onward)
        lineage[name] = entry
    return lineage


def parse_tool_steps(text):
    """A tool's "Steps" cell -> a list of [Step, How, AI involved?] rows for display, padding
    short rows and ignoring blank lines. A heading line pasted along with the table is dropped,
    since the display supplies its own. See TOOL_STEPS_COLUMNS for the delimiter rules."""
    text = "" if text is None else str(text).strip()
    if not text or text.lower() == "nan":
        return []
    rows = []
    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue
        delim = "\t" if "\t" in line else "|"
        cells = [c.strip() for c in line.split(delim)]
        cells = (cells + ["", "", ""])[:3]
        rows.append(cells)
    if rows and rows[0][0].lower() == "step" and rows[0][2].lower().startswith("ai"):
        rows = rows[1:]
    return rows


# --- Special Projects & Tools: expected gains -------------------------------------------
# gains.xlsx is the live, DASHBOARD-OWNED store: plain sheets, a header on row 1, no formulas,
# no charts -- so this module can rewrite it the same way it rewrites the ratings sheet or
# tools.xlsx, and the Gains page can offer real editors instead of "go and edit Excel".
#
# It is seeded once, automatically, from SEED_GAINS_PATH below -- the hand-built
# SpecialProjects_Tools_expected_gains_v5.xlsx this page read directly until now. That
# workbook could never be written from here: it carries 4 real Excel charts, formula-linked
# Summary/Reuse/Gains sheets and conditional formatting, and openpyxl drops the charts and
# blanks every cached formula value on save -- which would leave pandas reading None out of
# every formula cell. It stays on disk, untouched, as the archived original; nothing reads it
# again once gains.xlsx exists.
GAINS_PATH = DATA_DIR / "gains.xlsx"
SEED_GAINS_PATH = DATA_DIR / "SpecialProjects_Tools_expected_gains_v5.xlsx"
# Kept as the old name so existing callers (kpi_cache's mtime key) keep working; it now points
# at the live file, not the seed.
EXPECTED_GAINS_PATH = GAINS_PATH

# The SEED workbook has a title row and a note row above the real header on every sheet (the
# hand-built formatting that makes it readable as an Excel file also makes pandas's default
# header guess wrong on all of them) -- each sheet's real header lands on raw row 3
# (0-indexed). gains.xlsx has none of that: header on row 0, data straight after.
_SEED_HEADER_ROW = 3

# The sheets gains.xlsx holds, and the columns each one owns. Derived numbers the seed
# workbook computed with formulas ("Gain types (n)", "Reuse level", the Summary sheet) are
# deliberately NOT stored: this page computes all of them on every load, and a stored copy
# could only ever drift from the lists it is supposed to be counting. The two count columns
# that DO survive are the ones that aren't purely derived -- "Came from (n)" carries a typed
# count for the handful of rows that record a number without listing the ids, and "User
# projects served (n)" carries the literal text "Constant use".
GAINS_SHEETS = ("Overview", "Gains", "Reuse", "Value", "Notes")
GAINS_OVERVIEW_COLS = [
    "ID", "Category", "Goal", "Project", "Status", "Output level", "Expected gains",
    "Internal users", "External users", "Facility use / collaboration",
    "Collaboration level",
    "Publication potential", "Market-equivalent value", "Use pattern",
    "ADA or Project organization only",
]
GAINS_REUSE_COLS = [
    "ID", "Development / tool", "Came from (n)", "Came from: user projects",
    "User projects served (n)", "User projects served: list",
]
GAINS_VALUE_COLS = ["ID", "Project", "Audience", "Value basis", "Unit price (€)", "Unit"]
# The 5 x/blank audience-and-output columns of the Overview sheet, as one list rather than the
# same literal retyped in each place that needs it (load_expected_gains parses them to bool,
# kpi_charts.fig_audience_outputs draws one row per flag, the Gains page counts how many
# developments carry none of them). They are a SUBSET of GAINS_OVERVIEW_COLS above, not a
# separate set of columns -- adding a flag means adding it to both.
GAIN_AUDIENCE_FLAGS = [
    "Internal users", "External users", "Facility use / collaboration",
    "Publication potential", "Market-equivalent value",
]
# The "ADA or Project organization only" flag -- a 6th x/blank Overview column, same shape as
# the 5 above, but kept OUT of GAIN_AUDIENCE_FLAGS on purpose: it's drawn as
# fig_audience_outputs' own pinned first row (an independent audience dimension the 5 flags
# above never ask about: not "is there a user" but "is this for ADA/personal use or the
# project's own organization, rather than for anyone it would call a user at all"), not folded
# into the has-any-flag / "nowhere" split audience_coverage computes from the 5. Used to be
# computed from "Output level" (Internal ADA / Internal Worker) rather than its own tickable
# column -- GAIN_ADA_OUTPUT_LEVELS below is kept only as the one-time migration default for a
# workbook that predates this column (see the ensure-column helper in
# load_gains_sheets/load_expected_gains); once the column exists, Output level and this flag
# are independent facts, and ticking one no longer touches the other.
GAIN_ADA_FLAG_COL = "ADA or Project organization only"
GAIN_ADA_OUTPUT_LEVELS = frozenset({"Internal ADA", "Internal Worker"})

# A graded collaboration tag -- specifically, how a development's WORK WAS SPLIT WITHIN THE
# ADA TEAM (your own share vs. a colleague's), never about an external facility or
# collaborator. That is the opposite axis from the "Facility use / collaboration" boolean just
# above (GAIN_AUDIENCE_FLAGS): that flag asks WHETHER an outside facility/collaboration
# benefited at all; this one asks how an ADA teammate's own effort compared to yours, on an
# already-internal piece of work. The two are independent and can both be true at once (an
# externally-facing project that was ALSO mostly built by a colleague). Blank is the default
# ("mostly mine" -- your own work), same fixed-vocabulary-with-a-blank-default shape as
# TOOL_STATUS_OPTIONS, not a pick-or-type field like "Output level" -- there is no reason to
# ever add a 4th grade here. "Minor contribution from me" is worded deliberately -- the "from
# me" is load-bearing, not decoration: an earlier wording ("Minor contribution") read as
# ambiguous about WHOSE contribution was minor (the project's overall contribution to ADA? an
# external collaborator's?), when it always meant "my own involvement was short, an ADA
# teammate did most of this" -- the opposite end of the scale from "Collaborative", not a
# synonym for it. Edited from two places: render_reuse_editor's per-development form (Special
# Projects/Tools cards) and render_audience_editor's batch grid (Gains & Outputs page) -- see
# kpi_gains_editor.py. Also surfaced read-only on the Special Projects card, the "Goals at a
# glance" bubble chart (opacity, a 3-tier gradient -- see fig_goals_at_a_glance), and the
# "By type, field & collaboration" breakdown section -- see collaboration_level_by_name below for the by-name
# join all three read through.
GAIN_COLLAB_COL = "Collaboration level"
GAIN_COLLAB_LEVELS = ["", "Collaborative", "Minor contribution from me"]

# The Gains sheet groups its gain columns under merged headers (row 2, not read as data since
# the header row is 3) -- GAIN_GROUPS is the dashboard's own record of that grouping (hardcoded
# since openpyxl would be needed to recover merged-cell labels, and the grouping is a thematic
# call, not something read off the sheet). Order matters: it drives the display order of
# gain_summary via GAIN_GROUP_ORDER (kpi_charts.py), built from this dict's value order.
#
# The actual set of gain COLUMNS is read fresh from the workbook on every load (see
# load_expected_gains's `gain_columns`/`gain_groups` below) -- whatever sits between "Project"
# and "Gain types (n)" on the Gains sheet, not a fixed list of 10 -- so this dict only needs to
# cover every NAME that's ever been a column header, known or not-yet-added, and never has to
# be "complete" in the sense of matching column count. A column whose header isn't a key here
# at load time falls back to GAIN_FALLBACK_GROUP (and is surfaced in the page's Data health
# section) rather than crashing or silently mis-grouping.
#
# "Training & capability building" used to be one conflated column. It was narrowed to
# "User capacitation" (giving users a tool that lets them work independently) rather than
# split in two -- teaching/catalogue work is already carried by "Cataloguing & outreach" and
# "New users / projects reached". The old combined name is KEPT mapped to Capability so an
# older copy of the workbook still groups correctly, and a separate "Training" (outreach that
# reaches NEW people) is recognized ahead of time should one ever be added as its own column.
GAIN_GROUPS = {
    "Faster project completion": "Efficiency",
    "Project Management": "Efficiency",
    "Internal management": "Efficiency",  # the column's old name, before its rename -- kept
    # so an older copy of the workbook still groups correctly, same reason "Training &
    # capability building" stays below after ITS own split/rename.
    "Training & capability building": "Capability",  # the column's old name; kept so an
    # older copy of the workbook still groups correctly.
    "User capacitation": "Capability",   # the live column: handing users a tool/dashboard that
    # lets them work independently -- deliberately narrower than the old name it replaces.
    "AI skills (Bigorna Project)": "Capability",
    "Pioneering development": "Innovation & visibility",
    "Flagship project": "Innovation & visibility",
    "Scientific publication": "Innovation & visibility",
    "New users / projects reached": "Reach & relationships",
    "Training": "Reach & relationships",   # not a column on today's Gains sheet -- recognized
    # ahead of time so adding one (teaching/outreach that reaches NEW people, as opposed to
    # "User capacitation" above) groups correctly the moment it appears, with no code change.
    "Cataloguing & outreach": "Reach & relationships",
    "Collaboration with other facilities": "Reach & relationships",
}

# Where an unrecognized gain column (a header not in GAIN_GROUPS above) lands, so a newly
# added column the dashboard doesn't know about yet still renders somewhere sensible
# instead of crashing. Also reported by name in the page's Data health section ("gain not assigned to a
# group yet") so the gap stays visible rather than silently absorbed.
GAIN_FALLBACK_GROUP = "Capability"

# Genuine spelling/naming differences between this workbook and tools.xlsx/the ratings sheet
# for the exact same thing (verified by hand, not a typo to "fix") -- without this, a plain
# name match would call both sides "unmatched". Keyed by the gains workbook's spelling,
# normalized (stripped + lowercased); _NAME_ALIASES_REV below is the other direction.
# Empty in this demo: its data is generated in one pass (generate_demo_data.py), so every
# file already spells every development the same way and there is nothing to reconcile. A
# real tracker grows the opposite way -- a tool typed into tools.xlsx one day and into the
# gains workbook another, or a rename finished in one file and not yet in the next -- and
# each such pair goes here as {gains-workbook spelling: other file's spelling}, normalized
# (stripped + lowercased). Without the entry a plain name match reports BOTH sides as
# unmatched and the development drops to the Status-column fallback (see _decide_state).
NAME_ALIASES = {
    # "snippet library (templates)": "snippet libary",
}
_NAME_ALIASES_REV = {v: k for k, v in NAME_ALIASES.items()}

# Status strings (Excel fallback) that count as "already delivering its gains" -- split by
# which of the two non-Potential states they map to (see _decide_state's fallback branch).
_FALLBACK_DELIVERED_STATUSES = {"completed"}
_FALLBACK_IN_USE_STATUSES = {"in use", "in use/in development"}

# An entry in a Reuse-sheet "Came from" cell either names a real user project (GEN_014,
# PROT_005, ...) or it names something that ITSELF has gains tracked here -- lineage, not
# reuse of a user's own work. The latter can be written as this workbook's own development
# ID (SP01, T04, ...) or, now, as a plain name matching a live tool/Special Project that has
# no row in this workbook at all yet (see _classify_lineage_token) -- either way it must never
# be counted as a "built out of real user projects" number.
# This demo's fake project tags are deliberately a different shape from the private
# original's (no DNA_/STAT_-style codes -- see generate_demo_data.py's module docstring),
# so the pattern below matches THIS repo's own tag convention: 3-6 letters, underscore,
# a 3-digit number (GEN_014, PROT_005, STRUCT_002, ...) -- swap it for your own tracker's
# tag shape if you adapt this dashboard.
_USER_PROJECT_ID_RE = re.compile(r"^[A-Z]{2,6}_\d{3}$", re.IGNORECASE)
_DEVELOPMENT_ID_RE = re.compile(r"^(SP\d+|T\d+)$", re.IGNORECASE)


def _norm_name(name):
    return str(name).strip().lower()


def _clean_text(value):
    """A free-text cell (e.g. "Delivered to") -> its trimmed text, or "" for anything blank --
    NaN, None, or the literal string "nan" pandas reads a genuinely empty Excel cell as."""
    text = "" if pd.isna(value) else str(value).strip()
    return "" if text.lower() in ("", "nan", "none") else text


def _name_variants(name):
    """A name plus its known alias (if any), normalized -- the set of spellings that should
    all be treated as "the same development" when matching across files."""
    norm = _norm_name(name)
    variants = {norm}
    if norm in NAME_ALIASES:
        variants.add(NAME_ALIASES[norm])
    if norm in _NAME_ALIASES_REV:
        variants.add(_NAME_ALIASES_REV[norm])
    return variants


# Every non-blank TOOL_STATUS_OPTIONS word, normalized -- "retired" for _decide_state's in_use
# check and _parent_live_facts' retirement text, so a third tag added later only needs updating
# in one place (TOOL_STATUS_OPTIONS itself).
_RETIREMENT_TAGS = {_norm_name(s) for s in TOOL_STATUS_OPTIONS if s}
# Same set, in the sheet's own display case -- for the Data Health exemption checks below,
# which compare against the raw (un-normalized) Status cell text.
_RETIREMENT_TAGS_DISPLAY = {s for s in TOOL_STATUS_OPTIONS if s}


def _parse_count_or_constant(value):
    """A Reuse-sheet "(n)" cell: a number, blank, or the literal text "Constant use" (tools
    used daily/by everyone were never meaningfully "n projects served"). Returns
    (count_or_None, is_constant_use)."""
    if pd.isna(value):
        return None, False
    text = str(value).strip()
    if text.lower() == "constant use":
        return None, True
    try:
        return int(float(text)), False
    except ValueError:
        return None, False


def _parse_id_list(value):
    """A comma-separated cell (e.g. "GEN_014, PROT_005, CRC_030") -> a real Python list of
    raw tokens, so callers don't all re-split the same string. What each token MEANS (a user
    project, another development, a bare name) is for _classify_lineage_token to decide --
    this just un-joins the cell."""
    if pd.isna(value):
        return []
    return [part.strip() for part in str(value).split(",") if part.strip()]


# What happened to the older one, worked out from whether it is retired -- never typed. A
# retired parent was replaced by what grew out of it (Request Triage Tool -> Template
# Library); any other carries on and led to it (QC Dashboard -> Dataset Browser).
LINEAGE_REPLACED, LINEAGE_LED_TO = "replaced", "led to"
# Cells written while this was a choice may still carry one of these in brackets, e.g.
# "SP01 (output)". It is read past and plays no part.
_OLD_RELATION_WORDS = {
    "evolved", "evolution", "evolved into", "evolved from", "replaced", "output", "output of",
    "adaptation", "adapted", "adapted from", "instance", "spin-off", "spinoff", "branch",
}
_LINEAGE_BRACKET_RE = re.compile(r"^(?P<token>.*?)\s*\((?P<relation>[^()]*)\)\s*$")


def strip_lineage_relation(token):
    """'SP01 (output)' -> 'SP01'.

    Only a bracket whose contents are one of the old relation words is dropped. Several real
    developments can carry brackets in their own names -- "Snippet Library (templates)",
    "QC Dashboard (per-run)" -- and stripping those would quietly break the name
    match that resolves them to a node, so anything else is left on the token."""
    text = str(token or "").strip()
    match = _LINEAGE_BRACKET_RE.match(text)
    if match and match.group("relation").strip().lower() in _OLD_RELATION_WORDS:
        return match.group("token").strip()
    return text


def _classify_lineage_token(token, valid_ids, live_name_lookup):
    """One raw token from a "Came from" cell -> (kind, key, label).

    `kind` is "project" (an id matching _USER_PROJECT_ID_RE -- counts toward came_from_n) or
    "development" (anything else: this workbook's own SP../T.. ids, OR a free-text name that
    matches a live tool/Special Project which may not even have a row in this workbook yet,
    e.g. "variant-highlighter-skill" naming a tool that's only in tools_df). `key` is the
    identity used to index led_to (a development ID as written, or the token's normalized
    name) and `label` is what to show a person (resolved to the live table's own spelling
    for a name match, otherwise the token/ID as given).

    `valid_ids` restricts the ID-pattern branch to IDs this workbook actually has (SP01,
    T04, ...) -- a stray "SP99" that doesn't exist falls through to the name-match / bare-text
    branch instead of silently being treated as a real development. `live_name_lookup` maps
    every normalized name variant seen in tools_df/goals_df to that source's own display
    name (built once by the caller, not per token)."""
    token = strip_lineage_relation(token)
    if _USER_PROJECT_ID_RE.match(token):
        return "project", token.upper(), token.upper()
    upper = token.upper()
    if _DEVELOPMENT_ID_RE.match(upper) and upper in valid_ids:
        return "development", upper, upper
    norm = _norm_name(token)
    if norm in live_name_lookup:
        return "development", norm, live_name_lookup[norm]
    # Unrecognized text: still "not a user project", so it never counts toward came_from_n,
    # but it won't resolve to anything in led_to either (nothing named it as a live match).
    return "development", norm, token


def _is_parent(dev_id, project_name, led_to_by_name):
    """True if some OTHER development's "Came from" names this one -- by this workbook's own
    ID, or by any of this development's own live-name variants (a Came from cell can name a
    parent either way, see _classify_lineage_token). On its own this is sufficient for "In
    use" (criterion 2): the thing it spawned is proof it's being used, even with zero user
    projects served directly (e.g. a platform, once a tool built on it names it)."""
    if led_to_by_name.get(dev_id):
        return True
    return any(led_to_by_name.get(v) for v in _name_variants(project_name))


def _ensure_ada_flag_column(overview):
    """Add GAIN_ADA_FLAG_COL to an Overview DataFrame that predates it, seeded from the old
    Output-level-based rule (GAIN_ADA_OUTPUT_LEVELS) so a workbook that has never seen this
    column doesn't silently lose every development that used to read as "ADA or Project
    organization only" the moment this code ships. A ONE-TIME default only -- once the column
    exists (even all-blank, if someone unticks everything), it's left exactly as found; this
    never overwrites a real tick with the Output-level guess."""
    if GAIN_ADA_FLAG_COL not in overview.columns:
        is_ada = overview.get("Output level", "").astype(str).str.strip().isin(GAIN_ADA_OUTPUT_LEVELS)
        overview[GAIN_ADA_FLAG_COL] = ["x" if v else "" for v in is_ada]
    return overview


def _ensure_collaboration_column(overview):
    """Add GAIN_COLLAB_COL to an Overview DataFrame that predates it -- a ONE-TIME column add,
    seeded blank (= "mostly mine" -- your own work, the default) for every existing row.
    Unlike _ensure_ada_flag_column, there is no prior signal to derive a real default from --
    "Facility use / collaboration" is a yes/no flag asking whether an EXTERNAL facility or
    collaborator was involved at all, a different question from how an ADA TEAMMATE's effort
    compared to yours on the work, so nothing here is read from it. Once the column exists
    (even all-blank) it's left exactly as found."""
    if GAIN_COLLAB_COL not in overview.columns:
        overview[GAIN_COLLAB_COL] = ""
    return overview


def collaboration_level_by_name(overview):
    """{every known name variant (_name_variants): "Collaboration level"} for every
    development with its own row in the gains store's raw Overview sheet -- how that
    development's work was split WITHIN THE ADA TEAM (your own share vs. an ADA teammate's),
    never about an external facility/collaborator (that's the separate "Facility use /
    collaboration" boolean). The SAME by-name matching kge._dev_row already does per card, done
    once for the WHOLE sheet so a page can look up its own project names without re-resolving
    aliases itself on every call.

    Deliberately built from the raw Overview sheet (as load_gains_sheets, or kcache's cached
    wrapper around it, already return it) rather than load_expected_gains's much heavier
    `developments` frame (state decisions, lineage resolution, joins against tools.xlsx/
    goals_df) -- a card/chart that only wants this one column shouldn't pay for all of that.

    A name with no row in the sheet at all simply has no entry here -- collaboration_level_for
    then returns "", same as render_reuse_editor already shows nothing for the identical
    situation (no gains-store row yet) rather than erroring."""
    out = {}
    for _, row in overview.iterrows():
        level = _clean_text(row.get(GAIN_COLLAB_COL, ""))
        for variant in _name_variants(row["Project"]):
            out[variant] = level
    return out


def collaboration_level_for(name, lookup):
    """One name's "Collaboration level" out of collaboration_level_by_name's lookup dict, or
    "" if this name -- under any of its own known spellings -- has no row in the gains store."""
    for variant in _name_variants(name):
        if variant in lookup:
            return lookup[variant]
    return ""


def _read_gains_sheet(sheet_name, valid_ids):
    """Read one sub-sheet of the live gains.xlsx, then keep only rows whose ID is a real
    development ID from Overview -- a cheap guard against a stray row typed under the data,
    and the one place a sheet that has drifted out of step with Overview gets pruned."""
    df = pd.read_excel(GAINS_PATH, sheet_name=sheet_name)
    df = df[df["ID"].isin(valid_ids)].reset_index(drop=True)
    return df


def _seed_gains_workbook():
    """Build gains.xlsx once, from the hand-made SpecialProjects_Tools_expected_gains_v5.xlsx.

    Reads the seed through pandas (its formula cells come back as the values Excel last
    cached, which is exactly what this page was already reading) and writes them out flat:
    header on row 0, one sheet per GAINS_SHEETS entry, no formulas and no charts, so every
    later write is a plain DataFrame.to_excel. The seed is never touched, and never read
    again once this has run.

    Columns the seed computed with formulas and this page recomputes anyway ("Gain types
    (n)", "Reuse level (served)", the whole Summary sheet) are dropped here rather than
    frozen into the new file -- see GAINS_SHEETS' comment. The Gains sheet's own gain columns
    are copied as-found, whatever they happen to be: that set is read fresh on every load and
    must stay free to change.
    """
    overview = pd.read_excel(SEED_GAINS_PATH, sheet_name="Overview", header=_SEED_HEADER_ROW)
    overview.columns = [str(c).strip() for c in overview.columns]
    overview = overview[overview["ID"].astype(str).str.strip().str.match(r"^(SP|T)\d+$", na=False)]
    valid_ids = set(overview["ID"])

    def seed_sheet(name):
        df = pd.read_excel(SEED_GAINS_PATH, sheet_name=name, header=_SEED_HEADER_ROW)
        df.columns = [str(c).strip() for c in df.columns]
        return df[df["ID"].isin(valid_ids)].reset_index(drop=True)

    gains = seed_sheet("Gains")
    gain_cols = [c for c in gains.columns
                 if c not in ("ID", "Project", "Gain types (n)") and not c.startswith("Unnamed")]
    reuse, value = seed_sheet("Reuse"), seed_sheet("Value")
    notes_raw = pd.read_excel(SEED_GAINS_PATH, sheet_name="Notes", header=None)
    notes = [str(v).strip() for v in notes_raw.iloc[1:, 0] if pd.notna(v) and str(v).strip()]

    sheets = {
        "Overview": overview[[c for c in GAINS_OVERVIEW_COLS if c in overview.columns]],
        "Gains": gains[["ID", "Project"] + gain_cols],
        "Reuse": reuse[[c for c in GAINS_REUSE_COLS if c in reuse.columns]],
        "Value": value[[c for c in GAINS_VALUE_COLS if c in value.columns]],
        "Notes": pd.DataFrame({"Note": notes}),
    }
    _write_gains_sheets(sheets)
    return sheets


def _write_gains_sheets(sheets):
    """Write every sheet of gains.xlsx in one pass. Always all of them, never one in place:
    the sheets cross-reference each other by ID, and a part-written file would leave the page
    reading a Gains row for a development Overview no longer lists. Writing the lot keeps the
    file valid at every point a reader could see it.

    May raise PermissionError -- callers show the usual "it's open in Excel" message."""
    with pd.ExcelWriter(GAINS_PATH, engine="openpyxl") as writer:
        for name in GAINS_SHEETS:
            df = sheets.get(name)
            if df is None:
                continue
            df.to_excel(writer, sheet_name=name, index=False)


def load_gains_sheets():
    """The raw sheets of gains.xlsx as DataFrames, keyed by sheet name -- what the EDITORS
    read and write back. Seeds the file from the archived v5 workbook the first time.

    Deliberately raw: no state decided, no names resolved, no derived counts. load_expected_gains
    below is the one that folds in live Special Projects/Tools status for DISPLAY; an editor
    saving a row must not write any of that back into the store."""
    if not GAINS_PATH.exists():
        return _seed_gains_workbook()
    sheets = pd.read_excel(GAINS_PATH, sheet_name=None)
    for df in sheets.values():
        df.columns = [str(c).strip() for c in df.columns]
    if "Overview" in sheets:
        sheets["Overview"] = _ensure_ada_flag_column(sheets["Overview"])
        sheets["Overview"] = _ensure_collaboration_column(sheets["Overview"])
    return sheets


def save_gains_sheets(sheets):
    """Write the gains store back, re-syncing the name columns first.

    Overview owns each development's name; the Gains/Reuse/Value sheets each carry a copy for
    readability (the seed workbook had them as `=Overview!D5` formulas, which is exactly the
    same thing done with less ceremony). Rewriting them from Overview on every save is what
    stops a rename in one place leaving three sheets labelled with the old name."""
    sheets = {name: df.copy() for name, df in sheets.items()}
    overview = sheets.get("Overview")
    if overview is not None:
        name_by_id = dict(zip(overview["ID"], overview["Project"]))
        for sheet_name, col in (("Gains", "Project"), ("Reuse", "Development / tool"),
                                 ("Value", "Project")):
            df = sheets.get(sheet_name)
            if df is not None and len(df):
                df[col] = [name_by_id.get(i, n) for i, n in zip(df["ID"], df.get(col, df["ID"]))]
    _write_gains_sheets(sheets)


def next_development_id(overview, category):
    """The next free SP../T.. id for a new development, numbered within its own series so the
    ids stay meaningful (SP = Special Project, T = Tool). Counts from the highest existing
    number rather than the row count, so deleting a row never hands the next one a duplicate."""
    prefix = "SP" if category == "Special Project" else "T"
    used = [
        int(m.group(1))
        for m in (re.match(rf"^{prefix}(\d+)$", str(i).strip(), re.IGNORECASE)
                  for i in overview["ID"])
        if m
    ]
    return f"{prefix}{max(used, default=0) + 1:02d}"


def _decide_state(category, project_name, status, goals_by_name, tools_by_name,
                   served_ids, is_parent, tools_delivered_by_name=None, promoted=False,
                   goals_delivered_by_name=None):
    """The core Delivered / In use / Potential call for one development -- a pure function of
    plain values (no DataFrame access), so every branch is directly unit-testable.

    Delivered comes from one of three places, no priority between them (whichever branch
    matches first just decides `match_source`):
      - a Special Project's own Completed date (`goals_by_name[name]` is `_finished`), or its
        own Delivered tick (`goals_delivered_by_name`) -- ticked but not finished it is also
        still being developed, see _still_developing;
      - a Tool's own independent Delivered flag being True (`tools_delivered_by_name` --
        tools.xlsx's "Delivered" column, see TOOL_STATUS_OPTIONS) -- handed off to someone
        OUTSIDE this workflow. Who, is recorded in tools.xlsx's separate "Delivered to" column,
        which plays no part in this decision at all: it's an always-editable record, never a
        gate: a tool can be delivered externally while this function still calls it "In use"
        internally (Status tag blank, or a retirement tag that's merely being overridden by
        `served_ids`/`is_parent` below) -- or, same idea the other way, a Tool's Status can be
        "Deprecated"/"Evolved to other tool" (retired internally) while its independent
        Delivered flag is still True, from a real external delivery;
      - as a fallback with no live match at all, the workbook's own Status column reading
        "Completed".

    `promoted` is a Special Project that is also a tool (PROMOTED_FROM_COL), whatever Category
    its row has. Both lookups then find it under the project's name: the tool is the live
    record, so it is Delivered if the tool is ticked Delivered OR the project is finished or
    ticked Delivered,
    else In use while the tool has no retirement tag. With its project gone from the ratings
    sheet the tool decides alone, and the workbook's Status column plays no part.

    In use is Delivered's weaker sibling -- demonstrably being used, but not (yet) finished/
    delivered -- and ANY of these is enough on its own, independent of how the base status
    below was decided:
      1. `served_ids` is non-empty (it serves at least one real user project), or
      2. `is_parent` is True (some OTHER development names this one as where it came from --
         itself proof of use, with no served project required), or
      3. it's matched as a Tool whose live Status isn't a retirement tag (this is independent
         of Delivered -- a Tool can be both: its own Delivered flag True AND its Status still
         blank, which wins outright via the return below).
    Live dashboard data wins the BASE status when it's available and matches by name; the
    Excel's own Status column is only a fallback for the base -- the workbook's Notes sheet
    says those statuses were filled in as a blanket guess ("Tools = In use, Special Projects
    = In development"), not verified per row. Criteria 1/2 above can still elevate that
    fallback-decided base from Potential to In use.

    Returns (state, match_source) -- match_source ("ratings"/"tools"/"status") names which
    live table decided the BASE status, same meaning as before the 3-state split."""
    variants = _name_variants(project_name)
    delivered = False
    in_use = False
    match_source = "status"

    if promoted:
        match_source = "tools"
        for v in variants:
            if v in (tools_by_name or {}):
                delivered = bool((tools_delivered_by_name or {}).get(v, False))
                in_use = tools_by_name[v] not in _RETIREMENT_TAGS
                break
        delivered = delivered or any((goals_by_name or {}).get(v)
                                     or (goals_delivered_by_name or {}).get(v) for v in variants)
    elif category == "Special Project" and goals_by_name is not None:
        for v in variants:
            if v in goals_by_name:
                delivered = bool(goals_by_name[v]
                                 or (goals_delivered_by_name or {}).get(v))
                match_source = "ratings"
                break

    if match_source == "status" and category == "Tools" and tools_by_name is not None:
        for v in variants:
            if v in tools_by_name:
                tool_status = tools_by_name[v]
                if tools_delivered_by_name:
                    delivered = bool(tools_delivered_by_name.get(v, False))
                in_use = tool_status not in _RETIREMENT_TAGS
                match_source = "tools"
                break

    if match_source == "status":
        norm_status = _norm_name(status)
        if norm_status in _FALLBACK_DELIVERED_STATUSES:
            delivered = True
        elif norm_status in _FALLBACK_IN_USE_STATUSES:
            in_use = True

    if delivered:
        return "Delivered", match_source
    if in_use or bool(served_ids) or is_parent:
        return "In use", match_source
    return "Potential", match_source


def _still_developing(state, project_name, goals_by_name):
    """True when a Delivered development is a Special Project that isn't finished yet (handed
    off, and still being built on). The state stays Delivered; the counts put it under "In use
    & developing" as well. Tools have no finished date, so they are never "developing"."""
    goals_by_name = goals_by_name or {}
    finished = [goals_by_name[v] for v in _name_variants(project_name) if v in goals_by_name]
    return state == "Delivered" and bool(finished) and not any(finished)


def _delivered_still_in_use(state, served_ids, constant_use):
    """True when a Delivered development (gains banked, nothing more expected, per
    _decide_state) is ALSO still demonstrably being used -- a tool handed off externally
    (Status -> Delivered) that the builder also keeps using, or that its new owner uses
    constantly without it being tied to specific tracked projects. Purely additive, like the
    "In use" triggers above: it never changes `state` itself, which stays exactly Delivered/In
    use/Potential everywhere else (GAIN_STATE_COLORS/_LABELS, the gains matrix, the audience
    chart all assume exactly 3 mutually exclusive states) -- this is a separate bool a caller
    appends to the label text where it renders as plain text, not a 4th state or colour.

    No new fields: `served_ids` is the same serves_project_ids a development already carries,
    and `constant_use` must be the FIXED signal (the Reuse sheet's own flag, falling back to
    Overview's "Use pattern" only when there's no Reuse row at all -- see the merge above) --
    the stale Overview-only read would silently miss a checkbox tick, same bug this annotation
    would otherwise inherit."""
    return state == "Delivered" and (bool(served_ids) or bool(constant_use))


def _inherit_value(value, overview, reuse):
    """The Value rows plus one for every price a live development takes over from a retired one
    that evolved into it, with two columns added: "retired_as" (the row's own retirement tag, ""
    when live) and "inherited_from" (the retired development's name, "" for a typed row).

    Derived on every load, never written: tagging the old one "Evolved to other tool" and
    naming it under the new one's "Grew out of" is all it takes. A development with a price of
    its own keeps it; one whose own row has no price shows the inherited row instead. A chain
    of evolutions is followed to the first development that is live or has a price. Deprecated
    passes nothing on."""
    names = dict(zip(overview["ID"], overview["Project"]))
    id_by_name = {str(name): dev_id for dev_id, name in names.items()}
    tags = {
        dev_id: "" if not retired else "Deprecated" if deprecated else "Evolved to other tool"
        for dev_id, retired, deprecated in
        zip(overview["ID"], overview["retired"], overview["only_deprecated"])
    }
    value = value.assign(retired_as=value["ID"].map(tags), inherited_from="")
    has_price = value["unit_price"].notna()
    priced, listed = set(value.loc[has_price, "ID"]), set(value["ID"])
    lineage = {"developments": overview, "reuse": reuse}

    inherited = []
    for row in value[value["retired_as"] != ""].to_dict("records"):
        # A row with no price has only its text to offer, so any row of the heir's own wins.
        keeps_own = priced if row["ID"] in priced else listed
        queue, seen = [row["ID"]], {row["ID"]}
        while queue:
            current = queue.pop(0)
            if tags[current] != "Evolved to other tool":
                continue
            for name in evolved_successors(lineage, names[current]):
                heir = id_by_name.get(name)
                if heir is None or heir in seen or heir in keeps_own:
                    continue
                seen.add(heir)
                if tags[heir]:
                    queue.append(heir)
                else:
                    inherited.append({**row, "ID": heir, "Project": names[heir],
                                      "retired_as": "", "inherited_from": row["Project"]})
    if not inherited:
        return value
    now_priced = {row["ID"] for row in inherited if row["unit_price"] is not None}
    value = pd.DataFrame(value.to_dict("records") + inherited, columns=value.columns)
    # Rebuilding turns a blank price back into NaN; callers check "is None".
    value["unit_price"] = pd.array(
        [None if pd.isna(p) else p for p in value["unit_price"]], dtype=object)
    superseded = value["ID"].isin(now_priced) & value["unit_price"].isna()
    return value[~superseded].reset_index(drop=True)


def value_price(row):
    """-> ("€150", "per sample") for a Value row, or ("—", "") when no price was researched.
    The unit is typed either as "sample" or "per sample"; both read the same."""
    if row["unit_price"] is None:
        return "—", ""
    unit = str(row.get("Unit", "")).strip()
    if unit.lower() in ("", "nan", "none"):
        unit = ""
    elif not unit.lower().startswith("per "):
        unit = f"per {unit}"
    return f"€{row['unit_price']:,.0f}", unit


def value_not_listed(value):
    """Names of the retired developments whose Value row no live development took over."""
    retired = value.loc[value["retired_as"] != "", "Project"]
    return [n for n in dict.fromkeys(retired) if n not in set(value["inherited_from"])]


def load_expected_gains(goals_df=None, tools_df=None, project_lookup=None):
    """Read gains.xlsx -- the catalogue of Special Projects' and Tools' expected (or
    already-delivered) gains -- and fold it together with
    whatever's live on the dashboard. Optional `goals_df` (load_goals()) and `tools_df`
    (load_tools()) let a Special Project / Tool's real status override the Excel's own
    Status column for the Delivered/In use/Potential call (see _decide_state); pass neither
    to fall back to the Excel alone, e.g. from a context that hasn't loaded them. Optional
    `project_lookup` (build_project_lookup()'s result) joins the Reuse sheet's project-tag
    ids to the real project tracker, across every reporting period -- see "unmatched_reuse_ids"
    below for what happens when an id has no match.

    Returns a dict:
      - "developments": one row per Overview row, all its columns cleaned (the 5 x/blank
        flag columns parsed to bool), plus "active" (bool, state != "Potential"), "state"
        ("Delivered"/"In use"/"Potential"), "match_source" ("ratings"/"tools"/"status" --
        which rule decided the BASE status, see _decide_state), "led_to" (readable names of
        other developments naming this one as a parent), "constant_use" (bool -- the Reuse
        sheet's own flag, what the editor's "Constant use" checkbox actually writes, for any
        development with a Reuse row; Overview's "Use pattern" column is only a fallback for
        the hand-edited edge case of a development with no Reuse row at all), and
        "still_developing" (bool, see _still_developing -- Delivered AND an unfinished Special
        Project), "delivered_still_in_use" (bool, see _delivered_still_in_use -- Delivered AND still
        demonstrably used; purely additive, never changes "state" itself), "retired" (bool,
        from "retired_reason" below being non-empty -- the LIVE tools.xlsx/ratings tracker,
        matched by name, tags this development with a retirement Status; for a promoted one
        only the tool's tag counts. Neither Active nor having evolved into something else
        hides it. Independent of "active" above, which only means "not purely Potential" --
        this is what the Gains & Outputs page's retired filter reads, not that),
        "retired_reason" (str, "" when not retired -- a ready-to-render phrase for why, same
        shape as "lineage_parent_status" below but for a TRACKED development; read by
        kc.fig_lineage_tree to hollow a retired node even though it has its own row here), and
        "only_deprecated" (bool -- True only for the plain "Deprecated" tag, never "Evolved to
        other tool"; the Gains & Outputs page's "🗃️ Retired" section shows exactly
        these -- an evolved one gets no view there at all, live or retired, see
        _dev_retirement_reason's own docstring for why).
      - "gains_long": tidy, one row per (development, gain) marked "x" -- ID, Project,
        Category, Gain, Group, active, state.
      - "gain_summary": one row per gain ACTUALLY present on the Gains sheet (even ones with
        zero rows) -- Gain, Group, n_delivered, n_in_use, n_potential, n_active (= delivered +
        in use), n_total, active_projects, potential_projects, delivered_projects,
        in_use_projects (name lists, for chart hover), sorted by n_total descending. The gain
        set is read fresh from the sheet every load (see "gain_columns" below), not a fixed
        list of 10 -- works whether the sheet has 9, 10, 11 or 12 gain columns.
      - "gain_columns": the gain column headers actually found between "Project" and "Gain
        types (n)" on the Gains sheet, in sheet order -- what gain_summary/gains_long iterate
        over, and what the charts need to size/order themselves instead of assuming GAIN_GROUPS'
        historical 10.
      - "gain_groups": {gain column name: group name} for exactly the columns in
        "gain_columns" (GAIN_GROUPS' mapping where the name is recognized, else
        GAIN_FALLBACK_GROUP) -- what the charts use to band/colour columns, instead of
        consulting the static GAIN_GROUPS dict directly.
      - "ungrouped_gains": gain column names present on the sheet but NOT in GAIN_GROUPS --
        i.e. silently mapped to GAIN_FALLBACK_GROUP above rather than a group actually
        picked for them. Surfaced in the page's Data health section so a newly-added column
        with an unrecognized name doesn't quietly land in the wrong theme unnoticed.
      - "reuse": the Reuse sheet, come_from/serves columns as real lists, came_from_n /
        serves_n as nullable ints (came_from_n counts ONLY ids matching
        _USER_PROJECT_ID_RE -- see
        came_from_projects below), constant_use bool, led_to, came_from_relations
        (parent label -> "replaced" if that parent is retired, else "led to"), joined to
        active/state.
        came_from_ids / serves_ids keep their old meaning (the raw token lists); on top of
        those: came_from_projects (_USER_PROJECT_ID_RE matches only), came_from_developments (this
        workbook's own ids, or a bare name, for anything in "Came from" that is NOT a user
        project -- lineage, not reuse).
      - "value": the Value sheet, unit_price numeric-or-None, joined to active/state, plus the
        rows a live development inherits from a retired one (see _inherit_value for these and
        for the retired_as / inherited_from columns).
      - "notes": the Notes sheet's free-text lines as a list of strings (title row dropped).
      - "unmatched_tools": tools_df names with no row in this workbook at all (by name, alias
        included) that are ALSO not retired by their own tag ("Deprecated" or "Evolved to
        other tool"). Something growing out of one doesn't retire it. A
        data-health check, not restricted to rows categorized "Tools" (e.g. a tool that's
        actually catalogued here as a Special Project still counts as matched).
      - "unmatched_projects": same idea for goals_df project names, now via goals_df's own
        Status column (same shape as tools_df's) -- a retirement tag exempts a Special Project
        here exactly as it does a Tool.
      - "rowless_tools" / "rowless_projects": the COMPLETE version of the two lists above --
        every tools_df/goals_df name with no row in this workbook at all, with none of
        unmatched_tools/unmatched_projects' exemptions applied, except that a promoted tool
        (PROMOTED_FROM_COL set) is never in "rowless_tools". A promoted tool is matched, here
        and everywhere above, under its project's name. What a bulk "give everything a
        gains-store row" action (see pages/9_Data_Health.py) iterates, since a retired tool can
        still usefully hold its own lineage/lineage-parent data
        even though Data Health has no reason to nag about it.
      - "unmatched_reuse_ids": project-tag ids used in the Reuse sheet's "Came from" or
        "User projects served" columns that match no project in `project_lookup` across any
        period -- a typo catcher (only populated when `project_lookup` is given; empty, not
        wrongly "all unmatched", when it's None).
      - "lineage_parent_status": for a lineage parent with no row in this workbook, a
        ready-to-render reason why it has no Delivered/In use/Potential state of its own,
        keyed by normalized name: its retirement tag ("Deprecated" or "Evolved to other
        tool", from tools.xlsx or the ratings sheet) if it has one. A parent's "Delivered
        to" -- an independent fact, never a retirement reason -- is appended to it, or stands
        alone.
      - "lineage_parent_state": for a lineage parent with no row in this workbook whose
        independent Delivered flag is True, {normalized name: "Delivered"} -- the one case
        simple enough to justify a real FILL on the lineage chart instead of the usual hollow
        "no state of its own" marker (see kc.fig_lineage_tree's own `parent_state` docstring).
        A retirement tag is NOT in here -- that stays hollow, same as always; this key only
        ever holds "Delivered".
      - "led_to_by_name": the full lineage reverse-index, keyed by EVERY parent identity seen
        in any "Came from" cell (a workbook ID like "SP01", or a normalized free-text name) --
        not just ones with their own Overview row, so a tool like "variant-highlighter-skill"
        that isn't catalogued here at all can still be looked up (`led_to_by_name[norm_name]`)
        without KeyError. "developments"/"reuse"["led_to"] is this same dict filtered down to
        workbook rows and resolved to display names, for the page to render directly.
    May raise FileNotFoundError / PermissionError -- callers show a friendly message, same
    as load_tools().
    """
    if not GAINS_PATH.exists():
        _seed_gains_workbook()  # first run: build the live store from the archived workbook
    # A promoted tool goes by its project's name from here on, so every name lookup below finds
    # the project's row even if the two names have drifted apart (see broken_promotions).
    tagged = set()
    if tools_df is not None and PROMOTED_FROM_COL in tools_df.columns:
        tags = tools_df[PROMOTED_FROM_COL].map(_clean_text)
        tagged = set(tags[tags != ""])
        tools_df = tools_df.copy()
        tools_df.loc[tags != "", "Name"] = tags[tags != ""]
    overview = pd.read_excel(GAINS_PATH, sheet_name="Overview")
    overview.columns = [str(c).strip() for c in overview.columns]
    overview = overview[overview["ID"].astype(str).str.strip() != ""].reset_index(drop=True)
    overview = _ensure_ada_flag_column(overview)
    overview = _ensure_collaboration_column(overview)
    for col in ["ID", "Category", "Goal", "Project", "Status", "Output level", "Expected gains"]:
        overview[col] = overview[col].astype(str).str.strip()
    # fillna first, unlike the loop above -- a brand-new development row (add_development)
    # that doesn't set this column lands here as NaN, and plain .astype(str) would turn that
    # into the literal text "nan", which matches none of GAIN_COLLAB_LEVELS.
    overview[GAIN_COLLAB_COL] = overview[GAIN_COLLAB_COL].fillna("").astype(str).str.strip()
    for col in GAIN_AUDIENCE_FLAGS + [GAIN_ADA_FLAG_COL]:
        overview[col] = overview[col].astype(str).str.strip().str.lower() == "x"
    # Fallback only -- nothing revisits "Use pattern" after add_development's one-time default,
    # so this is stale the moment a development has its own Reuse row; see the merge right
    # after the Reuse sheet is parsed below, which is what actually decides overview["constant_use"].
    overview["constant_use"] = overview["Use pattern"].astype(str).str.strip() == "Constant use"

    valid_ids = set(overview["ID"])
    category_by_id = dict(zip(overview["ID"], overview["Category"]))
    project_name_by_id = dict(zip(overview["ID"], overview["Project"]))

    # Name -> live-status lookups, built once rather than per-row.
    goals_by_name = None
    if goals_df is not None:
        goals_by_name = {_norm_name(p): f for p, f in zip(goals_df["Project"], goals_df["_finished"])}
    tools_by_name = None
    if tools_df is not None:
        tools_by_name = {_norm_name(n): _norm_name(s) for n, s in zip(tools_df["Name"], tools_df["Status"])}
    # Special Projects' own Status column (Delivered/Deprecated, same shape as tools_by_name
    # above) -- used below for the lineage/data-health parity tools_by_name already gets, NOT
    # for the Delivered/In use/Potential call itself (a Special Project's Delivered state
    # always comes from its Completed date via goals_by_name/_finished above; this Status
    # column tracks a different, orthogonal thing -- see GOALS_EDIT_COLS's own comment).
    goals_status_by_name = None
    if goals_df is not None and "Status" in goals_df.columns:
        goals_status_by_name = {_norm_name(p): _norm_name(s) for p, s in zip(goals_df["Project"], goals_df["Status"])}
    # "Delivered to" lookups, kept separate from the Status dicts above: who a tool/Special
    # Project was handed off to is an independent, always-editable fact (see TOOL_STATUS_OPTIONS'
    # own comment) -- a parent can be "Delivered to X" regardless of what its Status says, but
    # only once its Delivered box is ticked.
    tools_delivered_to_by_name = None
    if tools_df is not None and "Delivered to" in tools_df.columns:
        tools_delivered_to_by_name = {
            _norm_name(n): _clean_text(d) for n, d in zip(tools_df["Name"], tools_df["Delivered to"])
        }
    goals_delivered_to_by_name = None
    if goals_df is not None and "Delivered to" in goals_df.columns:
        goals_delivered_to_by_name = {
            _norm_name(p): _clean_text(d) for p, d in zip(goals_df["Project"], goals_df["Delivered to"])
        }
    # The independent "Delivered" boolean itself (handed off externally -- see
    # TOOL_STATUS_OPTIONS' own comment on why this is no longer folded into Status), kept
    # separate from tools_by_name/goals_status_by_name above the same way "Delivered to" is:
    # tools_by_name feeds _decide_state's BASE status via this dict; goals_delivered_by_name is
    # for the lineage/data-health parity tools_by_name gets and for a Special Project's own
    # Delivered state (its tick, or its Completed date).
    tools_delivered_by_name = None
    if tools_df is not None and "Delivered" in tools_df.columns:
        tools_delivered_by_name = {
            _norm_name(n): bool(d) for n, d in zip(tools_df["Name"], tools_df["Delivered"])
        }
    goals_delivered_by_name = None
    if goals_df is not None and "Delivered" in goals_df.columns:
        goals_delivered_by_name = {
            _norm_name(p): bool(d) for p, d in zip(goals_df["Project"], goals_df["Delivered"])
        }

    # Every live name (tool or Special Project) this dashboard knows about, normalized ->
    # that source's own display spelling -- lets a "Came from" cell name a parent that has NO
    # row in this workbook at all (e.g. "variant-highlighter-skill") and still have it resolve as
    # lineage instead of being silently miscounted as an unrecognized user project.
    live_name_lookup = {}
    if tools_df is not None:
        for n in tools_df["Name"]:
            for v in _name_variants(n):
                live_name_lookup.setdefault(v, n)
    if goals_df is not None:
        for n in goals_df["Project"]:
            for v in _name_variants(n):
                live_name_lookup.setdefault(v, n)

    # --- Reuse: parsed early, since the lineage it records (who's a parent of whom, who
    # serves a real user project) feeds directly into the Delivered/In use/Potential call
    # below, not just into the Reuse section's own chart. ---------------------------------
    reuse = _read_gains_sheet("Reuse", valid_ids)
    came_from_counted = [_parse_count_or_constant(v) for v in reuse["Came from (n)"]]
    served_counted = [_parse_count_or_constant(v) for v in reuse["User projects served (n)"]]
    reuse["serves_n"] = pd.array([c for c, _ in served_counted], dtype="Int64")
    # "Constant use" can show up under either count column (today it's only ever the
    # "served" one) -- either is enough to call the development constant-use.
    reuse["constant_use"] = [a or b for (_, a), (_, b) in zip(came_from_counted, served_counted)]
    reuse["came_from_ids"] = reuse["Came from: user projects"].map(_parse_id_list)
    reuse["serves_ids"] = reuse["User projects served: list"].map(_parse_id_list)
    reuse["serves_project_ids"] = reuse["serves_ids"].map(
        lambda ids: [i for i in ids if _USER_PROJECT_ID_RE.match(i)]
    )
    # The UI's "Constant use" checkbox (kpi_gains_editor._save_reuse) only ever writes THIS
    # flag, onto the Reuse sheet -- never back onto Overview's "Use pattern" above, which
    # add_development sets once at creation and nothing ever revisits. Prefer the Reuse sheet's
    # own flag for any development that actually has a Reuse row (in practice, all of them --
    # the editors always write Overview/Gains/Reuse together); the Overview-sourced fallback
    # set above only still matters for a development with no Reuse row in the workbook at all,
    # reachable only by hand-editing it.
    reuse_constant_by_id = dict(zip(reuse["ID"], reuse["constant_use"]))
    overview["constant_use"] = [
        reuse_constant_by_id.get(dev_id, fallback)
        for dev_id, fallback in zip(overview["ID"], overview["constant_use"])
    ]

    came_from_projects_col, came_from_developments_col = [], []
    led_to_by_name = {}
    # A lineage parent with no row in THIS workbook still has a live retirement tag in
    # tools.xlsx or Special_Projects_Ratings.xlsx. Collected here, keyed by the parent's
    # normalized name, so the lineage chart can say WHY a node has no Delivered/In use/
    # Potential state instead of just "not tracked".
    #
    # "Delivered" (handed off to someone OUTSIDE this workflow) is a DIFFERENT, independent
    # fact that says nothing about whether the parent is retired, so it's never treated as a
    # retirement reason and never replaces one -- it's collected into its own dict below and
    # appended to the retirement text, so both survive into the tooltip.
    lineage_parent_status = {}
    delivered_to_by_label = {}    # normalized parent label -> "Delivered" / "Delivered to X"
    lineage_parent_state = {}     # normalized parent label -> "Delivered" (a FILL, not just hover text)

    def _parent_live_facts(label):
        """-> (retirement_reason_or_None, delivered_annotation_or_None, live_state_or_None)
        for one lineage-parent label -- checked against tools_by_name first, then
        goals_status_by_name, whichever live table actually names it (a label is
        realistically a tool name or a project name, never both).

        `live_state` is "Delivered" when the parent's own independent Delivered flag is True,
        else None -- a parent with no row in this workbook normally has no Delivered/In use/
        Potential state at all (the chart draws it hollow), but Delivered is a plain enough
        fact (that flag says so, directly, independent of any reuse computation) that it's
        safe to show FILLED rather than hollow even without a gains-workbook row. A retirement
        tag stays hollow -- that's the correct, already-meaningful reading for a retired
        parent."""
        for by_name, delivered_by_name, is_delivered_by_name, page_label in (
            (tools_by_name, tools_delivered_to_by_name, tools_delivered_by_name, "Tools"),
            (goals_status_by_name, goals_delivered_to_by_name, goals_delivered_by_name, "Special Projects"),
        ):
            if not by_name:
                continue
            match = next((v for v in _name_variants(label) if v in by_name), None)
            if match is None:
                continue
            status = by_name.get(match, "")
            if status == "deprecated":
                retirement = f"Deprecated -- see the {page_label} page for why"
            elif status == "evolved to other tool":
                retirement = f"Evolved to another tool -- see the {page_label} page for why"
            else:
                retirement = None
            delivered_to = (delivered_by_name or {}).get(match, "") if delivered_by_name else ""
            is_delivered = (is_delivered_by_name or {}).get(match, False)
            delivered = f"Delivered to {delivered_to}" if delivered_to and is_delivered else None
            live_state = "Delivered" if is_delivered else None
            return retirement, delivered, live_state
        return None, None, None

    for dev_id, tokens in zip(reuse["ID"], reuse["came_from_ids"]):
        child_name = project_name_by_id.get(dev_id, dev_id)
        projects, developments_here = [], []
        for token in tokens:
            kind, key, label = _classify_lineage_token(token, valid_ids, live_name_lookup)
            if kind == "project":
                projects.append(key)
            else:
                developments_here.append(label)
                led_to_by_name.setdefault(key, []).append(child_name)
                if key not in valid_ids:
                    norm_label = _norm_name(label)
                    retirement, delivered, live_state = _parent_live_facts(label)
                    if retirement:
                        lineage_parent_status.setdefault(norm_label, retirement)
                    if delivered:
                        delivered_to_by_label.setdefault(norm_label, delivered)
                    if live_state:
                        lineage_parent_state.setdefault(norm_label, live_state)
        came_from_projects_col.append(projects)
        came_from_developments_col.append(developments_here)
    # Append the independent "Delivered to" fact last, onto whatever retirement text (or lack
    # of one) was just decided -- see this block's own comment on why it's never a replacement.
    for norm_label, delivered_text in delivered_to_by_label.items():
        if norm_label in lineage_parent_status:
            lineage_parent_status[norm_label] += f" · {delivered_text}"
        else:
            lineage_parent_status[norm_label] = delivered_text
    reuse["came_from_projects"] = came_from_projects_col
    reuse["came_from_developments"] = came_from_developments_col
    # Trust the parsed ids over the "(n)" column's cached Excel-formula value whenever ids
    # were actually listed (see module docstring note on load_expected_gains) -- only fall
    # back to the typed number for rows that have a count with no ids at all. Crucially this
    # counts came_from_PROJECTS only -- a lineage parent named in the same cell
    # (came_from_developments) must never inflate this number, and a row whose "Came from"
    # cell holds ONLY a lineage parent must stay BLANK here rather than falling through to the
    # typed count: the sheet's own "(n)" formula is a plain comma count, so it says 1 for that
    # row, which would wrongly book the development as "built out of real user projects" on
    # the Gains page's headline metric. Hence the three-way split -- ids listed / cell empty /
    # cell holds lineage only -- instead of a plain `projs or typed`.
    came_from_n_col = []
    for projs, tokens, (typed, _) in zip(came_from_projects_col, reuse["came_from_ids"], came_from_counted):
        if projs:
            came_from_n_col.append(len(projs))
        elif tokens:
            came_from_n_col.append(None)  # lineage parent(s) only -- no user project behind it
        else:
            came_from_n_col.append(typed)
    reuse["came_from_n"] = pd.array(came_from_n_col, dtype="Int64")

    served_project_ids_by_id = dict(zip(reuse["ID"], reuse["serves_project_ids"]))
    is_parent_by_id = {
        dev_id: _is_parent(dev_id, project_name_by_id.get(dev_id, dev_id), led_to_by_name)
        for dev_id in overview["ID"]
    }

    promoted_variants = set().union(*(_name_variants(n) for n in tagged))
    decided = [
        _decide_state(cat, proj, status, goals_by_name, tools_by_name,
                       served_project_ids_by_id.get(dev_id, []), is_parent_by_id.get(dev_id, False),
                       tools_delivered_by_name, bool(_name_variants(proj) & promoted_variants),
                       goals_delivered_by_name)
        for dev_id, cat, proj, status in
        zip(overview["ID"], overview["Category"], overview["Project"], overview["Status"])
    ]
    overview["state"] = [d[0] for d in decided]
    overview["match_source"] = [d[1] for d in decided]
    overview["active"] = overview["state"] != "Potential"
    overview["led_to"] = overview["ID"].map(lambda i: led_to_by_name.get(i, []))
    # "Delivered, still in use" -- see _delivered_still_in_use's own docstring. Surfaced today
    # only where a plain state label already renders as text (render_gain_toggles' State
    # column, the Value potential table's Status column) -- NOT yet in fig_reuse_both_directions'
    # hover text, the gains matrix, or the lineage tree. Each of those draws state through a
    # colour/shape keyed on the 3-state set rather than through text, so folding this in would
    # mean a real design decision (a hatch pattern, a second marker, ...) rather than a label
    # tweak -- left alone for now as higher-risk, lower-reward than the two plain-text spots.
    overview["delivered_still_in_use"] = [
        _delivered_still_in_use(state, served_project_ids_by_id.get(dev_id, []), const)
        for dev_id, state, const in zip(overview["ID"], overview["state"], overview["constant_use"])
    ]

    # Only a project (or a promoted one, whatever its Category) has a finished date to lack.
    overview["still_developing"] = [
        (cat == "Special Project" or bool(_name_variants(proj) & promoted_variants))
        and _still_developing(state, proj, goals_by_name)
        for cat, proj, state in
        zip(overview["Category"], overview["Project"], overview["state"])
    ]

    # "active" above means "not purely Potential" (state != "Potential") -- a different thing
    # from whether the development is retired, which is what the Gains & Outputs page's
    # retired filter (and the Lineage tree's hollow-node treatment for a TRACKED node,
    # see fig_lineage_tree) needs. Only a retirement tag retires one ("Deprecated" or "Evolved
    # to other tool"). Active only says whether ADA uses it now, and another development
    # growing out of it says nothing either way, whether the parent was recorded by name or by
    # ID. Joined by the same _name_variants matching used everywhere else in this function,
    # since this dataframe only ever has the gains-workbook's own Project name to match a live
    # tools.xlsx/Ratings row on.
    def _dev_retirement_reason(name):
        """-> (reason, only_deprecated) for one development/tool (matched by name against the
        LIVE tracker, same _name_variants matching _parent_live_facts uses) -- reason is a
        ready-to-render phrase, "" when it isn't retired at all. A promoted development is
        judged by its tool's tag alone: the project is the record of that year's work.

        `only_deprecated` is True ONLY for the plain "Deprecated" tag -- the Gains & Outputs
        page's "🗃️ Retired" section shows exactly these (still worth a look: nothing
        else says what became of them). "Evolved to other tool" is just as `retired` (hidden
        from the live grid) but NOT `only_deprecated` -- that page gives it no view at all,
        live or retired: its successor already carries its story."""
        trackers = [(tools_by_name, "Tools")]
        if not _name_variants(name) & promoted_variants:
            trackers.append((goals_status_by_name, "Special Projects"))
        for by_name, page_label in trackers:
            if not by_name:
                continue
            match = next((v for v in _name_variants(name) if v in by_name), None)
            if match is None:
                continue
            status = by_name[match]
            if status == "deprecated":
                return f"Deprecated -- see the {page_label} page for why", True
            if status == "evolved to other tool":
                return f"Evolved to another tool -- see the {page_label} page for why", False
        return "", False

    # Keyed by the labels came_from_developments carries, a workbook ID or a name, so the
    # lineage chart can look an edge up with what it already iterates.
    reuse["came_from_relations"] = [
        {label: LINEAGE_REPLACED
         if _dev_retirement_reason(project_name_by_id.get(label, label))[0] else LINEAGE_LED_TO
         for label in labels}
        for labels in reuse["came_from_developments"]
    ]

    _retirement = [_dev_retirement_reason(name) for name in overview["Project"]]
    overview["retired_reason"] = [r for r, _ in _retirement]
    overview["retired"] = overview["retired_reason"].astype(bool)
    overview["only_deprecated"] = [d for _, d in _retirement]

    active_by_id = dict(zip(overview["ID"], overview["active"]))
    state_by_id = dict(zip(overview["ID"], overview["state"]))

    # --- Gains: wide x-marks -> tidy one-row-per-(development, gain) -------------------
    gains_raw = _read_gains_sheet("Gains", valid_ids)

    # The gain columns are whatever actually sits between "Project" and "Gain types (n)" on
    # this sheet -- never assumed to be a fixed set of 10, so the Gains sheet can gain (or, in
    # principle, lose) a column -- e.g. adding a "Training" gain alongside "User capacitation"
    # -- without any code change. Falls back to whichever of
    # GAIN_GROUPS' historically-known names are actually present if the sheet's own "Project"/
    # "Gain types (n)" boundary headers are ever renamed or missing, rather than raising.
    _cols = list(gains_raw.columns)
    try:
        _start = _cols.index("Project") + 1
        _end = _cols.index("Gain types (n)")
        gain_columns = [c for c in _cols[_start:_end] if c and not str(c).startswith("Unnamed")]
    except ValueError:
        gain_columns = [c for c in GAIN_GROUPS if c in _cols]

    # Group assignment is name-based (matched case/whitespace-insensitively against GAIN_GROUPS)
    # so a column's position on the sheet never matters, only its header text. A column whose
    # name isn't recognized at all still gets a group (GAIN_FALLBACK_GROUP) rather than crashing
    # or being dropped -- and is listed in ungrouped_gains so it doesn't silently go unnoticed.
    _known_groups = {_norm_name(k): v for k, v in GAIN_GROUPS.items()}
    gain_groups = {}
    ungrouped_gains = []
    for gain in gain_columns:
        group = _known_groups.get(_norm_name(gain))
        if group is None:
            group = GAIN_FALLBACK_GROUP
            ungrouped_gains.append(gain)
        gain_groups[gain] = group

    long_rows = []
    for _, row in gains_raw.iterrows():
        for gain in gain_columns:
            if str(row.get(gain, "")).strip().lower() == "x":
                long_rows.append({
                    "ID": row["ID"],
                    "Project": row["Project"],
                    "Category": category_by_id.get(row["ID"], ""),
                    "Gain": gain,
                    "Group": gain_groups[gain],
                    "active": active_by_id.get(row["ID"], False),
                    "state": state_by_id.get(row["ID"], "Potential"),
                })
    gains_long = pd.DataFrame(long_rows, columns=["ID", "Project", "Category", "Gain", "Group", "active", "state"])

    summary_rows = []
    for gain in gain_columns:
        subset = gains_long[gains_long["Gain"] == gain]
        delivered_rows = subset[subset["state"] == "Delivered"]
        in_use_rows = subset[subset["state"] == "In use"]
        potential_rows = subset[subset["state"] == "Potential"]
        active_rows = subset[subset["active"]]
        summary_rows.append({
            "Gain": gain,
            "Group": gain_groups[gain],
            "n_delivered": len(delivered_rows),
            "n_in_use": len(in_use_rows),
            "n_potential": len(potential_rows),
            "n_active": len(active_rows),
            "n_total": len(subset),
            "active_projects": list(active_rows["Project"]),
            "potential_projects": list(potential_rows["Project"]),
            "delivered_projects": list(delivered_rows["Project"]),
            "in_use_projects": list(in_use_rows["Project"]),
        })
    gain_summary = pd.DataFrame(summary_rows).sort_values("n_total", ascending=False).reset_index(drop=True)

    # --- Reuse (continued): now that state is decided, join it back in -------------------
    reuse["led_to"] = reuse["ID"].map(lambda i: led_to_by_name.get(i, []))
    reuse["active"] = reuse["ID"].map(active_by_id)
    reuse["state"] = reuse["ID"].map(state_by_id)

    # --- Value -----------------------------------------------------------------------------
    value = _read_gains_sheet("Value", valid_ids)
    unit_price = pd.to_numeric(value["Unit price (€)"], errors="coerce")
    # Plain "object" dtype on purpose: a float column would silently turn this None back
    # into NaN (pandas has no non-NA-extension-array way to hold a real None alongside
    # floats), and callers checking "is None" (a blank price, like Hands-on workshop's)
    # should get exactly that.
    value["unit_price"] = pd.array(
        [float(p) if pd.notna(p) else None for p in unit_price], dtype=object
    )
    value = _inherit_value(value, overview, reuse)
    # Whoever takes over a price takes over the flag, so the tile and the audience chart agree
    # with the Value table. Only in memory: the audience editor reads the sheet itself.
    heirs = value.loc[value["inherited_from"] != "", "ID"]
    overview.loc[overview["ID"].isin(heirs), "Market-equivalent value"] = True
    value["active"] = value["ID"].map(active_by_id)
    value["state"] = value["ID"].map(state_by_id)

    # --- Notes: free text, title row dropped ------------------------------------------------
    notes_raw = pd.read_excel(GAINS_PATH, sheet_name="Notes")
    notes = [
        str(v).strip() for v in notes_raw.iloc[:, 0]
        if pd.notna(v) and str(v).strip()
    ]

    # --- Data-health: names on the live side with no row here at all -----------------------
    overview_variants = set()
    for name in overview["Project"]:
        overview_variants |= _name_variants(name)
    rowless_tools = []
    unmatched_tools = []
    if tools_df is not None:
        # A promoted tool never gets a row of its own: its project's entry in rowless_projects
        # is the one to add.
        rowless_tools = [n for n in tools_df["Name"]
                         if n not in tagged and not (_name_variants(n) & overview_variants)]
        # A tool tagged with EITHER retirement tag ("Deprecated" or "Evolved to other tool") is
        # deliberately NOT reported as missing: this list exists to prompt "that one still needs
        # a gains row", and a retired tool never will -- it has no gains left to expect.
        # Flagging it would be a to-do item that can't be closed. An inactive tool with no tag
        # is still listed: not being used by ADA now doesn't retire it.
        for name, status in zip(tools_df["Name"], tools_df["Status"]):
            status_text = str(status).strip()
            if status_text in _RETIREMENT_TAGS_DISPLAY:
                continue
            if not (_name_variants(name) & overview_variants):
                unmatched_tools.append(name)
    rowless_projects = []
    unmatched_projects = []
    if goals_df is not None:
        rowless_projects = [n for n in goals_df["Project"] if not (_name_variants(n) & overview_variants)]
        # Same shape as unmatched_tools above, now that Special Projects carry their own
        # Status column too: a retired one is never flagged as missing a gains row -- same
        # reasoning as unmatched_tools above.
        for name, status in zip(goals_df["Project"], goals_df["Status"]):
            status_text = str(status).strip()
            if status_text in _RETIREMENT_TAGS_DISPLAY:
                continue
            if not (_name_variants(name) & overview_variants):
                unmatched_projects.append(name)
    # A promoted tool already listed under its project's name is one missing row, not two.
    listed = set().union(*(_name_variants(n) for n in unmatched_projects))
    unmatched_tools = [n for n in unmatched_tools
                       if not (n in tagged and _name_variants(n) & listed)]

    # A Reuse-sheet user-project id that matches no tracker entry in ANY period is usually a
    # typo (GEN_014 vs GEN_O14, a stray space, ...) -- worth flagging, but only when there's
    # something to check against; with no project_lookup at all this is silently empty rather
    # than wrongly flagging every id as unmatched.
    unmatched_reuse_ids = []
    if project_lookup is not None:
        seen_ids = set()
        for ids in reuse["came_from_projects"]:
            seen_ids.update(ids)
        for ids in reuse["serves_project_ids"]:
            seen_ids.update(ids)
        unmatched_reuse_ids = sorted(i for i in seen_ids if i.upper() not in project_lookup)

    return {
        "developments": overview,
        "gains_long": gains_long,
        "gain_summary": gain_summary,
        "gain_columns": gain_columns,
        "gain_groups": gain_groups,
        "ungrouped_gains": ungrouped_gains,
        "reuse": reuse,
        "value": value,
        "notes": notes,
        "unmatched_tools": unmatched_tools,
        "unmatched_projects": unmatched_projects,
        "rowless_tools": rowless_tools,
        "rowless_projects": rowless_projects,
        "unmatched_reuse_ids": unmatched_reuse_ids,
        "project_lookup": project_lookup,
        "led_to_by_name": led_to_by_name,
        "lineage_parent_status": lineage_parent_status,
        "lineage_parent_state": lineage_parent_state,
    }


def _vb(n, singular, plural):
    """Number agreement for the derived captions below -- they are assembled from live counts,
    so a count that happens to be 1 ("1 of the 16 developments are drawn") would otherwise read
    as a typo in exactly the situation a reader is most likely to notice it."""
    return singular if n == 1 else plural


def _names(rows, limit=4):
    """A readable inline list of development names, capped -- a coverage caption naming 3
    developments is useful, one naming 14 is a wall of text where the NUMBER was the point."""
    names = list(rows["Project"])
    if len(names) > limit:
        return ", ".join(names[:limit]) + f", +{len(names) - limit} more"
    return ", ".join(names)


def audience_coverage(developments):
    """(subtitle, detail) for the audience chart: a short line that goes INSIDE the figure,
    and the markdown behind its "How these numbers are calculated" expander.

    The numbers belong in the figure because they are what the chart is showing -- how much
    of the "What delivers what" set it speaks for. It never speaks for all of it: a
    development with no audience flag is drawn as nothing, not as an empty row, so without
    the count a reader has no way to know anyone is missing. The prose stays folded away."""
    n_total = len(developments)
    has_flag = developments[GAIN_AUDIENCE_FLAGS].any(axis=1)
    is_ada = developments[GAIN_ADA_FLAG_COL]
    ada_only = developments[~has_flag & is_ada]
    nowhere = developments[~has_flag & ~is_ada]
    n_flagged = int(has_flag.sum())

    bits = [f"{n_flagged} of {n_total} developments carry at least one flag"]
    if len(ada_only):
        bits.append(f"{len(ada_only)} appear only as ADA or Project organization only")
    if len(nowhere):
        bits.append(f"{len(nowhere)} in no row at all")
    subtitle = "  ·  ".join(bits)

    in_use_label = GAIN_STATE_LABELS["In use"]
    detail = [
        f"- **The 5 flag rows** are the `x` columns on the gains workbook's Overview sheet. "
        f"**{n_flagged} of the {n_total} developments** carry at least one.",
        "- **ADA or Project organization only** (orange marker) is its own tickable column, "
        "independent of the 5 flags above and of `Output level` -- a different question: not "
        "*is there an internal user* but *is this for ADA or personal/internal use or the "
        "project's own organization, rather than for anyone it would call a user at all*. "
        "Pinned first because that contrast is the point, not its size.",
        "- **Potential external reach** is a *potential* -- the development could reach past "
        "the institution -- not a count of external users it already has.",
        f"- Bar colour is the usual Delivered / {in_use_label} / Potential split, so colour "
        "always means maturity, on every chart on this page.",
    ]
    if len(ada_only):
        detail.append(f"- **{len(ada_only)}** {_vb(len(ada_only), 'carries', 'carry')} no "
                      f"flag and so {_vb(len(ada_only), 'appears', 'appear')} only in the "
                      f"ADA or Project organization only row -- no outside audience claimed yet "
                      f"({_names(ada_only)}).")
    if len(nowhere):
        # The one case the chart genuinely cannot show -- no flag AND no ADA/Project
        # organization tick means no row anywhere -- so this line is the only place it can be
        # said at all.
        detail.append(
            f"- **{len(nowhere)}** {_vb(len(nowhere), 'has', 'have')} neither a flag nor an "
            f"ADA or Project organization only tick, so {_vb(len(nowhere), 'it', 'they')} "
            f"**{_vb(len(nowhere), 'appears', 'appear')} in no row of this chart at all** and "
            f"nothing on record says who {_vb(len(nowhere), 'it is', 'they are')} for "
            f"({_names(nowhere)}).")
    return subtitle, "\n".join(detail)


def reuse_coverage(reuse, developments):
    """(subtitle, detail) for the reuse butterfly, same split as audience_coverage.

    The population counted here is every live development (not developments["retired"]),
    except that a constant-use one (developments["constant_use"]) counts only if it records a
    project: listed on either side, or as a typed "Came from (n)", as the tile counts it. One
    that benefits everyone and records none stays out of both numbers. A retired development
    (Deprecated / Evolved to other tool) is never counted, but the chart still draws its bar,
    so the subtitle and detail text say so. None of this touches `state`/`active`, the drawn
    bars (plotted from the full, unfiltered `reuse`), or the "Built out of real user projects"
    tile at the top of the page, which counts live developments with a typed `came_from_n`,
    constant-use included.

    fig_reuse_both_directions drops any row that is empty on both sides (an all-zero row is
    noise), so the chart draws a subset while looking like it draws everything. The
    subtitle's numbers add up to this development count, not the raw one."""
    listed = (reuse["came_from_projects"].map(len) + reuse["serves_project_ids"].map(len)) > 0
    recorded_ids = set(reuse.loc[listed | reuse["came_from_n"].notna(), "ID"])
    countable = developments[~developments["retired"]
                             & (~developments["constant_use"]
                                | developments["ID"].isin(recorded_ids))]
    countable_ids = set(countable["ID"])
    n_total = len(countable)
    reuse_c = reuse[reuse["ID"].isin(countable_ids)]
    retired_ids = set(developments.loc[developments["retired"], "ID"])
    retired_drawn = reuse[listed & reuse["ID"].isin(retired_ids)]
    n_retired_drawn = len(retired_drawn)
    left_n = reuse_c["came_from_projects"].map(len)
    right_n = reuse_c["serves_project_ids"].map(len)
    n_built = int((left_n > 0).sum())
    n_benefits = int((right_n > 0).sum())
    n_both = int(((left_n > 0) & (right_n > 0)).sum())
    drawn_ids = set(reuse_c.loc[(left_n + right_n) > 0, "ID"])
    n_drawn = len(drawn_ids)
    counted_only = reuse_c.loc[(reuse_c["came_from_n"].notna()) & (left_n + right_n == 0)]
    counted_ids = set(counted_only["ID"])
    # Counted off the DEVELOPMENTS, not the Reuse sheet: a development with no Reuse row at
    # all (only reachable by hand-editing the workbook -- the editors write the three sheets
    # together) has nothing recorded just as much as one with a row of empty cells.
    absent = countable[~countable["ID"].isin(drawn_ids | counted_ids)]

    bits = [f"{n_drawn} of {n_total} drawn"]
    if len(counted_ids):
        bits.append(f"{len(counted_ids)} not listed")
    if len(absent):
        bits.append(f"{len(absent)} nothing recorded")
    if n_retired_drawn:
        bits.append(f"{n_retired_drawn} retired, not counted")
    subtitle = "  ·  ".join(bits)

    benefits_txt = (f"**{n_benefits}** have a project benefiting from them"
                    if n_benefits else "**none** yet has a project recorded as benefiting from it")
    detail = [
        "- **Left of zero** = user projects the development was *built out of* (`Came "
        "from`); **right** = user projects that *benefit* from it (`User projects served`). "
        "A lineage parent named in the same cell is another development, not a user "
        "project, so it is excluded here -- it belongs to the Lineage tree below.",
        f"- **{n_drawn} of the {n_total} developments** are drawn: **{n_built}** built out "
        f"of real user projects, {benefits_txt}"
        + (f", **{n_both}** both" if n_both else "") + ".",
        "- Retired developments (Deprecated / Evolved to other tool) are left out of this "
        "count. A constant-use one is counted only if it records a project.",
    ]
    if len(counted_ids):
        n = len(counted_ids)
        names = ", ".join(counted_only["Development / tool"])
        detail.append(
            f"- **{n}** more {_vb(n, 'records', 'record')} a *number* under **Came from (n)** "
            f"without listing which projects, so {_vb(n, 'it counts', 'they count')} toward "
            f"the **Built out of real user projects** tile at the top of this page but "
            f"{_vb(n, 'has', 'have')} no id to draw a bar from -- which is why that tile "
            f"reads higher than this chart. Type the ids on the development's own card and "
            f"{_vb(n, 'it joins', 'they join')} the chart ({names}).")
    if len(absent):
        detail.append(f"- Nothing at all is recorded in either direction for the remaining "
                      f"**{len(absent)}**.")
    if n_retired_drawn:
        detail.append(
            f"- **{n_retired_drawn}** retired {_vb(n_retired_drawn, 'development is', 'developments are')} "
            f"also drawn, to show how the work evolved, but not counted "
            f"({', '.join(retired_drawn['Development / tool'])}).")
    # Off the whole sheet, not reuse_c: this sentence describes the bars, retired ones included.
    if not reuse["serves_project_ids"].map(len).sum():
        detail.append("- The right-hand *benefits* side is empty because nothing is listed "
                      "under **User projects served** on the Reuse sheet yet -- not broken, "
                      "just unfilled. The axis stays two-sided so that reads as half a "
                      "picture waiting, rather than as a one-sided chart.")
    return subtitle, "\n".join(detail)


# --- Beyond-projects cards (per period, dashboard-only state like the task checklists) ----
BEYOND_PATH = DATA_DIR / "beyond_projects.json"

# Generic placeholder, only used the first time the file doesn't exist yet; after that,
# whatever's on disk (and however it's been edited) is authoritative. Matches the shape
# generate_demo_data.py writes, keyed by the calendar-year period label this demo uses.
_BEYOND_SEED = {
    "2025": [
        {"title": "Guest lecture · Summer School", "value": "~16 h in total", "color": "#0B3C49",
         "description": "16 h bioinformatics module for visiting students."},
        {"title": "Pipeline outreach", "value": "2", "color": "#2A9D8F",
         "description": "Pipeline showcased at 2 seminars · opened 1 new project."},
        {"title": "Internal tools", "value": "2", "color": "#E76F51",
         "description": "Two small internal helper scripts (personal use)."},
    ],
}


def load_beyond_projects():
    if not BEYOND_PATH.exists():
        save_beyond_projects(dict(_BEYOND_SEED))
        return dict(_BEYOND_SEED)
    return read_json_store(BEYOND_PATH)


def export_beyond_to_excel(all_cards):
    """Mirror the beyond-projects cards (held in BEYOND_PATH as the source of truth) into
    BEYOND_XLSX_PATH -- one row per card, every reporting period in a single sheet -- so
    this content lives somewhere Excel-readable too, like the task checklists do."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Beyond projects"
    ws.append(["Period", "Title", "Headline value", "Description", "Accent color"])
    for period_label, cards in all_cards.items():
        for card in cards:
            ws.append([period_label, card.get("title", ""), card.get("value", ""),
                       card.get("description", ""), card.get("color", "")])
    for col, width in zip("ABCDE", (18, 28, 18, 60, 14)):
        ws.column_dimensions[col].width = width
    wb.save(BEYOND_XLSX_PATH)


def save_beyond_projects(all_cards):
    """Write the JSON source of truth, then mirror to Excel. Returns a warning string if
    the Excel mirror couldn't be written (file open in Excel / locked by OneDrive) -- the
    JSON save still succeeded, so edits are never lost to a lock."""
    write_json_store(BEYOND_PATH, all_cards)
    try:
        export_beyond_to_excel(all_cards)
    except PermissionError:
        return (f"Saved, but couldn't update {BEYOND_XLSX_PATH.name} (close it in Excel to "
                "refresh the mirror on the next edit).")
    return None


def new_beyond_card():
    return {"title": "", "value": "", "color": "#2A9D8F", "description": ""}


# --- Publications (per period, dashboard-only state like the beyond-projects cards) -------
PUBLICATIONS_PATH = DATA_DIR / "publications.json"

# Invented papers, only used the first time the file doesn't exist yet -- same fake-tag
# naming convention as generate_demo_data.py's FAKE_PROJECT_TAGS, keyed by the calendar-year
# period label this demo uses.
_PUBLICATIONS_SEED = {
    "2025": [
        {"title": "A multiomics pipeline for routine lipidomics QC",
         "venue": "Journal of Open Bioinformatics (example)", "date": "2025-09-12",
         "url": "https://example.org/jobi/2025/example-lipidomics-qc",
         "projects": "LIP_003, META_008"},
        {"title": "Benchmarking structural variant callers on facility sequencing data",
         "venue": "bioRxiv preprint (example)", "date": "2025-11-03",
         "url": "https://example.org/biorxiv/2025.11.03.example",
         "projects": "SEQ_019, STRUCT_002"},
    ],
}


def load_publications():
    if not PUBLICATIONS_PATH.exists():
        save_publications(dict(_PUBLICATIONS_SEED))
        return dict(_PUBLICATIONS_SEED)
    return read_json_store(PUBLICATIONS_PATH)


def export_publications_to_excel(all_pubs):
    """Mirror the publications (held in PUBLICATIONS_PATH as the source of truth) into
    PUBLICATIONS_XLSX_PATH -- one row per publication, every reporting period in a single
    sheet -- so this content lives somewhere Excel-readable too, like the beyond-projects
    cards do."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Publications"
    ws.append(["Period", "Title", "Venue", "Date", "Preprint", "URL", "Related projects"])
    for period_label, pubs in all_pubs.items():
        for pub in pubs:
            # Same test the CV uses (is_preprint), so the mirror agrees with the CV's badge.
            ws.append([period_label, pub.get("title", ""), pub.get("venue", ""),
                       pub.get("date", ""), "Yes" if is_preprint(pub) else "No",
                       pub.get("url", ""), pub.get("projects", "")])
    for col, width in zip("ABCDEFG", (18, 45, 18, 14, 10, 45, 20)):
        ws.column_dimensions[col].width = width
    wb.save(PUBLICATIONS_XLSX_PATH)


def save_publications(all_pubs):
    """Write the JSON source of truth, then mirror to Excel. Returns a warning string if
    the Excel mirror couldn't be written (file open in Excel / locked by OneDrive) -- the
    JSON save still succeeded, so edits are never lost to a lock."""
    write_json_store(PUBLICATIONS_PATH, all_pubs)
    try:
        export_publications_to_excel(all_pubs)
    except PermissionError:
        return (f"Saved, but couldn't update {PUBLICATIONS_XLSX_PATH.name} (close it in Excel "
                "to refresh the mirror on the next edit).")
    return None


# --- CV: the career record the service sits inside ------------------------------------------
# cv_data.json is the source of truth and cv_data.xlsx its Excel mirror -- the same split the
# beyond-projects cards and publications already use: the dashboard writes the JSON, then
# rewrites the workbook from it so the content is readable (and printable) outside the app.
# The workbook is never read back, so hand-editing it is a dead end; the CV page says so, and
# offers every section as an editable table instead.
CV_PATH = DATA_DIR / "cv_data.json"
CV_XLSX_PATH = DATA_DIR / "cv_data.xlsx"
# No standalone CV page ships with the demo, so the export at the foot of the CV page
# stays hidden; drop one in under this name and it appears.
CV_HTML_PATH = DATA_DIR / "CV_dashboard.html"

# Section -> the field order its sheet/table uses. The order matters twice over: it is the
# column order in the mirror workbook and the column order in the page's editors. A section
# missing from here still loads -- it just falls back to whatever key order the JSON has.
CV_SECTIONS = {
    "profile": ["field", "value"],
    "cv_stats": ["section", "key", "value", "label"],
    "experience": ["id", "title", "organisation", "location", "start", "end",
                   "date_note", "lead"],
    "experience_bullets": ["experience_id", "order", "text"],
    "publications": ["title", "venue", "year", "type", "first_author", "doi", "url"],
    "conference_contributions": ["title", "event", "date", "type", "note"],
    "teaching": ["item", "institution", "date", "students", "detail"],
    "education": ["degree", "institution", "years", "grade", "thesis"],
    "courses_certifications": ["title", "provider", "date", "topics"],
    "awards": ["award", "event", "year"],
    "skills": ["area", "status", "item"],
    "skill_matrix": ["skill"],  # the era columns are discovered from the data, not fixed here
    "volunteering_languages": ["item", "date"],
    "profiles_ids": ["name", "id", "url"],
}

def load_cv():
    """The CV content store. Always returns every section key (an absent one as an empty
    list), so callers never have to guard. OSError if the file is there but unreadable
    (read_json_store)."""
    cv = read_json_store(CV_PATH)
    cv.setdefault("meta", {})
    for section in CV_SECTIONS:
        cv.setdefault(section, [])
    return cv


def cv_section_columns(section, rows):
    """Declared field order first, then any extra key a row actually carries -- so a field
    added by hand in the JSON still reaches the mirror and the editor instead of being
    silently dropped (this is what keeps skill_matrix's era columns working)."""
    columns = list(CV_SECTIONS.get(section, []))
    for row in rows:
        for key in row:
            if key not in columns:
                columns.append(key)
    return columns


def export_cv_to_excel(cv):
    """Mirror cv_data.json into cv_data.xlsx -- a README sheet built from `meta`, then one
    sheet per section. Rewritten whole on every save: unlike the project tracker there are no
    formulas in here to flatten, and the file exists to be read, not edited."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "README"
    ws.append(["topic", "note"])
    for topic, note in (cv.get("meta") or {}).items():
        ws.append([topic, note])
    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 110

    for section, rows in cv.items():
        if section == "meta" or not isinstance(rows, list):
            continue
        sheet = wb.create_sheet(section[:31])
        columns = cv_section_columns(section, rows)
        sheet.append(columns)
        for row in rows:
            sheet.append([row.get(col, "") for col in columns])
        for i, col in enumerate(columns, start=1):
            widest = max([len(str(col))] + [len(str(r.get(col, ""))) for r in rows])
            sheet.column_dimensions[openpyxl.utils.get_column_letter(i)].width = min(70, max(12, widest + 2))
    wb.save(CV_XLSX_PATH)


def save_cv(cv, stamp_today=True):
    """Write the JSON source of truth, then mirror to Excel. Returns a warning string if the
    mirror couldn't be written (file open in Excel / locked by OneDrive) -- the JSON save
    still succeeded, so an edit is never lost to a lock."""
    if stamp_today:
        cv.setdefault("meta", {})["Updated"] = pd.Timestamp.now().strftime("%Y-%m-%d")
    write_json_store(CV_PATH, cv)
    try:
        export_cv_to_excel(cv)
    except PermissionError:
        return (f"Saved, but couldn't update {CV_XLSX_PATH.name} (close it in Excel to refresh "
                "the mirror on the next edit).")
    return None


def cv_profile(cv):
    """The profile section's field/value rows as a plain dict (name, role, email, about)."""
    return {str(r.get("field", "")): r.get("value", "") for r in cv.get("profile", [])}


def set_cv_profile(cv, values):
    """Write those fields back, keeping any field the page didn't offer and the original
    row order."""
    for row in cv.get("profile", []):
        field = str(row.get("field", ""))
        if field in values:
            row["value"] = values[field]
    known = {str(r.get("field", "")) for r in cv.get("profile", [])}
    for field, value in values.items():
        if field not in known:
            cv.setdefault("profile", []).append({"field": field, "value": value})
    return cv


def cv_bullets_for(cv, experience_id):
    """One role's bullet texts, in `order`. The join cv_data.json's own README documents:
    experience_bullets.experience_id -> experience.id."""
    rows = [r for r in cv.get("experience_bullets", []) if r.get("experience_id") == experience_id]
    rows.sort(key=lambda r: r.get("order") or 0)
    return [str(r.get("text", "")) for r in rows]


def set_cv_bullets(cv, experience_id, bullets):
    """Replace one role's bullets wholesale, leaving every other role's untouched and
    renumbering `order` from 1 -- the editor hands back a block of text, not row ids.

    Rebuilt in experience order so the JSON and its mirror stay grouped by role and readable,
    rather than drifting into 'every edited role last'."""
    kept = [r for r in cv.get("experience_bullets", []) if r.get("experience_id") != experience_id]
    added = [{"experience_id": experience_id, "order": i, "text": text.strip()}
             for i, text in enumerate(bullets, start=1) if text.strip()]
    order = {e.get("id"): i for i, e in enumerate(cv.get("experience", []))}
    rows = kept + added
    rows.sort(key=lambda r: (order.get(r.get("experience_id"), 99), r.get("order") or 0))
    cv["experience_bullets"] = rows
    return cv


def add_cv_skill_era(cv, era, before=None, default="not used"):
    """Add a new era column to every row of cv['skill_matrix'], defaulting the new cell to
    `default` so a skill that predates the era still gets an explicit value rather than being
    silently absent (fig_cv_skill_matrix and cv_section_columns both read whatever key order
    each row actually has, so this is the one place that order needs to be right).

    `before` names an existing era to insert ahead of -- for adding an era that comes earlier
    than what's already there. Left as None, the new era is appended after every existing one,
    which is where a new (more recent) era belongs. A row missing the `before` key (an older
    hand-edit that never got that era) just gets the new one appended instead, since there is
    no sensible position to insert it at in that row."""
    for row in cv.get("skill_matrix", []):
        if before and before in row:
            rebuilt = {}
            for key, value in row.items():
                if key == before:
                    rebuilt[era] = default
                rebuilt[key] = value
            row.clear()
            row.update(rebuilt)
        else:
            row[era] = default
    return cv


# --- ADA outputs: publications' siblings, logged per reporting period ----------------------
# Courses, conference contributions, juries and outreach done in the ADA role. They used to
# go into the free-form "beyond projects" cards, which can hold the text but not count it;
# here each one is a record with a kind and a date, logged against a reporting period and
# optionally against the project tags it came out of. Publications keep their own older
# store (publications.json); the Publications & Courses page edits both.
CV_OUTPUTS_PATH = DATA_DIR / "cv_outputs.json"
CV_OUTPUTS_XLSX_PATH = DATA_DIR / "CV_Outputs.xlsx"

# kind -> the section of a CV such an entry belongs in: it is what groups the kinds on the
# page, and what a CV view would fold them into. "Other" maps to nothing on purpose -- a
# record worth keeping for the reporting year, but not a CV line.
CV_OUTPUT_SECTION = {
    "Course attended": "courses_certifications",
    "Certification": "courses_certifications",
    "Course taught": "teaching",
    "Conference poster": "conference_contributions",
    "Conference talk": "conference_contributions",
    "Thesis jury": "teaching",
    "Outreach": "volunteering_languages",
    "Other": None,
}

CV_OUTPUT_FIELDS = ["kind", "title", "where", "date", "days", "hours", "financing", "detail",
                    "scale", "projects", "url"]


def load_cv_outputs():
    return read_json_store(CV_OUTPUTS_PATH)


def export_cv_outputs_to_excel(all_outputs):
    """One row per output, every reporting period in a single sheet -- the same shape as the
    publications and beyond-projects mirrors."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ADA outputs"
    ws.append(["Period", "Kind", "Title", "Where", "Date", "Length (days)", "Hours", "Financing",
               "Detail", "Scale", "Related projects", "URL"])
    for period_label, entries in all_outputs.items():
        for entry in entries:
            ws.append([period_label] + [entry.get(f, "") for f in CV_OUTPUT_FIELDS])
    for col, width in zip("ABCDEFGHIJKL", (18, 20, 50, 30, 14, 14, 10, 30, 50, 18, 20, 40)):
        ws.column_dimensions[col].width = width
    wb.save(CV_OUTPUTS_XLSX_PATH)


def save_cv_outputs(all_outputs):
    """Write the JSON source of truth, then mirror to Excel. Same lock-tolerant contract as
    save_publications: a warning string back, never a lost edit."""
    write_json_store(CV_OUTPUTS_PATH, all_outputs)
    try:
        export_cv_outputs_to_excel(all_outputs)
    except PermissionError:
        return (f"Saved, but couldn't update {CV_OUTPUTS_XLSX_PATH.name} (close it in Excel to "
                "refresh the mirror on the next edit).")
    return None


def duration_bits(entry):
    """An output's length as card text, e.g. ['1 day', '7h']; a blank one is left out.
    Not format_days: that rounds, and half a day is a real length here."""
    days = pd.to_numeric(entry.get("days"), errors="coerce")
    hours = pd.to_numeric(entry.get("hours"), errors="coerce")
    bits = []
    if pd.notna(days):
        bits.append(f"{days:g} day" + ("" if days == 1 else "s"))
    if pd.notna(hours):
        bits.append(format_hm(hours))
    return bits


def scale_bit(entry):
    """An output's `scale` as card text. On a taught course it counts students, so a bare
    number says so; anything already worded is shown as typed."""
    text = str(entry.get("scale") or "").strip()
    if entry.get("kind") == "Course taught" and text.isdigit():
        return f"{text} student" + ("" if text == "1" else "s")
    return text


def cv_outputs_flat(all_outputs, kinds=None, period_label=None):
    """Every logged output as one list, each row carrying the period it was logged under.
    `kinds` / `period_label` narrow it; newest date first, undated last."""
    rows = []
    for label, entries in (all_outputs or {}).items():
        if period_label and label != period_label:
            continue
        for entry in entries:
            if kinds and entry.get("kind") not in kinds:
                continue
            row = dict(entry)
            row["period"] = label
            rows.append(row)
    rows.sort(key=lambda r: str(r.get("date") or ""), reverse=True)
    return rows


def _match_key(*parts):
    """Loose equality for merging a logged output with its CV entry: case, spacing and
    punctuation differences shouldn't produce a duplicate line on the CV."""
    text = " ".join(str(p or "") for p in parts).lower()
    return re.sub(r"[^a-z0-9]+", "", text)


def _merge_cv_rows(cv_rows, ada_rows, key_fields):
    """Fold `ada_rows` (already converted into a CV section's own field names, each carrying
    `period` / `projects`) into that section's lifetime list. A row already on the CV is
    annotated rather than repeated -- the same title at the same venue is the same thing,
    however it got in -- and anything new is appended.

    Returns a new list and writes nothing: the merge exists for display, so each store stays
    the single source of truth for what it holds."""
    merged = [dict(r) for r in cv_rows]
    index = {_match_key(*(r.get(f) for f in key_fields)): r for r in merged}
    for row in ada_rows:
        key = _match_key(*(row.get(f) for f in key_fields))
        existing = index.get(key)
        if existing is not None:
            existing.update({k: v for k, v in row.items()
                             if k in ("period", "projects", "url") and v})
            existing["ada"] = True
        else:
            new_row = dict(row)
            new_row["ada"] = True
            merged.append(new_row)
            index[key] = new_row
    return merged


def is_preprint(pub):
    """Whether a Publications & Courses row is a preprint: the explicit Preprint checkbox,
    or -- for rows logged before that checkbox existed -- the word "preprint" typed into
    Venue by hand (e.g. "bioRxiv preprint"), so an older row doesn't silently flip back to
    "article" once this starts reading the explicit flag."""
    return bool(pub.get("preprint")) or "preprint" in str(pub.get("venue") or "").lower()


def cv_publications(cv, all_pubs):
    """The CV's lifetime publication list with the per-period ADA publications folded in --
    each tagged with its reporting period and the project tags it came out of, so the CV and
    the publications page can never disagree about what was published."""
    ada = []
    for pub in cv_outputs_flat(all_pubs):
        venue = str(pub.get("venue") or "")
        date = str(pub.get("date") or "")
        ada.append({
            "title": pub.get("title", ""), "venue": venue,
            "year": int(date[:4]) if date[:4].isdigit() else "",
            "type": "preprint" if is_preprint(pub) else "article",
            "first_author": "", "doi": "", "url": pub.get("url", ""),
            "period": pub.get("period", ""), "projects": pub.get("projects", ""),
        })
    merged = _merge_cv_rows(cv.get("publications", []), ada, ["title"])
    merged.sort(key=lambda r: str(r.get("year") or ""), reverse=True)
    return merged


def cv_section_with_outputs(cv, section, all_outputs):
    """One CV section (courses, teaching, conference contributions, volunteering) with the
    ADA outputs belonging to it folded in, converted into that section's own field names."""
    kinds = [k for k, s in CV_OUTPUT_SECTION.items() if s == section]
    converted = []
    for row in cv_outputs_flat(all_outputs, kinds=kinds):
        common = {"period": row.get("period", ""), "projects": row.get("projects", ""),
                  "url": row.get("url", "")}
        if section == "courses_certifications":
            converted.append({"title": row.get("title", ""), "provider": row.get("where", ""),
                              "date": row.get("date", ""), "topics": row.get("detail", ""),
                              **common})
        elif section == "teaching":
            converted.append({"item": row.get("title", ""), "institution": row.get("where", ""),
                              "date": row.get("date", ""), "students": row.get("scale", ""),
                              "detail": row.get("detail", ""), **common})
        elif section == "conference_contributions":
            converted.append({"title": row.get("title", ""), "event": row.get("where", ""),
                              "date": row.get("date", ""),
                              "type": "poster" if row.get("kind") == "Conference poster" else "oral",
                              "note": row.get("detail", ""), **common})
        else:
            converted.append({"item": row.get("title", ""), "date": row.get("date", ""),
                              **common})

    key_fields = {"courses_certifications": ["title"], "teaching": ["item"],
                  "conference_contributions": ["title", "event"],
                  "volunteering_languages": ["item"]}[section]
    merged = _merge_cv_rows(cv.get(section, []), converted, key_fields)
    merged.sort(key=lambda r: str(r.get("date") or ""), reverse=True)
    return merged


# --- Shapes for the table editors ----------------------------------------------------------
def table_frame(rows, columns):
    """A DataFrame for st.data_editor with one column per field, typed from what the rows
    actually hold: a column whose values are all booleans stays boolean (so a tick box keeps
    working and never round-trips into the string "False", which is truthy), an all-numeric
    one stays numeric, and everything else is text.

    Lives here rather than in a page because it is plain pandas -- no Streamlit -- and
    because a page editing a list-of-dict store needs both halves of the round trip."""
    frame = pd.DataFrame([{c: row.get(c, "") for c in columns} for row in rows], columns=columns)
    for col in columns:
        values = [v for v in frame[col] if v not in ("", None) and not _is_blank(v)]
        if values and all(isinstance(v, bool) for v in values):
            frame[col] = frame[col].apply(bool)
        elif values and all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in values):
            frame[col] = pd.to_numeric(frame[col], errors="coerce")
        else:
            frame[col] = frame[col].apply(lambda v: "" if _is_blank(v) else str(v))
    return frame


def _is_blank(value):
    return value is None or (isinstance(value, float) and pd.isna(value))


def table_rows(frame, columns, required=None):
    """`table_frame`'s inverse: back to a list of dicts, dropping rows left entirely blank
    (st.data_editor's dynamic mode always leaves one at the end) and any row with nothing in
    the column that identifies it. Numbers come back as ints where they are whole, so the
    JSON doesn't fill up with 2026.0."""
    required = required or (columns[0] if columns else None)
    rows = []
    for record in frame.to_dict("records"):
        row = {}
        for col in columns:
            value = record.get(col, "")
            if _is_blank(value):
                value = ""
            elif isinstance(value, bool):
                pass
            elif isinstance(value, (int, float)):
                value = int(value) if float(value).is_integer() else float(value)
            else:
                value = str(value).strip()
            row[col] = value
        if required and not str(row.get(required, "")).strip():
            continue
        rows.append(row)
    return rows


# --- The Publications & Courses editors --------------------------------------------------
# Every Publications & Courses editor has a "date" and/or "projects" column rendered as a DateColumn /
# MultiselectColumn -- a date picker instead of free-typed text, and a pick-from-the-tracker
# multiselect instead of a comma-separated string. num_rows has to stay "fixed" once a
# list-valued column (MultiselectColumn) is involved: Streamlit's dynamic row-adding assigns a
# new row with df.loc[i, :] = [...], which pandas can't do when one of those values is itself
# a list. So a fixed pool of blank rows is appended up front instead, and row deletion
# piggybacks on a plain 🗑 checkbox column rather than num_rows="dynamic"'s built-in
# row-selection checkboxes (same trick the Overview page's Week editor uses).
N_BLANK_ROWS = 6


def tagged_editor_frame(rows, columns):
    if "preprint" in columns:
        # table_frame only keeps a column boolean when EVERY non-blank value already is one --
        # a store where nobody has ticked it yet would otherwise read as all-blank text, and
        # CheckboxColumn needs real booleans to render as ticks rather than a text column.
        rows = [{**row, "preprint": bool(row.get("preprint"))} for row in rows]
    frame = table_frame(rows, columns)
    if "date" in columns:
        frame["date"] = pd.Series([date_to_cell(v) for v in frame["date"]],
                                  index=frame.index, dtype=object)
    if "projects" in columns:
        frame["projects"] = pd.Series([tags_to_cell(v) for v in frame["projects"]],
                                      index=frame.index, dtype=object)
    # A NumberColumn needs a numeric dtype even while every row is still blank, and blank has
    # to stay NaN: it saves back as "", not 0.
    numeric = [c for c in ("days", "hours") if c in columns]
    for col in numeric:
        frame[col] = pd.to_numeric(frame[col], errors="coerce").astype(float)
    blank_idx = range(len(frame), len(frame) + N_BLANK_ROWS)
    blanks = {
        col: pd.Series([float("nan")] * N_BLANK_ROWS, index=blank_idx) if col in numeric
        else pd.Series(
            [[] for _ in range(N_BLANK_ROWS)] if col == "projects"
            else [None] * N_BLANK_ROWS if col == "date"
            else [False] * N_BLANK_ROWS if col == "preprint"
            else [""] * N_BLANK_ROWS,
            index=blank_idx, dtype=object)
        for col in columns
    }
    frame = pd.concat([frame, pd.DataFrame(blanks, index=blank_idx)])
    frame.insert(0, "🗑", False)
    return frame


def cell_text(value):
    """An editor cell as text, "" for a blank of any kind."""
    v = "" if value is None else str(value).strip()
    return "" if v in ("nan", "None", "NaT") else v


def unreadable_cells(rows):
    """{(row position, column): stored value} for each date that isn't one and each days/hours
    that isn't a number. The editor can only show these as blank."""
    def unreadable(col, value):
        if col == "date":
            return date_to_cell(value) is None
        return pd.isna(pd.to_numeric(value, errors="coerce"))

    return {(i, col): row[col] for i, row in enumerate(rows) for col in ("date", "days", "hours")
            if cell_text(row.get(col)) and unreadable(col, row[col])}


def tagged_editor_rows(edited, columns, required, originals=()):
    """tagged_editor_frame's inverse: drop ticked rows, convert 'date'/'projects' cells back
    to the text that gets stored, then hand off to table_rows.

    Also returns how many filled-in rows have nothing in `required`: table_rows drops
    those without a word, so a caller must not save while there are any.

    `originals` are the rows the frame was built from: an unreadable days/hours in one is
    kept unless a number was typed over it, not erased by its blank cell. A date nobody
    changed keeps its stored text, so "2026-03" doesn't become "2026-03-01"."""
    edited = edited.copy()
    for (i, col), value in unreadable_cells(originals).items():
        if col != "date" and col in columns and pd.isna(edited[col].iloc[i]):
            edited[col] = edited[col].astype(object)
            edited.iat[i, edited.columns.get_loc(col)] = value
    if "date" in columns:
        dates = [date_from_cell(v) for v in edited["date"]]
        for i, row in enumerate(originals):
            if dates[i] == date_from_cell(date_to_cell(row.get("date"))):
                dates[i] = cell_text(row.get("date"))
        edited["date"] = dates
    ticked = edited["🗑"].fillna(False).astype(bool)
    edited = edited.loc[~ticked].drop(columns="🗑")
    if "projects" in columns:
        edited["projects"] = [tags_from_cell(v) for v in edited["projects"]]
    untitled = sum(
        not cell_text(record[required])
        and any(record[c] is not False and cell_text(record[c]) for c in columns)
        for record in edited.to_dict("records"))
    return table_rows(edited, columns, required=required), untitled


# --- Output counts -------------------------------------------------------------------------
# A CV's conference list is usually "the ones worth naming, plus N more" -- cv_data.json keeps
# that as one row with note "count only" and the number in its title. Counting rows would
# quietly under-report by 13, so the number is read out of the row instead, in the one place
# both the tiles and the chart ask.
def rollup_count(row):
    """How many contributions a row actually stands for: 1, unless it is a 'count only'
    roll-up, in which case the first number in its title."""
    if str(row.get("note", "")).strip().lower() != "count only":
        return 1
    match = re.search(r"\d+", str(row.get("title", "")))
    return int(match.group()) if match else 1


def cv_output_counts(publications, conferences):
    """The headline output numbers, counted from the lists themselves so they move when a new
    paper or poster is logged instead of being retyped into the CV."""
    pubs = list(publications or [])
    papers = [p for p in pubs if str(p.get("type", "article")).lower() != "preprint"]
    confs = list(conferences or [])
    posters = sum(rollup_count(c) for c in confs
                  if str(c.get("type", "")).lower() not in ("oral", "talk"))
    talks = sum(rollup_count(c) for c in confs
                if str(c.get("type", "")).lower() in ("oral", "talk"))
    return {
        "papers": len(papers),
        "first_author": sum(1 for p in papers if p.get("first_author")),
        "preprints": len(pubs) - len(papers),
        "posters": posters, "talks": talks, "contributions": posters + talks,
    }


def cv_delivered_tools(gains):
    """Tools and Special Projects whose Gains-tracked state is Delivered or In use -- read
    the same way the Gains page counts them (kcache.load_expected_gains()["developments"]),
    so the CV's output tally and the Gains page can never disagree about what's been
    delivered. Retired developments don't count, as in that page's headline numbers."""
    developments = gains["developments"]
    developments = developments[~developments["retired"]]

    def rows_for(state):
        subset = developments[developments["state"] == state]
        names = [(str(project), "Special Project" if str(category) == "Special Project"
                                  else "Tool / AI Skill")
                 for project, category in zip(subset["Project"], subset["Category"])]
        return sorted(names)

    delivered = rows_for("Delivered")
    # A delivered project that isn't finished counts in both, as on the Gains page.
    both = ([] if "still_developing" not in developments else
            [(str(p), "Special Project")
             for p in developments.loc[developments["still_developing"], "Project"]])
    in_use = sorted(rows_for("In use") + both)
    return {"delivered": len(delivered), "in_use": len(in_use), "both": len(both),
            "delivered_names": delivered, "in_use_names": in_use}


# --- The CV's "current role" numbers, read live from the tracker ---------------------------
def _period_key_from_text(value):
    """The tools inventory's own 'Built in' spelling -> the label discover_periods uses, so
    the two join: '2025/2026' or '2025-2026' -> '2025–2026' (en dash), and a single '2025' ->
    '2025'. Both spellings matter -- a reporting period that runs on a fiscal year is written
    with two years, one that runs on the calendar with one."""
    years = re.findall(r"\d{4}", str(value or ""))
    if len(years) >= 2:
        return f"{years[0]}–{years[1]}"
    return years[0] if years else ""


def tools_built_by_period(tools_df):
    """period label -> names of the tools built in it. Retired tools (Deprecated or Evolved to
    other tool) are left out, the same call the Tools page's own counts make: a retired tool
    isn't something the service has."""
    built = {}
    if tools_df is None or not len(tools_df):
        return built
    status = tools_df.get("Status", pd.Series("", index=tools_df.index)).astype(str).str.strip()
    for _, row in tools_df[~status.isin(_RETIREMENT_TAGS_DISPLAY)].iterrows():
        label = _period_key_from_text(row.get("Built in"))
        if label:
            built.setdefault(label, []).append(str(row.get("Name", "")).strip())
    return built


def specials_started_by_period(timelog, periods):
    """period label -> Special Project names whose EARLIEST logged hours fall inside it --
    the time log's own stand-in for tools.xlsx's "Built in" column, which Special Projects
    (goals_df) have no equivalent of: nothing records when one began, only whether/when it
    finished (Completed). A project logged across many periods is counted once, in whichever
    period its very first hour was logged -- the same "counted once, at the start" shape as
    tools_built_by_period, so the two line up when combined into one per-year count.

    This demo's time log rolls up on three keys (project, category, major task), with no
    Special-project-name column at all -- so there's nothing here to start, by construction,
    not a bug to work around."""
    started = {}
    if timelog is None or not len(timelog) or "Special project name" not in timelog.columns:
        return started
    names = timelog["Special project name"].astype(str).str.strip()
    hours = pd.to_numeric(timelog.get("Hours (exact)"), errors="coerce").fillna(0)
    sub = timelog.loc[(names != "") & (hours > 0), ["_week_sort"]].assign(name=names)
    if not len(sub):
        return started
    first_date = sub.groupby("name")["_week_sort"].min()
    for name, date in first_date.items():
        period = next((p for p in periods if p["start"] <= date < p["end"]), None)
        if period is not None:
            started.setdefault(period["label"], []).append(name)
    return {label: sorted(v) for label, v in started.items()}


def delivery_years(year_projects):
    """{tag_key: year label} for every project with a Final Report Sent, from [(period, projects)].
    A carried project has a row, report date included, in more than one year's sheet. It
    counts once: in the year the report was sent, or in the first year whose sheet has the
    date when the project has no row in that year."""
    years = {}
    for period, projects in sorted(year_projects, key=lambda pair: pair[0]["start"]):
        if "Final Report Sent" not in projects.columns:
            continue
        for tag, sent in zip(projects["Project tag"], projects["Final Report Sent"]):
            key = tag_key(tag)
            if key and pd.notna(sent) and (
                    key not in years or period["start"] <= sent < period["end"]):
                years[key] = period["label"]
    return years


def completed_special_projects(goals_df):
    """[(name, reporting year it was completed in)] for the Special Projects with a Completed
    date, the latest first."""
    done = goals_df[goals_df["_finished"]].sort_values("_completed", ascending=False)
    return [(name, reporting_year_label(day))
            for name, day in zip(done["Project"], done["_completed"])]


def cv_role_metrics(periods, load_projects_fn=load_projects, load_meetings_fn=load_meetings,
                    tools_df=None, timelog=None, pause_notes=None, all_pubs=None,
                    all_outputs=None):
    """Everything the CV says about the current role, computed from the live files instead
    of being retyped into the CV: one entry per reporting period, plus the across-period
    totals the headline stats quote.

    Nothing here is stored. The CV's own cv_stats section deliberately holds no service numbers
    (its README says as much) -- those are exactly the figures that go stale in a written CV,
    so the page renders them from this and the CV store never gets a copy that can drift.

    A project carried into the next year is in both years' "projects_total", but the totals
    count it once, and it is delivered (and in the medians) only in its delivery_years year.

    Never raises on a period: a workbook that's locked or malformed is skipped, the same
    tolerance build_project_lookup takes, so one bad file can't blank the page."""
    per_period, groups_all, last_activity = [], set(), None
    tools_by_period = tools_built_by_period(tools_df)
    all_years = project_hours_all_years(periods, timelog, load_projects_fn)
    specials_by_period = specials_started_by_period(timelog, periods)

    loaded = []
    for period in periods:
        try:
            loaded.append((period, load_projects_fn(period["file"], period["sheet"]),
                           load_meetings_fn(period["file"], period["meetings_sheet"])))
        except Exception:
            continue
    delivered_in = delivery_years([(period, projects) for period, projects, _ in loaded])
    all_tags, consulting_tags = [], []

    for period, projects, meetings in loaded:
        def counts_here(tag, label=period["label"]):
            return delivered_in.get(tag_key(tag), label) == label

        df_period = filter_to_period(timelog, period) if timelog is not None else None
        glance = year_at_a_glance(projects, meetings, df_period)
        lead_df = lead_time_table(projects, df_period, period_end=period["end"],
                                  pause_notes=pause_notes, all_years=all_years,
                                  timelog=timelog)
        if len(lead_df):
            lead_df = lead_df[~lead_df["done"] | lead_df["Project tag"].map(counts_here)]
        stats = lead_time_summary(lead_df)

        trigger = projects.get("Project Trigger", pd.Series(dtype=str)).astype(str).str.strip()
        all_tags += list(projects["Project tag"])
        consulting_tags += list(projects.loc[trigger[trigger == "Consulting"].index, "Project tag"])
        delivered = (sum(counts_here(tag) for tag in
                         projects.loc[projects["Final Report Sent"].notna(), "Project tag"])
                     if "Final Report Sent" in projects.columns else 0)
        groups = set(projects.get("Grupo", pd.Series(dtype=str)).dropna()) - {"ADA"}
        groups |= set(meetings.get("Grupo", pd.Series(dtype=str)).dropna()) - {"ADA"}
        groups_all |= groups

        # "Data as of" = the newest tracker date that has actually happened. Capped at today
        # on purpose: a Closing Day can be booked ahead (the bureaucratic close of a project
        # already delivered), and a CV stamped with a date in the future reads as a mistake.
        today = pd.Timestamp.now().normalize()
        for col in DATE_COLS:
            if col in projects.columns and projects[col].notna().any():
                newest = projects.loc[projects[col] <= today, col].max()
                if pd.notna(newest):
                    last_activity = newest if last_activity is None else max(last_activity, newest)

        per_period.append({
            "label": period["label"], "start": period["start"], "end": period["end"],
            "projects_total": glance["projects_total"],
            "active": glance["projects_active"], "concluded": glance["projects_concluded"],
            "delivered": delivered,
            "consulting": int((trigger == "Consulting").sum()),
            "meetings": glance["meetings_total"],
            "groups": len(groups),
            "hours": glance["total_hours"],
            # Two different questions, both asked of the CV: "how long until I get my
            # results" (working -- data in hand to final report, the figure the CV quotes as
            # time to deliver) and "how long from my first email" (total, which includes the
            # queue). Kept apart rather than blended into one number.
            "median_working_days": stats["median_working"],
            "median_total_days": stats["median_total"],
            "median_waiting_days": stats["median_waiting"],
            "delivered_measured": stats["n_delivered"],
            "bands": turnaround_by_size(lead_df),
            "tools": sorted(tools_by_period.get(period["label"], [])),
            "specials": specials_by_period.get(period["label"], []),
            "publications": len((all_pubs or {}).get(period["label"], [])),
            "outputs": cv_outputs_flat(all_outputs, period_label=period["label"]),
        })

    def once(tags):  # rows with no tag can't be matched across years, so each one counts
        return len({tag_key(t) for t in tags if t}) + sum(not t for t in tags)

    totals = {
        "periods": len(per_period),
        "projects_total": once(all_tags),
        "delivered": sum(p["delivered"] for p in per_period),
        "consulting": once(consulting_tags),
        "meetings": sum(p["meetings"] for p in per_period),
        "groups": len(groups_all),
        "tools": sum(len(names) for names in tools_by_period.values()),
        "publications": sum(p["publications"] for p in per_period),
        "outputs": sum(len(p["outputs"]) for p in per_period),
        "since": min((p["start"] for p in per_period), default=None),
        "as_of": last_activity,
    }
    return {"periods": per_period, "totals": totals, "promoted": promoted_pairs(tools_df)}


def cv_role_trend(metrics, gains_developments=None):
    """cv_role_metrics' per-period rows, reshaped into year-ordered columns for charting
    growth across years instead of reading it off the year-by-year table.

    cv_role_metrics returns periods newest-first (discover_periods' own order, built for a
    "latest year" headline); a trend reads left-to-right as time moving forward, so this
    flips to oldest-first. Returns {} when there's nothing to chart (no periods at all).

    `gains_developments` is load_expected_gains(...)["developments"] (Project/Category/state,
    one row per catalogued tool or Special Project) -- optional, since it comes from a
    separate workbook that can be locked or missing. When given, adds a "portfolio" column:
    per period, how many of that period's tools-built + Special-Projects-started are, as of
    TODAY, Delivered / In use / not yet either ("Potential") -- not what their state was back
    then (this workbook keeps no history), but what a thing started in year Y has become
    since. A tool with no row in the gains workbook (not yet catalogued there) counts as
    "Potential", the same default _decide_state falls back to for anything untracked. A
    time-log project name with no row there is left out: it is not a project, or a name a
    rename made outside the app left behind. A promoted project (metrics["promoted"])
    is one development, counted in the year its hours start, or in its tool's Built in year
    if none are logged; so is a promoted tool whose project was deleted. A retired development (its "retired" column) is left out altogether."""
    periods = metrics["periods"]
    if not periods:
        return {}
    oldest_first = list(reversed(periods))
    trend = {
        "labels": [p["label"] for p in oldest_first],
        "projects_total": [p["projects_total"] for p in oldest_first],
        "projects_distinct": metrics["totals"]["projects_total"],  # a carried project once
        "delivered": [p["delivered"] for p in oldest_first],
        "bands": [
            {"label": band["label"], "range_label": band["range_label"],
             "median_days": [p["bands"][i]["median_days"] for p in oldest_first],
             "n": [p["bands"][i]["n"] for p in oldest_first]}
            for i, band in enumerate(oldest_first[0]["bands"])
        ],
    }
    if gains_developments is not None:
        state_by_variant = {}
        for project, state in zip(gains_developments["Project"], gains_developments["state"]):
            for variant in _name_variants(project):
                state_by_variant[variant] = state

        def state_of(name):
            for variant in _name_variants(name):
                if variant in state_by_variant:
                    return state_by_variant[variant]
            return "Potential"

        retired = gains_developments.get(
            "retired", pd.Series(False, index=gains_developments.index)).astype(bool)
        retired_names = set().union(
            *(_name_variants(n) for n in gains_developments.loc[retired, "Project"]))

        def catalogued(name):
            return bool(_name_variants(name) & state_by_variant.keys())

        # Either name of a promoted pair -> what gains.xlsx calls it: the project's name, or the
        # tool's once the project is deleted.
        tag_of = {v: name if catalogued(name) and not catalogued(tag) else tag
                  for name, tag in metrics.get("promoted", [])
                  for v in _name_variants(name) | _name_variants(tag)}

        def promoted_as(name):
            return next((tag_of[v] for v in _name_variants(name) if v in tag_of), None)

        started = {}  # tag -> period label; the project's hours first, then the tool's Built in
        for column in ("specials", "tools"):
            for p in oldest_first:
                for tag in map(promoted_as, p[column]):
                    if tag:
                        started.setdefault(tag, p["label"])

        portfolio = []
        for p in oldest_first:
            names = [n for n in p["tools"] if not promoted_as(n)]
            names += [n for n in p["specials"] if not promoted_as(n) and catalogued(n)]
            names += [tag for tag, label in started.items() if label == p["label"]]
            names = [n for n in names if not _name_variants(n) & retired_names]
            states = [state_of(n) for n in names]
            portfolio.append({
                "label": p["label"], "names": names,
                "delivered": states.count("Delivered"), "in_use": states.count("In use"),
                "potential": states.count("Potential"),
            })
        trend["portfolio"] = portfolio
    return trend


def category_share_trend(df, periods, category_order):
    """The same "mix of time" question fig_category_share_stacked answers for one period --
    what share of logged hours went to Projects vs Tools vs Special Projects vs admin/other
    -- reshaped across every reporting period instead of just the one currently selected, so
    a shift in the mix shows up as a trend rather than a snapshot. Reuses filter_to_period and
    the same groupby/reindex fig_category_share_stacked itself runs per period, just once per
    period instead of once.

    Periods come in newest-first (discover_periods' own order); flips to oldest-first for a
    left-to-right trend, same as cv_role_trend. A period with no hours logged in the time log
    AT ALL (the time log not yet covering that far back, rather than a category genuinely
    going untouched) is dropped from the trend entirely -- an empty bar next to real ones
    reads as "nothing happened that year" rather than "not tracked yet" -- and its label is
    kept in "dropped" instead, so the page can say so. A category with SOME hours logged that
    period but none in a particular category still gets 0 for it (not dropped), so every
    period's stack has the same set of segments to compare across years. Returns {} when
    there's nothing left to chart at all."""
    if not periods:
        return {}
    oldest_first = list(reversed(periods))
    per_period = [
        filter_to_period(df, period).groupby("Category")["Hours (exact)"].sum()
            .reindex(category_order, fill_value=0)
        for period in oldest_first
    ]
    table = pd.DataFrame(per_period, index=[p["label"] for p in oldest_first])
    has_hours = table.sum(axis=1) > 0
    dropped = table.index[~has_hours].tolist()
    table = table.loc[has_hours]
    if table.empty:
        return {}
    pct = table.div(table.sum(axis=1), axis=0) * 100
    return {
        "labels": table.index.tolist(),
        "dropped": dropped,
        "categories": [
            {"name": cat, "hours": table[cat].tolist(), "pct": pct[cat].tolist()}
            for cat in category_order if cat in table.columns
        ],
    }


def cv_html_with_live_metrics(metrics, src=None):
    """A hand-built standalone CV page (Data/CV_dashboard.html, if one is there) with its live
    figures filled in from `cv_role_metrics`. That file already marks them -- every number
    the dashboard owns is a `data-metric` span, read at load time out of a JSON block the
    page carries -- so refreshing it means rewriting that one block, not the page.

    Returns the HTML text for the caller to offer as a download. A copy with no metrics block
    (an older or hand-trimmed page) comes back unchanged rather than failing: the page is
    still perfectly valid, it just has nothing live in it."""
    src = Path(src or CV_HTML_PATH)
    html = src.read_text(encoding="utf-8")
    totals = metrics["totals"]
    as_of = totals.get("as_of")
    # These keys are a contract with the CV page itself: each one has to match a
    # `data-metric="..."` attribute in Data/CV_dashboard.html, or that number simply never
    # gets filled in (silently -- the page stays valid either way). Rename one here and you
    # must rename it there in the same commit.
    live = {
        "org_deliverables_total": totals["delivered"],
        "org_projects_total": totals["projects_total"],
        "org_tools_total": totals["tools"],
        "org_updated": pd.Timestamp(as_of).strftime("%d %b %Y") if as_of is not None else "",
    }
    block = json.dumps(live, ensure_ascii=False)
    updated, n = re.subn(
        r'(<script type="application/json" id="cv-metrics">).*?(</script>)',
        lambda m: m.group(1) + block + m.group(2), html, count=1, flags=re.DOTALL,
    )
    return updated if n else html


def cv_html_to_pdf(html):
    """`cv_html_with_live_metrics`'s output, rendered to PDF bytes.

    A headless Chromium instance (Playwright) opens the HTML and runs its own print-to-PDF --
    a real Chromium print pass, so it sees the same CSS a browser would (custom properties,
    grid/flex -- nothing to special-case) and fires the page's own beforeprint/afterprint
    script, which is what forces every collapsed <details> open before printing (see the CSS
    block's own comment in the HTML for why that can't be done with CSS alone). Tried
    WeasyPrint first since it is the lighter dependency, but it doesn't actually import on
    Windows without a separate GTK3 runtime install -- confirmed by installing it and running
    it -- so this uses Playwright instead, which bundles its own browser.

    Playwright isn't installed by default; the caller is expected to catch whatever it raises
    (a plain import failure, or its own Error/TimeoutError) and degrade gracefully, the same
    as every other optional export on the CV page."""
    import asyncio
    import sys

    from playwright.sync_api import sync_playwright

    # Windows only: Playwright's background driver launches Chromium as a subprocess, which
    # asyncio can only do under a ProactorEventLoop -- a SelectorEventLoop raises a bare
    # `NotImplementedError()` with no message at all. Streamlit's own Tornado server doesn't
    # force Selector in the version this was written against, but something else earlier in
    # the process importing Tornado's Windows compat shims can still leave the *process-wide*
    # event loop policy on Selector by the time this runs. Resetting the policy here is cheap
    # and safe -- it only affects event loops created after this point, not ones already
    # running (Streamlit's server loop included).
    if sys.platform == "win32" and hasattr(asyncio, "WindowsProactorEventLoopPolicy"):
        asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())

    with sync_playwright() as p:
        browser = p.chromium.launch()
        try:
            page = browser.new_page()
            page.emulate_media(color_scheme="light")
            page.set_content(html, wait_until="load")
            return page.pdf(format="A4", print_background=True, margin={
                "top": "15mm", "bottom": "15mm", "left": "12mm", "right": "12mm"})
        finally:
            browser.close()


# --- Quick-add for the project tracker -----------------------------------------------------
# "Hours in Timesheet" holds live Excel formulas in the project sheet (confirmed by inspecting
# the sheet with openpyxl, data_only=False) -- a pandas-based rewrite of the whole sheet
# would flatten every row's formula to a frozen static number. These functions use openpyxl
# to touch only the one row being added or edited, leaving every other cell -- formulas
# included -- untouched.
def _row_is_empty(ws, row, n_cols):
    """A row counts as empty only if EVERY column in it is blank -- checking just one
    column (e.g. Project tag) is unsafe, since that column can be legitimately blank on a
    real row (a one-off meeting with no project tag, for instance) while other columns on
    that same row still hold real data."""
    return all(ws.cell(row=row, column=c).value in (None, "") for c in range(1, n_cols + 1))


def append_project_row(xlsx_path, sheet_name, values):
    """Write one new row into the first empty row of a project-tracker sheet, adding one at
    the end when there is none. `values` is {column: value} for hand-typed columns only; any
    column not included (e.g. a formula column) is left blank."""
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb[sheet_name]
    headers = [cell.value for cell in ws[1]]
    n_cols = len(headers)

    target_row = 2
    while not _row_is_empty(ws, target_row, n_cols):
        target_row += 1

    for col_name, value in values.items():
        if col_name in headers and value not in (None, ""):
            ws.cell(row=target_row, column=headers.index(col_name) + 1, value=value)
    wb.save(xlsx_path)


# Only "Hours in Timesheet" is genuinely formula-driven. "Number of Meetings" was long treated
# as one too, but inspecting every KPI*.xlsx sheet (openpyxl, data_only=False) shows it
# holds hand-typed numbers -- at most a typed sum like "=2+1", which is shorthand, not a live
# link. It feeds the complexity bubble chart's y-axis, so it is editable (see
# update_project_row's caller, which only writes it when the value actually changed).
PROJECT_FORMULA_COLS = {"Hours in Timesheet"}


def project_field_options(periods, col):
    """Distinct historical values for `col` across every period's project sheet, to
    populate a dropdown (with a free-text field alongside it for a genuinely new value)."""
    values = set()
    for p in periods:
        proj = load_projects(p["file"], p["sheet"])
        if col in proj.columns:
            values |= set(proj[col].dropna().astype(str).str.strip())
    # "nan"/"None" survive dropna() as literal strings when a blank round-trips through
    # pandas, and would otherwise show up as a pickable option (same guard as
    # meeting_field_options).
    return sorted(v for v in values if v and v.lower() not in ("nan", "none"))


def meeting_field_options(periods, col):
    """Distinct historical values for `col` across every period's MEETINGS sheet -- the
    consultation-meeting counterpart of project_field_options, so a field like "Meeting
    Outputs" can offer what's already been used (including from older periods) instead of
    being typed from scratch every time."""
    values = set()
    for p in periods:
        meetings = load_meetings(p["file"], p["meetings_sheet"])
        if col in meetings.columns:
            values |= set(meetings[col].dropna().astype(str).str.strip())
    return sorted(v for v in values if v and v.lower() != "nan")


def update_project_row(xlsx_path, sheet_name, project_tag, values):
    """Update specific hand-maintained columns of an EXISTING project row (found by its
    Project tag) in place. Refuses to touch Hours in Timesheet -- that one is a live Excel
    formula (see append_project_row) -- or a tag that isn't found."""
    bad = set(values) & PROJECT_FORMULA_COLS
    if bad:
        raise ValueError(f"Refusing to overwrite live formula column(s): {', '.join(sorted(bad))}.")

    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb[sheet_name]
    headers = [cell.value for cell in ws[1]]
    tag_col = headers.index("Project tag") + 1

    target_row = next(
        (row for row in range(2, ws.max_row + 1)
         if str(ws.cell(row=row, column=tag_col).value or "").strip() == project_tag.strip()),
        None,
    )
    if target_row is None:
        raise ValueError(f'Project tag "{project_tag}" not found in {sheet_name}.')

    for col_name, value in values.items():
        if col_name in headers:
            # openpyxl's own Worksheet.cell(value=...) treats value=None as "no value
            # supplied" and leaves the existing cell untouched -- it can set or change a
            # cell but can never clear one that way. Setting .value directly has no such
            # special-case, so a deliberate None (clearing a date, or an edited-to-blank
            # field) actually clears the cell instead of silently keeping the old value.
            ws.cell(row=target_row, column=headers.index(col_name) + 1).value = value
    wb.save(xlsx_path)


AUTO_HOURS_COL = "Hours (auto)"


def sync_auto_hours_column(xlsx_path, sheet_name, projects, df_period=None):
    """Write the same time-log-preferring hours used throughout the dashboard (see
    project_hours_with_source) into a dedicated 'Hours (auto)' column -- added at the end
    of the sheet if it doesn't exist yet. Deliberately a SEPARATE column rather than
    overwriting 'Hours in Timesheet': that one may hold a real (if currently just a simple
    typed formula) Timesheet-linked value, and overwriting it would destroy that permanently
    with no way back. This only ever touches the 'Hours (auto)' column -- nothing else on
    the sheet, formulas included, is affected. Explicit/on-demand (a button click), not run
    automatically on every page load, so the file is never written to just from viewing."""
    hours_by_tag, _source = project_hours_with_source(projects, df_period)

    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb[sheet_name]
    headers = [cell.value for cell in ws[1]]

    if AUTO_HOURS_COL in headers:
        col_idx = headers.index(AUTO_HOURS_COL) + 1
    else:
        col_idx = len(headers) + 1
        ws.cell(row=1, column=col_idx, value=AUTO_HOURS_COL)

    tag_col = headers.index("Project tag") + 1
    for row in range(2, ws.max_row + 1):
        tag = str(ws.cell(row=row, column=tag_col).value or "").strip()
        if not tag:
            continue
        if tag in hours_by_tag:
            ws.cell(row=row, column=col_idx, value=round(hours_by_tag[tag], 2))
    wb.save(xlsx_path)


def append_meeting_row(xlsx_path, sheet_name, values):
    """Append one new row to a meetings sheet (no formula columns there, so this just
    finds the first fully-empty row and writes into it)."""
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb[sheet_name]
    headers = [cell.value for cell in ws[1]]
    n_cols = len(headers)

    target_row = 2
    while not _row_is_empty(ws, target_row, n_cols):
        target_row += 1
    for col_name, value in values.items():
        if col_name in headers and value not in (None, ""):
            ws.cell(row=target_row, column=headers.index(col_name) + 1, value=value)
    wb.save(xlsx_path)


def effective_received_date(projects):
    """The date a project counts as 'received' for the monthly received/workload view.
    Normally that's Register Project -- but an "Inherited Project" was already
    registered (by whoever had it before the current owner) long before it reached them, so using that
    date would attribute it to a month before their involvement even started. For
    Project Trigger == "Inherited Project", use Begining (when they actually started the
    work) instead. General and automatic by trigger type, not a per-project list -- any
    future inherited project is handled the same way with no override needed."""
    received = projects["Register Project"].copy()
    if "Project Trigger" in projects.columns and "Begining" in projects.columns:
        is_inherited = projects["Project Trigger"] == "Inherited Project"
        received = received.where(~is_inherited, projects["Begining"])
    return received


def effective_workload_start(projects):
    """When a project starts counting as open/active (the Year tab's workload line and the
    Month tab's active-projects list): First User Meeting/Shared Data, falling back to
    Begining, then Register Project. Inherited Projects are the exception: their
    first-meeting and registration dates belong to whoever had the project before, so --
    same principle as effective_received_date -- they only start counting at Begining
    (when Begining is filled in; otherwise the normal chain still applies)."""
    start = projects["First User Meeting/Shared Data"].copy()
    if "Begining" in projects.columns:
        start = start.fillna(projects["Begining"])
    start = start.fillna(projects["Register Project"])
    if "Project Trigger" in projects.columns and "Begining" in projects.columns:
        inherited = (projects["Project Trigger"] == "Inherited Project") & projects["Begining"].notna()
        start = start.where(~inherited, projects["Begining"])
    return start


def workload_dates(projects):
    """(start, end) of the time each project counts as current work -- the Year tab's workload
    line and the Month tab's active list. Start is effective_workload_start, blank for a
    Consulting row so it never counts. End is Final Report Sent whenever it is dated, even
    after Closing Day; with no report, Closing Day."""
    start = effective_workload_start(projects)
    if "Project Trigger" in projects.columns:
        start = start.where(projects["Project Trigger"] != "Consulting")
    end = projects["Final Report Sent"]
    if "Closing Day" in projects.columns:
        end = end.fillna(projects["Closing Day"])
    return start, end


def effective_closing_date(projects):
    """The date a project counts as administratively closed, for the turnaround/Timesheet-
    tracking math: normally Closing Day, but if Final Report Sent was logged *after* it
    (the report trailed the recorded close -- e.g. hours kept being logged under the
    project after Closing Day was set), use Final Report Sent instead so the tracked span
    isn't understated by a Closing Day that didn't actually mark the end of the work.
    Doesn't change whether a project counts as concluded (that's still Closing Day's mere
    presence, everywhere else) -- only which date the duration is measured to."""
    closing = projects["Closing Day"].copy()
    if "Final Report Sent" in projects.columns:
        report = projects["Final Report Sent"]
        later_report = closing.notna() & report.notna() & (report > closing)
        closing = closing.where(~later_report, report)
    return closing


def project_hours_with_source(projects, df_period=None):
    """Per-project hours, as {project_tag: hours} and {project_tag: source}, source being
    'time log' or 'Timesheet'. Prefers the personal time log (`df_period`, already filtered to
    the relevant reporting period) for any project it covers -- this updates live as hours
    get logged -- and falls back to the project tracker's own 'Hours in Timesheet' column
    (clipped at 0: a just-registered project can show a stale negative/blank value before
    Timesheet settles) for a project the time log doesn't cover, e.g. one from a period that
    predates the time log entirely. A tag on two rows of the sheet gets their Timesheet hours
    added. This is one year's hours: the 'year at a glance' cards show them, and the 'Hours by
    project' chart adds them up over the years (project_hours_overall).

    Only tags the PROJECT TRACKER has registered count. The time log's Project column is not
    a list of projects -- it is where every hour goes, projects and non-projects alike (org
    and admin time, consulting, training, seminars, personal-organisation work), plus the
    occasional mistagged entry that was never registered anywhere. Those are real work and
    they belong in the Week/Month/Year hour views; they are not projects, and a bar for one
    of them sitting in "Hours by project" said they were. This is the same rule "Projects
    touched" and "Active/concluded" already use -- deliberately the rule rather than a list
    of bucket names to exclude, which is what the previous hardcoded trio had become: it went
    stale the moment a new bucket was added, and silently let it through."""
    registered = {str(t).strip() for t in projects["Project tag"] if str(t).strip()}
    timesheet_hours = pd.to_numeric(projects.get("Hours in Timesheet"), errors="coerce").fillna(0).clip(lower=0)
    timesheet_hours.index = [str(t).strip() for t in projects["Project tag"]]
    timesheet_hours = timesheet_hours.groupby(level=0).sum()

    timelog_hours = pd.Series(dtype=float)
    if df_period is not None and len(df_period):
        logged = df_period.copy()
        logged["Project"] = logged["Project"].astype(str).str.strip()
        timelog_hours = (
            logged[logged["Project"].isin(registered)]
            .groupby("Project")["Hours (exact)"].sum()
        )

    hours, source = {}, {}
    for tag in sorted(registered):
        tl = timelog_hours.get(tag, 0.0)
        if tl > 0:
            hours[tag], source[tag] = tl, "time log"
        else:
            hours[tag], source[tag] = timesheet_hours.get(tag, 0.0), "Timesheet"
    return hours, source


def project_hours_all_years(periods, timelog, load_projects_fn=load_projects):
    """{tag_key: {year label: (hours, source)}} for every year a project has hours in, each
    year worked out by project_hours_with_source. A workbook that can't be read is skipped,
    as build_project_lookup does."""
    years = {}
    for period in sorted(periods, key=lambda p: p["start"]):
        try:
            projects = load_projects_fn(period["file"], period["sheet"])
        except Exception:
            continue
        df_period = filter_to_period(timelog, period) if timelog is not None else None
        hours, source = project_hours_with_source(projects, df_period)
        for tag, value in hours.items():
            if value > 0:
                years.setdefault(tag_key(tag), {})[period["label"]] = (value, source[tag])
    return years


def project_hours_overall(projects, df_period=None, all_years=None):
    """project_hours_with_source for the projects of one year, with each one's hours summed
    over all its years (`all_years`, from project_hours_all_years).

    Returns (hours, source, split): split is {tag: "26h35min: 5h in 2025, 21h35min in 2026"}, for projects with hours in more than one year only."""
    hours, source = project_hours_with_source(projects, df_period)
    split = {}
    for tag in hours:
        years = (all_years or {}).get(tag_key(tag))
        if not years:
            continue
        hours[tag] = sum(value for value, _ in years.values())
        source[tag] = " + ".join(sorted({name for _, name in years.values()}))
        if len(years) > 1:
            split[tag] = f"{format_hm(hours[tag])}: " + ", ".join(
                f"{format_hm(value)} in {label}" for label, (value, _) in years.items())
    return hours, source, split


ATTENTION_QUIET_DAYS = 21       # ~3 weeks with no logged hours before a project counts as quiet
ATTENTION_CLOSE_GRACE_DAYS = 7  # grace after a report goes out before chasing its Closing Day


def not_carried_on(projects, lookup, year):
    """`projects` (the sheet of `year`) without those that also have a row in a newer year:
    that row says whether the project is closed now. `lookup` is build_project_lookup's,
    which keeps each tag's newest year."""
    newest = [lookup.get(tag_key(tag), {}).get("period", year)
              for tag in projects["Project tag"]]
    return projects[[label == year for label in newest]]


def project_attention(projects, timelog=None, quiet_days=ATTENTION_QUIET_DAYS, today=None):
    """Open projects that look like they need a nudge, newest problem first.

    Three things get flagged, all derived from data already tracked -- no new columns:
      * "not started"  -- work was due to begin but no hours have ever been logged
      * "quiet"        -- hours were logged once, but not in the last `quiet_days`
      * "to close"     -- the final report went out but Closing Day is still blank

    A project with a Closing Day is finished and never appears. Projects whose Begining is
    still in the future are ignored (they aren't late, they haven't started). `timelog` is
    the whole time log, not one year's: a carried project's last hours can be from the year
    before. Pass an old year's sheet through not_carried_on first. Returns a
    DataFrame with Project tag, kind, detail, last_activity and days (the staleness used
    for sorting); empty when everything is moving."""
    today = today if today is not None else pd.Timestamp.now().normalize()

    last_activity = {}
    if timelog is not None and len(timelog) and "_week_end" in timelog.columns:
        worked = timelog[timelog["Hours (exact)"] > 0]
        last_activity = worked.groupby("Project")["_week_end"].max().to_dict()

    rows = []
    for _, p in projects.iterrows():
        tag = str(p.get("Project tag") or "").strip()
        if not tag:
            continue
        report, closing, begun = p.get("Final Report Sent"), p.get("Closing Day"), p.get("Begining")

        if pd.notna(closing):
            continue  # concluded

        if pd.notna(report):
            days = (today - report).days
            if days >= ATTENTION_CLOSE_GRACE_DAYS:
                rows.append({"Project tag": tag, "kind": "to close",
                             "detail": f"Report sent {format_days(days)} ago — Closing Day still blank",
                             "last_activity": report, "days": days})
            continue

        # A standing advisory thread has no work start to chase, so it is never "not started"
        # or "quiet" (lead_time_table skips it too). A sent report still asks to be closed.
        if str(p.get("Project Trigger") or "").strip() == "Consulting":
            continue

        if pd.notna(begun) and begun > today:
            continue  # scheduled to start later, not late

        last = last_activity.get(tag)
        if last is None or pd.isna(last):
            if pd.isna(begun):
                continue
            days = (today - begun).days
            if days >= quiet_days:
                rows.append({"Project tag": tag, "kind": "not started",
                             "detail": f"Began {format_days(days)} ago, no hours ever logged",
                             "last_activity": pd.NaT, "days": days})
        else:
            days = (today - last).days
            if days >= quiet_days:
                rows.append({"Project tag": tag, "kind": "quiet",
                             "detail": f"No hours logged for {format_days(days)}",
                             "last_activity": last, "days": days})

    attention = pd.DataFrame(rows, columns=["Project tag", "kind", "detail", "last_activity", "days"])
    return attention.sort_values("days", ascending=False).reset_index(drop=True) if len(attention) else attention


LEAD_TIME_MAX_DAYS = 730  # a stage longer than ~2 years is a data-entry error, not a lead time
PAUSE_MIN_WEEKS = 1  # a single empty week between two active ones already reads as stopped


def project_activity(df_period):
    """Per-project weekly activity from the personal time log: when work really started and
    stopped, regardless of what the tracker's Timesheet-fed 'Begining' says.

    Returns {project: {"first": ts, "last_end": ts, "n_active": int, "gaps": [...]}} where
    `first` is the start of the first week with logged hours, `last_end` the end of the last
    one, `n_active` the number of distinct weeks with hours, and `gaps` the pauses — runs of
    >= PAUSE_MIN_WEEKS consecutive empty weeks strictly between two active weeks, each as
    {"start": ts, "end": ts, "weeks": int} (end = last day of the empty run). A 0h row (what
    a send leaves when a row's time is refiled) is not activity."""
    activity = {}
    if df_period is None or not len(df_period):
        return activity
    worked = df_period[df_period["Hours (exact)"] > 0]
    for project, weeks in worked.groupby("Project")["_week_sort"].unique().items():
        weeks = sorted(pd.Timestamp(w) for w in weeks)
        gaps = []
        for prev, nxt in zip(weeks, weeks[1:]):
            missing = int((nxt - prev).days // 7) - 1
            if missing >= PAUSE_MIN_WEEKS:
                gaps.append({"start": prev + pd.Timedelta(7, "D"),
                             "end": nxt - pd.Timedelta(1, "D"), "weeks": missing})
        activity[str(project)] = {
            "first": weeks[0], "last_end": weeks[-1] + pd.Timedelta(6, "D"),
            "n_active": len(weeks), "gaps": gaps,
        }
    return activity


def lead_time_table(projects, df_period=None, period_end=None, pause_notes=None, all_years=None,
                    timelog=None):
    """Per-project turnaround, computed from the tracker's own date columns rather than its
    'Lead Time: Request to Project Start' column (which is a Notion text field, usually
    blank, and holds a date rather than a duration).

    Two stages per project, both from the tracker's dates (the formal record):
      waiting  = first contact -> Begining   (request sitting before work starts)
      working  = Begining -> Final Report Sent (or -> today while still running)
    These (`working_days`, `total_days`, `done`, `work_end`) are the real-work metric the
    medians below are built on, and don't change based on Closing Day.

    `admin_done` / `bar_end` are the administrative counterpart, used only by the chart to
    draw the bar itself as Begining -> Closing Day (or -> today while not yet closed) --
    the formal Timesheet record, kept deliberately separate from the real-work math above.

    `period_end` caps that "today" at the end of the reporting period being reviewed, so a
    closed period doesn't sprout bars into the months after it -- for a period still running
    today comes first and nothing changes.

    'First contact' is First User Meeting/Shared Data, falling back to Register Project.

    Two kinds of row are treated specially, both by Project Trigger rather than by a
    per-project list, so future rows are handled with no override needed:
      Consulting -- dropped entirely. A consulting block (CONSULT_x_y_z) is a standing
                    advisory thread, not a project with a start and a report to deliver,
                    so it has no turnaround to measure. (The workload line in kpi_charts
                    leaves Consulting out for the same reason.)
      Internal   -- kept, and marked `internal` so the chart can draw it muted, but left
                    out of every median by lead_time_summary: internal work has no external
                    user waiting on it, so its days aren't service turnaround.
                    There is also nobody to send a report to, so 'Final Report Sent' stays
                    blank by nature -- its Closing Day ends the working stage instead, and
                    lands in `report`. Without that it would read as still running today,
                    months after it actually wrapped up.

    When `df_period` is given, each row also carries what the personal time log says —
    not replacing the tracker's dates, but annotating them:
      real_start   = start of the first week with logged hours: when work *really* began,
                     which can sit before or after the tracker's Timesheet-fed 'Begining'.
                     NaT when the project has no logged hours — or when it was already
                     active in the log's first-ever week with an earlier 'Begining'
                     (`pre_log` True then: the real start predates the log, so the log
                     can't see it).
      weeks_active = distinct weeks with hours; gaps / weeks_paused = pauses of
                     >= PAUSE_MIN_WEEKS consecutive empty weeks (see project_activity), plus
                     a trailing gap from the last logged week to work_end when that's also
                     >= PAUSE_MIN_WEEKS -- project_activity alone only catches a
                     stop-and-RESTART; a project touched once and never again needs this to
                     show up as paused at all.
    `timelog` (the whole log) makes these cover the project's whole life up to `period_end`,
    so a carried project keeps the first hours, pauses and forgiven weeks of earlier years.
    Without it they cover `df_period` only.

    `pause_notes` (from load_pause_notes: {project: {week-key: {"note", "forgive_working",
    "forgive_total"}}}) lets any individual pause be excused from either median
    independently, without excusing the whole project: "forgive_working" subtracts its days
    from `working_days_counted` alone (Typical time to deliver / effective working time),
    "forgive_total" subtracts them from the working-portion of `total_days_counted` alone
    (Typical total turnaround to user) -- a pause can be forgiven from one, the other,
    both, or neither. Each gap is split week by week (see gap_weeks) before this lookup, so
    a multi-week pause can have one week forgiven and the next not: every week carries its
    own note and its own two forgive flags, under its own `pause_key`.
    `working_days_counted` and `total_days_counted` are what
    lead_time_summary and turnaround_by_size use instead of
    the raw `working_days` / `total_days` (kept as-is for the chart and the per-project
    table, since the time off still really happened).

    Rows whose dates are impossible (out of order, or a stage longer than
    LEAD_TIME_MAX_DAYS -- almost always a mistyped year) are kept but marked in `flag`, so
    callers can report them to the user instead of letting them poison the medians."""
    today = pd.Timestamp.now().normalize()
    log = df_period
    if timelog is not None:
        log = timelog if period_end is None else timelog[timelog["_week_sort"] < period_end]
    activity = project_activity(log)
    pause_notes = pause_notes or {}
    has_desc = "Short Description" in projects.columns
    # A project's size is all its hours, so it lands in the same band whichever year is shown.
    hours_by_tag = project_hours_overall(projects, df_period, all_years)[0]
    effective_closing = effective_closing_date(projects)
    # The log's very first week ever: a project already active then may well have started
    # earlier, before time tracking existed -- the log simply can't see it.
    log_start = log["_week_sort"].min() if log is not None and len(log) else None
    rows = []
    for idx, p in projects.iterrows():
        tag = str(p.get("Project tag") or "").strip()
        if not tag:
            continue
        trigger = str(p.get("Project Trigger") or "").strip()
        if trigger == "Consulting":
            continue
        first = p.get("First User Meeting/Shared Data")
        if pd.isna(first):
            first = p.get("Register Project")
        start, report = p.get("Begining"), p.get("Final Report Sent")
        if trigger == "Internal" and pd.isna(report):
            report = p.get("Closing Day")
        if pd.isna(first) or pd.isna(start):
            continue

        act = activity.get(tag)
        real_start, pre_log = pd.NaT, False
        if act:
            if act["first"] == log_start and start < log_start:
                # No log evidence reaches back far enough to say when work really began --
                # fall back to the tracker's own Begining (the best date actually on
                # record) rather than leaving the chart's diamond blank. `pre_log` still
                # flags this for the table ("before the log"): it's a known date, not a
                # measured one.
                pre_log = True
                real_start = start
            else:
                real_start = act["first"]

        done = pd.notna(report)
        open_until = today if period_end is None else min(today, pd.Timestamp(period_end))
        work_end = report if done else max(start, open_until)
        waiting = (start - first).days
        working = (work_end - start).days

        # The chart draws the bar itself as the *formal* record (Begining -> Closing Day,
        # both Timesheet-fed), separately from the day-count math above (which stays on
        # Final Report Sent, the real metric the medians are built on). admin_done mirrors
        # `done` but keyed to Closing Day instead of the report, for that bar's own color.
        closing_raw = p.get("Closing Day")
        admin_done = pd.notna(closing_raw)
        bar_end = closing_raw if admin_done else max(start, open_until)

        flag = ""
        if waiting < 0:
            flag = "work started before first contact"
        elif done and working < 0:
            flag = "report sent before work started"
        elif max(abs(waiting), abs(working)) > LEAD_TIME_MAX_DAYS:
            flag = "a stage spans over 2 years — check for a mistyped year"

        # project_activity's gaps only catch a stop-and-RESTART (a hole strictly between
        # two active weeks) -- a project touched once and never again has no second active
        # week to bound a gap against, so it would otherwise show zero pauses no matter how
        # long it's been quiet. This trailing gap covers exactly that: silence from the
        # last logged week up to work_end (today/period end if still running, the report
        # date if delivered), the same way a mid-project hole would.
        gaps = [dict(g) for g in act["gaps"]] if act else []
        if act:
            trailing_weeks = int((work_end - act["last_end"]).days // 7)
            if trailing_weeks >= PAUSE_MIN_WEEKS:
                gaps.append({"start": act["last_end"] + pd.Timedelta(1, "D"),
                             "end": work_end, "weeks": trailing_weeks})

        # A multi-week pause is forgiven week by week, not as a single all-or-nothing block
        # (see gap_weeks): each week gets its own note/forgive_working/forgive_total looked
        # up under its own pause_key, so one week of a two-week pause can be forgiven while
        # the other isn't. A 1-week gap's single week is identical to the gap itself, so the
        # common case (PAUSE_MIN_WEEKS == 1) is unaffected.
        tag_notes = pause_notes.get(tag, {})
        forgiven_days_working = forgiven_days_total = 0
        for g in gaps:
            weeks_detail = gap_weeks(g)
            for w in weeks_detail:
                note = tag_notes.get(pause_key(w), {})
                w["note"] = note.get("note", "")
                w["forgiven_working"] = bool(note.get("forgive_working"))
                w["forgiven_total"] = bool(note.get("forgive_total"))
                w["forgiven"] = w["forgiven_working"] or w["forgiven_total"]
                week_days = (w["end"] - w["start"]).days + 1
                if w["forgiven_working"]:
                    forgiven_days_working += week_days
                if w["forgiven_total"]:
                    forgiven_days_total += week_days
            g["weeks_detail"] = weeks_detail
            # Gap-level flags for anything that still wants the whole pause at once: "fully
            # forgiven" only when every week in it is, "any forgiven" when at least one is.
            g["forgiven_working"] = all(w["forgiven_working"] for w in weeks_detail)
            g["forgiven_total"] = all(w["forgiven_total"] for w in weeks_detail)
            g["forgiven"] = any(w["forgiven"] for w in weeks_detail)
        working_counted = max(0, working - forgiven_days_working)
        working_counted_for_total = max(0, working - forgiven_days_total)

        rows.append({
            "Project tag": tag, "first_contact": first, "start": start,
            "work_end": work_end, "report": report if done else pd.NaT,
            "waiting_days": waiting, "working_days": working,
            "total_days": waiting + working, "done": done, "flag": flag,
            # working_days_counted feeds "Typical time to deliver (effective working time)";
            # total_days_counted feeds "Typical total turnaround to user" -- independently,
            # since a pause can be forgiven from one, the other, both, or neither.
            "working_days_counted": working_counted,
            "total_days_counted": waiting + working_counted_for_total,
            "real_start": real_start, "pre_log": pre_log,
            "admin_done": admin_done, "bar_end": bar_end,
            # Register -> Closing Day is the span Timesheet tracks, which is neither of the
            # two stages above: it starts at registration (after first contact) and runs past
            # the report to the administrative close. `closing` is the effective closing date
            # (see effective_closing_date), used for that span's math; `closing_raw` is the
            # tracker's actual Closing Day, kept separately so the chart can draw the
            # formal/Timesheet bar (Begining -> Closing Day) on its own, apart from the
            # real-dates math above.
            "register": p.get("Register Project"), "closing": effective_closing.get(idx),
            "closing_raw": closing_raw,
            "hours": float(hours_by_tag.get(tag, 0.0)),
            "description": (p.get("Short Description") if has_desc else None),
            "inherited": trigger == "Inherited Project",
            "internal": trigger == "Internal",
            "weeks_active": act["n_active"] if act else None,
            "weeks_paused": sum(1 for g in gaps for w in g["weeks_detail"] if not w["forgiven"]),
            "gaps": gaps,
        })
    table = pd.DataFrame(rows)
    if not len(table):
        return table
    # Earliest first by when the project started for Sara -- the same rule as
    # effective_received_date: an Inherited Project's registration was its previous owner's,
    # so it goes by Begining. A blank Register Project falls back to first contact, which
    # keeps the row in chronological place rather than last (start is never blank here).
    received = table["start"].where(table["inherited"], table["register"])
    return (table.assign(_received=received.fillna(table["first_contact"]))
            .sort_values(["_received", "first_contact"], kind="stable")
            .drop(columns="_received")
            .reset_index(drop=True))


# --- Pause notes: why a project stopped ("waiting for user", ...), and whether to forgive
# that pause -- excuse its days from the turnaround medians without excusing the rest of
# the project. Forgiveness is tracked separately for the two medians it can feed --
# "forgive_working" excuses it from Typical time to deliver (effective working time) only,
# "forgive_total" excuses it from Typical total turnaround to user only -- since a pause
# that shouldn't count as real work might still be time the user was genuinely waiting
# through (and so should stay in), or vice versa. A pause can be explained without being
# forgiven from either (a note for context, but the time still counts both places), or
# forgiven from one, the other, or both, with or without a note.
PAUSE_NOTES_PATH = DATA_DIR / "project_pause_notes.json"


def pause_key(week):
    """Stable id for one empty week -- of a single-week pause, or of one week inside a
    multi-week one (see gap_weeks). The same week keeps the same key across reruns as long
    as the surrounding logged weeks don't change."""
    return week["start"].date().isoformat()


def gap_weeks(gap):
    """Split a detected pause into its individual 7-day weeks, each independently forgivable
    -- so a 2-week pause can have its first week forgiven and the second not, rather than
    being an all-or-nothing block. A 1-week gap (the common case, since PAUSE_MIN_WEEKS == 1)
    returns a single week identical to the gap itself, so nothing changes for it."""
    weeks = []
    for i in range(gap["weeks"]):
        week_start = gap["start"] + pd.Timedelta(7 * i, "D")
        week_end = min(week_start + pd.Timedelta(6, "D"), gap["end"])
        weeks.append({"start": week_start, "end": week_end})
    return weeks


def load_pause_notes():
    """{project: {week-start ISO date: {"note": str, "forgive_working": bool,
    "forgive_total": bool}}} -- one entry per individual empty week (see gap_weeks), not per
    whole pause, so a multi-week pause can have some weeks forgiven and others not. Also
    reads the two older formats so nothing written under
    them is lost: the plain-string format from before "forgive" existed (note only), and
    the single-"forgive" format from before it split in two (that one value, applied to
    both -- the combination that reproduced the old behavior exactly). OSError if the file
    is there but unreadable (read_json_store)."""
    data = read_json_store(PAUSE_NOTES_PATH)

    def normalize(entry):
        if isinstance(entry, str):
            return {"note": entry, "forgive_working": False, "forgive_total": False}
        if "forgive_working" in entry or "forgive_total" in entry:
            return {"note": str(entry.get("note", "")),
                    "forgive_working": bool(entry.get("forgive_working")),
                    "forgive_total": bool(entry.get("forgive_total"))}
        old = bool(entry.get("forgive"))
        return {"note": str(entry.get("note", "")), "forgive_working": old, "forgive_total": old}

    return {str(proj): {str(k): normalize(v) for k, v in (notes or {}).items()}
            for proj, notes in data.items()}


def save_pause_notes(notes):
    """Persist pause notes, dropping an entry once it has neither a note nor either
    "forgive" ticked (nothing left to keep). Callers should guard with PermissionError like
    every other save."""
    cleaned = {}
    for proj, gap_notes in notes.items():
        kept = {}
        for key, entry in gap_notes.items():
            note = (entry.get("note") or "").strip()
            forgive_working = bool(entry.get("forgive_working"))
            forgive_total = bool(entry.get("forgive_total"))
            if note or forgive_working or forgive_total:
                kept[key] = {"note": note, "forgive_working": forgive_working,
                             "forgive_total": forgive_total}
        if kept:
            cleaned[proj] = kept
    write_json_store(PAUSE_NOTES_PATH, cleaned)


# --- Contact log: every time an update/message was sent to the user -- independent of hours
# logged, since "I emailed them a progress update" leaves no trace in the time log. Stored the
# same way as pause notes (project_contact_log.json, read/written directly by the Add Data
# page, no caching), and drawn as a marker per entry on the turnaround chart
# (fig_lead_time_stages) so a gap between the last dot and "today" reads as "overdue for a
# follow-up" at a glance. Introduced 30 Nov 2026, so there's no history before that date.
CONTACT_LOG_PATH = DATA_DIR / "project_contact_log.json"


def load_contact_log():
    """{project: [{"date": iso string, "note": str}, ...]}, oldest entry first. {} if there
    is no file yet, OSError if it is there but unreadable, same as load_pause_notes."""
    out = {}
    for proj, entries in read_json_store(CONTACT_LOG_PATH).items():
        cleaned = [{"date": str(e.get("date", "")), "note": str(e.get("note", "")).strip()}
                   for e in (entries or []) if e.get("date")]
        if cleaned:
            out[str(proj)] = sorted(cleaned, key=lambda e: e["date"])
    return out


def add_contact_entry(log, project_tag, date, note=""):
    """Append one "update sent to the user" entry to `log` in place and return it -- the Add
    Data page's one-click way to log a contact without hand-editing JSON."""
    entry = {"date": pd.Timestamp(date).date().isoformat(), "note": (note or "").strip()}
    log.setdefault(project_tag, []).append(entry)
    log[project_tag].sort(key=lambda e: e["date"])
    return log


def remove_contact_entry(log, project_tag, index):
    """Delete one contact-log entry by its position in log[project_tag] (oldest-first, as
    load_contact_log returns it) and return `log` -- the Add Data page's undo for a
    mis-logged or duplicate update."""
    entries = log.get(project_tag) or []
    if 0 <= index < len(entries):
        entries.pop(index)
    return log


def save_contact_log(log):
    """Persist the contact log, dropping a project once it has no entries left. Callers
    should guard with PermissionError like every other save."""
    cleaned = {proj: entries for proj, entries in log.items() if entries}
    write_json_store(CONTACT_LOG_PATH, cleaned)


def lead_time_summary(lead_df):
    """Median turnaround figures from `lead_time_table`, ignoring flagged (bad-date) rows
    and internal projects (no external user waits on those, so they aren't turnaround --
    the chart still draws them, muted). The working/total medians use
    `working_days_counted` / `total_days_counted`, not the raw day counts, so a pause
    ticked "forgive_working" / "forgive_total" (see load_pause_notes) doesn't inflate the
    one(s) it was ticked for. Each value is None when nothing qualifies, so callers can
    show an em dash."""
    clean = lead_df[lead_df["flag"] == ""] if len(lead_df) else lead_df
    if len(clean) and "internal" in clean.columns:
        clean = clean[~clean["internal"].fillna(False).astype(bool)]

    def med(series):
        return None if not len(series) else float(series.median())

    delivered = clean[clean["done"]] if len(clean) else clean

    # Internal projects sit out of the three medians but are still drawn and still real
    # work, so they belong in the "projects measured" headcount -- `n_shown` is every row
    # on the chart, `n_clean` only the ones the medians are computed from.
    shown = lead_df[lead_df["flag"] == ""] if len(lead_df) else lead_df
    shown_delivered = shown[shown["done"]] if len(shown) else shown
    forgiven_days = (int(sum((w["end"] - w["start"]).days + 1
                              for gaps in lead_df["gaps"] for g in (gaps or [])
                              for w in g.get("weeks_detail", []) if w.get("forgiven")))
                      if len(lead_df) and "gaps" in lead_df.columns else 0)
    return {
        "median_waiting": med(clean["waiting_days"]) if len(clean) else None,
        "median_working": med(delivered["working_days_counted"]) if len(delivered) else None,
        "median_total": med(delivered["total_days_counted"]) if len(delivered) else None,
        "n_clean": int(len(clean)), "n_delivered": int(len(delivered)),
        "n_flagged": int((lead_df["flag"] != "").sum()) if len(lead_df) else 0,
        "n_internal": (int(lead_df["internal"].fillna(False).astype(bool).sum())
                       if len(lead_df) and "internal" in lead_df.columns else 0),
        "forgiven_days": forgiven_days,
        "n_shown": int(len(shown)), "n_shown_delivered": int(len(shown_delivered)),
    }


def lead_time_coverage(projects, lead_df, stats):
    """Reconciles the period's project count to the number actually behind the turnaround
    medians. Every project the section sets aside is counted under a reason, so the four
    tiles can never look like projects quietly went missing: the reasons plus `measured`
    always add back up to `total`.

    `undated` catches anything lead_time_table skipped for want of a first-contact or
    Begining date -- a just-registered project, usually."""
    tags = projects["Project tag"].astype(str).str.strip() if len(projects) else pd.Series(dtype=str)
    tagged = projects[tags.ne("") & tags.ne("nan")] if len(projects) else projects
    total, charted = len(tagged), len(lead_df)

    trigger = (tagged["Project Trigger"].astype(str).str.strip()
               if "Project Trigger" in tagged.columns else pd.Series("", index=tagged.index))
    consulting = int((trigger == "Consulting").sum())
    return {
        "total": total,
        "charted": charted,
        "consulting": consulting,
        "undated": max(0, total - charted - consulting),
        "internal": stats["n_internal"],
        "forgiven_days": stats["forgiven_days"],
        "flagged": stats["n_flagged"],
        "measured": stats["n_shown"],
    }


def lead_time_coverage_note(cov):
    """`lead_time_coverage` as one sentence, listing only the reasons that actually apply."""
    reasons = [
        (cov["consulting"], "consulting"),
        (cov["undated"], "not started yet (no dates to measure)"),
        (cov["flagged"], "set aside — the dates look wrong"),
    ]
    listed = [f"**{n}** {why}" for n, why in reasons if n]
    tail = (" · ".join(listed) + "." if listed else "all of them.")
    note = (f"**{cov['total']}** projects this period — **{cov['measured']}** on the chart, "
            + tail)
    if cov["internal"]:
        is_plural = cov["internal"] != 1
        noun = "projects" if is_plural else "project"
        verb = "are" if is_plural else "is"
        stay = "stay" if is_plural else "stays"
        note += (f" The **{cov['internal']}** internal {noun} {verb} counted above and "
                 f"drawn, but {stay} out of the three medians.")
    if cov["forgiven_days"]:
        note += (f" **{format_days(cov['forgiven_days'])}** of paused time, forgiven by "
                 "hand, is also left out.")
    return note


def lead_time_effort(lead_df):
    """The effort counterpart to `lead_time_summary`: same projects, but asking how much work
    went in rather than how much calendar passed. Same basis as the medians there -- usable
    dates, internal projects left out -- so the two rows describe one population.

      median_timesheet    -- Register Project -> Closing Day, the span Timesheet tracks. Longer
                          than the delivery medians by design: it runs past the report to
                          the administrative close. `closing` here is already the effective
                          closing date (see effective_closing_date): if Final Report Sent
                          trailed Closing Day, the report date is used instead, so a report
                          logged after the tracker's close doesn't understate the span.

    Values are None when nothing qualifies, so callers can show an em dash."""
    clean = lead_df[lead_df["flag"] == ""] if len(lead_df) else lead_df
    if len(clean) and "internal" in clean.columns:
        clean = clean[~clean["internal"].fillna(False).astype(bool)]
    if not len(clean):
        return {"median_timesheet": None, "n_timesheet": 0}

    def med(series):
        series = pd.to_numeric(series, errors="coerce").dropna()
        return float(series.median()) if len(series) else None

    timesheet = clean[clean["register"].notna() & clean["closing"].notna()]
    timesheet_days = (timesheet["closing"] - timesheet["register"]).dt.days if len(timesheet) else pd.Series(dtype=float)

    return {"median_timesheet": med(timesheet_days), "n_timesheet": int(len(timesheet))}


# Hours that split a project into small / medium / large. Fixed round numbers rather than
# this period's own terciles, so a band means the same thing from one year to the next.
SIZE_BANDS = ((None, 10, "Small"), (10, 30, "Medium"), (30, None, "Large"))


def turnaround_by_size(lead_df):
    """Median total turnaround per project-size band -- the size-adjusted view done by
    comparing like with like rather than by dividing days by hours.

    A big project taking longer isn't news, so a single median across every size tells you
    little; three medians say what to expect for the job in front of you, and make a small
    project that took a large project's time obvious. Same basis as the other medians:
    delivered projects with usable dates, internal ones left out, and only those with hours
    on record (a project with no hours can't be placed in a band).

    Returns one dict per band: label, range_label, median_days (None when empty), n."""
    clean = lead_df[lead_df["flag"] == ""] if len(lead_df) else lead_df
    if len(clean) and "internal" in clean.columns:
        clean = clean[~clean["internal"].fillna(False).astype(bool)]
    if len(clean):
        clean = clean[clean["done"] & (clean["hours"].fillna(0) > 0)]

    bands = []
    for low, high, label in SIZE_BANDS:
        if not len(clean):
            sub = clean
        else:
            keep = pd.Series(True, index=clean.index)
            if low is not None:
                keep &= clean["hours"] >= low
            if high is not None:
                keep &= clean["hours"] < high
            sub = clean[keep]
        if low is None:
            range_label = f"under {high} h"
        elif high is None:
            range_label = f"over {low} h"
        else:
            range_label = f"{low}\u2013{high} h"
        bands.append({
            "label": label, "range_label": range_label, "n": int(len(sub)),
            "median_days": float(sub["total_days_counted"].median()) if len(sub) else None,
        })
    return bands





def format_days(days):
    """42 -> '42 days'; 1 -> '1 day'; None -> '—'."""
    if days is None:
        return "—"
    d = int(round(days))
    return f"{d} day" + ("" if d == 1 else "s")


def closing_gap_summary(projects):
    """How much bureaucratic closing (Closing Day) lags behind the actual final deliverable
    (Final Report Sent), for the "Projects received vs finished" chart -- "finished" there
    is Closing Day alone, which can make a project look freshly wrapped up on a month it
    was really just paperwork catching up to work delivered earlier (or, for an Internal
    project with no report to send at all, Closing Day IS the delivery).
    n_finished: everything with a Closing Day this data covers.
    n_same_day / n_delayed: of those that also have a Final Report Sent, how many closed
    the same day (or before) vs strictly later.
    median_gap_days: median lag, in days, across the delayed ones only (None if none)."""
    if "Closing Day" not in projects.columns:
        return {"n_finished": 0, "n_same_day": 0, "n_delayed": 0, "median_gap_days": None}
    n_finished = int(projects["Closing Day"].notna().sum())
    if "Final Report Sent" not in projects.columns:
        return {"n_finished": n_finished, "n_same_day": 0, "n_delayed": 0, "median_gap_days": None}
    both = projects[projects["Closing Day"].notna() & projects["Final Report Sent"].notna()]
    if not len(both):
        return {"n_finished": n_finished, "n_same_day": 0, "n_delayed": 0, "median_gap_days": None}
    gap = (both["Closing Day"] - both["Final Report Sent"]).dt.days
    delayed = gap[gap > 0]
    return {
        "n_finished": n_finished,
        "n_same_day": int((gap <= 0).sum()),
        "n_delayed": int(len(delayed)),
        "median_gap_days": float(delayed.median()) if len(delayed) else None,
    }


def year_at_a_glance(projects, meetings, df_period=None):
    """The 4 headline numbers from the deck's 'year at a glance' slide, computed straight
    from the project tracker and meetings sheets (no manual corrections/overrides applied,
    unlike the one-off deck build -- this is meant to always reflect the live Excel)."""
    n_total = len(projects)
    n_concluded = int(projects["Closing Day"].notna().sum()) if "Closing Day" in projects.columns else 0
    n_active = n_total - n_concluded

    n_meetings = len(meetings)
    meeting_hours = pd.to_numeric(meetings.get("Time"), errors="coerce").fillna(1).sum() if len(meetings) else 0.0

    hours, _source = project_hours_with_source(projects, df_period)
    project_hours = sum(hours.values())
    total_hours = project_hours + meeting_hours

    project_groups = set(projects.get("Grupo", pd.Series(dtype=str)).dropna()) - {"ADA"}
    meeting_groups = set(meetings.get("Grupo", pd.Series(dtype=str)).dropna()) - {"ADA"}
    consultation_only = meeting_groups - project_groups
    n_groups = len(project_groups | meeting_groups)

    return {
        "projects_total": n_total, "projects_concluded": n_concluded, "projects_active": n_active,
        "meetings_total": n_meetings, "meeting_hours": meeting_hours,
        "total_hours": total_hours, "project_hours": project_hours,
        "groups_total": n_groups, "groups_with_projects": len(project_groups),
        "groups_consultation_only": len(consultation_only),
    }


# ============================================================================================
# TIME TRACKER -- Data/time_entries.csv
# ============================================================================================
# A second, finer-grained store sitting *under* the time log: one row per stretch of work
# with a real start and end timestamp, the way a stopwatch app records it. track_time.csv
# stays what it has always been -- one row per (project, category, major task) per week --
# and the tracker folds a week's stretches into exactly that shape when you push it
# (timelog_push_preview / apply_timelog_push). Nothing here writes the time log by itself:
# the push is an explicit, previewed step, and the Week editor keeps the last word.
#
# Times are stored as naive local ISO text ("2026-11-27T09:35:00") because every consumer
# here is local wall clock: the calendar grid, the weekly rollup and the reporting weeks all
# mean "the hour it said on the clock", which is what a time sheet records.

TIME_ENTRIES_PATH = DATA_DIR / "time_entries.csv"

TIME_ENTRY_COLS = [
    "id", "start", "end", "project", "category", "major_task", "description", "tool",
    "special_project", "notes",
]

# Tracker field -> the track_time.csv column it folds into. These three are also the key a
# week's entries are rolled up on, and the key a proposed row is matched against the log on.
TRACKER_TO_TIMELOG = {
    "project": "Weekly entry name (chart)",
    "category": "Category",
    "major_task": "Major task name (chart)",
    "tool": "Tool/AI name",
    "special_project": "Special project name",
}
ROLLUP_KEYS = list(TRACKER_TO_TIMELOG)
# The same five columns under the names load_timelog's PARSED frame uses: it renames
# "Weekly entry name (chart)" to "Project" and leaves the other four alone. Matching reads
# the parsed frame (renamed major tasks, stripped blanks); writing targets the raw one.
TRACKER_TO_PARSED = dict(TRACKER_TO_TIMELOG, project="Project")

# What a block shorter than this is drawn as on the calendar. A 2-minute entry is a real
# entry -- it just has no height to speak of, and a block you cannot see or hover is the
# same as a lost one. Only the drawn height is floored; `hours` stays exact everywhere.
MIN_DRAWN_MINUTES = 7

# How much genuine (unpadded) overlap pack_lanes forgives before it calls two blocks a real
# double-booking. Two entries logged back-to-back carry independent second-level timestamps
# (one's stop, the other's start), so "the same minute" in the UI can be a few seconds of
# true overlap in the data -- not a double-booking. A real overlap runs for whole minutes, so
# anything under this threshold can only be that rounding noise.
LANE_OVERLAP_TOLERANCE_MINUTES = 1

# Below MIN_DRAWN_MINUTES, the shortest a GAP-CAPPED block (see drawn_minutes) is worth
# drawing at. A block capped to less than this reads as exactly the invisible-block problem
# MIN_DRAWN_MINUTES exists to prevent, so under this floor the full pad wins instead and the
# next block's lane splits off it -- same as every block did before drawn_minutes existed.
# Lowered from 2 to 0.1 on 2026-12-18: real back-to-back entries routinely sit 4 sec-2 min
# apart, and a 2-minute floor fell back to the full pad (and the resulting lane split) for
# nearly every one of them. A lane split is the bigger loss, even when the capped block is
# only a few seconds tall.
MIN_DRAWN_GAP_MINUTES = 0.1


def iso_stamp(ts):
    """A Timestamp -> the text the store holds. Seconds precision: the file is read by
    people too, and a tracker that logs microseconds is logging noise."""
    return pd.Timestamp(ts).strftime("%Y-%m-%dT%H:%M:%S")


def parse_stamp(value):
    """One stored date or date-time -> a Timestamp, or NaT if blank/unreadable.

    Year-first text (ISO, what the app writes) is read as year-month-day; anything else, a
    hand edit or an Excel re-save, is day-first, as the pages display dates. The two need
    separate calls because dayfirst=True reads "2026-03-01" as 3 January. Use this rather
    than a bare pd.Timestamp() on stored text, which reads "03/04/2026" as 4 March."""
    if pd.isna(value):
        return pd.NaT
    day_first = isinstance(value, str) and not re.match(r"\s*\d{4}\D", value)
    parsed = pd.to_datetime(value, errors="coerce", dayfirst=day_first)
    if not pd.isna(parsed) and parsed.tzinfo is not None:
        # The store holds naive local time, and one aware value among naive ones leaves a
        # column pandas can't do date arithmetic on.
        parsed = pd.Timestamp(parsed.to_pydatetime().astimezone().replace(tzinfo=None))
    return parsed


def new_entry_id():
    return f"te_{uuid.uuid4().hex[:12]}"


def load_time_entries():
    """Read time_entries.csv -> a frame with TIME_ENTRY_COLS plus the derived `start_dt`,
    `end_dt`, `running`, `hours`, `date` and `week_start` (that day's Monday), sorted
    oldest-first. A missing file is an empty tracker, not an error -- the page has to work
    on the day it is first opened -- and a row with no parseable start is left out, since
    there is nothing a timeline could do with it. It stays in the file: see
    unreadable_time_entries."""
    if TIME_ENTRIES_PATH.exists():
        raw = pd.read_csv(TIME_ENTRIES_PATH, sep=";", encoding="utf-8-sig", dtype=str)
    else:
        raw = pd.DataFrame(columns=TIME_ENTRY_COLS)
    for col in TIME_ENTRY_COLS:
        if col not in raw.columns:
            raw[col] = ""
    df = raw[TIME_ENTRY_COLS].copy()
    for col in TIME_ENTRY_COLS:
        df[col] = df[col].fillna("").astype(str).str.strip()

    # Not a column-wide pd.to_datetime, which can't read a row written unlike the first one.
    df["start_dt"] = _parse_stamps(df, "start")
    df["end_dt"] = _parse_stamps(df, "end")
    df = df[df["start_dt"].notna()].copy()

    # A blank end means "still running", which is a state, not a duration -- it contributes
    # 0 hours to every sum until it is stopped. (The calendar draws it up to `now` instead;
    # see entry_segments.) A negative span can only come from a hand-edited file, and is
    # clamped rather than left to quietly subtract hours from a week's total.
    df["running"] = df["end_dt"].isna()
    df["hours"] = (df["end_dt"] - df["start_dt"]).dt.total_seconds() / 3600
    df["hours"] = pd.to_numeric(df["hours"], errors="coerce").fillna(0.0).clip(lower=0.0)

    df["date"] = df["start_dt"].dt.normalize()
    df["week_start"] = df["date"] - pd.to_timedelta(df["start_dt"].dt.weekday, unit="D")
    return df.sort_values("start_dt", kind="stable").reset_index(drop=True)


def unreadable_time_entries():
    """The rows of time_entries.csv whose start can't be read, as the file holds them.

    load_time_entries leaves these out, so no page can edit or delete them; save_time_entries
    carries them over and the Time Tracker names them. Entirely blank lines don't count."""
    if not TIME_ENTRIES_PATH.exists():
        return pd.DataFrame(columns=TIME_ENTRY_COLS)
    raw = pd.read_csv(TIME_ENTRIES_PATH, sep=";", encoding="utf-8-sig", dtype=str,
                      keep_default_na=False)
    raw = raw.reindex(columns=TIME_ENTRY_COLS, fill_value="").fillna("")
    stripped = raw.apply(lambda col: col.str.strip())
    blank = (stripped == "").all(axis=1)
    return raw[_parse_stamps(stripped, "start").isna() & ~blank]


def save_time_entries(df):
    """Write the tracker store, dropping the derived columns load_time_entries adds, and
    keeping the file's unreadable_time_entries, which `df` never saw. Raises
    PermissionError if the file is open elsewhere, same as every other save here."""
    out = df.copy()
    for col in TIME_ENTRY_COLS:
        if col not in out.columns:
            out[col] = ""
    out = out[TIME_ENTRY_COLS]
    held = unreadable_time_entries()
    if len(held):
        def keys(frame):
            return [tuple(str(v).strip() for v in row)
                    for row in frame.fillna("").itertuples(index=False)]
        present = set(keys(out))
        held = held[[key not in present for key in keys(held)]]
        out = pd.concat([out, held], ignore_index=True)
    out.to_csv(TIME_ENTRIES_PATH, sep=";", index=False, encoding="utf-8-sig")


def _stored(entries):
    """Just the columns the file holds, dropping the derived ones load_time_entries adds.

    Everything that appends a row concatenates onto this rather than onto the loaded frame:
    concatenating a plain dict-frame onto one carrying datetime64 columns makes pandas
    invent an NaT for them, which it builds with NumPy's deprecated "generic" timedelta unit
    and warns about every single time. Nothing wants those columns in the result anyway --
    save_time_entries would drop them -- so they are gone before the concat, not after."""
    out = entries.copy()
    for col in TIME_ENTRY_COLS:
        if col not in out.columns:
            out[col] = ""
    return out[TIME_ENTRY_COLS]


def _is_running(entries):
    """Running-ness read off the stored `end` column rather than the derived `running` one,
    so these helpers also work on a frame rebuilt by hand (the editor's save path) that
    never went through load_time_entries."""
    return entries["end"].fillna("").astype(str).str.strip() == ""


def running_entry(entries):
    """The entry still running, or None. If several are somehow running at once -- two
    browser tabs, a hand-edited file -- the most recently started one wins: it is the one
    the Start button would have just created."""
    live = entries[_is_running(entries)]
    if live.empty:
        return None
    return live.sort_values("start", kind="stable").iloc[-1]


def stop_entry(entries, now, entry_id=None):
    """Close the running entry (or `entry_id`) at `now`. Returns the updated frame; a frame
    with nothing running comes back unchanged. The end is never written before the start --
    a clock change, or a start hand-edited into the future, would otherwise store a negative
    span that every later sum silently eats."""
    out = entries.copy()
    mask = _is_running(out) if entry_id is None else (out["id"] == entry_id)
    for idx in out.index[mask]:
        start = parse_stamp(out.loc[idx, "start"])
        end = pd.Timestamp(now)
        if pd.notna(start) and end < start:
            end = start
        out.loc[idx, "end"] = iso_stamp(end)
    return out


def start_entry(entries, now, **fields):
    """Append a new running entry starting at `now`, after stopping whatever was running --
    one timer at a time, the way a stopwatch works. `fields` are any of the TIME_ENTRY_COLS
    text fields (project, category, major_task, description, tool, special_project, notes).
    Returns the updated frame, ready for save_time_entries."""
    out = stop_entry(entries, now)
    row = {col: "" for col in TIME_ENTRY_COLS}
    row.update({k: str(v or "").strip() for k, v in fields.items() if k in TIME_ENTRY_COLS})
    row["id"] = new_entry_id()
    row["start"] = iso_stamp(now)
    row["end"] = ""
    return pd.concat([_stored(out), pd.DataFrame([row], columns=TIME_ENTRY_COLS)],
                     ignore_index=True)


def add_entry(entries, start, end, **fields):
    """Append a finished entry spanning `start`..`end` (the by-hand form, and the editor's
    blank rows). An end at or before the start is read as crossing midnight and pushed to
    the next day -- "22:30 to 00:15" is the one way a day's last entry gets typed."""
    start, end = pd.Timestamp(start), pd.Timestamp(end)
    if end <= start:
        end = end + pd.Timedelta(1, "D")
    row = {col: "" for col in TIME_ENTRY_COLS}
    row.update({k: str(v or "").strip() for k, v in fields.items() if k in TIME_ENTRY_COLS})
    row["id"] = fields.get("id") or new_entry_id()
    row["start"], row["end"] = iso_stamp(start), iso_stamp(end)
    return pd.concat([_stored(entries), pd.DataFrame([row], columns=TIME_ENTRY_COLS)],
                     ignore_index=True)


def delete_entries(entries, ids):
    return entries[~entries["id"].isin(list(ids))].copy()


def split_entry(entries, entry_id, stretches, keep_running=False):
    """Replace one entry with one entry per (start, end) in `stretches` -- what is left of a
    tracked stretch once the time away from the machine is cut out of it.

    It has to become several entries rather than one shorter one, because a stretch with its
    middle removed is two pieces of work and there is nowhere in an entry to record a hole.
    Every piece keeps the original's tags and description; the first keeps its id too, so an
    entry that only had time trimmed off its end keeps its identity.

    `keep_running` leaves the last piece open -- the "I'm back at my desk, carry on" case.
    No stretches at all means nothing survived (she walked away immediately), and the entry
    is removed. Returns the updated frame."""
    out = entries.copy()
    match = out[out["id"] == entry_id]
    if match.empty:
        return out

    template = {col: match.iloc[0].get(col, "") for col in TIME_ENTRY_COLS}
    out = out[out["id"] != entry_id]
    stretches = [(pd.Timestamp(a), pd.Timestamp(b)) for a, b in stretches
                 if pd.Timestamp(b) > pd.Timestamp(a)]

    rows = []
    for i, (start, end) in enumerate(stretches):
        row = dict(template)
        row["id"] = entry_id if i == 0 else new_entry_id()
        row["start"] = iso_stamp(start)
        row["end"] = "" if (keep_running and i == len(stretches) - 1) else iso_stamp(end)
        rows.append(row)
    if rows:
        out = pd.concat([_stored(out), pd.DataFrame(rows, columns=TIME_ENTRY_COLS)],
                        ignore_index=True)
    return out


def week_start_of(day):
    """The Monday of `day`'s week -- the same Monday-start weeks the time log's own
    '3rd November' labels resolve to (week_bounds / ordinal_week_label)."""
    day = pd.Timestamp(day).normalize()
    return day - pd.Timedelta(int(day.weekday()), "D")


def _parse_stamps(entries, col):
    """`entries[col]` as datetimes: the ISO rows in one vectorised pass, the rest one by one.

    Vectorised parsing is what makes entry_segments cheap enough to call three times a rerun.
    It is pinned to ISO8601 so pandas never infers the column's format from its first value
    (which would turn rows written another way into NaT, or swap their day and month). Any row
    the fast path leaves is read on its own by parse_stamp: on a log written entirely by
    iso_stamp that set is empty.

    A frame with no such column at all yields an all-NaT series, matching the `e.get(col)`
    the loop in entry_segments used to do."""
    if col not in entries.columns or not len(entries):
        return pd.Series(pd.NaT, index=entries.index, dtype="datetime64[ns]")
    raw = entries[col]
    try:
        parsed = pd.to_datetime(raw, format="ISO8601", errors="coerce")
    except ValueError:
        parsed = None
    if parsed is None or not pd.api.types.is_datetime64_dtype(parsed):
        # A timezone suffix somewhere in the column: read every row on its own instead.
        parsed = pd.Series(pd.NaT, index=entries.index, dtype="datetime64[ns]")
    retry = parsed.isna() & raw.notna() & (raw.astype(str).str.strip() != "")
    for pos in [i for i, bad in enumerate(retry) if bad]:
        one = parse_stamp(raw.iloc[pos])
        if not pd.isna(one):
            parsed.iloc[pos] = one
    return parsed


def entry_segments(entries, week_start, now=None):
    """One drawable block per (entry, day) for the week beginning `week_start`.

    An entry running past midnight is cut at the day boundary and drawn once in each day it
    touches: a single block spanning two columns is not something a calendar grid can draw,
    and splitting it is also what makes a Sunday-night-into-Monday stretch land its hours in
    the right week when the week is pushed to the time log.

    The still-running entry is drawn up to `now`, so the calendar shows what is happening
    right now. Pass `now=None` to leave it out entirely -- which is what the push does: time
    that has not stopped yet is not time you can report. A running entry with no extent yet
    (`now` at or before its start) still gets one segment, zero minutes and zero hours long,
    so drawn_minutes can give it a visible height the moment the timer starts.

    Returns a frame with every TIME_ENTRY_COL plus `day` (0 = Monday), `start_min`/`end_min`
    (minutes from that day's midnight), `hours`, `running`, and the `lane`/`lanes` that
    pack_lanes assigns."""
    cols = TIME_ENTRY_COLS + ["day", "start_min", "end_min", "hours", "running"]
    week_start = pd.Timestamp(week_start).normalize()
    week_end = week_start + pd.Timedelta(7, "D")

    # Parsed ONCE for the whole frame (was per-row pd.to_datetime in the loop below -- the
    # single largest cost here on the real time log) and used only to decide which rows are
    # worth the per-row segment-splitting loop at all; reads entries["start"]/["end"] (the raw
    # string columns TIME_ENTRY_COLS always carries), never the derived start_dt/end_dt, so this
    # still works on both kd.load_time_entries' frame and a raw _stored()-shaped one -- and on
    # one missing those columns entirely, which the per-row e.get("start") this replaced
    # tolerated by simply skipping every row.
    start_all = _parse_stamps(entries, "start")
    end_all = _parse_stamps(entries, "end")
    running_all = end_all.isna()

    keep = start_all.notna()
    if now is None:
        # A still-running entry has nothing to draw without `now` to cap it at -- same as the
        # original per-row `if running: continue`.
        keep &= ~running_all
        effective_end = end_all
    else:
        now_ts = pd.Timestamp(now)
        maxed_with_now = start_all.where(start_all >= now_ts, now_ts)
        effective_end = end_all.where(~running_all, maxed_with_now)
    # The same overlap test the original loop applied per row: a segment is worth keeping only
    # if it isn't entirely before the week or entirely at/after it. A running row excluded by
    # the `now is None` branch above is harmless here too -- `keep` already carries that row as
    # False regardless of what this test computes for it.
    keep &= ~((effective_end <= week_start) | (start_all >= week_end))
    # A timer started this instant has effective_end == start. The test above would drop one
    # started on the stroke of Monday 00:00, so it is added back by its start alone.
    just_started = running_all & (effective_end == start_all)
    keep |= just_started & (start_all >= week_start) & (start_all < week_end)

    # Iterated by POSITION, not by index label: the frame this is handed normally carries a
    # unique RangeIndex, but entries.loc[label] on a duplicated index returns a frame rather
    # than a row, which the per-row e.get(...) below would then choke on. iterrows(), which
    # this replaced, never had that constraint, so neither should this.
    start_vals, end_vals = start_all.to_numpy(), effective_end.to_numpy()
    running_vals = running_all.to_numpy()

    rows = []
    for pos in [i for i, wanted in enumerate(keep) if wanted]:
        e = entries.iloc[pos]
        start = pd.Timestamp(start_vals[pos])
        end = pd.Timestamp(end_vals[pos])
        running = bool(running_vals[pos])
        seg_start, seg_end = max(start, week_start), min(end, week_end)

        spans = []
        day = seg_start.normalize()
        while day < seg_end:
            nxt = day + pd.Timedelta(1, "D")
            a, b = max(seg_start, day), min(seg_end, nxt)
            if b > a:
                spans.append((a, b))
            day = nxt
        if running and end == start:  # just started -- see the docstring
            spans = [(start, start)]

        for a, b in spans:
            day = a.normalize()
            rows.append({
                **{c: e.get(c, "") for c in TIME_ENTRY_COLS},
                "day": int((day - week_start).days),
                "start_min": (a - day).total_seconds() / 60,
                "end_min": (b - day).total_seconds() / 60,
                "hours": (b - a).total_seconds() / 3600,
                "running": running,
            })

    segments = pd.DataFrame(rows, columns=cols)
    return pack_lanes(segments)


def drawn_minutes(segments):
    """How tall (in minutes) each segment should actually be DRAWN -- floored to
    MIN_DRAWN_MINUTES exactly as before, but no longer stretched past the start of the next
    block in the SAME day when the two don't actually overlap. Three real, sequential entries
    a minute or two apart (one stopping, the next starting) used to have the padding on the
    first two pushed past the next one's own start, which pack_lanes reads as a double-booking
    and splits into needlessly narrow lanes -- even though nothing here overlaps at all.

    Left UNCHANGED, deliberately: a block whose very next neighbour starts strictly before its
    own TRUE end (a genuine overlap, however slight) still pads all the way to MIN_DRAWN_MINUTES,
    same as every block always has -- that's the case pack_lanes' own LANE_OVERLAP_TOLERANCE_MINUTES
    forgiveness and its chained-cluster packing already exist to handle (see pack_lanes'
    docstring and its own test's chained-cluster case), and this fix is only about the GAP
    case, where there is no overlap to protect against. An EXACT touch -- the next block
    starting the same instant this one ends -- is zero overlap, not "genuine, however slight",
    so it falls into the gap branch below rather than this one (2026-12-18 fix: this used to
    be `<=`, which wrongly routed a touch through the full-pad branch and spilled it past the
    very neighbour it was touching). And a gap-capped height under MIN_DRAWN_GAP_MINUTES falls
    back to the full pad instead -- a lane split is a smaller loss than a block too thin to see
    or hover.

    `hours` (the true duration) is never touched by any of this -- only what pack_lanes packs
    against and what the chart renders moves. Returns a Series aligned to `segments.index`;
    needs `day`, `start_min`, `end_min`. The one place this padding is computed -- pack_lanes,
    the tracked-block chart height and the planned-event wash's own height all call this,
    rather than each repeating (and risking drifting apart on) the same gap logic."""
    if segments.empty:
        return pd.Series(dtype=float, index=segments.index)
    out = pd.Series(index=segments.index, dtype=float)
    for _day, day_rows in segments.groupby("day", sort=False):
        starts = day_rows["start_min"].sort_values().to_numpy()
        for idx, row in day_rows.iterrows():
            start, true_end = row["start_min"], row["end_min"]
            pad_end = start + MIN_DRAWN_MINUTES
            later = starts[starts > start]
            next_start = later.min() if len(later) else None
            if next_start is None or next_start < true_end or next_start >= pad_end:
                # No neighbour at all, the full pad doesn't reach far enough to spill past
                # the next block's start anyway, or the next block already genuinely overlaps
                # this one (left alone -- see docstring) -- pad exactly as pack_lanes always has.
                end = max(true_end, pad_end)
            else:
                # A true gap (no overlap) that the full pad would spill past -- cap the pad at
                # the neighbour's own start, unless that leaves too thin a sliver to be worth it.
                gap_end = next_start
                end = gap_end if gap_end - start >= MIN_DRAWN_GAP_MINUTES else pad_end
            out[idx] = end - start
    return out


def pack_lanes(segments):
    """Side-by-side lanes for blocks that overlap within the same day, the way a calendar
    app lays out a double-booked hour. A block overlapping nothing keeps the whole column
    (`lanes` = 1); a run of mutually-overlapping blocks splits its column `lanes` ways and
    each takes `lane`. Clusters are per day and chained -- A overlapping B and B overlapping
    C puts all three in one cluster even when A and C don't touch, which is what keeps every
    block in the group the same width instead of two of them sharing an edge.

    Packed against drawn_minutes' own padded height, not the true one -- see that function
    for why (and for the one place that padding is computed, kept in step with what the
    chart itself draws)."""
    segments = segments.copy()
    segments["lane"] = 0
    segments["lanes"] = 1
    if segments.empty:
        return segments

    drawn = drawn_minutes(segments)

    for _day, day_rows in segments.groupby("day", sort=False):
        order = day_rows.sort_values(["start_min", "end_min"], kind="stable").index
        cluster, lane_ends, cluster_end = [], [], None
        for idx in order:
            start = segments.loc[idx, "start_min"]
            true_end = segments.loc[idx, "end_min"]
            end = start + drawn.loc[idx]
            if cluster_end is not None and start >= cluster_end:
                segments.loc[cluster, "lanes"] = len(lane_ends)
                cluster, lane_ends, cluster_end = [], [], None
            # A lane is free once its occupant's drawn end has passed -- OR the new block
            # only clips it by a real-but-tiny margin (occupant's TRUE end, not its drawn
            # one, so a short block's own MIN_DRAWN_MINUTES padding still forces a split; that
            # padding exists specifically to stop a short block being covered, not to be
            # waived here). A genuine double-booking overlaps by whole minutes, well past the
            # tolerance, so this can't mask one -- see LANE_OVERLAP_TOLERANCE_MINUTES.
            lane = next((k for k, (free_at, occ_true_end) in enumerate(lane_ends)
                         if start >= free_at
                         or 0 < occ_true_end - start < LANE_OVERLAP_TOLERANCE_MINUTES),
                        len(lane_ends))
            if lane == len(lane_ends):
                lane_ends.append((end, true_end))
            else:
                lane_ends[lane] = (end, true_end)
            segments.loc[idx, "lane"] = lane
            cluster.append(idx)
            cluster_end = end if cluster_end is None else max(cluster_end, end)
        segments.loc[cluster, "lanes"] = len(lane_ends)

    return segments


def _group_label(value):
    """A blank project/task/tool cell is a real state (an entry started before it was
    labelled), so it groups under one visible name instead of vanishing into an empty row."""
    text = str(value or "").strip()
    return text if text and text.lower() != "nan" else "(unlabelled)"


def clip_segments(segments, days=None, from_min=0, to_min=1440):
    """The part of each block falling inside a day selection and a time-of-day window.

    Clipping, not filtering, and the difference is the whole point: "what did I do on Friday
    after 2pm" about a block running 13:00-16:00 means its last two hours -- not all three
    (filtering by overlap) and not none (filtering by containment). `hours` is recomputed
    from the clipped span, so every total built on the result is an answer to the question
    asked rather than to the week.

    `days` holds 0-6, Monday first; None or empty means every day. A window with nothing in
    it comes back empty rather than inverted."""
    if segments.empty:
        return segments
    out = segments.copy()
    if days:
        out = out[out["day"].isin(list(days))]
    lo, hi = max(0.0, float(from_min)), min(1440.0, float(to_min))
    if hi <= lo:
        return out.iloc[0:0]
    out = out[(out["end_min"] > lo) & (out["start_min"] < hi)].copy()
    out["start_min"] = out["start_min"].clip(lower=lo)
    out["end_min"] = out["end_min"].clip(upper=hi)
    out["hours"] = (out["end_min"] - out["start_min"]) / 60
    return out[out["hours"] > 0]


def day_row(frame):
    """Hours per weekday (Monday first) for a frame of segments -- the row the breakdown
    grid draws, and the same split the push preview shows against each proposed time-log
    row. Shared so the two can never disagree about which day an hour landed on."""
    by_day = frame.groupby("day")["hours"].sum()
    return [float(by_day.get(d, 0.0)) for d in range(7)]


def tracker_breakdown(segments, level1, level2=None):
    """The week's hours as the two-level day grid the breakdown table draws.

    `level1`/`level2` are tracker field names ("project", "category", "major_task", "tool",
    "special_project", "description"). Returns
    {"groups": [{"label", "total", "days": [7 floats], "children": [same, minus children]}],
     "day_totals": [7 floats], "total": float} -- groups and children both ordered by hours
    descending, so the week reads top-down as where the time actually went.

    A still-running block counts the time it has run so far (whatever `now` entry_segments
    was given), which is why the breakdown and the calendar always agree."""
    if segments.empty:
        return {"groups": [], "day_totals": [0.0] * 7, "total": 0.0}

    df = segments.copy()
    df["_l1"] = df[level1].map(_group_label)
    if level2:
        df["_l2"] = df[level2].map(_group_label)

    groups = []
    for label, rows in df.groupby("_l1", sort=False):
        children = []
        if level2:
            for sub_label, sub_rows in rows.groupby("_l2", sort=False):
                children.append({"label": sub_label, "total": float(sub_rows["hours"].sum()),
                                 "days": day_row(sub_rows)})
            children.sort(key=lambda c: -c["total"])
        groups.append({"label": label, "total": float(rows["hours"].sum()),
                       "days": day_row(rows), "children": children})
    groups.sort(key=lambda g: -g["total"])

    return {"groups": groups, "day_totals": day_row(df), "total": float(df["hours"].sum())}


def _key_text(value):
    """A cell or tag as matchable text, blank when empty. NaN (a blank CSV cell) has to be
    tested for: it is truthy, so `value or ""` keeps it and str() makes it "nan"."""
    return "" if pd.isna(value) else str(value or "").strip()


# The tracked time behind each time-log row as of its last send, and the figure the log held
# for it. track_time.csv holds the reported figure, which may have been corrected by hand; only
# this tells a correction apart from time tracked since. Created on the first send or agreement.
PUSH_RECORD_PATH = DATA_DIR / "time_log_sent.json"


def _push_key(values):
    """The five tags as one matching key, a renamed major task under its current name."""
    key = [_key_text(v) for v in values]
    i = ROLLUP_KEYS.index("major_task")
    key[i] = MAJOR_TASK_RENAMES.get(key[i], key[i])
    return tuple(key)


def _week_record(data, week):
    """One week's rows, keyed. A row that doesn't fit is an OSError like any unreadable store:
    skipped, it would be dropped from the file by the next save."""
    try:
        return {_push_key(row.get(k) for k in ROLLUP_KEYS): (
                    int(row["tracked_min"]),
                    None if row.get("logged_min") is None else int(row["logged_min"]))
                for row in data.get(week, [])}
    except (AttributeError, KeyError, TypeError, ValueError) as exc:
        raise OSError(f"{PUSH_RECORD_PATH.name} has a row that can't be read in the week of "
                      f"{week} ({type(exc).__name__}: {exc})") from exc


def load_push_record(week_start):
    """{five-tag key: (tracked minutes, log minutes) at the last send} for one week. The log
    figure is None for a row recorded before it was kept. Raises OSError if the file is there
    but can't be read."""
    return _week_record(read_json_store(PUSH_RECORD_PATH), str(pd.Timestamp(week_start).date()))


def save_push_record(week_start, proposals):
    """Record each proposal's tracked time as accounted for by the log figure in its `hrs` /
    `min`. Writes only when something changes; raises OSError if the file can't be read or
    written."""
    week = str(pd.Timestamp(week_start).date())
    data = read_json_store(PUSH_RECORD_PATH)
    record = _week_record(data, week)
    updates = {_push_key(p[k] for k in ROLLUP_KEYS): (p["tracked_min"], p["hrs"] * 60 + p["min"])
               for p in proposals if p["status"] != "duplicate"}
    if all(record.get(key) == minutes for key, minutes in updates.items()):
        return
    record.update(updates)
    data[week] = [{**dict(zip(ROLLUP_KEYS, key)), "tracked_min": tracked, "logged_min": logged}
                  for key, (tracked, logged) in record.items()]
    write_json_store(PUSH_RECORD_PATH, data)


def timelog_push_preview(timelog_df, timelog_raw, segments, week_start, sent=None):
    """What pushing this tracker week into track_time.csv would do, row by row.

    The week's blocks are folded into one proposed row per
    (project, category, major task) -- the shape the time log
    already has -- and each is matched against that same week's existing rows on the same
    three values. Matching reads the *parsed* log (`timelog_df`), so a row still carrying a
    renamed major task ("AI Agent" -> "AI Skills") still matches the tracker's current name;
    writing targets `timelog_raw`, which is the frame that goes back to disk.

    `sent` is that week's load_push_record: what each row had been tracked at, and what the
    log held for it, when last sent.

    Each returned dict carries the five key fields, `hours` (tracked), `hrs` / `min` (what
    ticking the row would write), `tracked_min`, `sent_min` (None without a record), `days` (hours
    per weekday, from the same splitter the Breakdown tab uses), `descriptions`
    (what was typed against those blocks), `current_hours` / `current_notes` (what the log
    holds now -- None/"" when nothing matches, so a push can offer back the note that is
    already there instead of resetting it), `logged_hours` (every matching row summed, duplicates included), `row_index` (the
    raw_df label to overwrite, None for a new row), `send` (whether the row starts ticked)
    and `status`:
      "new"       -- nothing in the log for this combination yet
      "changed"   -- the log has it, and a send would write different hours
      "same"      -- nothing to write: the log agrees with the tracker, or holds a correction
                     and nothing has been tracked or removed since the send
      "removed"   -- sent before, no longer in the log (deleted or retagged there), and
                     nothing tracked since
      "duplicate" -- the week holds more than one row for this combination, so there is no
                     single row to update. Left for you to merge in the Week editor rather
                     than guessed at.
    With a record, a row writes the log's figure plus the change in tracked time since the
    send (never below zero), so a hand correction survives and the row can start ticked. The
    exception is a log figure that changed since the send and now equals the tracked total:
    that is the new time typed in by hand, so there is nothing to add. A
    sent row whose tracked time is all gone is still proposed, lowered by what was sent.
    Without a record, hours that differ may be a correction as easily as new time, so a
    "changed" row then offers the tracked figure and starts unticked. A filed "new" row
    starts ticked; an unfiled one never does.
    A still-running entry is excluded: time that has not stopped yet is not time you can
    report. Rows the log has and the tracker never sent are not touched or reported either --
    time typed straight into the Week editor is just as real as time that went through a
    stopwatch, and the push is not a mirror."""
    week_start = pd.Timestamp(week_start).normalize()
    finished = segments[~segments["running"].astype(bool)] if len(segments) else segments

    existing = {}
    if len(timelog_df):
        for idx in timelog_df.index[timelog_df["_week_sort"] == week_start]:
            key = tuple(_key_text(timelog_df.loc[idx, col]) for col in TRACKER_TO_PARSED.values())
            existing.setdefault(key, []).append(idx)

    sent = sent or {}
    groups = {}
    if len(finished):
        tags = [finished[k].map(_key_text) for k in ROLLUP_KEYS]
        major = ROLLUP_KEYS.index("major_task")
        tags[major] = tags[major].replace(MAJOR_TASK_RENAMES)
        groups = {tuple(key): rows for key, rows in finished.groupby(tags, sort=False)}
    # Sent before, with no tracked time left: deleted, or filed under other tags since.
    for key, (minutes, _) in sent.items():
        if minutes and key not in groups and key in existing:
            groups[key] = None

    proposals = []
    for key, rows in groups.items():
        hours = 0.0 if rows is None else float(rows["hours"].sum())
        hrs, mins = split_hm(hours)
        tracked = value = hrs * 60 + mins
        last, last_logged = sent.get(key, (None, None))
        matches = existing.get(key, [])
        notes = ""
        row_index, current = None, None
        if len(matches) > 1:
            status = "duplicate"
        elif matches:
            row_index = matches[0]
            current = pd.to_numeric(timelog_df.loc[row_index, "Hours (exact)"], errors="coerce")
            current = 0.0 if pd.isna(current) else float(current)
            logged_hrs, logged_mins = split_hm(current)
            logged = logged_hrs * 60 + logged_mins
            typed_in = logged == tracked and logged != last_logged
            if last is not None and not typed_in:
                value = max(0, logged + tracked - last)
            status = "same" if value == logged else "changed"
            notes = _key_text(timelog_raw.loc[row_index, "Notes"])
        elif last is None:
            status = "new"
        elif tracked > last:
            status, value = "new", tracked - last
        else:
            status = "removed"
        hrs, mins = divmod(value, 60)
        descriptions = [] if rows is None else [
            d for d in dict.fromkeys(rows["description"].map(_key_text)) if d]
        fields = dict(zip(ROLLUP_KEYS, key))
        unfiled = not all(fields[k] for k in ("project", "category", "major_task"))
        proposals.append({
            **fields,
            "hours": hours, "hrs": hrs, "min": mins,
            "tracked_min": tracked, "sent_min": last,
            # Which days these hours came off, split by the breakdown's own function.
            # A row proposed for the time log is only checkable if you can see where it
            # came from, and "where" for a weekly row means which days.
            "days": [0.0] * 7 if rows is None else day_row(rows),
            "descriptions": descriptions, "current_hours": current,
            "current_notes": notes,
            "logged_hours": float(pd.to_numeric(timelog_df.loc[matches, "Hours (exact)"],
                                                errors="coerce").sum()) if matches else 0.0,
            "row_index": row_index, "status": status,
            # The Week editor holds back a new row with a blank Category or Major task
            # (apply_week_edits), because every chart that colours by category assumes
            # neither is ever blank. The push has to respect the same rule, so it marks
            # such a proposal rather than writing a half-filled row by the back door.
            # It is a flag, not a refusal: the caller can still send one deliberately.
            "unfiled": unfiled,
            "send": not unfiled and (status == "new"
                                     or (status == "changed" and last is not None)),
        })
    proposals.sort(key=lambda p: (p["status"] in ("same", "removed"), -p["hours"]))
    return proposals


def agreeing_push_rows(proposals, sent=None):
    """What to record without a send, given the preview's rows and the `sent` record it used.

    The rows whose log figure accounts for all the tracked time: the two are equal to the
    minute, or nothing has been tracked since the last send. That is how a correction is noted
    before more time is tracked on top of it.

    Also the sent rows no longer in the log whose tracked time has dropped since, down to
    nothing when it was all refiled. Left at the old figure, the record would pass off time
    tracked later under the same tags as already sent."""
    rows = [p for p in proposals
            if p["status"] == "same"
            and (p["tracked_min"] == p["sent_min"]
                 or split_hm(p["current_hours"]) == divmod(p["tracked_min"], 60))]
    rows += [{**p, "hrs": 0, "min": 0} for p in proposals
             if p["status"] == "removed" and p["tracked_min"] < p["sent_min"]]
    # The preview proposes every sent row that is still tracked or still logged.
    proposed = {_push_key(p[k] for k in ROLLUP_KEYS) for p in proposals}
    rows += [{**dict(zip(ROLLUP_KEYS, key)), "status": "removed", "tracked_min": 0,
              "hrs": 0, "min": 0}
             for key, (minutes, _) in (sent or {}).items() if minutes and key not in proposed]
    return rows


def push_status(proposals):
    """The push panel's one-line summary of `timelog_push_preview`'s rows.

    "To write" counts only the rows that start ticked, so it never promises more than the
    button does by default. The other outstanding rows are named for what they need.
    """
    counts = {"send": 0, "differs": 0, "filing": 0, "dupes": 0}
    for p in proposals:
        if p["status"] == "duplicate":
            counts["dupes"] += 1
        elif p["status"] in ("same", "removed"):
            continue
        elif p["unfiled"]:
            counts["filing"] += 1
        else:
            counts["send" if p["send"] else "differs"] += 1
    n_send, n_differs, n_filing, n_dupes = counts.values()
    parts = []
    if n_send:
        parts.append(f"{n_send} row(s) to write")
    if n_differs:
        parts.append(f"{n_differs} {'differs' if n_differs == 1 else 'differ'} from the log")
    if n_filing:
        parts.append(f"{n_filing} {'needs' if n_filing == 1 else 'need'} filing")
    if n_dupes:
        parts.append(f"{n_dupes} duplicated in the log")
    return ", ".join(parts) or "up to date"


def unsent_weeks(timelog_df, timelog_raw, entries, today):
    """Finished weeks holding tracked time the time log does not have, oldest first:
    [{"week_start", "hours", "status", "duplicates"}], `hours` being what the log is short
    by, `status` the push panel's own summary of those rows and `duplicates` how many of them a
    send would skip because the log holds the row twice.

    A row counts when a send (timelog_push_preview, with that week's record) would put more
    in the log than it holds, so a log rounded up, corrected since its send, or lowered is
    not backlog. Without a record, a log rounded or corrected down still is. Duplicated rows
    with a record are short by no more than what was tracked since the send. The week of
    `today` is left out. An OSError from the record file is the caller's."""
    stamps = pd.concat([entries["start_dt"], entries["end_dt"]]).dropna()
    current = week_start_of(today)
    weeks = []
    for week_start in sorted({week_start_of(s) for s in stamps}):
        if week_start >= current:
            continue
        proposals = timelog_push_preview(
            timelog_df, timelog_raw, entry_segments(entries, week_start), week_start,
            sent=load_push_record(week_start))
        short, minutes = [], 0
        for p in proposals:
            if p["status"] in ("same", "removed"):
                continue
            logged_hrs, logged_mins = split_hm(p["logged_hours"])
            excess = p["hrs"] * 60 + p["min"] - (logged_hrs * 60 + logged_mins)
            if p["status"] == "duplicate" and p["sent_min"] is not None:
                excess = min(excess, p["tracked_min"] - p["sent_min"])
            if excess > 0:
                short.append(p)
                minutes += excess
        if short:
            weeks.append({"week_start": week_start, "hours": minutes / 60,
                          "status": push_status(short),
                          "duplicates": sum(p["status"] == "duplicate" for p in short)})
    return weeks


def accepted_push_rows(proposals, edited):
    """The ticked rows of the push grid, carrying what was typed into it, ready for
    apply_timelog_push. `edited` is the frame st.data_editor hands back, row for row in
    `proposals` order.

    A cleared cell reads as zero / blank / unticked. It has to be tested with pd.isna:
    clearing a cell in an int or bool column turns it into NaN, which is truthy, so
    `value or 0` keeps the NaN (int() then raises) and bool() reads it as ticked."""
    def cell(value, blank):
        return blank if pd.isna(value) else value

    accepted = []
    for p, (_, row) in zip(proposals, edited.iterrows()):
        if not bool(cell(row["Send"], False)):
            continue
        accepted.append({**p, "hrs": int(cell(row["Hrs"], 0)), "min": int(cell(row["Min"], 0)),
                         "notes": str(cell(row["Notes"], ""))})
    return accepted


def apply_timelog_push(timelog_raw, proposals, week_start):
    """Write the accepted proposals into the raw time-log frame: a matched row has its
    Hrs / Min / Hours (exact) (and Notes, when given) overwritten in place; an
    unmatched one is appended as a new row for that week. Every other row in the file --
    including the week's rows the tracker knows nothing about -- is left exactly as it was.
    A "duplicate" proposal has no single row to write to and is skipped here too, so
    accepting one by mistake cannot pick a row at random.
    Returns (updated frame, rows updated, rows appended)."""
    week_start = pd.Timestamp(week_start).normalize()
    out = timelog_raw.copy()
    n_updated, to_add = 0, []

    for p in proposals:
        if p.get("status") == "duplicate":
            continue
        hrs, mins = int(p["hrs"]), int(p["min"])
        idx = p.get("row_index")
        if idx is not None and idx in out.index:
            out.loc[idx, "Hrs"] = hrs
            out.loc[idx, "Min"] = mins
            out.loc[idx, "Hours (exact)"] = hrs + mins / 60
            if p.get("notes") is not None:
                out.loc[idx, "Notes"] = p["notes"]
            n_updated += 1
        else:
            to_add.append(new_timelog_row(
                week_start, project=p.get("project", ""), category=p.get("category", ""),
                major_task=p.get("major_task", ""), hrs=hrs, mins=mins,
                notes=p.get("notes", "") or "",
                tool=p.get("tool", ""), special_project=p.get("special_project", ""),
            ))

    if to_add:
        out = pd.concat([out, pd.DataFrame(to_add)], ignore_index=True)
    return out, n_updated, len(to_add)


def tag_options(timelog_df, custom_tags, tools_df=None, goals_df=None, category_order=()):
    """The five dropdown vocabularies the Week editor and the time tracker share: every tag
    already used in the time log, plus the ones typed up front into custom_tags.json, plus
    the tools inventory's and the ratings sheet's own names (so a tool can be picked the day
    it is added, before any time is logged against it).

    Categories come back in `category_order` -- the palette's own order, so the dropdown
    reads the way the charts do -- with anything outside it sorted on the end; the other four
    are sorted. Returns {"projects", "categories", "major_tasks", "tools", "special_projects"}."""
    def used(col):
        if col not in getattr(timelog_df, "columns", []):
            return set()
        return {str(v).strip() for v in timelog_df[col].dropna().unique() if str(v).strip()}

    projects = used("Project") | used("Weekly entry name (chart)")
    categories = used("Category") | set(custom_tags.get("categories", []))
    major_tasks = used("Major task name (chart)")
    tools = used("Tool/AI name")
    specials = used("Special project name")
    if tools_df is not None and "Name" in getattr(tools_df, "columns", []):
        tools |= {str(v).strip() for v in tools_df["Name"].dropna() if str(v).strip()}
    if goals_df is not None and "Project" in getattr(goals_df, "columns", []):
        specials |= {str(v).strip() for v in goals_df["Project"].dropna() if str(v).strip()}

    ordered_categories = [c for c in category_order if c in categories]
    ordered_categories += sorted(categories - set(ordered_categories))
    return {
        "projects": sorted(projects | set(custom_tags.get("projects", []))),
        "categories": ordered_categories,
        "major_tasks": sorted(major_tasks | set(custom_tags.get("major_tasks", [])) | set(SEED_MAJOR_TASKS)),
        "tools": sorted(tools | set(custom_tags.get("tools", []))),
        "special_projects": sorted(specials | set(custom_tags.get("special_projects", []))),
    }


# ============================================================================================
# PLANNER -- Data/planner_blocks.csv
# ============================================================================================
# A third store sitting next to the stopwatch log (time_entries.csv) and the checklists
# (special_project_tasks.json): where work is PLANNED to happen, rather than where it already
# did. A block is one of two things, told apart by `all_day`:
#
#   - TIMED (all_day False): a real start/end span, drawn on the week/day hour grid the same
#     way a tracked stretch is.
#   - UNTIMED (all_day True): marked on a single day with no time of day at all -- `start` is
#     that day's midnight, `end` is blank -- drawn on the month view, never on an hour grid.
#
# Giving an untimed block a real start AND end later is the handover into a timed one; that's
# the Planner's whole design, and this store only has to be able to represent both states
# (update_planner_block encodes the handover itself -- see its own docstring).
#
# Deliberately reuses time_entries.csv's own conventions rather than inventing new ones: the
# same semicolon-separated/utf-8-sig file shape, the same naive-local iso_stamp text for
# start/end, and planner_segments below hands a block straight to entry_segments to get the
# same midnight-splitting, week-clipping, drawn-height and lane-packing for free.

PLANNER_PATH = DATA_DIR / "planner_blocks.csv"

PLANNER_BLOCK_COLS = [
    "id", "start", "end", "all_day", "project", "category", "major_task", "tool",
    "special_project", "description", "sp_task_id", "done_entry_id", "from_event_key",
]
# NOTE: sp_task_id is WRITE-ONLY today (populated from Special Projects task picker, never read
# back for display or logic). Deferred feature: linking a block's task to the task-completion
# tracking and UI flow (chip display, hover, task-tick-when-done, etc.). Not a bug — intentional.
#
# from_event_key (added 2026-12-23): which Google Calendar all-day event (kcal.occurrence_key)
# this block was planned from, via the Week view's "📌 Plan work on this" -- blank for a block
# that wasn't. Unlike sp_task_id, this one IS read back: pages/10_Planner.py's
# _unscheduled_items filters an already-planned event out of the "Unscheduled this week" list
# by matching a block's own from_event_key AND its own start date against the event's key and
# the specific day being listed (a multi-day all-day event shares one key across every day it
# touches, per events_in_week's own docstring, so key alone would wrongly drop every day's row
# at once). Deleting the block un-plans the event for free -- the filter reads live `blocks`,
# so a removed row's (key, date) pair simply isn't in the set any more. Rescheduling a block to
# a different day is NOT tracked specially: the match breaks and the event reappears in the
# list, same as if it had never been planned -- a deliberate gap, not a bug (see the 2026-12-23
# decision-log entry).


def new_planner_id():
    return f"pb_{uuid.uuid4().hex[:12]}"


def load_planner_blocks():
    """Read planner_blocks.csv -> a frame with PLANNER_BLOCK_COLS plus the derived `done`.
    A missing file is an EMPTY PLANNER, never an error -- same stance (and the same reason)
    as load_time_entries: the page has to work the day it's first opened, before the app has
    ever written this file. DO NOT create planner_blocks.csv by hand (Data/ Rule 2) -- the app
    creates it on its first save.

    `all_day` is parsed back into a real bool here -- the file only holds text ("True"/
    "False"), the same mechanism load_time_entries uses to derive `running` from the raw
    `end` column, except `all_day` overwrites its own column rather than landing in a new one:
    unlike `running`, it's a real stored field too, just text-on-disk/bool-in-memory (see
    save_planner_blocks, the one place that converts back).

    `done` is DERIVED here, never stored: a block counts as done iff its own `done_entry_id`
    is non-blank AND that id is still a real row in time_entries.csv -- so deleting the
    tracked entry un-marks the block instead of leaving a lie behind. That means this function
    reads time_entries.csv too (kd.load_time_entries(), a plain cheap call, not a second file
    format to maintain) -- which is also why kcache.load_planner_blocks' own cache key below
    has to depend on BOTH files' mtimes, not just this one's."""
    if PLANNER_PATH.exists():
        raw = pd.read_csv(PLANNER_PATH, sep=";", encoding="utf-8-sig", dtype=str)
    else:
        raw = pd.DataFrame(columns=PLANNER_BLOCK_COLS)
    for col in PLANNER_BLOCK_COLS:
        if col not in raw.columns:
            raw[col] = ""
    df = raw[PLANNER_BLOCK_COLS].copy()
    for col in PLANNER_BLOCK_COLS:
        df[col] = df[col].fillna("").astype(str).str.strip()
    df["all_day"] = df["all_day"].str.lower() == "true"

    # An entry whose start can't be read is still in the file, so its block stays done.
    known_ids = set(load_time_entries()["id"]) | set(unreadable_time_entries()["id"].str.strip())
    df["done"] = (df["done_entry_id"] != "") & df["done_entry_id"].isin(known_ids)
    return df


def save_planner_blocks(df):
    """Write the planner store, dropping the derived `done` column and writing `all_day`
    back out as text ("True"/"False" -- the file only holds text). Raises PermissionError if
    the file is open elsewhere, same as every other save here."""
    out = df.copy()
    for col in PLANNER_BLOCK_COLS:
        if col not in out.columns:
            out[col] = False if col == "all_day" else ""
    out = out[PLANNER_BLOCK_COLS].copy()
    out["all_day"] = out["all_day"].astype(bool).astype(str)
    out.to_csv(PLANNER_PATH, sep=";", index=False, encoding="utf-8-sig")


def _stored_planner(blocks):
    """Just the columns the file holds (plus `all_day` left as the real bool
    load_planner_blocks leaves it -- save_planner_blocks re-casts it to text at write time),
    dropping the derived `done` column. Mirrors _stored() above, for the same reason: a
    mutator concatenates a new row onto THIS, not onto a frame also carrying `done`, so pandas
    never has to invent a value for a column the new row doesn't have."""
    out = blocks.copy()
    for col in PLANNER_BLOCK_COLS:
        if col not in out.columns:
            out[col] = False if col == "all_day" else ""
    return out[PLANNER_BLOCK_COLS]


def _is_blank_time(value):
    """None, "" and NaT all mean "no time given". A bare truth test lets NaT through."""
    return pd.isna(value) or value == ""


def add_planner_block(blocks, start, end, **fields):
    """Append a new block. `end` blank (None, "", NaT) makes an UNTIMED block -- marked on
    `start`'s own day, with `start` normalized to that day's midnight and `end` left blank;
    otherwise a TIMED block spanning `start`..`end`. `fields` are any of the PLANNER_BLOCK_COLS
    text fields (project, category, major_task, tool, special_project, description,
    sp_task_id, done_entry_id). Returns the updated frame, ready for save_planner_blocks."""
    row = {col: "" for col in PLANNER_BLOCK_COLS}
    row.update({k: str(v or "").strip() for k, v in fields.items() if k in PLANNER_BLOCK_COLS})
    row["id"] = fields.get("id") or new_planner_id()
    if not _is_blank_time(end):
        row["all_day"] = False
        row["start"], row["end"] = iso_stamp(start), iso_stamp(end)
    else:
        row["all_day"] = True
        row["start"], row["end"] = iso_stamp(pd.Timestamp(start).normalize()), ""
    return pd.concat([_stored_planner(blocks), pd.DataFrame([row], columns=PLANNER_BLOCK_COLS)],
                     ignore_index=True)


def update_planner_block(blocks, block_id, **fields):
    """Update the given fields on one block, by id. Unknown ids are a no-op. Returns the
    updated frame.

    Giving the block both a real `start` and a real `end` here is the handover from untimed
    to timed described at the top of this section -- `end` is the one field only a timed
    block ever has, so its presence (not its absence) is what flips `all_day` to False,
    regardless of whether `all_day` was also passed in `fields`. Going the other way (timed
    back to untimed) is left to an explicit `all_day=True` -- there's no single field whose
    mere presence means "make this untimed again"."""
    out = blocks.copy()
    mask = out["id"] == block_id
    if not mask.any():
        return out
    for key, value in fields.items():
        if key not in PLANNER_BLOCK_COLS:
            continue
        if key == "all_day":
            out.loc[mask, key] = bool(value)
        elif key in ("start", "end"):
            out.loc[mask, key] = "" if _is_blank_time(value) else iso_stamp(value)
        else:
            out.loc[mask, key] = str(value or "").strip()
    if "end" in fields and not _is_blank_time(fields["end"]):
        out.loc[mask, "all_day"] = False
    return out


def delete_planner_blocks(blocks, ids):
    return blocks[~blocks["id"].isin(list(ids))].copy()


def planner_segments(blocks, week_start):
    """Timed planner blocks for the Monday-start week, shaped exactly like entry_segments'
    own output (TIME_ENTRY_COLS plus day/start_min/end_min/hours/running/lane/lanes) -- plus
    the two planner-only fields entry_segments doesn't know about, `sp_task_id` and
    `done_entry_id`.

    Built by handing the TIMED-only blocks straight to entry_segments: planner_blocks.csv
    writes start/end in the exact same iso_stamp text time_entries.csv does, and
    TIME_ENTRY_COLS' own projection already carries through every field entry_segments knows
    about -- it just doesn't know about sp_task_id/done_entry_id, which is why those two are
    merged back on afterwards (by `id`) rather than passed through.

    An UNTIMED (all_day) block is filtered out here EXPLICITLY, even though its blank `end`
    would also read as "still running" to entry_segments and get excluded that same way under
    now=None -- filtering on all_day directly means the two stores can't quietly start
    disagreeing if either one's blank-end convention ever changes out from under the other.
    See planner_all_day_items for where an untimed block actually belongs."""
    timed = blocks[~blocks["all_day"]]
    seg = entry_segments(timed, week_start, now=None)
    return seg.merge(timed[["id", "sp_task_id", "done_entry_id"]], on="id", how="left")


def _planner_label(row):
    """A reasonable display string for a planner block, which has no title field of its own
    -- description first (what was actually typed against it), then project, then major
    task. Shared by planner_all_day_items' `text` and planner_wash_blocks' `title`."""
    for key in ("description", "project", "major_task"):
        text = str(row.get(key, "") or "").strip()
        if text:
            return text
    return ""


def _untimed_fields(row):
    """The display/tag fields common to every rendering of one planner block -- shared by
    planner_all_day_items (which adds a week-relative `day`), planner_month_cells' own
    untimed items (which buckets by `date` instead), and _timed_item_fields below (which
    layers a clock time on top of this same base for a TIMED block's own month-view chip).

    `done` is the DERIVED fact load_planner_blocks already computes (done_entry_id is
    non-blank AND still a real row in time_entries.csv, not merely done_entry_id being set) --
    read straight off `row` rather than re-derived here, since this function has no access to
    the time log to re-check it against. Missing on a hand-built row with no `done` column
    (row.get's own default) reads as not-done, same as a block that has never been logged."""
    return {
        "id": row.get("id", ""), "text": _planner_label(row),
        "project": row.get("project", ""), "category": row.get("category", ""),
        "major_task": row.get("major_task", ""), "tool": row.get("tool", ""),
        "special_project": row.get("special_project", ""),
        "sp_task_id": row.get("sp_task_id", ""), "done_entry_id": row.get("done_entry_id", ""),
        "done": bool(row.get("done", False)),
    }


def _timed_item_fields(row, local_start):
    """Same shared fields as _untimed_fields, plus `time` -- the clock reading of THIS DAY's
    own portion of a timed block (`local_start`, formatted HH:MM), for the Planner's month
    view. A midnight-crossing block gets one item per day it touches (see planner_month_cells'
    own timed loop), each with its own day's local_start -- the second day's portion starts at
    that day's midnight, so it reads 00:00 there, which is the honest reading of what actually
    continues onto that day. Since 2026-12-23 this is the only time the month view states at
    all -- the cell's corner hour total was dropped (see kpi_charts.fig_planner_month) -- so
    the chip's own start time is all a reader gets there. NB `timed_hours` below is still
    computed and still part of this function's documented output, but nothing draws it any
    more; it is kept for a caller that wants the figure rather than deleted as unused."""
    fields = _untimed_fields(row)
    fields["time"] = local_start.strftime("%H:%M")
    return fields


def planner_all_day_items(blocks, week_start):
    """One dict per UNTIMED (all_day) planner block landing in the Monday-start week:
    {"id", "day" (0-6, Monday-first, the same convention events_in_week's own all-day items
    use), "text", "project", "category", "major_task", "tool", "special_project",
    "sp_task_id", "done_entry_id"}. A block outside the week, or a TIMED one, never appears
    here -- see planner_segments for those."""
    if blocks is None or not len(blocks):
        return []
    week_start = pd.Timestamp(week_start).normalize()
    untimed = blocks[blocks["all_day"]]
    if not len(untimed):
        return []
    starts = _parse_stamps(untimed, "start")
    items = []
    for pos in range(len(untimed)):
        start = starts.iloc[pos]
        if pd.isna(start):
            continue
        day_idx = (start.normalize() - week_start).days
        if not (0 <= day_idx <= 6):
            continue
        items.append({"day": int(day_idx), **_untimed_fields(untimed.iloc[pos])})
    items.sort(key=lambda i: (i["day"], i["text"]))
    return items


def planner_wash_blocks(blocks, week_start):
    """Timed planner blocks as a calendar wash, shaped exactly like kpi_calendar.planned_blocks
    (day/start_min/end_min/title/hours) -- plus `id` (a planner block has real identity, unlike
    a bare calendar event, which planned_blocks' own docstring notes needs none) and
    `kind="planner"`, so a future combined wash can tell this layer apart from Google
    Calendar's own.

    Built from planner_segments rather than re-deriving the day split a second time: a timed
    block crossing midnight has to be cut the same way for the wash as for the calendar's own
    tracked blocks. Lane assignment is dropped (planner_segments' own lane/lanes columns are
    ignored) -- kpi_charts._add_planned_layer already lane-packs whatever list of dicts it's
    handed, the same way it already does for Google Calendar's planned_blocks."""
    seg = planner_segments(blocks, week_start)
    if not len(seg):
        return []
    return [
        {"id": row["id"], "day": int(row["day"]), "start_min": float(row["start_min"]),
         "end_min": float(row["end_min"]), "hours": float(row["hours"]),
         "title": _planner_label(row), "kind": "planner"}
        for _, row in seg.iterrows()
    ]


def planner_month_cells(blocks, month_start):
    """One row per day of the calendar month containing `month_start` (any date inside that
    month -- the returned days always run from day 1 through the month's own last day,
    regardless of which day inside it was passed), for the Planner's month view. Returns a
    list of dicts: {"date", "timed_hours", "block_count", "untimed": [items], "timed": [items]}.

    A TIMED block is counted (and its hours added) on every day its drawn span actually
    touches -- the same "touches" semantics entry_segments/planner_segments use for a
    midnight-crossing block -- worked out here directly rather than through those, since both
    are scoped to a single Monday-start week and a month view spans several, with partial
    weeks hanging off either end. `timed` holds one item per day a timed block touches,
    carrying the same shared fields `untimed`'s own entries do PLUS `time` (see
    _timed_item_fields) -- a block crossing midnight contributes one item to EACH day it
    touches, not one to the block overall, the same "touches" semantics its own hours/count
    already use. Each day's `timed` list is sorted chronologically by that reading. `untimed`
    holds one item per untimed block landing on that day, carrying the same fields
    planner_all_day_items' own entries do (see _untimed_fields), with `date` in place of a
    week-relative `day`."""
    month_first = pd.Timestamp(month_start).normalize().replace(day=1)
    next_month = month_first + pd.DateOffset(months=1)
    cells = {d.date(): {"date": d.date(), "timed_hours": 0.0, "block_count": 0,
                        "untimed": [], "timed": []}
             for d in pd.date_range(month_first, next_month - pd.Timedelta(1, "D"), freq="D")}

    if blocks is None or not len(blocks):
        return list(cells.values())

    timed = blocks[~blocks["all_day"]]
    if len(timed):
        starts, ends = _parse_stamps(timed, "start"), _parse_stamps(timed, "end")
        for pos in range(len(timed)):
            start, end = starts.iloc[pos], ends.iloc[pos]
            if pd.isna(start) or pd.isna(end) or end <= start:
                continue
            seg_start, seg_end = max(start, month_first), min(end, next_month)
            row = timed.iloc[pos]
            day = seg_start.normalize()
            while day < seg_end:
                nxt = day + pd.Timedelta(1, "D")
                a, b = max(seg_start, day), min(seg_end, nxt)
                cell = cells.get(day.date())
                if b > a and cell is not None:
                    cell["timed_hours"] += (b - a).total_seconds() / 3600
                    cell["block_count"] += 1
                    cell["timed"].append({"date": day.date(), **_timed_item_fields(row, a)})
                day = nxt

    untimed = blocks[blocks["all_day"]]
    if len(untimed):
        starts = _parse_stamps(untimed, "start")
        for pos in range(len(untimed)):
            start = starts.iloc[pos]
            if pd.isna(start):
                continue
            cell = cells.get(start.normalize().date())
            if cell is not None:
                cell["untimed"].append({"date": start.normalize().date(),
                                        **_untimed_fields(untimed.iloc[pos])})

    for cell in cells.values():
        cell["timed"].sort(key=lambda item: item["time"])

    return list(cells.values())


def task_markers(all_tasks, goals_df, first_day, last_day):
    """Calendar markers for the Planner's month/week view: one dict per
    {"date", "kind", "project", "task_id", "text"}, kind in {"start", "due", "done",
    "predicted"}, for every task start/due date and every project's predicted_end falling
    within [first_day, last_day] (inclusive of both ends).

    A DONE task never yields a start/due marker -- the same rule task_schedule already
    applies (`if task.get("done"): continue`) -- but it isn't simply dropped: where its own
    task_done_on_date falls in range, it yields a "done" marker instead (text=the task, same
    as a start/due marker), so a task that was due Tuesday and finished Tuesday reads as
    completed rather than vanishing. A done task with no recorded done_on (one marked done
    before that field existed -- see new_task) yields no marker at all -- the same "no record,
    no guess" stance task_done_on_date itself takes.

    READ-ONLY: this never writes a task's own start/due/done_on -- those are set in exactly
    four places in pages/2_Special_Projects.py (see that file) and nowhere else; this function
    must not grow a fifth.

    A FINISHED project (goals_df["_finished"] True) contributes NOTHING -- not its task
    dates, not a "done" marker for any of its tasks, not its predicted end. This isn't only
    "don't show it": predicted_end (see that function) falls back to "the latest planned date
    overall" once every task is done, so a finished project would otherwise plant a
    predicted-end marker on a date that's no longer a live plan at all. predicted_end ITSELF
    is left untouched by this rule -- the Special Projects card's own planned-vs-actual line
    depends on that same fallback."""
    first_day = pd.Timestamp(first_day).normalize().date()
    last_day = pd.Timestamp(last_day).normalize().date()
    finished = set()
    if goals_df is not None and "Project" in getattr(goals_df, "columns", []) \
            and "_finished" in getattr(goals_df, "columns", []):
        finished = {str(p).strip() for p, f in zip(goals_df["Project"], goals_df["_finished"]) if f}

    markers = []
    for project, tasks in (all_tasks or {}).items():
        if project in finished:
            continue
        for task in tasks:
            task_id = task.get("id", "")
            text = (task.get("text") or "").strip() or "(untitled task)"
            if task.get("done"):
                done_on = task_done_on_date(task)
                if done_on is not None and first_day <= done_on <= last_day:
                    markers.append({"date": done_on, "kind": "done", "project": project,
                                    "task_id": task_id, "text": text})
                continue
            start = task_start_date(task)
            if start is not None and first_day <= start <= last_day:
                markers.append({"date": start, "kind": "start", "project": project,
                                "task_id": task_id, "text": text})
            due = task_due_date(task)
            if due is not None and first_day <= due <= last_day:
                markers.append({"date": due, "kind": "due", "project": project,
                                "task_id": task_id, "text": text})
        end = predicted_end(tasks)
        if end is not None and first_day <= end <= last_day:
            markers.append({"date": end, "kind": "predicted", "project": project,
                            "task_id": "", "text": project})
    markers.sort(key=lambda m: (m["date"], m["kind"], m["project"]))
    return markers


def project_tasks_for(all_tasks, goals_df, special_project):
    """A special project's own UNFINISHED checklist tasks, as (task_id, text) pairs -- for
    offering "which task is this block for" once a planner block is tagged with a special
    project. Empty for: a blank tag, a tag that isn't in the ratings sheet (goals_df["Project"]),
    and a project whose goals_df["_finished"] is True.

    The names match BY CONSTRUCTION, not guesswork -- tag_options builds the special_projects
    dropdown straight from goals_df["Project"], and load_project_tasks() is keyed by that same
    stripped project name."""
    tag = str(special_project or "").strip()
    if not tag or goals_df is None or "Project" not in getattr(goals_df, "columns", []):
        return []
    match = goals_df[goals_df["Project"].astype(str).str.strip() == tag]
    if match.empty or bool(match.iloc[0].get("_finished", False)):
        return []
    tasks = (all_tasks or {}).get(tag, [])
    return [(t.get("id", ""), (t.get("text") or "").strip() or "(untitled task)")
            for t in tasks if not t.get("done")]
