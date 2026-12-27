"""Data Health — every "something needs fixing" flag the other pages already compute,
gathered in one place so a look here replaces a page-by-page sweep. Nothing is computed
fresh: each section calls the exact function (or reads the exact dict key) its own page
already uses, so a flag here and the one on that page can never drift apart. Streamlit's
multipage nav can't jump straight to a widget on another page, so every row names where to
go fix it instead."""

import zipfile

import pandas as pd
import streamlit as st

import kpi_cache as kcache
import kpi_charts as kc
import kpi_data as kd
import kpi_gains_editor as kge
import kpi_style as ks
from kpi_style import anchor, page_nav

st.set_page_config(page_title="Data Health", page_icon="🩺", layout="wide")
kc.set_theme(dark=st.context.theme.type == "dark")
ks.inject(dark=st.context.theme.type == "dark")

if st.query_params.get("readonly") is not None:
    st.session_state["readonly"] = st.query_params.get("readonly") in ("1", "true", "yes", "True")
READONLY = st.session_state.get("readonly", False)

ks.header("Data Health",
          "Every data-quality flag the other pages compute, gathered in one place — what's "
          "wrong, and where to go fix it.")

# What a locked, half-synced or badly re-saved file raises. ValueError covers a wrong encoding
# and every pandas parse error, BadZipFile a damaged workbook, KeyError a missing column.
FILE_ERRORS = (OSError, ValueError, KeyError, zipfile.BadZipFile)
FILE_HINT = ("Close the file if it's open in Excel and refresh; if it's damaged, restore an "
             "earlier version from OneDrive.")
NOT_CHECKED = "Not checked — see the file error at the top of the page."


def try_read(load, *args, **kwargs):
    """(result, None), or (None, exc) when the file can't be read: one bad file must not take
    down the checks that don't need it."""
    try:
        return load(*args, **kwargs), None
    except FILE_ERRORS as exc:
        return None, exc


def reason(exc):
    return f"`{type(exc).__name__}: {exc}`"


periods, periods_error = try_read(kcache.discover_periods)
if periods_error is None and not periods:
    st.error("No reporting-period sheets found in any KPI*.xlsx file in ../Data.")
    st.stop()

period = None
if periods:
    period_labels = [p["label"] for p in periods]
    default_period_label = st.session_state.get("selected_period", period_labels[0])
    if default_period_label not in period_labels:
        default_period_label = period_labels[0]
    period_label = st.selectbox(
        "Reporting period", period_labels, index=period_labels.index(default_period_label), key="selected_period",
    )
    period = next(p for p in periods if p["label"] == period_label)
# The unsent-time check points at Time Tracker, which a read-only link does not have.
st.caption("**Bad dates** and **Needs attention** are scoped to the period above. "
           "**Behind schedule** (Special Project tasks)"
           + (" and the **Gains workbook** check " if READONLY else
              ", the **Gains workbook** check and **Not yet in the time log** ")
           + "apply across every period.")

page_nav([
    ("Bad dates", "health-dates"), ("Needs attention", "health-attention"),
    ("Behind schedule", "health-tasks"), ("Gains workbook", "health-gains"),
    *([] if READONLY else [("Not yet in the time log", "health-unsent")]),
])

timelog, log_error = try_read(kcache.load_timelog, dark=st.context.theme.type == "dark")
projects, projects_error = (
    try_read(kcache.load_projects, period["file"], period["sheet"]) if period else (None, None))
df_period_for_hours = (
    kd.filter_to_period(timelog[0], period) if timelog is not None and period else None)
try:
    pause_notes, pause_error = kd.load_pause_notes(), None
except OSError as exc:
    pause_notes, pause_error = {}, exc

# --- Gather every check up front, so the all-clear banner (which needs to know whether
# ANYTHING is wrong before anything below it renders) doesn't have to re-run them. -----------

dates_checked = projects is not None
date_flags = pd.DataFrame()
if dates_checked:
    # The flags come from the tracker's own dates, so they stand without the time log.
    lead_df = kd.lead_time_table(projects, df_period_for_hours, period_end=period["end"],
                                  pause_notes=pause_notes)
    date_flags = lead_df[lead_df["flag"] != ""] if len(lead_df) else lead_df

# Without the time log every open project would read as "no hours ever logged".
attention_checked = projects is not None and df_period_for_hours is not None
attention = (kd.project_attention(projects, df_period_for_hours) if attention_checked
             else pd.DataFrame())
ATTENTION_STYLE = {
    "not started": ("🚩", "Not started"),
    "quiet": ("⏳", "Quiet"),
    "to close": ("📋", "Ready to close"),
}

try:
    sched_tasks, tasks_error = kcache.load_project_tasks(), None
except OSError as exc:
    sched_tasks, tasks_error = {}, exc
# Only unfinished projects still on the ratings sheet, as Special Projects itself lists them.
goals_df, goals_error = try_read(kcache.load_goals)
overdue_tasks = []
if goals_error is None:
    _upcoming, overdue_tasks = kd.task_schedule(kd.open_project_tasks(sched_tasks, goals_df))

gains_data, gains_error = try_read(kcache.load_expected_gains)

# Promoted tools a hand edit in Excel has cut off from their project. A tools.xlsx that can't
# be read is reported by the gains check below, which reads it too.
tools_df, tools_error = try_read(kcache.load_tools)
no_project, renamed_tools = (
    kd.broken_promotions(tools_df, goals_df)
    if goals_error is None and tools_error is None else ([], []))

unsent, unsent_error = [], None
if not READONLY and log_error is None:
    _entries, unsent_error = try_read(kcache.load_time_entries)
    if unsent_error is None:
        try:
            unsent = kcache.unsent_weeks(pd.Timestamp.now())
        except OSError as exc:
            unsent_error = exc

# The files several checks share: said once, above the sections that then read "Not checked".
file_errors = [f"Couldn't read {name}. {FILE_HINT}  \nReason: {reason(exc)}" for name, exc in (
    ("one of the KPI workbooks in Data/", periods_error),
    (f"Data/{period['file'].name}" if period else "", projects_error),
    (f"Data/{kd.TIMELOG_PATH.name}", log_error),
    (f"Data/{kd.GOALS_PATH.name}", goals_error),
) if exc is not None]

n_flagged = (
    len(date_flags) + len(attention) + len(overdue_tasks)
    + (0 if gains_data is None else sum(
        len(gains_data[k]) for k in
        ("unmatched_tools", "unmatched_projects", "unmatched_reuse_ids", "ungrouped_gains")))
    + (1 if gains_error else 0)
    + len(no_project) + len(renamed_tools)
    + len(unsent) + (1 if unsent_error else 0)
    + (1 if pause_error else 0) + (1 if tasks_error else 0) + len(file_errors)
)

st.divider()
if not n_flagged:
    st.success("Nothing flagged — every check below came back clean.", icon="✅")
else:
    st.warning(f"**{n_flagged}** thing{'s' if n_flagged != 1 else ''} flagged across the "
               "checks below.", icon="🩺")
for message in file_errors:
    st.error(message)
st.divider()


def render_section(anchor_id, icon, title, items, fix_hint, empty_text, help=None,
                   unreadable=None, checked=True):
    """One subsection: always visible (so "nothing checked yet" and "checked, all clear"
    never look the same), itemized when there's something to flag, with a single pointer
    back to where to fix it."""
    anchor(anchor_id)
    st.subheader(f"{icon} {title}", help=help)
    if unreadable:
        ks.store_error(*unreadable)
    if not items:
        if checked:
            st.caption(empty_text)
        elif not unreadable:
            st.caption(NOT_CHECKED)
        return
    for item in items:
        st.markdown(f"- {item}")
    st.caption(fix_hint)


# --- 1. Bad dates ----------------------------------------------------------------------
render_section(
    "health-dates", "📅", "Bad dates",
    [f"**{r['Project tag']}** — {r['flag']}" for _, r in date_flags.iterrows()],
    "Go to **Projects Review** → Turnaround section to fix the dates.",
    "No impossible or out-of-order dates in this period's tracker.",
    unreadable=(kd.PAUSE_NOTES_PATH, pause_error,
                "The date checks here don't use it.") if pause_error else None,
    checked=dates_checked,
)

# --- 2. Needs attention ------------------------------------------------------------------
render_section(
    "health-attention", "🚩", "Needs attention",
    [f"{ATTENTION_STYLE[r['kind']][0]} **{r['Project tag']}** — "
     f"{ATTENTION_STYLE[r['kind']][1]} — {r['detail']}" for _, r in attention.iterrows()],
    "Go to **Projects Review** → Needs attention section (log hours, chase a close, or "
    "register a start).",
    "Nothing stalling — every open project has had hours logged recently, and all "
    "delivered projects have a Closing Day.",
    checked=attention_checked,
)

# --- 3. Behind schedule ------------------------------------------------------------------
render_section(
    "health-tasks", "⚠️", "Behind schedule",
    [f"**{e['project']}** — \"{e['text']}\" was due {e['due'].strftime('%d %b %Y')} "
     f"({abs(e['days'])} day{'' if abs(e['days']) == 1 else 's'} late)" for e in overdue_tasks],
    "Go to **Special Projects** → What's next section to reschedule or tick it done.",
    "No Special Project task is overdue.",
    unreadable=(kd.TASKS_PATH, tasks_error,
                "Overdue tasks couldn't be checked.") if tasks_error else None,
    checked=tasks_error is None and goals_error is None,
)

# --- 4. Gains workbook -------------------------------------------------------------------
link_items = [
    f"Tool **{tool}** was promoted from \"{source}\", but no special project has that name"
    for tool, source in no_project
] + [
    f"Tool **{tool}** was promoted from \"{source}\", but no longer has that name"
    for tool, source in renamed_tools
]
link_hints = []
if no_project:
    link_hints.append(
        "For a missing project: give it that name again on its card in **Special Projects**. If "
        "it is gone for good, add a project with that name to the ratings table there, save, then "
        "delete it and save again: that lets the tool carry on by itself. Do this before adding "
        "any gains row for it.")
if renamed_tools:
    link_hints.append("For a renamed tool: give it the project's name again on its card in "
                      "**Tools & AI Skills**.")

if gains_error is not None:
    render_section("health-gains", "🏷️", "Gains workbook",
                    [f"Couldn't read {kd.EXPECTED_GAINS_PATH.name}, or a workbook it is checked "
                     f"against ({kd.GOALS_PATH.name}, {kd.TOOLS_PATH.name}, KPI*.xlsx) — "
                     f"{reason(gains_error)}", *link_items],
                    " ".join([FILE_HINT, *link_hints]), "")
else:
    gains_items, gains_hints = list(link_items), list(link_hints)
    # A project renamed by hand is still on the gains store under its old name: the button
    # below would add a second row for it under the new one.
    add_all = not READONLY and not no_project
    if gains_data["unmatched_tools"] or gains_data["unmatched_projects"]:
        gains_hints.append(
            "Add missing rows in **Gains & Outputs** → ✏️ Edit what delivers what"
            + (", or all at once with the button below." if add_all else "."))
    if gains_data["unmatched_reuse_ids"]:
        gains_hints.append("Fix a reuse id on that development's own card, in **Tools & AI "
                           "Skills** or **Special Projects**.")
    if gains_data["ungrouped_gains"]:
        gains_hints.append("A gain column gets its group in the code: add its name to "
                           "`GAIN_GROUPS` in `Dashboard/kpi_data.py`.")
    if gains_data["unmatched_tools"]:
        gains_items.append("Tools with no row in the gains store at all: "
                            + ", ".join(gains_data["unmatched_tools"]))
    if gains_data["unmatched_projects"]:
        gains_items.append("Special Projects with no row in the gains store at all: "
                            + ", ".join(gains_data["unmatched_projects"]))
    if gains_data["unmatched_reuse_ids"]:
        gains_items.append("Reuse user-project ids with no match in the project tracker: "
                            + ", ".join(gains_data["unmatched_reuse_ids"]))
    if gains_data["ungrouped_gains"]:
        gains_items.append("Gain column(s) not yet assigned to a group: "
                            + ", ".join(gains_data["ungrouped_gains"]))
    render_section(
        "health-gains", "🏷️", "Gains workbook", gains_items,
        " ".join(gains_hints),
        "Nothing missing or unassigned in the gains workbook.",
    )

    # "rowless" is the COMPLETE list (unmatched_tools/unmatched_projects above already drop
    # retired ones, since those have nothing left to nag about) -- this
    # button is for giving EVERY tool/Special Project a row, including those, so each one can
    # at least hold its own Reuse & lineage data if it's ever worth recording.
    rowless = list(gains_data["rowless_tools"]) + list(gains_data["rowless_projects"])
    if rowless and add_all:
        st.caption(f"{len(rowless)} tool{'s' if len(rowless) != 1 else ''}/Special "
                   f"Project{'s' if len(rowless) != 1 else ''} with no gains-store row at all "
                   f"(nagged above or not): " + ", ".join(rowless))
        if st.button("➕ Add a gains-store row for all of these"):
            failed = []
            for name in gains_data["rowless_tools"]:
                try:
                    kge.add_development(name, "Tools", "", "", "")
                except PermissionError:
                    failed.append(name)
            for name in gains_data["rowless_projects"]:
                try:
                    kge.add_development(name, "Special Project", "", "", "")
                except PermissionError:
                    failed.append(name)
            # Kept for the next run: st.rerun() discards anything drawn in this one.
            st.session_state["health_gains_result"] = (len(rowless) - len(failed), failed)
            st.rerun()

# Outside the branches above: a gains.xlsx still locked on the rerun lands in the first one.
n_added, not_added = st.session_state.pop("health_gains_result", (0, []))
if n_added:
    st.success(f"Added a gains-store row for {n_added} "
               f"development{'s' if n_added != 1 else ''}.")
if not_added:
    st.warning("gains.xlsx is open in Excel (or locked by OneDrive), so these weren't added: "
               + ", ".join(not_added) + ". Close it and try again.")

# --- 5. Tracked time not yet in the time log --------------------------------------------------
if not READONLY:
    if unsent_error is not None:
        unsent_items = [f"Couldn't read {kd.TIME_ENTRIES_PATH.name} or "
                        f"{kd.PUSH_RECORD_PATH.name} — {reason(unsent_error)}"]
        unsent_hint = FILE_HINT
    else:
        unsent_hint = ("Go to **Time Tracker**, pick that week, and send it from the "
                       "**Breakdown** tab.")
        if any(w["duplicates"] for w in unsent):
            unsent_hint += (" A send skips rows duplicated in the log: merge them first in "
                            "**Overview** → Week view.")
        unsent_items = [
            f"Week of **{kd.format_week_label(w['week_start'], w['week_start'] + pd.Timedelta(6, 'D'))}"
            f"** — {kd.format_hm(w['hours'])} "
            f"short: {w['status']}" for w in unsent]
    render_section(
        "health-unsent", "📤", "Not yet in the time log", unsent_items,
        unsent_hint,
        "Every finished week of tracked time is in the time log.",
        checked=log_error is None,
        help="Compares tracked time with the time log, leaving out the current week. A log "
             "figure rounded up is not flagged; for a row with no record of a send, one "
             "rounded or corrected down is.",
    )
