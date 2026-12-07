"""Data Health — every "something needs fixing" flag the other pages already compute,
gathered in one place so a look here replaces a page-by-page sweep. Nothing is computed
fresh: each section calls the exact function (or reads the exact dict key) its own page
already uses, so a flag here and the one on that page can never drift apart. Streamlit's
multipage nav can't jump straight to a widget on another page, so every row names where to
go fix it instead."""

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

periods = kcache.discover_periods()
if not periods:
    st.error("No reporting-period sheets found in any KPI*.xlsx file in ../Data.")
    st.stop()

period_labels = [p["label"] for p in periods]
default_period_label = st.session_state.get("selected_period", period_labels[0])
if default_period_label not in period_labels:
    default_period_label = period_labels[0]
period_label = st.selectbox(
    "Reporting period", period_labels, index=period_labels.index(default_period_label), key="selected_period",
)
period = next(p for p in periods if p["label"] == period_label)
st.caption("**Bad dates** and **Needs attention** are scoped to the period above. "
           "**Behind schedule** (Special Project tasks) and the **Gains workbook** check "
           "apply across every period — neither page they come from has a period selector either.")

page_nav([
    ("Bad dates", "health-dates"), ("Needs attention", "health-attention"),
    ("Behind schedule", "health-tasks"), ("Gains workbook", "health-gains"),
])

df, *_ = kcache.load_timelog(dark=st.context.theme.type == "dark")
df_period_for_hours = kd.filter_to_period(df, period)
projects = kcache.load_projects(period["file"], period["sheet"])
pause_notes = kd.load_pause_notes()

# --- Gather every check up front, so the all-clear banner (which needs to know whether
# ANYTHING is wrong before anything below it renders) doesn't have to re-run them. -----------

lead_df = kd.lead_time_table(projects, df_period_for_hours, period_end=period["end"],
                              pause_notes=pause_notes)
date_flags = lead_df[lead_df["flag"] != ""] if len(lead_df) else lead_df

attention = kd.project_attention(projects, df_period_for_hours)
ATTENTION_STYLE = {
    "not started": ("🚩", "Not started"),
    "quiet": ("⏳", "Quiet"),
    "to close": ("📋", "Ready to close"),
}

sched_tasks = kcache.load_project_tasks()
_upcoming, overdue_tasks = kd.task_schedule(sched_tasks)

try:
    gains_data = kcache.load_expected_gains()
    gains_error = None
except (FileNotFoundError, PermissionError) as exc:
    gains_data = None
    gains_error = str(exc)

n_flagged = (
    len(date_flags) + len(attention) + len(overdue_tasks)
    + (0 if gains_data is None else sum(
        len(gains_data[k]) for k in
        ("unmatched_tools", "unmatched_projects", "unmatched_reuse_ids", "ungrouped_gains")))
    + (1 if gains_error else 0)
)

st.divider()
if not n_flagged:
    st.success("Nothing flagged — every check below came back clean.", icon="✅")
else:
    st.warning(f"**{n_flagged}** thing{'s' if n_flagged != 1 else ''} flagged across the "
               "checks below.", icon="🩺")
st.divider()


def render_section(anchor_id, icon, title, items, fix_hint, empty_text):
    """One subsection: always visible (so "nothing checked yet" and "checked, all clear"
    never look the same), itemized when there's something to flag, with a single pointer
    back to where to fix it."""
    anchor(anchor_id)
    st.subheader(f"{icon} {title}")
    if not items:
        st.caption(empty_text)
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
)

# --- 3. Behind schedule ------------------------------------------------------------------
render_section(
    "health-tasks", "⚠️", "Behind schedule",
    [f"**{e['project']}** — \"{e['text']}\" was due {e['due'].strftime('%d %b %Y')} "
     f"({abs(e['days'])} day{'' if abs(e['days']) == 1 else 's'} late)" for e in overdue_tasks],
    "Go to **Special Projects** → What's next section to reschedule or tick it done.",
    "No Special Project task is overdue.",
)

# --- 4. Gains workbook -------------------------------------------------------------------
if gains_error is not None:
    render_section("health-gains", "🏷️", "Gains workbook",
                    [f"Couldn't read the gains workbook — {gains_error}"],
                    "Go to **Gains & Outputs** to see (and fix) the underlying file problem.",
                    "")
else:
    gains_items = []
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
        "Go to **Gains & Outputs** → Data health section to add the missing rows or "
        "assign the gain column(s) a group.",
        "Nothing missing or unassigned in the gains workbook.",
    )

    # "rowless" is the COMPLETE list (unmatched_tools/unmatched_projects above already drop
    # Deprecated/Active=False/evolved ones, since those have nothing left to nag about) -- this
    # button is for giving EVERY tool/Special Project a row, including those, so each one can
    # at least hold its own Reuse & lineage data if it's ever worth recording.
    rowless = list(gains_data["rowless_tools"]) + list(gains_data["rowless_projects"])
    if rowless and not READONLY:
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
            if failed:
                st.warning("gains.xlsx is open in Excel (or locked by OneDrive) -- couldn't add: "
                           + ", ".join(failed))
            else:
                st.success("Done. Reloading...")
            st.rerun()
