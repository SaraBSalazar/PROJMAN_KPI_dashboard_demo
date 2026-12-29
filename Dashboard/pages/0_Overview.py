"""Overview — Week / Month / Year views over the live time log and project tracker. Run
the dashboard with:  streamlit run KPI_Report.py  (this page itself is routed to by that
entrypoint's st.navigation, not run directly).
Every rerun re-reads the Excel/CSV files in ../Data, so editing them and refreshing the
page (or touching any control) always shows the latest data."""

from collections import defaultdict

import pandas as pd
import streamlit as st

import kpi_cache as kcache
import kpi_charts as kc
import kpi_data as kd
import kpi_style as ks
from kpi_style import anchor, page_nav

st.set_page_config(page_title="KPI Report", page_icon="📊", layout="wide")
dark_theme = st.context.theme.type == "dark"
kc.set_theme(dark=dark_theme)
ks.inject(dark=dark_theme)

# A link with ?readonly=true hides every editing control on every page (session_state keeps
# it in effect across page navigation even if the URL's query string itself gets dropped by
# the sidebar's client-side routing; re-checking query_params each page still lets a direct
# deep-link into another page with ?readonly=true on it work on its own).
if st.query_params.get("readonly") is not None:
    st.session_state["readonly"] = st.query_params.get("readonly") in ("1", "true", "yes", "True")
READONLY = st.session_state.get("readonly", False)
if READONLY:
    st.info("📖 Read-only view — editing controls are hidden.", icon="📖")

# Project work at the CATEGORY level: both project categories together, as opposed to
# org/admin, training, or non-project meeting time.
PROJECT_CATEGORIES = ["Projects", "Projects-Development"]
# "Development" = time spent building things -- tools and AI Skills -- wherever it was
# logged, so it is keyed on the major task rather than the category: a tool built for a
# user project and one built for internal use both count.
DEV_MAJOR_TASKS = ["Tools", "AI Skills"]


def _keep_choice(key, options, default, hold=False):
    """The stored pick for `key`, moved to `default` first if there is none, it isn't offered
    any more (a remembered week of another period), or the default itself has moved on since
    (a tab left open into a new week or month) -- unless this run is the user picking. `hold`
    keeps the pick while the table below it has unsaved edits or held rows. Call before the
    widget is drawn."""
    pick = st.session_state.get(key)
    picked = pick != st.session_state.get(f"{key}_shown")
    moved = st.session_state.get(f"{key}_default") != default
    if pick not in options or (moved and not hold and not picked):
        st.session_state[key] = default
    if not hold:
        st.session_state[f"{key}_default"] = default
    st.session_state[f"{key}_shown"] = st.session_state[key]
    return st.session_state[key]


def _has_edits(editor_key):
    state = st.session_state.get(editor_key, {})
    return any(state.get(k) for k in ("edited_rows", "added_rows", "deleted_rows"))


def _has_removals(delrows_key):
    state = st.session_state.get(delrows_key)
    return bool(state and state["selection"]["rows"])


def _arrow_select(label, options, key, locked=False, today_help=None, **kwargs):
    """A selectbox with ◀ ▶ buttons that step through its own list, stopping at the ends.
    `today_help` adds a Today button beside them, with that tooltip."""
    pos = options.index(st.session_state[key])
    cols = st.columns([0.5, 0.5, 0.8, 8.2] if today_help else [0.5, 0.5, 9], vertical_alignment="bottom")
    for col, arrow, suffix, target in ((cols[0], "◀", "prev", pos - 1), (cols[1], "▶", "next", pos + 1)):
        at_end = not 0 <= target < len(options)
        # A callback, so the selectbox's key is written before the next run draws it.
        col.button(arrow, key=f"{key}_{suffix}", help=f"{'Previous' if suffix == 'prev' else 'Next'} {label.lower()}",
                   disabled=locked or at_end, width="stretch", on_click=st.session_state.__setitem__,
                   args=(key, None if at_end else options[target]))
    if today_help:
        # Clears the pick, so _keep_choice takes the default as it stands on the click, not the
        # one this run drew the button with (a tab left open into a new week).
        cols[2].button("Today", key=f"{key}_today", help=today_help, disabled=locked, width="stretch",
                       on_click=st.session_state.__setitem__, args=(key, None))
    return cols[-1].selectbox(label, options, key=key, persist_state="session", disabled=locked,
                              **kwargs)


df, CATEGORY_ORDER, CATEGORY_COLORS, task_category, raw_df = kcache.load_timelog(dark=dark_theme)
periods = ks.load_periods()
today = pd.Timestamp.now().normalize()

# --- Header: title + period selector -------------------------------------------------------
left, right = st.columns([3, 1])
with left:
    ks.header("KPI Report",
              "Time log · project tracker · special projects · tools inventory")
with right:
    period = ks.period_selector(periods)
period_label = period["label"]
is_active_period = period["start"] <= today < period["end"]

with st.sidebar:
    st.subheader("About this dashboard")
    st.caption(
        "Reads ../Data/track_time.csv, every KPI*.xlsx file, and Special_Projects_Ratings.xlsx live. "
        "Edit a file and rerun (or just interact with any control) to see the update."
    )
    with st.expander("📖 Category & task glossary"):
        st.markdown(kd.GLOSSARY_MD)

df_period = kd.filter_to_period(df, period)
df_period_labeled, months_present = kd.label_period_months(df_period)
projects = kcache.load_projects(period["file"], period["sheet"])
project_desc = kd.project_descriptions(projects)

# Real, tracker-registered projects -- for "Projects touched" tiles. The time log's own
# distinct Project tags also include non-project buckets (Org & Admin, Consulting,
# Trainning, Seminário, ...) and the occasional mistagged/orphan tag that was never
# actually registered in the tracker; a positive match against the tracker itself catches
# both, with no blocklist to keep growing as new buckets get added.
REAL_PROJECT_TAGS = set(projects["Project tag"].astype(str).str.strip()) - {""}

tab_week, tab_month, tab_year = st.tabs(["📅 Week", "🗓️ Month", "📈 Year"])

# ============================================================================================
# WEEK
# ============================================================================================
with tab_week:
    # New rows a save couldn't write, by week: put back into the blank rows until they are.
    held = st.session_state.setdefault("held_rows", {})
    weeks = kd.selectable_weeks(df, period, today, keep=held)
    if not weeks:
        st.info(
            "track_time.csv has no entries for this reporting period — the Week/Month/Year-time "
            "views are empty, but the project tracker itself (received vs finished, complexity, "
            "who-we-work-with, etc.) is unaffected — see the Year tab and the **Projects Review** page."
        )
    else:
        default_start = kd.default_week(weeks, today)
        week_options = [w[0] for w in weeks]
        week_labels = {w[0]: w[1] for w in weeks}
        selected_start = _keep_choice("week_select", week_options, default_start,
                                      hold=_has_edits(st.session_state.get("week_editor_key"))
                                      or _has_removals(st.session_state.get("week_delrows_key"))
                                      or st.session_state.get("week_select") in held)
        selected_label = week_labels[selected_start]

        week_mask = df["_week_sort"] == selected_start
        week_raw = raw_df.loc[df.index[week_mask], kd.EDIT_COLS].copy()
        # Show the already-renamed major task label (e.g. "AI Skills", not the raw file's
        # stale "AI Agent") so it always matches an option above -- saving this row then
        # naturally migrates it to the current name.
        week_raw["Major task name (chart)"] = df.loc[df.index[week_mask], "Major task name (chart)"]
        week_sig = kd.content_sig(week_raw)

        # Worked out before the week picker is drawn: it and its arrows lock while the table
        # below has unsaved edits.
        has_pending = False
        if not READONLY:
            cur_sort = st.session_state.get("week_sort_col", "(file order)")
            cur_desc = st.session_state.get("week_sort_dir", "⬆ Ascending") == "⬇ Descending"
            # week_resets moves both tables to new keys after a save or discard: dropping their
            # state under the same key leaves the old cells on screen.
            key_tail = (f"{period_label}_{selected_label}_{cur_sort}_{cur_desc}_{week_sig}_"
                        f"{st.session_state.get('week_resets', 0)}")
            editor_key, delrows_key = f"editor_{key_tail}", f"delrows_{key_tail}"
            st.session_state["week_editor_key"] = editor_key
            st.session_state["week_delrows_key"] = delrows_key
            held_rows = held.get(selected_start, [])
            has_pending = bool(held_rows) or _has_edits(editor_key) or _has_removals(delrows_key)

        _arrow_select("Week", week_options, "week_select", locked=has_pending,
                      today_help="This week (a past year: its last logged week)",
                      format_func=lambda s: week_labels[s])
        week_df = df[week_mask]
        previous_start = selected_start - pd.Timedelta(7, "D")
        previous_df = df[df["_week_sort"] == previous_start]
        previous_label = kd.format_week_label(previous_start, previous_start + pd.Timedelta(6, "D"))

        page_nav([
            ("Hours this week", "week-hours"), ("By project & task", "week-by-task"),
            ("Change from last week", "week-change"), ("Time log", "week-timelog"),
        ])

        # Headline numbers for the selected week. No week-on-week delta on the hours tile --
        # the "Change from last week" charts below already cover that comparison.
        total_week_hours = week_df["Hours (exact)"].sum()
        week_worked = kd.worked_rows(week_df)
        m1, m2, m3 = st.columns(3)
        m1.metric("Hours logged", kd.format_hm(total_week_hours),
                  help="Total hours logged this week, all categories.")
        m2.metric("Projects touched", int(week_worked.loc[week_worked["Project"].isin(REAL_PROJECT_TAGS), "Project"].nunique()),
                  help="Distinct project-tracker projects with hours above 0 this week. Non-project "
                       "buckets (Org & Admin, meetings, ...) and tags not in the project tracker aren't counted, "
                       "so this can be lower than the number of bars in the chart below.")
        m3.metric("Entries", int(len(week_worked)),
                  help="Time-log rows with hours above 0 this week.")

        anchor("week-hours")
        c1, c2 = st.columns([1.3, 1])
        with c1:
            st.plotly_chart(kc.fig_week_hours_by_project(week_df, selected_label, project_desc), width="stretch")
        with c2:
            cat_hours = kc.category_hours_frame(week_df, CATEGORY_ORDER, CATEGORY_COLORS)
            st.plotly_chart(
                kc.fig_category_donut(cat_hours, f"Category share — week of {selected_label}",
                                       "No hours logged yet for this week"),
                width="stretch",
            )

        anchor("week-by-task")
        st.plotly_chart(
            kc.fig_hours_by_project_task(week_df, selected_label, task_category, CATEGORY_ORDER, CATEGORY_COLORS),
            width="stretch",
        )

        st.subheader("Change from last week", anchor="week-change")
        st.caption(
            "Diverging bars: each project's/category's hour change versus the previous calendar "
            "week — green for an increase, red for a decrease. No hours in one of the two weeks "
            "counts as 0 for that week rather than being dropped."
        )
        delta_p = kc.change_delta(week_df, previous_df, "Project")
        delta_c = kc.change_delta(week_df, previous_df, "Category")
        ch1, ch2 = st.columns(2)
        with ch1:
            st.plotly_chart(
                kc.fig_change_bars(delta_p, f"By project ({previous_label} → {selected_label})",
                                    "No change from last week", height=380),
                width="stretch",
            )
        with ch2:
            st.plotly_chart(
                kc.fig_change_bars(delta_c, f"By category ({previous_label} → {selected_label})",
                                    "No change from last week", height=380),
                width="stretch",
            )

        st.divider()
        st.subheader(f"Time log — week of {selected_label}", anchor="week-timelog")

        # Sort controls -- the editable grid itself can't sort while rows are addable, so
        # reorder the frame before handing it to the editor. orig_index follows the same
        # order, so saving maps each editor row back to the right file row regardless.
        SORT_COLS = {
            "Project": "Weekly entry name (chart)", "Category": "Category",
            "Major task": "Major task name (chart)", "Hrs": "Hrs",
            "Tool/AI name": "Tool/AI name", "Special project": "Special project name",
        }
        if not READONLY:
            # Re-sorting remounts the editor under a new key, which would silently discard
            # any unsaved edits -- so while edits are pending, lock the sort controls and
            # offer an explicit save-or-discard choice instead.
            sc1, sc2, sc3 = st.columns([1.2, 1, 3])
            sort_choice = sc1.selectbox("Sort by", ["(file order)"] + list(SORT_COLS),
                                        key="week_sort_col", disabled=has_pending)
            sort_desc = sc2.selectbox("Direction", ["⬆ Ascending", "⬇ Descending"],
                                      key="week_sort_dir", disabled=has_pending) == "⬇ Descending"
            if has_pending:
                with sc3:
                    st.warning("Unsaved changes in the table — 💾 Save them below, or discard. "
                               "(Sorting and changing week would lose them.)", icon="✏️")
                    if st.button("↩ Discard unsaved changes", key=f"discard_{editor_key}"):
                        held.pop(selected_start, None)
                        st.session_state["week_resets"] = st.session_state.get("week_resets", 0) + 1
                        st.rerun()
        else:
            sort_choice, sort_desc = "(file order)", False
        if sort_choice != "(file order)":
            col = SORT_COLS[sort_choice]
            sort_key = (None if col == "Hrs"
                        else lambda s: s.astype(str).str.strip().str.lower().replace("nan", ""))
            week_raw = week_raw.sort_values(col, ascending=not sort_desc, key=sort_key, kind="stable")

        orig_index = list(week_raw.index)
        week_raw = week_raw.reset_index(drop=True)

        if READONLY:
            # Same labels as the editor's column_config below, for display only.
            shown = week_raw.rename(columns={
                "Weekly entry name (chart)": "Project", "Major task name (chart)": "Major task",
                "Special project name": "Special project"})
            st.dataframe(shown, width="stretch", hide_index=True)
        else:
            if held_rows:
                st.warning(
                    "Not saved yet: "
                    + ", ".join(f"'{r['Weekly entry name (chart)'] or '(row with no Project)'}'"
                                for r in held_rows)
                    + " — a new row needs a Project, a Category and a Major task. Fill those in "
                      "and save again; everything else was saved.", icon="⚠️")

            st.caption("Edit hours directly, or fill in one of the blank rows at the bottom for a new entry "
                       "(save and reopen the tab for more blank rows once you run out) — nothing is written "
                       "until you save. In the Project / Category / Major task / Tool-AI / Special project "
                       "cells you can pick an existing tag **or type a brand-new one**, and it's kept when "
                       "you save. Tool/AI name and Special project name are optional -- fill Tool/AI name "
                       "when the row is time spent building a tool or AI Skill (so it shows up on the Tools "
                       "page), and Special project name when it's time spent on one of the Special Projects "
                       "initiatives (so it shows up on that page) -- a row can have either, both, or neither.")

            custom_tags = ks.load_store(
                kd.load_custom_tags, kd.CUSTOM_TAGS_PATH,
                "The week editor still saves; new tags aren't added to the tag list.")
            custom_tags = custom_tags or defaultdict(list)
            tools_df = kcache.load_tools()
            goals_df = kcache.load_goals()
            # str-filtered: a row saved with that cell left blank round-trips through the
            # CSV as NaN (a float), and sorted() can't compare a float against the other
            # tags' strings -- drop it rather than let the whole tab crash on reload.
            def _tag_values(series):
                return {v for v in series.unique() if isinstance(v, str) and v.strip()}
            project_options = sorted(_tag_values(df["Project"]) | set(custom_tags["projects"]))
            category_options = [c for c in CATEGORY_ORDER if c in _tag_values(df["Category"])]
            category_options += sorted(set(custom_tags["categories"]) - set(category_options))
            task_options = sorted(_tag_values(df["Major task name (chart)"]) | set(custom_tags["major_tasks"])
                                  | set(kd.SEED_MAJOR_TASKS))
            tool_options = sorted(
                (_tag_values(df["Tool/AI name"]) | set(custom_tags["tools"])
                 | set(tools_df["Name"].dropna().astype(str).str.strip())) - {""}
            )
            special_project_options = sorted(
                (_tag_values(df["Special project name"]) | set(custom_tags["special_projects"])
                 | set(goals_df["Project"].dropna().astype(str).str.strip())) - {""}
            )

            # Rendered as MultiselectColumn rather than SelectboxColumn so new tags can be
            # typed straight into a cell -- see kd.tag_to_cell / kd.tag_from_cell.
            TAG_COLS = {
                "Weekly entry name (chart)": ("Project", "projects", project_options),
                "Category": ("Category", "categories", category_options),
                "Major task name (chart)": ("Major task", "major_tasks", task_options),
                "Tool/AI name": ("Tool/AI name", "tools", tool_options),
                "Special project name": ("Special project", "special_projects", special_project_options),
            }

            # num_rows must stay "fixed": the grid's own row-adding writes each new row with
            # df.loc[i, :] = [list of cell values], which pandas cannot do when one of those
            # values is itself a list -- and the tag cells are lists (see TAG_COLS above). So a
            # fixed pool of blank rows is appended up front instead, always the same size run
            # to run -- changing the editor's own row count between reruns (as an earlier,
            # button-driven version of this did) resets Streamlit's own pending-edit state for
            # the whole widget, silently discarding whatever else was typed and not yet saved.
            N_BLANK_ROWS = 6
            editor_df = week_raw.copy()
            for col in TAG_COLS:
                # dtype=object explicitly: on a week with zero rows the assignment would
                # otherwise keep the column's all-NA float dtype, which the multiselect
                # column config rejects (crashing the whole Week tab for an empty week).
                editor_df[col] = pd.Series([kd.tag_to_cell(v) for v in editor_df[col]],
                                           index=editor_df.index, dtype=object)
            # Built column by column with the frame's own dtypes: a plain DataFrame of blank
            # rows would be all-NA in the numeric columns, which makes concat warn about (and
            # one day change) the resulting dtypes. A numeric column (Hrs, Min) can be pure
            # int64 if every row this week happens to have a value -- int64 can't hold a blank
            # at all, so None there raises in pandas' own Series construction. NaN is the one
            # blank value every dtype accepts, but it still needs a float dtype to carry it,
            # hence the upcast below (harmless: NumberColumn renders a float the same as an int).
            blank_idx = range(len(editor_df), len(editor_df) + N_BLANK_ROWS)
            editor_df = pd.concat([editor_df, pd.DataFrame({
                col: pd.Series(
                    [[] for _ in range(N_BLANK_ROWS)] if col in TAG_COLS
                    else [float("nan")] * N_BLANK_ROWS,
                    index=blank_idx,
                    dtype=(object if col in TAG_COLS
                           else "float64" if pd.api.types.is_integer_dtype(editor_df[col])
                           else editor_df[col].dtype))
                for col in editor_df.columns}, index=blank_idx)])
            for i, row in zip(blank_idx, held_rows):
                for col, value in row.items():
                    editor_df.at[i, col] = kd.tag_to_cell(value) if col in TAG_COLS else value

            edited = st.data_editor(
                editor_df, num_rows="fixed", width="stretch",
                key=editor_key,
                column_config={
                    **{col: st.column_config.MultiselectColumn(
                        label, options=opts, accept_new_options=True, color="primary",
                        help="Pick a tag, or type a new one and press Enter. One tag per cell.")
                       for col, (label, _kind, opts) in TAG_COLS.items()},
                    "Hrs": st.column_config.NumberColumn("Hrs", min_value=0, step=1),
                    "Min": st.column_config.NumberColumn("Min", min_value=0, max_value=59, step=1),
                },
            )
            edited = edited.copy()

            # Row removal: a companion read-only table of the same rows, using Streamlit's own
            # row-selection checkboxes (not a data column mixed into the editable grid itself).
            # Selecting a row here doesn't touch editor_df's shape -- same reasoning as above --
            # so it's only actually dropped once, right before Save.
            del_display = pd.DataFrame({
                "Project": [kd.tag_from_cell(c) for c in edited["Weekly entry name (chart)"]],
                "Category": [kd.tag_from_cell(c) for c in edited["Category"]],
                "Major task": [kd.tag_from_cell(c) for c in edited["Major task name (chart)"]],
                "Tool/AI name": [kd.tag_from_cell(c) for c in edited["Tool/AI name"]],
                "Special project": [kd.tag_from_cell(c) for c in edited["Special project name"]],
                "Hrs": edited["Hrs"], "Min": edited["Min"],
            }, index=edited.index)
            st.caption("To remove a row, select it below (click its row) and then save — "
                       "blank/unfilled rows are harmless to select too.")
            del_state = st.dataframe(
                del_display, width="stretch", hide_index=True, on_select="rerun",
                selection_mode="multi-row",
                key=delrows_key,
            )
            rows_to_delete = list(del_state["selection"]["rows"])
            if rows_to_delete:
                st.info(f"{len(rows_to_delete)} row(s) selected for removal on save.")
                edited = edited.drop(index=[i for i in rows_to_delete if i in edited.index])

            overfilled = False
            for col in TAG_COLS:
                cells = list(edited[col])
                overfilled |= any(kd.tag_cell_overfilled(c) for c in cells)
                edited[col] = [kd.tag_from_cell(c) for c in cells]
            if overfilled:
                st.warning("A Project / Category / Major task cell holds more than one tag — "
                           "only the first one is saved.", icon="⚠️")

            if st.button("💾 Save changes to track_time.csv", key=f"save_{period_label}_{selected_label}"):
                updated_raw = kd.apply_week_edits(raw_df, orig_index, edited, selected_start)
                try:
                    kd.save_timelog(updated_raw)
                except PermissionError:
                    st.error("Couldn't save — track_time.csv is open in Excel (or locked by OneDrive). "
                             "Close it and click Save again; your edits are still in the table above.")
                else:
                    # Typed-in tags also go to custom_tags.json, so they survive deleting the row
                    # that introduced them. Failing to record them is not worth losing the save
                    # that already succeeded.
                    fresh = {kind: sorted({v for v in edited[col] if v and v not in set(opts)})
                             for col, (_label, kind, opts) in TAG_COLS.items()}
                    try:
                        new_tags = kd.add_custom_tags(**fresh) if any(fresh.values()) else []
                    except OSError:
                        new_tags = []
                    unsaved = edited.loc[kd.incomplete_new_rows(orig_index, edited)]
                    if len(unsaved):
                        held[selected_start] = unsaved.to_dict("records")
                    else:
                        held.pop(selected_start, None)
                    st.session_state["week_resets"] = st.session_state.get("week_resets", 0) + 1
                    st.success("Saved." + (f" New tags kept: {', '.join(new_tags)}." if new_tags else "")
                               + " Reloading...")
                    st.rerun()

# ============================================================================================
# MONTH
# ============================================================================================
with tab_month:
    if not months_present:
        st.info(
            "track_time.csv has no entries for this reporting period — see the Year tab and the "
            "**Projects Review** page for the project tracker's own data."
        )
    else:
        current_label = today.strftime("%B %Y")
        default_m = kd.default_month(months_present, current_label)
        _keep_choice("month_select", months_present, default_m)
        selected_month = _arrow_select("Month", months_present, "month_select")
        month_df = df_period_labeled[df_period_labeled["Month"] == selected_month]
        month_name_only = selected_month.split(" ")[0]

        # Real, tracker-cross-referenced active projects for this month -- shared by the
        # chart below and the "Active projects" table further down, so the two can't drift
        # apart. Not the raw time log's distinct Project tags: that set also contains
        # non-project buckets (Org & Admin, Consulting, ...) and the occasional
        # mistagged/orphan entry (a tag that was never actually registered in the tracker).
        year_num = int(selected_month.split(" ")[1])
        month_start = pd.Timestamp(year=year_num, month=kd.MONTH_ORDER.index(month_name_only) + 1, day=1)
        month_end = month_start + pd.offsets.MonthEnd(0)
        active_start, active_end = kd.workload_dates(projects)
        active_mask = (active_start <= month_end) & (active_end.isna() | (active_end >= month_start))

        month_hours = month_df["Hours (exact)"].sum()
        month_worked = kd.worked_rows(month_df)
        mm1, mm2, mm3, mm4 = st.columns(4)
        mm1.metric("Hours logged", kd.format_hm(month_hours),
                   help="Total hours logged this month, all categories.")
        mm2.metric("Projects touched", int(month_worked.loc[month_worked["Project"].isin(REAL_PROJECT_TAGS), "Project"].nunique()),
                   help="Distinct project-tracker projects with hours above 0 this month. Non-project "
                        "buckets (Org & Admin, meetings, ...) and tags not in the project tracker aren't counted.")
        mm3.metric("Entries", int(len(month_worked)),
                   help="Time-log rows with hours above 0 this month.")
        mm4.metric("Weeks with entries", int(month_worked["_week_sort"].nunique()),
                   help="Distinct weeks with at least one time-log row above 0 hours this month.")

        page_nav([
            ("Monthly charts", "month-charts"), ("Weekly breakdown", "month-weekly"),
            ("Active projects", "month-active"),
        ])

        anchor("month-charts")
        c1, c2 = st.columns([1.3, 1.6])
        with c1:
            cat_hours = kc.category_hours_frame(month_df, CATEGORY_ORDER, CATEGORY_COLORS)
            st.plotly_chart(
                kc.fig_category_donut(cat_hours, f"Category share — {selected_month}",
                                       f"No hours logged yet for {selected_month}"),
                width="stretch",
            )

            def chart_tags(mask):
                tags = projects.loc[mask, "Project tag"]
                return sorted(set(tags) - {""}) + [kd.NO_TAG_LABEL] * int((tags == "").sum())

            active_projects = chart_tags(active_mask)
            concluded_mask = (
                projects["Final Report Sent"].notna()
                & (projects["Final Report Sent"].dt.month_name() == month_name_only)
                & (projects["Final Report Sent"].dt.year == year_num)
            )
            concluded_projects = chart_tags(concluded_mask)
            st.plotly_chart(
                kc.fig_active_vs_concluded(active_projects, concluded_projects, selected_month, project_desc),
                width="stretch",
            )
        with c2:
            st.plotly_chart(
                kc.fig_major_task_share_by_category(month_df, selected_month, CATEGORY_ORDER, CATEGORY_COLORS),
                width="stretch",
            )

        anchor("month-weekly")
        st.plotly_chart(
            kc.fig_category_weekly_distribution(month_df, CATEGORY_ORDER, CATEGORY_COLORS,
                                                  title=f"Category distribution by week — {selected_month}"),
            width="stretch",
        )

        st.subheader(f"Active projects — {selected_month}", anchor="month-active")
        LISTING_COLS = [c for c in ["Project tag", "Project Trigger", "Type of Data", "Project Outputs", "Short Description"] if c in projects.columns]
        st.dataframe(projects.loc[active_mask, LISTING_COLS], width="stretch", hide_index=True)
        with st.expander("ℹ️ How these numbers are calculated"):
            st.markdown(
                "- **Active** — open from First User Meeting/Shared Data (an Inherited Project: "
                "its Begining) until Final Report Sent, or Closing Day when there is no report. "
                "Consulting projects are left out. Same dates as the workload line in the Year "
                "tab, but this list also keeps projects that ended during the month.\n"
                "- **Concluded** (in the \"Active and concluded projects\" chart) — Final Report "
                "Sent falls in this month, Consulting included. The Year tab's \"finished\" uses "
                "Closing Day instead, so the two can differ."
            )

# ============================================================================================
# YEAR
# ============================================================================================
with tab_year:
    page_nav([
        ("Received vs finished", "year-received"), ("Time logged trends", "year-timelog"),
    ])
    period_worked = kd.worked_rows(df_period)
    weeks_logged = int(period_worked["_week_sort"].nunique())
    total_hours = df_period["Hours (exact)"].sum()
    project_hours = df_period.loc[df_period["Category"].isin(PROJECT_CATEGORIES), "Hours (exact)"].sum()
    dev_hours = df_period.loc[
        df_period["Major task name (chart)"].isin(DEV_MAJOR_TASKS), "Hours (exact)"].sum()
    weeks_label = f"{weeks_logged} logged week" + ("" if weeks_logged == 1 else "s")
    project_pct = f" ({project_hours / total_hours * 100:.0f}%)" if total_hours else ""
    dev_pct = f" ({dev_hours / total_hours * 100:.0f}%)" if total_hours else ""
    ym1, ym2, ym3 = st.columns(3)
    ym1.metric("Projects touched",
               int(period_worked.loc[period_worked["Project"].isin(REAL_PROJECT_TAGS), "Project"].nunique()),
               help=f"Distinct projects with logged hours · {weeks_label}")
    ym2.metric("Avg per logged week — projects",
               kd.format_hm(project_hours / weeks_logged) if weeks_logged else "—",
               help="Hours in the **Projects** and **Projects-Development** categories "
                    "(the category, not the major task), divided by the weeks with entries.\n\n"
                    f"{kd.format_hm(project_hours)}{project_pct} total · Projects + Projects-Development")
    ym3.metric("Avg per logged week — tools & AI",
               kd.format_hm(dev_hours / weeks_logged) if weeks_logged else "—",
               help="Hours on the **Tools** and **AI Skills** major tasks, wherever they "
                    "were logged — internal work and project work both count — divided "
                    "by the weeks with entries.\n\n"
                    f"{kd.format_hm(dev_hours)}{dev_pct} total · internal or project")
    st.subheader(f"Projects received vs finished — {period_label}", anchor="year-received")
    st.caption(
        "Driven by the project tracker sheet for this period. For complexity, who-we-work-with, "
        "and the rest of the project tracker, see the **Projects Review** page in the sidebar."
    )
    period_months = pd.period_range(f"{period['start'].year}-01", f"{period['end'].year}-01", freq="M")
    truncate_at = today.to_period("M") if is_active_period else None
    st.plotly_chart(
        kc.fig_received_vs_finished(projects, period_months, period["start"], truncate_at),
        width="stretch",
    )
    gap_stats = kd.closing_gap_summary(projects)
    if gap_stats["n_finished"]:
        bits = [f"**{gap_stats['n_finished']}** closed this period"]
        if gap_stats["n_same_day"]:
            bits.append(f"{gap_stats['n_same_day']} the same day the final report went out")
        if gap_stats["n_delayed"]:
            bits.append(f"{gap_stats['n_delayed']} took a median {kd.format_days(gap_stats['median_gap_days'])} "
                         "longer to formally close after the report was delivered")
        st.caption(" · ".join(bits) + " — hover a bar above for which.")
    with st.expander("📖 Chart legend"):
        st.markdown(kd.RECEIVED_FINISHED_GLOSSARY_MD)

    st.divider()
    st.subheader(f"Time logged — {period_label}", anchor="year-timelog")
    if not len(df_period):
        st.info("track_time.csv has no entries for this reporting period — the project tracker overview above is unaffected.")
    else:
        st.plotly_chart(
            kc.fig_category_share_stacked(df_period, f"Category share of total hours — {period_label}", CATEGORY_ORDER, CATEGORY_COLORS),
            width="stretch",
        )
        st.plotly_chart(
            kc.fig_major_task_share_stacked(df_period, f"Major task share of total hours — {period_label}", task_category, CATEGORY_ORDER, CATEGORY_COLORS),
            width="stretch",
        )
        st.plotly_chart(
            kc.fig_category_hours_by_month(df_period_labeled, months_present, CATEGORY_ORDER, CATEGORY_COLORS),
            width="stretch",
        )
        st.plotly_chart(
            kc.fig_monthly_major_task_hours(df_period_labeled, months_present, task_category, CATEGORY_ORDER, CATEGORY_COLORS),
            width="stretch",
        )
