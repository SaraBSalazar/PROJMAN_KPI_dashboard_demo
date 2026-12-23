"""Planner — where work gets marked before it happens. Month is where it's marked WITHOUT a
time ("this lands on Thursday"); Week is where a time gets given to it. Run the dashboard with:
  streamlit run KPI_Report.py  (this page is routed to by that entrypoint's
st.navigation, not run directly).

Giving an untimed block a start and end — the "Unscheduled this week" merged list under the
Week chart — is the handover this page exists for: once scheduled, it draws on the Week grid
like any other planned block. This page writes planner_blocks.csv throughout; it also writes
to time_entries.csv via the "✅ Log as tracked time" button in a block's edit panel.

Same vocabulary as the Time Tracker (kd.tag_options) for the same reason: a tag typed here is
saved to custom_tags.json like one typed there."""

import datetime as dt
import html
import re

import pandas as pd
import streamlit as st

import kpi_cache as kcache
import kpi_calendar as kcal
import kpi_charts as kc
import kpi_data as kd
import kpi_style as ks

st.set_page_config(page_title="Planner", page_icon="🗓", layout="wide")
DARK = st.context.theme.type == "dark"
kc.set_theme(dark=DARK)
ks.inject(dark=DARK)
TOKENS = ks.DARK if DARK else ks.LIGHT

# The all-day chip strip's own styling -- structural properties only (padding, font size,
# border width, truncation). Per-chip colour (background/border/text) is set inline, since
# that part depends on which project a chip belongs to and is computed per-chip below.
st.html(f"""<style>
.pl-allday-row {{ display: grid; grid-template-columns: repeat(7, 1fr); margin-bottom: 0.4rem; }}
/* min-width: 0 overrides a grid item's default min-width:auto, which otherwise refuses to
   shrink a track below its content's natural (nowrap) width -- the classic CSS grid/flexbox
   overflow gotcha. Without it, a column holding a long chip grows past its 1fr share and every
   OTHER column shrinks to fill the gap, which is exactly what broke this row's alignment
   against the week calendar's own equal day columns the first time this was rendered. */
.pl-allday-col {{ display: flex; flex-direction: column; gap: 0.16rem; min-height: 1.6rem;
                  min-width: 0; padding: 0 0.2rem; box-sizing: border-box; }}
.pl-allday-chip {{ border-width: 1px; border-radius: 4px; padding: 0.04rem 0.35rem;
                   font-size: 0.72rem; line-height: 1.3; white-space: nowrap; overflow: hidden;
                   text-overflow: ellipsis; min-width: 0; }}
.pl-allday-more {{ font-size: 0.68rem; color: {TOKENS['ink3']}; padding: 0 0.3rem; }}

/* The header's own "today" badge -- a small calendar-page look (a tinted month band over a
   day number), replacing the page icon's old FIXED emoji (which always drew the same day,
   reading as "always the 1st"). st.set_page_config's own page_icon stays a plain flat glyph
   on purpose (legible at 16px in a browser tab) -- this badge is for the in-page H1 only,
   and it always shows the real TODAY, not whichever month the grid below happens to be
   showing (it's a fixed anchor in the page chrome, the same way a wall calendar's own pad
   always reads today regardless of which page you've flipped to). */
.pl-today-badge {{ display: inline-flex; flex-direction: column; width: 1.9rem; height: 1.9rem;
                   border: 1px solid {TOKENS['line']}; border-radius: 6px; overflow: hidden;
                   vertical-align: -0.3em; margin-right: 0.55rem;
                   font-family: "IBM Plex Mono", ui-monospace, monospace; }}
.pl-today-badge-month {{ background: {TOKENS['accent']}; color: #ffffff; font-size: 0.5rem;
                         font-weight: 700; letter-spacing: 0.04em; text-align: center;
                         line-height: 1.4; padding-top: 0.05rem; }}
.pl-today-badge-day {{ flex: 1; display: flex; align-items: center; justify-content: center;
                       background: {TOKENS['card']}; color: {TOKENS['ink2']}; font-size: 1rem;
                       font-weight: 700; line-height: 1; }}
</style>""")

# Kept for consistency with every other page in pages/, even though it's unused below: this
# page is excluded from st.navigation entirely when readonly is set (KPI_Report.py), the
# same way the Time Tracker is — an editor with nothing to show read-only.
if st.query_params.get("readonly") is not None:
    st.session_state["readonly"] = st.query_params.get("readonly") in ("1", "true", "yes", "True")
READONLY = st.session_state.get("readonly", False)

# A hand-built <h1> (not ks.header, which only emits plain text via st.title) so the title can
# carry the badge above -- st.html renders straight into the page, not an iframe, so the
# global `h1` rule kpi_style.inject() already set (font-weight/letter-spacing) still applies.
_today = pd.Timestamp.now().date()
_today_badge = (f'<span class="pl-today-badge" aria-hidden="true">'
               f'<span class="pl-today-badge-month">{_today.strftime("%b").upper()}</span>'
               f'<span class="pl-today-badge-day">{_today.day}</span></span>')
st.html(f"<h1>{_today_badge}Planner</h1>")
st.markdown('<p class="kpi-sub">Mark what\'s coming — a day on the Month view, a time on the '
           'Week view.</p>', unsafe_allow_html=True)

# ============================================================================================
# DATA + SHARED VOCABULARY
# ============================================================================================
entries = kcache.load_time_entries()
blocks = kcache.load_planner_blocks()
timelog_df, CATEGORY_ORDER, _cat_colors, _task_category, _timelog_raw = kcache.load_timelog(dark=DARK)
custom_tags = kd.load_custom_tags()
goals_df = kcache.load_goals()
all_tasks = kcache.load_project_tasks()

options = kd.tag_options(timelog_df, custom_tags, CATEGORY_ORDER)

# This demo's kd.tag_options takes no tools_df/goals_df and returns no "tools"/
# "special_projects" keys at all -- time_entries.csv here carries no such columns (see
# pages/8_Time_Tracker.py's own 3-field TAG_FIELDS). The Planner's own planner_blocks.csv
# schema is independent (kd.PLANNER_BLOCK_COLS) and DOES carry both, so their option lists are
# built here directly from the demo's own equivalent data, the same source each page that
# actually owns that data reads from: kd.load_tools()'s own "Name" column (pages/3_Tools.py's
# own convention) for tools, and the Special Projects ratings sheet's own "Project" column
# (goals_df, already loaded above) for special projects.
tools_df = kcache.load_tools()
options["tools"] = sorted({str(n).strip() for n in tools_df["Name"] if str(n).strip()})
options["special_projects"] = sorted(
    {str(p).strip() for p in goals_df.get("Project", []) if str(p).strip()})

# A tag typed only into the planner (not yet in the time log) still has to stay pickable —
# same extension the Time Tracker does for its own store (pages/8_Time_Tracker.py).
TAG_FIELDS = {"project": "projects", "category": "categories", "major_task": "major_tasks",
              "tool": "tools", "special_project": "special_projects"}
for _field, _key in TAG_FIELDS.items():
    _extra = sorted({str(v).strip() for v in blocks[_field].unique() if str(v).strip()}
                    - set(options[_key]))
    options[_key] = options[_key] + _extra

# Projects coloured from ALL-TIME hours, not this month's or this week's — same reasoning and
# the same snippet as pages/8_Time_Tracker.py: a project that keeps its colour is one you can
# recognise, and passing this SAME map to both fig_planner_month and fig_week_calendar is what
# keeps a project one colour across both views.
_project_hours = pd.concat([
    timelog_df[["Project", "Hours (exact)"]].rename(columns={"Project": "_n", "Hours (exact)": "_h"}),
    entries[["project", "hours"]].rename(columns={"project": "_n", "hours": "_h"}),
], ignore_index=True)
_project_hours["_n"] = _project_hours["_n"].fillna("").astype(str).str.strip()
_, PROJECT_COLORS = kd.build_category_palette(
    _project_hours[_project_hours["_n"] != ""], category_col="_n", value_col="_h", dark=DARK)

# Special Project names are deliberately NOT given their own distinct hue — every one of them
# is coloured as the single "Special Projects" tag, matching what the Time Tracker's own week
# calendar ALREADY shows today: it colours by the plain `project` column alone, and on real
# data almost every Special-Project time entry is tagged project="Special Projects", so every
# specific Special Project already reads there as one shared colour, not a per-project one —
# a specific Special Project is told apart by the chip's own text/hover, not colour, the same
# way "Hours by project" / "Hours by special project" bar charts use one flat colour per chart
# rather than per bar.
_special_hue = PROJECT_COLORS.get("Special Projects")
if _special_hue:
    _known_specials = ({str(p).strip() for p in goals_df.get("Project", [])} if goals_df is not None else set()) \
        | {str(v).strip() for v in blocks["special_project"].unique()}
    PROJECT_COLORS.update({name: _special_hue for name in _known_specials if name})

CLOCK_HELP = "Type a time — 14:37, 1437, 14.37, or 2:37 PM all work."
_CLOCK_WITH_SEP = re.compile(r"^(\d{1,2})[:.](\d{2})\s*([ap]m?)?$", re.IGNORECASE)
_CLOCK_BARE = re.compile(r"^(\d{3,4})\s*([ap]m?)?$", re.IGNORECASE)


def _parse_clock(text):
    """Read a typed clock reading into a datetime.time, or None if it can't be read. Same
    acceptance rules as pages/8_Time_Tracker.py's own _parse_clock (24h, dotted, bare digits,
    optional am/pm) — copied rather than imported, since pages here don't share helpers."""
    if not isinstance(text, str):
        return None
    text = text.strip()
    if not text:
        return None
    match = _CLOCK_WITH_SEP.match(text)
    if match:
        hour, minute, suffix = int(match.group(1)), int(match.group(2)), match.group(3)
    else:
        match = _CLOCK_BARE.match(text)
        if not match:
            return None
        digits, suffix = match.group(1), match.group(2)
        hour, minute = int(digits[:-2]), int(digits[-2:])
    if not 0 <= minute <= 59:
        return None
    if suffix:
        if not 1 <= hour <= 12:
            return None
        if suffix.lower().startswith("p") and hour != 12:
            hour += 12
        elif suffix.lower().startswith("a") and hour == 12:
            hour = 0
    elif not 0 <= hour <= 23:
        return None
    return dt.time(hour, minute)


def _format_clock(value):
    return value.strftime("%H:%M")


def _seed(widget_key, **default):
    """The index=/value= to hand a widget whose own stored value may be missing — only on
    the run it's actually missing, so a live pick always wins over a remembered one."""
    return {} if widget_key in st.session_state else default


def _seed_clearable(widget_key, value, choices):
    """Seed a selectbox's session-state value once, so index=None can be passed
    unconditionally — the only way st.selectbox offers its clear ('x') affordance (see
    pages/8_Time_Tracker.py's own _seed_clearable). A stored value absent from `choices` is
    left unseeded, same stance."""
    if widget_key not in st.session_state and value in choices:
        st.session_state[widget_key] = value


def save_blocks(updated, success):
    try:
        kd.save_planner_blocks(updated)
    except PermissionError:
        st.error("Couldn't save — planner_blocks.csv is open elsewhere (or locked by "
                 "OneDrive). Close it and try again.")
        return
    st.session_state["pl_flash"] = success
    st.rerun()


def remember_tags(fields):
    """Persist any newly typed tag to custom_tags.json, same as the Time Tracker does —
    `fields` is a plain dict of the five tag fields, not a frame.

    Only project/category/major_task actually persist here: this demo's kd.add_custom_tags
    (and the custom_tags.json schema it reads/writes, kd._TAG_KINDS) has no tool/
    special_project slot at all. A typed tool or special project is still usable this session,
    and stays pickable across reruns the moment it's saved onto a block — the TAG_FIELDS
    extension loop above already re-reads blocks' own stored values on every load — it just
    isn't remembered independently of a block actually using it."""
    PERSISTABLE = {"project": "projects", "category": "categories", "major_task": "major_tasks"}
    fresh = {key: [str(fields.get(field) or "").strip()]
                  if str(fields.get(field) or "").strip() not in set(options[key]) else []
             for field, key in PERSISTABLE.items()}
    fresh = {k: [v for v in vs if v] for k, vs in fresh.items()}
    if not any(fresh.values()):
        return
    try:
        kd.add_custom_tags(**fresh)
    except OSError:
        pass


# "Plan work on this" -- a one-click path from SEEING a task's start/due date to scheduling
# work against it, in both the Month day panel and the Week view's own task-date list. It
# opens the matching add form with the task's own special_project/sp_task_id/description
# ALREADY FILLED -- never locked, just pre-filled, same as every other seeded field on this
# page. READ-ONLY in the other direction, same guarantee task_markers itself carries: this
# only ever writes pl_plan_prefill (session-only) and, once "Add" is actually clicked,
# planner_blocks.csv -- never a task's own start/due/done_on, which stay exactly the four
# lines in pages/2_Special_Projects.py that already own them.
_TASK_MARKER_WORD = {"start": "starts", "due": "due"}


def _task_markers_for_action(markers_subset):
    """Task start/due markers only, out of a list that may also hold "done" and "predicted"
    ones. A "predicted" marker carries no task_id and is never a task at all (task_markers'
    own contract -- it is DERIVED, kd.predicted_end, not entered) and must not offer this. A
    "done" marker's own task is already excluded from kd.project_tasks_for's open-task list
    (that function filters `not t.get('done')`, and task_markers never emits a start/due
    marker for a done task in the first place) -- offering this for a done one would hand the
    add form's own sp_task_id picker a value it can never show as an option, so it is
    excluded here for that reason too, not just because planning more work on a finished task
    makes little sense."""
    return [m for m in markers_subset if m.get("task_id") and m["kind"] in ("start", "due")]


def _offer_plan_work(tasks, view, key_prefix):
    """One "📌 Plan work on this" row per task marker in `tasks` (already narrowed by
    _task_markers_for_action). Clicking stashes a pending prefill -- which day/view it's for,
    plus the task's own special_project/sp_task_id/description -- and reruns;
    _consume_plan_prefill reads it back in the matching add form, before that form's own
    widgets exist."""
    for m in tasks:
        c1, c2, c3 = st.columns([4, 2, 2])
        c1.caption(f"{m['project']} — {m['text']} "
                  f"({_TASK_MARKER_WORD[m['kind']]} {m['date']:%d %b})")
        if c2.button("📌 Plan work on this",
                    key=f"{key_prefix}_{m['date'].isoformat()}_{m['task_id']}_{m['kind']}"):
            st.session_state["pl_plan_prefill"] = {
                "view": view, "day": m["date"], "special_project": m["project"],
                "sp_task_id": m["task_id"], "description": m["text"],
            }
            st.rerun()
        with c3:
            # Every task marker already names its own Special Project (m["project"]) -- this
            # doesn't need to wait for a planner block to exist first, unlike the block panel's
            # own link, which only has a special_project once one's been picked on that block.
            _special_project_link(m["project"],
                                  f"{key_prefix}_{m['date'].isoformat()}_{m['task_id']}_{m['kind']}")


def _consume_plan_prefill(view, day_match, add_key):
    """If a "plan work on this" click is pending for THIS view (and, when `day_match` is
    given, this exact day), write its values straight into the add form's own widget
    session-state keys -- before those widgets exist, the same pattern every other
    cross-widget handoff on this page already uses (the pl_pending_view/pl_pending_week pair
    above). Popped, not just read, so a stale prefill can't resurface on a later, unrelated
    add form. Returns the day it prefilled for (so a Week-view caller, whose add form also has
    its own Day picker, can seed that too), or None when nothing matched.

    special_project/sp_task_id/description are all OPTIONAL in the stashed prefill -- a task
    marker supplies all three, but an all-day calendar event has no special project and no
    task of its own, only a description and a day. A missing one is simply never written into
    its widget's session-state key, rather than written as an empty string: the latter would
    read as a DELIBERATE blank choice (e.g. a selectbox seeing its own stored value already
    set to "" behaves differently from one that was never seeded at all), not as "this prefill
    never had an opinion about this field"."""
    prefill = st.session_state.get("pl_plan_prefill")
    if not prefill or prefill.get("view") != view:
        return None
    day = prefill.get("day")
    if day_match is not None and day != day_match:
        return None
    st.session_state.pop("pl_plan_prefill", None)
    special_project = prefill.get("special_project")
    if special_project:
        st.session_state[f"{add_key}_special"] = special_project
        sp_task_id = prefill.get("sp_task_id")
        if sp_task_id:
            st.session_state[f"{add_key}_sp_task::{special_project}"] = sp_task_id
    description = prefill.get("description")
    if description:
        st.session_state[f"{add_key}_desc"] = description
    return day


def render_tag_fields(key_prefix, defaults):
    """Project / Category / Major task / Tool / Special project, plus — scoped to whichever
    Special project is picked — which of ITS open tasks this is for. Returns a dict with the
    five tag fields, `sp_task_id` and `description`.

    The task picker's own widget key embeds the CURRENT special_project value
    (`key_prefix_sp_task::<name>`), not just key_prefix: its option list is recomputed from
    whichever project is picked THIS run, so switching projects must hand it a fresh widget
    rather than find its old session_state value no longer among the new options."""
    g1, g2, g3 = st.columns(3)
    project_key = f"{key_prefix}_project"
    _seed_clearable(project_key, defaults.get("project", ""), options["projects"])
    project = g1.selectbox("Project", options["projects"], key=project_key,
                           accept_new_options=True, index=None, placeholder="pick or type")
    category_key = f"{key_prefix}_category"
    _seed_clearable(category_key, defaults.get("category", ""), options["categories"])
    category = g2.selectbox("Category", options["categories"], key=category_key,
                            accept_new_options=True, index=None, placeholder="pick or type")
    task_key = f"{key_prefix}_task"
    _seed_clearable(task_key, defaults.get("major_task", ""), options["major_tasks"])
    major_task = g3.selectbox("Major task", options["major_tasks"], key=task_key,
                              accept_new_options=True, index=None, placeholder="pick or type")

    h1, h2 = st.columns(2)
    tool_key = f"{key_prefix}_tool"
    _seed_clearable(tool_key, defaults.get("tool", ""), options["tools"])
    tool = h1.selectbox("Tool/AI name", options["tools"], key=tool_key,
                        accept_new_options=True, index=None, placeholder="optional")
    special_key = f"{key_prefix}_special"
    _seed_clearable(special_key, defaults.get("special_project", ""), options["special_projects"])
    special_project = h2.selectbox("Special project", options["special_projects"], key=special_key,
                                   accept_new_options=True, index=None, placeholder="optional")

    task_choices = kd.project_tasks_for(all_tasks, goals_df, special_project)
    task_labels = dict(task_choices)
    task_ids = [tid for tid, _ in task_choices]
    # kd.project_tasks_for only ever lists OPEN tasks -- the one a block is already linked to
    # can go done elsewhere (the Special Projects checklist, never this form) with nothing here
    # touched at all, which then drops it from task_ids with no widget left to show or clear
    # it. Without this, Save would still splat sp_task_id="" over the stored link on ANY
    # unrelated edit (retyping the description, say), silently destroying it. Preserve the
    # stored id instead, but ONLY when the widget below never actually had a chance to offer
    # it as an option (special project unchanged, id simply isn't among today's open ones) --
    # same "don't let an option going stale destroy data nothing here offered a chance to
    # clear" stance as kge._labels_for's own stale-token fallback. Once the id IS among
    # task_ids, _seed_clearable seeds the widget with it, so a deliberate clear there (the
    # picker's own 'x') goes through exactly as before -- this only guards the case where the
    # widget was never given the option to express anything about it either way.
    stored_project = str(defaults.get("special_project", "") or "").strip()
    stored_task_id = str(defaults.get("sp_task_id", "") or "").strip()
    stale_link = bool(stored_task_id) and special_project == stored_project \
        and stored_task_id not in task_ids
    sp_task_id = stored_task_id if stale_link else ""
    if not special_project:
        st.caption("Pick a Special project first to attach this to one of its tasks.")
    elif not task_choices:
        st.caption(f"“{special_project}” has no open tasks to attach this to (or isn't a "
                   "tracked Special Project).")
    else:
        sp_key = f"{key_prefix}_sp_task::{special_project}"
        _seed_clearable(sp_key, stored_task_id, task_ids)
        picked_task = st.selectbox(
            "Special Projects task", task_ids, key=sp_key, index=None,
            format_func=lambda i: task_labels.get(i, i), placeholder="optional")
        sp_task_id = picked_task or sp_task_id

    # _seed, not an unconditional value= -- the "plan work on this" prefill (see
    # _consume_plan_prefill below) writes this field's own session-state key directly, before
    # this widget exists, and an unconditional value= alongside a directly-written session
    # key is exactly what Streamlit's "default value also set via Session State" warning is
    # about (the same reason every other field here already goes through _seed/_seed_clearable).
    desc_key = f"{key_prefix}_desc"
    description = st.text_input("Description", key=desc_key,
                                **_seed(desc_key, value=defaults.get("description", "")))
    return {"project": project, "category": category, "major_task": major_task, "tool": tool,
            "special_project": special_project, "sp_task_id": sp_task_id,
            "description": description}


def _optional_clock_pair(col1, col2, key_prefix):
    """A Start/End pair that's OPTIONAL rather than required -- both blank keeps whatever this
    block already is (untimed stays untimed; an edit to an already-timed block leaves its time
    alone, since neither field is touched when both are blank). Returns (start_text, end_text,
    parsed_start, parsed_end); a blank box parses to None without drawing a warning, same as
    _parse_clock('') already does -- the warning is only for TEXT that was actually typed and
    couldn't be read."""
    start_key, end_key = f"{key_prefix}_start", f"{key_prefix}_end"
    start_text = col1.text_input("Start (optional)", key=start_key, help=CLOCK_HELP,
                                 **_seed(start_key, value=""))
    end_text = col2.text_input("End (optional)", key=end_key, help=CLOCK_HELP,
                               **_seed(end_key, value=""))
    parsed_start, parsed_end = _parse_clock(start_text), _parse_clock(end_text)
    if start_text.strip() and parsed_start is None:
        col1.caption("⚠️ Not a time — try 14:37, 1437, or 2:37 PM.")
    if end_text.strip() and parsed_end is None:
        col2.caption("⚠️ Not a time — try 14:37, 1437, or 2:37 PM.")
    return start_text, end_text, parsed_start, parsed_end


def _timed_fields_or_error(day, start_text, end_text, parsed_start, parsed_end):
    """Both-or-neither, never guessed at -- same stance _parse_clock already takes for an
    unreadable time. Returns (ok, extra_fields_or_error_message): `extra_fields` is {} for "stay
    untimed"/"leave the existing time alone" (neither typed), or {"start", "end"} as real
    pd.Timestamps on `day` once both are typed and readable -- the update_planner_block
    docstring's own "a real start AND a real end is the handover to timed" contract, which also
    covers a midnight-crossing pair by rolling `end` to the next day."""
    has_start, has_end = bool(start_text.strip()), bool(end_text.strip())
    if not has_start and not has_end:
        return True, {}
    if has_start != has_end:
        return False, "Give both a start and an end to schedule this, or leave both blank."
    if parsed_start is None or parsed_end is None:
        return False, "Fix the Start/End time above first."
    typed_start = pd.Timestamp.combine(day, parsed_start)
    typed_end = pd.Timestamp.combine(day, parsed_end)
    if typed_end <= typed_start:
        typed_end += pd.Timedelta(1, "D")
    return True, {"start": typed_start, "end": typed_end}


def render_untimed_item(item, selected_day):
    """One UNTIMED block on the day panel, as a closed-by-default expander holding its own
    edit form — simpler than a toggle flag, and losing the open/closed state on a save/delete
    rerun costs nothing here (the item either updated or is gone). Also offers this item a
    Start/End here, not only through the Week view's "Unscheduled this week" merged list -- leaving
    both blank keeps it exactly as untimed as it already is."""
    filed = " · ".join(v for v in (item["project"], item["category"], item["major_task"])
                       if str(v).strip())
    label = item["text"] or "(untitled)"
    with st.expander(f"{label}" + (f" — {filed}" if filed else "")):
        row = blocks[blocks["id"] == item["id"]]
        if row.empty:
            st.caption("This item was removed.")
            return
        fields = render_tag_fields(f"pl_item_{item['id']}", row.iloc[0].to_dict())
        t1, t2 = st.columns(2)
        start_text, end_text, parsed_start, parsed_end = _optional_clock_pair(
            t1, t2, f"pl_item_{item['id']}")
        b1, b2 = st.columns(2)
        if b1.button("💾 Save", key=f"pl_item_save_{item['id']}", type="primary"):
            ok, extra = _timed_fields_or_error(selected_day, start_text, end_text,
                                               parsed_start, parsed_end)
            if not ok:
                st.error(extra + " Nothing was written.")
            else:
                remember_tags(fields)
                save_blocks(kd.update_planner_block(blocks, item["id"], **fields, **extra),
                           "Scheduled — it now draws on the Week view." if extra else "Updated.")
        if b2.button("🗑 Delete", key=f"pl_item_delete_{item['id']}"):
            save_blocks(kd.delete_planner_blocks(blocks, [item["id"]]), "Removed.")
        # fields, not row -- see render_block_panel's own comment on this same swap.
        _special_project_link(fields["special_project"], f"item_{item['id']}")


def render_day_panel(selected_day, cells, markers):
    cell = next((c for c in cells if c["date"] == selected_day), None)
    with st.container(border=True, key="pl_day_panel"):
        head, close = st.columns([6, 1])
        head.markdown(f"#### 🗓 {selected_day:%A %d %B %Y}")
        if close.button("", icon=":material/close:", key="pl_day_close", help="Close this panel"):
            st.session_state.pop("pl_month_selected", None)
            st.rerun()
        if st.button("📅 Open this week", key=f"pl_open_week_{selected_day.isoformat()}",
                     help="Switch to the Week view, on the week this day falls in."):
            st.session_state["pl_pending_view"] = "Week"
            st.session_state["pl_pending_week"] = kd.week_start_of(selected_day).date()
            st.rerun()
        st.caption("Leave Start/End blank for an untimed plan, or fill them in to schedule it "
                   "straight onto the Week grid — no need to leave this view for that.")

        items = cell.get("untimed", []) if cell else []
        if items:
            st.markdown(f"**{len(items)} already here:**")
            for item in items:
                render_untimed_item(item, selected_day)
        else:
            st.caption("Nothing planned for this day yet.")

        day_tasks = _task_markers_for_action([m for m in markers if m["date"] == selected_day])
        if day_tasks:
            st.markdown(f"**{len(day_tasks)} task date(s) land here:**")
            _offer_plan_work(day_tasks, "month", "pl_plan_month")

        st.markdown("###### ➕ Add something for this day")
        add_key = f"pl_add_{selected_day.isoformat()}"
        _consume_plan_prefill("month", selected_day, add_key)
        fields = render_tag_fields(add_key, {})
        _special_project_link(fields["special_project"], add_key)
        a1, a2 = st.columns(2)
        add_start_text, add_end_text, add_parsed_start, add_parsed_end = _optional_clock_pair(
            a1, a2, add_key)
        if st.button("➕ Add", key=f"{add_key}_go", type="primary"):
            if not any(fields[k] for k in
                      ("description", "project", "category", "major_task", "tool", "special_project")):
                st.warning("Nothing to add — fill in a description or a tag first.")
            else:
                ok, extra = _timed_fields_or_error(selected_day, add_start_text, add_end_text,
                                                   add_parsed_start, add_parsed_end)
                if not ok:
                    st.error(extra + " Nothing was added.")
                else:
                    remember_tags(fields)
                    end = extra.get("end")
                    start = extra.get("start", pd.Timestamp(selected_day))
                    updated = kd.add_planner_block(blocks, start, end, **fields)
                    save_blocks(updated, "Added — it now draws on the Week grid." if end
                               else "Added to the plan.")


def _log_block_as_entry(block_row, start, end):
    """Convert one scheduled TIMED block into a finished tracked time entry, with its own
    start/end and every tag carried over unchanged (project/category/major task/tool/special
    project/description). The entry is written FIRST, the block marked done SECOND: if the
    second write fails, the first has already landed, so that is reported clearly rather than
    left as a silent inconsistency -- never the other way round, since a done_entry_id
    pointing at an entry that was never written would read as done forever (load_planner_blocks
    only derives `done` from an id that's actually a real row in time_entries.csv).

    tool/special_project aren't real columns on this demo's time_entries.csv (TIME_ENTRY_COLS
    has no such fields) -- kd.add_entry's own fields-filter silently drops them, same as it
    already does for any unrecognized kwarg, so they are passed through unchanged anyway for
    parity with the private dashboard's own schema."""
    new_id = kd.new_entry_id()
    live_entries = kcache.load_time_entries()
    updated_entries = kd.add_entry(
        live_entries, start, end, id=new_id,
        project=block_row["project"], category=block_row["category"],
        major_task=block_row["major_task"], tool=block_row["tool"],
        special_project=block_row["special_project"], description=block_row["description"])
    try:
        kd.save_time_entries(updated_entries)
    except PermissionError:
        st.error("Couldn't log the time -- time_entries.csv is open elsewhere (or locked by "
                 "OneDrive). Close it and try again. Nothing was written.")
        return
    try:
        updated_blocks = kd.update_planner_block(blocks, block_row["id"], done_entry_id=new_id)
        kd.save_planner_blocks(updated_blocks)
    except PermissionError:
        st.error("The time was logged, but the planner couldn't be marked done -- "
                 "planner_blocks.csv is open elsewhere. Close it and try again.")
        return
    st.session_state.pop("pl_block_selected", None)
    st.session_state["pl_flash"] = "Logged as tracked time -- this block now reads as done."
    st.rerun()


def _special_project_link(special_project, key_suffix):
    """A quiet jump to this block's own Special Project card, so a task's own dates (or its
    done tick) can be changed without hunting for the project in the Special Projects page's
    own dropdown. Shown only when the block actually HAS one set -- nothing otherwise.

    A plain st.page_link can't do this on its own: Special Projects picks its shown project
    from a bare session_state key (selected_project_name), and this app's own query-string
    note (KPI_Report.py's readonly check) already established that the URL's query string gets
    dropped by the sidebar's client-side routing on a page switch, so a query param wouldn't
    reliably survive either. A st.button (not a link) that sets a PENDING session_state key and
    then st.switch_page()s is the reliable route -- Special Projects reads that pending key on
    load the same way it already reads _renamed_to."""
    sp = str(special_project or "").strip()
    if not sp:
        return
    if st.button(f"🔗 Open “{sp}” on Special Projects", key=f"pl_sp_link_{key_suffix}",
                help="Jump to this project's own card to change its task dates or mark it done."):
        st.session_state["sp_open_project"] = sp
        st.switch_page("pages/2_Special_Projects.py")


def render_block_panel(selected):
    """The panel under the Week chart for whichever TIMED block was last clicked — only a
    timed block can be clicked at all (kind='planner' only tags planner_segments' own bars,
    which are timed-only by construction). Looked up by id in `blocks`, not in `seg`: a block
    crossing midnight is split into two rows for DRAWING, but it is still one row to edit."""
    _kind, ident = selected
    match = blocks[blocks["id"] == ident]
    if match.empty:
        st.session_state.pop("pl_block_selected", None)
        return
    row = match.iloc[0]
    start = pd.Timestamp(row["start"])
    end = pd.Timestamp(row["end"]) if str(row["end"]).strip() else start

    with st.container(border=True, key="pl_block_panel"):
        head, close = st.columns([6, 1])
        head.markdown(f"#### ✏️ {html.escape(str(row['description']).strip() or '(no description)')}")
        head.caption(f"{start:%A %d %B} · "
                     f"{kd.format_hm(max((end - start).total_seconds() / 3600, 0))}")
        if close.button("", icon=":material/close:", key=f"pl_blk_close_{ident}",
                        help="Close this panel"):
            st.session_state.pop("pl_block_selected", None)
            st.rerun()

        d1, d2, d3 = st.columns([1.4, 1, 1])
        date_key, start_key, end_key = (f"pl_blk_date_{ident}", f"pl_blk_start_{ident}",
                                        f"pl_blk_end_{ident}")
        new_date = d1.date_input("Date", format="DD/MM/YYYY", key=date_key,
                                 **_seed(date_key, value=start.date()))
        new_start_text = d2.text_input("Start", key=start_key, help=CLOCK_HELP,
                                       **_seed(start_key, value=_format_clock(start.time())))
        new_end_text = d3.text_input("End", key=end_key, help=CLOCK_HELP,
                                     **_seed(end_key, value=_format_clock(end.time())))

        parsed_start, parsed_end = _parse_clock(new_start_text), _parse_clock(new_end_text)
        if parsed_start is None:
            d2.caption("⚠️ Not a time — try 14:37, 1437, or 2:37 PM.")
        if parsed_end is None:
            d3.caption("⚠️ Not a time — try 14:37, 1437, or 2:37 PM.")
        typed_start = None if parsed_start is None else pd.Timestamp.combine(new_date, parsed_start)
        typed_end = None if parsed_end is None else pd.Timestamp.combine(new_date, parsed_end)
        if typed_start is not None and typed_end is not None and typed_end <= typed_start:
            typed_end += pd.Timedelta(1, "D")

        fields = render_tag_fields(f"pl_blk_{ident}", row.to_dict())

        b1, b2 = st.columns([1.3, 1])
        if b1.button("💾 Save", key=f"pl_blk_save_{ident}", type="primary"):
            if typed_start is None or typed_end is None:
                st.error("Fix the Start/End time above before saving — nothing was written.")
            else:
                remember_tags(fields)
                updated = kd.update_planner_block(blocks, ident, start=typed_start, end=typed_end,
                                                  **fields)
                st.session_state.pop("pl_block_selected", None)
                save_blocks(updated, "Block updated.")
        if b2.button("🗑 Delete", key=f"pl_blk_delete_{ident}"):
            st.session_state.pop("pl_block_selected", None)
            save_blocks(kd.delete_planner_blocks(blocks, [ident]), "Block deleted.")

        if bool(row.get("done", False)):
            st.caption("✅ Already logged as tracked time.")
        elif not bool(row["all_day"]) and str(row["end"]).strip():
            if st.button("✅ Log as tracked time", key=f"pl_blk_log_{ident}",
                        help="Append a finished time-log entry with this block's own time "
                             "and tags, and mark it done here."):
                _log_block_as_entry(row, start, end)

        # fields, not row: `fields` is this run's own form state (render_tag_fields seeds its
        # widgets from `row` but a pick made just now, before Save, already lives in the
        # widget's own session_state) -- reading `row` here showed no link at all until AFTER
        # a Save+reload, which read as "the link is missing" the moment someone picked a
        # Special project and expected it to show up right away.
        _special_project_link(fields["special_project"], f"blk_{ident}")


_UNSCHED_KIND_ORDER = {"block": 0, "task": 1, "event": 2}


def _unscheduled_items(week_start, untimed, week_markers, all_day_events):
    """Everything this week with no time of day on it yet, as ONE ordered list — your own
    untimed planner blocks (kd.planner_all_day_items), task start/due markers
    (_task_markers_for_action — "done"/"predicted" markers never belong here, the same
    exclusion that function already applies), and Google Calendar's all-day events. Ordered
    by DAY (Mon->Sun) first, then by kind within a day, matching the all-day chip strip's own
    tier order (_allday_chip_buckets): nothing outranks something YOU planned, then a task
    date, then a calendar event last — so the strip above and this list never disagree about
    which kind "wins" a day."""
    items = []
    for b in untimed:
        items.append({"kind": "block", "day": int(b["day"]), "data": b})
    for m in _task_markers_for_action(week_markers):
        items.append({"kind": "task", "day": (m["date"] - week_start.date()).days, "data": m})
    for e in all_day_events:
        items.append({"kind": "event", "day": int(e["day"]), "data": e})
    items.sort(key=lambda i: (i["day"], _UNSCHED_KIND_ORDER[i["kind"]]))
    return items


def _unscheduled_row(item, week_start, key_prefix):
    """One row of the merged list. An untimed BLOCK's action selects it for the schedule
    editor rendered just below the list (_render_schedule_editor — kd.update_planner_block,
    the same update-in-place mechanic the old standalone picker used); a task marker or an
    all-day EVENT's action stashes a pending prefill and jumps to the add form below that
    (_offer_plan_work's existing stash-and-redirect mechanism, reused here rather than
    duplicated — now also offered to a calendar event, which had no path onto the plan at all
    before this)."""
    kind, data = item["kind"], item["data"]
    day_name = kc.DAY_NAMES[item["day"]]
    c1, c2, c3 = st.columns([4, 2, 2])
    if kind == "block":
        filed = " · ".join(v for v in (data["project"], data["category"], data["major_task"])
                          if str(v).strip())
        label = data["text"] or "(untitled)"
        c1.caption(f"{day_name} — {label}" + (f" · {filed}" if filed else ""))
        btn_key = f"{key_prefix}_blk_{data['id']}"
        if c2.button("⏱ Schedule this", key=btn_key):
            st.session_state["pl_unscheduled_picked"] = data["id"]
            st.rerun()
        with c3:
            _special_project_link(data["special_project"], btn_key)
    elif kind == "task":
        c1.caption(f"{day_name} — {data['project']} — {data['text']} "
                  f"({_TASK_MARKER_WORD[data['kind']]} {data['date']:%d %b})")
        btn_key = (f"{key_prefix}_task_{data['date'].isoformat()}_{data['task_id']}_"
                  f"{data['kind']}")
        if c2.button("📌 Plan work on this", key=btn_key):
            st.session_state["pl_plan_prefill"] = {
                "view": "week", "day": data["date"], "special_project": data["project"],
                "sp_task_id": data["task_id"], "description": data["text"],
            }
            st.rerun()
        with c3:
            _special_project_link(data["project"], btn_key)
    else:  # "event" -- a genuine all-day Google Calendar event, no project/task of its own.
        c1.caption(f"{day_name} — 📅 {data['title']}")
        # data["key"] ALONE is not enough: a multi-day all-day event (e.g. a 3-day span) is
        # one occurrence touching several days, and events_in_week's own docstring is explicit
        # that its key stays the SAME across every day it touches -- only the `day` it's
        # touching tells two of its rows apart, so that has to join the key too or Streamlit
        # raises StreamlitDuplicateElementKey the moment a span crosses 2+ days inside the
        # shown week.
        btn_key = f"{key_prefix}_evt_{item['day']}_{data['key']}"
        if c2.button("📌 Plan work on this", key=btn_key):
            event_day = (week_start + pd.Timedelta(int(data["day"]), "D")).date()
            st.session_state["pl_plan_prefill"] = {"view": "week", "day": event_day,
                                                   "description": data["title"]}
            st.rerun()


def _render_schedule_editor(picked_id, untimed, week_start):
    """Date/Start/End fields + "⏱ Give it a time" button for the one untimed block most
    recently picked via a row's own "⏱ Schedule this" button. The merged list under the week
    chart replaces what was once a separate picker, so this editor works without an internal
    dropdown — the list itself is the chooser. Mechanism is UNCHANGED: kd.update_planner_block
    reads a real, truthy `end` as the flip to timed (that function's own docstring)."""
    picked = next((i for i in untimed if i["id"] == picked_id), None)
    if picked is None:
        # The picked item was scheduled, deleted, or the week changed out from under it --
        # belt-and-braces, same stance the old picker's own next(..., None) guard took.
        st.session_state.pop("pl_unscheduled_picked", None)
        return
    label = picked["text"] or "(untitled)"
    st.markdown(f"**Scheduling:** {kc.DAY_NAMES[picked['day']]} — {label}")
    day_date = (week_start + pd.Timedelta(int(picked["day"]), "D")).date()

    u1, u2, u3 = st.columns([1.2, 1, 1])
    date_key, start_key, end_key = (f"pl_untimed_date_{picked_id}", f"pl_untimed_start_{picked_id}",
                                    f"pl_untimed_end_{picked_id}")
    new_date = u1.date_input("Date", format="DD/MM/YYYY", key=date_key,
                             **_seed(date_key, value=day_date))
    new_start_text = u2.text_input("Start", key=start_key, help=CLOCK_HELP,
                                   **_seed(start_key, value="09:00"))
    new_end_text = u3.text_input("End", key=end_key, help=CLOCK_HELP,
                                 **_seed(end_key, value="10:00"))

    parsed_start, parsed_end = _parse_clock(new_start_text), _parse_clock(new_end_text)
    if parsed_start is None:
        u2.caption("⚠️ Not a time.")
    if parsed_end is None:
        u3.caption("⚠️ Not a time.")
    typed_start = None if parsed_start is None else pd.Timestamp.combine(new_date, parsed_start)
    typed_end = None if parsed_end is None else pd.Timestamp.combine(new_date, parsed_end)
    if typed_start is not None and typed_end is not None and typed_end <= typed_start:
        typed_end += pd.Timedelta(1, "D")

    e1, e2 = st.columns([1.3, 1])
    if e1.button("⏱ Give it a time", key=f"pl_untimed_go_{picked_id}", type="primary"):
        if typed_start is None or typed_end is None:
            st.error("Fix the Start/End time above before saving — nothing was written.")
        else:
            st.session_state.pop("pl_unscheduled_picked", None)
            updated = kd.update_planner_block(blocks, picked_id, start=typed_start, end=typed_end)
            save_blocks(updated, "Scheduled — it now draws on this week's grid.")
    if e2.button("Cancel", key=f"pl_untimed_cancel_{picked_id}"):
        st.session_state.pop("pl_unscheduled_picked", None)
        st.rerun()


def render_unscheduled_section(week_start, untimed, week_markers, all_day_events):
    """The merged "no time yet" list, replacing the old split between "📌 Tasks landing this
    week" (task markers only) and "🗓 Unscheduled this week" (untimed blocks only) — one list,
    one caption, each row's action unchanged from before the merge (see _unscheduled_row)."""
    items = _unscheduled_items(week_start, untimed, week_markers, all_day_events)
    if not items:
        st.caption("Nothing on this week without a time yet.")
        return
    for item in items:
        _unscheduled_row(item, week_start, "pl_unsched")

    picked_id = st.session_state.get("pl_unscheduled_picked")
    if picked_id is not None:
        st.markdown("---")
        _render_schedule_editor(picked_id, untimed, week_start)


def render_week_add_form(week_start):
    """"Add something this week" -- the Week view's own counterpart to the Month day panel's
    "➕ Add something for this day" (render_day_panel): the same five tags, the same
    sp_task_id picker, the same typed-time handling via _optional_clock_pair/
    _timed_fields_or_error. The one thing the Month form doesn't need is a Day picker, since a
    week spans seven of them -- everything else is identical. Times stay optional: blank both
    keeps it untimed; fill both and it lands timed, right on the grid above; a start with no
    end (or the reverse) is refused rather than guessed, the same stance _parse_clock already
    takes for text it can't read.

    Leaves render_unscheduled_section exactly as it is -- that answers a different question
    ("what's already on the plan with no time on it yet"), not "put something at 14:00"."""
    add_key = f"pl_week_add_{week_start.date().isoformat()}"
    day_key = f"{add_key}_day"
    # A pending "plan work on this" click also has to move the Day picker to the task's own
    # day -- the only field render_tag_fields itself doesn't own -- so it's handled here,
    # before that widget is instantiated, rather than inside _consume_plan_prefill.
    plan_day = _consume_plan_prefill("week", None, add_key)
    if plan_day is not None:
        st.session_state[day_key] = plan_day

    day_options = [(week_start + pd.Timedelta(i, "D")).date() for i in range(7)]
    picked_day = st.selectbox(
        "Day", day_options, key=day_key,
        format_func=lambda d: f"{kc.DAY_NAMES[(d - week_start.date()).days]} {d.day}",
        **_seed(day_key, index=0))
    fields = render_tag_fields(add_key, {})
    _special_project_link(fields["special_project"], add_key)
    a1, a2 = st.columns(2)
    add_start_text, add_end_text, add_parsed_start, add_parsed_end = _optional_clock_pair(
        a1, a2, add_key)
    if st.button("➕ Add", key=f"{add_key}_go", type="primary"):
        if not any(fields[k] for k in
                  ("description", "project", "category", "major_task", "tool", "special_project")):
            st.warning("Nothing to add — fill in a description or a tag first.")
        else:
            ok, extra = _timed_fields_or_error(picked_day, add_start_text, add_end_text,
                                               add_parsed_start, add_parsed_end)
            if not ok:
                st.error(extra + " Nothing was added.")
            else:
                remember_tags(fields)
                end = extra.get("end")
                start = extra.get("start", pd.Timestamp(picked_day))
                updated = kd.add_planner_block(blocks, start, end, **fields)
                save_blocks(updated, "Added — it now draws on the grid above." if end
                           else "Added to the plan.")


# All-day chip strip above the week calendar -- everything that touches this week with no
# time of day, read in one Notion-Calendar-style row: your own untimed planner blocks, task
# start/due dates, a project's predicted end, and Google Calendar's own all-day events. Same
# glyph vocabulary and hue logic as fig_planner_month's own cells -- kc._month_project_of,
# kc._rgba, kc._label_on and kc._month_chip_cap are reused directly rather than re-derived,
# the same way kpi_gains_editor.py already reaches into kd._name_variants across a module
# boundary, so the two views cannot silently drift apart on what a chip means.
ALLDAY_CHIP_CAP = 3
# Matches fig_planner_month's own local `tint` (kpi_charts.py -- an un-exported literal
# inside that function, not a module constant), kept as a literal here for the same reason.
ALLDAY_TINT = 0.20


def _allday_chip_buckets(week_start, untimed, week_markers, all_day_events):
    """Everything on this week with no time of day, bucketed by weekday (0-6, Monday-first).
    Ordered and capped the SAME WAY fig_planner_month's own cells are (see
    kc._month_cell_chips -- this must keep matching that function's own tier order, or the
    week strip and the month grid would show DIFFERENT chips for the same day the moment the
    cap bites): your own untimed blocks first -- nothing outranks something YOU planned -- then
    your task start/due/done dates, then a project's predicted end (DERIVED, kd.predicted_end,
    not entered -- which is why it is no longer hoisted ahead of a real task date, just like
    that function), then Google Calendar's all-day events last. The lowest-priority kind
    (events) is what an overflow drops first, via kc._month_chip_cap below."""
    buckets = {d: [] for d in range(7)}
    for item in untimed:
        project = kc._month_project_of(item)
        text = item["text"] or "(untitled)"
        buckets[item["day"]].append({
            "kind": "untimed", "glyph": "", "text": text, "project": project,
            "hover": f"{project} — {text}" if project else text,
        })
    _TASK_DATE_GLYPH = {"start": kc.MONTH_GLYPH_START, "due": kc.MONTH_GLYPH_DUE,
                       "done": kc.MONTH_GLYPH_DONE}
    _TASK_DATE_WORD = {"start": "starts", "due": "due", "done": "completed"}
    for m in week_markers:
        if m["kind"] in _TASK_DATE_GLYPH:
            day_idx = (m["date"] - week_start.date()).days
            if 0 <= day_idx <= 6:
                buckets[day_idx].append({
                    "kind": m["kind"], "glyph": _TASK_DATE_GLYPH[m["kind"]],
                    "text": m["text"], "project": m["project"],
                    "hover": f"{m['project']} — {m['text']} "
                            f"({_TASK_DATE_WORD[m['kind']]} {m['date']:%d %b})",
                })
    for m in week_markers:
        if m["kind"] == "predicted":
            day_idx = (m["date"] - week_start.date()).days
            if 0 <= day_idx <= 6:
                buckets[day_idx].append({
                    "kind": "predicted", "glyph": kc.MONTH_GLYPH_PREDICTED,
                    "text": m["project"], "project": m["project"],
                    "hover": f"{m['project']} — predicted end {m['date']:%d %b}",
                })
    for item in all_day_events:
        span = ""
        if (item["to"] - item["from"]).days > 1:
            span = (f" ({item['from']:%d %b}–{(item['to'] - pd.Timedelta(1, 'D')):%d %b})")
        buckets[item["day"]].append({
            "kind": "event", "glyph": kc.MONTH_GLYPH_EVENT, "text": item["title"], "project": "",
            "hover": item["title"] + span,
        })
    return buckets


def _allday_chip_style(chip):
    """Solid project hue for your own blocks, tinted project hue for a task date, muted for a
    done task, grey for a predicted end, dashed neutral for a calendar event -- the same
    per-kind rule fig_planner_month's own chip loop applies (kpi_charts.py), reused here via
    kc._rgba/kc._label_on rather than re-derived."""
    kind = chip["kind"]
    if kind == "event":
        return dict(background="rgba(0,0,0,0)", border=kc._rgba(kc.TL_INK_SECONDARY, 0.55),
                    color=kc.TL_INK_SECONDARY, style="dashed")
    if kind == "predicted":
        return dict(background=kc._rgba(kc.TL_INK_SECONDARY, ALLDAY_TINT),
                    border=kc.TL_INK_SECONDARY, color=kc.TL_INK_SECONDARY, style="solid")
    if kind == "done":
        return dict(background=kc._rgba(kc.TL_INK_MUTED, ALLDAY_TINT),
                    border=kc.TL_INK_MUTED, color=kc.TL_INK_MUTED, style="solid")
    hue = PROJECT_COLORS.get(chip["project"]) or kc.TL_INK_MUTED
    if kind == "untimed":
        return dict(background=hue, border=hue, color=kc._label_on(hue), style="solid")
    return dict(background=kc._rgba(hue, ALLDAY_TINT), border=hue, color=kc.TL_INK_PRIMARY,
               style="solid")


def _allday_row_html(buckets):
    """The chip strip itself, as plain HTML -- not widgets: the .tt-table block in
    pages/8_Time_Tracker.py is this project's own precedent for a hand-built aligned grid, and
    seven columns of real buttons would add widgets to every rerun for no gain, and would lose
    the exact alignment below. Chips are display only, never clickable -- that is the trade
    that buys the alignment; scheduling an untimed block still happens through the
    "Unscheduled this week" merged list, which this row never replaces.

    Margins match fig_week_calendar's own plot-area margins exactly (kc.MARGIN_LEFT/
    MARGIN_RIGHT), and the grid below carries no gap of its own -- either would shift a
    column's track boundary away from the day boundary it has to line up with. Internal
    breathing room between adjacent days' chips comes from .pl-allday-col's own padding
    instead, which insets CONTENT without moving the track boundary itself."""
    cols = []
    for d in range(7):
        chips, dropped = kc._month_chip_cap(buckets.get(d, []), cap=ALLDAY_CHIP_CAP)
        parts = []
        for chip in chips:
            style = _allday_chip_style(chip)
            glyph = f"{chip['glyph']} " if chip["glyph"] else ""
            parts.append(
                f'<div class="pl-allday-chip" '
                f'style="background:{style["background"]}; border-color:{style["border"]}; '
                f'color:{style["color"]}; border-style:{style["style"]};" '
                f'title="{html.escape(chip["hover"])}">{glyph}{html.escape(chip["text"])}</div>')
        if dropped:
            parts.append(f'<div class="pl-allday-more">+{dropped} more</div>')
        cols.append(f'<div class="pl-allday-col">{"".join(parts)}</div>')
    return (f'<div class="pl-allday-row" '
           f'style="margin-left:{kc.MARGIN_LEFT}px; margin-right:{kc.MARGIN_RIGHT}px;">'
           + "".join(cols) + "</div>")


# The fetch itself (kcache.fetch_calendar) and its bust counter (session_state["cal_bust"])
# are SHARED with the Time Tracker, which still needs the calendar's DATA for its own wash --
# both pages calling the same cached wrapper under the same key means one download serves
# both, and a refresh from either page (this page owns the connect/refresh UI; the Tracker
# just points here) is felt by both.
cal_settings = kcal.load_settings()
cal_payload, cal_error = None, None
if cal_settings["url"]:
    try:
        cal_payload = kcache.fetch_calendar(cal_settings["url"], st.session_state.get("cal_bust", 0))
    except kcal.CalendarError as exc:
        cal_error = str(exc)

flash = st.session_state.pop("pl_flash", None)
if flash:
    st.success(flash)

# A pending jump from "📅 Open this week" (set on the day panel) — consumed here, before
# either the view control or the week date_input exists, same reason the Time Tracker pops
# its own tt_jump_to/tt_jump_day at its week-nav point rather than at the widgets' own spots:
# a widget's value can only be assigned BEFORE it is instantiated.
pending_view = st.session_state.pop("pl_pending_view", None)
if pending_view is not None:
    st.session_state["pl_view"] = pending_view
pending_week = st.session_state.pop("pl_pending_week", None)
if pending_week is not None:
    st.session_state["pl_week_pick"] = pending_week

VIEW_OPTIONS = ["Month", "Week"]
view_label = st.segmented_control(
    "View", VIEW_OPTIONS, key="pl_view", persist_state="session", required=True,
    **_seed("pl_view", default=VIEW_OPTIONS[0]),
    help="Month is where work gets marked without a time; Week is where it gets one.")

st.divider()

# ============================================================================================
# MONTH
# ============================================================================================
if view_label == "Month":
    MONTH_PICK = "pl_month_pick"
    if MONTH_PICK not in st.session_state:
        st.session_state[MONTH_PICK] = pd.Timestamp.now().normalize().replace(day=1).date()

    mnav = st.columns([0.5, 0.5, 0.9, 1.7, 4.5], vertical_alignment="center")
    if mnav[0].button("◀", key="pl_month_prev", help="Previous month", width="stretch"):
        st.session_state[MONTH_PICK] = (pd.Timestamp(st.session_state[MONTH_PICK])
                                        - pd.DateOffset(months=1)).date()
    if mnav[1].button("▶", key="pl_month_next", help="Next month", width="stretch"):
        st.session_state[MONTH_PICK] = (pd.Timestamp(st.session_state[MONTH_PICK])
                                        + pd.DateOffset(months=1)).date()
    if mnav[2].button("This month", key="pl_month_today", width="stretch"):
        st.session_state[MONTH_PICK] = pd.Timestamp.now().normalize().replace(day=1).date()
    mnav[3].date_input("Month", key=MONTH_PICK, format="DD/MM/YYYY", label_visibility="collapsed",
                       persist_state="session",
                       help="Any day in the month — it snaps to that month.")

    month_first = pd.Timestamp(st.session_state[MONTH_PICK]).normalize().replace(day=1)
    month_last = month_first + pd.DateOffset(months=1) - pd.Timedelta(1, "D")
    first_day, last_day = month_first.date(), month_last.date()

    # A clicked day belongs to the month it was clicked in — same reason changing week closes
    # the Time Tracker's block panel: a panel for a day no longer on screen is a panel floating
    # free of the grid it belongs to.
    if st.session_state.setdefault("pl_month_of_selection", first_day) != first_day:
        st.session_state["pl_month_of_selection"] = first_day
        st.session_state.pop("pl_month_selected", None)

    mnav[4].markdown(
        f"**{month_first.strftime('%B %Y')}**"
        + ("  ·  this month"
           if first_day == pd.Timestamp.now().normalize().replace(day=1).date() else ""))

    cells = kd.planner_month_cells(blocks, month_first)
    markers = kd.task_markers(all_tasks, goals_df, first_day, last_day)

    # Google Calendar events across the whole visible grid, all-day AND timed alike --
    # events_in_week_for only covers one Monday-start week, so every week-row the grid draws is
    # queried separately, but the ICS TEXT ITSELF is parsed exactly ONCE below
    # (kcal.parse_calendar) and reused for every row -- events_in_week (singular, ics-text-in)
    # would re-parse the whole calendar from scratch per row, up to 6 times a rerun for a
    # 6-row month; events_in_week_for exists precisely for this caller. No extra network call
    # either way -- it's the one already-cached ics payload, same cost the Time Tracker already
    # pays once per its own single week, just no longer paid again for every parse.
    # fig_planner_month never reads kpi_calendar itself (see kc._month_events_by_date), so this
    # is the one place the join happens: `month_events` stays the same {date: [titles]} shape
    # that function has always accepted, a TIMED event's own clock time simply baked straight
    # into its title string here, before it's handed over — the same plain-string shape an
    # all-day title already was, so neither that function nor _month_cell_chips needed to
    # change to draw one.
    grid = kc.month_grid_days(month_first)
    grid_monday0 = month_first - pd.Timedelta(int(month_first.weekday()), "D")
    month_events = {}
    if cal_payload:
        try:
            cal_raw = kcal.parse_calendar(cal_payload["ics"])
        except (ValueError, KeyError, TypeError) as exc:
            cal_error = f"The calendar downloaded, but couldn't be read: {exc}"
            cal_raw = None
    else:
        cal_raw = None
    if cal_raw is not None:
        for r in range(len(grid)):
            wk_monday = grid_monday0 + pd.Timedelta(7 * r, "D")
            try:
                wk_timed, wk_all_day = kcal.events_in_week_for(cal_raw, wk_monday, cal_settings)
            except (ValueError, KeyError, TypeError) as exc:
                cal_error = f"The calendar downloaded, but couldn't be read: {exc}"
                continue
            for item in wk_all_day:
                d = (wk_monday + pd.Timedelta(int(item["day"]), "D")).date()
                if first_day <= d <= last_day:
                    month_events.setdefault(d, []).append(item["title"])
            # A timed event is split per day it touches, the same "touches" semantics
            # kd.planner_month_cells' own timed loop uses for her blocks — a meeting crossing
            # midnight lands on both days it's actually on screen for, each showing THAT day's
            # own portion's clock time rather than the meeting's one true start.
            for item in wk_timed:
                start, end = pd.Timestamp(item["from"]), pd.Timestamp(item["to"])
                day = start.normalize()
                stop = max(end, start)
                while day < stop:
                    nxt = day + pd.Timedelta(1, "D")
                    a, b = max(start, day), min(stop, nxt)
                    d = day.date()
                    if b > a and first_day <= d <= last_day:
                        month_events.setdefault(d, []).append(
                            f"{a:%H:%M} {item['title']}")
                    day = nxt

    if cal_error and cal_settings["url"]:
        st.warning(f"Calendar: {cal_error}", icon="📅")

    # Read BEFORE the chart is drawn, same trick and same reason as the Time Tracker's own
    # calendar click: st.session_state still holds the WIDGET's value from when the click
    # landed, so the panel below can open on the FIRST rerun a click causes instead of needing
    # a second one.
    early_day = kc.month_selection(st.session_state.get("pl_month_chart"))
    if early_day is not None and early_day != st.session_state.get("pl_month_selected"):
        st.session_state["pl_month_selected"] = early_day

    month_event = st.plotly_chart(
        kc.fig_planner_month(cells, markers, month_first, events=month_events,
                             selected=st.session_state.get("pl_month_selected"),
                             colors=PROJECT_COLORS, today=_today),
        width="stretch", key="pl_month_chart", on_select="rerun", selection_mode="points",
        alt=f"{month_first.strftime('%B %Y')}: click a day to see or add what's planned for it.")

    clicked_day = kc.month_selection(month_event)
    if clicked_day is not None and clicked_day != st.session_state.get("pl_month_selected"):
        st.session_state["pl_month_selected"] = clicked_day
        st.rerun()

    # No hour figure anywhere on the month view, by design -- a scheduled block or a calendar
    # meeting shows as its own chip, with its own clock time baked in; hours live on the Week
    # view's own day-column header instead.
    st.caption("Click a day to add something to it, or see and edit what's already there. "
               "A scheduled block or a calendar meeting shows as its own chip, with its own "
               "clock time. Today's own cell is tinted.")

    selected_day = st.session_state.get("pl_month_selected")
    if selected_day is not None:
        render_day_panel(selected_day, cells, markers)

# ============================================================================================
# WEEK
# ============================================================================================
else:
    WEEK_PICK = "pl_week_pick"
    if WEEK_PICK not in st.session_state:
        st.session_state[WEEK_PICK] = kd.week_start_of(pd.Timestamp.now()).date()

    wnav = st.columns([0.5, 0.5, 0.8, 1.7, 4.5], vertical_alignment="center")
    if wnav[0].button("◀", key="pl_week_prev", help="Previous week", width="stretch"):
        st.session_state[WEEK_PICK] = st.session_state[WEEK_PICK] - dt.timedelta(7)
    if wnav[1].button("▶", key="pl_week_next", help="Next week", width="stretch"):
        st.session_state[WEEK_PICK] = st.session_state[WEEK_PICK] + dt.timedelta(7)
    if wnav[2].button("Today", key="pl_week_today", width="stretch"):
        st.session_state[WEEK_PICK] = kd.week_start_of(pd.Timestamp.now()).date()
    wnav[3].date_input("Week", key=WEEK_PICK, format="DD/MM/YYYY", label_visibility="collapsed",
                       persist_state="session",
                       help="Any day in the week — it snaps to that week's Monday.")

    week_start = kd.week_start_of(st.session_state[WEEK_PICK])

    if st.session_state.setdefault("pl_week_of_selection", week_start) != week_start:
        st.session_state["pl_week_of_selection"] = week_start
        st.session_state.pop("pl_block_selected", None)
        st.session_state.pop("pl_unscheduled_picked", None)

    week_label = kd.format_week_label(week_start, week_start + pd.Timedelta(6, "D"))
    wnav[4].markdown(
        f"**Week of {week_label}**"
        + ("  ·  this week" if week_start == kd.week_start_of(pd.Timestamp.now()) else ""))

    seg = kcache.planner_segments(blocks, week_start)
    untimed = kd.planner_all_day_items(blocks, week_start)
    week_markers = kd.task_markers(all_tasks, goals_df, week_start.date(),
                                   (week_start + pd.Timedelta(6, "D")).date())

    timed_cal_events, week_all_day_events = [], []
    if cal_payload:
        try:
            timed_cal_events, week_all_day_events = kcal.events_in_week(
                cal_payload["ics"], week_start, cal_settings)
        except (ValueError, KeyError, TypeError) as exc:
            cal_error = f"The calendar downloaded, but couldn't be read: {exc}"
    planned_wash = kcal.planned_blocks(timed_cal_events, week_start) if timed_cal_events else []

    if cal_error and cal_settings["url"]:
        st.warning(f"Calendar: {cal_error}", icon="📅")

    # Planner words, not the Tracker's: YOUR blocks are "planned" and Google's own events are
    # never "planned" (fig_week_calendar's old in-figure subtitle used that word for both,
    # which is exactly the ambiguity this page's own heading replaces it to avoid — see
    # kc.fig_week_calendar(show_title=...) below).
    #
    # The caption leads with ONE combined total (your blocks' hours + calendar hours together,
    # "already spoken for" — the same number the week chart's own day-column header reads,
    # kind="planner" below), then the calendar-only figure on its own, then what's still
    # unscheduled, then how many Special Project tasks land this week. No separate block count.
    planned_hours = float(seg["hours"].sum()) if len(seg) else 0.0
    calendar_hours = sum(b["hours"] for b in planned_wash) if planned_wash else 0.0
    combined_hours = planned_hours + calendar_hours
    n_sp_tasks = len({m["task_id"] for m in week_markers if m["task_id"]})
    st.caption(
        f"**{kd.format_hm(combined_hours)}** planned & calendar"
        + (f" · **{kd.format_hm(calendar_hours)}** from your calendar" if planned_wash else "")
        + (f" · **{len(untimed)}** still unscheduled" if untimed else "")
        + (f" · **{n_sp_tasks}** Special Project task{'' if n_sp_tasks == 1 else 's'}"
           if n_sp_tasks else ""))

    # A done block reads as done right on the grid: "✓ " prefixed onto whichever line
    # _calendar_label (kpi_charts.py) will actually draw FIRST, walking THIS demo's own
    # priority list for an ordinary tracked/planner block -- project, else description, else
    # major task (this file has no special_project/tool fields on TIME_ENTRY_COLS at all, so
    # _calendar_label never prioritises those here the way the private dashboard's own version
    # does) -- not unconditionally onto description, which _calendar_label may draw second or
    # not at all depending on what else is set. This is page-side only, a copy of `seg`, never
    # kpi_charts.py or the "project" column fig_week_calendar's color_by="project" groups by
    # (mutating THAT would silently merge a done block's colour into whatever "done" happened
    # to be named).
    seg_drawn = seg.copy()
    if len(seg_drawn) and "done_entry_id" in seg_drawn.columns:
        done_ids = set(entries["id"])
        is_done = seg_drawn["done_entry_id"].fillna("").astype(str).str.strip().isin(done_ids) & (
            seg_drawn["done_entry_id"].fillna("").astype(str).str.strip() != "")
        for _lead_col in ("project", "description", "major_task"):
            seg_drawn[_lead_col] = seg_drawn[_lead_col].fillna("").astype(str)
        still_unmarked = is_done.copy()
        for _lead_col in ("project", "description", "major_task"):
            _hit = still_unmarked & (seg_drawn[_lead_col].str.strip() != "")
            seg_drawn.loc[_hit, _lead_col] = "✓ " + seg_drawn.loc[_hit, _lead_col]
            still_unmarked &= ~_hit

    early_block = kc.calendar_selection(st.session_state.get("pl_week_chart"))
    if early_block is not None and early_block != st.session_state.get("pl_block_selected"):
        st.session_state["pl_block_selected"] = early_block

    # The chip row sits directly above the day headers, with no figure title/subtitle wedged
    # between them — fig_week_calendar's own title+subtitle is suppressed (show_title=False)
    # since this page already drew its heading above (the "Week of ..." nav line) and its own
    # caption just above, in planner words.
    allday_buckets = _allday_chip_buckets(week_start, untimed, week_markers, week_all_day_events)
    st.html(_allday_row_html(allday_buckets))

    week_event = st.plotly_chart(
        kc.fig_week_calendar(seg_drawn, week_start, color_by="project", colors=PROJECT_COLORS,
                             kind="planner", planned=planned_wash, show_title=False,
                             selected=st.session_state.get("pl_block_selected")),
        width="stretch", key="pl_week_chart", on_select="rerun", selection_mode="points",
        alt=f"Week of {week_label}: each block is something scheduled, coloured by project. "
            "Grey is what Google Calendar already has planned. Click a block to edit it.")

    clicked_block = kc.calendar_selection(week_event)
    if clicked_block is not None and clicked_block != st.session_state.get("pl_block_selected"):
        st.session_state["pl_block_selected"] = clicked_block
        st.rerun()

    st.caption("Click a block to change its time or tags, or delete it.")

    if st.session_state.get("pl_block_selected"):
        render_block_panel(st.session_state["pl_block_selected"])

    st.divider()
    st.markdown("##### 🗓 Unscheduled this week")
    st.caption("Everything that touches this week with no time on it yet — a planned block, "
              "a task's own start/due date, or a calendar event. Schedule a block directly, "
              "or plan work against a task or event in the add form just below.")
    render_unscheduled_section(week_start, untimed, week_markers, week_all_day_events)

    st.divider()
    st.markdown("##### ➕ Add something this week")
    render_week_add_form(week_start)

# --- connecting a Google Calendar --------------------------------------------------------------
# Lives here rather than on the Time Tracker now that this is the page built around the
# calendar; the Tracker still reads the SAME cached calendar (kcache.fetch_calendar) for its
# own wash, it just no longer owns the connect/refresh controls. At the end of the page
# (shared by both Month and Week views, below either one) rather than up top, so connecting
# isn't the first thing in the way of someone who's already connected and just wants to see
# their plan.
st.divider()
connected = bool(cal_settings["url"])
with st.expander("📅 " + ("Google Calendar — connected" if connected
                          else "Connect your Google Calendar (no coding needed)"),
                 expanded=not connected):
    st.markdown("""
**What this does.** It *reads* your calendar and draws your meetings behind what's planned
and tracked, so you can see what the week was meant to be next to what it actually was. It can
never change, add or delete anything in your calendar — the address below is read-only.

**Getting the address — six clicks, no coding:**

1. Open **Google Calendar** in a browser on a computer (this can't be done in the phone app).
2. Hover the calendar you want in the left-hand list, click its **⋮** menu, and choose
   **Settings and sharing**.
3. Scroll right down to **Integrate calendar**.
4. Copy **Secret address in iCal format** — the long one ending in `.ics`. Click the eye
   icon first if it's hidden.
5. Paste it in the box below and click **Save**.
6. That's it. Your meetings appear behind the week, here and on the Time Tracker.

**Secret or public?** Either works — the dashboard just downloads the file. The **public**
address (`.../public/basic.ics`) only exists while the calendar is shared publicly with the
whole internet, which a work calendar shouldn't be; if it isn't, Google answers 404. The
**secret** address works whatever the sharing settings are, which is why it's the one to use.
Treat it like a password: anyone who has it can read that calendar. It's stored on this
computer only, never in the project folder and never in OneDrive.
""")
    new_url = st.text_input(
        "Secret iCal address", value=cal_settings["url"], type="password",
        placeholder="https://calendar.google.com/calendar/ical/…/private-…/basic.ics",
        help="Shown as dots because it's a credential. Paste over it to replace it.")
    e1, e2 = st.columns([2, 1.4])
    new_email = e1.text_input(
        "Your email on that calendar (optional)", value=cal_settings["email"],
        placeholder="you@example.org",
        help="Only used to drop meetings you declined — they're not planned work. "
             "Leave it blank and every event is shown.")
    new_skip = e2.checkbox("Skip meetings I declined", value=cal_settings["skip_declined"],
                           disabled=not new_email)

    b1, b2, b3 = st.columns([1, 1, 2])
    if b1.button("💾 Save", key="pl_cal_save", type="primary"):
        try:
            kcal.save_settings(url=new_url.strip(), email=new_email.strip(),
                               skip_declined=bool(new_skip))
        except kcal.CalendarError as exc:
            st.error(str(exc))
        else:
            kcache.fetch_calendar.clear()
            st.session_state["pl_flash"] = ("Calendar settings saved."
                                            if new_url.strip() else "Calendar disconnected.")
            st.rerun()
    if b2.button("🔄 Refresh now", key="pl_cal_refresh", disabled=not connected,
                 help="The calendar is re-downloaded every 10 minutes anyway."):
        st.session_state["cal_bust"] = st.session_state.get("cal_bust", 0) + 1
        st.rerun()
    if connected and cal_payload:
        b3.caption(f"Last downloaded **{cal_payload['fetched_at']:%a %d %b, %H:%M}**.")
    elif connected and cal_error:
        b3.caption("Not reachable right now.")
