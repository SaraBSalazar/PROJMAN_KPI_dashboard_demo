"""Time Tracker — a stopwatch over the same vocabulary the rest of the dashboard uses, and
the two views that make a week of it readable. Run the dashboard with:
  streamlit run KPI_Report.py  (this page is routed to by that entrypoint's
st.navigation, not run directly).

Why a second time store: track_time.csv is one row per (project, category, major task) per
WEEK, which is the right shape to report and a hopeless shape to record in — by Friday
nobody remembers how Tuesday actually went. Data/time_entries.csv holds the other half:
one row per stretch of work with a real start and end. The two meet in "Send this week to
the time log", which folds the week's stretches into exactly the weekly rows the log
already has, shows you every row it would write first, and leaves the Week editor on the
Overview page as the last word. Nothing here writes track_time.csv on its own.

The project / category / major task / tool / special-project dropdowns are built by
kd.tag_options. The Week editor builds its own five lists by hand (0_Overview.py), so the
two can drift apart. A tag typed here is saved to
custom_tags.json like one typed there — so time tracked on this page arrives in the time
log already filed the way every chart in the dashboard expects."""

import datetime as dt
import html
import json
import re

import pandas as pd
import streamlit as st

import kpi_activity as ka
import kpi_cache as kcache
import kpi_calendar as kcal
import kpi_charts as kc
import kpi_data as kd
import kpi_style as ks

st.set_page_config(page_title="Time Tracker", page_icon="⏱", layout="wide")
DARK = st.context.theme.type == "dark"
kc.set_theme(dark=DARK)
ks.inject(dark=DARK)

# A link with ?readonly=true hides every editing control on the pages that honour it
# (session_state keeps it in effect across page navigation even if the URL's query string
# itself gets dropped by the sidebar's client-side routing; re-checking query_params each
# page still lets a direct deep-link into another page with ?readonly=true on it work on
# its own).
#
# THIS page is not one of them, and READONLY is deliberately unused below: KPI_Report.py
# drops the Time Tracker from st.navigation entirely when readonly is set, and st.navigation
# disables pages/ auto-discovery, so there is no way to reach this file at all in that mode.
# The three lines are kept only so every page in pages/ still reads the same at the top.
if st.query_params.get("readonly") is not None:
    st.session_state["readonly"] = st.query_params.get("readonly") in ("1", "true", "yes", "True")
READONLY = st.session_state.get("readonly", False)

TOKENS = ks.DARK if DARK else ks.LIGHT
NOW = pd.Timestamp.now().floor("s")

# Which tracker field each "group by" choice reads. The first three are the three things the
# rest of the dashboard is keyed on; the last three are the optional tags a row can also carry.
LEVELS = {
    "Project": "project", "Category": "category", "Major task": "major_task",
    "Tool / AI Skill": "tool", "Special project": "special_project",
    "Description": "description",
}
NONE_LEVEL = "— just the totals —"
DAY_NAMES = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]

st.html(
    f"""<style>
.tt-clock {{
  font-family: "IBM Plex Mono", ui-monospace, monospace;
  font-size: 2.1rem; font-weight: 600; font-variant-numeric: tabular-nums;
  line-height: 1.1; color: {TOKENS['accent']};
}}
.tt-live {{ color: {TOKENS['ink3']}; font-size: 0.78rem; font-weight: 600;
            text-transform: uppercase; letter-spacing: 0.08em; }}
/* A paused clock is the same readout in a quieter colour -- the number still matters, but
   it isn't moving any more, and the accent is reserved for the one that is. */
.tt-stopped {{ color: {TOKENS['ink2']}; }}
.tt-filed {{ color: {TOKENS['ink2']}; font-size: 0.9rem; }}
.tt-idle {{ color: {TOKENS['ink3']}; font-size: 0.78rem; margin-top: 0.2rem; }}
.tt-idle-flag {{ color: #d97706; font-size: 0.78rem; font-weight: 600; margin-top: 0.2rem; }}

/* The breakdown grid. Wide weeks scroll inside this box rather than the page. */
.tt-table-wrap {{ overflow-x: auto; }}
.tt-table {{ width: 100%; border-collapse: collapse; font-size: 0.9rem; }}
.tt-table th, .tt-table td {{ padding: 0.42rem 0.7rem; text-align: right; white-space: nowrap; }}
.tt-table th:first-child, .tt-table td:first-child {{ text-align: left; width: 32%; min-width: 14rem; }}
.tt-table thead th {{
  color: {TOKENS['ink3']}; font-size: 0.72rem; font-weight: 600;
  text-transform: uppercase; letter-spacing: 0.06em;
  border-bottom: 1px solid {TOKENS['line']};
}}
.tt-table td {{ font-variant-numeric: tabular-nums; }}
.tt-l1 td {{ font-weight: 600; border-top: 1px solid {TOKENS['line']}; }}
.tt-l2 td {{ color: {TOKENS['ink2']}; font-weight: 400; }}
.tt-l2 td:first-child {{ padding-left: 2.1rem; }}
.tt-zero {{ color: {TOKENS['ink3']}; }}
.tt-table tfoot th {{
  border-top: 2px solid {TOKENS['line']}; color: {TOKENS['ink2']};
  font-variant-numeric: tabular-nums; font-size: 0.9rem;
}}
.tt-dot {{ display: inline-block; width: 0.6rem; height: 0.6rem; border-radius: 50%;
           margin-right: 0.5rem; vertical-align: middle; }}
</style>"""
)

ks.header(
    "⏱ Time Tracker",
    "Start a timer, see the week as a calendar and as a breakdown, then send it to the time log",
)

# ============================================================================================
# DATA + SHARED VOCABULARY
# ============================================================================================
entries = kcache.load_time_entries()
# Loaded here, not down by the wash/grid that actually use it, so its own tag values can join
# the options-extension loop just below -- a tag used only on a planner block (never yet in
# time_entries.csv) still needs to be a real option before it can pre-fill the "Track
# something..." grid's Project/Category/Major task cells with a value the column knows about.
planner_store = kcache.load_planner_blocks()
timelog_df, CATEGORY_ORDER, CATEGORY_COLORS, _task_category, timelog_raw = kcache.load_timelog(dark=DARK)
custom_tags = ks.load_store(
    kcache.load_custom_tags, kd.CUSTOM_TAGS_PATH,
    "The timer still works; a new tag stays on its entry but isn't added to the tag list.") or {}
options = kd.tag_options(timelog_df, custom_tags, kcache.load_tools(), kcache.load_goals(),
                         CATEGORY_ORDER)

# Tags used in the tracker or the planner but not (yet) anywhere else: a stretch filed under a
# brand-new project, or a planner block tagged with one, is pickable again tomorrow without
# having to be pushed to the time log first.
TAG_FIELDS = {"project": "projects", "category": "categories", "major_task": "major_tasks",
              "tool": "tools", "special_project": "special_projects"}
for field, key in TAG_FIELDS.items():
    seen = set(entries[field].unique()) | set(planner_store[field].unique())
    extra = sorted({str(v).strip() for v in seen if str(v).strip()} - set(options[key]))
    options[key] = options[key] + extra  # appended, so the ordered category list stays ordered


def _planner_week_items(blocks, week_start):
    """Timed planner blocks overlapping the Monday-start week, one dict per BLOCK rather than
    per day touched -- kd.planner_segments' own day-split would otherwise list a midnight-
    crossing block twice, where a Google event only ever shows up once in planned_events too.
    Shaped like kcal.events_in_week's own timed dicts (title/from/to/hours) plus what the
    "Track something..." grid needs to pre-fill a planner row's tags and tell it apart from a
    calendar event: id/done/project/category/major_task/tool/special_project/description.

    `done` comes straight from `blocks`' own derived column (kd.load_planner_blocks), not
    recomputed here -- a planner block already converted to a tracked entry has to come in
    DONE, so the grid can show that and the Add button can refuse to log it twice."""
    seg = kd.planner_segments(blocks, week_start)
    if not len(seg):
        return []
    seg = seg.drop_duplicates(subset="id", keep="first")
    done_by_id = dict(zip(blocks["id"], blocks["done"]))
    items = []
    for _, row in seg.iterrows():
        start, end = pd.Timestamp(row["start"]), pd.Timestamp(row["end"])
        items.append({
            "id": row["id"], "done": bool(done_by_id.get(row["id"], False)),
            "title": kd._planner_label(row) or "(untitled)",
            "from": start, "to": end,
            "hours": max((end - start).total_seconds() / 3600, 0.0),
            "project": row["project"], "category": row["category"],
            "major_task": row["major_task"], "tool": row["tool"],
            "special_project": row["special_project"], "description": row["description"],
        })
    items.sort(key=lambda i: i["from"])
    return items


# Pinned first, finished dropped: with 23 projects in the tracker and 20 of them closed, an
# unordered list is twenty wrong answers above the three right ones. Hidden is not gone --
# every one of these dropdowns accepts a typed option, so a closed project is still reachable
# by name, and `keep` guarantees the tag a row already holds never vanishes from its own box.
stored_prefs = ks.load_store(
    kcache.load_tracker_prefs, kd.TRACKER_PREFS_PATH,
    "Pinned projects aren't listed first, and pins can't be changed until it can be read.")
PREFS = stored_prefs or {"pinned_projects": [], "hide_finished": True}
FINISHED_PROJECTS = kd.finished_projects(kcache.build_project_lookup())
# Every stored pin, even one no list offers right now (custom_tags.json unreadable, say): the pin
# control saves what it shows, so a pin left out of it would be dropped from the file.
PINNED = list(dict.fromkeys(PREFS["pinned_projects"]))


def project_options(keep=()):
    return kd.order_project_options(options["projects"], PINNED, FINISHED_PROJECTS,
                                    PREFS["hide_finished"], keep)


def pin_label(tag):
    return f"📌 {tag}" if tag in set(PINNED) else tag


def extend_palette(base_colors, names):
    """Keep every colour the rest of the dashboard already uses for these values, and give
    anything the tracker knows about but the time log doesn't a palette slot the log isn't
    using yet — so a category is the same colour here as on the Overview page, and two
    brand-new ones aren't both silently the same grey."""
    palette = kd.TL_PALETTE_DARK if DARK else kd.TL_PALETTE
    out = dict(base_colors)
    free = [c for c in palette if c not in set(out.values())] or palette
    for i, name in enumerate(sorted(n for n in names if n and n not in out)):
        out[name] = free[i % len(free)]
    return out


# Projects are coloured from their ALL-TIME hours, not this week's, for the same reason every
# other chart here does it that way: a project that keeps its colour week to week is one you
# can recognise, and a palette rebuilt per week repaints the survivors every time.
_project_hours = pd.concat([
    timelog_df[["Project", "Hours (exact)"]].rename(columns={"Project": "_n", "Hours (exact)": "_h"}),
    entries[["project", "hours"]].rename(columns={"project": "_n", "hours": "_h"}),
], ignore_index=True)
_project_hours["_n"] = _project_hours["_n"].fillna("").astype(str).str.strip()
_, PROJECT_COLORS = kd.build_category_palette(
    _project_hours[_project_hours["_n"] != ""], category_col="_n", value_col="_h", dark=DARK)
CATEGORY_COLORS = extend_palette(CATEGORY_COLORS, set(entries["category"]))
OTHER_COLORS = {
    "major_task": extend_palette({}, set(entries["major_task"])),
    "tool": extend_palette({}, set(entries["tool"])),
    "special_project": extend_palette({}, set(entries["special_project"])),
    "description": extend_palette({}, set(entries["description"])),
}


def colors_for(field):
    if field == "category":
        return CATEGORY_COLORS
    if field == "project":
        return PROJECT_COLORS
    return OTHER_COLORS.get(field, {})


def tag_cells(series):
    """A tracker text column -> the one-item lists a MultiselectColumn cell wants."""
    return pd.Series([kd.tag_to_cell(v) for v in series], index=series.index, dtype=object)


def remember_tags(frame, cols=TAG_FIELDS):
    """Persist any tag typed into the tracker to custom_tags.json, so it stays in the
    dropdowns here AND in the Week editor even before a row in the time log uses it.
    Failing to record one is never worth losing a save that already succeeded."""
    fresh = {key: sorted({str(v).strip() for v in frame[field]
                          if str(v).strip() and str(v).strip() not in set(options[key])})
             for field, key in cols.items()}
    if not any(fresh.values()):
        return []
    try:
        return kd.add_custom_tags(**fresh)
    except OSError:
        return []


# ============================================================================================
# THE TIMER
# ============================================================================================
running = kd.running_entry(entries)


def _clear_finished_timers(running_start):
    """Forget running_clock's per-timer keys for every timer but the one still running.
    Swept here rather than at each button, so a timer finished any way at all is covered."""
    keep = {f"tt_away_latch_{running_start}", f"tt_chart_minute_{running_start}"}
    for key in [k for k in st.session_state
                if k.startswith(("tt_away_latch_", "tt_chart_minute_")) and k not in keep]:
        st.session_state.pop(key, None)


_clear_finished_timers(running["start"] if running is not None else None)


def _hms(seconds):
    """h:mm:ss. Shared by the live clock and the paused card, so a pause shows exactly the
    reading the clock had at the moment it stopped rather than a differently-formatted one."""
    seconds = max(int(seconds), 0)
    h, rem = divmod(seconds, 3600)
    m, s = divmod(rem, 60)
    return f"{h}:{m:02d}:{s:02d}"


@st.fragment(run_every="1s")
def running_clock(started_iso, idle_minutes=None):
    """The elapsed-time readout, in a fragment so it ticks once a second without rerunning
    the whole page (and without touching a file). Every button lives outside it — a control
    inside a fragment that reruns every second is a control you can lose a click on.

    Also ticks the OS idle clock right here, live. The away-time panel only ever appears
    once you're back and only if a stretch was long enough to flag -- which from where
    you're sitting looks identical to "the detector isn't running". Watching this number
    climb while you're away is the proof it is."""
    started = kd.parse_stamp(started_iso)
    seconds = (pd.Timestamp.now() - started).total_seconds()
    st.html('<div class="tt-live">running</div>'
            f'<div class="tt-clock">{_hms(seconds)}</div>')

    idle_seconds = ka.os_idle_seconds()
    if idle_seconds is not None and idle_minutes is not None:
        im, isec = divmod(int(idle_seconds), 60)
        flagged = idle_seconds >= idle_minutes * 60
        label = "away" if flagged else "watching"
        cls = "tt-idle-flag" if flagged else "tt-idle"
        st.html(f'<div class="{cls}">{label} · idle {im}:{isec:02d}</div>')

        # Fire a full-app rerun on the RETURN edge (flagged -> not flagged), not the departure
        # edge -- the page's own caption promises "you are asked when you come back, not
        # interrupted while you're away", and by the time you're back ka.away_periods already
        # has the open idle span to report (the watcher keeps extending it on every poll). The
        # latch is keyed to this entry's own start time so it can't fire from a stale flag left
        # over by a previous, already-finished timer. st.rerun() inside a fragment defaults to
        # scope="fragment", which would just rerun this clock and never surface the away panel
        # -- scope="app" is required. Without the latch this would fire every second for the
        # whole away window instead of once on return.
        latch_key = f"tt_away_latch_{started_iso}"
        if flagged:
            st.session_state[latch_key] = True
        elif st.session_state.pop(latch_key, False):
            st.rerun(scope="app")

    # Advances the calendar's frozen `now` snapshot (see the chart-id comment above the
    # calendar tab) once a minute while this timer runs, so a running block's drawn height
    # keeps growing without anyone having to leave and return to the page. Minute-boundary,
    # not every second: a chart that changes under the user's cursor makes a click resolve
    # against a figure that no longer exists (same hazard the snapshot itself exists to avoid),
    # and a warm page run costs real time -- one change a minute carries the same exposure a
    # week change already does, where one a second would make clicking unusable. Keyed to this
    # entry's own start time, same as the away latch above, so a stale value from a since-
    # finished timer can't misfire a chart that no longer belongs to it. The first tick only
    # seeds the stored minute (tt_chart_now is already current from the rerun that started this
    # timer) -- only a LATER tick landing in a new minute actually refreshes and reruns.
    minute_key = f"tt_chart_minute_{started_iso}"
    current_minute = pd.Timestamp.now().floor("min")
    last_minute = st.session_state.get(minute_key)
    if last_minute is None:
        st.session_state[minute_key] = current_minute
    elif current_minute != last_minute:
        st.session_state[minute_key] = current_minute
        st.session_state["tt_chart_now"] = pd.Timestamp.now().floor("s")
        st.rerun(scope="app")


def save_entries(frame, success, remember=True, warnings=(), then=None):
    """Write the tracker store and rerun, or explain why it couldn't be written. `warnings`
    are shown after the rerun, next to `success`; drawn before it they would vanish.
    `then` is called only once the write has landed: anything that forgets what was typed or
    ticked goes there, so a locked file leaves it all in place to try again."""
    try:
        kd.save_time_entries(frame)
    except PermissionError:
        st.error("Couldn't save — time_entries.csv is open in Excel or another program. "
                 "Close it and try again.")
        return False
    if then is not None:
        then()
    if remember:
        remember_tags(frame)
    st.session_state["tt_flash"] = success
    st.session_state["tt_flash_warnings"] = list(warnings)
    # A save is exactly the kind of action the calendar's frozen `now` snapshot (see the
    # chart-id comment above the calendar tab) should move for -- it's never the rerun a
    # chart click itself causes.
    st.session_state["tt_chart_now"] = pd.Timestamp.now().floor("s")
    st.rerun()


def _grid_rev(grid):
    """How many times `grid` has been saved, for the end of its st.data_editor key.

    Popping the key does not reliably clear a saved grid: the browser can keep a tick or a
    refused cell on screen while the key is the same, and send it back on the next click
    (which added a meeting twice). A new key gives a fresh grid, so a save calls _renew_grid."""
    return st.session_state.get(f"tt_rev_{grid}", 0)


def _renew_grid(grid):
    st.session_state[f"tt_rev_{grid}"] = _grid_rev(grid) + 1


def _clear_paused():
    """Forget the pause suggestion AND the clock reading drawn beside it -- they are written
    together and are meaningless apart, so every path that drops one drops both."""
    st.session_state.pop("tt_paused", None)
    st.session_state.pop("tt_paused_clock", None)


def _clear_selection():
    """Forget the clicked block AND every widget the panel built for it.

    The widgets have to go too: a keyed widget's stored value beats the `value=` it is given
    on the next run, so leaving them behind means reopening a block you have since saved
    shows the values you typed last time rather than the ones on disk."""
    st.session_state.pop("tt_selected", None)
    # Written beside tt_selected wherever a click is captured, so it goes with it. The pop at
    # the panel's own call site consumes it on every run it could have been set on, but
    # leaving half of a pair behind is how a stale one-shot eventually finds a way to fire.
    st.session_state.pop("tt_scroll_pending", None)
    for key in [k for k in st.session_state
                if k.startswith(("tt_sel_", "tt_nudge_"))]:
        st.session_state.pop(key, None)


def _seed(widget_key, **default):
    """The `index=`/`value=` to hand a widget whose own stored value may have been culled.

    Streamlit warns when a widget is given BOTH a default and a value held in session_state
    under its key, so the default is passed only on the runs where that value is missing --
    which are exactly the runs it exists for. On every other run the stored value stands,
    which is what keeps a live pick winning over a remembered one."""
    return {} if widget_key in st.session_state else default


def _seed_clearable(widget_key, value, choices):
    """Seed a selectbox's own session-state value, once, so it can be given `index=None`
    unconditionally -- the only way `st.selectbox` offers its "x" clear affordance, same as
    `value=None` is the only way `st.date_input` does (see date_or_none/_clearable_date,
    2026-12-07). Passing a real `index=` hides the clear button for good, even once a value
    is already sitting in session_state under this key -- confirmed by rendering, not assumed:
    the affordance is gated on what this CALL passes, not on what state already holds.

    A stored value absent from `choices` (blank, or a tag no longer offered) is left unseeded
    -- the field opens empty/placeholder, same as the old conditional `index=` already gave."""
    if widget_key not in st.session_state and value in choices:
        st.session_state[widget_key] = value


def _refill_if_changed(widget_key, stored, shown):
    """Refill a block-panel widget when the entry changed underneath it (Stop, Pause, an away
    cut, a save in the week table). The widget keeps what it was first filled with, so Save
    would write that old value back. Only fields that changed are refilled, so an edit being
    typed in another box survives. Call it before the widget is built."""
    seen_key = f"tt_sel_seen_{widget_key}"  # tt_sel_: dropped by _clear_selection
    if st.session_state.get(seen_key, stored) != stored:
        st.session_state[widget_key] = shown
    st.session_state[seen_key] = stored


def _follow_timer(started_at):
    """Point the calendar at the week -- and, in Day view, the day -- a timer just started in.
    The block panel's "Add as new entry" uses it too, so a backdated entry comes into view.

    The WEEK always follows the timer, in both Week and Day view: a timer started while
    browsing an old week used to leave the calendar parked there, with the running timer
    nowhere on screen. The VIEW MODE itself still never changes on its own -- Week stays
    Week, Day stays Day -- only the day within it follows in Day view, since the day is
    already on screen in Week view and flipping modes was never asked for.

    Reads "tt_cal_view" directly -- the Show radio's own widget key, kept alive across a page
    switch by its `persist_state="session"` -- rather than a separate memory key: with that in
    place the widget's own state is never culled, so there is nothing a shadow copy would see
    that this doesn't.

    The week itself has to travel through a plain key rather than being written here: the
    date widget that holds it can only be assigned before it is instantiated, and one of the
    three places a timer starts (the block panel's "Start a new timer like this") runs well
    after that point in the script. THE WEEK NAV applies it at the top of the next run --
    which always comes, since every caller pairs this with save_entries, and that reruns."""
    started_at = pd.Timestamp(started_at)
    st.session_state["tt_jump_to"] = started_at.normalize().date()
    if st.session_state.get("tt_cal_view") == "Day":
        st.session_state["tt_jump_day"] = int(started_at.weekday())


def _scroll_to_block_editor(token):
    """One-shot scroll to the block edit panel, fired only when `token` is non-empty.

    The panel is rendered below the week calendar (render_block_editor, its container keyed
    "tt_block_editor" so Streamlit emits a `.st-key-tt_block_editor` class to target), and the
    chart's plot area can run up to 1400px tall -- a click used to leave the panel off-screen,
    with nothing to suggest scrolling down past the three sections still below it.

    `st.html` content is not iframed, so this script runs directly in the app's own document
    (no `window.parent` hack needed). scrollIntoView, not window.scrollTo: Streamlit's main
    area scrolls inside its own container, not the window, and scrollIntoView finds whichever
    ancestor actually scrolls.

    The call site must call this only once per NEW selection (see the `tt_scroll_pending`
    one-shot token set where a click is captured) -- rendering it on every rerun would yank
    the page back down to the panel on an unrelated edit, like typing in its Description box.
    `token` is embedded in the emitted markup so two consecutive calls differ in content;
    Streamlit reuses a DOM node for identical content across reruns, and an unchanged node
    would not re-run its <script> on a second click of the same block."""
    # json.dumps, not html.escape: the value lands inside a JS string literal, and HTML
    # entities are not decoded inside a <script> block, so html.escape would be both the
    # wrong escaper and no protection. json.dumps emits its own quotes.
    tok = json.dumps(str(token))
    st.html(f"""
    <script>
    (function() {{
        // one-shot scroll token: {html.escape(str(token))}
        window.__ttScrollFired = {tok};
        var panel = document.querySelector(".st-key-tt_block_editor");
        if (panel) {{
            panel.scrollIntoView({{behavior: "smooth", block: "start"}});
        }}
    }})();
    </script>
    """, unsafe_allow_javascript=True)


# An End before the Start means "past midnight" only up to this length; longer than that it is
# far likelier a typo. (Real entries top out under 3 hours.)
MAX_OVERNIGHT_HOURS = 12


def _entry_span(date, start_t, end_t, stored=None):
    """(start, end, too_long) for one Date and two clock times. An End at or before the Start
    is read as the next day; `too_long` says that made it longer than MAX_OVERNIGHT_HOURS.

    `stored` is the (start, end) of the entry being edited. One Date can't say that an entry
    ends days later, so while its End reads the same, the stored distance in days is kept if
    the Start's time is unchanged too, or if the entry is longer than a day. Typing a new End
    is how a timer left running gets corrected, so that is read from the Date like any other."""
    start, end = pd.Timestamp.combine(date, start_t), pd.Timestamp.combine(date, end_t)
    if stored is not None:
        was_start, was_end = stored
        if end_t == was_end.time() and (start_t == was_start.time()
                                        or was_end - was_start > pd.Timedelta(1, "D")):
            return start, end + (was_end.normalize() - was_start.normalize()), False
    if end > start:
        return start, end, False
    end += pd.Timedelta(1, "D")
    return start, end, end - start > pd.Timedelta(MAX_OVERNIGHT_HOURS, "h")


# tt_selected when the panel is open with no block behind it. No calendar bar reports the kind
# "new", so nothing on the chart is ringed, and any block clicked replaces it.
NEW_BLOCK = ("new", "new")

_CLOCK_WITH_SEP = re.compile(r"^(\d{1,2})[:.](\d{2})\s*([ap]m?)?$", re.IGNORECASE)
_CLOCK_BARE = re.compile(r"^(\d{3,4})\s*([ap]m?)?$", re.IGNORECASE)


def _parse_clock(text):
    """Read a typed clock reading into a datetime.time, or None if it can't be read.

    Accepts, case-insensitively: 24-hour "H:MM"/"HH:MM" ("14:37"), the same with "." instead
    of ":" ("14.37"), bare digits "HMM"/"HHMM" ("1437"), and any of those with a trailing
    am/pm marker read as 12-hour ("2:37 PM", "2:37pm"). Nothing else is guessed at -- an
    unreadable string returns None rather than a best-effort time, so the caller can refuse
    to save instead of writing something the user didn't type."""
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
    """The text a clock box shows for a datetime.time -- always plain 24-hour HH:MM."""
    return value.strftime("%H:%M")


def _keep_seconds(typed, stored):
    """`stored` (seconds and all) while a clock box still reads its hour and minute, else
    `typed`. The box only shows HH:MM, so saving its text back would zero the seconds."""
    return stored if (typed.hour, typed.minute) == (stored.hour, stored.minute) else typed


def _nudge(time_key, date_key, minutes):
    """Move one end of the block by `minutes`, writing straight to the time box's own state.

    Runs as a button's `on_click`, which is the only moment Streamlit allows this: a widget's
    key can be written BEFORE the widget is built, never after, and the nudge buttons are
    drawn below the boxes they move. A callback runs ahead of the whole next pass, so it both
    sees what is currently typed and is allowed to change it. Keeping the value in a shadow
    variable instead -- the obvious first try -- gets quietly ignored, because a keyed widget
    reports what ITS state holds and Save would read the untouched original.

    The box holds free-typed text now, not a datetime.time, so an unreadable reading is
    refused the same way Save refuses one -- flagged, left untouched, no guess at what was
    meant. Refuses to cross midnight too: the panel has one date box serving both ends, so
    moving the day to follow one of them would drag the other with it."""
    current_text, day = st.session_state.get(time_key), st.session_state.get(date_key)
    current = _parse_clock(current_text)
    if current is None or day is None:
        st.session_state["tt_nudge_badinput"] = True
        return
    moved = pd.Timestamp.combine(day, current) + pd.Timedelta(minutes, "m")
    if moved.date() != day:
        st.session_state["tt_nudge_blocked"] = True
        return
    st.session_state[time_key] = _format_clock(moved.time())


def _open_new_block():
    """Open the panel empty. An on_click callback, so the chart drawn on this run has already
    dropped the ring round whichever block was open before."""
    _clear_selection()
    st.session_state["tt_selected"] = NEW_BLOCK
    st.session_state["tt_scroll_pending"] = NEW_BLOCK


def render_block_editor(selected):
    """The panel under the calendar for whichever block was last clicked, or NEW_BLOCK for one
    typed from nothing (Add and start only: there is nothing yet to save over or delete).

    Only a tracked block can be clicked at all -- the grey calendar wash is drawn as layout
    shapes, which carry no click (see kpi_charts._add_planned_layer) -- so this only ever
    opens a tracked stretch: times, tags, description, with ±15-minute nudges on each end,
    which is what dragging an edge would have been for. Turning a calendar event or a planned
    block into tracked time lives in the "Track something from the calendar or your plan"
    table further down the page.

    The block is looked up by NAME, never by position -- a tracked stretch by its entry id.
    An id that isn't in the week any more means the selection is stale, which closes the panel
    rather than opening it on whatever happens to be there instead."""
    _kind, ident = selected
    if not isinstance(ident, str) or not ident:
        # A selection left in session_state by an older build of this page (it used to hold a
        # position in the event list, an int). Nothing can be resolved from it, and guessing
        # is exactly the failure this lookup-by-name exists to prevent.
        _clear_selection()
        return

    blank = tuple(selected) == NEW_BLOCK
    if blank:
        row = dict.fromkeys(kd.TIME_ENTRY_COLS, "")
        running_now, start, end = False, None, None
        # A day the calendar is showing: the one in Day view, else today if it is in this week.
        default_day = week_start + pd.Timedelta(
            view_days[0] if len(view_days) == 1
            else NOW.weekday() if week_start == kd.week_start_of(NOW) else 0, "D")
    else:
        # --- a tracked stretch ----------------------------------------------------------------
        match = entries[entries["id"] == ident]
        if match.empty:
            _clear_selection()
            return
        row = match.iloc[0]
        running_now = bool(row["running"])

        start = pd.Timestamp(row["start_dt"])
        end = pd.Timestamp(row["end_dt"] if pd.notna(row["end_dt"]) else NOW)
        default_day = start

    with st.container(border=True, key="tt_block_editor"):
        head, close = st.columns([6, 1])
        if blank:
            head.markdown("#### ➕ New entry")
            head.caption("For time you didn't track. Clicking a block on the calendar replaces "
                         "these boxes with that block's, and what you typed here is dropped.")
        else:
            head.markdown(f"#### ✏️ {html.escape(str(row['description']).strip() or '(no description)')}")
            head.caption(f"{start:%A %d %B} · {kd.format_hm(max((end - start).total_seconds() / 3600, 0))}"
                         + (" · still running" if running_now else ""))
        if close.button("", icon=":material/close:", key=f"tt_sel_close_{ident}", help="Close this panel"):
            _clear_selection()
            st.rerun()

        if running_now:
            st.caption("This timer is still going, so only its start can be moved — stop it "
                       "first to set an end.")

        d1, d2, d3 = st.columns([1.4, 1, 1])
        date_key = f"tt_sel_date_{ident}"
        start_key, end_key = f"tt_sel_start_{ident}", f"tt_sel_end_{ident}"
        clock_help = "Type a time — 14:37, 1437, 14.37, or 2:37 PM all work."
        start_text = "" if blank else _format_clock(start.time())
        end_text = "" if blank else _format_clock(end.time())
        if not blank:
            _refill_if_changed(date_key, start.date(), start.date())
            _refill_if_changed(start_key, row["start"], start_text)
            _refill_if_changed(end_key, row["end"], end_text)
        new_date = d1.date_input("Date", format="DD/MM/YYYY", key=date_key,
                                 **_seed(date_key, value=default_day.date()))
        new_start_text = d2.text_input("Start", key=start_key, help=clock_help,
                                       **_seed(start_key, value=start_text))
        new_end_text = d3.text_input("End", key=end_key, disabled=running_now, help=clock_help,
                                     **_seed(end_key, value=end_text))

        # Drawn after the inputs so a nudge (and Save) build on what is typed in them right
        # now. A box that can't be read as a time parses to None rather than a guess, so the
        # caption below can flag it and Save can refuse to write it, instead of either one
        # silently making something up.
        parsed_start = _parse_clock(new_start_text)
        parsed_end = end.time() if running_now else _parse_clock(new_end_text)
        # A box nobody has typed in yet is not an error.
        if parsed_start is None and (new_start_text or not blank):
            d2.caption("⚠️ Not a time — try 14:37, 1437, or 2:37 PM.")
        if not running_now and parsed_end is None and (new_end_text or not blank):
            d3.caption("⚠️ Not a time — try 14:37, 1437, or 2:37 PM.")

        typed_start, typed_end, too_long = None, None, False
        if parsed_start is not None and parsed_end is not None:
            typed_start, typed_end, too_long = (
                _entry_span(new_date, parsed_start, parsed_end) if blank else
                _entry_span(new_date, _keep_seconds(parsed_start, start.time()),
                            _keep_seconds(parsed_end, end.time()), stored=(start, end)))

        n1, n2, n3, n4, n5 = st.columns([1, 1, 1, 1, 3])
        for col, label, which, delta, off in (
            (n1, "Start −15", "start", -15, False), (n2, "Start +15", "start", 15, False),
            (n3, "End −15", "end", -15, running_now), (n4, "End +15", "end", 15, running_now),
        ):
            col.button(label, key=f"tt_nudge_{which}{delta}_{ident}", disabled=off,
                       on_click=_nudge, args=(f"tt_sel_{which}_{ident}", date_key, delta))
        if st.session_state.pop("tt_nudge_blocked", False):
            n5.caption("⚠️ That would cross midnight — type the time in instead.")
        if st.session_state.pop("tt_nudge_badinput", False):
            n5.caption("⚠️ Couldn't read that time to nudge it — fix it above first.")

        g1, g2, g3 = st.columns(3)
        project_choices = project_options(keep=[row["project"]])
        project_key = f"tt_sel_e_project_{ident}"
        _refill_if_changed(project_key, row["project"], row["project"] or None)
        _seed_clearable(project_key, row["project"], project_choices)
        sel_project = g1.selectbox(
            "Project", project_choices, key=project_key, accept_new_options=True,
            index=None, format_func=pin_label, placeholder="pick or type")
        category_key = f"tt_sel_e_category_{ident}"
        _refill_if_changed(category_key, row["category"], row["category"] or None)
        _seed_clearable(category_key, row["category"], options["categories"])
        sel_category = g2.selectbox(
            "Category", options["categories"], key=category_key, accept_new_options=True,
            index=None, placeholder="pick or type")
        task_key = f"tt_sel_e_task_{ident}"
        _refill_if_changed(task_key, row["major_task"], row["major_task"] or None)
        _seed_clearable(task_key, row["major_task"], options["major_tasks"])
        sel_task = g3.selectbox(
            "Major task", options["major_tasks"], key=task_key, accept_new_options=True,
            index=None, placeholder="pick or type")

        h1, h2 = st.columns(2)
        tool_key = f"tt_sel_e_tool_{ident}"
        _refill_if_changed(tool_key, row["tool"], row["tool"] or None)
        _seed_clearable(tool_key, row["tool"], options["tools"])
        sel_tool = h1.selectbox(
            "Tool/AI name", options["tools"], key=tool_key, accept_new_options=True,
            index=None, placeholder="optional")
        special_key = f"tt_sel_e_special_{ident}"
        _refill_if_changed(special_key, row["special_project"], row["special_project"] or None)
        _seed_clearable(special_key, row["special_project"], options["special_projects"])
        sel_special = h2.selectbox(
            "Special project", options["special_projects"], key=special_key,
            accept_new_options=True, index=None, placeholder="optional")

        desc_key = f"tt_sel_e_desc_{ident}"
        _refill_if_changed(desc_key, row["description"], str(row["description"]))
        sel_desc = st.text_input("Description", key=desc_key,
                                 **_seed(desc_key, value=str(row["description"])))

        actions = st.container(horizontal=True)
        if not blank and actions.button("💾 Save", key=f"tt_sel_save_{ident}", type="primary"):
            if typed_start is None or typed_end is None:
                # Caught again here, not just above -- the caption only shows on this same
                # run, so a stale click (e.g. a double-click queued before a rerun) can't
                # slip an unreadable time through. Selection is left open and nothing is
                # written, so the saved value on disk is untouched.
                st.error("Fix the Start/End time above before saving — nothing was written.")
            elif too_long and not running_now:
                st.error(f"That End is before the Start, which would make an entry longer than "
                         f"{MAX_OVERNIGHT_HOURS} hours — nothing was written.")
            else:
                updated = kd.delete_entries(entries, [ident])
                updated = kd.add_entry(
                    updated, typed_start,
                    typed_end if not running_now else typed_start + pd.Timedelta(1, "m"),
                    # Notes has no input here any more -- carry the row's own stored note
                    # through unchanged, rather than letting an unrelated edit blank it.
                    id=ident, description=sel_desc, notes=row["notes"], project=sel_project,
                    category=sel_category, major_task=sel_task, tool=sel_tool,
                    special_project=sel_special)
                if running_now:
                    updated.loc[updated["id"] == ident, "end"] = ""  # reopened: still running
                save_entries(updated, "Block updated.", then=_clear_selection)
        # For work that was never timed: the boxes above say when, this block says what. It
        # only ever appends, so the clicked block keeps its own times and tags.
        if actions.button("➕ Add entry" if blank else "➕ Add as new entry",
                          key=f"tt_sel_add_{ident}", disabled=running_now,
                          type="primary" if blank else "secondary",
                          help=None if blank else
                          "For time you forgot to track: change the date or times above, "
                          "then add them as a second entry. This block stays as it is."):
            if typed_start is None or typed_end is None:
                st.error("Type a Start and an End time above before adding — nothing was written."
                         if blank else
                         "Fix the Start/End time above before adding — nothing was written.")
            elif (typed_start, typed_end) == (start, end):
                st.error("Change the date or the times first — as they are, this would only "
                         "duplicate the block. Nothing was written.")
            elif (typed_end.date() > new_date  # the End was read as next day
                    and typed_end - typed_start > pd.Timedelta(MAX_OVERNIGHT_HOURS, "h")):
                st.error(f"That End is before the Start, which would make an entry longer than "
                         f"{MAX_OVERNIGHT_HOURS} hours — nothing was written.")
            else:
                updated = kd.add_entry(
                    entries, typed_start, typed_end, description=sel_desc, project=sel_project,
                    category=sel_category, major_task=sel_task, tool=sel_tool,
                    special_project=sel_special)

                def added():
                    _clear_selection()
                    _follow_timer(typed_start)

                save_entries(updated, f"Added a new entry on {typed_start:%A %d %B}, "
                                      f"{typed_start:%H:%M}–{typed_end:%H:%M}.", then=added)
        if actions.button("⏵ Start a new timer like this", key=f"tt_sel_again_{ident}",
                          help="These tags and description, starting now — the date and times "
                               "above aren't used." if blank else
                               "Same tags and description, starting now.",
                          disabled=running_now):
            started_at = pd.Timestamp.now().floor("s")

            def timer_started():
                _clear_selection()
                _clear_paused()
                _follow_timer(started_at)

            save_entries(
                kd.start_entry(entries, started_at, description=sel_desc,
                               project=sel_project, category=sel_category, major_task=sel_task,
                               tool=sel_tool, special_project=sel_special),
                "Timer started." if blank else "Timer started from that block.",
                then=timer_started)
        if blank:
            return
        span = (f"started {start:%H:%M}, still running" if running_now
                else f"{start:%H:%M}–{end:%H:%M}")
        # The slot's tt_sel_ prefix is what makes _clear_selection drop the question when the
        # panel closes or moves to another block.
        if ks.confirm_delete(actions.button("🗑 Delete", key=f"tt_sel_delete_{ident}"),
                             "tt_sel_ask", ident,
                             f"Delete this entry ({start:%A %d %B}, {span})?"):
            save_entries(kd.delete_entries(entries, [ident]), "Block deleted.", remember=False,
                         then=_clear_selection)


flash = st.session_state.pop("tt_flash", None)
if flash:
    st.success(flash)
for warning in st.session_state.pop("tt_flash_warnings", []):
    st.warning(warning, icon="⚠️")

unreadable = kd.unreadable_time_entries()
if len(unreadable):
    st.warning(
        "These rows are not shown or counted anywhere. They stay in the file as they are: "
        "correct their start in Data/time_entries.csv, for example 2026-03-01T09:00:00.",
        title=f"Start time can't be read in {len(unreadable)} "
              f"row{'s' if len(unreadable) > 1 else ''} of the time log",
        icon=":material/warning:",
    )
    st.dataframe(
        unreadable[["start", "end", "description", "project", "id"]], hide_index=True,
        width="stretch", alt="The time log rows whose start time can't be read.",
    )


# --- "were you actually here?" ----------------------------------------------------------
# One watcher per Streamlit server process, which is exactly what st.cache_resource is for.
# It polls the OS idle clock in a daemon thread for as long as the app is up -- including
# while another page is open, which is the whole point: the timer runs while you work, not
# while you look at this page.
@st.cache_resource(show_spinner=False)
def activity_watcher():
    watcher = ka.ActivityWatcher()
    watcher.start()
    return watcher


watcher = activity_watcher()
activity_snapshot = watcher.snapshot()
away = []
if running is not None and activity_snapshot is not None:
    away = ka.away_periods(kd.parse_stamp(running["start"]).to_pydatetime(), NOW.to_pydatetime(),
                           state=activity_snapshot, watcher_started=watcher.started_at)
idle_minutes = (activity_snapshot.get("idle_minutes", ka.DEFAULT_IDLE_MINUTES)
                if activity_snapshot else ka.DEFAULT_IDLE_MINUTES)

if away:
    run_start = kd.parse_stamp(running["start"]).to_pydatetime()
    with st.container(border=True):
        st.markdown("#### ⏸ You were away while this timer ran")
        st.caption("Tick what shouldn't count as work. Cutting a stretch out of the middle "
                   "splits the entry in two — the work before it and the work after — since "
                   "there's nowhere in one entry to record a hole.")
        away_rows = pd.DataFrame([{
            # Idle is ticked by default: it is what you asked to be asked about. A window
            # nobody was watching is only ticked when it is long enough to be suspicious --
            # restarting the dashboard mid-morning leaves a short one that IS work.
            "Cut": p["kind"] == "idle" or p["minutes"] >= 15,
            "What happened": ("no keyboard or mouse" if p["kind"] == "idle"
                              else "the tracker wasn't running"),
            "From": p["from"].strftime("%a %H:%M"), "To": p["to"].strftime("%a %H:%M"),
            "How long": kd.format_hm(p["minutes"] / 60),
        } for p in away])
        # `away` is recomputed from the live clock (NOW) on every rerun, so an in-progress span's
        # `to` keeps extending under a constant key, and ka.away_periods' own merge can
        # reshape the row set outright if the idle-minutes threshold changes mid-session (the
        # "⚙ Away detection" setting below reruns on every edit). st.data_editor tracks edits by
        # row POSITION, so a reshape between a "Cut" tick and one of the three buttons below
        # would silently misattribute the tick to the wrong period. Periods carry no id, so the
        # signature is built from each one's own kind/from/to instead -- same fix as
        # kpi_gains_editor.py's row-identity keys and the three editors above.
        #
        # Truncated to the minute (not microsecond-precise): an OPEN period's `to` is NOW
        # itself, which advances a little on every rerun -- including the very rerun a "Cut"
        # tick triggers -- so full precision changed the signature (and so the key) on the
        # one rerun the tick most needed to survive, losing it before it was ever read back.
        # A real reshape (different period count/order/kind, or crossing into a new minute)
        # still changes the signature, which is all this key needs to catch.
        away_sig = "-".join(
            f"{p['kind']}:{p['from'].replace(second=0, microsecond=0).isoformat()}:"
            f"{p['to'].replace(second=0, microsecond=0).isoformat()}"
            for p in away
        )
        away_key = f"tt_away_{away_sig}"
        picked_rows = st.data_editor(
            away_rows, hide_index=True, width="stretch", num_rows="fixed", key=away_key,
            disabled=["What happened", "From", "To", "How long"],
            column_config={"Cut": st.column_config.CheckboxColumn(
                "Cut", default=False, width="small", help="Tick to take this time off the entry.")},
        )
        picked = [p for p, cut in zip(away, picked_rows["Cut"]) if bool(cut)]
        stretches = ka.active_stretches(run_start, NOW.to_pydatetime(), picked)
        kept = sum((b - a).total_seconds() for a, b in stretches) / 3600
        total = (NOW.to_pydatetime() - run_start).total_seconds() / 3600

        if not picked:
            st.caption(f"Nothing ticked — the entry stays at {kd.format_hm(total)}.")
        elif not stretches:
            st.caption(f"Everything ticked — all {kd.format_hm(total)} goes, and the entry "
                       "with it.")
        else:
            st.caption(f"**{kd.format_hm(kept)}** of {kd.format_hm(total)} would be kept, as "
                       f"{len(stretches)} entr{'y' if len(stretches) == 1 else 'ies'}.")

        def away_settled():
            ka.acknowledge(NOW.to_pydatetime())
            st.session_state.pop(away_key, None)

        a1, a2, a3, _ = st.columns([1.5, 1.3, 1.2, 2])
        if a1.button("✂ Cut it, keep tracking", key="tt_away_cut_go", type="primary",
                     disabled=not picked,
                     help="The timer carries on from the moment you came back."):
            save_entries(kd.split_entry(entries, running["id"], stretches, keep_running=True),
                         f"Away time cut — {kd.format_hm(kept)} kept, still tracking.",
                         then=away_settled)
        if a2.button("✂ Cut it and stop", key="tt_away_cut_stop", disabled=not picked):
            save_entries(kd.split_entry(entries, running["id"], stretches, keep_running=False),
                         f"Away time cut — {kd.format_hm(kept)} kept, timer stopped.",
                         then=away_settled)
        if a3.button("✓ Keep it all", key="tt_away_keep"):
            away_settled()
            st.session_state["tt_flash"] = "Kept as tracked."
            st.rerun()

# One bordered card per state rather than one box around all of them: a paused stretch
# gets a card shaped exactly like the running one (see below), and the blank "start
# something else" form is a separate box under it instead of sharing its border.
if running is not None:
    with st.container(border=True):
        c_desc, c_clock, c_stop = st.columns([3.2, 1.3, 1.5], vertical_alignment="center")
        filed = " · ".join(v for v in (running["project"], running["category"],
                                       running["major_task"]) if str(v).strip())
        started = kd.parse_stamp(running["start"])
        c_desc.html(
            f"<strong>{html.escape(str(running['description']).strip() or '(no description)')}</strong><br>"
            f'<span class="tt-filed">{html.escape(filed or "not filed yet")} · '
            f'started {started.strftime("%H:%M")}</span>')
        with c_clock:
            running_clock(running["start"], idle_minutes)
        with c_stop:
            if st.button("⏸ Pause", key="tt_pause", width="stretch",
                         help="Stop now and remember these tags, so you can pick it back up "
                              "with one click."):
                paused_fields = {k: str(running[k] or "").strip() for k in
                                 ("description", "project", "category", "major_task",
                                  "tool", "special_project")}
                # The same instant is written to the entry and read by the paused card's
                # clock, so the number on screen is the one that actually went to disk.
                stopped_at = pd.Timestamp.now().floor("s")
                stopped = kd.stop_entry(entries, stopped_at)
                elapsed = max((stopped_at - started).total_seconds(), 0)

                def paused_now():
                    st.session_state["tt_paused"] = paused_fields
                    st.session_state["tt_paused_clock"] = {"seconds": elapsed, "at": stopped_at}

                save_entries(stopped, f"Paused — {kd.format_hm(elapsed / 3600)} logged.",
                             then=paused_now)
            if st.button("⏹ Stop", type="primary", key="tt_stop", width="stretch"):
                stopped_at = pd.Timestamp.now().floor("s")
                stopped = kd.stop_entry(entries, stopped_at)
                elapsed = max((stopped_at - started).total_seconds(), 0) / 3600
                save_entries(stopped, f"Stopped — {kd.format_hm(elapsed)} logged.")
            discard = st.button("🗑 Discard", key="tt_discard", width="stretch",
                                help="Delete this running entry without recording it.")
        if ks.confirm_delete(discard, "tt_ask_discard", running["id"],
                             f"Discard the running entry (started {started:%H:%M})? None of its "
                             "time will be recorded.", yes="Yes, discard"):
            save_entries(kd.delete_entries(entries, [running["id"]]),
                         "Running entry discarded.", remember=False)
else:
    paused = st.session_state.get("tt_paused")
    if paused:
        # The running card's own shape, stopped: the same three columns, the same
        # description-and-tags line, the clock frozen at what it read when Pause was
        # pressed, and ▶ Resume sitting exactly where ⏸ Pause was. A pause is still the
        # same piece of work, so it should still look like one -- the blank form below is
        # for starting something ELSE, which is a different thing and now a different box.
        with st.container(border=True):
            p_desc, p_clock, p_resume = st.columns([3.2, 1.3, 1.5],
                                                   vertical_alignment="center")
            filed = " · ".join(v for v in (paused.get("project"), paused.get("category"),
                                           paused.get("major_task")) if str(v).strip())
            clock = st.session_state.get("tt_paused_clock")
            p_desc.html(
                f"<strong>{html.escape(str(paused.get('description') or '').strip() or '(no description)')}</strong><br>"
                f'<span class="tt-filed">{html.escape(filed or "not filed yet")}'
                + (f' · paused {clock["at"].strftime("%H:%M")}' if clock else "")
                + "</span>")
            with p_clock:
                # No once-a-second fragment and no idle readout: nothing is being timed,
                # so there is nothing to tick and nothing to watch for.
                if clock:
                    st.html(
                        '<div class="tt-live">paused</div>'
                        f'<div class="tt-clock tt-stopped">{_hms(clock["seconds"])}</div>')
            with p_resume:
                if st.button("▶ Resume", key="tt_resume", type="primary", width="stretch",
                             help=f"Picks back up as: {filed}" if filed
                                  else "Picks back up — it isn't filed yet."):
                    started_at = pd.Timestamp.now().floor("s")

                    def resumed():
                        _clear_paused()
                        _follow_timer(started_at)

                    save_entries(kd.start_entry(entries, started_at, **paused),
                                 "Timer resumed.", then=resumed)
                if st.button("✕ Dismiss", key="tt_resume_dismiss", width="stretch",
                             help="Drop this suggestion. The time already logged stays."):
                    _clear_paused()
                    st.rerun()

    with st.container(border=True):
        c = st.columns([3.2, 1.6, 1.5, 1.6, 1.1], vertical_alignment="bottom")
        desc = c[0].text_input("What are you working on?", key="tt_desc",
                               placeholder="e.g. rewriting the intake parser")
        project = c[1].selectbox("Project", project_options(), index=None,
                                 accept_new_options=True, key="tt_project",
                                 format_func=pin_label, placeholder="pick or type")
        category = c[2].selectbox("Category", options["categories"], index=None,
                                  accept_new_options=True, key="tt_category",
                                  placeholder="pick or type")
        task = c[3].selectbox("Major task", options["major_tasks"], index=None,
                              accept_new_options=True, key="tt_task",
                              placeholder="pick or type")
        start_clicked = c[4].button("▶ Start", type="secondary" if paused else "primary",
                                    key="tt_start", width="stretch")

        with st.expander("Optional tags — tool / AI Skill, special project"):
            e1, e2 = st.columns(2)
            tool = e1.selectbox("Tool/AI name", options["tools"], index=None,
                                accept_new_options=True, key="tt_tool",
                                placeholder="only if you're building one",
                                help="Fill this in when the stretch is time spent building a "
                                     "tool or AI Skill, so it reaches the Tools page.")
            special = e2.selectbox("Special project", options["special_projects"], index=None,
                                   accept_new_options=True, key="tt_special",
                                   placeholder="only if it's one of them",
                                   help="Fill this in when the stretch belongs to one of the "
                                        "Special Projects initiatives, so it reaches that page.")

        if start_clicked:
            started_at = pd.Timestamp.now().floor("s")

            def started_new():
                _clear_paused()
                _follow_timer(started_at)

            save_entries(
                kd.start_entry(entries, started_at, description=desc,
                               project=project, category=category, major_task=task,
                               tool=tool, special_project=special),
                "Timer started." + (" The one that was running was stopped."
                                    if running is not None else ""), then=started_new)

st.caption("Starting a timer stops whatever was running — one at a time, like a stopwatch. "
           "You can leave the tags blank now and fill them in on the table below; only the "
           "ones you eventually fill reach the time log.")

with st.expander("📌 Which projects the pickers offer"):
    st.caption(
        f"The tracker knows **{len(options['projects'])}** project tags, and "
        f"**{len(FINISHED_PROJECTS & {o.upper() for o in options['projects']})}** of "
        "them are closed. Pin the few you're on and they sit at the top of every project "
        "picker with a 📌; closed ones drop out of the list. Nothing is ever unreachable — "
        "every picker takes a typed tag, and a tag a row already holds always stays in "
        "that row's own box.")
    # Not drawn without the stored prefs: the keyed controls would keep the defaults once the
    # file is readable again, and the comparison below would then save those over the real pins.
    if stored_prefs is None:
        st.caption("The pins can't be read right now, so they can't be changed here.")
    else:
        pin_col, hide_col = st.columns([3, 1.4])
        picked_pins = pin_col.multiselect(
            "Pinned projects", options=sorted(set(options["projects"]) | set(PINNED)), default=PINNED,
            key="tt_pins", placeholder="the ones you're working on now")
        hide_finished = hide_col.checkbox(
            "Hide finished projects", value=PREFS["hide_finished"], key="tt_hide_finished",
            help="A project the tracker has given a Closing Day. Pinned ones stay regardless.")
        if (list(picked_pins) != PINNED) or (bool(hide_finished) != PREFS["hide_finished"]):
            try:
                kd.save_tracker_prefs(pinned_projects=picked_pins, hide_finished=hide_finished)
            except OSError:
                st.error("Couldn't save — Data/tracker_prefs.json isn't writable right now.")
            else:
                st.rerun()

with st.expander("⚙ Away detection — when should the tracker ask whether you were here?"):
    if not ka.available():
        st.info("This machine can't report keyboard/mouse activity, so idle stretches "
                "won't be detected. Stretches where the dashboard itself wasn't running "
                "are still spotted — those need no help from the operating system.",
                icon="ℹ️")
    activity_state = ka.load_state()
    current = int(activity_state.get("idle_minutes", ka.DEFAULT_IDLE_MINUTES))
    s1, s2 = st.columns([1.2, 3])
    chosen = s1.number_input("Minutes with no keyboard or mouse", min_value=1, max_value=120,
                             value=current, step=1, key="tt_idle_minutes")
    if int(chosen) != current:
        ka.set_idle_minutes(int(chosen))
        st.rerun()
    with s2:
        st.caption(
            f"While a timer runs, a stretch longer than this with nothing typed or clicked "
            f"is offered back to you to keep or cut — you are asked when you come back, not "
            f"interrupted while you're away. Toggl's own default is 5 minutes. "
            f"The watcher has been looking since "
            f"**{watcher.started_at.strftime('%H:%M')}**; anything "
            f"before that, or while the dashboard was shut or the machine asleep, shows up "
            f"as *the tracker wasn't running* rather than being quietly counted as work. "
            f"None of this is in `Data/` — it's about this computer, so it lives in "
            f"`{ka.STATE_PATH.parent}`.")

# ============================================================================================
# THE WEEK
# ============================================================================================
st.divider()
PICK = "tt_week_pick"
if PICK not in st.session_state:
    st.session_state[PICK] = kd.week_start_of(NOW).date()

nav = st.columns([0.5, 0.5, 0.8, 1.7, 4.5], vertical_alignment="center")
# These write the date widget's own session_state key, which is why they are called BEFORE it
# is instantiated below: setting a widget's value after it exists in the same run is an error.
if nav[0].button("◀", key="tt_prev", help="Previous week", width="stretch"):
    st.session_state[PICK] = st.session_state[PICK] - dt.timedelta(7)
if nav[1].button("▶", key="tt_next", help="Next week", width="stretch"):
    st.session_state[PICK] = st.session_state[PICK] + dt.timedelta(7)
if nav[2].button("Today", key="tt_today", width="stretch"):
    st.session_state[PICK] = kd.week_start_of(NOW).date()
# A timer that just started asks, through these two plain keys, for the calendar to follow it
# to its week (always) and its day (only in Day view) -- see _follow_timer. Both are consumed
# TOGETHER, right here, rather than at their own widgets' usual spots (the week further down
# this tab, the day radio inside the Calendar tab further still) -- a
# mid-script st.rerun() from something else (a button handler, a save) can land on the run
# that was meant to consume both, reach this always-run script-root point, but never reach
# the Calendar tab's own code further down. Popping tt_jump_to there while tt_jump_day's pop
# waited below would let the week jump land while the day jump was stranded for a later,
# unrelated rerun -- so both are popped here, before either widget exists, and the day jump
# is written straight to the day radio's OWN widget key -- legal anywhere before it is
# instantiated, same pattern used at the day radio's own spot. No separate memory key to keep
# in step any more: the radio's `persist_state="session"` is what keeps this value alive once
# the radio itself is drawn.
jump_to = st.session_state.pop("tt_jump_to", None)
if jump_to is not None:
    st.session_state[PICK] = jump_to
jump_day = st.session_state.pop("tt_jump_day", None)
if jump_day is not None:
    st.session_state["tt_cal_day"] = int(jump_day)
nav[3].date_input("Week", key=PICK, format="DD/MM/YYYY", label_visibility="collapsed",
                  help="Any day in the week — it snaps to that week's Monday.")

week_start = kd.week_start_of(st.session_state[PICK])
week_end = week_start + pd.Timedelta(7, "D")

# A clicked block belongs to the week it was clicked in, so changing week closes its panel --
# by ANY route: the arrows, Today, or typing a date. Nothing is resolved across weeks any
# more (a calendar event is found by name and a tracked entry by id, so neither can open on
# the wrong thing), but a panel from a week that is no longer on screen is still a panel
# floating free of the calendar above it, which is what this clears.
if st.session_state.setdefault("tt_week_of_selection", week_start) != week_start:
    st.session_state["tt_week_of_selection"] = week_start
    _clear_selection()

week_label = kd.format_week_label(week_start, week_start + pd.Timedelta(6, "D"))
nav[4].markdown(f"**Week of {week_label}**"
                + ("  ·  this week" if week_start == kd.week_start_of(NOW) else ""))

# Drawn with `now`, so a timer that is still going is drawn growing. Pushed WITHOUT it, so
# time that hasn't stopped yet never reaches the time log — see kd.timelog_push_preview.
segments = kcache.entry_segments(entries, week_start, now=NOW)
week_entries = entries[(entries["start_dt"] >= week_start) & (entries["start_dt"] < week_end)]
sent_record, sent_record_error = {}, None
try:
    sent_record = kcache.load_push_record(week_start)
except OSError as exc:
    # Rows behave as never sent, so none that differ is pre-ticked. The send panel says so.
    sent_record_error = str(exc)
proposals = kcache.timelog_push_preview(
    timelog_df, timelog_raw,
    kcache.entry_segments(entries, week_start, now=None), week_start, sent=sent_record)
# Noted as soon as it is seen, not only on a send: a log updated by hand to the tracked total
# would otherwise have the same time added again once more is tracked.
if sent_record_error is None:
    try:
        kd.save_push_record(week_start, kd.agreeing_push_rows(proposals, sent_record))
    except OSError:
        pass  # tried again on the next rerun
# One string for both places that report it -- the calendar's subtitle and the push
# expander's label.
push_status = kd.push_status(proposals)

tracked_hours = float(segments["hours"].sum()) if len(segments) else 0.0
# --- the work calendar ----------------------------------------------------------------------
# Read-only, over the calendar's own iCal address. This is the ONLY thing on the page that
# needs a network: the timer, both views and the push to the time log are local files, and
# a dropped connection never reaches them. kcal.load_calendar falls back to the last copy it
# fetched, so an outage costs the planned layer its freshness, not its existence.
#
# The fetch itself (kcache.fetch_calendar) is SHARED with the Planner, which is now where the
# connect/refresh UI lives: one download serves both, and a refresh there is felt here. This
# page still needs the calendar DATA for its own wash, so it still loads settings and fetches
# here; it just no longer owns the UI for connecting or refreshing it.
cal_settings = kcal.load_settings()
cal_payload, cal_error = None, None
if cal_settings["url"]:
    cal_payload, cal_error = kcache.fetch_calendar(cal_settings["url"])

planned_events, all_day_events = [], []
if cal_payload:
    try:
        planned_events, all_day_events = kcal.events_in_week(
            cal_payload["ics"], week_start, cal_settings)
    except (ValueError, KeyError, TypeError) as exc:
        cal_error = f"The calendar downloaded, but couldn't be read: {exc}"
# ONE wash list, not two. The Planner's own timed blocks ride in the same `planned=` list as
# the calendar's events and are told apart by their "kind" (kd.planner_wash_blocks sets it;
# kcal.planned_blocks never has, and kc._add_planned_layer reads a block without one as a
# calendar event). They have to share the list so they lane-pack AGAINST each other -- a
# planner block and a meeting at the same hour would otherwise paint over one another, which
# is the exact thing the single packed wash already avoids for two double-booked meetings.
#
# UNTIMED planner blocks have no span to draw and never appear here; planner_wash_blocks only
# ever returns the timed ones. `planner_store` itself was already loaded up top (its own tag
# values feed the options-extension loop) and is reused here, not reloaded.
#
# `planned_events` itself stays calendar-only -- it's still built purely from Google's own
# events, with no planner-shaped rows folded into it. What changed is the "Track something..."
# grid BELOW: it no longer reads only `planned_events` -- it merges that with its own separate
# planner list (_planner_week_items, defined above), each row tagged by its own "kind" so the
# grid can file a planner block's tags straight through while still asking a Google event to
# be filed from scratch. See that grid's own comments for the row-identity key and the write
# order this merge has to protect.
planned_blocks = (
    (kcal.planned_blocks(planned_events, week_start) if planned_events else [])
    + kd.planner_wash_blocks(planner_store, week_start))

# Keyed and bound to the URL, like the two expanders below. Unkeyed, the chosen tab lived only
# in the browser, and anything appearing above the tabs (the save message, the away panel)
# rebuilt them on the first one.
tab_cal, tab_break = st.tabs(["📅 Calendar", "📊 Breakdown"],
                             key="tt_tabs", bind="query-params")

# --- View 1: the calendar -------------------------------------------------------------------
with tab_cal:
    # Which view, and which day, are kept alive by `persist_state="session"` on each widget's
    # OWN key, rather than by a hand-maintained shadow copy. Everything in this tab is drawn
    # after the timer buttons, the away panel and every save -- all of which rerun mid-script,
    # so the script never reaches this block on those runs; Streamlit 1.67 onward (unlike the 1.51
    # this was written against) no longer drops a widget's state for THAT reason
    # (script_runner.py's SCRIPT_STOPPED_FOR_RERUN path already skips the stale-widget cull).
    # The cull that is still real is a PAGE SWITCH: navigating away and back used to drop
    # these four controls back to their defaults (Week, Category, on, Monday/today) exactly
    # like the 2026-12-07 date_or_none hazard did -- and `persist_state="session"` is the
    # thing that stops that, verified directly in a real browser rather than assumed from the
    # changelog. `_seed` still supplies each widget's very-first-ever-run default, for the one
    # run where the key genuinely doesn't exist in session_state yet.
    VIEW_OPTIONS = ["Week", "Day"]
    COLOR_OPTIONS = ["Category", "Project"]

    c_opt1, c_opt2, c_opt3 = st.columns([1.4, 2, 2])
    view_label = c_opt1.segmented_control("Show", VIEW_OPTIONS, key="tt_cal_view",
                                          persist_state="session", required=True,
                                          **_seed("tt_cal_view", default=VIEW_OPTIONS[0]),
                                          help="The same calendar over one column instead of seven — a "
                                               "single day gets the full width, so a block too narrow to "
                                               "label in the week view can carry one here.")
    color_by_label = c_opt2.segmented_control("Colour blocks by", COLOR_OPTIONS,
                                              key="tt_color_by", persist_state="session", required=True,
                                              **_seed("tt_color_by", default=COLOR_OPTIONS[0]),
                                              help="Category uses the same colours as every chart on the "
                                                   "Overview page, so a week reads the same way here as it does there.")
    # One toggle for the whole wash, not one per kind: two checkboxes for a background tint
    # is clutter, and the two layers are already distinguishable on the chart itself. The key
    # is unchanged, so its remembered on/off survives this relabelling.
    show_planned = bool(planned_blocks) and c_opt3.toggle(
        "Show what was planned", key="tt_show_planned", persist_state="session",
        **_seed("tt_show_planned", value=True),
        help="Your work calendar's events (grey) and your own Planner blocks (blue, dashed), "
             "drawn as a wash behind the tracked blocks.")
    color_by = LEVELS[color_by_label]

    # The day picker holds a WEEKDAY NUMBER rather than a date or a label: the week nav above
    # can move the week under it at any time, and a number stays meaningful when it does (the
    # same weekday of whichever week is shown), where a stored date or a "Mon 8" label would
    # not. It is only seeded from today (or Monday, on a week that isn't this one) the very
    # first time -- after that the remembered day wins, including across a trip through Week
    # view, where the picker isn't drawn at all: `persist_state="session"` keeps its own key
    # alive regardless, so there is nothing left for Week view to lose.
    day_mem = st.session_state.get("tt_cal_day")
    if day_mem is None:
        day_mem = NOW.weekday() if week_start == kd.week_start_of(NOW) else 0
    # A timer-follow jump (see _follow_timer) is no longer consumed here -- tt_jump_to and
    # tt_jump_day are popped together at the week nav above, before this tab's widgets even
    # exist, so tt_cal_day is already set by the time day_mem is read.
    week_view = view_label == "Week"
    if week_view:
        view_days = list(range(7))
    else:
        day_pick = st.segmented_control(
            "Day", list(range(7)), key="tt_cal_day", persist_state="session", required=True,
            **_seed("tt_cal_day", default=int(day_mem)), label_visibility="collapsed",
            format_func=lambda d: f"{DAY_NAMES[d]} {(week_start + pd.Timedelta(d, 'D')).day}")
        view_days = [int(day_pick)]

    # Same reason changing week closes the edit panel (see the week nav above): a panel for a
    # block that is no longer drawn is a panel floating free of the calendar it belongs to.
    # Changing day is that same move inside one week, so it gets the same treatment. Safe to
    # clear here -- the panel builds its own widgets further down this run, not before it.
    if st.session_state.setdefault("tt_days_of_selection", view_days) != view_days:
        st.session_state["tt_days_of_selection"] = view_days
        _clear_selection()

    if cal_error and cal_settings["url"]:
        st.warning(f"Calendar: {cal_error}", icon="📅")
    elif cal_payload and cal_payload["stale"]:
        st.info(f"Showing the calendar as it was at "
                f"**{cal_payload['fetched_at'].strftime('%a %d %b, %H:%M')}** — it couldn't be "
                f"refreshed just now ({cal_payload['error']}). Everything else on this page is "
                f"local files and is unaffected.", icon="📶")

    # Streamlit gives st.plotly_chart an auto id even when key= is set, hashed from the
    # WHOLE figure as well as the key (key_as_main_identity=False in Streamlit's own
    # compute_and_register_element_id for this element) -- so a figure that differs at all
    # between "when the browser sent a click" and "when this run reads it back" lands the
    # click under a different id than this run looks up, and it reads back as no selection.
    # `now` ticks on every single rerun -- it grows a running block's drawn height -- so
    # building the chart from it made that "on every rerun that happens between a click and
    # the one after it", which a stopwatch's page is never short of. Snapshotting the chart's
    # own `now` instead, and only moving it on something that already means "show me something
    # current" (a save, a week/day change, or running_clock's own once-a-minute advance while
    # a timer is running -- see its minute_key latch), keeps the figure a click lands on
    # identical to the one this run reads back almost all of the time, at the cost of a running
    # block's growth lagging `now` by up to a minute.
    # Keyed on the shown COLUMNS as well as the week: a day view is a different figure for
    # the same week, so a day change that left `now` where it was would hand the next run a
    # chart whose id no longer matches the one the click landed on -- and the click then
    # reads back as no selection at all, which is the very thing this snapshot prevents.
    chart_key = (week_start, tuple(view_days))
    if st.session_state.get("tt_chart_week") != chart_key:
        st.session_state["tt_chart_now"] = NOW
        st.session_state["tt_chart_week"] = chart_key
    chart_now = st.session_state["tt_chart_now"]
    chart_segments = kcache.entry_segments(entries, week_start, now=chart_now)

    # The chart reports clicks back (on_select="rerun"); kc.calendar_selection turns a
    # clicked point into ("tracked", entry id) via the customdata each tracked bar carries.
    # Only tracked blocks report anything -- the grey calendar wash is layout shapes, not
    # points. The pick is then kept in session_state rather than read fresh from the chart
    # every time, so the panel below survives its own buttons' reruns.
    #
    # Read BEFORE the chart is drawn, which is what makes a click cost ONE page run instead
    # of two. A click already spends a rerun getting here; reading it only after the figure
    # has been built means the figure that run draws still shows the OLD selection, so the
    # ring and the dim need a second rerun to appear -- two round-trips and two re-renders
    # of the whole page for one click, which is the lag. st.session_state holds the widget's
    # value under its key, and at this point in the run that is still the chart as it was
    # when the click landed, so the pick is available before the new figure is built.
    #
    # The post-chart block below is kept as a fallback rather than deleted: the widget's own
    # id is hashed from the WHOLE figure (see above), so if a build of Streamlit ever stops
    # carrying the value across to the key this early, the click still lands -- it just costs
    # the second rerun again, which is what it has always cost. Whichever path fires first
    # wins; the equality guard stops the other from firing after it.
    early = kc.calendar_selection(st.session_state.get("tt_calendar"))
    if early is not None and early != st.session_state.get("tt_selected"):
        _clear_selection()
        st.session_state["tt_selected"] = early
        st.session_state["tt_scroll_pending"] = early

    chart_title = (f"Week of {week_label}" if week_view else
                   f"{(week_start + pd.Timedelta(view_days[0], 'D')):%A %d %B %Y}")

    # What the wash will actually DRAW in the columns on screen -- the chart does this same
    # day filtering internally, repeated here only so the alt text and the caption below can
    # name the layers that are really there. Both kinds are described or neither is: naming
    # an encoding that nothing on screen uses is its own kind of wrong.
    shown_wash = ([b for b in planned_blocks if week_view or b["day"] in view_days]
                  if show_planned else [])
    wash_cal_hours = sum(b["hours"] for b in shown_wash if b.get("kind") != "planner")
    wash_own_hours = sum(b["hours"] for b in shown_wash if b.get("kind") == "planner")
    wash_phrase = " and ".join(
        p for p in ("your calendar's events (grey)" if any(
                        b.get("kind") != "planner" for b in shown_wash) else "",
                    "your own Planner blocks (blue, dashed)" if any(
                        b.get("kind") == "planner" for b in shown_wash) else "") if p)
    chart_event = st.plotly_chart(
        kc.fig_week_calendar(chart_segments, week_start, color_by=color_by,
                             colors=colors_for(color_by), now=chart_now,
                             title=chart_title, days=view_days,
                             planned=planned_blocks if show_planned else None,
                             selected=st.session_state.get("tt_selected"),
                             # The count is the whole week's even in Day view, so it says so.
                             subtitle_note=(f"time log{'' if week_view else ' (whole week)'}: "
                                            f"{push_status}") if proposals else None),
        width="stretch", key="tt_calendar",
        on_select="rerun", selection_mode="points",
        alt=(f"{chart_title}: each block is a time entry, coloured by "
             f"{color_by_label.lower()}."
             + (f" The wash underneath is {wash_phrase}." if wash_phrase else "")
             + " Click a block to edit it — only the coloured (tracked) blocks are clickable."))

    clicked = kc.calendar_selection(chart_event)
    if clicked is not None and clicked != st.session_state.get("tt_selected"):
        # _clear_selection first: the panel's widgets are scoped to the block they were
        # built for, and leaving the previous block's behind is what would show one
        # stretch's times under another one's name.
        _clear_selection()
        st.session_state["tt_selected"] = clicked
        st.session_state["tt_scroll_pending"] = clicked
        st.rerun()

    st.caption("One block per stretch of work, placed at the hour it happened. **Click one to "
               "edit it** — only the tracked (colored) blocks are clickable. Overlapping "
               "stretches sit side by side; a stretch running past midnight is drawn in both "
               "days. Hover for the description, how it's filed, and the exact span. Day totals "
               "are in the column headers."
               + ("" if week_view else " Everything below the chart still covers the whole "
                                       "week — only the calendar is showing one day."))

    st.button("➕ Add an entry", key="tt_add_open", on_click=_open_new_block,
              disabled=st.session_state.get("tt_selected") == NEW_BLOCK,
              help="For time you didn't track. Opens an empty panel below.")

    if st.session_state.get("tt_selected"):
        render_block_editor(st.session_state["tt_selected"])
        # One-shot: only fires on a NEW selection (see where tt_scroll_pending is set
        # alongside tt_selected), never on a rerun from something else on the page, such
        # as typing in the panel's own boxes or a ±15 nudge.
        scroll_token = st.session_state.pop("tt_scroll_pending", None)
        if scroll_token:
            _scroll_to_block_editor(scroll_token)

    if show_planned:
        # Scoped to the columns on screen, so the sentence under the chart counts the blocks
        # the chart actually drew rather than six days the day view is not showing.
        #
        # Read from chart_segments (the FROZEN snapshot the chart itself was drawn from),
        # not the live `segments` tracked_hours comes from -- otherwise this caption and the
        # chart above it can disagree on a still-running block's hours, since `segments` keeps
        # advancing with NOW every rerun while the chart's own now is snapshotted (see
        # chart_now above). tracked_hours (used by the Breakdown tab) is deliberately left
        # reading the live `segments` -- that number is meant to be current, not tied to what
        # happens to be drawn.
        chart_tracked_hours = float(chart_segments["hours"].sum()) if len(chart_segments) else 0.0
        shown_planned = wash_cal_hours + wash_own_hours
        shown_tracked = (chart_tracked_hours if week_view else
                         (float(chart_segments[chart_segments["day"].isin(view_days)]["hours"].sum())
                          if len(chart_segments) else 0.0))
        span_word = "this week" if week_view else "that day"
        share = f" — {shown_tracked / shown_planned:.0%} of it" if shown_planned else ""
        # Split by kind only when BOTH are on screen -- one total plus a parenthetical is a
        # sentence; two totals when there is only ever one of them is noise.
        split = (f" ({kd.format_hm(wash_cal_hours)} from the calendar, "
                 f"{kd.format_hm(wash_own_hours)} your own)"
                 if wash_cal_hours and wash_own_hours else "")
        # Only when there's actually something drawn for the shown day(s) -- in Week view
        # shown_wash is always the full list whenever show_planned is true (see the kind-sum
        # comment above), so this never empties there; in Day view it can, on a day with no
        # wash of its own even though the WEEK has some elsewhere. Rendering unconditionally
        # on show_planned alone used to produce "The wash behind the blocks is : **0m**
        # planned  that day against..." -- a dangling colon describing a wash that isn't on
        # screen at all.
        if shown_wash:
            st.caption(f"The wash behind the blocks is {wash_phrase}: "
                       f"**{kd.format_hm(shown_planned)}** planned{split} "
                       f"{span_word} against **{kd.format_hm(shown_tracked)}** tracked{share}. "
                       "It's drawn for comparison only — not clickable, and no tooltip, so it "
                       "can't steal a click meant for the block underneath. Each block carries "
                       "its title; to turn a calendar event or planner block into real tracked "
                       "time, use the table below.")
        # All-day events are never drawn (no time of day to place them at), so listing them
        # here doesn't depend on shown_wash at all -- only on whether one actually falls on
        # the day(s) the chart is currently showing. kcal.events_in_week's own per-occurrence
        # day index (0-6 Monday-first, same convention planned_blocks' own "day" field uses)
        # is what lets this agree with span_word in Day view -- the old code built this from
        # the WHOLE WEEK's all-day events unfiltered, so a Day-view caption said "that day"
        # while listing every all-day event in the week, including ones on other days.
        shown_all_day = [e for e in all_day_events if week_view or e["day"] in view_days]
        if shown_all_day:
            st.caption(f"All-day events {span_word} (not drawn, they aren't blocks of work): "
                       f"*{', '.join(sorted({e['title'] for e in shown_all_day}))}*.")

    # --- turning a calendar event or a planned block into a tracked entry ---------------------
    # Renamed from "...from the calendar" -- a planner block already carries its own tags, so
    # listing it here is the one place that pre-filed work can become a tracked entry in one
    # click, same as a meeting always could. "Track something from the calendar or your plan"
    # says so without pretending the two are the same kind of thing underneath.
    # --- planner blocks waiting on a delayed "mark done" write ---------------------------------
    # A block lands here when its own tracked entry was already written (kd.save_time_entries
    # succeeded, in the Add handler below) but kd.save_planner_blocks then failed to record that
    # against it. The entry is real and must never be recreated, so the block is excluded from
    # planner_items entirely -- never offered for re-ticking -- until this finishes the one write
    # it's still owed.
    pending_marks = dict(st.session_state.get("tt_pending_done_marks", {}))
    if pending_marks:
        st.warning(
            f"{len(pending_marks)} planner block(s) were logged as tracked time, but "
            "planner_blocks.csv was locked (open elsewhere) so they couldn't be marked done "
            "yet. The time is already tracked — nothing below will re-add it; this only "
            "finishes marking the block(s) themselves.", icon="⚠️")
        if st.button("🔁 Finish marking them done", key="tt_retry_pending_marks"):
            marked_blocks = planner_store
            for block_id, new_id in pending_marks.items():
                marked_blocks = kd.update_planner_block(
                    marked_blocks, block_id, done_entry_id=new_id)
            try:
                kd.save_planner_blocks(marked_blocks)
            except PermissionError:
                st.error("Still locked — close planner_blocks.csv and try again.")
            else:
                st.session_state.pop("tt_pending_done_marks", None)
                st.rerun()
    planner_items = [p for p in _planner_week_items(planner_store, week_start)
                     if p["id"] not in pending_marks]
    if planned_events or planner_items:
        st.divider()
        st.markdown("##### 📅 Track something from the calendar or your plan")
        st.caption("Tick a meeting you attended or a planned block you actually did, file it "
                   "the way the rest of the dashboard expects, and it becomes a tracked entry. "
                   "A planner block already carries its own tags, so its row arrives filed "
                   "already — a calendar event still needs filing. The ✓ column says whether "
                   "it's already tracked (a meeting) or already logged (a planner block), so "
                   "nothing gets added twice.")
        # kcal.tracked_overlap walks the whole entries frame itself, unfiltered by week -- scope
        # it down to the entries that could possibly overlap THIS week first (same overlap test
        # kd.entry_segments uses), and compute each event's overlap once rather than twice. Only
        # the Google-event rows use this at all -- a planner row's own "already logged" check is
        # its own stored `done` flag (see _planner_week_items), not an overlap guess.
        week_overlap_entries = entries[
            ~((entries["end_dt"] <= week_start) | (entries["start_dt"] >= week_end))]

        # ONE list, not two separate grids -- a planner row and a Google row share every column
        # except how the ✓ check and the tag cells are filled, and sharing lets one ticked batch
        # add both kinds in a single click. `kind` rides along per item so the loop below knows
        # which write path each row takes.
        track_items = ([("event", e) for e in planned_events]
                       + [("planner", p) for p in planner_items])
        track_rows_list = []
        for kind, item in track_items:
            if kind == "event":
                ov = kcal.tracked_overlap(item, week_overlap_entries, chart_now)
                check = ("already tracked" if ov >= 0.9 * max(item["hours"], 1e-9)
                         else ("partly" if ov > 0.05 else ""))
                project_cell, category_cell, major_cell = [], [], []
            else:
                check = "already tracked" if item["done"] else ""
                project_cell = kd.tag_to_cell(item["project"])
                category_cell = kd.tag_to_cell(item["category"])
                major_cell = kd.tag_to_cell(item["major_task"])
            track_rows_list.append({
                "Track": False,
                "Kind": "📅 Calendar" if kind == "event" else "🗓️ Planned",
                "✓": check,
                "Item": item["title"].replace("\n", " ")[:70],
                "When": f"{item['from']:%a %d} {item['from']:%H:%M}–{item['to']:%H:%M}",
                "Hours": kd.format_hm(item["hours"]),
                "Project": project_cell, "Category": category_cell, "Major task": major_cell,
            })
        track_rows = pd.DataFrame(track_rows_list)
        # Keyed only on week_start would miss a row-set change from the calendar's own 10-minute
        # cache TTL or the "🔄 Refresh now" button, OR a change to the planner store between a
        # tick and this click (a save elsewhere on this page, or the Planner itself editing,
        # converting or rescheduling a block) -- any of those can reshape the row set, or change
        # what a row MEANS, while st.data_editor still tracks edits by row POSITION, so a tick
        # made just before one lands could otherwise be misattributed to the wrong row. The
        # calendar half of the signature is each event's own occurrence key (kcal.occurrence_key,
        # uid paired with its local start), not its bare uid, for the reason already noted below
        # (a recurring event hands the SAME uid to every expanded occurrence). The planner half
        # folds in each block's own id, DONE STATE and times -- the three things that can change
        # out from under a row without its row COUNT changing at all (a block gets converted ->
        # done flips; a block gets rescheduled -> its times move), neither of which the row set
        # itself would otherwise reveal. Same fix as the entries editor above and
        # kpi_gains_editor.py's row-identity keys.
        events_sig = "-".join(str(e.get("key", "")) for e in planned_events)
        planner_sig = "-".join(f"{p['id']}:{p['done']}:{p['from'].isoformat()}:{p['to'].isoformat()}"
                               for p in planner_items)
        track_key = (f"tt_track_{week_start.date()}_{events_sig}|{planner_sig}"
                     f"_{_grid_rev('track')}")
        picked_rows = st.data_editor(
            track_rows, hide_index=True, width="stretch", num_rows="fixed", key=track_key,
            disabled=["Kind", "✓", "Item", "When", "Hours"],
            column_config={
                "Track": st.column_config.CheckboxColumn("Track", default=False, width="small"),
                "Kind": st.column_config.TextColumn("Kind", width="small"),
                "✓": st.column_config.TextColumn("✓", width="small",
                                                 help="Whether tracked time already covers this."),
                **{label: st.column_config.MultiselectColumn(
                    label, options=options[key], accept_new_options=True, color="primary")
                   for label, key in (("Project", "projects"), ("Category", "categories"),
                                      ("Major task", "major_tasks"))},
            },
        )
        if st.button("➕ Add the ticked as entries", key=f"tt_track_add_{week_start.date()}",
                     type="primary"):
            updated, added, overfilled = entries, 0, False
            newly_done = []  # (planner block id, new tracked-entry id) -- marked done below
            for (kind, item), (_, row) in zip(track_items, picked_rows.iterrows()):
                if not bool(row["Track"]):
                    continue
                # A planner block already converted is skipped even if ticked. It only ever
                # comes in UNTICKED (see track_rows_list above), but nothing in the grid itself
                # stops a careless "tick all" from ticking it anyway -- this is the real guard:
                # it reads the CURRENT done state (planner_store, as loaded for this run), not
                # the grid's own ✓ text, so the same block can't be logged twice either way --
                # from here twice, or from here and then the Planner's own "Log as tracked time".
                if kind == "planner" and item["done"]:
                    continue
                for label in ("Project", "Category", "Major task"):
                    overfilled |= kd.tag_cell_overfilled(row[label])
                if kind == "event":
                    updated = kd.add_entry(
                        updated, item["from"], item["to"],
                        description=item["title"].replace("\n", " "),
                        project=kd.tag_from_cell(row["Project"]),
                        category=kd.tag_from_cell(row["Category"]),
                        major_task=kd.tag_from_cell(row["Major task"]))
                else:
                    # tool/special_project/description carry over from the BLOCK's own stored
                    # values, not the grid (which has no columns for them) -- same as Planner's
                    # own _log_block_as_entry. Project/Category/Major task come from the grid's
                    # own (editable, pre-filled) cells instead, so a last-minute correction here
                    # still lands the way it would for a Google event.
                    new_id = kd.new_entry_id()
                    updated = kd.add_entry(
                        updated, item["from"], item["to"], id=new_id,
                        description=item["description"],
                        project=kd.tag_from_cell(row["Project"]),
                        category=kd.tag_from_cell(row["Category"]),
                        major_task=kd.tag_from_cell(row["Major task"]),
                        tool=item["tool"], special_project=item["special_project"])
                    newly_done.append((item["id"], new_id))
                added += 1
            if not added:
                st.info("Nothing ticked — nothing added.")
            else:
                # The entry is written FIRST, any planner block(s) marked done SECOND: if the
                # second write fails, the first has already landed, so that's reported clearly
                # rather than left as a silent inconsistency -- never the other way round, since
                # a done_entry_id pointing at an entry that was never written would read as done
                # forever (kd.load_planner_blocks only derives `done` from an id that's actually
                # a real row in time_entries.csv). Same order as the Planner's own
                # _log_block_as_entry; not routed through save_entries() here because that
                # function reruns immediately after writing entries, which would never give the
                # planner write its turn.
                try:
                    kd.save_time_entries(updated)
                except PermissionError:
                    st.error("Couldn't save — time_entries.csv is open elsewhere (or locked by "
                             "OneDrive). Close it and try again. Nothing was written.")
                else:
                    # The entries are safely on disk the moment this line is reached -- renew the
                    # grid UNCONDITIONALLY from here on, regardless of what happens to the
                    # planner write below. A past version of this code only cleared it when
                    # the planner write ALSO succeeded, which left every just-added row still
                    # ticked under its OLD key whenever planner_blocks.csv happened to be locked
                    # -- the next click (after closing the lock) re-ran the whole loop above
                    # against a FRESH reload of entries that already contained them, silently
                    # duplicating every one. Renewing here, before the planner write is even
                    # attempted, rules that out for good.
                    _renew_grid("track")
                    remember_tags(updated)
                    flash = (f"Added {added} entr{'y' if added == 1 else 'ies'}. Edit their "
                             "times in the table below if they ran over.")
                    if newly_done:
                        marked_blocks = planner_store
                        for block_id, new_id in newly_done:
                            marked_blocks = kd.update_planner_block(
                                marked_blocks, block_id, done_entry_id=new_id)
                        try:
                            kd.save_planner_blocks(marked_blocks)
                        except PermissionError:
                            # The entries above are safe and will never be re-added (the grid
                            # was renewed) -- only the planner's own "done" link failed to save.
                            # Stash it: the "🔁 Finish marking them done" banner near the top of this
                            # grid retries ONLY this write, never touching time_entries.csv
                            # again, and the block is pulled out of planner_items entirely (see
                            # pending_marks above) so it can't be re-ticked and logged a second
                            # time while it waits.
                            pending = dict(st.session_state.get("tt_pending_done_marks", {}))
                            pending.update(dict(newly_done))
                            st.session_state["tt_pending_done_marks"] = pending
                            flash += (f" {len(newly_done)} planner block(s) couldn't be marked "
                                      "done — planner_blocks.csv is locked elsewhere; see the "
                                      "notice above once this reloads.")
                    st.session_state["tt_flash"] = flash
                    if overfilled:
                        st.session_state["tt_flash_warnings"] = [
                            "A tag cell holds more than one tag — only the first one is saved."]
                    st.session_state["tt_chart_now"] = pd.Timestamp.now().floor("s")
                    st.rerun()

    # --- connecting it ------------------------------------------------------------------------
    # The connect/refresh UI now lives on the Planner (built around the calendar); this page
    # still needs the calendar DATA for its own wash (loaded above), so it just points there.
    connected = bool(cal_settings["url"])
    if not connected:
        st.caption("📅 No calendar connected yet — connect one on the **Planner** page to see "
                   "your meetings behind the tracked blocks here.")
    st.divider()
    # --- editing entries directly ---------------------------------------------------------
    # A plain, unkeyed st.expander's open/closed state is just whatever Python's `expanded=`
    # says on that render -- it has no memory of its own, so a hand-maintained session_state
    # flag used to drive it. That flag was only ever set True (an edit/Save), never False, so
    # clicking the header to collapse never stuck: any later rerun re-sent the same stale True
    # and forced it back open. A dedicated "close" button that set the flag False was tried and
    # found NOT to fix the common case (open by a plain header click, then close) -- that click
    # never reaches Python at all on an unkeyed expander, so the flag stayed False the whole
    # time and the "close" click was a same-value no-op React never reacts to.
    #
    # `key=` + `bind="query-params"` makes the expander a REAL stateful widget: every open and
    # close -- however triggered, including a plain header click -- is reported to Python and
    # lands in st.session_state[key], the same as any other widget. That state also survives
    # the page-switch cull that `key=` alone is vulnerable to, because it's mirrored into the
    # URL's query string rather than only the ephemeral per-page widget-state map. No manual
    # flag, no on_change plumbing, and no dedicated close control are needed any more -- the
    # expander manages its own open/closed state the same way a checkbox manages its own value.
    with st.expander("✏️ Edit entries directly / add a forgotten stretch",
                     key="tt_entries_exp", bind="query-params", expanded=False):
        st.subheader(f"Entries — week of {week_label}")

        editable = week_entries[~week_entries["running"]].sort_values("start_dt", kind="stable")
        orig_ids = list(editable["id"])

        N_BLANK_ROWS = 5
        blanks = range(len(editable), len(editable) + N_BLANK_ROWS)
        editor_df = pd.concat([
            pd.DataFrame({
                "🗑": False,
                "Date": [d.date() for d in editable["start_dt"]],
                "Start": [d.time() for d in editable["start_dt"]],
                "End": [d.time() for d in editable["end_dt"]],
                "Duration": [kd.format_hm(h) for h in editable["hours"]],
                "Project": tag_cells(editable["project"]),
                "Category": tag_cells(editable["category"]),
                "Major task": tag_cells(editable["major_task"]),
                "Description": list(editable["description"]),
                "Tool/AI name": tag_cells(editable["tool"]),
                "Special project": tag_cells(editable["special_project"]),
            }).reset_index(drop=True),
            # dtype=object on the tag columns explicitly: on a week with no entries the blanks
            # would otherwise come out all-NA float, which MultiselectColumn rejects.
            pd.DataFrame({
                "🗑": pd.Series([False] * N_BLANK_ROWS, index=blanks),
                "Date": pd.Series([None] * N_BLANK_ROWS, index=blanks, dtype=object),
                "Start": pd.Series([None] * N_BLANK_ROWS, index=blanks, dtype=object),
                "End": pd.Series([None] * N_BLANK_ROWS, index=blanks, dtype=object),
                "Duration": pd.Series([""] * N_BLANK_ROWS, index=blanks, dtype=object),
                **{col: pd.Series([[] for _ in range(N_BLANK_ROWS)], index=blanks, dtype=object)
                   for col in ("Project", "Category", "Major task", "Tool/AI name", "Special project")},
                "Description": pd.Series([""] * N_BLANK_ROWS, index=blanks, dtype=object),
            })[["🗑", "Date", "Start", "End", "Duration", "Project", "Category", "Major task",
                "Description", "Tool/AI name", "Special project"]],
        ])

        st.caption("Edit a stretch's times or tags, or fill a blank row at the bottom for one you "
                   "forgot to track — nothing is written until you save. An End earlier than the "
                   f"Start is read as crossing midnight, up to {MAX_OVERNIGHT_HOURS} hours. Tick 🗑 to remove a row on save. The timer "
                   "that's running now isn't listed: stop it first.")
        # st.data_editor tracks edits by row POSITION, not row identity. `editable`'s row
        # set is recomputed fresh from `entries` every rerun, so any OTHER control on this
        # page that mutates entries (Pause/Stop/Discard, the calendar block editor, an away
        # cut, the calendar-event "Add" button below) can reshape it between a tick landing
        # here and this grid's own Save -- under a key that only changed with the week, that
        # would silently misattribute the stale positional edit to whatever row now sits
        # there. Folding the shown rows' own ids into the key forces a brand-new widget the
        # moment the row set shifts, same fix as kpi_gains_editor.py's render_gain_toggles /
        # render_audience_editor.
        row_sig = "-".join(str(i) for i in orig_ids)
        editor_key = f"tt_editor_{week_start.date()}_{row_sig}_{_grid_rev('editor')}"
        edited = st.data_editor(
            editor_df, num_rows="fixed", width="stretch", key=editor_key,
            column_config={
                "🗑": st.column_config.CheckboxColumn("🗑", default=False, width="small",
                                                      help="Tick to delete this row when you save."),
                "Date": st.column_config.DateColumn("Date", format="ddd DD MMM"),
                "Start": st.column_config.TimeColumn("Start", format="HH:mm", step=60),
                "End": st.column_config.TimeColumn("End", format="HH:mm", step=60),
                "Duration": st.column_config.TextColumn(
                    "Duration", disabled=True, width="small",
                    help="Worked out from Start and End — it catches up when you save."),
                **{label: st.column_config.MultiselectColumn(
                    label, options=options[key], accept_new_options=True, color="primary",
                    help="Pick a tag, or type a new one and press Enter. One tag per cell.")
                   for label, key in (("Category", "categories"), ("Major task", "major_tasks"),
                                      ("Tool/AI name", "tools"),
                                      ("Special project", "special_projects"))},
                "Project": st.column_config.MultiselectColumn(
                    "Project", options=project_options(keep=list(editable["project"])),
                    accept_new_options=True, color="primary", format_func=pin_label,
                    help="Pinned projects first, finished ones left out — type any tag to use it "
                         "anyway. Manage the list under the timer."),
            },
        )

        if st.button("💾 Save entries", key=f"tt_save_{week_start.date()}", type="primary"):
            rows, incomplete, overfilled = [], 0, False
            for i in edited.index:
                row = edited.loc[i]
                if bool(row["🗑"]):
                    continue
                tags = {}
                for field, label in (("project", "Project"), ("category", "Category"),
                                     ("major_task", "Major task"), ("tool", "Tool/AI name"),
                                     ("special_project", "Special project")):
                    overfilled |= kd.tag_cell_overfilled(row[label])
                    tags[field] = kd.tag_from_cell(row[label])
                date, start_t, end_t = row["Date"], row["Start"], row["End"]
                is_new = i >= len(orig_ids)
                # pd.notna, not "is not None": a cleared cell can also be NaT, which combines
                # into a date in year 1 without complaint.
                given = [bool(pd.notna(v)) for v in (date, start_t, end_t)]

                usable = all(given)
                if usable:
                    start_dt, end_dt, too_long = _entry_span(
                        date, start_t, end_t,
                        stored=None if is_new else (editable.iloc[i]["start_dt"],
                                                    editable.iloc[i]["end_dt"]))
                    usable = not too_long

                if not usable:
                    if is_new:
                        # An untouched blank row is just an unused row; a half-filled one is a
                        # mistake worth saying out loud rather than writing a nonsense span.
                        if any([*given, tags["project"], str(row["Description"] or "").strip()]):
                            incomplete += 1
                        continue
                    # An original row whose Date/Start/End got cleared or mistyped keeps the times
                    # it already had: that should never silently relocate (or delete) a real entry.
                    original = editable.iloc[i]
                    start_dt, end_dt = original["start_dt"], original["end_dt"]
                    incomplete += 1

                # Notes has no input here any more (Description took over) -- an existing
                # row's own stored note must survive an unrelated edit to the same row,
                # rather than being blanked for want of a box to carry it through. A new
                # row has no original to carry, so it simply gets no note.
                orig_notes = "" if is_new else str(editable.iloc[i]["notes"] or "").strip()

                rows.append({
                    "id": orig_ids[i] if not is_new else kd.new_entry_id(),
                    "start": kd.iso_stamp(start_dt), "end": kd.iso_stamp(end_dt),
                    "description": str(row["Description"] or "").strip(),
                    "notes": orig_notes, **tags,
                })

            # Every row the editor was showing is replaced wholesale by what came back, so a
            # ticked row is a row that simply isn't in `rows`. Entries from other weeks, and the
            # running one, are untouched.
            kept = kd.delete_entries(entries, orig_ids)
            updated = pd.concat([kept, pd.DataFrame(rows, columns=kd.TIME_ENTRY_COLS)],
                                ignore_index=True) if rows else kept
            warnings = []
            if overfilled:
                warnings.append("A tag cell holds more than one tag — only the first one is saved.")
            if incomplete:
                warnings.append(
                    f"{incomplete} row(s) were missing a Date, Start or End, or had an End before "
                    f"the Start that would make them longer than {MAX_OVERNIGHT_HOURS} hours. A new "
                    "row like that was skipped; an existing one kept the times it already had.")
            n_deleted = len(orig_ids) - sum(1 for r in rows if r["id"] in set(orig_ids))
            save_entries(updated, f"Saved {len(rows)} entr{'y' if len(rows) == 1 else 'ies'}"
                                  + (f", removed {n_deleted}." if n_deleted else "."),
                         warnings=warnings, then=lambda: _renew_grid("editor"))

        st.caption("Tracked time lives in `Data/time_entries.csv`; the weekly time log every other "
                   "page reads stays `Data/track_time.csv`. The two only meet in the Breakdown tab's "
                   "panel.")

# --- View 2: the breakdown ------------------------------------------------------------------
with tab_break:
    g1, g2, _ = st.columns([1.3, 1.3, 3])
    # _seed, same as the Calendar tab's own controls: hand the default only on the runs the
    # widget's own stored value is missing, so one file doesn't carry two conventions for it.
    level1_label = g1.selectbox("Group by", list(LEVELS), key="tt_level1",
                                persist_state="session", **_seed("tt_level1", index=0))
    level2_label = g2.selectbox("Then by", [NONE_LEVEL] + list(LEVELS), key="tt_level2",
                                persist_state="session", **_seed("tt_level2", index=2))
    level1 = LEVELS[level1_label]
    level2 = LEVELS.get(level2_label) if level2_label != NONE_LEVEL else None
    if level2 == level1:
        level2 = None

    # A slice of the week, asked and answered here only: the calendar still draws the whole
    # week, and the push still sends the whole week. This is for "what did Friday afternoon
    # actually go on", which is a question about one corner of the grid, not a mode the page
    # is in.
    f1, f2, f3 = st.columns([1.6, 2.2, 0.9], vertical_alignment="bottom")
    picked_days = f1.multiselect(
        "Days", options=list(range(7)), key="tt_bd_days", persist_state="session",
        **_seed("tt_bd_days", default=[]),
        format_func=lambda d: f"{DAY_NAMES[d]} {(week_start + pd.Timedelta(d, 'D')).day}",
        placeholder="every day")
    from_t, to_t = f2.slider(
        "Between", min_value=dt.time(0, 0), max_value=dt.time(23, 59),
        step=dt.timedelta(minutes=15), format="HH:mm", key="tt_bd_window",
        persist_state="session",
        **_seed("tt_bd_window", value=(dt.time(0, 0), dt.time(23, 59))))
    from_min = from_t.hour * 60 + from_t.minute
    # The slider can't offer 24:00, so its top notch means "to the end of the day" -- without
    # this, the last minute before midnight would quietly fall outside every unfiltered view.
    to_min = 1440 if to_t >= dt.time(23, 59) else to_t.hour * 60 + to_t.minute
    sliced = bool(picked_days) or from_min > 0 or to_min < 1440

    if f3.button("Reset", key="tt_bd_reset", disabled=not sliced, width="stretch"):
        st.session_state.pop("tt_bd_days", None)
        st.session_state.pop("tt_bd_window", None)
        st.rerun()

    shown = kd.clip_segments(segments, picked_days, from_min, to_min) if sliced else segments
    if sliced:
        day_text = (", ".join(f"{DAY_NAMES[d]} {(week_start + pd.Timedelta(d, 'D')).day}"
                              for d in sorted(picked_days)) if picked_days else "every day")
        window_text = (f"{from_t:%H:%M}–{'24:00' if to_min >= 1440 else f'{to_t:%H:%M}'}"
                       if (from_min or to_min < 1440) else "all day")
        st.info(f"Showing **{day_text}**, **{window_text}** — "
                f"**{kd.format_hm(float(shown['hours'].sum()) if len(shown) else 0.0)}** of the "
                f"week's {kd.format_hm(tracked_hours)}. A stretch crossing the edge of the "
                f"window counts only the part inside it.", icon="🔎")

    grid = kd.tracker_breakdown(shown, level1, level2)
    group_colors = colors_for(level1)

    def cell(hours):
        return (f"{kd.format_hm(hours)}" if hours
                else '<span class="tt-zero">–</span>')

    if not grid["groups"]:
        st.info("Nothing tracked in that slice yet." if sliced else
                "Nothing tracked this week yet — the calendar tab says the same thing with "
                "more space.")
    else:
        head = "".join(f"<th>{DAY_NAMES[d]} {(week_start + pd.Timedelta(d, 'D')).day}</th>"
                       for d in range(7))
        body = []
        for group in grid["groups"]:
            dot = group_colors.get(group["label"], TOKENS["ink3"])
            days = "".join(f"<td>{cell(h)}</td>" for h in group["days"])
            body.append(
                f'<tr class="tt-l1"><td><span class="tt-dot" style="background:{dot}"></span>'
                f'{html.escape(group["label"])}</td>{days}'
                f'<td>{kd.format_hm(group["total"])}</td></tr>')
            for child in group["children"]:
                child_days = "".join(f"<td>{cell(h)}</td>" for h in child["days"])
                body.append(f'<tr class="tt-l2"><td>{html.escape(child["label"])}</td>'
                            f'{child_days}<td>{kd.format_hm(child["total"])}</td></tr>')
        foot = "".join(f"<th>{cell(h)}</th>" for h in grid["day_totals"])
        st.html(
            f'<div class="tt-table-wrap"><table class="tt-table">'
            f'<thead><tr><th>{html.escape(level1_label)}</th>{head}<th>Total</th></tr></thead>'
            f'<tbody>{"".join(body)}</tbody>'
            f'<tfoot><tr><th>Total</th>{foot}<th>{kd.format_hm(grid["total"])}</th></tr></tfoot>'
            f'</table></div>')
        st.caption(f"Hours per day for every {level1_label.lower()}"
                   + (" in the slice above" if sliced else " this week")
                   + (f", split by {level2_label.lower()}." if level2 else ".")
                   + " Ordered by total, so the week reads top-down as where the time went. "
                     "A still-running timer counts the time it has run so far.")

    # Lives in this tab rather than at the page root: this is the view that already sums the
    # week into "where did the time go", so sending it to the time log is the natural next
    # step from here. The push itself still groups by its own fixed project / category /
    # major task / tool / special project shape -- track_time.csv's shape -- regardless of
    # whatever two levels the grid above is grouped by right now.
    st.divider()
    # Same mechanism as the entries editor above: `key=` + `bind="query-params"` makes this
    # a real stateful widget, so every open/close (however triggered) is tracked in
    # st.session_state and mirrored into the URL -- surviving both an ordinary rerun (the
    # edits here write straight into track_time.csv, so the panel needs to stay open and
    # visible while that happens) and the page-switch cull that a plain `key=` alone is
    # vulnerable to.
    push_title = (f"✓ Week of {week_label} is up to date in the time log"
                  if proposals and push_status == "up to date"
                  else f"⬆ Send week of {week_label} to the time log  —  {push_status}")
    with st.expander(push_title,
                     key="tt_push_exp", bind="query-params", expanded=False):
        st.caption(
            "The week's stretches folded into the shape track_time.csv already has: one row "
            "per project / category / major task / tool / special project. Everything here is "
            "a proposal — only ticked rows are written, and you can change the hours, the "
            "Timesheet flag or the note first. Hrs and Min are what gets written: the time log's "
            "figure plus or minus whatever tracked time changed since you last sent that row, "
            "so a figure you corrected stays corrected. New rows and rows with such a change "
            "start ticked. A row that differs from the log with no earlier send on record "
            "starts unticked. \"✓ sent, not in log\" is a row you sent that has since been "
            "removed from the time log: it stays out unless you tick it. Time-log rows the "
            "tracker never sent or matched are left alone, and a timer still running isn't "
            "counted. Afterwards the Overview page's Week editor still has the last word on "
            "every row.")

        if sent_record_error:
            st.warning(f"Couldn't read what was sent before: {sent_record_error}. Until that is "
                       "fixed, a row you deleted from the time log shows as new and ticked, so "
                       "check the ticks before sending.", icon="⚠️")
        if not proposals:
            st.info("Nothing finished to send for this week yet.")
        else:
            STATUS_LABEL = {"new": "➕ new", "changed": "✏️ changed", "same": "✓ already matches",
                            "duplicate": "⚠️ duplicate rows", "removed": "✓ sent, not in log"}
            preview = pd.DataFrame([{
                "Send": p["send"],
                "Status": "⚠️ not filed" if p["unfiled"] else STATUS_LABEL[p["status"]],
                "Project": p["project"] or "—", "Category": p["category"] or "—",
                "Major task": p["major_task"] or "—",
                "Tool/AI": p["tool"] or "—", "Special project": p["special_project"] or "—",
                "Tracked": kd.format_hm(p["hours"]),
                # The same split the Breakdown tab shows, from kd.day_row — a weekly row is
                # only checkable against the week you remember if it says which days it came
                # off. Written as one narrow column rather than seven, so the row still fits.
                "Which days": " · ".join(f"{DAY_NAMES[d]} {kd.format_hm(h)}"
                                         for d, h in enumerate(p["days"]) if h) or "—",
                "In the log now": "—" if p["current_hours"] is None else kd.format_hm(p["current_hours"]),
                "Hrs": p["hrs"], "Min": p["min"],
                "Timesheet": p["current_timesheet"],
                "Notes": (p["current_notes"] if p["row_index"] is not None
                          else "; ".join(p["descriptions"])),
            } for p in proposals])

            # proposals has no single id column -- each is uniquely keyed by the rollup
            # tuple timelog_push_preview matches on. Its rows are rebuilt from `entries`
            # every rerun and sorted by -hours, so any other control on this page that
            # mutates entries can reorder/add/remove rows between a tick landing here and
            # "Write the ticked rows" -- and since this grid writes straight into
            # track_time.csv, a stale positional misattribution here is a wrong number on
            # every page that reads it, not just a local redo. Folding the rollup identity
            # into the key forces a fresh widget the moment the proposal set changes shape --
            # same fix as the entries and calendar-event editors above. hrs/min are folded
            # in too: the push exists to CORRECT the time log, so a previously-typed
            # Hrs/Min must not survive once the underlying tracked hours actually change
            # (e.g. the week's entries were edited elsewhere) -- a new widget forces the
            # freshly recomputed value to win instead of reapplying the stale one by
            # position. current_hours is folded in too: a tick agrees to replace one particular
            # figure, so it must not carry over once the log holds another. So is send, whose
            # default can change while every figure stays put. Hours here are
            # stable while a timer runs (the preview excludes a still-running segment), so
            # this doesn't reset the grid once a second.
            push_sig = "-".join(
                "|".join(str(p.get(f, "")) for f in
                         ("project", "category", "major_task", "tool", "special_project",
                          "hrs", "min", "current_hours", "send"))
                for p in proposals)
            push_key = f"tt_push_{week_start.date()}_{push_sig}_{_grid_rev('push')}"
            edited_preview = st.data_editor(
                preview, num_rows="fixed", width="stretch", hide_index=True,
                key=push_key,
                disabled=["Status", "Project", "Category", "Major task", "Tool/AI",
                          "Special project", "Tracked", "Which days", "In the log now"],
                column_config={
                    "Send": st.column_config.CheckboxColumn("Send", default=False, width="small"),
                    "Hrs": st.column_config.NumberColumn("Hrs", min_value=0, step=1, width="small"),
                    "Min": st.column_config.NumberColumn("Min", min_value=0, max_value=59, step=1,
                                                         width="small"),
                    "Which days": st.column_config.TextColumn(
                        "Which days", width="medium",
                        help="Where these hours came off — the same split the Breakdown tab "
                             "shows. The time log stores one number for the week, so this is "
                             "the only place the days behind it are visible."),
                    "Timesheet": st.column_config.SelectboxColumn("Timesheet", options=["Yes", "No", "N/A"],
                                                                 required=False, width="small"),
                },
            )

            unfiled = [p for p in proposals if p["unfiled"]]
            if unfiled:
                st.warning(
                    f"{len(unfiled)} row(s) are missing a project, category or major task, so "
                    "they start unticked — every chart that colours by category assumes a row "
                    "has all three, and the Week editor refuses a half-filled row for the same "
                    "reason. Fill them in under \"✏️ Edit entries directly\" on the Calendar tab "
                    "(the push will pick the change up), or tick one anyway if a blank really is right.", icon="⚠️")

            dupes = [p for p in proposals if p["status"] == "duplicate"]
            if dupes:
                st.warning(
                    "This week already holds more than one time-log row for "
                    + ", ".join(f"**{p['project'] or '—'} / {p['category'] or '—'} / "
                                f"{p['major_task'] or '—'}**" for p in dupes)
                    + ". There's no single row to update, so these are skipped — merge them in "
                      "the Overview page's Week editor and come back.", icon="⚠️")

            # Read before the button, so what a send would replace is on screen before it
            # is pressed, and follows the ticks and any typed Hrs/Min.
            accepted = kd.accepted_push_rows(proposals, edited_preview)
            ticked = {p["row_index"]: p for p in accepted if p["row_index"] is not None}
            differences, going_down = [], []
            for p in proposals:
                if p["row_index"] is None:
                    continue
                name = " / ".join(p[k] for k in kd.ROLLUP_KEYS if p[k]) or "—"
                logged = kd.format_hm(p["current_hours"])
                new = ticked.get(p["row_index"])
                if new is None:
                    if p["status"] == "changed":
                        differences.append(
                            f"- {name}: the log keeps **{logged}** (tracked "
                            f"{kd.format_hm(p['hours'])}). Tick Send to write "
                            f"{kd.format_hm(p['hrs'] + p['min'] / 60)}.")
                    continue
                written = kd.format_hm(new["hrs"] + new["min"] / 60)
                change = (new["hrs"] * 60 + new["min"]
                          - round(p["current_hours"] * 60))
                if change < 0:
                    last = ("no earlier send on record" if p["sent_min"] is None
                            else f"last sent {kd.format_hm(p['sent_min'] / 60)}")
                    going_down.append(
                        f"- {name}: {last}, tracked now {kd.format_hm(p['hours'])}. Would "
                        f"write **{written}** over {logged}.")
                elif change > 0:
                    differences.append(f"- {name}: **{logged} → {written}** will be written.")
            if going_down:
                st.warning("Time going down in the time log. Untick a row if the time was "
                           "removed by mistake:\n\n" + "\n".join(going_down), icon="⚠️")
            if differences:
                st.info("Hours that differ from the time log:\n\n" + "\n".join(differences),
                        icon="✏️")

            if st.button("⬆ Write the ticked rows to track_time.csv",
                         key=f"tt_push_go_{week_start.date()}", type="primary"):
                if not accepted:
                    st.info("Nothing ticked — nothing written.")
                else:
                    updated_raw, n_up, n_new = kd.apply_timelog_push(timelog_raw, accepted, week_start)
                    try:
                        kd.save_timelog(updated_raw)
                    except PermissionError:
                        st.error("Couldn't save — track_time.csv is open in Excel or another "
                                 "program. Close it and click the button again.")
                    else:
                        try:
                            kd.save_push_record(week_start, accepted)
                        except OSError:
                            st.session_state["tt_flash_warnings"] = [
                                "The time log was written, but what was sent couldn't be "
                                "recorded. Check the ticked rows before the next send."]
                        _renew_grid("push")
                        st.session_state["tt_flash"] = (
                            f"Time log updated — {n_new} row(s) added, {n_up} updated. "
                            "They're on the Overview page's Week tab now.")
                        st.rerun()

