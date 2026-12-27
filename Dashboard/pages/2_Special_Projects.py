"""Special Projects — goal ratings bubble chart, read live from Special_Projects_Ratings.xlsx.
Shows one reporting year's projects at a time (the "Years" column of that sheet). A year
that has ended can be closed, and is then drawn read-only from the copy kept in
../Data/special_projects_by_year.json.
Click a bubble to open its project card plus a per-project completion checklist (stored in
../Data/special_project_tasks.json, independent of the ratings spreadsheet, and mirrored to
../Data/Special_Projects_Tasks.xlsx -- one sheet per project -- on every edit)."""

import datetime as dt
import hashlib
import json
from functools import partial
from pathlib import Path

import pandas as pd
import streamlit as st
from streamlit.errors import StreamlitAPIException

import kpi_cache as kcache
import kpi_charts as kc
import kpi_data as kd
import kpi_gains_editor as kge
import kpi_style as ks
from kpi_style import anchor, page_nav

st.set_page_config(page_title="Special Projects", page_icon="🎯", layout="wide")
kc.set_theme(dark=st.context.theme.type == "dark")
ks.inject(dark=st.context.theme.type == "dark")
PALETTE = kd.TL_PALETTE_DARK if st.context.theme.type == "dark" else kd.TL_PALETTE

if st.query_params.get("readonly") is not None:
    st.session_state["readonly"] = st.query_params.get("readonly") in ("1", "true", "yes", "True")
READONLY = st.session_state.get("readonly", False)

MAX_TASK_LEVEL = 2  # top level + 2 nested levels


def _clean(value):
    v = "" if pd.isna(value) else str(value).strip()
    return "" if v in ("", "nan", "None") else v


_UNSET = object()  # tells apart "never seeded" from "seeded, and the source is genuinely None"


def _seed(widget_key, **default):
    """The `index=`/`value=` to hand a widget whose own stored value may have been culled by a
    page switch. Streamlit warns when a widget is given BOTH a default and a value already held
    in session_state under its key, so the default is passed only on the runs where that value
    is missing -- which are exactly the runs it exists for. Same helper as the Time Tracker's own
    (pages/8_Time_Tracker.py) -- page modules don't share helpers here, so this is its own copy."""
    return {} if widget_key in st.session_state else default


def _clearable_date(container, label, current, key, **kwargs):
    """A date_input that stays clearable once a date is set -- same Streamlit quirk as Add
    Data's date_or_none: st.date_input only grows a real × next to the calendar icon when the
    *Python-side* `value` it's called with is None, so passing the task's actual start/due
    date there (as render_task_row used to) permanently hides it. `value=None` is passed
    unconditionally instead, and a real `current` is seeded straight into the widget's own
    session state -- still shows pre-filled on load, but keeps the × live. Re-seeded only when
    `current` itself changes (tracked in a shadow "_src" key), so a click on × isn't immediately
    overwritten back to the old date on the very next rerun it triggers -- and also re-seeded
    whenever the widget's own key has gone missing from session_state even though `current`
    hasn't changed: Streamlit drops a widget's session_state entry for any run where that widget
    isn't instantiated (e.g. switching to another page and back), but "_src" is a plain var, not
    a widget key, so it survives -- without this extra check the "only reseed if changed" guard
    would see no change and skip reseeding, leaving the field blank until a full refresh wipes
    "_src" too."""
    src_key = f"{key}_src"
    if key not in st.session_state or st.session_state.get(src_key, _UNSET) != current:
        if current is not None:
            st.session_state[key] = current
        else:
            st.session_state.pop(key, None)
        st.session_state[src_key] = current
    return container.date_input(label, value=None, key=key, **kwargs)


def render_card(row, tasks=(), collab_lookup=None, also_tool=False):
    st.markdown(f"### {'✅ ' if row.get('_finished') else ''}{row['Project']}")

    if row.get("_finished"):
        when = row.get("_completed")
        msg = "**Finished**" + (f" — {when.strftime('%d %b %Y')}" if when else "")
        # Planned-vs-actual: predicted_end on an all-done checklist falls back to the latest
        # planned date overall, i.e. the original plan -- not a moving target re-derived from
        # the finished state.
        planned = kd.predicted_end(tasks) if tasks else None
        if when and planned:
            days = (planned - when).days
            if days > 0:
                drift = f"{days} day{'s' if days != 1 else ''} early"
            elif days < 0:
                drift = f"{-days} day{'s' if days != -1 else ''} late"
            else:
                drift = "on the planned day"
            msg += f" · planned {planned.strftime('%d %b %Y')} · {drift}"
        st.success(msg, icon="✅")

    # Status is a separate axis from "finished" above -- see render_goal_editor's own comment
    # for the full reasoning. The delivery line shows independently of Status, same rule as the
    # Tools page's card: a project can be handed off externally regardless of what Status says.
    status = _clean(row.get("Status"))
    status_bits = ["🛠️ Also a tool"] if also_tool else []
    if status == "Deprecated":
        reason = _clean(row.get("Why deprecated"))
        status_bits.append("🗃️ Deprecated" + (f" — {reason}" if reason else ""))
    elif status == "Evolved to other tool":
        status_bits.append("🌱 Evolved to other tool")
    if bool(row.get("Delivered", False)):
        delivered_to = _clean(row.get("Delivered to"))
        status_bits.append(f"📦 Delivered to {delivered_to}" if delivered_to else "📦 Delivered")
    # "Active" is independent of Status/Delivered (see kd.TOOL_STATUS_OPTIONS' own comment) --
    # only worth a caption when it's the exception (not active), same as the retirement tag/
    # Delivered only ever show up here when true.
    retired = status in kd.TOOL_STATUS_OPTIONS and status != ""
    if not retired and not bool(row.get("Active", True)):
        status_bits.append("⏸️ Not active in ADA use")
    # Collaboration level -- how this project's work was split WITHIN THE ADA TEAM (your own
    # share vs. a colleague's), never about an external facility/collaborator (that's the
    # separate "Facility use / collaboration" flag, edited only on the Gains & Outputs page and
    # not shown here). It lives on the gains store's Overview sheet (a different file, joined by
    # name -- see kd.collaboration_level_by_name/_for), not on this row at all, so it's looked up
    # rather than read straight off `row`. `collab_lookup` is None for a caller that never built
    # one, and collaboration_level_for returns "" for a project with no gains-store row yet --
    # either way this simply shows nothing, same as render_reuse_editor already does for the
    # identical no-row situation, rather than erroring.
    if collab_lookup is not None:
        collab = kd.collaboration_level_for(row["Project"], collab_lookup)
        if collab:
            status_bits.append(f"🤝 {collab} (ADA team)")
    # "Last Updated" is a plain, always-optional date stamp (kd.load_goals already normalizes
    # it to an ISO string, "", or a hand-typed cell's own text when that isn't a date) --
    # shown only when someone has actually set one.
    last_updated = _clean(row.get("Last Updated"))
    if last_updated:
        if not kd.unreadable_goal_date(last_updated):
            last_updated = dt.date.fromisoformat(last_updated).strftime("%d %b %Y")
        status_bits.append(f"🕒 Updated {last_updated}")
    if status_bits:
        st.caption(" · ".join(status_bits))

    stars = " · ".join(
        f"**{label}** {'★' * int(row[label])}"
        for label in ["Development", "Impact", "Maintenance", "Visibility"]
        if pd.notna(row.get(label))
    )
    if stars:
        st.markdown(stars)

    if pd.notna(row.get("Description")) and row["Description"]:
        for part in str(row["Description"]).split(";"):
            part = part.strip()
            if part:
                st.markdown(f"- {part}")

    if pd.notna(row.get("Advantages")) and row["Advantages"]:
        st.markdown(f":green[**+** {row['Advantages']}]")
    if pd.notna(row.get("Limitations")) and row["Limitations"]:
        st.markdown(f":red[**-** {row['Limitations']}]")
    if pd.notna(row.get("Future gain")) and row["Future gain"]:
        st.markdown(f":blue[**→** {row['Future gain']}]")


def _guard_year_change():
    """The year selector's on_change: a switch would drop the ratings table's unsaved edits, so
    the year goes back while there are some."""
    if kge.grid_has_unsaved_edits("goals_editor"):
        st.session_state["sp_year"] = st.session_state["_sp_year_shown"]
        st.session_state["_sp_year_blocked"] = True


def _note_moved(names, year):
    """After a save: say where the projects now outside the shown `year` went."""
    if names:
        st.session_state["sp_year_note"] = (
            ", ".join(f"**{n}**" for n in names) + f" no longer belong{'s' if len(names) == 1 else ''} "
            f"to {year}, so {'it is' if len(names) == 1 else 'they are'} not shown here.")


def _scroll_to_project_card(token):
    """One-shot scroll to the project card, fired only when `token` is non-empty.

    Reuses the Time Tracker's own mechanism directly (`_scroll_to_block_editor`,
    pages/8_Time_Tracker.py) -- same shape, just retargeted at this page's card container
    (keyed "sp_project_card", so Streamlit emits a `.st-key-sp_project_card` class to target).
    The full-width reorg moved the card well below the goals chart -- a bubble click used to
    land right next to its own card; now there's nothing to suggest scrolling down past "All
    special projects" to find it.

    `st.html` content is not iframed, so this script runs directly in the app's own document
    (no `window.parent` hack needed). scrollIntoView, not window.scrollTo: Streamlit's main
    area scrolls inside its own container, not the window, and scrollIntoView finds whichever
    ancestor actually scrolls.

    The call site must call this only once per genuine click-driven selection (see
    `_sync_chart_click`, where `sp_scroll_pending` is set) -- firing on every rerun would yank
    the page back up to the card on an unrelated edit, like typing in the edit form below it.
    `token` is embedded in the emitted markup because Streamlit reuses a DOM node for identical
    content across reruns, and an unchanged node would not re-run its <script>."""
    # json.dumps, not html.escape: the value lands inside a JS string literal, and HTML
    # entities are not decoded inside a <script> block, so html.escape would be both the
    # wrong escaper and no protection. json.dumps emits its own quotes.
    tok = json.dumps(str(token))
    st.html(f"""
    <script>
    (function() {{
        window.__spScrollFired = {tok};
        var panel = document.querySelector(".st-key-sp_project_card");
        if (panel) {{
            panel.scrollIntoView({{behavior: "smooth", block: "start"}});
        }}
    }})();
    </script>
    """, unsafe_allow_javascript=True)


def _sync_chart_click(event, project_names, tracker_key):
    """Turn a chart's selection event into "select this project and scroll to its card".

    Shared by the bubble chart and the all-projects timeline, each with its OWN `tracker_key`:
    both charts keep reporting their selection on every later rerun, so one shared tracker would
    see the two values take turns and re-sync on each run.

    Acts only when this chart's raw click differs from last run -- so a persisted selection never
    stomps a manual dropdown change, and never overrides the scroll the OTHER chart just asked
    for. Plotly toggles a point OFF on a repeat click (confirmed empirically: an EMPTY
    selection), which pops the tracker, so the next reselect counts as new again.

    "No customdata" (the bubble chart's legend-only traces) reads as "no selection"."""
    points = (event or {}).get("selection", {}).get("points", [])
    first_point = points[0] if points else None
    customdata = (first_point.get("customdata") if isinstance(first_point, dict) else None) or []
    if not customdata:
        st.session_state.pop(tracker_key, None)
        return
    # The trace is part of the identity: a timeline project is two overlapping bars.
    raw_click = (first_point.get("curve_number"), str(customdata[0]).strip())
    if raw_click == st.session_state.get(tracker_key):
        return
    st.session_state[tracker_key] = raw_click
    clicked = raw_click[1]
    if clicked in project_names:
        st.session_state["selected_project_name"] = clicked
        # One-shot scroll token, consumed where the card renders. Numbered so that two clicks in
        # a row on the same project still emit different markup (see _scroll_to_project_card).
        st.session_state["_sp_scroll_seq"] = st.session_state.get("_sp_scroll_seq", 0) + 1
        st.session_state["sp_scroll_pending"] = f"{clicked}#{st.session_state['_sp_scroll_seq']}"


def _release_other_chart(tracker_key, generation_key):
    """`on_select` callback: a selection on one chart releases the OTHER chart's.

    A chart left selected would treat the next click on that same point as Plotly's toggle-off,
    so "bubble, timeline bar, same bubble again" did nothing on the third click. A chart's
    selection can't be written from Python, so the other chart gets a new widget key instead,
    which remounts it unselected. A callback because it runs before either chart is drawn."""
    if st.session_state.pop(tracker_key, None) is not None:
        st.session_state[generation_key] = st.session_state.get(generation_key, 0) + 1


def _release_both_charts():
    """`on_change` for the project dropdown: once another project is picked by hand, a click on
    the bar or bubble still selected must count as a new click, not as Plotly's toggle-off."""
    _release_other_chart("_last_raw_click", "_goals_chart_gen")
    _release_other_chart("_last_raw_timeline_click", "_timeline_gen")


def _span_label(start, due):
    """Read-only rendering of a task's planned dates: a range when both are set, a single
    date when only one is, nothing when neither."""
    if start and due:
        return f"📅 {start.strftime('%d %b')} → {due.strftime('%d %b %Y')}"
    if due:
        return f"📅 {due.strftime('%d %b %Y')}"
    if start:
        return f"▶ {start.strftime('%d %b %Y')}"
    return ""


def _task_index(tasks, task_id):
    return next(i for i, t in enumerate(tasks) if t["id"] == task_id)


def _save_tasks(all_tasks):
    """Save and stash any Excel-mirror lock warning so it survives the st.rerun() that
    usually follows (shown and cleared by render_tasks on the next run)."""
    try:
        warning = kd.save_project_tasks(all_tasks)
    except PermissionError:
        ks.store_locked(kd.TASKS_PATH)
        # Stop before the caller's rerun: it would find the same unsaved change and loop.
        st.stop()
    if warning:
        st.session_state["tasks_save_warning"] = warning


RENAME_BLOCKED = (f"Not saved — renaming would leave the checklist behind while "
                  f"Data/{kd.TASKS_PATH.name} can't be read. Fix that file first, or save "
                  "without changing the name.")


def _rerun(charts=False):
    """Redraw after a task edit.

    The checklist lives in an st.fragment, so by default only the checklist is redrawn --
    the page's seven Plotly charts are left alone, which is what made editing feel slow
    (every tick or keystroke re-rendered them all in the browser). Edits that change
    something outside the checklist pass charts=True to redraw the whole page instead: a
    date, a done flag, a deletion, a text edit on a DATED task (start or finish), and any
    change to how many top-level tasks a project on the timeline has (see _on_timeline).
    Task text is also drawn by the "Coming up" / "Behind" panel and both timelines, all of
    which skip undated tasks, so only an undated task's text edit can keep the cheap rerun."""
    if not charts:
        try:
            st.rerun(scope="fragment")
        except StreamlitAPIException:
            # Only legal during a fragment rerun; on a full page run redraw everything.
            pass
    st.rerun()


def _on_timeline(tasks):
    """Whether this project has a bar on the all-projects timeline, i.e. any dated task. That
    bar's label, fill and status count TOP-LEVEL tasks, dated or not, so adding one, or moving
    one in or out of the top level, changes it."""
    return any(kd.task_span(t) != (None, None) for t in tasks)


def _read_only_row(task, key):
    start_date, due_date = kd.task_span(task)
    spacer, done_col, text_col, date_col = st.columns(
        [0.3 + 0.5 * task["level"], 0.4, 7.4, 2.0], vertical_alignment="center",
    )
    done_col.checkbox("Done", value=task["done"], key=key, label_visibility="collapsed", disabled=True)
    text_col.markdown(task["text"] or "*(untitled task)*")
    date_col.markdown(_span_label(start_date, due_date))


def _sections(tasks):
    """Each top-level task with every deeper-level task that follows it, up to the next
    top-level one."""
    sections = []
    for t in tasks:
        if t["level"] == 0 or not sections:
            sections.append([t])
        else:
            sections[-1].append(t)
    return sections


def _section_label(head):
    return ("✅ " if head["done"] else "⬜ ") + (head["text"] or "(untitled task)")


def _task_status(tasks):
    bits = []
    if tasks:
        bits.append(f"**{sum(1 for t in tasks if t.get('done'))}/{len(tasks)}** tasks done")
    pred = kd.predicted_end(tasks)
    if pred:
        bits.append(f"📅 Predicted completion: **{pred.strftime('%d %b %Y')}**")
    return " · ".join(bits)


def render_closed_tasks(tasks, year):
    """A closed year's checklist, as it was stored."""
    st.markdown("#### Tasks for completion")
    if not tasks:
        st.caption("No tasks.")
        return
    st.markdown(_task_status(tasks))
    for section in _sections(tasks):
        with st.expander(_section_label(section[0]), expanded=False):
            for t in section:
                _read_only_row(t, f"closed_done_{year}_{t['id']}")


def render_task_row(all_tasks, project_name, task, structure=False):
    """One checklist row. `structure` adds the four layout buttons (add / outdent / indent /
    delete); they stay off by default because they were the page's main cost -- four buttons
    and four extra columns per task, which is what the browser spends its time mounting.

    Column ratios here are tuned for the FULL-width page (see the stacked project-card layout
    below) -- the panel used to sit in a ~56%-of-page column, where the same ratios read fine;
    stretched across the whole page they left the date pickers comically wide relative to the
    text box. A done task grows a compact second line below the row ("Actual finish",
    `_clearable_date`, same widget planned start/finish already use) rather than a 6th column:
    a 6th column squeezed the already-tight date columns further at every viewport width this
    was tested at (1280px and up), where a second line costs nothing from the row above and
    only appears for the minority of rows that are actually done. It's unconditional on
    `task["done"]`, not gated behind `structure`/"Rearrange" -- that toggle is specifically
    about the structural add/indent/outdent/delete buttons (see its own help text), where the
    finish date is a plain editable fact about the task, same footing as the two planned dates
    that are already always shown."""
    tasks = all_tasks[project_name]
    start_date, due_date = kd.task_span(task)
    indent = 0.3 + 0.5 * task["level"]

    if READONLY:
        _read_only_row(task, f"ro_done_{task['id']}")
        return

    text_ratio = 3.2 if structure else 4.0
    specs = [("spacer", indent), ("done", 0.4), ("text", text_ratio), ("start", 1.6), ("due", 1.6)]
    if structure:
        specs += [("add", 0.5), ("out", 0.5), ("in", 0.5), ("del", 0.5)]
    cols = dict(zip(
        (name for name, _ in specs),
        st.columns([ratio for _, ratio in specs], vertical_alignment="center"),
    ))

    done = cols["done"].checkbox("Done", value=task["done"], key=f"done_{task['id']}", label_visibility="collapsed")
    if done != task["done"]:
        task["done"] = done
        # Stamp the real finish date the moment it's ticked (never backfilled -- a task
        # already done before this field existed just has no done_on, see kd.new_task);
        # clear it again if the tick is undone, since it's no longer true. Editable
        # afterward via the "Actual finish" line below.
        task["done_on"] = dt.date.today().isoformat() if done else None
        _save_tasks(all_tasks)
        _rerun(charts=True)

    text = cols["text"].text_input(
        "Task text", value=task["text"], key=f"text_{task['id']}", label_visibility="collapsed",
        placeholder="Task description",
    )
    if text != task["text"]:
        task["text"] = text
        _save_tasks(all_tasks)
        # Rerun so a top-level task's new text immediately becomes its section heading --
        # without this the heading kept showing the previous text (or "(untitled task)").
        # A dated task's text is also on the panel and timelines (see _rerun).
        _rerun(charts=kd.task_span(task) != (None, None))

    start = _clearable_date(
        cols["start"], "Planned start", start_date, f"start_{task['id']}", label_visibility="collapsed",
        format="DD/MM/YYYY",
        help="Planned START date -- leave empty if not scheduled yet, or click the × next to "
             "the calendar icon to clear a date already set.",
    )
    if start != start_date:
        task["start"] = start.isoformat() if start else None
        _save_tasks(all_tasks)
        _rerun(charts=True)

    due = _clearable_date(
        cols["due"], "Planned finish", due_date, f"due_{task['id']}", label_visibility="collapsed",
        format="DD/MM/YYYY",
        help="Planned FINISH date -- leave empty if not scheduled yet, or click the × next to "
             "the calendar icon to clear a date already set.",
    )
    if due != due_date:
        task["due"] = due.isoformat() if due else None
        _save_tasks(all_tasks)
        _rerun(charts=True)

    if task["done"]:
        # A narrow second line, offset to start under the task text above (same indent + done
        # width as the row's own first two columns) -- not a 6th column squeezing the row.
        # finish_col is given most of the remaining width so the horizontal container inside
        # it never has to wrap: a flex row nested in a too-narrow column wraps its children
        # onto separate lines even with explicit per-child widths (confirmed empirically --
        # the fixed widths only cap how wide each child is allowed to grow, not how little
        # space the column itself may offer them).
        _gap, finish_col = st.columns([indent + 0.4, 10], vertical_alignment="center")
        with finish_col:
            with st.container(horizontal=True, vertical_alignment="center", gap="small"):
                # width="content" on both -- st.caption/date_input default to "stretch" (fill
                # the whole flex item), which left nothing for the second to sit beside and
                # forced it onto its own line even inside this horizontal container.
                st.caption("✅ Finished on", width="content")
                done_on_date = kd.task_done_on_date(task)
                done_on = _clearable_date(
                    st, "Actual finish", done_on_date, f"doneon_{task['id']}",
                    label_visibility="collapsed", format="DD/MM/YYYY", width=175,
                    help="The date this task actually finished -- stamped automatically the "
                         "moment it's ticked done, editable here if that needs correcting. "
                         "Feeds the timeline's \"Actual finish\" marker below.",
                )
        if done_on != done_on_date:
            task["done_on"] = done_on.isoformat() if done_on else None
            _save_tasks(all_tasks)
            _rerun(charts=True)

    if not structure:
        return

    if cols["add"].button("➕", key=f"add_{task['id']}", help="Add a sub-task below this one"):
        end = kd.subtree_end(tasks, _task_index(tasks, task["id"]))
        tasks.insert(end, kd.new_task(level=min(task["level"] + 1, MAX_TASK_LEVEL)))
        _save_tasks(all_tasks)
        _rerun()

    if cols["out"].button("⬅", key=f"out_{task['id']}", help="Outdent", disabled=task["level"] == 0):
        task["level"] = max(task["level"] - 1, 0)
        _save_tasks(all_tasks)
        _rerun(charts=task["level"] == 0 and _on_timeline(tasks))

    idx = _task_index(tasks, task["id"])
    can_indent = idx > 0 and task["level"] < min(tasks[idx - 1]["level"] + 1, MAX_TASK_LEVEL)
    if cols["in"].button("➡", key=f"in_{task['id']}", help="Indent", disabled=not can_indent):
        task["level"] += 1
        _save_tasks(all_tasks)
        _rerun(charts=task["level"] == 1 and _on_timeline(tasks))

    if cols["del"].button("🗑️", key=f"del_{task['id']}", help="Delete (and any sub-tasks)"):
        end = kd.subtree_end(tasks, idx)
        gone = tasks[idx:end]
        del tasks[idx:end]
        # Drop the widget state these rows left in session_state, for every row in the slice
        # (the sub-tree goes with the clicked task). The "_src" shadows are plain keys, which
        # Streamlit never culls, so they'd otherwise linger for the rest of the session.
        for t in gone:
            # "section_" is the section expander's key (render_tasks). It puts nothing in
            # session_state today (no on_change), so this only matters if that ever changes.
            for field in ("done", "text", "section"):
                st.session_state.pop(f"{field}_{t['id']}", None)
            for field in ("start", "due", "doneon"):
                st.session_state.pop(f"{field}_{t['id']}", None)
                st.session_state.pop(f"{field}_{t['id']}_src", None)
        _save_tasks(all_tasks)
        _rerun(charts=True)


@st.fragment
def render_tasks(project_name):
    """Fragment, so ticking a box or typing a task redraws only this panel instead of the
    whole page (which would re-render every chart in the browser on each keystroke)."""
    st.markdown("#### Tasks for completion")
    st.caption("Each row: done · task · **start** · **finish**. "
               "Either date can be left empty.")
    if st.session_state.pop("tasks_save_warning", None):
        st.warning(f"Saved, but couldn't update {kd.TASKS_XLSX_PATH.name} — close it in Excel "
                   "to refresh the mirror on the next edit.", icon="⚠️")
    if st.session_state.pop("tasks_mirror_warning", None):
        st.info(f"The {kd.TASKS_XLSX_PATH.name} mirror is a little behind — close it in Excel "
                "if it's open there, and it'll catch up next time this page loads. Nothing "
                "is lost: the checklists themselves are safely saved.", icon="📄")
    # Checked here too: a fragment rerun doesn't pass through the page-level check.
    all_tasks = ks.load_store(kcache.load_project_tasks, kd.TASKS_PATH)
    if all_tasks is None:
        return
    # .get, not setdefault: merely viewing a project with no checklist must not insert an
    # empty entry that the next save would write to the JSON (and the Excel mirror).
    tasks = all_tasks.get(project_name, [])

    status_line = _task_status(tasks)
    if status_line:
        st.markdown(status_line)

    structure = False
    if not READONLY:
        add_col, mode_col = st.columns([1, 1.4])
        if add_col.button("➕ Add task", key=f"add_top_{project_name}"):
            all_tasks.setdefault(project_name, []).append(kd.new_task(level=0))
            _save_tasks(all_tasks)
            _rerun(charts=_on_timeline(tasks))
        structure = mode_col.toggle(
            "Rearrange", key=f"structure_{project_name}", persist_state="session",
            help="Show the add / indent / outdent / delete buttons on each row. Off by "
                 "default -- they are four extra widgets per task and make the panel slower "
                 "to draw, and day-to-day you only tick boxes and set dates.",
        )

    backwards = [t for t in tasks if kd.task_dates_inconsistent(t)]
    if backwards:
        st.warning(
            f"{len(backwards)} task{'' if len(backwards) == 1 else 's'} finish before they "
            "start — check the dates. The timeline draws them over the span they cover.",
            icon="⚠️",
        )

    if not tasks:
        st.caption("No tasks yet.")
        return

    # Foldable sections, one per top-level task.
    for section in _sections(tasks):
        head = section[0]
        label = _section_label(head)
        # Collapsed by default -- day-to-day the page should read as a compact list of section
        # headers, opening one at a time on click, not every row of every section at once. No
        # special case for a fully-done section (head["done"]): the ✅/⬜ marker in the label
        # already says which needs attention at a glance, so a done section collapsing by
        # default too keeps one consistent rule rather than a second state to learn. (This is
        # a visual-clutter fix, not a render-cost one -- st.expander's content still mounts
        # even while collapsed.)
        # key= on the head task's id, because the label is that task's own text and done mark:
        # without a key the label IS the expander's identity, so editing either one drew a
        # new, collapsed expander and the section shut under the edit.
        with st.expander(label, expanded=False, key=f"section_{head['id']}"):
            for t in section:
                render_task_row(all_tasks, project_name, t, structure=structure)


def render_promotion(row):
    """The tick box that adds this project to the Tools page as a tool. The project itself
    isn't changed: the two share its name, which is what makes them one development. Outside
    the edit form, because a tick inside a form shows nothing until the form is saved."""
    name = str(row["Project"]).strip()
    label = "This project is now also a reusable tool"
    try:
        tools_df, goals_df = kcache.load_tools(), kcache.load_goals()
    except (FileNotFoundError, PermissionError):
        st.caption(f"{kd.TOOLS_PATH.name} can't be read (missing, open in Excel, or locked by "
                   "OneDrive), so this project can't be added to the Tools page right now.")
        return
    if kd.promoted_tool(tools_df, name) is not None:
        st.checkbox(label, value=True, disabled=True, key=f"gpromoted_{name}",
                    help="This can't be unticked. If the tool is no longer wanted, retire it on "
                         "the Tools & AI Skills page (Status, on its card); it keeps its hours.")
        return
    if not st.checkbox(label, key=f"gpromote_{name}",
                       help="Opens a short form that adds it to the Tools & AI Skills page as "
                            "well. The project stays here."):
        return
    try:
        overview = kcache.load_gains_sheets()["Overview"] if kd.GAINS_PATH.exists() else None
    except (FileNotFoundError, PermissionError):
        overview = None  # the save itself refuses while gains.xlsx can't be read
    problem = kge.promotion_problem(name, tools_df, goals_df, overview)
    if problem:
        st.warning(problem, icon="⚠️")
        return
    with st.form(f"promote_goal_{name}"):
        st.caption(f"Adds a tool called **{name}**, copying this project's saved description, "
                   "limitations and future gain. Type of tool, Built in and Use are needed.")
        picked = {}
        for container, col in zip(st.columns(3), ("Type of tool", "Built in", "Use")):
            picked[col] = (container.selectbox(
                col, sorted({_clean(v) for v in tools_df[col]} - {""}), index=None,
                key=f"gpromote_{col}_{name}", accept_new_options=True,
                placeholder="pick one, or type a new value",
            ) or "").strip()
        delivered = st.checkbox(
            "Delivered", value=bool(row.get("Delivered", False)), key=f"gpromote_delivered_{name}",
            help="The tool was handed off to someone outside this workflow. Starts as the "
                 "project has it.",
        )
        delivered_to = st.text_input(
            "Delivered to", value=_clean(row.get("Delivered to")), key=f"gpromote_delto_{name}",
            placeholder="who/what group or person it was handed off to",
            help="Saved either way; shown as delivered only once Delivered is ticked.",
        )
        active = st.checkbox("Active in ADA use", value=True, key=f"gpromote_active_{name}")
        available = st.checkbox(
            "Available to internal users", key=f"gpromote_avail_{name}",
            help="Internal users can get and use it today. Not the same as Delivered "
                 "(handed off outside this workflow).",
        )
        how_to_get = st.text_input(
            "How to get it", key=f"gpromote_how_{name}",
            placeholder="shared folder, repo URL or Claude skill name",
            help="Saved either way; shown only once Available to internal users is ticked.",
        )
        if st.form_submit_button("Create the tool", icon=":material/handyman:"):
            missing = [col for col, value in picked.items() if not value]
            if missing:
                st.error("Not saved: fill in " + ", ".join(missing) + ".")
            elif kge.grid_has_unsaved_edits("goals_editor"):
                st.error(kge.UNSAVED_GRID_MSG)
            else:
                try:
                    problem = kge.promote_project(row, {
                        "type_of_tool": picked["Type of tool"], "built_in": picked["Built in"],
                        "use": picked["Use"], "delivered": delivered,
                        "delivered_to": delivered_to.strip(), "active": active,
                        "available": available, "how_to_get": how_to_get.strip(),
                    })
                except (PermissionError, kd.PartialSaveError) as exc:
                    st.error(kge.save_error_message(exc))
                else:
                    if problem:
                        st.error(problem)
                    else:
                        st.rerun()


def render_close_year(goals_df, year):
    """The form that stores `year` as it is and carries the ticked projects into the next
    one. `goals_df` is the whole sheet."""
    new_year = kd.next_year(year)
    if not st.toggle(f"🔒 Close {year}", key=f"sp_close_{year}"):
        return
    if not TASKS_READABLE:
        st.warning(f"{year} can't be closed while the checklists can't be read.", icon="⚠️")
        return
    try:
        tools_df = kcache.load_tools()
    except (FileNotFoundError, PermissionError):
        st.warning(f"{year} can't be closed while {kd.TOOLS_PATH.name} can't be read (missing, "
                   "open in Excel, or locked by OneDrive).", icon="⚠️")
        return
    with st.form(f"close_year_{year}"):
        st.caption(
            f"Closing keeps {year} as it is now, read-only, and can't be undone here. Projects "
            f"ticked here or already in {new_year} carry on there, with the same checklist and "
            f"gains row, and stay editable. The others stay in {year} only, where they can't be "
            "edited any more."
        )
        carry, already, offered = [], 0, 0
        rows = kd.goals_for_year(goals_df, year)
        # Once the year's unfinished projects have moved on (kd.create_current_year), one that
        # isn't in the new year was taken off it, so closing must not put it back by default. Nor
        # do sample projects move on unless ticked.
        moved_on = year <= kd.LAST_SAMPLE_YEAR or any(new_year in kd.goal_years(years) for years in rows["Years"])
        for _, row in rows.iterrows():
            name = row["Project"]
            state = kd.carry_state(row, new_year)
            if state == "already":
                already += 1
                st.markdown(f"**{name}** — already in {new_year}")
            elif state in ("finished", "retired"):
                st.markdown(f"**{name}** — {state}, stays in {year} only")
            else:
                offered += 1
                if st.checkbox(name, value=not moved_on, key=f"sp_carry_{year}_{state}_{name}"):
                    carry.append(name)
        if moved_on and offered:
            st.caption(f"The projects with a checkbox aren't in {new_year} now. Tick one to add it.")
        if st.form_submit_button(f"Close {year}", icon=":material/lock:"):
            if kge.grid_has_unsaved_edits("goals_editor"):
                st.error(kge.UNSAVED_GRID_MSG)
                return
            try:
                record = kd.year_record(
                    goals_df, year, pd.Timestamp.now().date(), tasks=sched_tasks, tools_df=tools_df,
                    overview=(kcache.load_gains_sheets()["Overview"]
                              if kd.GAINS_PATH.exists() else None),
                    timelog_df=kcache.load_timelog(dark=st.context.theme.type == "dark")[0],
                    retired=kd.retired_tool_lineage(tools_df, kcache.load_expected_gains()),
                )
            except (FileNotFoundError, PermissionError) as exc:
                name = Path(exc.filename).name if exc.filename else "a file the year is copied from"
                st.error(f"Not closed, nothing was changed: {name} can't be read. Close it if "
                         "open in Excel (or wait for OneDrive), then try again.")
                return
            try:
                kd.close_year(goals_df, year, carry, record)
            except (PermissionError, kd.PartialSaveError) as exc:
                st.error(kge.save_error_message(exc))
            except (OSError, ValueError) as exc:
                st.error(f"Not closed: {exc}")
            else:
                for k in [k for k in st.session_state if str(k).startswith("goals_editor")]:
                    del st.session_state[k]
                moved = already + len(carry)  # most moved when the new year was created
                st.session_state["sp_year_note"] = (
                    f"{year} is closed. " + (f"{moved} project{'' if moved == 1 else 's'} "
                                            f"carried on into {new_year}." if moved else
                                            f"No project was carried on into {new_year}."))
                st.rerun()


def render_goal_editor(goals_df, row, year, period_labels, closed_years):
    """Edit everything about the selected special project in place -- including its name,
    which also moves its task checklist so the tasks follow the rename. `goals_df` is the
    whole sheet, every year: saving rewrites the file."""
    old_name = str(row["Project"]).strip()
    type_options = sorted({str(t).strip() for t in goals_df["Type"] if str(t).strip() and str(t) != "nan"})
    current_type = str(row.get("Type") or "").strip()
    field_options = sorted({str(f).strip() for f in goals_df["Field"] if str(f).strip() and str(f) != "nan"})
    current_field = str(row.get("Field") or "").strip()

    # Keys carry the row's content: a keyed widget ignores value=/index= once it has state,
    # so a row changed elsewhere (the grid, Excel) must get new widgets, or saving writes the
    # old values back.
    content = hashlib.md5(repr([row.get(c) for c in kd.GOALS_EDIT_COLS]).encode()).hexdigest()[:8]
    key = f"{old_name}_{content}"
    toggle_key = f"edit_goal_toggle_{old_name}"
    # A successful save below wants to close this panel, but by the time that code runs the
    # toggle has ALREADY been instantiated once THIS run (right below) -- a plain
    # `st.session_state[toggle_key] = False` there raises StreamlitWidgetAlreadyInstantiatedError,
    # and `.pop()` (which doesn't raise) avoids the crash but leaves the toggle's own visual
    # switch stuck showing "on" after the rerun: confirmed in a real browser, not AppTest (which
    # only reads the server-side value and can't see this) -- a `.pop()`'d widget falls back to
    # its default server-side, so the FORM correctly disappears, but Streamlit does not send the
    # frontend an authoritative override for a popped (vs. explicitly assigned) key, so the
    # switch's last-rendered "on" state is left on screen with nothing under it. So the actual
    # close happens here instead, as a plain non-widget flag consumed BEFORE the toggle below is
    # instantiated this run -- confirmed in the same real browser that an explicit assignment
    # made before (never after) a widget's own instantiation both avoids the crash AND properly
    # resyncs its visual state.
    if st.session_state.pop(f"_close_{toggle_key}", False):
        st.session_state[toggle_key] = False

    # A toggle, not an expander: a collapsed expander still mounts every widget inside it in
    # the browser, and this form is nineteen of them (four sliders included). Off by default it
    # costs nothing to draw.
    if not st.toggle("✏️ Edit this project", key=toggle_key):
        return

    try:
        is_tool = kd.promoted_tool(kcache.load_tools(), old_name) is not None
    except (FileNotFoundError, PermissionError):
        is_tool = False

    with st.form(f"edit_goal_{key}"):
        new_name = st.text_input(
            "Project name", value=old_name, key=f"gname_{key}",
            help="Also renames its tool on Tools & AI Skills." if is_tool else None)

        project_year_list = kd.goal_years(row.get("Years"))
        picked_years = st.multiselect(
            "Years", sorted({*kd.project_years(goals_df), *period_labels, year}),
            default=project_year_list, key=f"gyears_{key}", accept_new_options=True,
            placeholder="pick one or more, or type one as 2028",
            help="The reporting years (calendar years) this project belongs to. It "
                 "stays one project, with one checklist, however many it has. A closed year "
                 "can't be added or taken off.",
        )

        type_col, field_col = st.columns(2)
        type_choices = type_options if current_type in type_options else [current_type] + type_options
        picked_type = type_col.selectbox(
            "Type", type_choices,
            index=type_choices.index(current_type) if current_type in type_choices else None,
            key=f"gtype_{key}", accept_new_options=True,
            placeholder="pick one, or type a new type",
            help="Same idea as Tools & AI Skills' own Type of tool -- grows from whatever "
                 "gets typed here, no fixed list.",
        )
        field_choices = field_options if current_field in field_options else [current_field] + field_options
        picked_field = field_col.selectbox(
            "Field", field_choices,
            index=field_choices.index(current_field) if current_field in field_choices else None,
            key=f"gfield_{key}", accept_new_options=True,
            placeholder="e.g. Multiomics, Outreach, Project Management",
            help="Domain tag for this project -- grows from whatever gets typed here, no "
                 "fixed list. Also groups and colours the bubble chart above when that is "
                 "set to colour by Field.",
        )

        def _text(label, col, height=None):
            value = "" if pd.isna(row.get(col)) else str(row.get(col) or "")
            widget_key = f"g{col}_{key}".replace(" ", "")
            if height:
                return st.text_area(label, value=value, key=widget_key, height=height)
            return st.text_input(label, value=value, key=widget_key)

        description = _text("Description (use ';' to split into bullet points)", "Description", height=90)
        advantages = _text("Advantages", "Advantages")
        limitations = _text("Limitations", "Limitations")
        future_gain = _text("Future gain", "Future gain")

        st.caption("Mark the project finished once it is delivered — its bubble then wears "
                   "a green ring and a ✓ on the goals chart.")
        fin_col, when_col = st.columns([1, 1])
        finished = fin_col.checkbox(
            "✅ Project finished", value=bool(row.get("_finished")), key=f"gfin_{key}",
        )
        completed_on = _clearable_date(
            when_col, "Finished on", row.get("_completed"), f"gfindate_{key}",
            format="DD/MM/YYYY",
            help="Only used when the box on the left is ticked -- defaults to today if "
                 "left blank.",
        )

        # Status is a SEPARATE axis from "finished"/Completed above, same shape as the
        # Tools page's own Status: a pure retirement tag -- "Deprecated" (superseded, no
        # longer the thing to reach for, for whatever reason) or "Evolved to other tool"
        # (retired specifically because something else took over -- which tool, still lives
        # on the Reuse sheet's own lineage via the new project's "Grew out of", not here).
        # Delivered is its own independent flag below, handed off to someone outside this
        # workflow -- who, goes under "Delivered to", which stays editable no matter what
        # Status says. The Gains page reads this project as Delivered from that tick or from
        # "Finished"/Completed (kd._decide_state) -- Status here never feeds that call. The axes are all independent and every combination is real: a project can
        # be Deprecated without ever finishing (abandoned/superseded mid-way), finished and
        # only later marked Deprecated (its result superseded after the fact), or finished
        # with no Status set at all -- nothing here gates or clears the other. The field's
        # own label below reads "Retirement status", not the bare column name "Status" --
        # "Status" alone undersold that it also covers "Evolved to other tool", not just
        # outright deprecation; the explanation that used to sit in a caption above this
        # selectbox now lives in the selectbox's own help= tooltip instead.
        current_status = _clean(row.get("Status"))
        status = st.selectbox(
            "Retirement status", kd.TOOL_STATUS_OPTIONS,
            index=kd.TOOL_STATUS_OPTIONS.index(current_status) if current_status in kd.TOOL_STATUS_OPTIONS else 0,
            key=f"gstatus_{key}", format_func=lambda s: s or "(none)",
            help="Separate from \"finished\" above, and a pure retirement tag -- Deprecated "
                 "= superseded, not the thing to reach for anymore; Evolved to other tool = "
                 "retired because something else took over (which tool, is recorded on the "
                 "NEW project/tool's own Reuse & lineage entry, not here). Delivered, below, "
                 "is independent of this tag entirely -- a project can be handed off "
                 "externally and *separately* retired internally, or neither, or both. A "
                 "project can be Deprecated without ever finishing, or finished and only "
                 "later marked Deprecated."
                 + (" This project is also a tool, so Gains & Outputs goes by the tool's own "
                    "Status, not this one." if is_tool else ""),
        )
        why_deprecated = st.text_input(
            "Why deprecated", value=_clean(row.get("Why deprecated")), key=f"gwhy_{key}",
            placeholder="e.g. superseded by X, or no longer needed",
            disabled=status != "Deprecated",
        )
        delivered = st.checkbox(
            "Delivered", value=bool(row.get("Delivered", False)), key=f"gdelivered_{key}",
            help="Handed off to someone outside this workflow -- independent of Status "
                 "above: a project can be Delivered externally and *separately* retired "
                 "internally (Deprecated or Evolved to other tool), or neither, or both. On "
                 "Gains & Outputs it counts as Delivered, and until the project is finished "
                 "also as in use & developing.",
        )
        delivered_to = st.text_input(
            "Delivered to", value=_clean(row.get("Delivered to")), key=f"gdelto_{key}",
            placeholder="who/what group or person it was handed off to",
            help="Saved either way; shown as delivered only once Delivered is ticked.",
        )
        active = st.checkbox(
            "Active in ADA use", value=bool(row.get("Active", True)), key=f"gactive_{key}",
            help="Independent of Status above -- a project can be Delivered externally AND "
                 "still the thing ADA itself keeps reaching for, at the same time.",
        )
        current_last_updated = _clean(row.get("Last Updated"))
        last_updated_value = None
        if current_last_updated:
            try:
                last_updated_value = dt.date.fromisoformat(current_last_updated)
            except ValueError:
                last_updated_value = None
        last_updated = _clearable_date(
            st, "Last Updated", last_updated_value, f"glastupdated_{key}",
            format="DD/MM/YYYY",
        )

        st.caption("Star ratings — Development and Impact place the bubble, Visibility sizes it.")
        s1, s2, s3, s4 = st.columns(4)
        stars = {}
        for col, container in zip(["Development", "Impact", "Maintenance", "Visibility"], (s1, s2, s3, s4)):
            current = pd.to_numeric(row.get(col), errors="coerce")
            stars[col] = container.slider(
                col, 1, 5, int(current) if pd.notna(current) else 1, key=f"gstar{col}_{key}",
            )

        if st.form_submit_button("💾 Save project"):
            clean_name = new_name.strip()
            # Every year's names: checklists and gains rows are found by name alone.
            others = goals_df.loc[goals_df["Project"] != old_name]
            clash = others.loc[[kd.name_taken(clean_name, [n]) for n in others["Project"]]]
            years_text = kd.join_years(kd.goal_years(";".join(picked_years)))
            if not clean_name:
                st.error("Project name can't be empty.")
            elif clean_name != old_name and len(clash):
                st.error(f"Another project is already called \"{clean_name}\" (in "
                         f"{clash.iloc[0]['Years']}) — pick a different name.")
            elif not picked_years:
                st.error("Not saved: pick at least one year.")
            elif kd.unreadable_years(years_text):
                st.error("Not saved: write a year as 2028.")
            elif touched := kd.closed_years_touched(row.get("Years"), years_text, closed_years):
                st.error(f"Not saved: {', '.join(touched)} is closed, so it can't be added to or "
                         "taken off a project's years.")
            elif not kd.name_taken(clean_name, [old_name]) and (problem := kd.shared_name_problem(
                    projects=[(clean_name, old_name)])):
                st.error(problem)
            elif clean_name != old_name and not TASKS_READABLE:
                st.error(RENAME_BLOCKED)
            elif kge.grid_has_unsaved_edits("goals_editor"):
                st.error(kge.UNSAVED_GRID_MSG)
            else:
                edited = goals_df[kd.GOALS_EDIT_COLS].copy()
                mask = edited["Project"].astype(str).str.strip() == old_name
                edited.loc[mask, "Project"] = clean_name
                edited.loc[mask, "Years"] = years_text
                edited.loc[mask, "Type"] = (picked_type or "").strip()
                edited.loc[mask, "Field"] = (picked_field or "").strip()
                edited.loc[mask, "Description"] = description
                edited.loc[mask, "Advantages"] = advantages
                edited.loc[mask, "Limitations"] = limitations
                edited.loc[mask, "Future gain"] = future_gain
                # completed_on can now be None (the date is clearable) -- if the box is
                # ticked but the date was left blank, default to today rather than silently
                # writing a blank Completed, which `_finished` on the next load would read
                # right back as "not finished" even though the checkbox says otherwise.
                edited.loc[mask, "Completed"] = (
                    (completed_on or dt.date.today()).isoformat() if finished
                    else kd.unreadable_goal_date(row.get("Completed"))
                )
                edited.loc[mask, "Status"] = status
                edited.loc[mask, "Why deprecated"] = why_deprecated if status == "Deprecated" else ""
                edited.loc[mask, "Delivered"] = delivered
                edited.loc[mask, "Delivered to"] = delivered_to
                edited.loc[mask, "Active"] = active
                edited.loc[mask, "Last Updated"] = (
                    last_updated.isoformat() if last_updated
                    else kd.unreadable_goal_date(row.get("Last Updated"))
                )
                for col, value in stars.items():
                    edited.loc[mask, col] = value
                try:
                    warning, tool_renames, _ = kge.save_project_sheet(
                        edited, [(old_name, clean_name)] if clean_name != old_name else [])
                except (PermissionError, kd.PartialSaveError) as exc:
                    st.error(kge.save_error_message(exc))
                else:
                    if warning:
                        st.session_state["tasks_save_warning"] = warning
                    if clean_name != old_name:
                        st.session_state["_renamed_to"] = clean_name
                        kge.follow_selection(tool_renames=tool_renames)
                    _note_moved([] if year in kd.goal_years(years_text) else [clean_name], year)
                    # The ratings grid below caches its own edits against the old values.
                    for k in [k for k in st.session_state if str(k).startswith("goals_editor")]:
                        del st.session_state[k]
                    # Close the panel so a successful save is unambiguous. This can't assign
                    # toggle_key directly here (it already rendered True earlier THIS run --
                    # the only way this code path is reached -- and Streamlit raises
                    # StreamlitWidgetAlreadyInstantiatedError on that), and `.pop()` avoids
                    # the crash but leaves the toggle's own visual switch stuck "on" (see the
                    # comment above the toggle for how that was confirmed in a real browser).
                    # So a plain flag is set instead, and consumed -- as a real assignment,
                    # before the toggle's own next instantiation -- at the top of this
                    # function on the very next run this rerun produces.
                    st.session_state[f"_close_{toggle_key}"] = True
                    st.success("Saved. Reloading...")
                    st.rerun()

    render_promotion(row)


# The 0.82rem shrink that used to live here was compensating for the tasks panel sitting in a
# narrow (~56%-of-page) column; now that it's full width (see the stacked project-card layout
# below), there's no cramped space left to compensate for, so it's dropped rather than carried
# forward unchanged.

ks.header("Special Projects",
          "Goal ratings, per-project task checklists, and predicted timelines")
sched_tasks = ks.load_store(
    kcache.load_project_tasks, kd.TASKS_PATH,
    "\"What's next\", the timelines and the checklists are hidden, and a project can't be "
    "renamed.")
TASKS_READABLE = sched_tasks is not None
sched_tasks = sched_tasks or {}
closed_years = ks.load_store(
    kcache.load_closed_years, kd.CLOSED_YEARS_PATH,
    "Without it there is no telling which years are closed, so this page is view-only.")
if closed_years is None:
    READONLY, closed_years = True, {}
# The one definition of the jump links. The flag marks a link whose section is only drawn when
# the shown year has projects, so an empty year leaves it out rather than advertising a target
# that isn't on the page. Written into this slot now so the nav stays at the top of the page;
# the slot is filled once the year's projects are known, below.
PAGE_NAV = [
    ("What's next", "whats-next", True),
    ("Goals chart", "goals-chart", True),
    ("Project card", "project-card", True),
    ("Timeline", "timeline-chart", True),
    ("All projects", "timeline-all", True),
    ("All ratings", "all-ratings", False),
    ("Hours by special project", "hours-by-special-project", True),
    ("By type, field & collaboration", "by-type-and-field", True),
]
nav_slot = st.container()

# --- Overview: headline numbers --------------------------------------------------------------
# Same tiles as the Tools page's own overview (3_Tools.py) -- a quick headcount before the
# actionable "what's next" panel and the goals chart below. The breakdown charts that sit with
# them there are this page's last section instead.
# One by-name join against the gains store's Overview sheet, built once and reused everywhere
# this page shows "Collaboration level" -- how a project's work was split WITHIN THE ADA TEAM
# (your own share vs. a colleague's), never about an external facility/collaborator -- (the
# card, the bubble chart, the breakdown chart below) rather than re-reading/re-joining per
# surface. Deliberately the LIGHT read (kcache's cached wrapper around kd.load_gains_sheets,
# just the raw Overview sheet) rather than kcache.load_expected_gains's much heavier
# `developments` frame -- this only ever needs one column off it. Blank ({}) if gains.xlsx
# can't be read at all (missing/locked) -- every reader of this dict then shows nothing for
# collaboration, same as render_reuse_editor already does for a project with no gains-store row.
try:
    _collab_lookup = kd.collaboration_level_by_name(kcache.load_gains_sheets()["Overview"])
except (FileNotFoundError, PermissionError):
    _collab_lookup = {}

# goals_df is the whole sheet and the only thing ever saved; year_df is what gets shown.
goals_df = kcache.load_goals()
goals_df["_collab_level"] = [
    kd.collaboration_level_for(p, _collab_lookup) for p in goals_df["Project"]
]

periods = ks.load_periods(needed=False)
current = kd.current_year(periods)
year_options = sorted({*kd.project_years(goals_df), current, *closed_years})

# The Planner's "🔗 Open on Special Projects" button (pages/10_Planner.py's
# _special_project_link) parks the project it was clicked from here, then st.switch_page()s --
# a plain query param wouldn't reliably survive the page switch (see that function's own
# docstring). Read before the year selector exists, since the project may be in another year.
open_project = st.session_state.pop("sp_open_project", None)
if open_project in set(goals_df["Project"]):
    years_of = kd.goal_years(goals_df.loc[goals_df["Project"] == open_project, "Years"].iloc[0])
    if st.session_state.get("sp_year", current) not in years_of:
        st.session_state["sp_year"] = current if current in years_of else years_of[-1]
    st.session_state["selected_project_name"] = open_project
    # Same one-shot scroll a bubble click gets (see _sync_chart_click, where
    # sp_scroll_pending is set) -- landing on this page with the right project
    # picked but the card itself still below the fold reads as "it didn't really work".
    st.session_state["sp_scroll_pending"] = open_project

# This page's own key: the shared "selected_period" can sit on a year with no projects.
if st.session_state.get("sp_year") not in year_options:
    st.session_state.pop("sp_year", None)
if len(year_options) > 1:
    year = st.segmented_control(
        "Year", year_options, key="sp_year", persist_state="session", required=True,
        on_change=_guard_year_change, **_seed("sp_year", default=current),
    )
else:
    year = year_options[0]
    st.markdown(f"**Year** {year}")
st.session_state["_sp_year_shown"] = year
if st.session_state.pop("_sp_year_blocked", False):
    st.warning(f"The ratings table below has unsaved changes, so the year stays on {year}. Save "
               "them, or hide the table and discard them, then switch.", icon="⚠️")
year_note = st.session_state.pop("sp_year_note", None)
if year_note:
    st.info(year_note)

closable = None if READONLY else kd.closable_year(goals_df, closed_years, periods)
if closable:
    render_close_year(goals_df, closable)

# A closed year is drawn from its stored copy, read-only. Everything below takes its rows,
# checklists and what comes from other files from there, never from the live ones.
closed = closed_years.get(year)
closed_on = None
if closed:
    READONLY, TASKS_READABLE = True, True
    closed_on = dt.date.fromisoformat(closed["closed_on"])
    st.info(f"{year} was closed on {closed_on.strftime('%d %b %Y')}: this is how it was then, "
            "read-only, and later changes don't show here.", icon="🔒")
    year_df, sched_tasks = kd.closed_year_view(closed)
    _collab_lookup = kd.collaboration_level_by_name(pd.DataFrame(
        {"Project": year_df["Project"], kd.GAIN_COLLAB_COL: year_df["_collab_level"]}))
else:
    year_df = kd.goals_for_year(goals_df, year)
if len(year_df):
    _sp_names = year_df["Project"]
    _sp_started = sum(
        1 for n in _sp_names
        if any(t.get("done") for t in sched_tasks.get(n, []))
    )
    m1, m2, m3 = st.columns(3)
    m1.metric("Special projects", len(year_df))
    m2.metric("Finished", int(year_df["_finished"].sum()))
    m3.metric("Started", _sp_started if TASKS_READABLE else "—")

# --- What's next / what's late, across the year's special projects --------------------------
# First after the headline numbers: this is the one actionable, time-sensitive panel here, so it comes before
# the goals chart and project drill-down rather than being buried under them. Finished projects
# are left out, as in the Planner's own missed-tasks warning, and so is a checklist whose
# project is not in the shown year, since there is no card to open it from.
if TASKS_READABLE and len(year_df) and not closed:
    anchor("whats-next")
    upcoming, overdue = kd.task_schedule(
        kd.open_project_tasks(sched_tasks, year_df), within_days=60)


    def render_schedule(entries, empty_text, late):
        if not entries:
            st.caption(empty_text)
            return
        for e in entries:
            when = (f"{abs(e['days'])} day{'' if abs(e['days']) == 1 else 's'} late" if late
                    else "today" if e["days"] == 0
                    else f"in {e['days']} day{'' if e['days'] == 1 else 's'}")
            colour = "red" if late else "blue"
            st.markdown(
                f"**{e['due'].strftime('%d %b %Y')}** · :{colour}[{when}]  \n"
                f"{e['text']} — *{e['project']}*"
            )


    n1, n2 = st.columns(2)
    with n1:
        st.markdown(f"#### ⏭️ Coming up in 2 months ({len(upcoming)})")
        render_schedule(upcoming, "No dated tasks in the next 2 months — add planned dates to a project's tasks.", late=False)
    with n2:
        st.markdown(f"#### ⚠️ Behind ({len(overdue)})")
        render_schedule(overdue, "Nothing overdue.", late=True)

if len(year_df):
    st.caption(
        "x = Development stars, y = Impact stars, bubble size = Visibility stars, colored by "
        f"{st.session_state.get('goals_color_by', 'Type')} (toggle sits just above the chart). "
        "A bubble's opacity reads how its work was split within the ADA team: full = mostly your "
        "own, half-light = **Collaborative**, lightest = **Minor contribution from me** (an ADA "
        "teammate did most of it) — set on the project's own card, or edited in bulk on the Gains "
        "& Outputs page; a different thing from the separate \"Facility use / collaboration\" "
        "flag, which is about an external facility/collaborator. "
        "The four shaded quadrants read effort against impact (key below the chart). "
        "Maintenance isn't plotted as an axis but shows up on hover alongside each project's "
        "description, advantages and limitations."
    )


def quadrant_key():
    """The four effort/impact quadrants spelled out under the chart -- built from
    kc.GOAL_QUADRANTS so the wording and tints can't drift from what's drawn."""
    items = "".join(
        "<li style='margin:0 0 2px'>"
        f"<span style='display:inline-block;width:9px;height:9px;border-radius:2px;"
        f"background:{tint};opacity:.55;margin-right:6px'></span>"
        f"<b>{label}</b> — {meaning}</li>"
        for label, meaning, _qx, _qy, tint in kc.GOAL_QUADRANTS
    )
    st.html(
        "<ul style='list-style:none;padding:0;margin:-.5rem 0 .8rem;font-size:.8rem;"
        f"opacity:.85;columns:2;column-gap:2rem'>{items}</ul>"
    )

# Editing throttles the Excel mirror (see kd.TASKS_MIRROR_MAX_LAG), so catch it up once
# when the page is first opened in a session rather than on every rerun. This is its own
# session-state key, not "tasks_save_warning" -- nothing was actually SAVED on this pass (no
# edit happened, this just catches a stale mirror up), so re-using that key's save-phrased
# message would tell the user something was saved when it wasn't.
if not READONLY and TASKS_READABLE and not st.session_state.get("_tasks_excel_synced"):
    st.session_state["_tasks_excel_synced"] = True
    if kd.sync_tasks_excel():
        st.session_state["tasks_mirror_warning"] = True

gains_rename_warning = st.session_state.pop("gains_rename_warning", None)
if gains_rename_warning:
    st.warning(gains_rename_warning, icon="⚠️")
goals_deleted_warning = st.session_state.pop("goals_deleted_warning", None)
if goals_deleted_warning:
    deleted, carried = goals_deleted_warning
    message = "Removed from Special_Projects_Ratings.xlsx: " + ", ".join(deleted) + "."
    if carried:
        message += "".join(
            f" The tool **{tool}** carries on by itself on the **Tools & AI Skills** page, with "
            "the same gains row and history." for _, tool in carried)
    others = [n for n in deleted if n not in [project for project, _ in carried]]
    if others:
        message += (
            f" Any gains-store row of {', '.join(others)} was left exactly as it was -- "
            "deleting a project here doesn't remove it from gains.xlsx. Go to **Gains & "
            "Outputs** if you want to decide what happens to that history.")
    st.warning(
        message + " Any task checklist was kept too: it is hidden while no project has that "
        "name, and comes back if one is added again.", icon="⚠️")

with nav_slot:
    page_nav([(label, aid) for label, aid, needs_rows in PAGE_NAV
              if (len(year_df) or not needs_rows) and not (closed and aid == "whats-next")
              and (TASKS_READABLE or aid not in ("whats-next", "timeline-chart", "timeline-all"))])

if not len(year_df):
    st.info(f"No special projects in {year} yet."
            + ("" if READONLY else " Turn on the ratings table below to add the first one."))
else:
    anchor("goals-chart")
    color_by = st.segmented_control(
        "Colour bubbles by", ["Type", "Field"], default="Type",
        key="goals_color_by", persist_state="session", required=True,
    )
    fig = kc.fig_goals_at_a_glance(year_df, color_by=color_by)
    event = st.plotly_chart(
        fig, key=f"goals_chart_{st.session_state.get('_goals_chart_gen', 0)}",
        on_select=partial(_release_other_chart, "_last_raw_timeline_click", "_timeline_gen"),
        selection_mode="points", width="stretch",
        alt="Clickable bubble chart of every special project in the year shown: x is Development effort, y is "
            "Impact, bubble size is Visibility, and colour groups projects by Type or Field. "
            "Bubble opacity shows how the work was split within the ADA team -- full for mostly "
            "one person's own, lighter for more collaborative or team-led work. Click a bubble "
            "to select that project below.",
    )
    quadrant_key()

    project_names = sorted(year_df["Project"].unique())

    # A rename from the edit panel below can't set the selectbox's own session key directly
    # (that widget has already been created by then), so it parks the new name here and the
    # selection follows it on this next run.
    renamed_to = st.session_state.pop("_renamed_to", None)
    if renamed_to in project_names:
        st.session_state["selected_project_name"] = renamed_to

    _sync_chart_click(event, project_names, "_last_raw_click")

    if TASKS_READABLE:
        st.subheader("All special projects", anchor="timeline-all")
        # Pin the axis to the whole reporting year so projects sit on a stable calendar rather
        # than on a window that shifts with whatever dates happen to be set. The chart widens it
        # past the year when a project is planned to finish later, so no bar gets cut off. Leads
        # the stack -- above the project card, its edit forms and the checklist -- as the one
        # glance-able summary across every project, rather than buried under a single project's
        # own detail. It doesn't depend on which project is selected below, so it draws before
        # the selector exists.
        period = kd.year_period(year)
        year_range = (period["start"], period["end"]) if period else None
        st.caption(
            "Each project from the month its first planned task falls in to the month it should "
            "finish, labelled with top-level tasks done (the checklist below counts sub-tasks too); "
            "a red box marks the dates of a late top-level task; "
            "hover a bar for its top-level tasks, click it to open its card. "
            + (f"The axis covers the full {year} reporting year, extended to the "
               "last planned month when a project runs past it. " if period else "")
            + "Projects without planned dates don't appear"
            + ("." if closed else " — add dates to a project's tasks to place it here.")
        )
        timeline_event = st.plotly_chart(
            kc.fig_all_projects_timeline(sched_tasks, project_names, axis_range=year_range,
                                         as_of=closed_on),
            width="stretch", key=f"chart_all_timelines_{st.session_state.get('_timeline_gen', 0)}",
            on_select=partial(_release_other_chart, "_last_raw_click", "_goals_chart_gen"),
            selection_mode="points",
            alt="Clickable horizontal timeline bar for every special project in the year shown, spanning its first "
                "planned task to its predicted finish, with a progress fill for the share of "
                "top-level tasks done and a colour for whether it's complete, on track, or overdue, and a "
                "red box over the dates of each late top-level task. Click a bar to select that "
                "project below.",
        )
        # Read before the selectbox below exists, same as the bubble chart's click above.
        _sync_chart_click(timeline_event, project_names, "_last_raw_timeline_click")

    st.subheader("Project card", anchor="project-card")
    # A project picked in another year, or since deleted, isn't an option here.
    if st.session_state.get("selected_project_name") not in project_names:
        st.session_state.pop("selected_project_name", None)
    selected_name = st.selectbox(
        "Select project", project_names, key="selected_project_name", persist_state="session",
        on_change=_release_both_charts,
        **_seed("selected_project_name", index=0),
    )
    st.caption("Pick a project here, or click its bubble or timeline bar above.")

    row = year_df.loc[year_df["Project"] == selected_name].iloc[0]

    # Full width, stacked -- the card, with its edit forms inside it as on the Tools page, then
    # the checklist and its own per-project predicted timeline.
    if closed:
        also_tool = any(p["also_tool"] for p in closed["projects"]
                        if p["row"]["Project"] == selected_name)
    else:
        try:
            also_tool = kd.promoted_tool(kcache.load_tools(), selected_name) is not None
        except (FileNotFoundError, PermissionError):
            also_tool = False
    with st.container(key="sp_project_card", border=True):
        render_card(row, sched_tasks.get(selected_name, []), _collab_lookup, also_tool)
        if not READONLY:
            render_goal_editor(goals_df, row, year, [p["label"] for p in periods],
                               closed_years)
            # Same control as every Tool card: one development's Reuse row, which is also the
            # one cell the Gains page's lineage tree is drawn from.
            kge.render_reuse_editor(selected_name, "sp", READONLY)
    # One-shot: only fires on a NEW chart click (see _sync_chart_click), never on a rerun from
    # something else on the page, such as typing in the edit form below or a project-tasks edit.
    scroll_token = st.session_state.pop("sp_scroll_pending", None)
    if scroll_token:
        _scroll_to_project_card(scroll_token)

    if TASKS_READABLE:
        with st.container(key="tasks-panel", border=True):
            # Always the trimmed name: checklists are keyed by project name, and keying them
            # by the raw sheet value stranded them whenever the name got trimmed later.
            if closed:
                render_closed_tasks(sched_tasks.get(selected_name, []), year)
            else:
                render_tasks(selected_name)

        anchor("timeline-chart")
        # Stable keys let Streamlit reuse the existing chart elements across reruns instead of
        # tearing them down and rebuilding them in the browser.
        st.plotly_chart(
            kc.fig_task_timeline(sched_tasks.get(selected_name, []), selected_name,
                                 as_of=closed_on),
            width="stretch", key="chart_project_timeline",
            alt=f"Timeline of {selected_name}'s own tasks, each drawn over its planned start-to-due "
                "span with a marker for its actual finish date where one was recorded.",
        )

st.subheader("All ratings", anchor="all-ratings")
# The year's rows, renumbered: the grid reports its edits by row position. `shown` maps them
# back onto the whole sheet, which is what gets saved.
shown = list(year_df.index)
edit_df = year_df[kd.GOALS_EDIT_COLS].reset_index(drop=True)
grid_key = f"goals_editor_{year}"
# Collapsed by default: the editable grid is the heaviest thing on the page to draw, and
# day-to-day editing now happens in the per-project pencil above.
if st.toggle("Show the full ratings table" + ("" if closed else " (add or bulk-edit projects here)"),
             key="show_ratings_table", persist_state="session",
             on_change=kge.guard_grid_toggle, args=("show_ratings_table", "goals_editor")):
    kge.render_grid_hide_blocked("show_ratings_table")
    if READONLY:
        st.dataframe(edit_df, width="stretch", hide_index=True)
    else:
        st.caption("Edit any cell, or add a new row (only Project is required — blank star "
                   "ratings default to 1), then save.")
        # DateColumn needs a real date dtype, not the plain ISO text kd.load_goals keeps
        # these as. Display-only: save_goals writes ISO text back. Kept out of the read-only
        # table above, which shows that text (and any non-date text) as it is.
        for date_col in ("Completed", "Last Updated"):
            edit_df[date_col] = pd.to_datetime(edit_df[date_col], errors="coerce")
        edited = st.data_editor(
            edit_df, num_rows="dynamic", width="stretch", key=grid_key,
            column_config={
                "Type": st.column_config.TextColumn("Type"),
                "Field": st.column_config.TextColumn("Field"),
                "Status": st.column_config.SelectboxColumn("Status", options=kd.TOOL_STATUS_OPTIONS),
                "Delivered": st.column_config.CheckboxColumn("Delivered", default=False),
                "Delivered to": st.column_config.TextColumn("Delivered to"),
                "Why deprecated": st.column_config.TextColumn("Why deprecated"),
                "Active": st.column_config.CheckboxColumn("Active", default=True),
                "Completed": st.column_config.DateColumn("Completed", format="DD/MM/YYYY"),
                "Last Updated": st.column_config.DateColumn("Last Updated", format="DD/MM/YYYY"),
                "Years": st.column_config.TextColumn(
                    "Years", default=year,
                    help="The reporting years the project belongs to, e.g. 2026. Separate "
                         "two with ; A closed year can't be added or taken off."),
            },
        )
        if st.button("💾 Save changes to Special_Projects_Ratings.xlsx"):
            # A brand-new row typed in here has no gains-store (gains.xlsx) counterpart yet
            # -- give it one right away, same as every pre-existing project now has (see
            # pages/9_Data_Health.py's backfill), so this gap can't reopen one project at a time.
            #
            # Genuinely new vs. a renamed existing row vs. a deleted one all come from the
            # grid's OWN edited_rows/added_rows/deleted_rows (st.session_state[grid_key]),
            # not from diffing Project-name sets before/after -- a before/after diff can't
            # tell a rename apart from a brand-new project that happens to share no name
            # with anything on the sheet, and treating a rename as "new" gave the same
            # development a second, blank gains.xlsx row under its new name while the first
            # sat orphaned under the old one (see kge.rename_development's own docstring).
            editor_state = st.session_state.get(grid_key, {})
            orig_names = edit_df["Project"].astype(str).str.strip()
            renames = []
            removed = editor_state.get("deleted_rows") or []
            for pos, changes in (editor_state.get("edited_rows") or {}).items():
                if "Project" not in changes or pos not in orig_names.index or pos in removed:
                    continue
                old, new = orig_names.loc[pos], str(changes["Project"]).strip()
                if old and new and old != new:
                    renames.append((old, new))
            new_names = [
                str((r or {}).get("Project", "")).strip()
                for r in (editor_state.get("added_rows") or [])
            ]
            new_names = [n for n in new_names if n]
            deleted_names = [
                orig_names.loc[pos] for pos in (editor_state.get("deleted_rows") or [])
                if pos in orig_names.index and orig_names.loc[pos]
            ]
            # save_goals drops nameless rows, so a name blanked to spaces would delete the
            # project without the deleted-project notice.
            blank = edited["Project"].fillna("").astype(str).str.strip().isin(["", "nan", "None"])
            # A row left without a year takes the one shown.
            bad_years = [y for v in edited["Years"] for y in kd.unreadable_years(v)]
            edited["Years"] = [kd.join_years(kd.goal_years(v) or [year]) for v in edited["Years"]]
            # A project in two years is one row: deleting it here would delete it there too.
            # A closed year doesn't count: it has its own stored copy.
            shared = [orig_names.loc[pos] for pos in removed
                      if pos in orig_names.index
                      and len(set(kd.goal_years(edit_df.at[pos, "Years"])) - set(closed_years)) > 1]
            # The other years' names, which the table doesn't show.
            hidden = goals_df.drop(index=shown)
            elsewhere = [(n, y) for n, y in zip(hidden["Project"], hidden["Years"])
                         if kd.name_taken(n, [new for _, new in renames] + new_names)]
            merged = kd.merge_year_grid(goals_df, shown, edited, removed)
            locked = [(touched, name) for label, name, years
                      in zip(merged.index, merged["Project"], merged["Years"])
                      if (touched := kd.closed_years_touched(
                          goals_df["Years"].get(label, ""), years, closed_years))]
            name_problem = ("Not saved: a row has an empty project name. Give it a name, or delete "
                            "the row, then save again." if blank.any()
                            else "Not saved: write a year as 2028, and separate two with ; "
                                 f"(not \"{bad_years[0]}\")." if bad_years
                            else f"Not saved: {', '.join(locked[0][0])} is closed, so it can't be "
                                 f"added to or taken off the years of \"{locked[0][1]}\"." if locked
                            else "Not saved: " + ", ".join(f'"{n}"' for n in shared) + " also "
                                 "belongs to another year, so deleting it here would remove it from "
                                 "that year too. To take it out of this year, edit its Years "
                                 "instead. To delete it altogether, first take the other year off "
                                 "its Years and save."
                                 if shared
                            else f"Not saved: \"{elsewhere[0][0]}\" is already a project in "
                                 f"{elsewhere[0][1]}. Give this one a different name." if elsewhere
                            else kd.grid_name_problem(goals_df["Project"], merged["Project"], renames)
                            or kd.shared_name_problem(projects=[
                                (new, old) for old, new in renames
                                if not kd.name_taken(new, [old])
                            ] + [(name, "") for name in new_names]))
            if not name_problem and renames and not TASKS_READABLE:
                name_problem = RENAME_BLOCKED
            if name_problem:
                st.error(name_problem)
            else:
                try:
                    warning, tool_renames, carried = kge.save_project_sheet(
                        kd.keep_unreadable_goal_dates(
                            merged, goals_df,
                            {shown[pos]: changes for pos, changes
                             in (editor_state.get("edited_rows") or {}).items()}),
                        renames,
                        [n for n in deleted_names if not kd.name_taken(n, merged["Project"])])
                except (PermissionError, kd.PartialSaveError) as exc:
                    st.error(kge.save_error_message(exc)
                             + " Your edits are still in the table above.")
                else:
                    if warning:
                        st.session_state["tasks_save_warning"] = warning
                    kge.follow_selection(renames, tool_renames)
                    _note_moved([str(n).strip() for n, y in zip(edited["Project"], edited["Years"])
                                 if year not in kd.goal_years(y)], year)
                    problems = []
                    for name in new_names:
                        try:
                            kge.add_development(name, "Special Project", "", "", "")
                        except PermissionError:
                            problems.append(f"Ratings saved, but couldn't add \"{name}\" to gains.xlsx "
                                            "-- it's open in Excel (or locked by OneDrive). Add it from "
                                            "the Gains & Outputs page once it's closed.")
                    if problems:
                        # Parked, not drawn here: the rerun below would wipe it.
                        st.session_state["gains_rename_warning"] = "\n\n".join(problems)
                    # Deleting a project never removes its gains.xlsx row: whether an orphaned
                    # one should go or stay as history is the user's call, not a default to guess at.
                    # A promoted project's row isn't orphaned: it passes to its tool.
                    if deleted_names:
                        st.session_state["goals_deleted_warning"] = (deleted_names, carried)
                    st.success("Saved. Reloading...")
                    st.rerun()

def _hours_chart(log, retired_tools, promoted, listed):
    st.plotly_chart(
        kc.fig_hours_by_special_project(log, retired_tools, promoted=promoted, listed=listed),
        width="stretch",
        alt="Bar chart of hours actually tracked against each special project, with any "
            "Maintenance time as its own bar beside build time and time from a retired tool "
            "stacked under the project it evolved into, ordered by total hours.",
    )


if len(year_df):
    st.subheader("Hours by special project", anchor="hours-by-special-project")
    hours_caption = ("Hover a bar to see which project(s) that time was logged under, or which "
                     "retired tools it came from.")
if len(year_df) and closed:
    st.caption(f"Hours spent on each special project in {year}, as the time log had them on "
               f"{closed_on.strftime('%d %b %Y')}. {hours_caption}")
    hours = closed["hours"]
    _hours_chart(kd.closed_year_hours(closed), hours["retired"], hours["promoted"], hours["listed"])
elif len(year_df):
    try:
        timelog_df, *_ = kcache.load_timelog(dark=st.context.theme.type == "dark")
    except (FileNotFoundError, PermissionError):
        st.warning("Couldn't read track_time.csv (missing, open in Excel, or locked by OneDrive), "
                   "so this chart is hidden. Refresh this page once it's closed.", icon="⚠️")
    else:
        period = kd.year_period(year)
        if period:
            timelog_df = kd.filter_to_period(timelog_df, period)
        st.caption(f"Hours actually spent on each special project in {year}, from the personal time "
                   f"log's Special project name tag. {hours_caption}")
        try:
            hours_tools = kcache.load_tools()
            retired_tools = kd.retired_tool_lineage(hours_tools, kcache.load_expected_gains())
        except (FileNotFoundError, PermissionError):
            hours_tools = retired_tools = None
        _hours_chart(timelog_df, retired_tools, kd.promoted_pairs(hours_tools), goals_df["Project"])

if len(year_df):
    st.subheader("By type, field & collaboration", anchor="by-type-and-field")
    st.caption("Hover a bar to see which projects make up each slice.")
    c1, c2, c3 = st.columns(3)
    with c1:
        st.plotly_chart(kc.fig_tools_counts(year_df["Type"], "By type",
                                            PALETTE[0], names=year_df["Project"],
                                            noun="project"),
                         width="stretch",
                         alt="Bar chart of special projects counted by Type, each bar listing "
                             "which projects it covers on hover.")
    with c2:
        # Field values are kept literal, not merged (e.g. "Multi-Omics" vs "MultiOmics" are
        # intentionally distinct tags, never merged on a guessed spelling match).
        st.plotly_chart(kc.fig_tools_counts(year_df["Field"], "By field",
                                            PALETTE[1], names=year_df["Project"],
                                            noun="project"),
                         width="stretch",
                         alt="Bar chart of special projects counted by Field (domain tag), each "
                             "bar listing which projects it covers on hover.")
    with c3:
        # How work was split WITHIN THE ADA TEAM (your own share vs. a colleague's) -- never
        # about an external facility/collaborator, which is a separate flag edited elsewhere.
        # Unlike Type/Field, a blank "Collaboration level" is a real, common, meaningful default
        # (mostly your own work) -- not "nothing recorded" -- so it's relabeled before this
        # chart's own blank-bucket handling (fig_tools_counts' "" -> "—") would otherwise lump
        # it in with genuinely missing data.
        _collab_series = year_df["_collab_level"].replace({"": "Mostly mine"})
        st.plotly_chart(kc.fig_tools_counts(_collab_series, "By collaboration (ADA team)",
                                            PALETTE[2], names=year_df["Project"],
                                            noun="project"),
                         width="stretch",
                         alt="Bar chart of special projects counted by how their work was split "
                             "within the ADA team -- mostly one person's own vs. collaborative "
                             "vs. a minor contribution -- each bar listing which projects it "
                             "covers on hover.")
