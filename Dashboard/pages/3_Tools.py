"""Tools & AI Skills — inventory of the tools, dashboards and AI Skills built, read live
from ../Data/tools.xlsx, with a visual breakdown by type of tool, use, and project origin
plus a filterable gallery and a full-table editor."""

import hashlib
import re
from functools import partial

import pandas as pd
import streamlit as st

import kpi_cache as kcache
import kpi_charts as kc
import kpi_data as kd
import kpi_gains_editor as kge
import kpi_style as ks
from kpi_style import anchor, page_nav

st.set_page_config(page_title="Tools & AI Skills", page_icon="🛠️", layout="wide")
kc.set_theme(dark=st.context.theme.type == "dark")
ks.inject(dark=st.context.theme.type == "dark")
PALETTE = kd.TL_PALETTE_DARK if st.context.theme.type == "dark" else kd.TL_PALETTE

if st.query_params.get("readonly") is not None:
    st.session_state["readonly"] = st.query_params.get("readonly") in ("1", "true", "yes", "True")
READONLY = st.session_state.get("readonly", False)


def _clean(value):
    v = str(value).strip()
    return "" if v in ("", "nan", "None") else v


def _md_escape(text):
    """Backslash-escape markdown punctuation so free text like `my_tool*` prints as typed
    instead of formatting (st.markdown reads `_`/`*`/`[`/`:` as syntax). URLs are left
    alone so they stay clickable."""
    parts = re.split(r"(https?://[^\s\[\]<>]+)", text)  # odd positions are the URLs
    return "".join(part if i % 2 else re.sub(r"([\\`*_\[\]<>$~:#])", r"\\\1", part)
                   for i, part in enumerate(parts))


def render_tool_card(row, faded=False, successors=()):
    """`faded=True` (the Deprecated/Evolved section) grays the whole card out via markdown's
    :gray[] rather than real CSS opacity -- Streamlit widgets can't be wrapped in an injected
    <div> across multiple st calls, so this is the robust way to make a card read as secondary."""
    status = _clean(row["Status"])
    retired = status in kd.TOOL_STATUS_OPTIONS[1:]
    name = _md_escape(_clean(row["Name"]))
    title = f"### {name}" if not faded else f"### :gray[{name}]"
    st.markdown(title)
    # "Delivered to"/the independent Delivered flag are shown regardless of Status -- a tool
    # can be handed off to someone externally and *separately* retired internally (or neither,
    # or both; see kd.TOOL_STATUS_OPTIONS' own comment) -- so neither ever gates on `status`.
    status_bits = []
    if status == "Deprecated":
        reason = _md_escape(_clean(row["Why deprecated"]))
        status_bits.append("🗃️ Deprecated" + (f" — {reason}" if reason else ""))
    elif status == "Evolved to other tool":
        status_bits.append("🌱 Evolved to " + (_md_escape(", ".join(successors)) or "other tool"))
    if bool(row.get("Delivered", False)):
        delivered_to = _md_escape(_clean(row["Delivered to"]))
        status_bits.append(f"📦 Delivered to {delivered_to}" if delivered_to else "📦 Delivered")
    if bool(row.get("Available internally", False)):
        how = _md_escape(_clean(row["How to get it"]))
        status_bits.append("🔑 Available to internal users" + (f" — {how}" if how else ""))
    # "Active" is independent of Status/Delivered (see TOOL_STATUS_OPTIONS' own comment) --
    # only worth a caption when it's the exception (not active), same as the retirement tag/
    # Delivered only ever show up here when true.
    if not retired and not bool(row.get("Active", True)):
        status_bits.append("⏸️ Not active in ADA use")
    source = _clean(row[kd.PROMOTED_FROM_COL])
    if source:
        same = kd.name_taken(source, [_clean(row["Name"])])
        status_bits.append("From special project" + ("" if same else f" {_md_escape(source)}"))
    if status_bits:
        st.caption(" · ".join(status_bits))

    meta = " · ".join(
        part for part in (
            _clean(row["Type of tool"]),
            f"built in {_clean(row['Built in'])}" if _clean(row["Built in"]) else "",
            f"use: {_clean(row['Use'])}" if _clean(row["Use"]) else "",
            f"origin: {_clean(row['Project Origin'])}" if _clean(row["Project Origin"]) else "",
        ) if part
    )
    if meta:
        st.caption(_md_escape(meta))

    desc_lines = [_md_escape(p.strip()) for p in _clean(row["Description"]).split(";") if p.strip()]
    limitations = _md_escape(_clean(row["Limitations"]))
    future_gain = _md_escape(_clean(row["Future gain"]))
    if faded:
        for part in desc_lines:
            st.markdown(f":gray[- {part}]")
        if limitations:
            st.markdown(f":gray[**-** {limitations}]")
        if future_gain:
            st.markdown(f":gray[**→** {future_gain}]")
    else:
        for part in desc_lines:
            st.markdown(f"- {part}")
        if limitations:
            st.markdown(f":red[**-** {limitations}]")
        if future_gain:
            st.markdown(f":blue[**→** {future_gain}]")

    steps = kd.parse_tool_steps(row["Steps"])
    if steps:
        # Keyed by the tool: without a key the label is the expander's identity, so two tools
        # with the same step count would share one open/closed state.
        with st.expander(f"Steps breakdown ({len(steps)})",
                         key=f"tool_steps_{row.name}_{_clean(row['Name'])}"):
            st.dataframe(pd.DataFrame(steps, columns=kd.TOOL_STEPS_COLUMNS),
                         hide_index=True, width="stretch")


def pick_or_new(label, options, current, key):
    """One dropdown that also accepts a brand-new value typed into it. Deliberately not a
    dropdown plus a separate text box: inside an st.form, pressing Enter in a text box
    submits the whole form, which would save the record half-filled."""
    choices = sorted({o for o in options if o})
    if current and current not in choices:
        choices = [current] + choices
    value = st.selectbox(
        label, choices, index=choices.index(current) if current in choices else None,
        key=f"{key}_sel", accept_new_options=True, placeholder="pick one, or type a new value",
    )
    return (value or "").strip()


def render_tool_editor(tools_df, row):
    """The "Edit this tool" switch in a tool's card: opens that tool's full record for editing in place,
    renaming included, and saves straight back to tools.xlsx."""
    current = _clean(row["Name"])
    # The row index too, so two rows with the same name can't collide on a widget key. And the
    # row's content: a keyed widget ignores value=/index= once it has state, so a row changed
    # elsewhere (the grid, Excel) must get new widgets, or saving writes the old values back.
    content = hashlib.md5(repr(row.tolist()).encode()).hexdigest()[:8]
    key = f"{current}_{row.name}_{content}"
    names = sorted({_clean(n) for n in tools_df["Name"] if _clean(n)})

    # Keyed without the row's content, unlike the form below, so it stays on after a save.
    if st.toggle("✏️ Edit this tool", key=f"edit_tool_toggle_{row.name}_{current}"):
        with st.form(f"edit_tool_{key}"):
            new_name = st.text_input(
                "Name", value=current, key=f"tname_{key}",
                help="Also renames the special project it came from."
                     if _clean(row[kd.PROMOTED_FROM_COL]) else None)
            description = st.text_area(
                "Description (use ';' to split into bullet points)",
                value=_clean(row["Description"]), height=90, key=f"tdesc_{key}",
            )
            type_of_tool = pick_or_new("Type of tool", tools_df["Type of tool"].map(_clean),
                                       _clean(row["Type of tool"]), f"ttype_{key}")
            built_in = pick_or_new("Built in", tools_df["Built in"].map(_clean),
                                   _clean(row["Built in"]), f"tbuilt_{key}")
            use = pick_or_new("Use", tools_df["Use"].map(_clean), _clean(row["Use"]), f"tuse_{key}")
            origin = pick_or_new("Project Origin", tools_df["Project Origin"].map(_clean),
                                 _clean(row["Project Origin"]), f"torigin_{key}")
            limitations = st.text_area("Limitations", value=_clean(row["Limitations"]), key=f"tlim_{key}")
            future_gain = st.text_area("Future gain", value=_clean(row["Future gain"]), key=f"tgain_{key}")
            steps = st.text_area(
                "Steps breakdown (optional) — one row per line",
                value=_clean(row["Steps"]), key=f"tsteps_{key}", height=100,
                help="One row per line, as Step / How / AI involved?. Paste straight out of "
                     "Excel (tab-separated), or type a row by hand with ' | ' between columns, "
                     "e.g. 'GitHub repo + push | project template + git, on the cluster | No'.",
            )
            st.caption("Status is a pure retirement tag -- Deprecated = still on record, but not "
                       "the thing to reach for anymore, for whatever reason; Evolved to other "
                       "tool = retired specifically because something else took over (which "
                       "tool, is recorded on the NEW tool's own Reuse & lineage entry below, via "
                       "\"Grew out of\" -- not here). Either tag moves this card to its own "
                       "(faded) section below instead of the gallery/overview. Delivered, right "
                       "below, is independent of this tag entirely -- a tool can be handed off "
                       "externally and *separately* retired internally, or neither, or both.")
            current_status = _clean(row["Status"])
            status = st.selectbox(
                "Status", kd.TOOL_STATUS_OPTIONS,
                index=kd.TOOL_STATUS_OPTIONS.index(current_status) if current_status in kd.TOOL_STATUS_OPTIONS else 0,
                key=f"tstatus_{key}", format_func=lambda s: s or "(active)",
            )
            why_deprecated = st.text_input(
                "Why deprecated", value=_clean(row["Why deprecated"]), key=f"tsup_{key}",
                placeholder="e.g. integrated into Template Library, or no longer needed",
                disabled=status != "Deprecated",
            )
            delivered = st.checkbox(
                "Delivered", value=bool(row.get("Delivered", False)), key=f"tdelivered_{key}",
                help="Handed off to someone outside this workflow -- independent of Status "
                     "above: a tool can be Delivered externally and *separately* retired "
                     "internally (Deprecated or Evolved to other tool), or neither, or both.",
            )
            delivered_to = st.text_input(
                "Delivered to", value=_clean(row["Delivered to"]), key=f"tdelto_{key}",
                placeholder="who/what group or person it was handed off to, e.g. Intake Team -- Example Contact",
                help="Saved either way; shown as delivered only once Delivered is ticked.",
            )
            available = st.checkbox(
                "Available to internal users", value=bool(row.get("Available internally", False)),
                key=f"tavail_{key}",
                help="Internal users can get and use it today. Not the same as Delivered "
                     "(handed off outside this workflow).",
            )
            how_to_get = st.text_input(
                "How to get it", value=_clean(row["How to get it"]), key=f"thow_{key}",
                placeholder="shared folder, repo URL or AI Skill name",
                help="Saved either way; shown only once Available to internal users is ticked.",
            )
            active = st.checkbox(
                "Active in ADA use", value=bool(row.get("Active", True)), key=f"tactive_{key}",
                help="Independent of Status above -- a tool can be Delivered externally AND "
                     "still the thing ADA itself keeps reaching for, at the same time.",
            )

            if st.form_submit_button("💾 Save tool"):
                clean_name = new_name.strip()
                others = [n for n in names if n != current]
                if not clean_name:
                    st.error("Name can't be empty.")
                elif clean_name != current and kd.name_taken(clean_name, others):
                    st.error(f"Another tool is already called \"{clean_name}\" — pick a different name.")
                elif not kd.name_taken(clean_name, [current]) and (problem := kd.shared_name_problem(
                        tools=[(clean_name, row[kd.PROMOTED_FROM_COL])])):
                    st.error(problem)
                elif kge.grid_has_unsaved_edits("tools_editor_"):
                    st.error(kge.UNSAVED_GRID_MSG)
                else:
                    edited = tools_df.copy()
                    mask = edited.index == row.name  # by row, not name: names can repeat
                    for col, value in (("Name", clean_name), ("Description", description),
                                       ("Type of tool", type_of_tool), ("Built in", built_in),
                                       ("Use", use), ("Project Origin", origin),
                                       ("Limitations", limitations), ("Future gain", future_gain),
                                       ("Status", status),
                                       ("Why deprecated", why_deprecated if status == "Deprecated" else ""),
                                       ("Delivered", delivered),
                                       ("Delivered to", delivered_to),
                                       ("Active", active),
                                       ("Available internally", available),
                                       ("How to get it", how_to_get),
                                       ("Steps", steps)):
                        edited.loc[mask, col] = value
                    renamed = [(row.name, current, clean_name)] if clean_name != current else []
                    try:
                        warning, project_renames = kge.save_tool_sheet(edited, tools_df, renamed)
                    except (PermissionError, kd.PartialSaveError) as exc:
                        st.error(kge.save_error_message(exc))
                    else:
                        if warning:
                            # Shown by the Special Projects page, whose checklist it is.
                            st.session_state["tasks_save_warning"] = warning
                        # Both pages' selected cards follow the new name on their next run.
                        kge.follow_selection(project_renames,
                                             [(old, new) for _, old, new in renamed])
                        # The grid below caches its own edits against the old values.
                        for k in [k for k in st.session_state if str(k).startswith("tools_editor_")]:
                            del st.session_state[k]
                        st.success("Saved to tools.xlsx. Reloading...")
                        st.rerun()


def select_tool(frame, key, renamed_to=None, placeholder="All tools — pick one to focus"):
    """The clearable "Select tool" dropdown over `frame`'s names; returns the picked row, or None
    when there is none to show. A first visit picks the first name, and so does a pick that is no
    longer on offer (filtered out, retired, renamed in the grid). A box cleared by hand stays
    cleared: its key exists and holds None, unlike a first visit's missing key."""
    names = sorted({_clean(n) for n in frame["Name"] if _clean(n)}, key=str.lower)
    if not names:
        return None
    if renamed_to in names:
        st.session_state[key] = renamed_to
    elif key not in st.session_state or st.session_state[key] not in [None, *names]:
        st.session_state[key] = names[0]
    picked = st.selectbox("Select tool", names, index=None, placeholder=placeholder,
                          key=key, persist_state="session")
    return None if picked is None else frame[frame["Name"].map(_clean) == picked].iloc[0]


def _open_from_list(list_key, select_key, names):
    """Ticking a row in `tool_list` picks that tool in its dropdown. A callback, because the
    dropdown's key can only be written before the dropdown is drawn."""
    rows = st.session_state[list_key]["selection"]["rows"]
    if rows:
        st.session_state[select_key] = names[rows[0]]


def tool_list(frame, select_key):
    """One line per tool, shown while the "Select tool" box over `frame` is cleared."""
    ordered = frame.sort_values("Name", key=lambda s: s.map(_clean).str.lower())
    ordered = ordered[ordered["Name"].map(_clean) != ""]
    table = pd.DataFrame({c: ordered[c].map(_clean) for c in ("Name", "Type of tool", "Use", "Status")})
    # A blank Status only means "not retired": "Active" is its own column, as on the card.
    in_use = ordered["Active"].astype(bool)
    table.loc[(table["Status"] == "") & in_use, "Status"] = "(active)"
    table.loc[(table["Status"] == "") & ~in_use, "Status"] = "(not active)"
    names = table["Name"].tolist()
    # The selection is a row position, so the key names which tool is in which row.
    list_key = f"{select_key}_list_" + "|".join(names)
    st.caption("Tick a row to open that tool's card.")
    st.dataframe(table, hide_index=True, width="stretch", key=list_key,
                 selection_mode="single-row", on_select=partial(_open_from_list, list_key, select_key, names),
                 alt="One line per tool: name, type of tool, use and status.")


def _dismiss_similar(pairs):
    st.session_state["similar_tools_dismissed"] = (
        st.session_state.get("similar_tools_dismissed", []) + pairs)


ks.header("Tools & AI Skills")
page_nav([("Overview", "tools-overview"), ("Gallery", "tools-gallery"), ("All tools", "tools-table")])
st.caption("Everything built along the way — pipelines, dashboards, and AI Skills — read live from tools.xlsx.")

try:
    tools_df = kcache.load_tools()
except FileNotFoundError:
    st.error(f"tools.xlsx not found in {kd.DATA_DIR} — create it with at least the columns: "
             + ", ".join(kd.TOOLS_COLS) + ".")
    st.stop()
except PermissionError:
    st.error("Couldn't read tools.xlsx — it's open in Excel (or locked by OneDrive). "
             "Close it and refresh this page.")
    st.stop()

gains_rename_warning = st.session_state.pop("gains_rename_warning", None)
if gains_rename_warning:
    st.warning(gains_rename_warning, icon="⚠️")
tools_deleted_warning = st.session_state.pop("tools_deleted_warning", None)
if tools_deleted_warning:
    st.warning(
        "Removed from tools.xlsx: " + ", ".join(tools_deleted_warning)
        + ". Their gains-store row(s), if any, were left exactly as they were -- deleting a "
        "tool here doesn't touch gains.xlsx one way or the other. Go to **Gains & Outputs** "
        "if you want to decide what happens to that history.",
        icon="⚠️",
    )
retired_names = tools_df.loc[tools_df["Status"].map(_clean).isin(kd.TOOL_STATUS_OPTIONS[1:]), "Name"]
similar = [] if READONLY else [
    pair for pair in kd.similar_names(tools_df["Name"].map(_clean), retired_names)
    if pair not in st.session_state.get("similar_tools_dismissed", [])]
if similar:
    pairs = "; ".join(f'"{_md_escape(a)}" and "{_md_escape(b)}"' for a, b in similar)
    same = any(a == b for a, b in similar)
    st.warning(
        f"Tools with the same or similar names: {pairs}. If two rows are one tool, delete the "
        "extra one in the full tools table below."
        + (" Where two names are identical, only the first one's card can be opened: rename one if "
           "they are different tools." if same else ""),
        icon="⚠️",
    )
    different = [(a, b) for a, b in similar if a != b]
    if different:
        st.button("They're different tools", on_click=_dismiss_similar, args=(different,),
                  help="Hides this for the rest of the session.")

if not len(tools_df):
    st.info("tools.xlsx has no rows yet." if READONLY else
            "tools.xlsx has no rows yet — turn on \"Show the full tools table\" below to add your "
            "first tool.")
else:
    is_retired = tools_df["Status"].astype(str).str.strip().isin(kd.TOOL_STATUS_OPTIONS[1:])
    active_tools = tools_df[~is_retired]
    retired_tools = tools_df[is_retired]

    # --- Overview: headline numbers + breakdown charts --------------------------------------
    # Retired tools (Deprecated or Evolved to other tool) are still on record (full table,
    # editable), but a retired tool isn't part of "what's built and in use" -- the tiles, the
    # breakdown charts and the gallery cover only active ones, the same way a closed project
    # drops out of the turnaround page's live figures. The hours chart is the exception: time
    # spent on a retired tool is kept, under what it evolved into.
    anchor("tools-overview")
    types = active_tools["Type of tool"].astype(str).str.strip().replace("nan", "")
    # "Tool-AI" is an AI Skill too; the snapshot's tools_panel
    # counts the same way (export_snapshot.py, n_ai).
    n_ai_skills = int(types.str.contains(r"AI Skill|Tool-AI", case=False, na=False).sum())
    built_vals = active_tools["Built in"].astype(str).str.strip().replace("nan", "")
    latest_period = max((v for v in built_vals if v), default="")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Tools built", len(active_tools),
              delta=f"{len(retired_tools)} retired" if len(retired_tools) else None,
              delta_color="off")
    m2.metric("AI Skills", n_ai_skills)
    other_types = sorted({t for t in types[~types.str.contains(r"AI Skill|Tool-AI", case=False)] if t})
    m3.metric("Other tools", len(active_tools) - n_ai_skills,
              help="Active tools that aren't AI Skills" + (f": {', '.join(other_types)}." if other_types else "."))
    m4.metric(f"Built in {latest_period}" if latest_period else "Built this period",
              int((built_vals == latest_period).sum()) if latest_period else 0)

    try:
        timelog_df, *_ = kcache.load_timelog(dark=st.context.theme.type == "dark")
    except (FileNotFoundError, PermissionError):
        st.warning("Couldn't read track_time.csv (missing, open in Excel, or locked by OneDrive), "
                   "so the hours-per-tool chart is hidden. Refresh this page once it's closed.",
                   icon="⚠️")
    else:
        st.caption("Hours actually spent on each tool/AI Skill, from the personal time log's "
                   "Tool/AI name tag, plus all of a promoted tool's special-project time. An "
                   "hour of it that also names another tool is on both bars. Hover a bar to see "
                   "where it came from.")
        try:
            gains = kcache.load_expected_gains()
        except (FileNotFoundError, PermissionError):
            gains = None
        st.plotly_chart(kc.fig_hours_by_tool(timelog_df, kd.retired_tool_lineage(tools_df, gains),
                                             promoted=kd.promoted_pairs(tools_df),
                                             listed=tools_df["Name"]),
                        width="stretch",
                        alt="Bars of personal hours per tool or AI Skill, with build time and "
                            "Maintenance time side by side. A retired tool's time is stacked under "
                            "the tool it evolved into, or gathered in an Evolved or Deprecated bar. A "
                            "promoted tool's special-project time is stacked under its own. A tag "
                            "that is no tool on the list is grey, at the right end. "
                            "Hover a bar to see where its time comes from.")

    st.caption("Hover a bar to see which tools it covers.")
    c1, c2, c3 = st.columns(3)
    with c1:
        st.plotly_chart(kc.fig_tools_counts(active_tools["Type of tool"], "By type of tool",
                                            PALETTE[0], names=active_tools["Name"]), width="stretch",
                        alt="Bars counting active tools by type of tool; the longest bar is the most "
                            "common type. Hover a bar to list its tools.")
    with c2:
        st.plotly_chart(kc.fig_tools_counts(active_tools["Use"], "By use",
                                            PALETTE[2], names=active_tools["Name"]), width="stretch",
                        alt="Bars counting active tools by use; the longest bar is the most common "
                            "use. Hover a bar to list its tools.")
    with c3:
        st.plotly_chart(kc.fig_tools_counts(active_tools["Project Origin"], "By project origin",
                                            PALETTE[1], names=active_tools["Name"]), width="stretch",
                        alt="Bars counting active tools by the project they came from; the longest bar "
                            "is the project that produced the most. Hover a bar to list its tools.")

    # --- Gallery: filterable cards -----------------------------------------------------------
    st.subheader("Gallery", anchor="tools-gallery")
    f1, f2, _ = st.columns([1.2, 1.2, 2])
    type_options = sorted({_clean(v) for v in active_tools["Type of tool"] if _clean(v)})
    use_options = sorted({_clean(v) for v in active_tools["Use"] if _clean(v)})
    type_filter = f1.multiselect("Type of tool", type_options, key="tools_type_filter",
                                 persist_state="session")
    use_filter = f2.multiselect("Use", use_options, key="tools_use_filter",
                                persist_state="session")

    shown = active_tools
    if type_filter:
        shown = shown[shown["Type of tool"].astype(str).str.strip().isin(type_filter)]
    if use_filter:
        shown = shown[shown["Use"].astype(str).str.strip().isin(use_filter)]

    renamed_to = st.session_state.pop("_renamed_tool", None)
    row = select_tool(shown, "tools_selected", renamed_to)
    if shown.empty:
        st.caption("No tools match the selected filters.")
    elif row is None:
        tool_list(shown, "tools_selected")
    else:
        if not READONLY:
            st.caption("Switch on ✏️ in a card to edit that tool — changes save to tools.xlsx.")
        cards = [row]
        # With a filter on, every match is shown: the picked one first, then the rest by name.
        if type_filter or use_filter:
            others = shown.drop(row.name)
            others = others.sort_values("Name", key=lambda s: s.map(_clean).str.lower())
            cards += [other for _, other in others.iterrows()]
        for card in cards:
            with st.container(border=True):
                render_tool_card(card)
                if not READONLY:
                    render_tool_editor(tools_df, card)
                    # By row, so a tool keeps its panel's state wherever its card sits.
                    kge.render_reuse_editor(kd.development_name(card), f"tool{card.name}")

    # --- Retired: same full card, just faded, and out of the counts/charts above ------------
    if len(retired_tools):
        with st.expander(f"🗃️ Retired ({len(retired_tools)})", expanded=False):
            st.caption("No longer the thing to reach for, for whatever reason — kept here "
                       "for the record rather than deleted.")
            row = select_tool(retired_tools, "tools_selected_retired", renamed_to,
                              placeholder="All retired tools — pick one to focus")
            if row is None:
                tool_list(retired_tools, "tools_selected_retired")
            else:
                with st.container(border=True):
                    try:
                        successors = kd.evolved_successors(kcache.load_expected_gains(), _clean(row["Name"]))
                    except (FileNotFoundError, PermissionError):
                        successors = []  # gains.xlsx locked: the tag alone still shows
                    render_tool_card(row, faded=True, successors=successors)
                    if not READONLY:
                        render_tool_editor(tools_df, row)
                        kge.render_reuse_editor(kd.development_name(row), "dep")

# --- Full table ------------------------------------------------------------------------------
st.subheader("All tools", anchor="tools-table")
# Collapsed by default: the editable grid is the heaviest thing on the page to draw, and the
# single per-tool card above (with its own editor) now covers day-to-day editing, so this
# table is only drawn on request.
if st.toggle("Show the full tools table" + ("" if READONLY else " (add or bulk-edit tools here)"),
             key="show_tools_table", persist_state="session",
             on_change=kge.guard_grid_toggle, args=("show_tools_table", "tools_editor_")):
    kge.render_grid_hide_blocked("show_tools_table")
    if READONLY:
        st.dataframe(tools_df, width="stretch", hide_index=True)
    else:
        st.caption("Edit any cell, or add a new row (Name is required), then save.")
        # Pending edits are stored by row position, so the key names which tool is in which row
        # (same shape as kge.render_gain_toggles' row_sig).
        row_sig = "|".join(tools_df["Name"].astype(str))
        grid_key = f"tools_editor_{row_sig}"
        edited = st.data_editor(
            tools_df, num_rows="dynamic", width="stretch", key=grid_key,
            column_config={
                # Not required=True: the browser then holds back a new row with no name, so Save
                # would drop it without the message below.
                "Name": st.column_config.TextColumn("Name"),
                "Description": st.column_config.TextColumn("Description", width="large"),
                "Status": st.column_config.SelectboxColumn("Status", options=kd.TOOL_STATUS_OPTIONS),
                "Delivered": st.column_config.CheckboxColumn("Delivered", default=False),
                "Delivered to": st.column_config.TextColumn("Delivered to"),
                "Why deprecated": st.column_config.TextColumn("Why deprecated"),
                "Active": st.column_config.CheckboxColumn("Active", default=True),
                "Available internally": st.column_config.CheckboxColumn(
                    "Available internally", default=False),
                "How to get it": st.column_config.TextColumn("How to get it"),
                kd.PROMOTED_FROM_COL: st.column_config.TextColumn(kd.PROMOTED_FROM_COL, disabled=True),
                kd.HOURS_FROM_COL: st.column_config.TextColumn(
                    kd.HOURS_FROM_COL, disabled=True,
                    help="The deleted special project this tool was promoted from. Its logged "
                         "hours still count for the tool."),
            },
        )
        if st.button("💾 Save changes to tools.xlsx"):
            # A brand-new row typed in here has no gains-store (gains.xlsx) counterpart yet -- give
            # it one right away, same as every pre-existing tool now has (see pages/9_Data_Health.py's
            # backfill), so this gap can't reopen one new tool at a time.
            #
            # Genuinely new vs. a renamed existing row vs. a deleted one all come from the grid's
            # OWN edited_rows/added_rows/deleted_rows (st.session_state[grid_key]), not from
            # diffing Name sets before/after -- a before/after diff can't tell a rename apart from a
            # brand-new tool that happens to share no name with anything on the sheet, and treating
            # a rename as "new" gave the same development a second, blank gains.xlsx row under its
            # new name while the first sat orphaned under the old one (see
            # kge.rename_development's own docstring).
            editor_state = st.session_state.get(grid_key, {})
            orig_names = tools_df["Name"].astype(str).str.strip()
            renames = []
            renamed_rows = []  # the same renames as (row label, old, new)
            changed = []  # (new name, tag) for renames that are more than a change of capitals
            removed = editor_state.get("deleted_rows") or []
            for pos, changes in (editor_state.get("edited_rows") or {}).items():
                if "Name" not in changes or pos not in orig_names.index or pos in removed:
                    continue
                old, new = orig_names.loc[pos], str(changes["Name"]).strip()
                if old and new and old != new:
                    renames.append((old, new))
                    renamed_rows.append((pos, old, new))
                    if not kd.name_taken(new, [old]):
                        changed.append((new, tools_df.at[pos, kd.PROMOTED_FROM_COL]))
            new_names = [
                str((r or {}).get("Name", "")).strip()
                for r in (editor_state.get("added_rows") or [])
            ]
            new_names = [n for n in new_names if n]
            deleted_names = [
                orig_names.loc[pos] for pos in (editor_state.get("deleted_rows") or [])
                if pos in orig_names.index and orig_names.loc[pos]
            ]
            # save_tools drops nameless rows, so a name blanked to spaces would delete the tool
            # without the "Removed from tools.xlsx" notice.
            if (edited["Name"].map(_clean) == "").any():
                name_problem = ("Not saved: a row has an empty name. Give it a name, or delete the "
                                "row, then save again.")
            else:
                name_problem = (kd.grid_name_problem(orig_names, edited["Name"], renames)
                                or kd.shared_name_problem(
                                    # A new row has no tag: the column is read-only.
                                    tools=changed + [(name, "") for name in new_names])
                                or kd.tool_deletion_problem(tools_df, removed))
            if name_problem:
                st.error(name_problem)
            else:
                try:
                    warning, project_renames = kge.save_tool_sheet(edited, tools_df, renamed_rows)
                except (PermissionError, kd.PartialSaveError) as exc:
                    st.error(kge.save_error_message(exc)
                             + " Your edits are still in the table above.")
                else:
                    if warning:
                        st.session_state["tasks_save_warning"] = warning
                    kge.follow_selection(project_renames, renames)
                    problems = []
                    for name in new_names:
                        try:
                            kge.add_development(name, "Tools", "", "", "")
                        except PermissionError:
                            problems.append(f"tools.xlsx saved, but couldn't add \"{name}\" to gains.xlsx -- "
                                            "it's open in Excel (or locked by OneDrive). Add it from the "
                                            "Gains & Outputs page once it's closed.")
                    if problems:
                        # Parked, not drawn here: the rerun below would wipe it.
                        st.session_state["gains_rename_warning"] = "\n\n".join(problems)
                    # Deleting a tool here never touches gains.xlsx -- whether an orphaned gains-store
                    # row should then be removed or kept as history is the user's call, not a default to
                    # guess at (unlike a rename or a genuinely new row, both of which have one
                    # obviously-right thing to do).
                    if deleted_names:
                        st.session_state["tools_deleted_warning"] = deleted_names
                    st.success("Saved. Reloading...")
                    st.rerun()
