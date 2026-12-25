"""Tools & AI Skills — inventory of the tools, dashboards and AI Skills built, read live
from ../Data/tools.xlsx, with a visual breakdown by type of tool, use, and project origin
plus a filterable gallery and a full-table editor."""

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


def render_tool_card(row, faded=False):
    """`faded=True` (the Deprecated/Evolved section) grays the whole card out via markdown's
    :gray[] rather than real CSS opacity -- Streamlit widgets can't be wrapped in an injected
    <div> across multiple st calls, so this is the robust way to make a card read as secondary."""
    status = _clean(row["Status"])
    retired = status in kd.TOOL_STATUS_OPTIONS and status != ""
    name = _clean(row["Name"])
    title = f"### {name}" if not faded else f"### :gray[{name}]"
    st.markdown(title)
    # "Delivered to"/the independent Delivered flag are shown regardless of Status -- a tool
    # can be handed off to someone externally and *separately* retired internally (or neither,
    # or both; see kd.TOOL_STATUS_OPTIONS' own comment) -- so neither ever gates on `status`.
    status_bits = []
    if status == "Deprecated":
        reason = _clean(row["Why deprecated"])
        status_bits.append("🗃️ Deprecated" + (f" — {reason}" if reason else ""))
    elif status == "Evolved to other tool":
        status_bits.append("🌱 Evolved to other tool")
    delivered_to = _clean(row["Delivered to"])
    if delivered_to:
        status_bits.append(f"📦 Delivered to {delivered_to}")
    elif bool(row.get("Delivered", False)):
        status_bits.append("📦 Delivered")
    # "Active" is independent of Status/Delivered (see TOOL_STATUS_OPTIONS' own comment) --
    # only worth a caption when it's the exception (not active), same as the retirement tag/
    # Delivered only ever show up here when true.
    if not retired and not bool(row.get("Active", True)):
        status_bits.append("⏸️ Not active in ADA use")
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
        st.caption(meta)

    desc_lines = [p.strip() for p in _clean(row["Description"]).split(";") if p.strip()]
    if faded:
        for part in desc_lines:
            st.markdown(f":gray[- {part}]")
        if _clean(row["Limitations"]):
            st.markdown(f":gray[**-** {_clean(row['Limitations'])}]")
        if _clean(row["Future gain"]):
            st.markdown(f":gray[**→** {_clean(row['Future gain'])}]")
    else:
        for part in desc_lines:
            st.markdown(f"- {part}")
        if _clean(row["Limitations"]):
            st.markdown(f":red[**-** {_clean(row['Limitations'])}]")
        if _clean(row["Future gain"]):
            st.markdown(f":blue[**→** {_clean(row['Future gain'])}]")

    steps = kd.parse_tool_steps(row["Steps"])
    if steps:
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
    """The pencil under a tool's card: opens that tool's full record for editing in place,
    renaming included, and saves straight back to tools.xlsx."""
    current = _clean(row["Name"])
    # The row index too, so two rows with the same name can't collide on a widget key.
    key = f"{current}_{row.name}"
    names = sorted({_clean(n) for n in tools_df["Name"] if _clean(n)})

    with st.expander("✏️ Edit this tool"):
        with st.form(f"edit_tool_{key}"):
            new_name = st.text_input("Name", value=current, key=f"tname_{key}")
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
                                       ("Steps", steps)):
                        edited.loc[mask, col] = value
                    try:
                        kd.save_tools(edited)
                    except PermissionError:
                        st.error("Couldn't save — tools.xlsx is open in Excel (or locked by "
                                 "OneDrive). Close it and save again.")
                    else:
                        if clean_name != current:
                            try:
                                kge.rename_development(current, clean_name)
                            except PermissionError:
                                st.session_state["gains_rename_warning"] = (
                                    f"Tool saved, but couldn't rename \"{current}\" to "
                                    f"\"{clean_name}\" in gains.xlsx -- it's open in Excel (or "
                                    "locked by OneDrive). Close it, then change the name by hand in "
                                    "the Project column of its Overview sheet."
                                )
                        # The grid below caches its own edits against the old values.
                        st.session_state.pop("tools_editor", None)
                        st.success("Saved to tools.xlsx. Reloading...")
                        st.rerun()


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

if not len(tools_df):
    st.info("tools.xlsx has no rows yet — add your first tool below.")
else:
    is_retired = tools_df["Status"].astype(str).str.strip().isin(kd.TOOL_STATUS_OPTIONS[1:])
    active_tools = tools_df[~is_retired]
    retired_tools = tools_df[is_retired]

    # --- Overview: headline numbers + breakdown charts --------------------------------------
    # Retired tools (Deprecated or Evolved to other tool) are still on record (full table,
    # editable), but a retired tool isn't part of "what's built and in use" -- the overview/
    # gallery count and chart only active ones, the same way a closed project drops out of the
    # turnaround page's live figures.
    anchor("tools-overview")
    types = active_tools["Type of tool"].astype(str).str.strip()
    n_ai_skills = int(types.str.contains("AI Skill", case=False, na=False).sum())
    built_vals = active_tools["Built in"].astype(str).str.strip().replace("nan", "")
    latest_period = max((v for v in built_vals if v), default="")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Tools built", len(active_tools),
              delta=f"{len(retired_tools)} retired" if len(retired_tools) else None,
              delta_color="off")
    m2.metric("AI Skills", n_ai_skills)
    m3.metric("Tool types", int(types.replace("", pd.NA).nunique(dropna=True)))
    m4.metric(f"Built in {latest_period}" if latest_period else "Built this period",
              int((built_vals == latest_period).sum()) if latest_period else 0)

    timelog_df, *_ = kcache.load_timelog(dark=st.context.theme.type == "dark")
    st.caption("Hours actually spent building each tool/AI Skill, from the personal time "
               "log's Tool/AI name tag. Hover a bar to see which project(s) that time was logged under.")
    st.plotly_chart(kc.fig_hours_by_tool(timelog_df), width="stretch")

    st.caption("Hover a bar to see which tools it covers.")
    c1, c2, c3 = st.columns(3)
    with c1:
        st.plotly_chart(kc.fig_tools_counts(active_tools["Type of tool"], "By type of tool",
                                            PALETTE[0], names=active_tools["Name"]), width="stretch")
    with c2:
        st.plotly_chart(kc.fig_tools_counts(active_tools["Use"], "By use",
                                            PALETTE[2], names=active_tools["Name"]), width="stretch")
    with c3:
        st.plotly_chart(kc.fig_tools_counts(active_tools["Project Origin"], "By project origin",
                                            PALETTE[1], names=active_tools["Name"]), width="stretch")

    # --- Gallery: filterable cards -----------------------------------------------------------
    st.subheader("Gallery", anchor="tools-gallery")
    f1, f2, _ = st.columns([1.2, 1.2, 2])
    type_options = sorted({_clean(v) for v in active_tools["Type of tool"] if _clean(v)})
    use_options = sorted({_clean(v) for v in active_tools["Use"] if _clean(v)})
    type_filter = f1.multiselect("Type of tool", type_options, key="tools_type_filter")
    use_filter = f2.multiselect("Use", use_options, key="tools_use_filter")
    if not READONLY:
        st.caption("Use the ✏️ under a card to edit that tool — changes save to tools.xlsx.")

    shown = active_tools
    if type_filter:
        shown = shown[shown["Type of tool"].astype(str).str.strip().isin(type_filter)]
    if use_filter:
        shown = shown[shown["Use"].astype(str).str.strip().isin(use_filter)]

    if not len(shown):
        st.caption("No tools match the selected filters.")
    cols = st.columns(2)
    for i, (_, row) in enumerate(shown.iterrows()):
        with cols[i % 2]:
            with st.container(border=True):
                render_tool_card(row)
                if not READONLY:
                    render_tool_editor(tools_df, row)
                    kge.render_reuse_editor(_clean(row["Name"]), f"tool{i}", READONLY)

    # --- Retired: same full card, just faded, and out of the counts/charts above ------------
    if len(retired_tools):
        with st.expander(f"🗃️ Retired ({len(retired_tools)})", expanded=False):
            st.caption("No longer the thing to reach for, for whatever reason — kept here "
                       "for the record rather than deleted.")
            dep_cols = st.columns(2)
            for i, (_, row) in enumerate(retired_tools.iterrows()):
                with dep_cols[i % 2]:
                    with st.container(border=True):
                        render_tool_card(row, faded=True)
                        if not READONLY:
                            render_tool_editor(tools_df, row)
                            kge.render_reuse_editor(_clean(row["Name"]), f"dep{i}", READONLY)

# --- Full table ------------------------------------------------------------------------------
st.subheader("All tools", anchor="tools-table")
if READONLY:
    st.dataframe(tools_df, width="stretch", hide_index=True)
else:
    st.caption("Edit any cell, or add a new row (Name is required), then save.")
    edited = st.data_editor(
        tools_df, num_rows="dynamic", width="stretch", key="tools_editor",
        column_config={
            "Name": st.column_config.TextColumn("Name", required=True),
            "Description": st.column_config.TextColumn("Description", width="large"),
            "Status": st.column_config.SelectboxColumn("Status", options=kd.TOOL_STATUS_OPTIONS),
            "Delivered": st.column_config.CheckboxColumn("Delivered", default=False),
            "Delivered to": st.column_config.TextColumn("Delivered to"),
            "Why deprecated": st.column_config.TextColumn("Why deprecated"),
            "Active": st.column_config.CheckboxColumn("Active", default=True),
        },
    )
    if st.button("💾 Save changes to tools.xlsx"):
        # A brand-new row typed in here has no gains-store (gains.xlsx) counterpart yet -- give
        # it one right away, same as every pre-existing tool now has (see pages/9_Data_Health.py's
        # backfill), so this gap can't reopen one new tool at a time.
        #
        # Genuinely new vs. a renamed existing row vs. a deleted one all come from the grid's
        # OWN edited_rows/added_rows/deleted_rows (st.session_state["tools_editor"]), not from
        # diffing Name sets before/after -- a before/after diff can't tell a rename apart from a
        # brand-new tool that happens to share no name with anything on the sheet, and treating
        # a rename as "new" gave the same development a second, blank gains.xlsx row under its
        # new name while the first sat orphaned under the old one (see
        # kge.rename_development's own docstring).
        editor_state = st.session_state.get("tools_editor", {})
        orig_names = tools_df["Name"].astype(str).str.strip()
        renames = []
        for pos, changes in (editor_state.get("edited_rows") or {}).items():
            if "Name" not in changes or pos not in orig_names.index:
                continue
            old, new = orig_names.loc[pos], str(changes["Name"]).strip()
            if old and new and old != new:
                renames.append((old, new))
        new_names = [
            str((r or {}).get("Name", "")).strip()
            for r in (editor_state.get("added_rows") or [])
        ]
        new_names = [n for n in new_names if n]
        deleted_names = [
            orig_names.loc[pos] for pos in (editor_state.get("deleted_rows") or [])
            if pos in orig_names.index and orig_names.loc[pos]
        ]
        name_problem = kd.grid_name_problem(orig_names, edited["Name"], renames)
        if name_problem:
            st.error(name_problem)
        else:
            try:
                kd.save_tools(edited)
            except PermissionError:
                st.error("Couldn't save — tools.xlsx is open in Excel (or locked by OneDrive). "
                         "Close it and click Save again; your edits are still in the table above.")
            else:
                problems = []
                for old, new in renames:
                    try:
                        kge.rename_development(old, new)
                    except PermissionError:
                        problems.append(f"tools.xlsx saved, but couldn't rename \"{old}\" to \"{new}\" "
                                        "in gains.xlsx -- it's open in Excel (or locked by OneDrive). "
                                        "Rename it there by hand once it's closed.")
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
                # row should then be removed or kept as history is the user's call, not a default
                # to guess at (unlike a rename or a genuinely new row, both of which have one
                # obviously-right thing to do).
                if deleted_names:
                    st.session_state["tools_deleted_warning"] = deleted_names
                st.success("Saved. Reloading...")
                st.rerun()
