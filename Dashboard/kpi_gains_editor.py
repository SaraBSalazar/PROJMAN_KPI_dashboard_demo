"""Editors for the dashboard-owned gains store (Data/gains.xlsx).

Everything the Gains & Outputs page draws used to be hand-maintained in an Excel workbook that
this dashboard could only ever READ (it carried charts and formulas openpyxl would destroy on
save -- see kd.GAINS_PATH's comment). gains.xlsx replaced it as a plain, writable store, and
these are the controls that write it:

  - render_reuse_editor   -- on every Special Project and Tool card (pages 2 and 3): what user
                             projects fed this development, what it serves, whether it's
                             constant-use, and which other development it grew out of. The last
                             of those is what grows the lineage tree, so the two live in one
                             control rather than two: they are one cell on the Reuse sheet.
  - render_gain_toggles   -- the Gains page's own grid: developments down, gain types across,
                             a checkbox per cell. Also where a new development gets its row.
  - render_audience_editor -- the Overview sheet's 5 audience flags + Output level, same grid
                             shape as render_gain_toggles but one row per development with no
                             gain-type axis.
  - render_value_editor   -- the Value sheet's market-equivalent prices as an editable table.

They all write through kd.save_gains_sheets, which rewrites the whole file: the sheets
cross-reference each other by ID, and a part-written file would leave the page reading a Gains
row for a development Overview no longer lists.

None of them are cached. Reads go through kpi_cache.load_gains_sheets (mtime-keyed, so one read
is shared by all 16 cards on the Tools page rather than one read per card), and a save bumps
that mtime, so the next rerun picks the change up with no explicit cache clearing anywhere.
"""

import zipfile
from functools import partial
from pathlib import Path

import pandas as pd
import streamlit as st

import kpi_cache as kcache
import kpi_data as kd

# What "Category" means on the Overview sheet -- the two series ids are numbered in
# (see kd.next_development_id). Spelled here rather than inline so the Add form and the id
# generator can't drift apart.
CATEGORIES = ["Special Project", "Tools"]

_LOCKED_MSG = ("Couldn't save — gains.xlsx is open in Excel (or locked by OneDrive). Close it "
               "and save again; your edits are still on screen.")


def _clean(value):
    """One cell -> a trimmed string, with pandas' several flavours of empty all collapsing to
    "". Excel round-trips a blank as NaN, a cleared data_editor cell as None, and a
    never-filled object column as the literal "nan", and all three mean the same thing here."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value).strip()
    return "" if text.lower() in ("nan", "none") else text


def _dev_row(name, overview):
    """The Overview row for a live Special Project / tool name, or None if it has no row yet.

    Matched through kd._name_variants, not on the literal text: the gains store and the live
    ratings sheet / tools.xlsx spell a few of these differently on purpose (NAME_ALIASES), and
    an editor that missed those would offer to "add" a development that is already tracked."""
    wanted = kd._name_variants(name)
    for _, row in overview.iterrows():
        if kd._name_variants(row["Project"]) & wanted:
            return row
    return None


def _split_tokens(cell):
    """A "Came from"/"served" cell -> its comma-separated tokens, blanks dropped."""
    return [t.strip() for t in _clean(cell).split(",") if t.strip()]


# --- Reuse + lineage, as one control -------------------------------------------------------

def _project_options(project_lookup):
    """{display label: project id} for every project tag the tracker knows, across all
    reporting periods. The label carries the real title so picking GEN_014 out of a list of
    forty ids is possible; the id is what gets written."""
    options = {}
    for pid in sorted(project_lookup or {}):
        options[kd.project_lookup_label(pid, project_lookup)] = pid
    return options


def _parent_options(overview, tools_df, exclude_id):
    """{display label: token} for everything that could be named as a lineage PARENT.

    Two kinds, deliberately in one list: a development this store already tracks (written as
    its own id, e.g. SP01 -- stable across renames) and a live tool with no row here at all
    (written by name, e.g. variant-highlighter-skill -- which is how a retired tool that a
    tracked development grew out of gets onto the lineage tree without needing gains of its
    own). `exclude_id` keeps a development out of its own parent list, under its id and as a
    tool alike. A promoted tool is tracked under its project's name, whatever it is called."""
    options, seen = {}, set()
    for _, row in overview.iterrows():
        seen |= kd._name_variants(row["Project"])
        if row["ID"] != exclude_id:
            options[f"{row['Project']}  ·  {row['ID']}"] = row["ID"]
    if tools_df is not None:
        for _, tool in tools_df.iterrows():
            name = _clean(tool["Name"])
            if not name or kd._name_variants(kd.development_name(tool)) & seen:
                continue
            options[f"{name}  ·  not tracked here"] = name
    return options


def _labels_for(tokens, options):
    """Pre-select the multiselect: the labels whose token is already in the cell. A token with
    no option at all (a project id since removed from the tracker, a typo from the Excel days)
    is carried through as its own label so saving doesn't silently delete it. st.multiselect
    requires every `default` to be a real option, so _with_unresolved must have added those
    labels to `options` first.

    A lineage-parent token can also be a STALE bare name: _parent_options only offers a tracked
    development under its id-based option (f"{name} · {id}"), never its bare name, the moment it
    gains its own gains-store row -- but a child recorded under the OLD "not tracked here" option
    still has that bare name sitting in its own "Came from" cell (e.g. a tool referenced as a
    lineage parent long before someone ran "Add a gains-store row for all of these" on it).
    Resolved here by matching the token's name variants against every development option's own
    display name, so the pre-selection still lands on the (now id-based) option instead of a
    bogus label st.multiselect would reject outright. Saving afterwards writes the resolved
    token back, which is what self-heals the cell -- no direct Data/ edit needed."""
    by_token = {v: k for k, v in options.items()}
    by_name_variant = {}
    for label, token in options.items():
        if kd._USER_PROJECT_ID_RE.match(str(token)):
            continue  # a project id has no "name" of its own worth aliasing
        display_name = label.rsplit("  ·  ", 1)[0]
        for variant in kd._name_variants(display_name):
            by_name_variant.setdefault(variant, label)
    return [
        by_token.get(t) or by_name_variant.get(kd._norm_name(t)) or t
        for t in tokens
    ]


def _with_unresolved(tokens, options):
    """`options` plus each token none of them resolves, offered as its own label."""
    return {**options, **{label: label for label in _labels_for(tokens, options)
                          if label not in options}}


def _own_default(widget_key, tokens, options):
    """`default=` for one of the two multiselects the copy button can seed -- the row's own
    saved tokens, unless that widget already holds a session_state value of its own.

    Streamlit ignores `default` entirely for a widget whose key is already in session_state
    (and logs a warning for every run that passes both), and session_state is what the copy
    button writes -- so once it has, the row's own tokens are already folded into that value
    and passing them again says nothing. See render_reuse_editor's prefill block."""
    return None if widget_key in st.session_state else _labels_for(tokens, options)


def _save_reuse(dev_id, project_ids, parent_tokens, serves_ids, constant_use,
                collab_level=None):
    """Write one Reuse row back. Both lists go into the SAME "Came from" cell -- user project
    ids and lineage parents are one column by design (kd._classify_lineage_token sorts them
    out on read), with the ids first so the cell still reads naturally in Excel.

    "Came from (n)" is only touched when ids are listed now or were before. A handful of rows
    carry a typed count with no ids ("built out of 1 project, we never wrote down which" -- a
    real tracker collects a few of those), and saving with an empty list must not throw that
    away -- it is real information this editor has no way to recover. A count
    that came WITH ids is cleared along with them.

    `collab_level`, when given (not None), also writes kd.GAIN_COLLAB_COL onto this
    development's OWN Overview row -- a graded tag that otherwise has nothing to do with Reuse,
    folded into this one save because render_reuse_editor's per-card form is where it's edited
    and both sheets go through the same atomic kd.save_gains_sheets call anyway. See
    kd.GAIN_COLLAB_COL's own comment for the other place it's edited: render_audience_editor's
    batch grid on the Gains & Outputs page."""
    sheets = kd.load_gains_sheets()
    reuse = sheets["Reuse"]
    mask = reuse["ID"] == dev_id
    if not mask.any():
        raise KeyError(dev_id)
    # A column that happens to be empty in the file comes back from pandas as float64 (all
    # NaN), and writing text into one row of it is deprecated and will raise in a later
    # pandas. Both of these genuinely hold text -- "User projects served (n)" carries the
    # literal "Constant use" alongside numbers -- so cast up front rather than per write.
    for col in ("Came from: user projects", "Came from (n)", "User projects served: list",
                 "User projects served (n)"):
        if col in reuse.columns:
            reuse[col] = reuse[col].astype(object)
    had_ids = any(kd._USER_PROJECT_ID_RE.match(t) for t in
                  _split_tokens(reuse.loc[mask, "Came from: user projects"].iloc[0]))
    reuse.loc[mask, "Came from: user projects"] = ", ".join(project_ids + list(parent_tokens))
    reuse.loc[mask, "User projects served: list"] = ", ".join(serves_ids)
    if project_ids:
        reuse.loc[mask, "Came from (n)"] = len(project_ids)
    elif had_ids:
        reuse.loc[mask, "Came from (n)"] = ""
    reuse.loc[mask, "User projects served (n)"] = (
        "Constant use" if constant_use else (len(serves_ids) if serves_ids else "")
    )
    if collab_level is not None:
        overview = sheets["Overview"]
        overview[kd.GAIN_COLLAB_COL] = overview[kd.GAIN_COLLAB_COL].astype(object)
        overview.loc[overview["ID"] == dev_id, kd.GAIN_COLLAB_COL] = collab_level
    kd.save_gains_sheets(sheets)


def _live_rows(name, tools_df, goals_df):
    """(tools.xlsx row, ratings row) for a live tool / Special Project NAME, matched through
    kd._name_variants; None for a table that doesn't know it."""
    wanted = kd._name_variants(name)

    def first_match(df, name_col, name_of):
        if df is None or name_col not in getattr(df, "columns", []):
            return None
        return next((row for _, row in df.iterrows()
                     if kd._name_variants(name_of(row)) & wanted), None)

    return (first_match(tools_df, "Name", kd.development_name),
            first_match(goals_df, "Project", lambda row: row["Project"]))


def _is_retired(name, tools_df, goals_df):
    """True if a live tool / Special Project is tagged Deprecated or Evolved to other tool --
    the Gains page's rule, so a promoted one is judged by its tool's tag alone."""
    tool, project = _live_rows(name, tools_df, goals_df)
    if tool is not None and kd._clean_text(tool.get(kd.PROMOTED_FROM_COL)):
        project = None
    return any(kd._norm_name(_clean(row.get("Status"))) in kd._RETIREMENT_TAGS
               for row in (tool, project) if row is not None)


def _live_facts(name, tools_df, goals_df):
    """(delivered, delivered_to) for a live tool / Special Project NAME -- tools.xlsx first,
    then the ratings sheet, matched through kd._name_variants. The same two live columns
    kd._parent_live_facts reads for the lineage tree's hover text; read here because
    "Delivered" lives only in those live tables, never in the gains store.

    A promoted development (kd.PROMOTED_FROM_COL) has a row in both, so it is Delivered if
    either says so, and the tool's "Delivered to" comes first. Any other name is realistically
    in one table only, and the first match answers.

    Returns (False, "") for a name neither table knows -- which is also the honest answer for
    a parent that simply has nothing to hand down."""
    tool, project = _live_rows(name, tools_df, goals_df)
    rows = [row for row in (tool, project) if row is not None]
    if tool is None or not kd._clean_text(tool.get(kd.PROMOTED_FROM_COL)):
        rows = rows[:1]
    # An unticked row's "Delivered to" is only a planned recipient.
    delivered = [row for row in rows if bool(row.get("Delivered", False))]
    recipients = (_clean(row.get("Delivered to")) for row in delivered)
    return bool(delivered), next((r for r in recipients if r), "")


def _parent_carryover(parent_tokens, overview, reuse_sheet, tools_df, goals_df):
    """What a set of RETIRED lineage parents has to hand down to the child that replaced them,
    as {"projects", "serves", "delivered", "delivered_to", "names"} -- MERGED with whatever the
    child already has (the caller adds these to the child's own current picks, never replacing
    them), since the same real user project can legitimately sit on both rows.

    Two source shapes, deliberately both supported (a parent is usually the second kind):

      - a parent this store TRACKS (token is its id, e.g. SP01) -- its own Reuse row supplies
        the "Built out of" and "Benefits" lists, user-project ids only; a lineage parent named
        in the same cell is its own grandparent story and is NOT carried down a second level.
      - a parent with NO row here (token is a bare name, e.g. variant-highlighter-skill) -- no
        Reuse row exists to read lists from, so it contributes only what it does have: its
        live Delivered / "Delivered to" facts. Whatever a parent hasn't got simply isn't
        copied; it never blanks anything on the child.

    Delivered is read from the LIVE table for both shapes, by name, for the same reason: it is
    a tools.xlsx / ratings column, independent of Status and of anything in the gains store
    (see kd.TOOL_STATUS_OPTIONS). This is a plain snapshot of what the parents read right now
    -- nothing links the rows afterwards, and re-clicking is what refreshes it."""
    projects, serves, names = [], [], []
    delivered, delivered_to = False, ""
    for token in parent_tokens:
        tracked = overview.loc[overview["ID"] == token]
        if len(tracked):
            name = _clean(tracked.iloc[0]["Project"])
            parent_reuse = reuse_sheet.loc[reuse_sheet["ID"] == token]
            if len(parent_reuse):
                parent_reuse = parent_reuse.iloc[0]
                projects += [t for t in _split_tokens(parent_reuse["Came from: user projects"])
                             if kd._USER_PROJECT_ID_RE.match(t)]
                serves += [t for t in _split_tokens(parent_reuse["User projects served: list"])
                           if kd._USER_PROJECT_ID_RE.match(t)]
        else:
            name = token  # untracked: the live tracker is the only thing that knows it
        names.append(name)
        parent_delivered, parent_delivered_to = _live_facts(name, tools_df, goals_df)
        delivered = delivered or parent_delivered
        delivered_to = delivered_to or parent_delivered_to
    return {
        "projects": list(dict.fromkeys(projects)),
        "serves": list(dict.fromkeys(serves)),
        "delivered": delivered,
        "delivered_to": delivered_to,
        "names": list(dict.fromkeys(names)),
    }


# --- Unsaved edits in a page's bulk grid ----------------------------------------------------
# The Tools and Special Projects pages each have one bulk grid (`grid_key` is its key, or the
# prefix of it) behind a toggle. Hiding the grid, or any other save that rewrites its file,
# drops the edits waiting in it.

UNSAVED_GRID_MSG = ("Not saved: the full table further down the page has unsaved changes, and "
                    "saving here would lose them. Save or discard those first, then save again.")


def grid_has_unsaved_edits(grid_key):
    return any(
        state.get("edited_rows") or state.get("deleted_rows") or any(state.get("added_rows") or [])
        for state in (st.session_state[k] for k in st.session_state if str(k).startswith(grid_key))
    )


def guard_grid_toggle(toggle_key, grid_key):
    """The grid toggle's on_change: switches it back on while the grid holds unsaved edits."""
    if not st.session_state[toggle_key] and grid_has_unsaved_edits(grid_key):
        st.session_state[toggle_key] = True
        st.session_state[f"_{toggle_key}_blocked"] = True


def _hide_grid(toggle_key):
    st.session_state[toggle_key] = False  # not drawing the grid drops its edits


def render_grid_hide_blocked(toggle_key):
    """Says why guard_grid_toggle kept the grid open, with a way to discard its edits."""
    if st.session_state.pop(f"_{toggle_key}_blocked", False):
        st.warning("The table has unsaved changes, so it stays open. Save them below, or discard "
                   "them.", icon="⚠️")
        st.button("Discard changes and hide the table", on_click=_hide_grid, args=(toggle_key,))


def _save_delivered(name, delivered_to, tools_df, goals_df):
    """Tick one development's own Delivered flag on whichever live table holds its row, and
    return that file's name (or None if neither table knows it).

    "Delivered to" is only written into a cell that is still BLANK -- a child that was already
    handed off to someone of its own keeps its own text; the parent's is history, not a
    correction. Delivered itself is only ever set True here, never cleared.

    A promoted tool is found by its project's name (kd.development_name), so one renamed by
    hand still gets the tick rather than its project: the tool is the live record. Either
    row's own tick counts as Delivered (kd._decide_state)."""
    wanted = kd._name_variants(name)
    for df, name_col, name_of, save, filename, grid_key in (
        (tools_df, "Name", kd.development_name, kd.save_tools, "tools.xlsx", "tools_editor"),
        (goals_df, "Project", lambda row: row["Project"], kd.save_goals,
         "Special_Projects_Ratings.xlsx", "goals_editor"),
    ):
        if df is None or name_col not in getattr(df, "columns", []):
            continue
        mask = pd.Series([bool(kd._name_variants(name_of(row)) & wanted)
                          for _, row in df.iterrows()], index=df.index, dtype=bool)
        if not mask.any():
            continue
        edited = df.copy()
        edited.loc[mask, "Delivered"] = True
        if delivered_to and "Delivered to" in edited.columns:
            blank = [i for i in edited.index[mask] if not _clean(edited.at[i, "Delivered to"])]
            edited.loc[blank, "Delivered to"] = delivered_to
        save(edited)
        # The page's own full grid caches its pending edits against the values it was drawn
        # with -- same pop the card editors do after they write (pages/3_Tools.py).
        # The Tools grid's key carries its row names after the prefix.
        for key in [k for k in st.session_state
                    if k == grid_key or str(k).startswith(f"{grid_key}_")]:
            del st.session_state[key]
        return filename
    return None


def _project_name(name):
    """kd.tagged_project_name against the live sheets; `name` itself if either can't be read."""
    try:
        return kd.tagged_project_name(name, kd.load_tools(), kd.load_goals())
    except (FileNotFoundError, PermissionError):
        return name


def add_development(name, category, goal, status, output_level):
    """Give a live tool / Special Project a row in the gains store, and return its id. A name
    that already has a row (a tool deleted from tools.xlsx, then added again) keeps that one:
    cards find their row by name, so a second would be unreachable and counted twice. A
    promoted tool's name stands for its project, so it never gets a row of its own.

    Adds the row to Overview, Gains and Reuse together -- all three are keyed by ID and the
    page joins across them, so a development present in one and missing from another is the
    one state that actually breaks a chart. Gains and Reuse start empty: a new development
    claims no gains until someone ticks them, which is the honest default and is exactly what
    the grid is for. Value stays untouched -- most developments never get a price."""
    project = _project_name(name)
    if project != name:
        name, category = project, "Special Project"
    sheets = kd.load_gains_sheets()
    overview = sheets["Overview"]
    existing = _dev_row(name, overview)
    if existing is not None:
        return existing["ID"]
    dev_id = kd.next_development_id(overview, category)
    sheets["Overview"] = pd.concat([overview, pd.DataFrame([{
        "ID": dev_id, "Category": category, "Goal": goal, "Project": name,
        "Status": status, "Output level": output_level, "Expected gains": "",
        "Use pattern": "Project-specific", kd.GAIN_COLLAB_COL: "",
    }])], ignore_index=True)
    for sheet_name, extra in (("Gains", {"Project": name}),
                               ("Reuse", {"Development / tool": name})):
        df = sheets[sheet_name]
        sheets[sheet_name] = pd.concat(
            [df, pd.DataFrame([{"ID": dev_id, **extra}])], ignore_index=True)
    kd.save_gains_sheets(sheets)
    return dev_id


def rename_development(old_name, new_name):
    """Follow a live tool / Special Project's rename into the gains store.

    The gains-store rows stay joined to a development by NAME, not by the id that would
    survive a rename for free (_dev_row, via kd._name_variants) -- so without this, renaming a
    project on its own sheet leaves its Overview/Gains/Reuse rows sitting on disk but
    unreachable under the old name: its card's Reuse & lineage panel reports "no row yet", and
    Data Health then offers to add a second, blank row under the new name, permanently
    orphaning the first.

    Only Overview's own "Project" cell is written here -- kd.save_gains_sheets already
    re-syncs the Gains/Reuse/Value name columns from Overview by ID on every save, so writing
    all four here would just repeat that.

    Returns True if a matching row was found and renamed, False if this name has no row yet
    (nothing to do -- same as kd.rename_project_tasks' own no-op shape). May raise
    PermissionError if gains.xlsx is open in Excel/locked. The pages call it through
    save_project_sheet / save_tool_sheet, so a failure here undoes their save too."""
    old_name, new_name = str(old_name).strip(), str(new_name).strip()
    if not new_name or old_name == new_name:
        return False
    sheets = kd.load_gains_sheets()
    overview = sheets["Overview"]
    row = _dev_row(old_name, overview)
    if row is None:
        return False
    overview.loc[overview["ID"] == row["ID"], "Project"] = new_name
    kd.save_gains_sheets(sheets)
    return True


# --- Saves that follow a name across files --------------------------------------------------
# One name joins the ratings sheet, tools.xlsx, gains.xlsx and the task checklists. A rename, a
# promotion or the deletion of a promoted project changes several of them: all or none
# (kd.save_all_or_nothing).

def _read_for_save(load, path):
    """A file a save has to follow, or None if there is no such file. One that can't be read
    stops the save before anything is written."""
    try:
        return load()
    except FileNotFoundError:
        return None
    except (OSError, ValueError, KeyError, zipfile.BadZipFile) as exc:
        raise kd.FilesLockedError([path]) from exc


def _release_development(project, tool_name):
    """A promoted project was deleted: its gains row carries on under its tool, as a "Tools"
    row. The ID stays, because lineage refers to it."""
    sheets = kd.load_gains_sheets()
    overview = sheets["Overview"]
    row = _dev_row(project, overview)
    if row is None:
        return
    overview.loc[overview["ID"] == row["ID"], ["Category", "Project"]] = ["Tools", tool_name]
    kd.save_gains_sheets(sheets)


def _save_with_links(writes, renames=(), released=(), checklist=(), tool_renames=()):
    """`writes` plus what gains.xlsx, the task checklists and the time tags have to follow, all
    or nothing. `checklist` is the project renames, `tool_renames` the tools'. Returns the
    checklist mirror's warning, or None."""
    writes, warnings = list(writes), []
    writes += kd.time_tag_rename_writes(checklist, tool_renames)
    if (renames or released) and kd.GAINS_PATH.exists():
        def follow_gains():
            for old, new in renames:
                rename_development(old, new)
            for project, tool_name in released:
                _release_development(project, tool_name)

        writes.append((kd.GAINS_PATH, follow_gains))
    if checklist:
        _read_for_save(kd.load_project_tasks, kd.TASKS_PATH)
        writes.append((kd.TASKS_PATH, lambda: warnings.extend(
            kd.rename_project_tasks(old, new) for old, new in checklist)))
    kd.save_all_or_nothing(writes)
    return next((w for w in warnings if w), None)


def save_project_sheet(edited, renames=(), deleted=()):
    """Save the ratings sheet `edited`, with whatever follows from renaming projects
    [(old, new)] or deleting them [names]: gains rows, checklists and the tools promoted from
    them, which take over a deleted project's Delivered tick. Returns (checklist mirror warning
    or None, tool renames [(old, new)], [(deleted project, the tool that carries on)])."""
    writes = [(kd.GOALS_PATH, partial(kd.save_goals, edited))]
    tool_renames, released = [], []
    tools_df = _read_for_save(kd.load_tools, kd.TOOLS_PATH) if renames or deleted else None
    if tools_df is not None:
        changed, released = kd.release_promoted(
            kd.follow_project_renames(tools_df, renames), deleted,
            _read_for_save(kd.load_goals, kd.GOALS_PATH) if deleted else None)
        if not changed.equals(tools_df):
            writes.append((kd.TOOLS_PATH, partial(kd.save_tools, changed)))
        tool_renames = [(_clean(old), new) for old, new in zip(tools_df["Name"], changed["Name"])
                        if old != new]
    warning = _save_with_links(writes, renames, released, checklist=renames,
                               tool_renames=tool_renames)
    return warning, tool_renames, released


def save_tool_sheet(edited, tools_df, renamed=()):
    """Save the inventory `edited` (`tools_df` is what it was), with whatever follows from
    renaming tools [(row label, old, new)]: gains rows, and for a promoted tool its project and
    that project's checklist. Returns (checklist mirror warning or None, project renames)."""
    goals_df, project_renames, gains_renames = None, [], []
    if renamed:
        if any(_clean(tools_df.at[label, kd.PROMOTED_FROM_COL]) for label, _, _ in renamed):
            goals_df = _read_for_save(kd.load_goals, kd.GOALS_PATH)
        edited, project_renames, gains_renames = kd.follow_tool_renames(
            edited, tools_df, goals_df, renamed)
    writes = [(kd.TOOLS_PATH, partial(kd.save_tools, edited))]
    if project_renames:
        ratings = goals_df[kd.GOALS_EDIT_COLS].copy()
        for old, new in project_renames:
            ratings.loc[goals_df["Project"] == old, "Project"] = new
        writes.append((kd.GOALS_PATH, partial(kd.save_goals, ratings)))
    warning = _save_with_links(writes, gains_renames, checklist=project_renames,
                               tool_renames=[(old, new) for _, old, new in renamed])
    return warning, project_renames


def follow_selection(project_renames=(), tool_renames=()):
    """After a saved rename, hand the new name to the card selection on both pages."""
    for renames, keys, pending in (
            (project_renames, ("selected_project_name",), "_renamed_to"),
            (tool_renames, ("tools_selected", "tools_selected_retired"), "_renamed_tool")):
        for old, new in renames:
            if any(st.session_state.get(k) == old for k in keys):
                st.session_state[pending] = new


def save_error_message(exc):
    """What to say when one of these saves raised PermissionError or kd.PartialSaveError."""
    if isinstance(exc, kd.PartialSaveError):
        return str(exc)
    files = getattr(exc, "files", None) or ([Path(exc.filename)] if exc.filename else [])
    names = " and ".join(p.name for p in files) or "the files this save writes to"
    return (f"Not saved, nothing was changed. Close {names} if open in Excel (or wait for "
            "OneDrive), then save again.")


# --- Special Project -> Tool ----------------------------------------------------------------

def promotion_problem(name, tools_df, goals_df, overview):
    """Why special project `name` can't be added to the Tools page, or None. `overview` is the
    gains store's Overview sheet, None if there is no gains.xlsx."""
    if any(kd._name_variants(n) & kd._name_variants(name) for n in tools_df["Name"]):
        return (f"The Tools & AI Skills page already has a tool called \"{name}\", so a second "
                "one can't be added.")
    # A project renamed by hand is still on the gains store under its old name, which its tool
    # already stands for: promoting it would add a second development. Same wait as the Gains
    # page's add form.
    if (overview is not None and _dev_row(name, overview) is None
            and kd.broken_promotions(tools_df, goals_df)[0]):
        return ("A promoted tool's project is missing from the ratings sheet, and this may be "
                "it, renamed by hand. Fix the link in **Data Health** first.")
    return None


def promote_project(project, details):
    """Add special project row `project` to tools.xlsx as a tool (`details` are
    kd.promote_to_tool's keywords), and a gains row if it has none, all or nothing. The ratings
    sheet isn't written. Returns why not, or None once saved."""
    name = kd._clean_text(project["Project"])
    tools_df = _read_for_save(kd.load_tools, kd.TOOLS_PATH)
    if tools_df is None:
        return f"Not saved: {kd.TOOLS_PATH.name} wasn't found."
    goals_df = _read_for_save(kd.load_goals, kd.GOALS_PATH)
    overview = None
    if kd.GAINS_PATH.exists():
        overview = _read_for_save(kd.load_gains_sheets, kd.GAINS_PATH)["Overview"]
    problem = promotion_problem(name, tools_df, goals_df, overview)
    if problem:
        return problem
    writes = [(kd.TOOLS_PATH, partial(
        kd.save_tools, kd.promote_to_tool(tools_df, project, **details)))]
    if overview is not None and _dev_row(name, overview) is None:
        writes.append((kd.GAINS_PATH,
                       partial(add_development, name, "Special Project", "", "", "")))
    kd.save_all_or_nothing(writes)
    return None


def render_reuse_editor(name, key_prefix, readonly=False):
    """The "what fed this, what it serves" control for one development, for the card on the
    Special Projects or Tools page. Draws nothing in readonly mode.

    `name` is the live name as that page knows it (ratings sheet / tools.xlsx spelling);
    `key_prefix` only has to be unique on its page, since Streamlit widget keys are global.

    Every widget below is keyed by the DEVELOPMENT ID as well as `key_prefix` (`wkey`), which
    is what makes a card show its own row rather than the last one's. A keyed widget keeps its
    session_state value across reruns and Streamlit then ignores `default=` entirely, so a
    key_prefix that stays put while the card underneath it changes -- the Special Projects
    page draws one card at a time under a constant "sp", and the Tools page's retired section
    does the same under "dep" -- left the previous development's picks on screen, ready to be saved onto the new
    one's row. Folding the id in means that is a different widget, which reads its default
    from the row it belongs to. (Same shape as the `_clearable_date` reseeding fix: whenever a
    widget outlives the thing it is editing, say so in the key.) The section's own open/closed
    toggle below is keyed the same way, for the identical reason: a bare `key_prefix` would
    leave THIS card open/closed based on what the PREVIOUS development's toggle was left at."""
    if readonly:
        return
    try:
        sheets = kcache.load_gains_sheets()
        project_lookup = kcache.build_project_lookup()
        tools_df = kcache.load_tools()
        goals_df = kcache.load_goals()
    except (FileNotFoundError, PermissionError):
        return  # the Gains page itself reports this properly; a card just stays quiet
    overview = sheets["Overview"]
    row = _dev_row(name, overview)

    if row is None:
        # Shown unconditionally, not behind the toggle below -- same shape as
        # render_goal_editor's own "Edit this project" toggle, which only ever wraps the
        # actual editable form and never a "nothing here yet" message.
        st.caption(f"**{name}** has no row in the gains store yet, so it doesn't appear on "
                   "the Gains & Outputs page's charts. Add it from that page to start "
                   "recording what it was built out of and what it delivers.")
        return

    dev_id = row["ID"]
    # key_prefix alone is the CARD's identity, not the development's -- see the docstring.
    wkey = f"{dev_id}_{key_prefix}"
    reuse_row = sheets["Reuse"].loc[sheets["Reuse"]["ID"] == dev_id]
    if not len(reuse_row):
        # Same reasoning as the row-is-None message above: nothing to toggle open yet.
        st.caption("This development is in the gains store but has no Reuse row — open the "
                   "Gains & Outputs page once to rebuild it.")
        return
    reuse_row = reuse_row.iloc[0]

    toggle_key = f"reuse_toggle_{wkey}"
    # Same close-after-save shape as render_goal_editor's own toggle, and for the identical
    # reason: a plain `st.session_state[toggle_key] = False` inside the save branch below would
    # raise StreamlitWidgetAlreadyInstantiatedError (the toggle has already rendered True
    # earlier THIS run, which is the only way that branch is reached), and `.pop()` avoids the
    # crash but leaves the toggle's own visual switch stuck showing "on" (confirmed in a real
    # browser for render_goal_editor's toggle; see its own comment). So the close is a plain
    # non-widget flag, consumed here -- as a real assignment, before the toggle's own
    # instantiation -- on the very next run the save's rerun produces.
    if st.session_state.pop(f"_close_{toggle_key}", False):
        st.session_state[toggle_key] = False
    save_warning = st.session_state.pop(f"_reuse_warning_{wkey}", None)
    if save_warning:
        st.warning(save_warning, icon="⚠️")

    # A toggle, not an expander -- matches render_goal_editor's own "✏️ Edit this project"
    # control, one consistent "open an editable section" idiom on this card instead of two
    # different widget styles for the same job.
    if not st.toggle("🔗 Reuse & lineage", key=toggle_key):
        return

    came_from = _split_tokens(reuse_row["Came from: user projects"])
    serves = _split_tokens(reuse_row["User projects served: list"])
    project_opts = _project_options(project_lookup)
    parent_opts = _parent_options(overview, tools_df, dev_id)
    # One cell, two kinds of token: anything matching a user-project id is a project, the
    # rest is a lineage parent (same split kd._classify_lineage_token makes on read).
    from_projects = [t for t in came_from if kd._USER_PROJECT_ID_RE.match(t)]
    # An old cell may still say "SP01 (output)": the multiselect matches on the bare token.
    from_parents = list(dict.fromkeys(kd.strip_lineage_relation(t) for t in came_from
                                      if not kd._USER_PROJECT_ID_RE.match(t)))
    project_opts = _with_unresolved(from_projects + serves, project_opts)
    parent_opts = _with_unresolved(from_parents, parent_opts)

    # --- "Copy the parent's facts" (the button itself lives inside the form, below) ----
    # Streamlit refuses any write to a widget's own session_state key once that widget has
    # been instantiated in the same run, so the button cannot fill the multiselects it sits
    # among. It parks what it found in `prefill_key` and reruns instead; this block, which
    # runs BEFORE the widgets are created, is where the parked values land in them. The
    # Delivered half can't go into a multiselect at all (it isn't in the gains store), so
    # it waits in `carry_key` instead and is applied automatically on Save -- no separate
    # confirmation step, since Delivered here just means "copy what the parent already
    # had," not a judgment call about THIS development.
    prefill_key, carry_key = f"_reuse_prefill_{wkey}", f"_reuse_carry_{wkey}"
    pending = st.session_state.pop(prefill_key, None)
    if pending:
        for widget_key, own, ids in (
            (f"rf_{wkey}", from_projects, pending["projects"]),
            (f"rs_{wkey}", serves, pending["serves"]),
        ):
            # Added to what's already there, never replacing it: the child's own facts
            # stay, the parent's are folded in alongside them. "Already there" is the
            # widget's committed value when it has one -- but a widget inside a form only
            # commits on submit, so until the first save it has none, and the row's own
            # saved tokens (the same list `default=` below is built from) are what must be
            # kept. Setting the key at all makes Streamlit ignore that `default`, so
            # getting this wrong would silently DROP whatever the row already had.
            base = st.session_state.get(widget_key)
            if base is None:
                base = _labels_for(own, project_opts)
            labels = [l for l in _labels_for(ids, project_opts) if l in project_opts]
            st.session_state[widget_key] = list(dict.fromkeys(list(base) + labels))
        st.caption(pending["note"])

    with st.form(f"reuse_{wkey}"):
        st.caption(f"Recorded against **{dev_id}** in the gains store.")
        picked_from = st.multiselect(
            "Built out of — user projects", list(project_opts),
            default=_own_default(f"rf_{wkey}", from_projects, project_opts),
            key=f"rf_{wkey}",
            help="The user projects whose work this was built out of. Each one also counts "
                 "toward 'built out of real user projects' on the Gains page.",
        )
        picked_parents = st.multiselect(
            "Grew out of — another tool or special project", list(parent_opts),
            default=_labels_for(from_parents, parent_opts), key=f"rp_{wkey}",
            help="Names the older tool or project this one grew out of. This is what draws "
                 "the Lineage tree, and it also counts as proof that one is in use. Whether "
                 "it was replaced or carries on is worked out from whether it is retired "
                 "(tagged Deprecated or Evolved to other tool).",
        )
        copy_clicked = st.form_submit_button(
            "⤵️ Copy the parent's facts into this row")
        st.caption("Merges what the retired one this grew out of was built out of and "
                   "benefits into the lists here (added to what's already picked, never "
                   "replacing it), and copies its Delivered status — and who to, if it "
                   "said — straight onto this row once you save, no extra confirmation. A "
                   "one-off snapshot, not a live link, so re-click it if that one changes "
                   "later. One that isn't retired is skipped: it carries on itself, so its "
                   "facts stay its own.")
        carry = st.session_state.get(carry_key)
        picked_serves = st.multiselect(
            "Benefits — user projects that build on it", list(project_opts),
            default=_own_default(f"rs_{wkey}", serves, project_opts),
            key=f"rs_{wkey}",
            help="Listing even one here is enough to move this development out of "
                 "'Potential' on the Gains page.",
        )
        constant = st.checkbox(
            "Constant use — used daily / by everyone, not tied to countable projects",
            value=bool(reuse_row["User projects served (n)"] == "Constant use"),
            key=f"rc_{wkey}",
        )
        current_collab = _clean(row.get(kd.GAIN_COLLAB_COL))
        collab_level = st.selectbox(
            "Collaboration level (within ADA)", kd.GAIN_COLLAB_LEVELS,
            index=kd.GAIN_COLLAB_LEVELS.index(current_collab)
                if current_collab in kd.GAIN_COLLAB_LEVELS else 0,
            key=f"cl_{wkey}", format_func=lambda s: s or "(mostly mine)",
            help="How this development's WORK WAS SPLIT between ADA teammates -- did a "
                 "colleague in ADA do a large share of it, or was it mostly your own? "
                 "This is a different question from the \"Facility use / collaboration\" "
                 "audience flag (edited on the Gains & Outputs page), which only marks "
                 "whether an EXTERNAL facility or collaborator benefited at all -- not "
                 "about teammates, and not about how the work itself was divided.",
        )
        saved = st.form_submit_button("💾 Save reuse & lineage")
        if copy_clicked:
            picked = [parent_opts.get(p, p) for p in picked_parents]
            name_by_id = dict(zip(overview["ID"], overview["Project"]))
            replaced = [t for t in picked
                        if _is_retired(_clean(name_by_id.get(t, t)), tools_df, goals_df)]
            if not picked:
                st.warning("Nothing to copy from — pick one under \"Grew out of\" first.")
            elif not replaced:
                st.warning("Nothing to copy from — nothing picked under \"Grew out of\" is "
                           "retired. If this one replaced it, tag it Deprecated or Evolved "
                           "to other tool first.")
            else:
                facts = _parent_carryover(replaced, overview, sheets["Reuse"],
                                          tools_df, goals_df)
                from_whom = ", ".join(facts["names"])
                found = []
                if facts["projects"]:
                    found.append(f"{len(facts['projects'])} built-out-of project(s)")
                if facts["serves"]:
                    found.append(f"{len(facts['serves'])} benefiting project(s)")
                if facts["delivered"]:
                    found.append("Delivered")
                if not found:
                    st.info(f"**{from_whom}** has nothing recorded to carry over yet — no "
                            "user projects on either side, and not marked Delivered.")
                    st.session_state.pop(carry_key, None)
                else:
                    st.session_state[prefill_key] = {
                        "projects": facts["projects"], "serves": facts["serves"],
                        "note": f"Copied from **{from_whom}**: {', '.join(found)}. "
                                "Review the lists below, then save.",
                    }
                    if facts["delivered"]:
                        st.session_state[carry_key] = {"delivered_to": facts["delivered_to"],
                                                        "from_whom": from_whom}
                    else:
                        st.session_state.pop(carry_key, None)
                    # Only here: a rerun after either message above would wipe it.
                    st.rerun()
        # Only `carry` writes to the file behind the page's grid; the rest goes to gains.xlsx.
        if saved and carry and (grid_has_unsaved_edits("tools_editor")
                                or grid_has_unsaved_edits("goals_editor")):
            st.error(UNSAVED_GRID_MSG)
        elif saved:
            try:
                _save_reuse(
                    dev_id,
                    [project_opts.get(p, p) for p in picked_from],
                    [parent_opts.get(p, p) for p in picked_parents],
                    [project_opts.get(p, p) for p in picked_serves],
                    constant,
                    collab_level=collab_level,
                )
            except PermissionError:
                st.error(_LOCKED_MSG)
            else:
                note, problem = "", ""
                if carry:
                    try:
                        written = _save_delivered(name, carry["delivered_to"],
                                                  tools_df, goals_df)
                    except PermissionError:
                        problem = ("tools.xlsx / Special_Projects_Ratings.xlsx is open in "
                                   "Excel (or locked by OneDrive). Close it and click \"Copy "
                                   "the parent's facts\" again.")
                    else:
                        if written:
                            note = f" Marked Delivered in {written}, from {carry['from_whom']}."
                        else:
                            problem = (f"\"{name}\" has no row in tools.xlsx or "
                                       "Special_Projects_Ratings.xlsx.")
                if problem:
                    # Shown on the next run, above the toggle: the rerun below wipes this one.
                    st.session_state[f"_reuse_warning_{wkey}"] = (
                        f"Reuse & lineage saved, but couldn't copy over Delivered — {problem}")
                st.session_state.pop(carry_key, None)
                st.success(f"Saved to gains.xlsx.{note} Reloading...")
                # Close the panel so a successful save is unambiguous -- same shape as
                # render_goal_editor's own toggle (see its comment, and the one above this
                # function's own toggle instantiation, for why this can't just assign
                # toggle_key directly here).
                st.session_state[f"_close_{toggle_key}"] = True
                st.rerun()


# --- The Gains page's own grid and tables --------------------------------------------------

def render_gain_toggles(sheets, gain_columns, state_by_id, still_in_use_ids=frozenset(),
                         row_ids=None, widget_key_suffix="", developing_ids=frozenset()):
    """Developments x gain types as a checkbox grid, plus the form that adds a development.

    This is the editable face of exactly what "What delivers what" draws: tick a box and a dot
    appears there. Rows are shown in the store's own order (not the chart's state-sorted one)
    so a row doesn't jump somewhere else the moment ticking a box changes its state.

    `still_in_use_ids` is the set of development ids for which kd._delivered_still_in_use is
    True -- appended as plain text onto the State label (" · still in use"), never a new state
    or colour of its own; see that function's own docstring for why. `developing_ids`
    (kd._still_developing) reads " · still developing" instead.

    `row_ids`, when given, shows only those development ids (the Gains & Outputs page's
    retired filter calling this twice -- the live grid, then a separate collapsed
    "🗃️ Retired" one) -- saving still writes back against the FULL sheet, matched by
    ID, so the rows this call doesn't show are never touched. `widget_key_suffix` keeps the
    two calls' Streamlit widget keys apart."""
    gains_full = sheets["Gains"]
    gains = gains_full[gains_full["ID"].isin(row_ids)].reset_index(drop=True) \
        if row_ids is not None else gains_full
    display = pd.DataFrame({
        "Development": [_clean(v) for v in gains["Project"]],
        "State": [
            kd.GAIN_STATE_LABELS.get(state_by_id.get(i), "")
            + (" · still developing" if i in developing_ids
               else " · still in use" if i in still_in_use_ids else "")
            for i in gains["ID"]
        ],
    })
    for gain in gain_columns:
        display[gain] = [_clean(v).lower() == "x" for v in gains.get(gain, "")]

    # st.data_editor's own edited-cell tracking is keyed by ROW POSITION, not by development
    # ID. `row_ids` is decided fresh from LIVE retirement status every rerun (kd.retired), so
    # if a development gets retired or added elsewhere (another tab, another card) between a
    # tick landing here and "Save" being clicked, the row set shown under this same widget key
    # shifts -- and Streamlit silently reapplies the stale positional tick to whatever
    # development now sits at that position, not the one actually ticked. Folding the row
    # set's own identity into the key forces a brand-new widget (dropping any stale unsaved
    # ticks, never misattributing them to someone else's row) the moment that set changes --
    # same family of fix as render_reuse_editor's per-development key above.
    row_sig = "-".join(gains["ID"].astype(str))
    edited = st.data_editor(
        display, hide_index=True, width="stretch",
        key=f"gain_toggles{widget_key_suffix}_{row_sig}",
        disabled=["Development", "State"],
        column_config={
            "Development": st.column_config.TextColumn("Development / tool", width="medium"),
            "State": st.column_config.TextColumn("State", width="small", help=
                "Decided from live Special Projects / Tools status — not editable here."),
            **{g: st.column_config.CheckboxColumn(g, width="small") for g in gain_columns},
        },
    )
    if st.button("💾 Save gains", key=f"save_gain_toggles{widget_key_suffix}"):
        out = gains_full.copy()
        pos_by_id = {dev_id: pos for pos, dev_id in enumerate(out["ID"])}
        for gain in gain_columns:
            col = out[gain].tolist()
            for i, dev_id in enumerate(gains["ID"]):
                col[pos_by_id[dev_id]] = "x" if bool(edited[gain].iloc[i]) else ""
            out[gain] = col
        sheets["Gains"] = out
        try:
            kd.save_gains_sheets(sheets)
        except PermissionError:
            st.error(_LOCKED_MSG)
        else:
            st.success("Saved to gains.xlsx. Reloading...")
            st.rerun()


def render_audience_editor(sheets, row_ids=None, widget_key_suffix=""):
    """The Overview sheet's 5 audience flags (Internal/External users, Facility use /
    collaboration, Publication potential, Market-equivalent value) + the independent "ADA or
    Project organization only" flag + Output level, as one editable grid -- same shape and
    row-identity-keying as render_gain_toggles, just over Overview instead of Gains, and with
    no gain-type axis (one row per development).

    "ADA or Project organization only" is its own tickable column (kd.GAIN_ADA_FLAG_COL),
    pinned first to match fig_audience_outputs' own pinned row -- independent of Output level,
    which keeps its separate dropdown here untouched.

    `row_ids`/`widget_key_suffix` work exactly as they do there: `row_ids` shows only those
    development ids (the Gains & Outputs page's retired split calling this twice), and
    saving still writes back against the FULL Overview sheet, matched by ID -- rows this call
    doesn't show are never touched. `widget_key_suffix` keeps the two calls' widget keys apart.

    Also carries "Collaboration level" (kd.GAIN_COLLAB_COL) alongside Output level -- how this
    development's work was split WITHIN THE ADA TEAM (your own share vs. a colleague's), a
    graded fixed-vocabulary tag (kd.GAIN_COLLAB_LEVELS) that is a completely different question
    from the "Facility use / collaboration" boolean flag above it (that one's about an EXTERNAL
    facility/collaborator, not an ADA teammate). Same selectbox shape as Output level's own
    column, but a FIXED options list rather than one derived from what's already on the sheet --
    there is no reason for a 4th grade to ever exist here.
    """
    overview_full = sheets["Overview"]
    overview = overview_full[overview_full["ID"].isin(row_ids)].reset_index(drop=True) \
        if row_ids is not None else overview_full
    output_levels = sorted({_clean(o) for o in overview_full["Output level"] if _clean(o)})
    flags = [kd.GAIN_ADA_FLAG_COL] + kd.GAIN_AUDIENCE_FLAGS
    display = pd.DataFrame({"Development": [_clean(v) for v in overview["Project"]]})
    for flag in flags:
        display[flag] = [_clean(v).lower() == "x" for v in overview.get(flag, "")]
    display["Output level"] = [_clean(v) for v in overview["Output level"]]
    display[kd.GAIN_COLLAB_COL] = [_clean(v) for v in overview.get(kd.GAIN_COLLAB_COL, "")]

    # Same row-identity-keying fix as render_gain_toggles' own key: st.data_editor tracks
    # edits by row POSITION, not ID, so a key that stays put while the shown row set shifts
    # (a development retired/added elsewhere between a tick landing and Save) would silently
    # misattribute the stale edit to whatever now sits at that position.
    row_sig = "-".join(overview["ID"].astype(str))
    edited = st.data_editor(
        display, hide_index=True, width="stretch",
        key=f"audience_toggles{widget_key_suffix}_{row_sig}",
        disabled=["Development"],
        column_config={
            "Development": st.column_config.TextColumn("Development / tool", width="medium"),
            **{f: st.column_config.CheckboxColumn(f, width="small") for f in flags},
            "Output level": st.column_config.SelectboxColumn(
                "Output level", options=output_levels, width="small"),
            kd.GAIN_COLLAB_COL: st.column_config.SelectboxColumn(
                "Collaboration (ADA)", options=kd.GAIN_COLLAB_LEVELS, width="small",
                help="How the work was split BETWEEN ADA TEAMMATES -- blank = mostly your own "
                     "work. A different question from the \"Facility use / collaboration\" "
                     "flag to its left, which is about an external facility/collaborator, not "
                     "a teammate."),
        },
    )
    if st.button("💾 Save audience & outputs", key=f"save_audience_toggles{widget_key_suffix}"):
        out = overview_full.copy()
        pos_by_id = {dev_id: pos for pos, dev_id in enumerate(out["ID"])}
        for flag in flags:
            col = out[flag].astype(object).tolist()
            for i, dev_id in enumerate(overview["ID"]):
                col[pos_by_id[dev_id]] = "x" if bool(edited[flag].iloc[i]) else ""
            out[flag] = col
        output_col = out["Output level"].astype(object).tolist()
        for i, dev_id in enumerate(overview["ID"]):
            output_col[pos_by_id[dev_id]] = _clean(edited["Output level"].iloc[i])
        out["Output level"] = output_col
        collab_col = out[kd.GAIN_COLLAB_COL].astype(object).tolist()
        for i, dev_id in enumerate(overview["ID"]):
            collab_col[pos_by_id[dev_id]] = _clean(edited[kd.GAIN_COLLAB_COL].iloc[i])
        out[kd.GAIN_COLLAB_COL] = collab_col
        sheets["Overview"] = out
        try:
            kd.save_gains_sheets(sheets)
        except PermissionError:
            st.error(_LOCKED_MSG)
        else:
            st.success("Saved to gains.xlsx. Reloading...")
            st.rerun()


def render_add_development(sheets, candidates):
    """Give something a row in the gains store. `candidates` is what the Data health check
    already knows is missing (live tools and Special Projects with no row here), offered as a
    dropdown so the name matches the live one exactly -- a typed name that differs by a word
    creates a second, unlinked development whose state can never resolve.

    While a promoted tool's project is missing from the ratings sheet (kd.broken_promotions),
    Special Projects with no row are left out and refused: one of them may be that project
    renamed by hand, whose row is still under the old name."""
    overview = sheets["Overview"]
    try:
        tools_df, goals_df = kcache.load_tools(), kcache.load_goals()
    except (FileNotFoundError, PermissionError):
        tools_df = goals_df = None
    held = set()
    if goals_df is not None and kd.broken_promotions(tools_df, goals_df)[0]:
        held = set().union(*(kd._name_variants(p) for p in goals_df["Project"]
                             if _dev_row(p, overview) is None))

    def is_held(name):
        # A promoted tool's name stands for its project, as in add_development.
        return bool(held) and bool(
            kd._name_variants(kd.tagged_project_name(name, tools_df, goals_df)) & held)

    candidates = [c for c in candidates if not is_held(c)]
    if held:
        st.warning("A promoted tool's project is missing from the ratings sheet, so Special "
                   "Projects with no row can't be added yet. Fix the link in **Data Health** "
                   "first.", icon="⚠️")
    with st.form("add_development"):
        if candidates:
            name = st.selectbox(
                "Development / tool", candidates,
                help="Everything on the Tools or Special Projects pages that has no row here yet.",
            )
        else:
            name = st.text_input("Development / tool")
            if not held:
                st.caption("Every live tool and Special Project already has a row — typing a "
                           "name here creates one that nothing else on the dashboard knows "
                           "about, so its state will stay Potential until a matching one "
                           "exists.")
        col_a, col_b = st.columns(2)
        category = col_a.selectbox("Category", CATEGORIES)
        goal = col_b.selectbox("Goal", sorted({_clean(g) for g in overview["Goal"] if _clean(g)}))
        col_c, col_d = st.columns(2)
        status = col_c.selectbox(
            "Status", sorted({_clean(s) for s in overview["Status"] if _clean(s)}))
        output_level = col_d.selectbox(
            "Output level", sorted({_clean(o) for o in overview["Output level"] if _clean(o)}))
        if st.form_submit_button("➕ Add to the gains store"):
            clean_name = _clean(name)
            if not clean_name:
                st.error("Pick or type a name first.")
            elif _dev_row(_project_name(clean_name), overview) is not None:
                st.error(f"\"{clean_name}\" already has a row here.")
            elif is_held(clean_name):
                st.error(f"Not added: \"{clean_name}\" has no row yet, and a promoted tool's "
                         "project is missing. Fix that link in Data Health first.")
            else:
                try:
                    new_id = add_development(clean_name, category, goal, status, output_level)
                except PermissionError:
                    st.error(_LOCKED_MSG)
                else:
                    st.success(f"Added as {new_id}. Tick its gains in the grid above. Reloading...")
                    st.rerun()


def render_value_editor(sheets):
    """The Value sheet as an editable table: which developments have a researched
    market-equivalent price, and what it's based on.

    Development is a dropdown over what the store already tracks, not free text -- the row is
    stored by ID, so a name that matches nothing has nowhere to attach and would vanish on the
    next save."""
    overview = sheets["Overview"]
    names = [_clean(p) for p in overview["Project"]]
    id_by_name = dict(zip(names, overview["ID"]))
    value = sheets["Value"]
    display = pd.DataFrame({
        "Project": [_clean(v) for v in value["Project"]],
        "Audience": [_clean(v) for v in value["Audience"]],
        "Value basis": [_clean(v) for v in value["Value basis"]],
        "Unit price (€)": pd.to_numeric(value["Unit price (€)"], errors="coerce"),
        "Unit": [_clean(v) for v in value["Unit"]],
    })
    edited = st.data_editor(
        display, hide_index=True, width="stretch", num_rows="dynamic", key="value_editor",
        column_config={
            "Project": st.column_config.SelectboxColumn(
                "Development / tool", options=names, width="medium", required=True),
            "Audience": st.column_config.TextColumn("Audience", width="small"),
            "Value basis": st.column_config.TextColumn(
                "What the price is based on", width="large"),
            "Unit price (€)": st.column_config.NumberColumn(
                "Market equivalent (€)", min_value=0, step=1, format="%.0f",
                help="Leave blank when no price was researched — the basis text still shows."),
            "Unit": st.column_config.TextColumn("per", width="small",
                                                 help="e.g. sample, analysis, month"),
        },
    )
    if st.button("💾 Save value potential", key="save_value"):
        rows = edited[[bool(_clean(p)) for p in edited["Project"]]]
        unknown = [_clean(p) for p in rows["Project"] if _clean(p) not in id_by_name]
        if unknown:
            st.error("Not a development this store tracks: " + ", ".join(sorted(set(unknown))))
            return
        sheets["Value"] = pd.DataFrame({
            "ID": [id_by_name[_clean(p)] for p in rows["Project"]],
            "Project": [_clean(p) for p in rows["Project"]],
            "Audience": [_clean(v) for v in rows["Audience"]],
            "Value basis": [_clean(v) for v in rows["Value basis"]],
            "Unit price (€)": list(rows["Unit price (€)"]),
            "Unit": [_clean(v) for v in rows["Unit"]],
        })
        try:
            kd.save_gains_sheets(sheets)
        except PermissionError:
            st.error(_LOCKED_MSG)
        else:
            st.success("Saved to gains.xlsx. Reloading...")
            st.rerun()
