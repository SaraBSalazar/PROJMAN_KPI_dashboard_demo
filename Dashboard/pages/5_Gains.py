"""Gains & Outputs — what the Special Projects and Tools built along the way are expected to
deliver, and how much of that is Delivered / In use / still Potential, read live from
SpecialProjects_Tools_expected_gains_v5.xlsx (kd.load_expected_gains, folded together with the
live Special Projects and Tools status). The charts are read-only; the gain toggles, the
value table and the per-development Reuse/lineage control (that last one lives on the Special
Projects and Tools cards, not here) all write back to gains.xlsx through kpi_gains_editor.
The 3-state rule is never editable anywhere -- it is derived, in kpi_data.py (kd._decide_state).
"""

import html

import pandas as pd
import streamlit as st

import kpi_cache as kcache
import kpi_charts as kc
import kpi_data as kd
import kpi_gains_editor as kge
import kpi_style as ks
from kpi_style import anchor, page_nav

st.set_page_config(page_title="Gains & Outputs", page_icon="💡", layout="wide")
kc.set_theme(dark=st.context.theme.type == "dark")
ks.inject(dark=st.context.theme.type == "dark")
TOKENS = ks.DARK if st.context.theme.type == "dark" else ks.LIGHT
# Delivered green / In use blue / Potential grey -- a named status palette, not a sequential
# ramp (see kd.GAIN_STATE_COLORS' own docstring comment for why). The dark triple is picked
# independently so Delivered stays the most prominent against a dark surface too.
STATE_COLORS = kd.GAIN_STATE_COLORS_DARK if st.context.theme.type == "dark" else kd.GAIN_STATE_COLORS
# The 4 gain-theme group colours (axis bands/labels only, never the data marks -- only ever
# drawn in fig_gains_matrix, since fig_gains_active_potential was folded into it) -- re-picked
# per-theme now that the state palette above needed its own dark variant (see
# kd.GAIN_GROUP_COLORS' docstring for the full story, including why ADA's orange is
# deliberately NOT part of this constraint set).
GROUP_COLORS = kd.GAIN_GROUP_COLORS_DARK if st.context.theme.type == "dark" else kd.GAIN_GROUP_COLORS
# The ADA/Personal audience row's own identity colour -- orange, used ONLY in
# fig_audience_outputs (never alongside the group colours above, which live in two different
# charts), kept theme-matched the same way STATE_COLORS is.
ADA_COLOR = kd.ADA_PERSONAL_COLOR_DARK if st.context.theme.type == "dark" else kd.ADA_PERSONAL_COLOR

if st.query_params.get("readonly") is not None:
    st.session_state["readonly"] = st.query_params.get("readonly") in ("1", "true", "yes", "True")
READONLY = st.session_state.get("readonly", False)


ks.header(
    "Gains & Outputs",
    "What the Special Projects and tools built along the way are expected to deliver -- "
    "and how much of that is already being delivered, vs. still ahead.",
)
page_nav([
    ("Overview", "gains-overview"),
    ("What delivers what", "gains-matrix"),
    ("Audience & outputs", "gains-audience"),
    ("Value potential", "gains-value"),
    ("Reuse", "gains-reuse"),
    ("Lineage", "gains-lineage-tree"),
    ("Data health", "gains-health"),
])
st.caption("Read live from Data/gains.xlsx -- editable right here on this page and on the "
           "Special Projects / Tools cards -- cross-checked against live Special Projects "
           "and Tools status.")

try:
    data = kcache.load_expected_gains()
except FileNotFoundError:
    st.error(f"Neither gains.xlsx nor the workbook it is first built from "
             f"(SpecialProjects_Tools_expected_gains_v5.xlsx) is in {kd.DATA_DIR} -- this page "
             "has nothing to read from until one of them exists.")
    st.stop()
except PermissionError:
    st.error("Couldn't read gains.xlsx (or one of the files it cross-checks against -- "
             "Special_Projects_Ratings.xlsx, tools.xlsx). It's open in Excel (or locked by "
             "OneDrive) -- close it and refresh this page.")
    st.stop()

developments = data["developments"]
gains_long = data["gains_long"]
gain_columns = data["gain_columns"]
gain_groups = data["gain_groups"]
ungrouped_gains = data["ungrouped_gains"]
reuse = data["reuse"]
value = data["value"]
notes = data["notes"]
unmatched_tools = data["unmatched_tools"]
unmatched_projects = data["unmatched_projects"]
unmatched_reuse_ids = data["unmatched_reuse_ids"]
project_lookup = data["project_lookup"]
IN_USE_LABEL = kd.GAIN_STATE_LABELS["In use"]

# --- Overview: headline numbers + the Delivered/In use/Potential rule, in plain language ----
anchor("gains-overview")
# "Developments" excludes anything retired (Deprecated / Evolved to other tool
# -- developments["retired"], same signal the "Retired" section elsewhere on this
# page already hides behind) -- a retired development isn't part of the live count any more.
# Constant-use ones stay counted here: a constant-use development is still a real, active one,
# just not tied to a countable project.
#
# _live_devs is the one non-retired population for the whole page (the grid, the matrix, the
# editors and every count below). Defined once here and used wherever the page means "live".
# The three ladder counts below sum to n_dev (plus the delivered projects still being
# developed, which count twice) -- a retired development still carries a last-known state, but
# it's no longer "live", so counting it here while excluding it from n_dev would leave the four
# numbers in row 1 silently not adding up.
_live_devs = developments[~developments["retired"]]
n_dev = len(_live_devs)
n_retired = int(developments["retired"].sum())
n_delivered = int((_live_devs["state"] == "Delivered").sum())
n_developing = int(_live_devs["still_developing"].sum())
n_in_use = int((_live_devs["state"] == "In use").sum()) + n_developing
n_potential = int((_live_devs["state"] == "Potential").sum())
# "Built out of real user projects": x = how many (non-retired) developments have a typed
# Came-from count at all, y = how many DISTINCT real user projects that actually names --
# only the rows that list ids (not just a bare number) can contribute to y, same split
# kd.reuse_coverage's own "not listed" bucket already draws.
_non_retired_ids = set(_live_devs["ID"])
_reuse_nr = reuse[reuse["ID"].isin(_non_retired_ids)]
n_built_out = int(_reuse_nr["came_from_n"].notna().sum())
n_built_from_projects = len({p for ids in _reuse_nr["came_from_projects"] for p in ids})
# New: real user projects (not developments/tools) that have something recorded as
# benefiting from them -- the PROJECT-side count, vs. n_benefits in the Reuse chart below
# which counts developments, not projects.
n_projects_benefited = len({p for ids in _reuse_nr["serves_project_ids"] for p in ids})
n_external = int(_live_devs["External users"].sum())
n_market = int(_live_devs["Market-equivalent value"].sum())
n_constant_use = int(_live_devs["constant_use"].sum())
# Same shape as audience_coverage's own "{n_flagged} of {n_total} developments carry at least
# one flag" below -- a development-axis count, not a gain-type/column count (this used to read
# "X of {n_gain_types}", which looked like a matrix-gap count but was actually counting
# Gains-sheet COLUMNS -- confusing enough that it's worth keeping the two "X of N
# developments" cards on this page directly comparable instead). Framed positively (what HAS
# a deliverable, not what's missing one). The DENOMINATOR is the full "Developments"
# population -- an ADA/Project-organization-only development is still a real, live
# development, so it still belongs in the total. The NUMERATOR excludes it from counting as
# having a deliverable even if it happens to carry a gain tick -- that flag means
# internal/ADA output, not a deliverable to anyone else. This is deliberately the one "X of N"
# card on the page whose numerator and denominator are NOT drawn from the identical
# population -- see this card's own help text for why.
_marked_ids = set(gains_long["ID"])
n_deliverable_pop = len(_live_devs)
_non_ada_live = _live_devs[~_live_devs[kd.GAIN_ADA_FLAG_COL]]
n_with_deliverable = int(_non_ada_live["ID"].isin(_marked_ids).sum())
n_ada_live = n_deliverable_pop - len(_non_ada_live)

# Every tile below gets a `help` tooltip (the small "?" circle next to its label) spelling
# out exactly what it counts and, where two tiles could otherwise look like they disagree,
# how they differ -- so that's answered on the page itself, not only in chat.
r1 = st.columns(4)
r1[0].metric("Developments", n_dev,
              help="All Tools & Special Projects in the gains workbook EXCEPT retired ones "
                   f"(tagged Deprecated or Evolved to other tool) -- {n_retired} excluded. "
                   "Delivered + In use + Still potential (right) are counted over this same "
                   "set; a Delivered Special Project that isn't finished is in two of them "
                   f"({n_developing} today).")
r1[1].metric("Delivered to be used by users", n_delivered,
              help="Of the Developments count (left): handed off or finished, gains banked. "
                   "See 'How Delivered/In use/Potential are decided' below for the full rule.")
r1[2].metric(IN_USE_LABEL, n_in_use,
              help="Of the Developments count (left): not finished, but demonstrably used "
                   "already (serves a real project, spawned another development, or is a "
                   "live, non-retired tool, including a Special Project that is also one). "
                   "Also every Delivered Special Project that isn't finished.")
r1[3].metric("Still potential", n_potential,
              help="Of the Developments count (left): none of the above yet -- the gains "
                   "are real but still ahead of it.")

# Reuse group: how work gets built from / benefits real user projects, and the one
# use-pattern (constant use) that sits outside that countable picture entirely.
r2 = st.columns(3)
r2[0].metric("Built out of real user projects", n_built_out,
              help=f"Tools & Special Projects with something recorded under 'Came from' -- "
                   f"from a total of {n_built_from_projects} distinct real user projects "
                   f"those actually name (a development recording only a bare NUMBER under "
                   f"'Came from (n)', with no ids typed, counts toward the tile but not "
                   f"toward that project total -- see the Reuse chart's own 'not listed' "
                   f"note below). Retired (Deprecated/Evolved to other tool) "
                   f"developments excluded from both numbers.")
r2[1].metric("Projects that benefited from tools", n_projects_benefited,
              help="Distinct real user projects with something recorded under 'User "
                   "projects served' -- the PROJECT side of the same picture (vs. the tile "
                   "to its left, which counts developments/tools). Retired developments "
                   "excluded.")
r2[2].metric("Constant use (Project Management)", n_constant_use,
              help="Developments used daily / by everyone rather than tied to a countable "
                   "project. Counted in 'Developments'; one with projects recorded also "
                   "counts in the Reuse tiles to the left.")

# Gaps & potential: what's still unaccounted for, and the audience/value upside.
r3 = st.columns(3)
r3[0].metric("Developments with deliverables", f"{n_with_deliverable} of {n_deliverable_pop}",
              help=f"Developments with at least one gain ticked, out of all {n_deliverable_pop}. "
                   f"Those ticked 'ADA or Project organization only' ({n_ada_live}) never "
                   f"count in the first number.")
# Not "with external users" -- the workbook's x marks a development that COULD reach past the
# institution, which is a potential, not a count of users who already exist out there (same
# rename as kc._AUDIENCE_FLAG_LABELS applies to the audience chart's own row, so they agree).
r3[1].metric("With potential external reach", n_external,
              help="Of the Developments count (top), so retired ones are left out. A "
                   "potential, not a count of external users who exist today.")
r3[2].metric("With a market equivalent", n_market,
              help="Of the Developments count (top), so retired ones are left out. One that "
                   "took over a retired one's price counts.")

with st.expander(f"ℹ️ How 'Delivered', '{IN_USE_LABEL}' and 'Potential' are decided"):
    st.markdown(
        "Every development sits on a 3-step ladder, and the call is made from LIVE dashboard "
        "data wherever possible, not from this workbook's own say-so:\n\n"
        "- **Delivered** -- a Special Project you've ticked **Delivered** or **✅ Project "
        "finished** on the Special Projects page (saved to `Special_Projects_Ratings.xlsx`), "
        "OR a **Tool** with **Delivered** ticked on the Tools page -- handed off to someone "
        "outside this workflow. **Delivered to** records who, and plays no part in this "
        "decision. Its gains are banked.\n"
        f"- **{IN_USE_LABEL}** -- not finished/delivered, but demonstrably being used already "
        "(the underlying state is still called \"In use\" everywhere in the data -- only this "
        "label spells out that it covers something still being actively built/iterated on "
        "too, e.g. the Open Analysis Toolkit). Any ONE of these moves it here: it serves a "
        "real user project (listed under **User projects served** on the Reuse sheet), OR "
        "another development names it as where **it** came from (listed under that other "
        "development's **Came from**, on the Reuse sheet -- having spawned something else is "
        "itself proof of use), OR it's a **Tool** not tagged **Deprecated** or **Evolved to "
        "other tool** on the Tools page (tools are living things with no \"Completed\" concept "
        "-- they're in use until retired or delivered).\n"
        "- **Potential** -- none of the above yet; the gains are real but still ahead of it.\n\n"
        "**Delivered and still developing:** a Special Project ticked **Delivered** but not "
        f"finished counts twice, under **Delivered** and under **{IN_USE_LABEL}**. The "
        "charts colour it as Delivered.\n\n"
        "**A Special Project that is also a tool** stays one development. It is **Delivered** "
        "if the tool is ticked **Delivered** or the project is ticked **Delivered** or "
        "finished, and otherwise "
        f"**{IN_USE_LABEL}** while the tool isn't retired.\n\n"
        "**What leaves the counts:** only a retirement tag, **Deprecated** or **Evolved to "
        "other tool**. For a Special Project that is also a tool, only the tool's tag counts. "
        "**Active** never hides anything, it only records whether ADA uses it now; nor does "
        "another development growing out of it.\n\n"
        f"So to move a Special Project from Potential to {IN_USE_LABEL} without waiting for "
        "it to finish: add a user project id (`GEN_###` / `PROT_###`) under **User projects "
        "served**, or add it to another development's **Came from** list, on the Reuse sheet.\n\n"
        "Where none of this finds a match by name (a development this workbook tracks but the "
        "other pages don't recognize the same way), it falls back to the workbook's own "
        "**Status** column as a best guess -- shown as `match_source = \"status\"` in the "
        "underlying data, versus `\"ratings\"` or `\"tools\"` for a live match."
    )

# The "Delivered, in use & potential gains" stacked bar chart used to sit here. It was
# fig_gains_matrix's COLUMN MARGIN drawn as a second picture -- a bar's length was the number
# of dots in that gain's column and its segments were those dots' own state colours -- so the
# page carried two renderings of one table that had to be kept in agreement. The matrix now
# carries the margins itself (row totals right, column totals below), which is the whole of
# what the bar chart said. Its one piece of genuinely derived commentary survives below.


def _insight_caption(gains_long):
    """How many of the matrix's dots are in each state, theme by theme (the two outward-facing
    themes together), so the counts cover every dot. A dot is one development x one gain, not a development, and counts once
    under its row's colour: a Delivered development that is still being developed is Delivered
    here, unlike in the state tiles, so the three counts add up to the group's total."""
    def split(label, groups):
        states = gains_long.loc[gains_long["Group"].isin(groups), "state"]
        if states.empty:
            return f"{label}: no dots."
        counts = ", ".join(f"{int((states == state).sum())} {name.lower()}"
                           for state, name in kd.GAIN_STATE_LABELS.items())
        return f"{label}: {counts}."

    # Capability is also where a gain column the code doesn't know yet lands.
    return ("Dots by state. "
            + " ".join([split("Efficiency", ["Efficiency"]), split("Capability", ["Capability"]),
                        split("Outward-facing (visibility & reach)",
                              ["Innovation & visibility", "Reach & relationships"])]))


# _audience_coverage/_reuse_coverage used to live here as page-local functions; moved into
# kpi_data.py (kd.audience_coverage/kd.reuse_coverage) to match the private repo's own
# refactor -- they're generic over any `developments`/`reuse` frame, nothing page-specific.


# --- What delivers what ------------------------------------------------------------------
st.subheader("What delivers what", anchor="gains-matrix")
# Retired developments (tagged Deprecated or Evolved to other tool -- kd.retired, see
# load_expected_gains' own docstring) are kept OUT of the live grid below by default, same
# as the Tools page's own "🗃️ Retired" section -- a development that evolved into another
# should read through its successor instead, not sit here forever just because it still has a
# (empty) gains-store row. Still on the record, one click away, never deleted.
#
# Only the plain "Deprecated" tag (kd.only_deprecated) gets its OWN section below, though --
# an "Evolved to other tool" development's successor already carries its story (no second
# record needed), so giving it a section would just be empty accounting.
# It is still excluded from the live grid/editor above like any other retired development --
# this only decides which retired ones ALSO get a dedicated view of their own.
developments_hidden = developments[developments["retired"] & developments["only_deprecated"]]
gains_long_shown = gains_long[gains_long["ID"].isin(_live_devs["ID"])]
gains_long_hidden = gains_long[gains_long["ID"].isin(developments_hidden["ID"])]

st.plotly_chart(
    kc.fig_gains_matrix(gains_long_shown, _live_devs, STATE_COLORS, gain_columns, gain_groups, GROUP_COLORS),
    width="stretch",
)
st.caption(_insight_caption(gains_long_shown))
with st.expander("ℹ️ How these numbers are calculated"):
    st.markdown(
        f"- Every dot in a row shares that development's state -- Delivered reads green, "
        f"{IN_USE_LABEL} blue, Potential grey, top to bottom.\n"
        "- Every dot is **filled**: a gap means that development doesn't deliver that gain, "
        "never that it only might.\n"
        f"- The coloured header strip groups the {len(gain_columns)} gains into their 4 themes.\n"
        "- **Totals** sit on both margins -- gain types per development down the right, "
        f"developments per gain along the bottom. Hover a column total for its Delivered / "
        f"{IN_USE_LABEL} / Potential split.\n"
        "- Retired developments (tagged **Deprecated** or **Evolved to other tool**) are "
        "left out of this grid and its totals. The Deprecated ones get their own section "
        "below, 🗃️ Retired; one that evolved into another tool has no view here -- "
        "its successor already carries the story."
    )

# Lookups for the grid editors below, defined here so both the live and the retired editor
# can use them whatever READONLY is.
state_by_id = dict(zip(developments["ID"], developments["state"]))
still_in_use_ids = set(developments.loc[developments["delivered_still_in_use"], "ID"])
developing_ids = set(developments.loc[developments["still_developing"], "ID"])

if not READONLY:
    # Directly under the chart it feeds, not in a settings corner: ticking a box here is the
    # same action as adding a dot up there, and the two being adjacent is what makes that
    # obvious without explaining it.
    with st.expander("✏️ Edit what delivers what"):
        st.caption("Tick a box and that development claims that gain. **State** is derived "
                   "from live Special Projects / Tools status and can't be set here -- mark a "
                   "project finished on its own page, or record reuse on its card, to move it.")
        try:
            gains_sheets = kcache.load_gains_sheets()
        except (FileNotFoundError, PermissionError):
            st.error("Couldn't open gains.xlsx to edit — it's open in Excel (or locked by "
                     "OneDrive). Close it and refresh.")
        else:
            kge.render_gain_toggles(gains_sheets, gain_columns, state_by_id, still_in_use_ids,
                                     row_ids=set(_live_devs["ID"]),
                                     developing_ids=developing_ids)
            st.divider()
            st.markdown("**Add a development**")
            st.caption("Anything on the Tools or Special Projects pages with no row here "
                       "doesn't appear on this page at all. These are the ones missing:")
            kge.render_add_development(
                kcache.load_gains_sheets(), sorted(unmatched_tools + unmatched_projects))

# Both retired views sit together, after the live chart/editor pair above rather than
# interleaved with them -- a reader works through "what's live" first, then "what's retired" as
# its own, self-contained pair (view, then edit).
if len(developments_hidden):
    with st.expander(f"🗃️ Retired developments ({len(developments_hidden)})",
                      expanded=False):
        st.caption("Tagged Deprecated on the Tools / Special Projects page -- left out of the "
                   "live grid above, same as the Tools page's own Retired section, but still "
                   "here for the record. One tagged 'Evolved to other tool' is also left out "
                   "of the grid above, with no section of its own: its successor already "
                   "carries its story.")
        st.plotly_chart(
            kc.fig_gains_matrix(gains_long_hidden, developments_hidden, STATE_COLORS,
                                 gain_columns, gain_groups, GROUP_COLORS),
            width="stretch",
        )
    if not READONLY:
        with st.expander(f"🗃️ Edit retired ({len(developments_hidden)})",
                          expanded=False):
            try:
                gains_sheets_retired = kcache.load_gains_sheets()
            except (FileNotFoundError, PermissionError):
                st.error("Couldn't open gains.xlsx to edit — it's open in Excel (or locked by "
                         "OneDrive). Close it and refresh.")
            else:
                kge.render_gain_toggles(gains_sheets_retired, gain_columns, state_by_id,
                                         still_in_use_ids, row_ids=set(developments_hidden["ID"]),
                                         widget_key_suffix="_retired",
                                         developing_ids=developing_ids)

# --- Audience & outputs -------------------------------------------------------------------
st.subheader("Audience & outputs", anchor="gains-audience")
# The coverage counts ride inside the figure, under its title, rather than in a caption
# below it: they are what the chart is showing, so they belong where it is being read.
# Retired developments (same `_live_devs` population as the row-1 ladder above) are left out
# here too -- a Deprecated/Evolved development claiming an audience flag is a
# stale fact, not a live one, same reasoning as every other discount on this page today.
_aud_subtitle, _aud_detail = kd.audience_coverage(_live_devs)
st.plotly_chart(
    kc.fig_audience_outputs(_live_devs, STATE_COLORS, ADA_COLOR, subtitle=_aud_subtitle),
    width="stretch",
)
with st.expander("ℹ️ How these numbers are calculated"):
    st.markdown(_aud_detail)

if not READONLY:
    with st.expander("✏️ Edit audience & outputs"):
        st.caption("Tick a box to flag that audience. **ADA or Project organization only** "
                   "is its own tick; **Output level** is a separate dropdown. A development "
                   "that took over a retired one's price counts as Market-equivalent value "
                   "even if unticked."
                   + (" Deprecated ones are edited in their own section below."
                      if len(developments_hidden) else ""))
        try:
            audience_sheets = kcache.load_gains_sheets()
        except (FileNotFoundError, PermissionError):
            st.error("Couldn't open gains.xlsx to edit — it's open in Excel (or locked by "
                     "OneDrive). Close it and refresh.")
        else:
            kge.render_audience_editor(audience_sheets, row_ids=set(_live_devs["ID"]))

    if len(developments_hidden):
        with st.expander(
                f"🗃️ Edit retired audience & outputs ({len(developments_hidden)})",
                expanded=False):
            try:
                audience_sheets_retired = kcache.load_gains_sheets()
            except (FileNotFoundError, PermissionError):
                st.error("Couldn't open gains.xlsx to edit — it's open in Excel (or locked by "
                         "OneDrive). Close it and refresh.")
            else:
                kge.render_audience_editor(audience_sheets_retired,
                                            row_ids=set(developments_hidden["ID"]),
                                            widget_key_suffix="_retired")

# --- Value potential: its own full-width section ------------------------------------------
# Used to sit squeezed into the narrow right column beside the audience chart, under a bare
# bold line rather than a real heading -- which buried the one place on this page that puts a
# number on what these developments would cost to buy. It's a section in its own right now:
# own subheader, own page-nav entry, full page width, and every row visible without scrolling.
st.subheader("Value potential", anchor="gains-value")
st.caption(
    "Researched market prices for what an equivalent service would cost elsewhere -- "
    "shown only to convey *potentiality*, the scale of what these developments stand in "
    "for. They are not income, and nothing below is ever totalled."
)
if len(value):
    value_retired = value["retired_as"] != ""
    value_scope = st.segmented_control(
        "Show", ["Current", "Include retired"], default="Current", required=True,
        key="gains_value_scope", disabled=not value_retired.any(),
        help="When a development evolves into another one, the new one takes over its price, "
             "unless it already has its own. That needs the old one tagged Evolved to other "
             "tool, and picked under Grew out of on the new one's card. Greyed out while no "
             "development in this table is retired.")
    value_shown = value if value_scope == "Include retired" else value[~value_retired]
    still_in_use_by_id = dict(
        zip(developments["ID"], developments["delivered_still_in_use"]))
    developing_by_id = dict(zip(developments["ID"], developments["still_developing"]))

    def _value_row(row):
        """One table row. A retired one shows its tag instead of the state it last had."""
        note = f"Price taken over from {row['inherited_from']}" if row["inherited_from"] else ""
        if row["retired_as"]:
            color, status, extra = TOKENS["ink3"], row["retired_as"], ""
        else:
            color = STATE_COLORS[row["state"]]
            # Same wording as every chart above. "still in use" / "still developing" adds to
            # the state, it isn't a 4th one (see kd._delivered_still_in_use).
            status = kd.GAIN_STATE_LABELS.get(row["state"], row["state"])
            extra = ("still developing" if developing_by_id.get(row["ID"])
                     else "still in use" if still_in_use_by_id.get(row["ID"]) else "")
        price, unit = kd.value_price(row)
        text = lambda v: "" if pd.isna(v) else html.escape(str(v))
        sub = lambda v: f'<div class="gv-sub">{html.escape(v)}</div>' if v else ""
        return (f'<tr{" class=gv-retired" if row["retired_as"] else ""}>'
                f'<th scope="row">{text(row["Project"])}{sub(note)}</th>'
                f'<td class="gv-price">{price}{sub(unit)}</td>'
                f'<td>{text(row["Value basis"])}</td><td>{text(row["Audience"])}</td>'
                f'<td><span class="gv-pill"><span class="gv-dot" style="background:{color}">'
                f'</span>{html.escape(status)}</span>{sub(extra)}</td></tr>')

    # Plain HTML because st.dataframe can't wrap a cell: the basis text was cut short.
    st.html(f"""<style>
.gv-wrap {{ overflow-x: auto; border: 1px solid {TOKENS['line']}; border-radius: 12px; }}
.gv-table {{ width: 100%; border-collapse: collapse; font-size: 0.92rem; }}
.gv-table th, .gv-table td {{ padding: 0.7rem 0.8rem; text-align: left; vertical-align: top; }}
.gv-table thead th {{
  background: {TOKENS['card']}; color: {TOKENS['ink2']}; font-size: 0.72rem; font-weight: 600;
  text-transform: uppercase; letter-spacing: 0.06em; vertical-align: bottom;
}}
.gv-table tbody tr {{ border-top: 1px solid {TOKENS['line']}; }}
.gv-table tbody th {{ font-weight: 600; min-width: 9rem; }}
.gv-table td:nth-child(3) {{ min-width: 11rem; }}
.gv-table td:nth-child(4) {{ min-width: 9.8rem; }}
.gv-table .gv-price {{
  font-family: "IBM Plex Mono", ui-monospace, monospace; font-weight: 600; font-size: 1.05rem;
  text-align: right; white-space: nowrap;
}}
.gv-table thead th.gv-num {{ text-align: right; }}
.gv-sub {{
  font-family: "IBM Plex Sans", sans-serif; font-size: 0.78rem; font-weight: 400;
  color: {TOKENS['ink2']}; margin-top: 0.1rem;
}}
.gv-pill {{
  display: inline-flex; align-items: center; gap: 0.4rem; white-space: nowrap;
  border: 1px solid {TOKENS['line']}; border-radius: 999px; padding: 0.08rem 0.65rem;
  font-size: 0.8rem; font-weight: 600;
}}
.gv-dot {{ width: 0.55rem; height: 0.55rem; border-radius: 50%; }}
.gv-retired th, .gv-retired .gv-price {{ color: {TOKENS['ink2']}; font-weight: 400; }}
</style><div class="gv-wrap"><table class="gv-table"><thead><tr>
<th scope="col">Development / tool</th><th scope="col" class="gv-num">Market equivalent</th>
<th scope="col">What the price is based on</th><th scope="col">Audience</th>
<th scope="col">Status</th></tr></thead>
<tbody>{"".join(_value_row(r) for _, r in value_shown.iterrows())
         or '<tr><td colspan="5">No current rows.</td></tr>'}</tbody></table></div>""")
    value_hidden = kd.value_not_listed(value)
    if value_hidden and value_scope == "Current":
        st.caption(f"{len(value_hidden)} retired and not listed: {', '.join(value_hidden)}.")
else:
    st.caption("No value rows recorded yet.")

if not READONLY:
    with st.expander("✏️ Edit value potential"):
        st.caption("A development can only be picked from the list -- the row is stored "
                   "against its id, so a free-typed name would have nothing to attach to. "
                   "Leave the price blank when none was researched. A successor with no price "
                   "of its own shows the retired development's row instead; edit it there.")
        try:
            value_sheets = kcache.load_gains_sheets()
        except (FileNotFoundError, PermissionError):
            st.error("Couldn't open gains.xlsx to edit — it's open in Excel (or locked by "
                     "OneDrive). Close it and refresh.")
        else:
            kge.render_value_editor(value_sheets)

# --- Reuse: built out of real user work, and who benefits from it --------------------------
st.subheader("Reuse: built out of real user work, and who benefits", anchor="gains-reuse")
_reuse_subtitle, _reuse_detail = kd.reuse_coverage(reuse, developments)
st.plotly_chart(
    kc.fig_reuse_both_directions(reuse, STATE_COLORS, project_lookup, subtitle=_reuse_subtitle),
    width="stretch",
)
with st.expander("ℹ️ How these numbers are calculated"):
    st.markdown(_reuse_detail)
    constant_use_names = list(reuse.loc[reuse["constant_use"], "Development / tool"])
    if constant_use_names:
        st.markdown("- **Constant-use** developments: " + ", ".join(constant_use_names) + ".")

# --- Lineage: a TREE of development -> development lineage, and nothing else ---------------
# Deliberately split out of the reuse picture above: "built from user work" (14 edges) and
# "benefits" (0) used to share a chart with "evolved into" (3), and the handful of "evolved
# into" edges this chart exists to surface were the least visible thing in it. User-project
# ids never appear here at all -- that's the whole point of the split; they live in the Reuse
# chart above, which already says in full which user work fed each development and who
# benefits from it. (An earlier "development cards" section repeated those same two lists as
# chips below this chart; it was dropped for exactly that reason -- it added no information
# the Reuse chart didn't already carry, it just made the page longer.)
st.subheader("Lineage: development evolution", anchor="gains-lineage-tree")
link_cols = st.columns(2)
link_cols[0].page_link("pages/3_Tools.py", icon="🛠️",
                        label="Edit a tool's Status / Delivered to / lineage")
link_cols[1].page_link("pages/2_Special_Projects.py", icon="🎯",
                        label="Edit a Special Project's Status / Delivered to / lineage")
n_evolved = int(reuse["came_from_developments"].map(len).sum())
if not n_evolved:
    st.info("No development has grown out of another yet -- every **Came from** entry on the "
            "Reuse sheet today names a user project, never another development/tool. Add a "
            "development id (e.g. `SP01`) or a tool/Special-Project name under another "
            "development's **Came from** column there to grow this tree.")
else:
    st.plotly_chart(
        kc.fig_lineage_tree(developments, reuse, STATE_COLORS,
                            parent_status=data["lineage_parent_status"],
                            parent_state=data["lineage_parent_state"]),
        width="stretch",
    )
    with st.expander("ℹ️ How to read this tree"):
        st.markdown(
            "- **Only** development → development edges: a Special Project or tool literally "
            "spawning another, e.g. an AI skill later rebuilt as a full Special Project. No "
            "user-project id is ever drawn here — those are the Reuse chart above.\n"
            "- **Shape** is Special Project / Tool / AI Skill. **Fill** is the same "
            f"Delivered / {IN_USE_LABEL} / Potential colour as every chart on this page.\n"
            "- A **hollow** node has no state to show — either deprecated (the usual, healthy "
            "end for a parent its child took over; the Tools/Special Projects page holds the "
            "reason) or simply not tracked in the gains workbook. Hover it to see which — a node "
            "can ALSO say it was **delivered** to someone outside this workflow, independently of "
            "(and even alongside) being deprecated: the two are separate facts, see **Delivered "
            "to** on the link above.\n"
            "- The **arrow** runs from the older one to the one that grew out of it. A violet "
            "arrow means it was **replaced by** it (the older one is tagged **Deprecated** or "
            "**Evolved to other tool** — Request Triage Tool → Template Library); a sienna one "
            "means it **led to** it and carries on (QC Dashboard → Dataset "
            "Browser). Record only what a development grew out of, on its own card under "
            "**🔗 Reuse & lineage** (links above)."
        )
    st.caption("A development can be expected to spawn more than one tool -- each new one "
               "joins this chart on its own the moment its card names that parent under "
               "**Grew out of**.")

# --- Data health: only worth a section if there's actually something to flag ---------------
# Shrinking by design. Three of its checks existed because this data was typed into Excel by
# hand, where a mistyped "GEN_O31" silently vanished from a chart with no error anywhere; now
# that projects are picked from a dropdown and developments from the live list, those three
# can only fire on rows that predate the editors (or a hand edit made in Excel afterwards).
# What it still earns its place for is the last check -- a gain column the code has never been
# told about, which no editor can catch because the column set is deliberately open-ended.
if unmatched_tools or unmatched_projects or unmatched_reuse_ids or ungrouped_gains or notes:
    st.subheader("Data health", anchor="gains-health")
    if unmatched_tools:
        st.caption("Tools with no row in the gains store at all (not counted on this page "
                   "until they get one -- add them under **✏️ Edit what delivers what** above): "
                   + ", ".join(unmatched_tools))
    if unmatched_projects:
        st.caption("Special Projects with no row in the gains store at all (not counted on "
                   "this page until they get one -- add them under **✏️ Edit what delivers "
                   "what** above): " + ", ".join(unmatched_projects))
    if unmatched_reuse_ids:
        st.caption("Reuse user project ids with no match in the project tracker (any "
                   "reporting period) -- a leftover typo from before these were picked from a "
                   "list; fix it on that development's card: " + ", ".join(unmatched_reuse_ids))
    if ungrouped_gains:
        st.caption("Gain column(s) in the gains store not yet assigned to a group (shown under "
                   f"**{kd.GAIN_FALLBACK_GROUP}** for now until the code recognizes the name): "
                   + ", ".join(ungrouped_gains))
    if notes:
        with st.expander("Notes & assumptions"):
            st.markdown("\n".join(f"- {n}" for n in notes))
else:
    anchor("gains-health")
