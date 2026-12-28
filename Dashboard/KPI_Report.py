"""Entrypoint / router for the KPI dashboard. Run with:  streamlit run KPI_Report.py

Just wires up st.navigation({section_header: [st.Page(...), ...]}) over the page files in
pages/ and runs the selected one -- the actual content lives in those files. st.navigation
is used instead of Streamlit's old pages/ auto-discovery specifically so the sidebar can
show section headings (Reporting / Development / Data) grouping related pages -- calling
st.navigation() switches PagesManager.uses_pages_directory off, so the files staying inside
pages/ no longer get auto-discovered/double-listed; they're only reachable through the
st.Page entries below.

The read-only query-param check below runs here too (ahead of every page, not just once)
because session_state -- not the URL -- is what actually keeps readonly mode in effect
across the sidebar's client-side page navigation, and a direct deep-link straight into a
page with ?readonly=true on it needs this same check to have run for that page as well."""

import streamlit as st

import kpi_cache as kcache
import kpi_data as kd

# A link with ?readonly=true hides every editing control on every page (session_state keeps
# it in effect across page navigation even if the URL's query string itself gets dropped by
# the sidebar's client-side routing; re-checking query_params each page still lets a direct
# deep-link into another page with ?readonly=true on it work on its own).
if st.query_params.get("readonly") is not None:
    st.session_state["readonly"] = st.query_params.get("readonly") in ("1", "true", "yes", "True")

# Sidebar icons are Material Symbols (":material/name:"), not emoji: they're monochrome, they
# take the theme's own ink colour, and they line up at one optical weight -- a row of emoji
# reads as decoration next to them. The browser-tab icon each page sets in its own
# st.set_page_config stays an emoji, where a flat glyph is the thing that's legible at 16px.
pg = st.navigation({
    "Reporting": [
        st.Page("pages/0_Overview.py", title="Overview", icon=":material/dashboard:", default=True),
        st.Page("pages/1_Projects_Review.py", title="Projects Review", icon=":material/folder_open:"),
        st.Page("pages/6_Publications_Courses.py", title="Publications & Courses",
                icon=":material/menu_book:"),
    ],
    "Development": [
        st.Page("pages/2_Special_Projects.py", title="Special Projects", icon=":material/flag:"),
        st.Page("pages/3_Tools.py", title="Tools & AI Skills", icon=":material/handyman:"),
        st.Page("pages/5_Gains.py", title="Gains & Outputs", icon=":material/trending_up:"),
    ],
    "Profile": [
        st.Page("pages/7_CV.py", title="CV", icon=":material/badge:"),
    ],
    "Planning": [
        # Both are editors with nothing to show read-only, so neither is offered to a
        # read-only viewer at all — same reasoning the Time Tracker's own exclusion already
        # had, now shared by the Planner. Both are also absent from the exported snapshot,
        # which builds its own fixed list of tabs.
        *([] if st.session_state.get("readonly", False) else [
            st.Page("pages/8_Time_Tracker.py", title="Time Tracker", icon=":material/timer:"),
            st.Page("pages/10_Planner.py", title="Planner", icon=":material/event_note:"),
        ]),
    ],
    "Data": [
        st.Page("pages/4_Add_Data.py", title="Add Data", icon=":material/edit_note:"),
        st.Page("pages/9_Data_Health.py", title="Data Health", icon=":material/health_and_safety:"),
    ],
})
# Started here, not on the Time Tracker page, so that time on the other pages is recorded too.
kcache.activity_watcher()

# The first load of a new calendar year sets that year up. Never from a read-only link.
if not st.session_state.get("readonly", False):
    year = kd.reporting_year_label()
    try:
        periods = kcache.discover_periods()
    except Exception as exc:
        periods = None
        st.warning("A KPI workbook in Data/ can't be read, so parts of the dashboard are "
                   f"missing: {exc}. Close it if it's open in Excel, then reload.", icon="⚠️")
    try:
        if periods is not None and not kd.year_is_set_up(periods, kcache.load_rollovers()):
            new_year = kd.create_current_year()
            if new_year:
                st.session_state["new_year_note"] = new_year
    except kd.PartialSaveError:
        st.warning(f"A file was locked while {year} was being set up, so it is only partly done. "
                   "The next load finishes it; there is nothing to restore.", icon="⚠️")
    except Exception as exc:  # whatever is wrong with a workbook, the pages must still open
        st.warning(f"{year} wasn't set up: {exc}. It's tried again on the next load.", icon="⚠️")

    note = st.session_state.get("new_year_note")
    if note:
        name = note["file"].name
        lines = [f"Created Data/{name} for {note['label']}." if note["created"] else
                 f"Data/{name} was already there, so only what it lacked was added.",
                 f"Projects carried over: {', '.join(note['carried']) or 'none'}.",
                 f"Special Projects carried over: {', '.join(note['special']) or 'none'}."]
        if note["from"] <= kd.LAST_SAMPLE_YEAR:
            lines[1:] = [f"It starts empty: the sample data stays in {note['from']}, in the period "
                         "selector."]
        if note["check"]:
            lines.append(f"Check the Closing Day in {note['from']} of: {', '.join(note['check'])}. "
                         "Those with a date before Register Project weren't carried over; those "
                         "with text instead of a date were.")
        st.success("  \n".join(lines), icon="🗓️")
        st.button("Got it", key="new_year_seen",
                  on_click=lambda: st.session_state.pop("new_year_note", None),
                  help=f"Hides this message. The lists stay in Data/{kd.ROLLOVER_PATH.name}.")
pg.run()
