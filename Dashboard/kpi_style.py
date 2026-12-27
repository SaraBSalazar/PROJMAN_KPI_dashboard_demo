"""Shared visual identity for the KPI dashboard pages.

The base theme (colors, fonts, radii) lives in .streamlit/config.toml; this module adds the
polish config.toml can't express -- the IBM Plex webfonts (the snapshot page's faces, so the
live app and the shared page read as one product), metric tiles rendered as cards,
pill-style in-page navigation, and heading rhythm -- plus the small page helpers (header,
anchor, page_nav) that every page shares. Call inject() once per page, right after
st.set_page_config, with the same dark flag handed to kpi_charts.set_theme."""

import zipfile
from pathlib import Path

import streamlit as st
from streamlit.runtime.pages_manager import PagesManager

import kpi_cache as kcache
import kpi_data as kd

# Images that belong to the app itself (not exported charts, which live in ../Images). The
# demo ships none: the CV page asks for a mark by name and simply leaves it out when the
# file isn't there, so dropping one in is all it takes. Streamlit serves this folder at
# app/static/<name> (enableStaticServing in .streamlit/config.toml), so pages reference the
# URL rather than the path -- an <img> keeps an animated GIF animated, st.image does not.
STATIC = Path(__file__).resolve().parent / "static"


def static_url(name):
    """The served URL for a file in static/, or None when it isn't there."""
    return f"app/static/{name}" if (STATIC / name).exists() else None

# Same token values as export_snapshot.py's CSS and kpi_charts' light/dark themes.
LIGHT = dict(card="#eef1f4", ink2="#52514e", ink3="#898781", line="#b9c2cb",
             accent="#1f5c99", accent_soft="#eef3f8")
DARK = dict(card="#232321", ink2="#d0cec7", ink3="#938f87", line="#3c3b38",
            accent="#4a84c9", accent_soft="#223042")


def inject(dark: bool):
    """Load the webfont and apply the page polish for the active (light/dark) theme."""
    # When the first request a server gets is a link to one page, Streamlit runs that file from
    # pages/ by itself and KPI_Report.py never runs: no read-only menu, no new year.
    # st.navigation turns that mode off for good, but only once it has run, so turn it off and
    # start over. (AppTest forgets it between runs: there, every run of a page reached with
    # switch_page restarts, which drops a button click.)
    if PagesManager.uses_pages_directory:
        PagesManager.uses_pages_directory = False
        st.rerun()
    t = DARK if dark else LIGHT
    # Light mode only: a switch that is OFF draws its track at 15% alpha of a grey-blue, which
    # on the near-white page is almost the page colour, so its white knob has nothing to sit
    # against and the control reads as absent. The track is darkened to the ink3 token (about
    # 3:1 against the page) only while the switch is unchecked, and only for the Time Tracker's
    # "Show what was planned" switch, so the ON state and every other switch keep their look.
    # Dark mode's off track is already visible, so it gets no rule at all.
    light_switch = "" if dark else f"""
.st-key-tt_show_planned label:has(input[role="switch"]:not(:checked)) > div:first-of-type {{
  background: {LIGHT['ink3']};
}}
"""
    # The trailing empty div is deliberate: st.html moves a style-only body out of the page flow,
    # which would lift every page by one element gap.
    st.html(
        f"""<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;600&display=swap');

/* Headings: tighter and a touch heavier than Streamlit's default */
h1 {{ font-weight: 700 !important; letter-spacing: -0.015em; }}
h2, h3 {{ font-weight: 650 !important; letter-spacing: -0.01em; }}

/* Metric tiles as cards */
[data-testid="stMetric"] {{
  background: {t['card']};
  border: 1px solid {t['line']};
  border-radius: 12px;
  padding: 0.85rem 1.1rem;
}}
/* Long titles (several tiles run two or three words past what the column can show in one
   line) wrap instead of truncating with an ellipsis -- unreadable beats ugly. */
[data-testid="stMetricLabel"] {{
  overflow: visible;
}}
[data-testid="stMetricLabel"] p {{
  font-size: 0.75rem;
  font-weight: 600;
  text-transform: uppercase;
  letter-spacing: 0.06em;
  color: {t['ink3']};
  white-space: normal;
  overflow-wrap: break-word;
  text-overflow: clip;
  overflow: visible;
}}
[data-testid="stMetricValue"] {{
  font-family: "IBM Plex Mono", ui-monospace, monospace;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
}}

/* Tabs: clearer labels, a little air between them */
[data-testid="stTabs"] [data-baseweb="tab-list"] {{ gap: 0.35rem; }}
[data-testid="stTabs"] [data-baseweb="tab"] {{ font-weight: 600; }}

/* In-page jump links (page_nav) as pill chips */
.page-nav {{ display: flex; flex-wrap: wrap; gap: 0.45rem; margin: 0.15rem 0 0.9rem; }}
.page-nav a {{
  background: {t['accent_soft']};
  color: {t['accent']} !important;
  border: 1px solid transparent;
  border-radius: 999px;
  padding: 0.22rem 0.85rem;
  font-size: 0.84rem;
  font-weight: 600;
  text-decoration: none !important;
}}
.page-nav a:hover {{ border-color: {t['accent']}; }}

/* Page header block */
.kpi-sub {{ color: {t['ink2']}; font-size: 0.95rem; margin: -0.35rem 0 0.9rem; }}
/* header()'s st.html subtitle has no Markdown wrapper to override that margin and size. */
[data-testid="stHtml"] .kpi-sub {{ margin: 0 0 -0.1rem; font-size: 1rem; }}

/* The chip row sits close to what follows it. */
.stElementContainer:has(.page-nav) {{ margin-bottom: -1rem; }}
{light_switch}
</style><div></div>""",
    )


def load_periods(needed=True):
    """The reporting years, newest first. Stops the page, saying why, when a workbook can't be
    read, or when there are none and the page has nothing to show without one (`needed`)."""
    try:
        periods = kcache.discover_periods()
    except (OSError, zipfile.BadZipFile) as exc:
        st.error(f"This page needs every KPI workbook in Data/, and one can't be read: "
                 f"`{exc}`. Close it if it's open in Excel, then reload.")
        st.stop()
    if needed and not periods:
        st.error("No reporting-year sheet found in any KPI*.xlsx file in Data/ (expected a "
                 "name like 2026_CALENDAR).")
        st.stop()
    return periods


def period_selector(periods):
    """The "Reporting period" selector the pages share. It opens on the current year, and a
    year picked on one page stays picked on the others. Returns the period."""
    labels = [p["label"] for p in periods]
    current = kd.current_year(periods)
    label = st.selectbox("Reporting period", labels,
                         index=labels.index(current) if current in labels else 0,
                         key="selected_period", persist_state="session")
    return next(p for p in periods if p["label"] == label)


def header(title, subtitle=None):
    """Page title with an optional one-line subtitle under it."""
    st.title(title)
    if subtitle:
        st.html(f'<p class="kpi-sub">{subtitle}</p>')


def store_error(path, exc, note=""):
    """A JSON store that is there but can't be read (kd.read_json_store's OSError)."""
    st.error(f"Couldn't read Data/{path.name}, so nothing will be written to it. "
             + (f"{note} " if note else "")
             + "Fix the file, or restore an earlier version from OneDrive.  \n"
             + f"Reason: `{exc}`")


def load_store(load, path, note=""):
    """`load()`, or None, with the reason on screen, when the store can't be read. A caller
    that gets None must not offer a save for that store."""
    try:
        return load()
    except OSError as exc:
        store_error(path, exc, note)
        return None


def store_locked(path):
    """For a save that hit a PermissionError."""
    st.error(f"Couldn't save — Data/{path.name} is locked (OneDrive sync?). Try again in a "
             "moment.")


def anchor(id_):
    """An invisible jump target -- lets page_nav() link here without adding a visible header.

    `id_` must not be the name of a `document` property ("timeline", "images", "links", "title"
    and so on): st.html's sanitiser silently strips such an id, and the link goes nowhere."""
    st.html(f'<div id="{id_}"></div>')


def confirm_delete(clicked, slot, ident, question, yes="Yes, delete"):
    """The "are you sure?" step behind a delete button. Pass the button's own return value as
    `clicked`; returns True only on the run where the answer is yes.

    Asked inline, not in an st.dialog: the Time Tracker's clock reruns the whole page every
    minute while a timer runs, which would close a dialog mid-question. Call it on a row of
    its own below the button, so a double-click on Delete can't land on the answer.

    `slot` is the session_state key that remembers which `ident` is being asked about: one
    question at a time per slot, never carried over to a different item. A page whose panel
    can close and reopen on the same item has to pop the slot when it closes."""
    if clicked:
        st.session_state[slot] = ident
    if slot not in st.session_state or st.session_state[slot] != ident:
        return False
    st.warning(f"{question} This can't be undone.", icon="⚠️")
    with st.container(horizontal=True):
        keep = st.button("Keep it", key=f"{slot}_keep")
        confirmed = st.button(yes, key=f"{slot}_yes", type="primary")
    if keep or confirmed:
        st.session_state.pop(slot, None)
    if keep:
        st.rerun()
    return confirmed


def page_nav(links):
    """links: list of (label, anchor_id). A row of pill-style in-page jump links."""
    chips = "".join(f'<a href="#{aid}">{label}</a>' for label, aid in links)
    st.html(f'<div class="page-nav">{chips}</div>')
