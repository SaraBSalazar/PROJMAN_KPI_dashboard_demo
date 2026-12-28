"""st.cache_data wrappers around kpi_data's file readers (mtime-keyed) and computations (argument-keyed).

Streamlit reruns the whole page script on every widget interaction, and kpi_data reads the
Excel/CSV files fresh each call -- correct, but it makes every click pay the full file-read
cost (the Add Data page alone re-opens every period workbook six times for its dropdowns).
File readers cache on modification time (`mtime_key`), while computation wrappers cache on
their arguments. Both preserve the "edit a file and just interact with any control to see
the update" behavior, so:

  - repeated reruns with unchanged files hit the cache (fast), and
  - any change to a file -- a dashboard save, or editing it directly in Excel -- bumps the
    mtime, which changes the cache key, which transparently reloads. The "edit a file and
    just interact with any control to see the update" behavior is preserved.

Note: parameters named with a leading underscore (like `_periods`) are deliberately
EXCLUDED from the cache key by st.cache_data -- the mtime_key params must NOT start with
an underscore or the cache would never invalidate.

Every cache has a `max_entries`: a changed file or argument adds an entry and nothing else
removes the old one, so an unbounded cache would grow for as long as the server runs.

kpi_data itself deliberately stays streamlit-free (the snapshot exporter imports it
headless); only this module and the pages know about st.cache_data.
"""

from datetime import date
from pathlib import Path

import streamlit as st

import kpi_activity as ka
import kpi_calendar as kcal
import kpi_data as kd


@st.cache_resource(show_spinner=False)
def activity_watcher():
    """The one kpi_activity.ActivityWatcher of this server process, started on the first call.

    The router calls it on every page load, so recording starts with the dashboard and not
    with the first visit to the Time Tracker: a timer can be running while only other pages
    are open."""
    watcher = ka.ActivityWatcher()
    watcher.start()
    return watcher


def _mtime(path):
    try:
        return Path(path).stat().st_mtime
    except OSError:
        return 0.0


def _period_files_key():
    return tuple(sorted((str(f), _mtime(f)) for f in kd.DATA_DIR.glob("KPI*.xlsx")))


class _PartialRead(Exception):
    """Carries a result built while a workbook was locked out of the cached function, since
    st.cache_data stores returned values but not exceptions. A lock leaves the mtime alone, so
    a cached partial result would outlive it."""

    def __init__(self, result):
        super().__init__("a workbook could not be read")
        self.result = result


def _allow_partial(cached, *key):
    try:
        return cached(*key)
    except _PartialRead as exc:
        return exc.result


def _noting_locks(reader, locked):
    """`reader`, adding to `locked` each OSError that kd is about to skip over. Only those: a
    malformed sheet stays malformed until the file changes, so skipping it is safe to cache."""
    def read(path, sheet):
        try:
            return reader(path, sheet)
        except OSError:
            locked.append(path)
            raise
    return read


@st.cache_data(show_spinner=False, max_entries=8)
def _load_timelog(dark, mtime_key):
    return kd.load_timelog(dark=dark)


def load_timelog(dark=False):
    return _load_timelog(dark, _mtime(kd.TIMELOG_PATH))


@st.cache_data(show_spinner=False, max_entries=8)
def _load_custom_tags(mtime_key):
    return kd.load_custom_tags()


def load_custom_tags():
    return _load_custom_tags(_mtime(kd.CUSTOM_TAGS_PATH))


@st.cache_data(show_spinner=False, max_entries=8)
def _load_tracker_prefs(mtime_key):
    return kd.load_tracker_prefs()


def load_tracker_prefs():
    """Raises OSError while the file can't be read, like kd.load_tracker_prefs."""
    return _load_tracker_prefs(_mtime(kd.TRACKER_PREFS_PATH))


@st.cache_data(show_spinner=False, max_entries=8)
def _load_time_entries(mtime_key):
    return kd.load_time_entries()


def load_time_entries():
    """The stopwatch store behind the Time Tracker page. st.cache_data hands back a copy per
    caller, so the page's start/stop/edit paths are free to mutate what they get before
    writing it back -- which is exactly what they all do. The file changes on nearly every
    interaction with that page, so this mostly earns its keep on the OTHER pages' reruns and
    on the tracker's own once-a-second running-clock fragment."""
    return _load_time_entries(_mtime(kd.TIME_ENTRIES_PATH))


@st.cache_data(show_spinner=False, max_entries=32)
def _load_push_record(week_start, mtime_key):
    return kd.load_push_record(week_start)


def load_push_record(week_start):
    return _load_push_record(week_start, _mtime(kd.PUSH_RECORD_PATH))


# entry_segments, timelog_push_preview and planner_segments are the exception to this module's
# name: they cache COMPUTATION, not a file read, and so are keyed on their own arguments rather
# than on an mtime. st.cache_data hashes a DataFrame argument by content, which is the right key
# here -- the tracker's frames are small (~100 rows), so hashing them costs far less than
# recomputing, and a frame that has changed (a save) misses the cache exactly as it should.
#
# They are here rather than in kpi_data for the reason at the top of this file: kpi_data stays
# streamlit-free so the snapshot exporter can import it headless.


@st.cache_data(show_spinner=False, max_entries=64)
def entry_segments(entries, week_start, now=None):
    """kd.entry_segments, cached. The Time Tracker calls it three times per run -- once live,
    once without `now` for the push preview, and once on the chart's frozen `now` -- and it is
    the single most expensive thing on that page's rerun. The live call's key carries a
    once-a-second timestamp and so mostly misses, by design: that is the one that has to be
    current. The other two have stable keys and hit on every rerun that didn't change the
    data, which is what a click on a block, a week change or a view toggle is.

    `max_entries` is higher here than on the mtime-keyed wrappers above, whose key space is one
    entry per distinct file state: the live call's key moves every second. 64 is generous for what's
    actually live at once (a handful of weeks x a few `now` values each) while capping the worst
    case; eviction just means the next call recomputes, which is cheap -- this cache's whole
    value is on repeated calls with the SAME key within one rerun cycle, not on holding every
    value that was ever computed."""
    return kd.entry_segments(entries, week_start, now=now)


@st.cache_data(show_spinner=False, max_entries=8)
def timelog_push_preview(timelog_df, timelog_raw, segments, week_start, sent=None):
    """kd.timelog_push_preview, cached on the same reasoning: its inputs only move when the
    time log or the tracked week does, but it is needed on every rerun, for the calendar's
    subtitle and the send panel."""
    return kd.timelog_push_preview(timelog_df, timelog_raw, segments, week_start, sent=sent)


@st.cache_data(show_spinner=False, max_entries=8)
def _unsent_weeks(current_week, log_key, entries_key, record_key):
    df, *_, raw_df = load_timelog()
    return kd.unsent_weeks(df, raw_df, load_time_entries(), current_week)


def unsent_weeks(today):
    """kd.unsent_weeks, cached until the week turns or one of its three files changes."""
    return _unsent_weeks(kd.week_start_of(today), _mtime(kd.TIMELOG_PATH),
                         _mtime(kd.TIME_ENTRIES_PATH), _mtime(kd.PUSH_RECORD_PATH))


@st.cache_data(show_spinner=False, max_entries=8)
def _load_planner_blocks(mtime_key):
    return kd.load_planner_blocks()


def load_planner_blocks():
    """The Planner's own store (Data/planner_blocks.csv), mtime-keyed like load_time_entries
    above -- except this one's key is a PAIR of mtimes, not one. kd.load_planner_blocks reads
    time_entries.csv too, to derive each block's `done` flag (see that function's own
    docstring) -- keying only on planner_blocks.csv's own mtime would mean deleting a block's
    tracked entry left the cached `done` stale until planner_blocks.csv next changed, which is
    exactly the lie `done` being DERIVED rather than stored is meant to prevent. Same multi-file
    reasoning as load_expected_gains' own mtime_key below, just for a cheap CSV pair rather
    than a heavier multi-workbook join."""
    return _load_planner_blocks((_mtime(kd.PLANNER_PATH), _mtime(kd.TIME_ENTRIES_PATH)))


@st.cache_data(show_spinner=False, max_entries=64)
def planner_segments(blocks, week_start):
    """kd.planner_segments, cached the same way kcache.entry_segments above is: ARGUMENT-keyed
    (st.cache_data hashes a DataFrame by content) rather than mtime-keyed, since this caches a
    COMPUTATION over an already-loaded frame, not a file read -- see that function's own
    docstring for why the two caching styles differ, and why max_entries bounds this one the
    same way."""
    return kd.planner_segments(blocks, week_start)


@st.cache_data(show_spinner=False, max_entries=8)
def _discover_periods(mtime_key):
    return kd.discover_periods()


def discover_periods():
    return _discover_periods(_period_files_key())


@st.cache_data(show_spinner=False, max_entries=32)
def _load_projects(xlsx_path, sheet_name, mtime_key):
    return kd.load_projects(xlsx_path, sheet_name)


def load_projects(xlsx_path, sheet_name):
    return _load_projects(str(xlsx_path), sheet_name, _mtime(xlsx_path))


@st.cache_data(show_spinner=False, max_entries=32)
def _load_meetings(xlsx_path, meetings_sheet, mtime_key):
    return kd.load_meetings(xlsx_path, meetings_sheet)


def load_meetings(xlsx_path, meetings_sheet):
    return _load_meetings(str(xlsx_path), meetings_sheet, _mtime(xlsx_path))


@st.cache_data(show_spinner=False, max_entries=8)
def _load_goals(mtime_key):
    return kd.load_goals()


def load_goals():
    return _load_goals(_mtime(kd.GOALS_PATH))


@st.cache_data(show_spinner=False, max_entries=8)
def _load_closed_years(mtime_key):
    return kd.load_closed_years()


def load_closed_years():
    return _load_closed_years(_mtime(kd.CLOSED_YEARS_PATH))


@st.cache_data(show_spinner=False, max_entries=8)
def _load_rollovers(mtime_key):
    return kd.load_rollovers()


def load_rollovers():
    return _load_rollovers(_mtime(kd.ROLLOVER_PATH))


@st.cache_data(show_spinner=False, max_entries=8)
def _load_tools(mtime_key):
    return kd.load_tools()


def load_tools():
    return _load_tools(_mtime(kd.TOOLS_PATH))


@st.cache_data(show_spinner=False, max_entries=8)
def _build_project_lookup(mtime_key):
    # The cached list of periods, because kd.discover_periods raises if a workbook is locked.
    # load_projects is called directly: this is already cached here, on every file's mtime.
    locked = []
    lookup = kd.build_project_lookup(discover_periods(), _noting_locks(kd.load_projects, locked))
    if locked:
        raise _PartialRead(lookup)
    return lookup


def build_project_lookup():
    """{} when the list of years can't be read: a page can do without descriptions."""
    try:
        return _allow_partial(_build_project_lookup, _period_files_key())
    except OSError:
        return {}


@st.cache_data(show_spinner=False, max_entries=8)
def _project_hours_all_years(mtime_key):
    locked = []
    # The cached list: kd.discover_periods opens every workbook, and raises if one is locked.
    hours = kd.project_hours_all_years(discover_periods(), kd.load_timelog()[0],
                                       _noting_locks(kd.load_projects, locked))
    if locked:
        raise _PartialRead(hours)
    return hours


def project_hours_all_years():
    return _allow_partial(_project_hours_all_years, (_period_files_key(), _mtime(kd.TIMELOG_PATH)))


@st.cache_data(show_spinner=False, max_entries=8)
def _load_expected_gains(mtime_key, period_key):
    # goals_df/tools_df/project_lookup are DataFrames/dicts -- not hashable, so they can't be
    # cache-key params. Loaded here instead; this function's own cache still only recomputes
    # when one of the source files (gains workbook, ratings sheet, tools inventory, or any
    # period workbook the Reuse-to-tracker join reads) actually changes.
    goals_df, tools_df = kd.load_goals(), kd.load_tools()
    try:
        lookup = _build_project_lookup(period_key)
    except _PartialRead as exc:
        raise _PartialRead(kd.load_expected_gains(goals_df, tools_df, exc.result)) from exc
    return kd.load_expected_gains(goals_df, tools_df, lookup)


def load_expected_gains():
    period_key = _period_files_key()
    mtime_key = (_mtime(kd.EXPECTED_GAINS_PATH), _mtime(kd.GOALS_PATH), _mtime(kd.TOOLS_PATH))
    return _allow_partial(_load_expected_gains, mtime_key, period_key)

@st.cache_data(show_spinner=False, max_entries=8)
def _load_gains_sheets(mtime_key):
    return kd.load_gains_sheets()


def load_gains_sheets():
    """The raw gains.xlsx sheets the editors read (kpi_gains_editor). Cached on the file's own
    mtime for the same reason every other loader here is, but it matters more for this one: the
    Tools page draws a reuse editor inside EVERY card, so an uncached read would re-open the
    workbook sixteen times per rerun. A save bumps the mtime, so the next rerun sees the change
    with no cache clearing at the call site.

    st.cache_data hands back a copy per caller, so an editor is free to mutate what it gets
    before writing it back -- which is exactly what they all do."""
    return _load_gains_sheets(_mtime(kd.GAINS_PATH))


@st.cache_data(show_spinner=False, max_entries=8)
def _load_project_tasks(mtime_key):
    return kd.load_project_tasks()


def load_project_tasks():
    """Cached task checklists. The file lives in a OneDrive-synced folder, where a read can
    block while OneDrive uploads the copy an edit just produced -- so re-reading it several
    times per rerun (and on every rerun that didn't change it) is what made the page stall.
    st.cache_data hands back a copy, so callers can still mutate what they get."""
    return _load_project_tasks(_mtime(kd.TASKS_PATH))


@st.cache_data(show_spinner=False, max_entries=32)
def _field_options(col, _periods, mtime_key):
    return kd.project_field_options(_periods, col)


def project_field_options(periods, col):
    return _field_options(col, periods, _period_files_key())


@st.cache_data(show_spinner=False, max_entries=32)
def _meeting_field_options(col, _periods, mtime_key):
    return kd.meeting_field_options(_periods, col)


def meeting_field_options(periods, col):
    return _meeting_field_options(col, periods, _period_files_key())


@st.cache_data(show_spinner=False, max_entries=8)
def _load_cv(mtime_key):
    return kd.load_cv()


def load_cv():
    """The CV content store. st.cache_data hands back a copy per caller, so the CV page is
    free to mutate what it gets before saving it -- which is exactly what its editors do."""
    return _load_cv(_mtime(kd.CV_PATH))


@st.cache_data(show_spinner=False, max_entries=8)
def _load_cv_outputs(mtime_key):
    return kd.load_cv_outputs()


def load_cv_outputs():
    return _load_cv_outputs(_mtime(kd.CV_OUTPUTS_PATH))


@st.cache_data(show_spinner=False, max_entries=8)
def _load_publications(mtime_key):
    return kd.load_publications()


def load_publications():
    return _load_publications(_mtime(kd.PUBLICATIONS_PATH))


@st.cache_data(show_spinner=False, max_entries=8)
def _cv_role_metrics(period_key, mtime_key, today):
    # Reads every period workbook, the tools inventory, the time log, the pause notes and
    # both output stores, then runs the turnaround maths per period -- by far the heaviest
    # thing the CV page asks for, and all of it keyed on the files it actually reads, so a
    # rerun that changed none of them costs nothing. `today` is in the key because "data as of"
    # and the lead times of open projects are both worked out from the current date.
    locked = []
    metrics = kd.cv_role_metrics(
        discover_periods(), load_projects_fn=_noting_locks(kd.load_projects, locked),
        load_meetings_fn=_noting_locks(kd.load_meetings, locked),
        tools_df=kd.load_tools(), timelog=kd.load_timelog(dark=False)[0],
        pause_notes=kd.load_pause_notes(), all_pubs=kd.load_publications(),
        all_outputs=kd.load_cv_outputs(),
    )
    if locked:
        raise _PartialRead(metrics)
    return metrics


def cv_role_metrics():
    mtime_key = (_mtime(kd.TOOLS_PATH), _mtime(kd.TIMELOG_PATH), _mtime(kd.PAUSE_NOTES_PATH),
                 _mtime(kd.PUBLICATIONS_PATH), _mtime(kd.CV_OUTPUTS_PATH))
    return _allow_partial(_cv_role_metrics, _period_files_key(), mtime_key, date.today())


@st.cache_data(show_spinner=False, max_entries=8)
def cv_pdf_bytes(html):
    """Headless-Chromium PDF render of the CV export HTML (kd.cv_html_to_pdf) -- unlike every
    other wrapper in this module, keyed on the HTML content itself rather than a file's mtime,
    since the content already captures everything upstream (the tracker, the CV store, cv_data
    changes) that could make yesterday's render stale. Worth caching here specifically because
    a headless browser launch costs a second or more, and the CV page would otherwise pay that
    on every rerun -- toggling Edit mode, saving an unrelated field -- not just an actual
    download click."""
    return kd.cv_html_to_pdf(html)


@st.cache_data(show_spinner=False, ttl=600, max_entries=8)
def fetch_calendar(url):
    """(kcal.load_calendar's payload, None), or (None, why it couldn't be read).

    One cache for the Time Tracker, the Planner and every browser session, so the calendar is
    downloaded once per ten minutes and a refresh anywhere is felt everywhere. Refreshing is
    `fetch_calendar.clear()`; a per-session counter in the key would restart at 0 on a page
    reload and bring an older download back.

    The error is returned, not raised, because st.cache_data doesn't store exceptions: raised,
    an unreachable calendar would cost every rerun another FETCH_TIMEOUT wait."""
    try:
        return kcal.load_calendar(url), None
    except kcal.CalendarError as exc:
        return None, str(exc)
