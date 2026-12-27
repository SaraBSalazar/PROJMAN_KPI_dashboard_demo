"""Smoke test: does every page still load against whatever's in ../Data right now?

Run from the Dashboard folder:

    python test_dashboard.py

Uses streamlit.testing.v1.AppTest to actually execute each page's script server-side and
check it raised nothing -- curling a running Streamlit app doesn't catch this, since every
route returns the same static shell regardless of what a page's own script does.

This is NOT a substitute for checking a change looks right in the browser -- it only
catches "the page crashed," not "the chart looks wrong" or "the number is off." Run it
after any change to kpi_data.py, kpi_charts.py, or a page, as a fast first check before
(or instead of) launching `streamlit run` by hand.

Reads the real ../Data, but never the real calendar: see _isolate_machine_state.
"""

import json
import os
import shutil
import sys
import tempfile
from datetime import datetime
from pathlib import Path

# KPI_Report.py is now a thin st.navigation router rather than a content page itself --
# AppTest.from_file("KPI_Report.py") runs it and lands on its default page (Overview), so it
# still exercises both the router and that page in one go. The actual Overview content also
# gets its own entry below so it's checked loading directly too, same as every other page.
MAIN_PAGE = "KPI_Report.py"
PAGES = [
    MAIN_PAGE,
    "pages/0_Overview.py",
    "pages/1_Projects_Review.py",
    "pages/2_Special_Projects.py",
    "pages/3_Tools.py",
    "pages/4_Add_Data.py",
    "pages/5_Gains.py",
    "pages/6_Publications_Courses.py",
    "pages/7_CV.py",
    "pages/8_Time_Tracker.py",
    "pages/9_Data_Health.py",
    "pages/10_Planner.py",
]


def _isolate_machine_state(tmp):
    """Point the calendar and activity-watcher files at `tmp`, and answer calendar fetches
    locally. Without this the Time Tracker and Planner pages download the real Google Calendar
    and overwrite the real cache, and the watcher writes to the real activity file.

    Must run before anything imports kpi_activity, which fixes STATE_DIR at import time. The
    calendar is served rather than left disconnected, so the pages' event-drawing code still
    gets exercised -- against a read-only copy of the last real calendar when there is one.

    Returns a list that gets one item per calendar fetch served."""
    real_base = os.environ.get("LOCALAPPDATA")
    real_cache = Path(real_base or tempfile.gettempdir()) / "kpi_dashboard" / "calendar_cache.ics"
    os.environ["LOCALAPPDATA"] = str(tmp)
    try:
        import kpi_activity as ka
        import kpi_calendar as kcal
    finally:
        # Only the import needed it; Playwright finds its browsers through the real one.
        if real_base is None:
            del os.environ["LOCALAPPDATA"]
        else:
            os.environ["LOCALAPPDATA"] = real_base
    if Path(tmp) not in ka.STATE_PATH.parents or Path(tmp) not in kcal.CACHE_PATH.parents:
        raise RuntimeError("kpi_activity was imported before the redirect -- refusing to run "
                           "against the real calendar cache")

    try:
        ics = real_cache.read_text(encoding="utf-8")
    except (OSError, ValueError):
        today = datetime.now().strftime("%Y%m%d")
        ics = ("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nBEGIN:VEVENT\r\nUID:smoke-test\r\n"
               f"DTSTART:{today}T100000\r\nDTEND:{today}T110000\r\nSUMMARY:Smoke test\r\n"
               "END:VEVENT\r\nEND:VCALENDAR\r\n")
    ka.STATE_DIR.mkdir(parents=True, exist_ok=True)
    kcal.SETTINGS_PATH.write_text(json.dumps({"url": "https://example.invalid/smoke.ics"}),
                                  encoding="utf-8")
    fetches = []

    def fetch_ics(url):
        fetches.append(url)
        return ics

    kcal.fetch_ics = fetch_ics
    return fetches


def main():
    tmp = tempfile.mkdtemp(prefix="kpi_smoke_")
    try:
        fetches = _isolate_machine_state(tmp)
        # Loading the Time Tracker records which time-log rows already agree with it.
        import kpi_data as kd
        kd.PUSH_RECORD_PATH = Path(tmp) / "time_log_sent.json"
        # The router creates a missing reporting year; a test must never write a real workbook.
        kd.create_current_year = lambda today=None: None
        return _run(fetches)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def _run(calendar_fetches):
    import kpi_data as kd

    print("--- data sanity ---")
    periods = kd.discover_periods()
    if not periods:
        print("FAIL: discover_periods() found no reporting periods in ../Data")
        return 1
    print(f"OK: {len(periods)} period(s), latest = {periods[0]['label']}")

    df, *_ = kd.load_timelog(dark=False)
    print(f"OK: track_time.csv loaded, {len(df)} rows")

    print("\n--- pages ---")
    from streamlit.testing.v1 import AppTest
    failed = []
    for page in PAGES:
        # Every page is reached THROUGH the router, not opened on its own: st.page_link only
        # resolves pages that st.navigation has declared, so a page holding a cross-link to
        # another one fails standalone while working perfectly in the real app.
        at = AppTest.from_file(MAIN_PAGE)
        if page != MAIN_PAGE:
            at.switch_page(page)
        at.run(timeout=30)
        if at.exception:
            failed.append(page)
            print(f"FAIL: {page}")
            for exc in at.exception:
                print(f"  {exc}")
        else:
            print(f"OK:   {page}")

    if failed:
        print(f"\n{len(failed)}/{len(PAGES)} page(s) failed: {', '.join(failed)}")
        return 1
    if not calendar_fetches:
        print("\nFAIL: no page asked for the calendar, so its drawing code was never exercised")
        return 1
    print(f"\nAll {len(PAGES)} pages loaded cleanly.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
