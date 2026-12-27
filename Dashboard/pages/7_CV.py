"""CV — a CV page rebuilt over live data.

Stat cards, a year-by-year table, then collapsible sections. What makes it worth having in a
dashboard is where the content comes from.

  * Everything about the current role -- projects delivered, groups reached, tools built,
    time to deliver, turnaround by size, courses, posters -- is computed on every load
    (kd.cv_role_metrics) from the tracker, time log, tools inventory and output stores.
    None of it is stored in the CV, which is exactly what cv_data.json's own README asks for.
  * Everything only the CV knows -- roles, education, skills, awards, profiles -- lives in
    Data/cv_data.json and is mirrored to cv_data.xlsx on every save.
  * Publications, courses, teaching and conference contributions are the lifetime list with
    the period-tagged ADA entries folded in and marked, matched on title so nothing is
    listed twice.

The page reads as a CV by default. **✏️ Edit mode** (top right) opens an editor under each
section -- the same content, as forms and tables -- and nothing else changes, so you edit
what you were just reading."""

import traceback
import zipfile

import pandas as pd
import streamlit as st

import kpi_cache as kcache
import kpi_charts as kc
import kpi_cv_view as cvv
import kpi_data as kd
import kpi_style as ks
from kpi_style import page_nav

st.set_page_config(page_title="CV", page_icon="🧬", layout="wide")
DARK = st.context.theme.type == "dark"
kc.set_theme(dark=DARK)
ks.inject(dark=DARK)
MUTED_INK = "#938f87" if DARK else "#898781"

if st.query_params.get("readonly") is not None:
    st.session_state["readonly"] = st.query_params.get("readonly") in ("1", "true", "yes", "True")
READONLY = st.session_state.get("readonly", False)

_DEPENDS = "The figures and lists that depend on it, and the download, are hidden."
cv = ks.load_store(kcache.load_cv, kd.CV_PATH,
                   "The written sections and their editors are hidden.")
all_pubs = ks.load_store(kcache.load_publications, kd.PUBLICATIONS_PATH, _DEPENDS)
all_outputs = ks.load_store(kcache.load_cv_outputs, kd.CV_OUTPUTS_PATH, _DEPENDS)
pauses_readable = ks.load_store(kd.load_pause_notes, kd.PAUSE_NOTES_PATH, _DEPENDS) is not None
# The live figures are worked out from all three: a partial set gives wrong numbers, not gaps.
live = all_pubs is not None and all_outputs is not None and pauses_readable
try:
    periods = kcache.discover_periods()
except (OSError, zipfile.BadZipFile) as exc:
    live, periods = False, []
    st.error(f"A KPI workbook in Data/ can't be read, so the live figures are left out: "
             f"`{exc}`. Close it if it's open in Excel, then reload.")
metrics = kcache.cv_role_metrics() if live else None
totals = metrics["totals"] if live else None
timelog, CATEGORY_ORDER, CATEGORY_COLORS, _, _ = kcache.load_timelog(dark=DARK)
profile = None if cv is None else kd.cv_profile(cv)


def merged(section):
    """A CV section with the logged ADA outputs folded in, or None if either half is missing."""
    if cv is None or all_outputs is None:
        return None
    return kd.cv_section_with_outputs(cv, section, all_outputs)


publications = (None if cv is None or all_pubs is None
                else kd.cv_publications(cv, all_pubs))
conferences = merged("conference_contributions")
teaching = merged("teaching")
courses = merged("courses_certifications")
volunteering = merged("volunteering_languages")
counts = (None if publications is None or conferences is None
          else kd.cv_output_counts(publications, conferences))
ada_outputs = kd.cv_outputs_flat(all_outputs)
ada_pubs = kd.cv_outputs_flat(all_pubs)
try:
    gains = kcache.load_expected_gains()
    tools_summary = kd.cv_delivered_tools(gains)
except (FileNotFoundError, PermissionError):
    # Same optional-degrade as the rest of this page's live numbers -- gains.xlsx open in
    # Excel, or missing outright, shouldn't take the whole CV down with it.
    gains, tools_summary = None, None
try:
    completed = kd.completed_special_projects(kcache.load_goals())
except (FileNotFoundError, PermissionError):
    completed = []

if st.session_state.pop("cv_save_warning", None):
    st.warning(f"Saved, but couldn't update {kd.CV_XLSX_PATH.name} — close it in Excel to "
               "refresh the mirror on the next edit.", icon="⚠️")

top_left, top_right = st.columns([3, 1])
with top_right:
    EDIT = False if READONLY or cv is None else st.toggle(
        "✏️ Edit mode", value=False, key="cv_edit_mode",
        help="Opens an editor under each section. Off, the page is just the CV.")
if READONLY:
    top_left.info("📖 Read-only view — editing controls are hidden.", icon="📖")

st.markdown(cvv.css(DARK), unsafe_allow_html=True)


def save(message="Saved."):
    try:
        warning = kd.save_cv(cv)
    except PermissionError:
        ks.store_locked(kd.CV_PATH)
        return
    if warning:
        st.session_state["cv_save_warning"] = warning
    st.toast(message)
    st.rerun()


def clean(value):
    v = "" if value is None else str(value).strip()
    return "" if v in ("nan", "None", "NaT") else v


def show(*blocks):
    st.markdown(cvv.wrap(*blocks), unsafe_allow_html=True)


def section_editor(section, label, required=None, caption=None):
    """One CV section as an editable table. Every list section gets the same treatment, so
    there is nothing in cv_data.json that can only be changed by opening the file."""
    if not EDIT:
        return
    rows = cv.get(section, [])
    columns = kd.cv_section_columns(section, rows)
    with st.expander(f"✏️ {label}"):
        if caption:
            st.caption(caption)
        edited = st.data_editor(
            kd.table_frame(rows, columns), num_rows="dynamic", width="stretch",
            key=f"cv_editor_{section}",
        )
        if st.button("💾 Save", key=f"cv_save_{section}"):
            cv[section] = kd.table_rows(edited, columns, required=required or columns[0])
            save(f"{label} saved.")


def date_label(entry):
    """'Oct 2025 – present', or whatever `date_note` says when a role ran in separate stints."""
    note = clean(entry.get("date_note"))
    if note:
        return note

    def fmt(value):
        text = clean(value)
        if not text or text.lower() == "present":
            return "present"
        parsed = pd.to_datetime(text, errors="coerce")
        return parsed.strftime("%b %Y") if not pd.isna(parsed) else text

    return f"{fmt(entry.get('start'))} – {fmt(entry.get('end'))}"


def render_export():
    """The standalone CV page with today's numbers. It takes nothing from cv_data.json, so
    it is still offered when that file can't be read."""
    # The export only exists when there's a standalone CV page to refresh. That file is a
    # hand-built artefact, not something the dashboard creates, so its absence is a normal state
    # (a fresh copy of this app has none) rather than an error worth a warning.
    if not (kd.CV_HTML_PATH.exists() and metrics is not None):
        return
    st.markdown("##### Export")
    st.caption(f"The standalone CV page in Data/{kd.CV_HTML_PATH.name} carries the dashboard's "
               "numbers as placeholders. Both buttons below fill them in with what the tracker "
               "says right now and hand you a copy to send — the file in Data/ is left "
               "untouched.")
    try:
        html = kd.cv_html_with_live_metrics(metrics)
    except OSError:
        st.warning(f"Couldn't read Data/{kd.CV_HTML_PATH.name} — close it and reload.")
    else:
        today = pd.Timestamp.now().strftime("%Y%m%d")
        exp1, exp2 = st.columns(2)
        exp1.download_button(
            "⬇️ CV page with today's numbers", data=html,
            file_name=f"{kd.CV_HTML_PATH.stem}_{today}.html", mime="text/html",
        )
        try:
            pdf_bytes = kcache.cv_pdf_bytes(html)
        except Exception as exc:
            # Rendering the PDF means launching a headless Chromium instance (Playwright) --
            # an optional, somewhat heavy dependency, same spirit as every other
            # optional-degrade on this page: a missing/broken install shouldn't take the CV
            # page down, just this one button. Caught broadly since Playwright's own failure
            # modes range from "not installed" (ImportError) to "browser not installed" or a
            # renderer crash (its own Error/TimeoutError) -- some of which (e.g. a bare
            # NotImplementedError from a Windows asyncio event-loop mismatch) carry no message
            # at all, hence the class name always showing even when str(exc) is empty. The
            # full traceback goes to the terminal running `streamlit run`, not just this
            # one-line warning, since that's the only place it's actually diagnosable from.
            traceback.print_exc()
            detail = f"{type(exc).__name__}: {exc}" if str(exc) else type(exc).__name__
            exp2.warning(f"Couldn't render the PDF ({detail}) — the HTML download above still "
                         "works, or see Dashboard/HOW_TO_RUN.md for the one-time setup.",
                         icon="⚠️")
        else:
            exp2.download_button(
                "⬇️ CV as PDF", data=pdf_bytes,
                file_name=f"{kd.CV_HTML_PATH.stem}_{today}.pdf", mime="application/pdf",
            )


page_nav([
    ("Current role", "current-role"), ("Year over year", "year-trend"),
    *([] if cv is None else [("Expertise", "expertise"), ("Details", "details"),
                             ("Skills by era", "skills"), ("Profiles & export", "links")]),
])

# --- Who ---------------------------------------------------------------------------------
# A mark beside the name if the app has one: put logo.gif (and optionally logo_dark.gif, for
# a flat two-tone image that would read as a solid block in the other theme) in
# Dashboard/static/ and it appears. The demo ships none.
if cv is not None:
    show(cvv.header(profile, ks.static_url("logo_dark.gif" if DARK else "logo.gif")
                    or ks.static_url("logo.gif")))
    if EDIT:
        with st.expander("✏️ Name, role line, contact and summary"):
            with st.form("cv_profile_form"):
                name = st.text_input("Name", value=profile.get("name", ""))
                role = st.text_input("Role line", value=profile.get("role", ""))
                email = st.text_input("Email", value=profile.get("email", ""))
                about = st.text_area("Summary", value=profile.get("about", ""), height=150)
                if st.form_submit_button("💾 Save"):
                    kd.set_cv_profile(cv, {"name": name, "role": role, "email": email, "about": about})
                    save("Summary saved.")

    show(cvv.written_stats(cv["cv_stats"], "Institutional experience", "Institutional experience"))
    if counts is not None:
        show(cvv.outputs_stats(counts, cv["cv_stats"], tools_summary))
else:
    ks.header("CV")

# --- The live block ------------------------------------------------------------------------
ks.anchor("current-role")
if metrics is not None:
    show(cvv.current_role(metrics, ada_outputs, ada_pubs, kd.format_days,
                          heading="Current role: Advanced Data Analysis group",
                          completed=completed),
         cvv.year_table(metrics, all_outputs, kd.format_days))

ks.anchor("year-trend")
trend = (None if metrics is None
         else kd.cv_role_trend(metrics, gains["developments"] if gains else None))
category_trend = kd.category_share_trend(timelog, periods, CATEGORY_ORDER)
if trend or category_trend:
    st.markdown('<div class="cv"><h2>Year over year</h2></div>', unsafe_allow_html=True)
    if trend:
        tc1, tc2 = st.columns(2)
        tc1.plotly_chart(kc.fig_cv_projects_trend(trend), width="stretch")
        tc2.plotly_chart(kc.fig_cv_portfolio_trend(trend), width="stretch")
        st.plotly_chart(kc.fig_cv_turnaround_trend(trend), width="stretch")
    if category_trend:
        st.plotly_chart(kc.fig_category_share_trend(category_trend, CATEGORY_COLORS), width="stretch")
        if category_trend.get("dropped"):
            years = " and ".join(category_trend["dropped"])
            is_plural = len(category_trend["dropped"]) != 1
            st.caption(f"{years} {'are' if is_plural else 'is'} not shown — no hours logged in "
                       f"the time log for {'those years' if is_plural else 'that year'} yet.")

if EDIT:
    st.caption("These numbers aren't editable anywhere — they are read from the tracker, the "
               "time log, the tools inventory and the output stores every time the page loads.")
    e1, e2, e3 = st.columns(3)
    e1.page_link("pages/1_Projects_Review.py", label="Projects behind them",
                 icon=":material/folder_open:")
    e2.page_link("pages/3_Tools.py", label="Tools & AI skills", icon=":material/handyman:")
    e3.page_link("pages/6_Publications_Courses.py", label="Log a publication or course",
                 icon=":material/menu_book:")

if cv is None:
    render_export()
    st.stop()  # everything below is cv_data.json's own

ks.anchor("expertise")
show(cvv.expertise(cv["cv_stats"], cv["skills"], courses or []))
if EDIT:
    section_editor("skills", "Skills", required="item",
                   caption="One row per skill: area, status (Current focus / Earlier work) and "
                           "the item itself. Write a proficiency as 'Python (High)' and it "
                           "draws as a meter instead of a chip. The course topics card next to "
                           "them is read from the course list — nothing to edit there.")
    section_editor("cv_stats", "The written-down headline numbers", required="label",
                   caption="The stat cards as written in the CV. Anything about the current role "
                           "is deliberately NOT kept here — those come from the tracker.")

# --- Details ---------------------------------------------------------------------------------
# A plain anchor div ahead of the heading, not an id on the <h2> itself -- Streamlit's markdown
# renderer auto-slugifies heading ids from their text (here that happens to still read
# "details", which is why this one looked fine; see "skills" below for where it doesn't).
ks.anchor("details")
st.markdown('<div class="cv"><h2>Details</h2></div>', unsafe_allow_html=True)

show(cvv.experience(cv["experience"], lambda i: kd.cv_bullets_for(cv, i), date_label))
if EDIT:
    st.caption("Each role's summary line and bullets:")
    for i, entry in enumerate(cv["experience"]):
        with st.expander(f"✏️ {clean(entry.get('title'))} — {clean(entry.get('organisation'))}"):
            with st.form(f"cv_exp_{entry.get('id') or i}"):
                title = st.text_input("Title", value=clean(entry.get("title")))
                org = st.text_input("Organisation", value=clean(entry.get("organisation")))
                location = st.text_input("Location / context", value=clean(entry.get("location")))
                d1, d2, d3 = st.columns(3)
                start = d1.text_input("Start (YYYY-MM)", value=clean(entry.get("start")))
                end = d2.text_input("End (YYYY-MM or 'present')", value=clean(entry.get("end")))
                note = d3.text_input("Date note", value=clean(entry.get("date_note")),
                                     help="Shown instead of the start–end range when a role ran "
                                          "in separate stints, e.g. 'Sep – Nov 2023, Sep – Nov 2024'.")
                lead = st.text_area("Summary line", value=clean(entry.get("lead")), height=80)
                bullets = st.text_area("Bullets — one per line",
                                       value="\n".join(kd.cv_bullets_for(cv, entry.get("id"))),
                                       height=200)
                saved = st.form_submit_button("💾 Save role")
            if saved:
                entry.update(title=title, organisation=org, location=location,
                             start=start, end=end, date_note=note, lead=lead)
                kd.set_cv_bullets(cv, entry.get("id"), bullets.split("\n"))
                save("Role saved.")
    section_editor("experience", "Add or remove roles", required="title",
                   caption="The id links a role to its bullets — give a new role a short "
                           "lowercase id. Text for an existing role is easier to edit above.")

if publications is not None:
    show(cvv.publications(publications))
section_editor("publications", "Publications", required="title",
               caption="The lifetime list. Papers logged against a reporting period are edited "
                       "on the Publications & Courses page and shown here with their ADA tag.")

if conferences is not None:
    show(cvv.conferences(conferences, kd.rollup_count))
section_editor("conference_contributions", "Conference contributions", required="title")

if teaching is not None:
    teaching_rows = [dict(row, students_label=(f"{clean(row.get('students'))} students"
                                               if clean(row.get("students")) else ""))
                     for row in teaching]
    show(cvv.simple_section("Teaching and mentoring", teaching_rows, "item",
                            ["institution", "date", "students_label", "detail"]))
section_editor("teaching", "Teaching and mentoring", required="item")

show(cvv.simple_section("Education", cv["education"], "degree",
                        ["institution", "years", "grade", "thesis"]))
section_editor("education", "Education", required="degree")

if courses is not None:
    show(cvv.simple_section("Courses and certifications", courses, "title",
                            ["provider", "date", "topics"]))
section_editor("courses_certifications", "Courses and certifications", required="title",
               caption="Courses taken in the ADA role are logged on the Publications & Courses "
                       "page; the rest live here.")

show(cvv.simple_section("Awards", cv["awards"], "award", ["event", "year"]))
section_editor("awards", "Awards", required="award")

if volunteering is not None:
    show(cvv.simple_section("Volunteering and languages", volunteering, "item", ["date"]))
section_editor("volunteering_languages", "Volunteering and languages", required="item")

# --- Where each skill was used ---------------------------------------------------------------
# id="skills" on the <h2> itself used to be the target here, but Streamlit's markdown renderer
# rewrites a heading's id to a slug of its own text ("where-each-skill-was-used") regardless of
# what's in the markup -- so the "Skills by era" nav link's href="#skills" matched nothing. A
# plain anchor div ahead of the heading isn't a heading itself, so it keeps the id we give it.
ks.anchor("skills")
st.markdown('<div class="cv"><h2>Where each skill was used</h2></div>',
            unsafe_allow_html=True)
st.plotly_chart(kc.fig_cv_skill_matrix(cv["skill_matrix"]), width="content")
section_editor("skill_matrix", "Where each skill was used", required="skill",
               caption="One row per skill, one column per era. Values: used, basic, not used. "
                       "Use the control below to add a new era column.")
if EDIT:
    existing_eras = [c for c in kd.cv_section_columns("skill_matrix", cv["skill_matrix"])
                     if c != "skill"]
    position_before = {"At the end (after every era)": None}
    position_before.update({f'Before "{era}"': era for era in existing_eras})
    with st.form("cv_skill_matrix_add_era", clear_on_submit=True):
        c1, c2 = st.columns([3, 2])
        new_era = c1.text_input(
            "New era column", placeholder="e.g. Service 2025–now", label_visibility="collapsed",
            key="cv_new_era_column")
        position = c2.selectbox(
            "Position", position_before.keys(), label_visibility="collapsed",
            key="cv_new_era_position")
        if st.form_submit_button("+ Add an era column"):
            era = new_era.strip()
            if not era:
                st.warning("Enter a name for the new era column first.")
            elif era in existing_eras:
                st.warning(f"'{era}' is already a column.")
            else:
                kd.add_cv_skill_era(cv, era, before=position_before[position])
                save(f"Added '{era}' as a new era column.")

# --- Profiles & export ------------------------------------------------------------------------
st.divider()
st.subheader("Profiles & export", anchor="links")
link_cols = st.columns(len(cv["profiles_ids"]) or 1)
for col, pid in zip(link_cols, cv["profiles_ids"]):
    col.markdown(f"[{clean(pid.get('name'))}]({clean(pid.get('url'))})  \n"
                 f"<span style='color:{MUTED_INK}; font-size:0.8em'>{clean(pid.get('id'))}</span>",
                 unsafe_allow_html=True)
section_editor("profiles_ids", "Profiles and IDs", required="name")

render_export()

st.divider()
st.caption(f"CV content: Data/{kd.CV_PATH.name} (source of truth), mirrored to "
           f"{kd.CV_XLSX_PATH.name} on every save — edit it here, not in Excel, since the "
           "workbook is never read back. Service numbers: the live tracker, time log, tools "
           "inventory and output stores.")
