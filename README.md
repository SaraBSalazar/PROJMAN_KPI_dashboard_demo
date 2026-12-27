# KPI dashboard (demo)

[![Smoke test](https://github.com/SaraBSalazar/PROJMAN_KPI_dashboard_demo/actions/workflows/test.yml/badge.svg)](https://github.com/SaraBSalazar/PROJMAN_KPI_dashboard_demo/actions/workflows/test.yml)

A Streamlit dashboard for tracking the work of a small analysis/consulting team: a
personal time log, a project tracker with turnaround metrics, a goals/ratings view for
longer-running initiatives, and a tools inventory — plus a static, read-only snapshot
exporter for sharing it with people who don't run Streamlit.

**This is a public demo build.** It's a copy of a real, private dashboard with every data
file replaced by invented placeholders — fake project tags, fake groups, fake hours and
dates. Nothing here is real. It exists so the dashboard itself (the code, the charts, the
UX choices) can be shared, cloned, and adapted without exposing anyone's actual business
data. See [Differences from the private version](#differences-from-the-private-version)
below for exactly what changed going from one to the other.

---

## Screenshots

| | |
| --- | --- |
| ![Week view — hours and category breakdown](screenshots/week.png) | ![Project turnaround — lifecycle and pauses](screenshots/turnaround.png) |
| Week tab: hours by project and category, week-over-week change, editable time log. | Projects Review: per-project turnaround from first contact to delivery, pauses drawn in. |
| ![Special Projects goals chart](screenshots/special_projects.png) | ![Tools & AI Skills gallery](screenshots/tools.png) |
| Special Projects: goal ratings by effort/impact, with upcoming and overdue milestones. | Tools & AI Skills: a filterable gallery of tools and automations built. |

### Video walkthrough

https://github.com/user-attachments/assets/de2265bb-5ce4-468c-bfe4-48435546d08e

A silent, captioned tour — Week/Month/Year, Needs attention, Turnaround, Special
Projects, Tools, and Add Data. A
[full-quality version](media/dashboard_tour_hd.mp4) is also in the repo.

---

## Quick start

```powershell
pip install -r Dashboard/requirements.txt
playwright install chromium   # one-time, for the CV page's "CV as PDF" download
cd Dashboard
streamlit run KPI_Report.py
```

Opens at `http://localhost:8501`, pre-loaded with a full fake calendar year of activity.
Every widget interaction reruns the script and re-reads any file whose modification time
changed, so editing a spreadsheet in Excel and clicking anything in the browser shows the
new numbers — no restart needed.

Full details on sharing it on a LAN, the `?readonly=true` view-only flag, and the static
snapshot exporter: [Dashboard/HOW_TO_RUN.md](Dashboard/HOW_TO_RUN.md).

### Regenerating the fake data

```powershell
python generate_demo_data.py
```

Rewrites everything under `Data/` from scratch, except `KPI_2025.xlsx`, the earlier sample
year (fixed random seed, so the output is the same every run unless you edit the script).
Read it before adapting this dashboard to your own data — it doubles as a worked example of the exact shape (columns, sheet names,
JSON structure) `Dashboard/kpi_data.py` expects from each file.

### Starting fresh with your own data

To actually use this for real tracking instead of the fake year, clear the placeholder
content first:

```powershell
python generate_demo_data.py --empty
```

This writes every file with the right columns/sheets but **zero rows** — a real blank
starting point for the current calendar year, not more fake content. It also removes the
sample years' project trackers, the app's records of years it set up or closed, and the
few files that have no meaningful "empty" state of their own (`special_project_tasks.json`,
`beyond_projects.json`, `publications.json`, and their Excel mirrors): the dashboard
recreates those correctly the moment it needs them, either empty or via a small generic
placeholder you can edit or clear from the Special Projects / Projects Review pages.

From there:

- Open the dashboard and use **Add Data** to add your first real project, or edit
  `Data/KPI_<year>.xlsx` / `Data/track_time.csv` directly in Excel.
- Delete `generate_demo_data.py` once you don't need it anymore, or keep it around as a
  reference for the exact file shapes the dashboard expects.
- If your reporting year doesn't run Jan–Dec, see
  [Differences from the private version](#differences-from-the-private-version) below for
  where that convention lives and how to change it.

---

## What's in here

| Output | Built by | What it's for |
| --- | --- | --- |
| **Live dashboard** | `streamlit run Dashboard/KPI_Report.py` | Day-to-day use. The only place data can be edited. |
| **Static snapshot** | `python Dashboard/export_snapshot.py` | One self-contained HTML file in `Share/` — browses like the dashboard (period selector, tabs, week/month/project pickers) but needs no server and nothing running. Read-only, frozen at export time. |

### Repository layout

```
Dashboard/              the Streamlit app, chart builders, and the snapshot exporter
Data/                   fake data, regenerated by generate_demo_data.py
generate_demo_data.py   writes every file under Data/ from invented placeholders
```

### Dashboard modules

| File | Role |
| --- | --- |
| [KPI_Report.py](Dashboard/KPI_Report.py) | The entrypoint, and now only a router: it declares the sidebar's sections with `st.navigation({...})` and runs the selected page. Still the file you run. |
| [pages/0_Overview.py](Dashboard/pages/0_Overview.py) | The landing page — Week / Month / Year tabs over the time log, plus the period selector and glossary every page inherits. (This was the entrypoint's own body until the sections went in.) |
| [kpi_data.py](Dashboard/kpi_data.py) | All file reading, period discovery, and shared computation. Deliberately **Streamlit-free** so the snapshot exporter can import it headless. |
| [kpi_cache.py](Dashboard/kpi_cache.py) | `st.cache_data` wrappers keyed on each source file's mtime — fast reruns, but any edit (from the app or from Excel) invalidates the key and reloads. |
| [kpi_charts.py](Dashboard/kpi_charts.py) | Plotly figure builders. Light/dark themes are module globals, so `set_theme()` re-themes everything that follows. |
| [kpi_style.py](Dashboard/kpi_style.py) | Shared visual identity — webfonts, metric cards, pill nav, page header helpers. Base theme tokens live in `.streamlit/config.toml`. |
| [export_snapshot.py](Dashboard/export_snapshot.py) | Builds the static HTML. Stores each chart once as a light+dark figure spec and draws it on demand, which is what keeps a page holding every view at once fast to open. |

### Pages

The sidebar groups these under three headings, so the pages about things *built* sit
together instead of being scattered through one flat list.

**Reporting**

- **Overview** (the page you land on) — hours by project and major task, week-over-week
  change, category distribution, active projects, projects received vs finished, and the
  editable time-log table.
- **Projects Review** — year at a glance, needs attention, project turnaround, hours by
  project, complexity, project definition, who-we-work-with, and consulting. Driven purely
  by the project tracker, so it works for a period that predates the time log.
- **Publications & Courses** — the outputs a project tracker has no column for: papers and
  preprints, courses taken and taught, conference posters and talks, thesis juries,
  outreach. Each is a record with a *kind* and a date, logged against a reporting period and
  optionally against the project tags it came out of, so one entry counts for the reporting
  year and is ready to carry into a CV or an annual report — rather than living as
  free-form text in a card that can't be counted. Its final **Other Outputs** section holds
  the free-form "beyond projects" cards instead — display-only, for whatever fits nowhere
  else, and the one section on this page that does NOT reach the CV.

**Development**

- **Special Projects** — goal-rating bubble chart, per-project cards, task checklists with
  planned dates, and predicted timelines, one year at a time: a project can belong to more
  than one, and a year that is over can be closed into a read-only copy. A delivered
  project can be marked finished, which
  gives its bubble a green ring and a ✓ and puts a finish date on its card. One that has
  become a reusable tool can be promoted from its card: it then has a tool on the Tools page
  too, under the same name, and the two count as one development.
- **Tools & AI Skills** — inventory of tools and automations built, with a breakdown by
  type, use, and project origin. A tool can also say whether internal users can get it,
  and how.
- **Gains & Outputs** — what those projects and tools are expected to deliver, and how much
  of it is landing already. Each one is **Delivered**, **In use & developing**, or
  **Potential** — and that is read off the live data rather than taken on trust, so marking
  a special project finished or delivered, or a tool delivered or deprecated, moves its
  gains here by itself. Holds
  a developments × gains matrix with totals on both margins, audience and outputs, a
  value-potential table of researched market-equivalent prices, reuse drawn in both
  directions (what a development was built out of, and what benefits from it), and a lineage
  tree of which developments grew out of which. A lineage arrow reads **replaced by** when
  the older one is retired (Request Triage Tool → Template Library) and **led to** when it
  carries on (QC Dashboard → Dataset Browser). The audience and reuse
  charts each say underneath how much of the development set they actually speak for — both
  draw a subset, since a development with no audience flag, or no reuse in either direction,
  is drawn as nothing rather than as an empty row. The charts are read-only, but what they
  draw is editable: tick a development's gains in a grid here, edit the value table here, and
  record what fed a development on its own Special Project / Tool card. The Delivered / In
  use / Potential call is never editable anywhere; it is derived.

**Profile**

- **CV** — the career record the service sits inside: stat cards, a year-by-year table, then
  collapsible sections. Everything about the current role — projects delivered, groups
  reached, tools built, time to deliver, turnaround by size, courses, posters — is computed
  from the live files on every page load, so the CV can't fall behind the data; everything
  only a CV knows (roles, education, skills, awards, profiles) lives in `Data/cv_data.json`.
  **✏️ Edit mode**, top right, opens an editor under each section — each role's summary and
  bullets as a form, every list as a table — and changes nothing else. The content here is
  invented, like the rest of the demo data.

**Data**

- **Time Tracker** — a stopwatch, and the week it produces. Start and stop a timer against
  a project, category and major task (the same dropdowns the Week editor offers, so a tag
  typed here is a tag the whole dashboard knows), and the week shows up two ways: a
  **calendar** — one block per stretch of work at the hour it happened, coloured by category
  or project, overlapping stretches side by side, anything past midnight drawn in both days
  — and a **breakdown** — hours per day for every project, split by category (or any other
  pair of fields), ordered by total. The breakdown alone can be narrowed to **a
  slice of the week** — pick days and a time-of-day window and it answers "what did Friday
  afternoon actually go on". It *clips* rather than filters: a stretch running 13:00–16:00
  contributes its last two hours to a 14:00-onwards window, not all three and not none. The
  slice stays in that tab — the calendar still draws the whole week, the headline tiles
  still count it, and the push still sends it. Entries are editable as a table, and one can be added
  by hand for a stretch you forgot — or **click any block on the calendar** to open it:
  its date, start, end and tags, with ±15-minute nudges on each end, plus delete and
  "start a new timer like this". Clicking a grey calendar block offers to track that
  meeting instead; the dashboard never edits a calendar.

  **📌 Pinned projects.** Most trackers end up mostly closed projects, so an alphabetical
  picker is a long list of wrong answers above the few right ones. Pin the ones you're on
  and they sit at the top of every project picker with a 📌; projects the tracker has given
  a **Closing Day** drop out. Nothing is unreachable: every picker takes a typed tag, a
  pinned project stays even if it's finished, and the tag a row already holds never
  vanishes from that row's own box. Both settings live in `Data/tracker_prefs.json`.

  The Time Tracker is **not** in the exported snapshot and is **not** offered under
  `?readonly=true` — a stopwatch with every control hidden is a blank page.

  `Data/time_entries.csv` is *not* the time log: it is the other half of it. `track_time.csv`
  is one row per project/category/major task **per week**, which is the right shape to report
  and a hopeless shape to record in; the tracker holds the stretches, and **⬆ Send this week
  to the time log** — a panel on the breakdown tab, next to the sums it's built from — folds
  them into exactly those weekly rows. Every row it would write is
  shown first, with what the log holds now beside it and the hours editable, so nothing is
  written you didn't look at. Pushing the same week twice changes nothing, and rows the log
  has but the tracker doesn't are never touched.

  **Were you actually there?** While a timer runs, a background watcher asks the operating
  system how long it has been since the last keyboard or mouse event. Come back after a
  stretch longer than the threshold (5 minutes by default) and the page offers it back: keep
  it, or cut it and carry on, or cut it and stop. Cutting a stretch out of the middle splits
  the entry in two, because an entry has nowhere to record a hole. Time when the dashboard
  itself wasn't running — shut, asleep, lid closed — is listed separately, which is the
  honest label for the timer-left-on-overnight case. *(Idle detection reads the OS input
  clock, which this build does on Windows; elsewhere the unwatched-gap half still works.)*

  **Your calendar behind the week.** Paste a Google Calendar iCal address into the page and
  its events are drawn as a grey wash behind the tracked blocks — what the week was meant to
  be, against what it was — with planned-vs-tracked hours underneath. A meeting you actually
  attended can be ticked and becomes a tracked entry with the event's own times. It is
  **read-only**: the dashboard downloads the file and can never change the calendar. The
  address is stored on that machine only, never in the project folder. Click-by-click
  instructions are on the page itself — see below.
- **Add Data** — quick-add and edit forms for projects and consultation meetings.
- **Data Health** — every "something needs fixing" flag the other pages already compute
  (bad dates, projects needing attention, overdue Special Project tasks, a `gains.xlsx`
  sanity check), gathered in one place instead of a page-by-page sweep. Nothing is computed
  fresh here — each row calls the exact function its own page already uses and names where
  to go fix it, since Streamlit's multipage nav can't jump straight to a widget on another
  page.

Appending `?readonly=true` to any page URL hides every editing control. It's a display
flag, **not** authentication — anyone can remove it from the URL.

---

## Data model

Reporting periods are plain **calendar years** (Jan 1 – Dec 31), auto-discovered from
sheet names inside every `Data/KPI*.xlsx`: a sheet named `2025_CALENDAR` (plus an optional
`2025_CALENDAR_meetings`) becomes the selectable period "2025". (The private original uses a
different reporting-year convention tied to its own institution's fiscal calendar — see the
note below.)

The first time the dashboard is opened on or after 1 January it sets up the new year itself:
`Data/KPI_<year>.xlsx` with the previous year's headers, plus every project with no Closing Day
(the two hours columns left blank). Unfinished Special Projects join the new year too, whether
or not they are also tools: only finished and retired ones stay where they are. If you already
made that workbook by hand, it is kept and only gets the projects it lacks. This happens once
per year, so a project you take off the new year stays off; `Data/year_rollovers.json` records
what was carried. The old workbook isn't changed, an existing file is never overwritten, and a
read-only link or the snapshot export creates nothing.

**The sample data ends with 2026.** 2027 is created empty, for your own projects: nothing is
carried out of a sample year (`LAST_SAMPLE_YEAR` in `kpi_data.py`), and 2026 and earlier are never
set up or filled in. From 2027 on, projects are carried from year to year as described above.

Pages open on the current year: pick 2026 in the period selector to see the sample activity. There is no limit on the number of
projects in a year. A project's bars and size band use its hours from every year; a year's own
totals count that year only. A project is matched across years by its tag, whatever its
capitals.

| File | Holds |
| --- | --- |
| `Data/track_time.csv` | Personal time log, `;`-separated: entry, category, hours, major task, month, week, notes. Powers the Week/Month/Year views. |
| `Data/time_entries.csv` | The stopwatch store behind the Time Tracker page, `;`-separated: id, start, end, project, category, major task, description, notes. One row per *stretch* of work with real timestamps (naive local time — a time sheet records the hour the clock showed); a blank `end` is the timer still running. Only the Time Tracker page reads it, and it reaches the rest of the dashboard through that page's explicit push into `track_time.csv`. |
| `Data/KPI_<year>.xlsx` | The project tracker — one `<year>_CALENDAR` sheet plus a `<year>_CALENDAR_meetings` sheet for consultations. |
| `Data/Special_Projects_Ratings.xlsx` | Longer-running initiatives and their goal ratings. |
| `Data/special_project_tasks.json` | Per-project task checklists (source of truth), mirrored to `Special_Projects_Tasks.xlsx` on every edit. |
| `Data/special_projects_by_year.json` | One read-only copy of the special projects for each closed year, written once when the year is closed on the Special Projects page. |
| `Data/year_rollovers.json` | What was carried into each new year, and the mark that it was done. Deleting it makes the dashboard carry the current year's missing projects again. |
| `Data/beyond_projects.json` | "Beyond projects" cards (source of truth), mirrored to `Beyond_Projects.xlsx` on every save. |
| `Data/publications.json` | Publications/preprints tagged by related project (source of truth), mirrored to `Publications.xlsx` on every save. |
| `Data/cv_outputs.json` | Courses taken and taught, conference contributions, juries and outreach, per reporting period (source of truth), mirrored to `CV_Outputs.xlsx` on every save. A record's *kind* is what groups it on the page. |
| `Data/cv_data.json` | The CV's own content — roles and bullets, education, publications, conferences, teaching, courses, skills, awards, profiles (source of truth), mirrored to `cv_data.xlsx` on every save. Holds **no** numbers about the current role on purpose: those are exactly what goes stale in a written CV, so the CV page computes them from the live files instead. |
| `Data/tracker_prefs.json` | Which projects are pinned to the top of the Time Tracker's pickers, and whether finished ones are hidden. Deliberately not inside `custom_tags.json`: every caller of `add_custom_tags` rewrites that file from the three tag kinds alone, so anything else kept there would be dropped the next time a tag was typed. |
| `Data/custom_tags.json` | Remembers new dropdown options until they're used in a saved row. |
| `Data/tools.xlsx` | Tools/automations inventory. |
| `Data/project_pause_notes.json` | Per-pause notes and "forgive" flags on the turnaround chart (Projects Review) — a forgiven pause's days are excluded from that project's turnaround medians. |
| `Data/project_contact_log.json` | Every time an update was sent to the user (logged on Add Data's Edit a project section) — drawn as a gold dot per entry on the turnaround chart. Introduced 30 Nov 2026, so there's no history before that date. |
| `Data/gains.xlsx` | What each special project and tool is expected to deliver, which user projects it grew out of and which benefit from it (Gains & Outputs). Written by the app: gain toggles and the value table on that page, reuse and lineage on each Special Project / Tool card. Built automatically on first load from the workbook below, so it isn't in git. Gain columns are discovered from the sheet, so adding a new kind of gain needs no code change. |
| `Data/SpecialProjects_Tools_expected_gains_v5.xlsx` | The seed `gains.xlsx` is built from, once. Kept because it is what `generate_demo_data.py` writes; nothing reads it after the store exists. |

The two JSON files are the dashboard's working copies because they hold shapes (a nested
to-do list, free-text cards) that don't map onto any existing spreadsheet column; the
Excel mirrors exist so everything stays readable outside the app.

---

## Differences from the private version

Everything below was changed going from the real, private dashboard to this public demo —
useful to know if you're comparing the two, or adapting this code back toward a real,
institution-specific setup:

- **All data is invented.** Every project tag, group name, date, hour, and rating in
  `Data/` comes from `generate_demo_data.py`, not from any real tracker. Project tags use
  deliberately different naming (`GEN_014`, `XX - general consulting`, ...) so nothing
  here can be mistaken for a real project.
- **Calendar-year periods instead of a fiscal year.** The private original runs reporting
  periods on its own institution's fiscal calendar; this demo uses plain Jan–Dec years
  instead, since there's no institutional date to anchor to here. That convention lives
  in `kpi_data.py`: `discover_periods()`, `reporting_year_start()`, `reporting_year_label()`,
  `year_period()`, `next_year()`, `_year_label()` and the file and sheet names in
  `_create_year()`. Change them together for your own fiscal convention if you have one.
- **Generic naming throughout.** The main file is `KPI_Report.py` (not a person's name),
  page titles read "KPI Report", and file-glob patterns look for `KPI*.xlsx` instead of a
  name-prefixed pattern.
- **The CV is a made-up person.** The CV page itself is the same code as the private
  original, but `Data/cv_data.json` here is invented — "Alex Rivera (example)", Example
  University, example papers — written by `generate_demo_data.py` like every other demo
  file. The private version also opens on its CV and shows an animated institutional mark
  beside the name; this one lands on Overview and ships no mark (drop `logo.gif` into
  `Dashboard/static/` and it appears).
- **`publish_snapshot.ps1` takes parameters instead of hardcoded paths.** The private
  original hardcodes one person's Python install, Claude CLI path, and private artifact
  link as defaults so its scheduled task runs unmodified. This copy ships with no
  defaults for any of those — fill them in via command-line parameters (see the comment
  at the top of the script, and [HOW_TO_RUN.md](Dashboard/HOW_TO_RUN.md)) before using it.

---

## License

[GNU GPLv3](LICENSE) — use, copy, modify, and redistribute freely, but any derivative
work must also be released under the GPLv3 with its source code made available (no
warranty). If you use or build on this software, please cite it — see
[CITATION.cff](CITATION.cff).

---

Built by [Sara B. Salazar](https://github.com/SaraBSalazar).
