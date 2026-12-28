"""Publications & Courses — the outputs of the service that the project tracker has no
column for: papers and preprints, courses taken and taught, conference contributions, thesis
juries and outreach.

These used to live in the free-form "beyond projects" cards on the Projects Review page,
which could hold the text but not do anything with it. Here each one is a record with a kind
and a date, logged against a reporting period and optionally against the project tags it came
out of -- so one entry counts for the reporting year and is ready to carry into a CV or an
annual report, instead of being written out twice and drifting.

Publications keep their own older store (publications.json); everything else is in
cv_outputs.json. Both mirror to Excel on every save.

The free-form "beyond projects" cards themselves still exist, unconverted, for whatever
doesn't fit any of the kinds above -- they just moved here too, as the final "Other Outputs"
section, since that's a display-only page relocation, not a reason to invent a structured kind
for text that was never meant to be one. Unlike everything above, that section does NOT reach
the CV."""

import html

import streamlit as st

import kpi_cache as kcache
import kpi_charts as kc
import kpi_data as kd
import kpi_style as ks
from kpi_style import page_nav

st.set_page_config(page_title="Publications & Courses", page_icon="📚", layout="wide")
dark = st.context.theme.type == "dark"
kc.set_theme(dark=dark)
ks.inject(dark=dark)

if st.query_params.get("readonly") is not None:
    st.session_state["readonly"] = st.query_params.get("readonly") in ("1", "true", "yes", "True")
READONLY = st.session_state.get("readonly", False)
if READONLY:
    st.info("📖 Read-only view — editing controls are hidden.", icon="📖")

ks.header("Publications & Courses",
          "Papers, courses, conferences and juries — logged per reporting period, tagged with "
          "the projects behind them")

periods = ks.load_periods()
period = ks.period_selector(periods)
period_label = period["label"]

st.caption("Each entry carries a kind, which is what groups it here and what decides the CV "
           "section it belongs to — a course under courses, a poster under conference "
           "contributions. The exceptions are the kind 'Other' and the Other Outputs cards. "
           "Tag an entry with the project(s) it came out of and it links back to the tracker.")

page_nav([
    ("Publications", "publications"), ("Courses & training", "courses"),
    ("Teaching & juries", "teaching"), ("Conferences", "conferences"),
    ("Outreach & other", "other"), ("Other Outputs", "other-outputs"),
])

ACCENT = kd.TL_PALETTE_DARK[2] if dark else kd.TL_PALETTE[2]

# Both stores, loaded once: the tiles below count them, and each section edits its own slice.
all_pubs = ks.load_store(kcache.load_publications, kd.PUBLICATIONS_PATH,
                         "The publications section below is switched off.")
all_outputs = ks.load_store(
    kcache.load_cv_outputs, kd.CV_OUTPUTS_PATH,
    "The courses, teaching, conference and outreach sections below are switched off.")
pub_entries = [] if all_pubs is None else all_pubs.setdefault(period_label, [])
entries = [] if all_outputs is None else all_outputs.setdefault(period_label, [])


# The tags an entry can be linked to, taken from the tracker itself so the hint can't drift
# from what the project sheets actually hold.
PROJECT_TAGS = sorted(kcache.build_project_lookup())


def warn_unreadable(rows, columns):
    """Say which stored values the editor below can only show as an empty cell."""
    for (i, col), value in kd.unreadable_cells(rows).items():
        if col in columns:
            st.warning(f"“{kd.cell_text(rows[i].get('title'))}” has {col} stored as “{value}”, "
                       + ("which isn't a date, so its cell is empty. Pick a date to replace it."
                          if col == "date" else
                          "which isn't a number, so its cell is empty. Type it as a number "
                          "(2.5, not 2,5)."), icon="⚠️")


def missing_error(n, label):
    st.error(f"Nothing was saved: {n} filled-in {'row has' if n == 1 else 'rows have'} no "
             f"“{label}”. Fill it in or tick 🗑, then save again.", icon="⚠️")


def _count(kinds):
    if all_outputs is None:
        return "—"
    return sum(1 for e in entries if e.get("kind") in kinds)


t1, t2, t3, t4, t5 = st.columns(5)
t1.metric("Publications", "—" if all_pubs is None else len(pub_entries))
t2.metric("Courses & training", _count(["Course attended", "Certification"]))
t3.metric("Teaching & juries", _count(["Course taught", "Thesis jury"]))
t4.metric("Conference contributions", _count(["Conference poster", "Conference talk"]))
t5.metric("Outreach & other", _count(["Outreach", "Other"]))


def _esc(value):
    """Stored text goes into the markup below: escape it, or a '&' or '<' in a title breaks the
    card (and the snapshot's output_card already escapes, so the two would disagree)."""
    return html.escape("" if value is None else str(value))


def tag_chips(tags_text):
    """Project tags as pills — the visible link back to the tracker rows an output came from."""
    tags = [t.strip() for t in str(tags_text or "").split(",") if t.strip()]
    return "".join(
        f"<span style='background:{ACCENT}22; color:{ACCENT}; border-radius:10px; "
        f"padding:1px 9px; margin-right:5px; font-size:0.82em; font-weight:600;'>{_esc(t)}</span>"
        for t in tags
    )


def render_card(title, url, meta_bits, body, tags, badge=None, financing=""):
    with st.container(border=True):
        title_html = (f"<a href='{_esc(url)}' target='_blank'>{_esc(title or '(untitled)')}</a>"
                      if url else _esc(title or "(untitled)"))
        badge_html = (f"<span style='opacity:0.6; font-size:0.8em; font-weight:600; "
                      f"text-transform:uppercase; letter-spacing:0.05em'>{_esc(badge)}</span><br>"
                      if badge else "")
        meta = " · ".join(_esc(b) for b in meta_bits if b)
        st.html(
            f"{badge_html}<b>{title_html}</b><br>"
            + (f"<span style='opacity:0.85'>{meta}</span><br>" if meta else "")
            + (f"<span style='opacity:0.75'>{_esc(body)}</span><br>" if body else "")
            + (f"<span style='opacity:0.6; font-size:0.9em'>Financing/Contributors: {_esc(financing)}</span><br>"
               if financing else "")
            + (f"<div style='margin-top:4px'>{tag_chips(tags)}</div>" if tags else ""),
        )


# --- Publications --------------------------------------------------------------------------
st.subheader(f"Publications — {period_label}", anchor="publications")
st.caption("Papers and preprints this period's work fed into, tagged with the project(s) they "
           f"relate to. Saved to publications.json, mirrored to {kd.PUBLICATIONS_XLSX_PATH.name}.")

if st.session_state.pop("pub_save_warning", None):
    st.warning(f"Saved, but couldn't update {kd.PUBLICATIONS_XLSX_PATH.name} — close it in "
               "Excel to refresh the mirror on the next edit.", icon="⚠️")
if pub_msg := st.session_state.pop("pub_save_ok", None):
    st.toast(pub_msg, icon="💾")

if all_pubs is None:
    st.caption(f"Not shown: {kd.PUBLICATIONS_PATH.name} can't be read.")
elif not pub_entries:
    st.caption("No publications logged for this period yet.")
# Newest first, like the output sections. Sorted for display only: the editor below still reads
# pub_entries in store order, so a save doesn't reorder the stored list.
for pub in sorted(pub_entries, key=lambda p: str(p.get("date") or ""), reverse=True):
    render_card(kd.cell_text(pub.get("title")), kd.cell_text(pub.get("url")),
                [kd.cell_text(pub.get("venue")), kd.cell_text(pub.get("date"))], "", pub.get("projects"),
                badge="Preprint" if kd.is_preprint(pub) else None)

PUB_COLUMNS = ["title", "venue", "date", "preprint", "url", "projects"]
if not READONLY and all_pubs is not None:
    with st.expander("✏️ Add or edit publications"):
        st.caption("Tick 🗑 then save to remove a row — blank/unfilled rows are harmless to "
                   "tick too.")
        warn_unreadable(pub_entries, ["date"])
        edited = st.data_editor(
            kd.tagged_editor_frame(pub_entries, PUB_COLUMNS), num_rows="fixed", width="stretch",
            key=f"pub_editor_{period_label}_{kd.content_sig(pub_entries)}",
            column_config={
                "🗑": st.column_config.CheckboxColumn(
                    "🗑", default=False, width="small", help="Tick to delete this row when you save."),
                "title": st.column_config.TextColumn("Title", width="large", required=True),
                "venue": st.column_config.TextColumn("Venue", help="Journal, or server, e.g. 'bioRxiv'."),
                "date": st.column_config.DateColumn("Date", format="DD/MM/YYYY"),
                "preprint": st.column_config.CheckboxColumn(
                    "Preprint", default=False,
                    help="Tick if this hasn't been peer-reviewed/published yet. Carries through "
                         "to the CV's publication list and its preprint count."),
                "url": st.column_config.LinkColumn("Link (DOI or URL)"),
                "projects": st.column_config.MultiselectColumn(
                    "Related projects", options=PROJECT_TAGS,
                    help="Every tracker project this output came out of."),
            },
        )
        if st.button("💾 Save publications", key=f"pub_save_{period_label}"):
            saved, untitled = kd.tagged_editor_rows(edited, PUB_COLUMNS, required="title",
                                                    originals=pub_entries)
            if untitled:
                missing_error(untitled, "Title")
            else:
                all_pubs[period_label] = saved
                try:
                    warning = kd.save_publications(all_pubs)
                except PermissionError:
                    ks.store_locked(kd.PUBLICATIONS_PATH)
                else:
                    if warning:
                        st.session_state["pub_save_warning"] = warning
                    else:
                        n = len(all_pubs[period_label])
                        st.session_state["pub_save_ok"] = f"Saved {n} publication{'' if n == 1 else 's'}."
                    st.rerun()


# --- Everything else: one store, grouped by what the kinds are for --------------------------
if st.session_state.pop("outputs_save_warning", None):
    st.warning(f"Saved, but couldn't update {kd.CV_OUTPUTS_XLSX_PATH.name} — close it in Excel "
               "to refresh the mirror on the next edit.", icon="⚠️")
if outputs_msg := st.session_state.pop("outputs_save_ok", None):
    st.toast(outputs_msg, icon="💾")


def save_outputs(kinds, rows, label):
    """Replace just this group's entries for this period, leaving every other kind alone --
    each section edits its own slice of one shared list. The group's rows go where its first
    old entry stood, so untouched entries keep their order in the store."""
    merged, placed = [], False
    for e in entries:
        if e.get("kind") not in kinds:
            merged.append(e)
        elif not placed:
            merged.extend(rows)
            placed = True
    if not placed:
        merged.extend(rows)
    all_outputs[period_label] = merged
    try:
        warning = kd.save_cv_outputs(all_outputs)
    except PermissionError:
        ks.store_locked(kd.CV_OUTPUTS_PATH)
        return
    if warning:
        st.session_state["outputs_save_warning"] = warning
    else:
        n = len(rows)
        st.session_state["outputs_save_ok"] = f"Saved {n} {label} {'entry' if n == 1 else 'entries'}."
    st.rerun()


def output_section(heading, anchor_id, kinds, caption, title_label, where_label, detail_label,
                   scale_label=None, durations=True):
    """One group of kinds as cards plus its editor. A column switched off here is only hidden:
    its stored value still round-trips through a save."""
    st.divider()
    st.subheader(f"{heading} — {period_label}", anchor=anchor_id)
    st.caption(caption)
    if all_outputs is None:
        st.caption(f"Not shown: {kd.CV_OUTPUTS_PATH.name} can't be read.")
        return

    rows = [e for e in entries if e.get("kind") in kinds]
    rows.sort(key=lambda r: str(r.get("date") or ""), reverse=True)
    if not rows:
        st.caption("Nothing logged for this period yet.")
    for row in rows:
        render_card(
            kd.cell_text(row.get("title")), kd.cell_text(row.get("url")),
            [kd.cell_text(row.get("where")), kd.cell_text(row.get("date")), *kd.duration_bits(row),
             kd.scale_bit(row)],
            kd.cell_text(row.get("detail")), row.get("projects"),
            badge=kd.cell_text(row.get("kind")) if len(kinds) > 1 else None,
            financing=kd.cell_text(row.get("financing")),
        )

    if READONLY:
        return
    with st.expander(f"✏️ Add or edit {heading.lower()}"):
        st.caption("Tick 🗑 then save to remove a row — blank/unfilled rows are harmless to "
                   "tick too.")
        columns = kd.CV_OUTPUT_FIELDS
        warn_unreadable(rows, ["date", "days", "hours"] if durations else ["date"])
        edited = st.data_editor(
            kd.tagged_editor_frame(rows, columns), num_rows="fixed", width="stretch",
            key=f"outputs_{anchor_id}_{period_label}_{kd.content_sig(rows)}",
            column_config={
                "🗑": st.column_config.CheckboxColumn(
                    "🗑", default=False, width="small", help="Tick to delete this row when you save."),
                "kind": st.column_config.SelectboxColumn("Kind", options=kinds, required=True),
                "title": st.column_config.TextColumn(title_label, width="large", required=True),
                "where": st.column_config.TextColumn(where_label),
                "date": st.column_config.DateColumn("Date", format="DD/MM/YYYY"),
                "days": st.column_config.NumberColumn(
                    "Length (days)", min_value=0.0, format="%g",
                    help="How many days it ran") if durations else None,
                "hours": st.column_config.NumberColumn(
                    "Hours", min_value=0.0, format="%g",
                    help="As a number: 2.5 is 2h30min") if durations else None,
                "financing": st.column_config.TextColumn(
                    "Financing/Contributors", help="Who funded it or helped put it together"),
                "detail": st.column_config.TextColumn(detail_label, width="large"),
                "scale": st.column_config.TextColumn(
                    scale_label, help="Students, attendees — whatever size means for this kind "
                                      "of output") if scale_label else None,
                "projects": st.column_config.MultiselectColumn(
                    "Related projects", options=PROJECT_TAGS,
                    help="Every tracker project this output came out of."),
                "url": st.column_config.LinkColumn("Link"),
            },
        )
        if st.button(f"💾 Save {heading.lower()}", key=f"save_{anchor_id}_{period_label}"):
            saved, untitled = kd.tagged_editor_rows(edited, columns, required="title",
                                                    originals=rows)
            no_kind = sum(row["kind"] not in kinds for row in saved)
            if untitled:
                missing_error(untitled, title_label)
            if no_kind:
                missing_error(no_kind, "Kind")
            if not untitled and not no_kind:
                save_outputs(kinds, saved, heading.lower())


output_section(
    "Courses & training", "courses", ["Course attended", "Certification"],
    "Courses and certifications taken in this period — these are what keeps the service's "
    "methods current, and they appear on the CV under courses and certifications.",
    "Course or certification", "Provider", "Topics covered",
)

output_section(
    "Teaching & juries", "teaching", ["Course taught", "Thesis jury"],
    "Teaching done and thesis juries sat on. On the CV these land in the teaching section.",
    "What was taught", "Institution", "Detail", "Students",
)

output_section(
    "Conferences", "conferences", ["Conference poster", "Conference talk"],
    "Posters and talks presented. Tag the project or tool behind one and it ties the "
    "contribution back to the work that produced it.",
    "Title", "Event", "Note (e.g. corresponding author)", "Audience",
)

output_section(
    "Outreach & other", "other", ["Outreach", "Other"],
    "Outreach, volunteering and anything else worth recording for the year. "
    "'Other' is deliberately not carried to the CV — it counts for the reporting year only.",
    "What it was", "Where", "Detail", "Scale", durations=False,
)

st.divider()
st.caption(f"Stored in publications.json and cv_outputs.json, mirrored to "
           f"{kd.PUBLICATIONS_XLSX_PATH.name} and {kd.CV_OUTPUTS_XLSX_PATH.name} on every save.")
st.page_link("pages/7_CV.py", label="See these in career context on the CV page", icon="🧬")

# --- Other Outputs: free-form cards, display-only, no CV link --------------------------------
# Everything above is a structured record (a kind, a date, optional project tags) stored in
# publications.json/cv_outputs.json that explicitly feeds the CV page. These cards (moved here
# from the Projects Review page, where they lived as "Beyond projects") are a different shape
# of thing entirely: free-form title/headline value/description/accent color, stored in
# beyond_projects.json, for work that doesn't fit any of the structured kinds above. They are
# NOT carried into the CV -- say so plainly here so this section doesn't read as just another
# CV-linked one by virtue of sitting on the same page.
st.divider()
st.subheader(f"Other Outputs — {period_label}", anchor="other-outputs")
st.caption("Free-form cards for work that doesn't fit any of the structured kinds above, and "
           f"isn't carried into the CV. Saved to beyond_projects.json and mirrored to "
           f"{kd.BEYOND_XLSX_PATH.name}. A course, poster, jury or paper belongs in one of the "
           "sections above instead, where it counts and reaches the CV; these cards are purely "
           "for display, for the shape of thing that fits nowhere else.")

if st.session_state.pop("beyond_save_warning", None):
    st.warning(f"Saved, but couldn't update {kd.BEYOND_XLSX_PATH.name} — close it in Excel to "
               "refresh the mirror on the next edit.", icon="⚠️")
if beyond_msg := st.session_state.pop("beyond_save_ok", None):
    st.toast(beyond_msg, icon="💾")

all_beyond = ks.load_store(kd.load_beyond_projects, kd.BEYOND_PATH,
                           "These cards are switched off.")
beyond_cards = [] if all_beyond is None else all_beyond.setdefault(period_label, [])


def _save_beyond(all_cards, message):
    """True once saved; False, with the reason on screen, if the file is locked. `message` is
    shown on the next run, unless the Excel mirror warning is shown instead."""
    try:
        warning = kd.save_beyond_projects(all_cards)
    except PermissionError:
        ks.store_locked(kd.BEYOND_PATH)
        return False
    if warning:
        st.session_state["beyond_save_warning"] = warning
    else:
        st.session_state["beyond_save_ok"] = message
    return True


beyond_cols = st.columns(2)
for i, card in enumerate(beyond_cards):
    with beyond_cols[i % 2]:
        with st.container(border=True):
            st.html(
                f"<div style='border-left:6px solid {_esc(card['color'])}; padding-left:10px;'>"
                f"<span style='color:{_esc(card['color'])}; font-size:1.5em; font-weight:bold;'>{_esc(card['value'] or '—')}</span><br>"
                f"<b>{_esc(card['title'] or '(untitled card)')}</b><br>"
                f"<span style='opacity:0.85; white-space:pre-line'>{_esc(card['description'])}</span></div>",
            )
            if not READONLY:
                with st.expander("✏️ Edit"):
                    # A keyed widget's stored text beats value=, so position alone would hand a
                    # removed card's text to the one that moves up. The count covers twin cards.
                    card_key = (f"{period_label}_{i}_{len(beyond_cards)}_"
                                f"{kd.content_sig([card])}")
                    with st.form(f"beyond_form_{card_key}"):
                        title = st.text_input("Title", value=card["title"], key=f"beyond_title_{card_key}")
                        value = st.text_input("Headline value", value=card["value"], key=f"beyond_value_{card_key}")
                        desc = st.text_area("Description", value=card["description"], key=f"beyond_desc_{card_key}")
                        color = st.color_picker("Accent color", value=card["color"], key=f"beyond_color_{card_key}")
                        b_save, b_del = st.columns(2)
                        saved = b_save.form_submit_button("💾 Save card")
                        removed = b_del.form_submit_button("🗑️ Remove card")
                    if saved:
                        card.update(title=title, value=value, description=desc, color=color)
                        if _save_beyond(all_beyond, "Saved the card."):
                            st.rerun()
                    if removed:
                        # A new list: the loop above is still walking the old one.
                        all_beyond[period_label] = beyond_cards[:i] + beyond_cards[i + 1:]
                        if _save_beyond(all_beyond, "Removed the card."):
                            st.rerun()

if (not READONLY and all_beyond is not None
        and st.button("➕ Add card", key=f"beyond_add_{period_label}")):
    beyond_cards.append(kd.new_beyond_card())
    if _save_beyond(all_beyond, "Added a card — open ✏️ Edit to fill it in."):
        st.rerun()
