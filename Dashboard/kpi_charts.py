"""Plotly figure builders for the KPI dashboard — ported from the analysis notebook,
parameterized so each chart takes already-filtered data instead of reading module globals."""

import datetime as dt
import math
import textwrap

import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots

from kpi_data import (
    BASELINE, FINISHED_COLOR, GAIN_ADA_FLAG_COL, GAIN_AUDIENCE_FLAGS, GAIN_COLLAB_COL,
    GAIN_COLLAB_LEVELS, GAIN_GROUPS, LINEAGE_LED_TO, LINEAGE_REPLACED,
    GAIN_STATE_COLORS, GAIN_STATE_COLORS_DARK, GAIN_STATE_LABELS, GRID, INK, MUTED, NO_TAG_LABEL,
    drawn_minutes, pack_lanes,
    RECEIVED_COLOR, TL_BASELINE, TL_CRITICAL, TL_GOOD, TL_GRID, TL_INK_MUTED, TL_INK_PRIMARY,
    TL_INK_SECONDARY, TL_PALETTE, TL_PALETTE_DARK, TL_SURFACE, WORKLOAD_COLOR,
    _name_variants, effective_received_date, effective_workload_start, format_days, format_hm,
    format_week_label, predicted_end, project_hours_overall, project_lookup_label,
)

# --- Light/dark theming ---------------------------------------------------------------------
# Every chart function below reads these color names as plain module globals (not frozen at
# def time), so reassigning them here -- once, before building any charts on a page -- is
# enough to re-theme every chart that follows, with no per-chart changes needed.
_LIGHT_THEME = dict(
    INK=INK, MUTED=MUTED, GRID=GRID, BASELINE=BASELINE,
    TL_INK_PRIMARY=TL_INK_PRIMARY, TL_INK_SECONDARY=TL_INK_SECONDARY, TL_INK_MUTED=TL_INK_MUTED,
    TL_GRID=TL_GRID, TL_BASELINE=TL_BASELINE, TL_SURFACE=TL_SURFACE,
    # Same hex as kpi_style.py's own LIGHT/DARK "accent" and GAIN_STATE_COLORS["In use"] --
    # reusing the app's one established accent blue rather than inventing a new hue, for the
    # Planner month grid's "today" mark (fig_planner_month), which has to read as a distinct
    # colour from the ink-grey family TL_INK_PRIMARY/SECONDARY/MUTED already use for text,
    # chips and the selection ring.
    TL_ACCENT="#1f5c99",
)
_DARK_THEME = dict(
    INK="#e8e8e6", MUTED="#a3a39e", GRID="#3c3b38", BASELINE="#8a8a86",
    TL_INK_PRIMARY="#f2f1ee", TL_INK_SECONDARY="#d0cec7", TL_INK_MUTED="#938f87",
    TL_GRID="#3c3b38", TL_BASELINE="#59564f", TL_SURFACE="#20201e",
    TL_ACCENT="#4a84c9",
)


_DARK = False
TL_ACCENT = "#1f5c99"


def set_theme(dark):
    """Call once near the top of a page, before building any charts, so the whole page's
    charts match Streamlit's current light/dark setting."""
    global _DARK
    _DARK = bool(dark)
    globals().update(_DARK_THEME if dark else _LIGHT_THEME)


# Matches the UI font set in .streamlit/config.toml and loaded by kpi_style.inject() (the
# snapshot page loads the same face), so chart text and page text read as one system.
FONT_FAMILY = "IBM Plex Sans, Segoe UI, sans-serif"


def base_layout(title, width, height, bgcolor=None, font_color=None, subtitle=None):
    """`subtitle` is a second, smaller line under the chart title, inside the figure. It is
    for the one or two numbers that say what the chart is showing -- how much of a set it
    draws, say -- which belong where the chart is being read, not in a caption below it that
    a reader has to look away to find. Keep it to a short line: it is a label, not prose,
    and anything longer belongs in the page's "How these numbers are calculated" expander."""
    bgcolor = bgcolor or TL_SURFACE
    font_color = font_color or TL_INK_PRIMARY
    title_spec = dict(text=title, font=dict(family=FONT_FAMILY, color=font_color, size=17),
                      x=0.01, xanchor="left")
    if subtitle:
        title_spec["subtitle"] = dict(
            text=subtitle, font=dict(family=FONT_FAMILY, color=TL_INK_SECONDARY, size=12))
    return dict(
        title=title_spec,
        font=dict(family=FONT_FAMILY, color=font_color, size=13),
        plot_bgcolor=bgcolor,
        paper_bgcolor=bgcolor,
        width=width,
        height=height,
        hoverlabel=dict(
            bgcolor=bgcolor, bordercolor=TL_BASELINE,
            font=dict(family=FONT_FAMILY, color=font_color, size=12),
        ),
    )


def _as_id_list(value):
    """Coerce whatever's in a lineage/served-ids cell into a real list of ids. kpi_data's
    loader (_parse_id_list) always hands back a list -- even a blank cell becomes [] -- so this
    is unreachable with today's data, but it's a cheap guard against a quietly different future:
    if a cell ever held a plain STRING instead (a DataFrame built or edited some other way), the
    naive `for id in cell` below would iterate it character by character and draw one node per
    LETTER -- visible nonsense with no error raised, not a crash. A bare string becomes a single-
    element list instead; anything else that isn't already a list/tuple is treated as empty
    rather than guessed at."""
    if isinstance(value, str):
        return [value] if value.strip() else []
    if isinstance(value, (list, tuple)):
        return list(value)
    return []


def _empty(fig, text):
    fig.add_annotation(text=text, x=0.5, y=0.5, xref="paper", yref="paper",
                        showarrow=False, font=dict(color=TL_INK_MUTED, size=13))


def _rgba(hex_color, alpha):
    """"#1a6090" -> "rgba(26,96,144,0.09)" -- for wash/tint fills, where a solid hex would
    cover the marks sitting on top of it."""
    h = hex_color.lstrip("#")
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return f"rgba({r},{g},{b},{alpha})"


def _relative_luminance(hex_color):
    h = hex_color.lstrip("#")
    def lin(c):
        c /= 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = (lin(int(h[i:i + 2], 16)) for i in (0, 2, 4))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _contrast_ratio(hex_a, hex_b):
    la, lb = _relative_luminance(hex_a), _relative_luminance(hex_b)
    la, lb = max(la, lb), min(la, lb)
    return (la + 0.05) / (lb + 0.05)


def _label_on(bg_hex, light="#ffffff", dark="#141414"):
    """White or near-black -- whichever reads better as label text painted on a solid
    `bg_hex` fill (used for fig_gains_matrix's group header strips, where GAIN_GROUP_COLORS
    is a fixed palette some of whose members are mid-brightness, e.g. goldenrod for
    Capability, where white text undershoots WCAG AA and black does not)."""
    return light if _contrast_ratio(bg_hex, light) >= _contrast_ratio(bg_hex, dark) else dark


def _wrap_label(text, width=16):
    """Break a long y-axis category label onto multiple lines at word boundaries, so a
    long name (a group, a full meeting-outputs sentence) gets more legible space instead
    of overlapping its neighbors or getting clipped."""
    wrapped = textwrap.wrap(str(text), width=width)
    return "<br>".join(wrapped) if wrapped else str(text)


_TEXTPOS_SECTORS = [
    "middle right", "top right", "top center", "top left",
    "middle left", "bottom left", "bottom center", "bottom right",
]


def spread_overlapping(x, y, radius=None):
    """For points sharing the exact same (x, y), spread them evenly on a small circle
    around the true point so they don't fully overlap -- same technique as the goals
    bubble chart. Returns (jittered_x, jittered_y, textpositions); a point with a unique
    coordinate is returned unchanged with a plain "top center" label position. `radius`
    defaults to ~6% of the larger of the two data ranges, so it scales with whatever's
    being plotted instead of assuming a fixed axis range."""
    if radius is None:
        x_range = (x.max() - x.min()) or 1
        y_range = (y.max() - y.min()) or 1
        radius = 0.06 * max(x_range, y_range)

    coord = pd.Series(list(zip(x, y)), index=x.index)
    group_sizes = coord.map(coord.value_counts())
    group_rank = coord.groupby(coord).cumcount()
    multi = group_sizes > 1
    angle = 2 * math.pi * group_rank / group_sizes.where(multi, 1)
    jx = x + radius * angle.apply(math.cos) * multi
    jy = y + radius * angle.apply(math.sin) * multi

    def angle_to_textposition(rad):
        degrees = math.degrees(rad) % 360
        return _TEXTPOS_SECTORS[int(((degrees + 22.5) % 360) // 45)]

    textpos = [angle_to_textposition(a) if gs > 1 else "top center" for a, gs in zip(angle, group_sizes)]
    return jx, jy, textpos


# --- Week tab ----------------------------------------------------------------------------

def fig_week_hours_by_project(week_df, label, project_desc=None):
    project_totals = week_df.groupby("Project")["Hours (exact)"].sum().sort_values(ascending=True)
    fig = go.Figure()
    if len(project_totals):
        has_desc = project_desc is not None
        hovertext = [
            f"<b>{p}</b><br>{format_hm(v)}"
            + (f"<br>{project_desc[p]}" if has_desc and p in project_desc.index and pd.notna(project_desc[p]) else "")
            for p, v in project_totals.items()
        ]
        fig.add_trace(go.Bar(
            x=project_totals.values, y=project_totals.index, orientation="h",
            # Read live off the current theme (like output_colors() below does), not frozen
            # at import time -- a flat "#2a78d6" here was the one chart fill in this file
            # that never followed set_theme() into dark mode.
            marker_color=(TL_PALETTE_DARK if _DARK else TL_PALETTE)[0],
            marker_line=dict(color=TL_SURFACE, width=1),
            text=[format_hm(v) for v in project_totals.values], textposition="outside",
            textfont=dict(color=TL_INK_SECONDARY, size=11), cliponaxis=False,
            hovertext=hovertext, hoverinfo="text",
        ))
        fig.update_xaxes(visible=True, range=[0, project_totals.max() * 1.3])
    else:
        _empty(fig, "No hours logged yet for this week")
        fig.update_xaxes(visible=True)
    fig.update_yaxes(showgrid=False)
    fig.update_layout(**base_layout(f"Hours per project — week of {label}", width=900, height=450,
                                     bgcolor=TL_SURFACE, font_color=TL_INK_PRIMARY))
    return fig


def fig_hours_by_project_task(week_df, label, task_category, category_order, category_colors):
    """Stacked horizontal bar, one row per project, segmented by major task. A task that's
    actually logged under more than one Category (e.g. "Tools" under both Projects and
    Projects-Development) draws as adjacent sub-segments -- one per Category it genuinely
    appears under for that project, each in
    that Category's own color -- rather than the whole task being forced into a single
    color via `task_category`'s one-task-one-category simplification (still used only to
    decide the left-to-right *order* tasks stack in, so related tasks still cluster)."""
    grouped = week_df.groupby(["Major task name (chart)", "Category", "Project"])["Hours (exact)"].sum()
    fig = go.Figure()
    if len(grouped):
        cat_rank = {c: i for i, c in enumerate(category_order)}
        task_totals = grouped.groupby("Major task name (chart)").sum()
        task_order = list(pd.DataFrame({
            "category_rank": task_category.reindex(task_totals.index).map(cat_rank),
            "hours": task_totals,
        }).sort_values(["category_rank", "hours"], ascending=[True, False]).index)

        project_order = grouped.groupby("Project").sum().sort_values(ascending=True).index

        shown_categories = set()
        for task in task_order:
            task_slice = grouped.loc[task]  # index: (Category, Project)
            cats_for_task = sorted(task_slice.index.get_level_values("Category").unique(),
                                    key=lambda c: cat_rank.get(c, len(category_order)))
            for category in cats_for_task:
                values = task_slice.xs(category, level="Category").reindex(project_order, fill_value=0)
                first_of_category = category not in shown_categories
                shown_categories.add(category)
                fig.add_trace(go.Bar(
                    x=values.values, y=values.index, orientation="h",
                    name=category, legendgroup=category, showlegend=first_of_category,
                    marker=dict(color=category_colors[category], line=dict(color=TL_SURFACE, width=1)),
                    text=[task if v > 0 else "" for v in values.values],
                    textposition="inside", insidetextanchor="middle", textfont=dict(color="white", size=9),
                    customdata=[format_hm(v) for v in values.values],
                    hovertemplate=f"<b>{task}</b> — {category}<br>" + "%{y}: %{customdata}<extra></extra>",
                ))
        fig.update_xaxes(visible=True)
    else:
        _empty(fig, "No hours logged yet for this week")
        fig.update_xaxes(visible=True)
    fig.update_yaxes(showgrid=False)
    fig.update_layout(
        **base_layout(f"Hours per project by major task — week of {label}", width=1000, height=500,
                      bgcolor=TL_SURFACE, font_color=TL_INK_PRIMARY),
        barmode="stack",
        legend=dict(title=dict(text="Category"), x=1.02, y=1, xanchor="left"),
    )
    return fig


def fig_category_donut(cat_hours, title, empty_text):
    """Shared by the week- and month-level 'category share of hours' donuts."""
    fig = go.Figure()
    if len(cat_hours):
        total = cat_hours["hours"].sum()
        pct = cat_hours["hours"] / total * 100
        fig.add_trace(go.Pie(
            labels=cat_hours.index, values=cat_hours["hours"],
            hole=0.55, sort=False, rotation=90, direction="clockwise",
            marker=dict(colors=list(cat_hours["color"]), line=dict(color=TL_SURFACE, width=2)),
            # Built by hand (textinfo="text") rather than "label+text", so a long category
            # name (e.g. "Meetings (non-project)") can be wrapped -- plotly has no wrap
            # option for the auto-rendered `label`.
            text=[f"{_wrap_label(cat, 14)} ({p:.0f}%)" for cat, p in zip(cat_hours.index, pct)],
            textinfo="text", textposition="outside",
            textfont=dict(color=TL_INK_SECONDARY, size=11),
            customdata=[format_hm(h) for h in cat_hours["hours"]],
            hovertemplate="<b>%{label}</b><br>%{customdata} (%{percent})<extra></extra>",
        ))
        fig.add_annotation(text=f"<b>{format_hm(total)}</b><br>total", x=0.5, y=0.5, xref="paper", yref="paper",
                            showarrow=False, font=dict(size=15, color=TL_INK_PRIMARY))
    else:
        _empty(fig, empty_text)
    fig.update_layout(**base_layout(title, width=460, height=460, bgcolor=TL_SURFACE, font_color=TL_INK_PRIMARY),
                       showlegend=False)
    return fig


def category_hours_frame(data_df, category_order, category_colors):
    hours = data_df.groupby("Category")["Hours (exact)"].sum().reindex(category_order).dropna()
    return pd.DataFrame({"hours": hours, "color": [category_colors[c] for c in hours.index]})


def fig_change_bars(delta, title, empty_text, height=420):
    fig = go.Figure()
    if len(delta):
        fig.add_trace(go.Bar(
            x=delta.values, y=delta.index, orientation="h",
            marker_color=[TL_GOOD if v >= 0 else TL_CRITICAL for v in delta.values],
            text=[format_hm(v, signed=True) for v in delta.values], textposition="outside",
            textfont=dict(color=TL_INK_SECONDARY, size=11), cliponaxis=False,
            hoverinfo="skip",
        ))
        fig.add_vline(x=0, line_color=TL_BASELINE, line_width=1)
        pad = delta.abs().max() * 0.4 or 1
        fig.update_xaxes(visible=False, range=[delta.min() - pad, delta.max() + pad])
    else:
        _empty(fig, empty_text)
        fig.update_xaxes(visible=False)
    fig.update_yaxes(showgrid=False)
    fig.update_layout(
        **base_layout(title, width=1000, height=height, bgcolor=TL_SURFACE, font_color=TL_INK_PRIMARY),
        margin=dict(l=20, r=80, t=60, b=40),
    )
    return fig


def change_delta(current_df, previous_df, group_col):
    current_totals = current_df.groupby(group_col)["Hours (exact)"].sum()
    previous_totals = previous_df.groupby(group_col)["Hours (exact)"].sum()
    all_keys = sorted(set(current_totals.index) | set(previous_totals.index))
    delta = current_totals.reindex(all_keys, fill_value=0) - previous_totals.reindex(all_keys, fill_value=0)
    return delta[delta != 0].sort_values()


# --- Month tab ----------------------------------------------------------------------------

def fig_major_task_share_by_category(month_df, label, category_order, category_colors):
    """Donut of hours by major task, each wedge colored by Category. Wedges are grouped
    into contiguous blocks by Category (all of one Category's wedges adjacent, in
    category_order), with the biggest task leading each block -- rather than ordering by
    task first, which would scatter a given Category's wedges across the ring wherever its
    tasks happened to rank. A task logged under more than one Category (see
    fig_hours_by_project_task) still draws as one wedge per Category it genuinely appears
    under, each its own correct color and its own share of the total."""
    grouped = month_df.groupby(["Major task name (chart)", "Category"])["Hours (exact)"].sum()
    fig = go.Figure()
    if len(grouped):
        cat_rank = {c: i for i, c in enumerate(category_order)}
        rows = grouped.reset_index(name="hours")
        rows["category_rank"] = rows["Category"].map(cat_rank).fillna(len(category_order))
        rows = rows.sort_values(["category_rank", "hours"], ascending=[True, False])
        tasks = rows["Major task name (chart)"].tolist()
        categories = rows["Category"].tolist()
        hours = rows["hours"].tolist()

        total = sum(hours)
        pct = [h / total * 100 for h in hours]
        wedge_colors = [category_colors[c] for c in categories]

        fig.add_trace(go.Pie(
            labels=tasks, values=hours,
            hole=0.55, sort=False, rotation=90, direction="clockwise",
            marker=dict(colors=wedge_colors, line=dict(color=TL_SURFACE, width=1.5)),
            text=[f"{_wrap_label(t, 14)} ({p:.0f}%)" for t, p in zip(tasks, pct)],
            textinfo="text", textposition="outside", textfont=dict(color=TL_INK_SECONDARY, size=10),
            showlegend=False,
            hovertext=[f"<b>{t}</b> — {c}<br>{format_hm(h)} ({p:.0f}%)"
                       for t, c, h, p in zip(tasks, categories, hours, pct)],
            hoverinfo="text",
        ))
        fig.add_annotation(text=f"<b>{format_hm(total)}</b><br>total", x=0.5, y=0.5, xref="paper", yref="paper",
                            showarrow=False, font=dict(size=15, color=TL_INK_PRIMARY))
    else:
        _empty(fig, f"No hours logged yet for {label}")

    fig.update_xaxes(visible=False)
    fig.update_yaxes(visible=False)
    fig.update_layout(
        **base_layout(f"Major-task share by category — {label}", width=780, height=560,
                      bgcolor=TL_SURFACE, font_color=TL_INK_PRIMARY),
        showlegend=False,
    )
    return fig


def fig_active_vs_concluded(active_projects, concluded_projects, label, project_desc=None):
    def _bullets(tags, empty):
        if not tags:
            return empty
        lines = []
        for t in tags:
            desc = project_desc.get(t) if project_desc is not None else None
            lines.append(f"• {t}" + (f" — {desc}" if pd.notna(desc) and desc else ""))
        return "<br>".join(lines)

    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=["Active"], y=[len(active_projects)], marker_color=RECEIVED_COLOR, width=0.5,
        text=[len(active_projects)], textposition="outside", textfont=dict(color=INK, size=14), cliponaxis=False,
        hovertext=["<b>Active this month</b><br>" + _bullets(active_projects, "(none)")],
        hoverinfo="text",
    ))
    fig.add_trace(go.Bar(
        x=["Concluded"], y=[len(concluded_projects)], marker_color=FINISHED_COLOR, width=0.5,
        text=[len(concluded_projects)], textposition="outside", textfont=dict(color=INK, size=14), cliponaxis=False,
        hovertext=["<b>Concluded this month</b><br>" + _bullets(concluded_projects, "(none)")],
        hoverinfo="text",
    ))
    fig.update_yaxes(visible=False, range=[0, max(len(active_projects), len(concluded_projects)) * 1.3 or 1])
    fig.update_xaxes(showgrid=False)
    fig.update_layout(
        **base_layout(f"Active and concluded projects — {label}", width=480, height=420,
                      bgcolor=TL_SURFACE, font_color=TL_INK_PRIMARY),
        showlegend=False,
    )
    return fig


# --- Year tab: time-log trend charts -------------------------------------------------------

def fig_category_share_stacked(df_period, title, category_order, category_colors):
    """100%-wide single stacked bar, one segment per Category. No legend -- instead, every
    segment keeps its own label: big enough to hold "Category (NN%)" draws it inside,
    anything narrower draws the same text just outside its own slice (plotly positions
    "outside" text relative to each trace's own segment, not the bar as a whole, so a tiny
    sliver still gets a legible label right next to it)."""
    category_totals = df_period.groupby("Category")["Hours (exact)"].sum().reindex(category_order).dropna()
    fig = go.Figure()
    if len(category_totals):
        category_pct = category_totals / category_totals.sum() * 100
        for cat in category_totals.index:
            pct = category_pct[cat]
            inside = pct >= 6
            fig.add_trace(go.Bar(
                y=[""], x=[pct], orientation="h", name=cat,
                marker=dict(color=category_colors[cat], line=dict(color=TL_SURFACE, width=1)),
                text=f"{cat} ({pct:.0f}%)",
                textposition="inside" if inside else "outside",
                insidetextanchor="middle",
                textfont=dict(color="white" if inside else TL_INK_SECONDARY, size=11),
                showlegend=False,
                customdata=[format_hm(category_totals[cat])],
                hovertemplate=f"<b>{cat}</b><br>%{{customdata}} (%{{x:.0f}}%)<extra></extra>",
            ))
        fig.update_xaxes(visible=False, range=[0, 100])
    else:
        _empty(fig, "No hours logged yet")
        fig.update_xaxes(visible=False)
    fig.update_yaxes(visible=False)
    fig.update_layout(
        **base_layout(title, width=1000, height=220, bgcolor=TL_SURFACE, font_color=TL_INK_PRIMARY),
        barmode="stack", showlegend=False, margin=dict(l=10, r=40, t=60, b=10),
    )
    return fig


def fig_major_task_share_stacked(df_period, title, task_category, category_order, category_colors):
    """100%-wide single stacked bar, one segment per major task -- merged across Category
    the same way fig_monthly_major_task_hours is (one task = one segment = one color via
    `task_category`'s single-category-per-task rule), rather than split per Category like
    fig_hours_by_project_task and fig_major_task_share_by_category. Keeps this one simple
    and consistent with the Year tab's other by-month task view."""
    task_totals = df_period.groupby("Major task name (chart)")["Hours (exact)"].sum()
    fig = go.Figure()
    if len(task_totals):
        task_order = pd.DataFrame({
            "category_rank": task_category.reindex(task_totals.index).map(
                {c: i for i, c in enumerate(category_order)}),
            "hours": task_totals,
        }).sort_values(["category_rank", "hours"], ascending=[True, False])
        task_totals = task_order["hours"]
        task_pct = task_totals / task_totals.sum() * 100
        for task in task_totals.index:
            pct = task_pct[task]
            fig.add_trace(go.Bar(
                y=[""], x=[pct], orientation="h", name=task,
                marker=dict(color=category_colors[task_category[task]], line=dict(color=TL_SURFACE, width=1)),
                text=task if pct >= 3 else "",
                textposition="inside", insidetextanchor="middle", textfont=dict(color="white", size=10),
                showlegend=False,
                customdata=[format_hm(task_totals[task])],
                hovertemplate=f"<b>{task}</b><br>%{{customdata}} (%{{x:.0f}}%)<extra></extra>",
            ))
        fig.update_xaxes(visible=False, range=[0, 100])
    else:
        _empty(fig, "No hours logged yet")
        fig.update_xaxes(visible=False)
    fig.update_yaxes(visible=False)
    fig.update_layout(
        **base_layout(title, width=1000, height=250, bgcolor=TL_SURFACE, font_color=TL_INK_PRIMARY),
        barmode="stack", showlegend=False,
    )
    return fig


def _month_grouped_bar(pivot, bar_colors, title, y_title):
    months_present = list(pivot.columns)
    n_months = len(months_present)
    bar_width = 0.8 / max(n_months, 1)
    month_alphas = [1.0] if n_months <= 1 else [1.0 - 0.55 * i / (n_months - 1) for i in range(n_months)]
    x = list(range(len(pivot)))

    fig = go.Figure()
    for i, month in enumerate(months_present):
        offset = (i - (n_months - 1) / 2) * bar_width
        values = pivot[month].values
        fig.add_trace(go.Bar(
            x=[xi + offset for xi in x], y=values, width=bar_width,
            marker=dict(color=bar_colors, opacity=month_alphas[i], line=dict(color=TL_SURFACE, width=1)),
            showlegend=False,
            text=[month[:3] if v > 0 else "" for v in values],
            textposition="outside", textfont=dict(color=TL_INK_SECONDARY, size=9),
            hovertext=[f"<b>{row}</b><br>{month}: {format_hm(v)}" for row, v in zip(pivot.index, values)],
            hoverinfo="text",
        ))

    fig.update_xaxes(tickvals=x, ticktext=list(pivot.index), tickangle=-30, showgrid=False)
    fig.update_yaxes(title_text=y_title, showgrid=True, gridcolor=TL_GRID)
    fig.update_layout(
        **base_layout(title, width=950, height=520, bgcolor=TL_SURFACE, font_color=TL_INK_PRIMARY),
        barmode="overlay", showlegend=False,
    )
    return fig


def fig_category_hours_by_month(df_period, months_present, category_order, category_colors):
    category_month = (
        df_period.groupby(["Category", "Month"], observed=True)["Hours (exact)"].sum()
        .unstack("Month", fill_value=0)
    )
    category_month = category_month.reindex(columns=months_present, fill_value=0).reindex(category_order).dropna(how="all")
    colors = [category_colors[c] for c in category_month.index]
    return _month_grouped_bar(category_month, colors, "Category hours by month", "Hours")


def fig_monthly_major_task_hours(df_period, months_present, task_category, category_order, category_colors):
    """Horizontal, not vertical: the task list is a fixed ~11 items, but months keep
    growing toward 13 over the year -- horizontal bars let the figure grow TALLER to fit
    them (natural on a page that scrolls vertically) instead of squeezing each month's bar
    thinner inside a fixed-width cluster."""
    task_month = (
        df_period.groupby(["Major task name (chart)", "Month"], observed=True)["Hours (exact)"].sum()
        .unstack("Month", fill_value=0)
    )
    present = [m for m in months_present if m in task_month.columns]
    task_month = task_month[present] if present else task_month
    order = pd.DataFrame({
        "category_rank": task_category.reindex(task_month.index).map({c: i for i, c in enumerate(category_order)}),
        "total": task_month.sum(axis=1),
    }).sort_values(["category_rank", "total"], ascending=[True, False])
    task_month = task_month.loc[order.index]
    colors = [category_colors.get(task_category.get(t), TL_INK_MUTED) for t in task_month.index]

    n_tasks = len(task_month)
    n_months = len(present)
    bar_height = 0.8 / max(n_months, 1)
    month_alphas = [1.0] if n_months <= 1 else [1.0 - 0.55 * i / (n_months - 1) for i in range(n_months)]
    y = list(range(n_tasks))

    fig = go.Figure()
    for i, month in enumerate(present):
        offset = (i - (n_months - 1) / 2) * bar_height
        values = task_month[month].values
        fig.add_trace(go.Bar(
            y=[yi + offset for yi in y], x=values, orientation="h", width=bar_height,
            marker=dict(color=colors, opacity=month_alphas[i], line=dict(color=TL_SURFACE, width=1)),
            showlegend=False,
            text=[month[:3] if v > 0 else "" for v in values],
            textposition="outside", textfont=dict(color=TL_INK_SECONDARY, size=9),
            hovertext=[f"<b>{row}</b><br>{month}: {format_hm(v)}" for row, v in zip(task_month.index, values)],
            hoverinfo="text",
        ))

    fig.update_yaxes(tickvals=y, ticktext=list(task_month.index), showgrid=False, autorange="reversed")
    fig.update_xaxes(title_text="Hours", showgrid=True, gridcolor=TL_GRID)
    height = 160 + n_tasks * max(38, 9 * n_months + 24)
    fig.update_layout(
        **base_layout("Major-task hours by month", width=1100, height=height, bgcolor=TL_SURFACE, font_color=TL_INK_PRIMARY),
        barmode="overlay", showlegend=False,
        margin=dict(l=170),
    )
    return fig


def fig_category_weekly_distribution(df_period, category_order, category_colors, title="Category distribution by week"):
    cat_week = (
        df_period.groupby(["_week_sort", "Week", "Category"])["Hours (exact)"].sum().reset_index()
    )
    pivot = cat_week.pivot_table(
        index=["_week_sort", "Week"], columns="Category", values="Hours (exact)", fill_value=0
    ).sort_index(level="_week_sort")
    pivot.index = pivot.index.get_level_values("Week")
    order = [c for c in category_order if c in pivot.columns] + [c for c in pivot.columns if c not in category_order]
    pivot = pivot[order] if order else pivot

    fig = go.Figure()
    if len(pivot):
        week_totals = pivot.sum(axis=1).replace(0, pd.NA)
        for cat in order:
            pct = (pivot[cat] / week_totals * 100).fillna(0)
            fig.add_trace(go.Bar(
                x=pivot.index, y=pivot[cat], name=cat, width=0.6,
                marker=dict(color=category_colors.get(cat, TL_INK_MUTED), line=dict(color=TL_SURFACE, width=1)),
                text=[f"{p:.0f}%" if p >= 8 else "" for p in pct],
                textposition="inside", insidetextanchor="middle", textfont=dict(color="white", size=9),
                customdata=list(zip([format_hm(v) for v in pivot[cat]], pct)),
                hovertemplate=f"<b>{cat}</b><br>" + "%{x}: %{customdata[0]} (%{customdata[1]:.0f}%)<extra></extra>",
            ))
        fig.update_xaxes(showgrid=False, tickangle=-30)
    else:
        _empty(fig, "No hours logged yet")
        fig.update_xaxes(visible=False)
    fig.update_yaxes(title_text="Hours", showgrid=True, gridcolor=TL_GRID)
    fig.update_layout(
        **base_layout(title, width=950, height=480, bgcolor=TL_SURFACE, font_color=TL_INK_PRIMARY),
        barmode="stack",
        legend=dict(x=1.02, y=1, xanchor="left"),
    )
    return fig


# --- Year tab: project-tracker charts -------------------------------------------------------

def fig_hours_by_project(projects, df_period=None, all_years=None):
    """Hours per project, preferring the personal time log (`df_period`, already filtered
    to this reporting period) for any project it covers -- updates live as hours get
    logged -- and falling back to the project tracker's own 'Hours in Timesheet' column
    (clipped at 0: it can show a stale negative/blank value for a just-registered project
    before Timesheet settles) for a project the time log doesn't cover, e.g. one from a period
    that predates the time log entirely. With `all_years` (kd.project_hours_all_years) a bar
    holds the project's hours from every year, and the hover gives the split."""
    project_desc = (projects[projects["Project tag"] != ""].drop_duplicates("Project tag")
                    .set_index("Project tag")["Short Description"]
                    if "Short Description" in projects.columns else pd.Series(dtype=str))

    hours, source, split = project_hours_overall(projects, df_period, all_years)
    project_hours = pd.Series(hours, dtype=float)
    project_hours = project_hours[project_hours > 0].sort_values(ascending=False)

    fig = go.Figure()
    if len(project_hours):
        fig.add_trace(go.Bar(
            x=project_hours.index, y=project_hours.values,
            # Same themed read as "Hours by project" above -- not a frozen hex literal.
            marker_color=(TL_PALETTE_DARK if _DARK else TL_PALETTE)[0],
            marker_line=dict(color=TL_SURFACE, width=1), width=0.6,
            text=[format_hm(v) for v in project_hours.values], textposition="outside",
            textfont=dict(color=TL_INK_SECONDARY, size=11), cliponaxis=False,
            hovertext=[
                f"<b>{p}</b> ({source[p]})"
                + (f"<br>{split[p]}" if p in split else "")
                + (f"<br>{project_desc[p]}" if p in project_desc.index and pd.notna(project_desc[p]) else "")
                for p in project_hours.index
            ],
            hoverinfo="text",
        ))
        fig.update_yaxes(range=[0, project_hours.max() * 1.15])
    else:
        _empty(fig, "No hours recorded yet")
    fig.update_xaxes(showgrid=False)
    fig.update_yaxes(title_text="Hours in Timesheet", showgrid=True, gridcolor=TL_GRID)
    fig.update_layout(**base_layout("Hours by project", width=900, height=450, bgcolor=TL_SURFACE, font_color=TL_INK_PRIMARY))
    return fig


def _hours_by_tag(df, tag_col, title, empty_text, inherited=None, rollups=(), subtitle=None,
                  from_project=None, also_on=None, unlisted=(), unlisted_label=None):
    """Shared by fig_hours_by_tool and fig_hours_by_special_project: hours summed from the
    time log's `tag_col` tag (Tool/AI name or Special project name), one slot per tag value,
    descending. Hover names which logged Project tag(s) that time came from.

    Each slot holds a Build / development bar with a Maintenance bar BESIDE it, split on the
    time log's 'Major task name (chart)' column; a log with no Maintenance time draws one
    centred bar per tag. Each is its own `offsetgroup`, so a trace given the same offsetgroup
    stacks inside that bar.

    `inherited` is {slot: [(retired tool, hours to add, hours already on this chart)]}, drawn
    as one segment UNDER that slot's build bar. A slot named in `rollups` has no tag of its own
    and goes last. Tag order (x-axis) is otherwise by TOTAL hours descending, inherited time
    included, unaffected by the split.

    `from_project` is {slot: time-log rows} a promoted tool takes from its special project,
    drawn as their own segment under the build bar. `also_on` is {(slot, is Maintenance):
    {other bar: hours}} for the part of that time drawn on another bar too, for the hover.

    `unlisted` names the tags that are nothing on record: grey, last of all, and
    `unlisted_label` in the legend."""
    inherited, from_project, also_on = inherited or {}, from_project or {}, also_on or {}
    tags = df[tag_col] if tag_col in df.columns else pd.Series("", index=df.index)
    tagged = df[tags != ""]
    tags = tags[tags != ""]

    own = tagged.groupby(tags)["Hours (exact)"].sum()
    added = pd.Series({slot: sum(h for _, h, _ in parts) for slot, parts in inherited.items()},
                      dtype=float)
    borrowed = pd.Series({slot: rows["Hours (exact)"].sum() for slot, rows in from_project.items()},
                         dtype=float)
    hours = own.add(added, fill_value=0.0).add(borrowed, fill_value=0.0).sort_values(ascending=False)
    order = ([n for n in hours.index if n not in rollups and n not in unlisted]
             + [n for n in rollups if n in hours.index]
             + [n for n in hours.index if n in unlisted and n not in rollups])
    hours = hours.reindex(order)
    added = added.reindex(order, fill_value=0.0)
    borrowed = borrowed.reindex(order, fill_value=0.0)

    fig = go.Figure()
    if len(hours):
        palette = TL_PALETTE_DARK if _DARK else TL_PALETTE
        major_col = "Major task name (chart)"
        is_maint = (tagged[major_col] == "Maintenance" if major_col in tagged.columns
                    else pd.Series(False, index=tagged.index))
        paired = is_maint.any()

        def label_for(h):
            # "9h57", not "9h57min", on a paired chart: the full form is wider than a
            # half-width bar and runs into the taller bar beside it.
            return format_hm(h).removesuffix("min") if paired else format_hm(h)

        def also_on_text(slot, flag):
            return "".join(f"<br>{format_hm(h)} of it is also on the {other} bar"
                           for other, h in also_on.get((slot, flag), {}).items())

        segments = [(False, "Build / development", palette[0])]
        if paired:
            segments.append((True, "Maintenance", palette[1 % len(palette)]))
        seg_hours_by_flag, seg_sources = {}, {}
        for flag, _, _ in segments:
            seg = tagged[is_maint == flag]
            seg_tags = tags.loc[seg.index]
            seg_hours_by_flag[flag] = seg.groupby(seg_tags)["Hours (exact)"].sum().reindex(
                hours.index, fill_value=0.0)
            seg_sources[flag] = seg.groupby(seg_tags)["Project"].apply(
                lambda s: sorted({p for p in s.astype(str).str.strip() if p})
            ).reindex(hours.index, fill_value=[])
        build = seg_hours_by_flag[False]
        maint = seg_hours_by_flag.get(True, build * 0)
        below = added + borrowed
        stacked = (added > 0).astype(int) + (borrowed > 0).astype(int) + (build > 0).astype(int) > 1
        tallest = max((below + build).max(), maint.max())
        # A segment thinner than its own label keeps the number in its tooltip only.
        fits_inside = tallest * 0.06

        def bar(values, text, position, hover, name, color, offsetgroup, **kwargs):
            fig.add_trace(go.Bar(
                x=hours.index, y=values, name=name, offsetgroup=offsetgroup,
                marker_color=color, marker_line=dict(color=TL_SURFACE, width=1),
                text=text, textposition=position,
                textfont=dict(color=TL_INK_SECONDARY, size=11),
                insidetextfont=dict(color="#ffffff", size=11), insidetextanchor="middle",
                cliponaxis=False,
                # Without these Plotly shrinks a label to the half-width bar, down to unreadable.
                textangle=0, constraintext="none",
                hovertext=hover, hoverinfo="text", **kwargs,
            ))

        # The first traces are the bottom of the stack; ranked last in the legend.
        if added.any():
            def inherited_hover(slot):
                parts = inherited.get(slot, [])
                head = f"<b>{slot}</b> — from retired tools ({format_hm(added[slot])})"
                return _capped_list_hover(head, [
                    f"{tool} — {format_hm(h)}"
                    + (f" (another {format_hm(already)} already counted on this chart)" if already else "")
                    for tool, h, already in parts])

            bar(added.values,
                [label_for(v) if v > 0 and (not stacked[n] or v >= fits_inside) else ""
                 for n, v in added.items()],
                ["inside" if stacked[n] else "outside" for n in hours.index],
                [inherited_hover(n) for n in hours.index],
                "From retired tools", palette[3], "Build / development", legendrank=1002)

        if borrowed.any():
            def borrowed_hover(slot):
                if slot not in from_project:
                    return ""
                tags = sorted({p for p in from_project[slot]["Project"].astype(str).str.strip() if p})
                return (f"<b>{slot}</b> — from its special project ({format_hm(borrowed[slot])})"
                        f"<br>Project: {', '.join(tags) or '—'}" + also_on_text(slot, False))

            bar(borrowed.values,
                [label_for(v) if v > 0 and (not stacked[n] or v >= fits_inside) else ""
                 for n, v in borrowed.items()],
                ["inside" if stacked[n] else "outside" for n in hours.index],
                [borrowed_hover(n) for n in hours.index],
                "From its special project", palette[2], "Build / development", legendrank=1001)

        is_unlisted = hours.index.isin(list(unlisted)) & ~hours.index.isin(list(rollups))
        drawn = [(flag, label, color, label, seg_hours_by_flag[flag])
                 for flag, label, color in segments]
        if is_unlisted.any():
            drawn[0] = (*drawn[0][:4], build.where(~is_unlisted, 0.0))
            drawn.append((False, unlisted_label, TL_INK_MUTED, "Build / development",
                          build.where(is_unlisted, 0.0)))
        for flag, label, color, offsetgroup, seg_hours in drawn:
            inside = [flag is False and stacked[n] for n in hours.index]
            bar(seg_hours.values,
                [label_for(v) if v > 0 and (not i or v >= fits_inside) else ""
                 for v, i in zip(seg_hours.values, inside)],
                ["inside" if i else "outside" for i in inside],
                [f"<b>{name}</b> — {label} ({format_hm(h)})<br>Project: "
                 + (", ".join(seg_sources[flag].get(name, []) or []) or "—")
                 + (also_on_text(name, True) if flag else "")
                 for name, h in seg_hours.items()],
                label, color, offsetgroup)
        fig.update_layout(showlegend=len(fig.data) > 1, legend_traceorder="normal")

        # A slot with more than one segment also gets its sum above it, clear of the taller
        # bar's own label; a side-by-side pair gets a line spanning both under the sum.
        totals = 0
        for at, name in enumerate(hours.index):
            is_pair = maint[name] > 0 and hours[name] - maint[name] > 0
            if not (is_pair or stacked[name]):
                continue
            totals += 1
            top = max(maint[name], hours[name] - maint[name])
            if is_pair:
                # A category axis takes a tag's position as a number; half of 1 - bargap either
                # side of it is the pair's own width. The height is in pixels above the bar.
                fig.add_shape(
                    type="line", x0=at - 0.375, x1=at + 0.375, ysizemode="pixel", yanchor=top,
                    y0=21, y1=21, line=dict(color=TL_INK_SECONDARY, width=1),
                )
            fig.add_annotation(
                # On a paired chart a lone stacked bar fills only the left half of its slot.
                x=at - 0.1875 if paired and not is_pair else name, y=top, yanchor="bottom", yshift=22 if is_pair else 2, showarrow=False,
                text=f"<b>{format_hm(hours[name])}</b>",
                font=dict(color=TL_INK_PRIMARY, size=11),
            )
        fig.update_yaxes(range=[0, tallest * (1.3 if totals else 1.15)])
    else:
        _empty(fig, empty_text)
    fig.update_xaxes(showgrid=False)
    fig.update_yaxes(title_text="Hours logged", showgrid=True, gridcolor=TL_GRID)
    fig.update_layout(
        **base_layout(title, width=900, height=450, bgcolor=TL_SURFACE, font_color=TL_INK_PRIMARY,
                      subtitle=subtitle),
        barmode="stack",
        # A pair needs more of the slot than a lone bar, or its two labels run into each other.
        bargap=0.25 if len({t.offsetgroup for t in fig.data}) > 1 else 0.4,
    )
    return fig


def _retired_time(df, retired):
    """-> [(retired tool, its {"status", "tool", "project"}, the time-log rows tagged with it)]
    for every retired tool (kd.retired_tool_lineage) that has time logged."""
    if not retired or "Tool/AI name" not in df.columns:
        return []
    tags = df["Tool/AI name"].astype(str).str.strip().str.lower()
    # Each row goes to one tool only: two names that differ just in case claim the same rows.
    unclaimed = pd.Series(True, index=df.index)
    found = []
    for name, info in retired.items():
        mine = unclaimed & tags.isin(_name_variants(name))
        unclaimed &= ~mine
        if df.loc[mine, "Hours (exact)"].sum() > 0:
            found.append((name, info, df[mine]))
    return found


def _slot_for(name, tags):
    """The tag already on the chart that means `name`, or `name` itself."""
    wanted = _name_variants(name)
    return next((t for t in tags.unique() if t and wanted & _name_variants(t)), name)


def _on_both_hours_charts(df):
    """Whether any logged time is tagged with both a tool and a special project, so that it
    shows on fig_hours_by_tool and on fig_hours_by_special_project."""
    if not {"Tool/AI name", "Special project name"} <= set(df.columns):
        return False
    both = (df["Tool/AI name"] != "") & (df["Special project name"] != "")
    return df.loc[both, "Hours (exact)"].sum() > 0


def _bar_name(tool, retired):
    """The fig_hours_by_tool bar that `tool`'s time is drawn on: its own, or for a retired one
    its successor's or a roll-up."""
    wanted = _name_variants(tool)
    info = next((i for n, i in (retired or {}).items() if wanted & _name_variants(n)), None)
    if info is None:
        return tool
    return info["tool"] or (
        "Evolved" if info["status"] == "Evolved to other tool" else "Deprecated")


def _project_time(df, promoted, retired=None):
    """-> [(promoted tool, its special project's time-log rows)] for [(tool, project)]
    `promoted`, without the rows whose own tool tag already puts them on that tool's bar."""
    if not promoted or not {"Tool/AI name", "Special project name"} <= set(df.columns):
        return []
    projects = df["Special project name"].astype(str).str.strip().str.lower()
    bars = df["Tool/AI name"].map(lambda t: _name_variants(_bar_name(t, retired)) if t else set())
    unclaimed = pd.Series(True, index=df.index)
    found = []
    for tool, project in promoted:
        home = _name_variants(_bar_name(tool, retired))
        mine = (unclaimed & projects.isin(_name_variants(project))
                & bars.map(home.isdisjoint).astype(bool))
        unclaimed &= ~mine
        if df.loc[mine, "Hours (exact)"].sum() > 0:
            found.append((tool, df[mine]))
    return found


def fig_hours_by_tool(df, retired=None, overlap_note=True, promoted=(), listed=None):
    """Hours spent on each tool/AI Skill, from the time log's 'Tool/AI name' tag, with
    Maintenance time beside build time.

    `retired` (kd.retired_tool_lineage) takes each retired tool's own bar away: its time goes
    under the active tool it evolved into, or failing that into an "Evolved" or "Deprecated"
    bar, by its retirement tag.

    `overlap_note=False` drops the subtitle naming Hours by special project, for the snapshot,
    which doesn't draw that chart.

    `promoted` (kd.promoted_pairs) gives each promoted tool all its special project's time:
    Maintenance in its Maintenance bar, the rest as a segment of its own. An hour that names
    another tool stays on that tool's bar as well, and the hover says so. A retired one's goes
    wherever the rest of its time goes.

    `listed` is the names in tools.xlsx: a tag that is none of them (`Plan`) is drawn grey, at
    the right end. Without it every tag counts as a tool."""
    unlisted = _unlisted_tags(df, "Tool/AI name", listed)
    inherited, rollups, elsewhere = {}, ["Evolved", "Deprecated"], _on_both_hours_charts(df)
    # A plain 0..n index, so that the copies added below never disturb the rows found here.
    from_project, also_on, df = {}, {}, df.reset_index(drop=True)
    for tool, rows in _project_time(df, promoted, retired):
        elsewhere = True
        shared = rows["Tool/AI name"] != ""
        maint = (rows["Major task name (chart)"] == "Maintenance"
                 if "Major task name (chart)" in rows.columns
                 else pd.Series(False, index=rows.index))
        gone = tool in (retired or {})
        slot = tool if gone else _slot_for(tool, df["Tool/AI name"])
        tag_as_tool = maint | gone
        df.loc[rows.index[tag_as_tool & ~shared], "Tool/AI name"] = slot
        copies = rows[tag_as_tool & shared]
        if len(copies):
            df = pd.concat([df, copies.assign(**{"Tool/AI name": slot})], ignore_index=True)
        if gone:
            continue
        for at, row in rows[shared].iterrows():
            others = also_on.setdefault((slot, bool(maint[at])), {})
            bar = _bar_name(row["Tool/AI name"], retired)
            others[bar] = others.get(bar, 0.0) + row["Hours (exact)"]
        if rows.loc[~maint, "Hours (exact)"].sum() > 0:
            from_project[slot] = rows[~maint]
    for name, info, rows in _retired_time(df, retired):
        slot = (_slot_for(info["tool"], df["Tool/AI name"]) if info["tool"]
                else _bar_name(name, retired))
        inherited.setdefault(slot, []).append((name, rows["Hours (exact)"].sum(), 0.0))
        df = df.drop(rows.index)
        elsewhere = elsewhere or bool(info["project"])
    return _hours_by_tag(
        df, "Tool/AI name", "Hours by tool / AI Skill", "No tool/AI time logged yet",
        inherited, rollups,
        "Overlaps Hours by special project: don't add the two"
        if elsewhere and overlap_note else None,
        from_project=from_project, also_on=also_on, unlisted=unlisted,
        unlisted_label="Not on the tools list")


def _unlisted_tags(df, tag_col, listed):
    """The `tag_col` tags that are none of the names in `listed`; none if `listed` is None."""
    if listed is None or tag_col not in df.columns:
        return []
    known = set().union(*(_name_variants(n) for n in listed))
    return [t for t in df[tag_col].unique() if t and not _name_variants(t) & known]


def fig_hours_by_special_project(df, retired=None, promoted=(), listed=None):
    """Hours spent on each special project, from the time log's 'Special project name' tag,
    with Maintenance time beside build time.

    `retired` (kd.retired_tool_lineage) adds a retired tool's time under the project it evolved
    into. Only its rows with no special project of their own: the rest are already here.
    `promoted` (kd.promoted_pairs) only decides the subtitle: that time is on both charts.

    `listed` is the project names on the ratings sheet, every year's: a tag that is none of
    them (`Plan`) is drawn grey, at the right end. Without it every tag counts as a project."""
    inherited = {}
    if "Special project name" in df.columns:
        for name, info, rows in _retired_time(df, retired):
            if not info["project"]:
                continue
            on_chart = rows["Special project name"] != ""
            extra = rows.loc[~on_chart, "Hours (exact)"].sum()
            if extra > 0:
                slot = _slot_for(info["project"], df["Special project name"])
                inherited.setdefault(slot, []).append(
                    (name, extra, rows.loc[on_chart, "Hours (exact)"].sum()))
    return _hours_by_tag(
        df, "Special project name", "Hours by special project", "No special-project time logged yet",
        inherited,
        subtitle="Overlaps Hours by tool: don't add the two"
        if inherited or _on_both_hours_charts(df) or _project_time(df, promoted) else None,
        unlisted=_unlisted_tags(df, "Special project name", listed),
        unlisted_label="Not on the projects list")


def _project_bullets(projects, mask, empty_text="(none)"):
    """'• GEN_014 — Short description' per matching row, one per line, for a hover list."""
    sub = projects.loc[mask]
    if not len(sub):
        return empty_text
    has_desc = "Short Description" in projects.columns
    lines = []
    for _, r in sub.iterrows():
        desc = r.get("Short Description") if has_desc else None
        lines.append(f"• {r['Project tag'] or NO_TAG_LABEL}" + (f" — {desc}" if pd.notna(desc) and desc else ""))
    return "<br>".join(lines)


def _finished_bullets(projects, mask, empty_text="No projects finished"):
    """Like _project_bullets, but for the "Finished" trace specifically: names the actual
    bureaucratic closing date, and -- when the final report went out on a different day --
    how long closing lagged behind the real deliverable, so "finished this month" doesn't
    read as "the work happened this month" when it was really just the paperwork catching
    up (see kd.closing_gap_summary for the chart-wide version of this same distinction)."""
    sub = projects.loc[mask]
    if not len(sub):
        return empty_text
    has_desc = "Short Description" in projects.columns
    has_report = "Final Report Sent" in projects.columns
    lines = []
    for _, r in sub.iterrows():
        desc = r.get("Short Description") if has_desc else None
        line = f"• {r['Project tag'] or NO_TAG_LABEL}" + (f" — {desc}" if pd.notna(desc) and desc else "")
        closing = r.get("Closing Day")
        if pd.notna(closing):
            line += f" — closed {pd.Timestamp(closing).strftime('%d %b')}"
        report = r.get("Final Report Sent") if has_report else None
        if pd.notna(report) and pd.notna(closing):
            gap = (pd.Timestamp(closing) - pd.Timestamp(report)).days
            if gap > 0:
                line += f" (report sent {gap}d earlier)"
            else:
                line += " (same day as final report)"
        elif has_report and pd.isna(report):
            line += " (no report sent -- internal/no-deliverable work)"
        lines.append(line)
    return "<br>".join(lines)


def fig_received_vs_finished(projects, period_months, period_start, truncate_at):
    """`truncate_at` is the last period-month whose workload count is a settled fact
    (None to show every month, e.g. for a fully-closed past period). "Received" uses
    effective_received_date (kpi_data) rather than the raw Register Project column, so an
    Inherited Project is attributed to the month work actually began for the current owner,
    not its original (pre-handoff) registration date -- which also means the period_start cutoff
    below is checked against that same effective date, not the raw one."""
    received_date = effective_received_date(projects)
    received = (
        received_date[received_date >= period_start]
        .dt.to_period("M").value_counts().reindex(period_months, fill_value=0)
    )
    finished = projects["Closing Day"].dt.to_period("M").value_counts().reindex(period_months, fill_value=0)

    # Real workload line: starts at effective_workload_start (kpi_data) -- First User
    # Meeting/Shared Data, falling back to Begining, then Register Project, except an
    # Inherited Project, which only starts counting at Begining (its meeting/registration
    # dates belong to whoever had it before); ends at Final Report Sent, falling back to
    # Closing Day if no report was ever sent (not "open forever" when Final Report Sent is
    # blank); and Consulting-trigger rows stay off this line entirely.
    workload_start = effective_workload_start(projects)

    workload_end = projects["Final Report Sent"]
    if "Closing Day" in projects.columns:
        workload_end = workload_end.fillna(projects["Closing Day"])

    if "Project Trigger" in projects.columns:
        in_workload = projects["Project Trigger"] != "Consulting"
    else:
        in_workload = pd.Series(True, index=projects.index)

    workload = []
    received_hover, finished_hover, workload_hover = [], [], []
    for month in period_months:
        received_mask = (
            (received_date >= period_start)
            & (received_date.dt.to_period("M") == month)
        )
        finished_mask = projects["Closing Day"].dt.to_period("M") == month
        # Month-end snapshot, matching the reference deck script exactly: open at month M
        # if it had already started by M's last day and had NOT yet ended by M's last day
        # (a project delivered mid-month still counts as open for that month; it drops off
        # starting the month after -- not the month it closes in, which is what "one less
        # closed in Sep, one more in Oct" turned out to be pointing at: that one's a data
        # typo in one project's dates, not this formula, but the formula itself needed
        # this fix too).
        open_mask = (
            in_workload
            & (workload_start <= month.end_time)
            & ~(workload_end <= month.end_time)
        )
        workload.append(open_mask.sum())
        received_hover.append(_project_bullets(projects, received_mask, "No projects received"))
        finished_hover.append(_finished_bullets(projects, finished_mask, "No projects finished"))
        workload_hover.append(_project_bullets(projects, open_mask, "Nothing open"))
    workload = pd.Series(workload, index=period_months, dtype=float)
    if truncate_at is not None:
        workload[workload.index > truncate_at] = float("nan")
        for i, month in enumerate(period_months):
            if month > truncate_at:
                workload_hover[i] = "Not yet known (future month)"

    month_labels = [
        m.strftime("%b<br>%Y") if m.month == 1 or m == period_months[0] or m == period_months[-1] else m.strftime("%b")
        for m in period_months
    ]
    y_max = max(6, int(max(received.max(), finished.max(), pd.Series(workload).max(skipna=True) or 0)) + 1)
    tick_range = range(-y_max, y_max + 1, 2)

    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=month_labels, y=received.values, marker_color=RECEIVED_COLOR, width=0.6,
        text=[str(v) if v > 0 else "" for v in received.values],
        textposition="inside", insidetextanchor="end", textfont=dict(color="white", size=13),
        name="Received (registered in Timesheet)",
        customdata=received_hover,
        hovertemplate="<b>%{x} — Received: %{y}</b><br>%{customdata}<extra></extra>",
    ))
    fig.add_trace(go.Bar(
        x=month_labels, y=-finished.values, marker_color=FINISHED_COLOR, width=0.6,
        text=[str(v) if v > 0 else "" for v in finished.values],
        textposition="inside", insidetextanchor="end", textfont=dict(color="white", size=13),
        name="Finished (closing day)",
        customdata=list(zip(finished.values, finished_hover)),
        hovertemplate="<b>%{x} — Finished: %{customdata[0]}</b><br>%{customdata[1]}<extra></extra>",
    ))
    fig.add_trace(go.Scatter(
        x=month_labels, y=workload.values, mode="lines+markers",
        line=dict(color=WORKLOAD_COLOR, dash="dash", width=2),
        marker=dict(color="white", size=9, line=dict(color=WORKLOAD_COLOR, width=2)),
        name="Real workload: open from first data until final report sent",
        customdata=workload_hover,
        hovertemplate="<b>%{x} — Workload: %{y}</b><br>%{customdata}<extra></extra>",
    ))
    fig.add_hline(y=0, line_color=BASELINE, line_width=1)
    fig.add_annotation(x=0.01, y=0.98, xref="paper", yref="paper", text="IN ↑", showarrow=False,
                        font=dict(color=RECEIVED_COLOR, size=13), xanchor="left", yanchor="top")
    fig.add_annotation(x=0.01, y=0.02, xref="paper", yref="paper", text="OUT ↓", showarrow=False,
                        font=dict(color=FINISHED_COLOR, size=13), xanchor="left", yanchor="bottom")
    fig.update_yaxes(range=[-y_max, y_max], tickvals=list(tick_range), ticktext=[abs(v) for v in tick_range],
                      title_text="Projects", showgrid=True, gridcolor=GRID, zeroline=False)
    fig.update_xaxes(showgrid=False)
    fig.update_layout(
        **base_layout("Projects received vs finished", width=1000, height=600),
        barmode="overlay",
        legend=dict(orientation="h", yanchor="top", y=-0.18, xanchor="center", x=0.5),
    )
    return fig


def fig_project_complexity(projects, df_period=None, all_years=None):
    """Plots a project as soon as it has EITHER Number of Reports or Number of Meetings
    recorded -- not both -- since a project commonly gets one of the two before the other.
    A metric that's genuinely missing (not just zero) is plotted as 0 on that axis but
    flagged as "not yet recorded" in the hover, so a real zero and "not tracked yet" still
    read differently on inspection even though they share a position. Bubble size and the
    hover's hours line use the same hours as "Hours by project" (see project_hours_overall):
    every year's when `all_years` is given."""
    bubble = projects.copy()
    bubble["Number of Reports"] = pd.to_numeric(bubble.get("Number of Reports"), errors="coerce")
    bubble["Number of Meetings"] = pd.to_numeric(bubble.get("Number of Meetings"), errors="coerce")
    bubble = bubble.dropna(subset=["Number of Reports", "Number of Meetings"], how="all")

    fig = go.Figure()
    if len(bubble):
        reports_known = bubble["Number of Reports"].notna()
        meetings_known = bubble["Number of Meetings"].notna()
        bubble["Number of Reports"] = bubble["Number of Reports"].fillna(0)
        bubble["Number of Meetings"] = bubble["Number of Meetings"].fillna(0)

        hours_by_tag, hours_source, split = project_hours_overall(projects, df_period, all_years)
        has_desc = "Short Description" in bubble.columns
        bubble_size = bubble["Project tag"].map(hours_by_tag).fillna(1).clip(lower=1)

        def _metric_text(value, known, label):
            return f"{label}: {value:.0f}" if known else f"{label}: not yet recorded"

        hover_text = [
            (
                f"<b>{r['Project tag'] or NO_TAG_LABEL}</b><br>"
                f"{_metric_text(r['Number of Reports'], reports_known.loc[i], 'Reports')}<br>"
                f"{_metric_text(r['Number of Meetings'], meetings_known.loc[i], 'Meetings')}<br>"
                + (
                    f"Hours: {format_hm(hours_by_tag[r['Project tag']])} ({hours_source[r['Project tag']]})"
                    if r["Project tag"] in hours_by_tag and hours_by_tag[r["Project tag"]] > 0
                    else "Hours: n/a"
                )
                + (f"<br>{split[r['Project tag']]}" if r["Project tag"] in split else "")
                + (f"<br>{r['Short Description']}" if has_desc and pd.notna(r.get("Short Description")) else "")
            )
            for i, r in bubble.iterrows()
        ]
        jx, jy, textpos = spread_overlapping(bubble["Number of Reports"], bubble["Number of Meetings"])
        fig.add_trace(go.Scatter(
            x=jx, y=jy, mode="markers+text",
            marker=dict(size=bubble_size, sizemode="area", sizeref=2.0 * bubble_size.max() / (60.0 ** 2),
                        sizemin=6, color=FINISHED_COLOR, opacity=0.85, line=dict(color="white", width=1.5)),
            text=bubble["Project tag"].replace("", NO_TAG_LABEL), textposition=textpos, textfont=dict(size=10, color=INK),
            hovertext=hover_text, hoverinfo="text",
        ))
        x_pad = (bubble["Number of Reports"].max() - bubble["Number of Reports"].min()) * 0.25 or 1
        y_pad = (bubble["Number of Meetings"].max() - bubble["Number of Meetings"].min()) * 0.25 or 1
        fig.update_xaxes(title_text="Number of reports", showgrid=True, gridcolor=GRID,
                          range=[bubble["Number of Reports"].min() - x_pad, bubble["Number of Reports"].max() + x_pad])
        fig.update_yaxes(title_text="Number of meetings", showgrid=True, gridcolor=GRID,
                          range=[bubble["Number of Meetings"].min() - y_pad, bubble["Number of Meetings"].max() + y_pad])
        fig.add_annotation(x=0.98, y=0.98, xref="paper", yref="paper",
                            text="Bubble size = hours. A missing metric plots as 0 (hover for details).",
                            showarrow=False, font=dict(color=MUTED, size=11), xanchor="right", yanchor="top")
    else:
        _empty(fig, "No project has Number of Reports or Number of Meetings recorded yet")
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
    fig.update_layout(**base_layout("Project complexity", width=900, height=620))
    return fig


def category_hover(df, col, desc_col="Short Description"):
    hovers = {}
    for cat, group in df.groupby(col):
        items = group[desc_col].dropna().astype(str) if desc_col in group.columns else pd.Series([], dtype=str)
        bullets = "<br>".join(f"• {d}" for d in items) if len(items) else "(no description)"
        hovers[cat] = f"<b>{cat}</b> ({len(group)})<br>{bullets}"
    return hovers


def fig_project_definition(projects):
    panels = [c for c in ["Type of Data", "Project Trigger", "Project Outputs"] if c in projects.columns]
    fig = make_subplots(rows=1, cols=len(panels), subplot_titles=panels, horizontal_spacing=0.15)
    for i, col in enumerate(panels, start=1):
        counts = projects[col].value_counts().sort_values(ascending=True)
        hovers = category_hover(projects, col)
        fig.add_trace(
            go.Bar(x=counts.values, y=[_wrap_label(v) for v in counts.index], orientation="h",
                   marker_color=RECEIVED_COLOR, width=0.4,
                   text=counts.values, textposition="outside", textfont=dict(color=INK, size=11), cliponaxis=False,
                   hovertext=[hovers[c] for c in counts.index], hoverinfo="text", showlegend=False),
            row=1, col=i,
        )
        fig.update_xaxes(visible=False, range=[0, (counts.max() or 1) * 1.3], row=1, col=i)
    fig.update_yaxes(showgrid=False)
    fig.update_layout(
        **base_layout("Definition of Project", width=1300, height=480),
        margin=dict(l=60, r=30, t=70, b=30), bargap=0.05,
    )
    return fig


# "Project Outputs" is a categorical field (what a project produced), so each value gets its
# own HUE from the dashboard's categorical palette. It used to use a monochrome blue ramp,
# which is a sequential scale doing a categorical job: its adjacent steps measured ΔE 13.4 in
# normal vision -- under the 15 floor -- so "Tool", "AI Skill" and "User-Project Only" were
# genuinely hard to tell apart. The replacement passes every check of the palette validator
# in both light and dark (worst adjacent pair ΔE 21.8 normal / 9.0 CVD).
# Slots are pinned to the VALUE, never to its rank in value_counts(): a project changing its
# output, or a new period with different counts, must not repaint the other categories.
OUTPUT_HUE_SLOTS = {"Tool": 0, "AI Skill": 1, "User-Project Only": 2}


def output_colors(values):
    """{Project Outputs value: hex} for the active theme, stable per value. Unpinned values
    (a new output type) take the remaining palette slots in alphabetical order, so they are
    deterministic too."""
    palette = TL_PALETTE_DARK if _DARK else TL_PALETTE
    spare = [i for i in range(len(palette)) if i not in set(OUTPUT_HUE_SLOTS.values())]
    colors = {}
    for value in sorted(values):
        if value in OUTPUT_HUE_SLOTS:
            colors[value] = palette[OUTPUT_HUE_SLOTS[value] % len(palette)]
        else:
            colors[value] = palette[spare.pop(0) % len(palette)] if spare else palette[-1]
    return colors


def fig_who_we_work_with(projects):
    projects = projects.copy()
    # projects.get("Project Outputs", fallback) is the wrong tool when the column is simply
    # absent (an older period's sheet): the fallback is an EMPTY series with no index, and
    # assigning it to a column on a 20-row frame aligns by index -- every row becomes NaN,
    # not "", because the fallback never had any rows to begin with. That silently made
    # every "_output" value NaN -> both stacked panels below got zero categories -> zero
    # bars, for any period without a "Project Outputs" column.
    if "Project Outputs" in projects.columns:
        projects["_output"] = projects["Project Outputs"].fillna("").astype(str).str.strip()
    else:
        projects["_output"] = ""
    projects["_output"] = projects["_output"].replace("", "No output yet")
    output_values = [v for v in projects["_output"].value_counts().index if v != "No output yet"]
    stack_order = output_values + (["No output yet"] if "No output yet" in set(projects["_output"]) else [])
    stack_colors = output_colors(output_values)
    # Absence of an output isn't a category of its own -- muted gray keeps it recessive.
    stack_colors["No output yet"] = TL_INK_MUTED

    fig = make_subplots(rows=1, cols=3, subplot_titles=["User type", "Group", "User location"], horizontal_spacing=0.18)
    for i, col in enumerate(["User Type", "Grupo"], start=1):
        pivot = projects.groupby([col, "_output"]).size().unstack("_output", fill_value=0)
        pivot = pivot.reindex(columns=[c for c in stack_order if c in pivot.columns])
        order = pivot.sum(axis=1).sort_values(ascending=True).index
        pivot = pivot.loc[order]
        wrapped_y = [_wrap_label(v) for v in pivot.index]
        for out in pivot.columns:
            out_df = projects[projects["_output"] == out]
            hovers = category_hover(out_df, col)
            fig.add_trace(
                go.Bar(x=pivot[out], y=wrapped_y, orientation="h", name=out,
                       marker=dict(color=stack_colors[out],
                                   line=dict(color=TL_SURFACE, width=2)),  # gap between segments
                       width=0.4, showlegend=(i == 1),
                       hovertext=[hovers.get(v, f"<b>{v}</b> (0)<br>(no projects)") for v in pivot.index],
                       hoverinfo="text"),
                row=1, col=i,
            )
        row_totals = pivot.sum(axis=1)
        fig.add_trace(
            go.Scatter(x=row_totals, y=wrapped_y, mode="text", text=row_totals.values,
                       textposition="middle right", textfont=dict(color=INK, size=11),
                       hoverinfo="skip", showlegend=False),
            row=1, col=i,
        )
        fig.update_xaxes(visible=False, range=[0, (pivot.sum(axis=1).max() or 1) * 1.3], row=1, col=i)

    counts = projects["User Location"].value_counts().sort_values(ascending=True)
    hovers = category_hover(projects, "User Location")
    fig.add_trace(
        go.Bar(x=counts.values, y=[_wrap_label(v) for v in counts.index], orientation="h",
               marker_color=RECEIVED_COLOR, width=0.4,
               text=counts.values, textposition="outside", textfont=dict(color=INK, size=11), cliponaxis=False,
               hovertext=[hovers[c] for c in counts.index], hoverinfo="text", showlegend=False),
        row=1, col=3,
    )
    fig.update_xaxes(visible=False, range=[0, (counts.max() or 1) * 1.3], row=1, col=3)
    fig.update_yaxes(showgrid=False)
    fig.update_layout(
        **base_layout("Who we work with and why", width=1300, height=500),
        barmode="stack", bargap=0.05,
        legend=dict(title=dict(text="Project Outputs"), orientation="h",
                    yanchor="bottom", y=1.1, xanchor="center", x=0.5),
        margin=dict(l=70, r=40, t=120, b=40),
    )
    return fig


def fig_consulting_overview(meetings):
    fig = make_subplots(rows=1, cols=2, subplot_titles=["Consultation meetings per group", "Meeting outputs"],
                         horizontal_spacing=0.18)
    if len(meetings):
        group_meetings = meetings["Grupo"].value_counts().sort_values(ascending=True)
        fig.add_trace(
            go.Bar(x=group_meetings.values, y=[_wrap_label(v) for v in group_meetings.index], orientation="h",
                   marker_color=FINISHED_COLOR, width=0.4,
                   text=group_meetings.values, textposition="outside", textfont=dict(color=INK, size=11), cliponaxis=False,
                   customdata=group_meetings.index,
                   hovertemplate="<b>%{customdata}</b><br>Consultation meetings: %{x}<extra></extra>", showlegend=False),
            row=1, col=1,
        )
        fig.update_xaxes(visible=False, range=[0, group_meetings.max() * 1.3], row=1, col=1)

        outputs_counts = meetings["Meeting Outputs"].value_counts().sort_values(ascending=True)
        fig.add_trace(
            go.Bar(x=outputs_counts.values, y=[_wrap_label(v, width=24) for v in outputs_counts.index], orientation="h",
                   marker_color=FINISHED_COLOR, width=0.4,
                   text=outputs_counts.values, textposition="outside", textfont=dict(color=INK, size=11), cliponaxis=False,
                   customdata=outputs_counts.index,
                   hovertemplate="<b>%{customdata}</b><br>Meetings: %{x}<extra></extra>", showlegend=False),
            row=1, col=2,
        )
        fig.update_xaxes(visible=False, range=[0, outputs_counts.max() * 1.3], row=1, col=2)
    else:
        for c in (1, 2):
            fig.add_annotation(text="No consultation meetings logged yet this period", x=0.5, y=0.5,
                                xref="paper", yref="paper", showarrow=False, font=dict(color=MUTED, size=13),
                                row=1, col=c)
            fig.update_xaxes(visible=False, row=1, col=c)
    fig.update_yaxes(showgrid=False)
    fig.update_layout(**base_layout("Consulting", width=1100, height=480), margin=dict(l=70, r=30, t=70, b=30), bargap=0.05)
    return fig


# Plotly sizes a hover box to its longest line, with no max-width of its own, so a single
# long sentence stretches the tooltip across the whole window and off the side of narrow
# ones. Every hover line in this chart is therefore hard-wrapped to this many characters --
# the hover's own width cap, in the only unit Plotly gives us any control over.
HOVER_WRAP = 58


def _hover_wrap(text):
    """One hover line, wrapped so the tooltip can't grow wider than HOVER_WRAP characters."""
    return "<br>".join(textwrap.wrap(str(text).strip(), width=HOVER_WRAP)) or str(text).strip()


def _hover_description(text):
    """Split on ';' into one hover line each, trimming whitespace and dropping empties.
    Each resulting line is then wrapped, so one long unpunctuated sentence can't widen the
    tooltip on its own."""
    parts = [p.strip() for p in str(text).split(";")]
    return "<br>".join(_hover_wrap(p) for p in parts if p)


def _hover_note(symbol, text, color):
    """A coloured +/-/→ hover line. Wrapped like the description, and continuation lines are
    indented past the symbol so a wrapped note still reads as one bullet rather than as
    several."""
    body = _hover_wrap(text).replace("<br>", "<br>&nbsp;&nbsp;")
    return f'<span style="color:{color}">{symbol} {body}</span>'


# --- Goals: the effort / impact matrix -----------------------------------------------------
# The bubble chart plots development effort against impact, which makes it a classic
# effort/impact matrix -- so the four quadrants carry the standard reading below. Ratings are
# whole stars, so the split sits at 2.5 ("1-2 stars = low, 3-5 = high"): that keeps every
# bubble, jitter included, on one definite side instead of straddling a divider at 3.
GOAL_SPLIT = 2.5

# --- how a bubble's project name gets drawn ------------------------------------------------
# Two independent parts, both deliberately data-INDEPENDENT (they must keep working when a
# project is added, removed, or re-rated -- nothing here is tuned to a particular bubble):
#
# 1. WRAPPING. A long name on one line is what actually made labels collide here, not which
#    side of the bubble they sat on: "Metabolomics Facility Dashboard" draws ~145px wide at
#    font size 9, wider than the gap between neighbouring bubbles at this chart's real
#    rendered width, so NO choice of textposition can keep it clear. Wrapping attacks the
#    width itself, which every candidate position benefits from at once.
# 2. PLACEMENT. Which of the four positions a wrapped label takes is then SOLVED per render
#    by _place_bubble_labels below, scoring each candidate against the real geometry.
#
# The px constants are MEASURED, not estimated -- rendered via kaleido and read back as the
# ink bounding box of real project names at this chart's own font size 9 (4.19-4.71 px/char
# across the live names, rounded up to 4.8 so the solver errs toward over-reserving; line
# pitch came out 11.7px and a single line's own ink height 10px). Guessed pixel constants
# have twice shipped label bugs in this project -- see the calendar's own 2026-12-10 entries.
GOAL_LABEL_WRAP = 16
GOAL_LABEL_CHAR_PX = 4.8
GOAL_LABEL_LINE_PX = 11.7
GOAL_LABEL_FIRST_LINE_PX = 10.0
GOAL_LABEL_GAP_PX = 3.0
# The chart is drawn width="stretch", so lay out for the NARROWEST width we promise to look
# right at -- the sidebar-open case, the same 820px floor the week calendar settled on for the
# identical reason (2026-12-11). Laying out for a wider chart would let labels overlap the
# moment the sidebar is opened, which is exactly the bug reported here.
GOAL_MIN_CHART_PX = 820
GOAL_CHART_HEIGHT_PX = 650
GOAL_MARGIN_L, GOAL_MARGIN_R, GOAL_MARGIN_T, GOAL_MARGIN_B = 70, 150, 100, 60
# Colours go by project count, biggest group first. To pin one group to a fixed colour that no
# other group can be given, map its name to a TL_PALETTE slot, e.g. {"Proteomics": 5}.
GOAL_PINNED_COLOR_SLOTS = {}
# Legend order is the sheet's order of first appearance. To place one group directly above
# another, map the upper name to the lower, e.g. {"Proteomics": "Imaging"}.
GOAL_LEGEND_ABOVE = {}
GOAL_LEGEND_WRAP = 18  # characters per line in the colour legend
# Tighter for the key, whose phrases are long, so it stays about as narrow as the list above it.
GOAL_KEY_WRAP = 13

# Only the four positions that keep the label squared up with its bubble. The diagonal
# sectors ("top right" and friends) are deliberately NOT offered: Plotly anchors a diagonal
# label by its corner, so a multi-line one fans out at an angle and reads worse than either
# of the two squared-up positions next to it.
_GOAL_LABEL_CANDIDATES = ("top center", "bottom center", "middle right", "middle left")


def _label_box(pos, cx, cy, rx, ry, w, h):
    """Bounding box (x0, x1, y0, y1) in DATA units of a label drawn at `pos` against a bubble
    centred (cx, cy) with radii (rx, ry), the label itself being w x h."""
    if pos == "top center":
        return cx - w / 2, cx + w / 2, cy + ry, cy + ry + h
    if pos == "bottom center":
        return cx - w / 2, cx + w / 2, cy - ry - h, cy - ry
    if pos == "middle right":
        return cx + rx, cx + rx + w, cy - h / 2, cy + h / 2
    return cx - rx - w, cx - rx, cy - h / 2, cy + h / 2  # middle left


def _box_overlap(a, b):
    """Area the two boxes share, 0 when they don't touch."""
    ax0, ax1, ay0, ay1 = a
    bx0, bx1, by0, by1 = b
    return (max(0.0, min(ax1, bx1) - max(ax0, bx0))
            * max(0.0, min(ay1, by1) - max(ay0, by0)))


def _outside_area(box, lo, hi):
    """How much of `box` falls outside the square plot area -- the term that keeps a label
    from running off the edge (or under the legend) regardless of where its bubble sits."""
    x0, x1, y0, y1 = box
    inside = _box_overlap(box, (lo, hi, lo, hi))
    return max(0.0, (x1 - x0) * (y1 - y0) - inside)


def _place_bubble_labels(points, obstacles, lo, hi):
    """Choose a textposition for every bubble label, by solving rather than by rule.

    `points` is a list of dicts carrying x, y, rx, ry (bubble radius, data units) and w, h
    (the label's own drawn size, data units). Each label is scored at all four candidate
    positions against: every OTHER bubble, every label already placed, the quadrant corner
    annotations (`obstacles`), and the plot edges -- the lowest total overlap wins, with a
    tiny tie-break that prefers the earlier candidate so an uncrowded chart still reads as
    the familiar "name above the bubble".

    This is the whole point of doing it here rather than with a positional rule: add a
    project, change a rating, rename something longer, and the layout re-solves itself. A
    rule like "left half labels right, right half labels left" is fixed to where today's
    bubbles happen to sit and silently re-breaks the moment they move.

    Bubbles are placed largest-first so the most prominent ones get the uncontested spots,
    and ties fall back to input order, which keeps the result stable between renders.
    """
    placed = []
    positions = [None] * len(points)
    order = sorted(range(len(points)),
                   key=lambda i: (-points[i]["rx"] * points[i]["ry"], i))
    for i in order:
        p = points[i]
        area = max(p["w"] * p["h"], 1e-9)
        best, best_score = _GOAL_LABEL_CANDIDATES[0], None
        for rank, pos in enumerate(_GOAL_LABEL_CANDIDATES):
            box = _label_box(pos, p["x"], p["y"], p["rx"], p["ry"], p["w"], p["h"])
            # Running off the plot is weighted hardest: a clipped label loses information
            # outright, where an overlap is merely ugly.
            score = 3.0 * _outside_area(box, lo, hi) / area
            for j, q in enumerate(points):
                if j != i:
                    score += _box_overlap(box, (q["x"] - q["rx"], q["x"] + q["rx"],
                                                q["y"] - q["ry"], q["y"] + q["ry"])) / area
            for other in placed:
                score += _box_overlap(box, other) / area
            for obs in obstacles:
                score += _box_overlap(box, obs) / area
            score += 0.001 * rank
            if best_score is None or score < best_score:
                best, best_score = pos, score
        positions[i] = best
        placed.append(_label_box(best, p["x"], p["y"], p["rx"], p["ry"], p["w"], p["h"]))
    return positions

# (label, what it means, low/high half on x, low/high half on y, tint hue)
GOAL_QUADRANTS = [
    ("Quick wins", "little effort, big payoff — do these first",
     "low", "high", "#0ca30c"),
    ("Big bets", "heavy effort, big payoff — worth it, but plan and resource them",
     "high", "high", "#1a6090"),
    ("Fill-ins", "little effort, small payoff — slot them around the real work",
     "low", "low", "#898781"),
    ("Reconsider", "heavy effort, small payoff — shrink the scope, rethink or drop",
     "high", "low", "#c9701e"),
]


def goal_quadrant(development, impact):
    """Which of GOAL_QUADRANTS a project's (Development, Impact) rating falls in."""
    halves = ("high" if development > GOAL_SPLIT else "low",
              "high" if impact > GOAL_SPLIT else "low")
    for label, _meaning, qx, qy, _tint in GOAL_QUADRANTS:
        if (qx, qy) == halves:
            return label
    return ""


def fig_goals_at_a_glance(goals_df, color_by="Type"):
    """Finished projects (a date in the ratings sheet's Completed column) keep their group
    color but wear a green ring and a white check inside the bubble, so "what's done" reads
    at a glance without adding a second color scale on top of the group one.

    `color_by` picks which column groups/colours the bubbles -- "Type" (default, takes
    priority over Field) or "Field".
    Computed here, not precomputed by kd.load_goals(), since it's a chart-only choice: one
    colour per DISTINCT value exactly as typed (e.g. "Multi-Omics" and "MultiOmics" are
    different tags on purpose, never merged on a guessed spelling match), a blank value
    getting its own grey "(no {col} set)" group rather than folding into a real one.

    Collaboration level (kd.GAIN_COLLAB_COL -- how the work was split WITHIN THE ADA TEAM,
    your own share vs. an ADA teammate's, not about an external facility or collaborator;
    from the gains store's Overview sheet, joined in by the CALLER as `goals_df["_collab_level"]`
    -- this function stays a pure rendering layer and never reads gains.xlsx itself) now draws
    as a 3-tier opacity GRADIENT, not a two-tier on/off: blank (the default, "mostly mine")
    draws at full opacity, "Collaborative" at a half-light middle tier, and "Minor contribution
    from me" (your own involvement was short, an ADA teammate did most of this) at the
    lightest tier -- the bubble recedes a little more at each step away from being a fully
    owner-built result. `_collab_level` is optional -- a caller that hasn't joined it in (e.g.
    export_snapshot.py's own call) gets every bubble at full opacity, same as before this
    encoding existed."""
    finished = (goals_df["_finished"] if "_finished" in goals_df.columns
                else pd.Series(False, index=goals_df.index))
    collab_level = (goals_df["_collab_level"] if "_collab_level" in goals_df.columns
                    else pd.Series("", index=goals_df.index))
    FULL_OPACITY, COLLABORATIVE_OPACITY, MINOR_CONTRIBUTION_OPACITY = 0.8, 0.55, 0.35
    _COLLAB_OPACITY = {
        "Collaborative": COLLABORATIVE_OPACITY,
        "Minor contribution from me": MINOR_CONTRIBUTION_OPACITY,
    }
    bubble_opacity = pd.Series(
        [_COLLAB_OPACITY.get(c, FULL_OPACITY) for c in collab_level],
        index=goals_df.index,
    )

    palette = TL_PALETTE_DARK if _DARK else TL_PALETTE
    raw_groups = goals_df[color_by].astype(str).str.strip()
    blank = raw_groups == ""
    counts = raw_groups[~blank].value_counts()
    group_order = sorted(counts.index, key=lambda v: -counts[v])
    free_slots = [i for i in range(len(palette)) if i not in GOAL_PINNED_COLOR_SLOTS.values()]
    unpinned = [v for v in group_order if v not in GOAL_PINNED_COLOR_SLOTS]
    colors = {v: palette[free_slots[i % len(free_slots)]] for i, v in enumerate(unpinned)}
    colors.update({v: palette[slot] for v, slot in GOAL_PINNED_COLOR_SLOTS.items()})
    no_value_label = f"(no {color_by.lower()} set)"
    group_labels = pd.Series(
        [no_value_label if b else v for b, v in zip(blank, raw_groups)], index=goals_df.index,
    )
    group_colors = pd.Series(
        ["#8A979C" if b else colors[v] for b, v in zip(blank, raw_groups)], index=goals_df.index,
    )

    def _finished_note(r):
        if not r.get("_finished"):
            return ""
        when = r.get("_completed")
        return "<br><b>✓ Finished</b>" + (f" {when.strftime('%d %b %Y')}" if when else "")

    hover_text = goals_df.apply(
        lambda r: (
            f"<b>{r['Project']}</b><br>{r['Goal']}<br>"
            f"Development {r['Development']:.0f}★ · Impact {r['Impact']:.0f}★ · "
            f"Maintenance {r['Maintenance']:.0f}★ · Visibility {r['Visibility']:.0f}★<br>"
            f"<i>{goal_quadrant(r['Development'], r['Impact'])}</i>"
            + _finished_note(r)
            + (f"<br><br>{_hover_description(r['Description'])}" if pd.notna(r.get("Description")) and r["Description"] else "")
            + (f"<br>{_hover_note('+', r['Advantages'], TL_GOOD)}" if pd.notna(r.get("Advantages")) and r["Advantages"] else "")
            + (f"<br>{_hover_note('-', r['Limitations'], TL_CRITICAL)}" if pd.notna(r.get("Limitations")) and r["Limitations"] else "")
            + (f"<br>{_hover_note('→', r['Future gain'], RECEIVED_COLOR)}" if pd.notna(r.get("Future gain")) and r["Future gain"] else "")
        ), axis=1,
    )
    fig = go.Figure()

    # Quadrant washes: very low alpha so they read as a background, never competing with
    # the coloured bubbles. Labels wear muted ink rather than the tint hue, which would
    # be unreadable against one of the two surfaces.
    axis_lo, axis_hi = 0, 6
    # Data units <-> pixels, for the label solver below. Derived from the PLOT area (the
    # declared size minus its own margins), never the full figure -- getting exactly this
    # wrong by the margin height is what made every calendar label threshold 31% too
    # permissive on 2026-12-10, so it is spelled out rather than approximated.
    _px_per_x = (GOAL_MIN_CHART_PX - GOAL_MARGIN_L - GOAL_MARGIN_R) / (axis_hi - axis_lo)
    _px_per_y = (GOAL_CHART_HEIGHT_PX - GOAL_MARGIN_T - GOAL_MARGIN_B) / (axis_hi - axis_lo)
    tint_alpha = 0.13 if _DARK else 0.10
    quadrant_boxes = []
    for label, _meaning, qx, qy, tint in GOAL_QUADRANTS:
        x0, x1 = (axis_lo, GOAL_SPLIT) if qx == "low" else (GOAL_SPLIT, axis_hi)
        y0, y1 = (axis_lo, GOAL_SPLIT) if qy == "low" else (GOAL_SPLIT, axis_hi)
        fig.add_shape(type="rect", x0=x0, x1=x1, y0=y0, y1=y1, layer="below",
                      fillcolor=_rgba(tint, tint_alpha), line_width=0)
        ann_x = (x0 + 0.12) if qx == "low" else (x1 - 0.12)
        ann_y = (y1 - 0.12) if qy == "high" else (y0 + 0.12)
        fig.add_annotation(
            x=ann_x, y=ann_y,
            xanchor="left" if qx == "low" else "right",
            yanchor="top" if qy == "high" else "bottom",
            text=f"<b>{label.upper()}</b>", showarrow=False,
            font=dict(color=MUTED, size=11),
        )
        # Same corner label, as a box the label solver has to avoid -- otherwise a bubble in
        # a corner quietly parks its name on top of "BIG BETS". Bold 11px is wider per
        # character than the 9px bubble labels, hence the 1.45 factor on the measured width.
        ann_w = len(label) * GOAL_LABEL_CHAR_PX * 1.45 / _px_per_x
        ann_h = GOAL_LABEL_FIRST_LINE_PX * 1.2 / _px_per_y
        ax0, ax1 = (ann_x, ann_x + ann_w) if qx == "low" else (ann_x - ann_w, ann_x)
        ay0, ay1 = (ann_y - ann_h, ann_y) if qy == "high" else (ann_y, ann_y + ann_h)
        quadrant_boxes.append((ax0, ax1, ay0, ay1))
    for axis in ("x", "y"):
        fig.add_shape(
            type="line", layer="below", line=dict(color=TL_BASELINE, width=1, dash="dot"),
            **(dict(x0=GOAL_SPLIT, x1=GOAL_SPLIT, y0=axis_lo, y1=axis_hi) if axis == "x"
               else dict(x0=axis_lo, x1=axis_hi, y0=GOAL_SPLIT, y1=GOAL_SPLIT)),
        )

    max_visibility = goals_df["Visibility"].max()

    # Wrap every name, work out how big it actually draws, then solve all the placements at
    # once -- across the WHOLE frame, before the per-group trace loop below, since a label's
    # neighbours are whatever bubble is next to it on screen and have nothing to do with
    # which colour group it happens to belong to.
    wrapped = pd.Series([_wrap_label(p, width=GOAL_LABEL_WRAP) for p in goals_df["Project"]],
                        index=goals_df.index)
    label_points = []
    for ident in goals_df.index:
        lines = wrapped.loc[ident].split("<br>")
        # Plotly's own area sizing, the same formula the ✓ glyph below is sized from.
        diameter = max(8.0, 55.0 * math.sqrt(goals_df.loc[ident, "Visibility"]
                                             / (2.0 * max_visibility)))
        label_points.append(dict(
            x=goals_df.loc[ident, "_x"], y=goals_df.loc[ident, "_y"],
            rx=(diameter / 2 + GOAL_LABEL_GAP_PX) / _px_per_x,
            ry=(diameter / 2 + GOAL_LABEL_GAP_PX) / _px_per_y,
            w=max(len(ln) for ln in lines) * GOAL_LABEL_CHAR_PX / _px_per_x,
            h=(GOAL_LABEL_FIRST_LINE_PX + (len(lines) - 1) * GOAL_LABEL_LINE_PX) / _px_per_y,
        ))
    textpos = pd.Series(
        _place_bubble_labels(label_points, quadrant_boxes, axis_lo, axis_hi),
        index=goals_df.index,
    )

    # The colour legend is drawn by these empty traces, not by the bubbles: Plotly copies a
    # legend swatch from its trace's first point, so a finished or faded first bubble gave the
    # whole group a green ring or a washed-out colour.
    legend_order = list(group_labels.unique())
    for upper, lower in GOAL_LEGEND_ABOVE.items():
        if upper in legend_order and lower in legend_order:
            legend_order.remove(upper)
            legend_order.insert(legend_order.index(lower), upper)
    for label in legend_order:
        fig.add_trace(go.Scatter(
            x=[None], y=[None], mode="markers", legendgroup=label,
            name=_wrap_label(label, width=GOAL_LEGEND_WRAP),
            marker=dict(size=13, color=group_colors[group_labels == label].iloc[0],
                        opacity=FULL_OPACITY),
            hoverinfo="skip",
        ))

    for label in group_labels.unique():
        sub = goals_df[group_labels == label]
        sub_finished = finished.loc[sub.index]
        fig.add_trace(go.Scatter(
            x=sub["_x"], y=sub["_y"], mode="markers+text",
            marker=dict(size=sub["Visibility"], sizemode="area",
                        sizeref=2.0 * max_visibility / (55.0 ** 2), sizemin=8,
                        color=group_colors.loc[sub.index].iloc[0],
                        opacity=list(bubble_opacity.loc[sub.index]),
                        line=dict(color=[TL_GOOD if f else "white" for f in sub_finished],
                                  width=[2.5 if f else 1.5 for f in sub_finished])),
            text=wrapped.loc[sub.index], textposition=textpos.loc[sub.index],
            textfont=dict(size=9, color=INK),
            hovertext=hover_text.loc[sub.index], hoverinfo="text",
            customdata=[[p] for p in sub["Project"]], name=label, legendgroup=label,
            showlegend=False,
        ))

    # The check rides in its own text trace on top of the bubbles (a marker can't carry a
    # glyph), sized off each bubble's own diameter so it still fits a 1-star-visibility dot.
    # One trace per colour group, in that group's legendgroup, so hiding a group takes its
    # checks with it. A second loop, so every check still draws above every bubble.
    for label in group_labels.unique():
        done = goals_df[(group_labels == label) & finished]
        if not len(done):
            continue
        # Plotly's own area sizing: with sizeref = 2*max/(55**2) a bubble's drawn diameter
        # is 55*sqrt(v / (2*max)) px, floored at sizemin=8.
        glyph_sizes = [
            min(15.0, max(8.0, 0.62 * max(8.0, 55.0 * math.sqrt(v / (2.0 * max_visibility)))))
            for v in done["Visibility"]
        ]
        fig.add_trace(go.Scatter(
            x=done["_x"], y=done["_y"], mode="text", text=["✓"] * len(done),
            textposition="middle center",
            textfont=dict(size=glyph_sizes, color="white", family=FONT_FAMILY),
            hovertext=hover_text.loc[done.index], hoverinfo="text",
            customdata=[[p] for p in done["Project"]], legendgroup=label, showlegend=False,
        ))
    # The key: what the ring and the fading mean. These are empty traces that explain an
    # encoding and filter nothing, so they live in a second, boxed legend (legend2) that
    # ignores clicks, apart from the colour legend, whose entries do filter.
    if finished.any():
        # An empty bubble wearing the same green ring, so the chart explains its own mark
        # instead of needing a caption to.
        fig.add_trace(go.Scatter(
            x=[None], y=[None], mode="markers", name="✓ Finished", legend="legend2",
            marker=dict(size=13, color="rgba(0,0,0,0)", line=dict(color=TL_GOOD, width=2.5)),
            hoverinfo="skip",
        ))
    # Opacity-encoding key entries -- one per grade that actually draws faded, each only
    # when at least one bubble carries it, same "never advertise an encoding that isn't on
    # screen" rule the lineage tree's own legend groups follow. Both entries (not just the
    # lightest) exist because this is a 3-tier gradient, not an on/off flag -- without the
    # middle entry, a "Collaborative" bubble's half-light opacity would have nothing
    # explaining why it looks different from a full-opacity one.
    if (collab_level == "Collaborative").any():
        fig.add_trace(go.Scatter(
            x=[None], y=[None], mode="markers", name=_wrap_label("Collaborative (half-light)", width=GOAL_KEY_WRAP),
            legend="legend2",
            marker=dict(size=13, color=MUTED, opacity=COLLABORATIVE_OPACITY),
            hoverinfo="skip",
        ))
    if (collab_level == "Minor contribution from me").any():
        fig.add_trace(go.Scatter(
            x=[None], y=[None], mode="markers", name=_wrap_label("Minor contribution from me (lightest)", width=GOAL_KEY_WRAP),
            legend="legend2",
            marker=dict(size=13, color=MUTED, opacity=MINOR_CONTRIBUTION_OPACITY),
            hoverinfo="skip",
        ))
    fig.update_xaxes(title_text="Development effort (stars)", range=[axis_lo, axis_hi], dtick=1,
                      showgrid=True, gridcolor=GRID)
    fig.update_yaxes(title_text="Impact (stars)", range=[axis_lo, axis_hi], dtick=1,
                      showgrid=True, gridcolor=GRID)
    layout = base_layout("Goals at a glance", width=950, height=GOAL_CHART_HEIGHT_PX)
    layout["title"]["text"] = (
        "Goals at a glance<br>"
        f"<span style='font-size:11px;color:{MUTED}'>Quadrants split low (1-2★) from high "
        "(3-5★) effort and impact · bubble size = visibility · lighter = less of it was me "
        "within ADA · projects sharing a rating are spread apart slightly</span>"
    )
    # Vertical, beside the plot area -- not a horizontal legend at paper y>1, which plants it
    # in the header row right next to the two-line title/subtitle above. Same fix already
    # applied to fig_reuse_both_directions/fig_audience_outputs (2026-12-07/08):
    # that header-row spot visibly collides with the subtitle. itemsizing="constant" draws every
    # swatch at Plotly's one fixed size, whatever marker size its (empty) legend trace carries.
    # Both legends spell their fonts out: Streamlit's theme styles `legend` but not `legend2`,
    # which otherwise draws the key larger than the list above it.
    key_font = dict(size=12)
    key_title_font = dict(size=12, color=MUTED)
    fig.update_layout(
        **layout,
        # tracegroupgap=0: legendgroup (for the checks) would otherwise space the entries out.
        legend=dict(title=dict(text=color_by, font=key_title_font), font=key_font,
                    itemsizing="constant", tracegroupgap=0,
                    x=1.02, y=1, xanchor="left", yanchor="top"),
        # Bottom of the same margin, so it can't be read as more of the list above.
        legend2=dict(title=dict(text="Key", font=key_title_font), font=key_font, itemsizing="constant",
                     itemclick=False, itemdoubleclick=False,
                     bordercolor=TL_BASELINE, borderwidth=1,
                     x=1.02, y=0, xanchor="left", yanchor="bottom"),
        margin=dict(l=GOAL_MARGIN_L, r=GOAL_MARGIN_R, t=GOAL_MARGIN_T, b=GOAL_MARGIN_B),
    )
    return fig


# --- Lead time ------------------------------------------------------------------------------

MIN_BAR_SPAN = 0.012  # shortest drawn bar, as a fraction of the date range on screen


def fig_lead_time_stages(lead_df, title="Project turnaround", pause_notes=None, period_start=None,
                         contact_log=None):
    """One row per project on a date axis, split into two stages: waiting (first contact ->
    work started) and working, the latter drawn as the *formal/Timesheet* record -- Begining ->
    Closing Day, or -> today while not yet administratively closed (`bar_end`/`admin_done`
    from kd.lead_time_table) -- since that's the record kept by others, not derived from the
    personal time log. With only a handful of projects a distribution would be meaningless,
    so this shows every project individually -- and it still reads at 20+ rows. Rows flagged
    as bad-date by lead_time_table are excluded (the caller reports them).
    When the rows carry time-log `gaps` (see kd.lead_time_table), each pause is drawn week by
    week over the working bar -- a 2+-week pause isn't one segment but one per week, each
    with its own note and forgiveness, since kd.lead_time_table splits every gap that way
    (gap_weeks) before looking up `pause_notes`
    ({project: {week-start ISO: {"note", "forgive_working", "forgive_total"}}}). That's how a
    stopped-and-restarted project doesn't read as continuous work, and how one week of a
    multi-week pause can be forgiven while another isn't. Every week's tooltip always carries
    two lines regardless of state: the reason (or "No reason given yet" when none was
    entered) and the forgiveness status ("Not forgiven -- still counts in both medians", or
    which median(s) it's excused from) -- so hovering never comes up blank just because a
    pause hasn't been annotated or forgiven. A week ticked forgiven from either median is its
    own legend entry ("Paused (forgiven)") and draws hatched -- but the same solid gray fill
    as a plain pause, not faded toward white the way Internal mutes its (much more saturated)
    color, since lead_time_summary excuses its days from whichever median(s) it was forgiven
    for the same way. The hovertext names which one(s), since a week can now be forgiven from
    Typical time to deliver (effective working time), Typical total turnaround to user, both,
    or neither.
    The two *real* dates -- as opposed to the bar's formal ones -- draw as diamonds on the
    row: a solid black diamond at `real_start` (first week with logged hours: when work
    *really* began, before or after the tracker's Begining), and a hollow black diamond at
    `report` (Final Report Sent: when the deliverable *really* went out, before or after
    Closing Day). Hollow vs. solid marks end vs. start; both stay black since both are the
    same kind of thing -- the real-world date -- next to the bar's formal one.
    Internal projects draw faded + hatched across both stages -- the same visual language
    as an inherited wait, in blue rather than orange -- because lead_time_summary leaves
    them out of the medians.
    `contact_log` (from kd.load_contact_log: {project: [{"date", "note"}, ...]}) draws one
    gold dot per logged "update sent to the user" -- independent of hours logged, since a
    status email leaves no trace in the time log. A long gap between the last dot and the
    "today" line reads as overdue for a follow-up; the hovertext gives the note and how many
    days since that update and since the one before it.
    Every hovertext also carries the project's `description` (Short Description), when set.
    A span too short to see at this zoom is widened to MIN_BAR_SPAN (tooltips keep the real
    figure), so a project delivered in a day still shows up instead of vanishing.
    Rows are ordered by Register Project, earliest first. `period_start` (the reporting
    year's own 1 January boundary), when given and inside the drawn span, gets a dotted vline
    alongside the dashed "today" one."""
    fig = go.Figure()
    clean = lead_df[lead_df["flag"] == ""] if len(lead_df) else lead_df
    if not len(clean):
        _empty(fig, "No projects with usable dates yet")
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
        fig.update_layout(**base_layout(title, width=950, height=240))
        return fig

    # Earliest Register Project first (first_contact as a tiebreaker when two projects
    # registered the same day) -- so the chart reads chronologically top-to-bottom rather
    # than by whichever project happened to make first contact earliest.
    clean = clean.sort_values(["register", "first_contact"], ascending=True).copy()
    ms = 86_400_000  # one day

    # The chart's right edge: normally the latest bar_end (the formal bar), but the `report`
    # diamond can sit past that when a report trailed Closing Day -- an anomaly, but the
    # axis still has to stretch to it, or the marker draws off the visible range.
    right_edge = clean["bar_end"].max() if "bar_end" in clean.columns else clean["work_end"].max()
    if "report" in clean.columns and clean["report"].notna().any():
        right_edge = max(right_edge, clean["report"].max())
    if contact_log:
        contact_dates = [pd.Timestamp(e["date"]) for t in clean["Project tag"]
                         for e in (contact_log.get(t) or [])]
        if contact_dates:
            right_edge = max(right_edge, max(contact_dates))

    # Shortest bar the eye can still catch, in days -- taken as a fraction of the range the
    # chart actually covers rather than a fixed number of days, so it stays about the same
    # number of pixels whether what's on screen spans a year or a month.
    span = max(1, (right_edge - clean["first_contact"].min()).days)
    min_days = max(1.0, span * MIN_BAR_SPAN)
    today = pd.Timestamp.now().normalize()

    def widths(days, keep_zero=True):
        """Bar lengths in ms: the real days, widened to `min_days` where the bar would be
        too thin to see. `keep_zero=True` leaves a genuine zero-day span at zero -- drawing
        a several-day wait where there was none would read as a delay that never happened;
        the working stage passes False, since a project delivered the same day it started
        did do the work and should still get a mark. Tooltips always show the real days."""
        return [0 if (keep_zero and d <= 0) else max(d, min_days) * ms for d in days]

    def flag_col(name):
        return (clean[name].fillna(False).astype(bool) if name in clean.columns
                else pd.Series(False, index=clean.index))

    def desc_line(desc):
        """'<br>Short description' when there is one, else '' -- appended to every hover
        below so a row reads as a project, not just a tag."""
        return f"<br>{desc}" if pd.notna(desc) and str(desc).strip() else ""

    # Inherited projects get their waiting span faded + hatched: that time (first meeting /
    # registration until Begining) ran under the project's previous owner, so it shouldn't
    # read with the same visual weight as waiting that was actually ours. Internal projects
    # get the same treatment across *both* stages -- they're out of the medians entirely
    # (see kd.lead_time_summary), so the row should read as context, not as a measurement.
    clean["_inherited"], clean["_internal"] = flag_col("inherited"), flag_col("internal")
    regular = clean[~clean["_internal"]]

    def muted_marker(color):
        """Faded + hatched: present, but visibly not a measurement. `color` keys which kind
        it is -- orange for a wait that ran under a previous owner, blue for an internal
        project. The hatch, not the hue, is what says 'not counted'."""
        return dict(color=_rgba(color, 0.18), cornerradius=4,
                    line=dict(color=TL_SURFACE, width=2),
                    pattern=dict(shape="/", fgcolor=color, solidity=0.3, size=7))

    for is_inh, name in ((False, "Waiting to start"), (True, "Waiting (inherited)")):
        sub = regular[regular["_inherited"] == is_inh]
        if not len(sub):
            continue
        marker = (muted_marker(WORKLOAD_COLOR) if is_inh else
                  dict(color=WORKLOAD_COLOR, cornerradius=4, line=dict(color=TL_SURFACE, width=2)))
        fig.add_trace(go.Bar(
            y=[_wrap_label(t, 20) for t in sub["Project tag"]],
            base=sub["first_contact"], x=widths(sub["waiting_days"]),
            orientation="h", name=name, marker=marker,
            hovertext=[f"<b>{t}</b>{desc_line(desc)}<br>Waiting {d} day{'' if d == 1 else 's'}<br>"
                       f"{f.strftime('%d %b %Y')} → {s.strftime('%d %b %Y')}"
                       + ("<br><i>Inherited project — this span ran under its previous owner</i>"
                          if is_inh else "")
                       for t, desc, d, f, s in zip(sub["Project tag"], sub["description"], sub["waiting_days"],
                                                    sub["first_contact"], sub["start"])],
            hoverinfo="text",
        ))

    bar_days = (clean["bar_end"] - clean["start"]).dt.days
    for done, name, color in ((True, "Working (closed)", FINISHED_COLOR),
                              (False, "Working (open)", RECEIVED_COLOR)):
        sub = regular[regular["admin_done"] == done]
        if not len(sub):
            continue
        sub_days = bar_days.loc[sub.index]
        fig.add_trace(go.Bar(
            y=[_wrap_label(t, 20) for t in sub["Project tag"]],
            base=sub["start"], x=widths(sub_days, keep_zero=False),
            orientation="h", name=name,
            marker=dict(color=color, cornerradius=4, line=dict(color=TL_SURFACE, width=2)),
            hovertext=[f"<b>{t}</b>{desc_line(desc)}<br>{'Closed in' if done else 'Open for'} "
                       f"{d} day{'' if d == 1 else 's'} (Begining → Closing Day)<br>"
                       f"{s.strftime('%d %b %Y')} → {e.strftime('%d %b %Y')}"
                       + ("" if done else (" (today)" if e == today else " (end of period)"))
                       for t, desc, d, s, e in zip(sub["Project tag"], sub["description"], sub_days,
                                                    sub["start"], sub["bar_end"])],
            hoverinfo="text",
        ))

    # Internal projects: one muted style over the whole row, one legend entry. The working
    # trace carries the legend, because a zero-day wait draws nothing to hang it on.
    internal = clean[clean["_internal"]]
    if len(internal):
        internal_bar_days = bar_days.loc[internal.index]
        for stage, base, days, end, keep_zero, legend in (
            ("Waiting", internal["first_contact"], internal["waiting_days"],
             internal["start"], True, False),
            ("Working", internal["start"], internal_bar_days,
             internal["bar_end"], False, True),
        ):
            fig.add_trace(go.Bar(
                y=[_wrap_label(t, 20) for t in internal["Project tag"]],
                base=base, x=widths(days, keep_zero=keep_zero), orientation="h",
                name="Internal project (not in the medians)", legendgroup="internal",
                showlegend=legend, marker=muted_marker(RECEIVED_COLOR),
                hovertext=[f"<b>{t}</b>{desc_line(desc)}<br>{stage} {d} day{'' if d == 1 else 's'}<br>"
                           f"{b.strftime('%d %b %Y')} → {e.strftime('%d %b %Y')}"
                           "<br><i>Internal project — no external user waiting on it, so "
                           "it stays out of the turnaround medians</i>"
                           for t, desc, d, b, e in zip(internal["Project tag"], internal["description"],
                                                        days, base, end)],
                hoverinfo="text",
            ))

    if "gaps" in clean.columns:
        # Drawn week by week, not one segment per whole pause: kd.lead_time_table splits
        # every gap into its individual weeks (gap_weeks) and looks up each week's own
        # note/forgive_working/forgive_total, so a 2-week pause can have one week forgiven
        # and the other not -- each draws its own hatched-or-solid segment and hovers with
        # its own text. A forgiven week draws hatched -- but the same solid gray fill as a
        # plain pause, not faded toward white the way Internal/Inherited mute their (much
        # more saturated) colors: TL_BASELINE is already a pale, understated gray, so fading
        # it further the same way would read as "this bar vanished," not "this bar is
        # excused." The hatch lines alone are the signal here. Every tooltip always carries
        # a reason line and a forgiveness line, even when neither applies, so hovering never
        # comes up blank.
        #
        # One go.Bar trace PER WEEK, not one trace per forgiveness-state holding every week:
        # a multi-week pause puts the same project on several rows of one trace, and
        # Plotly's hover lookup -- keyed to the nearest point on a categorical axis -- only
        # ever resolved to the first point at a repeated category, leaving every later week
        # silently unhoverable no matter the barmode/hovermode. A trace can't collide with
        # itself this way when it holds exactly one point, so each week gets its own trace;
        # `legendgroup` plus `showlegend` on only the first keeps the legend down to the
        # usual two entries ("Paused" / "Paused (forgiven)"), and clicking either still
        # toggles every week in that group at once.
        legend_shown = {False: False, True: False}
        # ...and even then the pause bar still loses the *tooltip* to the working bar it sits
        # on: Plotly scores a bar hover by how near the cursor is to that bar's END, so a
        # week-wide pause only wins where its own end is nearer than the working bar's --
        # which is why the reason only ever showed on whichever pause sat closest to the end
        # of its project's bar, and never on the last one. `pause_hover` collects an
        # invisible scatter point per day of every paused week; a scatter hover is scored by
        # plain pixel distance to the point, so the week actually under the cursor always
        # wins, anywhere across it. It carries the same text the bar does.
        pause_hover = {"x": [], "y": [], "text": []}
        for _, r in clean.iterrows():
            for g in (r["gaps"] or []):
                weeks_detail = g.get("weeks_detail") or [g]
                multi = len(weeks_detail) > 1
                for i, w in enumerate(weeks_detail, start=1):
                    forgiven = bool(w.get("forgiven"))
                    fw, ft = bool(w.get("forgiven_working")), bool(w.get("forgiven_total"))
                    excused = (", ".join(filter(None, [
                                   "effective working time" if fw else "",
                                   "total turnaround to user" if ft else "",
                               ])))
                    note = w.get("note") or (pause_notes or {}).get(r["Project tag"], {}).get(
                        w["start"].date().isoformat(), {}).get("note", "")
                    forgive_line = (f"Forgiven from: {excused}" if forgiven
                                     else "Not forgiven — still counts in both medians")
                    span_line = (f"Week {i} of {len(weeks_detail)} in a {g['weeks']}-week pause"
                                 if multi else
                                 f"Paused {g['weeks']} week{'' if g['weeks'] == 1 else 's'}")
                    week_days = (w["end"] - w["start"]).days + 1
                    text = (f"<b>{r['Project tag']}</b>{desc_line(r.get('description'))}<br>"
                            f"{span_line} — no hours logged<br>"
                            f"{w['start'].strftime('%d %b %Y')} → {w['end'].strftime('%d %b %Y')}<br>"
                            f"<i>{note if note else 'No reason given yet'}</i><br>"
                            f"<i>{forgive_line}</i>")
                    name = "Paused (forgiven)" if forgiven else "Paused"
                    fig.add_trace(go.Bar(
                        y=[_wrap_label(r["Project tag"], 20)], base=[w["start"]],
                        x=[week_days * ms], orientation="h", name=name, legendgroup=name,
                        showlegend=not legend_shown[forgiven],
                        marker=dict(color=TL_BASELINE, cornerradius=4,
                                    line=dict(color=TL_SURFACE, width=2),
                                    pattern=dict(shape="/" if forgiven else "", fgcolor=TL_INK_MUTED,
                                                solidity=0.35, size=7)),
                        hovertext=[text], hoverinfo="text",
                    ))
                    legend_shown[forgiven] = True
                    for d in range(week_days):
                        pause_hover["x"].append(w["start"] + pd.Timedelta(d, "D") + pd.Timedelta(12, "h"))
                        pause_hover["y"].append(_wrap_label(r["Project tag"], 20))
                        pause_hover["text"].append(text)

        if pause_hover["x"]:
            fig.add_trace(go.Scatter(
                x=pause_hover["x"], y=pause_hover["y"], mode="markers", showlegend=False,
                marker=dict(size=1, color="rgba(0,0,0,0)"),
                hovertext=pause_hover["text"], hoverinfo="text",
            ))

    if "real_start" in clean.columns:
        sub = clean[clean["real_start"].notna()]
        if len(sub):
            pre_log_col = sub["pre_log"] if "pre_log" in sub.columns else pd.Series(False, index=sub.index)
            deltas = [(rs - s).days for rs, s in zip(sub["real_start"], sub["start"])]
            hovertext = []
            for t, rs, d, pl in zip(sub["Project tag"], sub["real_start"], deltas, pre_log_col):
                if pl:
                    # No log evidence reaches this far back -- real_start is the tracker's
                    # own Begining, a known date rather than one measured from hours logged.
                    hovertext.append(f"<b>{t}</b><br>Already underway by {rs.strftime('%d %b %Y')} "
                                      "(the tracker's Begining) -- before the time log began, "
                                      "so there's no earlier evidence to show")
                else:
                    hovertext.append(f"<b>{t}</b><br>First hours logged in the week of "
                                      f"{rs.strftime('%d %b %Y')}<br>"
                                      + ("same week as the tracker's start" if abs(d) < 7 else
                                         f"{abs(d)} days {'before' if d < 0 else 'after'} the tracker's start"))
            fig.add_trace(go.Scatter(
                x=sub["real_start"], y=[_wrap_label(t, 20) for t in sub["Project tag"]],
                mode="markers", name="Really working (time log)",
                marker=dict(symbol="diamond", size=11, color=TL_INK_PRIMARY,
                            line=dict(color=TL_SURFACE, width=1.5)),
                hovertext=hovertext,
                hoverinfo="text",
            ))

    if "report" in clean.columns:
        sub = clean[clean["report"].notna()]
        if len(sub):
            deltas = [((r - c).days if pd.notna(c) else None)
                      for r, c in zip(sub["report"], sub["closing_raw"])]
            fig.add_trace(go.Scatter(
                x=sub["report"], y=[_wrap_label(t, 20) for t in sub["Project tag"]],
                mode="markers", name="Final report sent (real)",
                marker=dict(symbol="diamond-open", size=11, color=TL_INK_PRIMARY,
                            line=dict(color=TL_INK_PRIMARY, width=2)),
                hovertext=[f"<b>{t}</b><br>Final report sent: {r.strftime('%d %b %Y')}"
                           + ("" if d is None else
                              "<br>Same day as Closing Day" if d == 0 else
                              f"<br>{abs(d)} day{'' if abs(d) == 1 else 's'} "
                              f"{'before' if d < 0 else 'after'} Closing Day")
                           for t, r, d in zip(sub["Project tag"], sub["report"], deltas)],
                hoverinfo="text",
            ))

    if contact_log:
        contact_color = TL_PALETTE_DARK[3] if _DARK else TL_PALETTE[3]
        cx, cy, ctext = [], [], []
        for t in clean["Project tag"]:
            prev = None
            for e in (contact_log.get(t) or []):
                d = pd.Timestamp(e["date"])
                days_ago = (today - d).days
                note = (e.get("note") or "").strip()
                gap_line = (f"<br>{format_days((d - prev).days)} since the previous update"
                           if prev is not None else "")
                cx.append(d)
                cy.append(_wrap_label(t, 20))
                ctext.append(f"<b>{t}</b><br>Update sent to user: {d.strftime('%d %b %Y')} "
                             f"({format_days(days_ago)} ago)"
                             + (f"<br><i>{note}</i>" if note else "")
                             + gap_line)
                prev = d
        if cx:
            fig.add_trace(go.Scatter(
                x=cx, y=cy, mode="markers", name="Update sent to user",
                marker=dict(symbol="circle", size=10, color=contact_color,
                           line=dict(color=TL_SURFACE, width=1.5)),
                hovertext=ctext, hoverinfo="text",
            ))

    # The reporting year's own start (1 January) -- only when it actually falls inside the
    # span being drawn, same reasoning as "today" below.
    if period_start is not None and clean["first_contact"].min() <= period_start <= right_edge:
        fig.add_vline(x=period_start, line=dict(color=TL_BASELINE, width=1, dash="dot"))
        fig.add_annotation(x=period_start, y=1.02, yref="paper",
                           text=period_start.strftime("%d %b"), showarrow=False,
                           font=dict(color=TL_INK_MUTED, size=11), yanchor="bottom")

    # "today" only belongs here while it falls inside the span being drawn. For a closed
    # reporting period it sits months to the right, and marking it would stretch the axis
    # out past the period just to label a date the review doesn't cover.
    if clean["first_contact"].min() <= today <= right_edge:
        fig.add_vline(x=today, line=dict(color=TL_BASELINE, width=1, dash="dash"))
        fig.add_annotation(x=today, y=1.02, yref="paper", text="today", showarrow=False,
                           font=dict(color=TL_INK_MUTED, size=11), yanchor="bottom")

    # type="date" is required, not cosmetic: the bars carry numeric day-lengths in `x` and
    # their dates in `base`, so plotly.js autotypes this axis as linear, fails to parse the
    # date bases, and draws every bar from 0. (px.timeline forces the same thing.)
    # Close the axis on the data rather than letting plotly autorange: it pads a few weeks
    # past the last bar, and for a closed reporting period (whose bars already stop at the
    # period end) that padding reads as calendar the review doesn't cover.
    left_pad = pd.Timedelta(max(2, round(span * 0.02)), "D")
    fig.update_xaxes(type="date", showgrid=True, gridcolor=TL_GRID, tickformat="%d %b",
                     range=[clean["first_contact"].min() - left_pad, right_edge])
    fig.update_yaxes(showgrid=False, tickfont=dict(size=12, color=TL_INK_SECONDARY))
    layout = base_layout(title, width=950, height=max(260, 120 + 34 * len(clean)))
    # This legend can carry up to ten entries (Waiting/Waiting (inherited)/Working
    # (closed)/Working (open)/Internal project/Paused/Paused (forgiven)/Really working/Final
    # report sent/Update sent to user), which wraps to two or three lines at this width --
    # Plotly auto-expands margin.t to fit all of them, but the title's default position is
    # anchored to the PLOT's top edge, not to the top of that grown margin, so it rode down
    # into the legend's own lines instead of clearing them. Same fix fig_week_calendar uses for
    # its title/day-header collision: pin title+subtitle to the very top of the (auto-grown)
    # margin instead, so it stays clear of the legend whatever it wraps to.
    layout["title"]["automargin"] = True
    layout["title"]["yref"] = "container"
    fig.update_layout(
        **layout,
        # "overlay", not "stack": every bar trace here sets its own explicit `base` (an
        # absolute date), so nothing actually needs Plotly's stacking math -- these bars are
        # positioned, not accumulated. "stack" matters because a multi-week pause puts
        # several bars at the *same* y-category (the same project) within one trace (the
        # "Paused"/"Paused (forgiven)" trace), and Plotly's stack bookkeeping is built around
        # one value per category per trace: with a repeated category it only keeps the first
        # occurrence hoverable, silently dropping the rest -- exactly why only the first week
        # of a multi-week pause ever showed a tooltip. "overlay" has no such per-category
        # bookkeeping, so every week's own segment stays independently hoverable.
        barmode="overlay", bargap=0.35, margin=dict(l=10, r=30, t=80, b=40),
        # y=1.12, not 1.04: at 1.04 the legend's own bottom row sat close enough to the plot's
        # top edge to read as crowding it (and the "01 Jan"/"today" labels just below, at
        # y=1.02, made that gap feel smaller still) -- this is purely the legend-to-PLOT gap,
        # separate from the title-to-legend gap the automargin/yref fix above already handles.
        legend=dict(orientation="h", yanchor="bottom", y=1.12, xanchor="right", x=1),
        hovermode="closest",
    )
    return fig


# --- Tools & AI Skills page ----------------------------------------------------------------

HOVER_NAME_LIMIT = 12  # keep a tooltip readable when a category holds many tools
HOVER_TASK_LIMIT = 10  # ditto for a project's task list in the timeline tooltip


def fig_tools_counts(series, title, color, names=None, empty_text="No tools yet",
                     noun="tool"):
    """Horizontal count-per-value bars for one dimension of the tools inventory (Type of
    tool / Use / Project Origin), or of anything else -- `noun` is what the tooltip says is
    being counted. Single series, one hue -- the title names it, counts are
    direct-labeled at the bar ends. Pass `names` (the parallel Name column) to list which
    items make up each bar in its tooltip."""
    cleaned = series.astype(str).str.strip().replace({"": "—", "nan": "—", "None": "—"})
    counts = cleaned.value_counts().sort_values(ascending=True)

    members = {}
    if names is not None:
        for category, name in zip(cleaned, names.astype(str)):
            members.setdefault(category, []).append(name.strip())

    def hover_for(category, count):
        head = f"<b>{category}</b><br>{count} {noun}{'s' if count != 1 else ''}"
        listed = members.get(category, [])
        if not listed:
            return head
        shown = listed[:HOVER_NAME_LIMIT]
        body = "<br>".join(f"• {n}" for n in shown)
        if len(listed) > len(shown):
            body += f"<br>• …and {len(listed) - len(shown)} more"
        return f"{head}<br>{body}"

    fig = go.Figure()
    if len(counts):
        fig.add_trace(go.Bar(
            x=counts.values, y=[_wrap_label(v, 22) for v in counts.index], orientation="h",
            marker=dict(color=color, cornerradius=4),
            text=counts.values, textposition="outside", textfont=dict(color=TL_INK_SECONDARY, size=12),
            hovertext=[hover_for(v, c) for v, c in counts.items()],
            hoverinfo="text",
        ))
        fig.update_xaxes(visible=False, range=[0, counts.max() * 1.25])
    else:
        _empty(fig, empty_text)
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
    fig.update_yaxes(showgrid=False, tickfont=dict(size=12, color=TL_INK_SECONDARY))
    fig.update_layout(
        **base_layout(title, width=420, height=max(240, 90 + 34 * len(counts))),
        margin=dict(l=10, r=20, t=60, b=20), bargap=0.35, showlegend=False,
    )
    return fig


def fig_all_projects_timeline(all_tasks, project_names=None,
                               title="Predicted timeline — all special projects",
                               axis_range=None, as_of=None):
    """Overview companion to fig_task_timeline: one bar per special project, spanning its
    first planned task date to its predicted completion (`kd.predicted_end` -- the same
    figure the project card itself shows), labelled with done/total TOP-LEVEL tasks. Status (complete /
    on track / overdue) is encoded as the bar's hue, colour plus the label, never colour
    alone; progress within that status is encoded separately as a solid fill over a paler
    full-width track, so two "On track" projects at 0% and 50% done no longer look identical.
    "Overdue" means past the PREDICTED END, so a project can be on track with a task that has
    slipped: each late top-level task also gets a red box on the bar over its own dates, and
    heads the hover's task list.
    Projects with no dated tasks are skipped, since there is nothing to place on a date axis.
    `as_of` (a closed year's closing date) judges "late" then instead of today."""
    today = pd.Timestamp(as_of) if as_of else pd.Timestamp.now().normalize()
    names = list(project_names) if project_names is not None else list(all_tasks)

    def month_start(ts):
        return pd.Timestamp(ts.year, ts.month, 1)

    def month_end(ts):
        return month_start(ts) + pd.offsets.MonthEnd(1)

    def ts(value):
        parsed = pd.to_datetime(value, errors="coerce")
        return None if pd.isna(parsed) else parsed

    def deadline(start, due):
        # fig_task_timeline's rule, so both charts call the same tasks late: the finish date,
        # else the start, and the later of the two when they were entered backwards.
        return max(d for d in (start, due) if d is not None)

    def late_box(start, due, bar_start, bar_end, first):
        # The task's own dates -- except the project's first task, which starts where its bar
        # does (the 1st of the month), or the rounding would leave a gap ahead of it. A single date, or a span too short to see at this scale, is
        # drawn a week wide, and kept between the bar's ends so it never covers the label.
        week = pd.Timedelta(days=7)
        if start is None:
            lo, hi = due - week, due
        elif due is None:
            lo, hi = start, start + week
        else:
            lo, hi = sorted((start, due))
            lo = min(lo, hi - week)
        if (start if start is not None else due) == first:
            lo, hi = bar_start, max(hi, bar_start + week)
        # A start date can fall on or past the bar's end, which only due dates set.
        width = min(hi - lo, bar_end - bar_start)
        lo = min(max(lo, bar_start), bar_end - width)
        return lo, lo + width

    rows = []
    for name in names:
        tasks = all_tasks.get(name, [])
        # Each dated task contributes its planned start (when it has one) and its planned
        # finish; a task with only one of the two still places the project on the axis.
        dated = [(t, ts(t.get("start")), ts(t.get("due"))) for t in tasks]
        dated = [(t, a, b) for t, a, b in dated if a is not None or b is not None]
        if not dated:
            continue
        # Where each task sits earliest: its start if planned, otherwise its finish date.
        anchors = [a if a is not None else b for _, a, b in dated]
        # Counted over TOP-LEVEL tasks only ("big tasks") -- the checklist's own hierarchy
        # already separates a project's headline items from their subtasks, and mixing
        # subtasks into this count let the header disagree with other uses of done/total
        # (the progress-fill width, the Complete/On track/Overdue status) below.
        top_level = [t for t in tasks if t.get("level", 0) == 0]
        total, done = len(top_level), sum(1 for t in top_level if t.get("done"))
        # Same figure the project card itself shows (kd.predicted_end) -- falls back to the
        # latest planned start when no task here has a due date at all (not currently live,
        # but kept so a start-only project still lands on the axis instead of disappearing).
        # predicted_end returns a plain date; this chart works in pd.Timestamp throughout.
        card_predicted = predicted_end(tasks)
        predicted = pd.Timestamp(card_predicted) if card_predicted else max(anchors)
        start = min(anchors)
        if start > predicted:
            # A task dated to finish before it starts (or every due date sitting before the
            # earliest planned start) would draw a negative-width bar -- show the span it
            # actually covers rather than silently inverting it. Same guard fig_task_timeline
            # already applies per-task.
            start, predicted = predicted, start
        status = ("Complete" if done == total else
                  "Overdue" if predicted < today else "On track")
        # (task, start, due, late), top-level only like the done/total count, late ones first
        # so the hover's HOVER_TASK_LIMIT cut can't hide them behind tasks that are fine.
        listed = sorted(
            [(t, a, b, not t.get("done") and deadline(a, b) < today)
             for t, a, b in dated if t.get("level", 0) == 0],
            key=lambda r: (not r[3], r[1] if r[1] is not None else r[2]))
        rows.append({
            "name": name,
            # Snap to whole months: a bar begins at the start of the month its first task
            # is planned to start in and runs to the end of the month it should finish in,
            # so every bar lines up with the month gridlines rather than an arbitrary day.
            "start": month_start(start), "end": month_end(predicted),
            "first": start, "predicted": predicted,
            "done": done, "total": total, "status": status,
            # Hover listing matches the header's top-level-only scope -- a dated subtask
            # (e.g. FT Motif Search's own) no longer appears here even though it still
            # contributes to the bar's date span via `anchors` above.
            "tasks": listed,
            "late": [late_box(a, b, month_start(start), month_end(predicted), min(anchors))
                     for _, a, b, late in listed if late],
        })

    fig = go.Figure()
    if not rows:
        _empty(fig, "No special project has planned task dates yet")
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
        fig.update_layout(**base_layout(title, width=950, height=240))
        return fig

    rows.sort(key=lambda r: r["end"], reverse=True)
    ms = 86_400_000
    colors = {"Complete": TL_GOOD, "On track": RECEIVED_COLOR, "Overdue": TL_CRITICAL}

    def hover_for(r):
        head = (f"<b>{r['name']}</b><br>{r['done']}/{r['total']} top-level tasks done · {r['status']}"
                f"<br>{r['start'].strftime('%b %Y')} → {r['predicted'].strftime('%b %Y')}<br>")
        lines = []
        for task, start, due, late in r["tasks"][:HOVER_TASK_LIMIT]:
            mark = "✓" if task.get("done") else "!" if late else "•"
            text = (task.get("text") or "").strip() or "(untitled task)"
            when = (f"{start.strftime('%d %b')}–{due.strftime('%d %b')}"
                    if start is not None and due is not None
                    else (start if start is not None else due).strftime("%d %b"))
            lines.append(f"{mark} {when} — {text}{' (late)' if late else ''}")
        if len(r["tasks"]) > HOVER_TASK_LIMIT:
            lines.append(f"• …and {len(r['tasks']) - HOVER_TASK_LIMIT} more")
        return head + "<br>".join(lines)

    for status, color in colors.items():
        sub = [r for r in rows if r["status"] == status]
        if not sub:
            continue
        # Track + fill: a pale full-width bar (the whole predicted span) carries the status
        # colour, the hover text and the done/total label exactly as a single bar did before;
        # a solid bar of the same hue, drawn on top and scaled to each project's own done
        # share, reads as progress within that status without adding a second colour channel.
        fig.add_trace(go.Bar(
            y=[_wrap_label(r["name"], 26) for r in sub], base=[r["start"] for r in sub],
            x=[(r["end"] - r["start"]).days * ms for r in sub], orientation="h", name=status,
            # The legend toggles by legendgroup, not by name: without this on both traces a click
            # hides the track and leaves the solid fill on screen.
            legendgroup=status,
            marker=dict(color=_rgba(color, 0.28), cornerradius=4,
                        line=dict(color=TL_SURFACE, width=2)),
            text=[f"{r['done']}/{r['total']}" for r in sub], textposition="outside",
            textfont=dict(size=11, color=TL_INK_SECONDARY), cliponaxis=False,
            hovertext=[hover_for(r) for r in sub], hoverinfo="text",
            # The page's click-to-select reads the project's real name from here (y is wrapped
            # for display). On BOTH traces: a click can land on either.
            customdata=[[r["name"]] for r in sub],
            # Plotly dims whatever isn't selected -- including this bar's own other half, which
            # would distort the progress fill. The card below is what shows the selection.
            # `selected.textfont` is not optional: without it Plotly.js throws on the selected
            # bar's label ("reading 'textfont'") and the click never reaches Streamlit.
            selected=dict(textfont=dict(color=TL_INK_SECONDARY)),
            unselected=dict(marker=dict(opacity=1), textfont=dict(color=TL_INK_SECONDARY)),
        ))
        fig.add_trace(go.Bar(
            y=[_wrap_label(r["name"], 26) for r in sub], base=[r["start"] for r in sub],
            x=[(r["end"] - r["start"]).days * ms * (r["done"] / r["total"] if r["total"] else 0)
               for r in sub],
            orientation="h", name=status, legendgroup=status, showlegend=False,
            marker=dict(color=color, cornerradius=4, line=dict(color=TL_SURFACE, width=2)),
            hoverinfo="skip", customdata=[[r["name"]] for r in sub],
            unselected=dict(marker=dict(opacity=1)),
        ))

    # Late-task boxes: one trace per status, in that status's legendgroup, so hiding the
    # status takes them with its bars. hoverinfo="skip" leaves hover and click to the bar
    # underneath, whose tooltip names the late tasks.
    for status in colors:
        boxes = [(r["name"], lo, hi) for r in rows if r["status"] == status for lo, hi in r["late"]]
        if not boxes:
            continue
        fig.add_trace(go.Bar(
            y=[_wrap_label(name, 26) for name, _, _ in boxes], base=[lo for _, lo, _ in boxes],
            x=[(hi - lo).days * ms for _, lo, hi in boxes], orientation="h",
            name="Late task", legendgroup=status, showlegend=False,
            # The white edge is what sets it apart on an Overdue bar, which is red too.
            marker=dict(color=TL_CRITICAL, cornerradius=4, line=dict(color=TL_SURFACE, width=2)),
            hoverinfo="skip", unselected=dict(marker=dict(opacity=1)),
        ))

    # The key for the red box: an empty trace in its own legend that ignores clicks, as on
    # fig_goals_at_a_glance. In the status legend, clicking it would grey it out and hide nothing.
    if any(r["late"] for r in rows):
        fig.add_trace(go.Scatter(
            x=[None], y=[None], mode="markers", name="Late task", legend="legend2",
            # The surface edge is the status swatches' own, so all of them draw the same size.
            marker=dict(symbol="square", size=12, color=TL_CRITICAL,
                        line=dict(color=TL_SURFACE, width=2)),
            hoverinfo="skip",
        ))
        # Bottom of the margin the status legend is in, so it can't be read as more of that
        # list. The font is spelled out because Streamlit's theme does not style legend2.
        fig.update_layout(legend2=dict(
            x=1.02, y=0, xanchor="left", yanchor="bottom",
            font=dict(size=12), itemsizing="constant", itemclick=False, itemdoubleclick=False,
            bordercolor=TL_BASELINE, borderwidth=1))

    fig.add_vline(x=today, line=dict(color=TL_BASELINE, width=1, dash="dash"))
    fig.add_annotation(x=today, y=1.02, yref="paper", text="closed" if as_of else "today", showarrow=False,
                        font=dict(color=TL_INK_MUTED, size=11), yanchor="bottom")

    # Whole-month axis: a gridline and a label on the 1st of each month (the label marks
    # where the month starts, not the middle of a band), spanning `axis_range` when the
    # caller pins it to a reporting year, otherwise just the months actually in play.
    axis_start, axis_end = min(r["start"] for r in rows), max(r["end"] for r in rows)
    if axis_range:
        # The reporting year pins where the axis starts and sets its minimum width, but it
        # only ever widens it: a project planned to finish in a later year has to stay on
        # the chart, so the window grows to the last planned month instead of clipping it.
        axis_start = min(axis_start, month_start(pd.Timestamp(axis_range[0])))
        axis_end = max(axis_end, month_end(pd.Timestamp(axis_range[1])))
    # One label per month only while they still fit; past ~2 years the angled "Mon YYYY"
    # labels collide, so thin them to every other / every third month. Gridlines stay
    # monthly either way, so the bars keep lining up with month boundaries.
    months = (axis_end.year - axis_start.year) * 12 + axis_end.month - axis_start.month + 1
    dtick = "M1" if months <= 26 else "M2" if months <= 48 else "M3"
    fig.update_xaxes(
        # Stops short of the plot's edge: the last bar's done/total label hangs past the axis
        # end, and the legends beside the plot would paint over it.
        domain=[0, 0.96],
        type="date",  # REQUIRED: the bars carry numeric durations in `x` (the dates live in
        # `base`), so plotly.js would autotype this axis as linear, fail to parse the date
        # bases, and draw every bar from the origin. px.timeline forces this for the same reason.
        showgrid=True, gridcolor=TL_GRID, dtick=dtick, tickformat="%b %Y",
        range=[axis_start, axis_end], ticks="outside", tickangle=-45,
        tickcolor=TL_GRID, tickfont=dict(size=10, color=TL_INK_SECONDARY),
        minor=dict(dtick="M1", showgrid=True, gridcolor=TL_GRID),
    )
    fig.update_yaxes(showgrid=False, tickfont=dict(size=12, color=TL_INK_SECONDARY))
    fig.update_layout(
        **base_layout(title, width=950, height=max(300, 150 + 36 * len(rows))),
        # "overlay", never "stack": stacking makes Plotly lay bars end-to-end from the axis
        # origin and ignore each bar's `base`, so every project started at the same x
        # instead of in its own month. It is also what lets each project's solid progress fill
        # draw on top of its own pale track.
        barmode="overlay", bargap=0.35,
        # r: the legends, beside the plot. b: the angled month labels.
        margin=dict(l=10, r=150, t=80, b=70),
        legend=dict(font=dict(size=12), itemsizing="constant",
                    x=1.02, y=1, xanchor="left", yanchor="top"),
    )
    return fig


def fig_task_timeline(tasks, project_name, as_of=None):
    """Predicted timeline for one special project, one row per dated task (soonest first).

    A task with both a planned start and a planned finish is drawn as a bar spanning them;
    one with only a single date stays a milestone dot, so a half-planned checklist still
    reads. Status is encoded as done / planned / overdue -- reserved status colors plus a
    marker symbol or a bar, never color alone -- with a dashed 'today' line. `as_of` (a closed
    year's closing date) takes today's place, and the line says "closed"."""
    today = pd.Timestamp(as_of) if as_of else pd.Timestamp.now().normalize()

    def ts(value):
        parsed = pd.to_datetime(value, errors="coerce")
        return None if pd.isna(parsed) else parsed

    rows = []
    for t in tasks:
        start, due = ts(t.get("start")), ts(t.get("due"))
        if start is None and due is None:
            continue
        # A task planned to finish before it starts would draw a negative-width bar; show it
        # as the span it actually covers rather than silently dropping or inverting it.
        if start is not None and due is not None and start > due:
            start, due = due, start
        rows.append({"text": t.get("text") or "(untitled task)", "start": start, "due": due,
                     "done": bool(t.get("done")), "done_on": ts(t.get("done_on")),
                     "anchor": start if start is not None else due})

    fig = go.Figure()
    if not rows:
        _empty(fig, "Add planned dates to tasks to see the predicted timeline")
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
        fig.update_layout(**base_layout(f"Predicted timeline — {project_name}", width=950, height=240))
        return fig

    rows.sort(key=lambda r: r["anchor"])
    seen = {}
    for r in rows:
        label = _wrap_label(r["text"], width=34)
        seen[label] = seen.get(label, 0) + 1
        r["label"] = label + "​" * (seen[label] - 1)  # duplicate task names stay on separate rows

    statuses = {
        "Done ✓": dict(color=TL_GOOD, symbol="circle"),
        "Planned": dict(color=RECEIVED_COLOR, symbol="circle-open"),
        "Overdue !": dict(color=TL_CRITICAL, symbol="diamond"),
    }

    def status_of(r):
        if r["done"]:
            return "Done ✓"
        deadline = r["due"] if r["due"] is not None else r["start"]
        return "Overdue !" if deadline < today else "Planned"

    for r in rows:
        r["status"] = status_of(r)

    ms = 86_400_000  # one day
    shown = set()  # one legend entry per status, whether it first appears as a bar or a dot

    for status, spec in statuses.items():
        group = [r for r in rows if r["status"] == status]
        spans = [r for r in group if r["start"] is not None and r["due"] is not None]
        points = [r for r in group if r not in spans]

        if spans:
            fig.add_trace(go.Bar(
                y=[r["label"] for r in spans], base=[r["start"] for r in spans],
                # +1 day so a task that starts and finishes on the same day is still a
                # visible bar rather than a zero-width sliver.
                x=[((r["due"] - r["start"]).days + 1) * ms for r in spans],
                orientation="h", name=status, legendgroup=status,
                showlegend=status not in shown,
                marker=dict(color=spec["color"], cornerradius=4,
                            line=dict(color=TL_SURFACE, width=2)),
                hovertext=[f"<b>{r['text']}</b><br>{r['start'].strftime('%d %b %Y')} → "
                           f"{r['due'].strftime('%d %b %Y')}"
                           f"<br>{(r['due'] - r['start']).days + 1} day"
                           f"{'' if (r['due'] - r['start']).days == 0 else 's'} · {status}"
                           for r in spans],
                hoverinfo="text",
            ))
            shown.add(status)

        if points:
            fig.add_trace(go.Scatter(
                x=[r["due"] if r["due"] is not None else r["start"] for r in points],
                y=[r["label"] for r in points], mode="markers", name=status,
                legendgroup=status, showlegend=status not in shown,
                marker=dict(size=11, color=spec["color"], symbol=spec["symbol"],
                            line=dict(color=TL_SURFACE, width=2)),
                hovertext=[f"<b>{r['text']}</b><br>"
                           f"{(r['due'] if r['due'] is not None else r['start']).strftime('%d %b %Y')}"
                           f" · {'finish' if r['due'] is not None else 'start'} only · {status}"
                           for r in points],
                hoverinfo="text",
            ))
            shown.add(status)

    # A done task's planned bar/dot stays in place (the plan as it was); a short vertical
    # tick at its ACTUAL finish date sits beside it so the two can be compared at a glance.
    # Not drawn at all for a done task with no done_on (ticked before this field existed --
    # see kd.new_task / render_task_row -- there's nothing honest to plot).
    finished = [r for r in rows if r["done"] and r["done_on"] is not None]
    if finished:
        fig.add_trace(go.Scatter(
            x=[r["done_on"] for r in finished], y=[r["label"] for r in finished],
            mode="markers", name="Actual finish", legendgroup="Actual finish", showlegend=True,
            marker=dict(symbol="line-ns", size=22, line=dict(color=TL_INK_PRIMARY, width=3)),
            hovertext=[f"<b>{r['text']}</b><br>finished {r['done_on'].strftime('%d %b %Y')}"
                       for r in finished],
            hoverinfo="text",
        ))

    fig.add_vline(x=today, line=dict(color=TL_BASELINE, width=1, dash="dash"))
    fig.add_annotation(x=today, y=1.02, yref="paper", text="closed" if as_of else "today", showarrow=False,
                        font=dict(color=TL_INK_MUTED, size=11), yanchor="bottom")

    # type="date" is required: the bars carry numeric day-lengths in `x` with their dates in
    # `base`, so plotly.js would autotype this axis as linear and draw every bar from 0.
    fig.update_xaxes(type="date", showgrid=True, gridcolor=TL_GRID, dtick="M1",
                      tickformat="%b %Y", ticklabelmode="period")
    fig.update_yaxes(autorange="reversed", showgrid=True, gridcolor=TL_GRID,
                      tickfont=dict(size=11, color=TL_INK_SECONDARY))
    height = max(260, 110 + 30 * len(rows))
    # A closing date sits at the right edge, under the legend, so a closed year's chart leaves
    # its label a line of its own.
    headroom = 18 if as_of else 0
    fig.update_layout(
        **base_layout(f"Predicted timeline — {project_name}", width=950, height=height + headroom),
        barmode="overlay", bargap=0.4,
        margin=dict(l=10, r=30, t=70 + headroom, b=40),
        legend=dict(orientation="h", yanchor="bottom", y=1.04 + headroom / (height - 110),
                    xanchor="right", x=1),
    )
    return fig


# --- Gains & Outputs page -------------------------------------------------------------------
# Every chart below shares one visual grammar: Delivered / In use / Potential is a named
# status palette (green / blue / grey -- kd.GAIN_STATE_COLORS / _DARK, never imported fixed
# here, same pattern fig_hours_by_project_task etc. use for category_colors), not three
# arbitrary categorical hues. Potential ALSO gets a "/" hatch on top (the same device
# fig_lead_time_stages uses for a forgiven pause) -- this is NOT just belt and braces: green
# vs. blue is exactly the one pair a red-green colourblind viewer (deuteranopia/protanopia,
# the most common forms) can struggle to tell apart, so the hatch is real redundancy on the
# one state pair that needs it, not decoration. Delivered and In use are both solid; only
# Potential is ever hatched. All three states always get their own legend entry so a chart
# explains its own colors without a caption. (Earlier draft used TL_GOOD/TL_CRITICAL-style
# traffic-light colors and hollow rings for Potential in the dot matrix -- dropped: green reads
# as a status judgement rather than a maturity stage, and a hollow marker in a dot grid reads
# as missing data, not as "potential".)


def _potential_hatch():
    """The Potential state's "/" hatch, built fresh on every call (NOT a frozen module-level
    dict) so it actually follows set_theme() -- a plain `dict(..., fgcolor=TL_INK_MUTED, ...)`
    assigned once at import time bakes in whatever TL_INK_MUTED equals at IMPORT, before any
    page has called set_theme(), and then never changes again no matter how many times the
    theme is switched afterwards (dict values don't track a reassigned global). That exact bug
    is also why the hatch went invisible in light mode after the state palette moved from a
    pale-blue sequential ramp to a true grey: TL_INK_MUTED ("#898781") and the new Potential
    fill ("#8c8a7a") are nearly identical greys (WCAG contrast ~1.0:1), so the hatch lines were
    being drawn in almost exactly the fill's own colour. fgcolor is TL_INK_PRIMARY instead of
    any of the muted inks -- the strongest ink/background contrast this theme has, verified
    >=4.5:1 against the Potential fill in BOTH modes (not just "different enough on paper" --
    rendered and inspected at 1:1 pixels in both themes).

    Weight is tuned separately from colour: the hatch only has to say "not banked yet" at a
    glance, and at solidity 0.35 / size 7 the strokes inked ~30% of every Potential bar, which
    made the one state that hasn't delivered anything yet the LOUDEST thing on a page whose
    whole point is what's already delivered. Thinner strokes spaced further apart (0.14 / 10)
    halve that to ~13% (measured off the rendered PNG in both themes, not estimated) while
    keeping fgcolor at full opacity -- deliberately NOT the obvious alternative of fading the
    strokes with `fgopacity`, which would have dropped the stroke/fill contrast to ~2.2:1,
    below the 3:1 non-text minimum, and undone the whole point of the paragraph above. Same
    colour, same legibility for anyone reading the pattern rather than the fill; just less of
    it, so the visual weight goes back to Delivered / In use."""
    return dict(shape="/", fgcolor=TL_INK_PRIMARY, solidity=0.14, size=10)


_SOLID_HATCH = dict(shape="")
STATE_ORDER = ["Delivered", "In use", "Potential"]

# The Gains sheet's 4 merged group headers, in the order GAIN_GROUPS lists them in --
# Efficiency, Capability, Innovation & visibility, Reach & relationships -- pulled out once as
# the canonical row order for any chart that groups gains thematically, so the thematic split
# (inward-facing vs outward-facing) reads top to bottom instead of being buried in an
# alphabetical or frequency sort. Stays exactly these 4 names regardless of how many gain
# COLUMNS a given load finds (kd.load_expected_gains's gain_columns/gain_groups are read fresh
# from the sheet and can vary; GAIN_GROUPS' set of possible GROUP names does not) -- including
# GAIN_FALLBACK_GROUP, which is one of these 4 by construction.
GAIN_GROUP_ORDER = list(dict.fromkeys(GAIN_GROUPS.values()))


def _capped_list_hover(head, items, limit=HOVER_NAME_LIMIT):
    """`head` (already-built HTML lines) plus a bulleted, length-capped list of names/IDs --
    the same "…and N more" trick fig_tools_counts uses so a gain or flag shared by many
    developments still gets a readable tooltip instead of one giant unbroken block."""
    if not items:
        return head
    shown = items[:limit]
    body = "<br>".join(f"• {item}" for item in shown)
    if len(items) > len(shown):
        body += f"<br>• …and {len(items) - len(shown)} more"
    return f"{head}<br>{body}"


def _group_blocks(labels):
    """[a, a, b, b, b, c] -> [("a", 0, 2), ("b", 2, 5), ("c", 5, 6)] -- the contiguous runs
    in an already-grouped list, as (value, start, end) integer index ranges. Shared by every
    chart that bands a grouped axis (fig_gains_matrix's columns, and any caller of
    _state_stack_traces that passes group_colors): they rely on their data already being
    sorted into blocks, this just finds where each block starts and ends so a shape or
    annotation can be drawn once per block."""
    blocks = []
    start = 0
    labels = list(labels)
    for i in range(1, len(labels) + 1):
        if i == len(labels) or labels[i] != labels[start]:
            blocks.append((labels[start], start, i))
            start = i
    return blocks


def _add_row_group_bands(fig, groups, group_colors, label_xref="paper", label_x=1.02):
    """Bands a horizontal chart's categorical y-axis by `groups` (one value per row, already
    sorted into contiguous blocks): a light wash across the full plot width behind each
    block, a solid boundary line between blocks, and the group's own name in its own colour
    just outside the plot -- so the thematic grouping a chart is already sorted by is
    visible at a glance instead of relying on a caption. Never touches the bars/markers
    themselves, which must keep encoding state (or whatever else) via their own colour --
    this only decorates the row AXIS. Rows whose group isn't in `group_colors` (blank, or an
    unrecognized value) are left undecorated rather than erroring."""
    blocks = _group_blocks(groups)
    for group, start_i, end_i in blocks:
        if not group or group not in group_colors:
            continue
        color = group_colors[group]
        fig.add_shape(
            type="rect", xref="paper", x0=0, x1=1, yref="y",
            y0=start_i - 0.5, y1=end_i - 0.5,
            fillcolor=_rgba(color, 0.12), line=dict(width=0), layer="below",
        )
        fig.add_annotation(
            xref=label_xref, x=label_x, yref="y", y=(start_i + end_i - 1) / 2,
            text=f"<b>{group}</b>", showarrow=False, align="left",
            font=dict(color=color, size=12), xanchor="left", yanchor="middle",
        )
    for i in range(1, len(groups)):
        if groups[i] != groups[i - 1]:
            fig.add_shape(type="line", xref="paper", x0=0, x1=1, yref="y",
                          y0=i - 0.5, y1=i - 0.5, line=dict(color=TL_BASELINE, width=1.5))


def _state_stack_traces(fig, df, label_col, state_colors, group_colors=None):
    """A horizontal stacked bar, one row per category, split Delivered/In use/Potential with
    a direct-labeled row total. Written as a helper when fig_gains_active_potential and
    fig_audience_outputs both needed it; fig_gains_active_potential has since been dropped (it
    was fig_gains_matrix's column margin drawn twice -- see that function), so today
    fig_audience_outputs is the only caller. Kept as a helper rather than inlined: the shape
    is the obvious one for any future "developments by <boolean dimension>" chart. `df` must carry Group/n_delivered/n_in_use/n_potential/n_total/delivered_projects/
    in_use_projects/potential_projects/label_col; `state_colors` is the page's theme-matched
    {"Delivered": ..., "In use": ..., "Potential": ...} dict (kd.GAIN_STATE_COLORS[_DARK]).
    `group_colors` (optional {Group value: hex}), when given, bands the y-axis via
    _add_row_group_bands using df["Group"]. Left out entirely (df["Group"] all blank) draws
    nothing, same as the old group_sep=False."""
    wrapped = [_wrap_label(v, 20) for v in df[label_col]]

    def hover(row, state, n, projects):
        group_line = f"<br>{row['Group']}" if row["Group"] else ""
        head = f"<b>{row[label_col]}</b>{group_line}<br>{GAIN_STATE_LABELS.get(state, state)}: {n}"
        return _capped_list_hover(head, projects)

    state_specs = [
        ("Delivered", "n_delivered", "delivered_projects", _SOLID_HATCH),
        ("In use", "n_in_use", "in_use_projects", _SOLID_HATCH),
        ("Potential", "n_potential", "potential_projects", _potential_hatch()),
    ]
    for state, n_col, proj_col, pattern in state_specs:
        fig.add_trace(go.Bar(
            x=df[n_col], y=wrapped, orientation="h", name=GAIN_STATE_LABELS.get(state, state),
            marker=dict(color=state_colors[state], cornerradius=4,
                        line=dict(color=TL_SURFACE, width=2), pattern=pattern),
            hovertext=[hover(r, state, r[n_col], r[proj_col]) for _, r in df.iterrows()],
            hoverinfo="text",
        ))
    # Row totals as ANNOTATIONS, not a mode="text" Scatter trace: the trace could only pin
    # text at the bar's own tip ("middle right" anchors to the point itself, there is no text
    # offset on a scatter), which left the number crowding the bar it belongs to and reading
    # as part of it. An annotation takes a pixel `xshift`, so the total sits clear of the bar
    # end at a fixed distance whatever the axis scale. Bold, and in the primary ink rather
    # than the secondary: it's the number a reader actually scans this chart for, and it was
    # the faintest text on it.
    for label, total in zip(wrapped, df["n_total"]):
        fig.add_annotation(
            x=total, y=label, xref="x", yref="y", xanchor="left", yanchor="middle",
            xshift=12, showarrow=False, text=f"<b>{total}</b>",
            font=dict(color=TL_INK_PRIMARY, size=12),
        )
    if group_colors:
        _add_row_group_bands(fig, list(df["Group"]), group_colors)

    # Headroom for those labels -- an annotation is not part of the data, so autorange knows
    # nothing about it and the widest row's total would otherwise sit half outside the plot.
    max_total = max(int(df["n_total"].max()), 1)
    fig.update_xaxes(title_text="Developments", showgrid=True, gridcolor=TL_GRID,
                      range=[0, max_total * 1.08 + 0.6])
    fig.update_yaxes(showgrid=False, tickfont=dict(size=12, color=TL_INK_SECONDARY),
                      autorange="reversed")
    fig.update_layout(
        barmode="stack", bargap=0.3,
        # Vertical, beside the plot area -- not a horizontal legend at paper y>1, which plants
        # it in the header row right next to the title/subtitle. Same fix already applied to
        # the Reuse chart (fig_reuse_both_directions, see its own comment): that header-row
        # spot visibly collides with the subtitle once it runs long (e.g. "13 of 16
        # developments carry at least one flag  ·  3 appear only as ADA or Project organization only").
        legend=dict(x=1.02, y=1, xanchor="left", yanchor="top"),
        margin=dict(l=10, r=150, t=70, b=40),
    )


def fig_gains_matrix(gains_long, developments, state_colors, gain_columns, gain_groups, group_colors):
    """Developments (rows) x the gain types actually present (columns) as a dot grid -- a dot
    wherever that development delivers that gain. State is a property of the DEVELOPMENT, not
    the individual gain, so every dot in one row shares the same state; sorting Delivered rows
    to the top, then In use, then Potential makes the maturity read top-to-bottom at a glance.
    Every dot is a solid filled marker, colour-only from `state_colors` (the page's theme-matched
    kd.GAIN_STATE_COLORS / _DARK dict) -- deliberately NOT a hollow ring for Potential the way
    an earlier draft had it: a hollow marker in a dot grid reads as missing data, not as
    "potential". Within each state, developments with more gains riding on them sort first,
    since those are the ones where "what does this actually deliver" matters most.

    Row and column TOTALS sit outside the grid: per row, how many gain types that development
    delivers; per column, how many developments deliver that gain. They are what let this one
    chart replace the stacked bar chart that used to sit above it -- that chart was exactly
    this grid's column margin (bar length for a gain = the number of dots in its column, split
    by the same state colours), so it showed nothing the grid didn't already hold and the page
    had to keep two pictures of one table in agreement. The state SPLIT behind a column total
    is in its hover, which is the part a bare number would otherwise lose.

    `gain_columns` (kd.load_expected_gains's result, in sheet order) and `gain_groups`
    ({gain: group}, same source) replace what used to be the fixed kd.GAIN_COLUMNS / a direct
    kd.GAIN_GROUPS lookup -- the column set is read fresh from the workbook on every load (9,
    10, 11, 12 gains, whatever is actually there), so nothing here assumes a count or a position
    any more. `group_colors` is the page's theme-matched kd.GAIN_GROUP_COLORS / _DARK dict."""
    gains_by_id = gains_long.groupby("ID")["Gain"].apply(set).to_dict()
    dev = developments.copy()
    dev["_n_gains"] = dev["ID"].map(lambda i: len(gains_by_id.get(i, set())))
    state_rank = {s: i for i, s in enumerate(STATE_ORDER)}
    dev["_state_rank"] = dev["state"].map(state_rank)
    dev = dev.sort_values(["_state_rank", "_n_gains"], ascending=[True, False]).reset_index(drop=True)

    wrapped_x = [_wrap_label(g, 14) for g in gain_columns]
    # 34, not 26: wide enough that the longest development names (the demo's "variant-
    # Browser", "Snippet Library (templates)") stay on ONE line -- a two-line wrapped
    # label needs roughly double the row's vertical room, which is what was colliding with its
    # neighbours before. The per-row height bump below is the backstop for whatever still does
    # wrap (a future longer name), not the fix on its own.
    wrapped_y = [_wrap_label(p, 34) for p in dev["Project"]]

    by_state = {s: ([], [], []) for s in STATE_ORDER}
    for yi, (_, row) in enumerate(dev.iterrows()):
        gains_here = gains_by_id.get(row["ID"], set())
        xs, ys, hs = by_state[row["state"]]
        for xi, gain in enumerate(gain_columns):
            if gain not in gains_here:
                continue
            state_label = GAIN_STATE_LABELS.get(row["state"], row["state"])
            hover = f"<b>{row['Project']}</b> ({row['Category']})<br>{gain}<br>{state_label}"
            xs.append(wrapped_x[xi]); ys.append(wrapped_y[yi]); hs.append(hover)

    fig = go.Figure()
    if not any(xs for xs, _, _ in by_state.values()):
        _empty(fig, "No gains recorded yet")
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
        fig.update_layout(**base_layout("What delivers what", width=950, height=320))
        return fig

    for state in STATE_ORDER:
        xs, ys, hs = by_state[state]
        if not xs:
            continue
        fig.add_trace(go.Scatter(
            x=xs, y=ys, mode="markers", name=GAIN_STATE_LABELS.get(state, state),
            marker=dict(size=13, color=state_colors[state], symbol="circle",
                        line=dict(color=TL_SURFACE, width=1)),
            hovertext=hs, hoverinfo="text",
        ))

    # Column banding: the gains are already in gain_columns order, which is already grouped
    # (Efficiency, Capability, Innovation & visibility, Reach & relationships) -- a wash down
    # each block's columns, a solid header strip naming the group just above the plot, and a
    # boundary line between blocks, so the grouping that's otherwise only implicit in column
    # order reads at a glance. Colour here is group_colors, deliberately never the dots'
    # own colour (state_colors): colour already means maturity everywhere on this page, and a
    # second meaning for the same channel is exactly what makes a chart unreadable.
    col_groups = [gain_groups[g] for g in gain_columns]
    header_y0, header_y1 = 1.0, 1.1
    for group, start_i, end_i in _group_blocks(col_groups):
        color = group_colors.get(group)
        if not color:
            continue
        fig.add_shape(type="rect", xref="x", x0=start_i - 0.5, x1=end_i - 0.5, yref="paper",
                      y0=0, y1=1, fillcolor=_rgba(color, 0.08), line=dict(width=0), layer="below")
        fig.add_shape(type="rect", xref="x", x0=start_i - 0.5, x1=end_i - 0.5, yref="paper",
                      y0=header_y0, y1=header_y1, fillcolor=color, line=dict(width=0))
        fig.add_annotation(
            xref="x", x=(start_i + end_i - 1) / 2, yref="paper", y=(header_y0 + header_y1) / 2,
            text=_wrap_label(group, 16), showarrow=False, align="center",
            font=dict(color=_label_on(color), size=12), xanchor="center", yanchor="middle",
        )
    for i in range(1, len(col_groups)):
        if col_groups[i] != col_groups[i - 1]:
            fig.add_shape(type="line", xref="x", x0=i - 0.5, x1=i - 0.5, yref="paper",
                          y0=0, y1=1, line=dict(color=TL_BASELINE, width=1.5))

    # --- Margins: row totals to the right, column totals under the grid --------------------
    # Both are drawn as annotations pinned to a category, not as an extra data trace: a trace
    # would join the legend, take part in hover, and (for the column totals) need a second
    # y-axis to sit below the last row. Annotations just sit where they're told.
    #
    # `yref="paper"` for the column totals puts them under the plot area whatever the row
    # count, which is the one placement that survives a grid that grows a development.
    n_by_gain = {g: 0 for g in gain_columns}
    split_by_gain = {g: {s: 0 for s in STATE_ORDER} for g in gain_columns}
    for _, row in dev.iterrows():
        for gain in gains_by_id.get(row["ID"], set()):
            if gain in n_by_gain:
                n_by_gain[gain] += 1
                split_by_gain[gain][row["state"]] += 1

    for yi, (_, row) in enumerate(dev.iterrows()):
        fig.add_annotation(
            x=len(gain_columns) - 0.5, y=wrapped_y[yi], xref="x", yref="y",
            xanchor="left", yanchor="middle", xshift=14, showarrow=False,
            text=f"<b>{row['_n_gains']}</b>", font=dict(color=TL_INK_PRIMARY, size=12),
            hovertext=f"<b>{row['Project']}</b><br>{row['_n_gains']} gain type"
                      f"{'s' if row['_n_gains'] != 1 else ''}",
        )
    # Clear of the x tick labels, which WRAP: "AI skills (Bigorna Project)" is three lines at
    # _wrap_label's 14-character width here, and a fixed offset that looked right against a
    # one-line label printed the total straight through a three-line one. Measured off the
    # labels themselves so it stays right however they wrap -- ~15px per line, plus a gap; at
    # the x tickfont's actual 8pt (below) that overstates a line's real height, which is exactly
    # the point -- the slack it leaves is the one thing standing in for the line count Plotly
    # would actually need if it ever rotates these labels instead of wrapping them (see the
    # tickfont comment below), which this measurement has no way to predict or match exactly.
    # The bottom margin below is widened by the same measurement.
    tick_lines = max(w.count("<br>") for w in wrapped_x) + 1
    totals_yshift = -(tick_lines * 15 + 16)
    for xi, gain in enumerate(gain_columns):
        split = " · ".join(f"{GAIN_STATE_LABELS.get(st, st)}: {n}"
                            for st, n in split_by_gain[gain].items() if n)
        fig.add_annotation(
            x=wrapped_x[xi], y=0, xref="x", yref="paper", xanchor="center", yanchor="top",
            yshift=totals_yshift, showarrow=False, text=f"<b>{n_by_gain[gain]}</b>",
            font=dict(color=TL_INK_PRIMARY, size=12),
            hovertext=f"<b>{gain}</b><br>{n_by_gain[gain]} development"
                      f"{'s' if n_by_gain[gain] != 1 else ''}"
                      + (f"<br>{split}" if split else ""),
        )
    # Corner labels, so neither margin is a row of unexplained numbers.
    fig.add_annotation(x=len(gain_columns) - 0.5, y=1, xref="x", yref="paper", xanchor="left",
                        yanchor="bottom", xshift=10, yshift=6, showarrow=False,
                        text="gains", font=dict(color=TL_INK_MUTED, size=10))
    fig.add_annotation(x=-0.5, y=0, xref="x", yref="paper", xanchor="right", yanchor="top",
                        xshift=-6, yshift=totals_yshift, showarrow=False, text="developments",
                        font=dict(color=TL_INK_MUTED, size=10))

    fig.update_xaxes(categoryorder="array", categoryarray=wrapped_x, showgrid=True, gridcolor=TL_GRID,
                      # 8, not 11: this is a category axis with as many as a dozen columns, and
                      # Plotly rotates a wrapped tick label to vertical, on its own, the moment it
                      # judges the horizontal text won't fit the per-column width it's been
                      # given -- which, at 11pt and width="stretch" rendering this chart at
                      # whatever the viewer's actual screen/sidebar leaves for it (not the
                      # width= below, which Streamlit overrides), started well above the typical
                      # width this page is actually viewed at. Once that happens, the column
                      # totals below -- positioned off tick_lines' HORIZONTAL-wrap assumption --
                      # no longer land where the (now vertical, far taller) labels end, and
                      # print straight through them. Smaller text needs less width to lay out
                      # horizontally in the first place, which is what actually keeps Plotly from
                      # reaching for rotation at the widths this chart is normally seen at -- not
                      # a complete guarantee (still a per-column WIDTH plotly decides on its own,
                      # same unknowable-in-Python render width as fig_reuse_both_directions'
                      # pad/cliponaxis), but ~12pt's own margin before that threshold was far
                      # worse, and ALSO shrinks the labels (hence the totals) just as much if
                      # rotation does still happen -- which is why it still looked right rather
                      # than clipped on the odd case this was checked against.
                      tickfont=dict(size=8, color=TL_INK_SECONDARY),
                      range=[-0.5, len(gain_columns) - 0.5 + 0.4])
    fig.update_yaxes(categoryorder="array", categoryarray=wrapped_y, showgrid=True, gridcolor=TL_GRID,
                      tickfont=dict(size=12, color=TL_INK_SECONDARY), autorange="reversed")
    fig.update_layout(
        # 39px/row (was 36, before that 30): the old pitch was sized for a one-line label and
        # collided the moment a name wrapped to two lines (e.g. "Functional enrichment
        # analysis" running into the long development name above it); 36px comfortably
        # fit a two-line label at the tick font's old 11pt. Bumping that tickfont to 12pt above
        # (readability -- 11pt read small against the rest of this chart) grows a two-line
        # label's own height by the same ~1/11 it grows the font, so the row pitch is scaled up
        # by that ratio too (36 * 12/11 ~ 39) to keep the same clearance a two-line label had
        # before, even though width=34 above means almost nothing wraps today.
        **base_layout("What delivers what", width=1000,
                      height=max(440, 165 + 39 * len(dev) + 16 * tick_lines)),
        legend=dict(orientation="h", yanchor="bottom", y=1.2, xanchor="right", x=1),
        # The column totals live in the BOTTOM margin, below wrapped tick labels -- so the
        # margin has to cover both, measured off the same tick_lines as the offset above.
        margin=dict(l=10, r=60, t=115, b=60 + 18 * tick_lines),
    )
    return fig


# Display-only renames for the audience flag rows -- the gains workbook's own column headers
# stay exactly as they are (they're what kd reads by name), this just changes what a reader
# sees. "External users" was being read as a count of users who already exist outside the
# institution; what the x actually records is that the development COULD reach beyond it,
# which is a potential, not a headcount -- so the row says so in words.
_AUDIENCE_FLAG_LABELS = {
    "External users": "Potential external reach",
}


def fig_audience_outputs(developments, state_colors, ada_color, subtitle=None):
    """The 5 boolean audience/output flags (Internal users, External users, Facility use /
    collaboration, Publication potential, Market-equivalent value) PLUS one more row built
    from its own independent tickable column -- `kd.GAIN_ADA_FLAG_COL`, "ADA or Project
    organization only" -- the audience dimension those 5 flags never actually asked about: not
    "is there an internal user" but "is this output for ADA or personal/internal use or the
    project's own organization, rather than for anyone it would call a 'user' at all." Same
    Delivered/In use/Potential split as every other chart on this
    page; `state_colors` is the page's theme-matched kd.GAIN_STATE_COLORS / _DARK dict.

    ADA or Project organization only is always pinned to the FIRST row, not sorted in by its count like the
    other 5 -- the point it makes (inward-facing, as against the Internal/External USERS rows
    right below it) is about what kind of audience it is, not how big it is, and a future count
    change shuffling it mid-pack would bury that contrast. Its bars still split Delivered/In
    use/Potential by the same ramp as every other row here -- recolouring just this row's
    SEGMENTS would break the one visual rule this whole chart (and the gains chart above it)
    relies on, that colour always means maturity. Instead `ada_color` (the page's theme-matched
    kd.ADA_PERSONAL_COLOR / _DARK, TL_PALETTE[1]) marks the row's own IDENTITY: a small colour
    chip baked into its tick label text (not a hand-placed shape -- Plotly auto-sizes the
    left margin around its own tick text, so a shape positioned by guessed paper-coordinates
    would risk clipping or drifting across screen sizes in a way text-in-the-label can't)."""

    def _row(flag, flagged):
        delivered_rows = flagged[flagged["state"] == "Delivered"]
        in_use_rows = flagged[flagged["state"] == "In use"]
        potential_rows = flagged[flagged["state"] == "Potential"]
        return dict(
            Flag=flag, Group="",
            n_delivered=len(delivered_rows), n_in_use=len(in_use_rows), n_potential=len(potential_rows),
            n_total=len(flagged),
            delivered_projects=list(delivered_rows["Project"]), in_use_projects=list(in_use_rows["Project"]),
            potential_projects=list(potential_rows["Project"]),
        )

    rows = [_row("ADA or Project organization only", developments[developments[GAIN_ADA_FLAG_COL]])]
    for col in GAIN_AUDIENCE_FLAGS:
        rows.append(_row(_AUDIENCE_FLAG_LABELS.get(col, col), developments[developments[col]]))
    ada_row, rest = rows[:1], rows[1:]
    rest.sort(key=lambda r: r["n_total"], reverse=True)
    df = pd.DataFrame(ada_row + rest).reset_index(drop=True)

    fig = go.Figure()
    if not df["n_total"].sum():
        _empty(fig, "No audience/output flags set yet")
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
        fig.update_layout(**base_layout("Audience & outputs", width=950, height=260,
                                        subtitle=subtitle))
        return fig

    _state_stack_traces(fig, df, "Flag", state_colors)

    # Override just the "ADA or Project organization only" tick label with a colour chip +
    # bold text; every other label is handed back exactly as _state_stack_traces already
    # wrapped it, so this changes nothing about how they render.
    wrapped = [_wrap_label(v, 20) for v in df["Flag"]]
    ticktext = [
        f'<span style="color:{ada_color}">■</span> <b>{w}</b>'
        if flag == "ADA or Project organization only" else w
        for flag, w in zip(df["Flag"], wrapped)
    ]
    fig.update_yaxes(tickmode="array", tickvals=wrapped, ticktext=ticktext)

    # A subtitle is a second title line: the figure needs both more height and a deeper top
    # margin for it, or the first row's bar rides up under it. update_layout merges margins
    # recursively, so deepening t here leaves _state_stack_traces' l/r/b alone -- and with no
    # subtitle the geometry is exactly what it was before subtitles existed.
    layout = base_layout("Audience & outputs", width=950, subtitle=subtitle,
                         height=max(272, 102 + 42 * len(df)) if subtitle
                         else max(260, 90 + 42 * len(df)))
    if subtitle:
        layout["margin"] = dict(t=92)
    fig.update_layout(**layout)
    return fig


def fig_reuse_both_directions(reuse, state_colors, project_lookup=None, subtitle=None):
    """Diverging ("butterfly") bars, one row per development: projects involved in BUILDING it
    (`came_from_projects` -- user-project ids only; a lineage parent named in the same "Came
    from" cell, `came_from_developments`, is a different development, never a user project, so
    it's excluded here exactly like in the chart this replaces) to the LEFT of zero, and
    projects that BENEFIT from it (`serves_project_ids` -- the same user-project-id filter
    mirrored onto the "User projects served" side, for symmetry) to the RIGHT. Replaces the old
    one-sided fig_reuse_origins, which only ever drew the left half -- "built out of" was never
    the whole reuse story, just the half that happened to have data typed in so far.

    Both halves of one row share that development's own state colour (a development is wholly
    one state, same rule as the chart it replaces, so this stays a plain ranked bar per side,
    never a stack); the actual ids used to be printed directly on each bar, but a comma-joined
    id list routinely overflowed into neighbouring rows at this chart's width -- they're hover
    only now (see hover() below), same as every other chart on this page.

    `serves_project_ids` can be empty on one side (no "User projects served" typed in for any
    row). The axis stays two-sided and symmetric around zero, deliberately, rather than
    collapsing to a one-sided bar chart because one side has nothing, so an empty side reads as
    data still to be filled in rather than as something broken. The page-level caption spells
    this out in words; this function only has to not break when it happens, which a plain
    "sum to 0 on this side -> skip adding a trace for it" guard handles cleanly.

    Retired developments are drawn on purpose (the chart shows how work evolved and connects);
    kd.reuse_coverage leaves them out of the totals only, so do not filter them out here.

    Rows with nothing on EITHER side are dropped (same spirit as the old chart's notna()
    filter); the rest are sorted by combined involvement (both sides) descending, so the
    developments doing the most reuse work -- in either direction -- lead. `state_colors` is
    the page's theme-matched kd.GAIN_STATE_COLORS / _DARK dict. `project_lookup`
    (kd.build_project_lookup's result, or None) joins each printed id to the real project
    tracker for the HOVER text -- so hovering a bar shows what GEN_014 (say) actually was, not
    just its id; degrades to bare ids with no lookup, same as kd.project_lookup_label."""
    work = reuse.copy()
    # _as_id_list: cheap guard, not a fix for a real bug -- kd._parse_id_list always returns a
    # list, so this is unreachable today, but a bare string here would otherwise iterate
    # character-by-character into one bar-label per letter with no error raised.
    work["_left_ids"] = work["came_from_projects"].map(_as_id_list)
    work["_right_ids"] = work["serves_project_ids"].map(_as_id_list)
    work["_left_n"] = work["_left_ids"].map(len)
    work["_right_n"] = work["_right_ids"].map(len)
    work["_total"] = work["_left_n"] + work["_right_n"]
    df = work[work["_total"] > 0].sort_values("_total", ascending=False).reset_index(drop=True)

    fig = go.Figure()
    if not len(df):
        _empty(fig, "No reuse recorded yet -- neither 'Came from' nor 'User projects served' has any ids")
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
        fig.update_layout(**base_layout("Reuse: built from & benefits", width=950, height=260,
                                        subtitle=subtitle))
        return fig

    wrapped_all = [_wrap_label(n, 24) for n in df["Development / tool"]]

    def hover(name, direction, ids):
        n = len(ids)
        head = f"<b>{name}</b><br>{direction}: {n} user project{'s' if n != 1 else ''}"
        labels = [project_lookup_label(i, project_lookup) for i in ids]
        return _capped_list_hover(head, labels) if labels else f"{head}<br><i>none recorded yet</i>"

    for state, pattern in (
        ("Delivered", _SOLID_HATCH),
        ("In use", _SOLID_HATCH),
        ("Potential", _potential_hatch()),
    ):
        mask = df["state"] == state
        if not mask.any():
            continue
        sub = df[mask]
        sub_wrapped = [w for w, m in zip(wrapped_all, mask) if m]
        left_present = sub["_left_n"].sum() > 0
        right_present = sub["_right_n"].sum() > 0

        if left_present:
            fig.add_trace(go.Bar(
                x=-sub["_left_n"], y=sub_wrapped, orientation="h",
                name=GAIN_STATE_LABELS.get(state, state),
                legendgroup=state, showlegend=True,
                marker=dict(color=state_colors[state], cornerradius=4,
                            line=dict(color=TL_SURFACE, width=2), pattern=pattern),
                hovertext=[hover(name, "Built from", ids)
                           for name, ids in zip(sub["Development / tool"], sub["_left_ids"])],
                hoverinfo="text",
            ))
        if right_present:
            fig.add_trace(go.Bar(
                x=sub["_right_n"], y=sub_wrapped, orientation="h",
                name=GAIN_STATE_LABELS.get(state, state),
                legendgroup=state, showlegend=not left_present,
                marker=dict(color=state_colors[state], cornerradius=4,
                            line=dict(color=TL_SURFACE, width=2), pattern=pattern),
                hovertext=[hover(name, "Benefits", ids)
                           for name, ids in zip(sub["Development / tool"], sub["_right_ids"])],
                hoverinfo="text",
            ))

    # Symmetric axis frame even when the right side is entirely empty (today) -- max_n covers
    # whichever side is bigger, so BOTH sides keep the same visual scale and the zero line
    # stays dead centre. `pad` is just breathing room now that the bars carry no printed text
    # past their tips (ids are hover-only, see above) -- enough that the longest bar doesn't
    # run flush to the plot edge, nothing more.
    max_n = max(int(df["_left_n"].max()), int(df["_right_n"].max()), 1)
    pad = max(2, math.ceil(max_n * 0.15))
    tick_step = max(1, -(-max_n // 5))  # ceil(max_n / 5): at most ~5 ticks per side
    tick_range = list(range(-max_n, max_n + 1, tick_step))
    if tick_range[-1] != max_n:
        tick_range.append(max_n)
    # Where the rightmost tick/bar-tip actually sits, as a fraction of the full (padded) axis
    # domain -- `pad` is blank space INSIDE the plot box, so anchoring the legend at the paper
    # edge (x=1) would strand it past that blank strip, reading as floating away from the bars
    # instead of beside them. legend_x starts right after the real last tick instead -- for a
    # small max_n (today's data) pad eats a big share of the domain and legend_x lands well
    # short of 1; for a big max_n it approaches the 1.02-past-the-edge spot used elsewhere.
    legend_x = (1 - pad / (2 * (max_n + pad))) + 0.02

    fig.add_vline(x=0, line_color=TL_BASELINE, line_width=1)
    fig.update_xaxes(
        range=[-(max_n + pad), max_n + pad], tickvals=tick_range, ticktext=[abs(v) for v in tick_range],
        title_text="built out of ←     |     → benefits",
        showgrid=True, gridcolor=TL_GRID, zeroline=False,
    )
    fig.update_yaxes(showgrid=False, tickfont=dict(size=12, color=TL_INK_SECONDARY),
                      categoryorder="array", categoryarray=wrapped_all, autorange="reversed")
    fig.update_layout(
        # Height and top margin both grow with the subtitle -- it is a second title line,
        # sitting above the legend, which anchors to the plot area and so moves down with it.
        **base_layout("Reuse: built from & benefits", width=1050, subtitle=subtitle,
                      height=max(302, 112 + 34 * len(df)) if subtitle
                      else max(280, 90 + 34 * len(df))),
        margin=dict(l=10, r=80, t=92 if subtitle else 70, b=60), bargap=0.35,
        # "overlay", not the "group" default: with up to 6 traces (3 states x 2 sides) but
        # only one state's left+right pair ever having real data for a given row, "group"
        # offsets each trace within the row band by its slot among ALL traces, not among the
        # traces that actually drew a bar for that row -- so left and right bars for the same
        # development land on different sub-lines. Left and right never overlap in x (one side
        # is strictly negative, the other strictly positive), so "overlay" is safe here.
        barmode="overlay",
        # Vertical, anchored just past the rightmost tick (legend_x, computed above) at
        # y=1/yanchor="top" so it starts level with the first bar row -- the same "beside the
        # plot" pattern as fig_category_share_trend, not a horizontal legend at y>1 which
        # plants it in the header row next to the subtitle instead of next to the bars.
        legend=dict(x=legend_x, y=1, xanchor="left", yanchor="top"),
    )
    return fig


# --- Lineage tree (development -> development evolution only; see fig_lineage_tree) -----------
# fig_lineage_tree draws exactly one relationship ("grew out of"),
# unlike the old combined fig_lineage it replaces (which needed 3: "built from user work" and
# "benefits" now live only in fig_reuse_both_directions, never here -- the whole point of the
# split is that nothing else competes with this one relationship on this chart). The "replaced by" arrow takes the old chart's "evolved into" palette slot (TL_PALETTE[6], its
# most saturated of the three -- GAIN_GROUP_COLORS and ADA_PERSONAL_COLOR don't touch it).
_LINEAGE_REPLACED_EDGE_COLOR = TL_PALETTE[6]
_LINEAGE_REPLACED_EDGE_COLOR_DARK = TL_PALETTE_DARK[6]
# The other arrow: the parent isn't retired, so it carries on and only LED TO the child
# (SP01 -> SP11). A clearly different hue from the violet -- sienna,
# TL_PALETTE[1], free on this chart (node fills here are the Delivered/In use/Potential
# palette; the only other use of this slot, fig_audience_outputs' ADA orange, never appears
# in the same picture) -- AND a different arrowhead, so the two don't rely on colour alone.
_LINEAGE_LED_TO_EDGE_COLOR = TL_PALETTE[1]
_LINEAGE_LED_TO_EDGE_COLOR_DARK = TL_PALETTE_DARK[1]
# Plotly annotation arrows cannot be dashed (there is no arrowdash), and these have to stay
# annotations for the pixel standoffs that keep them clear of the node markers and labels --
# so the two relations differ by hue and by ARROWHEAD SHAPE, and the legend swatches are
# solid lines in those same hues rather than promising a dash that isn't drawn.
_LINEAGE_EDGE_STYLE = {
    LINEAGE_REPLACED: dict(label="replaced by", arrowhead=2),
    LINEAGE_LED_TO: dict(label="led to", arrowhead=5),
}
# Marker shape = kind, independent of both the edge colour above and the state fill below. No
# "User project" entry -- this chart never draws a user-project node (see fig_lineage_tree).
_LINEAGE_KIND_SYMBOLS = {
    "Special Project": "circle",
    "Tool / AI Skill": "diamond",   # also used for an "untracked" lineage parent -- see
                                     # _lineage_resolve_parent
}
# Marker shape = kind, independent of both the edge colour above and the state fill below. No
# "User project" entry -- this chart never draws a user-project node (see fig_lineage_tree).
_LINEAGE_KIND_SYMBOLS = {
    "Special Project": "circle",
    "Tool / AI Skill": "diamond",   # also used for an "untracked" lineage parent -- see
                                     # _lineage_resolve_parent
}
# Marker symbol SUFFIX = collaboration level (kd.GAIN_COLLAB_COL -- how the work was split
# WITHIN THE ADA TEAM, never about an external facility/collaborator), layered onto the kind
# shape above rather than a 5th shape of its own -- blank/default ("mostly mine") keeps the
# plain circle/diamond, "Collaborative" adds a cross through it, "Minor contribution from me"
# an X. Plotly's circle/diamond families both support -cross/-x suffixes, so this reads
# correctly for either kind. An untracked lineage parent (no row in this workbook) has no
# grade of its own and always draws plain, same as it gets no state fill of its own (see
# node_collab_level below). This encoding is a lower priority than the others on this chart
# (deprioritized in favour of the card/bubble-chart/breakdown surfaces) -- kept only because
# it was already working.
_LINEAGE_COLLAB_SYMBOL_SUFFIX = {
    "": "",
    "Collaborative": "-cross",
    "Minor contribution from me": "-x",
}


def _ordinal(n):
    if 10 <= n % 100 <= 20:
        suffix = "th"
    else:
        suffix = {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
    return f"{n}{suffix}"


def _depth_col_label(depth):
    """x-axis tick text for one development column -- "Depth 0"/"Depth 1" is this function's
    OWN internal vocabulary (depth_of, dev_col) leaking into the UI; a reader has no reason to
    know what "depth" means here. depth 0 (no development parent of its own) reads as plain
    "Developments"; every column past it says how far down the chain it sits rather than
    naming a number, so it still reads correctly whether there's 1, 2, or 5 development
    columns. It deliberately does NOT name the relationship any more: a column can hold both
    a child that replaced its parent and one whose parent is still running, and the arrows themselves are what say which (see _LINEAGE_EDGE_STYLE)."""
    if depth == 0:
        return "Developments"
    if depth == 1:
        return "Came out of them"
    return f"Came out of them<br>({_ordinal(depth)} step)"


def _norm(s):
    return str(s).strip().lower()


def _lineage_resolve_parent(label, dev_by_id, dev_by_name):
    """One label from reuse["came_from_developments"] -> (node_id, display_name, kind, state).
    kpi_data already resolved the raw "Came from" token to one of: this workbook's own ID
    (e.g. "SP01"), a live tool/Special-Project display name that may have NO row here at all
    (e.g. "variant-highlighter-skill" -- a real tool, just not one with its own gains tracked),
    or -- if nothing matched at load time -- the raw text as typed. Try an ID match first,
    then a name match against this workbook's own Project column; anything else becomes an
    "untracked" node: real, just with no Category/state of its own, so it draws as a neutral
    Tool/AI-Skill-shaped node rather than being silently dropped.

    `dev_by_name` is keyed by every kd._name_variants() spelling of each development's Project
    column, not just its own literal text -- kd.load_expected_gains may have already resolved
    the raw "Came from" token to the LIVE dashboard's spelling via NAME_ALIASES (e.g. "Toolkit"
    -> "Open Analysis Toolkit" once that rename lands in Special_Projects_Ratings.xlsx but before
    anyone edits this read-only workbook's own Project cell to match) -- without the alias
    applied here too, a tracked development would wrongly fall through to "untracked" the
    moment its two name spellings disagree, discarding its real Category/state for no reason
    other than the workbook and the ratings sheet being mid-rename."""
    upper = str(label).strip().upper()
    if upper in dev_by_id:
        row = dev_by_id[upper]
        kind = "Special Project" if row["Category"] == "Special Project" else "Tool / AI Skill"
        return upper, row["Project"], kind, row["state"]
    norm = _norm(label)
    if norm in dev_by_name:
        row = dev_by_name[norm]
        kind = "Special Project" if row["Category"] == "Special Project" else "Tool / AI Skill"
        return row["ID"], row["Project"], kind, row["state"]
    return f"untracked::{norm}", str(label), "Tool / AI Skill", None


def fig_lineage_tree(developments, reuse, state_colors, project_lookup=None,
                      parent_status=None, parent_state=None):
    """Left-to-right layered tree of development -> development evolution ONLY -- no
    user-project id anywhere on this chart. Replaces the old combined fig_lineage, which drew
    "built from user work" (14 edges in today's workbook) and "benefits" (0) in the same
    picture as "evolved into" (also 0, but the one relationship this chart exists to surface):
    the 14 reuse edges visually swamped the 3 lineage ones, and the column layout was
    role-based, so the same KIND of entity (a Special Project, say) split across two columns
    purely depending on whether it happened to have a parent. Splitting it out means every
    node and edge here is part of an evolution chain, full stop -- "built from"/"benefits" now
    live only in fig_reuse_both_directions (see pages/5_Gains.py).

    Columns = lineage DEPTH, not role: depth 0 is a development/tool with no development
    parent of its own (via `came_from_developments`); depth N is 1 + max(depth(parents)) --
    same cycle-safe recursion as the old fig_lineage (a node still mid-calculation counts as
    depth 0 rather than recursing forever, guarding against a malformed workbook that names a
    cycle). A chain like "Request Triage Tool -> Template Library" reads as exactly two
    nodes, one column apart, joined by one arrow.

    Three independent encodings on the node marker itself, same "colour always means one
    thing" rule as the rest of this page:
      - SHAPE = kind (circle Special Project / diamond Tool-AI-Skill) -- _LINEAGE_KIND_SYMBOLS.
      - SHAPE SUFFIX = collaboration level (kd.GAIN_COLLAB_COL, kd.GAIN_COLLAB_LEVELS) --
        _LINEAGE_COLLAB_SYMBOL_SUFFIX layers a cross ("Collaborative") or an X ("Minor
        contribution from me") through the kind shape above; blank/default draws the plain shape.
        Only a TRACKED node (its own row in this workbook) has a grade -- an untracked lineage
        parent always draws plain, same reason it gets no state fill of its own (see
        node_collab_level).
      - FILL = state (`state_colors`, the page's theme-matched kd.GAIN_STATE_COLORS / _DARK
        dict) for a tracked development; HOLLOW (surface fill, neutral outline) for an
        "untracked" lineage parent (a real tool/Special Project named under some development's
        Came from that has no row of its own in this workbook, e.g. "variant-highlighter-skill"
        -- see _lineage_resolve_parent), which has no Delivered/In use/Potential state to show.
        Hollow rather than grey-filled on purpose -- see the marker trace below.
    All three are spelled out in the legend, in titled groups ("Shape = kind" / "Marker =
    collaboration" / "Fill = state"), with only the states/levels actually present in the tree
    listed.
    Edges carry the third encoding: ARROW COLOUR + HEAD = what happened to the parent --
    "replaced by" (it is retired: Request Triage Tool -> Template Library) or "led to" (it
    carries on: QC Dashboard -> Dataset Browser). kd works that out from
    the parent's retirement tag (the Reuse frame's came_from_relations). Both are spelled out in a third legend group, and they differ in head
    shape as well as colour so the distinction survives without colour.

    Edges are drawn as a real annotation ARROW (not
    a plain Scatter line) so direction always reads unambiguously -- both ends held back from
    the node markers (`standoff`) in pixels, and the tail held back FAR more (`startstandoff`)
    so a same-row edge (the common case for a simple one-parent one-child chain, e.g. the
    two-node example above, where the single parent and single child both land at the span's
    midpoint) doesn't run straight through the source node's own label -- which sits
    immediately beside it, at the identical height, by design (see LABEL_XSHIFT below).

    Only developments/tools that participate in at least one lineage edge are drawn --
    with nothing recorded at all this returns a deliberate empty-state figure (see _empty)
    instead of 16 floating, disconnected dots. The page prefers to skip calling this entirely in that case and show a richer
    markdown explainer instead (see pages/5_Gains.py's own n_evolved check), but this function
    stays safe to call directly either way -- tests, or a future caller.

    `parent_status` (kd.load_expected_gains's "lineage_parent_status", or None) is a
    ready-to-render explanation for why a parent with no row in this workbook has no
    Delivered/In use/Potential state of its own -- its retirement tag, and who it was
    delivered to. A hollow dot alone wouldn't say which case it is, so the node does. kd
    builds the full phrase already; this chart just drops it into the hover text.

    `parent_state` (kd.load_expected_gains's "lineage_parent_state", or None) is the one case
    where an untracked parent gets a real FILL instead of staying hollow: its live Status
    reads "Delivered" outright. Unlike the rest of the Delivered/In use/Potential call, that
    needs no reuse computation at all -- Status already says so directly -- so it's safe to
    draw filled green even with no row in this workbook. "Deprecated" is deliberately NOT in
    `parent_state` (only ever "Delivered") -- it stays hollow, same as a genuinely untracked
    parent; hovering still tells them apart via `parent_status` above.

    `project_lookup` is accepted for call-site symmetry with this page's other reuse-aware
    chart functions but genuinely unused here: Part A of this redesign draws no user-project
    node at all, by design (see module docstring above) -- kept so a caller wiring up both this
    and fig_reuse_both_directions doesn't need two different calling conventions.

    Every id/name list pulled from `reuse` is passed through _as_id_list first -- kd's loader
    (_parse_id_list) always returns a real list, so this is unreachable with today's data, but
    it's a cheap guard against a cell that ever held a bare STRING instead: without it,
    iterating a string directly draws one node per LETTER (visible nonsense, no error raised)."""
    dev_by_id = {row["ID"]: row for _, row in developments.iterrows()}
    # Keyed by every alias spelling (kd._name_variants), not just each row's own literal Project
    # text -- see _lineage_resolve_parent's docstring for why a plain _norm(row["Project"]) key
    # alone would silently misclassify a tracked development as "untracked" the moment this
    # read-only workbook's spelling and the live ratings sheet's spelling disagree mid-rename.
    dev_by_name = {}
    for _, row in developments.iterrows():
        for variant in _name_variants(row["Project"]):
            dev_by_name.setdefault(variant, row)
    reuse_by_id = {row["ID"]: row for _, row in reuse.iterrows()}

    parents_by_id = {}   # dev ID -> [resolved parent node ids] (development/tool parents only)
    parent_info = {}     # resolved parent node id -> (display name, kind, state)
    edge_relation = {}   # (parent node id, child dev ID) -> LINEAGE_REPLACED / LINEAGE_LED_TO
    for dev_id, row in dev_by_id.items():
        reuse_row = reuse_by_id.get(dev_id)
        if reuse_row is None:
            continue
        resolved = []
        relations = reuse_row["came_from_relations"] if "came_from_relations" in reuse_row else {}
        for label in _as_id_list(reuse_row["came_from_developments"]):
            node_id, name, kind, state = _lineage_resolve_parent(label, dev_by_id, dev_by_name)
            if node_id == dev_id:
                continue  # a malformed self-reference is never drawn as an edge to itself
            if state is None:
                # Untracked (no row in this workbook) -- normally stays hollow, but a live
                # Status of "Delivered" is simple enough to trust without a reuse computation
                # (see this function's own docstring on `parent_state`).
                state = (parent_state or {}).get(_norm(name))
            resolved.append(node_id)
            # Relations are keyed by the same label came_from_developments carries (kpi_data
            # builds both); with nothing to say the parent is retired, it led to the child.
            edge_relation[(node_id, dev_id)] = (relations or {}).get(label, LINEAGE_LED_TO)
            parent_info.setdefault(node_id, (name, kind, state))
        parents_by_id[dev_id] = resolved

    depth_memo = {}

    def depth_of(node_id, visiting):
        if node_id in depth_memo:
            return depth_memo[node_id]
        if node_id in visiting:
            return 0  # cycle guard: a node already mid-calculation counts as depth 0 here
        parents = parents_by_id.get(node_id, [])
        d = 0 if not parents else 1 + max(depth_of(p, visiting | {node_id}) for p in parents)
        depth_memo[node_id] = d
        return d

    for node_id in set(parents_by_id) | set(parent_info):
        depth_of(node_id, frozenset())

    active_dev_ids = {dev_id for dev_id, parents in parents_by_id.items() if parents}
    # Every development that's a resolved PARENT of an active one belongs in the tree too, even
    # with no parent of its own (e.g. a tracked development that only ever appears as someone
    # else's "Came from"). parents_by_id/parent_info already cover every ancestor reached while
    # resolving every tracked row above, so one more pass over direct parents is enough -- no
    # separate transitive-closure walk needed.
    all_node_ids = set(active_dev_ids)
    for dev_id in list(active_dev_ids):
        all_node_ids |= set(parents_by_id.get(dev_id, []))

    fig = go.Figure()
    if not all_node_ids:
        _empty(fig, "No development has grown out of another yet.<br>"
                     "Add a development id (e.g. <b>SP01</b>) or a tool/Special-Project name "
                     "under another development's <b>Came from</b> column on the Reuse sheet "
                     "to populate this tree.")
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
        fig.update_layout(**base_layout("Lineage: development evolution", width=950, height=320))
        return fig

    def node_label(node_id):
        return dev_by_id[node_id]["Project"] if node_id in dev_by_id else parent_info[node_id][0]

    def node_kind_state(node_id):
        if node_id in dev_by_id:
            row = dev_by_id[node_id]
            kind = "Special Project" if row["Category"] == "Special Project" else "Tool / AI Skill"
            # A TRACKED node (its own row in this workbook) still draws HOLLOW when kd's
            # "retired" column says the LIVE tracker tags it retired (Deprecated or
            # Evolved to other tool) -- same treatment an untracked
            # lineage parent already gets, and for the same reason: its own "state" can read
            # "In use" purely because something else named it as a parent (_decide_state's
            # is_parent rule treats spawning a successor as proof of past use, regardless of
            # current retirement), which reads as actively in use when it no longer is.
            # "Delivered" is the one exception, EXACTLY the same carve-out `parent_state`
            # above already makes for an untracked retired parent: it's a simple, independent
            # fact (a Completed date, or the tool's own Delivered flag) that needs no reuse
            # inference at all, so it's safe to show filled even retired. See the hover-text
            # block below for what a hollow TRACKED node says instead of "not tracked in the
            # gains workbook".
            retired = row.get("retired", False) and row["state"] != "Delivered"
            state = None if retired else row["state"]
            return kind, state
        return parent_info[node_id][1], parent_info[node_id][2]

    def node_collab_level(node_id):
        """kd.GAIN_COLLAB_COL for a TRACKED node's own marker symbol suffix -- "" (plain
        shape) for an untracked lineage parent, which has no row in this workbook to grade,
        same reason it has no state fill of its own."""
        if node_id in dev_by_id:
            return dev_by_id[node_id].get(GAIN_COLLAB_COL, "") or ""
        return ""

    columns = {}
    for node_id in all_node_ids:
        columns.setdefault(depth_memo.get(node_id, 0), []).append(node_id)
    max_depth = max(columns)

    edges = [(parent_id, dev_id) for dev_id in all_node_ids for parent_id in parents_by_id.get(dev_id, [])]
    parents_of = {}
    for src, dst in edges:
        parents_of.setdefault(dst, []).append(src)

    # One barycentre pass, left to right: depth 0 gets a stable alphabetical baseline (nothing
    # upstream of it to sort by), and every later column is ordered by the mean y of ITS OWN
    # parents -- good enough to untangle the common cases without the complexity of a real
    # crossing-minimizer, which a tree this size never needs.
    #
    # y positions are then SPREAD across the full vertical span shared by every column (0 to
    # max_rows-1), not packed into a dense 0..len(column)-1 range -- a column with many nodes
    # sitting next to one with few must not visually bunch into the top half of the plot.
    max_rows = max(len(v) for v in columns.values())
    y_pos = {}

    def _barycenter_key(node_id):
        ys = [y_pos[p] for p in parents_of.get(node_id, []) if p in y_pos]
        return (sum(ys) / len(ys), node_label(node_id)) if ys else (0.0, node_label(node_id))

    for depth in range(max_depth + 1):
        key_fn = node_label if depth == 0 else _barycenter_key
        ordered = sorted(columns.get(depth, []), key=key_fn)
        n = len(ordered)
        span = max_rows - 1
        for i, node_id in enumerate(ordered):
            y_pos[node_id] = (i * span / (n - 1)) if n > 1 else span / 2
        columns[depth] = ordered

    # --- Draw: edges first (so markers sit on top), then nodes by kind -----------------------
    # Edge colour follows the module's own light/dark flag (set once per page via set_theme),
    # same as every other theme-dependent constant in this file (e.g. output_colors) -- not a
    # dict-identity check against the caller's state_colors, which would be fragile.
    edge_colors = {
        LINEAGE_REPLACED: _LINEAGE_REPLACED_EDGE_COLOR_DARK if _DARK
        else _LINEAGE_REPLACED_EDGE_COLOR,
        LINEAGE_LED_TO: _LINEAGE_LED_TO_EDGE_COLOR_DARK if _DARK
        else _LINEAGE_LED_TO_EDGE_COLOR,
    }
    ARROW_HEAD_STANDOFF = 14    # px clear of the target marker's own radius+line (markers are
    # size=16, same clearance LABEL_XSHIFT below uses for the same reason)
    ARROW_TAIL_STANDOFF = 120   # px clear of a label sitting to the RIGHT of its source node,
    # where the arrow leaves: only a node in the middle of a chain. 120px clears a label wrapped
    # at _wrap_label's 16-character width in this chart's 10pt font. A first-column node's label
    # sits on its left, so its arrow starts at the marker -- holding it back instead left a
    # sloped arrow looking as if it started from empty space.
    for src, dst in edges:
        relation = edge_relation.get((src, dst), LINEAGE_LED_TO)
        style = _LINEAGE_EDGE_STYLE[relation]
        fig.add_annotation(
            x=depth_memo[dst], y=y_pos[dst], ax=depth_memo[src], ay=y_pos[src],
            xref="x", yref="y", axref="x", ayref="y",
            showarrow=True, arrowhead=style["arrowhead"], arrowsize=1.1, arrowwidth=1.8,
            arrowcolor=edge_colors[relation],
            standoff=ARROW_HEAD_STANDOFF,
            startstandoff=ARROW_HEAD_STANDOFF if depth_memo[src] == 0 else ARROW_TAIL_STANDOFF,
        )

    node_groups = {"Special Project": [], "Tool / AI Skill": []}
    for node_id in all_node_ids:
        kind, state = node_kind_state(node_id)
        tracked = node_id in dev_by_id
        state_label = GAIN_STATE_LABELS.get(state, state)
        # kd already built the full phrase (explicit Status or its evolved-parent inference --
        # see this function's own docstring on `parent_status`); this just drops it in rather
        # than assuming it's always a bare "Deprecated"-style word.
        live = (parent_status or {}).get(_norm(node_label(node_id)), "")
        if state:
            detail = f"<br>State: {state_label}"
            # Untracked but filled anyway (see `parent_state` above) can ALSO carry its own
            # reason text (e.g. an evolved-into-a-child inference alongside being Delivered --
            # the two are independent facts, see kd.load_expected_gains' own
            # lineage_parent_status) -- a tracked node's own State line already says enough.
            if not tracked and live:
                detail += f"<br>{live}"
        elif tracked:
            # Retired (kd's "retired" column) -- hollow like an untracked parent, but this one
            # DOES have its own row, so say why rather than "not tracked" (see kd's
            # "retired_reason", node_kind_state's own comment on why this can happen even
            # though the node is tracked).
            retired_reason = dev_by_id[node_id].get("retired_reason", "")
            detail = f"<br>{retired_reason}" if retired_reason else ""
        else:
            detail = f"<br>{live}" if live else "<br>Not tracked in the gains workbook"
        collab = node_collab_level(node_id)
        if collab:
            detail += f"<br>Collaboration: {collab}"
        hover = f"<b>{node_label(node_id)}</b><br>{kind}{detail}"
        node_groups[kind].append((node_id, hover))

    # A development/tool label is a layout ANNOTATION, not scatter text, sitting BESIDE its
    # marker (horizontally), not above it -- preserved from the old fig_lineage, which already
    # solved the ambiguity this avoids: a label floating above one dot can look like it's
    # floating above a neighbouring column's dot instead, the moment two nodes in adjacent
    # columns land at a similar height (seen for real with two long gain names in the
    # Pipelines"). Horizontal adjacency on the dot's own baseline doesn't have that failure
    # mode -- the label is unambiguously attached to whichever dot sits level with it.
    # `yanchor="middle"` keeps a 2-3 line wrapped name centred on its dot as a block.
    LABEL_XSHIFT = 14  # px clear of the marker's own radius (markers are size=16) + a gap

    for kind, entries in node_groups.items():
        if not entries:
            continue
        xs = [depth_memo[node_id] for node_id, _ in entries]
        ys = [y_pos[node_id] for node_id, _ in entries]
        # An untracked parent draws HOLLOW (surface fill, neutral outline), not as a grey
        # disc. A flat grey fill was the obvious choice and the wrong one: the Potential state
        # is itself a grey (kd.GAIN_STATE_COLORS), so side by side -- which is exactly how
        # this chart arranges them, parent beside child -- "no state recorded here" and "state:
        # Potential" were two barely-distinguishable greys meaning completely different things.
        # Empty vs filled can't be confused with any state colour, and it reads the right way
        # round on its own: nothing filled in because there's nothing filled in yet.
        states = [node_kind_state(node_id)[1] for node_id, _ in entries]
        colors = [state_colors[st] if st else TL_SURFACE for st in states]
        line_colors = [TL_SURFACE if st else TL_BASELINE for st in states]
        line_widths = [1.5 if st else 2 for st in states]
        hovers = [h for _, h in entries]
        symbols = [_LINEAGE_KIND_SYMBOLS[kind]
                   + _LINEAGE_COLLAB_SYMBOL_SUFFIX.get(node_collab_level(node_id), "")
                   for node_id, _ in entries]
        fig.add_trace(go.Scatter(
            x=xs, y=ys, mode="markers", name=kind, showlegend=False,
            marker=dict(symbol=symbols, size=16, color=colors,
                        line=dict(color=line_colors, width=line_widths)),
            hovertext=hovers, hoverinfo="text",
        ))
        for (node_id, _), x, y in zip(entries, xs, ys):
            first = depth_memo[node_id] == 0
            fig.add_annotation(
                x=x, y=y, xref="x", yref="y", xanchor="right" if first else "left",
                yanchor="middle", xshift=-LABEL_XSHIFT if first else LABEL_XSHIFT,
                showarrow=False, align="right" if first else "left",
                text=_wrap_label(node_label(node_id), 16),
                font=dict(size=10, color=TL_INK_SECONDARY),
            )

    # Dummy legend-only entries -- the real node traces above are showlegend=False because
    # their marker colour varies per point (state or hollow), which Plotly's legend swatch
    # doesn't reliably reflect; a single-point proxy trace at (None, None) (truly empty
    # x=[]/y=[] renders NO legend entry at all, verified against this exact Plotly/kaleido
    # version) is the robust way to explain an encoding regardless of that.
    #
    # BOTH encodings get a legend, in two titled groups: shape (kind) and fill (state). The
    # fill half used to be missing entirely, left to the page caption to explain in words --
    # which made this the only chart on the page using the Delivered/In use/Potential palette
    # without saying so on the chart itself, and the only way to tell a hollow node from a
    # filled one was to already know. Only the states actually PRESENT in this tree are
    # listed, so the legend never advertises a colour that isn't on screen.
    for kind, symbol in _LINEAGE_KIND_SYMBOLS.items():
        fig.add_trace(go.Scatter(
            x=[None], y=[None], mode="markers", name=kind, showlegend=True,
            legendgroup="kind", legendgrouptitle_text="Shape = kind",
            marker=dict(symbol=symbol, size=11, color=TL_INK_SECONDARY),
        ))

    # A neutral "circle" swatch for both non-default grades -- the suffix reads the same way
    # regardless of which kind shape it's layered onto, so the legend doesn't need one swatch
    # per kind x grade combination. Listed only for grades actually present (same rule as the
    # state/relation groups below), in kd.GAIN_COLLAB_LEVELS' own order.
    collab_present = {node_collab_level(node_id) for node_id in all_node_ids}
    for level in GAIN_COLLAB_LEVELS:
        if not level or level not in collab_present:
            continue
        fig.add_trace(go.Scatter(
            x=[None], y=[None], mode="markers", name=level, showlegend=True,
            legendgroup="collab", legendgrouptitle_text="Marker = collaboration",
            marker=dict(symbol="circle" + _LINEAGE_COLLAB_SYMBOL_SUFFIX[level], size=11,
                        color=TL_INK_SECONDARY),
        ))

    states_present = {node_kind_state(node_id)[1] for node_id in all_node_ids}
    for state in STATE_ORDER:
        if state not in states_present:
            continue
        fig.add_trace(go.Scatter(
            x=[None], y=[None], mode="markers", name=GAIN_STATE_LABELS.get(state, state),
            showlegend=True, legendgroup="state", legendgrouptitle_text="Fill = state",
            marker=dict(symbol="circle", size=11, color=state_colors[state],
                        line=dict(color=TL_SURFACE, width=1.5)),
        ))
    if None in states_present:
        # "Deprecated / not tracked", not just "not tracked": most hollow nodes here are a
        # parent that was retired once its child took over (that's what an evolution chain
        # usually ENDS with), which is a result, not a missing row. Hovering the node says
        # which it is: its retirement tag, or genuinely untracked.
        fig.add_trace(go.Scatter(
            x=[None], y=[None], mode="markers", name="Deprecated / not tracked",
            showlegend=True, legendgroup="state", legendgrouptitle_text="Fill = state",
            marker=dict(symbol="circle", size=11, color=TL_SURFACE,
                        line=dict(color=TL_BASELINE, width=2)),
        ))

    # Arrow colour/head = which KIND of lineage this is. Listed only for the relations
    # actually drawn, same rule the state half of the legend follows: never advertise an
    # encoding that isn't on screen. The swatch is a short line in the edge's own colour --
    # a marker swatch would say nothing about an arrow.
    relations_present = [r for r in (LINEAGE_REPLACED, LINEAGE_LED_TO)
                         if any(edge_relation.get(e, LINEAGE_LED_TO) == r for e in edges)]
    for relation in relations_present:
        style = _LINEAGE_EDGE_STYLE[relation]
        fig.add_trace(go.Scatter(
            x=[None], y=[None], mode="lines", name=style["label"], showlegend=True,
            legendgroup="edge", legendgrouptitle_text="Arrow: older → newer",
            line=dict(color=edge_colors[relation], width=2.5),
        ))

    tick_positions = list(range(max_depth + 1))
    tick_labels = [_depth_col_label(d) for d in tick_positions]
    fig.update_xaxes(
        range=[-0.9, max_depth + 0.9], tickvals=tick_positions, ticktext=tick_labels,
        showgrid=True, gridcolor=TL_GRID, zeroline=False,
        tickfont=dict(size=11, color=TL_INK_SECONDARY),
    )
    # Nodes occupy y 0 .. max_rows-1 (see the spreading pass above), so the padding is half a
    # row on each side -- enough to keep a 2-3 line wrapped label off the plot edge, without
    # the extra blank row top and bottom that `[-1, max_rows + 1]` used to leave: with only 3
    # chains in the tree that was a third of the plot height sitting empty above the first row.
    fig.update_yaxes(visible=False, range=[-0.6, max_rows - 0.4])
    fig.update_layout(
        **base_layout("Lineage: development evolution",
                      width=max(700, round(260 * (max_depth + 1.8))),
                      # +170px of fixed overhead on top of the rows themselves: the title band
                      # and, below the plot, a legend that is now 2 titled groups stacked as
                      # columns (see the proxy traces above) rather than 2 flat swatches. Sized
                      # for it explicitly -- a legend that tall otherwise eats into the plot
                      # area instead of sitting under it, squashing a 3-row tree to half the
                      # figure.
                      height=max(440, 170 + 70 * max_rows)),
        margin=dict(l=20, r=70, t=70, b=70),
        # Bottom, not top -- a top legend collides with the title text at the left (both
        # compete for the same narrow top band); the bottom has nothing else in it.
        legend=dict(orientation="h", yanchor="top", y=-0.12, xanchor="center", x=0.5),
    )
    return fig


# --- CV page ------------------------------------------------------------------------------

def fig_cv_projects_trend(trend):
    """Projects per reporting year: total in the period vs delivered with a final report,
    so growth in raw workload and in what actually shipped are both visible at a glance --
    the year-by-year table's own first two rows, redrawn as a trend instead of read off a
    column at a time."""
    labels = trend.get("labels", [])
    colors = TL_PALETTE_DARK if _DARK else TL_PALETTE
    fig = go.Figure()
    if labels:
        subtitle = f"{sum(trend['delivered'])} delivered of {trend['projects_distinct']} across {len(labels)} years"
        for key, name, color in (("projects_total", "Projects in the period", colors[0]),
                                  ("delivered", "Delivered with a final report", colors[2])):
            fig.add_trace(go.Bar(
                x=labels, y=trend[key], name=name,
                marker=dict(color=color, cornerradius=4),
                text=trend[key], textposition="outside", textfont=dict(color=TL_INK_SECONDARY, size=11),
            ))
        fig.update_xaxes(showgrid=False)
        fig.update_yaxes(title_text="Projects", showgrid=True, gridcolor=TL_GRID)
    else:
        subtitle = None
        _empty(fig, "No reporting periods yet")
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
    fig.update_layout(
        **base_layout("Projects by year", width=540, height=380, bgcolor=TL_SURFACE,
                      font_color=TL_INK_PRIMARY, subtitle=subtitle),
        barmode="group",
        # Bottom, not top -- a top legend competes with the title/subtitle for the same
        # narrow band above the bars; the bottom has nothing else in it.
        legend=dict(orientation="h", yanchor="top", y=-0.15, xanchor="center", x=0.5),
    )
    return fig


_PORTFOLIO_STATE_KEYS = {"Delivered": "delivered", "In use": "in_use", "Potential": "potential"}


def fig_cv_portfolio_trend(trend):
    """Tools and Special Projects started per reporting year (built-in-year for a tool,
    first-logged-year for a Special Project -- see specials_started_by_period), stacked by
    their CURRENT state: Delivered / In use / Potential, the same three-way split and colours
    as the Gains page (kd.GAIN_STATE_COLORS / kd.GAIN_STATE_LABELS) -- so it reads as the
    same question asked there ("what's actually delivered or in use"), just sliced by the
    year a thing started instead of by gain type.

    Needs `trend["portfolio"]` (cv_role_trend's gains-joined column); without it -- the gains
    workbook was locked or missing when the page loaded -- draws an empty-state message
    instead of guessing at numbers."""
    labels = trend.get("labels", [])
    portfolio = trend.get("portfolio")
    fig = go.Figure()
    if labels and portfolio:
        colors = GAIN_STATE_COLORS_DARK if _DARK else GAIN_STATE_COLORS
        for state in STATE_ORDER:
            key = _PORTFOLIO_STATE_KEYS[state]
            values = [p[key] for p in portfolio]
            fig.add_trace(go.Bar(
                x=labels, y=values, name=GAIN_STATE_LABELS[state],
                marker=dict(color=colors[state], line=dict(color=TL_SURFACE, width=1)),
                text=[v if v else "" for v in values],
                textposition="inside", insidetextanchor="middle", textfont=dict(color="white", size=11),
                hovertext=[f"<b>{GAIN_STATE_LABELS[state]}</b> — {l}<br>{v} of "
                          f"{sum(p[k] for k in _PORTFOLIO_STATE_KEYS.values())} started that year"
                          for l, v, p in zip(labels, values, portfolio)],
                hoverinfo="text",
            ))
        latest = portfolio[-1]
        subtitle = f"{latest['delivered']} delivered · {latest['in_use']} in use ({labels[-1]})"
        fig.update_xaxes(showgrid=False)
        fig.update_yaxes(title_text="Tools & Special Projects", showgrid=True, gridcolor=TL_GRID)
    else:
        subtitle = None
        _empty(fig, "Gains data unavailable — close gains.xlsx and reload" if labels else
              "No reporting periods yet")
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
    fig.update_layout(
        **base_layout("Tools & Special Projects by year", width=540, height=380, bgcolor=TL_SURFACE,
                      font_color=TL_INK_PRIMARY, subtitle=subtitle),
        barmode="stack",
        legend=dict(orientation="h", yanchor="top", y=-0.15, xanchor="center", x=0.5),
    )
    return fig


def fig_cv_turnaround_trend(trend):
    """Median turnaround by project-size band, one line per band across years -- the
    year-by-year table's per-band rows redrawn as a trend, so a band getting faster or
    slower over time is visible without comparing three separate numbers per column.
    A band with no delivered projects in a given year leaves a gap in its line rather than
    drawing a zero, which would read as "instant" instead of "no data"."""
    labels = trend.get("labels", [])
    bands = trend.get("bands", [])
    colors = TL_PALETTE_DARK if _DARK else TL_PALETTE
    fig = go.Figure()
    if labels and bands:
        latest = [(b["label"], b["median_days"][-1]) for b in bands if b["median_days"][-1] is not None]
        subtitle = (" · ".join(f"{lbl} {format_days(d)}" for lbl, d in latest) + f" ({labels[-1]})") \
            if latest else "No delivered projects with usable dates yet"
        for i, band in enumerate(bands):
            fig.add_trace(go.Scatter(
                x=labels, y=band["median_days"], mode="lines+markers",
                name=f"{band['label']} ({band['range_label']})",
                line=dict(color=colors[i % len(colors)], width=2),
                marker=dict(size=9, color=colors[i % len(colors)], line=dict(color=TL_SURFACE, width=1)),
                hovertext=[f"<b>{band['label']}</b> — {l}<br>{format_days(d)}"
                          + (f" ({n} project{'s' if n != 1 else ''})" if n else "")
                          for l, d, n in zip(labels, band["median_days"], band["n"])],
                hoverinfo="text",
            ))
        fig.update_xaxes(showgrid=False)
        fig.update_yaxes(title_text="Median turnaround (days)", showgrid=True, gridcolor=TL_GRID)
    else:
        subtitle = None
        _empty(fig, "No turnaround data yet")
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
    fig.update_layout(
        **base_layout("Turnaround by project size, by year", width=1100, height=400, bgcolor=TL_SURFACE,
                      font_color=TL_INK_PRIMARY, subtitle=subtitle),
        legend=dict(orientation="h", yanchor="top", y=-0.15, xanchor="center", x=0.5),
    )
    return fig


def fig_category_share_trend(trend, category_colors):
    """fig_category_share_stacked's question -- what share of logged hours went to each
    Category -- redrawn across every reporting period instead of just the one selected, so a
    shift in the workload/capacity mix (more tool-building, say, at the expense of project
    work) shows up as a trend. Stacked to 100% per year (percent, not raw hours) so every
    bar is the same height and the MIX is what's being compared, not how much was logged
    overall -- the same reading fig_category_share_stacked gives for one period, just one
    bar per year instead of one bar for the whole period. Legend sits to the right, vertical,
    the same as fig_category_weekly_distribution's own many-category legend -- a horizontal
    one above the plot has nowhere to go with this many categories but to wrap into rows that
    crowd the title/subtitle above the bars."""
    labels = trend.get("labels", [])
    categories = trend.get("categories", [])
    fig = go.Figure()
    if labels and categories:
        latest = sorted(((c["name"], c["pct"][-1]) for c in categories), key=lambda nc: -nc[1])
        top_name, top_pct = latest[0]
        subtitle = f"{labels[-1]}: {top_name} leads at {top_pct:.0f}%"
        for cat in categories:
            name, hours, pct = cat["name"], cat["hours"], cat["pct"]
            fig.add_trace(go.Bar(
                x=labels, y=pct, name=name, width=0.6,
                marker=dict(color=category_colors.get(name, TL_INK_MUTED), line=dict(color=TL_SURFACE, width=1)),
                text=[f"{p:.0f}%" if p >= 8 else "" for p in pct],
                textposition="inside", insidetextanchor="middle", textfont=dict(color="white", size=9),
                customdata=list(zip([format_hm(v) for v in hours], pct)),
                hovertemplate=f"<b>{name}</b><br>" + "%{x}: %{customdata[0]} (%{customdata[1]:.0f}%)<extra></extra>",
            ))
        fig.update_xaxes(showgrid=False)
        fig.update_yaxes(title_text="% of hours logged", range=[0, 100], showgrid=True, gridcolor=TL_GRID)
    else:
        subtitle = None
        _empty(fig, "No hours logged yet")
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
    fig.update_layout(
        **base_layout("Category share of hours, by year", width=1100, height=420, bgcolor=TL_SURFACE,
                      font_color=TL_INK_PRIMARY, subtitle=subtitle),
        barmode="stack", legend=dict(x=1.02, y=1, xanchor="left"),
    )
    return fig


# The three states a skill can be in across eras, ordered weakest to strongest. One hue plus a
# neutral, not three hues: this is a magnitude question ("how much was it used"), and each
# state also carries its own marker shape, so it never depends on colour alone.
CV_SKILL_STATES = ["not used", "basic", "used"]
CV_SKILL_SYMBOLS = {"not used": "line-ew", "basic": "circle-open", "used": "circle"}


def fig_cv_skill_matrix(skill_matrix, title="What each era was built on"):
    """Skills down the side, career eras across the top, one marker per cell: used, used at a
    basic level, or not used. The point is the diagonal it draws -- wet-lab and genomics
    giving way to pipelines and user support -- so the rows are ordered by when a skill
    was last in use rather than alphabetically."""
    rows = [dict(r) for r in (skill_matrix or [])]
    fig = go.Figure()
    if not rows:
        _empty(fig, "No skill matrix recorded yet")
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
        fig.update_layout(**base_layout(title, width=700, height=260))
        return fig

    # Union across every row, not just row 0 -- a skill added after a new era column, or an
    # era column added to some rows but not others, must not silently vanish from the chart.
    eras = []
    for row in rows:
        for key in row:
            if key != "skill" and key not in eras:
                eras.append(key)
    normal = (TL_PALETTE_DARK if _DARK else TL_PALETTE)[0]
    colors = {"used": normal, "basic": normal, "not used": TL_BASELINE}

    def state_of(row, era):
        value = str(row.get(era, "")).strip().lower()
        return value if value in CV_SKILL_STATES else "not used"

    def rank(row):
        # Last era a skill was in use, then how many eras it spans -- current skills first.
        in_use = [i for i, era in enumerate(eras) if state_of(row, era) != "not used"]
        return (max(in_use) if in_use else -1, len(in_use))

    rows.sort(key=rank)
    labels = [_wrap_label(str(r.get("skill", "")), 30) for r in rows]

    for state in CV_SKILL_STATES:
        xs, ys, hovers = [], [], []
        for row, label in zip(rows, labels):
            for era in eras:
                if state_of(row, era) != state:
                    continue
                xs.append(era)
                ys.append(label)
                hovers.append(f"<b>{row.get('skill', '')}</b><br>{era}: {state}")
        if not xs:
            continue
        fig.add_trace(go.Scatter(
            x=xs, y=ys, mode="markers", name=state,
            marker=dict(symbol=CV_SKILL_SYMBOLS[state], size=17, color=colors[state],
                        line=dict(color=colors[state], width=2)),
            hovertext=hovers, hoverinfo="text",
        ))

    # Both axes pinned for the same reason as the career timeline: era columns left to trace
    # order come out shuffled, and an era axis out of chronological order is just wrong.
    fig.update_xaxes(side="top", showgrid=True, gridcolor=TL_GRID,
                     categoryorder="array", categoryarray=eras,
                     tickfont=dict(size=14, color=TL_INK_SECONDARY))
    fig.update_yaxes(showgrid=True, gridcolor=TL_GRID,
                     categoryorder="array", categoryarray=labels,
                     tickfont=dict(size=14, color=TL_INK_SECONDARY))
    fig.update_layout(
        **base_layout(title, width=820, height=max(340, 130 + 40 * len(rows))),
        margin=dict(l=10, r=20, t=110, b=20),
        legend=dict(orientation="h", yanchor="bottom", y=1.1, xanchor="right", x=1,
                    font=dict(size=14)),
    )
    return fig


# --- Time tracker: the week calendar ---------------------------------------------------------
# The one chart on the Time Tracker page. Everything else there is a table, on purpose: the
# calendar answers "when did the day actually go", and a grid of numbers answers "how much
# went where" -- two different questions, and a stacked bar trying to do both would answer
# neither. Blocks are drawn from kpi_data.entry_segments, which has already cut anything
# crossing midnight into one block per day and packed overlapping blocks into lanes.

DAY_NAMES = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]

# The share of a day column the blocks use (the rest is the air between days). A lane is
# this divided by the number of lanes in the block's cluster, less LANE_GAP so two
# side-by-side blocks are separated by surface rather than by touching edges.
COLUMN_WIDTH = 0.88
LANE_GAP = 0.04
# The planned wash sits a touch wider than the tracked blocks, so a tracked stretch always
# reads as sitting ON a calendar event rather than beside it.
PLANNED_WIDTH = 0.94
# Pixels per hour shown, and the clamp around it. These describe the PLOT AREA, not the whole
# figure: the chart's own top/bottom margins (title block + day headers above, legend below)
# are added on afterwards. Keeping the two separate is not cosmetic -- the label thresholds
# below are derived from pixels per MINUTE, and measuring that against the full figure height
# counts ~170px of margin as if blocks were drawn in it, which inflates the real figure by
# ~1.3x and makes every cutoff that much too permissive (a label gets promised, then Plotly's
# own uniformtext hides it for not fitting -- exactly the failure the thresholds exist to
# prevent). Raising the per-hour rate alone would also do nothing for a week running past
# midnight, which already pinned the old ceiling -- so the clamp moves with it.
PX_PER_HOUR = 60
MIN_PLOT_HEIGHT = 480
MAX_PLOT_HEIGHT = 1400
# The hours the week calendar always shows, in minutes from midnight. Content outside them widens
# the window, content inside them never narrows it: a window fitted to the content alone leaves a
# timer started before the first thing on the calendar off the chart.
DAY_WINDOW_START = 8 * 60
DAY_WINDOW_END = 20 * 60
# What fig_week_calendar reserves above and below the plot area. Hoisted out of the
# update_layout call at the bottom so the pixels-per-minute maths can subtract them; the two
# must stay in step, which is why they are named here rather than written twice.
MARGIN_TOP = 110
# The top margin when show_title=False suppresses the in-figure title+subtitle entirely (the
# Planner draws its own heading above the chart instead -- see that parameter's docstring).
# With no title to reserve room for, only the day headers (xaxis side="top" ticktext, two
# lines) need space above the plot. MEASURED via kaleido, not estimated, the same way
# LABEL_PX_NEEDED was: rendered a title-less figure at a sweep of candidate margins and
# measured the header's own rendered ink (a PNG pixel scan, not the SVG text-node geometry --
# Plotly's tick-label placement here turned out to ignore margin.t below a floor rather than
# scale with it, which only showed up by looking at where the text actually landed) across
# both themes, two real weeks, and both the sidebar-closed (1120px) and sidebar-open (820px,
# MIN_SUPPORTED_CHART_PX) widths -- identical in every case, confirming the header's own
# height is pure font geometry, independent of width/content/theme. 44 is the exact flush
# point: below it the header's second line draws PAST the plot's top edge (Plotly does not
# clip an unclipped "above"-layer element to a too-small margin, it just overlaps), and at or
# above it the header sits a fixed 4px clear of the gridline with no overlap. 48 is that
# floor plus 4px of deliberate headroom -- MARGIN_TOP's own ~62px beyond this is exactly what
# the title+subtitle text block (and the gap automargin held around it) was costing.
MARGIN_TOP_NO_TITLE = 48
# MARGIN_TOP/MARGIN_TOP_NO_TITLE above were both measured for a TWO-line day header (day name
# + one hours span). The day header can now draw a THIRD line (see planned_day_hours in
# fig_week_calendar) whenever any day in the figure has planned hours to show under
# kind="tracked" -- a taller header needs a taller margin, so these two are the three-line
# counterparts, each independently re-measured (never estimated by adding "one more line's
# worth" to the figures above -- the two-line floor of 44 taught this project not to trust
# that kind of arithmetic).
#
# MARGIN_TOP_NO_TITLE_3LINE was measured the SAME way as MARGIN_TOP_NO_TITLE: a kaleido PNG
# pixel scan (cropped to day 0's own column, clear of the day-separator shapes, which a
# full-width scan would otherwise misread as "header ink" at every candidate) across both
# themes, two real weeks, both the week and single-day (days=[0]) view, and both the
# sidebar-closed (1120px) and sidebar-open (820px, MIN_SUPPORTED_CHART_PX) widths -- 56
# overlaps, 57 is clean in every one of those cases, confirming the header's own height is
# still pure font geometry, independent of width/content/theme, for three lines as much as
# two. 61 is that flush point plus the same 4px deliberate headroom MARGIN_TOP_NO_TITLE used.
#
# MARGIN_TOP_3LINE needed a DIFFERENT check: the pixel-scan-for-plot-overlap method above
# doesn't apply here, because with show_title=True the collision risk isn't the header
# bleeding into the plot -- it's the header colliding with the TITLE+SUBTITLE block sitting
# above it (automargin keeps the header itself pinned a fixed distance above the plot
# regardless of margin.t; a too-small margin squeezes the title block down into the header
# instead). Confirmed by rendering and looking, not by the plot-overlap scan -- but unlike the
# NO_TITLE case above, this is NOT a frozen-floor-then-clean-break transition: a re-measurement
# directly off the SVG's own header/subtitle text y-coordinates found the gap between them
# widens CONTINUOUSLY, by about 1 CSS px per 1-unit margin increase, with no sharp single-pixel
# flush point. At 89 "Mon 21" reads as sitting on the subtitle text (gap under 1px); at 90 the
# gap is already real but still thin (~3 CSS px) -- "clean" in the sense that it is
# unambiguously positive, not in the sense that it reads comfortable. That matches what
# happened next: the gap only widens to ~7px by 94, which read too tight regardless, and the
# value that actually shipped is MARGIN_TOP_3LINE = MARGIN_TOP below, not 90 or 94. The
# single-day view never shows this collision at any margin (its one header column is centered
# well clear of the subtitle's own text, which is as far as it reaches), which is why the week
# view -- day 0's column sitting immediately right of the subtitle -- is the one that has to
# be checked.
#
# First shipped at 90 + a 4px headroom (94, matching MARGIN_TOP_NO_TITLE_3LINE's own
# convention) -- that gap read too tight in the live app ("make it a bit higher"). Rendered it
# side by side against the EXISTING two-line header's own gap (MARGIN_TOP=110, whose own flush
# point sits around 84-86 -- a much larger ~24px of headroom than the 4px used here, not
# itself documented as deliberate but clearly the look the two-line header already has): at 94
# the gap visibly reads tighter than the two-line case; at 110 the two are indistinguishable.
# Set to MARGIN_TOP's own value rather than a new number, so a planned day's header gets the
# exact same breathing room as every other day already has, not a second, slightly different
# one -- comfortably past the point where the gap is still just a few px wide (there is no
# single "flush point" to clear here, see the note above; 110 is well into the range where the
# transition has long since widened to a gap that reads as clearly separate).
MARGIN_TOP_NO_TITLE_3LINE = 61
MARGIN_TOP_3LINE = MARGIN_TOP
# The planned line's own font size (the tracked line above it is an inherited 11px) -- smaller
# than the tracked span so the two don't read as two tracked totals stacked on top of each
# other; paired with TL_INK_MUTED (dimmer than this axis's own TL_INK_SECONDARY tickfont) at
# the call site.
PLANNED_HEADER_FONT_SIZE = 10
MARGIN_BOTTOM = 60
# The same for the sides. These matter for the LABEL WIDTH budget the way the top/bottom
# pair matters for the height one: blocks are drawn in the plot area, so the pixels a
# column actually gets are the chart's width less these two, not the chart's width.
MARGIN_LEFT = 60
MARGIN_RIGHT = 20
# A block shorter than this draws no inline label -- there is no room for text that isn't
# clipped, and the tooltip carries it instead. fig_week_calendar computes the actual cutoff,
# in minutes, from the pixels-per-minute this specific chart ends up with.
# LABEL_PX_NEEDED is the floor below which Plotly's own uniformtext(mode="hide") drops a 10px
# insidetext label. It is CALIBRATED against this chart rather than reasoned about: a sweep of
# candidate values, each rendered to SVG via kaleido over real weeks, counting labels this
# code asked for against <text class="bartext"> nodes Plotly actually drew. 19 is the smallest
# value at which those two numbers agree -- nothing is promised and then silently eaten. Note
# it does NOT match the 17px an isolated one-bar test gives: under uniformtext every inside
# label in the figure shares one font size, so a block's label can be dropped over a DIFFERENT
# block's text, and only a whole-figure measurement catches that.
# LABEL_MIN_MINUTES_FLOOR is a backstop so the computed cutoff never promises a label at a
# duration uniformtext would eat anyway.
LABEL_PX_NEEDED = 19
LABEL_MIN_MINUTES_FLOOR = 10
# --- the label WIDTH budget -----------------------------------------------------------------
# How long a label may be is a question about PIXELS, not about characters, and the pixels a
# block gets depend on how wide the chart ends up -- which this module cannot see: the page
# draws it with width="stretch", so the real width is the browser window less whatever the
# Streamlit sidebar is taking. Measured on this dashboard, the sidebar costs ~300px: a 1280px
# window gives a 1120px chart with it closed and 820px with it open. A cap calibrated at one
# of those is simply wrong at the other -- at 820px the old flat 20-character cap promised 25
# labels on the live 2026-12-07 week and Plotly drew 17, hiding 8 outright (and 21 promised /
# 14 drawn the week before), while at 1120px and up the same cap was exact.
#
# So the budget is computed instead, from a declared NARROWEST SUPPORTED WIDTH: everything
# below is sized so that at this width every promised label still fits its own block at full
# size, which makes a wider chart automatically safe too (it only ever leaves labels shorter
# than they could have been -- the harmless direction, since a truncated label that shows
# beats a complete one the renderer eats).
#
# 820 is the sidebar-open measurement above, i.e. the narrowest the chart gets on a 1280px
# laptop screen, which is the smallest window this dashboard is actually used in.
MIN_SUPPORTED_CHART_PX = 820
# Plotly's own padding between a bar's edge and its inside label (TEXTPAD in bar/plot.js),
# applied on BOTH sides, and matched by the planned layer's own label padding=3.
LABEL_PAD_PX = 3
# Pixels per character for the 10px inside-bar font. MEASURED, not estimated: Plotly sizes an
# annotation's background <rect> to the renderer's own text bounding box, so rendering each
# real label as an annotation through kaleido and reading that rect's width gives the exact
# width Plotly will use when it decides whether the label fits. Over the 196 labels of 13+
# characters that actually occur in the live data (every project / description / major task
# in time_entries.csv plus every calendar event title), px-per-character came out at a median
# of 4.6 and a maximum of 5.64 ("Meetings/Comms" -- short words, wide glyphs). 5.7 rounds
# above that maximum, so the cap holds for the widest-glyph label in the corpus rather than
# for an average one. Plotly will still shrink a label to 0.9x before giving up on it, so
# that 10% is left as unused headroom against this estimate instead of being spent.
LABEL_PX_PER_CHAR = 5.7
# Below this there is no room for a word, let alone a truncated one, so the block draws no
# label at all and the tooltip carries it -- rather than a single letter and an ellipsis.
LABEL_MIN_CHARS = 4
# A second line (the description, under the project) needs the first line's own px plus
# another text row -- no second helping of padding, since that's only paid once per block.
# Calibrated the same way: 12px for the extra row, rather than a repeat of the first line's
# own budget, is the smallest that keeps promised and drawn labels in step.
LABEL_EXTRA_LINE_PX = 12
# The planned layer needs its own, stricter version of the same cutoff. Its blocks are layout
# shapes, and a shape's label is outside uniformtext's reach -- so where a tracked block that
# cleared LABEL_PX_NEEDED but still didn't fit had its label quietly hidden, a planned one
# would just draw it spilling over the edges. Nothing backstops this number, so it has to be
# the real height: ~12px for a 10px line plus the label's 3px padding top and bottom.
PLANNED_LABEL_PX_NEEDED = 18
# The wash carries two different things now: the work calendar's own events (the original, and
# what a block that doesn't say is read as) and the Planner page's own timed blocks, arriving
# via kd.planner_wash_blocks. They have to be told apart at a glance, and NOT by a palette hue
# -- the wash sits deliberately outside the colour-means-category system the bars above it use
# (see _add_planned_layer), so a hue here would claim planned time is another category to
# compare Projects and categories against. Two low-opacity greys would not tell them apart
# either. What is left is fill, edge and the printed name, and all three are used: the calendar
# keeps its neutral ink wash and solid edge, and a planner block takes an accent TINT with a
# DASHED edge and an accent label -- the accent being the app's one established blue
# (TL_ACCENT), already what the month grid marks "today" with, rather than a new hue invented
# here.
PLANNED_KIND_DEFAULT = "calendar"
# The dash as an explicit pattern rather than Plotly's named "dash": on a box only ~17px tall
# the named pattern draws two or three long strokes per side and reads as a broken box rather
# than a dashed one -- the same thing fig_planner_month's own event chips ran into.
PLANNER_EDGE_DASH = "3px,2px"


def _planned_styles():
    """Fill / edge / dash / label colour / legend name, per wash kind.

    Built per call rather than held as a module-level dict: set_theme() swaps every TL_*
    colour wholesale via globals(), so a dict built at import would freeze whichever theme
    happened to be loaded first and go on painting light-theme washes on a dark page.

    `rank` is the legendrank each kind's own swatch gets. Both sit below the traces' default
    1000 so the wash swatches stay ahead of the coloured groups, and the calendar keeps the
    first slot it had when it was the layer's only swatch."""
    return {
        "calendar": dict(fill=_rgba(TL_INK_SECONDARY, 0.13),
                         edge=_rgba(TL_INK_SECONDARY, 0.40), dash="solid",
                         ink=TL_INK_SECONDARY, name="Planned (calendar)", rank=500),
        "planner": dict(fill=_rgba(TL_ACCENT, 0.13),
                        edge=_rgba(TL_ACCENT, 0.55), dash=PLANNER_EDGE_DASH,
                        ink=TL_ACCENT, name="Planned (your plan)", rank=501),
    }


def _planned_kind(block):
    """The normalized "kind" of one `planned`-list block -- a plain dict, as every caller's
    own list holds them (kpi_calendar.planned_blocks / kd.planner_wash_blocks), never a
    pandas Series, so a plain `(block or {}).get(...)` is safe here (see _add_planned_layer's
    own per-row resolution for the pd.isna-flavoured version it needs against a DataFrame
    row instead, and why: bool(nan) is True, so `nan or ""` would yield the nan itself)."""
    return str((block or {}).get("kind") or "").strip() or PLANNED_KIND_DEFAULT


def _planned_kinds(planned):
    """The distinct wash kinds in a `planned` list, resolved exactly as _add_planned_layer
    resolves them -- so "how many legend swatches will the wash contribute" can be answered
    without drawing it. fig_week_calendar's showlegend needs that count rather than a bare
    "is there a wash at all": with two kinds on screen the legend earns its place even when
    the tracked blocks are all one colour group, which `bool(planned)` could not say."""
    return {_planned_kind(b) for b in (planned or [])}


def _truncate(text, max_chars):
    """Cut a block label to what its lane can hold. Narrower lanes get shorter labels rather
    than labels that get hidden for not fitting -- half a title beats no title, until the
    lane is too narrow even for that and nothing beats one letter and an ellipsis."""
    text = str(text or "").strip()
    if max_chars < LABEL_MIN_CHARS:
        return ""
    if not text or len(text) <= max_chars:
        return text
    return text[:max(max_chars - 1, 1)].rstrip() + "…"


def _label_chars(px_per_x, span, lanes):
    """How many characters one lane's label may carry, at MIN_SUPPORTED_CHART_PX.

    `px_per_x` is how many pixels one x-axis unit (one day column, headers to headers) is
    worth at that width; `span` is the layer's own share of a column (COLUMN_WIDTH for the
    tracked blocks, PLANNED_WIDTH for the planned wash). The lane arithmetic mirrors what is
    actually DRAWN -- `span / lanes` LESS LANE_GAP, floored at 0.04, exactly as seg["_width"]
    and the planned shape's x1 - x0 are computed -- because a budget measured against the
    un-gapped `span / lanes` quietly over-credits every multi-lane block by the gap it never
    gets to use.

    Both layers go through this one function on purpose: they sit side by side on the same
    chart and used to truncate by two unrelated magic numbers, which is how one of them
    ended up spilling its titles into the next day's column while the other was being
    silently emptied by uniformtext."""
    lane_px = max(span / max(int(lanes), 1) - LANE_GAP, 0.04) * px_per_x
    return int((lane_px - 2 * LABEL_PAD_PX) / LABEL_PX_PER_CHAR)


def _calendar_label_fields(row):
    """The (column, text) pairs a block's face is built from, in face order -- at most two.

    THE single source for the face's priority rule, so nothing has to re-spell it: the lead
    (special project, else tool, whichever is set -- special leads when BOTH are, since it's
    the larger container and the tool is usually still visible in the hover), then project,
    then description; or the major task alone when none of those three is set. _calendar_label
    draws from this, and calendar_label_lead_field below answers "which column will actually
    be drawn first" for a caller that only needs to know that, not the text itself.

    Stays PURE on purpose -- it answers "which fields does the face draw", never "what do they
    say". A done block's "✓ " is applied by _calendar_label itself, from an opt-in `_done` flag
    on the row, never by writing into a tag column at all -- the mark can then never change
    what a block groups/colours as (see fig_week_calendar's own color_by, which reads a plain
    `project`/`category` column directly, not this lead field)."""
    lead = next(((col, str(row.get(col) or "").strip()) for col in ("special_project", "tool")
                 if str(row.get(col) or "").strip()), None)
    pairs = [p for p in (lead,
                         ("project", str(row.get("project") or "").strip()),
                         ("description", str(row.get("description") or "").strip()))
             if p and p[1]]
    if pairs:
        return pairs[:2]
    major_task = str(row.get("major_task") or "").strip()
    return [("major_task", major_task)] if major_task else []


def calendar_label_lead_field(row):
    """Which COLUMN _calendar_label will draw on this block's FIRST line, or None when the
    face will be blank. Kept public, documented and tested even though nothing in production
    calls it any more (the Planner's done-mark uses _calendar_label's own `_done` flag instead,
    precisely so a done block no longer needs to touch a tag column at all) -- it still answers
    the one question a future caller might need ("which field will this block's face actually
    show first"), and its own drift-guard tests are worth keeping."""
    pairs = _calendar_label_fields(row)
    return pairs[0][0] if pairs else None


def _calendar_label(row, max_chars, drawn_minutes, two_line_minutes):
    """What a tracked block says on its face: the first two fields present, in the priority
    order _calendar_label_fields defines. So a block with a special project or tool leads with
    that and the project joins as a second line once the block is tall enough; a block with
    neither is unchanged -- project leads, description joins. The hover always has the full
    detail regardless, for a block too short for even one line.

    A truthy `row.get("_done")` prefixes "✓ " onto the lead line -- an opt-in flag, never a tag
    column, so marking a block done can never change what it groups/colours as. Only
    pages/10_Planner.py ever sets it (on a copy of its own segments, never kpi_charts.py's own
    data); the Time Tracker's calls carry no "_done" column at all, so row.get("_done") reads
    None there and nothing changes for it -- confirmed this is what pandas Series.get actually
    returns for a column that doesn't exist on the row at all, not assumed."""
    pairs = _calendar_label_fields(row)
    if not pairs:
        return ""
    lead_text = pairs[0][1]
    if row.get("_done"):
        lead_text = "✓ " + lead_text
    label = _truncate(lead_text, max_chars)
    if len(pairs) > 1 and drawn_minutes >= two_line_minutes:
        label += "<br>" + _truncate(pairs[1][1], max_chars)
    return label


def _selection_outline(kinds_ids, selected, base_color, base_width):
    """Per-point marker-line colour and width: the clicked block gets a visible ring, every
    other one keeps the hairline it had. Plotly takes arrays for both, which is what lets one
    bar in a trace look different without splitting the trace in two."""
    colors, widths = [], []
    for key in kinds_ids:
        hit = selected is not None and tuple(selected) == tuple(key)
        colors.append(TL_INK_PRIMARY if hit else base_color)
        widths.append(2.5 if hit else base_width)
    return colors, widths


def _add_planned_layer(planned, px_per_min=1.0, px_per_x=1.0):
    """Planned time as a wash behind the tracked blocks -- what the week was *supposed*
    to be, with what it actually was drawn on top.

    Returns a LIST of shape dicts for the caller to extend its own accumulator with, rather
    than taking a `fig` and calling fig.add_shape() once per block directly. Plotly's add_shape
    deep-copies and re-validates the WHOLE accumulated shapes array on every call, so a loop of
    N calls costs O(N^2) -- measured on this install, 160 shapes is ~186x slower added one at a
    time than built as a plain list and assigned once via fig.update_layout(shapes=...). A real
    week with calendar events pays this twice over: once here, once for fig_week_calendar's own
    hour-grid loop just before this is called -- see that function's own shapes accumulator.

    Two things can be planned, and each block says which it is in its own optional "kind":
    "calendar" (the work calendar's own events, and what a block that doesn't say is read as)
    or "planner" (the Planner page's own timed blocks, via kd.planner_wash_blocks). They
    arrive as ONE list, not two parameters, and that is deliberate: two lists would mean two
    pack_lanes calls over data that overlaps in time, so a planner block and a meeting at the
    same hour would not lane-pack against each other and would paint over one another -- the
    exact failure the single packed wash already avoids for two double-booked meetings.

    Deliberately not a palette hue, for either kind: planned time isn't another category, and
    giving it one would say it belongs in the same comparison as Projects and Admin. Both
    get a low-opacity fill, so a tracked block always reads as sitting on top. The two are
    told apart by fill, edge and the legend name instead -- see _planned_styles.

    Overlapping events are lane-packed exactly like tracked stretches, by the same function.
    A double-booked hour is common in a real calendar -- a group meeting and a photo call at
    once -- and stacking two washes leaves the lower one's title painted over by the upper
    one's block. An event that overlaps nothing still gets the whole column.

    Drawn as layout SHAPES rather than as a bar trace, and that is the whole point: a shape is
    not a data point, so it cannot be hovered, clicked, selected, dimmed, or reported back to
    Streamlit. A trace cannot be made click-proof -- in a Plotly cartesian chart hover and
    click are the same mechanism (both resolve "which point is under the cursor" on the plot's
    drag layer, not on the drawn element), and go.Bar has no flag to opt out of selection, so
    anything hoverable here would also be clickable. With on_select="rerun" that made every
    stray click on the wash dim the whole chart and cost a server round-trip, while the wash
    deliberately overhangs the tracked blocks (PLANNED_WIDTH > COLUMN_WIDTH) and so sat in the
    way of the small blocks the click was actually aimed at.

    The cost, accepted knowingly: no hover on a calendar event. Its title is still printed on
    the block, and the "Track something from the calendar" table on the page carries every
    event's full title, span and hours.

    Positioning mirrors what go.Bar did with base/offset/width: a bar spans
    [x + offset, x + offset + width], so that arithmetic is just done here instead. Square
    corners rather than the bar's cornerradius=3 -- a shape has no corner radius, and faking
    one with an SVG arc would need a radius in data units, which on an axis where x counts
    days and y counts minutes cannot be round in both directions at once.

    `px_per_x` is how many pixels one day column is worth at MIN_SUPPORTED_CHART_PX, and is
    only used for the label truncation below -- through the same _label_chars the tracked
    blocks' own cap goes through, so the two layers truncate alike in whichever view is on
    screen and under one shared minimum-width guarantee. It is passed in rather than worked
    out here because it depends on how many columns are being drawn, which fig_week_calendar
    knows and this function does not.
    """
    if not planned:
        return []
    packed = pack_lanes(pd.DataFrame(planned))
    planned_drawn = drawn_minutes(packed)
    styles = _planned_styles()
    # Which kinds have already put a swatch in the legend. One per KIND, not one for the whole
    # layer as it was when the wash only ever drew calendar events -- otherwise the first block
    # drawn carries the only swatch and whichever kind it happens to be names both.
    legended = set()
    label_min_minutes = max(LABEL_MIN_MINUTES_FLOOR,
                            math.ceil(PLANNED_LABEL_PX_NEEDED / max(px_per_min, 1e-9)))
    shapes = []
    for idx, row in packed.iterrows():
        # "kind" is OPTIONAL: kpi_calendar.planned_blocks has never set it, so an all-calendar
        # list has no such column at all (.get -> None) and a MIXED one leaves the calendar
        # rows as NaN. Both have to fall back to "calendar" -- and NaN is why this is pd.isna
        # rather than the usual `str(x or "")`: bool(nan) is True in Python, so `nan or ""`
        # evaluates to the nan itself and str() then yields the literal "nan". That still
        # picked the right STYLE (styles.get("nan") falls back), but it put those blocks in a
        # legendgroup of their own -- so a list holding both an unlabelled block and an
        # explicit kind="calendar" one drew the swatch twice. Same trap as kd._key_text's.
        raw_kind = row.get("kind")
        kind = ("" if raw_kind is None or pd.isna(raw_kind)
                else str(raw_kind).strip()) or PLANNED_KIND_DEFAULT
        style = styles.get(kind) or styles[PLANNED_KIND_DEFAULT]
        lanes = max(int(row["lanes"]), 1)
        lane_width = PLANNED_WIDTH / lanes
        x0 = row["day"] - PLANNED_WIDTH / 2 + row["lane"] * lane_width
        y0 = row["start_min"]
        shapes.append(dict(
            # "below", NOT "between", even though "between" is what this layer's job actually
            # describes (above the hour grid, under the tracked bars). Plotly 6.9.0 will not
            # re-render a "between"-layer shape when its legend swatch is clicked: it sets
            # visible="legendonly" on the shape and then leaves the ink on screen, so the
            # swatch below looks clickable and does nothing. Verified in a real browser against
            # all three layers -- "above" and "below" both toggle, "between" alone is dead.
            # "below" is beneath the hour GRID too, which is why fig_week_calendar draws that
            # grid as shapes ahead of this call rather than as yaxis gridlines: shapes paint in
            # insertion order, so the wash still covers the hour lines exactly as it did.
            type="rect", xref="x", yref="y", layer="below",
            x0=x0, x1=x0 + max(lane_width - LANE_GAP, 0.04),
            y0=y0, y1=y0 + planned_drawn.loc[idx],
            fillcolor=style["fill"],
            line=dict(color=style["edge"], width=1, dash=style["dash"]),
            # Truncated to what the lane can hold IN PIXELS, through the same _label_chars
            # the tracked blocks use -- measured off PLANNED_WIDTH, which is this layer's own
            # geometry, not COLUMN_WIDTH's. Left full, a half-width lane fits no title at all,
            # which is how a double-booked hour ends up with two boxes of overspilling text.
            # This layer has no safety net at all: the trace version could lean on
            # uniformtext(mode="hide") to drop a label that still didn't fit, but a shape
            # label is outside that and simply draws over the neighbouring column instead --
            # so label_min_minutes and this truncation are the whole guard.
            label=dict(
                text=(_truncate(row["title"], _label_chars(px_per_x, PLANNED_WIDTH, lanes))
                      if row["end_min"] - row["start_min"] >= label_min_minutes else ""),
                font=dict(size=10, color=style["ink"]),
                # Matches where the bar put it: pinned to the block's start (the top, on this
                # downward axis) and centred across the lane, not ragged against its left edge.
                textposition="top center", padding=3),
            # One legend swatch per KIND, not one per event and not one for the whole layer.
            # Plotly draws a shape's legend item from the shape itself, so the first block of
            # each kind carries that kind's name and the rest join its legendgroup silently --
            # and toggling one swatch hides every block of that kind, and only that kind.
            # legendrank below the traces' default 1000 keeps these swatches first, where being
            # the first trace added used to put the single one.
            name=style["name"], legendgroup=f"__planned_{kind}__",
            showlegend=(kind not in legended), legendrank=style["rank"],
        ))
        legended.add(kind)
    return shapes


def fig_week_calendar(segments, week_start, color_by="category", colors=None,
                      now=None, title=None, height=None, planned=None, selected=None,
                      days=None, kind="tracked", show_title=True, subtitle_note=None):
    """The week as a calendar grid: one column per day, time of day down the side, one
    rounded block per tracked stretch, colored by `color_by` ("category" or "project").

    `colors` maps a `color_by` value to a hex from the dashboard's own validated palette, so
    a category is the same color here as it is in every chart on the Overview page. A value
    with no entry in it falls back to the muted ink rather than to a generated hue.

    `now` is what entry_segments uses to close a still-running entry's open end, so a timer
    that is still going is drawn growing toward it -- there is no separate "now" rule on the
    chart itself; the top edge of a running block already is "now" while one is tracking, and
    idle there is nothing for a rule to mark.

    `planned` is the wash behind everything, so the week reads as "this is what was meant to
    happen, and this is what did". ONE list, carrying both kinds of planned time: whatever
    kpi_calendar.planned_blocks() returns (the work calendar's own events) and whatever
    kd.planner_wash_blocks() returns (the Planner page's own timed blocks), told apart by an
    optional "kind" on each block -- see _add_planned_layer for why they share a list rather
    than taking a parameter each, and for how the two are distinguished on screen. Neither is
    ever part of `colors`: planned time is not another category to compare against the real
    ones.

    `days` picks which of the week's columns are drawn, as weekday numbers (0 = Monday).
    The default is the whole week; passing a single day is the page's day view. It is a
    PARAMETER rather than a second figure function on purpose -- the two views are the same
    chart over a different column set, and forking it would mean every future label, height
    or hover fix had to be made twice. `segments` and `planned` are still the whole week's:
    the filtering happens here, so the day totals and the subtitle both agree with what is
    actually on screen. Expected to be contiguous (a whole week or one day);
    a gapped subset draws the days in between as empty columns rather than closing up.

    `selected` is a (kind, entry id) pair -- the block last clicked. That block gets a ring
    instead of its hairline, so the edit panel under the chart is visibly attached to a block
    rather than floating free of it.

    `kind` tags every drawn bar's own customdata/selection identity -- "tracked" for the Time
    Tracker's own blocks (the default), "planner" for the Planner page drawing its own blocks
    through this same function. It is a PARAMETER for the same reason `days` is: the two are
    the same chart over a different dataset, not two chart functions to keep in sync by hand.
    It is NOT "planned" -- that is the grey calendar-event wash (_add_planned_layer), drawn as
    layout shapes and deliberately inert; `kind` only ever applies to the clickable bar trace.

    `height` defaults to roughly a fixed number of pixels per hour SHOWN, so an hour is the
    same height whether the week spans a working day or (because something ran past midnight)
    the whole 24. A fixed height instead squashes the second case until a 30-minute block has
    no room for its own label.

    Day totals ride in the column headers and the week total in the subtitle: they are the
    numbers you read a calendar for, and they belong on the figure rather than in a caption
    under it.

    `subtitle_note` is an optional last item for the kind="tracked" subtitle (the empty-state
    one too), for a fact only the caller knows -- the Time Tracker's time-log status.

    `show_title` (default True) draws the in-figure title+subtitle as always -- the Time
    Tracker's own week/day view. Passing False suppresses BOTH entirely and shrinks the top
    margin to just what the day headers need (MARGIN_TOP_NO_TITLE, not MARGIN_TOP) -- for a
    page that draws its own heading ABOVE the chart instead (the Planner's week view, which
    sits an all-day chip row directly above the day headers and would otherwise have the
    figure's own title+subtitle wedged between the two). `title`/the day-total subtitle text
    are still computed as normal either way; only whether they're drawn changes, so a caller
    that wants the subtitle's numbers for its own caption can still read them off `segments`/
    `planned` itself the same way this function does.

    The day header's own number is `segments`' hours only -- EXCEPT for `kind="planner"`,
    where `planned`'s hours count too. Gated on `kind` rather than a new parameter: `kind`
    already tells the Planner's own call apart from the Tracker's default ("tracked"), so a
    separate flag would just be a second way to say the same thing. The two readings answer
    different questions on purpose -- on the Tracker, grey is only context and the header
    means "what I actually tracked"; on a PLANNING view the header means "how much of this
    day is already spoken for", which a meeting absolutely counts toward."""
    colors = colors or {}
    week_start = pd.Timestamp(week_start).normalize()
    days = sorted({int(d) for d in (range(7) if days is None else days) if 0 <= int(d) <= 6})
    days = days or list(range(7))
    if len(days) < 7:
        # Filtered here rather than at the call site so everything downstream -- the totals,
        # the subtitle counts, the time window the height is derived from -- describes the
        # columns actually drawn, instead of a week the viewer can only see one day of.
        if len(segments):
            segments = segments[segments["day"].astype(int).isin(days)]
        if planned:
            planned = [b for b in planned if int(b["day"]) in days]
    day_totals = {d: 0.0 for d in days}
    if len(segments):
        for day, hours in segments.groupby("day")["hours"].sum().items():
            if int(day) in day_totals:
                day_totals[int(day)] = float(hours)
    if kind == "planner" and planned:
        # Planner's week view wants the day header to read "already spoken for", not
        # "tracked" -- so a calendar meeting's hours count even on a day with no planner
        # block of its own. See the docstring above. `planned` is allowed to be a MIXED list
        # (the Time Tracker's own wash already can be, per _add_planned_layer's own contract)
        # -- a "planner"-kind block is skipped here because it is already counted through
        # `segments` above (kd.planner_wash_blocks mirrors the same blocks that produced
        # those segments); only a "calendar"-kind block's hours get added, so a day's own
        # planner time is never counted twice.
        for b in planned:
            if _planned_kind(b) == "planner":
                continue
            d = int(b["day"])
            if d in day_totals:
                day_totals[d] += float(b.get("hours") or 0)
    shown_total = sum(day_totals.values())

    # A THIRD header line, kind="tracked" only: the day's own planned total -- the grey wash
    # behind the blocks, calendar events AND Planner blocks summed TOGETHER, unfiltered by
    # kind (unlike the kind="planner" branch above, which has to skip a planner-kind block to
    # avoid double-counting it against `segments`). The Planner's own call never reaches this
    # -- its header already combines the two numbers into one ("already spoken for"), so a
    # second, tracked-only reading of the same wash would just be redundant there. Per-day so
    # a day with nothing planned draws no third line at all, rather than a row of "0h"s --
    # `header_has_planned_line` (used below to pick the figure's own top margin) is true the
    # moment ANY day in the week needs the extra room.
    planned_day_hours = {d: 0.0 for d in days}
    if kind == "tracked" and planned:
        for b in planned:
            d = int(b["day"])
            if d in planned_day_hours:
                planned_day_hours[d] += float(b.get("hours") or 0)
    header_has_planned_line = any(v > 0 for v in planned_day_hours.values())

    title = title or f"Week of {format_week_label(week_start, week_start + pd.Timedelta(6, 'D'))}"
    fig = go.Figure()

    if not len(segments) and not planned:
        span_word = "day" if len(days) == 1 else "week"
        # `kind` already tells the Time Tracker's own calls ("tracked") apart from the
        # Planner's ("planner") everywhere else in this function -- used here too, so an
        # empty Planner week doesn't tell the viewer to "start the timer".
        if kind == "planner":
            empty_subtitle = f"Nothing planned this {span_word} yet"
            empty_hint = "Add something, or schedule a task, and it shows up here"
        else:
            empty_subtitle = f"Nothing tracked this {span_word} yet"
            empty_hint = "Start the timer, or add an entry by hand, and it shows up here"
            if subtitle_note:
                empty_subtitle += f" · {subtitle_note}"
        layout = (base_layout(title, width=None, height=360, subtitle=empty_subtitle)
                 if show_title else base_layout("", width=None, height=360, subtitle=None))
        # No title/day-headers to reserve room for either way (the axes are hidden below) --
        # just a touch less top margin than the title case, to keep the empty-state text
        # roughly centred rather than pulled upward by an unused title band.
        fig.update_layout(**layout, margin=dict(l=60, r=20, t=70 if show_title else 30, b=30))
        fig.update_xaxes(visible=False)
        fig.update_yaxes(visible=False)
        _empty(fig, empty_hint)
        return fig

    seg = segments.copy()
    group_order = []
    seg["_group"] = (seg[color_by].map(lambda v: str(v or "").strip() or "(unlabelled)")
                     if len(seg) else pd.Series(dtype=object))
    # Floored so a two-minute entry is still a visible, hoverable block (and gap-aware -- see
    # drawn_minutes -- so that flooring doesn't itself invent an overlap with a later,
    # non-overlapping block and force both into narrower lanes than either needs). Only the
    # drawn height moves; `hours` -- what every total on the page is summed from -- stays exact.
    if len(seg):
        seg["_draw_min"] = drawn_minutes(seg)
        lane_width = COLUMN_WIDTH / seg["lanes"].clip(lower=1)
        seg["_width"] = (lane_width - LANE_GAP).clip(lower=0.04)
        seg["_offset"] = -COLUMN_WIDTH / 2 + seg["lane"] * lane_width
        # Groups ordered by how much of the week they account for, so the legend reads as
        # the week's own ranking and the biggest block of colour is the first swatch.
        group_order = list(
            seg.groupby("_group")["hours"].sum().sort_values(ascending=False).index)

    # Computed here, ahead of the labels and the planned layer below, because both need it:
    # the visible time window decides the chart's height, and the height is what the label
    # cutoff is derived from (see LABEL_PX_NEEDED above).
    edges = ([(seg["start_min"].min(), (seg["start_min"] + seg["_draw_min"]).max())]
             if len(seg) else [])
    edges += ([(min(b["start_min"] for b in planned), max(b["end_min"] for b in planned))]
             if planned else [])
    starts, ends = min(e[0] for e in edges), max(e[1] for e in edges)
    lo = max(0, math.floor(starts / 60) * 60 - 30)
    hi = min(1440, math.ceil(ends / 60) * 60 + 30)
    lo, hi = min(lo, DAY_WINDOW_START), max(hi, DAY_WINDOW_END)

    # The plot area is sized first and the margins added on, rather than the other way round:
    # blocks are drawn in the plot area alone, so that is what "60px per hour" has to mean and
    # what the label cutoffs below have to measure against. An explicit `height` is a whole-
    # figure number (that is what Plotly takes), so the margins come back off it here.
    # The day header draws a THIRD line (see planned_day_hours above) whenever any day in
    # this figure has planned hours to show under kind="tracked" -- which needs more room
    # than the two-line header the MARGIN_TOP/MARGIN_TOP_NO_TITLE pair was measured for, so
    # the margin is chosen by how many lines the header actually draws, not a flat constant.
    if header_has_planned_line:
        margin_top = MARGIN_TOP_3LINE if show_title else MARGIN_TOP_NO_TITLE_3LINE
    else:
        margin_top = MARGIN_TOP if show_title else MARGIN_TOP_NO_TITLE
    plot_height = (height - margin_top - MARGIN_BOTTOM if height else
                   min(max((hi - lo) / 60 * PX_PER_HOUR, MIN_PLOT_HEIGHT), MAX_PLOT_HEIGHT))
    plot_height = max(plot_height, 1)
    chart_height = int(plot_height + margin_top + MARGIN_BOTTOM)
    px_per_min = plot_height / max(hi - lo, 1)
    label_min_minutes = max(LABEL_MIN_MINUTES_FLOOR, math.ceil(LABEL_PX_NEEDED / px_per_min))
    label_two_line_minutes = max(
        label_min_minutes, math.ceil((LABEL_PX_NEEDED + LABEL_EXTRA_LINE_PX) / px_per_min))

    # How many pixels one day column is worth at the narrowest width this chart's labels are
    # guaranteed against (see MIN_SUPPORTED_CHART_PX). The x-axis runs from days[0] - 0.5 to
    # days[-1] + 0.5, so one x unit IS one column, and the plot area is the chart less its
    # side margins. Showing fewer columns hands each of them proportionally more room, which
    # this picks up on its own -- a single day gets seven times the week view's pixels with
    # no separate day-view factor to keep in step.
    px_per_x = (MIN_SUPPORTED_CHART_PX - MARGIN_LEFT - MARGIN_RIGHT) / len(days)

    # The hour grid, drawn as shapes rather than left to the y-axis (showgrid is off below).
    # Shapes paint in insertion order within a layer, so drawing the hours HERE -- before the
    # wash -- is what lets the wash sit on top of them while both stay under the tracked bars.
    # That ordering used to come free from the wash's layer="between", which Plotly 6.9.0 then
    # refuses to re-render on a legend click (see _add_planned_layer); doing it by hand is what
    # buys back a working "Planned" swatch without moving a single pixel.
    #
    # A line landing exactly on `lo` or `hi` is skipped: the axis clips a gridline at the plot
    # boundary, a shape does not, and drawing it in full is the one thing that showed up in the
    # pixel diff (a week ending at 24:00).
    # Accumulated as plain dicts and assigned to the figure ONCE, at the end, via a single
    # fig.update_layout(shapes=shapes) -- not fig.add_shape() per shape. add_shape deep-copies
    # and re-validates the WHOLE accumulated shapes array on every call, so a loop of N calls
    # costs O(N^2); a dense week (hour lines + a real calendar wash) measurably paid for this on
    # every rerun. Order here is load-bearing: shapes paint in LIST order within a layer, and
    # every one of these three groups is layer="below", so the order they are appended in is
    # the order they stack -- hour lines first, the wash on top of them, day separators on top
    # of both (exactly the order the three separate fig.add_shape() call sites used to run in).
    tickvals = list(range(int(math.ceil(lo / 60) * 60), int(hi) + 1, 60))
    shapes = [
        dict(type="line", xref="paper", x0=0, x1=1, yref="y", y0=_hour, y1=_hour,
             layer="below", line=dict(color=TL_GRID, width=1))
        for _hour in tickvals if lo < _hour < hi
    ]

    # Shapes, so they take no part in click selection -- see _add_planned_layer for why they
    # are layer="below" rather than the "between" this job actually describes.
    shapes.extend(_add_planned_layer(planned, px_per_min, px_per_x))

    # Whether `selected` actually names a block still in `seg` at all, not just in whichever
    # group's subset is being drawn this iteration. A stale id (its entry was deleted, or an
    # away-cut split it into new ones, since the figure this click resolves against can be one
    # run older than the data) would otherwise leave EVERY trace's own hits list empty below --
    # which Plotly reads as "everything here is deliberately unselected", dimming the whole
    # chart, rather than the intended "there is no selection at all".
    selection_exists = (selected is not None and len(seg) and
                        tuple(selected) in {(kind, str(i)) for i in seg["id"]})

    for group in group_order:
        sub = seg[seg["_group"] == group]
        fill = colors.get(group) or TL_INK_MUTED
        ink = _label_on(fill)
        labels, hovers = [], []
        for _, row in sub.iterrows():
            drawn = row["_draw_min"]
            # Two lanes already halve the width; past that there is no room for text that
            # would not be clipped, so the label drops out and the tooltip carries it.
            max_chars = _label_chars(px_per_x, COLUMN_WIDTH, row["lanes"])
            label = (_calendar_label(row, max_chars, drawn, label_two_line_minutes)
                     if drawn >= label_min_minutes and row["lanes"] <= 2 else "")
            # The still-running block is italic rather than a different colour: colour here
            # already means "what this is filed under", and a second meaning for it is
            # exactly what makes a chart unreadable.
            labels.append(f"<i>{label}</i>" if label and row["running"] else label)
            day = week_start + pd.Timedelta(int(row["day"]), "D")
            # Single-quoted 'm': the matching double quote this f-string itself uses is
            # PEP 701 syntax (same-quote nesting inside an f-string expression), which only
            # parses on Python >= 3.12 -- on anything older the whole module fails to import.
            span = (f"{(day + pd.Timedelta(row['start_min'], 'm')).strftime('%H:%M')}"
                    f"–{(day + pd.Timedelta(row['end_min'], 'm')).strftime('%H:%M')}")
            filed = " · ".join(v for v in (str(row.get("project") or "").strip(),
                                           str(row.get("category") or "").strip(),
                                           str(row.get("major_task") or "").strip()) if v)
            extra = " · ".join(v for v in (str(row.get("tool") or "").strip(),
                                           str(row.get("special_project") or "").strip()) if v)
            desc = str(row.get("description") or "").strip() or "(no description)"
            hovers.append(
                f"<b>{desc}</b><br>{filed or '(unfiled)'}"
                + (f"<br>{extra}" if extra else "")
                + f"<br>{span} · {format_hm(row['hours'])}"
                + ("<br><i>still running</i>" if row["running"] else "")
            )

        keys = [(kind, str(row["id"])) for _, row in sub.iterrows()]
        line_colors, line_widths = _selection_outline(keys, selected, TL_SURFACE, 1.5)
        # Plotly dims the unpicked blocks the instant a click lands, client-side -- then the
        # rerun sends a fresh figure, and with nothing here to say what is selected the dim
        # vanishes just as the panel opens. Saying it in the figure keeps it: the hit trace
        # gets its own point index, every other trace gets an EMPTY list, which is what tells
        # Plotly "nothing in this one is selected" (leaving it unset means no selection
        # styling at all, i.e. the blocks pop back to full strength). Styling is left to
        # Plotly's own default so the state the rerun lands in looks like the one the click
        # produced, rather than a second, slightly different dim.
        hits = ([i for i, k in enumerate(keys) if tuple(selected) == tuple(k)]
                if selection_exists else None)
        fig.add_trace(go.Bar(
            x=sub["day"], base=sub["start_min"], y=sub["_draw_min"],
            offset=sub["_offset"], width=sub["_width"],
            name=group, legendgroup=group,
            customdata=[list(k) for k in keys],
            # The surface-coloured hairline IS the 2px gap between touching blocks -- back-
            # to-back entries would otherwise read as one long block. A contrasting border
            # would add ink that isn't data; this only subtracts. The clicked block swaps
            # that hairline for a ring, which is the one case it carries meaning.
            marker=dict(color=fill, cornerradius=3,
                        line=dict(color=line_colors, width=line_widths)),
            selectedpoints=hits,
            text=labels, textposition="inside", insidetextanchor="start",
            insidetextfont=dict(size=10, color=ink),
            # Pinned horizontal. Left to itself Plotly turns a label on its side when it would
            # fit better that way, which on a tall block in a narrow day column is most of
            # them -- and a calendar you have to tilt your head to read is worse than one that
            # says less. Width is handled by truncating to _label_chars instead.
            textangle=0,
            hovertext=hovers, hoverinfo="text",
        ))

    fig.update_yaxes(
        range=[hi, lo],  # reversed by hand rather than by autorange: with explicit bar bases
        tickvals=tickvals,  # an autoranged reversal also flips where `base` is measured from
        ticktext=[f"{v // 60:02d}:00" for v in tickvals],
        # The hour grid is drawn as shapes above (before the wash) so the wash can cover it
        # without needing layer="between", whose legend swatch Plotly will not re-render.
        # `tickvals` is shared with that loop so the ticks and the lines cannot drift apart.
        showgrid=False, zeroline=False,
        tickfont=dict(size=11, color=TL_INK_MUTED),
    )
    fig.update_xaxes(
        range=[days[0] - 0.5, days[-1] + 0.5], tickvals=days,
        # The planned line (kind="tracked" only, see planned_day_hours above) is a dimmer,
        # smaller span than the tracked one -- PLANNED_HEADER_FONT_SIZE/TL_INK_MUTED, against
        # the tracked line's own 11px inherited from this axis's tickfont color -- so it
        # reads as a secondary, softer number rather than a second tracked total. Omitted
        # entirely for a day with nothing planned, even in a week where other days draw it.
        ticktext=[f"<b>{DAY_NAMES[d]} {(week_start + pd.Timedelta(d, 'D')).day}</b>"
                  f"<br><span style='font-size:11px'>"
                  f"{format_hm(day_totals[d]) if day_totals[d] else '—'}</span>"
                  + (f"<br><span style='font-size:{PLANNED_HEADER_FONT_SIZE}px;"
                     f"color:{TL_INK_MUTED}'>{format_hm(planned_day_hours[d])}</span>"
                     if planned_day_hours.get(d) else "")
                  for d in days],
        side="top", showgrid=False, zeroline=False,
        tickfont=dict(size=12, color=TL_INK_SECONDARY),
    )
    # Day separators: a linear axis can only put gridlines on its ticks, which are the column
    # centres -- the lines belong between the columns, so they are drawn as shapes.
    shapes.extend(
        dict(type="line", x0=x, x1=x, y0=lo, y1=hi, layer="below",
             line=dict(color=TL_GRID, width=1))
        for x in [d + 0.5 for d in days[:-1]]
    )
    # The one and only shapes assignment -- see the comment above `shapes = [...]`.
    fig.update_layout(shapes=shapes)

    if show_title:
        if kind == "planner":
            # Planner vocabulary, and no double count: the lead figure is HER blocks' own
            # hours, read straight off `segments` -- NOT `shown_total`, which already folds
            # in a calendar-kind block's hours by way of the day-totals loop above, so using
            # it here too would count that time twice and call it "tracked" besides. The
            # calendar's own hours are named separately instead, same split in the same sense
            # as pages/10_Planner.py's own caption (which leads with a COMBINED figure for
            # its own reasons -- this subtitle doesn't, so a caller reading it never gets a
            # "tracked"-style total for a week nothing was actually tracked on).
            blocks_hours = float(segments["hours"].sum()) if len(segments) else 0.0
            n_blocks = len(segments["id"].unique()) if len(segments) else 0
            calendar_blocks = [b for b in (planned or []) if _planned_kind(b) != "planner"]
            calendar_hours = sum(float(b.get("hours") or 0) for b in calendar_blocks)
            subtitle = (
                f"{format_hm(blocks_hours)} planned · "
                f"{n_blocks} block{'' if n_blocks == 1 else 's'}"
                + (f" · {format_hm(calendar_hours)} from your calendar" if calendar_blocks else ""))
        else:
            subtitle = (f"{format_hm(shown_total)} tracked · "
                       f"{len(segments['id'].unique()) if len(segments) else 0} entries"
                       + (f" · {format_hm(sum(b['hours'] for b in planned))} planned"
                          if planned else "")
                       + (f" · {subtitle_note}" if subtitle_note else ""))
        layout = base_layout(title, width=None, height=chart_height, subtitle=subtitle)
        # The title+subtitle block and the per-day header (pinned to the x-axis's top side,
        # just above the plot) both draw into the same reserved top margin. Left to Plotly's
        # default, the title block can land low enough in that margin to run into the day
        # headers -- and a bigger margin.t alone wouldn't fix a title that overlaps only
        # because it had room to sit lower. automargin (with yref="container", so it also
        # accounts for axis tick labels) pins the title+subtitle to the very top of the margin
        # instead, which is what actually buys the day headers their space, and keeps buying
        # it if the subtitle's entry/hour counts grow.
        layout["title"]["automargin"] = True
        layout["title"]["yref"] = "container"
    else:
        # No title/subtitle to draw or to fight the day headers for room -- a caller that
        # suppressed them draws its own heading above the chart instead (see the `show_title`
        # docstring), so margin_top (MARGIN_TOP_NO_TITLE) already reserves just what the
        # headers need and there is nothing here for automargin to do.
        layout = base_layout("", width=None, height=chart_height, subtitle=None)
    fig.update_layout(
        **layout,
        barmode="overlay", bargap=0,
        margin=dict(l=MARGIN_LEFT, r=MARGIN_RIGHT, t=margin_top, b=MARGIN_BOTTOM),
        # Every inside label is drawn at one size, and one that still doesn't fit its block is
        # HIDDEN rather than shrunk to illegibility or clipped. This is the "measure first"
        # half of the label rule: the tooltip carries what the block has no room to say.
        uniformtext=dict(minsize=9, mode="hide"),
        # A legend is the dependable identity channel: the blocks are labelled with what was
        # typed on them, not with what they are coloured by, so colour needs its own key. One
        # group means one colour, and the title already says what is plotted.
        showlegend=len(group_order) + len(_planned_kinds(planned)) > 1,
        legend=dict(orientation="h", yanchor="top", y=-0.02, xanchor="left", x=0,
                    font=dict(size=12), title=dict(text="")),
    )
    return fig


_SELECTABLE_KINDS = {"tracked", "planner"}


def calendar_selection(event):
    """The (kind, entry id) pair behind a click on fig_week_calendar, or None when nothing
    is selected. `kind` is "tracked" for the Time Tracker's own blocks or "planner" for the
    Planner page's -- the only two bar traces this function ever draws.

    Only those bars can be selected: they are the only traces, and the only thing carrying
    customdata. The planned-EVENT layer ("planned", the grey calendar wash) is drawn as
    layout shapes, which are not data points and so report no clicks at all (see
    _add_planned_layer) -- it is deliberately excluded here too, by a whitelist rather than
    "anything non-empty", so a lookalike payload can never slip through as a selection.

    Streamlit hands plotly selections back as either an attribute object or a plain dict
    depending on how the chart was rendered, and a point carries `customdata` only when the
    trace set it -- which every trace here does. Anything unexpected is read as "no
    selection" rather than guessed at: a mis-mapped click would open the editor on the wrong
    entry, and the user would then save over it."""
    if not event:
        return None
    selection = getattr(event, "selection", None)
    if selection is None and isinstance(event, dict):
        selection = event.get("selection")
    points = getattr(selection, "points", None)
    if points is None and isinstance(selection, dict):
        points = selection.get("points")
    if not points:
        return None
    first = points[0]
    data = first.get("customdata") if isinstance(first, dict) else getattr(first, "customdata", None)
    if not data or len(data) < 2:
        return None
    kind = str(data[0])
    if kind in _SELECTABLE_KINDS:
        ident = str(data[1])
        return (kind, ident) if ident else None
    return None


# --- Planner: the month view -----------------------------------------------------------------
# The Planner's main view, and a different question from the week calendar's: this is where work
# is marked WITHOUT a time ("this lands on Thursday"), and the week view is where a time gets
# given to it. So a cell is not a slice of a day the way a week-calendar block is -- it is a
# day's whole claim list, and it has to carry four things at once while keeping them apart:
#
#   1. the day's total TIMED load, as a number     -- always drawn, never a chip, however many
#                                                      timed blocks make it up
#   2. her OWN blocks, as SOLID chips              -- a TIMED one carries its own clock time
#                                                      baked into the chip; an UNTIMED one shows
#                                                      only the fill (not yet scheduled)
#   3. task starts / finishes, as TINTED chips     -- her deadlines
#   4. Google Calendar events (all-day AND timed), as DASHED chips -- other people's claims on
#      the same day, each timed one carrying its own clock time the same way her own do
#
# Fill weight is the channel that separates 2/3/4, not hue: hue is spent on WHICH PROJECT, so a
# planner block and a task date for the same project read as the same thread of work. A calendar
# event has no project at all and gets no hue -- only a dashed neutral outline, which is also the
# honest reading (it is somebody else's claim, not a piece of her plan).
#
# Chips are drawn as layout SHAPES, for the same reason _add_planned_layer's wash is: a shape is
# not a data point, so it cannot steal the click aimed at the cell underneath it. The cell itself
# is the only clickable thing on this chart -- one go.Bar point per real day, carrying its own
# date in customdata (see month_selection). That is also why the chip text has to be truncated by
# hand here: a shape label is outside uniformtext's reach, so nothing would hide an overlong one
# -- it would simply draw over the next day's column.

# ▶ / ◀ / ⧗, shared with the week view so the two read as one system. All three are MONOCHROME
# glyphs that take the label's own colour -- which is why the predicted-end mark is ⧗ (U+29D7)
# and not the obvious ⌛ (U+231B) or ⏳ (U+23F3): both of those render as COLOUR EMOJI (a yellow
# hourglass) through this stack, confirmed by rendering rather than assumed. An emoji ignores
# TL_INK_SECONDARY, so it would neither sit in the grey this mark is deliberately drawn in nor
# flip with the theme -- it would plant an unrelated hue on a chart whose every other hue means
# "which project".
MONTH_GLYPH_START = "▶"
MONTH_GLYPH_DUE = "◀"
MONTH_GLYPH_PREDICTED = "⧗"
MONTH_GLYPH_EVENT = "○"
MONTH_GLYPH_BLOCK = "•"
# A done task's own chip -- U+2713 CHECK MARK, not U+2714/2705: checked by rendering, same
# requirement every other glyph here was held to (see the comment on MONTH_GLYPH_PX below).
MONTH_GLYPH_DONE = "✓"

# Plot-area pixels per grid ROW. Sized from the chip up rather than picked: a chip is
# MONTH_CHIP_HEIGHT of a cell, and it has to clear a 10px line plus its own 3px padding top and
# bottom (~17px) or the text draws outside its own box -- a shape label has no uniformtext safety
# net to hide it instead. 126 * 0.135 = 17.0px, which is that floor with nothing spare.
MONTH_CELL_PX = 126
MONTH_MARGIN_TOP = 104
MONTH_MARGIN_BOTTOM = 56
MONTH_MARGIN_LEFT = 20
MONTH_MARGIN_RIGHT = 20
# The share of a day column the cell box takes (the rest is the air between days), and the
# further inset of a chip inside that box.
MONTH_CELL_WIDTH = 0.94
MONTH_CHIP_INSET = 0.03
# Where the chips start, as a fraction of the cell's height -- below the day number and the
# day's timed total, which share the top band.
MONTH_CHIP_TOP = 0.26
MONTH_CHIP_HEIGHT = 0.135
MONTH_CHIP_PITCH = 0.17
# How many chip rows fit: MONTH_CHIP_TOP + cap * MONTH_CHIP_PITCH must stay inside the cell
# (0.26 + 4 * 0.17 = 0.94, and the 4th chip's own bottom lands at 0.905).
MONTH_CHIP_CAP = 4
# Plotly's padding inside a shape label, applied both sides -- matches _add_planned_layer's own.
MONTH_CHIP_PAD_PX = 3
# What a leading glyph plus its trailing space costs, so a chip that has one gets its text
# budget cut by that much rather than overrunning by it. MEASURED the same way
# LABEL_PX_PER_CHAR was -- each glyph rendered through kaleido as an annotation whose
# background rect Plotly sizes to the real text bounding box, then differenced against the
# same string without it: ▶ / ◀ / ○ cost 12px and ⧗ costs 8, so this is the widest of them
# rather than an average (an estimated 11 was tried first and was 1px short of three of the
# four -- exactly the kind of unverified number that has bitten this chart family before).
MONTH_GLYPH_PX = 12
# Headroom on top of that, because LABEL_PX_PER_CHAR (5.7) is the week calendar's own
# corpus-calibrated figure and real strings do cross it -- "Second moment…" measures 5.71px
# per character. There, uniformtext(mode="hide") catches an overflow and drops the label; a
# shape label has no such net and simply draws over the neighbouring day, so this chart buys
# the margin instead. It costs well under one character.
MONTH_CHIP_RESERVE_PX = 4
# A day's hover lists everything, including whatever the chip cap deferred -- that is the whole
# point of the cap. This bound only exists so a pathological day cannot produce a tooltip taller
# than the screen, and when it bites it SAYS so ("…and N more") rather than truncating silently.
MONTH_HOVER_LIMIT = 20
# The selected-cell ring, the month grid's own _selection_outline: the clickable cell's fill is
# only a 5% tint (_rgba(TL_INK_SECONDARY, 0.05)) so Plotly's own dim-the-rest selection styling
# moves it by almost nothing (measured: a few % of channel range) -- and the chips, which are
# what the eye actually reads, are layout shapes and take no part in selection at all, by
# design. So the cell that IS selected needs a POSITIVE mark of its own, not just a lack of
# dimming on the others. A ring the same shape as the Bar's own cell, in the same ink and
# roughly the same weight the week calendar's ring uses (TL_INK_PRIMARY, 2.5px), but drawn as
# its own layout shape ON TOP of the chips (added last among the "above" shapes, so it stacks
# above them) rather than through the Bar's own marker.line -- a per-point marker line sits
# UNDER a chip shape the same way the plain TL_GRID hairline already does, so it would vanish
# on any day with even one chip, which is most of them.
MONTH_SELECTED_RING_WIDTH = 2.5
# TODAY's own mark -- deliberately a DIFFERENT width (so a test, or a glance, can tell the two
# apart by the one property that distinguishes any shape here) and a different colour (TL_ACCENT
# rather than the selection ring's TL_INK_PRIMARY): "where I am" and "what I clicked" are
# different facts, and today's cell draws this mark regardless of whether it is also selected --
# the two have to stay legible stacked on top of each other, not just separately. Drawn as a
# tinted BACKGROUND (layer="below", so it sits under the clickable Bar's own translucent fill
# and tints through it, same reasoning as the padding-cell outline just above) rather than an
# "above"-layer outline like the selection ring -- so the ring (added after every chip, see
# below) always stacks visibly on top of it instead of the two competing for the same layer.
MONTH_TODAY_RING_WIDTH = 1.5

_MONTH_SELECTABLE_KIND = "month_day"


def _as_date(value):
    """Whatever a caller used for a date -- datetime.date, pd.Timestamp, an ISO string -- as a
    plain date, or None if it cannot be read as one. None rather than a guess: a mis-read date
    here files a block or a deadline on the wrong day."""
    try:
        stamp = pd.Timestamp(value)
    except (ValueError, TypeError):
        return None
    return None if pd.isna(stamp) else stamp.date()


def month_grid_days(month_start):
    """The month's six-or-fewer rows of seven days, Monday-first, as a list of lists of
    datetime.date -- with None in the PADDING cells at either end (before the 1st, after the
    last). `month_start` may be any date inside the month.

    Padding is computed here, not taken from the data: planner_month_cells returns only the
    month's own days (31 entries for December, not a padded 42-cell grid), so the leading blanks
    come from the 1st's own weekday and the trailing ones from filling out the last row."""
    first = pd.Timestamp(month_start).normalize().replace(day=1)
    n_days = (first + pd.DateOffset(months=1) - first).days
    lead = first.weekday()  # Monday = 0, which is the grid's own first column
    n_rows = -(-(lead + n_days) // 7)
    slots = [None] * lead + [(first + pd.Timedelta(d, "D")).date() for d in range(n_days)]
    slots += [None] * (n_rows * 7 - len(slots))
    return [slots[r * 7:(r + 1) * 7] for r in range(n_rows)]


def _month_events_by_date(events):
    """`events` as {date: [title, ...]}, from either shape a caller may hand over -- a dict
    already keyed by date (its values a list of titles, or a single title), or a flat list of
    {"date", "title"} dicts.

    This function never reads kpi_calendar itself: the page does that join and passes the result
    in, the same way the gains join stays out of fig_goals_at_a_glance. kpi_charts is a rendering
    layer, and a chart that reaches for its own data is a chart that cannot be tested or reused
    against anything else."""
    out = {}
    if not events:
        return out
    if isinstance(events, dict):
        pairs = []
        for day, titles in events.items():
            titles = [titles] if isinstance(titles, str) else list(titles or [])
            pairs += [(day, t) for t in titles]
    else:
        pairs = [(e.get("date"), e.get("title")) for e in events if isinstance(e, dict)]
    for day, title in pairs:
        key = _as_date(day)
        if key is not None:
            out.setdefault(key, []).append(str(title or "").strip() or "(untitled event)")
    return out


def _month_item_field(item, field):
    """The raw tag VALUE a planner block is coloured by under `field` ("project" or
    "category") -- read straight off the item, with NO "special project leads" fallback.

    That fallback is a different function's job: _calendar_label_fields' "project leads"
    priority decides what a block's FACE says (text), not which COLOUR GROUP it belongs to.
    The two used to share one function here (the old _month_project_of, which this replaces),
    and that is exactly why the month grid could colour the very same block differently from
    fig_week_calendar's own week grid -- that chart has always grouped by the raw
    `project`/`category` column alone (segments[color_by], see its own color_by docstring),
    with no such fallback."""
    return str(item.get(field) or "").strip()


def _month_hue_map(cells, markers, field="project"):
    """The fallback tag-to-hue map when no colors= parameter is passed. Derives a palette hue
    per NAME appearing anywhere on this month's BLOCKS (timed and untimed alike) under `field`
    ("project" or "category"), assigned from a sorted name list so the same month always
    draws the same way.

    In the live Planner page, the caller (pages/10_Planner.py) supplies colors=colors_for(...),
    so this fallback never runs. It is documented and tested for self-contained usage.

    One consequence of the fallback's design: the same name is a DIFFERENT hue in a different
    month, since the name list is this month's. That is the honest trade for a self-contained
    chart, and the name is on the chip or in its hover either way.

    `markers` is accepted for a stable call signature but is NOT folded into this map -- a task
    marker's own "project" (its Special Project name) never appears in either live colour map
    (confirmed against real data: Special Project names never match a project or category tag),
    so a task marker chip never had a real colour group to look up here in the first place.
    fig_planner_month's own `marker_color` parameter colours start/due/done chips directly
    instead -- this fallback is for BLOCKS only."""
    names = {_month_item_field(item, field) for cell in (cells or [])
             for item in cell.get("untimed", []) + cell.get("timed", [])}
    palette = TL_PALETTE_DARK if _DARK else TL_PALETTE
    return {name: palette[i % len(palette)]
            for i, name in enumerate(sorted(n for n in names if n))}


def _month_cell_chips(cell, day_markers, day_events, field="project"):
    """One day's chips, ORDERED BY WHAT SURVIVES THE CAP -- highest keep-priority first, so
    _month_chip_cap only ever has to take a prefix.

    `field` ("project" or "category") is which raw tag a TIMED/UNTIMED block's own chip is
    coloured by (see _month_item_field) -- matching fig_week_calendar's own color_by, so the
    week grid and this month grid can no longer disagree about the same block's colour. A task
    start/due/done/predicted marker is UNAFFECTED by `field` -- it always carries its own
    Special Project name (the only project-like thing a task marker has; it has no category at
    all), so under field="category" every one of those chips simply fails to match anything in
    a category-keyed colour map and falls back to the neutral, which is what "untagged" means
    for that tier in practice.

    The order, last-first, is: her own blocks (TIMED and UNTIMED both -- both are things SHE
    planned, so neither outranks the other), then her task start/due/done dates, then a
    project's predicted end, then other people's calendar events (all-day and timed alike)
    last. A predicted end is no longer hoisted to the front of the cell -- it is DERIVED
    (kd.predicted_end), not entered, which is still why it draws grey rather than a project hue
    (see the per-chip colour branch in fig_planner_month), but that is now the only thing that
    sets it apart from a real task due date landing in the same cell, alongside its own ⧗ glyph.
    Its label is the PROJECT, never a task name: task_markers already hands it over that way
    (text=project, task_id="").

    A TIMED item (`cell["timed"]`, already sorted chronologically by planner_month_cells) draws
    its own clock time baked into the chip's text (e.g. "10:00 Read thesis") -- since this is
    the ONLY time any block states on the month view, the day's corner hour total having been
    dropped (see fig_planner_month's own docstring), the start time is what the chip has to
    carry; an untimed one has no time to show, so its solid fill is the only mark it carries.

    Each chip is {"kind", "text", "glyph", "project"} -- `project` empty for a calendar event,
    which has none and so gets no hue.

    A DONE block (item["done"], the derived fact kd.load_planner_blocks computes -- a real,
    still-existing done_entry_id, not merely one being set) gets "✓ " prefixed onto its own
    text, mirroring the week view's own done mark (pages/10_Planner.py) so a block already
    logged as tracked time reads the same way on both views instead of looking identical to
    one that hasn't been. This is NOT the "done" KIND above (a completed TASK DATE, drawn
    muted at its own tier with its own glyph) -- a done block stays a timed/untimed chip at
    full project hue; only its text changes. The two "✓" meanings can share a cell (a done
    block and a completed task date on the same day) -- told apart by fill (solid hue vs
    muted) and glyph (bare vs MONTH_GLYPH_DONE)."""
    chips = []
    # Tier 1: her own blocks, timed first (in their own chronological order) then untimed --
    # both things she planned, so there is no reason for either to outrank the other beyond
    # that.
    for item in cell.get("timed", []):
        text = f"{item['time']} {str(item.get('text') or '').strip() or '(untitled)'}"
        if item.get("done"):
            text = f"✓ {text}"
        chips.append({"kind": "timed", "glyph": "", "text": text,
                      "project": _month_item_field(item, field)})
    for item in cell.get("untimed", []):
        text = str(item.get("text") or "").strip() or "(untitled)"
        if item.get("done"):
            text = f"✓ {text}"
        chips.append({"kind": "untimed", "glyph": "", "text": text,
                      "project": _month_item_field(item, field)})
    # Tier 2: task start/due/done dates, in the incoming order -- which on task_markers' own
    # sort (by date, then KIND, then project) puts dues ahead of starts (and "done" ahead of
    # both, alphabetically -- harmless, since nothing here depends on which of these three wins
    # a tie). Kept rather than re-sorted, and not only because it is already deterministic: when
    # the cap bites, the chips nearer the front survive, and a deadline landing today outranks a
    # kick-off landing today. A DONE task's own marker sits in this same tier -- it is a task
    # date like start/due, just one that already happened -- with its own glyph and MUTED
    # styling (see the per-chip colour branch in fig_planner_month) telling it apart from a
    # still-live due date.
    _TASK_DATE_GLYPH = {"start": MONTH_GLYPH_START, "due": MONTH_GLYPH_DUE,
                        "done": MONTH_GLYPH_DONE}
    for marker in day_markers:
        kind = marker.get("kind")
        if kind in _TASK_DATE_GLYPH:
            chips.append({"kind": kind, "glyph": _TASK_DATE_GLYPH[kind],
                          "text": str(marker.get("text") or "").strip(),
                          "project": str(marker.get("project") or "").strip()})
    # Tier 3: a project's predicted end.
    for marker in day_markers:
        if marker.get("kind") == "predicted":
            chips.append({"kind": "predicted", "glyph": MONTH_GLYPH_PREDICTED,
                          "text": str(marker.get("text") or "").strip(),
                          "project": str(marker.get("project") or "").strip()})
    # Tier 4: Google Calendar's own events, all-day and timed alike (a timed one arrives here
    # with its own clock time already baked into the title by the caller -- this function never
    # reads kpi_calendar itself, see _month_events_by_date) -- lowest priority, so an overflow
    # drops these first.
    for title in day_events:
        chips.append({"kind": "event", "glyph": MONTH_GLYPH_EVENT, "text": title, "project": ""})
    return chips


def _month_chip_cap(chips, cap=MONTH_CHIP_CAP):
    """(what to draw, how many were deferred). Nothing is hidden -- what the cap drops becomes a
    "+k more" line, and the cell's hover lists every chip regardless. That is the same discipline
    the week calendar's label budget imposes: say less on the face, never less in the tooltip.

    When there is an overflow the last chip row is given up to the "+k more" line itself, so a
    cap of 4 draws 4 chips at 4 and 3 chips plus "+2 more" at 5."""
    chips = list(chips)
    if len(chips) <= cap:
        return chips, 0
    keep = max(cap - 1, 0)
    return chips[:keep], len(chips) - keep


def _month_chip_chars(px_per_x, has_glyph):
    """How many characters one chip's label may carry, at MIN_SUPPORTED_CHART_PX -- the same
    narrowest-supported-width guarantee the week calendar's own labels are budgeted against (the
    page draws this with width="stretch", so the real width is the window less the sidebar, which
    this module cannot see). Measuring at the narrow end makes every wider chart automatically
    safe: it only ever leaves a label shorter than it could have been, which is the harmless
    direction when the alternative is text drawn over the next day."""
    chip_px = (MONTH_CELL_WIDTH - 2 * MONTH_CHIP_INSET) * px_per_x
    usable = (chip_px - 2 * MONTH_CHIP_PAD_PX - MONTH_CHIP_RESERVE_PX
              - (MONTH_GLYPH_PX if has_glyph else 0))
    return int(usable / LABEL_PX_PER_CHAR)


_MONTH_CHIP_HOVER_WORD = {
    "untimed": "planned", "timed": "planned, timed", "start": "task starts", "due": "task due",
    "done": "completed", "predicted": "predicted end", "event": "calendar",
}


def _month_cell_hover(day, cell, chips, dropped):
    """What the day says in full -- including whatever the chip cap deferred, which is what makes
    the cap a deferral rather than a loss. Carries no hour figure at all -- a timed block's own
    hours are read off its chip line instead (each chip already carries its own clock time), not
    summarised here."""
    head = f"<b>{DAY_NAMES[day.weekday()]} {day.day} {day.strftime('%b %Y')}</b>"
    lines = []
    for chip in chips[:MONTH_HOVER_LIMIT]:
        glyph = chip["glyph"] or MONTH_GLYPH_BLOCK
        label = chip["text"] or "(untitled)"
        extra = (chip["project"] if chip["kind"] in ("start", "due", "done") and chip["project"]
                else "")
        lines.append(f"{glyph} {label}" + (f" — {extra}" if extra else "")
                     + f" <i>({_MONTH_CHIP_HOVER_WORD[chip['kind']]})</i>")
    if len(chips) > MONTH_HOVER_LIMIT:
        lines.append(f"<i>…and {len(chips) - MONTH_HOVER_LIMIT} more</i>")
    if not lines:
        lines.append("<i>nothing planned</i>")
    # `dropped` is already included above (chips is the FULL list, not the shown one) -- this
    # only says so, so the "+k more" on the cell's face reads as pointing here.
    if dropped:
        lines.append(f"<i>({dropped} not shown on the cell)</i>")
    return head + "<br>" + "<br>".join(lines)


def fig_planner_month(cells, markers, month_start, events=None, selected=None, colors=None,
                      today=None, color_by="project", marker_color=None):
    """The Planner's month: six-or-fewer rows of seven days, Monday-first, one clickable cell per
    day. See the section comment above for what a cell carries and why each thing is drawn the
    way it is.

    `cells` is kd.planner_month_cells output -- {"date", "timed_hours", "block_count", "untimed",
    "timed"} for the month's own days only; `untimed` and `timed` are both drawn as chips (see
    _month_cell_chips). `timed_hours` is not drawn ANYWHERE on this chart -- corner, hover, or
    subtitle (an hour total belongs on the week view's own day-column header, not here); `block_count`
    still feeds the subtitle's own "N timed planned blocks" count. `markers` is kd.task_markers
    output, whose finished-project exclusion is already applied and is NOT re-applied here.
    `events` is OPTIONAL and supplied by the CALLER as {date: [titles]} or a list of
    {"date", "title"} -- a timed calendar event is expected to arrive with its own clock time
    already baked into its title string by the caller, same as a timed planner block's chip gets
    one baked into its text by _month_cell_chips; this function never reads kpi_calendar itself
    (see _month_events_by_date).

    `selected` is the day last clicked (a datetime.date, as returned by month_selection), or
    None. It exists so the click survives the rerun: Plotly applies its own dim-the-unselected
    styling CLIENT-SIDE the instant a click lands, and with nothing in the FIGURE saying what is
    selected, the rerun's fresh figure says nothing about it either -- the dim vanishes at
    exactly the moment the panel opens. Same bug, same fix, as fig_week_calendar's own
    `selected=` (see its comment around the `selectedpoints=hits` line).

    The two charts' SHAPE differs, though, and the fix differs with it: fig_week_calendar draws
    one trace PER COLOUR GROUP, so it sets an empty list on every non-hit trace to mean
    "nothing here is selected". This chart draws its clickable cells as a SINGLE go.Bar, where
    that rule inverts -- an empty list on the ONE trace means "everything in it is deliberately
    unselected", which is Plotly's cue to dim the whole month. So `selectedpoints` is either
    `[index]` (a selected day that IS drawn this month) or left UNSET (`None`) for every other
    case, including a `selected` date that belongs to a DIFFERENT month -- the page is navigated
    month to month, so a stale selection is the ordinary case here, not an edge one: click the
    7th, turn to February, and the 7th of the PREVIOUS month is no longer anywhere in this
    figure's 7-or-so weeks of cells. Chips are layout shapes and take no part in selection either
    way (checked by rendering -- see the decision log).

    The dim alone is a POSITIVE SELECTION MARK in name only -- the clickable cell's own fill is
    a bare 5% tint, so dimming it moves almost nothing, and the chips sitting on top of it (what
    the eye actually reads) never dim at all. So a selected day ALSO gets a ring, the month
    grid's own _selection_outline: a layout shape outlining that one cell in TL_INK_PRIMARY,
    drawn after every chip so it stacks visibly above them rather than being painted over on a
    day that has any. Same stale-date guard as selectedpoints -- no ring for a day outside this
    month, same pixel-identical-to-no-selection contract.

    `colors` is an OPTIONAL {tag value: hex} map, exactly the shape and fallback behaviour
    fig_week_calendar's own `colors=` has (an absent key falls back to TL_INK_MUTED, never a
    generated hue). Passing one keeps a block's chip the same colour across different months,
    the same reason pages/8_Time_Tracker.py builds its own palettes from ALL-TIME hours rather
    than one week's -- a colour that moves between months is not a colour you can recognise, and
    a month grid rebuilt from this month alone would also disagree with the week view sitting
    beside it on the same page. With no map (the default), the hue is derived IN the chart from
    this month's own names (see _month_hue_map) exactly as before this parameter existed, so an
    existing caller is unaffected.

    `color_by` ("project" or "category", default "project") is which raw tag a TIMED/UNTIMED
    block's own chip keys its colour by -- the SAME parameter name and the SAME raw-field
    semantics fig_week_calendar's own `color_by` already has (segments[color_by], read
    directly, no "special project leads" substitution). A task start/due/done marker and a
    project's predicted end are unaffected by it either way -- see _month_cell_chips' own
    docstring for why. Passing a `colors` map built for the OTHER field (e.g. category hues
    while color_by="project") is not guarded against here -- it is the caller's job to keep the
    two in step, the same way fig_week_calendar expects of its own caller.

    `marker_color` is an OPTIONAL hex applied to every task start/due/done chip -- ONE hue for
    all three, regardless of which Special Project the marker belongs to, and regardless of
    `color_by`/`colors` (a task marker's own "project" is its Special Project NAME, which never
    appears in either live colour map -- so it never had a real colour group to look up there in
    the first place). The caller is expected to pass the "Special Projects" PROJECT tag's own
    colour (e.g. `PROJECT_COLORS.get("Special Projects")`), so a real block tagged Special
    Projects and a task date for one read as the same family -- deliberately true in BOTH colour
    modes, which means a project-space colour can appear on a category-coloured chart. The
    default, None, keeps every such chip TL_INK_MUTED, the exact pre-existing behaviour. A
    project's PREDICTED END stays its own dedicated TL_INK_SECONDARY grey regardless of
    `marker_color` -- it is DERIVED (kd.predicted_end), not entered, and that difference is the
    point.

    A task's start..due span draws as TWO chips, one at each end, never as a bar across cells.
    A month grid wraps at week boundaries, so a Sunday->Monday span is two disconnected segments
    on DIFFERENT ROWS -- the midnight-split problem entry_segments solves for a week, minus the
    adjacency that makes a split readable -- and a span bar would additionally need lane-packing
    INSIDE a cell, which pack_lanes cannot do (it packs by minutes within a day). The span view
    already exists and is better at it: fig_task_timeline and fig_all_projects_timeline.

    A PADDING cell (before the 1st, after the last) is drawn as a quiet shape with no bar, so it
    is visibly part of the grid but carries no click and no hover.

    `today` is the one day this grid treats as "now" -- a datetime.date (or anything _as_date
    can read), or None (the default) to use the real current date, same convention and the
    same reason task_schedule's own `today=None` has: a caller can pin it for a deterministic
    test, while the live page always sees the real day. TODAY's own cell gets a tinted
    background and a bolder, accent-coloured day number -- deliberately NOT the selection
    ring's own look (different width, different colour, different layer -- see
    MONTH_TODAY_RING_WIDTH above), so a day that is both today AND selected still shows two
    distinct facts rather than one merged one. A `today` outside this month (the ordinary
    case when paging to a different month) draws neither mark, same stale-date guard
    `selected` already gets."""
    first = pd.Timestamp(month_start).normalize().replace(day=1)
    grid = month_grid_days(first)
    n_rows = len(grid)
    today_date = _as_date(today) if today is not None else pd.Timestamp.now().normalize().date()

    by_date = {}
    for cell in (cells or []):
        key = _as_date(cell.get("date"))
        if key is not None:
            by_date[key] = cell
    markers_by_date = {}
    for marker in (markers or []):
        key = _as_date(marker.get("date"))
        if key is not None:
            markers_by_date.setdefault(key, []).append(marker)
    events_by_date = _month_events_by_date(events)
    # A supplied map wins outright; with none, the derivation this function has always done
    # (a hue per name THIS month draws, from a sorted list) is unchanged -- so an existing
    # caller that never passes colors= sees no difference at all.
    hues = colors if colors is not None else _month_hue_map(cells, markers, color_by)

    fig = go.Figure()
    # Accumulated as plain dicts, assigned to the figure ONCE at the end (one
    # fig.update_layout(shapes=..., annotations=...) call), not one fig.add_shape()/
    # add_annotation() call per cell/chip. Both deep-copy and re-validate the WHOLE
    # accumulated array on every call, so a loop of N calls costs O(N^2) -- measured on this
    # install, a dense real month (today's cells + a real calendar's worth of events) spent the
    # large majority of its build time here. Order is load-bearing for `shapes`: shapes paint in
    # LIST order within a layer, so appending in the same sequence the old per-call add_shape()s
    # ran in (padding/today tint, then each cell's chips, then the selection ring last)
    # reproduces the exact same stacking. `annotations` has no such stacking concern, but is
    # kept in the same order anyway for determinism.
    shapes, annotations = [], []
    px_per_x = (MIN_SUPPORTED_CHART_PX - MONTH_MARGIN_LEFT - MONTH_MARGIN_RIGHT) / 7
    half = MONTH_CELL_WIDTH / 2
    chip_x0, chip_x1 = -half + MONTH_CHIP_INSET, half - MONTH_CHIP_INSET

    # Tint strengths. A solid chip is the project hue at full; a tinted one is the same hue
    # washed back, with the hue kept at full strength on its border so the two still read as the
    # same thread of work. An event gets neither -- a dashed neutral outline on bare surface.
    tint, event_edge = 0.20, _rgba(TL_INK_SECONDARY, 0.55)
    # An explicit short dash, not dash="dash": Plotly's named pattern is scaled for a line
    # across a plot, and on a ~100x17px chip it drew two or three long strokes per side with
    # bare corners -- it read as a broken box rather than a dashed one.
    event_dash = "3px,2px"
    # One legend entry per CHIP KIND, carried by the first SHAPE of that kind -- the same
    # mechanism _add_planned_layer already uses and already has toggling verified against (see
    # that function's own comment): Plotly draws a shape's legend swatch from the shape itself,
    # the first shape of a legendgroup names it, every later one of that group joins silently,
    # and clicking that swatch hides every shape in the group -- real toggling, where the old
    # dummy Scatter-trace legend here looked identical but hid nothing (the chips are shapes,
    # not points on any trace, so toggling a Scatter legend entry had nothing to act on).
    # start/due fold into "task" (one swatch for both, as before) and the new "timed" kind
    # folds into "untimed" ("Planned block" covers both -- a timed block is still her own
    # block, just one with a time on it); every other kind keeps its own key.
    legend_key_of = {"start": "task", "due": "task", "timed": "untimed"}
    legend_spec = {
        "untimed": ("Planned block", 100),
        "task": (f"{MONTH_GLYPH_START} start · {MONTH_GLYPH_DUE} due", 101),
        "done": (f"{MONTH_GLYPH_DONE} Completed", 102),
        "predicted": (f"{MONTH_GLYPH_PREDICTED} Predicted end", 103),
        "event": (f"{MONTH_GLYPH_EVENT} Calendar event", 104),
    }
    legended = set()
    xs, bases, custom, hovers = [], [], [], []
    total_blocks = total_untimed = 0
    # Normalised the same way every other date in this function is (_as_date), so a caller
    # handing over a pd.Timestamp or an ISO string -- not only the bare datetime.date
    # month_selection itself returns -- still matches. None stays None, which is the
    # "nothing selected" case this loop never sets an index for.
    selected_date = _as_date(selected) if selected is not None else None
    selected_index = None
    sel_row = sel_col = None

    for row, week in enumerate(grid):
        for col, day in enumerate(week):
            if day is None:
                # Padding: part of the grid's shape, none of its content. A shape rather than a
                # bar, so it is structurally incapable of reporting a click. Drawn as an OUTLINE
                # on bare surface, where a real day gets a faint fill -- a tint merely lighter
                # than the real cells' was not enough to tell the two apart at a glance (checked
                # by rendering a Sunday-start month, where six of them lead the first row), and
                # on the dark theme it was invisible.
                shapes.append(dict(type="rect", xref="x", yref="y", layer="below",
                                   x0=col - half, x1=col + half, y0=row, y1=row + 1,
                                   fillcolor="rgba(0,0,0,0)",
                                   line=dict(color=_rgba(TL_INK_MUTED, 0.30), width=1)))
                continue

            cell = by_date.get(day, {"timed_hours": 0.0, "block_count": 0,
                                     "untimed": [], "timed": []})
            day_markers = markers_by_date.get(day, [])
            day_events = events_by_date.get(day, [])
            chips = _month_cell_chips(cell, day_markers, day_events, color_by)
            shown, dropped = _month_chip_cap(chips)

            total_blocks += int(cell.get("block_count", 0) or 0)
            total_untimed += len(cell.get("untimed", []))

            if selected_date is not None and day == selected_date:
                selected_index = len(xs)
                sel_row, sel_col = row, col
            xs.append(col)
            bases.append(row)
            custom.append([_MONTH_SELECTABLE_KIND, day.isoformat()])
            hovers.append(_month_cell_hover(day, cell, chips, dropped))

            is_today = day == today_date
            if is_today:
                # A tinted background, layer="below" so it sits UNDER the clickable Bar's own
                # translucent fill and tints through it -- it has to coexist with the selection
                # ring (an "above"-layer shape added once, after the whole grid loop), never
                # compete with it for the same visual layer.
                shapes.append(dict(type="rect", xref="x", yref="y", layer="below",
                                   x0=col - half, x1=col + half, y0=row, y1=row + 1,
                                   fillcolor=_rgba(TL_ACCENT, 0.10),
                                   line=dict(color=_rgba(TL_ACCENT, 0.55),
                                             width=MONTH_TODAY_RING_WIDTH)))
            annotations.append(dict(x=col - half + MONTH_CHIP_INSET, y=row + 0.06,
                                    xanchor="left", yanchor="top", showarrow=False,
                                    text=f"<b>{day.day}</b>",
                                    font=dict(size=13 if is_today else 12,
                                              color=TL_ACCENT if is_today else TL_INK_SECONDARY)))
            # No hour figure drawn on the cell itself -- the day's timed load used to draw here
            # as a plain number, but this chart carries no hour figure anywhere now, corner or
            # hover (see _month_cell_hover) or subtitle (see the subtitle-parts block below).

            for i, chip in enumerate(shown):
                if chip["kind"] in ("untimed", "timed"):
                    # Normalised the same way fig_week_calendar's own `_group` is
                    # (str(v or "").strip() or "(unlabelled)") before the lookup -- without
                    # this, a blank project/category (chip["project"] == "") could match a ""
                    # key a colour map built by kd.build_category_palette can carry for a
                    # blank-Category row, even though fig_week_calendar's own lookup
                    # (colors.get(group)) never reaches that key at all.
                    group = chip["project"] or "(unlabelled)"
                    hue = hues.get(group) or TL_INK_MUTED
                    fill, edge, ink, dash = hue, hue, _label_on(hue), "solid"
                elif chip["kind"] == "predicted":
                    # Grey, not a project hue: this date was DERIVED (kd.predicted_end), not
                    # entered. That, alongside its own ⧗ glyph, is what tells it apart from a
                    # real due date landing in the same cell -- which it often will, since a
                    # project's last due date is usually what predicts its end. Unaffected by
                    # `marker_color` -- that difference is the point (see this function's own
                    # docstring).
                    fill, edge = _rgba(TL_INK_SECONDARY, tint), TL_INK_SECONDARY
                    ink, dash = TL_INK_SECONDARY, "solid"
                elif chip["kind"] == "event":
                    fill, edge = "rgba(0,0,0,0)", event_edge
                    ink, dash = TL_INK_SECONDARY, event_dash
                elif chip["kind"] == "done":
                    # Same `marker_color` as a live start/due chip just below -- a done task
                    # date is still a task date, just one that already happened. Ink stays
                    # MUTED (not PRIMARY) so it still reads calmer than a still-live due date,
                    # told apart from an untagged start/due chip (which shares this exact hue
                    # whenever marker_color is None) by its own glyph (✓ vs ▶/◀) and ink (MUTED
                    # vs PRIMARY).
                    hue = marker_color or TL_INK_MUTED
                    fill, edge = _rgba(hue, tint), hue
                    ink, dash = TL_INK_MUTED, "solid"
                else:
                    # "start"/"due": a task marker's own "project" is its Special Project NAME,
                    # the only project-like thing it carries -- and that never appears in
                    # either live colour map (project or category), so this chip never had a
                    # real colour group to look up here in the first place. Every task
                    # start/due/done chip takes ONE hue instead -- `marker_color`, passed by
                    # the caller as the "Special Projects" PROJECT tag's own colour -- in BOTH
                    # colour modes, so a real block tagged Special Projects and a task date for
                    # one read as the same family. A caller that passes no marker_color keeps
                    # this chip MUTED, the exact pre-existing behaviour.
                    hue = marker_color or TL_INK_MUTED
                    fill, edge, ink, dash = _rgba(hue, tint), hue, TL_INK_PRIMARY, "solid"
                y0 = row + MONTH_CHIP_TOP + i * MONTH_CHIP_PITCH
                text = _truncate(chip["text"], _month_chip_chars(px_per_x, bool(chip["glyph"])))
                legend_key = legend_key_of.get(chip["kind"], chip["kind"])
                legend_name, legend_rank = legend_spec[legend_key]
                shapes.append(dict(
                    type="rect", xref="x", yref="y", layer="above",
                    x0=col + chip_x0, x1=col + chip_x1, y0=y0, y1=y0 + MONTH_CHIP_HEIGHT,
                    fillcolor=fill, line=dict(color=edge, width=1, dash=dash),
                    label=dict(text=(f"{chip['glyph']} {text}" if chip["glyph"] else text),
                               font=dict(size=10, color=ink),
                               textposition="middle left", padding=MONTH_CHIP_PAD_PX),
                    # Real legend toggling (see the comment above `legend_key_of`): the first
                    # chip of each legend key names it and carries showlegend=True, every later
                    # one of that key joins its legendgroup silently, and clicking that swatch
                    # hides every chip sharing the group -- including chips drawn in OTHER
                    # cells, since the group spans the whole figure, not just this one shape.
                    name=legend_name, legendgroup=f"__month_{legend_key}__",
                    showlegend=(legend_key not in legended), legendrank=legend_rank,
                ))
                legended.add(legend_key)
            if dropped:
                annotations.append(dict(
                    x=col + chip_x0, y=row + MONTH_CHIP_TOP + len(shown) * MONTH_CHIP_PITCH,
                    xanchor="left", yanchor="top", showarrow=False,
                    text=f"+{dropped} more", font=dict(size=10, color=TL_INK_MUTED)))

    # One trace, one point per real day: the only thing on this chart that can be clicked, and
    # the whole cell is its hit area rather than a marker somewhere inside it. Because it is the
    # ONLY clickable trace (unlike fig_week_calendar's one-per-colour-group), the selectedpoints
    # rule inverts: an empty list here would mean "everything is deliberately unselected" and
    # dim the whole month, so a selection outside this month -- the ordinary case when paging
    # between months -- is left UNSET rather than set to []. Left unset, Plotly applies no
    # selection styling at all, which is the "nothing selected" state this chart starts in.
    fig.add_trace(go.Bar(
        x=xs, base=bases, y=[1] * len(xs), width=MONTH_CELL_WIDTH,
        marker=dict(color=_rgba(TL_INK_SECONDARY, 0.05), cornerradius=4,
                    line=dict(color=TL_GRID, width=1)),
        customdata=custom, hovertext=hovers, hoverinfo="text", showlegend=False,
        selectedpoints=([selected_index] if selected_index is not None else None),
    ))

    # The positive selection mark itself -- drawn only when `selected` names a day actually
    # IN this month (sel_row/sel_col are only ever set inside the loop above, on the same
    # `day == selected_date` test selectedpoints itself uses), so a stale cross-month date
    # still renders with no ring at all, pixel-identical to no selection. Added AFTER every
    # chip shape above, so among the "above"-layer shapes it stacks on top of them rather
    # than being covered by one -- a ring that a chip could paint over would be invisible on
    # exactly the crowded days where a glance most needs it.
    if sel_row is not None:
        shapes.append(dict(type="rect", xref="x", yref="y", layer="above",
                           x0=sel_col - half, x1=sel_col + half, y0=sel_row, y1=sel_row + 1,
                           fillcolor="rgba(0,0,0,0)",
                           line=dict(color=TL_INK_PRIMARY, width=MONTH_SELECTED_RING_WIDTH)))

    # The one and only shapes/annotations assignment -- see the comment above `shapes, annotations
    # = [], []`.
    fig.update_layout(shapes=shapes, annotations=annotations)

    fig.update_xaxes(range=[-0.5, 6.5], tickvals=list(range(7)),
                     ticktext=[f"<b>{d}</b>" for d in DAY_NAMES],
                     side="top", showgrid=False, zeroline=False,
                     tickfont=dict(size=12, color=TL_INK_SECONDARY))
    # Reversed by hand rather than by autorange: with explicit bar bases an autoranged reversal
    # also flips where `base` is measured from (the same reason fig_week_calendar sets its own).
    fig.update_yaxes(range=[n_rows, 0], visible=False)

    # No hour figure here -- only counts. Both wordings say "planned", matching the per-chip
    # hover word (_MONTH_CHIP_HOVER_WORD) which already called a timed block "planned, timed"
    # and an untimed one "planned".
    parts = []
    if total_blocks:
        parts.append(f"{total_blocks} timed planned block{'' if total_blocks == 1 else 's'}")
    if total_untimed:
        parts.append(f"{total_untimed} untimed planned block{'' if total_untimed == 1 else 's'}")
    # Split by MARKER KIND, not one combined "task date" count -- `markers` holds four kinds
    # (start/due/done/predicted, see kd.task_markers), and a predicted end is a DERIVED project
    # date, not a task date at all; a single combined count silently folded it in (a month
    # whose only markers are a predicted end and its own due dates would misreport the due
    # count by one). Wording: "task start(s)" / "task due(s)" for the plural of "due", and
    # "predicted end(s)" with no "Special Project" prefix (a predicted end is a project-level
    # fact, not a per-task one). DONE markers get their own part too -- a month whose markers
    # are ONLY done ones (every start/due/predicted count at zero, no blocks, no events) would
    # otherwise fall through every `if` here with nothing appended, reading "Nothing planned
    # this month yet" even though the grid is drawing a real ✓ chip. A done task's own chip
    # (✓, muted) is still drawn on the grid and still counted in task_markers' own data
    # regardless of this tally.
    n_task_start = sum(1 for m in markers if m.get("kind") == "start")
    n_task_due = sum(1 for m in markers if m.get("kind") == "due")
    n_task_done = sum(1 for m in markers if m.get("kind") == "done")
    n_predicted = sum(1 for m in markers if m.get("kind") == "predicted")
    if n_task_start:
        parts.append(f"{n_task_start} Special Project task start"
                     f"{'' if n_task_start == 1 else 's'}")
    if n_task_due:
        parts.append(f"{n_task_due} Special Project task due"
                     f"{'' if n_task_due == 1 else 's'}")
    if n_task_done:
        parts.append(f"{n_task_done} Special Project task{'' if n_task_done == 1 else 's'} "
                     f"completed")
    if n_predicted:
        parts.append(f"{n_predicted} predicted end{'' if n_predicted == 1 else 's'}")
    n_events = sum(len(v) for v in events_by_date.values())
    if n_events:
        parts.append(f"{n_events} calendar event{'' if n_events == 1 else 's'}")
    layout = base_layout(first.strftime("%B %Y"), width=None,
                         height=int(n_rows * MONTH_CELL_PX + MONTH_MARGIN_TOP
                                    + MONTH_MARGIN_BOTTOM),
                         subtitle=" · ".join(parts) or "Nothing planned this month yet")
    # Same reason fig_week_calendar pins its own: the title block and the day headers (on the
    # x-axis's top side) draw into one shared top margin, and left to itself the title can sit
    # low enough in it to run into them.
    layout["title"]["automargin"] = True
    layout["title"]["yref"] = "container"
    fig.update_layout(
        **layout, barmode="overlay", bargap=0,
        margin=dict(l=MONTH_MARGIN_LEFT, r=MONTH_MARGIN_RIGHT,
                    t=MONTH_MARGIN_TOP, b=MONTH_MARGIN_BOTTOM),
        # `legended` holds exactly the legend keys that actually got a showlegend=True chip
        # shape above -- one swatch per chip kind ACTUALLY on screen, same promise the old
        # dummy-trace legend made, just driven by the real shapes instead of a parallel set.
        showlegend=bool(legended),
        legend=dict(orientation="h", yanchor="top", y=-0.01, xanchor="left", x=0,
                    font=dict(size=12), title=dict(text="")),
    )
    return fig


def month_selection(event):
    """The DATE behind a click on fig_planner_month, as a datetime.date, or None when nothing
    is selected.

    A sibling of calendar_selection rather than an extension of it: that function's
    ("tracked"/"planner", id) contract is already in use on the Time Tracker, and widening it to
    also mean "a day" would make every caller ask which of two unrelated things it got back.

    Its stance is copied exactly, though, and for the same reason: anything unexpected is read as
    NO selection rather than guessed at. Only this chart's own "month_day" customdata counts, and
    the date must be a complete ISO day (date.fromisoformat, not pandas' lenient parsing, which
    would read a bare "2027" as 1 January) -- a mis-mapped click here opens the wrong day, and
    whatever is then planned lands on it."""
    if not event:
        return None
    selection = getattr(event, "selection", None)
    if selection is None and isinstance(event, dict):
        selection = event.get("selection")
    points = getattr(selection, "points", None)
    if points is None and isinstance(selection, dict):
        points = selection.get("points")
    if not points:
        return None
    first = points[0]
    data = first.get("customdata") if isinstance(first, dict) else getattr(first, "customdata", None)
    if not data or len(data) < 2 or str(data[0]) != _MONTH_SELECTABLE_KIND:
        return None
    try:
        return dt.date.fromisoformat(str(data[1]))
    except (ValueError, TypeError):
        return None
