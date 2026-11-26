"""Presentation PNGs built from the same register counts as John's Excel report."""

from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle
from matplotlib.ticker import MaxNLocator, PercentFormatter


NAVY = "#183452"
INK = "#1d2935"
MUTED = "#5c6977"
GRID = "#d9e0e6"
GREEN = "#42845c"
AMBER = "#bc8424"
RED = "#b85454"
BLUE = "#41749c"
GREY = "#8c99a6"
WHITE = "#ffffff"


def _page(number: int, title: str, subtitle: str):
    fig = plt.figure(figsize=(13.33, 7.5), dpi=160, facecolor=WHITE)
    fig.text(.055, .958, "DIGDB  /  MIGRATION DELIVERY", fontsize=9, weight="bold", color=BLUE, va="top")
    fig.text(.94, .958, f"{number:02d} / 04", fontsize=9, color=MUTED, ha="right", va="top")
    fig.text(.055, .91, title, fontsize=22, weight="bold", color=NAVY, va="top")
    fig.text(.055, .855, subtitle, fontsize=10, color=MUTED, va="top")
    fig.add_artist(plt.Line2D([.055, .945], [.825, .825], transform=fig.transFigure, color=GRID, lw=1))
    return fig


def _footer(fig, text: str):
    fig.add_artist(plt.Line2D([.055, .945], [.069, .069], transform=fig.transFigure, color=GRID, lw=1))
    fig.text(.055, .045, text, fontsize=8.5, color=MUTED, va="center")


def _metric(fig, x: float, label: str, value: int, detail: str):
    fig.text(x, .75, label.upper(), fontsize=9, weight="bold", color=MUTED)
    fig.text(x, .687, f"{value:,}", fontsize=28, weight="bold", color=NAVY)
    fig.text(x, .655, detail, fontsize=9, color=MUTED)
    fig.add_artist(plt.Line2D([x, x + .255], [.63, .63], transform=fig.transFigure, color=GRID, lw=1))


def _axis(ax, title: str, unit: str):
    ax.set_title(title, loc="left", fontsize=12, color=INK, weight="bold", pad=12)
    ax.set_xlabel(unit, fontsize=9, color=MUTED, labelpad=7)
    ax.set_axisbelow(True)
    ax.grid(axis="x", color=GRID, lw=.7)
    ax.spines[["top", "right", "left"]].set_visible(False)
    ax.spines["bottom"].set_color(GRID)
    ax.tick_params(axis="both", colors=INK, labelsize=9, length=0)
    ax.xaxis.set_major_locator(MaxNLocator(integer=True, nbins=5))


def _barh(ax, labels, values, colors, title, unit):
    bars = ax.barh(labels, values, color=colors, height=.52)
    _axis(ax, title, unit)
    ax.invert_yaxis()
    ax.set_xlim(0, max([1, *values]) * 1.18)
    ax.bar_label(bars, labels=[f"{n:,}" for n in values], padding=5, fontsize=9, color=INK)


def _save(fig, path: Path):
    fig.savefig(path, dpi=160, facecolor=WHITE)
    plt.close(fig)


def render_report_images(directory: Path, data: dict) -> list[Path]:
    """Produce four image files suitable for a slide deck or email attachment."""
    directory = Path(directory)
    directory.mkdir(parents=True, exist_ok=True)
    (directory / "03_work_plan.png").unlink(missing_ok=True)  # Retired filename from the older three-image pack.
    types = ("LaserScan", "Non-LaserScan")
    physical, file_states, statuses = data["physical"], data["file_states"], data["statuses"]
    outputs = sum(statuses[s] for s in ("PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION"))

    fig = _page(1, "Delivery scope and volume", "2023-2025 source workbooks, derived outputs and feature rows")
    _metric(fig, .055, "Physical source workbooks", sum(physical.values()), "Each original Excel file counted once")
    _metric(fig, .365, "Derived output files", outputs, "One output per processed job")
    _metric(fig, .675, "Migrated feature rows", data["features"], "Rows written to output workbooks")
    ax = fig.add_axes([.12, .24, .34, .30])
    _barh(ax, types, [physical[t] for t in types], [BLUE, NAVY], "Original workbooks", "Physical Excel files")
    ax = fig.add_axes([.60, .24, .34, .30])
    _barh(ax, types, [data["outputs_by_type"][t] for t in types], [BLUE, NAVY],
          "Converted output workbooks", "Derived Excel files")
    fig.text(.055, .145, f"{sum(data['jobs'].values()):,} register entries: {outputs:,} contract outputs and "
             f"{statuses['SKIPPED_NOT_CORRELATION_SOURCE']:,} excluded source.", fontsize=10.5, color=NAVY)
    extra_outputs = data["target_schema_jobs"] - data["target_schema_sheets"]
    fig.text(.055, .112,
             f"{data['target_schema_sheets']:,} existing-schema worksheets now yield "
             f"{data['target_schema_jobs']:,} contract outputs (+{extra_outputs:,}); source scope did not grow.",
             fontsize=9.5, color=MUTED)
    _footer(fig, "Physical workbooks are counted once. A workbook may contain several PPS contracts and produce several outputs.")
    first = directory / "01_scope_and_volume.png"
    _save(fig, first)

    fig = _page(2, "Readiness and output outcomes", "Physical source workbooks and derived output workbooks use different counting units")
    ax = fig.add_axes([.31, .53, .62, .23])
    states = (("Accepted without review", GREEN), ("Business review", AMBER),
              ("Data follow-up", RED), ("Technical failure", BLUE), ("Not started", GREY))
    for y, name in enumerate(types):
        counts = file_states[name]
        eligible = sum(counts[label] for label, _ in states)
        left = 0.0
        for label, color in states:
            share = counts[label] / eligible if eligible else 0
            ax.barh(y, share, left=left, color=color, height=.46)
            if share >= .13:
                ax.text(left + share / 2, y, f"{share:.0%}", ha="center", va="center",
                        color=WHITE, fontsize=9, weight="bold")
            left += share
        fig.text(.055, .73 - y * .115, name, fontsize=10, color=INK, weight="bold")
        details = [(label, color) for label, color in states if counts[label]]
        for line, (label, color) in enumerate(details):
            line_y = .702 - y * .115 - line * .018
            fig.patches.append(Rectangle((.055, line_y - .004), .007, .011,
                                         transform=fig.transFigure, facecolor=color, edgecolor="none"))
            fig.text(.068, line_y, f"{label}: {counts[label]}", fontsize=8.5,
                     color=MUTED, va="center")
    ax.set_yticks([])
    ax.invert_yaxis()
    ax.set_xlim(0, 1)
    ax.set_xticks([0, .25, .5, .75, 1])
    ax.xaxis.set_major_formatter(PercentFormatter(1))
    ax.tick_params(axis="x", labelsize=9, colors=INK, length=0)
    ax.spines[["top", "right", "left"]].set_visible(False)
    ax.spines["bottom"].set_color(GRID)
    ax.grid(axis="x", color=GRID, lw=.7)
    ax.set_axisbelow(True)
    ax.set_title("Physical file readiness", loc="left", fontsize=12, color=INK, weight="bold", pad=12)
    ax = fig.add_axes([.30, .145, .63, .27])
    labels = ("Accepted", "Business review", "Data follow-up", "Technical failure")
    counts = (statuses["PASSED"], statuses["PASSED_WITH_REVIEW"], statuses["FAILED_VALIDATION"],
              sum(v for k, v in statuses.items() if k.startswith("FAILED") and k != "FAILED_VALIDATION"))
    _barh(ax, labels, counts, (GREEN, AMBER, RED, BLUE), "Derived output outcomes", "Output files")
    _footer(fig, "Physical-file status follows its most urgent derived job. LaserScan is not started while its column mapping is pending.")
    second = directory / "02_readiness_and_outcomes.png"
    _save(fig, second)

    fig = _page(3, "Feature rows migrated", "Output rows are counted whether an output passed or needs review")
    _metric(fig, .055, "Rows written to output files", data["features"], "All converted Non-LaserScan jobs")
    fig.text(.41, .726, "A finding on an output does not mean every row in it is wrong.",
             fontsize=11, color=NAVY, weight="bold")
    fig.text(.41, .684, "Row counts describe volume; approval is tracked separately.", fontsize=10, color=MUTED)
    ax = fig.add_axes([.13, .235, .32, .30])
    years = sorted(data["rows_by_year"])
    _barh(ax, [str(y) for y in years], [data["rows_by_year"][y] for y in years],
          [BLUE] * len(years), "Output rows by source year", "Feature rows")
    ax = fig.add_axes([.65, .235, .29, .30])
    _barh(ax, ["Accepted", "Business review", "Data follow-up"],
          [data["rows_by_status"][s] for s in ("PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION")],
          (GREEN, AMBER, RED), "Rows by output status", "Feature rows")
    fig.text(.055, .125, f"{data['rows_by_status']['FAILED_VALIDATION']:,} rows are in converted output files "
             "with validation findings; this is not a count of defective rows.", fontsize=10, color=NAVY)
    _footer(fig, "Rows come from the saved register's output_rows field. LaserScan has no migrated rows in this run.")
    third = directory / "03_feature_rows.png"
    _save(fig, third)

    fig = _page(4, "Delivery plan and ownership", "Current register outcomes and agreed next steps")
    cols = (.055, .405, .515, .725)
    for x, label in zip(cols, ("WORKSTREAM", "VOLUME", "OWNER", "NEXT MILESTONE")):
        fig.text(x, .76, label, fontsize=9, weight="bold", color=MUTED)
    rows = [
        ("Converted outputs available", f"{outputs:,} files", "Emma/Simon", "Review and hand off", NAVY),
        ("Business review", f"{statuses['PASSED_WITH_REVIEW']:,} files", "Emma/Simon", "Decide recorded exceptions", AMBER),
        ("Data follow-up", f"{statuses['FAILED_VALIDATION']:,} files", "Emma/Simon + owners", "Resolve or approve gaps", RED),
        ("LaserScan column mapping", f"{physical['LaserScan']:,} source files", "Emma", "Expected midweek of 30 Nov", BLUE),
        ("LaserScan script and pilot", "Not started", "Emma/Simon", "Begin after mapping arrives", BLUE),
        ("Bulk backend upload", "Investigation", "Owner to confirm", "Assess upload script/API", BLUE),
    ]
    for n, (name, volume, owner, action, accent) in enumerate(rows):
        y = .702 - n * .095
        if n % 2 == 0:
            fig.patches.append(Rectangle((.05, y - .045), .90, .082,
                                         transform=fig.transFigure, facecolor="#f6f8fa", edgecolor="none"))
        fig.patches.append(Rectangle((.05, y - .045), .003, .082,
                                     transform=fig.transFigure, facecolor=accent, edgecolor="none"))
        fig.text(cols[0], y, name, fontsize=10, weight="bold", color=INK, va="center")
        fig.text(cols[1], y, volume, fontsize=10, color=INK, va="center")
        fig.text(cols[2], y, owner, fontsize=9.5, color=INK, va="center")
        fig.text(cols[3], y, action, fontsize=9.5, color=INK, va="center")
    fig.text(.055, .112, f"Confirmed in progress: {data['in_progress']:,}. Work state is entered manually in Excel; "
             "the register does not infer live activity.", fontsize=9.5, color=NAVY)
    _footer(fig, "Timing for the LaserScan mapping is Emma's estimate. Bulk upload remains an investigation, with owner to confirm.")
    fourth = directory / "04_delivery_plan.png"
    _save(fig, fourth)
    return [first, second, third, fourth]
