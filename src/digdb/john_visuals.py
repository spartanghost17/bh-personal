"""Fixed-layout PNG slides for John's migration progress meeting."""

from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Patch
from matplotlib.ticker import MaxNLocator, PercentFormatter


NAVY = "#17365d"
INK = "#16283e"
MUTED = "#516174"
BACKGROUND = "#f7f9fc"
GREEN = "#4c9b64"
AMBER = "#e5aa34"
RED = "#d96565"
BLUE = "#3779ba"
PALE = "#e5ebf3"


def _canvas(title: str, subtitle: str):
    fig = plt.figure(figsize=(14, 8), dpi=160, facecolor=BACKGROUND)
    fig.text(.055, .945, title, fontsize=24, fontweight="bold", color=NAVY, va="top")
    fig.text(.055, .893, subtitle, fontsize=11, color=MUTED, va="top")
    return fig


def _footer(fig, text: str):
    fig.text(.055, .035, text, fontsize=9, color=MUTED, va="bottom")


def _card(fig, x: float, label: str, value: int, detail: str):
    fig.patches.append(FancyBboxPatch((x, .705), .27, .135,
                                     boxstyle="round,pad=0.008,rounding_size=0.012",
                                     transform=fig.transFigure, facecolor="white", edgecolor=PALE))
    fig.text(x + .018, .813, label, fontsize=10, color=MUTED, va="top")
    fig.text(x + .018, .78, f"{value:,}", fontsize=25, color=NAVY, fontweight="bold", va="top")
    fig.text(x + .018, .733, detail, fontsize=9, color=MUTED, va="top")


def _axis(ax):
    ax.set_facecolor(BACKGROUND)
    ax.spines[["top", "right", "left"]].set_visible(False)
    ax.spines["bottom"].set_color("#aeb9c7")
    ax.tick_params(axis="both", labelsize=10, colors=INK, length=0)
    ax.grid(axis="x", color=PALE, zorder=0)
    ax.set_axisbelow(True)


def _save(fig, path: Path):
    fig.savefig(path, dpi=160, facecolor=BACKGROUND)
    plt.close(fig)


def render_report_images(directory: Path, data: dict) -> list[Path]:
    """Render presentation images from the same counts used by the workbook."""
    directory = Path(directory)
    directory.mkdir(parents=True, exist_ok=True)
    types = ("LaserScan", "Non-LaserScan")
    physical = data["physical"]
    jobs = data["jobs"]
    readiness = data["readiness"]
    statuses = data["statuses"]
    outputs = sum(statuses[s] for s in ("PASSED", "PASSED_WITH_REVIEW", "FAILED_VALIDATION"))

    fig = _canvas("Migration scope and volume", "2023–2025 source workbooks · latest saved migration register")
    _card(fig, .055, "PHYSICAL SOURCE FILES", sum(physical.values()), "Each Excel workbook counted once")
    _card(fig, .365, "DERIVED JOBS", sum(jobs.values()), "Contracts or target sheets in the register")
    _card(fig, .675, "MIGRATED FEATURE ROWS", data["features"], "Rows written to converted outputs")
    ax = fig.add_axes([.12, .27, .34, .32])
    values = [physical[t] for t in types]
    bars = ax.barh(types, values, color=[BLUE, NAVY], height=.48)
    _axis(ax)
    ax.set_title("Physical source files", fontsize=14, color=INK, pad=16, fontweight="bold")
    ax.set_xlabel("Workbooks", color=MUTED, labelpad=9)
    ax.set_xlim(0, max(values + [1]) * 1.2)
    ax.xaxis.set_major_locator(MaxNLocator(integer=True, nbins=5))
    ax.bar_label(bars, labels=[f"{v:,}" for v in values], padding=5, fontsize=11, color=INK)
    ax.invert_yaxis()
    ax = fig.add_axes([.60, .27, .34, .32])
    values = [jobs[t] for t in types]
    bars = ax.barh(types, values, color=[BLUE, NAVY], height=.48)
    _axis(ax)
    ax.set_title("Jobs derived from source files", fontsize=14, color=INK, pad=16, fontweight="bold")
    ax.set_xlabel("Registered jobs", color=MUTED, labelpad=9)
    ax.set_xlim(0, max(values + [1]) * 1.2)
    ax.xaxis.set_major_locator(MaxNLocator(integer=True, nbins=5))
    ax.bar_label(bars, labels=[f"{v:,}" for v in values], padding=5, fontsize=11, color=INK)
    ax.invert_yaxis()
    fig.text(.055, .16, f"{outputs:,} converted outputs produced · {statuses['SKIPPED_NOT_CORRELATION_SOURCE']:,} source jobs excluded",
             fontsize=14, color=NAVY, fontweight="bold")
    _footer(fig, "One physical workbook may yield multiple jobs. Feature rows exclude skipped and technically failed jobs.")
    first = directory / "01_scope_and_volume.png"
    _save(fig, first)

    fig = _canvas("Readiness and conversion outcomes", "Readiness is assessed per physical file; outcomes are counted per derived job")
    colors = (GREEN, AMBER, RED)
    ax = fig.add_axes([.30, .56, .62, .25])
    for y, name in enumerate(types):
        counts = readiness[name]
        eligible = sum(counts[c] for c in ("Green", "Amber", "Red"))
        left = 0.0
        for label, color in zip(("Green", "Amber", "Red"), colors):
            share = counts[label] / eligible if eligible else 0
            ax.barh(y, share, left=left, height=.48, color=color)
            if share >= .12:
                ax.text(left + share / 2, y, f"{share:.0%}", ha="center", va="center",
                        color="white" if label != "Amber" else INK, fontsize=11, fontweight="bold")
            left += share
    _axis(ax)
    ax.set_yticks([])
    ax.invert_yaxis()
    ax.set_xlim(0, 1)
    ax.xaxis.set_major_formatter(PercentFormatter(1))
    ax.set_xticks([0, .25, .5, .75, 1])
    ax.set_title("Eligible physical files · Green / Amber / Red", loc="left", fontsize=14, color=INK, pad=13, fontweight="bold")
    fig.legend(handles=[Patch(facecolor=c, label=l) for l, c in zip(("Green", "Amber", "Red"), colors)],
               loc="upper left", bbox_to_anchor=(.26, .52), ncol=3, frameon=False, fontsize=10)
    for y, name in enumerate(types):
        c = readiness[name]
        fig.text(.055, .75 - y * .125, name, fontsize=11, color=INK, fontweight="bold")
        fig.text(.055, .72 - y * .125, f"G {c['Green']}  ·  A {c['Amber']}  ·  R {c['Red']}",
                 fontsize=10, color=MUTED)
    fig.text(.055, .475, "Derived job outcomes", fontsize=14, fontweight="bold", color=INK)
    labels = ("Accepted", "Business review", "Data follow-up", "Technical failure")
    values = (statuses["PASSED"], statuses["PASSED_WITH_REVIEW"], statuses["FAILED_VALIDATION"],
              sum(v for k, v in statuses.items() if k.startswith("FAILED_TECHNICAL")))
    ax = fig.add_axes([.25, .16, .67, .28])
    bars = ax.barh(labels, values, color=(GREEN, AMBER, RED, BLUE), height=.55)
    _axis(ax)
    ax.invert_yaxis()
    ax.set_xlim(0, max(values + (1,)) * 1.16)
    ax.xaxis.set_major_locator(MaxNLocator(integer=True, nbins=6))
    ax.set_xlabel("Derived jobs", color=MUTED, labelpad=8)
    ax.bar_label(bars, labels=[f"{v:,}" for v in values], padding=5, fontsize=11, color=INK)
    _footer(fig, "File readiness uses the worst derived job; red includes unstarted LaserScan and files with follow-up, even when other jobs passed.")
    second = directory / "02_readiness_and_outcomes.png"
    _save(fig, second)

    fig = _canvas("Work for Emma and Simon", "Use the Excel Job Tracker and LaserScan Inventory tabs to assign named owners")
    fig.text(.06, .79, "STAGE", fontsize=10, color=MUTED, fontweight="bold")
    fig.text(.47, .79, "COUNT", fontsize=10, color=MUTED, fontweight="bold")
    fig.text(.58, .79, "NEXT ACTION / HANDOFF", fontsize=10, color=MUTED, fontweight="bold")
    rows = [
        ("Converted · accepted", statuses["PASSED"], "Confirm acceptance", "John / approver", GREEN),
        ("Converted · business review", statuses["PASSED_WITH_REVIEW"], "Decide documented exceptions", "Emma/Simon", AMBER),
        ("Converted · data follow-up", statuses["FAILED_VALIDATION"], "Resolve missing inputs or approve exceptions", "Emma/Simon + source owners", RED),
        ("Confirmed in progress", data["in_progress"], "Continue assigned work", "Named owner in Excel tracker", BLUE),
        ("LaserScan files awaiting pilot", data["laser_backlog"], "Plan mapping and first conversion pilot", "Emma/Simon", "#8897aa"),
    ]
    for n, (stage, count, action, owner, color) in enumerate(rows):
        y = .70 - n * .122
        fig.patches.append(FancyBboxPatch((.055, y - .054), .89, .102,
                                         boxstyle="round,pad=0.003,rounding_size=0.008",
                                         transform=fig.transFigure, facecolor="white", edgecolor=PALE))
        fig.patches.append(FancyBboxPatch((.056, y - .052), .008, .098,
                                         boxstyle="square,pad=0", transform=fig.transFigure,
                                         facecolor=color, edgecolor=color))
        fig.text(.077, y + .015, stage, fontsize=12, color=INK, fontweight="bold", va="center")
        fig.text(.47, y, f"{count:,}", fontsize=19, color=NAVY, fontweight="bold", va="center")
        fig.text(.58, y + .014, action, fontsize=11, color=INK, va="center")
        fig.text(.58, y - .021, f"Suggested: {owner}", fontsize=9, color=MUTED, va="center")
    _footer(fig, "Counts reflect the saved register. 'In progress' and named ownership are editable work states, not automatically inferred from outcomes.")
    third = directory / "03_work_plan.png"
    _save(fig, third)
    return [first, second, third]
