#!/usr/bin/env python3
"""Summarise PC outcomes across proposal rounds, for reporting to the CBD.

Each call adds one round to final_ratings.csv in the output directory (a
repeat call replaces that round) and redraws every plot from all rounds:

  final_grades_by_round.png  final PC grades next to pre-meeting review means
  bands_and_outcomes.png     approved proposals by band, plus those not approved
  variance_by_round.png      share of grade spread from each source
  rounds_summary.csv         the numbers behind the plots

From 2026C (--scale new) the feedback reports only the band (A-D, or N), so the
band is read from the rating letter and there is no final grade; D and N count
as not approved.  Unfilled or undecided ratings (e.g. "A?") are left out.

final_ratings.csv holds proposal codes and ratings, so it is PC-confidential.
The plots and rounds_summary.csv are aggregates.  variance_by_round.png needs
rounds.csv from reviewer_monitor.py and skips rounds under 80% complete.

Example:
    python round_stats.py --session 2026B --scale old -r all_pc_reviews \\
        -a reviewer_assignments.txt --feedback-docx EVNPC_2026B_feedback.docx \\
        -o ../../pc_chair/round_stats
    python round_stats.py --session 2025B --scale old \\
        --legacy-dir previous_evnpc_chairs/Deadline-25B -o ../../pc_chair/round_stats
"""

from __future__ import annotations

import argparse
import csv
import html
import re
import sys
import zipfile
from collections import Counter
from pathlib import Path
from typing import Dict, List, Optional, Sequence

import matplotlib.pyplot as plt
import numpy as np

from reviewer_monitor import (
    BAND_EDGES,
    BLUE,
    FAINT,
    GRID,
    INK,
    LEGACY_CODE_RE,
    MUTED,
    ORANGE,
    PCT,
    SURFACE,
    load_grades,
    load_legacy_grades,
    to_ten_point,
)
from reviews_to_latex import read_text_with_fallback

FIELDS = ["session", "proposal", "outcome", "rating", "band", "final", "pre_meeting_mean", "n_reviews"]
# Segment colour and label colour; bands are ordered, so they share one hue.
SEGMENTS = (
    ("A", "#174f99", SURFACE),
    ("B", BLUE, SURFACE),
    ("C", "#a9cbf0", INK),
    ("Resubmit", ORANGE, INK),
    ("Rejected (D or N from 2026C)", FAINT, INK),
)
AQUA = "#1baf7a"
MIN_COMPLETE = 0.8


def parse_args(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Summarise PC outcomes across proposal rounds.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("--session", required=True, help="Session label, e.g. 2026B.")
    parser.add_argument("-r", "--reviews-dir", type=Path, default=Path("all_pc_reviews"))
    parser.add_argument("-a", "--assignments", type=Path, default=Path("reviewer_assignments.txt"))
    parser.add_argument("--feedback-docx", type=Path, help="Feedback .docx holding the final ratings.")
    parser.add_argument("--legacy-dir", type=Path, help="Round folder from the older chair scripts.")
    parser.add_argument("-o", "--output-dir", type=Path, default=Path("round_stats"))
    parser.add_argument(
        "--monitoring-dir",
        type=Path,
        default=None,
        help="Folder with rounds.csv from reviewer_monitor.py (default: reviewer_monitoring next to the output).",
    )
    parser.add_argument("--scale", choices=("new", "old"), default="new", help="Grade scale of this round.")
    return parser.parse_args(argv)


def docx_text(path: Path) -> str:
    """Return the paragraph text of a .docx, one paragraph per line."""
    with zipfile.ZipFile(path) as archive:
        xml = archive.read("word/document.xml").decode("utf-8")
    paragraphs = re.findall(r"<w:p[ >].*?</w:p>", xml, flags=re.S)
    # A line break or tab inside a paragraph becomes a space, so "Band B<br/>Numerical Rating: 2.8"
    # doesn't run together.
    pieces = r"<w:t(?: [^>]*)?>([^<]*)</w:t>|<w:(?:br|tab|cr)\b[^>]*/>"
    return "\n".join(
        html.unescape("".join(match.group(1) or " " for match in re.finditer(pieces, paragraph)))
        for paragraph in paragraphs
    )


def ratings_from_feedback(path: Path) -> Dict[str, str]:
    """Return {proposal: rating text} from a feedback document; an unfilled rating is ""."""
    found = re.findall(r"^Code:\s*(.*?)$.*?^EVN PC Rating:[ \t]*(.*?)[ \t]*$", docx_text(path), flags=re.S | re.M)
    ratings = {}
    for header, rating in found:
        code = LEGACY_CODE_RE.search(header)
        if code:
            ratings[code.group(1)] = rating
    return ratings


def ratings_from_chair_file(legacy_dir: Path) -> Dict[str, str]:
    """Return {proposal: rating text} from an older 0.CHAIR.ref file."""
    candidates = sorted((legacy_dir / "summary").glob("0.CHAIR.ref*"))
    if not candidates:
        raise FileNotFoundError(f"No 0.CHAIR.ref in {legacy_dir / 'summary'}")
    ratings = {}
    for block in re.split(r"^={20,}[ \t]*$", read_text_with_fallback(candidates[0]), flags=re.M):
        code = LEGACY_CODE_RE.search(block)
        grade = re.search(r"^\s*Grade\s*:[ \t]*(.*?)\s*$", block, flags=re.M | re.I)
        if code and grade:
            ratings[code.group(1)] = grade.group(1)
    return ratings


# New-scale feedback reports only the band, e.g. "B" or "Band B Numerical Rating: 2.8".
# A trailing "?" means the band is still undecided.
BAND_LETTER_RE = re.compile(r"^(?:(?i:band)\s*)?([ABCDN])(?![A-Za-z?])")
NUMBER_RE = re.compile(r"^\d+(\.\d+)?$")


def rating_band(rating: str) -> str:
    """Return the band letter (A, B, C, D or N) of a new-scale rating, or "".

    A bare 0-10 grade is placed in its band, since some entries give the number.
    """
    rating = rating.strip()
    match = BAND_LETTER_RE.match(rating)
    if match:
        return match.group(1)
    return band(float(rating)) if NUMBER_RE.match(rating) else ""


def classify(rating: str, scale: str = "old") -> str:
    """Sort a final rating into approved, resubmit, rejected, pending or unknown."""
    if not rating.strip():
        return "pending"
    if scale == "new":
        # No resubmit category on the new scale; D and N are not observed.
        letter = rating_band(rating)
        return {"": "unknown", "D": "rejected", "N": "rejected"}.get(letter, "approved")
    if re.search(r"resubmi", rating, re.I):
        return "resubmit"
    if re.search(r"reject", rating, re.I):
        return "rejected"
    return "approved" if re.match(r"\d+(\.\d+)?\s*$", rating) else "unknown"


def band(score: float) -> str:
    return "A" if score < BAND_EDGES[0] else "B" if score < BAND_EDGES[1] else "C" if score < BAND_EDGES[2] else "D"


def row_band(row: Dict[str, str]) -> str:
    """Band of an approved row: stored for new-scale rounds, derived from the final grade for older ones."""
    return row.get("band") or band(float(row["final"]))


def build_rows(session: str, ratings: Dict[str, str], grades: List[tuple], scale: str) -> List[Dict[str, str]]:
    rows = []
    for code, rating in sorted(ratings.items()):
        outcome = classify(rating, scale)
        if outcome in ("pending", "unknown"):
            continue
        # Review files can label a proposal "E26B001/EB120".
        reviews = [grade[2] for grade in grades if LEGACY_CODE_RE.search(grade[0]).group(1) == code]
        new_scale = scale == "new"
        rows.append({
            "session": session,
            "proposal": code,
            "outcome": outcome,
            "rating": rating,
            "band": rating_band(rating) if new_scale else "",
            # Only the band is reported on the new scale, so there is no final grade to plot.
            "final": f"{to_ten_point(float(rating), scale):.2f}" if outcome == "approved" and not new_scale else "",
            "pre_meeting_mean": f"{np.mean(reviews):.2f}" if reviews else "",
            "n_reviews": str(len(reviews)),
        })
    return rows


def update_ratings(path: Path, session: str, new_rows: List[Dict[str, str]]) -> List[Dict[str, str]]:
    """Replace this session in the CSV and return all rows, oldest first."""
    kept: List[Dict[str, str]] = []
    if path.is_file():
        with open(path, newline="", encoding="utf-8") as handle:
            kept = [row for row in csv.DictReader(handle) if row["session"] != session]
    merged = sorted(kept + new_rows, key=lambda row: (row["session"], row["proposal"]))
    with open(path, "w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=FIELDS)
        writer.writeheader()
        writer.writerows(merged)
    return merged


def summarise(rows: List[Dict[str, str]]) -> List[Dict[str, object]]:
    summary = []
    for session in sorted({row["session"] for row in rows}):
        group = [row for row in rows if row["session"] == session]
        approved = [row for row in group if row["outcome"] == "approved"]
        finals = np.array([float(row["final"]) for row in approved if row["final"]])
        pre = np.array([float(row["pre_meeting_mean"]) for row in approved if row["pre_meeting_mean"]])
        outcomes = Counter(row["outcome"] for row in group)
        bands = Counter(row_band(row) for row in approved)
        # Rounds that report bands only have no final grades.
        has_finals = len(finals) > 0
        summary.append({
            "session": session,
            "proposals": len(group),
            "approved": len(approved),
            "approved_pct": round(100 * len(approved) / len(group)),
            "resubmit": outcomes["resubmit"],
            "rejected": outcomes["rejected"],
            "band_a": bands["A"],
            "band_b": bands["B"],
            "band_c": bands["C"],
            "band_d": bands["D"],
            "final_median": round(float(np.median(finals)), 2) if has_finals else "",
            "final_sd": round(float(finals.std()), 2) if has_finals else "",
            "final_range": round(float(np.ptp(finals)), 2) if has_finals else "",
            "pre_meeting_median": round(float(np.median(pre)), 2),
            "pre_meeting_sd": round(float(pre.std()), 2),
        })
    return summary


def plot_grades(rows: List[Dict[str, str]], sessions: List[str], path: Path) -> None:
    rng = np.random.default_rng(1)
    fig, axes = plt.subplots(1, 2, figsize=(16.5, 6.9), sharex=True, sharey=True, constrained_layout=True)
    for ax, key, colour, title in zip(
        axes,
        ("pre_meeting_mean", "final"),
        (BLUE, ORANGE),
        ("Mean of reviewers' grades before the meeting", "Final PC grade"),
    ):
        for edge in BAND_EDGES[:2]:
            ax.axhline(edge, color=GRID, lw=1.2, zorder=0)
        for x, session in enumerate(sessions):
            values = np.array([
                float(row[key]) for row in rows
                if row["session"] == session and row["outcome"] == "approved" and row[key]
            ])
            if not len(values):
                continue
            ax.scatter(x + rng.uniform(-0.16, 0.16, len(values)), values, s=52, color=colour, alpha=0.65, lw=0, zorder=2)
            ax.plot([x - 0.3, x + 0.3], [np.median(values)] * 2, color=INK, lw=2, zorder=3, solid_capstyle="round")
        ax.set_title(title)
        ax.set_xticks(range(len(sessions)), sessions)
    axes[0].set_ylim(7, 0)
    axes[0].set_ylabel("Score on the 0-10 scale, 0 = best")
    fig.supxlabel(
        "Approved proposals only. Black bar = median. On the old scale, 1.0 = 2.5 and 1.5 = 5.0. "
        "From 2026C only the band is reported, so there is no final grade",
        fontsize=15,
        color=MUTED,
    )
    fig.savefig(path, dpi=170)
    plt.close(fig)


def plot_outcomes(summary: List[Dict[str, object]], path: Path) -> None:
    keys = {"A": "band_a", "B": "band_b", "C": "band_c", "Resubmit": "resubmit", "Rejected (D or N from 2026C)": "rejected"}
    x = np.arange(len(summary))
    fig, ax = plt.subplots(figsize=(12.9, 7.2), constrained_layout=True)
    bottom = np.zeros(len(summary))
    for name, colour, text_colour in SEGMENTS:
        counts = np.array([row[keys[name]] for row in summary], dtype=float)
        ax.bar(x, counts, 0.62, bottom=bottom, color=colour, edgecolor=SURFACE, linewidth=2, label=name, zorder=2)
        for index, count in enumerate(counts):
            if count >= 2:
                ax.text(index, bottom[index] + count / 2, f"{count:.0f}", ha="center", va="center", color=text_colour, fontsize=14, zorder=3)
        bottom += counts
    for index, row in enumerate(summary):
        ax.text(index, bottom[index] + 0.5, f"{row['approved_pct']}{PCT} approved", ha="center", color=MUTED, fontsize=14)
    ax.set_xticks(x, [row["session"] for row in summary])
    ax.set_ylabel("Proposals")
    ax.set_ylim(0, max(bottom) * 1.14)
    ax.grid(axis="y", color=GRID, lw=0.8, zorder=0)
    ax.set_axisbelow(True)
    ax.set_title("Round outcomes, with final grades in the proposed A/B/C bands")
    handles, labels = ax.get_legend_handles_labels()
    ax.legend(handles[::-1], labels[::-1], loc="center left", bbox_to_anchor=(1, 0.5), frameon=False)
    fig.savefig(path, dpi=170)
    plt.close(fig)


def plot_variance(rounds_path: Path, path: Path) -> Optional[List[Dict[str, float]]]:
    if not rounds_path.is_file():
        return None
    shares = []
    with open(rounds_path, newline="", encoding="utf-8") as handle:
        for row in csv.DictReader(handle):
            if row["expected"] and float(row["grades"]) / float(row["expected"]) < MIN_COMPLETE:
                continue
            var = [float(row[key]) ** 2 for key in ("sd_proposal", "sd_reviewer", "sd_residual")]
            shares.append({"session": row["session"], "parts": [100 * value / sum(var) for value in var]})
    if not shares:
        return None
    x = np.arange(len(shares))
    fig, ax = plt.subplots(figsize=(12.9, 6.6), constrained_layout=True)
    bottom = np.zeros(len(shares))
    parts = (
        ("Differences between proposals that reviewers agree on", BLUE, SURFACE),
        ("Reviewer harshness", ORANGE, INK),
        ("Disagreement between reviewers and other noise", AQUA, INK),
    )
    for index, (name, colour, text_colour) in enumerate(parts):
        values = np.array([item["parts"][index] for item in shares])
        ax.bar(x, values, 0.62, bottom=bottom, color=colour, edgecolor=SURFACE, linewidth=2, label=name, zorder=2)
        for position, value in enumerate(values):
            ax.text(position, bottom[position] + value / 2, f"{value:.0f}{PCT}", ha="center", va="center", color=text_colour, fontsize=14, zorder=3)
        bottom += values
    ax.set_xticks(x, [item["session"] for item in shares])
    ax.set_ylabel(f"Share of the variance in reviewers' grades ({PCT})")
    ax.set_ylim(0, 100)
    ax.set_title("Where differences in reviewers' grades come from")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.08), ncols=1, frameon=False)
    fig.savefig(path, dpi=170)
    plt.close(fig)
    return shares


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = parse_args(argv)
    if args.legacy_dir:
        if not args.legacy_dir.is_dir():
            print(f"Legacy round folder not found: {args.legacy_dir}", file=sys.stderr)
            return 1
        ratings = ratings_from_chair_file(args.legacy_dir)
        grades = load_legacy_grades(args.legacy_dir, args.scale)
    else:
        if not args.feedback_docx or not args.feedback_docx.is_file():
            print(
                f"No final ratings for {args.session} yet: feedback document not found ({args.feedback_docx}).",
                file=sys.stderr,
            )
            return 1
        ratings = ratings_from_feedback(args.feedback_docx)
        grades = load_grades(args.reviews_dir, args.assignments, args.scale)
    if not ratings:
        print(f"No final ratings found for {args.session}.", file=sys.stderr)
        return 1

    pending = sorted(code for code, rating in ratings.items() if classify(rating, args.scale) == "pending")
    unknown = sorted(
        f"{code} ({rating!r})" for code, rating in ratings.items() if classify(rating, args.scale) == "unknown"
    )
    if pending:
        print(f"No rating yet, left out: {', '.join(pending)}", file=sys.stderr)
    if unknown:
        print(f"Could not classify, left out: {', '.join(unknown)}", file=sys.stderr)
    if pending or unknown:
        print(f"{args.session} numbers are provisional until every rating is filled in.", file=sys.stderr)
    if args.scale == "new":
        numeric = sorted(
            f"{code} ({rating} -> {rating_band(rating)})"
            for code, rating in ratings.items()
            if NUMBER_RE.match(rating.strip())
        )
        if numeric:
            print(f"Band taken from a bare grade (proposers should see the band only): {', '.join(numeric)}",
                  file=sys.stderr)

    new_rows = build_rows(args.session, ratings, grades, args.scale)
    if not new_rows:
        print(f"No usable ratings for {args.session} yet.", file=sys.stderr)
        return 1
    args.output_dir.mkdir(parents=True, exist_ok=True)
    rows = update_ratings(args.output_dir / "final_ratings.csv", args.session, new_rows)
    summary = summarise(rows)
    with open(args.output_dir / "rounds_summary.csv", "w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=list(summary[0]))
        writer.writeheader()
        writer.writerows(summary)

    sessions = [row["session"] for row in summary]
    plot_grades(rows, sessions, args.output_dir / "final_grades_by_round.png")
    plot_outcomes(summary, args.output_dir / "bands_and_outcomes.png")
    monitoring_dir = args.monitoring_dir or args.output_dir.parent / "reviewer_monitoring"
    if plot_variance(monitoring_dir / "rounds.csv", args.output_dir / "variance_by_round.png") is None:
        print(f"Skipped variance_by_round.png: no usable {monitoring_dir / 'rounds.csv'}", file=sys.stderr)

    latest = next(row for row in summary if row["session"] == args.session)
    print(f"{args.session}: {latest['proposals']} proposals, {latest['approved']} approved, "
          f"{latest['resubmit']} resubmit, {latest['rejected']} rejected")
    print(f"  Wrote {args.output_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
