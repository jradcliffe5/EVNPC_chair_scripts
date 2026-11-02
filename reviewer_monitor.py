#!/usr/bin/env python3
"""Monitor how PC reviewers use the grade scale, within and across rounds.

Reads the same renamed review files as reviews_to_latex.py, converts grades to
the 0-10 scale (0 best) and fits

    score = mu + quality + severity + beta*expert + residual

by REML, with quality and severity as random effects.  This is a diagnostic:
it does not change any proposal grade.

Outputs in <output-dir>/<session>/:
  group_reviewers.png        grades per anonymised reviewer, before and after
  group_severity_spread.png  severity offset, spread and consensus agreement
  reviewers_anonymised.csv   the same numbers as a table
  private/                   chair only: reviewer key and one page per reviewer

Outputs in <output-dir>/:
  history_private.csv        one row per reviewer per round (chair only)
  rounds.csv, drift.png      panel-level trends across rounds

The group outputs carry no names or grade counts, so they can be shown to the
PC.  Labels are re-assigned each round (R01 = most lenient), so they cannot be
followed between rounds.

Example:
    python reviewer_monitor.py --session 2026C -r all_pc_reviews \\
        -a reviewer_assignments.txt -o ../../pc_chair/reviewer_monitoring
    python reviewer_monitor.py --session 2026B --scale old -r all_pc_reviews \\
        -a reviewer_assignments.txt -o ../../pc_chair/reviewer_monitoring

Rounds from before these scripts (Deadline-25A etc.) use --legacy-dir, which
reads summary/*.ref and proposals/list.dat*.  Reviewers in those files are
initials only, so they get group outputs but no private pages:
    python reviewer_monitor.py --session 2025B --scale old \\
        --legacy-dir previous_evnpc_chairs/Deadline-25B \\
        -o ../../pc_chair/reviewer_monitoring
"""

from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from pathlib import Path
from typing import Dict, List, Optional, Sequence

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from scipy.optimize import minimize

from reviews_to_latex import (
    apply_assignments,
    load_assignments,
    merge_summaries,
    parse_numeric_grade,
    read_text_with_fallback,
)

BAND_EDGES = (2.5, 5.0, 7.5)
# Below this many grades a reviewer's severity estimate is mostly noise.
MIN_GRADES = 5
# A correlation from fewer grades than this is too noisy to flag anyone.
MIN_GRADES_TO_FLAG = 8
HISTORY_FIELDS = [
    "session", "reviewer", "n", "mean", "sd", "severity", "severity_se", "consensus_r", "share_a", "share_d",
]
LEGACY_CODE_RE = re.compile(r"\b([EG]\d\d[A-C]\d{3})\b")
ROUND_FIELDS = ["session", "scale", "grades", "expected", "reviewers", "proposals", "mean", "sd", "sd_proposal", "sd_reviewer", "sd_residual"]

BLUE, ORANGE = "#2a78d6", "#eb6834"
SURFACE, INK, MUTED, GRID, FAINT = "#fcfcfb", "#0b0b0b", "#52514e", "#e4e3df", "#cfcec9"
# Ignore personal matplotlibrc settings (e.g. text.usetex) so plots always match.
plt.rcdefaults()
plt.rcParams.update({
    "figure.facecolor": SURFACE, "axes.facecolor": SURFACE, "savefig.facecolor": SURFACE,
    "text.color": INK, "axes.labelcolor": MUTED, "axes.edgecolor": GRID,
    "xtick.color": MUTED, "ytick.color": MUTED, "font.size": 10.5,
    "axes.spines.top": False, "axes.spines.right": False, "axes.titleweight": "semibold",
    "axes.titlesize": 11.5, "axes.titlelocation": "left", "legend.frameon": False,
})


def parse_args(argv: Optional[Sequence[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Plot how PC reviewers use the grade scale.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("--session", required=True, help="Session label, e.g. 2026C.")
    parser.add_argument("-r", "--reviews-dir", type=Path, default=Path("all_pc_reviews"))
    parser.add_argument("-a", "--assignments", type=Path, default=Path("reviewer_assignments.txt"))
    parser.add_argument("-o", "--output-dir", type=Path, default=Path("reviewer_monitoring"))
    parser.add_argument(
        "--legacy-dir",
        type=Path,
        default=None,
        help="Round folder from the older chair scripts; replaces --reviews-dir and --assignments.",
    )
    parser.add_argument(
        "--scale",
        choices=("new", "old"),
        default="new",
        help="new: grades are already 0-10. old: convert from 0.5-2.5 (default: new).",
    )
    return parser.parse_args(argv)


def to_ten_point(grade: float, scale: str) -> float:
    """Return a grade on the 0-10 scale, capping anything beyond the old range."""
    value = grade if scale == "new" else (grade - 0.5) * 5
    return min(10.0, max(0.0, value))


def load_grades(reviews_dir: Path, assignments_path: Path, scale: str) -> List[tuple]:
    """Return (proposal, reviewer, score, expert) for every numeric grade."""
    summaries = merge_summaries(sorted(reviews_dir.glob("*.txt")))
    apply_assignments(summaries, load_assignments(assignments_path))
    rows = []
    for code, summary in summaries.items():
        for review in summary.reviews:
            grade = parse_numeric_grade(review.grade.strip())
            if grade is not None:
                rows.append((code, review.reviewer, to_ten_point(grade, scale), int(review.role in (1, 2))))
    return rows


def load_legacy_roles(legacy_dir: Path) -> Dict[str, set]:
    """Return {proposal: {primary and secondary initials}} from list.dat."""
    candidates = [p for p in sorted((legacy_dir / "proposals").glob("list.dat*")) if "notes" not in p.name]
    if not candidates:
        raise FileNotFoundError(f"No list.dat found in {legacy_dir / 'proposals'}")
    roles: Dict[str, set] = {}
    for line in read_text_with_fallback(candidates[0]).splitlines():
        fields = line.split("&")
        code = LEGACY_CODE_RE.search(fields[2]) if len(fields) > 2 else None
        if code:
            roles[code.group(1)] = {fields[0].strip(), fields[1].strip()}
    return roles


def load_legacy_grades(legacy_dir: Path, scale: str) -> List[tuple]:
    """Return (proposal, reviewer, score, expert) from the older .ref files.

    Files are named <number>.<initials>.ref.  The CHAIR file holds consensus
    grades, not a review, and a "co-I" grade marks a conflict.
    """
    roles = load_legacy_roles(legacy_dir)
    rows = []
    for path in sorted((legacy_dir / "summary").glob("*.ref")):
        initials = path.name.split(".")[1]
        if initials == "CHAIR":
            continue
        for block in re.split(r"^={20,}[ \t]*$", read_text_with_fallback(path), flags=re.M):
            code = LEGACY_CODE_RE.search(block)
            grade_line = re.search(r"^\s*Grade\s*:[ \t]*(.*)$", block, flags=re.M | re.I)
            if not code or not grade_line:
                continue
            grade = parse_numeric_grade(grade_line.group(1).strip())
            if grade is not None:
                expert = int(initials in roles.get(code.group(1), set()))
                rows.append((code.group(1), initials, to_ten_point(grade, scale), expert))
    return rows


def expected_grades(assignments_path: Path) -> int:
    """Count the reviewer slots in the assignments table."""
    text = assignments_path.read_text(encoding="utf-8").split("\n\n")[0]
    return sum(sum(1 for cell in row[1:] if cell.strip()) for row in list(csv.reader(io.StringIO(text)))[1:])


def fit_model(rows: List[tuple]) -> Dict[str, object]:
    """Fit the crossed random-effects model by REML."""
    proposals = sorted({row[0] for row in rows})
    reviewers = sorted({row[1] for row in rows})
    n = len(rows)
    y = np.array([row[2] for row in rows])
    X = np.column_stack([np.ones(n), [row[3] for row in rows]])
    p = np.array([proposals.index(row[0]) for row in rows])
    r = np.array([reviewers.index(row[1]) for row in rows])
    if X[:, 1].std() == 0:  # no primary/secondary information: drop the expert term
        X = X[:, :1]
    Zp, Zr = np.eye(len(proposals))[p], np.eye(len(reviewers))[r]
    Kp, Kr = Zp @ Zp.T, Zr @ Zr.T

    def restricted_nll(log_vars: np.ndarray) -> float:
        var_p, var_r, var_e = np.exp(log_vars)
        V = var_p * Kp + var_r * Kr + var_e * np.eye(n)
        V_inv = np.linalg.inv(V)
        A = X.T @ V_inv @ X
        beta = np.linalg.solve(A, X.T @ V_inv @ y)
        resid = y - X @ beta
        return 0.5 * (np.linalg.slogdet(V)[1] + np.linalg.slogdet(A)[1] + resid @ V_inv @ resid)

    starts = ([1, 0.5, 2], [0.5, 0.5, 1], [2, 0.1, 4])
    best = min(
        (
            minimize(restricted_nll, np.log(s), method="Nelder-Mead", options=dict(maxiter=4000, xatol=1e-4, fatol=1e-6))
            for s in starts
        ),
        key=lambda result: result.fun,
    )
    var_p, var_r, var_e = np.exp(best.x)
    V_inv = np.linalg.inv(var_p * Kp + var_r * Kr + var_e * np.eye(n))
    C = np.linalg.inv(X.T @ V_inv @ X)
    beta = C @ X.T @ V_inv @ y
    P = V_inv - V_inv @ X @ C @ X.T @ V_inv
    severity = var_r * Zr.T @ V_inv @ (y - X @ beta)
    severity_var = np.diag(var_r * np.eye(len(reviewers)) - var_r * var_r * Zr.T @ P @ Zr)
    expert = X[:, 1] if X.shape[1] > 1 else np.zeros(n)
    expert_beta = beta[1] if X.shape[1] > 1 else 0.0
    corrected = y - severity[r] - expert_beta * (expert - expert.mean())
    return dict(
        proposals=proposals, reviewers=reviewers, y=y, p=p, r=r, corrected=corrected,
        severity=severity, severity_se=np.sqrt(np.maximum(severity_var, 0)),
        sd_proposal=var_p ** 0.5, sd_reviewer=var_r ** 0.5, sd_residual=var_e ** 0.5,
    )


def consensus_agreement(fit: Dict[str, object], reviewer: int) -> Optional[float]:
    """Correlate a reviewer's grades with the mean of the other reviewers (B.6)."""
    y, p, r = fit["y"], fit["p"], fit["r"]
    own, others = [], []
    for index in np.where(r == reviewer)[0]:
        peers = y[(p == p[index]) & (r != reviewer)]
        if len(peers):
            own.append(y[index])
            others.append(peers.mean())
    if len(own) < MIN_GRADES or np.std(own) == 0 or np.std(others) == 0:
        return None
    return float(np.corrcoef(own, others)[0, 1])


def summarise(fit: Dict[str, object], session: str) -> List[Dict[str, object]]:
    """Return one summary row per reviewer, most lenient first."""
    y, r = fit["y"], fit["r"]
    rows = []
    for index in np.argsort(fit["severity"]):
        grades = y[r == index]
        rows.append({
            "index": int(index),
            "session": session,
            "reviewer": fit["reviewers"][index],
            "n": len(grades),
            "mean": float(grades.mean()),
            "sd": float(grades.std()),
            "severity": float(fit["severity"][index]),
            "severity_se": float(fit["severity_se"][index]),
            "consensus_r": consensus_agreement(fit, index),
            "share_a": float((grades < BAND_EDGES[0]).mean()),
            "share_d": float((grades >= BAND_EDGES[2]).mean()),
        })
    for rank, row in enumerate(rows, start=1):
        row["label"] = f"R{rank:02d}"
    return rows


def band_lines(ax: plt.Axes) -> None:
    for edge in BAND_EDGES:
        ax.axhline(edge, color=GRID, lw=1.2, zorder=0)


def draw_box(ax: plt.Axes, x: float, values: np.ndarray, colour: str, width: float = 0.5) -> None:
    """Whiskers to min/max, box to the quartiles, bar at the median.

    No individual points, so the plot does not reveal how many grades were given.
    """
    low, q1, median, q3, high = np.percentile(values, [0, 25, 50, 75, 100])
    ax.plot([x, x], [low, high], color=colour, lw=1.5, alpha=0.55, zorder=2, solid_capstyle="round")
    ax.add_patch(plt.Rectangle((x - width / 2, q1), width, q3 - q1, color=colour, alpha=0.3, lw=0, zorder=2))
    ax.plot([x - width / 2, x + width / 2], [median, median], color=colour, lw=2.5, zorder=3, solid_capstyle="round")


def plot_group_reviewers(fit: Dict[str, object], rows: List[Dict[str, object]], path: Path) -> None:
    fig, axes = plt.subplots(2, 1, figsize=(10, 6.4), sharex=True, sharey=True, constrained_layout=True)
    for ax, values, colour, title in zip(
        axes,
        (fit["y"], fit["corrected"]),
        (BLUE, ORANGE),
        ("Before: grades given by each reviewer", "After: the same grades with harshness and the expert offset removed"),
    ):
        band_lines(ax)
        for x, row in enumerate(rows):
            draw_box(ax, x, values[fit["r"] == row["index"]], colour)
        ax.set_title(title)
        ax.set_ylabel("Score, 0 = best")
        ax.set_ylim(10.5, -0.5)
    axes[1].set_xticks(range(len(rows)), [row["label"] for row in rows])
    axes[1].set_xlabel("Reviewer, anonymised, from most lenient to harshest. Box = middle 50%, bar = median, line = full range")
    fig.savefig(path, dpi=170)
    plt.close(fig)


def plot_group_severity(rows: List[Dict[str, object]], path: Path) -> None:
    fig, axes = plt.subplots(1, 3, figsize=(11, 4.2), sharey=True, constrained_layout=True)
    positions = np.arange(len(rows))
    axes[0].axvline(0, color=MUTED, lw=1, zorder=1)
    axes[0].errorbar(
        [row["severity"] for row in rows], positions, xerr=[row["severity_se"] for row in rows],
        fmt="o", color=BLUE, ecolor=FAINT, elinewidth=2, ms=7, zorder=2,
    )
    axes[0].set_title("Severity offset (± 1 SE)")
    axes[0].set_xlabel("Points, + = harsher")
    axes[1].scatter([row["sd"] for row in rows], positions, s=46, color=BLUE, zorder=2)
    axes[1].set_title("Spread of grades (SD)")
    axes[1].set_xlabel("Points")
    axes[1].set_xlim(left=0)
    agreement = [(row["consensus_r"], pos) for row, pos in zip(rows, positions) if row["consensus_r"] is not None]
    if agreement:
        axes[2].scatter(*zip(*agreement), s=46, color=BLUE, zorder=2)
    axes[2].axvline(0, color=MUTED, lw=1, zorder=1)
    axes[2].set_xlim(-1, 1)
    axes[2].set_title("Agreement with other reviewers (r)")
    axes[2].set_xlabel("Correlation; near 0 or below needs a look")
    axes[0].set_yticks(positions, [row["label"] for row in rows])
    axes[0].invert_yaxis()
    for ax in axes:
        ax.grid(axis="x", color=GRID, lw=0.8, zorder=0)
        ax.tick_params(axis="y", length=0)
    fig.savefig(path, dpi=170)
    plt.close(fig)


def plot_individual(fit: Dict[str, object], rows: List[Dict[str, object]], row: Dict[str, object], session: str, path: Path) -> None:
    """One reviewer's page: others stay anonymous and show no grade counts."""
    y, p, r = fit["y"], fit["p"], fit["r"]
    fig = plt.figure(figsize=(10.5, 4.8), constrained_layout=True)
    grid = fig.add_gridspec(1, 2, width_ratios=[1.7, 1])
    ax = fig.add_subplot(grid[0])
    band_lines(ax)
    for x, other in enumerate(rows):
        mine = other["index"] == row["index"]
        draw_box(ax, x, y[r == other["index"]], BLUE if mine else FAINT)
    ax.set_xticks(range(len(rows)), ["You" if o["index"] == row["index"] else "" for o in rows], fontweight="semibold")
    ax.tick_params(axis="x", length=0)
    ax.set_ylim(10.5, -0.5)
    ax.set_ylabel("Score, 0 = best")
    ax.set_xlabel("Each column is one reviewer, most lenient to harshest")
    ax.set_title(f"Your grades against the panel, {session}")

    scatter = fig.add_subplot(grid[1])
    own, others = [], []
    for index in np.where(r == row["index"])[0]:
        peers = y[(p == p[index]) & (r != row["index"])]
        if len(peers):
            own.append(y[index])
            others.append(peers.mean())
    scatter.plot([0, 10], [0, 10], color=FAINT, lw=1.5, zorder=1)
    scatter.scatter(others, own, s=38, color=BLUE, alpha=0.75, lw=0, zorder=2)
    scatter.set_xlim(0, 10)
    scatter.set_ylim(10, 0)
    scatter.set_aspect("equal")
    scatter.set_xlabel("Mean of the other reviewers")
    scatter.set_ylabel("Your grade")
    scatter.set_title("Each proposal you graded")
    scatter.text(0.97, 0.03, "below the line: harsher", transform=scatter.transAxes, ha="right", color=MUTED, fontsize=9)

    if abs(row["severity"]) <= row["severity_se"]:
        position = "Your grading level is in line with the panel"
    else:
        direction = "harsher" if row["severity"] > 0 else "more lenient"
        position = f"You grade about {abs(row['severity']):.1f} points {direction} than the panel (± {row['severity_se']:.1f})"
    fig.suptitle(
        f"{position}. "
        f"Spread of your grades: {row['sd']:.1f} (panel median {np.median([o['sd'] for o in rows]):.1f}). "
        f"{row['n']} grades.",
        fontsize=10, color=MUTED, ha="left", x=0.01,
    )
    fig.savefig(path, dpi=150)
    plt.close(fig)


def fmt(value: object) -> str:
    if value is None:
        return ""
    return f"{value:.3f}" if isinstance(value, float) else str(value)


def write_outputs(
    fit: Dict[str, object], rows: List[Dict[str, object]], session: str, output_dir: Path, private: bool = True
) -> None:
    session_dir = output_dir / session
    private_dir = session_dir / "private"
    session_dir.mkdir(parents=True, exist_ok=True)

    plot_group_reviewers(fit, rows, session_dir / "group_reviewers.png")
    plot_group_severity(rows, session_dir / "group_severity_spread.png")
    with open(session_dir / "reviewers_anonymised.csv", "w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["reviewer", "mean", "sd", "severity", "severity_se", "consensus_r"])
        for row in rows:
            writer.writerow([row["label"]] + [fmt(row[key]) for key in ("mean", "sd", "severity", "severity_se", "consensus_r")])

    if not private:
        return
    private_dir.mkdir(exist_ok=True)
    with open(private_dir / "reviewer_key.csv", "w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["label", "reviewer", "n"])
        for row in rows:
            writer.writerow([row["label"], row["reviewer"], row["n"]])
            if row["n"] >= MIN_GRADES:
                name = re.sub(r"\W+", "_", row["reviewer"]).strip("_")
                plot_individual(fit, rows, row, session, private_dir / f"{name}.png")


def upsert_csv(path: Path, fields: List[str], session: str, new_rows: List[Dict[str, object]]) -> List[Dict[str, str]]:
    """Replace this session's rows in a CSV and return all rows, oldest first."""
    kept: List[Dict[str, str]] = []
    if path.is_file():
        with open(path, newline="", encoding="utf-8") as handle:
            kept = [row for row in csv.DictReader(handle) if row["session"] != session]
    merged = kept + [{key: fmt(row.get(key)) for key in fields} for row in new_rows]
    merged.sort(key=lambda row: row["session"])
    with open(path, "w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(handle, fieldnames=fields)
        writer.writeheader()
        writer.writerows(merged)
    return merged


def plot_drift(rounds: List[Dict[str, str]], path: Path) -> None:
    sessions = [
        f"{row['session']}\n{100 * float(row['grades']) / float(row['expected']):.0f}%" if row["expected"] else row["session"]
        for row in rounds
    ]
    x = np.arange(len(sessions))
    new_scale = [i for i, row in enumerate(rounds) if row["scale"] == "new"]
    panels = (
        ("Panel mean grade", ["mean"], ["Mean"]),
        ("Spread of all grades (SD)", ["sd"], ["SD"]),
        ("What the spread is made of", ["sd_proposal", "sd_reviewer", "sd_residual"], ["Proposals", "Reviewers", "Noise"]),
    )
    fig, axes = plt.subplots(1, 3, figsize=(11, 3.6), constrained_layout=True)
    for ax, (title, keys, names) in zip(axes, panels):
        markers = ("o", "D", "s")
        colours = (BLUE, ORANGE, "#1baf7a")
        for key, name, marker, colour in zip(keys, names, markers, colours):
            ax.plot(x, [float(row[key]) for row in rounds], marker=marker, color=colour, lw=2, ms=8, label=name)
        ax.set_title(title)
        ax.set_xticks(x, sessions)
        ax.grid(axis="y", color=GRID, lw=0.8)
        ax.margins(x=0.08)
        ax.set_ylim(bottom=0)
        if new_scale and new_scale[0] > 0:
            ax.axvline(new_scale[0] - 0.5, color=MUTED, lw=1, ls="--", zorder=0)
        if len(keys) > 1:
            ax.legend(loc="lower left", ncols=3, columnspacing=1, handlelength=1.2, fontsize=9)
    axes[0].set_ylabel("Points on the 0-10 scale")
    if new_scale and new_scale[0] > 0:
        axes[0].text(new_scale[0] - 0.55, 0.15, "0-10 scale\nstarts", color=MUTED, fontsize=9, ha="right")
    fig.savefig(path, dpi=170)
    plt.close(fig)


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = parse_args(argv)
    legacy = args.legacy_dir is not None
    if legacy:
        if not args.legacy_dir.is_dir():
            print(f"Legacy round folder not found: {args.legacy_dir}", file=sys.stderr)
            return 1
        grades = load_legacy_grades(args.legacy_dir, args.scale)
    else:
        if not args.reviews_dir.is_dir():
            print(f"Reviews directory not found: {args.reviews_dir}", file=sys.stderr)
            return 1
        if not args.assignments.is_file():
            print(f"Assignments file not found: {args.assignments}", file=sys.stderr)
            return 1
        grades = load_grades(args.reviews_dir, args.assignments, args.scale)
    if not grades:
        print(f"No numeric grades found for {args.session}", file=sys.stderr)
        return 1
    fit = fit_model(grades)
    rows = summarise(fit, args.session)
    write_outputs(fit, rows, args.session, args.output_dir, private=not legacy)

    round_row = {
        "session": args.session,
        "scale": args.scale,
        "grades": len(grades),
        "expected": None if legacy else expected_grades(args.assignments),
        "reviewers": len(fit["reviewers"]),
        "proposals": len(fit["proposals"]),
        "mean": float(fit["y"].mean()),
        "sd": float(fit["y"].std()),
        "sd_proposal": float(fit["sd_proposal"]),
        "sd_reviewer": float(fit["sd_reviewer"]),
        "sd_residual": float(fit["sd_residual"]),
    }
    upsert_csv(args.output_dir / "history_private.csv", HISTORY_FIELDS, args.session, rows)
    # Re-running a round replaces its rows, so partial rounds update themselves.
    rounds = upsert_csv(args.output_dir / "rounds.csv", ROUND_FIELDS, args.session, [round_row])
    plot_drift(rounds, args.output_dir / "drift.png")

    print(f"{args.session}: {len(grades)} grades, {len(fit['reviewers'])} reviewers, {len(fit['proposals'])} proposals")
    print(f"  SD proposals {fit['sd_proposal']:.2f}, reviewers {fit['sd_reviewer']:.2f}, noise {fit['sd_residual']:.2f}")
    few = [row["label"] for row in rows if row["n"] < MIN_GRADES]
    if few:
        print(f"  Fewer than {MIN_GRADES} grades, too few to assess: {', '.join(few)}")
    flagged = [
        row["label"]
        for row in rows
        if row["consensus_r"] is not None and row["consensus_r"] < 0.1 and row["n"] >= MIN_GRADES_TO_FLAG
    ]
    if flagged:
        print(f"  Little or no agreement with other reviewers: {', '.join(flagged)}")
    print(f"  Wrote {args.output_dir / args.session}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
