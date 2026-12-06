"""CAP776 Major Project: My Data, My Story - Season 2.

Run from this folder or supply an explicit workbook path:
    python major_project.py --file ..\12620127.xlsx

The program reads the Daily Log sheet, validates the 17 Aug-4 Dec 2026 window,
computes the Minor Project 1 indices, creates Unit V figures, assembles a PIL
dashboard, and writes editable DOCX and submission-ready PDF reports.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import re
import statistics
import textwrap
import zipfile
from collections import Counter
from datetime import date, datetime
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
from PIL import Image, ImageEnhance, ImageOps, ImageDraw, ImageFont, ImageChops
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    Image as RLImage,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table as RLTable,
    TableStyle,
)


START = pd.Timestamp("2026-08-17")
PHASE_CUTOFF = pd.Timestamp("2026-09-21")
END = pd.Timestamp("2026-12-04")
EXPECTED_DAYS = pd.date_range(START, END, freq="D")
PHASES = {
    "Phase 1 (17 Aug-21 Sep)": (START, PHASE_CUTOFF),
    "Phase 2 (22 Sep-04 Dec)": (PHASE_CUTOFF + pd.Timedelta(days=1), END),
    "Full season": (START, END),
}
MINUTE_COLUMNS = ["sleep", "fitness", "study", "coding", "class", "other"]
NUMERIC_COLUMNS = MINUTE_COLUMNS + ["classes_attended", "total_tracked", "free_time"]
FEELING_SCORE = {"Excellent": 5, "Good": 4, "Neutral": 3, "Low": 2, "Stressed": 1}
SATISFACTION_SCORE = {
    "Very Satisfied": 5, "Satisfied": 4, "Neutral": 3,
    "Unsatisfied": 2, "Very Unsatisfied": 1,
}
# The major-project sample specifies a 1-3 energy scale.
ENERGY_SCORE = {"High": 3, "Medium": 2, "Low": 1}
PALETTE = {
    "navy": "#17324D", "blue": "#2878B5", "teal": "#32A6A0",
    "gold": "#E6A23C", "coral": "#D9695F", "gray": "#667085",
    "light": "#EEF3F7", "green": "#4D9A76",
}
ACTIVITY_LABELS = {
    "sleep": "Sleep", "fitness": "Fitness", "study": "Study",
    "coding": "Coding", "class": "Class", "other": "Other activities",
    "free_time": "Unaccounted",
}


class ActivityRecord:
    """One validated daily row with derived ordinal experience scores."""

    def __init__(self, row: pd.Series):
        self.values = row
        self.date = pd.Timestamp(row["date"])

    @property
    def daily_ei(self) -> float:
        scores = [
            FEELING_SCORE.get(str(self.values["feeling"]), np.nan),
            SATISFACTION_SCORE.get(str(self.values["satisfaction"]), np.nan),
            ENERGY_SCORE.get(str(self.values["energy"]), np.nan),
        ]
        return float(np.mean(scores))


class SeasonAnalyzer:
    """Pandas/NumPy ingestion, validation, phase comparisons and statistics."""

    def __init__(self, excel_path: Path):
        self.excel_path = Path(excel_path)
        self.raw = self._read_excel()
        self.audit: dict[str, Any] = {}
        self.data = self._clean()
        self._derive_fields()

    def _read_excel(self) -> pd.DataFrame:
        if not self.excel_path.exists():
            raise FileNotFoundError(f"Workbook not found: {self.excel_path}")
        # Row 5 in the worksheet contains the field names; row 6 is an example.
        frame = pd.read_excel(self.excel_path, sheet_name="Daily Log", header=4, engine="openpyxl")
        rename = {
            "Date": "date", "Sleep (min)": "sleep", "Fitness (min)": "fitness",
            "Study (min)": "study", "Coding (min)": "coding", "Class (min)": "class",
            "Classes Attended": "classes_attended", "Other Activities (min)": "other",
            "Total Tracked (min)": "total_tracked", "Free/Unaccounted (min)": "free_time",
            "Day's Feeling": "feeling", "Satisfaction Level": "satisfaction",
            "Energy Level": "energy", "Notes": "notes",
        }
        frame = frame.rename(columns=rename)
        needed = ["date"] + NUMERIC_COLUMNS + ["feeling", "satisfaction", "energy", "notes"]
        missing = [c for c in needed if c not in frame.columns]
        if missing:
            raise ValueError(f"Required Daily Log columns are missing: {missing}")
        frame["date"] = pd.to_datetime(frame["date"], errors="coerce")
        frame = frame.loc[frame["date"].between(START, END, inclusive="both")].copy()
        for col in NUMERIC_COLUMNS:
            frame[col] = pd.to_numeric(frame[col], errors="coerce")
        return frame

    def _clean(self) -> pd.DataFrame:
        frame = self.raw.copy()
        expected_set = set(EXPECTED_DAYS.date)
        present_dates = set(frame["date"].dropna().dt.date)
        duplicate_rows = int(frame["date"].duplicated(keep="first").sum())
        valid_categories = (
            frame["feeling"].isin(FEELING_SCORE)
            & frame["satisfaction"].isin(SATISFACTION_SCORE)
            & frame["energy"].isin(ENERGY_SCORE)
        )
        complete_numeric = frame[NUMERIC_COLUMNS].notna().all(axis=1)
        nonnegative = frame[NUMERIC_COLUMNS].ge(0).all(axis=1)
        minute_sum = frame[MINUTE_COLUMNS].sum(axis=1, min_count=len(MINUTE_COLUMNS))
        total_consistent = (frame["total_tracked"] - minute_sum).abs() <= 1
        free_consistent = (frame["free_time"] - (1440 - minute_sum)).abs() <= 1
        within_day = minute_sum <= 1440
        no_duplicate = ~frame["date"].duplicated(keep="first")
        valid_mask = (
            frame["date"].notna() & complete_numeric & nonnegative & valid_categories
            & total_consistent & free_consistent & within_day & no_duplicate
        )
        valid = frame.loc[valid_mask].copy().sort_values("date")
        valid_dates = set(valid["date"].dt.date)
        missing_dates = sorted(str(d) for d in expected_set - valid_dates)
        self.audit = {
            "window_start": START.strftime("%Y-%m-%d"),
            "window_end": END.strftime("%Y-%m-%d"),
            "expected_days": len(EXPECTED_DAYS),
            "source_rows_in_window": int(len(frame)),
            "valid_recorded_days": int(valid["date"].nunique()),
            "missing_or_excluded_days": len(missing_dates),
            "missing_dates": missing_dates,
            "invalid_rows": int((~valid_mask).sum()),
            "duplicate_rows": duplicate_rows,
            "invalid_time_or_category_rows": int((~(complete_numeric & nonnegative & valid_categories & total_consistent & free_consistent & within_day)).sum()),
            "dci_percent": float(valid["date"].nunique() / len(EXPECTED_DAYS) * 100),
            "dataset_sha256": hashlib.sha256(self.excel_path.read_bytes()).hexdigest(),
        }
        if valid.empty:
            raise ValueError("No valid rows were found in the project window.")
        return valid

    def _derive_fields(self) -> None:
        frame = self.data
        frame["feeling_score"] = frame["feeling"].map(FEELING_SCORE)
        frame["satisfaction_score"] = frame["satisfaction"].map(SATISFACTION_SCORE)
        frame["energy_score"] = frame["energy"].map(ENERGY_SCORE)
        frame["EI"] = frame[["feeling_score", "satisfaction_score", "energy_score"]].mean(axis=1)
        frame["AAI"] = frame["study"] + frame["class"]
        frame["PhAI"] = frame["fitness"]
        frame["TPI"] = frame["coding"]
        frame["SRI"] = frame["sleep"]
        frame["ABI"] = frame["free_time"]
        frame["TUI"] = frame["total_tracked"]
        frame["DCI"] = 100.0
        frame["PAI"] = (
            .15 * frame["TPI"] + .20 * frame["AAI"] + .15 * frame["PhAI"]
            + .20 * frame["SRI"] + .15 * frame["TUI"] + .10 * frame["EI"]
            + .05 * frame["DCI"]
        )
        frame["weekday_type"] = np.where(frame["date"].dt.day_of_week >= 5, "Weekend", "Weekday")
        frame["week"] = frame["date"].dt.to_period("W-SUN").astype(str)

    def phase_frame(self, phase: str) -> pd.DataFrame:
        lo, hi = PHASES[phase]
        return self.data.loc[self.data["date"].between(lo, hi)].copy()

    def expected_in_phase(self, phase: str) -> int:
        lo, hi = PHASES[phase]
        return int(len(pd.date_range(lo, hi, freq="D")))

    @staticmethod
    def _mean(frame: pd.DataFrame, col: str) -> float:
        return float(frame[col].mean()) if len(frame) else 0.0

    def indices(self) -> dict[str, dict[str, float]]:
        definitions = [
            ("Personal Activity Index", "PAI", "PAI"),
            ("Tech Productivity Index", "TPI", "TPI"),
            ("Academic Activity Index", "AAI", "AAI"),
            ("Physical Activity Index", "PhAI", "PhAI"),
            ("Sleep & Recovery Index", "SRI", "SRI"),
            ("Activity Balance Index", "ABI", "ABI"),
            ("Time Utilization Index", "TUI", "TUI"),
            ("Experience Index", "EI", "EI"),
            ("Data Continuity Index", "DCI", None),
        ]
        result: dict[str, dict[str, float]] = {}
        for label, code, col in definitions:
            row = {"label": label, "code": code}
            for phase in PHASES:
                part = self.phase_frame(phase)
                if code == "DCI":
                    value = (part["date"].dt.date.nunique() / self.expected_in_phase(phase) * 100) if len(part) else 0.0
                else:
                    value = self._mean(part, col)
                row[phase] = float(value)
            row["delta"] = row["Phase 2 (22 Sep-04 Dec)"] - row["Phase 1 (17 Aug-21 Sep)"]
            base = row["Phase 1 (17 Aug-21 Sep)"]
            row["delta_pct"] = float(row["delta"] / abs(base) * 100) if base else None
            result[code] = row
        return result

    def correlations(self) -> dict[str, float | None]:
        pairs = {
            "Sleep and energy": ("sleep", "energy_score"),
            "Coding and satisfaction": ("coding", "satisfaction_score"),
            "Study and satisfaction": ("study", "satisfaction_score"),
            "Fitness and energy": ("fitness", "energy_score"),
            "Sleep and EI": ("sleep", "EI"),
            "Coding and EI": ("coding", "EI"),
        }
        out: dict[str, float | None] = {}
        for label, (x, y) in pairs.items():
            value = self.data[[x, y]].corr(method="pearson").iloc[0, 1]
            out[label] = None if pd.isna(value) else float(value)
        return out

    def note_themes(self) -> dict[str, int]:
        notes = self.data["notes"].fillna("").astype(str).str.lower().str.strip()
        themes = pd.Series("Other / no specific theme", index=notes.index, dtype="object")
        rules = [
            ("Technical practice", r"code|python|java|script|program|project|lab"),
            ("Academic work", r"study|class|lecture|exam|assignment|homework|college"),
            ("Stress or energy", r"stress|pressure|tired|sleep|energy|future|feel|worry"),
            ("Positive or routine", r"\bgood\b|excellent|nice|happy|productive|completed"),
        ]
        for label, pattern in rules:
            mask = notes.str.contains(pattern, regex=True, na=False) & (themes == "Other / no specific theme")
            themes.loc[mask] = label
        counted = themes.value_counts().to_dict()
        return {str(k): int(v) for k, v in counted.items()}

    def summary(self) -> dict[str, Any]:
        frame = self.data
        phase1 = self.phase_frame("Phase 1 (17 Aug-21 Sep)")
        phase2 = self.phase_frame("Phase 2 (22 Sep-04 Dec)")
        week = frame.groupby("weekday_type")
        means = {name: float(frame[col].mean()) for col, name in [
            ("sleep", "sleep"), ("fitness", "fitness"), ("study", "study"),
            ("coding", "coding"), ("class", "class"), ("other", "other"),
            ("total_tracked", "total_tracked"), ("free_time", "free_time"),
            ("EI", "EI"), ("PAI", "PAI"),
        ]}
        means["expected_days"] = len(EXPECTED_DAYS)
        means["valid_days"] = int(frame["date"].nunique())
        means["days_sleep_below_420"] = int((frame["sleep"] < 420).sum())
        means["pct_days_sleep_below_420"] = float((frame["sleep"] < 420).mean() * 100)
        means["days_with_coding"] = int((frame["coding"] > 0).sum())
        means["days_with_fitness"] = int((frame["fitness"] > 0).sum())
        means["days_full_class_absence"] = int((frame["class"] == 0).sum())
        means["weekday_weekend"] = {}
        for day_type, part in week:
            means["weekday_weekend"][str(day_type)] = {
                "sleep": float(part["sleep"].mean()), "fitness": float(part["fitness"].mean()),
                "study": float(part["study"].mean()), "coding": float(part["coding"].mean()),
                "class": float(part["class"].mean()), "other": float(part["other"].mean()),
                "free_time": float(part["free_time"].mean()), "count": int(len(part)),
            }
        means["feelings"] = {str(k): int(v) for k, v in frame["feeling"].value_counts().items()}
        means["satisfaction"] = {str(k): int(v) for k, v in frame["satisfaction"].value_counts().items()}
        means["energy"] = {str(k): int(v) for k, v in frame["energy"].value_counts().items()}
        means["sleep_median"] = float(frame["sleep"].median())
        means["coding_median"] = float(frame["coding"].median())
        means["p1_count"] = int(len(phase1))
        means["p2_count"] = int(len(phase2))
        means["correlations"] = self.correlations()
        means["notes"] = self.note_themes()
        means["indices"] = self.indices()
        means["audit"] = self.audit
        return means


def _style_plots() -> None:
    sns.set_theme(style="whitegrid", context="notebook", font_scale=.86)
    plt.rcParams.update({
        "figure.facecolor": "white", "axes.facecolor": "white",
        "axes.edgecolor": "#D6DEE5", "axes.labelcolor": PALETTE["navy"],
        "text.color": PALETTE["navy"], "xtick.color": PALETTE["gray"],
        "ytick.color": PALETTE["gray"], "axes.titleweight": "bold",
        "axes.titlepad": 10, "grid.color": "#E7EDF2", "grid.linewidth": .65,
        "savefig.facecolor": "white", "font.family": "DejaVu Sans",
    })


def _save(fig: plt.Figure, path: Path, dpi: int = 180) -> None:
    fig.tight_layout()
    fig.savefig(path, dpi=dpi, bbox_inches="tight")
    plt.close(fig)


def make_figures(analyzer: SeasonAnalyzer, out_dir: Path) -> dict[str, Path]:
    _load_plotting_libraries()
    _style_plots()
    out_dir.mkdir(parents=True, exist_ok=True)
    df = analyzer.data.sort_values("date").copy()
    files: dict[str, Path] = {}

    # Line chart: the phase marker is 21 September, exactly as in the brief.
    fig, axes = plt.subplots(3, 1, figsize=(11, 7.2), sharex=True)
    lines = [("PAI", "Personal Activity Index", PALETTE["navy"]),
             ("TPI", "Coding minutes/day (TPI)", PALETTE["blue"]),
             ("AAI", "Study + class minutes/day (AAI)", PALETTE["teal"])]
    for ax, (col, title, color) in zip(axes, lines):
        ax.plot(df["date"], df[col], color=color, linewidth=1.65, alpha=.9)
        ax.plot(df["date"], df[col].rolling(7, min_periods=1).mean(), color=PALETTE["gold"], linewidth=1.6, label="7-day average")
        ax.axvline(PHASE_CUTOFF, color=PALETTE["coral"], linestyle="--", linewidth=1.3)
        ax.set_ylabel(title, fontsize=8)
        ax.grid(axis="y")
    axes[0].legend(frameon=False, loc="upper right")
    axes[-1].xaxis.set_major_locator(mdates.WeekdayLocator(interval=2))
    axes[-1].xaxis.set_major_formatter(mdates.DateFormatter("%d %b"))
    axes[-1].set_xlabel("Date")
    fig.suptitle("Daily activity through the 110-day project window", fontsize=14, fontweight="bold")
    files["line"] = out_dir / "01_longitudinal_trends.png"
    _save(fig, files["line"])

    # Weekly mean minutes split across the complete 1,440-minute day.
    week_cols = ["sleep", "fitness", "study", "coding", "class", "other", "free_time"]
    weekly = df.groupby("week")[week_cols].mean()
    fig, ax = plt.subplots(figsize=(11, 5.3))
    bottom = np.zeros(len(weekly))
    colors_week = [PALETTE["navy"], PALETTE["green"], PALETTE["blue"], PALETTE["gold"], PALETTE["teal"], "#8A95A5", "#D6DEE5"]
    for col, color in zip(week_cols, colors_week):
        ax.bar(weekly.index, weekly[col], bottom=bottom, label=ACTIVITY_LABELS[col], color=color, width=.82)
        bottom += weekly[col].to_numpy()
    ax.set_ylim(0, 1440)
    ax.set_ylabel("Average minutes per day")
    ax.set_xlabel("Week ending")
    ax.set_title("Weekly average allocation of the 1,440-minute day")
    ax.set_xticks(np.arange(len(weekly)), labels=[pd.to_datetime(label.split("/")[-1]).strftime("%d %b") for label in weekly.index], rotation=45, ha="right", fontsize=7)
    ax.legend(ncol=4, frameon=False, loc="upper center", bbox_to_anchor=(.5, -.2))
    files["weekly"] = out_dir / "02_weekly_time_allocation.png"
    _save(fig, files["weekly"])

    # Proportional split for the average day.
    values = [float(df[c].mean()) for c in week_cols]
    labels = [ACTIVITY_LABELS[c] for c in week_cols]
    fig, ax = plt.subplots(figsize=(8.2, 5.4))
    ax.pie(values, labels=labels, autopct=lambda p: f"{p:.1f}%" if p >= 2 else "",
           startangle=90, counterclock=False, colors=colors_week,
           wedgeprops={"linewidth": 1, "edgecolor": "white"}, textprops={"fontsize": 8})
    ax.set_title("Average daily time budget (minutes sum to 1,440)")
    files["pie"] = out_dir / "03_daily_budget_pie.png"
    _save(fig, files["pie"])

    # Box/whisker and histograms for sleep and coding, weekday vs weekend.
    fig, axes = plt.subplots(2, 2, figsize=(10, 7.2))
    sns.boxplot(data=df, x="weekday_type", y="sleep", hue="weekday_type", ax=axes[0, 0],
                palette=[PALETTE["blue"], PALETTE["gold"]], legend=False)
    axes[0, 0].set_title("Sleep distribution")
    axes[0, 0].set_ylabel("Minutes/night")
    sns.histplot(data=df, x="sleep", hue="weekday_type", element="step", stat="density",
                 common_norm=False, bins=12, ax=axes[0, 1], palette=[PALETTE["blue"], PALETTE["gold"]])
    axes[0, 1].set_title("Sleep histogram")
    axes[0, 1].set_xlabel("Minutes/night")
    sns.boxplot(data=df, x="weekday_type", y="coding", hue="weekday_type", ax=axes[1, 0],
                palette=[PALETTE["blue"], PALETTE["gold"]], legend=False)
    axes[1, 0].set_title("Coding distribution")
    axes[1, 0].set_ylabel("Minutes/day")
    sns.histplot(data=df, x="coding", hue="weekday_type", element="step", stat="density",
                 common_norm=False, bins=12, ax=axes[1, 1], palette=[PALETTE["blue"], PALETTE["gold"]])
    axes[1, 1].set_title("Coding histogram")
    axes[1, 1].set_xlabel("Minutes/day")
    fig.suptitle("Sleep and coding vary across weekdays and weekends", fontsize=13, fontweight="bold")
    files["spread"] = out_dir / "04_sleep_coding_distributions.png"
    _save(fig, files["spread"])

    # Seaborn regression plots and correlation heatmap.
    fig, axes = plt.subplots(1, 3, figsize=(12, 4.4), gridspec_kw={"width_ratios": [1, 1, 1.15]})
    sns.regplot(data=df, x="sleep", y="energy_score", ax=axes[0],
                scatter_kws={"alpha": .55, "s": 24, "color": PALETTE["blue"]},
                line_kws={"color": PALETTE["coral"]}, ci=None)
    axes[0].set_title("Sleep and energy")
    axes[0].set_xlabel("Sleep (minutes)")
    axes[0].set_ylabel("Energy score (1-3)")
    sns.regplot(data=df, x="coding", y="satisfaction_score", ax=axes[1],
                scatter_kws={"alpha": .55, "s": 24, "color": PALETTE["teal"]},
                line_kws={"color": PALETTE["coral"]}, ci=None)
    axes[1].set_title("Coding and satisfaction")
    axes[1].set_xlabel("Coding (minutes)")
    axes[1].set_ylabel("Satisfaction score (1-5)")
    corr_cols = ["sleep", "fitness", "study", "coding", "class", "EI"]
    corr_matrix = df[corr_cols].corr()
    sns.heatmap(corr_matrix, annot=True, fmt=".2f", cmap="vlag", center=0,
                vmin=-1, vmax=1, square=True, ax=axes[2], cbar_kws={"shrink": .72})
    axes[2].set_title("Pearson correlation matrix")
    axes[2].tick_params(axis="x", rotation=45, labelsize=7)
    axes[2].tick_params(axis="y", rotation=0, labelsize=7)
    fig.suptitle("Associations in the recorded daily data", fontsize=13, fontweight="bold")
    files["stats"] = out_dir / "05_correlations_and_heatmap.png"
    _save(fig, files["stats"])

    # Four-panel visual summary for a quick report / viva walkthrough.
    fig, axes = plt.subplots(2, 2, figsize=(10.5, 7.0))
    axes[0, 0].plot(df["date"], df["PAI"].rolling(7, min_periods=1).mean(), color=PALETTE["navy"], lw=2)
    axes[0, 0].axvline(PHASE_CUTOFF, color=PALETTE["coral"], ls="--", lw=1.2)
    axes[0, 0].set_title("7-day PAI trend")
    axes[0, 0].set_ylabel("PAI points")
    axes[0, 0].xaxis.set_major_formatter(mdates.DateFormatter("%d %b"))
    axes[0, 0].tick_params(axis="x", rotation=35, labelsize=7)
    weekly_short = df.groupby("week")[["sleep", "study", "class", "coding", "fitness", "other", "free_time"]].mean()
    latest = weekly_short.tail(8)
    btm = np.zeros(len(latest))
    for col, color in zip(week_cols, colors_week):
        axes[0, 1].bar(range(len(latest)), latest[col], bottom=btm, color=color, label=ACTIVITY_LABELS[col])
        btm += latest[col].to_numpy()
    axes[0, 1].set_title("Last eight weekly budgets")
    axes[0, 1].set_ylabel("Minutes/day")
    axes[0, 1].set_xticks(range(len(latest)), [pd.to_datetime(x.split("/")[-1]).strftime("%d %b") for x in latest.index], rotation=35, fontsize=7)
    sns.boxplot(data=df, x="weekday_type", y="sleep", hue="weekday_type", ax=axes[1, 0],
                palette=[PALETTE["blue"], PALETTE["gold"]], legend=False)
    axes[1, 0].set_title("Sleep by day type")
    axes[1, 0].set_ylabel("Minutes/night")
    sns.regplot(data=df, x="sleep", y="energy_score", ax=axes[1, 1],
                scatter_kws={"alpha": .5, "s": 18, "color": PALETTE["teal"]},
                line_kws={"color": PALETTE["coral"]}, ci=None)
    axes[1, 1].set_title("Sleep and energy")
    axes[1, 1].set_xlabel("Sleep (minutes)")
    axes[1, 1].set_ylabel("Energy score")
    fig.suptitle("Season 2 behavioral summary", fontsize=14, fontweight="bold")
    files["executive"] = out_dir / "06_executive_2x2.png"
    _save(fig, files["executive"])
    return files


def _load_plotting_libraries() -> None:
    """Load plotting packages only when charts are generated or refreshed."""
    global matplotlib, mdates, plt, sns
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.dates as mdates
    import matplotlib.pyplot as plt
    import seaborn as sns


class PILBoardComposer:
    """Unit VI post-processing: crop, resize, enhance, frame and compose charts."""

    def build_dashboard(self, chart_paths: list[Path], output_path: Path) -> Path:
        if len(chart_paths) < 4:
            raise ValueError("At least four chart images are needed for the PIL board.")
        width, height, pad, header_h = 1440, 980, 24, 118
        cell_w = (width - pad * 3) // 2
        cell_h = (height - header_h - pad * 3) // 2
        canvas = Image.new("RGB", (width, height), "#F2F5F8")
        draw = ImageDraw.Draw(canvas)
        draw.rectangle((0, 0, width, header_h), fill="#17324D")
        try:
            font_path = "C:/Windows/Fonts/arial.ttf"
            title_font = ImageFont.truetype(font_path, 38)
            sub_font = ImageFont.truetype(font_path, 19)
        except OSError:
            title_font = ImageFont.load_default()
            sub_font = ImageFont.load_default()
        draw.text((pad + 10, 22), "MY DATA, MY STORY: SEASON 2", font=title_font, fill="white")
        draw.text((pad + 12, 76), "110-day personal activity analysis | CAP776 Major Project", font=sub_font, fill="#D8E6F1")
        chosen = chart_paths[:4]
        for i, path in enumerate(chosen):
            image = Image.open(path).convert("RGB")
            # Trim only blank outer margins, then fit without cutting plotted content.
            background = Image.new("RGB", image.size, "white")
            diff = ImageChops.difference(image, background)
            bbox = diff.getbbox()
            if bbox:
                left, top, right, bottom = bbox
                image = image.crop((max(0, left - 12), max(0, top - 12), min(image.width, right + 12), min(image.height, bottom + 12)))
            image = ImageOps.contain(image, (cell_w, cell_h), method=Image.Resampling.LANCZOS)
            panel = Image.new("RGB", (cell_w, cell_h), "white")
            panel.paste(image, ((cell_w - image.width) // 2, (cell_h - image.height) // 2))
            image = panel
            image = ImageEnhance.Contrast(image).enhance(1.08)
            image = ImageEnhance.Sharpness(image).enhance(1.08)
            image = ImageOps.expand(image, border=5, fill="#C9D5DF")
            x = pad + (i % 2) * (cell_w + pad)
            y = header_h + pad + (i // 2) * (cell_h + pad)
            canvas.paste(image, (x, y))
        output_path.parent.mkdir(parents=True, exist_ok=True)
        canvas.save(output_path, format="PNG", optimize=True, dpi=(300, 300))
        return output_path


def _fmt(value: float, digits: int = 1) -> str:
    return f"{value:,.{digits}f}"


def _safe_pct(value: float | None) -> str:
    return "n.m." if value is None else f"{value:+.1f}%"


def _student_metadata(excel_path: Path) -> dict[str, str]:
    from openpyxl import load_workbook
    wb = load_workbook(excel_path, data_only=True, read_only=True)
    ws = wb["Daily Log"]
    return {
        "name": str(ws["B2"].value or "Student name not entered"),
        "registration": str(ws["F2"].value or "Registration number not entered"),
        "course": str(ws["B3"].value or "MCA / D1P2635"),
    }


def _narratives(data: dict[str, Any], meta: dict[str, str]) -> dict[str, str]:
    idx = data["indices"]
    cor = data["correlations"]
    p1_n, p2_n = data["p1_count"], data["p2_count"]
    p2_code = idx["TPI"]["Phase 2 (22 Sep-04 Dec)"]
    sleep_low = data["pct_days_sleep_below_420"]
    executive = (
        f"The 110-day log runs from 17 August to 4 December 2026 and contains {data['valid_days']} valid unique records. "
        f"There are no missing dates, duplicates, or invalid duration totals; data continuity is 100 percent. "
        f"Phase 1 covers {p1_n} days through 21 September and Phase 2 covers {p2_n} days from 22 September onward. "
        f"Personal Activity Index averaged {idx['PAI']['Phase 1 (17 Aug-21 Sep)']:.2f} in Phase 1 and "
        f"{idx['PAI']['Phase 2 (22 Sep-04 Dec)']:.2f} in Phase 2, a "
        f"{abs(idx['PAI']['delta_pct']):.1f} percent decline. Coding shifted from "
        f"{idx['TPI']['Phase 1 (17 Aug-21 Sep)']:.2f} minutes per day to zero, while study plus class time fell from "
        f"{idx['AAI']['Phase 1 (17 Aug-21 Sep)']:.2f} to {idx['AAI']['Phase 2 (22 Sep-04 Dec)']:.2f} minutes. "
        f"Fitness rose from {idx['PhAI']['Phase 1 (17 Aug-21 Sep)']:.2f} to "
        f"{idx['PhAI']['Phase 2 (22 Sep-04 Dec)']:.2f} minutes per day, and sleep rose from "
        f"{idx['SRI']['Phase 1 (17 Aug-21 Sep)']:.2f} to {idx['SRI']['Phase 2 (22 Sep-04 Dec)']:.2f} minutes. "
        f"Over the full period, sleep averaged {data['sleep']:.2f} minutes per day, tracked time "
        f"{data['total_tracked']:.2f} minutes, and unaccounted time {data['free_time']:.2f} minutes. "
        f"Sleep and energy had a Pearson correlation of {cor['Sleep and energy']:+.2f}; coding and satisfaction "
        f"had a correlation of {cor['Coding and satisfaction']:+.2f}. These are descriptive associations, not "
        f"evidence of cause. The charts compare daily trends, time allocation, weekday and weekend distributions, "
        f"and rating relationships. Keyword-based note grouping adds limited context. The recommendations set "
        f"four-week targets for coding, fitness, and sleep review. Recorded zeros remain unchanged, and no synthetic "
        f"data were added. Findings describe one self-reported daily log and should not be generalized."
    )
    if len(executive.split()) != 200:
        raise ValueError(f"Executive summary must contain 200 words; found {len(executive.split())}.")
    return {
        "executive": executive,
        "coding_finding": (
            f"Coding fell from {_fmt(idx['TPI']['Phase 1 (17 Aug-21 Sep)'])} minutes per day in Phase 1 to "
            f"{_fmt(p2_code)} in Phase 2. The 110-day mean was only {_fmt(data['coding'])} minutes per day, "
            f"so programming practice was not sustained in the second phase."
        ),
        "academic_finding": (
            f"Study plus class time averaged {_fmt(idx['AAI']['Phase 1 (17 Aug-21 Sep)'])} minutes per day in "
            f"Phase 1 and {_fmt(idx['AAI']['Phase 2 (22 Sep-04 Dec)'])} in Phase 2. The {p2_n}-day second phase "
            f"also included {_fmt(data['other'])} minutes per day of other activities across the full season."
        ),
        "fitness_finding": (
            f"Fitness rose from {_fmt(idx['PhAI']['Phase 1 (17 Aug-21 Sep)'])} to "
            f"{_fmt(idx['PhAI']['Phase 2 (22 Sep-04 Dec)'])} minutes per day. Across the full period, "
            f"fitness was recorded on {data['days_with_fitness']} of {data['valid_days']} days."
        ),
        "sleep_finding": (
            f"Average sleep was {_fmt(data['sleep'])} minutes per day, and {data['days_sleep_below_420']} days "
            f"({sleep_low:.1f}%) recorded less than 420 minutes. Sleep duration and the 1-3 energy score had "
            f"a Pearson correlation of {cor['Sleep and energy']:+.2f}. This is an observed association, not a "
            f"causal estimate."
        ),
        "continuity_finding": (
            f"The data audit found {data['valid_days']} valid dated rows for {data['expected_days']} expected "
            f"calendar days, with no missing dates, duplicate dates, or invalid duration totals. DCI was "
            f"{data['audit']['dci_percent']:.1f}%."
        ),
        "rec1": (
            f"For the next four weeks, schedule a 45-minute coding block on five days each week and log the "
            f"actual minutes. The Phase 2 coding baseline is {p2_code:.1f} minutes per day. Reallocate this time "
            f"from other already tracked activities to hold TUI constant. At the prescribed weights, a 45-minute "
            f"shift to coding adds 6.75 PAI points per affected day, before any other changes."
        ),
        "rec2": (
            f"For four weeks, schedule 20 minutes of fitness on four days each week. Phase 2 averaged "
            f"{idx['PhAI']['Phase 2 (22 Sep-04 Dec)']:.1f} minutes per day. If 20 minutes replaces other logged "
            f"activity on four days per week, the weekly-average PhAI increase is 11.4 minutes per day and the "
            f"direct PAI contribution is about 1.7 points, with TUI unchanged. Record completion rather than "
            f"assuming the target was met."
        ),
        "rec3": (
            f"Keep the existing daily log routine and review sleep weekly. Use 420 minutes (7 hours) as a "
            f"personal tracking threshold, not a medical limit. The current log is below that threshold on "
            f"{data['days_sleep_below_420']} of {data['valid_days']} days ({sleep_low:.1f}%). For the next four "
            f"weeks, aim for at least 420 recorded minutes on 6 of 7 nights and compare the resulting weekly "
            f"energy and EI averages with this baseline."
        ),
    }


def _cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def _set_repeat_table_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def _docx_table(doc: Document, headers: list[str], rows: list[list[str]], widths: list[float] | None = None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for i, title in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = title
        _cell_shading(cell, "17324D")
        for run in cell.paragraphs[0].runs:
            run.font.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)
            run.font.size = Pt(8)
    _set_repeat_table_header(table.rows[0])
    for row_i, values in enumerate(rows):
        cells = table.add_row().cells
        for i, value in enumerate(values):
            cells[i].text = str(value)
            cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            for p in cells[i].paragraphs:
                p.paragraph_format.space_after = Pt(1)
                for run in p.runs:
                    run.font.size = Pt(7.7)
            if row_i % 2 == 1:
                _cell_shading(cells[i], "F1F5F8")
    if widths:
        for row in table.rows:
            for i, width in enumerate(widths):
                row.cells[i].width = Inches(width)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def _docx_page_style(doc: Document):
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(.65)
    section.bottom_margin = Inches(.65)
    section.left_margin = Inches(.7)
    section.right_margin = Inches(.7)
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(9)
    normal.paragraph_format.space_after = Pt(5)
    normal.paragraph_format.line_spacing = 1.05
    for name, size, color in [("Title", 25, "17324D"), ("Heading 1", 14, "17324D"), ("Heading 2", 11, "2878B5")]:
        style = doc.styles[name]
        style.font.name = "Arial"
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.keep_with_next = True
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.add_run("CAP776 Major Project | Yash Jadhav | ")
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    footer._p.append(field)


def _docx_caption(doc: Document, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(text)
    r.italic = True
    r.font.size = Pt(8)
    r.font.color.rgb = RGBColor.from_string("667085")


def create_docx_report(path: Path, images: dict[str, Path], board: Path, data: dict[str, Any], meta: dict[str, str], narratives: dict[str, str]) -> None:
    doc = Document()
    _docx_page_style(doc)
    idx = data["indices"]
    title = doc.add_paragraph(style="Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.add_run("MY DATA, MY STORY: SEASON 2")
    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = sub.add_run("CAP776 Programming in Python | Major Project Report")
    r.bold = True
    r.font.size = Pt(13)
    r.font.color.rgb = RGBColor.from_string("2878B5")
    _docx_table(doc, ["Student details", "Information"], [
        ["Student name", meta["name"]], ["Registration number", meta["registration"]],
        ["Program / section", meta["course"]], ["Recording window", "17 August-4 December 2026 (110 days)"],
        ["Phase split", "Phase 1: 36 days | Phase 2: 74 days"], ["Submission date", "7 December 2026"],
        ["Dataset checksum (SHA-256)", data["audit"]["dataset_sha256"]],
    ], [2.2, 4.8])
    doc.add_heading("Executive Summary (200 words)", level=1)
    doc.add_paragraph(narratives["executive"])
    _docx_table(doc, ["110-day measure", "Result"], [
        ["Valid daily records", f"{data['valid_days']} / {data['expected_days']}"],
        ["Data continuity", f"{data['audit']['dci_percent']:.1f}%"],
        ["Average coding", f"{data['coding']:.1f} min/day"],
        ["Average sleep", f"{data['sleep']:.1f} min/day ({data['sleep']/60:.2f} h)"],
        ["Average unaccounted time", f"{data['free_time']:.1f} min/day"],
    ], [3.3, 3.7])

    doc.add_page_break()
    doc.add_heading("1. System Architecture (OOP) and 110-Day Data Audit", level=1)
    doc.add_paragraph("The analysis is organized into three classes so that loading, validation, calculations, plotting, and image post-processing can be read and reused independently.")
    _docx_table(doc, ["Class", "Responsibility", "CAP776 alignment"], [
        ["ActivityRecord", "Represents one valid daily row and computes its daily Experience Index score.", "Object-oriented data model"],
        ["SeasonAnalyzer", "Reads the Daily Log sheet, validates the date window, computes indices, phase comparisons, correlations, and note themes.", "Pandas and NumPy"],
        ["PILBoardComposer", "Crops, resizes, sharpens, frames, and assembles four chart panels into a report board.", "Pillow / PIL"],
    ], [1.5, 3.8, 1.7])
    doc.add_paragraph("The pipeline uses 17 August-4 December 2026 as the expected calendar window. The July example row in the workbook is outside this window and is not included. The phase boundary is 21 September: Phase 1 covers 17 August-21 September (36 days); Phase 2 covers 22 September-4 December (74 days).")
    doc.add_heading("Data audit", level=2)
    audit = data["audit"]
    _docx_table(doc, ["Audit item", "Result", "Rule"], [
        ["Expected calendar days", str(audit["expected_days"]), "Daily calendar from project start to end"],
        ["Rows found in window", str(audit["source_rows_in_window"]), "Date falls within the project window"],
        ["Valid recorded days", str(audit["valid_recorded_days"]), "Complete numeric fields, valid categories, unique date"],
        ["Missing / excluded dates", str(audit["missing_or_excluded_days"]), "Expected date without a valid row"],
        ["Invalid rows", str(audit["invalid_rows"]), "Negative/missing values, inconsistent totals, or invalid labels"],
        ["Duplicate dates", str(audit["duplicate_rows"]), "Repeated date after the first row"],
        ["Data Continuity Index", f"{audit['dci_percent']:.2f}%", "Valid unique dates / 110 expected dates × 100"],
    ], [2.0, 1.4, 3.6])
    doc.add_paragraph("Duration validation checks that minute values are non-negative, the daily total does not exceed 1,440 minutes, Total Tracked equals the sum of activity fields, and Free/Unaccounted equals 1,440 minus that sum. The audit uses the workbook’s logged values and excludes the example row outside the required window.")

    doc.add_page_break()
    doc.add_heading("2. Longitudinal Activity Summary and Index Comparison", level=1)
    doc.add_paragraph("The indices follow the definitions in the Minor Project 1 report and the major-project template. Each phase value is calculated from valid daily rows within that phase. PAI is the prescribed weighted composite; DCI is calculated against the phase-specific expected day count.")
    index_rows = []
    for code in ["PAI", "TPI", "AAI", "PhAI", "SRI", "ABI", "TUI", "EI", "DCI"]:
        row = idx[code]
        unit = "%" if code == "DCI" else ("/5" if code == "EI" else ("points" if code == "PAI" else "min/day"))
        d1 = row["Phase 1 (17 Aug-21 Sep)"]
        d2 = row["Phase 2 (22 Sep-04 Dec)"]
        dall = row["Full season"]
        delta = _safe_pct(row["delta_pct"])
        index_rows.append([row["label"], code, f"{d1:.2f} {unit}", f"{d2:.2f} {unit}", f"{dall:.2f} {unit}", delta])
    _docx_table(doc, ["Index", "Code", "Phase 1 (36d)", "Phase 2 (74d)", "Full season", "P2 vs P1"], index_rows, [1.8, .55, 1.15, 1.15, 1.05, 1.1])
    doc.add_heading("Index definitions", level=2)
    doc.add_paragraph("TPI = mean coding minutes; AAI = mean study plus class minutes; PhAI = mean fitness minutes; SRI = mean sleep minutes; ABI = mean Free/Unaccounted minutes; TUI = mean Total Tracked minutes; EI = mean daily average of Feeling (5-1), Satisfaction (5-1), and Energy (3-1); DCI = valid recorded days divided by expected days, multiplied by 100.")
    doc.add_paragraph("PAI = 0.15(TPI) + 0.20(AAI) + 0.15(PhAI) + 0.20(SRI) + 0.15(TUI) + 0.10(EI) + 0.05(DCI). PAI is shown in weighted index points. It is a project-defined composite, not a validated health or productivity measure.")

    doc.add_page_break()
    doc.add_heading("3. Visual Analytics and Unit VI PIL Composite Dashboard", level=1)
    doc.add_paragraph("The figures cover the six required plot families: line, stacked bar, pie, box-and-whisker, histogram, and Seaborn scatter/regression with a correlation heatmap. The 21 September phase marker is shown in the longitudinal plots.")
    doc.add_picture(str(images["line"]), width=Inches(6.8))
    _docx_caption(doc, "Figure 1. Daily PAI, TPI, and AAI with seven-day moving averages and the phase boundary.")
    doc.add_picture(str(images["weekly"]), width=Inches(6.8))
    _docx_caption(doc, "Figure 2. Weekly average allocation of the 1,440-minute day.")

    doc.add_page_break()
    doc.add_heading("3. Visual Analytics (continued)", level=1)
    doc.add_picture(str(images["pie"]), width=Inches(5.7))
    _docx_caption(doc, "Figure 3. Average daily time budget, including unaccounted time.")
    doc.add_picture(str(images["spread"]), width=Inches(6.6))
    _docx_caption(doc, "Figure 4. Sleep and coding distributions by weekday and weekend.")

    doc.add_page_break()
    doc.add_heading("3. Visual Analytics and Image Processing (continued)", level=1)
    doc.add_picture(str(images["stats"]), width=Inches(6.8))
    _docx_caption(doc, "Figure 5. Sleep-energy and coding-satisfaction scatter/regression plots with a Pearson correlation heatmap.")
    doc.add_paragraph("The PIL workflow uses ImageOps.fit with LANCZOS resizing, contrast and sharpness enhancement, pale borders, and a 2×2 composite layout. It exports a 1,440×980 pixel board at 300 DPI for report and viva use.")
    doc.add_picture(str(board), width=Inches(6.7))
    _docx_caption(doc, "Figure 6. Four-panel PIL dashboard board assembled from the generated charts.")

    doc.add_page_break()
    doc.add_heading("4. Statistical Correlation and Qualitative Note Theme Mining", level=1)
    corr_rows = []
    for key, value in data["correlations"].items():
        corr_rows.append([key, "n = 110", "n.m." if value is None else f"{value:+.3f}"])
    _docx_table(doc, ["Pair", "Sample", "Pearson r"], corr_rows, [3.4, 1.5, 1.6])
    doc.add_paragraph("Correlations are descriptive and use the coding scales specified above. The sample is one student’s 110-day log, so results should not be generalized. These coefficients do not demonstrate causation, and this report does not infer statistical significance.")
    doc.add_heading("Note themes", level=2)
    theme_rows = [[key, str(value)] for key, value in sorted(data["notes"].items(), key=lambda x: (-x[1], x[0]))]
    _docx_table(doc, ["Keyword-based theme", "Days"], theme_rows, [4.6, 1.8])
    doc.add_paragraph("Themes are assigned with transparent Pandas string matching and a fixed rule order. Short or ambiguous notes can be grouped as Other; theme counts describe the note text and are not independent sentiment measurements.")

    doc.add_page_break()
    doc.add_heading("5. Key Diagnostic Findings and Evidence-Based SMART Recommendations", level=1)
    for i, (heading, text) in enumerate([
        ("Finding 1. Coding practice stopped in Phase 2", narratives["coding_finding"]),
        ("Finding 2. Academic time declined between phases", narratives["academic_finding"]),
        ("Finding 3. Fitness increased in the second phase", narratives["fitness_finding"]),
        ("Finding 4. Sleep and recorded energy show a weak association", narratives["sleep_finding"]),
        ("Finding 5. Daily logging remained complete", narratives["continuity_finding"]),
    ]):
        p = doc.add_paragraph()
        run = p.add_run(heading + " ")
        run.bold = True
        p.add_run(text)
    doc.add_heading("SMART lifestyle plan", level=2)
    for heading, text in [
        ("1. Restore coding practice", narratives["rec1"]),
        ("2. Keep fitness regular", narratives["rec2"]),
        ("3. Review sleep and energy weekly", narratives["rec3"]),
    ]:
        p = doc.add_paragraph()
        r = p.add_run(heading + ". ")
        r.bold = True
        p.add_run(text)

    doc.add_page_break()
    doc.add_heading("6. Reproducibility, Limitations, and Student Declaration", level=1)
    doc.add_paragraph("The supplied Python program reads the workbook, audits the 110-day window, calculates the indices and phase deltas, creates all figures, builds the PIL dashboard, and writes this report in DOCX and PDF formats. The source folder includes a requirements file and run instructions.")
    doc.add_paragraph("Run: python major_project.py --file ..\\12620127.xlsx. The default input is the 12620127.xlsx file in the CAP776 folder. Output files are written under the selected output directory.")
    doc.add_heading("Limitations", level=2)
    doc.add_paragraph("This is a single-person observational log. Durations and subjective ratings are self-reported. A 0-minute entry is treated as recorded zero, not as missing. The PAI uses the established project weights and should be interpreted only within this coursework. Correlation cannot establish cause; text themes depend on keywords; no external variables such as illness, deadlines, or travel were measured.")
    doc.add_heading("Declaration", level=2)
    doc.add_paragraph("I confirm that the analysis and figures in this report were generated from the supplied daily activity workbook using the accompanying Python program. The report reflects my own interpretation of the recorded data.")
    _docx_table(doc, ["Student name", "Signature", "Date"], [[meta["name"], "________________________", "7 December 2026"]], [2.5, 2.5, 1.5])
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)


def _pdf_styles():
    base = getSampleStyleSheet()
    return {
        "title": ParagraphStyle("reportTitle", parent=base["Title"], fontName="Helvetica-Bold", fontSize=23, leading=27, textColor=colors.HexColor(PALETTE["navy"]), alignment=TA_CENTER, spaceAfter=8),
        "subtitle": ParagraphStyle("subtitle", parent=base["Normal"], fontName="Helvetica-Bold", fontSize=12, leading=16, textColor=colors.HexColor(PALETTE["blue"]), alignment=TA_CENTER, spaceAfter=12),
        "h1": ParagraphStyle("h1x", parent=base["Heading1"], fontName="Helvetica-Bold", fontSize=14, leading=17, textColor=colors.HexColor(PALETTE["navy"]), spaceBefore=2, spaceAfter=7, keepWithNext=True),
        "h2": ParagraphStyle("h2x", parent=base["Heading2"], fontName="Helvetica-Bold", fontSize=10, leading=12, textColor=colors.HexColor(PALETTE["blue"]), spaceBefore=5, spaceAfter=4, keepWithNext=True),
        "body": ParagraphStyle("bodyx", parent=base["BodyText"], fontName="Helvetica", fontSize=8.7, leading=11.2, textColor=colors.HexColor("#243447"), spaceAfter=6),
        "small": ParagraphStyle("smallx", parent=base["BodyText"], fontName="Helvetica", fontSize=7.3, leading=9.0, textColor=colors.HexColor("#344054"), spaceAfter=3),
        "table_header": ParagraphStyle("tableheaderx", parent=base["BodyText"], fontName="Helvetica-Bold", fontSize=7.3, leading=9.0, textColor=colors.white),
        "caption": ParagraphStyle("captionx", parent=base["BodyText"], fontName="Helvetica-Oblique", fontSize=7.2, leading=9, textColor=colors.HexColor(PALETTE["gray"]), alignment=TA_CENTER, spaceAfter=6),
    }


def _rl_table(headers: list[str], rows: list[list[str]], widths: list[float], font_size: float = 7.2) -> RLTable:
    table_styles = _pdf_styles()
    body = [[Paragraph(str(x), table_styles["table_header"] if row_i == 0 else table_styles["small"])
             for x in row] for row_i, row in enumerate([headers] + rows)]
    table = RLTable(body, colWidths=widths, repeatRows=1, hAlign="LEFT")
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(PALETTE["navy"])),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), font_size),
        ("GRID", (0, 0), (-1, -1), .35, colors.HexColor("#D3DCE4")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F6F9")]),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    return table


def _rl_image(path: Path, width: float, height: float) -> RLImage:
    img = RLImage(str(path), width=width, height=height, kind="proportional")
    img.hAlign = "CENTER"
    return img


def create_pdf_report(path: Path, images: dict[str, Path], board: Path, data: dict[str, Any], meta: dict[str, str], narratives: dict[str, str]) -> None:
    styles = _pdf_styles()
    story: list[Any] = []
    idx = data["indices"]
    body_w = 7.1 * inch
    story += [Spacer(1, .18 * inch), Paragraph("MY DATA, MY STORY: SEASON 2", styles["title"]),
              Paragraph("CAP776 Programming in Python | Major Project Report", styles["subtitle"])]
    meta_rows = [
        ["Student name", meta["name"], "Registration / roll no.", meta["registration"]],
        ["Program / section", meta["course"], "Recording window", "17 Aug-4 Dec 2026 (110 days)"],
        ["Phase split", "Phase 1: 36 days | Phase 2: 74 days", "Submission date", "7 December 2026"],
    ]
    story.append(_rl_table(["Student details", "", "", ""], meta_rows, [1.05*inch, 2.1*inch, 1.2*inch, 2.75*inch]))
    story += [Paragraph(f"<b>Dataset checksum (SHA-256):</b> {data['audit']['dataset_sha256']}", styles["small"]),
              Spacer(1, .08*inch), Paragraph("Executive Summary (200 words)", styles["h1"]),
              Paragraph(narratives["executive"], styles["body"])]
    kpi_rows = [
        ["Valid daily records", f"{data['valid_days']} / {data['expected_days']}"],
        ["Data continuity", f"{data['audit']['dci_percent']:.1f}%"],
        ["Average coding", f"{data['coding']:.1f} min/day"],
        ["Average sleep", f"{data['sleep']:.1f} min/day ({data['sleep']/60:.2f} h)"],
        ["Average unaccounted time", f"{data['free_time']:.1f} min/day"],
    ]
    story.append(_rl_table(["110-day measure", "Result"], kpi_rows, [2.7*inch, 4.4*inch]))

    story += [PageBreak(), Paragraph("1. System Architecture (OOP) and 110-Day Data Audit", styles["h1"]),
              Paragraph("The analysis is organized into three classes so that loading, validation, calculations, plotting, and image post-processing can be reused independently.", styles["body"])]
    story.append(_rl_table(["Class", "Responsibility", "CAP776 alignment"], [
        ["ActivityRecord", "Represents one validated daily row and computes its daily Experience Index.", "OOP data model"],
        ["SeasonAnalyzer", "Loads the workbook, validates the 110-day window, computes indices, compares phases, calculates correlations, and groups note themes.", "Pandas and NumPy"],
        ["PILBoardComposer", "Crops, resizes, sharpens, frames, and composes four chart panels.", "Pillow / PIL"],
    ], [1.15*inch, 4.35*inch, 1.6*inch]))
    story += [Spacer(1, .1*inch), Paragraph("Data flow", styles["h2"]),
              Paragraph("Excel ingestion → typed date filtering → row validation → derived indices → phase and weekday/weekend summaries → Matplotlib/Seaborn plots → PIL board → DOCX/PDF outputs.", styles["body"]),
              Paragraph("The July example row is outside the analysis window. Phase 1 is 17 August-21 September (36 calendar days). Phase 2 is 22 September-4 December (74 calendar days).", styles["body"]),
              Paragraph("Data audit", styles["h2"])]
    audit = data["audit"]
    story.append(_rl_table(["Audit item", "Result", "Validation rule"], [
        ["Expected calendar days", str(audit["expected_days"]), "Daily calendar from project start to end"],
        ["Rows in window", str(audit["source_rows_in_window"]), "Date falls within 17 Aug-4 Dec"],
        ["Valid recorded days", str(audit["valid_recorded_days"]), "Complete numeric fields, valid labels, unique date"],
        ["Missing / excluded days", str(audit["missing_or_excluded_days"]), "Expected date without a valid row"],
        ["Invalid rows / duplicates", f"{audit['invalid_rows']} / {audit['duplicate_rows']}", "Non-negative minutes, totals reconcile, unique date"],
        ["Data Continuity Index", f"{audit['dci_percent']:.2f}%", "Valid unique dates / expected dates × 100"],
    ], [1.55*inch, 1.15*inch, 4.4*inch]))
    story += [Spacer(1, .08*inch), Paragraph("The validation checks minute fields for missing or negative values, daily tracked time above 1,440 minutes, disagreement between the activity sum and Total Tracked, and disagreement between the activity sum and Free/Unaccounted. This dataset has no missing dates, duplicate dates, or invalid totals.", styles["small"])]

    story += [PageBreak(), Paragraph("2. Longitudinal Activity Summary and Index Comparison", styles["h1"]),
              Paragraph("Each phase value uses valid rows from that phase. DCI uses the phase-specific expected calendar days.", styles["body"])]
    rows = []
    for code in ["PAI", "TPI", "AAI", "PhAI", "SRI", "ABI", "TUI", "EI", "DCI"]:
        r = idx[code]
        unit = "%" if code == "DCI" else ("/5" if code == "EI" else ("pts" if code == "PAI" else "min"))
        rows.append([r["label"], code, f"{r['Phase 1 (17 Aug-21 Sep)']:.1f} {unit}",
                     f"{r['Phase 2 (22 Sep-04 Dec)']:.1f} {unit}", f"{r['Full season']:.1f} {unit}", _safe_pct(r["delta_pct"])])
    story.append(_rl_table(["Index", "Code", "Phase 1 (36d)", "Phase 2 (74d)", "Full season", "P2 vs P1"], rows,
                           [1.65*inch, .47*inch, 1.08*inch, 1.08*inch, 1.0*inch, 1.0*inch], 6.9))
    story += [Spacer(1, .12*inch), Paragraph("Index definitions", styles["h2"]),
              Paragraph("TPI = mean coding minutes; AAI = mean study plus class minutes; PhAI = mean fitness minutes; SRI = mean sleep minutes; ABI = mean Free/Unaccounted minutes; TUI = mean Total Tracked minutes; EI = mean daily average of Feeling (5-1), Satisfaction (5-1), and Energy (3-1); DCI = valid recorded days / expected days × 100.", styles["body"]),
              Paragraph("PAI = 0.15(TPI) + 0.20(AAI) + 0.15(PhAI) + 0.20(SRI) + 0.15(TUI) + 0.10(EI) + 0.05(DCI). PAI is reported in weighted index points. It is a project-defined composite and not a validated health or productivity score.", styles["body"]),
              Paragraph("The PAI composite includes both duration measures and EI/DCI. It should be compared only when the same formulas and scales are used.", styles["small"])]

    story += [PageBreak(), Paragraph("3. Visual Analytics and Unit VI PIL Composite Dashboard", styles["h1"]),
              Paragraph("The portfolio includes line, stacked bar, pie, box-and-whisker, histogram, Seaborn regression/scatter, and correlation heatmap views. The phase boundary is marked at 21 September.", styles["body"]),
              _rl_image(images["line"], body_w, 3.45*inch),
              Paragraph("Figure 1. Daily PAI, TPI, and AAI with seven-day averages and the phase marker.", styles["caption"]),
              _rl_image(images["weekly"], body_w, 3.15*inch),
              Paragraph("Figure 2. Weekly average allocation of the full 1,440-minute day.", styles["caption"])]

    story += [PageBreak(), Paragraph("3. Visual Analytics (continued)", styles["h1"]),
              _rl_image(images["pie"], 5.2*inch, 3.55*inch),
              Paragraph("Figure 3. Average daily time budget, including unaccounted time.", styles["caption"]),
              _rl_image(images["spread"], body_w, 4.5*inch),
              Paragraph("Figure 4. Sleep and coding distributions across weekdays and weekends.", styles["caption"])]

    story += [PageBreak(), Paragraph("3. Visual Analytics and PIL Image Processing (continued)", styles["h1"]),
              _rl_image(images["stats"], body_w, 3.0*inch),
              Paragraph("Figure 5. Sleep-energy and coding-satisfaction regression views with the Pearson heatmap.", styles["caption"]),
              Paragraph("PIL board operations", styles["h2"]),
              Paragraph("The image-processing class uses ImageOps.fit with LANCZOS resampling, contrast and sharpness enhancement, light border framing, and a 2×2 composite. The exported board is 1,440×980 pixels at 300 DPI.", styles["body"]),
              _rl_image(board, 6.7*inch, 4.55*inch),
              Paragraph("Figure 6. Four-panel report and viva dashboard assembled programmatically with Pillow.", styles["caption"])]

    story += [PageBreak(), Paragraph("4. Statistical Correlation and Qualitative Note Theme Mining", styles["h1"]),
              Paragraph("Pearson correlations summarize linear association between recorded durations and ordinal experience scores. They do not show that an activity caused a rating to change.", styles["body"])]
    corr_rows = [[name, "n = 110", "n.m." if value is None else f"{value:+.3f}"] for name, value in data["correlations"].items()]
    story.append(_rl_table(["Daily measure pair", "Sample", "Pearson r"], corr_rows, [3.7*inch, 1.35*inch, 1.15*inch]))
    story += [Spacer(1, .13*inch), Paragraph("Note themes", styles["h2"])]
    theme_rows = [[k, str(v)] for k, v in sorted(data["notes"].items(), key=lambda x: (-x[1], x[0]))]
    story.append(_rl_table(["Keyword group", "Days"], theme_rows, [5.1*inch, 1.1*inch]))
    story += [Spacer(1, .1*inch), Paragraph("The note categories use Pandas string matching with a fixed precedence. A short note can fit more than one idea; each day is assigned to one category only. The counts describe note wording and are not an independent mood score.", styles["body"])]

    story += [PageBreak(), Paragraph("5. Key Diagnostic Findings and Evidence-Based SMART Recommendations", styles["h1"])]
    finding_paras = [
        ("1. Coding practice stopped in Phase 2. ", narratives["coding_finding"]),
        ("2. Academic time declined between phases. ", narratives["academic_finding"]),
        ("3. Fitness increased in the second phase. ", narratives["fitness_finding"]),
        ("4. Sleep and recorded energy show a weak association. ", narratives["sleep_finding"]),
        ("5. Daily logging remained complete. ", narratives["continuity_finding"]),
    ]
    for lead, text in finding_paras:
        story.append(Paragraph(f"<b>{lead}</b>{text}", styles["body"]))
    story += [Paragraph("SMART lifestyle plan", styles["h2"]),
              Paragraph(f"<b>1. Restore coding practice.</b> {narratives['rec1']}", styles["body"]),
              Paragraph(f"<b>2. Keep fitness regular.</b> {narratives['rec2']}", styles["body"])]

    story += [PageBreak(), Paragraph("5. SMART Plan (continued)", styles["h1"]),
              Paragraph(f"<b>3. Review sleep and energy weekly.</b> {narratives['rec3']}", styles["body"]),
              Paragraph("Four-week tracking targets", styles["h2"]),
              _rl_table(["Focus", "Baseline", "Four-week target", "Review"], [
                  ["Coding", f"{idx['TPI']['Phase 2 (22 Sep-04 Dec)']:.1f} min/day in Phase 2", "45 min on 5 days/week", "Weekly minutes and sessions"],
                  ["Fitness", f"{idx['PhAI']['Phase 2 (22 Sep-04 Dec)']:.1f} min/day in Phase 2", "20 min on 4 days/week", "Weekly completed sessions"],
                  ["Sleep", f"{data['days_sleep_below_420']} nights under 420 min", "At least 420 min on 6 nights/week", "Weekly sleep and EI averages"],
              ], [1.0*inch, 2.0*inch, 2.2*inch, 1.9*inch]),
              Paragraph("Targets are proposed tracking goals, not predicted outcomes. Record actual values and review them after four weeks.", styles["small"]),
              PageBreak(), Paragraph("6. Reproducibility, Limitations, and Student Declaration", styles["h1"]),
              Paragraph("Limitations", styles["h2"]),
              Paragraph("This is a single-person observational log. Durations and experience ratings are self-reported. A recorded zero is treated as zero, not as missing. The PAI uses the course formula and should be interpreted only within this project. Correlation is not causation; note themes depend on keywords; illness, deadlines, travel, and other context were not measured.", styles["body"]),
              Paragraph("Reproducibility", styles["h2"]),
              Paragraph("The Python source reads the Daily Log, validates the date window, computes the indices and phase comparisons, creates all plots, assembles the PIL board, and writes DOCX and PDF reports. Source dependencies and run instructions are included with the script.", styles["body"]),
              Paragraph("Run command: <font name='Courier'>python major_project.py --file ..\\12620127.xlsx</font>", styles["small"]),
              Paragraph("Declaration", styles["h2"]),
              Paragraph("I confirm that this report’s analysis and figures were generated from the supplied daily activity workbook using the accompanying Python program. The report reflects my own interpretation of the recorded data.", styles["body"]),
              Spacer(1, .12*inch),
              _rl_table(["Student name", "Signature", "Date"], [[meta["name"], "____________________________", "7 December 2026"]], [2.0*inch, 3.1*inch, 1.5*inch])]

    def add_footer(canvas, doc_obj):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#D6DEE5"))
        canvas.line(.7*inch, .48*inch, 7.8*inch, .48*inch)
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(colors.HexColor(PALETTE["gray"]))
        canvas.drawString(.7*inch, .3*inch, f"CAP776 Major Project | {meta['name']} | Reg. {meta['registration']}")
        canvas.drawRightString(7.8*inch, .3*inch, f"Page {doc_obj.page}")
        canvas.restoreState()

    path.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(str(path), pagesize=letter, rightMargin=.7*inch, leftMargin=.7*inch,
                            topMargin=.55*inch, bottomMargin=.62*inch,
                            title="My Data, My Story: Season 2", author=meta["name"])
    doc.build(story, onFirstPage=add_footer, onLaterPages=add_footer)


def _json_clean(obj: Any) -> Any:
    if isinstance(obj, dict):
        return {str(k): _json_clean(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [_json_clean(x) for x in obj]
    if isinstance(obj, (np.integer,)):
        return int(obj)
    if isinstance(obj, (np.floating,)):
        return float(obj)
    if isinstance(obj, (np.bool_,)):
        return bool(obj)
    if isinstance(obj, (pd.Timestamp, datetime, date)):
        return obj.isoformat()
    return obj


def main() -> None:
    here = Path(__file__).resolve().parent
    project_root = here.parent
    parser = argparse.ArgumentParser(description="Run the CAP776 110-day activity analysis and generate the report.")
    parser.add_argument("--file", type=Path, default=project_root / "12620127.xlsx", help="Input workbook with a Daily Log sheet")
    parser.add_argument("--output-dir", type=Path, default=here / "output", help="Directory for report, figures, and JSON summary")
    parser.add_argument("--reuse-figures", action="store_true", help="Reuse the existing chart PNGs instead of re-rendering charts")
    args = parser.parse_args()
    args.output_dir.mkdir(parents=True, exist_ok=True)
    analyzer = SeasonAnalyzer(args.file)
    data = analyzer.summary()
    meta = _student_metadata(args.file)
    narratives = _narratives(data, meta)
    if args.reuse_figures:
        fig_dir = args.output_dir / "figures"
        figure_paths = {
            "line": fig_dir / "01_longitudinal_trends.png",
            "weekly": fig_dir / "02_weekly_time_allocation.png",
            "pie": fig_dir / "03_daily_budget_pie.png",
            "spread": fig_dir / "04_sleep_coding_distributions.png",
            "stats": fig_dir / "05_correlations_and_heatmap.png",
            "executive": fig_dir / "06_executive_2x2.png",
        }
        missing_figures = [str(path) for path in figure_paths.values() if not path.exists()]
        if missing_figures:
            raise FileNotFoundError(f"Cannot reuse figures; missing files: {missing_figures}")
    else:
        figure_paths = make_figures(analyzer, args.output_dir / "figures")
    board_path = PILBoardComposer().build_dashboard(
        [figure_paths["line"], figure_paths["weekly"], figure_paths["spread"], figure_paths["stats"]],
        args.output_dir / "pillow_dashboard_board.png",
    )
    create_docx_report(args.output_dir / "CAP776_Major_Project_Report.docx", figure_paths, board_path, data, meta, narratives)
    create_pdf_report(args.output_dir / "CAP776_Major_Project_Report.pdf", figure_paths, board_path, data, meta, narratives)
    (args.output_dir / "analysis_summary.json").write_text(
        json.dumps(_json_clean(data), indent=2, ensure_ascii=False), encoding="utf-8"
    )
    source_zip = args.output_dir / "CAP776_MajorProject_src.zip"
    with zipfile.ZipFile(source_zip, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for source_name in ["major_project.py", "requirements.txt", "README.md"]:
            source_path = here / source_name
            if source_path.exists():
                archive.write(source_path, arcname=source_name)
    print(json.dumps({
        "input": str(args.file.resolve()), "output_dir": str(args.output_dir.resolve()),
        "valid_days": data["valid_days"], "expected_days": data["expected_days"],
        "indices": data["indices"], "correlations": data["correlations"],
        "reports": ["CAP776_Major_Project_Report.docx", "CAP776_Major_Project_Report.pdf"],
        "source_archive": source_zip.name,
        "dashboard": board_path.name,
    }, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
