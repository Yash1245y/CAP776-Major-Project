"""CAP776 daily activity analysis project.
The program reads the supplied activity workbook, checks the daily records,
calculates simple activity measures, compares two parts of the project period,
and saves tables, charts, and a plain-text report.
Run from the repository root with the included workbook:
    python major_project_viva_review.py
Choose another workbook or output folder:
    python major_project_viva_review.py --file path/to/workbook.xlsx --output results
"""
import argparse
import sys
from dataclasses import dataclass
from pathlib import Path
import textwrap
import zipfile

import cv2
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
import numpy as np
import pandas as pd
import seaborn as sns
ROOT = Path(__file__).resolve().parent.parent
DEFAULT_WORKBOOK = ROOT / "data" / "12620127.xlsx"
DEFAULT_OUTPUT = ROOT / "output_viva_review"
STUDENT_NAME = "Yash Jadhav"
ROLL_NUMBER = "41"
REPOSITORY_URL = "https://github.com/Yash1245y/CAP776-Major-Project"
SHEET_NAME = "Daily Log"
HEADER_ROW = 4
PERIOD_START = pd.Timestamp("2026-08-17")
PHASE_CHANGE = pd.Timestamp("2026-09-21")
PERIOD_END = pd.Timestamp("2026-12-04")
MINUTES_IN_DAY = 1440
SOURCE_COLUMNS = {
    "Sleep (min)": "sleep",
    "Fitness (min)": "fitness",
    "Study (min)": "study",
    "Coding (min)": "coding",
    "Class (min)": "class",
    "Other Activities (min)": "other",
    "Total Tracked (min)": "total_tracked",
    "Free/Unaccounted (min)": "free_time",
    "Classes Attended": "classes_attended",
    "Day's Feeling": "feeling",
    "Satisfaction Level": "satisfaction",
    "Energy Level": "energy",
    "Notes": "notes",
}
ACTIVITY_COLUMNS = ["sleep", "fitness", "study", "coding", "class", "other"]
TIME_COLUMNS = ACTIVITY_COLUMNS + ["total_tracked", "free_time"]
LABELS = {
    "sleep": "Sleep",
    "fitness": "Fitness",
    "study": "Study",
    "coding": "Coding",
    "class": "Class",
    "other": "Other activities",
    "total_tracked": "Tracked time",
    "free_time": "Free/unaccounted time",
}
FEELING_SCORES = {"Excellent": 5, "Good": 4, "Neutral": 3, "Low": 2, "Stressed": 1}
SATISFACTION_SCORES = {
    "Very Satisfied": 5,
    "Satisfied": 4,
    "Neutral": 3,
    "Unsatisfied": 2,
    "Very Unsatisfied": 1,
}
ENERGY_SCORES = {"High": 3, "Medium": 2, "Low": 1}
PHASES = {
    "Phase 1": (PERIOD_START, PHASE_CHANGE),
    "Phase 2": (PHASE_CHANGE + pd.Timedelta(days=1), PERIOD_END),
    "Full period": (PERIOD_START, PERIOD_END),
}
NOTE_GROUPS = [
    ("Technical practice", r"code|python|java|script|program|project|lab"),
    ("Academic work", r"study|class|lecture|exam|assignment|homework|college"),
    ("Stress or energy", r"stress|pressure|tired|sleep|energy|future|feel|worry"),
    ("Positive or routine", r"\bgood\b|excellent|nice|happy|productive|completed"),
]
COLORS = {
    "navy": "#17324D",
    "blue": "#2878B5",
    "teal": "#32A6A0",
    "gold": "#E6A23C",
    "coral": "#D9695F",
    "green": "#4D9A76",
    "gray": "#667085",
    "pale": "#E7EDF2",
}
@dataclass
class AuditResult:
    """Counts that describe which source rows were accepted or excluded."""
    rows_in_period: int = 0
    valid_rows: int = 0
    invalid_rows: int = 0
    duplicate_dates: int = 0
    missing_dates: int = 0
    expected_dates: int = 0

    @property
    def continuity_percent(self) -> float:
        """Return the proportion of expected dates with valid records."""
        if self.expected_dates == 0:
            return 0.0
        return self.valid_rows / self.expected_dates * 100

class ActivityProject:
    """Load, validate, summarize, and export the daily activity records."""

    def __init__(self, workbook: Path) -> None:
        self.workbook = workbook
        self.source = self._read_workbook()
        self.audit = AuditResult()
        self.data = self._validate_rows()
        self._add_calculated_columns()

    def _read_workbook(self) -> pd.DataFrame:
        """Read the expected sheet and convert the workbook headings."""
        if not self.workbook.is_file():
            raise FileNotFoundError(f"Workbook does not exist: {self.workbook}")
        try:
            frame = pd.read_excel(
                self.workbook,
                sheet_name=SHEET_NAME,
                header=HEADER_ROW,
                engine="openpyxl",
            )
        except ValueError as error:
            raise ValueError(f"Could not find the '{SHEET_NAME}' sheet.") from error
        frame = frame.rename(columns={"Date": "date", **SOURCE_COLUMNS})
        required = ["date", *TIME_COLUMNS, "classes_attended", "feeling", "satisfaction", "energy", "notes"]
        missing = [column for column in required if column not in frame.columns]
        if missing:
            raise ValueError("Required columns are missing: " + ", ".join(missing))
        frame["date"] = pd.to_datetime(frame["date"], errors="coerce")
        for column in TIME_COLUMNS + ["classes_attended"]:
            frame[column] = pd.to_numeric(frame[column], errors="coerce")
        for column in ("feeling", "satisfaction", "energy"):
            frame[column] = frame[column].where(frame[column].isna(), frame[column].astype(str).str.strip())
        return frame

    def _validate_rows(self) -> pd.DataFrame:
        """Keep one complete, internally consistent row for each date."""
        rows = self.source.loc[
            self.source["date"].between(PERIOD_START, PERIOD_END)
        ].copy()
        self.audit.rows_in_period = len(rows)
        expected = pd.date_range(PERIOD_START, PERIOD_END, freq="D")
        self.audit.expected_dates = len(expected)
        self.audit.duplicate_dates = int(rows["date"].duplicated().sum())
        complete = rows[[*TIME_COLUMNS, "classes_attended"]].notna().all(axis=1)
        labels_valid = (
            rows["feeling"].isin(FEELING_SCORES)
            & rows["satisfaction"].isin(SATISFACTION_SCORES)
            & rows["energy"].isin(ENERGY_SCORES)
        )
        nonnegative = rows[[*TIME_COLUMNS, "classes_attended"]].ge(0).all(axis=1)
        activity_total = rows[ACTIVITY_COLUMNS].sum(axis=1, min_count=len(ACTIVITY_COLUMNS))
        tracked_matches = (rows["total_tracked"] - activity_total).abs() <= 1
        free_matches = (rows["free_time"] - (MINUTES_IN_DAY - activity_total)).abs() <= 1
        daily_limit = activity_total <= MINUTES_IN_DAY
        unique = ~rows["date"].duplicated(keep="first")
        valid_mask = complete & labels_valid & nonnegative & tracked_matches & free_matches & daily_limit & unique
        valid = rows.loc[valid_mask].copy().sort_values("date")
        self.audit.valid_rows = int(valid["date"].nunique())
        self.audit.invalid_rows = int((~valid_mask).sum())
        self.audit.missing_dates = self.audit.expected_dates - self.audit.valid_rows
        if valid.empty:
            raise ValueError("No complete, valid records were found in the project date range.")
        return valid.reset_index(drop=True)

    def _add_calculated_columns(self) -> None:
        """Create derived measures used by the summaries and charts."""
        frame = self.data
        frame["feeling_score"] = frame["feeling"].map(FEELING_SCORES)
        frame["satisfaction_score"] = frame["satisfaction"].map(SATISFACTION_SCORES)
        frame["energy_score"] = frame["energy"].map(ENERGY_SCORES)
        frame["experience"] = frame[["feeling_score", "satisfaction_score", "energy_score"]].mean(axis=1)
        frame["academic"] = frame["study"] + frame["class"]
        frame["date_label"] = frame["date"].dt.strftime("%Y-%m-%d")
        frame["day_type"] = np.where(frame["date"].dt.day_of_week >= 5, "Weekend", "Weekday")
        frame["week_start"] = frame["date"].dt.to_period("W-SUN").dt.start_time
        frame["phase"] = frame["date"].map(self._phase_for_date)
        frame["PAI"] = self._personal_activity_index(frame)
        frame["TPI"] = frame["coding"]
        frame["AAI"] = frame["academic"]
        frame["PhAI"] = frame["fitness"]
        frame["SRI"] = frame["sleep"]
        frame["ABI"] = frame["free_time"]
        frame["TUI"] = frame["total_tracked"]
        frame["EI"] = frame["experience"]
        frame["DCI"] = 100.0
        # Calculate z-scores together so Pandas handles each column at once.
        z_columns = ["sleep", "coding", "study", "PAI"]
        z_scores = (frame[z_columns] - frame[z_columns].mean()) / frame[z_columns].std().replace(0, np.nan)
        z_scores = z_scores.fillna(0)
        z_scores.columns = [name + "_z" for name in z_columns]
        frame[z_scores.columns] = z_scores
        frame["possible_outlier"] = z_scores.abs().gt(3).any(axis=1)

    @staticmethod
    def _phase_for_date(value: pd.Timestamp) -> str:
        """Return the project phase for one date."""
        return "Phase 1" if value <= PHASE_CHANGE else "Phase 2"

    @staticmethod
    def _personal_activity_index(frame: pd.DataFrame) -> pd.Series:
        """Calculate the project-defined weighted activity score."""
        return (
            0.15 * frame["coding"]
            + 0.20 * frame["academic"]
            + 0.15 * frame["fitness"]
            + 0.20 * frame["sleep"]
            + 0.15 * frame["total_tracked"]
            + 0.10 * frame["experience"]
            + 0.05 * 100
        )

    def activity_averages(self, frame: pd.DataFrame | None = None) -> pd.Series:
        """Return average minutes for each activity column."""
        chosen = self.data if frame is None else frame
        return chosen[ACTIVITY_COLUMNS].mean().round(2)

    def phase_data(self, phase: str) -> pd.DataFrame:
        """Select the records in one named phase."""
        if phase == "Full period":
            return self.data.copy()
        if phase not in PHASES:
            raise ValueError(f"Unknown project phase: {phase}")
        start, end = PHASES[phase]
        return self.data.loc[self.data["date"].between(start, end)].copy()

    def phase_summary(self) -> pd.DataFrame:
        """Compare daily means between the first and second phases."""
        measures = ["PAI", "TPI", "AAI", "PhAI", "SRI", "ABI", "TUI", "EI", "DCI"]
        result: dict[str, pd.Series] = {}
        for phase in ("Phase 1", "Phase 2", "Full period"):
            part = self.phase_data(phase)
            result[phase] = part[measures].mean()
        table = pd.DataFrame(result)
        table.loc["DCI", "Phase 1"] = self._phase_dci("Phase 1")
        table.loc["DCI", "Phase 2"] = self._phase_dci("Phase 2")
        table.loc["DCI", "Full period"] = self.audit.continuity_percent
        table["Change (P2 - P1)"] = table["Phase 2"] - table["Phase 1"]
        return table.round(2)

    def _phase_dci(self, phase: str) -> float:
        """Calculate the percentage of expected dates with valid records."""
        start, end = PHASES[phase]
        expected = len(pd.date_range(start, end, freq="D"))
        if expected == 0:
            return 0.0
        actual = self.phase_data(phase)["date"].dt.date.nunique()
        return actual / expected * 100

    def weekday_summary(self) -> pd.DataFrame:
        """Compare activity averages on weekdays and weekends."""
        measures = ["PAI", "TPI", "AAI", "PhAI", "SRI", "ABI", "TUI", "EI", "DCI"]
        grouped = self.data.groupby("day_type")[measures].mean()
        grouped["record_count"] = self.data.groupby("day_type").size()
        if "Weekend" in grouped.index and "Weekday" in grouped.index:
            grouped.loc["Weekend minus weekday"] = grouped.loc["Weekend", measures] - grouped.loc["Weekday", measures]
        return grouped.round(2)

    def correlation_summary(self) -> pd.DataFrame:
        """Calculate selected Pearson correlations for descriptive use."""
        pairs = [
            ("Sleep", "sleep", "energy_score"),
            ("Coding", "coding", "satisfaction_score"),
            ("Study", "study", "satisfaction_score"),
            ("Fitness", "fitness", "energy_score"),
            ("Sleep", "sleep", "experience"),
            ("Coding", "coding", "experience"),
        ]
        rows = []
        for activity, x_column, y_column in pairs:
            value = self.data[[x_column, y_column]].corr().iloc[0, 1]
            rows.append({"pair": f"{activity} and {y_column.replace('_score', '')}", "pearson_r": value})
        return pd.DataFrame(rows).round(3)

    def note_themes(self) -> pd.DataFrame:
        """Group notes by the first matching keyword category."""
        notes = self.data["notes"].fillna("").astype(str).str.lower().str.strip()
        groups = pd.Series("Other or blank", index=notes.index, dtype="object")
        for label, pattern in NOTE_GROUPS:
            mask = notes.str.contains(pattern, regex=True, na=False) & groups.eq("Other or blank")
            groups.loc[mask] = label
        counts = groups.value_counts().rename_axis("theme").reset_index(name="days")
        return counts

    def save_tables(self, output: Path) -> list[Path]:
        """Export useful tables as CSV files."""
        output.mkdir(parents=True, exist_ok=True)
        tables = {
            "daily_analysis.csv": self.data,
            "phase_comparison.csv": self.phase_summary().rename_axis("measure").reset_index(),
            "weekday_weekend.csv": self.weekday_summary().rename_axis("day_type").reset_index(),
            "correlations.csv": self.correlation_summary(),
            "note_themes.csv": self.note_themes(),
        }
        saved = []
        for filename, table in tables.items():
            path = output / filename
            table.to_csv(path, index=False)
            saved.append(path)
        return saved

def configure_charts() -> None:
    """Apply a shared, readable look to the project charts."""
    plt.style.use("seaborn-v0_8-whitegrid")
    plt.rcParams["axes.titleweight"] = "bold"
    plt.rcParams["grid.alpha"] = 0.25

def save_figure(fig: plt.Figure, path: Path) -> Path:
    """Tidy, save, and close a Matplotlib chart."""
    path.parent.mkdir(parents=True, exist_ok=True)
    fig.tight_layout()
    fig.savefig(path, dpi=160, bbox_inches="tight")
    plt.close(fig)
    return path

def chart_daily_trends(project: ActivityProject, output: Path) -> Path:
    """Plot daily PAI, TPI, and AAI with seven-day rolling averages."""
    frame = project.data
    fig, axes = plt.subplots(3, 1, figsize=(10, 7), sharex=True)
    for axis, column in zip(axes, ["PAI", "TPI", "AAI"]):
        axis.plot(frame["date"], frame[column], label="Daily value", color=COLORS["blue"], linewidth=1.3)
        axis.plot(frame["date"], frame[column].rolling(7, min_periods=1).mean(), label="7-day mean", color=COLORS["gold"], linewidth=1.8)
        axis.axvline(PHASE_CHANGE, color=COLORS["coral"], linestyle="--", label="Phase boundary")
        axis.set_ylabel(column)
    axes[0].legend(loc="upper right", ncol=3, frameon=False, fontsize=9)
    axes[-1].set_xlabel("Date")
    axes[-1].xaxis.set_major_locator(mdates.AutoDateLocator(minticks=6, maxticks=10))
    axes[-1].xaxis.set_major_formatter(mdates.DateFormatter("%Y-%m-%d"))
    fig.suptitle(f"{project.audit.expected_dates}-day index trends", y=0.98)
    return save_figure(fig, output / "daily_trends.png")

def chart_activity_averages(project: ActivityProject, output: Path) -> Path:
    """Compare the average minutes recorded for each activity."""
    values = project.activity_averages().sort_values()
    labels = [LABELS[name] for name in values.index]
    fig, ax = plt.subplots(figsize=(8, 5))
    ax.barh(labels, values.values, color=COLORS["blue"])
    ax.set(title="Average daily time by activity", xlabel="Minutes per day", ylabel="")
    return save_figure(fig, output / "activity_averages.png")

def chart_time_budget(project: ActivityProject, output: Path) -> Path:
    """Show the average daily time split, including unaccounted minutes."""
    columns = ACTIVITY_COLUMNS + ["free_time"]
    averages = project.data[columns].mean()
    total = averages.sum()
    labels = [LABELS[key] for key in columns]
    colors = [COLORS["navy"], COLORS["green"], COLORS["blue"], COLORS["gold"], COLORS["teal"], COLORS["gray"], "#CBD5E1"]
    fig, ax = plt.subplots(figsize=(8.5, 5.2))
    wedges, _, autotexts = ax.pie(
        averages.values,
        autopct=lambda pct: f"{pct:.0f}%" if pct >= 3 else "",
        pctdistance=0.72,
        startangle=90,
        colors=colors,
        wedgeprops={"edgecolor": "white", "linewidth": 1.2},
    )
    for index, autotext in enumerate(autotexts):
        autotext.set_color("white" if index in (0, 2, 5) else COLORS["navy"])
        autotext.set_weight("bold")
    legend_labels = [
        f"{label} ({value:.0f} min, {value / total * 100:.1f}%)"
        for label, value in zip(labels, averages.values)
    ]
    ax.legend(wedges, legend_labels, loc="center left", bbox_to_anchor=(0.98, 0.5), frameon=False, fontsize=9)
    ax.set_title("Average daily time budget")
    return save_figure(fig, output / "time_budget.png")

def chart_weekly_stacked(project: ActivityProject, output: Path) -> Path:
    """Show weekly activity shares in stacked bars."""
    data = project.data.copy()
    data["free_time"] = MINUTES_IN_DAY - data[ACTIVITY_COLUMNS].sum(axis=1)
    columns = ACTIVITY_COLUMNS + ["free_time"]
    palette = [COLORS["navy"], COLORS["green"], COLORS["blue"], COLORS["gold"], COLORS["teal"], COLORS["gray"], "#CBD5E1"]
    weekly = data.groupby("week_start")[columns].mean()
    fig, ax = plt.subplots(figsize=(10.5, 5.5))
    bottom = np.zeros(len(weekly))
    x_labels = weekly.index.strftime("%Y-%m-%d")
    for column, color in zip(columns, palette):
        ax.bar(x_labels, weekly[column], bottom=bottom, label=LABELS[column], color=color)
        bottom = bottom + weekly[column].to_numpy()
    ax.set_ylim(0, MINUTES_IN_DAY)
    ax.set_ylabel("Minutes per day")
    ax.set_title("Weekly average use of the 1,440-minute day", pad=48)
    ax.tick_params(axis="x", rotation=45)
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.02), ncol=4, fontsize=8.5, frameon=False)
    return save_figure(fig, output / "weekly_stacked_bars.png")

def chart_box_whisker(project: ActivityProject, output: Path) -> Path:
    """Compare sleep and coding spreads on weekdays and weekends."""
    data = project.data
    fig, axes = plt.subplots(1, 2, figsize=(9.5, 4.8))
    order = [name for name in ("Weekday", "Weekend") if name in data["day_type"].unique()]
    sns.boxplot(data=data, x="day_type", y="sleep", order=order, hue="day_type", hue_order=order, legend=False, palette=[COLORS["blue"], COLORS["gold"]], ax=axes[0])
    axes[0].set(title="Sleep by day type", xlabel="Day type", ylabel="Sleep (minutes)")
    sns.boxplot(data=data, x="day_type", y="coding", order=order, hue="day_type", hue_order=order, legend=False, palette=[COLORS["blue"], COLORS["gold"]], ax=axes[1])
    axes[1].set(title="Coding by day type", xlabel="Day type", ylabel="Coding (minutes)")
    fig.suptitle("Weekday and weekend spread", y=0.98)
    return save_figure(fig, output / "activity_box_whisker.png")

def chart_scatter_regression(project: ActivityProject, output: Path) -> Path:
    """Show the sleep-energy and coding-satisfaction relationships."""
    data = project.data
    fig, axes = plt.subplots(1, 2, figsize=(10.5, 4.3))
    sns.regplot(data=data, x="sleep", y="energy_score", ax=axes[0], color=COLORS["blue"], scatter_kws={"alpha": 0.7})
    axes[0].set(title="Sleep and energy", xlabel="Sleep (minutes)", ylabel="Energy score (1-3)")
    sns.regplot(data=data, x="coding", y="satisfaction_score", ax=axes[1], color=COLORS["teal"], scatter_kws={"alpha": 0.7})
    axes[1].set(title="Coding and satisfaction", xlabel="Coding (minutes)", ylabel="Satisfaction score (1-5)")
    return save_figure(fig, output / "scatter_regression.png")

def chart_executive_grid(project: ActivityProject, output: Path) -> Path:
    """Put four useful views together in a single Matplotlib figure."""
    data = project.data
    order = [name for name in ("Weekday", "Weekend") if name in data["day_type"].unique()]
    fig, axes = plt.subplots(2, 2, figsize=(10.5, 7.2))
    axes[0, 0].plot(data["date"], data["PAI"], color=COLORS["navy"], linewidth=1.3)
    axes[0, 0].set(title="Daily PAI", ylabel="PAI score")
    axes[0, 0].xaxis.set_major_locator(mdates.AutoDateLocator(minticks=4, maxticks=6))
    axes[0, 0].xaxis.set_major_formatter(mdates.DateFormatter("%b %d"))
    axes[0, 0].tick_params(axis="x", rotation=25)
    axes[0, 1].hist(data["sleep"], bins=12, color=COLORS["teal"], edgecolor="white")
    axes[0, 1].set(title="Sleep distribution", xlabel="Sleep (minutes)", ylabel="Days")
    sns.boxplot(data=data, x="day_type", y="coding", order=order, hue="day_type", hue_order=order, legend=False, palette=[COLORS["blue"], COLORS["gold"]], ax=axes[1, 0])
    axes[1, 0].set(title="Coding by day type", xlabel="Day type", ylabel="Coding (minutes)")
    sns.regplot(data=data, x="sleep", y="energy_score", ax=axes[1, 1], color=COLORS["blue"], scatter_kws={"alpha": 0.7})
    axes[1, 1].set(title="Sleep and energy", xlabel="Sleep (minutes)", ylabel="Energy score (1-3)")
    return save_figure(fig, output / "executive_2x2.png")

def chart_sleep_distribution(project: ActivityProject, output: Path) -> Path:
    """Show the distribution of sleep hours in the data."""
    hours = project.data["sleep"] / 60
    fig, ax = plt.subplots(figsize=(7, 4))
    ax.hist(hours, bins=12, color=COLORS["blue"], edgecolor="white")
    ax.axvline(hours.mean(), color=COLORS["coral"], linestyle="--", label=f"Mean: {hours.mean():.1f} h")
    ax.set(title="Daily sleep distribution", xlabel="Sleep hours", ylabel="Days")
    ax.legend(frameon=False)
    return save_figure(fig, output / "sleep_distribution.png")

def chart_correlation(project: ActivityProject, output: Path) -> Path:
    """Display a compact correlation matrix for time and experience measures."""
    columns = ["sleep", "fitness", "study", "coding", "experience"]
    display_labels = ["Sleep", "Fitness", "Study", "Coding", "Experience"]
    corr = project.data[columns].corr()
    corr.index = display_labels
    corr.columns = display_labels
    fig, ax = plt.subplots(figsize=(7, 6))
    sns.heatmap(corr, annot=True, fmt=".2f", cmap="vlag", center=0, ax=ax)
    ax.set_title("Correlation of selected daily measures")
    return save_figure(fig, output / "correlation_matrix.png")

def create_charts(project: ActivityProject, output: Path) -> dict[str, Path]:
    """Create all figures used by the project summary."""
    configure_charts()
    chart_functions = {
        "line": chart_daily_trends,
        "bar": chart_activity_averages,
        "pie": chart_time_budget,
        "stacked": chart_weekly_stacked,
        "box": chart_box_whisker,
        "histogram": chart_sleep_distribution,
        "scatter": chart_scatter_regression,
        "heatmap": chart_correlation,
        "executive": chart_executive_grid,
    }
    saved = {}
    for name, function in chart_functions.items():
        saved[name] = function(project, output)
    return saved

class OpenCVDashboard:
    """Use OpenCV to crop, resize, adjust, frame, and join chart images."""

    def __init__(self, output_folder: Path):
        self.output_folder = Path(output_folder)

    def fit_chart(self, image_path: Path) -> np.ndarray:
        """Trim outer white margins, resize to fit panel, adjust contrast, and frame."""
        image = cv2.imread(str(image_path))
        if image is None:
            raise FileNotFoundError("Could not open chart: " + str(image_path))
        non_white = np.any(image < 248, axis=2)
        if np.any(non_white):
            ys, xs = np.where(non_white)
            pad = 8
            y0 = max(0, int(ys.min()) - pad)
            y1 = min(image.shape[0], int(ys.max()) + 1 + pad)
            x0 = max(0, int(xs.min()) - pad)
            x1 = min(image.shape[1], int(xs.max()) + 1 + pad)
            image = image[y0:y1, x0:x1]
        target_w, target_h = 560, 310
        height, width = image.shape[:2]
        scale = min(target_w / width, target_h / height)
        new_w = max(1, int(round(width * scale)))
        new_h = max(1, int(round(height * scale)))
        resized = cv2.resize(image, (new_w, new_h), interpolation=cv2.INTER_AREA)
        canvas = np.full((target_h, target_w, 3), 255, dtype=np.uint8)
        y_off = (target_h - new_h) // 2
        x_off = (target_w - new_w) // 2
        canvas[y_off:y_off + new_h, x_off:x_off + new_w] = resized
        contrasted = cv2.convertScaleAbs(canvas, alpha=1.06, beta=-10)
        return cv2.copyMakeBorder(contrasted, 5, 5, 5, 5, cv2.BORDER_CONSTANT, value=(77, 50, 23))

    def create(self, charts: dict[str, Path]) -> Path:
        """Save four processed charts on one 2x2 board."""
        board = np.full((720, 1200, 3), 255, dtype=np.uint8)
        items = [
            ("line", "Index trends", (20, 20)),
            ("pie", "Daily time split", (610, 20)),
            ("box", "Weekday/weekend spread", (20, 375)),
            ("scatter", "Regression view", (610, 375)),
        ]
        for name, caption, (x, y) in items:
            panel = self.fit_chart(charts[name])
            board[y:y + 320, x:x + 570] = panel
            cv2.putText(board, caption, (x, y + 338), cv2.FONT_HERSHEY_SIMPLEX, 0.55, (77, 50, 23), 1, cv2.LINE_AA)
        output_path = self.output_folder / "opencv_dashboard_board.png"
        if not cv2.imwrite(str(output_path), board):
            raise OSError("Could not save the OpenCV dashboard.")
        return output_path

def build_findings(project: ActivityProject) -> tuple[list[str], list[str]]:
    """Prepare five measured findings and three weekly targets."""
    phase = project.phase_summary()
    data = project.data
    findings = [
        f"Coding changed by {phase.loc['TPI', 'Change (P2 - P1)']:.1f} minutes per day between phases.",
        f"Academic time changed by {phase.loc['AAI', 'Change (P2 - P1)']:.1f} minutes per day between phases.",
        f"Fitness changed by {phase.loc['PhAI', 'Change (P2 - P1)']:.1f} minutes per day between phases.",
        f"{int((data['sleep'] < 420).sum())} days recorded less than seven hours of sleep.",
        f"The data continuity score was {project.audit.continuity_percent:.1f}%.",
    ]
    coding_lift = 0.15 * max(0.0, 45 * 5 / 7 - float(data["coding"].mean()))
    fitness_lift = 0.15 * (20 * 4 / 7)
    sleep_lift = 0.20 * (float(data["sleep"].clip(lower=420).mean()) - float(data["sleep"].mean()))
    recommendations = [
        f"Coding: practise for 45 minutes on five days each week. Formula-based weekly average PAI lift: up to {coding_lift:.2f} points.",
        f"Fitness: add 20 minutes of activity on four days each week. Formula-based weekly average PAI lift: {fitness_lift:.2f} points.",
        f"Sleep: raise nights below 420 minutes to at least 420 minutes. Formula-based average PAI lift: {sleep_lift:.2f} points.",
    ]
    return findings, recommendations

def save_pdf_page(pdf, title, paragraphs, image_paths):
    """Put one title, short text, and up to two charts on a PDF page."""
    figure = plt.figure(figsize=(8.5, 11))
    figure.text(0.5, 0.95, title, ha="center", va="top", fontsize=16, weight="bold", color=COLORS["navy"])
    if title == "MY DATA, MY STORY: SEASON 2":
        figure.text(0.08, 0.035, f"Project repository: {REPOSITORY_URL}", fontsize=8, color=COLORS["blue"], url=REPOSITORY_URL)
    text = "\n\n".join(textwrap.fill(str(item), width=95) for item in paragraphs)
    figure.text(0.08, 0.88, text, ha="left", va="top", fontsize=10, color=COLORS["navy"])
    if len(image_paths) == 1:
        axis = figure.add_axes([0.1, 0.08, 0.8, 0.52])
        axis.imshow(plt.imread(image_paths[0]))
        axis.axis("off")
    elif len(image_paths) == 2:
        for position, image_path in zip([[0.07, 0.08, 0.42, 0.34], [0.52, 0.08, 0.42, 0.34]], image_paths):
            axis = figure.add_axes(position)
            axis.imshow(plt.imread(image_path))
            axis.axis("off")
    pdf.savefig(figure)
    plt.close(figure)

def create_pdf_report(project, charts, board_path, output_folder):
    """Write a ten-page PDF using Matplotlib's PDF support."""
    output_path = output_folder / "CAP776_Major_Project_Report.pdf"
    phase = project.phase_summary()
    findings, recommendations = build_findings(project)
    index_text = [
        f"{code}: Phase 1 {phase.loc[code, 'Phase 1']:.1f}; Phase 2 {phase.loc[code, 'Phase 2']:.1f}; full period {phase.loc[code, 'Full period']:.1f}."
        for code in phase.index
    ]
    correlation_text = [
        f"{row['pair']}: Pearson r = {'not available' if pd.isna(row['pearson_r']) else f'{row['pearson_r']:.3f}'}."
        for _, row in project.correlation_summary().iterrows()
    ]
    note_summary = ", ".join(
        f"{row['theme']} ({row['days']} d)" for _, row in project.note_themes().iterrows()
    )
    p1_days = len(pd.date_range(*PHASES["Phase 1"], freq="D"))
    p2_days = len(pd.date_range(*PHASES["Phase 2"], freq="D"))
    window_text = f"Analysis window: {PERIOD_START:%d %B %Y} to {PERIOD_END:%d %B %Y} ({project.audit.expected_dates} days)."
    audit_text = (
        f"Valid days: {project.audit.valid_rows} of {project.audit.expected_dates}. "
        f"Missing dates: {project.audit.missing_dates}. Invalid rows: {project.audit.invalid_rows}. "
        f"Duplicate dates: {project.audit.duplicate_dates}."
    )
    pages = [
        (
            "MY DATA, MY STORY: SEASON 2",
            [
                "CAP776 Programming in Python - Major Project",
                f"Student: {STUDENT_NAME} | Roll number: {ROLL_NUMBER}",
                window_text,
                f"Workbook: {project.workbook.name} | Valid records: {project.audit.valid_rows} ({project.audit.continuity_percent:.1f}% continuity).",
                f"Mean PAI: {phase.loc['PAI', 'Full period']:.1f} | Mean sleep: {project.data['sleep'].mean() / 60:.2f} h/day | Mean experience: {project.data['experience'].mean():.2f}/5.",
            ],
            [],
        ),
        ("1. OOP Architecture and Data Audit", ["ActivityProject loads, checks, and analyses the workbook. OpenCVDashboard processes and joins four charts.", audit_text], []),
        ("2. Nine Indices and Phase Comparison", index_text + [f"Phase 1 covers {p1_days} expected days; Phase 2 covers {p2_days} expected days."], []),
        ("3. Daily Trends", [f"Daily PAI, TPI, and AAI with seven-day moving averages and the {PHASE_CHANGE:%d %B} phase marker."], [charts["line"]]),
        ("3. Weekly Allocation", ["Stacked bars show weekly shares of the full 1,440-minute day."], [charts["stacked"]]),
        ("3. Chart Types", ["The pie chart shows the average time split. The box plot compares weekday and weekend distributions."], [charts["pie"], charts["box"]]),
        ("3. OpenCV Dashboard", ["OpenCV trims outer margins, resizes proportionally, adjusts contrast, adds borders, and assembles a 2x2 board."], [board_path]),
        ("4. Correlations and Note Themes", correlation_text + [f"Note themes (Pandas string matching): {note_summary}.", "Correlation shows association, not causation."], [charts["heatmap"]]),
        ("5. Findings and SMART Recommendations", findings + recommendations, [charts["histogram"], charts["scatter"]]),
        ("6. Limitations and Reproducibility", ["This is one person's self-reported activity log. PAI is a project-defined measure, not a validated health score.", f"Run: python {Path(__file__).name} --file data/{project.workbook.name}", "I confirm this report is based on the supplied activity workbook."], [charts["executive"]]),
    ]
    with PdfPages(output_path) as pdf:
        for title, paragraphs, images in pages:
            save_pdf_page(pdf, title, paragraphs, images)
    return output_path

def create_source_zip(output_folder):
    """Save the Python file and setup files as the required source ZIP."""
    zip_path = output_folder / "CAP776_MajorProject_src.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.write(Path(__file__), Path(__file__).name)
        for file_name in ["README.md", "requirements.txt"]:
            file_path = ROOT / file_name
            if file_path.exists():
                archive.write(file_path, file_name)
    return zip_path

def parse_arguments(arguments: list[str] | None = None) -> argparse.Namespace:
    """Read workbook, output, and verbosity options."""
    parser = argparse.ArgumentParser(description="Analyse the CAP776 daily activity workbook.")
    parser.add_argument("--file", type=Path, default=DEFAULT_WORKBOOK, help="Input Excel workbook")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="Folder for tables, charts, and PDF report")
    return parser.parse_args(arguments)

def run_analysis(workbook: Path, output: Path) -> list[Path]:
    """Run the complete analysis and return all created paths."""
    project = ActivityProject(workbook.expanduser().resolve())
    output = output.expanduser().resolve()
    output.mkdir(parents=True, exist_ok=True)
    created = project.save_tables(output)
    charts = create_charts(project, output / "figures")
    board = OpenCVDashboard(output).create(charts)
    report = create_pdf_report(project, charts, board, output)
    source_zip = create_source_zip(output)
    created.extend(charts.values())
    created.extend([board, report, source_zip])
    return created

def main(arguments: list[str] | None = None) -> int:
    """Run the program and print a short completion message."""
    args = parse_arguments(arguments)
    try:
        files = run_analysis(args.file, args.output)
    except (FileNotFoundError, PermissionError, ValueError, OSError) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1
    print(f"Analysis complete. {len(files)} files saved in:")
    print(args.output.expanduser().resolve())
    print("Open CAP776_Major_Project_Report.pdf for the report.")
    return 0
if __name__ == "__main__":
    raise SystemExit(main())
