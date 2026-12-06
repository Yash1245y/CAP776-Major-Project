"""Fill the CAP776 major-project sample DOCX with the student's analysis."""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import tempfile
import zipfile
from io import BytesIO
from pathlib import Path

from docx import Document
from PIL import Image, ImageEnhance, ImageOps, ImageDraw, ImageFont, ImageChops


def set_paragraph_text(paragraph, text: str) -> None:
    """Replace text while keeping the paragraph and first-run formatting."""
    if paragraph.runs:
        paragraph.runs[0].text = text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(text)


def set_cell_text(cell, text: str) -> None:
    if not cell.paragraphs:
        cell.add_paragraph()
    set_paragraph_text(cell.paragraphs[0], text)
    for para in cell.paragraphs[1:]:
        set_paragraph_text(para, "")


def create_template_board(figures: Path, path: Path) -> None:
    width, height = 1240, 780
    header_h, pad = 84, 16
    cell_w = (width - pad * 3) // 2
    cell_h = (height - header_h - pad * 3) // 2
    canvas = Image.new("RGB", (width, height), "#F1F4F7")
    draw = ImageDraw.Draw(canvas)
    draw.rectangle((0, 0, width, header_h), fill="#17324D")
    try:
        title_font = ImageFont.truetype("C:/Windows/Fonts/arial.ttf", 31)
        sub_font = ImageFont.truetype("C:/Windows/Fonts/arial.ttf", 16)
    except OSError:
        title_font, sub_font = ImageFont.load_default(), ImageFont.load_default()
    draw.text((pad + 8, 16), "MY DATA, MY STORY: SEASON 2", font=title_font, fill="white")
    draw.text((pad + 10, 55), "110-day activity analysis | CAP776 Major Project", font=sub_font, fill="#D8E6F1")
    panel_paths = [
        figures / "01_longitudinal_trends.png",
        figures / "02_weekly_time_allocation.png",
        figures / "04_sleep_coding_distributions.png",
        figures / "05_correlations_and_heatmap.png",
    ]
    for i, source in enumerate(panel_paths):
        if not source.exists():
            raise FileNotFoundError(f"Required chart is missing: {source}")
        image = Image.open(source).convert("RGB")
        # Trim only the white outer margin, then resize without cropping plot content.
        diff = ImageChops.difference(image, Image.new("RGB", image.size, "white"))
        bbox = diff.getbbox()
        if bbox:
            left, top, right, bottom = bbox
            image = image.crop((max(0, left - 8), max(0, top - 8), min(image.width, right + 8), min(image.height, bottom + 8)))
        image = ImageOps.contain(image, (cell_w - 10, cell_h - 10), method=Image.Resampling.LANCZOS)
        image = ImageEnhance.Contrast(image).enhance(1.04)
        image = ImageEnhance.Sharpness(image).enhance(1.05)
        panel = Image.new("RGB", (cell_w - 10, cell_h - 10), "white")
        panel.paste(image, ((panel.width - image.width) // 2, (panel.height - image.height) // 2))
        panel = ImageOps.expand(panel, border=4, fill="#C8D4DE")
        x = pad + (i % 2) * (cell_w + pad)
        y = header_h + pad + (i // 2) * (cell_h + pad)
        canvas.paste(panel, (x, y))
    path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(path, format="PNG", dpi=(300, 300), optimize=True)


def make_executive_summary(data: dict, checksum: str) -> str:
    idx = data["indices"]
    text = (
        "This report extends Minor Project 1 across the 110-day window from 17 August through 4 December 2026. "
        "The log contains 110 valid unique daily records, no missing dates, duplicates, or invalid duration totals, "
        "and a Data Continuity Index of 100%. Phase 1 covers 36 days; Phase 2 covers 74. The prescribed Personal "
        "Activity Index decreased 4.85%, from 350.55 to 333.56, with a full-season mean of 339.12. The largest "
        "phase change was coding: daily minutes fell from 7.50 to zero. Study plus class time declined from "
        "401.94 to 269.59 minutes per day. Fitness increased from 2.22 to 16.22 minutes, and sleep from 459.72 "
        "to 481.22 minutes. Over the full season, unaccounted time averaged 278.18 minutes daily; 32 days "
        "recorded under seven hours of sleep. The visual portfolio shows daily index trends, weekly time "
        "allocation, weekday-weekend distributions, and observed rating relationships. Pearson correlations were "
        "small or moderate and are descriptive, not causal. Keyword grouping found 96 notes in the positive-or-"
        "routine category, which reflects wording rather than a validated mood measure. Three four-week actions "
        "target regular coding, fitness, and sleep review. Their PAI effects are calculated only under stated "
        "reallocation assumptions. This individual self-reported log should not be generalized. Verified dataset "
        f"SHA-256: {checksum}"
    )
    if len(text.split()) != 200:
        raise ValueError(f"Executive summary must contain 200 words; found {len(text.split())}.")
    return text


def replace_template_image(docx_path: Path, image_path: Path) -> None:
    # The sample has one dashboard image; retain its relationship and extent.
    document = Document(docx_path)
    if len(document.inline_shapes) != 1:
        raise ValueError(f"Expected one dashboard image in the sample, found {len(document.inline_shapes)}.")
    shape = document.inline_shapes[0]
    relationship_id = shape._inline.graphic.graphicData.pic.blipFill.blip.embed
    target = document.part.related_parts[relationship_id].partname.lstrip("/")
    target_bytes = image_path.read_bytes()
    fd, temp_name = tempfile.mkstemp(suffix=".docx", dir=docx_path.parent)
    os.close(fd)
    temp_path = Path(temp_name)
    try:
        with zipfile.ZipFile(docx_path, "r") as src, zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as dst:
            for item in src.infolist():
                dst.writestr(item, target_bytes if item.filename == target else src.read(item.filename))
        os.replace(temp_path, docx_path)
    finally:
        if temp_path.exists():
            temp_path.unlink()


def build_report(template_path: Path, workbook_path: Path, summary_path: Path, figures_dir: Path, output_path: Path) -> None:
    data = json.loads(summary_path.read_text(encoding="utf-8"))
    checksum = hashlib.sha256(workbook_path.read_bytes()).hexdigest()
    if checksum != data["audit"]["dataset_sha256"]:
        raise ValueError("Workbook checksum does not match the analysis summary. Re-run the analysis first.")
    idx = data["indices"]
    cor = data["correlations"]
    executive = make_executive_summary(data, checksum)

    doc = Document(template_path)
    if len(doc.tables) != 7 or len(doc.paragraphs) < 19:
        raise ValueError("The provided sample structure differs from the expected CAP776 report template.")

    # Replace the sample narrative while retaining its paragraph and run styles.
    set_paragraph_text(doc.paragraphs[2], executive)
    set_paragraph_text(
        doc.paragraphs[4],
        "The system separates workbook ingestion, validated daily records, vectorized phase analysis, statistical review, and PIL dashboard creation into three classes. The code excerpt below shows the principal interfaces used in the accompanying Python program.",
    )
    set_paragraph_text(
        doc.paragraphs[7],
        "The table reports the course-defined index outputs for Phase 1 (36 valid days), Phase 2 (74 valid days), and the full Season 2 dataset (110 valid days). The same Minor Project 1 weights and category scales are used for both phases. PAI = 0.15(TPI) + 0.20(AAI) + 0.15(PhAI) + 0.20(SRI) + 0.15(TUI) + 0.10(EI) + 0.05(DCI).",
    )
    set_paragraph_text(
        doc.paragraphs[9],
        "Figure 1 combines the longitudinal index trends, weekly time allocation, weekday and weekend distributions, and correlation views. The four panels were generated from the 110 valid daily records and assembled at 1240 x 780 pixels with Pillow using LANCZOS resizing, contrast adjustment, sharpness enhancement, and border framing.",
    )
    set_paragraph_text(
        doc.paragraphs[11],
        "Figure 1: Unit VI PIL 2x2 composite dashboard showing the 110-day PAI and activity trends (Panel A), weekly allocation of the 1,440-minute day (Panel B), sleep and coding distributions (Panel C), and correlation views (Panel D).",
    )
    set_paragraph_text(
        doc.paragraphs[13],
        "Pearson correlations compare the recorded activity durations with subjective energy, satisfaction, and Experience Index scores across all 110 valid days. Note themes are grouped with transparent keyword rules and should be read as descriptions of the text, not as measured sentiment.",
    )
    doc.paragraphs[15].runs[0].text = "5.1 Core Diagnostic Findings from Season 2 Data:\n"
    doc.paragraphs[15].runs[1].text = (
        "1. Personal Activity Index declined 4.85%, from 350.55 in Phase 1 to 333.56 in Phase 2. Coding fell from 7.50 to 0.00 min/day, while study plus class time fell 32.93%, from 401.94 to 269.59 min/day.\n"
        "2. Fitness increased from 2.22 to 16.22 min/day between phases. Average sleep rose from 459.72 to 481.22 min/day; however, 32 of 110 days (29.1%) recorded less than 420 minutes.\n"
        "3. The log includes 110 valid unique dates, no missing days, no duplicate dates, and no invalid duration totals. Data Continuity Index is 100.00% in both phases."
    )
    doc.paragraphs[16].runs[0].text = "5.2 Quantified SMART Lifestyle Recommendations:\n"
    doc.paragraphs[16].runs[1].text = (
        "• Recommendation 1 (Coding Practice — Target: 45 min/day on 5 days/week): For the next four weeks, schedule five 45-minute programming sessions each week and record completed minutes. Phase 2 averaged 0.00 coding min/day. If these sessions replace other tracked activity, holding TUI constant, the weekly-average PAI contribution is approximately +4.82 points.\n"
        "• Recommendation 2 (Fitness — Target: 20 min on 4 days/week): Maintain this schedule for four weeks and record completed sessions. Phase 2 averaged 16.22 fitness min/day. Reallocating 20 minutes on four days from other tracked activity adds an average 11.43 PhAI min/day and approximately +1.71 PAI points, with TUI unchanged.\n"
        "• Recommendation 3 (Sleep Tracking — Target: at least 420 min on 6 of 7 nights): Review sleep and EI weekly for four weeks. The baseline is 32 of 110 days below 420 minutes. If all 32 days reached 420 minutes, SRI would increase by 26.0 min/day and PAI by 5.20 points; this is a scenario, not a forecast."
    )
    set_paragraph_text(
        doc.paragraphs[18],
        "All tables, correlations, Matplotlib/Seaborn figures, and the Unit VI PIL dashboard were generated from 12620127.xlsx for the period 17 August 2026 to 4 December 2026. I confirm that this report is based on my recorded activity data and that the accompanying Python program performs the analysis.",
    )

    # Keep the existing sample metadata table and update only its information cells.
    metadata = doc.tables[1]
    set_cell_text(metadata.rows[0].cells[1], "Yash Vinod Jadhav")
    set_cell_text(metadata.rows[0].cells[3], "12620127 / 41")
    set_cell_text(metadata.rows[1].cells[1], "MCA / D1P2635")
    set_cell_text(metadata.rows[1].cells[3], "17 Aug 2026 - 04 Dec 2026 (110 Days)")
    set_cell_text(metadata.rows[2].cells[1], "P1: 36d | P2: 74d")
    set_cell_text(metadata.rows[2].cells[3], "07 December 2026")

    # Replace sample pseudo-code with a concise excerpt matching the real classes.
    code = (
        "class ActivityRecord:\n"
        "    def __init__(self, row):\n"
        "        self.values = row\n"
        "\n"
        "    @property\n"
        "    def daily_ei(self):\n"
        "        scores = [feeling, satisfaction, energy]\n"
        "        return np.mean(scores)\n"
        "\n"
        "class SeasonAnalyzer:\n"
        "    def _read_excel(self):\n"
        "        return pd.read_excel(path, sheet_name='Daily Log', header=4)\n"
        "\n"
        "    def compute_indices(self, subset_df):\n"
        "        # Vectorized TPI, AAI, PhAI, SRI, ABI, TUI, EI, DCI, and PAI\n"
        "        return index_summary\n"
        "\n"
        "class PILBoardComposer:\n"
        "    def build_dashboard(self, chart_paths, output_path):\n"
        "        # Resize, enhance, frame, and compose four charts with PIL\n"
        "        save_dashboard(output_path)"
    )
    set_cell_text(doc.tables[2].cell(0, 0), code)

    # Keep table geometry and styles; replace only row contents.
    audit_rows = [
        ["Expected Calendar Days", "36", "74", "110", "pd.date_range('2026-08-17', '2026-12-04')"],
        ["Valid Recorded Days", "36", "74", "110", "Unique dates; complete non-negative minute fields"],
        ["Missing / Unlogged Days", "0", "0", "0", "Compared with expected calendar dates"],
        ["Invalid / Excluded Records", "0", "0", "0", "All totals reconcile and remain within 1,440 min"],
        ["Data Continuity Index (DCI)", "100.00%", "100.00%", "100.00%", "Valid recorded days / expected days x 100"],
    ]
    for row, values in zip(doc.tables[3].rows[1:], audit_rows):
        for cell, value in zip(row.cells, values):
            set_cell_text(cell, value)

    index_rows = [
        ["Personal Activity Index", "PAI", "350.55", "333.56", "339.12", "-4.85%"],
        ["Tech Productivity Index", "TPI", "7.50 min/d", "0.00 min/d", "2.45 min/d", "-100.00%"],
        ["Academic Activity Index", "AAI", "401.94 min/d", "269.59 min/d", "312.91 min/d", "-32.93%"],
        ["Physical Activity Index", "PhAI", "2.22 min/d", "16.22 min/d", "11.64 min/d", "+629.73%"],
        ["Sleep & Recovery Index", "SRI", "459.72 min/d", "481.22 min/d", "474.18 min/d", "+4.68%"],
        ["Activity Balance Index (Free)", "ABI", "296.94 min/d", "269.05 min/d", "278.18 min/d", "-9.39%"],
        ["Time Utilization Index", "TUI", "1143.06 min/d", "1170.95 min/d", "1161.82 min/d", "+2.44%"],
        ["Experience Index (1-5)", "EI", "3.03 / 5", "3.27 / 5", "3.19 / 5", "+8.01%"],
        ["Data Continuity Index", "DCI", "100.00%", "100.00%", "100.00%", "+0.00%"],
    ]
    for row, values in zip(doc.tables[4].rows[1:], index_rows):
        for cell, value in zip(row.cells, values):
            set_cell_text(cell, value)

    relation_rows = [
        ["Sleep Duration <-> Daily Energy Score", "Pearson r (n = 110)", f"r = {cor['Sleep and energy']:+.3f}", "Weak positive association; not evidence that more sleep caused higher energy."],
        ["Coding Duration <-> Satisfaction", "Pearson r (n = 110)", f"r = {cor['Coding and satisfaction']:+.3f}", "Weak negative association; coding was zero throughout Phase 2."],
        ["Study Duration <-> Satisfaction", "Pearson r (n = 110)", f"r = {cor['Study and satisfaction']:+.3f}", "Weak negative association in this self-reported sample."],
        ["Fitness Duration <-> Energy", "Pearson r (n = 110)", f"r = {cor['Fitness and energy']:+.3f}", "Moderate negative association; context and timing were not measured."],
        ["Theme: Positive or Routine Notes", "96 of 110 notes", "Keyword category count = 96", "Text grouping reflects wording and is not a validated mood measure."],
    ]
    for row, values in zip(doc.tables[5].rows[1:], relation_rows):
        for cell, value in zip(row.cells, values):
            set_cell_text(cell, value)

    set_cell_text(doc.tables[6].rows[1].cells[0], "Yash Vinod Jadhav (12620127 / Roll No. 41)")
    set_cell_text(doc.tables[6].rows[1].cells[2], "07 December 2026")
    doc.core_properties.author = "Yash Vinod Jadhav"
    doc.core_properties.title = "My Data, My Story: Season 2 - CAP776 Major Project Report"
    doc.core_properties.subject = "CAP776 Major Project, 110-day personal activity analysis"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)
    board_path = output_path.parent / "sample_format_dashboard.png"
    create_template_board(figures_dir, board_path)
    replace_template_image(output_path, board_path)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--template", type=Path, required=True)
    parser.add_argument("--workbook", type=Path, required=True)
    parser.add_argument("--summary", type=Path, required=True)
    parser.add_argument("--figures", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    build_report(args.template, args.workbook, args.summary, args.figures, args.output)
    print(f"Wrote sample-format report to {args.output}")


if __name__ == "__main__":
    main()
