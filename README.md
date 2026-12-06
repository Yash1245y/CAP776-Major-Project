# CAP776 Major Project - My Data, My Story: Season 2

This repository contains the Python analysis, source workbook, generated charts, and final report for the CAP776 major project. The report follows the supplied sample-report layout and lists student roll number 41.

## Contents

- `src/major_project.py` - data validation, index calculations, charts, and report generation
- `src/build_sample_format_report.py` - helper for producing the report in the supplied sample format
- `data/12620127.xlsx` - input activity workbook
- `reports/CAP776_Major_Project_Report.docx` - final editable report
- `output/` - analysis summary and generated charts
- `requirements.txt` - Python dependencies

## Setup and run

Use Python 3.10 or newer. Install dependencies:

```powershell
python -m pip install -r requirements.txt
```

Run the analysis:

```powershell
python src/major_project.py --file data/12620127.xlsx --output-dir output
```

The sample-format helper requires the original sample report template and can be run with the generated summary and figures:

```powershell
python src/build_sample_format_report.py --template PATH_TO_SAMPLE_REPORT.docx --workbook data/12620127.xlsx --summary output/analysis_summary.json --figures output/figures --output reports/CAP776_Major_Project_Report.docx
```

## Notes

The project reports descriptive results for the recorded period. Correlations and scenario estimates are not causal claims or forecasts.
