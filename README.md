# Business Research Model Analysis

Reproducible Python pipeline for analyzing survey data and generating academic
HTML/PDF reports, tables, figures, and audit documentation.

## Privacy

The raw survey workbook and packaged outputs are not included in this public
repository because they may contain respondent or company identifying fields.
Keep the source workbook locally and do not commit it or its exported copies.

## Requirements

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install -r research_outputs\code\requirements.txt
```

## Run

Place the source workbook in this directory, then run:

```powershell
python code\run_analysis.py --input "2023-VIII-Survey-Data-for-SPSS.xlsx" --output-dir research_outputs --seed 2026
```

## Tests

```powershell
python -m unittest discover -s tests -v
```
