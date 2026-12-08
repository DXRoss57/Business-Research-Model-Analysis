from __future__ import annotations

import hashlib
import json
from pathlib import Path

import openpyxl
import pandas as pd

from config import Q2_ITEMS


def sha256(path: Path) -> str:
    """Compute SHA-256 hex digest of a file."""
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def load_and_audit_workbook(input_path: Path, tables_dir: Path) -> dict:
    """Load the survey workbook, validate structure, and export data audit tables."""
    if not input_path.exists():
        raise FileNotFoundError(f"Input workbook not found: {input_path}")

    wb = openpyxl.load_workbook(input_path, read_only=False, data_only=True)
    sheet_names = wb.sheetnames
    if "Tổng hợp" not in sheet_names:
        raise ValueError(f"Expected sheet 'Tổng hợp' not found. Available sheets: {sheet_names}")

    ws = wb["Tổng hợp"]
    if ws.max_row < 4 or ws.max_column < 66:
        raise ValueError(
            f"Workbook sheet 'Tổng hợp' shape ({ws.max_row}x{ws.max_column}) is smaller than expected (>=4x66)."
        )

    # Metadata mapping: 66 content/identity columns A:BN.
    records = []
    for col in range(1, 67):
        excel_col = openpyxl.utils.get_column_letter(col)
        code = ws.cell(2, col).value
        text = ws.cell(3, col).value
        if col == 1:
            variable_id = "questionnaire_id"
        elif col == 2:
            variable_id = "company_code"
        else:
            variable_id = str(code).strip() if code is not None else None
        if variable_id is None:
            continue
        records.append(
            {
                "variable_id": variable_id,
                "excel_column": excel_col,
                "row2_code": code,
                "question_text_exact": text if text is not None else "",
                "coding_legend_exact": ws.cell(1, col).value if ws.cell(1, col).value is not None else "",
            }
        )

    var_ids = [r["variable_id"] for r in records]
    if len(var_ids) != len(set(var_ids)):
        raise ValueError("Duplicate variable_id detected in row 2 metadata.")

    data = pd.read_excel(input_path, sheet_name="Tổng hợp", header=None, skiprows=3)
    data = data.iloc[:, : len(records)].copy()
    data.columns = var_ids

    # Remove fully blank rows and exact duplicate rows.
    raw_read_n = len(data)
    fully_blank = data.isna().all(axis=1)
    data = data.loc[~fully_blank].copy()
    exact_duplicates = int(data.duplicated().sum())
    data = data.drop_duplicates().copy()

    duplicate_ids = int(data["questionnaire_id"].duplicated().sum())
    n_after_read = len(data)
    n_companies = int(data["company_code"].dropna().astype(str).nunique())

    # Coerce Q2 and numeric Q1 items while preserving -1 for special-code audit.
    for code in Q2_ITEMS + ["Q1.14", "Q1.15", "Q1.16", "Q1.17", "Q1.18"]:
        if code in data.columns:
            data[code] = pd.to_numeric(data[code], errors="coerce")

    dd_rows, miss_rows = [], []
    for r in records:
        code = r["variable_id"]
        s = data[code]
        numeric = pd.to_numeric(s, errors="coerce")
        blank_n = int(s.isna().sum())
        neg1_n = int((numeric == -1).sum()) if numeric.notna().any() else 0
        valid = numeric.dropna()

        if code in Q2_ITEMS:
            out_of_range = int(((valid < 1) | (valid > 5)) .where(valid != -1, False).sum())
        else:
            out_of_range = 0

        dd_rows.append(
            {
                **r,
                "data_type_raw": str(s.dtype),
                "measurement_level_proposed": (
                    "ordinal"
                    if code in Q2_ITEMS
                    else "identifier"
                    if code in ("questionnaire_id", "company_code")
                    else "numeric/categorical (verify legend)"
                ),
                "valid_codes_observed": json.dumps(
                    sorted({str(x) for x in s.dropna().unique()}), ensure_ascii=False
                )[:500],
                "nonmissing_n": int(s.notna().sum()),
                "missing_n": blank_n,
                "missing_pct": round(blank_n / len(data) * 100, 3) if len(data) else 0.0,
                "special_code_count": neg1_n,
                "min": float(valid.min()) if len(valid) else None,
                "max": float(valid.max()) if len(valid) else None,
                "out_of_declared_range_n": out_of_range,
            }
        )
        miss_rows.append(
            {
                "variable_id": code,
                "nonmissing_n": int(s.notna().sum()),
                "blank_nan_n": blank_n,
                "missing_pct": round(blank_n / len(data) * 100, 3) if len(data) else 0.0,
                "minus_one_n": neg1_n,
                "out_of_range_n": out_of_range,
            }
        )

    dd = pd.DataFrame(dd_rows)
    missing = pd.DataFrame(miss_rows)
    dd.to_csv(tables_dir / "data_dictionary.csv", index=False, encoding="utf-8-sig")
    missing.to_csv(tables_dir / "missingness_by_variable.csv", index=False, encoding="utf-8-sig")

    company_counts = data.groupby("company_code").size()
    sample_rows = [
        {"stage": "Workbook rows read after header rows", "respondents": raw_read_n, "companies": n_companies},
        {"stage": "Fully blank rows removed", "respondents": int(fully_blank.sum()), "companies": ""},
        {"stage": "Exact duplicate rows removed", "respondents": exact_duplicates, "companies": ""},
        {"stage": "Unique analytical rows", "respondents": n_after_read, "companies": n_companies},
    ]
    pd.DataFrame(sample_rows).to_csv(tables_dir / "sample_flow.csv", index=False, encoding="utf-8-sig")

    quality_summary = {
        "sheet_count": len(sheet_names),
        "sheet_names": ";".join(sheet_names),
        "raw_rows_in_total_sheet": ws.max_row - 3,
        "raw_columns_in_total_sheet": ws.max_column,
        "useful_identity_and_content_columns": len(records),
        "respondents_after_blank_duplicate_filter": n_after_read,
        "companies": n_companies,
        "duplicate_respondent_ids": duplicate_ids,
        "exact_duplicate_rows_removed": exact_duplicates,
        "q2_items_found": sum(c in data.columns for c in Q2_ITEMS),
        "one_respondent_companies": int((company_counts == 1).sum()),
        "multi_respondent_companies": int((company_counts >= 2).sum()),
    }
    pd.DataFrame([quality_summary]).to_csv(
        tables_dir / "data_quality_summary.csv", index=False, encoding="utf-8-sig"
    )

    return {
        "data": data,
        "dd": dd,
        "missing": missing,
        "sheet_names": sheet_names,
        "company_counts": company_counts,
        "quality_summary": quality_summary,
        "respondent_n": n_after_read,
        "n_companies": n_companies,
        "q2_found": quality_summary["q2_items_found"],
    }
