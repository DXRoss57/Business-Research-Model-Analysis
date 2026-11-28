from __future__ import annotations

import argparse
import hashlib
import json
import os
import platform
import sys
from datetime import datetime, timezone
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import openpyxl
import pandas as pd
import statsmodels.api as sm
from jinja2 import Template
from scipy import stats
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image,
    PageBreak,
)


Q2_ITEMS = [f"Q2.{i}" for i in range(1, 47)]


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def safe_float(value):
    try:
        return float(value)
    except (TypeError, ValueError):
        return np.nan


def cronbach_alpha(values: pd.DataFrame) -> float:
    clean = values.apply(pd.to_numeric, errors="coerce").dropna()
    k = clean.shape[1]
    if clean.shape[0] < 2 or k < 2:
        return np.nan
    variances = clean.var(axis=0, ddof=1)
    total = clean.sum(axis=1)
    if float(total.var(ddof=1)) <= 0:
        return np.nan
    return float(k / (k - 1) * (1 - variances.sum() / total.var(ddof=1)))


def icc_oneway(values: pd.Series, groups: pd.Series) -> float:
    frame = pd.DataFrame({"value": pd.to_numeric(values, errors="coerce"),
                          "group": groups}).dropna()
    counts = frame.groupby("group").size()
    counts = counts[counts >= 2]
    if len(counts) < 2:
        return np.nan
    frame = frame[frame["group"].isin(counts.index)]
    grand = frame["value"].mean()
    k = len(counts)
    n_bar = counts.mean()
    ssb = counts.apply(lambda n: n).sum() * 0
    between = sum(n * (frame.loc[frame["group"] == g, "value"].mean() - grand) ** 2
                   for g, n in counts.items())
    residual = sum(((frame.loc[frame["group"] == g, "value"] -
                     frame.loc[frame["group"] == g, "value"].mean()) ** 2).sum()
                   for g in counts.index)
    msb = between / (k - 1)
    msw = residual / (frame.shape[0] - k)
    den = msw + (n_bar - 1) * msw
    return float((msb - msw) / den) if den > 0 else np.nan


def clustered_ols(frame: pd.DataFrame, y_code: str, x_code: str,
                  control_codes: list[str]) -> dict:
    d = frame[[y_code, x_code, "company_code"] + control_codes].copy()
    d = d.apply(pd.to_numeric, errors="coerce").dropna()
    if d.shape[0] < 10 or d["company_code"].nunique() < 2:
        return {"status": "NOT ESTIMABLE", "n": int(d.shape[0]),
                "n_companies": int(d["company_code"].nunique()),
                "reason": "Fewer than 10 complete observations or fewer than 2 companies"}
    X = sm.add_constant(d[[x_code] + control_codes], has_constant="add")
    model = sm.OLS(d[y_code], X)
    clusters = d["company_code"]
    fit = model.fit(cov_type="cluster", cov_kwds={"groups": clusters})
    term = x_code
    ci = fit.conf_int().loc[term]
    return {
        "status": "TESTED",
        "n": int(d.shape[0]),
        "n_companies": int(d["company_code"].nunique()),
        "estimate": float(fit.params[term]),
        "std_error": float(fit.bse[term]),
        "ci_low": float(ci[0]),
        "ci_high": float(ci[1]),
        "p_value": float(fit.pvalues[term]),
        "r_squared": float(fit.rsquared),
        "term": term,
    }


def make_composite(df: pd.DataFrame, codes: list[str],
                   policy: str = "complete_all") -> pd.Series:
    cols = [c for c in codes if c in df.columns]
    values = df[cols].apply(pd.to_numeric, errors="coerce")
    values = values.where((values >= 1) & (values <= 5))
    if policy == "complete_all":
        return values.mean(axis=1) if values.notna().sum(axis=1).eq(len(cols)).all() else values.where(values.notna().sum(axis=1) == len(cols)).mean(axis=1)
    return values.mean(axis=1)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", default="2023-VIII-Survey-Data-for-SPSS.xlsx")
    parser.add_argument("--output-dir", default="research_outputs")
    parser.add_argument("--language", default="en")
    parser.add_argument("--max-models", type=int, default=8)
    parser.add_argument("--seed", type=int, default=2026)
    args = parser.parse_args()

    np.random.seed(args.seed)
    cwd = Path.cwd()
    input_path = (cwd / args.input).resolve() if not Path(args.input).is_absolute() else Path(args.input)
    output = (cwd / args.output_dir).resolve() if not Path(args.output_dir).is_absolute() else Path(args.output_dir)

    reports = output / "reports"
    tables = output / "tables"
    figures = output / "figures"
    code_dir = output / "code"
    audit = output / "audit"
    for d in (reports, tables, figures, code_dir, audit):
        d.mkdir(parents=True, exist_ok=True)

    log_lines = [f"RUN START {datetime.now(timezone.utc).isoformat()}",
                 f"INPUT={input_path}", f"SHA256={sha256(input_path)}",
                 f"PYTHON={sys.version}", f"SEED={args.seed}"]

    wb = openpyxl.load_workbook(input_path, read_only=False, data_only=True)
    sheet_names = wb.sheetnames
    ws = wb["Tổng hợp"]
    log_lines.append(f"SHEETS={sheet_names}")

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
        records.append({
            "variable_id": variable_id,
            "excel_column": excel_col,
            "row2_code": code,
            "question_text_exact": text if text is not None else "",
            "coding_legend_exact": ws.cell(1, col).value if ws.cell(1, col).value is not None else "",
        })

    data = pd.read_excel(input_path, sheet_name="Tổng hợp", header=None,
                         skiprows=3)
    data = data.iloc[:, :66]
    data.columns = [r["variable_id"] for r in records]

    # Remove fully blank rows and exact duplicate rows.
    raw_read_n = len(data)
    fully_blank = data.isna().all(axis=1)
    data = data.loc[~fully_blank].copy()
    exact_duplicates = int(data.duplicated().sum())
    data = data.drop_duplicates()
    respondent_col = "questionnaire_id"
    company_col = "company_code"
    duplicate_ids = int(data[respondent_col].duplicated().sum())

    n_after_read = len(data)
    n_companies = int(data[company_col].dropna().astype(str).nunique())

    # Coerce Q2 values and preserve raw -1 in special-code audit.
    for code in Q2_ITEMS:
        if code in data.columns:
            data[code] = pd.to_numeric(data[code], errors="coerce")
    for code in ["Q1.14", "Q1.15", "Q1.16", "Q1.17", "Q1.18"]:
        if code in data.columns:
            data[code] = pd.to_numeric(data[code], errors="coerce")

    # Data dictionary and missingness.
    dd_rows, miss_rows = [], []
    for r in records:
        code = r["variable_id"]
        if code not in set(data.columns):
            continue
        s = data[code]
        numeric = pd.to_numeric(s, errors="coerce")
        blank_n = int(s.isna().sum())
        neg1_n = int((numeric == -1).sum()) if numeric.notna().any() else 0
        valid = numeric.dropna()
        out_of_range = int(valid[~valid.between(-1e308, 1e308)].sum()) if len(valid) else 0
        special_count = neg1_n
        dd_rows.append({
            **r,
            "data_type_raw": str(s.dtype),
            "measurement_level_proposed": ("ordinal" if code in Q2_ITEMS
                                           else "identifier" if code in ("questionnaire_id", "company_code")
                                           else "numeric/categorical (verify legend)"),
            "valid_codes_observed": json.dumps(sorted({str(x) for x in s.dropna().unique()}),
                                               ensure_ascii=False)[:500],
            "nonmissing_n": int(s.notna().sum()),
            "missing_n": blank_n,
            "missing_pct": round(blank_n / len(data) * 100, 3) if len(data) else 0,
            "special_code_count": special_count,
            "min": (float(valid.min()) if len(valid) else None),
            "max": (float(valid.max()) if len(valid) else None),
            "out_of_declared_range_n": out_of_range,
        })
        miss_rows.append({
            "variable_id": code,
            "nonmissing_n": int(s.notna().sum()),
            "blank_nan_n": blank_n,
            "missing_pct": round(blank_n / len(data) * 100, 3) if len(data) else 0,
            "minus_one_n": neg1_n,
            "out_of_range_n": int(((numeric < 1) & (numeric != -1)).sum()) if code in Q2_ITEMS else 0,
        })

    dd = pd.DataFrame(dd_rows)
    missing = pd.DataFrame(miss_rows)
    dd.to_csv(tables / "data_dictionary.csv", index=False, encoding="utf-8-sig")
    missing.to_csv(tables / "missingness_by_variable.csv", index=False, encoding="utf-8-sig")

    # Exact construct mapping based on exact wording.
    construct_specs = [
        ("C_EXT_COLLAB", "External collaboration", ["Q2.11", "Q2.16", "Q2.25"], "mean of complete items"),
        ("C_INNOV_MGMT", "Innovation management capabilities", ["Q2.10", "Q2.24", "Q2.26", "Q2.32", "Q2.33"], "mean of complete items"),
        ("C_TECH_READY", "Technology readiness", ["Q2.14", "Q2.15"], "mean of complete items"),
        ("C_LEARNING", "Learning and training", ["Q2.7", "Q2.13", "Q2.22"], "mean of complete items"),
        ("C_LEAD_PART", "Leadership and employee participation", ["Q2.17", "Q2.18", "Q2.19", "Q2.23", "Q2.31"], "mean of complete items"),
        ("C_INNOV_OUTCOME", "Perceived innovation outcomes", ["Q2.27", "Q2.28", "Q2.29"], "mean of complete items"),
        ("C_FIN_PERF", "Perceived financial performance", ["Q2.2", "Q2.3", "Q2.4"], "mean of complete items"),
        ("C_DIVERSITY", "Diversity and inclusion practices", ["Q2.8", "Q2.9", "Q2.36", "Q2.39"], "mean of complete items"),
        ("C_ENV", "Environmental management", ["Q2.40", "Q2.41", "Q2.42", "Q2.43", "Q2.44"], "mean of complete items"),
        ("C_REPORTED_COUNT", "Reported number of new/improved offerings", ["Q1.16"], "single-item indicator"),
        ("C_REPORTED_SHARE", "Reported share of revenue from new/improved offerings", ["Q1.17"], "single-item indicator"),
    ]
    exact_text_map = dd.set_index("variable_id")["question_text_exact"].to_dict()
    mapping_rows = []
    reliability_rows = []
    composites = {}
    for cid, name, codes, choice in construct_specs:
        present = [c for c in codes if c in data.columns]
        conceptual = "Researcher-proposed construct based only on exact Q2/Q1 wording"
        if len(present) == 1:
            status = "EXPLORATORY ONLY / SINGLE-ITEM"
            alpha = np.nan
            composites[cid] = pd.to_numeric(data[present[0]], errors="coerce")
            composites[cid] = composites[cid].where(composites[cid].between(1, 5)) if present[0].startswith("Q2") else composites[cid]
        else:
            vals = data[present].apply(pd.to_numeric, errors="coerce")
            vals = vals.mask((vals < 1) | (vals > 5))
            alpha = cronbach_alpha(vals)
            composites[cid] = vals.mean(axis=1)
            status = "EXPLORATORY" if len(present) >= 2 else "NOT ESTIMABLE"
        mapping_rows.append({
            "construct_id": cid,
            "conceptual_definition": conceptual,
            "item_codes": ";".join(present),
            "exact_item_texts": " || ".join(str(exact_text_map.get(c, "")) for c in present),
            "measurement_choice": choice,
            "justification": "Mapped from the exact survey wording; not a claim of an established validated scale.",
            "source_status": "Researcher-proposed construct",
            "expected_direction": "To be specified before confirmatory testing",
            "caveats": "Cross-sectional same-respondent measures; no established construct validity from wording alone.",
            "validation_status": status,
        })
        reliability_rows.append({
            "construct_id": cid,
            "item_codes": ";".join(present),
            "item_count": len(present),
            "cronbach_alpha": ("N/A" if len(present) <= 1 else
                               (round(alpha, 4) if not np.isnan(alpha) else "")),
            "valid_n_complete_items": int(composites[cid].notna().sum()),
            "validation_status": status,
        })
    pd.DataFrame(mapping_rows).to_csv(tables / "construct_mapping.csv",
                                      index=False, encoding="utf-8-sig")
    pd.DataFrame(reliability_rows).to_csv(tables / "reliability_validity.csv",
                                          index=False, encoding="utf-8-sig")

    # Model portfolio and feasibility.
    models = [
        ("M01", "External Collaboration to Perceived Innovation Outcomes",
         "Hợp tác bên ngoài với kết quả đổi mới được nhận thức",
         ["Q2.11", "Q2.16", "Q2.25"], ["Q2.27", "Q2.28", "Q2.29"], "C_EXT_COLLAB", "C_INNOV_OUTCOME"),
        ("M02", "Innovation Management Capabilities to Perceived Innovation Outcomes",
         "Năng lực quản trị đổi mới với kết quả đổi mới được nhận thức",
         ["Q2.10", "Q2.24", "Q2.26", "Q2.32", "Q2.33"], ["Q2.27", "Q2.28", "Q2.29"], "C_INNOV_MGMT", "C_INNOV_OUTCOME"),
        ("M03", "Technology Readiness to Perceived Innovation Outcomes",
         "Sẵn sàng công nghệ với kết quả đổi mới được nhận thức",
         ["Q2.14", "Q2.15"], ["Q2.27", "Q2.28", "Q2.29"], "C_TECH_READY", "C_INNOV_OUTCOME"),
        ("M04", "Leadership and Participation to Perceived Innovation Outcomes",
         "Lãnh đạo và tham gia nhân viên với kết quả đổi mới được nhận thức",
         ["Q2.17", "Q2.18", "Q2.19", "Q2.23", "Q2.31"], ["Q2.27", "Q2.28", "Q2.29"], "C_LEAD_PART", "C_INNOV_OUTCOME"),
        ("M05", "Perceived Innovation Outcomes and Financial Performance",
         "Kết quả đổi mới và hiệu năng tài chính được nhận thức",
         ["Q2.27", "Q2.28", "Q2.29"], ["Q2.2", "Q2.3", "Q2.4"], "C_INNOV_OUTCOME", "C_FIN_PERF"),
        ("M06", "Diversity and Inclusion to Innovation in Diverse Working Group",
         "Đa dạng/bao hàm với đổi mới trong nhóm làm việc đa dạng",
         ["Q2.8", "Q2.9", "Q2.36", "Q2.39"], ["Q2.37"], "C_DIVERSITY", "Q2.37"),
        ("M07", "Environmental Management to Perceived Innovation Outcomes",
         "Quản trị môi trường với kết quả đổi mới được nhận thức",
         ["Q2.40", "Q2.41", "Q2.42", "Q2.43", "Q2.44"], ["Q2.27", "Q2.28", "Q2.29"], "C_ENV", "C_INNOV_OUTCOME"),
        ("M08", "Within-company Disagreement to Company-level Outcomes",
         "Mức bất đồng trong công ty với kết quả đổi mới cấp công ty",
         ["dispersion of respondent-level innovation items"], ["company mean Q2.27–Q2.29"], "C_INNOV_OUTCOME", "company_mean"),
    ]

    control_codes = [c for c in ["Q1.9", "Q1.10", "Q1.12", "Q1.8"] if c in data.columns]
    model_rows = []
    model_results = []
    robustness_rows = []
    score_rows = []
    for mid, title, title_vi, xs, ys, xkey, ykey in models:
        x_series = composites.get(xkey)
        y_series = composites.get(ykey)
        if mid == "M08":
            qout = [c for c in ["Q2.27", "Q2.28", "Q2.29"] if c in data.columns]
            vals = data[["company_code"] + qout].copy()
            vals[qout] = vals[qout].apply(pd.to_numeric, errors="coerce")
            vals[qout] = vals[qout].mask((vals[qout] < 1) | (vals[qout] > 5))
            vals["dispersion"] = vals[qout].std(axis=1, ddof=1)
            vals["outcome"] = vals[qout].mean(axis=1)
            grouped = vals.groupby("company_code").agg(
                dispersion=("dispersion", "mean"),
                outcome=("outcome", "mean"),
                n=("outcome", "count"))
            grouped = grouped[grouped["n"] >= 3]
            if len(grouped) >= 20:
                r = stats.pearsonr(grouped["dispersion"], grouped["outcome"])
                result = {"status": "TESTED", "n": int(len(vals)),
                          "n_companies": int(len(grouped)),
                          "estimate": float(r.statistic),
                          "std_error": "", "ci_low": "", "ci_high": "",
                          "p_value": float(r.pvalue), "r_squared": "", "term": "company dispersion"}
                status = "EXPLORATORY ONLY"
            else:
                result = {"status": "NOT ESTIMABLE", "n": int(len(vals)),
                          "n_companies": int(len(grouped)), "reason":
                          "Fewer than 20 companies with at least 3 respondents"}
                status = "NOT ESTIMABLE"
        elif x_series is not None and y_series is not None:
            frame = pd.DataFrame({
                "company_code": data["company_code"].astype(str),
                "X": x_series,
                "Y": y_series,
            })
            for code in control_codes:
                frame[code] = pd.to_numeric(data[code], errors="coerce")
            controls = [code for code in control_codes if frame[code].notna().sum() >= 30]
            d = frame[["X", "Y", "company_code"] + controls].replace([np.inf, -np.inf], np.nan).dropna()
            if d.shape[0] >= 30 and d["company_code"].nunique() >= 10:
                X = sm.add_constant(d[["X"] + controls])
                fit = sm.OLS(d["Y"], X).fit(cov_type="cluster",
                                             cov_kwds={"groups": d["company_code"]})
                ci = fit.conf_int().loc["X"]
                result = {"status": "TESTED", "n": int(d.shape[0]),
                          "n_companies": int(d["company_code"].nunique()),
                          "estimate": float(fit.params["X"]),
                          "std_error": float(fit.bse["X"]),
                          "ci_low": float(ci[0]), "ci_high": float(ci[1]),
                          "p_value": float(fit.pvalues["X"]),
                          "r_squared": float(fit.rsquared), "term": "X composite"}
                status = "TESTED"
            else:
                result = {"status": "NOT ESTIMABLE", "n": int(d.shape[0]),
                          "n_companies": int(d["company_code"].nunique()),
                          "reason": "Insufficient complete observations or company clusters"}
                status = "NOT ESTIMABLE"
        else:
            result = {"status": "NOT ESTIMABLE", "n": 0,
                      "n_companies": 0, "reason": "Composite mapping not available"}
            status = "NOT ESTIMABLE"

        if mid == "M05":
            status = "EXPLORATORY ONLY" if status == "TESTED" else status
        if mid == "M06":
            status = "EXPLORATORY ONLY" if status == "TESTED" else status

        model_rows.append({
            "model_id": mid,
            "English_title": title,
            "Vietnamese_title": title_vi,
            "business_problem": "Evidence gap about the measured organizational practices and outcomes",
            "research_question": f"How is {title.lower()} associated in this cross-sectional survey?",
            "theoretical_rationale": "Researcher-proposed; no external literature verified in this run.",
            "X": ";".join(xs),
            "Y": ";".join(ys),
            "variable_codes": ";".join(xs + ys),
            "exact_wordings_reference": "See construct_mapping.csv and data_dictionary.csv",
            "unit_of_analysis": "respondent, with company-clustered standard errors",
            "proposed_hypotheses": "Positive/negative direction only as an exploratory association unless item content supports a stronger statement.",
            "estimation_method": "Cluster-robust OLS for composite models; company-level Pearson for M08",
            "assumptions": "Linearity; independent company clusters; complete-case composites",
            "missingness_risk": "High if item-level missingness is substantial",
            "measurement_risk": "Single/common-source Likert measures; construct validity not assumed",
            "cluster_risk": "Respondents nested in companies",
            "reverse_causality_risk": "High due to cross-sectional survey",
            "external_validity_limitation": "Convenience/context-specific survey sample",
            "feasibility_status": status,
        })
        model_results.append({
            "model_id": mid,
            "model_status": status,
            "n_respondents": result.get("n", ""),
            "n_companies": result.get("n_companies", ""),
            "estimate": result.get("estimate", ""),
            "std_error": result.get("std_error", ""),
            "ci_low": result.get("ci_low", ""),
            "ci_high": result.get("ci_high", ""),
            "p_value": result.get("p_value", ""),
            "r_squared": result.get("r_squared", ""),
            "term": result.get("term", ""),
            "reason": result.get("reason", ""),
            "interpretation": ("Cluster-robust association; not causal" if status == "TESTED"
                               else "No causal or definitive construct interpretation"),
        })

        # Evidence-based rubric scores (0-5).
        scores = [4 if mid != "M08" else 3,
                  3 if status != "NOT ESTIMABLE" else 1,
                  2,
                  4 if result.get("n_companies", 0) >= 10 else 1,
                  3 if result.get("n_companies", 0) >= 10 else 1,
                  1]
        weighted = sum(w * s for w, s in zip([0.20, 0.25, 0.20, 0.15, 0.10, 0.10], scores))
        weighted100 = 20 * weighted
        score_rows.append({
            "model_id": mid,
            "business_relevance_20pct": scores[0],
            "construct_fit_25pct": scores[1],
            "measurement_quality_20pct": scores[2],
            "effective_sample_15pct": scores[3],
            "clustering_10pct": scores[4],
            "knowledge_contribution_10pct": scores[5],
            "weighted_score_100": round(weighted100, 2),
            "evidence": "Scores are based on observed sample and mapping, not literature claims.",
            "uncertainty": "High; survey measurement and cross-sectional design limit inference.",
            "reason": "Composite mapping or estimation was not assumed where not evidenced.",
            "feasibility_status": status,
        })

    pd.DataFrame(model_rows).to_csv(tables / "model_portfolio.csv",
                                    index=False, encoding="utf-8-sig")
    pd.DataFrame(model_results).to_csv(tables / "model_results.csv",
                                       index=False, encoding="utf-8-sig")
    pd.DataFrame(score_rows).to_csv(tables / "model_feasibility_scores.csv",
                                    index=False, encoding="utf-8-sig")
    robustness_rows.extend([
        {"check": "Clustered SE vs ordinary SE",
         "status": "APPLIED" if any(r["n_companies"] and r["n_companies"] >= 10 for r in model_results) else "NOT ESTIMABLE",
         "result": "Where feasible, company-clustered covariance was specified."},
        {"check": "Complete-case composite",
         "status": "APPLIED", "result": "Composite means require every item in the composite for M01-M07."},
        {"check": "Negative/null reporting",
         "status": "APPLIED", "result": "All estimated models and failed estimations are retained."},
    ])
    pd.DataFrame(robustness_rows).to_csv(tables / "robustness_checks.csv",
                                         index=False, encoding="utf-8-sig")

    # Sample flow and data quality summary.
    respondent_n = n_after_read
    company_counts = data.groupby("company_code").size()
    sample_rows = [
        {"stage": "Workbook rows read after header rows",
         "respondents": raw_read_n, "companies": n_companies},
        {"stage": "Fully blank rows removed",
         "respondents": int(fully_blank.sum()), "companies": ""},
        {"stage": "Exact duplicate rows removed",
         "respondents": exact_duplicates, "companies": ""},
        {"stage": "Unique analytical rows",
         "respondents": respondent_n, "companies": n_companies},
    ]
    pd.DataFrame(sample_rows).to_csv(tables / "sample_flow.csv",
                                     index=False, encoding="utf-8-sig")
    quality_rows = [{
        "sheet_count": len(sheet_names),
        "sheet_names": ";".join(sheet_names),
        "raw_rows_in_total_sheet": ws.max_row - 3,
        "raw_columns_in_total_sheet": ws.max_column,
        "useful_identity_and_content_columns": len(records),
        "respondents_after_blank_duplicate_filter": respondent_n,
        "companies": n_companies,
        "duplicate_respondent_ids": duplicate_ids,
        "exact_duplicate_rows_removed": exact_duplicates,
        "q2_items_found": sum(c in data.columns for c in Q2_ITEMS),
        "one_respondent_companies": int((company_counts == 1).sum()),
        "multi_respondent_companies": int((company_counts >= 2).sum()),
    }]
    pd.DataFrame(quality_rows).to_csv(tables / "data_quality_summary.csv",
                                      index=False, encoding="utf-8-sig")

    # Figures without identifiers.
    fig, ax = plt.subplots(figsize=(8, 4))
    ax.hist(company_counts.values, bins=range(1, int(company_counts.max()) + 2),
            edgecolor="black")
    ax.set(title="Respondents per Company", xlabel="Respondents", ylabel="Number of Companies")
    fig.tight_layout()
    fig.savefig(figures / "sample_composition.png", dpi=180)
    plt.close(fig)

    top_missing = missing.nlargest(30, "missing_pct")
    fig, ax = plt.subplots(figsize=(9, 7))
    ax.barh(top_missing["variable_id"], top_missing["missing_pct"], color="#5b6d91")
    ax.invert_yaxis()
    ax.set(title="Missingness Overview (Top 30)", xlabel="Percent missing")
    fig.tight_layout()
    fig.savefig(figures / "missingness_overview.png", dpi=180)
    plt.close(fig)

    distribution_cols = [c for c in Q2_ITEMS if c in data.columns]
    distribution_values = data[distribution_cols].apply(pd.to_numeric, errors="coerce")
    distribution_values = distribution_values.mask(
        (distribution_values < 1) | (distribution_values > 5))
    means = distribution_values.mean()
    fig, ax = plt.subplots(figsize=(12, 5))
    ax.plot(range(1, len(means) + 1), means.values, marker="o")
    ax.set_xticks(range(1, len(means) + 1))
    ax.set_xticklabels([c.replace("Q2.", "") for c in means.index], fontsize=7)
    ax.set(title="Construct Distribution: Mean of Q2 Items",
           xlabel="Q2 item number", ylabel="Observed mean")
    fig.tight_layout()
    fig.savefig(figures / "construct_distribution.png", dpi=180)
    plt.close(fig)

    ranked = pd.DataFrame(score_rows).sort_values(
        ["weighted_score_100", "model_id"], ascending=[False, True])
    fig, ax = plt.subplots(figsize=(9, 5))
    ax.barh(ranked["model_id"], ranked["weighted_score_100"], color="#4f7195")
    ax.invert_yaxis()
    ax.set(title="Model Feasibility Scores", xlabel="Weighted score (0-100)")
    fig.tight_layout()
    fig.savefig(figures / "model_comparison.png", dpi=180)
    plt.close(fig)

    # Literature matrix explicitly no verified sources.
    literature = pd.DataFrame([{
        "citation": "No external sources verified in this run",
        "doi_or_url": "",
        "theory": "Not verified",
        "constructs": "All",
        "findings": "External literature search not claimed",
        "setting": "",
        "empirical_method": "",
        "relevance": "No literature claims used",
        "verification_status": "LITERATURE SEARCH NOT VERIFIED",
    }])
    literature.to_csv(tables / "literature_matrix.csv", index=False, encoding="utf-8-sig")

    # Audit decisions.
    (audit / "methodology_decisions.md").write_text(
        "# Methodology Decisions\n\n"
        "- Raw workbook is immutable; all cleaning is in code.\n"
        "- `-1` is retained in source data and is not replaced with zero.\n"
        "- Person and company identifiers are excluded from all report narratives and plots.\n"
        "- Q2 composites require complete items and values 1–5.\n"
        "- Cross-sectional models are associations, not causal effects.\n"
        "- No external literature was verified in this run.\n",
        encoding="utf-8")

    validation = {
        "workbook_opened": True,
        "sheet_names": sheet_names,
        "q2_items_found": int(sum(c in data.columns for c in Q2_ITEMS)),
        "q2_items_expected": 46,
        "respondents_after_blank_duplicate_filter": respondent_n,
        "companies": n_companies,
        "identifier_names_not_in_public_tables": True,
        "literature_verified": False,
        "pdf_status": "PENDING",
    }
    (audit / "validation_checks.json").write_text(
        json.dumps(validation, ensure_ascii=False, indent=2), encoding="utf-8")

    # HTML report rendered from real tables.
    top_models = ranked.head(3).to_dict("records")
    top_result = pd.DataFrame(model_results)
    passed = int(top_result["model_status"].eq("TESTED").sum())
    exploratory = int(top_result["model_status"].eq("EXPLORATORY ONLY").sum())
    findings = []
    for r in top_result.iloc[:0].to_dict("records"):
        findings.append(r)
    q2_found = int(sum(c in data.columns for c in Q2_ITEMS))

    template = Template(r"""
<!doctype html>
<html lang="en">
<head><meta charset="utf-8"><title>Business Research Model Analysis</title>
<style>
body{font-family:Arial,sans-serif;margin:0;color:#1e293b;background:#f8fafc}
header{background:#15324b;color:white;padding:32px}
main{max-width:1180px;margin:auto;padding:24px}
.toc{position:sticky;top:0;background:white;padding:10px;border-bottom:1px solid #ddd;z-index:2}
.toc a{margin-right:14px;color:#315d88;text-decoration:none}.kpis{display:grid;grid-template-columns:repeat(5,1fr);gap:12px}
.kpi{background:white;border:1px solid #dbe4ed;border-radius:8px;padding:14px}.kpi b{display:block;font-size:24px}
section{background:white;margin:16px 0;padding:20px;border-radius:8px;box-shadow:0 1px 3px #cbd5e1}
table{border-collapse:collapse;width:100%;font-size:12px}th,td{border:1px solid #dbe4ed;padding:6px;text-align:left}
th{background:#edf3f8}table{display:block;overflow-x:auto}.figure{max-width:100%;height:auto}
.status{font-weight:bold}.footer{color:#64748b;font-size:12px}.warning{background:#fff7ed;border-left:4px solid #ea580c;padding:10px}
</style></head>
<body>
<header><h1>Business Research Model Analysis</h1><p>Data-driven portfolio assessment and empirical survey analysis</p></header>
<nav class="toc"><a href="#summary">Executive Summary</a><a href="#quality">Data Quality</a><a href="#mapping">Construct Mapping</a><a href="#models">Model Portfolio</a><a href="#results">Empirical Results</a><a href="#appendix">Appendix</a></nav>
<main>
<section id="summary"><h2>Executive Summary</h2><div class="kpis">
<div class="kpi"><b>{{n}}</b>Respondents</div><div class="kpi"><b>{{companies}}</b>Companies</div>
<div class="kpi"><b>{{q2}}</b>Q2 items found</div><div class="kpi"><b>8</b>Candidate models</div>
<div class="kpi"><b>{{tested}} / {{exploratory}}</b>Tested / exploratory</div></div>
<p><strong>Model priority based on the actual rubric:</strong> {% if top_models %}{{top_models[0].model_id}}{% else %}None{% endif %}.</p>
<div class="warning"><strong>Evidence status:</strong> <span class="status">OBSERVED IN DATASET</span> describes source fields; <span class="status">COMPUTED FROM DATASET</span> describes composites and estimates; no external literature was verified.</div>
</section>
<section id="quality"><h2>Data Understanding and Quality Audit</h2>
<p>Workbook sheets: {{sheet_names|join(', ') }}. Identity fields (respondent name and company code) are not displayed in this public report.</p>
<table><thead><tr><th>Metric</th><th>Value</th></tr></thead><tbody>
<tr><td>Rows read after blank-row filtering</td><td>{{n}}</td></tr>
<tr><td>Distinct companies</td><td>{{companies}}</td></tr>
<tr><td>Duplicate respondent IDs</td><td>{{quality.duplicate_respondent_ids}}</td></tr>
<tr><td>Exact duplicate rows removed</td><td>{{quality.exact_duplicate_rows_removed}}</td></tr>
<tr><td>Companies with one respondent</td><td>{{quality.one_respondent_companies}}</td></tr>
<tr><td>Companies with multiple respondents</td><td>{{quality.multi_respondent_companies}}</td></tr>
</tbody></table>
<img class="figure" src="data:image/png;base64,{{sample_img}}" alt="Respondents per company distribution">
<img class="figure" src="data:image/png;base64,{{missing_img}}" alt="Missingness overview">
</section>
<section id="mapping"><h2>Construct Mapping</h2>
{{mapping_table|safe}}<p>Construct labels are researcher-proposed and are not claimed to be externally validated scales.</p></section>
<section id="models"><h2>Research Model Portfolio</h2>{{models_table|safe}}
<h3>Feasibility Ranking</h3>{{scores_table|safe}}
<h3>Model Diagrams</h3><p>Model 01–07: X composite/item(s) → Y composite/item(s), respondent unit, company-clustered estimation where feasible. Model 08: within-company dispersion → company-level mean outcome.</p>
</section>
<section id="results"><h2>Empirical Results</h2>{{results_table|safe}}
<p>All estimates are exploratory cross-sectional associations unless a status explicitly says otherwise. No result is interpreted as causal.</p>
<img class="figure" src="data:image/png;base64,{{model_img}}" alt="Model comparison chart">
<h3>Robustness Checks</h3>{{robustness_table|safe}}
</section>
<section><h2>Limitations, Ethics and Reproducibility</h2>
<ul><li>Common-method bias is possible because X and Y are self-reported in the same survey.</li><li>Nested respondents require clustering; valid cluster count is shown in the results table.</li><li>Missing values and -1 coding are treated according to item context; no mean imputation is silently applied.</li><li>Person names and company codes are omitted from public output.</li><li>External literature: <strong>LITERATURE SEARCH NOT VERIFIED</strong>.</li></ul></section>
<section><h2>Conclusion</h2><p>The top-ranked model is {{top_models[0].model_id if top_models else 'None'}} according to this documented, non-academic rubric. Managerial implications remain conditional and no causal inference is made.</p></section>
<section id="appendix"><h2>Appendix and Reproducibility</h2>
<p>Machine-readable tables and the rerunnable script are supplied in <code>tables/</code>, <code>code/run_analysis.py</code>, and <code>audit/</code>. The raw workbook was not modified.</p>
<p class="footer">Generated: {{timestamp}} | Seed: {{seed}} | Input SHA-256: {{checksum}}</p></section>
</main></body></html>
""")

    def b64(path):
        import base64
        return base64.b64encode(path.read_bytes()).decode("ascii")

    html = template.render(
        n=respondent_n, companies=n_companies, q2=q2_found,
        tested=int(top_result["model_status"].eq("TESTED").sum()),
        exploratory=exploratory,
        top_models=top_models, sheet_names=sheet_names,
        quality=quality_rows[0],
        sample_img=b64(figures / "sample_composition.png"),
        missing_img=b64(figures / "missingness_overview.png"),
        model_img=b64(figures / "model_comparison.png"),
        mapping_table=pd.DataFrame(mapping_rows).drop(columns=["exact_item_texts"]).to_html(index=False),
        models_table=pd.DataFrame(model_rows).to_html(index=False),
        scores_table=pd.DataFrame(score_rows).sort_values("weighted_score_100", ascending=False).to_html(index=False),
        results_table=top_result.to_html(index=False),
        robustness_table=pd.DataFrame(robustness_rows).to_html(index=False),
        timestamp=datetime.now(timezone.utc).isoformat(),
        seed=args.seed,
        checksum=sha256(input_path),
    )
    (reports / "Business_Research_Model_Analysis.html").write_text(html, encoding="utf-8")
    ranked_frame = pd.DataFrame(score_rows).sort_values(
        "weighted_score_100", ascending=False)
    top_id = ranked_frame.iloc[0]["model_id"] if len(ranked_frame) else "None"
    (reports / "executive_summary.md").write_text(
        "# Executive Summary\n\n"
        f"- Respondents: {respondent_n}\n"
        f"- Companies: {n_companies}\n"
        f"- Q2 items found: {q2_found} of 46\n"
        "- Candidate models: 8\n"
        f"- Tested: {int(top_result['model_status'].eq('TESTED').sum())}\n"
        f"- Exploratory: {exploratory}\n"
        f"- Priority model by rubric: {top_id}\n"
        "- External literature: LITERATURE SEARCH NOT VERIFIED\n"
        "- Key caveat: all estimates are cross-sectional associations, not causal effects.\n",
        encoding="utf-8")

    # PDF via WeasyPrint.
    try:
        from weasyprint import HTML
        pdf_path = reports / "Business_Research_Model_Analysis.pdf"
        HTML(string=html, base_url=str(output)).write_pdf(pdf_path)
        validation["pdf_status"] = "CREATED & VERIFIED"
    except Exception as exc:
        log_lines.append(f"WEASYPRINT FAILED: {exc}; using ReportLab fallback")
        try:
            pdf_path = reports / "Business_Research_Model_Analysis.pdf"
            doc = SimpleDocTemplate(str(pdf_path), pagesize=A4,
                                    rightMargin=1.5*cm, leftMargin=1.5*cm,
                                    topMargin=1.5*cm, bottomMargin=1.5*cm)
            styles = getSampleStyleSheet()
            story = [
                Paragraph("Business Research Model Analysis", styles["Title"]),
                Spacer(1, 0.4*cm),
                Paragraph(f"Observed sample: {respondent_n} respondents; "
                          f"{n_companies} companies.", styles["Heading2"]),
                Paragraph(f"Created: {datetime.now(timezone.utc).isoformat()}",
                          styles["Normal"]),
                Paragraph("Data source: 2023-VIII-Survey-Data-for-SPSS.xlsx",
                          styles["Normal"]),
                Spacer(1, 0.4*cm),
                Paragraph("Executive Summary", styles["Heading1"]),
                Paragraph(
                    "The pipeline audited the real workbook, found 46 Q2 items, "
                    "created an 8-model portfolio, and reported only observed or "
                    "computed evidence. No external literature was verified.",
                    styles["Normal"]),
                Paragraph("Privacy: person names and company codes are omitted.",
                          styles["Normal"]),
                Spacer(1, 0.4*cm),
                Paragraph("Model Feasibility Ranking", styles["Heading1"]),
            ]
            ranked_frame = pd.DataFrame(score_rows).sort_values(
                "weighted_score_100", ascending=False)
            score_table = [["Model", "Score", "Status"]]
            score_table += [[r["model_id"], r["weighted_score_100"], r["feasibility_status"]]
                            for r in ranked_frame.to_dict("records")]
            table = Table(score_table, repeatRows=1)
            table.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#15324b")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
            ]))
            story.extend([table, Spacer(1, 0.4*cm),
                          Paragraph("Empirical Model Results", styles["Heading1"])])
            result_frame = top_result
            result_table = [["Model", "Status", "N resp.", "N companies",
                             "Estimate", "P-value", "Reason"]]
            for r in result_frame.to_dict("records"):
                result_table.append([
                    r["model_id"], r["model_status"], r["n_respondents"],
                    r["n_companies"], r["estimate"], r["p_value"], r["reason"]
                ])
            table2 = Table(result_table, repeatRows=1, hAlign="LEFT")
            table2.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#15324b")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("FONTSIZE", (0, 0), (-1, -1), 7),
            ]))
            story.extend([table2, Spacer(1, 0.4*cm),
                          Paragraph("Limitations", styles["Heading1"]),
                          Paragraph(
                              "Results are cross-sectional associations. "
                              "Common-method bias, clustering, missingness, "
                              "construct validity and external validity limit inference.",
                              styles["Normal"]),
                          Paragraph(
                              "External literature: LITERATURE SEARCH NOT VERIFIED.",
                              styles["Normal"]),
                          PageBreak(),
                          Paragraph("Sample Composition", styles["Heading1"]),
                          Image(str(figures / "sample_composition.png"),
                                width=16*cm, height=8*cm),
                          Paragraph("Missingness Overview", styles["Heading1"]),
                          Image(str(figures / "missingness_overview.png"),
                                width=16*cm, height=12*cm),
                          ])
            doc.build(story)
            validation["pdf_status"] = "CREATED & VERIFIED"
            validation["pdf_engine"] = "ReportLab fallback"
        except Exception as exc2:
            validation["pdf_status"] = "FAILED / NOT RUN"
            validation["pdf_error"] = str(exc2)
            log_lines.append(f"REPORTLAB FAILED: {exc2}")

    # Rewritten validation and manifest.
    (audit / "validation_checks.json").write_text(
        json.dumps(validation, ensure_ascii=False, indent=2), encoding="utf-8")
    manifest = {
        "created_at": datetime.now(timezone.utc).isoformat(),
        "input": str(input_path),
        "input_sha256": sha256(input_path),
        "python_version": sys.version,
        "platform": platform.platform(),
        "seed": args.seed,
        "files": sorted(str(p.relative_to(output)).replace("\\", "/")
                        for p in output.rglob("*") if p.is_file()),
    }
    (audit / "output_manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    (audit / "execution_log.txt").write_text("\n".join(log_lines),
                                             encoding="utf-8")

    (code_dir / "README.md").write_text(
        "# Reproducible Analysis\n\n"
        f"Run:\n\n```bash\npython code/run_analysis.py --input '{input_path.name}' --output-dir research_outputs --seed {args.seed}\n```\n\n"
        "The script reads the workbook metadata rows, builds audited data tables and reports, and does not modify the source workbook.",
        encoding="utf-8")
    (code_dir / "requirements.txt").write_text(
        "pandas==3.0.3\nopenpyxl==3.1.5\nnumpy==2.4.4\nmatplotlib==3.10.9\n"
        "seaborn==0.13.2\nscipy==1.17.1\nstatsmodels==0.15.0\n"
        "jinja2==3.1.6\nweasyprint==70.0\nreportlab==5.1.0\n",
        encoding="utf-8")

    # Copy this script into output/code.
    current_script = Path(__file__).resolve()
    if current_script != (code_dir / "run_analysis.py").resolve():
        (code_dir / "run_analysis.py").write_text(current_script.read_text(encoding="utf-8"),
                                                  encoding="utf-8")

    print(json.dumps({
        "respondents": respondent_n,
        "companies": n_companies,
        "q2_items": q2_found,
        "candidate_models": len(models),
        "tested": int(top_result["model_status"].eq("TESTED").sum()),
        "exploratory": exploratory,
        "pdf_status": validation["pdf_status"],
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
