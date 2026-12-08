from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd
from scipy import stats

from config import (
    ALPHA_ACCEPTABLE_THRESHOLD,
    CATEGORICAL_CONTROLS,
    CONSTRUCT_SPECS,
    M08_MIN_COMPANIES,
    M08_MIN_RESPONDENTS_PER_COMPANY,
    MIN_CLUSTER_OBS,
    MIN_CLUSTERS,
    MODEL_SPECS,
    NUMERIC_CONTROLS,
)
from stats_utils import (
    clustered_ols,
    cronbach_alpha,
    icc_oneway,
    make_composite,
    prepare_regression_frame,
)


def build_constructs_and_reliability(
    data: pd.DataFrame, dd: pd.DataFrame, tables_dir: Path
) -> tuple[dict[str, pd.Series], dict[str, pd.Series], dict[str, float], pd.DataFrame, pd.DataFrame]:
    """Build construct composites (complete-case & available-item) and compute Cronbach's alpha."""
    exact_text_map = dd.set_index("variable_id")["question_text_exact"].to_dict()
    mapping_rows = []
    reliability_rows = []
    composites: dict[str, pd.Series] = {}
    composites_available: dict[str, pd.Series] = {}
    alphas: dict[str, float] = {}

    for cid, _, codes, choice in CONSTRUCT_SPECS:
        present = [c for c in codes if c in data.columns]
        conceptual = "Researcher-proposed construct based only on exact Q2/Q1 wording"

        if len(present) == 0:
            status = "NOT ESTIMABLE"
            alpha = np.nan
            composites[cid] = pd.Series(np.nan, index=data.index, dtype=float)
            composites_available[cid] = composites[cid]
        elif len(present) == 1:
            status = "EXPLORATORY ONLY / SINGLE-ITEM"
            alpha = np.nan
            s = pd.to_numeric(data[present[0]], errors="coerce")
            if present[0].startswith("Q2"):
                s = s.where(s.between(1, 5))
            else:
                s = s.mask(s == -1)
            composites[cid] = s
            composites_available[cid] = s
        else:
            vals = data[present].apply(pd.to_numeric, errors="coerce")
            vals = vals.mask((vals < 1) | (vals > 5))
            alpha = cronbach_alpha(vals)
            composites[cid] = make_composite(data, present, policy="complete_all")
            composites_available[cid] = make_composite(data, present, policy="available")
            if np.isnan(alpha):
                status = "NOT ESTIMABLE"
            elif alpha >= ALPHA_ACCEPTABLE_THRESHOLD:
                status = f"EXPLORATORY (ALPHA >= {ALPHA_ACCEPTABLE_THRESHOLD:.2f})"
            else:
                status = f"LOW RELIABILITY (ALPHA < {ALPHA_ACCEPTABLE_THRESHOLD:.2f})"

        alphas[cid] = alpha
        mapping_rows.append(
            {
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
            }
        )
        reliability_rows.append(
            {
                "construct_id": cid,
                "item_codes": ";".join(present),
                "item_count": len(present),
                "cronbach_alpha": (
                    "N/A" if len(present) <= 1 else (round(alpha, 4) if not np.isnan(alpha) else "")
                ),
                "valid_n_complete_items": int(composites[cid].notna().sum()),
                "validation_status": status,
            }
        )

    mapping_df = pd.DataFrame(mapping_rows)
    reliability_df = pd.DataFrame(reliability_rows)
    mapping_df.to_csv(tables_dir / "construct_mapping.csv", index=False, encoding="utf-8-sig")
    reliability_df.to_csv(tables_dir / "reliability_validity.csv", index=False, encoding="utf-8-sig")
    return composites, composites_available, alphas, mapping_df, reliability_df


def _resolve_series(
    key: str,
    composites_map: dict[str, pd.Series],
    data: pd.DataFrame,
) -> pd.Series | None:
    """Resolve either a named composite or a direct survey item (e.g., Q2.37)."""
    if key in composites_map:
        return composites_map[key]
    if key in data.columns:
        s = pd.to_numeric(data[key], errors="coerce")
        if key.startswith("Q2"):
            s = s.where(s.between(1, 5))
        else:
            s = s.mask(s == -1)
        return s
    return None


def _score_measurement_quality(alpha_x: float, alpha_y: float, is_single_item: bool) -> int:
    """Evidence-based 0-5 measurement quality score from observed Cronbach's alpha."""
    valid_alphas = [a for a in (alpha_x, alpha_y) if not np.isnan(a)]
    if not valid_alphas:
        return 2 if is_single_item else 1
    min_alpha = min(valid_alphas)
    if min_alpha >= 0.80:
        return 5
    if min_alpha >= 0.70:
        return 4
    if min_alpha >= 0.60:
        return 3
    if min_alpha >= 0.50:
        return 2
    return 1


def _score_sample_size(n_resp: int, n_comp: int) -> int:
    if n_comp >= 50 and n_resp >= 300:
        return 5
    if n_comp >= 30 and n_resp >= 150:
        return 4
    if n_comp >= 10 and n_resp >= 30:
        return 3
    if n_comp >= 5:
        return 2
    return 1


def evaluate_models(
    data: pd.DataFrame,
    composites: dict[str, pd.Series],
    composites_available: dict[str, pd.Series],
    alphas: dict[str, float],
    tables_dir: Path,
    max_models: int = 8,
) -> dict:
    """Estimate all candidate models up to max_models, score feasibility, and run robustness checks."""
    selected_models = MODEL_SPECS[: max(1, max_models)]
    model_rows = []
    model_results = []
    robustness_rows = []
    score_rows = []

    # Compute ICC(1) for perceived innovation outcomes across companies.
    outcome_icc = icc_oneway(composites["C_INNOV_OUTCOME"], data["company_code"])
    robustness_rows.append(
        {
            "model_id": "ALL (Outcome)",
            "check": "Company-level ICC(1) of C_INNOV_OUTCOME",
            "status": "COMPUTED" if not np.isnan(outcome_icc) else "NOT ESTIMABLE",
            "result": f"ICC(1) = {outcome_icc:.4f}" if not np.isnan(outcome_icc) else "Insufficient multi-respondent companies",
        }
    )

    for mid, title, title_vi, xs, ys, xkey, ykey in selected_models:
        alpha_x = alphas.get(xkey, np.nan)
        alpha_y = alphas.get(ykey, np.nan)
        low_alpha = any(not np.isnan(a) and a < ALPHA_ACCEPTABLE_THRESHOLD for a in (alpha_x, alpha_y))
        is_single_item = len(xs) == 1 or len(ys) == 1

        if mid == "M08":
            outcome_series = composites["C_INNOV_OUTCOME"]
            vals = pd.DataFrame(
                {"company_code": data["company_code"].astype(str), "outcome": outcome_series}
            ).dropna()
            grouped = vals.groupby("company_code").agg(
                dispersion=("outcome", lambda s: s.std(ddof=1)),
                outcome=("outcome", "mean"),
                n=("outcome", "count"),
            )
            grouped = grouped[grouped["n"] >= M08_MIN_RESPONDENTS_PER_COMPANY].dropna(subset=["dispersion"])
            if len(grouped) >= M08_MIN_COMPANIES:
                r = stats.pearsonr(grouped["dispersion"], grouped["outcome"])
                sp = stats.spearmanr(grouped["dispersion"], grouped["outcome"])
                result = {
                    "status": "TESTED",
                    "n": int(vals[vals["company_code"].isin(grouped.index)].shape[0]),
                    "n_companies": int(len(grouped)),
                    "estimate": float(r.statistic),
                    "std_error": "",
                    "ci_low": "",
                    "ci_high": "",
                    "p_value": float(r.pvalue),
                    "r_squared": float(r.statistic ** 2),
                    "term": "across-respondent company dispersion",
                    "spearman_rho": float(sp.statistic),
                    "spearman_p": float(sp.pvalue),
                }
                status = "EXPLORATORY ONLY"
                robustness_rows.append(
                    {
                        "model_id": mid,
                        "check": "Pearson vs Spearman (company-level)",
                        "status": "APPLIED",
                        "result": f"Pearson r={r.statistic:.4f} (p={r.pvalue:.4g}); Spearman rho={sp.statistic:.4f} (p={sp.pvalue:.4g}); outcome ICC(1)={outcome_icc:.4f}",
                    }
                )
            else:
                result = {
                    "status": "NOT ESTIMABLE",
                    "n": int(len(vals)),
                    "n_companies": int(len(grouped)),
                    "reason": f"Fewer than {M08_MIN_COMPANIES} companies with >= {M08_MIN_RESPONDENTS_PER_COMPANY} respondents",
                }
                status = "NOT ESTIMABLE"
        else:
            x_series = _resolve_series(xkey, composites, data)
            y_series = _resolve_series(ykey, composites, data)

            if x_series is not None and y_series is not None:
                reg_df, active_controls = prepare_regression_frame(
                    data, x_series, y_series, CATEGORICAL_CONTROLS, NUMERIC_CONTROLS
                )
                result = clustered_ols(
                    reg_df, "Y", "X", active_controls, min_obs=MIN_CLUSTER_OBS, min_clusters=MIN_CLUSTERS
                )
                if result["status"] == "TESTED":
                    if mid in ("M05", "M06"):
                        status = "EXPLORATORY ONLY"
                    elif low_alpha:
                        status = "EXPLORATORY ONLY (LOW ALPHA)"
                    else:
                        status = "TESTED"

                    # Robustness 1: Clustered SE vs Ordinary OLS SE
                    robustness_rows.append(
                        {
                            "model_id": mid,
                            "check": "Clustered SE vs Ordinary OLS SE",
                            "status": "APPLIED",
                            "result": (
                                f"Clustered SE={result['std_error']:.4f} (p={result['p_value']:.4g}) vs "
                                f"Ordinary SE={result['ordinary_se']:.4f} (p={result['ordinary_p_value']:.4g}); "
                                f"SE ratio={result['se_ratio_cluster_to_ols']}"
                            ),
                        }
                    )
                    # Robustness 2: Pearson/OLS vs Spearman
                    robustness_rows.append(
                        {
                            "model_id": mid,
                            "check": "Linear OLS vs Spearman rank correlation",
                            "status": "APPLIED",
                            "result": f"OLS beta={result['estimate']:.4f}; Spearman rho={result['spearman_rho']:.4f} (p={result['spearman_p']:.4g})",
                        }
                    )
                    # Robustness 3: Complete-case vs Available-item composite
                    x_avail = _resolve_series(xkey, composites_available, data)
                    y_avail = _resolve_series(ykey, composites_available, data)
                    if x_avail is not None and y_avail is not None:
                        avail_df, avail_ctrls = prepare_regression_frame(
                            data, x_avail, y_avail, CATEGORICAL_CONTROLS, NUMERIC_CONTROLS
                        )
                        avail_res = clustered_ols(
                            avail_df, "Y", "X", avail_ctrls, min_obs=MIN_CLUSTER_OBS, min_clusters=MIN_CLUSTERS
                        )
                        if avail_res["status"] == "TESTED":
                            robustness_rows.append(
                                {
                                    "model_id": mid,
                                    "check": "Complete-case vs Available-item composite",
                                    "status": "APPLIED",
                                    "result": (
                                        f"Complete-case n={result['n']} beta={result['estimate']:.4f} vs "
                                        f"Available-item n={avail_res['n']} beta={avail_res['estimate']:.4f}"
                                    ),
                                }
                            )
                else:
                    status = "NOT ESTIMABLE"
            else:
                result = {
                    "status": "NOT ESTIMABLE",
                    "n": 0,
                    "n_companies": 0,
                    "reason": "Composite or item mapping not available",
                }
                status = "NOT ESTIMABLE"

        model_rows.append(
            {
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
                "unit_of_analysis": (
                    "company (aggregated from >=3 respondents/company)"
                    if mid == "M08"
                    else "respondent, with company-clustered standard errors and dummy-encoded controls"
                ),
                "proposed_hypotheses": "Exploratory association only; no causal direction claimed.",
                "estimation_method": (
                    "Company-level Pearson/Spearman"
                    if mid == "M08"
                    else "Cluster-robust OLS with dummy-encoded categorical controls (Q1.9, Q1.12) and numeric controls (Q1.8, Q1.10)"
                ),
                "assumptions": "Linearity; independent company clusters; complete-case composites",
                "missingness_risk": "Moderate/High depending on item and control missingness",
                "measurement_risk": (
                    "Low internal consistency (Cronbach alpha < 0.60)"
                    if low_alpha
                    else "Single/common-source Likert measures; construct validity not assumed"
                ),
                "cluster_risk": "Respondents nested in companies",
                "reverse_causality_risk": "High due to cross-sectional survey",
                "external_validity_limitation": "Convenience/context-specific survey sample",
                "feasibility_status": status,
            }
        )

        model_results.append(
            {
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
                "interpretation": (
                    "Cluster-robust association; not causal"
                    if status == "TESTED"
                    else "Exploratory/limited reliability; no causal or definitive construct interpretation"
                ),
            }
        )

        # Evidence-based rubric scores (0-5) reflecting actual alpha, sample size, and clustering.
        n_resp = int(result.get("n", 0) or 0)
        n_comp = int(result.get("n_companies", 0) or 0)
        s_rel = 4 if mid not in ("M06", "M08") else 3
        s_fit = 0 if status == "NOT ESTIMABLE" else (2 if is_single_item else (4 if not low_alpha else 2))
        s_meas = _score_measurement_quality(alpha_x, alpha_y, is_single_item)
        s_samp = _score_sample_size(n_resp, n_comp)
        s_clus = 4 if (n_comp >= MIN_CLUSTERS and mid != "M08") else (3 if mid == "M08" and n_comp >= M08_MIN_COMPANIES else 1)
        s_know = 1  # No external literature verified in this run.

        scores = [s_rel, s_fit, s_meas, s_samp, s_clus, s_know]
        weighted = sum(w * s for w, s in zip([0.20, 0.25, 0.20, 0.15, 0.10, 0.10], scores))
        weighted100 = round(20 * weighted, 2)

        score_rows.append(
            {
                "model_id": mid,
                "business_relevance_20pct": scores[0],
                "construct_fit_25pct": scores[1],
                "measurement_quality_20pct": scores[2],
                "effective_sample_15pct": scores[3],
                "clustering_10pct": scores[4],
                "knowledge_contribution_10pct": scores[5],
                "weighted_score_100": weighted100,
                "evidence": f"alpha_X={alpha_x:.3f}" if not np.isnan(alpha_x) else "alpha_X=N/A",
                "uncertainty": "High; cross-sectional design and unverified external literature.",
                "reason": "Scored from observed Cronbach alpha, effective sample, and cluster count.",
                "feasibility_status": status,
            }
        )

    pd.DataFrame(model_rows).to_csv(tables_dir / "model_portfolio.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(model_results).to_csv(tables_dir / "model_results.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(score_rows).to_csv(tables_dir / "model_feasibility_scores.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(robustness_rows).to_csv(tables_dir / "robustness_checks.csv", index=False, encoding="utf-8-sig")

    return {
        "model_rows": model_rows,
        "model_results": model_results,
        "score_rows": score_rows,
        "robustness_rows": robustness_rows,
        "outcome_icc": outcome_icc,
    }
