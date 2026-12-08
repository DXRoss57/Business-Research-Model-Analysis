from __future__ import annotations

import numpy as np
import pandas as pd
import statsmodels.api as sm
from scipy import stats


def cronbach_alpha(values: pd.DataFrame) -> float:
    """Compute Cronbach's alpha on complete numeric rows."""
    clean = values.apply(pd.to_numeric, errors="coerce").dropna()
    k = clean.shape[1]
    if clean.shape[0] < 2 or k < 2:
        return np.nan
    variances = clean.var(axis=0, ddof=1)
    total_var = float(clean.sum(axis=1).var(ddof=1))
    if total_var <= 0:
        return np.nan
    return float(k / (k - 1) * (1 - variances.sum() / total_var))


def icc_oneway(values: pd.Series, groups: pd.Series) -> float:
    """Compute one-way random-effects ICC(1) across groups with >= 2 observations."""
    frame = pd.DataFrame(
        {"value": pd.to_numeric(values, errors="coerce"), "group": groups}
    ).dropna()
    counts = frame.groupby("group").size()
    counts = counts[counts >= 2]
    if len(counts) < 2:
        return np.nan

    frame = frame[frame["group"].isin(counts.index)]
    total_n = frame.shape[0]
    k = len(counts)
    if total_n <= k:
        return np.nan

    grand = frame["value"].mean()
    group_means = frame.groupby("group")["value"].mean()
    between = float(sum(n * (group_means[g] - grand) ** 2 for g, n in counts.items()))
    residual = float(
        sum(((frame.loc[frame["group"] == g, "value"] - group_means[g]) ** 2).sum() for g in counts.index)
    )

    msb = between / (k - 1)
    msw = residual / (total_n - k)
    # Effective group size k0 for unbalanced clusters.
    sum_n = float(counts.sum())
    sum_n2 = float((counts ** 2).sum())
    k0 = (sum_n - sum_n2 / sum_n) / (k - 1)
    if k0 <= 0:
        return np.nan

    den = msb + (k0 - 1) * msw
    if den <= 0:
        return np.nan
    return float((msb - msw) / den)


def make_composite(
    df: pd.DataFrame,
    codes: list[str],
    policy: str = "complete_all",
    likert_bounds: tuple[float, float] = (1.0, 5.0),
) -> pd.Series:
    """Compute a composite score from Likert items under an explicit missingness policy."""
    cols = [c for c in codes if c in df.columns]
    if not cols:
        return pd.Series(np.nan, index=df.index, dtype=float)

    lo, hi = likert_bounds
    values = df[cols].apply(pd.to_numeric, errors="coerce")
    values = values.where((values >= lo) & (values <= hi))

    if policy == "complete_all":
        complete_mask = values.notna().sum(axis=1) == len(cols)
        return values.mean(axis=1).where(complete_mask)
    if policy == "available":
        return values.mean(axis=1)
    raise ValueError(f"Unsupported composite policy: {policy}")


def prepare_regression_frame(
    data: pd.DataFrame,
    x_series: pd.Series,
    y_series: pd.Series,
    categorical_controls: list[str],
    numeric_controls: list[str],
) -> tuple[pd.DataFrame, list[str]]:
    """Build a clean regression DataFrame with dummy-encoded categorical controls.

    Special code -1 ('Do not know') in numeric controls is treated as NaN.
    """
    frame = pd.DataFrame(
        {
            "company_code": data["company_code"].astype(str),
            "X": pd.to_numeric(x_series, errors="coerce"),
            "Y": pd.to_numeric(y_series, errors="coerce"),
        },
        index=data.index,
    )

    control_cols: list[str] = []

    for code in numeric_controls:
        if code not in data.columns:
            continue
        col = pd.to_numeric(data[code], errors="coerce")
        col = col.mask(col == -1)
        if col.notna().sum() >= 30 and col.nunique(dropna=True) > 1:
            frame[code] = col
            control_cols.append(code)

    for code in categorical_controls:
        if code not in data.columns:
            continue
        raw_cat = pd.to_numeric(data[code], errors="coerce")
        raw_cat = raw_cat.mask(raw_cat == -1)
        if raw_cat.notna().sum() < 30 or raw_cat.nunique(dropna=True) < 2:
            continue
        cat_labels = raw_cat.map(lambda v: f"{int(v)}" if pd.notna(v) and float(v).is_integer() else str(v) if pd.notna(v) else np.nan)
        dummies = pd.get_dummies(cat_labels, prefix=code, drop_first=True, dtype=float)
        # Preserve NaN where the original categorical variable was missing.
        dummies.loc[raw_cat.isna(), :] = np.nan
        for dcol in dummies.columns:
            if dummies[dcol].nunique(dropna=True) > 1:
                frame[dcol] = dummies[dcol]
                control_cols.append(dcol)

    needed = ["X", "Y", "company_code"] + control_cols
    cleaned = frame[needed].replace([np.inf, -np.inf], np.nan).dropna()
    # Drop any dummy column that became constant after listwise deletion.
    active_controls = [c for c in control_cols if cleaned[c].nunique() > 1]
    return cleaned[["X", "Y", "company_code"] + active_controls], active_controls


def clustered_ols(
    d: pd.DataFrame,
    y_col: str,
    x_col: str,
    control_cols: list[str],
    min_obs: int = 30,
    min_clusters: int = 10,
) -> dict:
    """Estimate OLS with both company-clustered SE and ordinary SE, plus Spearman rho."""
    if d.shape[0] < min_obs or d["company_code"].nunique() < min_clusters:
        return {
            "status": "NOT ESTIMABLE",
            "n": int(d.shape[0]),
            "n_companies": int(d["company_code"].nunique()),
            "reason": f"Fewer than {min_obs} complete observations or fewer than {min_clusters} company clusters",
        }

    X = sm.add_constant(d[[x_col] + control_cols], has_constant="add")
    model = sm.OLS(d[y_col], X)
    fit_clustered = model.fit(cov_type="cluster", cov_kwds={"groups": d["company_code"]})
    fit_ordinary = model.fit()

    ci = fit_clustered.conf_int().loc[x_col]
    spearman = stats.spearmanr(d[x_col], d[y_col])

    clustered_se = float(fit_clustered.bse[x_col])
    ordinary_se = float(fit_ordinary.bse[x_col])

    return {
        "status": "TESTED",
        "n": int(d.shape[0]),
        "n_companies": int(d["company_code"].nunique()),
        "estimate": float(fit_clustered.params[x_col]),
        "std_error": clustered_se,
        "ordinary_se": ordinary_se,
        "ordinary_p_value": float(fit_ordinary.pvalues[x_col]),
        "se_ratio_cluster_to_ols": round(clustered_se / ordinary_se, 4) if ordinary_se > 0 else np.nan,
        "ci_low": float(ci[0]),
        "ci_high": float(ci[1]),
        "p_value": float(fit_clustered.pvalues[x_col]),
        "r_squared": float(fit_clustered.rsquared),
        "spearman_rho": float(spearman.statistic),
        "spearman_p": float(spearman.pvalue),
        "n_controls": len(control_cols),
        "term": x_col,
    }
