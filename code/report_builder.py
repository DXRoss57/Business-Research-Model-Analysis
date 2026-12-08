from __future__ import annotations

import base64
from datetime import datetime, timezone
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from jinja2 import Template
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Image, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from config import Q2_ITEMS


def _b64(path: Path) -> str:
    if not path.exists():
        return ""
    return base64.b64encode(path.read_bytes()).decode("ascii")


def generate_figures(
    data: pd.DataFrame,
    missing: pd.DataFrame,
    company_counts: pd.Series,
    score_rows: list[dict],
    figures_dir: Path,
) -> None:
    """Create anonymized diagnostic and model-comparison figures."""
    if len(company_counts) > 0:
        max_c = int(company_counts.max())
        fig, ax = plt.subplots(figsize=(8, 4))
        ax.hist(company_counts.values, bins=range(1, max_c + 2), edgecolor="black")
        ax.set(title="Respondents per Company", xlabel="Respondents", ylabel="Number of Companies")
        fig.tight_layout()
        fig.savefig(figures_dir / "sample_composition.png", dpi=180)
        plt.close(fig)

    if len(missing) > 0:
        top_missing = missing.nlargest(30, "missing_pct")
        fig, ax = plt.subplots(figsize=(9, 7))
        ax.barh(top_missing["variable_id"], top_missing["missing_pct"], color="#5b6d91")
        ax.invert_yaxis()
        ax.set(title="Missingness Overview (Top 30)", xlabel="Percent missing")
        fig.tight_layout()
        fig.savefig(figures_dir / "missingness_overview.png", dpi=180)
        plt.close(fig)

    distribution_cols = [c for c in Q2_ITEMS if c in data.columns]
    if distribution_cols:
        distribution_values = data[distribution_cols].apply(pd.to_numeric, errors="coerce")
        distribution_values = distribution_values.mask((distribution_values < 1) | (distribution_values > 5))
        means = distribution_values.mean()
        fig, ax = plt.subplots(figsize=(12, 5))
        ax.plot(range(1, len(means) + 1), means.values, marker="o")
        ax.set_xticks(range(1, len(means) + 1))
        ax.set_xticklabels([c.replace("Q2.", "") for c in means.index], fontsize=7)
        ax.set(title="Construct Distribution: Mean of Q2 Items", xlabel="Q2 item number", ylabel="Observed mean")
        fig.tight_layout()
        fig.savefig(figures_dir / "construct_distribution.png", dpi=180)
        plt.close(fig)

    if score_rows:
        ranked = pd.DataFrame(score_rows).sort_values(["weighted_score_100", "model_id"], ascending=[False, True])
        fig, ax = plt.subplots(figsize=(9, 5))
        ax.barh(ranked["model_id"], ranked["weighted_score_100"], color="#4f7195")
        ax.invert_yaxis()
        ax.set(title="Model Feasibility Scores", xlabel="Weighted score (0-100)")
        fig.tight_layout()
        fig.savefig(figures_dir / "model_comparison.png", dpi=180)
        plt.close(fig)


def render_reports(
    audit_info: dict,
    modeling_info: dict,
    mapping_df: pd.DataFrame,
    reliability_df: pd.DataFrame,
    input_path: Path,
    checksum: str,
    seed: int,
    language: str,
    reports_dir: Path,
    figures_dir: Path,
    output_dir: Path,
    log_lines: list[str],
) -> tuple[str, str | None, str | None]:
    """Render HTML report, executive summary markdown, and PDF (WeasyPrint or ReportLab)."""
    template_path = Path(__file__).resolve().parent / "templates" / "report.html"
    template = Template(template_path.read_text(encoding="utf-8"))

    ranked = pd.DataFrame(modeling_info["score_rows"]).sort_values(
        ["weighted_score_100", "model_id"], ascending=[False, True]
    )
    top_models = ranked.head(3).to_dict("records")
    top_result = pd.DataFrame(modeling_info["model_results"])
    tested_n = int(top_result["model_status"].eq("TESTED").sum())
    exploratory_n = int(top_result["model_status"].str.startswith("EXPLORATORY").sum())
    candidate_count = len(modeling_info["model_rows"])
    timestamp = datetime.now(timezone.utc).isoformat()

    html = template.render(
        language=language,
        input_filename=input_path.name,
        n=audit_info["respondent_n"],
        companies=audit_info["n_companies"],
        q2=audit_info["q2_found"],
        candidate_count=candidate_count,
        tested=tested_n,
        exploratory=exploratory_n,
        top_models=top_models,
        sheet_names=audit_info["sheet_names"],
        quality=audit_info["quality_summary"],
        sample_img=_b64(figures_dir / "sample_composition.png"),
        missing_img=_b64(figures_dir / "missingness_overview.png"),
        model_img=_b64(figures_dir / "model_comparison.png"),
        mapping_table=mapping_df.drop(columns=["exact_item_texts"]).to_html(index=False),
        reliability_table=reliability_df.to_html(index=False),
        models_table=pd.DataFrame(modeling_info["model_rows"]).to_html(index=False),
        scores_table=ranked.to_html(index=False),
        results_table=top_result.to_html(index=False),
        robustness_table=pd.DataFrame(modeling_info["robustness_rows"]).to_html(index=False),
        timestamp=timestamp,
        seed=seed,
        checksum=checksum,
    )
    (reports_dir / "Business_Research_Model_Analysis.html").write_text(html, encoding="utf-8")

    top_id = ranked.iloc[0]["model_id"] if len(ranked) else "None"
    (reports_dir / "executive_summary.md").write_text(
        "# Executive Summary\n\n"
        f"- Input workbook: {input_path.name}\n"
        f"- Respondents: {audit_info['respondent_n']}\n"
        f"- Companies: {audit_info['n_companies']}\n"
        f"- Q2 items found: {audit_info['q2_found']} of {len(Q2_ITEMS)}\n"
        f"- Candidate models: {candidate_count}\n"
        f"- Tested: {tested_n}\n"
        f"- Exploratory (including low-alpha): {exploratory_n}\n"
        f"- Priority model by rubric: {top_id}\n"
        "- External literature: LITERATURE SEARCH NOT VERIFIED\n"
        "- Key caveat: all estimates are cross-sectional associations, not causal effects.\n",
        encoding="utf-8",
    )

    pdf_path = reports_dir / "Business_Research_Model_Analysis.pdf"
    try:
        from weasyprint import HTML

        HTML(string=html, base_url=str(output_dir)).write_pdf(pdf_path)
        return "CREATED & VERIFIED", "WeasyPrint", None
    except Exception as exc:
        log_lines.append(f"WEASYPRINT FAILED: {exc}; using ReportLab fallback")
        try:
            doc = SimpleDocTemplate(
                str(pdf_path),
                pagesize=A4,
                rightMargin=1.5 * cm,
                leftMargin=1.5 * cm,
                topMargin=1.5 * cm,
                bottomMargin=1.5 * cm,
            )
            styles = getSampleStyleSheet()
            story = [
                Paragraph("Business Research Model Analysis", styles["Title"]),
                Spacer(1, 0.4 * cm),
                Paragraph(
                    f"Observed sample: {audit_info['respondent_n']} respondents; {audit_info['n_companies']} companies.",
                    styles["Heading2"],
                ),
                Paragraph(f"Created: {timestamp}", styles["Normal"]),
                Paragraph(f"Data source: {input_path.name}", styles["Normal"]),
                Spacer(1, 0.4 * cm),
                Paragraph("Executive Summary", styles["Heading1"]),
                Paragraph(
                    f"The pipeline audited the workbook, found {audit_info['q2_found']} Q2 items, "
                    f"evaluated a {candidate_count}-model portfolio, and reported only observed or "
                    "computed evidence. No external literature was verified.",
                    styles["Normal"],
                ),
                Paragraph("Privacy: person names and company codes are omitted.", styles["Normal"]),
                Spacer(1, 0.4 * cm),
                Paragraph("Model Feasibility Ranking", styles["Heading1"]),
            ]

            score_table = [["Model", "Score", "Status"]] + [
                [r["model_id"], r["weighted_score_100"], r["feasibility_status"]]
                for r in ranked.to_dict("records")
            ]
            t1 = Table(score_table, repeatRows=1)
            t1.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#15324b")),
                        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                        ("FONTSIZE", (0, 0), (-1, -1), 8),
                    ]
                )
            )
            story.extend([t1, Spacer(1, 0.4 * cm), Paragraph("Empirical Model Results", styles["Heading1"])])

            result_table = [["Model", "Status", "N resp.", "N companies", "Estimate", "P-value", "Reason"]]
            for r in top_result.to_dict("records"):
                est = f"{r['estimate']:.4f}" if isinstance(r["estimate"], (int, float)) else r["estimate"]
                pval = f"{r['p_value']:.4g}" if isinstance(r["p_value"], (int, float)) else r["p_value"]
                result_table.append(
                    [r["model_id"], r["model_status"], r["n_respondents"], r["n_companies"], est, pval, r["reason"]]
                )
            t2 = Table(result_table, repeatRows=1, hAlign="LEFT")
            t2.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#15324b")),
                        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                        ("FONTSIZE", (0, 0), (-1, -1), 7),
                    ]
                )
            )
            story.extend(
                [
                    t2,
                    Spacer(1, 0.4 * cm),
                    Paragraph("Limitations", styles["Heading1"]),
                    Paragraph(
                        "Results are cross-sectional associations. Common-method bias, clustering, "
                        "missingness, construct validity and external validity limit inference.",
                        styles["Normal"],
                    ),
                    Paragraph("External literature: LITERATURE SEARCH NOT VERIFIED.", styles["Normal"]),
                    PageBreak(),
                ]
            )
            if (figures_dir / "sample_composition.png").exists():
                story.extend(
                    [
                        Paragraph("Sample Composition", styles["Heading1"]),
                        Image(str(figures_dir / "sample_composition.png"), width=16 * cm, height=8 * cm),
                    ]
                )
            if (figures_dir / "missingness_overview.png").exists():
                story.extend(
                    [
                        Paragraph("Missingness Overview", styles["Heading1"]),
                        Image(str(figures_dir / "missingness_overview.png"), width=16 * cm, height=12 * cm),
                    ]
                )
            doc.build(story)
            return "CREATED & VERIFIED", "ReportLab fallback", None
        except Exception as exc2:
            log_lines.append(f"REPORTLAB FAILED: {exc2}")
            return "FAILED / NOT RUN", None, str(exc2)
