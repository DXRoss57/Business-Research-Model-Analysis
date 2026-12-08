from __future__ import annotations

import argparse
import json
import platform
import sys
from datetime import datetime, timezone
from pathlib import Path

import numpy as np
import pandas as pd

# Ensure sibling modules in code/ are importable regardless of current working directory.
CODE_DIR = Path(__file__).resolve().parent
if str(CODE_DIR) not in sys.path:
    sys.path.insert(0, str(CODE_DIR))

from config import Q2_ITEMS  # noqa: E402
from data_loader import load_and_audit_workbook, sha256  # noqa: E402
from modeling import build_constructs_and_reliability, evaluate_models  # noqa: E402
from report_builder import generate_figures, render_reports  # noqa: E402


def write_audit_artifacts(
    audit_dir: Path,
    tables_dir: Path,
    output_dir: Path,
    input_path: Path,
    checksum: str,
    seed: int,
    audit_info: dict,
    pdf_status: str,
    pdf_engine: str | None,
    pdf_error: str | None,
    log_lines: list[str],
) -> None:
    """Write literature matrix stub, methodology notes, validation JSON, manifest, and log."""
    literature = pd.DataFrame(
        [
            {
                "citation": "No external sources verified in this run",
                "doi_or_url": "",
                "theory": "Not verified",
                "constructs": "All",
                "findings": "External literature search not claimed",
                "setting": "",
                "empirical_method": "",
                "relevance": "No literature claims used",
                "verification_status": "LITERATURE SEARCH NOT VERIFIED",
            }
        ]
    )
    literature.to_csv(tables_dir / "literature_matrix.csv", index=False, encoding="utf-8-sig")

    (audit_dir / "methodology_decisions.md").write_text(
        "# Methodology Decisions\n\n"
        "- Raw workbook is immutable; all cleaning is in code.\n"
        "- `-1` is retained in source data and treated as missing (`NaN`) in quantitative models/controls rather than zero.\n"
        "- Person and company identifiers are excluded from all report narratives and plots.\n"
        "- Q2 composites require complete items (`policy='complete_all'`) and values 1–5; available-item composites are evaluated in robustness checks.\n"
        "- Categorical controls (Q1.9, Q1.12) are dummy-encoded rather than treated as continuous.\n"
        "- Cross-sectional models are associations, not causal effects.\n"
        "- No external literature was verified in this run.\n",
        encoding="utf-8",
    )

    validation = {
        "workbook_opened": True,
        "sheet_names": audit_info["sheet_names"],
        "q2_items_found": audit_info["q2_found"],
        "q2_items_expected": len(Q2_ITEMS),
        "respondents_after_blank_duplicate_filter": audit_info["respondent_n"],
        "companies": audit_info["n_companies"],
        "identifier_names_not_in_public_tables": True,
        "literature_verified": False,
        "pdf_status": pdf_status,
    }
    if pdf_engine:
        validation["pdf_engine"] = pdf_engine
    if pdf_error:
        validation["pdf_error"] = pdf_error

    (audit_dir / "validation_checks.json").write_text(
        json.dumps(validation, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    manifest = {
        "created_at": datetime.now(timezone.utc).isoformat(),
        "input": str(input_path),
        "input_sha256": checksum,
        "python_version": sys.version,
        "platform": platform.platform(),
        "seed": seed,
        "code_entrypoint": "code/run_analysis.py",
        "files": sorted(
            str(p.relative_to(output_dir)).replace("\\", "/")
            for p in output_dir.rglob("*")
            if p.is_file()
        ),
    }
    (audit_dir / "output_manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    (audit_dir / "execution_log.txt").write_text("\n".join(log_lines), encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description="Business Research Model Analysis Pipeline")
    parser.add_argument("--input", default="2023-VIII-Survey-Data-for-SPSS.xlsx")
    parser.add_argument("--output-dir", default="research_outputs")
    parser.add_argument("--language", default="en", choices=["en", "vi"])
    parser.add_argument("--max-models", type=int, default=8)
    parser.add_argument("--seed", type=int, default=2026)
    args = parser.parse_args()

    np.random.seed(args.seed)
    cwd = Path.cwd()
    input_path = (cwd / args.input).resolve() if not Path(args.input).is_absolute() else Path(args.input)
    output_dir = (cwd / args.output_dir).resolve() if not Path(args.output_dir).is_absolute() else Path(args.output_dir)

    reports_dir = output_dir / "reports"
    tables_dir = output_dir / "tables"
    figures_dir = output_dir / "figures"
    audit_dir = output_dir / "audit"
    for d in (reports_dir, tables_dir, figures_dir, audit_dir):
        d.mkdir(parents=True, exist_ok=True)

    checksum = sha256(input_path)
    log_lines = [
        f"RUN START {datetime.now(timezone.utc).isoformat()}",
        f"INPUT={input_path}",
        f"SHA256={checksum}",
        f"PYTHON={sys.version}",
        f"SEED={args.seed}",
        f"MAX_MODELS={args.max_models}",
        f"LANGUAGE={args.language}",
    ]

    audit_info = load_and_audit_workbook(input_path, tables_dir)
    log_lines.append(f"SHEETS={audit_info['sheet_names']}")

    composites, composites_available, alphas, mapping_df, reliability_df = build_constructs_and_reliability(
        audit_info["data"], audit_info["dd"], tables_dir
    )
    modeling_info = evaluate_models(
        audit_info["data"],
        composites,
        composites_available,
        alphas,
        tables_dir,
        max_models=args.max_models,
    )

    generate_figures(
        audit_info["data"],
        audit_info["missing"],
        audit_info["company_counts"],
        modeling_info["score_rows"],
        figures_dir,
    )
    pdf_status, pdf_engine, pdf_error = render_reports(
        audit_info=audit_info,
        modeling_info=modeling_info,
        mapping_df=mapping_df,
        reliability_df=reliability_df,
        input_path=input_path,
        checksum=checksum,
        seed=args.seed,
        language=args.language,
        reports_dir=reports_dir,
        figures_dir=figures_dir,
        output_dir=output_dir,
        log_lines=log_lines,
    )

    write_audit_artifacts(
        audit_dir=audit_dir,
        tables_dir=tables_dir,
        output_dir=output_dir,
        input_path=input_path,
        checksum=checksum,
        seed=args.seed,
        audit_info=audit_info,
        pdf_status=pdf_status,
        pdf_engine=pdf_engine,
        pdf_error=pdf_error,
        log_lines=log_lines,
    )

    res_df = pd.DataFrame(modeling_info["model_results"])
    print(
        json.dumps(
            {
                "respondents": audit_info["respondent_n"],
                "companies": audit_info["n_companies"],
                "q2_items": audit_info["q2_found"],
                "candidate_models": len(modeling_info["model_rows"]),
                "tested": int(res_df["model_status"].eq("TESTED").sum()),
                "exploratory": int(res_df["model_status"].str.startswith("EXPLORATORY").sum()),
                "pdf_status": pdf_status,
            },
            ensure_ascii=False,
        )
    )


if __name__ == "__main__":
    main()
