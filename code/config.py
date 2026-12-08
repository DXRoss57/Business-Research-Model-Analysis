from __future__ import annotations

Q2_ITEMS = [f"Q2.{i}" for i in range(1, 47)]

# Control variables separated by measurement level.
CATEGORICAL_CONTROLS = ["Q1.9", "Q1.12"]
NUMERIC_CONTROLS = ["Q1.8", "Q1.10"]

# Thresholds for validation gates and model estimation.
ALPHA_ACCEPTABLE_THRESHOLD = 0.60
MIN_CLUSTER_OBS = 30
MIN_CLUSTERS = 10
M08_MIN_RESPONDENTS_PER_COMPANY = 3
M08_MIN_COMPANIES = 20

# Construct specifications mapped strictly from survey item wording.
CONSTRUCT_SPECS = [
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

# Candidate model portfolio.
MODEL_SPECS = [
    (
        "M01",
        "External Collaboration to Perceived Innovation Outcomes",
        "Hợp tác bên ngoài với kết quả đổi mới được nhận thức",
        ["Q2.11", "Q2.16", "Q2.25"],
        ["Q2.27", "Q2.28", "Q2.29"],
        "C_EXT_COLLAB",
        "C_INNOV_OUTCOME",
    ),
    (
        "M02",
        "Innovation Management Capabilities to Perceived Innovation Outcomes",
        "Năng lực quản trị đổi mới với kết quả đổi mới được nhận thức",
        ["Q2.10", "Q2.24", "Q2.26", "Q2.32", "Q2.33"],
        ["Q2.27", "Q2.28", "Q2.29"],
        "C_INNOV_MGMT",
        "C_INNOV_OUTCOME",
    ),
    (
        "M03",
        "Technology Readiness to Perceived Innovation Outcomes",
        "Sẵn sàng công nghệ với kết quả đổi mới được nhận thức",
        ["Q2.14", "Q2.15"],
        ["Q2.27", "Q2.28", "Q2.29"],
        "C_TECH_READY",
        "C_INNOV_OUTCOME",
    ),
    (
        "M04",
        "Leadership and Participation to Perceived Innovation Outcomes",
        "Lãnh đạo và tham gia nhân viên với kết quả đổi mới được nhận thức",
        ["Q2.17", "Q2.18", "Q2.19", "Q2.23", "Q2.31"],
        ["Q2.27", "Q2.28", "Q2.29"],
        "C_LEAD_PART",
        "C_INNOV_OUTCOME",
    ),
    (
        "M05",
        "Perceived Innovation Outcomes and Financial Performance",
        "Kết quả đổi mới và hiệu năng tài chính được nhận thức",
        ["Q2.27", "Q2.28", "Q2.29"],
        ["Q2.2", "Q2.3", "Q2.4"],
        "C_INNOV_OUTCOME",
        "C_FIN_PERF",
    ),
    (
        "M06",
        "Diversity and Inclusion to Innovation in Diverse Working Group",
        "Đa dạng/bao hàm với đổi mới trong nhóm làm việc đa dạng",
        ["Q2.8", "Q2.9", "Q2.36", "Q2.39"],
        ["Q2.37"],
        "C_DIVERSITY",
        "Q2.37",
    ),
    (
        "M07",
        "Environmental Management to Perceived Innovation Outcomes",
        "Quản trị môi trường với kết quả đổi mới được nhận thức",
        ["Q2.40", "Q2.41", "Q2.42", "Q2.43", "Q2.44"],
        ["Q2.27", "Q2.28", "Q2.29"],
        "C_ENV",
        "C_INNOV_OUTCOME",
    ),
    (
        "M08",
        "Within-company Disagreement to Company-level Outcomes",
        "Mức bất đồng trong công ty với kết quả đổi mới cấp công ty",
        ["across-respondent dispersion of Q2.27–Q2.29 outcome"],
        ["company mean Q2.27–Q2.29"],
        "C_INNOV_OUTCOME",
        "company_mean",
    ),
]
