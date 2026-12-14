#!/usr/bin/env python3
"""Reproducible analysis pipeline for systematic reviews of pediatric
citicoline / CDP-choline / choline-related interventions.

Workflow: import and clean a data-extraction workbook, flag protocol-only,
crossover, observational, overlapping and combination-intervention records,
parse arm-level mean/SD summaries, calculate Hedges g, check pooling
eligibility within strictly compatible subgroups, run DerSimonian-Laird
random-effects pooling where at least two eligible studies exist, and write
tables, a narrative DOCX report and an analysis log.

Missing values are never imputed: anything that cannot be parsed safely is
left empty and flagged for manual checking.

Usage:
    python review_pipeline.py --input examples/example_extraction.xlsx
    python review_pipeline.py --input my_extraction.xlsx --sheet disorders \
        --config my_review_config.json --out output
"""

from __future__ import annotations

import argparse
import json
import math
import re
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parent

# Output locations; configure() points them at the chosen output directory.
OUT_DIR = ROOT / "output"
CLEAN_DIR = OUT_DIR / "data_clean"
RESULTS_DIR = OUT_DIR / "results"
TABLES_DIR = OUT_DIR / "tables"
FIGURES_DIR = OUT_DIR / "figures"
FOREST_DIR = FIGURES_DIR / "forest_plots"
FUNNEL_DIR = FIGURES_DIR / "funnel_plots"

INPUT_XLSX = ROOT / "examples" / "example_extraction.xlsx"
SHEET_NAME = "disorders"

# Review-specific decisions, loaded from an optional JSON config (see
# config.example.json). Empty by default so the pipeline stays generic.
#   scope_exclusions: {study_id: reason} records removed after a final scope check
#   protocol_only_authors: lower-case "author year" strings always treated as
#                          protocol-only, in addition to keyword detection
REVIEW_SCOPE_EXCLUSIONS: dict[str, str] = {}
PROTOCOL_ONLY_AUTHORS: list[str] = []


def configure(input_xlsx: Path, sheet: str, out_dir: Path, config_path: Path | None) -> None:
    global INPUT_XLSX, SHEET_NAME, OUT_DIR, CLEAN_DIR, RESULTS_DIR, TABLES_DIR, FIGURES_DIR, FOREST_DIR, FUNNEL_DIR
    global REVIEW_SCOPE_EXCLUSIONS, PROTOCOL_ONLY_AUTHORS
    INPUT_XLSX = input_xlsx
    SHEET_NAME = sheet
    OUT_DIR = out_dir
    CLEAN_DIR = OUT_DIR / "data_clean"
    RESULTS_DIR = OUT_DIR / "results"
    TABLES_DIR = OUT_DIR / "tables"
    FIGURES_DIR = OUT_DIR / "figures"
    FOREST_DIR = FIGURES_DIR / "forest_plots"
    FUNNEL_DIR = FIGURES_DIR / "funnel_plots"
    if config_path is not None:
        config = json.loads(config_path.read_text(encoding="utf-8"))
        REVIEW_SCOPE_EXCLUSIONS = dict(config.get("scope_exclusions", {}))
        PROTOCOL_ONLY_AUTHORS = [str(a).lower() for a in config.get("protocol_only_authors", [])]


def ensure_dirs() -> None:
    for path in [CLEAN_DIR, RESULTS_DIR, TABLES_DIR, FOREST_DIR, FUNNEL_DIR]:
        path.mkdir(parents=True, exist_ok=True)


def clean_name(name: object) -> str:
    text = str(name)
    text = text.replace("±", "_sd_").replace("%", "percent").replace("+", "plus")
    text = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode("ascii")
    text = re.sub(r"[^0-9A-Za-z]+", "_", text).strip("_").lower()
    text = re.sub(r"_sd_?sd\b", "_sd", text)
    return text or "unnamed"


def dedupe_names(names: list[str]) -> list[str]:
    seen: Counter[str] = Counter()
    out: list[str] = []
    for name in names:
        seen[name] += 1
        out.append(name if seen[name] == 1 else f"{name}_{seen[name]}")
    return out


def normalize_text(value: object) -> str:
    if pd.isna(value):
        return ""
    return str(value).replace("−", "-").replace("–", "-").replace("—", "-").strip()


def lower_blob(row: pd.Series, cols: list[str]) -> str:
    return " | ".join(normalize_text(row.get(col, "")) for col in cols).lower()


def scalar_number(value: object) -> float | None:
    if pd.isna(value):
        return None
    if isinstance(value, (int, float, np.number)) and not isinstance(value, bool):
        if math.isfinite(float(value)):
            return float(value)
        return None
    text = normalize_text(value)
    if not text or re.search(r"\b(study|female|male|n=|~|/|\+)\b", text, flags=re.I):
        return None
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    return float(match.group()) if match else None


def first_number(value: object) -> float | None:
    if pd.isna(value):
        return None
    if isinstance(value, (int, float, np.number)) and not isinstance(value, bool):
        return float(value)
    match = re.search(r"-?\d+(?:\.\d+)?", normalize_text(value))
    return float(match.group()) if match else None


def yn(value: bool) -> str:
    return "YES" if value else "NO"


def contains_any(text: str, terms: list[str]) -> bool:
    return any(term in text for term in terms)


def infer_study_design_group(row: pd.Series) -> str:
    design = normalize_text(row.get("study_design", "")).lower()
    blob = design + " " + normalize_text(row.get("article_title", "")).lower()
    if row.get("is_protocol_only", False):
        return "protocol_only"
    if "crossover" in blob:
        return "crossover_rct"
    if "quasi" in blob or "non-random" in blob or "nonrandom" in blob:
        return "quasi_experimental"
    if "cross-sectional" in blob or "observational" in blob or "retrospective" in blob or "cohort" in blob:
        return "observational"
    if "single-arm" in blob or "single arm" in blob:
        return "single_arm_pre_post"
    if "random" in blob or "rct" in blob:
        return "parallel_rct"
    return "other"


def infer_molecule_type(row: pd.Series) -> str:
    intervention = normalize_text(row.get("intervention_name", "")).lower()
    if "choline" in intervention and any(t in intervention for t in ["dha", "ump", "multi", "nutrient", "donepezil"]):
        return "Other choline formulation / combination"
    if any(t in intervention for t in ["citicoline", "cdp-choline", "cdp choline", "cognizin"]):
        return "Citicoline / CDP-choline"
    if "choline bitartrate" in intervention or "as choline" in intervention or "supplemental choline" in intervention:
        return "Choline bitartrate"
    if "dietary" in intervention or intervention in {"na", "n/a"}:
        return "Dietary choline exposure / observational"
    if "choline" in intervention:
        return "Other choline formulation / unclear"
    return "Not clearly choline intervention"


def mark_protocol(row: pd.Series) -> bool:
    blob = lower_blob(
        row,
        [
            "article_title",
            "study_design",
            "main_result_summary",
            "primary_post_int_m_sd",
            "primary_post_ctrl_m_sd",
            "change_score_int_ctrl",
            "sufficient_data_for_ma",
            "notes_flags",
        ],
    )
    author = normalize_text(row.get("first_author_year", "")).lower()
    if any(name and name in author for name in PROTOCOL_ONLY_AUTHORS):
        return True
    return contains_any(blob, ["study protocol", "protocol paper", "protocol only", "results pending", "no completed outcome data"])


def likely_overlap_or_secondary(row: pd.Series) -> bool:
    blob = lower_blob(row, ["study_design", "notes_flags", "primary_outcome_category", "article_title"])
    return contains_any(
        blob,
        [
            "overlap",
            "sub-study",
            "substudy",
            "follow-up",
            "parent rct",
            "pooled analysis",
            "secondary outcome",
            "pharmacogenomic",
            "exploratory genetic",
        ],
    )


@dataclass
class MeanSdEntry:
    label: str
    mean: float
    sd: float
    n: float | None
    segment: str


def clean_label(label: str) -> str:
    label = re.sub(r"\b(mean|m|sd|sem|se|median|emm|emms)\b", " ", label, flags=re.I)
    label = re.sub(r"\b(choline|citicoline|placebo|control|con|ctrl|int|intervention|m-m|p-m|d\+c)\b", " ", label, flags=re.I)
    label = re.sub(r"[:=,\(\)]", " ", label)
    label = re.sub(r"\s+", " ", label).strip(" -")
    return label or "Primary outcome"


def extract_segment_n(segment: str) -> float | None:
    match = re.search(r"\bn\s*=\s*(\d+(?:\.\d+)?)", segment, flags=re.I)
    return float(match.group(1)) if match else None


def extract_mean_sd_entries(text: object) -> list[MeanSdEntry]:
    text_norm = normalize_text(text)
    if not text_norm or re.search(r"\b(NR|NA|protocol|pending)\b", text_norm, flags=re.I):
        return []
    segments = [s.strip() for s in re.split(r";|\n", text_norm) if s.strip()]
    entries: list[MeanSdEntry] = []
    patterns = [
        re.compile(r"(?P<label>.*?)(?P<mean>[+-]?\d+(?:\.\d+)?)\s*(?:±|\+/-)\s*(?P<sd>\d+(?:\.\d+)?)", re.I),
        re.compile(r"(?P<label>.*?)(?P<mean>[+-]?\d+(?:\.\d+)?)\s*\(\s*SD\s*(?P<sd>\d+(?:\.\d+)?)\s*\)", re.I),
    ]
    for segment in segments:
        if re.search(r"\b(IQR|SE\b|SEM\b)\b", segment, flags=re.I) and not re.search(r"\bSD\b|±|\+/-", segment, flags=re.I):
            continue
        for pattern in patterns:
            match = pattern.search(segment)
            if match:
                entries.append(
                    MeanSdEntry(
                        label=clean_label(match.group("label")),
                        mean=float(match.group("mean")),
                        sd=float(match.group("sd")),
                        n=extract_segment_n(segment),
                        segment=segment,
                    )
                )
                break
    return entries


def label_similarity(a: str, b: str) -> bool:
    a_words = {w for w in re.split(r"\W+", a.lower()) if len(w) > 2}
    b_words = {w for w in re.split(r"\W+", b.lower()) if len(w) > 2}
    if not a_words or not b_words:
        return False
    return bool(a_words & b_words)


def infer_timepoint(label: str, row_timepoints: object) -> str:
    source = label + " " + normalize_text(row_timepoints)
    patterns = [
        (r"24\s*mo|24\s*month", "24 months"),
        (r"12\s*mo|12\s*month", "12 months"),
        (r"9\s*mo|9\s*month", "9 months"),
        (r"6\s*mo|6\s*month", "6 months"),
        (r"week\s*20", "Week 20"),
        (r"week\s*10", "Week 10"),
        (r"day\s*28|28\s*d", "Day 28"),
        (r"8\s*week", "8 weeks"),
    ]
    for pattern, value in patterns:
        if re.search(pattern, source, flags=re.I):
            return value
    return normalize_text(row_timepoints)[:180] or "NR"


def infer_direction(outcome_scale: str, outcome_label: str) -> tuple[float | None, str]:
    text = f"{outcome_scale} {outcome_label}".lower()
    lower_worse = [
        "adhd-rs",
        "m-chat",
        "gars",
        "omission",
        "commission",
        "detectability",
        "cpt",
        "cbcl",
        "irritability",
        "symptom",
        "severity",
        "odi",
    ]
    higher_better = [
        "bayley",
        "ccs",
        "elicited imitation",
        "ei ",
        "mullen",
        "language",
        "pls",
        "ruff",
        "finger",
        "ftdh",
        "ftndh",
        "d-kefs",
        "digit span",
        "iq",
        "memory",
        "mullen",
        "motor speed",
        "color naming",
        "serum choline",
    ]
    if any(t in text for t in lower_worse):
        return -1.0, "Higher scores interpreted as worse; sign reversed so positive favors intervention."
    if any(t in text for t in higher_better):
        return 1.0, "Higher scores interpreted as better; positive raw SMD favors intervention."
    return None, "Direction not confidently harmonized; manual check required before pooling."


def hedges_g(mean_i: float, sd_i: float, n_i: float, mean_c: float, sd_c: float, n_c: float) -> dict[str, float | None]:
    if min(sd_i, sd_c, n_i, n_c) <= 0 or (n_i + n_c - 2) <= 0:
        return {k: None for k in ["effect_size", "standard_error", "variance", "ci_lower", "ci_upper"]}
    pooled = math.sqrt(((n_i - 1) * sd_i**2 + (n_c - 1) * sd_c**2) / (n_i + n_c - 2))
    if pooled == 0:
        return {k: None for k in ["effect_size", "standard_error", "variance", "ci_lower", "ci_upper"]}
    d = (mean_i - mean_c) / pooled
    correction = 1 - (3 / (4 * (n_i + n_c) - 9))
    g = correction * d
    variance = (n_i + n_c) / (n_i * n_c) + (g**2 / (2 * (n_i + n_c - 2)))
    se = math.sqrt(variance)
    return {
        "effect_size": g,
        "standard_error": se,
        "variance": variance,
        "ci_lower": g - 1.96 * se,
        "ci_upper": g + 1.96 * se,
    }


def random_effects_dl(effects: pd.DataFrame) -> dict[str, object]:
    yi = effects["effect_size_harmonized"].astype(float).to_numpy()
    vi = effects["variance"].astype(float).to_numpy()
    k = len(yi)
    wi = 1 / vi
    fixed = np.sum(wi * yi) / np.sum(wi)
    q = float(np.sum(wi * (yi - fixed) ** 2))
    c = float(np.sum(wi) - (np.sum(wi**2) / np.sum(wi)))
    tau2 = max(0.0, (q - (k - 1)) / c) if c > 0 else 0.0
    w_re = 1 / (vi + tau2)
    pooled = float(np.sum(w_re * yi) / np.sum(w_re))
    se = float(math.sqrt(1 / np.sum(w_re)))
    i2 = max(0.0, (q - (k - 1)) / q) * 100 if q > 0 else 0.0
    pred_se = math.sqrt(se**2 + tau2)
    z = pooled / se
    return {
        "number_of_studies": k,
        "number_of_participants": int(effects[["n_intervention", "n_control"]].sum(axis=1).sum()),
        "effect_type": "Hedges g",
        "pooled_effect": pooled,
        "ci_lower": pooled - 1.96 * se,
        "ci_upper": pooled + 1.96 * se,
        "p_value": math.erfc(abs(z) / math.sqrt(2.0)),
        "i_squared": i2,
        "tau_squared": tau2,
        "q_statistic": q,
        "prediction_interval_lower": pooled - 1.96 * pred_se,
        "prediction_interval_upper": pooled + 1.96 * pred_se,
        "model": "DerSimonian-Laird random effects",
    }


def study_reason(row: pd.Series, has_numeric: bool) -> str:
    reasons: list[str] = []
    if row["is_protocol_only"]:
        if row.get("has_extractable_protocol_data", False):
            reasons.append(
                "Study protocol only; completed outcome results unavailable, but protocol/design fields were extracted for qualitative synthesis."
            )
        else:
            reasons.append("Study protocol only; no completed outcome data.")
    if row["is_crossover"]:
        reasons.append("Crossover trial; paired/correlation data not available for valid paired effect.")
    if row["is_observational"]:
        reasons.append("Observational/non-intervention evidence; not part of primary controlled meta-analysis.")
    if row["is_quasi_experimental"]:
        reasons.append("Quasi-experimental/non-randomized design; analyze separately from RCTs.")
    if likely_overlap_or_secondary(row):
        reasons.append("Potential participant overlap, follow-up, pooled analysis, or secondary/substudy; avoid double counting.")
    blob = lower_blob(row, ["primary_post_int_m_sd", "primary_post_ctrl_m_sd", "sufficient_data_for_ma", "notes_flags"])
    if "median" in blob or "iqr" in blob:
        reasons.append("Medians/IQRs or non-normal summaries reported without means/SDs.")
    if "cannot be isolated" in blob or "combination" in normalize_text(row.get("molecule_type", "")).lower():
        reasons.append("Choline effect cannot be isolated from a combination/multi-nutrient intervention.")
    if not has_numeric and not row.get("is_protocol_only", False):
        reasons.append("No reliably extractable paired group mean/SD outcome data in the extracted fields.")
    if not reasons:
        reasons.append("Not pooled unless at least two compatible studies share disease group, molecule, design, outcome, scale, and timepoint.")
    return " ".join(dict.fromkeys(reasons))


def apply_review_scope_exclusions(raw: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    raw = raw.copy()
    raw["review_scope_exclusion_reason"] = raw["study_id"].map(REVIEW_SCOPE_EXCLUSIONS).fillna("")
    excluded = raw[raw["review_scope_exclusion_reason"].ne("")].copy()
    included = raw[raw["review_scope_exclusion_reason"].eq("")].copy()
    included = included.drop(columns=["review_scope_exclusion_reason"])
    return included.reset_index(drop=True), excluded.reset_index(drop=True)


def load_and_clean() -> tuple[pd.DataFrame, pd.DataFrame]:
    raw = pd.read_excel(INPUT_XLSX, sheet_name=SHEET_NAME)
    raw.columns = dedupe_names([clean_name(c) for c in raw.columns])
    alias_map = {
        "first_author_plus_year": "first_author_year",
        "unnamed": "record_number",
    }
    raw = raw.rename(columns={src: dst for src, dst in alias_map.items() if src in raw.columns and dst not in raw.columns})
    for col in raw.columns:
        if raw[col].dtype == object:
            raw[col] = raw[col].map(lambda x: normalize_text(x) if not pd.isna(x) else np.nan)
    raw["study_id"] = (
        raw.get("first_author_year", pd.Series(["study"] * len(raw))).fillna("study").astype(str).map(clean_name)
        + "_"
        + raw.get("disease_group", pd.Series(["disease"] * len(raw))).fillna("disease").astype(str).map(clean_name)
    )
    raw, review_scope_excluded = apply_review_scope_exclusions(raw)
    raw["is_protocol_only"] = raw.apply(mark_protocol, axis=1)
    raw["has_completed_results"] = ~raw["is_protocol_only"]
    raw["is_randomized"] = raw["study_design"].fillna("").str.contains("random|rct", case=False, regex=True)
    raw["is_crossover"] = raw["study_design"].fillna("").str.contains("crossover", case=False, regex=False)
    raw["is_quasi_experimental"] = raw["study_design"].fillna("").str.contains("quasi|non-random|nonrandom", case=False, regex=True)
    raw["is_single_arm"] = raw["study_design"].fillna("").str.contains("single-arm|single arm", case=False, regex=True)
    raw["is_observational"] = raw["study_design"].fillna("").str.contains(
        "observational|cross-sectional|retrospective|cohort", case=False, regex=True
    ) & ~raw["is_protocol_only"]
    raw["study_design_group"] = raw.apply(infer_study_design_group, axis=1)
    raw["molecule_type"] = raw.apply(infer_molecule_type, axis=1)
    raw["n_intervention_num"] = raw.get("n_intervention", pd.Series([np.nan] * len(raw))).map(scalar_number)
    raw["n_control_num"] = raw.get("n_control", pd.Series([np.nan] * len(raw))).map(scalar_number)
    protocol_data_cols = [
        "n_total",
        "n_intervention",
        "n_control",
        "intervention_name",
        "intervention_dose",
        "frequency",
        "route",
        "duration_weeks",
        "comparator_type",
        "comparator_dose",
        "primary_outcome_category",
        "primary_outcome_scale",
        "time_points",
    ]
    available_protocol_cols = [c for c in protocol_data_cols if c in raw.columns]
    raw["has_extractable_protocol_data"] = raw.apply(
        lambda r: bool(
            r["is_protocol_only"]
            and any(normalize_text(r.get(c, "")) not in {"", "NA", "N/A", "NR", "nan"} for c in available_protocol_cols)
        ),
        axis=1,
    )
    raw["included_in_qualitative_synthesis"] = True
    raw["extractable_data_scope"] = np.where(
        raw["is_protocol_only"],
        np.where(
            raw["has_extractable_protocol_data"],
            "Protocol/design data extracted; completed outcome results pending",
            "Protocol-only; no extractable outcome results",
        ),
        "Completed study extraction",
    )

    has_numeric_flags = []
    for _, row in raw.iterrows():
        int_entries = extract_mean_sd_entries(row.get("primary_post_int_m_sd"))
        ctrl_entries = extract_mean_sd_entries(row.get("primary_post_ctrl_m_sd"))
        n_ok = row.get("n_intervention_num") is not None and row.get("n_control_num") is not None
        has_numeric_flags.append(bool(int_entries and ctrl_entries and n_ok))
    raw["has_numeric_extractable_data"] = has_numeric_flags
    raw["reason_not_meta_analyzable"] = raw.apply(
        lambda r: study_reason(r, bool(r["has_numeric_extractable_data"])), axis=1
    )
    raw["eligible_for_quantitative_meta_analysis"] = raw.apply(
        lambda r: bool(
            r["has_completed_results"]
            and r["has_numeric_extractable_data"]
            and not r["is_crossover"]
            and not r["is_observational"]
            and not likely_overlap_or_secondary(r)
            and "cannot be isolated" not in lower_blob(r, ["notes_flags", "sufficient_data_for_ma"])
        ),
        axis=1,
    )
    return raw, review_scope_excluded


def build_long_format(cleaned: pd.DataFrame) -> pd.DataFrame:
    rows: list[dict[str, object]] = []
    for _, row in cleaned.iterrows():
        int_entries = extract_mean_sd_entries(row.get("primary_post_int_m_sd"))
        ctrl_entries = extract_mean_sd_entries(row.get("primary_post_ctrl_m_sd"))
        n_int_row = row.get("n_intervention_num")
        n_ctrl_row = row.get("n_control_num")
        pair_count = min(len(int_entries), len(ctrl_entries))
        manual_base = False
        blob = lower_blob(row, ["primary_post_int_m_sd", "primary_post_ctrl_m_sd", "notes_flags", "sufficient_data_for_ma"])
        if len(int_entries) != len(ctrl_entries) or len(int_entries) > 1:
            manual_base = True
        if contains_any(blob, ["iqr", "median", "se ", "sem", "emm", "cannot be isolated", "overlap", "sub-study", "follow-up"]):
            manual_base = True

        if pair_count == 0:
            effect_type = "protocol_design_only" if row["is_protocol_only"] and row.get("has_extractable_protocol_data", False) else "not_calculated"
            rows.append(
                base_long_row(
                    row,
                    outcome_label=normalize_text(row.get("primary_outcome_scale", ""))[:120] or "Primary outcome",
                    effect_type=effect_type,
                    meta_analyzable=False,
                    reason=row["reason_not_meta_analyzable"],
                    requires_manual_numeric_check=not row["is_protocol_only"],
                )
            )
            continue

        for i in range(pair_count):
            ie = int_entries[i]
            ce = ctrl_entries[i]
            n_i = ie.n if ie.n is not None else n_int_row
            n_c = ce.n if ce.n is not None else n_ctrl_row
            label_match = label_similarity(ie.label, ce.label) or pair_count == 1
            outcome_label = ie.label if label_match else f"{ie.label} / {ce.label}"
            effect_values = hedges_g(ie.mean, ie.sd, float(n_i or 0), ce.mean, ce.sd, float(n_c or 0))
            multiplier, direction_note = infer_direction(normalize_text(row.get("primary_outcome_scale", "")), outcome_label)
            harmonized = None
            if effect_values["effect_size"] is not None and multiplier is not None:
                harmonized = effect_values["effect_size"] * multiplier

            effect_ready = (
                row["eligible_for_quantitative_meta_analysis"]
                and effect_values["effect_size"] is not None
                and multiplier is not None
                and label_match
                and not manual_base
            )
            reason = "" if effect_ready else row["reason_not_meta_analyzable"]
            if multiplier is None:
                reason = (reason + " Effect direction requires manual harmonization.").strip()
            if manual_base:
                reason = (reason + " Numeric extraction needs manual verification due multiple outcomes, adjusted/median summaries, overlap, or complex labels.").strip()
            if not label_match:
                reason = (reason + " Intervention/control outcome labels did not clearly match.").strip()

            long_row = base_long_row(
                row,
                outcome_label=outcome_label,
                effect_type="Hedges g from post-treatment means",
                meta_analyzable=effect_ready,
                reason=reason,
                requires_manual_numeric_check=manual_base or not label_match,
            )
            long_row.update(
                {
                    "n_intervention": n_i,
                    "n_control": n_c,
                    "mean_intervention": ie.mean,
                    "sd_intervention": ie.sd,
                    "mean_control": ce.mean,
                    "sd_control": ce.sd,
                    "mean_change_intervention": np.nan,
                    "sd_change_intervention": np.nan,
                    "mean_change_control": np.nan,
                    "sd_change_control": np.nan,
                    "effect_size": effect_values["effect_size"],
                    "effect_size_harmonized": harmonized,
                    "standard_error": effect_values["standard_error"],
                    "variance": effect_values["variance"],
                    "ci_lower": effect_values["ci_lower"],
                    "ci_upper": effect_values["ci_upper"],
                    "effect_direction_notes": direction_note,
                    "timepoint": infer_timepoint(ie.segment + " " + ce.segment, row.get("time_points")),
                    "source_intervention_segment": ie.segment,
                    "source_control_segment": ce.segment,
                    "label_match": label_match,
                }
            )
            rows.append(long_row)
    return pd.DataFrame(rows)


def base_long_row(
    row: pd.Series,
    outcome_label: str,
    effect_type: str,
    meta_analyzable: bool,
    reason: str,
    requires_manual_numeric_check: bool,
) -> dict[str, object]:
    return {
        "study_id": row.get("study_id"),
        "article_title": row.get("article_title"),
        "first_author_year": row.get("first_author_year"),
        "disease_group": row.get("disease_group"),
        "diagnosis_detail": row.get("diagnosis_detail"),
        "molecule_type": row.get("molecule_type"),
        "is_protocol_only": bool(row.get("is_protocol_only", False)),
        "has_extractable_protocol_data": bool(row.get("has_extractable_protocol_data", False)),
        "included_in_qualitative_synthesis": bool(row.get("included_in_qualitative_synthesis", True)),
        "extractable_data_scope": row.get("extractable_data_scope"),
        "study_design_group": row.get("study_design_group"),
        "intervention_name": row.get("intervention_name"),
        "intervention_dose": row.get("intervention_dose"),
        "duration_weeks": row.get("duration_weeks"),
        "comparator_type": row.get("comparator_type"),
        "outcome_category": row.get("primary_outcome_category"),
        "outcome_scale": row.get("primary_outcome_scale"),
        "outcome_label": outcome_label,
        "timepoint": normalize_text(row.get("time_points", ""))[:180],
        "effect_type": effect_type,
        "n_intervention": row.get("n_intervention_num"),
        "n_control": row.get("n_control_num"),
        "mean_intervention": np.nan,
        "sd_intervention": np.nan,
        "mean_control": np.nan,
        "sd_control": np.nan,
        "mean_change_intervention": np.nan,
        "sd_change_intervention": np.nan,
        "mean_change_control": np.nan,
        "sd_change_control": np.nan,
        "effect_size": np.nan,
        "effect_size_harmonized": np.nan,
        "standard_error": np.nan,
        "variance": np.nan,
        "ci_lower": np.nan,
        "ci_upper": np.nan,
        "meta_analyzable": bool(meta_analyzable),
        "reason_not_meta_analyzable": reason,
        "requires_manual_numeric_check": bool(requires_manual_numeric_check),
        "effect_direction_notes": "No effect calculated.",
        "source_intervention_segment": "",
        "source_control_segment": "",
        "label_match": False,
    }


def summarize_meta(long_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    group_cols = [
        "disease_group",
        "outcome_category",
        "outcome_scale",
        "study_design_group",
        "molecule_type",
        "timepoint",
        "effect_type",
    ]
    candidate = long_df[long_df["effect_size"].notna()].copy()
    reasons = []
    pooled_rows = []
    if candidate.empty:
        reasons.append(
            {
                "subgroup": "No numeric effects extracted",
                "number_of_studies": 0,
                "reason": "No subgroup had extractable numeric effects.",
            }
        )
    else:
        for keys, group in candidate.groupby(group_cols, dropna=False):
            studies = group["study_id"].nunique()
            subgroup = " | ".join(str(k)[:80] for k in keys)
            if studies < 2:
                reasons.append(
                    {
                        "subgroup": subgroup,
                        "number_of_studies": studies,
                        "reason": "Fewer than 2 studies in the exact disease/outcome/scale/design/molecule/timepoint subgroup.",
                    }
                )
                continue
            usable = group[
                (group["meta_analyzable"])
                & (group["effect_size_harmonized"].notna())
                & (group["variance"].notna())
                & (~group["requires_manual_numeric_check"])
            ].copy()
            if usable["study_id"].nunique() < 2:
                reasons.append(
                    {
                        "subgroup": subgroup,
                        "number_of_studies": studies,
                        "reason": "At least 2 numeric rows exist, but fewer than 2 pass direction, manual-check, and eligibility safeguards.",
                    }
                )
                continue
            result = random_effects_dl(usable)
            result.update(
                {
                    "subgroup": subgroup,
                    "disease_group": keys[0],
                    "outcome_category": keys[1],
                    "outcome_scale": keys[2],
                    "study_design_group": keys[3],
                    "molecule_type": keys[4],
                    "timepoint": keys[5],
                    "interpretation": "Positive values favor intervention after direction harmonization.",
                    "limitations": "DerSimonian-Laird estimator; with few studies, confirm with REML / Hartung-Knapp (e.g., R metafor) before final inference.",
                }
            )
            pooled_rows.append(result)
    return pd.DataFrame(pooled_rows), pd.DataFrame(reasons)


def autofit_workbook(path: Path) -> None:
    wb = load_workbook(path)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        for idx, column_cells in enumerate(ws.columns, start=1):
            values = [str(c.value) if c.value is not None else "" for c in column_cells[:200]]
            width = min(max(max((len(v) for v in values), default=8) + 2, 10), 60)
            ws.column_dimensions[get_column_letter(idx)].width = width
    wb.save(path)


def write_xlsx(path: Path, sheets: dict[str, pd.DataFrame]) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet, data in sheets.items():
            data_to_write = data.copy()
            for col in data_to_write.columns:
                if data_to_write[col].dtype == object:
                    data_to_write[col] = data_to_write[col].map(lambda x: x if pd.isna(x) else str(x)[:32000])
            data_to_write.to_excel(writer, sheet_name=sheet[:31], index=False)
    autofit_workbook(path)


def write_review_scope_exclusions(excluded: pd.DataFrame) -> None:
    cols = [
        "first_author_year",
        "article_title",
        "disease_group",
        "diagnosis_detail",
        "study_design",
        "n_total",
        "age_range",
        "intervention_name",
        "intervention_dose",
        "primary_outcome_category",
        "review_scope_exclusion_reason",
        "notes_flags",
    ]
    if excluded.empty:
        table = pd.DataFrame(
            [
                {
                    "first_author_year": "None",
                    "review_scope_exclusion_reason": "No studies excluded from review scope after final clinical-scope check.",
                }
            ]
        )
    else:
        table = excluded[[c for c in cols if c in excluded.columns]].copy()
    write_xlsx(TABLES_DIR / "table_excluded_from_review_scope.xlsx", {"Review Scope Exclusions": table})


def generate_tables(cleaned: pd.DataFrame, long_df: pd.DataFrame, pooled: pd.DataFrame, no_pool: pd.DataFrame) -> None:
    characteristics_cols = [
        "first_author_year",
        "country",
        "disease_group",
        "diagnosis_detail",
        "study_design",
        "included_in_qualitative_synthesis",
        "extractable_data_scope",
        "n_total",
        "n_intervention",
        "n_control",
        "age_range",
        "percent_female_int_ctrl",
        "intervention_name",
        "intervention_dose",
        "comparator_type",
        "duration_weeks",
        "primary_outcome_category",
        "primary_outcome_scale",
        "main_result_summary",
        "eligible_for_quantitative_meta_analysis",
        "reason_not_meta_analyzable",
    ]
    interventions_cols = [
        "first_author_year",
        "disease_group",
        "molecule_type",
        "intervention_name",
        "intervention_dose",
        "frequency",
        "route",
        "duration_weeks",
        "concomitant_meds",
        "adherence_percent",
        "comparator_type",
        "comparator_dose",
        "notes_flags",
    ]
    outcomes_cols = [
        "first_author_year",
        "disease_group",
        "primary_outcome_category",
        "primary_outcome_scale",
        "time_points",
        "primary_baseline_int_m_sd",
        "primary_baseline_ctrl_m_sd",
        "primary_post_int_m_sd",
        "primary_post_ctrl_m_sd",
        "change_score_int_ctrl",
        "effect_size",
        "95percent_ci",
        "p_value",
        "adverse_events",
        "sufficient_data_for_ma",
        "reason_not_meta_analyzable",
    ]
    protocol = cleaned[cleaned["is_protocol_only"]].copy()
    excluded = cleaned[~cleaned["eligible_for_quantitative_meta_analysis"]].copy()
    risk_cols = [
        "first_author_year",
        "study_design_group",
        "rob_2_randomization",
        "rob_2_deviations",
        "rob_2_missing_data",
        "rob_2_measurement",
        "rob_2_selection_of_result",
        "rob_2_overall",
        "robins_i_overall",
    ]
    available = lambda cols: [c for c in cols if c in cleaned.columns]
    write_xlsx(TABLES_DIR / "table_1_study_characteristics.xlsx", {"Study Characteristics": cleaned[available(characteristics_cols)]})
    write_xlsx(TABLES_DIR / "table_2_interventions_and_comparators.xlsx", {"Interventions": cleaned[available(interventions_cols)]})
    write_xlsx(TABLES_DIR / "table_3_outcomes_and_results.xlsx", {"Outcomes": cleaned[available(outcomes_cols)]})
    protocol_cols = [
        "first_author_year",
        "article_title",
        "disease_group",
        "diagnosis_detail",
        "study_design",
        "included_in_qualitative_synthesis",
        "has_extractable_protocol_data",
        "extractable_data_scope",
        "n_total",
        "n_intervention",
        "n_control",
        "intervention_name",
        "intervention_dose",
        "frequency",
        "route",
        "duration_weeks",
        "comparator_type",
        "comparator_dose",
        "primary_outcome_category",
        "primary_outcome_scale",
        "time_points",
        "effect_size",
        "95percent_ci",
        "p_value",
        "reason_not_meta_analyzable",
        "notes_flags",
    ]
    write_xlsx(TABLES_DIR / "table_protocol_only_studies.xlsx", {"Protocol Data Extracted": protocol[available(protocol_cols)]})
    write_xlsx(
        TABLES_DIR / "table_excluded_from_meta_analysis_reasons.xlsx",
        {
            "Study Level Exclusions": excluded[
                [
                    c
                    for c in [
                        "first_author_year",
                        "article_title",
                        "disease_group",
                        "study_design_group",
                        "molecule_type",
                        "included_in_qualitative_synthesis",
                        "extractable_data_scope",
                        "has_numeric_extractable_data",
                        "eligible_for_quantitative_meta_analysis",
                        "reason_not_meta_analyzable",
                    ]
                    if c in excluded.columns
                ]
            ],
            "Effect Level Flags": long_df[~long_df["meta_analyzable"]].copy(),
        },
    )
    summary_sheet = pooled if not pooled.empty else pd.DataFrame(
        [
            {
                "subgroup": "None",
                "number_of_studies": 0,
                "number_of_participants": 0,
                "effect_type": "Not pooled",
                "pooled_effect": np.nan,
                "ci_lower": np.nan,
                "ci_upper": np.nan,
                "p_value": np.nan,
                "i_squared": np.nan,
                "tau_squared": np.nan,
                "prediction_interval_lower": np.nan,
                "prediction_interval_upper": np.nan,
                "interpretation": "No compatible subgroup had at least two eligible studies.",
                "limitations": "Quantitative synthesis deferred pending compatible duplicate evidence and manual numeric/direction checks.",
            }
        ]
    )
    write_xlsx(
        RESULTS_DIR / "meta_analysis_summary.xlsx",
        {
            "Meta Analysis Summary": summary_sheet,
            "Pooling Not Run": no_pool,
            "Candidate Effects": long_df[long_df["effect_size"].notna()].copy(),
            "Risk of Bias Placeholders": cleaned[available(risk_cols)],
        },
    )


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def style_doc_table(table) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    for i, row in enumerate(table.rows):
        for cell in row.cells:
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.space_after = Pt(2)
                for run in paragraph.runs:
                    run.font.size = Pt(8.5)
            if i == 0:
                set_cell_shading(cell, "1F4E78")
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.bold = True
                        run.font.color.rgb = RGBColor(255, 255, 255)


def add_key_value_table(doc: Document, rows: list[tuple[str, object]]) -> None:
    table = doc.add_table(rows=1, cols=2)
    table.rows[0].cells[0].text = "Item"
    table.rows[0].cells[1].text = "Value"
    for key, value in rows:
        cells = table.add_row().cells
        cells[0].text = str(key)
        cells[1].text = str(value)
    style_doc_table(table)


def add_small_df_table(doc: Document, df: pd.DataFrame, columns: list[str], max_rows: int = 12) -> None:
    sub = df[[c for c in columns if c in df.columns]].head(max_rows).fillna("")
    if sub.empty:
        doc.add_paragraph("No records.")
        return
    table = doc.add_table(rows=1, cols=len(sub.columns))
    for j, col in enumerate(sub.columns):
        table.rows[0].cells[j].text = col.replace("_", " ").title()
    for _, rec in sub.iterrows():
        cells = table.add_row().cells
        for j, col in enumerate(sub.columns):
            text = str(rec[col])
            cells[j].text = text[:600] + ("..." if len(text) > 600 else "")
    style_doc_table(table)


def paragraph(doc: Document, text: str, style: str | None = None) -> None:
    p = doc.add_paragraph(style=style)
    p.add_run(text)
    p.paragraph_format.space_after = Pt(7)


def generate_narrative_docx(cleaned: pd.DataFrame, long_df: pd.DataFrame, pooled: pd.DataFrame, no_pool: pd.DataFrame) -> None:
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.7)
    section.right_margin = Inches(0.7)

    styles = doc.styles
    styles["Normal"].font.name = "Aptos"
    styles["Normal"].font.size = Pt(10)
    styles["Title"].font.name = "Aptos Display"
    styles["Title"].font.size = Pt(20)

    title = doc.add_paragraph(style="Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("Pediatric Citicoline and Choline-Related Interventions")
    run.bold = True
    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.add_run("Structured narrative synthesis and quantitative-analysis readiness report").italic = True

    total = len(cleaned)
    protocol_n = int(cleaned["is_protocol_only"].sum())
    protocol_data_n = int(cleaned["has_extractable_protocol_data"].sum())
    completed_n = total - protocol_n
    effect_studies = long_df.loc[long_df["effect_size"].notna(), "study_id"].nunique()
    pooled_n = len(pooled)

    doc.add_heading("1. Background", level=1)
    paragraph(
        doc,
        "This report summarizes pediatric evidence involving citicoline/CDP-choline, choline bitartrate, "
        "and broader choline-containing interventions across neurodevelopmental, neuropsychiatric, cognitive, "
        "neurological, and related pediatric conditions.",
    )

    doc.add_heading("2. Objective", level=1)
    paragraph(
        doc,
        "The objective was to prepare a reproducible synthesis dataset, identify studies with completed outcome "
        "data, calculate effect sizes only where extracted numeric data were sufficient, and determine whether "
        "any clinically compatible subgroups were suitable for random-effects meta-analysis.",
    )

    doc.add_heading("3. Methods Summary", level=1)
    paragraph(
        doc,
        "The disorders sheet was imported, column names were standardized, study identifiers and design flags were "
        "created, and protocol-only studies were separated from completed studies. Numeric values were parsed only "
        "from clear mean/SD group summaries. Missing or unclear values were left missing, and uncertain extractions "
        "were flagged for manual checking. Protocol-only studies were not discarded: planned/design fields such as "
        "sample size, intervention, comparator, outcomes, and timepoints were preserved for qualitative/protocol "
        "synthesis, while unavailable completed outcome effects were left empty.",
    )
    add_key_value_table(
        doc,
        [
            ("Total included records", total),
            ("Completed studies", completed_n),
            ("Protocol-only records", protocol_n),
            ("Protocol-only records with extractable protocol/design data", protocol_data_n),
            ("Studies with at least one calculated numeric effect", effect_studies),
            ("Pooled meta-analysis subgroups", pooled_n),
        ],
    )

    doc.add_heading("4. Included Studies Overview", level=1)
    freq = cleaned["disease_group"].value_counts().rename_axis("Disease group").reset_index(name="Records")
    add_small_df_table(doc, freq, ["Disease group", "Records"], max_rows=20)

    doc.add_heading("5. Disease-Specific Synthesis", level=1)
    for disease, group in cleaned.groupby("disease_group", dropna=False):
        doc.add_heading(str(disease), level=2)
        studies = ", ".join(group["first_author_year"].fillna("NR").astype(str).tolist())
        molecule_counts = group["molecule_type"].value_counts().to_dict()
        paragraph(doc, f"Studies: {studies}. Molecule/intervention categories: {molecule_counts}.")
        summaries = group[["first_author_year", "primary_outcome_category", "main_result_summary", "reason_not_meta_analyzable"]].copy()
        add_small_df_table(
            doc,
            summaries,
            ["first_author_year", "primary_outcome_category", "main_result_summary", "reason_not_meta_analyzable"],
            max_rows=10,
        )

    protocol_rows = cleaned[cleaned["is_protocol_only"]]
    if not protocol_rows.empty:
        doc.add_heading("Protocol-Only Evidence", level=2)
        paragraph(
            doc,
            "The following records are trial protocols without completed outcome results. They are described "
            "qualitatively as ongoing evidence and excluded from quantitative meta-analysis.",
        )
        add_small_df_table(
            doc,
            protocol_rows,
            ["first_author_year", "disease_group", "intervention_name", "primary_outcome_scale", "extractable_data_scope"],
            max_rows=20,
        )

    doc.add_heading("6. Quantitative Synthesis Results", level=1)
    if pooled.empty:
        paragraph(
            doc,
            "No pooled meta-analysis was run. Although several rows contained calculable group mean/SD effects, "
            "no exact disease group + outcome category + outcome scale + study design + molecule type + timepoint "
            "subgroup contained at least two eligible, independent, direction-harmonized studies.",
        )
    else:
        add_small_df_table(
            doc,
            pooled,
            ["subgroup", "number_of_studies", "pooled_effect", "ci_lower", "ci_upper", "i_squared", "tau_squared"],
            max_rows=20,
        )

    doc.add_heading("7. Studies Not Meta-Analyzable and Reasons", level=1)
    add_small_df_table(
        doc,
        cleaned[~cleaned["eligible_for_quantitative_meta_analysis"]],
        ["first_author_year", "disease_group", "study_design_group", "molecule_type", "reason_not_meta_analyzable"],
        max_rows=30,
    )

    doc.add_heading("8. Safety / Adverse Events", level=1)
    safety = cleaned[["first_author_year", "disease_group", "adverse_events"]].copy()
    add_small_df_table(doc, safety, ["first_author_year", "disease_group", "adverse_events"], max_rows=30)

    doc.add_heading("9. Certainty and Limitations", level=1)
    paragraph(
        doc,
        "The evidence base is highly heterogeneous. Important limitations include protocol-only records, crossover "
        "data without paired statistics, medians/IQRs without means/SDs, combination interventions where choline "
        "cannot be isolated, overlapping trial cohorts and follow-ups, exploratory secondary outcomes, and "
        "unclear direction harmonization for some scales. Risk-of-bias fields were preserved where extracted; no "
        "new risk-of-bias ratings were invented.",
    )

    doc.add_heading("10. Implications for Future Research", level=1)
    paragraph(
        doc,
        "Future trials should report arm-level means, SDs, sample sizes, change-score SDs, paired statistics for "
        "crossover designs, prespecified primary outcomes, and transparent adverse-event counts. Citicoline/CDP-"
        "choline studies should be separated from choline bitartrate and combination nutrient interventions.",
    )

    footer = doc.sections[0].footer.paragraphs[0]
    footer.text = "Generated from extracted workbook; missing values were not fabricated."
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.save(RESULTS_DIR / "narrative_synthesis_by_disease_group.docx")


def write_log(
    cleaned: pd.DataFrame,
    long_df: pd.DataFrame,
    pooled: pd.DataFrame,
    no_pool: pd.DataFrame,
    review_scope_excluded: pd.DataFrame,
) -> None:
    now = datetime.now(ZoneInfo("Europe/Istanbul")).strftime("%Y-%m-%d %H:%M:%S %Z")
    protocol = cleaned[cleaned["is_protocol_only"]]
    excluded = cleaned[~cleaned["eligible_for_quantitative_meta_analysis"]]
    manual = long_df[long_df["requires_manual_numeric_check"]]
    warnings = []
    if not pooled.empty and any(cleaned.loc[cleaned["is_protocol_only"], "study_id"].isin(long_df.loc[long_df["meta_analyzable"], "study_id"])):
        warnings.append("ERROR: A protocol-only study entered a meta-analysis candidate set.")
    direction_unclear = long_df["effect_direction_notes"].astype(str).str.contains("not confidently|manual", case=False, regex=True).sum()
    if direction_unclear:
        warnings.append(f"{direction_unclear} effect rows have unclear or manually checked direction; these were not pooled.")
    if no_pool.empty and pooled.empty:
        warnings.append("No pooled analyses were run.")

    lines: list[str] = []
    lines.append("Pediatric citicoline/choline systematic review analysis log")
    lines.append("=" * 68)
    lines.append(f"Date/time: {now}")
    lines.append(f"Input file: {INPUT_XLSX}")
    lines.append(f"Sheet used: {SHEET_NAME}")
    lines.append(f"Total included records: {len(cleaned)}")
    lines.append(f"Records excluded after final clinical-scope check: {len(review_scope_excluded)}")
    lines.append(f"Completed studies: {int((~cleaned['is_protocol_only']).sum())}")
    lines.append(f"Protocol-only studies: {int(cleaned['is_protocol_only'].sum())}")
    lines.append(f"Protocol-only studies with extractable protocol/design data: {int(cleaned['has_extractable_protocol_data'].sum())}")
    lines.append(f"Study-level eligible for quantitative effect calculation: {int(cleaned['eligible_for_quantitative_meta_analysis'].sum())}")
    lines.append(f"Studies with calculated numeric effects: {long_df.loc[long_df['effect_size'].notna(), 'study_id'].nunique()}")
    lines.append(f"Pooled meta-analysis subgroups: {len(pooled)}")
    lines.append("")
    lines.append("Disease_Group frequency table:")
    lines.append(cleaned["disease_group"].value_counts(dropna=False).to_string())
    lines.append("")
    lines.append("Records excluded from review scope after final clinical-scope check:")
    if review_scope_excluded.empty:
        lines.append("None.")
    else:
        display_cols = [
            "first_author_year",
            "article_title",
            "disease_group",
            "diagnosis_detail",
            "review_scope_exclusion_reason",
        ]
        lines.append(review_scope_excluded[[c for c in display_cols if c in review_scope_excluded.columns]].to_string(index=False))
    lines.append("")
    lines.append("Study design table:")
    lines.append(cleaned["study_design_group"].value_counts(dropna=False).to_string())
    lines.append("")
    lines.append("Protocol-only studies:")
    if protocol.empty:
        lines.append("None.")
    else:
        lines.append(
            protocol[
                [
                    "first_author_year",
                    "article_title",
                    "has_extractable_protocol_data",
                    "extractable_data_scope",
                    "n_total",
                    "n_intervention",
                    "n_control",
                    "intervention_name",
                    "primary_outcome_category",
                    "primary_outcome_scale",
                    "reason_not_meta_analyzable",
                ]
            ].to_string(index=False)
        )
    lines.append("")
    lines.append("Studies excluded from quantitative meta-analysis and reasons:")
    lines.append(
        excluded[
            [
                "first_author_year",
                "disease_group",
                "study_design_group",
                "molecule_type",
                "reason_not_meta_analyzable",
            ]
        ].to_string(index=False)
    )
    lines.append("")
    lines.append("Rows requiring manual numeric check:")
    if manual.empty:
        lines.append("None.")
    else:
        lines.append(
            manual[
                [
                    "first_author_year",
                    "disease_group",
                    "outcome_label",
                    "effect_type",
                    "reason_not_meta_analyzable",
                ]
            ].to_string(index=False)
        )
    lines.append("")
    lines.append("Pooling eligibility summary:")
    lines.append(no_pool.to_string(index=False) if not no_pool.empty else "No pooling exclusions to report.")
    lines.append("")
    lines.append("Assumptions and safeguards:")
    lines.append("- Missing means, SDs, sample sizes, p-values, and effect estimates were not imputed.")
    lines.append("- Protocol-only studies were not discarded: extractable design, planned sample size, intervention, comparator, outcome, and timepoint fields were preserved for qualitative/protocol synthesis.")
    lines.append("- Values reported as NR, unclear, protocol only, results pending, medians/IQRs, SE/SEM-only, or graphical-only remained unavailable for primary meta-analysis.")
    lines.append("- Crossover trials were excluded from primary meta-analysis unless paired statistics were available; none were available in the extracted fields.")
    lines.append("- Follow-ups, substudies, pooled analyses, and pharmacogenomic/ERP secondary outputs were flagged to prevent double-counting overlapping participants.")
    lines.append("- Combination interventions were not pooled as molecule-specific choline/citicoline effects when choline could not be isolated.")
    if pooled.empty or int(pooled["number_of_studies"].max()) < 10:
        lines.append("- Funnel plots were not generated because no valid meta-analysis subgroup reached 10 studies.")
    if pooled.empty:
        lines.append("- Forest plots were not generated because no compatible subgroup had at least two eligible studies.")
    else:
        lines.append("- Pooled subgroup results are in results/meta_analysis_summary.xlsx; forest plots are not drawn by this script.")
    lines.append("")
    lines.append("Warnings:")
    lines.extend([f"- {w}" for w in warnings] or ["- None."])
    (RESULTS_DIR / "analysis_log.txt").write_text("\n".join(lines), encoding="utf-8")

    print("Disease_Group frequency table:")
    print(cleaned["disease_group"].value_counts(dropna=False))
    print("\nStudy design table:")
    print(cleaned["study_design_group"].value_counts(dropna=False))
    print("\nProtocol-only studies:")
    print(
        protocol[
            [
                "first_author_year",
                "article_title",
                "has_extractable_protocol_data",
                "extractable_data_scope",
            ]
        ].to_string(index=False)
        if not protocol.empty
        else "None."
    )
    print("\nStudies excluded from meta-analysis and reasons:")
    print(excluded[["first_author_year", "disease_group", "reason_not_meta_analyzable"]].to_string(index=False))
    print("\nRows flagged as requiring manual numeric check:")
    print(
        manual[["first_author_year", "disease_group", "outcome_label", "reason_not_meta_analyzable"]].to_string(index=False)
        if not manual.empty
        else "None."
    )
    print("\nWarnings:")
    for warning in warnings:
        print(f"WARNING: {warning}")


def write_run_summary(cleaned: pd.DataFrame, long_df: pd.DataFrame, pooled: pd.DataFrame, review_scope_excluded: pd.DataFrame) -> None:
    total = len(cleaned)
    protocol = int(cleaned["is_protocol_only"].sum())
    completed = total - protocol
    effect_studies = long_df.loc[long_df["effect_size"].notna(), "study_id"].nunique()
    text = f"""# Run summary

- Input file: `{INPUT_XLSX.name}` (sheet `{SHEET_NAME}`)
- Total included records: {total}
- Records excluded after final scope check: {len(review_scope_excluded)}
- Completed studies: {completed}
- Protocol-only studies: {protocol}
- Protocol-only studies with extractable protocol/design data: {int(cleaned["has_extractable_protocol_data"].sum())}
- Studies with at least one calculated numeric effect: {effect_studies}
- Pooled meta-analysis subgroups: {len(pooled)}

No missing means, SDs, sample sizes, p-values or effect estimates were imputed. Crossover, observational,
overlapping, combination-intervention, median/IQR-only and unclear-direction rows were flagged rather than
forced into pooled analysis. See `results/analysis_log.txt` for details.
"""
    (OUT_DIR / "run_summary.md").write_text(text, encoding="utf-8")


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--input", type=Path, default=INPUT_XLSX, help="Data-extraction workbook (.xlsx).")
    parser.add_argument("--sheet", default=SHEET_NAME, help="Worksheet to read (default: %(default)s).")
    parser.add_argument("--out", type=Path, default=OUT_DIR, help="Output directory (default: ./output).")
    parser.add_argument("--config", type=Path, default=None, help="Optional JSON with review-specific decisions.")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> None:
    args = parse_args(argv)
    configure(args.input.resolve(), args.sheet, args.out.resolve(), args.config)
    ensure_dirs()
    cleaned, review_scope_excluded = load_and_clean()
    long_df = build_long_format(cleaned)
    pooled, no_pool = summarize_meta(long_df)

    cleaned.to_csv(CLEAN_DIR / "cleaned_extraction_data.csv", index=False)
    long_df.to_csv(CLEAN_DIR / "meta_analysis_ready_long_format.csv", index=False)
    generate_tables(cleaned, long_df, pooled, no_pool)
    write_review_scope_exclusions(review_scope_excluded)
    generate_narrative_docx(cleaned, long_df, pooled, no_pool)
    write_run_summary(cleaned, long_df, pooled, review_scope_excluded)
    write_log(cleaned, long_df, pooled, no_pool, review_scope_excluded)

    if pooled.empty:
        (FOREST_DIR / "README_no_forest_plots_generated.txt").write_text(
            "No forest plots were generated because no exact compatible subgroup had at least two eligible studies.\n",
            encoding="utf-8",
        )
    if pooled.empty or int(pooled["number_of_studies"].max()) < 10:
        (FUNNEL_DIR / "README_no_funnel_plots_generated.txt").write_text(
            "No funnel plots were generated because no meta-analysis subgroup included at least 10 studies.\n",
            encoding="utf-8",
        )


if __name__ == "__main__":
    main()
