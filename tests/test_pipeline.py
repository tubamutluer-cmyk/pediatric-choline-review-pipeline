"""Tests for review_pipeline.py. Run with `python -m pytest` or `python tests/test_pipeline.py`."""

from __future__ import annotations

import math
import sys
import tempfile
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import review_pipeline as rp  # noqa: E402


def close(a: float, b: float, tol: float = 1e-6) -> bool:
    return abs(a - b) <= tol


def test_hedges_g_matches_hand_calculation() -> None:
    # d = (10 - 8) / 2 = 1; J = 1 - 3 / (4 * 40 - 9) = 148 / 151
    out = rp.hedges_g(10, 2, 20, 8, 2, 20)
    g = 148 / 151
    assert close(out["effect_size"], g)
    assert close(out["variance"], 40 / 400 + g**2 / (2 * 38))


def test_hedges_g_rejects_invalid_input() -> None:
    assert rp.hedges_g(10, 0, 20, 8, 2, 20)["effect_size"] is None


def test_dersimonian_laird_known_values() -> None:
    # yi = 0.5, 0.1; vi = 0.04 each -> Q = 2, C = 25, tau2 = 0.04, pooled = 0.3, SE = 0.2, I2 = 50%
    effects = pd.DataFrame(
        {"effect_size_harmonized": [0.5, 0.1], "variance": [0.04, 0.04], "n_intervention": [10, 10], "n_control": [10, 10]}
    )
    out = rp.random_effects_dl(effects)
    assert close(out["q_statistic"], 2.0)
    assert close(out["tau_squared"], 0.04)
    assert close(out["pooled_effect"], 0.3)
    assert close(out["ci_upper"] - out["pooled_effect"], 1.96 * 0.2)
    assert close(out["i_squared"], 50.0)
    assert close(out["p_value"], math.erfc(1.5 / math.sqrt(2.0)))


def test_mean_sd_parsing_skips_unsafe_summaries() -> None:
    assert [(e.mean, e.sd) for e in rp.extract_mean_sd_entries("18.2 ± 6.1")] == [(18.2, 6.1)]
    assert rp.extract_mean_sd_entries("Results pending") == []
    assert rp.extract_mean_sd_entries("median 12 (IQR 8-15)") == []


def test_example_workbook_end_to_end() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        rp.main(["--input", str(ROOT / "examples" / "example_extraction.xlsx"), "--out", tmp])
        cleaned = pd.read_csv(Path(tmp) / "data_clean" / "cleaned_extraction_data.csv")
        by_study = cleaned.set_index("first_author_year")
        assert len(cleaned) == 6
        assert bool(by_study.loc["Example E 2024", "is_protocol_only"])
        assert by_study.loc["Example D 2022", "study_design_group"] == "crossover_rct"
        assert by_study.loc["Example F 2018", "study_design_group"] == "observational"
        assert not bool(by_study.loc["Example D 2022", "eligible_for_quantitative_meta_analysis"])
        pooled = pd.read_excel(Path(tmp) / "results" / "meta_analysis_summary.xlsx", sheet_name="Meta Analysis Summary")
        assert len(pooled) == 1
        assert int(pooled.loc[0, "number_of_studies"]) == 2
        # ADHD-RS: lower is better, so a positive harmonized effect favours the intervention.
        assert pooled.loc[0, "pooled_effect"] > 0


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_") and callable(fn):
            fn()
            print(f"ok  {name}")
