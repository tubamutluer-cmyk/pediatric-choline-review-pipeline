#!/usr/bin/env python3
"""Build examples/example_extraction.xlsx: a small SYNTHETIC extraction workbook.

Every record below is invented to exercise the pipeline's branches (pooling,
crossover, single-arm, observational and protocol-only handling). None of the
numbers describe a real study.
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd

HEADERS = [
    "Disease_Group", "Diagnosis_Detail", "Main_Result_Summary", "#", "Reviewer", "Extraction Date",
    "Second Reviewer", "Article Title", "Article Link", "PMID", "DOI", "First Author + Year", "Country",
    "Funding Source", "COI Declared", "Study Design", "Setting", "Recruitment", "N Total", "N Intervention",
    "N Control", "Randomization Method", "Allocation Concealment", "Blinding", "Power Calculation", "Age Range",
    "Mean Age ± SD (Int)", "Mean Age ± SD (Ctrl)", "% Female (Int / Ctrl)", "Ethnicity", "Diagnosis / Population",
    "Diagnostic Criteria", "Comorbidities", "Baseline Severity (Int / Ctrl)", "Other Inclusion", "Other Exclusion",
    "Intervention Name", "Intervention Dose", "Frequency", "Route", "Duration (weeks)", "Concomitant Meds",
    "Adherence %", "Comparator Type", "Comparator Dose", "Primary Outcome Category", "Primary Outcome Scale",
    "Time Points", "Primary Baseline Int (M±SD)", "Primary Baseline Ctrl (M±SD)", "Primary Post Int (M±SD)",
    "Primary Post Ctrl (M±SD)", "Change Score (Int / Ctrl)", "Effect Size", "95% CI", "p value",
    "Statistical Test", "Secondary Outcomes", "Adverse Events", "Drop-out Int (%)", "Drop-out Ctrl (%)",
    "Drop-out Reasons", "RoB 2 — Randomization", "RoB 2 — Deviations", "RoB 2 — Missing data",
    "RoB 2 — Measurement", "RoB 2 — Selection of result", "RoB 2 — Overall", "ROBINS-I Overall",
    "Final FT Decision", "Reason if Excluded", "Sufficient Data for MA?", "Author Contact Needed", "Notes / Flags",
]

RECORDS = [
    {
        "Disease_Group": "ADHD", "Diagnosis_Detail": "ADHD, combined presentation",
        "Main_Result_Summary": "Synthetic: lower ADHD-RS-IV scores with citicoline than placebo at 8 weeks.",
        "#": 1, "Article Title": "Synthetic example record A (not a real study)", "First Author + Year": "Example A 2019",
        "Study Design": "Randomized double-blind placebo-controlled parallel-group trial",
        "N Total": 60, "N Intervention": 30, "N Control": 30, "Age Range": "6-12 years",
        "Intervention Name": "Citicoline", "Intervention Dose": "500 mg/day", "Duration (weeks)": 8,
        "Comparator Type": "Placebo", "Primary Outcome Category": "ADHD symptoms",
        "Primary Outcome Scale": "ADHD-RS-IV total score", "Time Points": "Baseline, 8 weeks",
        "Primary Post Int (M±SD)": "18.2 ± 6.1", "Primary Post Ctrl (M±SD)": "22.9 ± 6.8",
        "Adverse Events": "Mild headache (synthetic)", "Sufficient Data for MA?": "Yes",
    },
    {
        "Disease_Group": "ADHD", "Diagnosis_Detail": "ADHD, any presentation",
        "Main_Result_Summary": "Synthetic: small difference favouring citicoline at 8 weeks.",
        "#": 2, "Article Title": "Synthetic example record B (not a real study)", "First Author + Year": "Example B 2021",
        "Study Design": "Randomized double-blind placebo-controlled parallel-group trial",
        "N Total": 51, "N Intervention": 25, "N Control": 26, "Age Range": "7-14 years",
        "Intervention Name": "Citicoline", "Intervention Dose": "250-500 mg/day", "Duration (weeks)": 8,
        "Comparator Type": "Placebo", "Primary Outcome Category": "ADHD symptoms",
        "Primary Outcome Scale": "ADHD-RS-IV total score", "Time Points": "Baseline, 8 weeks",
        "Primary Post Int (M±SD)": "20.1 ± 7.0", "Primary Post Ctrl (M±SD)": "23.4 ± 7.2",
        "Adverse Events": "None reported (synthetic)", "Sufficient Data for MA?": "Yes",
    },
    {
        "Disease_Group": "ASD", "Diagnosis_Detail": "Autism spectrum disorder",
        "Main_Result_Summary": "Synthetic: pre-post improvement without a control arm.",
        "#": 3, "Article Title": "Synthetic example record C (not a real study)", "First Author + Year": "Example C 2020",
        "Study Design": "Open-label single-arm trial", "N Total": 20, "N Intervention": 20, "N Control": "NA",
        "Intervention Name": "Citicoline", "Primary Outcome Category": "Irritability",
        "Primary Outcome Scale": "ABC irritability subscale", "Time Points": "Baseline, 12 weeks",
        "Primary Post Int (M±SD)": "11.0 ± 4.0", "Primary Post Ctrl (M±SD)": "NA", "Sufficient Data for MA?": "No",
    },
    {
        "Disease_Group": "FASD/PAE", "Diagnosis_Detail": "Prenatal alcohol exposure",
        "Main_Result_Summary": "Synthetic: crossover trial without paired statistics.",
        "#": 4, "Article Title": "Synthetic example record D (not a real study)", "First Author + Year": "Example D 2022",
        "Study Design": "Randomized double-blind crossover trial", "N Total": 30, "N Intervention": 30, "N Control": 30,
        "Intervention Name": "Choline bitartrate", "Primary Outcome Category": "Memory",
        "Primary Outcome Scale": "Elicited imitation", "Time Points": "Baseline, 6 weeks per period",
        "Primary Post Int (M±SD)": "42.0 ± 9.0", "Primary Post Ctrl (M±SD)": "39.5 ± 9.5", "Sufficient Data for MA?": "Unclear",
    },
    {
        "Disease_Group": "Iron deficiency anemia", "Diagnosis_Detail": "Infants with iron deficiency anemia",
        "Main_Result_Summary": "Synthetic: study protocol; results pending.",
        "#": 5, "Article Title": "Synthetic example record E: study protocol (not a real study)",
        "First Author + Year": "Example E 2024", "Study Design": "Study protocol for a randomized controlled trial",
        "N Total": 200, "N Intervention": 100, "N Control": 100, "Intervention Name": "Choline bitartrate plus iron",
        "Comparator Type": "Placebo plus iron", "Primary Outcome Category": "Neurodevelopment",
        "Primary Outcome Scale": "Developmental assessment", "Time Points": "Baseline, 9 months",
        "Primary Post Int (M±SD)": "Results pending", "Primary Post Ctrl (M±SD)": "Results pending",
        "Sufficient Data for MA?": "No",
    },
    {
        "Disease_Group": "ADHD", "Diagnosis_Detail": "ADHD symptoms in a community sample",
        "Main_Result_Summary": "Synthetic: dietary choline intake associated with fewer symptoms.",
        "#": 6, "Article Title": "Synthetic example record F (not a real study)", "First Author + Year": "Example F 2018",
        "Study Design": "Cross-sectional observational study", "N Total": 300, "N Intervention": "NA", "N Control": "NA",
        "Intervention Name": "Dietary choline intake", "Primary Outcome Category": "ADHD symptoms",
        "Primary Outcome Scale": "Parent-rated symptom checklist", "Time Points": "Single assessment",
        "Primary Post Int (M±SD)": "NR", "Primary Post Ctrl (M±SD)": "NR", "Sufficient Data for MA?": "No",
    },
]


def main() -> None:
    out = Path(__file__).resolve().parent / "example_extraction.xlsx"
    frame = pd.DataFrame([{h: rec.get(h) for h in HEADERS} for rec in RECORDS], columns=HEADERS)
    frame.to_excel(out, sheet_name="disorders", index=False)
    print(out)


if __name__ == "__main__":
    main()
