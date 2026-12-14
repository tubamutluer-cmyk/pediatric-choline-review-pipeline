# Pediatric choline / citicoline review pipeline

A reproducible, conservative analysis pipeline for systematic reviews of pediatric
citicoline (CDP-choline), choline bitartrate and other choline-related interventions.
It turns a data-extraction workbook into analysis-ready datasets, effect sizes,
pooling decisions, review tables and a narrative report, and it never imputes
missing numbers.

Developed at the Department of Child and Adolescent Psychiatry, Akdeniz University
Faculty of Medicine, for an ongoing systematic review.

## What it does

1. **Import and clean** an extraction workbook (one row per study record): standardised
   column names, text normalisation, stable study IDs.
2. **Classify each record**: protocol-only, parallel RCT, crossover, quasi-experimental,
   single-arm, observational; molecule type (citicoline / CDP-choline, choline bitartrate,
   combination or multi-nutrient formulations, dietary exposure).
3. **Flag records that must not be pooled**: protocols without results, crossover trials
   without paired statistics, observational evidence, overlapping cohorts / follow-ups /
   substudies, median/IQR- or SE-only summaries, combination interventions where the
   choline effect cannot be isolated.
4. **Parse arm-level `mean ± SD` summaries** and compute **Hedges g** with its variance
   and 95% CI. Ambiguous cells are left empty and marked for manual checking.
5. **Harmonise direction** (scales where higher is worse are sign-reversed so that positive
   values always favour the intervention); unclear directions are never pooled.
6. **Pool only strictly compatible subgroups** (same disease group, outcome category,
   scale, design, molecule, timepoint and effect type, at least two eligible studies)
   with a DerSimonian-Laird random-effects model (pooled g, 95% CI, p, Q, tau², I²,
   prediction interval).
7. **Write outputs**: cleaned and long-format CSVs, Excel tables (study characteristics,
   interventions, outcomes, protocol-only records, exclusion reasons, meta-analysis
   summary), a narrative DOCX report and a plain-text analysis log.

## Quick start

```bash
pip install -r requirements.txt
python examples/make_example.py                     # builds a synthetic example workbook
python review_pipeline.py --input examples/example_extraction.xlsx
```

Results are written to `output/`. The example workbook contains **synthetic records only**;
it exists to demonstrate and test every branch of the pipeline.

### Options

| Option | Default | Meaning |
|---|---|---|
| `--input` | `examples/example_extraction.xlsx` | Extraction workbook (`.xlsx`) |
| `--sheet` | `disorders` | Worksheet to read |
| `--out` | `output` | Output directory |
| `--config` | none | JSON file with review-specific decisions (see below) |

### Review-specific decisions

Decisions that belong to a particular review are kept out of the code and passed in a
JSON file (see `config.example.json`):

- `scope_exclusions`: `{study_id: reason}` for records removed after a final scope check;
  they are reported in `tables/table_excluded_from_review_scope.xlsx`.
- `protocol_only_authors`: lower-case `"author year"` strings always treated as
  protocol-only, in addition to keyword detection.

## Input format

One worksheet, one row per study record. The pipeline expects the column headers of a
standard extraction template, for example `Disease_Group`, `Diagnosis_Detail`,
`First Author + Year`, `Study Design`, `N Intervention`, `N Control`, `Intervention Name`,
`Primary Outcome Category`, `Primary Outcome Scale`, `Time Points`,
`Primary Post Int (M±SD)`, `Primary Post Ctrl (M±SD)`, `Sufficient Data for MA?` and
`Notes / Flags`. `examples/make_example.py` lists the full template.

## Tests

```bash
python -m pytest tests            # or: python tests/test_pipeline.py
```

The tests check Hedges g and the DerSimonian-Laird estimator against hand-calculated
values, the mean/SD parser's refusal of unsafe summaries, and an end-to-end run on the
synthetic workbook.

## Limitations

- DerSimonian-Laird can underestimate uncertainty when few studies are pooled; confirm
  final estimates with REML and Hartung-Knapp adjustment (for example with R `metafor`).
- Forest and funnel plots are not drawn by this script.
- Text parsing is deliberately strict: anything other than clear arm-level `mean ± SD`
  is left for manual extraction.

## License

MIT, see `LICENSE`.
