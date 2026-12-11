# Polysomnography Data Analysis

**Exploratory computational workflows for sleep medicine**  
Portfolio associated with Victor de Oliveira Liberale, MD · [ORCID](https://orcid.org/0000-0002-6650-7563)

## Scientific question

How does nocturnal oxygenation vary beyond what is expected from the apnea–hypopnea index (AHI)? This exploratory project combines extraction of structured polysomnography (PSG) variables, quality assessment, statistical modelling and descriptive sleep epidemiology. It is not a clinical prediction tool.

## Repository contents

| File | Purpose | Source |
| --- | --- | --- |
| `psg_extraction.py` | PDF report parsing, structured extraction and local checkpoints | `extrair_psg_total.py` |
| `hypoxemia_analysis.py` | Spline regression, residual-based oxygenation score, grouped validation and logistic models | `analisar_psg_total.py` |
| `sleep_epidemiology.py` | Descriptive statistics, age-specific BMI classification and epidemiological analyses | `gerar_retrato_hsp_psg.py` |
| `data_quality_audit.py` | Aggregate missing-value audit | adapted from `auditoria_psg.py` |
| `run_demo.py` | Reproducible synthetic-data demonstration | AI-assisted new example |
| `AI_DISCLOSURE.md` | Provenance and AI assistance | Read before submitting |

Original Portuguese identifiers and many comments are retained to preserve traceability to the supplied scripts. Documentation and main chart labels are in English.

## Quick start (synthetic data only)

Use Python 3.11 or newer in a virtual environment. From the repository folder:

```bash
python -m pip install -r requirements.txt
python run_demo.py
```

This creates 600 fictional records (including repeat participant identifiers), a local analysis workbook, summary and four plots under `demo_outputs/`. No patient data or downloaded clinical records are needed. Generated files are excluded from version control. The synthetic example is illustrative; its results cannot be interpreted as clinical findings.

## Analysis approach

The oxygenation score combines standardized residuals for minimum SpO2 and log-transformed T90 (when available). AHI-based spline models generate out-of-fold training residuals and held-out test residuals. Standardization and the 80th-percentile cutoff are fitted on the training set only. AHI-only and expanded logistic models are compared with ROC-AUC, average precision, Brier score and calibration plots. Groups are split by patient identifier. The split prioritizes first recorded study date when sufficient dates exist; it is not necessarily a strictly chronological split across every repeated examination.

The original exploratory workflow was revised for this package to reduce information leakage, exclude implausible oxygenation values and remove class weighting from the logistic model. Results from the original clinical analysis are not reproduced or claimed here. Further validation, calibration assessment, review of extraction accuracy and sensitivity analyses are required. Continuous regression is exploratory; its HC3 errors do not account for within-patient dependence.

## Other modules (local use only)

The extraction and epidemiology modules are retained as research code samples, not validated production software. Extraction expects local PDF reports and uses a private environment variable (`PSG_PRIVATE_SALT`). It may create identifying files, including checkpoints and linkage tables. Epidemiology additionally requires the four WHO BMI-for-age reference files placed alongside the script; they are not redistributed here. Original reference sources: [WHO child growth standards](https://www.who.int/toolkits/child-growth-standards/standards/body-mass-index-for-age-bmi-for-age) and [WHO 5–19 growth reference](https://www.who.int/tools/growth-reference-data-for-5to19-years/indicators/bmi-for-age). Review age boundaries and reference units before clinical or scientific use.

## Privacy and research integrity

No clinical spreadsheets, real patient-level records, original figures or identification keys are included. Hashing alone does not anonymize clinical records. Never upload clinical inputs, checkpoints, pseudonymized outputs or secrets. `.gitignore` is an additional safeguard for local Git use; it does not prevent manual web uploads. Obtain institutional permission before releasing research code or results where required.

See [AI disclosure](AI_DISCLOSURE.md). This package is an AI-assisted adaptation for review; it should not be represented as independently authored code without an accurate account of the applicant's personal contributions.

## Synthetic demonstration preview

![ROC curves generated from fictional data](figures/synthetic_03_roc_modelos.png)

All four PNGs under `figures/` were generated using `run_demo.py`, not from clinical records.

## Test status

The synthetic analysis completed successfully in Python 3.13 with the listed dependency versions. Basic smoke tests passed for AHI extraction, age extraction, adult BMI classification, Wilson confidence intervals and the missingness audit. The full clinical extraction and epidemiology workflows were not tested end to end; no original patient dataset was used for these checks.
