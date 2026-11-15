# SwiftStat — guided, transparent statistics for students

Capstone Design · Group 4 · Industrial Engineering, President University
Concept A (server-hosted Streamlit web app). Prototype version 0.4.0.

## Run it
```bash
pip install -r requirements.txt
streamlit run app.py
```
Deploy: push this folder to GitHub → share.streamlit.io → *New app* → `app.py`.

## The guided workflow
1. **Upload** `.csv`/`.xlsx` inside the envelope (≤ 5 MB, 10–10,000 rows, 2–50 columns); clear reason + next step when rejected. Demo dataset with 6 seeded issues built in.
2. **Variables** — rule-based type suggestion with the rule shown; user confirms or corrects before any analysis.
3. **Data quality** — missing values, duplicates, type mismatches, label variants, rare-label typos, mixed formats, Tukey outliers; preview of affected rows, nothing changes without confirmation, every decision in a downloadable change log; data health score.
4. **Explore** — descriptives per type, histogram / box / Q-Q / bar charts, Spearman relationship map.
5. **Analyse** — method advisor: question type → variables → *what do you want to compare (means vs ranks)* → assumption checks → recommended test with its decision path; **question-change notice** whenever an alternative test answers a different question; override with warning; results with effect size and CI, 5-part plain-language explanation, APA sentence, **sensitivity check** (bootstrap / rank test) when a mean test is kept on robustness grounds, Tukey HSD post-hoc (preview), transparency record.
6. **Report** — one-click PDF (dataset summary, types, issues + change log, each analysis with chart, explanation, assumptions, transparency record); cleaned data and change log as CSV.
7. **Test guide** — which test answers which question.
8. **Privacy & performance** — what the session holds, clear-now button, timing log vs NFR-05 targets (for benchmark U-06).

## Method set
Pearson / Spearman / Kendall τ-b · Welch t / Mann–Whitney U / bootstrap CI of mean difference · one-way ANOVA / Welch ANOVA / Kruskal–Wallis · χ² / Fisher exact · OLS regression with VIF · (Tier 2 preview) paired t, Wilcoxon signed-rank, Tukey HSD.
The statistics core uses only NumPy + SciPy + pandas, which also run in Pyodide, keeping the Concept B (in-browser) fallback a deployment change rather than a rewrite.

## Verification
* `python -m pytest -q` — 18 core tests (envelope, type rules, seeded-issue detection, change log, formulas, revised normality rule, recommendation switches, PDF).
* `python tests/smoke_app.py` — headless run of every page and flow.
* `python bench.py` — DS-07-style scaling benchmark (1,000–10,000 rows × 50 columns).
* `Rscript verify_with_R.R swiftstat_cleaned.csv` — independent R reference values (TC-08 / U-07).
* `PRIVACY_CHECKS.md` — privacy demonstration protocol P1–P4.

## Pending (not claimed as met)
Normality-robustness thresholds and the ties rule await statistics-reviewer approval (U-05); performance targets await the deployed-host benchmark (U-06); accuracy tolerances await the R/NIST pilot (U-07).
