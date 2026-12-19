# SwiftStat — guided, transparent statistics for student research

**Live app:** https://data-analystics.streamlit.app · **Version:** 0.6.3 (19 December 2026)
Capstone Design · Group 4 · Industrial Engineering, President University · Lecturer: Johan Krisnanto Runtuk, Ph.D.

SwiftStat takes a student from a raw questionnaire or experiment file to a result they can explain and defend:
it finds data problems and fixes them only with consent, asks what the student wants to compare before checking
assumptions, recommends a test with its decision path, explains the result in plain words, writes the APA paragraph,
and records every step (with the equivalent R call) in a PDF report.

## The guided workflow

| Step | What happens |
|---|---|
| Home | Start page: the need, the eight steps, comparison with common tools, verification results, privacy |
| 1 Upload | CSV/XLSX up to 5 MB, 10–10,000 rows, 2–50 columns; delimiter, header row and sheet detected |
| 2 Variables | Rule-based type for every column (numeric, Likert/ordinal, categorical, date, ID) with the reason shown |
| 3 Data quality | Missing values, duplicates, type mismatches, label variants, typos, mixed formats, Tukey outliers — preview, consent, change log |
| 4 Explore | Descriptives and charts per variable type, group summaries, relationship map |
| 5 Reliability & validity | Scales detected from item names (KP1–KP4 → KP); Cronbach's α per scale; item-rest r against the r-table |
| 6 Smart insights | All variable pairs scanned, Holm-corrected |
| 7 Analyse | Method advisor → recommended test, assumption checks, question-change warning, effect size, explanation, APA paragraph, transparency record |
| 8 Report | One PDF with data changes, analyses, explanations and R calls; cleaned data and change log as CSV |
| Tools | Sample-size planner, test guide, privacy & performance panel |

Methods: Pearson, Spearman, Kendall τ-b · Welch t, Mann–Whitney U, bootstrap CI · one-way ANOVA, Welch ANOVA,
Kruskal–Wallis, Tukey HSD · χ², Fisher exact · OLS regression with VIF · paired t, Wilcoxon signed-rank.

## Verification (see the final report, Chapter VII)

- 45/45 statistics agree with an independent exact reference (largest relative difference 1.7 × 10⁻¹³ vs tolerance 10⁻⁶)
- 31/31 method-advisor decision cases follow the written rules
- Monte Carlo: false-positive rate of the advisor's decisions 4.2–6.0 % vs nominal 5 %
- End-to-end run on a 60-respondent synthetic questionnaire: 14/14 values identical to an independent computation

## Run locally

```
pip install -r requirements.txt
streamlit run app.py
```

`.streamlit/config.toml` sets the 5 MB upload limit, switches usage statistics off and hides error details —
keep it in the repository when deploying.

## Privacy

Data is held only in the user's session memory, never written to disk or sent to third parties, and cleared when the
tab closes, on "Clear my data", or after 30 idle minutes. Do not upload names, phone numbers or student IDs.
