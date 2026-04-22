# StatIQ — Statistical Analysis Platform

> **A browser-based SPSS alternative** for medical and paleontology research.  
> University Project · Full Edition v3.0

---

## Overview

StatIQ is a fully client-side statistical analysis web application. No server, no installation — just open `index.html` in any modern browser.

It was built to provide a practical alternative to expensive desktop packages like SPSS and Stata for university-level coursework, with two specialised modules tailored for Medical and Paleontology research contexts.

---

## Features

### Data Input
- **Excel upload (.xlsx / .xls)** — parsed in the browser using [SheetJS](https://sheetjs.com/)
- **CSV / TSV upload** — auto-detects delimiter (comma or tab)
- **Paste CSV** — paste data directly from Excel or Google Sheets
- **Manual grid editor** — type data directly into a spreadsheet grid

### Statistical Engine (written from scratch)
| Category | Tests |
|---|---|
| Descriptive | Mean, Median, SD, Variance, Skewness, Kurtosis, Percentiles, SE, 95% CI |
| Inferential | One-sample t, Independent t (Welch's), Paired t |
| ANOVA | One-way ANOVA with η² and ω² effect sizes |
| Non-Parametric | Mann-Whitney U, Wilcoxon Signed-Rank, Kruskal-Wallis H |
| Association | Pearson r, Spearman ρ, Chi-Square (independence + GOF), Cramér's V |
| Regression | Simple linear regression (OLS), Multiple regression (matrix form) |
| Multivariate | PCA via power iteration (2-component extraction) |
| Frequency | Crosstabs, Frequency tables with Valid % and Cumulative % |

### Visualisations (Chart.js)
- Distribution histogram, Scatter plot, Bar chart (horizontal/vertical)
- Pie / Doughnut, Line chart, Area chart, Box plot approximation
- Correlation matrix heatmap (colour-coded by sign and strength)
- Custom chart builder page

---

## Specialised Modules

### 🏥 Medical Module (Blue theme)
Designed for clinical / epidemiological datasets with patient records.

- **Primary chart:** Age vs Systolic Blood Pressure scatter
- **WHO BMI Classification table** (Underweight / Normal / Overweight / Obese)
- **Risk score computation** — additive model based on clinical risk factors:
  `Score = [Age>65: 20] + [BMI≥30: 15] + [SBP≥140: 20] + [Glucose≥126: 20] + [Smoker: 15] + [Diabetic: 10] + [Cholesterol≥240: 10]`
- Patient risk registry table sortable by risk score
- Smoker / diabetic prevalence statistics

### 🦕 Paleontology Module — الحفريات (Earthy/brown theme)
Designed for geological and fossil datasets.

- **Primary chart:** Depth (m) vs Fossil Age (Mya) scatter
- **Steno's Law of Superposition test** — Spearman ρ for depth vs fossil age, with geological interpretation
- Geological era distribution bar chart (ICS 2023 timescale)
- Taxon group breakdown doughnut chart
- Fossil registry with preservation condition badges

---

## Auto-Detection

When a dataset is uploaded, StatIQ scans column names to automatically select the right module:

| Keywords found | Module |
|---|---|
| `patient`, `bmi`, `glucose`, `bp`, `clinical` | Medical |
| `fossil`, `depth`, `era`, `geological`, `taxon` | Paleontology |
| Other | General |

---

## File Structure

```
statiq/
├── index.html      # App shell — HTML structure and layout
├── style.css       # All styles — CSS variables, themes, components
├── analysis.js     # Core logic — stats engine, data processing, rendering
└── README.md       # This file
```

---

## Acknowledgements

- [SheetJS](https://sheetjs.com/) — Excel parsing in the browser
- [Chart.js](https://www.chartjs.org/) — Data visualisation
- Statistical methods referenced from Field, A. (2018). *Discovering Statistics Using IBM SPSS Statistics*, 5th ed.
- Geological era age ranges from the [ICS International Stratigraphic Chart 2023](https://stratigraphy.org/)
