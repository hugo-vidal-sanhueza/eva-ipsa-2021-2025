# Equity EVA and Stock Returns of IPSA Firms, 2021–2025

Replication code for the article *EVA patrimonial y retornos accionarios de las empresas del IPSA, 2021–2025: análisis de asociación* (Semillero de Investigación FAN 2026, Facultad de Administración y Negocios, Universidad Autónoma de Chile, Temuco).

**Authors:** Hugo Vidal, Belén Cabezas, Manuel Gutiérrez, Matías Molina
**Archived version:** [DOI pending]  ·  **Article:** [link pending]

---

## Question

Does equity value added (equity EVA = ROE − cost of equity) line up with total shareholder return across the firms of Chile's IPSA index? The study tests two hypotheses inside one panel model (29 firms × 5 years = 145 firm-year observations):

| Hypothesis | Test | Result (full sample) |
|---|---|---|
| **Capital charge** — the market penalises the cost of equity as much as it rewards ROE | Wald test of `b1 + b2 = 0` in the unrestricted model | −1.70, 95% CI [−5.41, 2.01]; *p* = .356 (clustered), .521 (wild bootstrap). Not rejected, but the interval is wide: low power, because Ke barely varies within a year. |
| **Association** — firms with higher EVA% earn higher TSR than their peers in the same year | One-sided test of `γ > 0` in the restricted model | γ = 1.08 (SE 0.29), 95% CI [0.48, 1.68]; one-sided *p* < .001 (clustered), .010 (wild bootstrap). Supported. |

Both results hold without influential observations (Cook's D > 4/n) and under three robustness specifications: beta estimated with dividends, ROE without the fair-value adjustment, and price return in excess of the IPSA as the dependent variable.

The design is an association study in the value-relevance tradition (Easton & Harris, 1991): EVA of year *t* against the return of calendar year *t*. It does not measure the market's reaction to published statements and does not support causal claims.

## Models

```
Unrestricted:  TSR_it = α_t + b1·ROE_it + b2·Ke_it + b3·(β_i·R_IPSA,t) + b4·USD_it + ε_it
Restricted:    TSR_it = α_t + γ·EVA%_it          + b3·(β_i·R_IPSA,t) + b4·USD_it + ε_it
```

`α_t` are year fixed effects. Inference uses firm-clustered CR1 standard errors with *t*(28), complemented by a wild cluster bootstrap (Cameron, Gelbach & Miller, 2008; Rademacher weights, null imposed, 9,999 replications, fixed seed `20261101`).

The estimators are written in NumPy from the formulas, with no econometrics package. On every run the script checks its coefficients against an independent least-squares routine and the year-demeaned estimator, and checks the clustered covariance computed by loop against the matrix version.

## Variable construction

| Variable | Definition |
|---|---|
| ROE | Net income attributable to the parent ÷ average parent equity. For Falabella and Mallplaza, income excludes investment-property revaluation net of deferred tax (EPRA Earnings), taken from their distributable-income note. |
| Ke | CAPM: `Rf_t + β_i · PR_t`. CLP reporters: BCP10 minus Chile's default spread; USD reporters: UST10. Rates from the first trading day of January; Damodaran's January edition for the premium. |
| β | One beta per firm, weekly log returns, 261 weeks (Jan 2021 – Jan 2026) against the IPSA price index. |
| EVA% / EVA$ | `ROE − Ke` / `EVA% × average equity` (in millions of the reporting currency, never summed across currencies). |
| TSR | Calendar-year total shareholder return, cash dividends reinvested on the ex-date. |

Sample: the 30 IPSA constituents at data collection, minus LATAM Airlines (negative or near-zero equity during Chapter 11). Four banks, 25 non-financial firms; 104 CLP and 41 USD observations.

## Pipeline

The code is organised in three layers so that every number can be traced back to its source:

1. **Raw data** (`cache_*/`): each source is kept exactly as downloaded.
2. **Cleaning** (`descargar_*.py`): one script per source. Each writes an Excel file with a common structure: `Resumen`, data sheets, `Control` (checks against an independent source) and `Parametros` (rules applied, run date).
3. **Calculation and analysis**: `calcular_betas.py`, `calcular_eva.py`, `analisis_eva_ipsa.py`.

Run in this order from the repository root:

| # | Script | Output |
|---|---|---|
| 1 | `descargar_precios_ipsa.py` | `precios_ipsa_2021_2025.xlsx` — daily and weekly prices, split events |
| 2 | `descargar_dividendos_bcs.py` | `dividendos_bcs_2021_2025.xlsx` — dividends by ex-date, capital events |
| 3 | `descargar_ipsa_total_return.py` | `ipsa_2021_2025.xlsx` — IPSA daily/weekly, checked against the Central Bank |
| 4 | `descargar_tasas.py` | `tasas_2021_2025.xlsx` — BCP10 and UST10 |
| 5 | `descargar_damodaran.py` | `damodaran_2021_2025.xlsx` — Chile's premium and default spread |
| 6 | `descargar_estados_financieros_cmf.py` | `estados_financieros_2021_2025.xlsx` — parent income and equity |
| 7 | `descargar_revalorizacion.py` | `revalorizacion_2021_2025.xlsx` — EPRA adjustment |
| 8 | `calcular_betas.py` | `betas_2021_2025.xlsx` |
| 9 | `calcular_eva.py` | `eva_2021_2025.xlsx` — **final panel** |
| 10 | `analisis_eva_ipsa.py` | `tablas_eva_2021_2025.xlsx`, `salida/resultados.json`, `salida/fig1-3.png` |

Steps 2 and 3 reuse the weekly grid built in step 1. The output of step 8 is not distributed, because its weekly return sheets would let readers rebuild the price series; each firm's beta is in the final panel, and the file is regenerated once the prices are obtained. Despite its name, `descargar_ipsa_total_return.py` produces a **price** index: for 2021–2025 the Investing.com series labelled "Gross" matches the Central Bank's nominal IPSA in all 61 months (max. difference 0.014%).

## Independent verification in Excel

`resultados_eva_2021_2025.xlsx` re-estimates the article's results with live formulas, independently of the Python code. Starting from the final panel, it rebuilds ROE, Ke, EVA and the controls by formula. It reproduces the descriptive tables and correlations with clustered *p*-values, and estimates both models with year fixed effects, CR1 clustered covariance and Cook's distance using matrix formulas (`MMULT`, `MINVERSE`). The `Verificacion` sheet compares every figure with the script's output. The bootstrap, the influential-observation re-estimates and the robustness checks cannot be computed in Excel; they are entered from the script and marked in yellow. The `Leeme` sheet explains the colour code and sheet structure.

## Data availability

| Source | Data | In this repository |
|---|---|---|
| CMF | XBRL financial statements | Yes (`cache_cmf/`) |
| Bank annual reports | Income and equity of the four banks | Extracted figures with source page (`cache_bancos/bancos_estados_financieros.json`); the PDFs (~250 MB) are not included and are available on each bank's website |
| Falabella annual statements | Distributable-income note | Yes |
| Banco Central de Chile | BCP10, IPSA monthly control series | Yes |
| FRED | DGS10 | Yes |
| Damodaran / The Invest Log | Chile risk premium history | Yes |
| Derived panel | `eva_2021_2025.xlsx`, `resultados_eva_2021_2025.xlsx` and analysis outputs | Yes |
| Yahoo Finance | Daily prices | **No** |
| Bolsa de Santiago | Dividends | **No** |
| Investing.com | Daily IPSA | **No** |

The terms of use of Yahoo Finance, the Bolsa de Santiago and Investing.com do not allow their historical series to be redistributed. To rebuild them:

- **Prices:** `descargar_precios_ipsa.py` downloads them through `yfinance`. Yahoo revises its history, so a new download may differ slightly from the one used in the article.
- **Dividends:** the Bolsa de Santiago site blocks automated queries. Save one JSON response per payment year (2020–2026) as `cache_dividendos/dividendos_AAAA.json`; the steps are at the end of `descargar_dividendos_bcs.py`.
- **IPSA:** save the daily history of Investing.com symbol 14767 (fields `t, o, h, l, c, v`) as `cache_ipsa/ipsa_investing_diario.json`.

## Requirements

Python 3.12. Versions used in the article:

```
pandas==3.0  numpy==2.5  scipy==1.18  matplotlib==3.11
openpyxl==3.1.5  yfinance==1.5.2  requests==2.24.2  pypdf==7.0.0
```

## Known limitations

A single beta for the whole period uses information from after the start of each year. The sample is the current index composition, which introduces survivorship bias. For USD reporters, beta and TSR come from CLP prices. TSR does not adjust for rights issues or share swaps. Bank figures follow the CMF Compendium, which changed in 2022. The full discussion is in the article's *Limitaciones del método* section.

## Citation

> Vidal, H., Cabezas, B., Gutiérrez, M., & Molina, M. (2026). *EVA patrimonial y retornos accionarios de las empresas del IPSA, 2021–2025: análisis de asociación* [Código y datos]. Semillero de Investigación FAN, Universidad Autónoma de Chile. [DOI pending]

## Use of AI

Claude (Anthropic, Opus 5.5) supported code design, literature search and consistency review. The research team made all design, scope and interpretation decisions; program outputs were checked with the controls described above.

## License

Code: MIT License (see `LICENSE`). Data files obtained from third parties remain subject to the terms of their original sources, listed under *Data availability*.
