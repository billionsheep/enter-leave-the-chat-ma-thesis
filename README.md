# Supplementary Material: *Flexible Formulaic Patterns in English Internet Language: Entering and Leaving the Chat in English Online News*

**Author:** Xi Cui  
**Degree Programme:** M.A. English Studies, Ludwig-Maximilians-Universität München (Institut für Englische Philologie)  
**Supervisor:** Prof. Dr. Tobias Ungerer  

## Overview

This repository provides the supplementary dataset, descriptive results, and deterministic verification script accompanying the MA thesis *Flexible Formulaic Patterns in English Internet Language: Entering and Leaving the Chat in English Online News*. The study compares nonliteral uses of `[X ENTER the chat]` and `[X LEAVE the chat]` in English online news from the News on the Web corpus (NOW; Davies, 2016–), analysing 1,058 deduplicated nonliteral uses (974 `ENTER`, 84 `LEAVE`) screened from 1,652 archived concordances (2010–2025; retained tokens span 2019–2025 across 967 distinct `ENTER` articles and 84 distinct `LEAVE` articles).

## Contents

- **`Xi_Cui_Methods_and_Results_Workbook.xlsx`**: Master workbook containing all record-level eligibility, coding, morphological, and sensitivity decisions alongside the descriptive summaries reported in Chapters 3–5 and Appendices A–C.
- **`reproduce_checks.py`**: Pure Python 3 standard-library verification script (zero third-party dependencies) that reads `Xi_Cui_Methods_and_Results_Workbook.xlsx` directly and deterministically checks all reported tables, counts, sensitivity shifts, productivity metrics, and size-matched random subsamples.

### Sheet Guide (`Xi_Cui_Methods_and_Results_Workbook.xlsx`)

| Sheet | Contents | Corresponding Thesis Sections |
| :--- | :--- | :--- |
| `Results` | Screening totals (`n = 1,652`), retained counts (`n = 1,058`), one-way syntax, referent, discourse-function, polarity, NOW country, and alternative-coding sensitivity counts | Table 1, Tables 3–4, Figures 1–3, Section 4.1–4.4 |
| `Cross analysis` | Cross-tabulations of function × polarity (Panel A), referent × function (Panel B), referent × polarity (Panel C), syntax × referent (Panel D), regional subsamples (`US` as a subset of `Non-IN`, plus `IN`; Panel E), 2019–2025 period trends with lemma-query and AI-excluded controls (Panel F), and slot productivity controls (head-lemma, common-noun-only, and 10,000 random subsamples), verb auxiliaries, and two-layer template-source attribution (Panel G) | Tables 5–7, Figures 4–5, Section 4.1–4.4 |
| `Decisions` | Summary of representative eligibility, two-layer attribution (`Template source` vs. `Voice`), T/R/C/B priority & dual-target rules | Section 3.2–3.4 |
| `Sensitivity` | Record-level specification and rationale for all 26 alternative-coding sensitivity overrides (3 moved to `Hold`, 23 downgraded to unresolved polarity `?`) | Section 3.4, Section 4.4, Appendix C |
| `Records` | Full archived pool of 1,652 candidate records (`P001–P100`, `N001–N297`, `V0001–V1255`) with `ID`, `Family`, `Main status`, `Representative`, `Filler`, `Syntax`, `Referent`, `Function`, `Polarity`, `Voice` (stance holder), `Target`, `Country`, `NOW date`, `NOW text ID`, short `Archived context` window, `News URL`, sensitivity scenario columns, `Template source` (`External` vs. `Narrative` for all 522 `+/-` uses), and per-record `Head lemma` (for all 1,058 retained uses) | Section 3.1–3.4, Appendix A–C |
| `Verb forms` | Summary table and record-level morphological classification for all 1,058 retained uses (`entered`: 447 present perfect, 251 simple past, 5 past perfect, 2 after modal; `enters`: 144; `enter`: 85; `entering`: 40; `left`: 35 present perfect, 35 simple past, 2 past perfect; `leave`: 7; `leaving`: 3; `leaves`: 2), linked to `Records` by `ID` | Section 3.3, Section 4.1, Section 5.4 |

## Automated Verification (`reproduce_checks.py`)

Run the standalone verification script with Python 3 (no external packages required):

```bash
python3 reproduce_checks.py
```

The script reads `Xi_Cui_Methods_and_Results_Workbook.xlsx` in the same directory (or a custom path supplied as a command-line argument) and asserts every quantitative check reported in the thesis:

1. **Screening ledger and resolution counts** (Table 1: `1,652` candidates -> `1,058` retained, `111` repeat captures, `41` unresolved eligibility, `301` literal, `41` mentions, `100` other structures; `1,000` fully resolved across all four dimensions).
2. **Distinct NOW articles** (`NOW text ID`: `967` distinct articles for `ENTER`, with 5 containing more than one `ENTER` token; `84` distinct articles for `LEAVE`; `1,049` distinct articles combined).
3. **One-way and cross-tabulated distributions** (Tables 3–7, Figures 1–5, `Verb forms` counts, `T + 0` non-evaluative topic-management counts, regional subsamples, two-layer `Template source` shares `43/453` [9.5%] vs. `34/69` [49.3%], and Panel F period controls).
4. **Alternative-coding sensitivity checks** (all 26 record-level overrides on `Sensitivity` and `Records`, shifting negative shares from `151/974` [`15.5%`] to `141/972` [`14.5%`] for `ENTER` and from `48/84` [`57.1%`] to `46/83` [`55.4%`] for `LEAVE`, plus the extended LEAVE `T/+` to `R/+` boundary check on `V0879`, `V0958`, `V1014`, and `V1005`).
5. **Slot productivity controls and size-matched random subsampling**: full-phrase NFKC (`ENTER`: `906/863`, `TTR = 0.930`, `P = 0.886`; `LEAVE`: `75/70`, `TTR = 0.893`, `P = 0.833`), common-noun-only NFKC (`ENTER`: `455/445`, `TTR = 0.956`, `P = 0.935`; `LEAVE`: `50/48`, `TTR = 0.909`, `P = 0.873`), head-lemma (`ENTER`: `826/736`, `TTR = 0.848`, `P = 0.756`; `LEAVE`: `74/68`, `TTR = 0.881`, `P = 0.810`, verified row-by-row against `Records` column `Head lemma`), and `10,000` random subsamples of `ENTER` drawn without replacement at `n = 84` using fixed random seed `2025` (full-phrase mean `TTR = 0.989`, `P = 0.979`; head-lemma mean `TTR = 0.975`, `P = 0.954`, together with empirical 2.5%–97.5% subsampling distribution intervals and min–max ranges).

## Reproducing the Alternative-Coding Check Manually (Appendix C)

1. Open the `Records` sheet and filter `Main status = Include` (`n = 1,058`: 974 `ENTER`, 84 `LEAVE`).
2. Apply the 26 record-level overrides documented on the `Sensitivity` sheet (also reflected in `Scenario status` and `Scenario polarity` on `Records`).
3. Recalculating local evaluative polarity shares shifts the negative share from `151/974` (`15.5%`) to `141/972` (`14.5%`) for `ENTER` and from `48/84` (`57.1%`) to `46/83` (`55.4%`) for `LEAVE` (matching `Results` rows 31–35 and Section 4.4). Note that this check tests sensitivity of overall polarity shares to stricter eligibility and polarity thresholds; it does not estimate inter-coder agreement or alter discourse-function codes (`T`, `R`, `C`).

## Corpus Attribution and Data Availability

All concordance snippets, publication dates, country codes, NOW text IDs, and source URLs originate from the News on the Web corpus:

> Davies, M. (2016–). *Corpus of News on the Web (NOW)*. English-Corpora.org. https://www.english-corpora.org/now/

In line with corpus licensing and academic quotation practice, `Records` preserves only brief concordance windows and metadata necessary to verify eligibility, deduplication, and coding decisions rather than full news articles.
