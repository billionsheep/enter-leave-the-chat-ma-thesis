# Supplementary Materials: *Flexible Formulaic Patterns in English Internet Language: Entering and Leaving the Chat in English Online News*

Author: Xi Cui (LMU Munich, M.A. English Studies)  
Supervisor: Prof. Dr. Tobias Ungerer  
Version: **Workbook Rev10 / Thesis Rev12 (2026-12-02)**

## Contents

1. **`Xi_Cui_Methods_and_Results_Workbook.xlsx`** (six sheets, 5,566 dynamic formulas, 0 formula errors):
   - `Results`: Screening totals (`n = 1,652` saved candidates; `1,058` deduplicated nonliteral uses: `974 ENTER`, `84 LEAVE`), one-way profiles, NOW country counts, and 26-record alternative-coding sensitivity shifts.
   - `Cross analysis`: Panels A–G covering Function × Polarity (Table 5), Referent × Function (Table 6), Referent × Polarity, Syntax × Referent, Regional Subsamples (Table 7), Period Trends (2019–2025 with lemma-captured `n = 971`, first-lemma `n = 670`, and AI-excluded `n = 953` controls), Audited Head-Lemma & CN-Only Productivity Controls (`10,000` size-matched random subsamples of ENTER at `n = 84`, seed `2025`), Verb Auxiliaries, Conditional Template-Source Attribution (`n = 522` locally evaluated tokens), and Evaluated-Subset Polarity by Attribution Layer.
   - `Decisions`: Ten adjudication entries covering passage-level deduplication (`V0203 → V0187`), voice/target calibration (`P004`), two-layer attribution separation (`Template source` vs. `Voice`), the audited 531-CN head-lemma overhaul (99 corrections under 7 linguistic rules), the 15 symmetric `T/R/C/B` rule-alignment adjudications (`11 LEAVE`, `4 ENTER`), `P089` trope-boundary documentation, and the NOW country-code Indian-portal sensitivity check.
   - `Sensitivity`: Record-level rationales for the 26 borderline records in Appendix C.
   - `Records`: All `1,652` archived NOW candidates with eligibility status, deduplication links, four-dimensional codes, metadata, archived KWIC snippets, source URLs, `Template source` (col. U, for all `522` locally evaluated tokens), and audited `Head lemma` (col. V, for all `1,058` retained uses).
   - `Verb forms`: Morphological and auxiliary classification for all `1,058` retained uses.
2. **`CN_Head_Lemma_Audit_531.csv`**: Complete record-level audit trail for all `531` retained common-noun (`CN`) subjects (`476 ENTER`, `55 LEAVE`), recording original regex output, audited syntactic head lemma, change flag (`99` updated), and rule category.
3. **`reproduce_checks.py`**: Pure Python 3 standard-library verification script (zero third-party dependencies).

## Quick Verification

```bash
python3 reproduce_checks.py
```

The script deterministically reproduces and asserts all screening totals, distinct NOW article counts (`1,049`), one-way distributions, Tables 5–7, evaluated-subset polarity by attribution layer, period trend controls, Indian-portal exclusion checks (`Non-IN LEAVE` clean `n = 47`: `53.2%` negative, `36.8%` external attribution), the 26-record alternative-coding sensitivity check, 531/531 CN head-lemma verification, and `10,000` random subsamples without replacement (`seed = 2025`).
