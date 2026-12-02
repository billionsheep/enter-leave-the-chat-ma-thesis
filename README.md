# Supplementary Materials: *Flexible Formulaic Patterns in English Internet Language: Entering and Leaving the Chat in English Online News*

Author: Xi Cui (LMU Munich, M.A. English Studies)  
Supervisor: Prof. Dr. Tobias Ungerer  
Version: **Workbook Rev11 / Thesis Rev13 (2026-12-02)**

## Contents

1. **`Xi_Cui_Methods_and_Results_Workbook.xlsx`** (six sheets, 5,566 dynamic formulas, 0 formula errors):
   - `Results`: Screening totals (`n = 1,652` saved candidates; `1,058` deduplicated nonliteral uses: `974 ENTER`, `84 LEAVE`; `999` four-dimensionally resolved), one-way profiles, NOW country counts, and 26-record alternative-coding sensitivity shifts.
   - `Cross analysis`: Panels A–G covering Function × Polarity (Table 5), Referent × Function (Table 6), Referent × Polarity, Syntax × Referent, Regional Subsamples (Table 7), Period Trends (2019–2025 with lemma-captured `n = 971`, first-lemma `n = 670`, and AI-excluded `n = 953` controls), Audited Head-Lemma & CN-Only Productivity Controls (`10,000` size-matched random subsamples of ENTER at `n = 84`, seed `2025`, with empirical 2.5%–97.5% subsample quantile intervals), Verb Auxiliaries, Conditional Template-Source Attribution (`n = 522` locally evaluated tokens), and Evaluated-Subset Polarity by Attribution Layer.
   - `Decisions`: Twelve adjudication entries covering passage-level deduplication (`V0203 → V0187`), voice/target calibration (`P004`), two-layer attribution separation (`Template source` vs. `Voice`), the audited CN head-lemma overhaul (`529` retained CNs from the `531`-CN baseline), the 15 symmetric `T/R/C/B` rule-alignment adjudications (`11 LEAVE`, `4 ENTER`), `P089` trope-boundary and NOW Indian-portal URL checks (`9` Non-IN LEAVE records), mixed-coordination syntax reclassification (`V0068`, `V0118` -> `U`; `V0407` boundary check), and `V1015` source-headline documentation.
   - `Sensitivity`: Record-level rationales for the 26 borderline records in Appendix C.
   - `Records`: All `1,652` archived NOW candidates with eligibility status, deduplication links, four-dimensional codes, metadata, archived KWIC snippets, source URLs, `Template source` (col. U, for all `522` locally evaluated tokens), and audited `Head lemma` (col. V, for all `1,058` retained uses).
   - `Verb forms`: Morphological and auxiliary classification for all `1,058` retained uses.
2. **`CN_Head_Lemma_Audit_531.csv`**: Complete 531-row historical CN audit trail (`474` retained `ENTER` CNs + `55` retained `LEAVE` CNs = `529` CNs, plus `V0068` and `V0118` flagged `Syntax_Rev11 = U (mixed coordination)` with normalised full-phrase lemmas), recording original regex output, audited head lemma, change flag, and rule category.
3. **`Function_Recoding_15.csv`**: Record-level evidence table for all `15` symmetric `T/R/C/B` function recodings (`11 LEAVE`, `4 ENTER`), listing `ID`, `Family`, `Filler`, `Old_Function_Rev9`, `New_Function_Rev10`, `Polarity`, `Evidence_Cue_and_Rationale`, and `Source_URL`.
4. **`reproduce_checks.py`**: Pure Python 3 standard-library verification script (zero third-party dependencies).

## Quick Verification

```bash
python3 reproduce_checks.py
```

The script deterministically reproduces and asserts all screening totals, four-dimensionally resolved counts (`999/1,058`), distinct NOW article counts (`1,049`), one-way distributions (`CN = 474/974`, `U = 4/974`), Tables 5–7, evaluated-subset polarity by attribution layer, period trend controls, Indian-portal exclusion checks (`Non-IN LEAVE` clean `n = 47`: `53.2%` negative, `36.8%` external attribution), the 26-record alternative-coding sensitivity check, `15/15` records in `Function_Recoding_15.csv`, `531/531` audit rows in `CN_Head_Lemma_Audit_531.csv`, and `10,000` random subsamples without replacement (`seed = 2025`) including all four empirical 2.5%–97.5% quantile interval bounds verified against `Cross analysis!E77`.
