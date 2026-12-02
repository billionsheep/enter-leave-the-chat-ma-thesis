#!/usr/bin/env python3
"""Deterministic verification script for Xi Cui's MA thesis workbook.

Pure Python 3 standard library (zero third-party dependencies).
Reads Xi_Cui_Methods_and_Results_Workbook.xlsx and verifies:
  1. Screening totals (Table 1) and four-dimension resolution counts
  2. Distinct NOW article counts (NOW text ID)
  3. One-way distributions (Tables 3-4, Figures 1-3) and verb-form counts
  4. Cross-tabulations (Tables 5-6, Referent x Polarity, Syntax x Referent, T + 0)
  5. Period trends (Figure 5 & Panel F: full, lemma-captured, first-lemma, AI-excluded)
  6. Regional subsamples and template-source attribution (Table 7, noting US is a subset of Non-IN)
  7. 26-record alternative-coding sensitivity check (Appendix C & Sensitivity sheet) + extended LEAVE T/R check
  8. Slot productivity controls: full-phrase NFKC, CN-only NFKC, head-lemma (verified against Records col. V),
     and 10,000 size-matched random subsamples of ENTER without replacement (n = 84, seed = 2025)
"""

from __future__ import annotations

import argparse
from collections import Counter
from math import comb
from pathlib import Path
import random
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile

NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

SUBSAMPLE_SEED = 2025
SUBSAMPLE_ITERATIONS = 10_000
SUBSAMPLE_SIZE = 84

# Deterministic CN head-lemma extraction rule matching Workbook Cross analysis Panel G:
#   - NFKC-normalise, strip, lowercase, collapse whitespace
#   - Keep non-CN fillers (PN, PR, NUM, U) intact
#   - For CN fillers: truncate before comma or post-modifying preposition/relativiser,
#     take the final alphanumeric token as the head noun, and apply English plural lemmatisation
POST_MOD_RE = re.compile(
    r"\b(?:of|in|on|for|with|from|to|at|by|about|that|which|who)\b"
)
IRREGULAR_PLURALS = {
    "men": "man",
    "women": "woman",
    "children": "child",
    "people": "person",
    "feet": "foot",
    "teeth": "tooth",
    "mice": "mouse",
    "geese": "goose",
}
INVARIANT_S_ENDINGS = ("ss", "us", "is", "ics", "news", "series", "species")

INTERNAL_VOICE_MARKERS = (
    "narrator",
    "columnist",
    "author",
    "music reviewer",
    "film reviewer",
    "unattributed prose",
)


def col_ref_to_index(cell_ref: str) -> int:
    match = re.match(r"([A-Z]+)", cell_ref)
    if not match:
        raise ValueError(f"Invalid cell reference: {cell_ref}")
    idx = 0
    for ch in match.group(1):
        idx = idx * 26 + (ord(ch) - 64)
    return idx - 1


def read_xlsx_sheets(xlsx_path: Path) -> dict[str, list[list[str]]]:
    """Parse all sheets of an .xlsx file using only zipfile and ElementTree."""
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            sst_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sst_root.findall(f"{NS_MAIN}si"):
                shared_strings.append(
                    "".join(t.text or "" for t in si.iter(f"{NS_MAIN}t"))
                )

        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_map = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in rels_root
            if "Id" in rel.attrib and "Target" in rel.attrib
        }

        sheets: dict[str, list[list[str]]] = {}
        for sheet_el in wb_root.findall(f".//{NS_MAIN}sheet"):
            name = sheet_el.attrib["name"]
            rid = sheet_el.attrib[f"{NS_REL}id"]
            target = rel_map[rid].lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target

            sheet_root = ET.fromstring(zf.read(target))
            parsed_rows: list[list[str]] = []
            for row_el in sheet_root.findall(f".//{NS_MAIN}sheetData/{NS_MAIN}row"):
                cells_by_col: dict[int, str] = {}
                max_col = -1
                for cell_el in row_el.findall(f"{NS_MAIN}c"):
                    ci = col_ref_to_index(cell_el.attrib["r"])
                    max_col = max(max_col, ci)
                    cell_type = cell_el.attrib.get("t", "")
                    v_el = cell_el.find(f"{NS_MAIN}v")
                    is_el = cell_el.find(f"{NS_MAIN}is")
                    if cell_type == "s" and v_el is not None and v_el.text is not None:
                        val = shared_strings[int(v_el.text)]
                    elif cell_type == "inlineStr" and is_el is not None:
                        val = "".join(t.text or "" for t in is_el.iter(f"{NS_MAIN}t"))
                    elif v_el is not None and v_el.text is not None:
                        val = v_el.text
                    else:
                        val = ""
                    cells_by_col[ci] = val
                row_list = [cells_by_col.get(i, "") for i in range(max_col + 1)]
                parsed_rows.append(row_list)
            sheets[name] = parsed_rows
        return sheets


def rows_to_dicts(rows: list[list[str]], header_row_idx: int = 0) -> list[dict[str, str]]:
    headers = rows[header_row_idx]
    out: list[dict[str, str]] = []
    for row in rows[header_row_idx + 1 :]:
        if not any(cell.strip() for cell in row):
            continue
        padded = row + [""] * max(0, len(headers) - len(row))
        out.append({headers[i]: padded[i] for i in range(len(headers))})
    return out


def norm_full(text: str) -> str:
    return re.sub(r"\s+", " ", unicodedata.normalize("NFKC", text or "").strip().lower())


def head_lemma(filler: str, syntax: str) -> str:
    s = norm_full(filler)
    if syntax != "CN":
        return s
    s = s.split(",")[0].strip() or s
    s = POST_MOD_RE.split(s)[0].strip() or s
    tokens = re.findall(r"[a-z0-9]+", s)
    if not tokens:
        return s
    w = tokens[-1]
    if w in IRREGULAR_PLURALS:
        return IRREGULAR_PLURALS[w]
    if len(w) > 4 and w.endswith("ies"):
        return w[:-3] + "y"
    if len(w) > 4 and w.endswith(("ches", "shes", "xes", "zes", "sses")):
        return w[:-2]
    if w.endswith(INVARIANT_S_ENDINGS):
        return w
    if len(w) > 3 and w.endswith("s"):
        return w[:-1]
    return w


def is_external_voice(voice_label: str) -> bool:
    vl = (voice_label or "").strip().lower()
    return not any(marker in vl for marker in INTERNAL_VOICE_MARKERS)


def pct(num: int, den: int) -> str:
    return f"{(100.0 * num / den):.1f}%" if den else "n/a"


def productivity_stats(items: list[str]) -> tuple[int, int, int, float, float]:
    n = len(items)
    counts = Counter(items)
    v = len(counts)
    v1 = sum(1 for c in counts.values() if c == 1)
    return n, v, v1, v / n, v1 / n


def empirical_summary(values: list[float]) -> tuple[float, float, float, float, float]:
    ordered = sorted(values)
    n = len(ordered)
    mean = sum(ordered) / n
    # Empirical 2.5th and 97.5th percentiles of the finite subsampling distribution
    q025 = ordered[int(0.025 * n)]
    q975 = ordered[int(0.975 * n) - 1]
    return mean, q025, q975, ordered[0], ordered[-1]


def hypergeometric_expected_productivity(items: list[str], k: int) -> tuple[float, float]:
    n = len(items)
    denom = comb(n, k)
    counts = Counter(items)
    exp_v = sum(1.0 - comb(n - c, k) / denom for c in counts.values())
    exp_v1 = sum(c * comb(n - c, k - 1) / denom for c in counts.values())
    return exp_v / k, exp_v1 / k


def period_of(now_date: str) -> str:
    yr = int(now_date[:4])
    if yr <= 2021:
        return "2019-2021"
    if yr <= 2024:
        return "2022-2024"
    return "2025"


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Deterministically reproduce and verify thesis workbook checks."
    )
    parser.add_argument(
        "workbook",
        nargs="?",
        default=str(Path(__file__).resolve().parent / "Xi_Cui_Methods_and_Results_Workbook.xlsx"),
        help="Path to Xi_Cui_Methods_and_Results_Workbook.xlsx",
    )
    args = parser.parse_args()
    xlsx_path = Path(args.workbook)
    if not xlsx_path.is_file():
        print(f"ERROR: Workbook not found: {xlsx_path}", file=sys.stderr)
        return 1

    sheets = read_xlsx_sheets(xlsx_path)
    expected_sheets = ["Results", "Cross analysis", "Decisions", "Sensitivity", "Records", "Verb forms"]
    assert list(sheets.keys()) == expected_sheets, f"Unexpected sheets: {list(sheets.keys())}"

    records = rows_to_dicts(sheets["Records"], header_row_idx=0)
    sensitivity = rows_to_dicts(sheets["Sensitivity"], header_row_idx=0)
    verb_header_idx = next(
        i for i, row in enumerate(sheets["Verb forms"]) if row and row[0] == "ID"
    )
    verb_rows = rows_to_dicts(sheets["Verb forms"], header_row_idx=verb_header_idx)

    print(f"Workbook: {xlsx_path.name}")
    print(f"Sheets verified ({len(sheets)}): {', '.join(sheets.keys())}")
    print("=" * 76)

    # 1. Table 1: Screening ledger
    assert len(records) == 1652, f"Expected 1652 records, got {len(records)}"
    status_order = [
        "Include",
        "Duplicate",
        "Hold",
        "Exclude literal",
        "Exclude mention",
        "Exclude other",
    ]
    expected_t1 = {
        "Include": (974, 84, 1058),
        "Duplicate": (99, 12, 111),
        "Hold": (40, 1, 41),
        "Exclude literal": (84, 217, 301),
        "Exclude mention": (31, 10, 41),
        "Exclude other": (27, 73, 100),
    }
    print("[1] Table 1: Screening Ledger (n = 1,652)")
    tot_e = tot_l = 0
    for st in status_order:
        ce = sum(1 for r in records if r["Family"] == "ENTER" and r["Main status"] == st)
        cl = sum(1 for r in records if r["Family"] == "LEAVE" and r["Main status"] == st)
        tot_e += ce
        tot_l += cl
        assert (ce, cl, ce + cl) == expected_t1[st], f"Table 1 mismatch for {st}: {(ce, cl, ce+cl)}"
        print(f"  {st:<18s} ENTER={ce:4d}  LEAVE={cl:3d}  Total={ce+cl:4d}")
    assert (tot_e, tot_l, tot_e + tot_l) == (1255, 397, 1652)
    print(f"  {'Saved candidates':<18s} ENTER={tot_e:4d}  LEAVE={tot_l:3d}  Total={tot_e+tot_l:4d}")

    included = [r for r in records if r["Main status"] == "Include"]
    ent = [r for r in included if r["Family"] == "ENTER"]
    lea = [r for r in included if r["Family"] == "LEAVE"]
    assert len(ent) == 974 and len(lea) == 84

    def is_four_resolved(r: dict[str, str]) -> bool:
        return r["Syntax"] != "U" and r["Referent"] != "U" and r["Function"] != "U" and r["Polarity"] != "?"

    res_e = sum(1 for r in ent if is_four_resolved(r))
    res_l = sum(1 for r in lea if is_four_resolved(r))
    assert (res_e, res_l, res_e + res_l) == (923, 77, 1000)
    print(f"  Four dimensions resolved: ENTER={res_e}/974 ({pct(res_e, 974)}), LEAVE={res_l}/84 ({pct(res_l, 84)}), Total=1,000/1,058 ({pct(1000, 1058)})")
    print()

    # 2. Distinct NOW articles
    print("[2] Distinct NOW Articles (NOW text ID)")
    ent_tids = Counter(r["NOW text ID"] for r in ent)
    lea_tids = Counter(r["NOW text ID"] for r in lea)
    ent_multi = {k: v for k, v in ent_tids.items() if v > 1}
    lea_multi = {k: v for k, v in lea_tids.items() if v > 1}
    shared_tids = set(ent_tids) & set(lea_tids)
    total_distinct_tids = len(set(ent_tids) | set(lea_tids))
    assert len(ent_tids) == 967 and len(ent_multi) == 5
    assert len(lea_tids) == 84 and len(lea_multi) == 0
    assert len(shared_tids) == 2 and total_distinct_tids == 1049
    print(f"  ENTER: 974 uses across {len(ent_tids)} distinct NOW articles ({len(ent_multi)} articles with >1 ENTER use: {dict(sorted(ent_multi.items()))})")
    print(f"  LEAVE:  84 uses across {len(lea_tids)} distinct NOW articles (0 articles with >1 LEAVE use)")
    print(f"  Combined: 1,058 uses across {total_distinct_tids} distinct NOW articles ({len(shared_tids)} articles contain both ENTER and LEAVE: {sorted(shared_tids)})")
    print()

    # 3. Tables 3-4 & Figures 1-3 + Verb forms
    print("[3] One-Way Distributions (Tables 3-4, Figures 1-3) & Verb Forms")
    exp_syntax = {"CN": (476, 55), "PN": (461, 18), "PR": (32, 11), "NUM": (3, 0), "U": (2, 0)}
    exp_ref = {"H": (380, 13), "G": (225, 14), "C": (100, 19), "A": (262, 38), "U": (7, 0)}
    exp_func = {"T": (569, 30), "R": (223, 29), "C": (162, 23), "B": (12, 1), "U": (8, 1)}
    exp_pol = {"+": (302, 21), "-": (151, 48), "0": (477, 8), "?": (44, 7)}

    for label, col, exp_map in [
        ("Table 3 (Syntax)", "Syntax", exp_syntax),
        ("Table 4 (Referent)", "Referent", exp_ref),
        ("Figure 2 (Function)", "Function", exp_func),
        ("Figure 3 (Polarity)", "Polarity", exp_pol),
    ]:
        parts = []
        for cat, (ee, el) in exp_map.items():
            ae = sum(1 for r in ent if r[col] == cat)
            al = sum(1 for r in lea if r[col] == cat)
            assert (ae, al) == (ee, el), f"{label} mismatch for {cat}: {(ae, al)} != {(ee, el)}"
            parts.append(f"{cat}:{ae}({pct(ae,974)})/{al}({pct(al,84)})")
        print(f"  {label:<20s} " + " | ".join(parts))

    # Verb forms check
    assert len(verb_rows) == 1058
    vf_ent = Counter((r["Surface form"], r["Verb / auxiliary category"]) for r in verb_rows if r["Family"] == "ENTER")
    vf_lea = Counter((r["Surface form"], r["Verb / auxiliary category"]) for r in verb_rows if r["Family"] == "LEAVE")
    assert sum(v for (sf, _), v in vf_ent.items() if sf == "entered") == 705
    assert vf_ent[("entered", "Present perfect (HAVE + entered)")] == 447
    assert vf_ent[("entered", "Simple past (no auxiliary)")] == 251
    assert vf_ent[("entered", "Past perfect (had + entered)")] == 5
    assert vf_ent[("entered", "After modal verb")] == 2
    assert sum(v for (sf, _), v in vf_ent.items() if sf == "enters") == 144
    assert sum(v for (sf, _), v in vf_ent.items() if sf == "enter") == 85
    assert sum(v for (sf, _), v in vf_ent.items() if sf == "entering") == 40
    assert sum(v for (sf, _), v in vf_lea.items() if sf == "left") == 72
    assert vf_lea[("left", "Present perfect (HAVE + left)")] == 35
    assert vf_lea[("left", "Simple past (no auxiliary)")] == 35
    assert vf_lea[("left", "Past perfect (had + left)")] == 2
    assert sum(v for (sf, _), v in vf_lea.items() if sf == "leave") == 7
    assert sum(v for (sf, _), v in vf_lea.items() if sf == "leaving") == 3
    assert sum(v for (sf, _), v in vf_lea.items() if sf == "leaves") == 2
    print("  Verb forms verified: ENTER entered=705 (447/251/5/2), enters=144, enter=85, entering=40; LEAVE left=72 (35/35/2), leave=7, leaving=3, leaves=2")
    print()

    # 4. Tables 5-6 & Cross-tabulations
    print("[4] Cross-Tabulations (Tables 5-6, Referent x Polarity, Syntax x Referent, T + 0)")
    exp_t5 = {
        ("ENTER", "T"): (569, 195, 69, 284, 21),
        ("ENTER", "R"): (223, 40, 63, 111, 9),
        ("ENTER", "C"): (162, 64, 12, 80, 6),
        ("ENTER", "B"): (12, 3, 6, 2, 1),
        ("ENTER", "U"): (8, 0, 1, 0, 7),
        ("LEAVE", "T"): (30, 12, 12, 5, 1),
        ("LEAVE", "R"): (29, 2, 24, 0, 3),
        ("LEAVE", "C"): (23, 7, 11, 3, 2),
        ("LEAVE", "B"): (1, 0, 1, 0, 0),
        ("LEAVE", "U"): (1, 0, 0, 0, 1),
    }
    for (fam, fn), exp in exp_t5.items():
        sub = [r for r in (ent if fam == "ENTER" else lea) if r["Function"] == fn]
        got = (
            len(sub),
            sum(1 for r in sub if r["Polarity"] == "+"),
            sum(1 for r in sub if r["Polarity"] == "-"),
            sum(1 for r in sub if r["Polarity"] == "0"),
            sum(1 for r in sub if r["Polarity"] == "?"),
        )
        assert got == exp, f"Table 5 mismatch for {fam} {fn}: {got} != {exp}"
    print("  Table 5 (Function x Polarity): all 10 rows verified (ENTER R neg=63/223=28.3%, T neg=69/569=12.1%; LEAVE R neg=24/29=82.8%, T neg=12/30=40.0%)")

    exp_t6 = {
        ("ENTER", "H"): (380, 163, 161, 43, 6, 7),
        ("ENTER", "G"): (225, 105, 54, 61, 4, 1),
        ("ENTER", "C"): (100, 80, 1, 18, 1, 0),
        ("ENTER", "A"): (262, 216, 7, 38, 1, 0),
        ("ENTER", "U"): (7, 5, 0, 2, 0, 0),
        ("LEAVE", "H"): (13, 8, 3, 2, 0, 0),
        ("LEAVE", "G"): (14, 3, 4, 6, 0, 1),
        ("LEAVE", "C"): (19, 8, 3, 8, 0, 0),
        ("LEAVE", "A"): (38, 11, 19, 7, 1, 0),
    }
    for (fam, ref), exp in exp_t6.items():
        sub = [r for r in (ent if fam == "ENTER" else lea) if r["Referent"] == ref]
        got = (
            len(sub),
            sum(1 for r in sub if r["Function"] == "T"),
            sum(1 for r in sub if r["Function"] == "R"),
            sum(1 for r in sub if r["Function"] == "C"),
            sum(1 for r in sub if r["Function"] == "B"),
            sum(1 for r in sub if r["Function"] == "U"),
        )
        assert got == exp, f"Table 6 mismatch for {fam} {ref}: {got} != {exp}"
    print("  Table 6 (Referent x Function): all 9 rows verified (ENTER A->T 82.4%, C->T 80.0%, R H+G 215/223=96.4%; LEAVE A->R 19/38=50.0%, 19/29=65.5% of R)")

    # Key Referent x Polarity & Syntax x Referent checks
    assert sum(1 for r in ent if r["Referent"] == "C" and r["Polarity"] == "+") == 56
    assert sum(1 for r in ent if r["Referent"] == "C" and r["Polarity"] == "-") == 5
    assert sum(1 for r in lea if r["Referent"] == "A" and r["Polarity"] == "-") == 26
    assert sum(1 for r in ent if r["Syntax"] == "PN" and r["Referent"] == "H") == 265
    assert sum(1 for r in lea if r["Syntax"] == "CN" and r["Referent"] == "A") == 34
    assert sum(1 for r in lea if r["Syntax"] == "PN" and r["Referent"] == "H") == 9

    # Non-evaluative topic management (T + 0) overall and by period in ENTER
    ent_t0_periods = {}
    for per in ("2019-2021", "2022-2024", "2025"):
        psub = [r for r in ent if period_of(r["NOW date"]) == per]
        ent_t0_periods[per] = (sum(1 for r in psub if r["Function"] == "T" and r["Polarity"] == "0"), len(psub))
    assert ent_t0_periods == {"2019-2021": (34, 158), "2022-2024": (137, 460), "2025": (113, 356)}
    print("  Non-evaluative topic management (T + 0): ENTER=284/974 (29.2%: 34/158=21.5%, 137/460=29.8%, 113/356=31.7%); LEAVE=5/84 (6.0%)")
    print()

    # 5. Period trends (Figure 5 & Panel F)
    print("[5] Temporal Distribution & Period Subsets (Figure 5 & Panel F)")
    ent_years = Counter(r["NOW date"][:4] for r in ent)
    lea_years = Counter(r["NOW date"][:4] for r in lea)
    assert [ent_years[str(y)] for y in range(2019, 2026)] == [2, 41, 115, 123, 139, 198, 356]
    assert [lea_years[str(y)] for y in range(2019, 2026)] == [1, 5, 6, 8, 17, 15, 32]

    subsets_f = {
        "All retained (n=974)": (
            ent,
            {
                "2019-2021": (158, 89, 28, 84, 46, 68),
                "2022-2024": (460, 182, 115, 265, 114, 231),
                "2025": (356, 109, 119, 220, 63, 178),
            },
        ),
        "Lemma-captured (n=971)": (
            [r for r in ent if r["ID"] not in {"P004", "P051", "P070"}],
            {
                "2019-2021": (157, 89, 28, 84, 46, 67),
                "2022-2024": (458, 181, 115, 263, 114, 231),
                "2025": (356, 109, 119, 220, 63, 178),
            },
        ),
        "First captured at lemma stage (n=670)": (
            [r for r in ent if r["ID"].startswith("V")],
            {
                "2019-2021": (97, 49, 18, 53, 30, 44),
                "2022-2024": (316, 111, 78, 171, 90, 162),
                "2025": (257, 77, 88, 157, 43, 128),
            },
        ),
        "AI-excluded (n=953)": (
            [r for r in ent if not re.search(r"\bai\b", r["Filler"], re.I)],
            {
                "2019-2021": (158, 89, 28, 84, 46, 68),
                "2022-2024": (453, 182, 108, 258, 114, 227),
                "2025": (342, 109, 105, 207, 63, 171),
            },
        ),
    }
    for sname, (srows, exp_periods) in subsets_f.items():
        for per, exp_tup in exp_periods.items():
            ps = [r for r in srows if period_of(r["NOW date"]) == per]
            got_tup = (
                len(ps),
                sum(1 for r in ps if r["Referent"] == "H"),
                sum(1 for r in ps if r["Referent"] == "A"),
                sum(1 for r in ps if r["Function"] == "T"),
                sum(1 for r in ps if r["Function"] == "R"),
                sum(1 for r in ps if r["Polarity"] == "0"),
            )
            assert got_tup == exp_tup, f"Panel F mismatch {sname} {per}: {got_tup} != {exp_tup}"
        print(f"  Verified {sname}")
    print()

    # 6. Table 7: Regional subsamples & Template-source attribution
    print("[6] Table 7: Regional Subsamples & Template-Source Attribution (Note: US is a subset of Non-IN)")
    for r in records:
        if r["Main status"] == "Include" and r["Polarity"] in ("+", "-"):
            assert r["Template source"] in ("External", "Narrative"), (
                f"Missing/invalid Template source on {r['ID']}: {r.get('Template source')!r}"
            )
        else:
            assert not r.get("Template source", "").strip(), (
                f"Unexpected Template source on {r['ID']}: {r.get('Template source')!r}"
            )

    exp_t7 = [
        ("US: ENTER", "ENTER", lambda r: r["Country"] == "US", (568, 247, 141, 314, 154, 90, 87, 19, 255)),
        ("US: LEAVE", "LEAVE", lambda r: r["Country"] == "US", (21, 3, 10, 8, 5, 8, 10, 7, 17)),
        ("Non-IN: ENTER", "ENTER", lambda r: r["Country"] != "IN", (928, 372, 240, 540, 218, 153, 140, 42, 427)),
        ("Non-IN: LEAVE", "LEAVE", lambda r: r["Country"] != "IN", (56, 11, 22, 25, 17, 14, 30, 21, 46)),
        ("IN: ENTER", "ENTER", lambda r: r["Country"] == "IN", (46, 8, 22, 29, 5, 9, 11, 1, 26)),
        ("IN: LEAVE", "LEAVE", lambda r: r["Country"] == "IN", (28, 2, 16, 5, 12, 9, 18, 13, 23)),
    ]
    for label, fam, pred, exp in exp_t7:
        sub = [r for r in (ent if fam == "ENTER" else lea) if pred(r)]
        ev = [r for r in sub if r["Polarity"] in ("+", "-")]
        ext = sum(1 for r in ev if r["Template source"] == "External")
        got = (
            len(sub),
            sum(1 for r in sub if r["Referent"] == "H"),
            sum(1 for r in sub if r["Referent"] == "A"),
            sum(1 for r in sub if r["Function"] == "T"),
            sum(1 for r in sub if r["Function"] == "R"),
            sum(1 for r in sub if r["Function"] == "C"),
            sum(1 for r in sub if r["Polarity"] == "-"),
            ext,
            len(ev),
        )
        assert got == exp, f"Table 7 mismatch for {label}: {got} != {exp}"
        n, h, a, t, resp, c, neg, ex_n, ev_n = got
        print(
            f"  {label:<14s} n={n:3d} | H={pct(h,n):>5s} A={pct(a,n):>5s} "
            f"T={pct(t,n):>5s} R={pct(resp,n):>5s} C={pct(c,n):>5s} -={pct(neg,n):>5s} | "
            f"Ext.template={ex_n}/{ev_n} ({pct(ex_n, ev_n)})"
        )
    # Overall attribution check (Template source vs. Voice stance holder)
    ent_ev = [r for r in ent if r["Polarity"] in ("+", "-")]
    lea_ev = [r for r in lea if r["Polarity"] in ("+", "-")]
    ent_ext = sum(1 for r in ent_ev if r["Template source"] == "External")
    lea_ext = sum(1 for r in lea_ev if r["Template source"] == "External")
    ent_rep_narr = sum(1 for r in ent_ev if r["Template source"] == "Narrative" and is_external_voice(r["Voice"]))
    lea_neu_int = sum(1 for r in lea if r["Polarity"] == "0" and not is_external_voice(r["Voice"]))
    assert (ent_ext, len(ent_ev)) == (43, 453)
    assert (lea_ext, len(lea_ev)) == (34, 69)
    assert ent_rep_narr == 57
    assert lea_neu_int == 8
    print(
        f"  Overall evaluated (+/-) Ext. template: ENTER={ent_ext}/453 ({pct(ent_ext,453)}), "
        f"LEAVE={lea_ext}/69 ({pct(lea_ext,69)}); ENTER journalist-framed external stance={ent_rep_narr}; neutral LEAVE narrative={lea_neu_int}/8"
    )
    print()

    # 7. 26-record alternative-coding sensitivity check
    print("[7] Alternative-Coding Sensitivity Check (26 Borderline Records; Appendix C)")
    assert len(sensitivity) == 26
    sens_map = {r["ID"]: r for r in sensitivity}
    assert len(sens_map) == 26
    changed_in_records = [r for r in records if r["Scenario change"].strip()]
    assert len(changed_in_records) == 26
    assert {r["ID"] for r in changed_in_records} == set(sens_map)

    for fam, exp_inc, exp_pos, exp_neg, exp_zero, exp_unk in [
        ("ENTER", 972, 289, 141, 477, 65),
        ("LEAVE", 83, 20, 46, 8, 9),
    ]:
        sc_inc = [r for r in records if r["Family"] == fam and r["Scenario status"] == "Include"]
        got = (
            len(sc_inc),
            sum(1 for r in sc_inc if r["Scenario polarity"] == "+"),
            sum(1 for r in sc_inc if r["Scenario polarity"] == "-"),
            sum(1 for r in sc_inc if r["Scenario polarity"] == "0"),
            sum(1 for r in sc_inc if r["Scenario polarity"] == "?"),
        )
        assert got == (exp_inc, exp_pos, exp_neg, exp_zero, exp_unk), f"Sensitivity mismatch {fam}: {got}"
        orig_neg = 151 if fam == "ENTER" else 48
        orig_n = 974 if fam == "ENTER" else 84
        print(
            f"  {fam}: n={orig_n}->{exp_inc}; neg={orig_neg}/{orig_n} ({pct(orig_neg,orig_n)}) "
            f"-> {exp_neg}/{exp_inc} ({pct(exp_neg,exp_inc)}); +={exp_pos}, 0={exp_zero}, ?={exp_unk}"
        )

    # Extended LEAVE T/+ -> R/+ boundary sensitivity check (§3.3)
    lea_r_base = [r for r in lea if r["Function"] == "R"]
    lea_r_neg = sum(1 for r in lea_r_base if r["Polarity"] == "-")
    for label, extra_ids, exp_neg, exp_den in [
        ("V0879 only", {"V0879"}, 24, 30),
        ("V0879+V0958+V1014", {"V0879", "V0958", "V1014"}, 24, 32),
        ("V0879+V0958+V1014+V1005", {"V0879", "V0958", "V1014", "V1005"}, 24, 33),
    ]:
        moved = [r for r in lea if r["ID"] in extra_ids]
        assert all(r["Function"] == "T" and r["Polarity"] == "+" for r in moved)
        tot_den = len(lea_r_base) + len(moved)
        assert (lea_r_neg, tot_den) == (exp_neg, exp_den)
        print(f"  LEAVE T->R boundary ({label}): R neg = {lea_r_neg}/{tot_den} ({pct(lea_r_neg, tot_den)})")
    print()

    # 8. Slot productivity controls + 10,000 subsamples
    print("[8] Slot Productivity Controls & 10,000 Random Subsamples (n = 84, without replacement)")
    for r in records:
        if r["Main status"] == "Include":
            expected_hl = head_lemma(r["Filler"], r["Syntax"])
            assert r.get("Head lemma") == expected_hl, (
                f"Head lemma mismatch on {r['ID']}: {r.get('Head lemma')!r} != {expected_hl!r}"
            )
        else:
            assert not r.get("Head lemma", "").strip(), (
                f"Unexpected Head lemma on {r['ID']}: {r.get('Head lemma')!r}"
            )
    print("  Verified per-record Head lemma column (1,058/1,058 Include rows match head_lemma())")
    ent_full = [norm_full(r["Filler"]) for r in ent]
    lea_full = [norm_full(r["Filler"]) for r in lea]
    ent_cn = [norm_full(r["Filler"]) for r in ent if r["Syntax"] == "CN"]
    lea_cn = [norm_full(r["Filler"]) for r in lea if r["Syntax"] == "CN"]
    ent_head = [head_lemma(r["Filler"], r["Syntax"]) for r in ent]
    lea_head = [head_lemma(r["Filler"], r["Syntax"]) for r in lea]

    ef = productivity_stats(ent_full)
    lf = productivity_stats(lea_full)
    ec = productivity_stats(ent_cn)
    lc = productivity_stats(lea_cn)
    eh = productivity_stats(ent_head)
    lh = productivity_stats(lea_head)

    assert (ef[0], ef[1], ef[2]) == (974, 906, 863) and f"{ef[3]:.3f}" == "0.930" and f"{ef[4]:.3f}" == "0.886"
    assert (lf[0], lf[1], lf[2]) == (84, 75, 70) and f"{lf[3]:.3f}" == "0.893" and f"{lf[4]:.3f}" == "0.833"
    assert (ec[0], ec[1], ec[2]) == (476, 455, 445) and f"{ec[3]:.3f}" == "0.956" and f"{ec[4]:.3f}" == "0.935"
    assert (lc[0], lc[1], lc[2]) == (55, 50, 48) and f"{lc[3]:.3f}" == "0.909" and f"{lc[4]:.3f}" == "0.873"
    assert (eh[0], eh[1], eh[2]) == (974, 826, 736) and f"{eh[3]:.3f}" == "0.848" and f"{eh[4]:.3f}" == "0.756"
    assert (lh[0], lh[1], lh[2]) == (84, 74, 68) and f"{lh[3]:.3f}" == "0.881" and f"{lh[4]:.3f}" == "0.810"

    print(f"  Full-phrase NFKC: ENTER n={ef[0]}, V={ef[1]}, V1={ef[2]}, TTR={ef[3]:.3f}, P={ef[4]:.3f} | LEAVE n={lf[0]}, V={lf[1]}, V1={lf[2]}, TTR={lf[3]:.3f}, P={lf[4]:.3f}")
    print(f"  CN-only NFKC:     ENTER n={ec[0]}, V={ec[1]}, V1={ec[2]}, TTR={ec[3]:.3f}, P={ec[4]:.3f} | LEAVE n={lc[0]}, V={lc[1]}, V1={lc[2]}, TTR={lc[3]:.3f}, P={lc[4]:.3f}")
    print(f"  Head-lemma:       ENTER n={eh[0]}, V={eh[1]}, V1={eh[2]}, TTR={eh[3]:.3f}, P={eh[4]:.3f} | LEAVE n={lh[0]}, V={lh[1]}, V1={lh[2]}, TTR={lh[3]:.3f}, P={lh[4]:.3f}")

    # Exact hypergeometric expectations (finite-population without replacement at n = 84)
    exp_full_ttr, exp_full_p = hypergeometric_expected_productivity(ent_full, SUBSAMPLE_SIZE)
    exp_head_ttr, exp_head_p = hypergeometric_expected_productivity(ent_head, SUBSAMPLE_SIZE)

    rng = random.Random(SUBSAMPLE_SEED)
    full_ttrs: list[float] = []
    full_ps: list[float] = []
    head_ttrs: list[float] = []
    head_ps: list[float] = []
    n_ent = len(ent)
    for _ in range(SUBSAMPLE_ITERATIONS):
        idxs = rng.sample(range(n_ent), SUBSAMPLE_SIZE)
        cf = Counter(ent_full[i] for i in idxs)
        ch = Counter(ent_head[i] for i in idxs)
        full_ttrs.append(len(cf) / SUBSAMPLE_SIZE)
        full_ps.append(sum(1 for c in cf.values() if c == 1) / SUBSAMPLE_SIZE)
        head_ttrs.append(len(ch) / SUBSAMPLE_SIZE)
        head_ps.append(sum(1 for c in ch.values() if c == 1) / SUBSAMPLE_SIZE)

    s_ft = empirical_summary(full_ttrs)
    s_fp = empirical_summary(full_ps)
    s_ht = empirical_summary(head_ttrs)
    s_hp = empirical_summary(head_ps)

    assert f"{s_ft[0]:.3f}" == "0.989", f"Full subsample mean TTR mismatch: {s_ft[0]:.5f}"
    assert f"{s_fp[0]:.3f}" == "0.979", f"Full subsample mean P mismatch: {s_fp[0]:.5f}"
    assert f"{s_ht[0]:.3f}" == "0.975", f"Head subsample mean TTR mismatch: {s_ht[0]:.5f}"
    assert f"{s_hp[0]:.3f}" == "0.954", f"Head subsample mean P mismatch: {s_hp[0]:.5f}"

    print(
        f"  ENTER {SUBSAMPLE_ITERATIONS:,} random subsamples without replacement "
        f"(n = {SUBSAMPLE_SIZE}, seed = {SUBSAMPLE_SEED}):"
    )
    print(
        "  (Intervals below are empirical 2.5%-97.5% subsampling distribution intervals "
        "and min-max ranges across draws, not population confidence intervals.)"
    )
    print(
        f"    Full-phrase TTR: mean={s_ft[0]:.3f} (exact E={exp_full_ttr:.3f}), "
        f"2.5%-97.5%=[{s_ft[1]:.3f}, {s_ft[2]:.3f}], min-max=[{s_ft[3]:.3f}, {s_ft[4]:.3f}]"
    )
    print(
        f"    Full-phrase P:   mean={s_fp[0]:.3f} (exact E={exp_full_p:.3f}), "
        f"2.5%-97.5%=[{s_fp[1]:.3f}, {s_fp[2]:.3f}], min-max=[{s_fp[3]:.3f}, {s_fp[4]:.3f}]"
    )
    print(
        f"    Head-lemma TTR:  mean={s_ht[0]:.3f} (exact E={exp_head_ttr:.3f}), "
        f"2.5%-97.5%=[{s_ht[1]:.3f}, {s_ht[2]:.3f}], min-max=[{s_ht[3]:.3f}, {s_ht[4]:.3f}]"
    )
    print(
        f"    Head-lemma P:    mean={s_hp[0]:.3f} (exact E={exp_head_p:.3f}), "
        f"2.5%-97.5%=[{s_hp[1]:.3f}, {s_hp[2]:.3f}], min-max=[{s_hp[3]:.3f}, {s_hp[4]:.3f}]"
    )
    print("=" * 76)
    print("ALL CHECKS PASSED SUCCESSFULLY.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
