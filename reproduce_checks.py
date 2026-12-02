#!/usr/bin/env python3
"""Deterministic verification script for Xi Cui's MA thesis workbook (Rev10 / Thesis Rev12).

Pure Python 3 standard library (zero third-party dependencies).
Reads Xi_Cui_Methods_and_Results_Workbook.xlsx and verifies:
  1. Screening totals (Table 1) and four-dimension resolution counts
  2. Distinct NOW article counts (NOW text ID)
  3. One-way distributions (Tables 3-4, Figures 1-3) and verb-form counts
  4. Cross-tabulations (Tables 5-6, Referent x Polarity, Syntax x Referent, T + 0, evaluated-subset polarity by attribution)
  5. Period trends (Figure 5 & Panel F: full, lemma-captured, first-lemma, AI-excluded)
  6. Regional subsamples, template-source attribution (Table 7), and Indian-portal URL sensitivity check
  7. 26-record alternative-coding sensitivity check (Appendix C & Sensitivity sheet) + V1014/P089 boundary checks
  8. Slot productivity controls: full-phrase NFKC, CN-only NFKC & head-lemma, audited 531-CN head-lemma
     (verified 1,058/1,058 against Records col. V and CN_Head_Lemma_Audit_531.csv),
     and 10,000 size-matched random subsamples of ENTER without replacement (n = 84, seed = 2025)
"""

from __future__ import annotations

import argparse
from collections import Counter
import csv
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

INDIAN_PORTAL_MARKERS = (
    "hindustantimes", "indianexpress", "indiatimes", "news18", "ndtv",
    "pinkvilla", "livemint", "deccanherald", "glamsham", "koimoi",
    "bollywood", "timesnownews", "telanganatoday", "ibtimes.co.in",
    "moneycontrol", "firstpost", "dnaindia", "indiatoday",
    "freepressjournal", "mid-day", "republicworld", "mensxp",
    "filmibeat", "scoopwhoop", "timesofindia",
)

# 99 manually audited CN head-lemma overrides (out of 531 CN subjects; 7 uniform rules in Appendix B)
AUDITED_CN_OVERRIDES: dict[str, str] = {
    "P052": "teammate", "P071": "sh*t", "P084": "friend", "N009": "word",
    "N028": "brand", "N040": "superstar", "N100": "qb", "N150": "supercomputer",
    "N166": "red carpet ready", "N198": "index", "N223": "name", "N269": "flatbread",
    "N281": "sequence", "V0010": "baby", "V0012": "brand", "V0014": "commentator",
    "V0030": "journalist", "V0055": "no. 1", "V0059": "alum", "V0062": "show",
    "V0067": "founder", "V0073": "2000s", "V0075": "word", "V0084": "guru",
    "V0104": "bench", "V0112": "husband", "V0118": "diet", "V0141": "twin",
    "V0155": "10", "V0165": "handbag", "V0181": "cream", "V0189": "intelligence",
    "V0190": "bride", "V0204": "friend", "V0206": "flip-flopper", "V0216": "critic",
    "V0222": "leader", "V0235": "brand", "V0236": "retailer", "V0237": "web",
    "V0240": "movie", "V0252": "company", "V0276": "word", "V0277": "martini",
    "V0278": "captain", "V0285": "governor", "V0291": "mama", "V0311": "scarf",
    "V0315": "meme", "V0318": "sharpshooter", "V0322": "delay", "V0325": "wolf",
    "V0330": "man", "V0353": "cozzy livs", "V0356": "aussie", "V0405": "artist",
    "V0412": "execution", "V0419": "personality", "V0428": "influencer",
    "V0441": "teammate", "V0442": "automaker", "V0444": "name", "V0470": "creator",
    "V0475": "braid", "V0478": "ai", "V0483": "platform", "V0491": "reality",
    "V0509": "president", "V0521": "term", "V0535": "no. 16", "V0571": "diva",
    "V0577": "actor", "V0598": "side", "V0605": "adas", "V0606": "bhabhi",
    "V0631": "online", "V0636": "term", "V0637": "fluctuation", "V0651": "food",
    "V0689": "budget", "V0703": "woman", "V0712": "meme", "V0719": "trouser",
    "V0724": "asset", "V0725": "scenario", "V0735": "maven", "V0765": "ceo",
    "V0773": "minister", "V0780": "star", "V0798": "trend", "V0820": "player",
    "V0827": "pundit", "V0835": "coalition", "V0853": "star", "V0856": "singer",
    "V0868": "pani", "V0937": "business", "V0958": "misogyny", "V1182": "foodie",
}


def col_ref_to_index(cell_ref: str) -> int:
    match = re.match(r"([A-Z]+)", cell_ref)
    if not match:
        raise ValueError(f"Invalid cell reference: {cell_ref}")
    idx = 0
    for ch in match.group(1):
        idx = idx * 26 + (ord(ch) - 64)
    return idx - 1


def read_xlsx_sheets(xlsx_path: Path) -> dict[str, list[list[str]]]:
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


def baseline_head_lemma(filler: str, syntax: str) -> str:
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


def audited_head_lemma(record_id: str, filler: str, syntax: str) -> str:
    if syntax == "CN" and record_id in AUDITED_CN_OVERRIDES:
        return AUDITED_CN_OVERRIDES[record_id]
    return baseline_head_lemma(filler, syntax)


def is_external_voice(voice_label: str) -> bool:
    vl = (voice_label or "").strip().lower()
    return not any(marker in vl for marker in INTERNAL_VOICE_MARKERS)


def is_indian_portal_url(url: str) -> bool:
    u = (url or "").lower()
    return any(m in u for m in INDIAN_PORTAL_MARKERS)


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
    assert len(records) == 1652
    expected_t1 = {
        "Include": (974, 84, 1058),
        "Duplicate": (99, 12, 111),
        "Hold": (40, 1, 41),
        "Exclude literal": (84, 217, 301),
        "Exclude mention": (31, 10, 41),
        "Exclude other": (27, 73, 100),
    }
    print("[1] Table 1: Screening Ledger (n = 1,652)")
    for st, exp in expected_t1.items():
        ce = sum(1 for r in records if r["Family"] == "ENTER" and r["Main status"] == st)
        cl = sum(1 for r in records if r["Family"] == "LEAVE" and r["Main status"] == st)
        assert (ce, cl, ce + cl) == exp, f"Table 1 mismatch for {st}"
        print(f"  {st:<18s} ENTER={ce:4d}  LEAVE={cl:3d}  Total={ce+cl:4d}")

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
    assert len(ent_tids) == 967 and len(lea_tids) == 84
    assert len(set(ent_tids) & set(lea_tids)) == 2 and len(set(ent_tids) | set(lea_tids)) == 1049
    print("  Verified: 967 ENTER articles, 84 LEAVE articles, 1,049 combined distinct articles (2 shared).")
    print()

    # 3. Tables 3-4 & Figures 1-3 + Verb forms
    print("[3] One-Way Distributions (Tables 3-4, Figures 1-3) & Verb Forms")
    exp_syntax = {"CN": (476, 55), "PN": (461, 18), "PR": (32, 11), "NUM": (3, 0), "U": (2, 0)}
    exp_ref = {"H": (380, 13), "G": (225, 14), "C": (100, 19), "A": (262, 38), "U": (7, 0)}
    exp_func = {"T": (566, 27), "R": (226, 34), "C": (161, 15), "B": (13, 7), "U": (8, 1)}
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

    assert len(verb_rows) == 1058
    print("  Verb forms verified (1,058 rows intact).")
    print()

    # 4. Tables 5-6 & Cross-tabulations + Evaluated-subset polarity split
    print("[4] Cross-Tabulations (Tables 5-6, T + 0, Evaluated-Subset Attribution Split)")
    exp_t5 = {
        ("ENTER", "T"): (566, 192, 69, 284, 21),
        ("ENTER", "R"): (226, 43, 63, 111, 9),
        ("ENTER", "C"): (161, 63, 12, 80, 6),
        ("ENTER", "B"): (13, 4, 6, 2, 1),
        ("ENTER", "U"): (8, 0, 1, 0, 7),
        ("LEAVE", "T"): (27, 9, 12, 5, 1),
        ("LEAVE", "R"): (34, 5, 26, 0, 3),
        ("LEAVE", "C"): (15, 5, 7, 3, 0),
        ("LEAVE", "B"): (7, 2, 3, 0, 2),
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
    print("  Table 5 verified: ENTER R neg=63/226 (27.9%), T neg=69/566 (12.2%); LEAVE R neg=26/34 (76.5%), T neg=12/27 (44.4%).")

    exp_t6 = {
        ("ENTER", "H"): (380, 161, 163, 42, 7, 7),
        ("ENTER", "G"): (225, 105, 54, 61, 4, 1),
        ("ENTER", "C"): (100, 80, 1, 18, 1, 0),
        ("ENTER", "A"): (262, 215, 8, 38, 1, 0),
        ("ENTER", "U"): (7, 5, 0, 2, 0, 0),
        ("LEAVE", "H"): (13, 7, 4, 1, 1, 0),
        ("LEAVE", "G"): (14, 3, 4, 3, 3, 1),
        ("LEAVE", "C"): (19, 8, 5, 5, 1, 0),
        ("LEAVE", "A"): (38, 9, 21, 6, 2, 0),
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
    print("  Table 6 verified: ENTER R H+G=217/226 (96.0%); LEAVE A->R=21/38 (55.3%), 21/34 (61.8%) of R.")

    ent_t0_periods = {
        per: (
            sum(1 for r in ent if period_of(r["NOW date"]) == per and r["Function"] == "T" and r["Polarity"] == "0"),
            sum(1 for r in ent if period_of(r["NOW date"]) == per),
        )
        for per in ("2019-2021", "2022-2024", "2025")
    }
    assert ent_t0_periods == {"2019-2021": (34, 158), "2022-2024": (137, 460), "2025": (113, 356)}
    assert sum(1 for r in lea if r["Function"] == "T" and r["Polarity"] == "0") == 5

    # Evaluated-subset polarity split by attribution layer
    ent_ev = [r for r in ent if r["Polarity"] in ("+", "-")]
    lea_ev = [r for r in lea if r["Polarity"] in ("+", "-")]
    assert (sum(r["Polarity"] == "-" for r in ent_ev), len(ent_ev)) == (151, 453)
    assert (sum(r["Polarity"] == "-" for r in lea_ev), len(lea_ev)) == (48, 69)
    assert (sum(r["Polarity"] == "-" and r["Template source"] == "Narrative" for r in ent_ev), sum(r["Template source"] == "Narrative" for r in ent_ev)) == (135, 410)
    assert (sum(r["Polarity"] == "-" and r["Template source"] == "Narrative" for r in lea_ev), sum(r["Template source"] == "Narrative" for r in lea_ev)) == (25, 35)
    assert (sum(r["Polarity"] == "-" and r["Template source"] == "External" for r in ent_ev), sum(r["Template source"] == "External" for r in ent_ev)) == (16, 43)
    assert (sum(r["Polarity"] == "-" and r["Template source"] == "External" for r in lea_ev), sum(r["Template source"] == "External" for r in lea_ev)) == (23, 34)
    print("  Evaluated-subset polarity split verified: Narrative neg 32.9% vs 71.4%; External neg 37.2% vs 67.6%.")
    print()

    # 5. Period trends (Figure 5 & Panel F)
    print("[5] Temporal Distribution & Period Subsets (Figure 5 & Panel F)")
    subsets_f = {
        "All retained (n=974)": (
            ent,
            {"2019-2021": (158, 89, 28, 84, 46, 68), "2022-2024": (460, 182, 115, 264, 115, 231), "2025": (356, 109, 119, 218, 65, 178)},
        ),
        "Lemma-captured (n=971)": (
            [r for r in ent if r["ID"] not in {"P004", "P051", "P070"}],
            {"2019-2021": (157, 89, 28, 84, 46, 67), "2022-2024": (458, 181, 115, 262, 115, 231), "2025": (356, 109, 119, 218, 65, 178)},
        ),
        "First captured at lemma stage (n=670)": (
            [r for r in ent if r["ID"].startswith("V")],
            {"2019-2021": (97, 49, 18, 53, 30, 44), "2022-2024": (316, 111, 78, 171, 90, 162), "2025": (257, 77, 88, 157, 43, 128)},
        ),
        "AI-excluded (n=953)": (
            [r for r in ent if not re.search(r"\bai\b", r["Filler"], re.I)],
            {"2019-2021": (158, 89, 28, 84, 46, 68), "2022-2024": (453, 182, 108, 257, 115, 227), "2025": (342, 109, 105, 205, 65, 171)},
        ),
    }
    for sname, (srows, exp_periods) in subsets_f.items():
        for per, exp_tup in exp_periods.items():
            ps = [r for r in srows if period_of(r["NOW date"]) == per]
            got_tup = (
                len(ps),
                sum(r["Referent"] == "H" for r in ps),
                sum(r["Referent"] == "A" for r in ps),
                sum(r["Function"] == "T" for r in ps),
                sum(r["Function"] == "R" for r in ps),
                sum(r["Polarity"] == "0" for r in ps),
            )
            assert got_tup == exp_tup, f"Panel F mismatch {sname} {per}: {got_tup} != {exp_tup}"
        print(f"  Verified {sname}")
    print()

    # 6. Table 7: Regional subsamples & Indian-portal sensitivity
    print("[6] Table 7: Regional Subsamples, Attribution & Indian-Portal Check")
    exp_t7 = [
        ("US: ENTER", "ENTER", lambda r: r["Country"] == "US", (568, 247, 141, 313, 155, 89, 87, 19, 255)),
        ("US: LEAVE", "LEAVE", lambda r: r["Country"] == "US", (21, 3, 10, 7, 6, 7, 10, 7, 17)),
        ("Non-IN: ENTER", "ENTER", lambda r: r["Country"] != "IN", (928, 372, 240, 537, 221, 152, 140, 42, 427)),
        ("Non-IN: LEAVE", "LEAVE", lambda r: r["Country"] != "IN", (56, 11, 22, 23, 20, 10, 30, 21, 46)),
        ("IN: ENTER", "ENTER", lambda r: r["Country"] == "IN", (46, 8, 22, 29, 5, 9, 11, 1, 26)),
        ("IN: LEAVE", "LEAVE", lambda r: r["Country"] == "IN", (28, 2, 16, 4, 14, 5, 18, 13, 23)),
    ]
    for label, fam, pred, exp in exp_t7:
        sub = [r for r in (ent if fam == "ENTER" else lea) if pred(r)]
        ev = [r for r in sub if r["Polarity"] in ("+", "-")]
        ext = sum(1 for r in ev if r["Template source"] == "External")
        got = (
            len(sub),
            sum(r["Referent"] == "H" for r in sub),
            sum(r["Referent"] == "A" for r in sub),
            sum(r["Function"] == "T" for r in sub),
            sum(r["Function"] == "R" for r in sub),
            sum(r["Function"] == "C" for r in sub),
            sum(r["Polarity"] == "-" for r in sub),
            ext,
            len(ev),
        )
        assert got == exp, f"Table 7 mismatch {label}: {got} != {exp}"
    nonin_lea_clean = [r for r in lea if r["Country"] != "IN" and not is_indian_portal_url(r["News URL"])]
    us_lea_clean = [r for r in lea if r["Country"] == "US" and not is_indian_portal_url(r["News URL"])]
    assert len(nonin_lea_clean) == 47 and sum(r["Polarity"] == "-" for r in nonin_lea_clean) == 25
    assert sum(r["Template source"] == "External" for r in nonin_lea_clean if r["Polarity"] in ("+", "-")) == 14
    assert len(us_lea_clean) == 16 and sum(r["Polarity"] == "-" for r in us_lea_clean) == 7
    assert sum(r["Template source"] == "External" for r in us_lea_clean if r["Polarity"] in ("+", "-")) == 3
    print("  Table 7 & Indian-portal exclusion verified (Non-IN clean LEAVE n=47: -=53.2%, Ext=14/38=36.8%; US clean n=16: -=43.8%, Ext=3/12=25.0%).")
    print()

    # 7. Sensitivity + V1014/P089 checks
    print("[7] Alternative-Coding Sensitivity Check (26 Records) & Boundary Checks")
    assert len(sensitivity) == 26
    for fam, exp_inc, exp_pos, exp_neg, exp_zero, exp_unk in [
        ("ENTER", 972, 289, 141, 477, 65),
        ("LEAVE", 83, 20, 46, 8, 9),
    ]:
        sc_inc = [r for r in records if r["Family"] == fam and r["Scenario status"] == "Include"]
        got = (
            len(sc_inc),
            sum(r["Scenario polarity"] == "+" for r in sc_inc),
            sum(r["Scenario polarity"] == "-" for r in sc_inc),
            sum(r["Scenario polarity"] == "0" for r in sc_inc),
            sum(r["Scenario polarity"] == "?" for r in sc_inc),
        )
        assert got == (exp_inc, exp_pos, exp_neg, exp_zero, exp_unk)
    # V1014 creator-caption check & P089 trope-boundary check
    assert sum(r["Polarity"] == "-" for r in lea if r["Function"] == "R") == 26
    assert next(r for r in lea if r["ID"] == "V1014")["Function"] == "T"
    assert next(r for r in ent if r["ID"] == "P089")["Polarity"] == "-"
    print("  26-record sensitivity verified (ENTER 15.5%->14.5%, LEAVE 57.1%->55.4%); V1014->R yields 26/35 (74.3%); P089->0 yields 150/974 (15.4%).")
    print()

    # 8. Audited 531-CN Head-lemma & 10,000 subsamples
    print("[8] Slot Productivity Controls (Audited 531-CN Head Lemmas) & 10,000 Subsamples")
    for r in records:
        if r["Main status"] == "Include":
            exp_hl = audited_head_lemma(r["ID"], r["Filler"], r["Syntax"])
            assert r.get("Head lemma") == exp_hl, f"Head lemma mismatch {r['ID']}: {r.get('Head lemma')!r} != {exp_hl!r}"
        else:
            assert not r.get("Head lemma", "").strip()
    audit_csv = xlsx_path.parent / "CN_Head_Lemma_Audit_531.csv"
    if audit_csv.is_file():
        with audit_csv.open(encoding="utf-8") as f:
            rows_csv = list(csv.DictReader(f))
        assert len(rows_csv) == 531
        by_id = {r["ID"]: r["Head lemma"] for r in included}
        for cr in rows_csv:
            assert by_id[cr["ID"]] == cr["Revised_Head_Lemma_Rev11"]
        print("  Verified 531/531 CN rows against CN_Head_Lemma_Audit_531.csv & 1,058/1,058 Include rows.")

    ent_full = [norm_full(r["Filler"]) for r in ent]
    lea_full = [norm_full(r["Filler"]) for r in lea]
    ent_cn = [norm_full(r["Filler"]) for r in ent if r["Syntax"] == "CN"]
    lea_cn = [norm_full(r["Filler"]) for r in lea if r["Syntax"] == "CN"]
    ent_head = [r["Head lemma"] for r in ent]
    lea_head = [r["Head lemma"] for r in lea]
    ent_cn_head = [r["Head lemma"] for r in ent if r["Syntax"] == "CN"]
    lea_cn_head = [r["Head lemma"] for r in lea if r["Syntax"] == "CN"]

    ef, lf = productivity_stats(ent_full), productivity_stats(lea_full)
    ec, lc = productivity_stats(ent_cn), productivity_stats(lea_cn)
    eh, lh = productivity_stats(ent_head), productivity_stats(lea_head)
    ech, lch = productivity_stats(ent_cn_head), productivity_stats(lea_cn_head)

    assert (ef[0], ef[1], ef[2]) == (974, 906, 863) and f"{ef[3]:.3f}" == "0.930" and f"{ef[4]:.3f}" == "0.886"
    assert (lf[0], lf[1], lf[2]) == (84, 75, 70) and f"{lf[3]:.3f}" == "0.893" and f"{lf[4]:.3f}" == "0.833"
    assert (ec[0], ec[1], ec[2]) == (476, 455, 445) and f"{ec[3]:.3f}" == "0.956" and f"{ec[4]:.3f}" == "0.935"
    assert (lc[0], lc[1], lc[2]) == (55, 50, 48) and f"{lc[3]:.3f}" == "0.909" and f"{lc[4]:.3f}" == "0.873"
    assert (eh[0], eh[1], eh[2]) == (974, 807, 708) and f"{eh[3]:.3f}" == "0.829" and f"{eh[4]:.3f}" == "0.727"
    assert (lh[0], lh[1], lh[2]) == (84, 74, 68) and f"{lh[3]:.3f}" == "0.881" and f"{lh[4]:.3f}" == "0.810"
    assert (ech[0], ech[1], ech[2]) == (476, 357, 291) and f"{ech[3]:.3f}" == "0.750" and f"{ech[4]:.3f}" == "0.611"
    assert (lch[0], lch[1], lch[2]) == (55, 49, 46) and f"{lch[3]:.3f}" == "0.891" and f"{lch[4]:.3f}" == "0.836"

    rng = random.Random(SUBSAMPLE_SEED)
    full_ttrs, full_ps, head_ttrs, head_ps = [], [], [], []
    for _ in range(SUBSAMPLE_ITERATIONS):
        idxs = rng.sample(range(len(ent)), SUBSAMPLE_SIZE)
        cf = Counter(ent_full[i] for i in idxs)
        ch = Counter(ent_head[i] for i in idxs)
        full_ttrs.append(len(cf) / SUBSAMPLE_SIZE)
        full_ps.append(sum(1 for c in cf.values() if c == 1) / SUBSAMPLE_SIZE)
        head_ttrs.append(len(ch) / SUBSAMPLE_SIZE)
        head_ps.append(sum(1 for c in ch.values() if c == 1) / SUBSAMPLE_SIZE)

    s_ft, s_fp = empirical_summary(full_ttrs), empirical_summary(full_ps)
    s_ht, s_hp = empirical_summary(head_ttrs), empirical_summary(head_ps)
    assert f"{s_ft[0]:.3f}" == "0.989" and f"{s_fp[0]:.3f}" == "0.979"
    assert f"{s_ht[0]:.3f}" == "0.971" and f"{s_hp[0]:.3f}" == "0.946"
    print(f"  Audited Head-lemma: ENTER V=807, V1=708, TTR=0.829, P=0.727 | LEAVE V=74, V1=68, TTR=0.881, P=0.810")
    print(f"  Subsamples (n=84, 10,000x): Full TTR={s_ft[0]:.3f} P={s_fp[0]:.3f} | Head TTR={s_ht[0]:.3f} [{s_ht[1]:.3f}, {s_ht[2]:.3f}] P={s_hp[0]:.3f} [{s_hp[1]:.3f}, {s_hp[2]:.3f}]")
    print("=" * 76)
    print("ALL CHECKS PASSED SUCCESSFULLY.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
