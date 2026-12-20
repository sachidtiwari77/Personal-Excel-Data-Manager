"""Local 'AI' prompt interpreter (English / Hindi / Hinglish).

It runs 100% on your computer with keyword rules - no data and no prompt is sent anywhere.
It only performs operations it really understands; for anything else it says so instead of guessing.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

import pandas as pd

from . import ops

# ----------------------------------------------------------------- column hints
HINTS = {
    "key": ["enrollment", "enrolment", "enrol", "enroll", "regno", "registration", "rollno", "studentid", "applicationno"],
    "district": ["district", "dist", "jila", "zila"],
    "college": ["collegecode", "clgcode", "collegename", "college", "institute"],
    "course": ["course", "program", "degree", "stream", "class"],
    "name": ["studentname", "candidatename", "name"],
}
CONCEPT_LABEL = {"m_key": "Enrollment / ID column in MASTER", "c_key": "Enrollment / ID column in CURRENT",
                 "district": "District column (Master)", "college": "College column (Master)",
                 "course": "Course column (Master)"}


def _n(s: str) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def suggest(concept: str, columns) -> list[str]:
    hints = HINTS["key" if concept in ("m_key", "c_key") else concept]
    found = []
    for h in hints:
        for c in columns:
            if h in _n(c) and c not in found:
                found.append(c)
    return found


# ----------------------------------------------------------------- planning
@dataclass
class Plan:
    intent: str
    title: str
    needs: list = field(default_factory=list)       # concepts needed from config
    needs_current: bool = True
    params: dict = field(default_factory=dict)


def _num(text: str, default: int) -> int:
    m = re.search(r"\b(\d{1,4})\b", text)
    return int(m.group(1)) if m else default


def parse(prompt: str) -> Plan | None:
    t = " " + prompt.lower().strip() + " "
    has = lambda *w: any(x in t for x in w)
    district = has("district", "जिला", "jila", "zila")
    college = has("college", "कॉलेज", "महाविद्यालय", "mahavidyalaya", "clg")
    course = has("course", " ba ", "bsc", "b.sc", "bcom", "b.com", "कोर्स")
    login = has("login", "log in", "logged", "लॉगिन")
    missing = has("missing", "not present", "absent", "not in ", "गायब", "gayab", "नहीं", "nahi", "without")
    master, current = has("master", "मास्टर"), has("current", "करंट", "portal")

    if has("duplicate", "डुप्लीकेट", "repeated"):
        return Plan("duplicates", "Duplicate records", ["m_key"], False)
    if missing and master and current:
        idx_m, idx_c = t.find("master"), t.find("current")
        # "present in master but missing in current"  vs  "present in current but missing in master"
        if has("present in current", "in current but", "new records") or (idx_c != -1 and idx_c < idx_m and not has("missing in current", "not in current")):
            return Plan("current_not_in_master", "Records in Current Data but missing in Master Data", ["m_key", "c_key"])
        return Plan("master_not_in_current", "Records in Master Data but missing in Current Data", ["m_key", "c_key"])
    if has("compare", "तुलना", "tulna", "match") and master and current:
        return Plan("compare", "Master vs Current comparison", ["m_key", "c_key"])
    if has("new records", "new students"):
        return Plan("current_not_in_master", "Records in Current Data but missing in Master Data", ["m_key", "c_key"])
    pct = re.search(r"(less than|below|under|kam|कम|<)\s*(\d{1,3})\s*(%|percent|प्रतिशत)?|(\d{1,3})\s*(%|percent)?\s*(से कम|se kam)", t)
    if college and login and pct:
        v = float(pct.group(2) or pct.group(4))
        return Plan("below_pct", f"Colleges with login below {v:g}%", ["m_key", "c_key", "college"], True, {"pct": v})
    if college and login and has("zero", " 0 ", "0%", "शून्य", "no login", "nobody", "none"):
        return Plan("zero_college", "Colleges with zero login", ["m_key", "c_key", "college"])
    if college and has("top", "highest", "best", "सबसे ज्यादा", "sabse zyada", "टॉप"):
        n = _num(t, 10)
        return Plan("top_college", f"Top {n} colleges by login %", ["m_key", "c_key", "college"], True, {"n": n})
    if college and has("bottom", "lowest", "worst", "least", "सबसे कम", "sabse kam"):
        n = _num(t, 10)
        return Plan("bottom_college", f"Bottom {n} colleges by login %", ["m_key", "c_key", "college"], True, {"n": n})
    if course and (login or has("total", "students")):
        return Plan("course_login", "Course-wise students and login %", ["m_key", "c_key", "course"])
    if district and college and has("student", "छात्र"):
        return Plan("district_summary", "District-wise colleges, students and login", ["m_key", "c_key", "district", "college"],
                    True, {"with_colleges": True})
    if district and (login or has("student", "total")):
        return Plan("district_login", "District-wise students and login", ["m_key", "c_key", "district"])
    if college and (login or has("student", "total")):
        return Plan("college_login", "College-wise students and login", ["m_key", "c_key", "college"])
    return None


SUPPORTED = [
    "Find total login students district-wise",
    "Show the top 10 colleges based on login percentage",
    "Show the bottom 10 colleges by login percentage",
    "Find all colleges where login percentage is zero",
    "Colleges with login less than 50%",
    "Compare Master Data with Current Data using Enrollment Number",
    "Find students present in Master Data but missing in Current Data",
    "Find students present in Current Data but missing in Master Data",
    "Calculate total BA, BSc and BCom students and their login percentages",
    "Show district-wise total colleges, total students and login students",
    "Find duplicate enrollment numbers",
    "जिला अनुसार कुल लॉगिन छात्र दिखाओ  /  district wise login students dikhao",
]


# ----------------------------------------------------------------- resolve + run
def unresolved(plan: Plan, cfg: dict, master: pd.DataFrame, current: pd.DataFrame | None):
    """Concepts that are not set (or whose column no longer exists). The UI must ask the user for these."""
    out = []
    for c in plan.needs:
        df = current if c == "c_key" else master
        val = cfg.get(c)
        if df is None or val in (None, "", "(not set)") or val not in df.columns:
            cols = list(df.columns) if df is not None else []
            sug = suggest(c, cols)
            out.append({"concept": c, "label": CONCEPT_LABEL[c], "options": sug + [x for x in cols if x not in sug],
                        "suggested": sug})
    return out


def run(plan: Plan, cfg: dict, master: pd.DataFrame, current: pd.DataFrame | None):
    """Execute a plan. Returns (summary_text, {sheet_name: DataFrame})."""
    pad = int(cfg.get("pad") or 0)
    m_on = [cfg["m_key"]]
    c_on = [cfg["c_key"]] if current is not None and cfg.get("c_key") else None
    lc, lv = cfg.get("login_col") if cfg.get("login_mode") == "column" else None, cfg.get("login_vals")
    i = plan.intent
    if i == "duplicates":
        res = {"Master duplicates": ops.duplicate_rows(master, m_on, pad)}
        if current is not None and c_on:
            res["Current duplicates"] = ops.duplicate_rows(current, c_on, pad)
        return " | ".join(f"{k}: {len(v):,} rows" for k, v in res.items()), res
    if current is None:
        raise ValueError("This request needs Current Data. Upload it in option 3 first.")
    if i == "compare":
        s = ops.compare_summary(master, current, m_on, c_on, pad)
        return "Compared using the selected ID columns.", {
            "Summary": s,
            "Matching (in both)": ops.present_in(master, current, m_on, c_on, pad),
            "Missing in Current": ops.not_in(master, current, m_on, c_on, pad),
            "New in Current": ops.not_in(current, master, c_on, m_on, pad)}
    if i == "master_not_in_current":
        r = ops.not_in(master, current, m_on, c_on, pad)
        return f"{len(r):,} Master records are not in Current Data.", {"Missing in Current": r}
    if i == "current_not_in_master":
        r = ops.not_in(current, master, c_on, m_on, pad)
        return f"{len(r):,} Current records are not in Master Data.", {"New in Current": r}
    flags = ops.login_flags(master, current, m_on, c_on, pad, lc, lv)
    if i == "course_login":
        r = ops.course_login(master, flags, cfg["course"])
        return "Course grouped as BA / BSc / BCom / Other from the selected column's text.", {"Course-wise": r}
    if i == "district_login":
        r = ops.group_login(master, flags, [cfg["district"]])
        return f"{len(r):,} districts.", {"District-wise": r}
    if i == "district_summary":
        r = ops.group_login(master, flags, [cfg["district"]], college_col=cfg["college"])
        return f"{len(r):,} districts. 'Total Colleges' = distinct values of the selected college column.", {"District-wise": r}
    g = ops.group_login(master, flags, [cfg["college"]])
    if i == "college_login":
        return f"{len(g):,} colleges.", {"College-wise": g}
    if i == "top_college":
        return "Ranked by Login %, ties by login count.", {"Top colleges": ops.rank_colleges(g, plan.params["n"], False)}
    if i == "bottom_college":
        return "Ranked by Login %, ties by login count.", {"Bottom colleges": ops.rank_colleges(g, plan.params["n"], True)}
    if i == "zero_college":
        r = ops.zero_login(g)
        return f"{len(r):,} colleges have zero logins.", {"Zero login colleges": r}
    if i == "below_pct":
        r = ops.below_pct(g, plan.params["pct"])
        return f"{len(r):,} colleges are below {plan.params['pct']:g}%.", {"Below threshold": r}
    raise ValueError("Unsupported request.")
