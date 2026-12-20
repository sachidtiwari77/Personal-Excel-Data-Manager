"""All data operations. Pure pandas - no UI code, no network."""
from __future__ import annotations

import re

import numpy as np
import pandas as pd

BLANKS = {"", "NAN", "NONE", "NULL", "NAT", "<NA>"}
ERROR_TOKENS = {"#N/A", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!", "ERR", "ERROR"}
CONDITION_OPS = ["=", "≠", ">", "<", "≥", "≤", "contains", "starts with", "is blank", "is not blank"]
LABEL_MATCHED, LABEL_LEFT, LABEL_RIGHT = "Matched", "Only in Master", "Only in Current"


# ------------------------------------------------------------------ keys
def norm_key(s: pd.Series, pad: int = 0) -> pd.Series:
    """Normalise IDs for matching: trim, drop Excel's trailing '.0', collapse spaces, upper-case.
    Leading zeros are KEPT. If pad>0, all-digit values are left-padded with zeros to that width."""
    x = s.fillna("").astype(str).str.strip()
    x = x.str.replace(r"^(\d+)\.0+$", r"\1", regex=True)
    x = x.str.replace(r"\s+", " ", regex=True).str.upper()
    if pad and pad > 0:
        digits = x.str.fullmatch(r"\d+")
        x = x.where(~digits, x.str.zfill(int(pad)))
    return x.where(~x.isin(BLANKS), np.nan)


def composite_key(df: pd.DataFrame, cols: list[str], pad: int = 0) -> pd.Series:
    if not cols:
        raise ValueError("Select at least one matching column.")
    for c in cols:
        if c not in df.columns:
            raise ValueError(f"Column '{c}' not found.")
    key = norm_key(df[cols[0]], pad)
    for c in cols[1:]:
        key = key + "|" + norm_key(df[c], pad)
    return key


def to_num(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s.fillna("").astype(str).str.replace(",", "", regex=False).str.strip(), errors="coerce")


# ------------------------------------------------------------------ conditions
def cond_mask(df: pd.DataFrame, col: str, op: str, val: str) -> pd.Series:
    sv = df[col].fillna("").astype(str).str.strip()
    if op == "is blank":
        return sv.eq("")
    if op == "is not blank":
        return sv.ne("")
    val = "" if val is None else str(val).strip()
    if op in ("=", "≠"):
        eq = sv.str.casefold() == val.casefold()
        try:
            eq = eq | (to_num(df[col]) == float(val.replace(",", "")))
        except ValueError:
            pass
        return eq if op == "=" else ~eq
    if op in (">", "<", "≥", "≤"):
        try:
            v = float(val.replace(",", ""))
        except ValueError:
            raise ValueError(f"'{val}' is not a number (needed for '{op}').")
        n = to_num(df[col])
        return {">": n > v, "<": n < v, "≥": n >= v, "≤": n <= v}[op].fillna(False)
    if op == "contains":
        return sv.str.contains(re.escape(val), case=False, regex=True)
    if op == "starts with":
        return sv.str.casefold().str.startswith(val.casefold())
    raise ValueError(f"Unknown condition '{op}'")


def apply_conditions(df: pd.DataFrame, conds: list[tuple]) -> pd.Series:
    mask = pd.Series(True, index=df.index)
    for col, op, val in conds:
        mask &= cond_mask(df, col, op, val)
    return mask


# ------------------------------------------------------------------ lookups / joins
def merge_tables(left, right, left_on, right_on, how="left", pad=0, right_cols=None,
                 suffix=" (Current)", status_name="Match Status"):
    """XLOOKUP-style join on normalised (composite) keys. First match wins on the right side.
    Returns (dataframe, info). how: left | inner | outer."""
    if not left_on or len(left_on) != len(right_on):
        raise ValueError("Choose the same number of matching columns on both sides.")
    L = left.reset_index(drop=True)
    R = right.reset_index(drop=True)
    lk = composite_key(L, left_on, pad)
    rk = composite_key(R, right_on, pad)
    rc = list(right_cols) if right_cols is not None else list(R.columns)
    if how == "outer":
        rc = list(dict.fromkeys(rc + list(right_on)))
    R = R[rc].copy()
    ren = {c: c + suffix for c in R.columns if c in L.columns}
    R = R.rename(columns=ren)
    L2 = L.copy()
    L2["__k"] = lk.where(lk.notna(), pd.Series([f"__L{i}" for i in range(len(L))], index=L.index))
    R["__k"] = rk.where(rk.notna(), pd.Series([f"__R{i}" for i in range(len(R))], index=R.index))
    dups = int(R["__k"].duplicated().sum())
    R = R.drop_duplicates("__k", keep="first")
    out = L2.merge(R, on="__k", how=how, indicator=True)
    status = out.pop("_merge").astype(str).map({"both": LABEL_MATCHED, "left_only": LABEL_LEFT, "right_only": LABEL_RIGHT})
    out = out.drop(columns="__k")
    if how == "outer":
        m = status == LABEL_RIGHT
        for lc, rc_ in zip(left_on, right_on):
            out.loc[m, lc] = out.loc[m, ren.get(rc_, rc_)]
    out[status_name] = status
    return out, {"duplicate_keys_in_lookup_table_ignored": dups}


def lookup(A, B, a_on, b_on, return_cols, pad=0, not_found="#N/A", suffix=" (Lookup)"):
    """VLOOKUP / XLOOKUP / INDEX-MATCH: add return_cols from B to A (first match). Adds 'Lookup Status'."""
    if not return_cols:
        raise ValueError("Select at least one column to return.")
    out, info = merge_tables(A, B, a_on, b_on, "left", pad, return_cols, suffix, "Lookup Status")
    out["Lookup Status"] = out["Lookup Status"].map({LABEL_MATCHED: "Found", LABEL_LEFT: "Not found"})
    nf = out["Lookup Status"].eq("Not found")
    new_cols = [c for c in out.columns if c not in A.columns and c != "Lookup Status"]
    for c in new_cols:
        out[c] = out[c].astype(object)
        out.loc[nf, c] = not_found
    return out, info


def match_position(A, B, a_on, b_on, pad=0):
    """Excel MATCH(...,0): 1-based position of the first match in B, or #N/A."""
    ak = composite_key(A, a_on, pad)
    bk = composite_key(B, b_on, pad).reset_index(drop=True)
    first = pd.Series(np.arange(1, len(bk) + 1), index=bk.values)
    first = first[first.index.notna()]
    first = first[~first.index.duplicated(keep="first")]
    pos = ak.map(first)
    out = A.reset_index(drop=True).copy()
    out["MATCH Position"] = pos.map(lambda v: "#N/A" if pd.isna(v) else int(v)).values
    return out


def exact_match(df, col_a, col_b, pad=0):
    """Row-wise exact (normalised, case-insensitive) comparison of two columns."""
    a, b = norm_key(df[col_a], pad), norm_key(df[col_b], pad)
    out = df.copy()
    out["Exact Match"] = np.where(a.notna() & b.notna() & (a == b), "Yes", "No")
    return out


def duplicate_rows(df, cols, pad=0):
    key = composite_key(df, cols, pad)
    mask = key.notna() & key.duplicated(keep=False)
    out = df.loc[mask].copy()
    out["Duplicate Count"] = key[mask].map(key[mask].value_counts()).values
    out["_k"] = key[mask].values
    return out.sort_values("_k", kind="stable").drop(columns="_k")


def not_in(A, B, a_on, b_on, pad=0):
    """Rows of A whose key does not exist in B (blank keys count as not found)."""
    ak = composite_key(A, a_on, pad)
    bk = set(composite_key(B, b_on, pad).dropna())
    return A.loc[~ak.isin(bk)].copy()


def present_in(A, B, a_on, b_on, pad=0):
    ak = composite_key(A, a_on, pad)
    bk = set(composite_key(B, b_on, pad).dropna())
    return A.loc[ak.isin(bk)].copy()


def append_tables(a, b, label_a="Master", label_b="Current"):
    return pd.concat([a.assign(Source=label_a), b.assign(Source=label_b)], ignore_index=True, sort=False)


# ------------------------------------------------------------------ calculations
def sum_col(df, col, conds=None):
    d = df if not conds else df.loc[apply_conditions(df, conds)]
    return float(to_num(d[col]).sum()), d


def count_rows(df, conds):
    d = df.loc[apply_conditions(df, conds)]
    return len(d), d


def if_column(df, conds, then_val, else_val, name):
    out = df.copy()
    out[name] = np.where(apply_conditions(df, conds), then_val, else_val)
    return out


def iferror_column(df, col, replacement, name=None):
    out = df.copy()
    s = out[col].fillna("").astype(str)
    bad = s.str.strip().eq("") | s.str.strip().str.upper().isin(ERROR_TOKENS)
    out[name or col] = s.where(~bad, replacement)
    return out, int(bad.sum())


def percentage_column(df, num_col, den_col=None, den_value=None, name="Percentage", decimals=2):
    n = to_num(df[num_col])
    d = to_num(df[den_col]) if den_col else float(den_value)
    out = df.copy()
    out[name] = (n / d * 100).replace([np.inf, -np.inf], np.nan).round(decimals)
    return out


def difference_column(df, col_a, col_b, name="Difference"):
    out = df.copy()
    out[name] = to_num(df[col_a]) - to_num(df[col_b])
    return out


# ------------------------------------------------------------------ login analysis
def login_flags(master, current, m_on, c_on, pad=0, login_col=None, login_vals=None):
    """Boolean per master row: True if its key appears in Current Data
    (optionally only current rows whose login_col is in login_vals)."""
    cur = current
    if login_col and login_vals:
        cur = current.loc[current[login_col].fillna("").astype(str).str.strip().isin(login_vals)]
    keys = set(composite_key(cur, c_on, pad).dropna()) if len(cur) else set()
    mk = composite_key(master, m_on, pad)
    return mk.isin(keys).reset_index(drop=True)


def course_group(value: str) -> str:
    v = re.sub(r"[^A-Z]", "", str(value).upper())
    if not v:
        return "(blank)"
    if v.startswith("BCOM") or "BACHELOROFCOMMERCE" in v:
        return "BCom"
    if v.startswith("BSC") or "BACHELOROFSCIENCE" in v:
        return "BSc"
    if v == "BA" or v.startswith("BAH") or v.startswith("BAG") or "BACHELOROFARTS" in v or v.startswith("BA") and not v.startswith("BACH"):
        return "BA"
    return "Other"


def group_login(master, flags, group_cols, college_col=None):
    """Total / login / non-login / % per group. flags aligns with master rows."""
    df = master.reset_index(drop=True)[list(group_cols)].copy()
    for c in group_cols:
        df[c] = df[c].fillna("").astype(str).str.strip().replace("", "(blank)")
    df["__login"] = flags.values.astype(int)
    kw = {"Total Students": ("__login", "size"), "Login Students": ("__login", "sum")}
    if college_col:
        df["__college"] = norm_key(master.reset_index(drop=True)[college_col])
        kw["Total Colleges"] = ("__college", "nunique")
    out = df.groupby(list(group_cols), dropna=False).agg(**kw).reset_index()
    out["Non-Login Students"] = out["Total Students"] - out["Login Students"]
    out["Login %"] = (out["Login Students"] / out["Total Students"] * 100).round(2)
    out["Non-Login %"] = (100 - out["Login %"]).round(2)
    cols = list(group_cols) + (["Total Colleges"] if college_col else []) + [
        "Total Students", "Login Students", "Non-Login Students", "Login %", "Non-Login %"]
    return out[cols]


def course_login(master, flags, course_col):
    m = master.reset_index(drop=True).copy()
    m["Course"] = m[course_col].map(course_group)
    out = group_login(m, flags, ["Course"])
    order = {"BA": 0, "BSc": 1, "BCom": 2, "Other": 3, "(blank)": 4}
    return out.sort_values("Course", key=lambda s: s.map(order)).reset_index(drop=True)


def rank_colleges(g, n=10, ascending=False):
    return g.sort_values(["Login %", "Login Students"], ascending=[ascending, ascending], kind="stable").head(n).reset_index(drop=True)


def zero_login(g):
    return g[g["Login Students"] == 0].reset_index(drop=True)


def below_pct(g, pct=50.0):
    return g[g["Login %"] < pct].sort_values("Login %").reset_index(drop=True)


def compare_summary(master, current, m_on, c_on, pad=0):
    mk, ck = composite_key(master, m_on, pad), composite_key(current, c_on, pad)
    cset, mset = set(ck.dropna()), set(mk.dropna())
    return pd.DataFrame({
        "Metric": ["Master records", "Current records", "Master records found in Current",
                   "Master records missing in Current", "Current records not in Master (new)",
                   "Blank keys in Master", "Blank keys in Current",
                   "Duplicate rows in Master (extra copies)", "Duplicate rows in Current (extra copies)"],
        "Count": [len(master), len(current), int(mk.isin(cset).sum()), int((~mk.isin(cset)).sum()),
                  int((~ck.isin(mset)).sum()), int(mk.isna().sum()), int(ck.isna().sum()),
                  int((mk.notna() & mk.duplicated()).sum()), int((ck.notna() & ck.duplicated()).sum())]})


def kpis(master, current, m_on, c_on, pad=0, login_col=None, login_vals=None):
    k = {"Master Records": None, "Current Records": None, "Matching Records": None, "Missing Records": None,
         "Duplicate Records": None, "Login Students": None, "Non-Login Students": None, "Login %": None}
    if master is not None:
        k["Master Records"] = len(master)
    if current is not None:
        k["Current Records"] = len(current)
    if master is not None and m_on:
        mk = composite_key(master, m_on, pad)
        k["Duplicate Records"] = int((mk.notna() & mk.duplicated()).sum())
        if current is not None and c_on:
            fl = login_flags(master, current, m_on, c_on, pad, login_col, login_vals)
            ck = composite_key(current, c_on, pad)
            k["Matching Records"] = int(fl.sum())
            k["Missing Records"] = int((~fl).sum())
            k["Duplicate Records"] += int((ck.notna() & ck.duplicated()).sum())
            k["Login Students"] = int(fl.sum())
            k["Non-Login Students"] = int((~fl).sum())
            k["Login %"] = round(float(fl.mean() * 100), 2) if len(fl) else 0.0
    return k


# ------------------------------------------------------------------ single-sheet tools
def blank_report(df):
    s = df.fillna("").astype(str).apply(lambda c: c.str.strip())
    blank = s.eq("")
    summary = pd.DataFrame({"Column": df.columns, "Blank Cells": blank.sum().values,
                            "Blank %": (blank.mean() * 100).round(2).values})
    rows_mask = blank.any(axis=1)
    rows = df.loc[rows_mask].copy()
    if len(rows):
        names = np.array(df.columns)
        rows["Blank Columns"] = blank.loc[rows_mask].apply(lambda r: ", ".join(names[r.values]), axis=1)
    return summary, rows


def clean_data(df, cols, strip=True, collapse=True, case=None, drop_empty_rows=True, drop_empty_cols=False):
    out = df.copy()
    changed = 0
    for c in cols:
        old = out[c].fillna("").astype(str)
        new = old
        if strip:
            new = new.str.strip()
        if collapse:
            new = new.str.replace(r"\s+", " ", regex=True)
        if case == "UPPER":
            new = new.str.upper()
        elif case == "lower":
            new = new.str.lower()
        elif case == "Title Case":
            new = new.str.title()
        changed += int((new != old).sum())
        out[c] = new
    removed_rows = removed_cols = 0
    if drop_empty_rows:
        keep = out.fillna("").astype(str).apply(lambda s: s.str.strip()).ne("").any(axis=1)
        removed_rows = int((~keep).sum())
        out = out.loc[keep]
    if drop_empty_cols:
        keep_c = [c for c in out.columns if out[c].fillna("").astype(str).str.strip().ne("").any()]
        removed_cols = len(out.columns) - len(keep_c)
        out = out[keep_c]
    return out.reset_index(drop=True), {"cells_changed": changed, "empty_rows_removed": removed_rows,
                                        "empty_columns_removed": removed_cols}


def split_name(df, col, first="First Name", last="Last Name"):
    s = df[col].fillna("").astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
    parts = s.str.split(" ", n=1, expand=True)
    f = parts[0].fillna("")
    l = parts[1].fillna("") if parts.shape[1] > 1 else pd.Series("", index=df.index)
    out = df.copy()
    pos = list(out.columns).index(col) + 1
    for nm in (first, last):
        if nm in out.columns:
            out = out.drop(columns=nm)
            pos = min(pos, len(out.columns))
    out.insert(pos, first, f)
    out.insert(pos + 1, last, l)
    return out


def find_replace(df, cols, find, repl, case_sensitive=False, whole_cell=False, regex=False):
    if find == "":
        raise ValueError("'Find' cannot be empty.")
    out = df.copy()
    total = 0
    for c in cols:
        old = out[c].fillna("").astype(str)
        if whole_cell:
            hit = old.eq(find) if case_sensitive else old.str.casefold().eq(find.casefold())
            new = old.where(~hit, repl)
        else:
            pat = find if regex else re.escape(find)
            new = old.str.replace(pat, lambda m: repl, regex=True, case=case_sensitive)
        total += int((new != old).sum())
        out[c] = new
    return out, total


def sort_filter(df, conds=None, sort_cols=None, ascending=True):
    out = df
    if conds:
        out = out.loc[apply_conditions(out, conds)]
    if sort_cols:
        keys = []
        for c in sort_cols:
            n = to_num(out[c])
            keys.append(n if n.notna().sum() >= 0.9 * max(out[c].astype(str).str.strip().ne("").sum(), 1) and n.notna().any() else out[c].astype(str).str.casefold())
        tmp = out.assign(**{f"__s{i}": k for i, k in enumerate(keys)})
        tmp = tmp.sort_values([f"__s{i}" for i in range(len(keys))], ascending=ascending, kind="stable")
        out = tmp.drop(columns=[f"__s{i}" for i in range(len(keys))])
    return out.reset_index(drop=True)


def group_summary(df, group_cols, agg_col=None, agg="count"):
    g = df.copy()
    for c in group_cols:
        g[c] = g[c].fillna("").astype(str).str.strip().replace("", "(blank)")
    if agg == "count" or not agg_col:
        return g.groupby(list(group_cols)).size().reset_index(name="Count")
    if agg == "unique count":
        return g.groupby(list(group_cols))[agg_col].nunique().reset_index(name=f"Unique {agg_col}")
    g["__v"] = to_num(g[agg_col])
    fn = {"sum": "sum", "average": "mean", "min": "min", "max": "max"}[agg]
    return g.groupby(list(group_cols))["__v"].agg(fn).round(2).reset_index(name=f"{agg.title()} of {agg_col}")


def column_summary(df):
    rows = []
    for c in df.columns:
        s = df[c].fillna("").astype(str).str.strip()
        n = to_num(s)
        numeric = n.notna().sum() >= 0.9 * max(s.ne("").sum(), 1) and n.notna().any()
        rows.append({"Column": c, "Filled": int(s.ne("").sum()), "Blank": int(s.eq("").sum()),
                     "Unique": int(s[s.ne("")].nunique()),
                     "Top Value": s[s.ne("")].mode().iloc[0] if s.ne("").any() else "",
                     "Sum (numeric)": round(float(n.sum()), 2) if numeric else None,
                     "Min": float(n.min()) if numeric else None, "Max": float(n.max()) if numeric else None})
    return pd.DataFrame(rows)


def search_df(df, text, cols, exact=False):
    text = text.strip()
    if not text:
        return df.iloc[0:0]
    mask = pd.Series(False, index=df.index)
    for c in cols:
        s = df[c].fillna("").astype(str).str.strip()
        mask |= s.str.casefold().eq(text.casefold()) if exact else s.str.contains(re.escape(text), case=False, regex=True)
    return df.loc[mask]
