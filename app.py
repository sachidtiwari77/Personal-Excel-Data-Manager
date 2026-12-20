"""Personal Excel Data Manager - local Streamlit app. Run:  streamlit run app.py"""
from __future__ import annotations

import time

import pandas as pd
import streamlit as st

from core import ai, io_utils as io, ops

st.set_page_config(page_title="Personal Excel Data Manager", page_icon="📊", layout="wide")
st.markdown("""
<style>
.block-container{padding-top:1.2rem;max-width:1400px}
[data-testid="stMetric"]{background:#f4f7fb;border:1px solid #dbe4f0;border-radius:10px;padding:10px 14px}
@media (prefers-color-scheme: dark){[data-testid="stMetric"]{background:#1b2430;border-color:#2c3a4d}}
h1,h2,h3{letter-spacing:-0.01em}
</style>""", unsafe_allow_html=True)

PREVIEW_ROWS = 1000
NOT_SET = "(not set)"
PAGES = ["1 · Master Data", "2 · Excel Formula & Analysis", "3 · Current Data Upload & Merge",
         "4 · Single Excel Sheet Analysis", "5 · AI Data Analyst"]


# ============================================================ loading (cached)
@st.cache_data(show_spinner="Reading Excel file…", max_entries=6)
def _read(path: str, mtime: float, header: int):
    return io.read_sheets(path, header)


def get_sheets(kind: str):
    meta = io.load_settings().get(kind)
    p = io.stored_path(kind)
    if not meta or not p:
        return None
    return _read(str(p), p.stat().st_mtime, int(meta.get("header", 1)))


def get_table(kind: str) -> pd.DataFrame | None:
    sheets = get_sheets(kind)
    if sheets is None:
        return None
    meta = io.load_settings()[kind]
    names = [n for n in meta.get("sheets", list(sheets)) if n in sheets] or list(sheets)
    return io.combine(sheets, names)


def save_kind(kind: str, uploaded, header: int):
    p = io.store_upload(kind, uploaded.name, uploaded.getvalue())
    sheets = io.read_sheets(p, header)
    io.update_settings(**{kind: {"orig_name": uploaded.name, "header": header, "sheets": list(sheets),
                                 "saved": time.strftime("%Y-%m-%d %H:%M")}})
    st.cache_data.clear()


# ============================================================ helpers
def preview(df: pd.DataFrame, rows: int = PREVIEW_ROWS, key=None):
    st.dataframe(df.head(rows), width="stretch", hide_index=True, key=key)
    if len(df) > rows:
        st.caption(f"Showing first {rows:,} of {len(df):,} rows - the Excel download contains all rows.")
    else:
        st.caption(f"{len(df):,} rows × {len(df.columns)} columns")


def store_result(key: str, title: str, sheets: dict, note: str = ""):
    bar = st.progress(0, text="Building Excel report…")
    bar.progress(40)
    data = io.to_excel_bytes(sheets)
    bar.progress(100, text="Done")
    bar.empty()
    st.session_state[f"res_{key}"] = {"title": title, "sheets": sheets, "bytes": data, "note": note,
                                      "name": f"{key}_{time.strftime('%Y%m%d_%H%M%S')}.xlsx"}


def show_result(key: str):
    r = st.session_state.get(f"res_{key}")
    if not r:
        return
    st.subheader(r["title"])
    if r["note"]:
        st.info(r["note"])
    st.download_button("⬇️ Download Excel", r["bytes"], r["name"],
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key=f"dl_{key}", type="primary")
    names = list(r["sheets"])
    tabs = st.tabs([f"{n} ({len(r['sheets'][n]):,})" for n in names])
    for t, n in zip(tabs, names):
        with t:
            preview(r["sheets"][n], key=f"pv_{key}_{n}")


def guarded(fn):
    """Run fn, show friendly errors instead of a traceback."""
    try:
        return fn()
    except Exception as e:  # noqa: BLE001
        st.error(f"❌ {e}")
        return None


def pick(label, cols, default=None, key=None, multi=False, optional=False):
    cols = list(cols)
    if multi:
        d = [x for x in (default or []) if x in cols]
        return st.multiselect(label, cols, default=d, key=key)
    opts = ([NOT_SET] if optional else []) + cols
    idx = opts.index(default) if default in opts else 0
    v = st.selectbox(label, opts, index=idx, key=key)
    return None if v == NOT_SET else v


def cond_builder(df, n, key):
    conds = []
    for i in range(n):
        c1, c2, c3 = st.columns([3, 2, 3])
        col = c1.selectbox(f"Column {i + 1}", df.columns, key=f"{key}c{i}")
        op = c2.selectbox("Condition", ops.CONDITION_OPS, key=f"{key}o{i}")
        val = c3.text_input("Value", key=f"{key}v{i}", disabled=op in ("is blank", "is not blank"))
        conds.append((col, op, val))
    return conds


# ============================================================ sidebar: column mapping
def mapping_ui(master, current) -> dict:
    saved = io.load_settings().get("mapping", {})
    cfg = {}
    with st.sidebar.expander("⚙️ Column mapping (set once, remembered)", expanded=master is not None and not saved.get("m_key")):
        st.caption("Pick the columns once. They are saved locally and reused by options 1, 2, 3 and 5 and the dashboard.")

        def sel(label, df, concept, key):
            cols = list(df.columns) if df is not None else []
            sug = ai.suggest(concept, cols)
            default = saved.get(key) if saved.get(key) in cols else (sug[0] if len(sug) == 1 else None)
            return pick(label, cols, default, key=f"map_{key}", optional=True) if cols else None

        cfg["m_key"] = sel("Master: Enrollment / ID", master, "m_key", "m_key")
        cfg["c_key"] = sel("Current: Enrollment / ID", current, "c_key", "c_key")
        cfg["district"] = sel("Master: District", master, "district", "district")
        cfg["college"] = sel("Master: College (code or name)", master, "college", "college")
        cfg["course"] = sel("Master: Course", master, "course", "course")
        cfg["name"] = sel("Master: Student name", master, "name", "name")
        cfg["pad"] = st.number_input("Pad numeric IDs with leading zeros to width (0 = off)", 0, 30,
                                     int(saved.get("pad", 0)), key="map_pad",
                                     help="Use if Excel dropped leading zeros in one file (e.g. 123 vs 00000123). Set width to 8.")
        mode_label = st.radio("Who counts as 'logged in'?", ["Every student present in Current Data", "Only rows where a Current column has chosen value(s)"],
                              index=0 if saved.get("login_mode", "present") == "present" else 1, key="map_mode")
        cfg["login_mode"] = "present" if mode_label.startswith("Every") else "column"
        cfg["login_col"], cfg["login_vals"] = None, []
        if cfg["login_mode"] == "column" and current is not None:
            lc = pick("Current: login status column", current.columns, saved.get("login_col"), key="map_lc")
            vals = sorted(current[lc].fillna("").astype(str).str.strip().unique())[:300] if lc else []
            lv = st.multiselect("Values that mean logged in", vals, default=[v for v in saved.get("login_vals", []) if v in vals], key="map_lv")
            cfg["login_col"], cfg["login_vals"] = lc, lv
    if {k: v for k, v in cfg.items()} != saved:
        io.update_settings(mapping=cfg)
    return cfg


def eff(cfg):
    """(m_on, c_on, pad, login_col, login_vals) from mapping."""
    lc = cfg["login_col"] if cfg.get("login_mode") == "column" else None
    return ([cfg["m_key"]] if cfg.get("m_key") else None, [cfg["c_key"]] if cfg.get("c_key") else None,
            int(cfg.get("pad") or 0), lc, cfg.get("login_vals") or None)


# ============================================================ dashboard
def dashboard(master, current, cfg):
    m_on, c_on, pad, lc, lv = eff(cfg)
    sig = (id(master) if False else (None if master is None else (len(master), tuple(master.columns))),
           None if current is None else (len(current), tuple(current.columns)), tuple(m_on or []), tuple(c_on or []), pad, lc, tuple(lv or []),
           io.stored_path("master") and io.stored_path("master").stat().st_mtime,
           io.stored_path("current") and io.stored_path("current").stat().st_mtime)
    if st.session_state.get("kpi_sig") != sig:
        try:
            st.session_state["kpi"] = ops.kpis(master, current, m_on, c_on, pad, lc, lv)
            st.session_state["kpi_err"] = None
        except Exception as e:  # noqa: BLE001
            st.session_state["kpi"] = ops.kpis(master, current, None, None)
            st.session_state["kpi_err"] = str(e)
        st.session_state["kpi_sig"] = sig
    k = st.session_state["kpi"]
    fmt = lambda v, p="": "—" if v is None else (f"{v:,}{p}" if isinstance(v, int) else f"{v}{p}")
    c = st.columns(4)
    c[0].metric("Total Master Records", fmt(k["Master Records"]))
    c[1].metric("Total Current Records", fmt(k["Current Records"]))
    c[2].metric("Matching Records", fmt(k["Matching Records"]))
    c[3].metric("Missing Records", fmt(k["Missing Records"]), help="Master records not found in Current Data")
    c = st.columns(4)
    c[0].metric("Duplicate Records", fmt(k["Duplicate Records"]), help="Extra copies of the same ID in Master + Current")
    c[1].metric("Login Students", fmt(k["Login Students"]))
    c[2].metric("Non-Login Students", fmt(k["Non-Login Students"]))
    c[3].metric("Login Percentage", fmt(k["Login %"], "%"))
    if st.session_state.get("kpi_err"):
        st.warning(f"Dashboard figures need valid column mapping: {st.session_state['kpi_err']}")
    elif master is not None and not m_on:
        st.info("Set the Enrollment/ID columns in the sidebar (⚙️ Column mapping) to see matching and login figures.")


# ============================================================ page 1
def page_master(master, current, cfg):
    st.header("1 · Master Data")
    meta = io.load_settings().get("master")
    up = st.file_uploader("Upload Master Excel workbook (.xlsx / .xls)" if not meta else "Replace the Master workbook",
                          type=["xlsx", "xls", "xlsm", "csv"], key="up_master")
    c1, c2 = st.columns([1, 3])
    hdr = c1.number_input("Header row", 1, 50, int(meta["header"]) if meta else 1, key="hdr_master",
                          help="Row number that holds the column names")
    if up and c2.button("📥 Save as Master Data" if not meta else "♻️ Replace Master Data (old file is backed up)", type="primary"):
        guarded(lambda: save_kind("master", up, int(hdr)))
        st.session_state["flash"] = f"Master saved: {up.name}. Your original file was not touched - the app keeps its own local copy."
        st.rerun()
    if not meta:
        st.info("Upload your Master workbook to begin. Files are stored only in this app's local `data` folder.")
        return
    sheets = get_sheets("master")
    st.caption(f"**File:** {meta['orig_name']}  ·  saved {meta['saved']}  ·  stored locally, original file unchanged")
    info = pd.DataFrame([{"Sheet": n, "Rows": len(d), "Columns": len(d.columns)} for n, d in sheets.items()])
    st.subheader("Sheets in workbook")
    a, b = st.columns([2, 1])
    a.dataframe(info, hide_index=True, width="stretch")
    b.metric("Total rows (all sheets)", f"{info['Rows'].sum():,}")
    b.metric("Sheets", len(info))
    chosen = st.multiselect("Sheets that form Master Data (combined; a 'Source Sheet' column is added when more than one)",
                            list(sheets), default=[n for n in meta["sheets"] if n in sheets] or list(sheets))
    if chosen != meta["sheets"] and chosen:
        io.update_settings(master={**meta, "sheets": chosen})
        st.rerun()
    if master is None or not len(master):
        return
    st.metric("Master Data in use", f"{len(master):,} rows × {len(master.columns)} columns")
    t_search, t_prev, t_cmp = st.tabs(["🔎 Search", "👀 Preview", "🔁 Matching & missing vs Current"])
    with t_search:
        sug = [c for c in (cfg.get("name"), cfg.get("m_key"), cfg.get("college"), cfg.get("district")) if c]
        q = st.text_input("Search student name, enrollment number, college code or district", key="q_master")
        cols = st.multiselect("Search in columns", master.columns, default=sug or list(master.columns[:4]), key="qc_master")
        exact = st.checkbox("Exact match only", key="qe_master")
        if q:
            r = ops.search_df(master, q, cols, exact)
            st.write(f"**{len(r):,}** matching rows")
            preview(r, key="pv_search_master")
            if len(r):
                st.download_button("⬇️ Download results", io.to_excel_bytes({"Search": r}), "master_search.xlsx", key="dl_ms")
    with t_prev:
        preview(master, 500, key="pv_master")
    with t_cmp:
        m_on, c_on, pad, lc, lv = eff(cfg)
        if current is None:
            st.info("Upload Current Data in option 3 to compare.")
        elif not (m_on and c_on):
            st.warning("Set Master and Current ID columns in the sidebar mapping.")
        elif st.button("Find matching & missing records", key="run_m_cmp"):
            def go():
                store_result("master_cmp", "Master vs Current", {
                    "Summary": ops.compare_summary(master, current, m_on, c_on, pad),
                    "Matching": ops.present_in(master, current, m_on, c_on, pad),
                    "Missing in Current": ops.not_in(master, current, m_on, c_on, pad),
                    "New in Current": ops.not_in(current, master, c_on, m_on, pad)})
            guarded(go)
        show_result("master_cmp")
    with st.expander("🗑️ Remove Master Data from this app"):
        if st.button("Delete stored Master file and backups"):
            n = io.delete_master()
            st.cache_data.clear()
            st.session_state["flash"] = f"Removed {n} stored file(s). Your original file elsewhere is untouched."
            st.rerun()


# ============================================================ page 3
def page_current(master, current, cfg):
    st.header("3 · Current Data Upload & Merge")
    if master is None:
        st.warning("Upload Master Data first (option 1).")
        return
    meta = io.load_settings().get("current")
    up = st.file_uploader("Upload today's Current Data (Samarth Portal Excel)", type=["xlsx", "xls", "xlsm", "csv"], key="up_cur")
    c1, c2 = st.columns([1, 3])
    hdr = c1.number_input("Header row", 1, 50, int(meta["header"]) if meta else 1, key="hdr_cur")
    if up and c2.button("📥 Use this file as Current Data", type="primary"):
        guarded(lambda: save_kind("current", up, int(hdr)))
        st.rerun()
    if not meta:
        return
    sheets = get_sheets("current")
    st.caption(f"**Current file:** {meta['orig_name']} · saved {meta['saved']}")
    chosen = st.multiselect("Sheets to use", list(sheets), default=[n for n in meta["sheets"] if n in sheets] or list(sheets), key="cur_sheets")
    if chosen and chosen != meta["sheets"]:
        io.update_settings(current={**meta, "sheets": chosen})
        st.rerun()
    if current is None:
        return
    preview(current, 200, key="pv_cur")
    st.divider()
    mode = st.selectbox("Operation", ["Left Join (all Master rows + matching Current info)", "Inner Join (only matching rows)",
                                      "Full Outer Join (everything from both)", "Append Data (stack Current under Master)",
                                      "Custom Column Matching (choose columns & join type)"], key="join_mode")
    m_on, c_on, pad, lc, lv = eff(cfg)
    if not mode.startswith("Append"):
        mcols = pick("Master matching column(s)", master.columns, m_on, key="j_m", multi=True)
        ccols = pick("Current matching column(s) - paired in the same order", current.columns, c_on, key="j_c", multi=True)
        ret = pick("Current columns to bring into the merge (empty = all)", current.columns, None, key="j_ret", multi=True)
    how = "left"
    if mode.startswith("Inner"):
        how = "inner"
    elif mode.startswith("Full"):
        how = "outer"
    elif mode.startswith("Custom"):
        how = {"Left": "left", "Inner": "inner", "Full Outer": "outer"}[st.radio("Join type", ["Left", "Inner", "Full Outer"], horizontal=True)]
    if st.button("▶️ Run comparison & merge", type="primary", key="run_cur"):
        def go():
            if mode.startswith("Append"):
                store_result("current", "Appended data", {"Appended": ops.append_tables(master, current)})
                return
            bar = st.progress(0, text="Matching records…")
            merged, info = ops.merge_tables(master, current, mcols, ccols, how, pad, ret or None)
            bar.progress(35, text="Finding logged-in / not logged-in…")
            fl = ops.login_flags(master, current, mcols, ccols, pad, lc, lv).values
            logged, notlog = master.loc[fl], master.loc[~fl]
            bar.progress(65, text="Finding new / missing / duplicate records…")
            new = ops.not_in(current, master, ccols, mcols, pad)
            dm = ops.duplicate_rows(master, mcols, pad)
            dc = ops.duplicate_rows(current, ccols, pad)
            summ = ops.compare_summary(master, current, mcols, ccols, pad)
            bar.progress(90, text="Writing Excel…")
            sheets = {"Summary": summ, f"Merged ({how})": merged, "Logged-in": logged, "Not logged-in": notlog,
                      "New in Current": new, "Master duplicates": dm, "Current duplicates": dc}
            note = f"Matched with normalised IDs (trim, case-insensitive, leading zeros kept). First match wins when Current has duplicate IDs ({info['duplicate_keys_in_lookup_table_ignored']:,} repeated Current rows ignored in the merge)."
            store_result("current", "Comparison & merge result", sheets, note)
            bar.empty()
        guarded(go)
    show_result("current")


# ============================================================ page 2
LOOKUPS = ["VLOOKUP", "XLOOKUP", "INDEX MATCH", "MATCH", "Exact Match", "Find Duplicate Records", "Find Missing Records"]
CALCS = ["SUM", "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "IF", "IFERROR", "Percentage Calculation", "Difference Calculation"]
ANALYSIS = ["District-wise Analysis", "College-wise Analysis", "Course-wise Analysis (BA, BSc, BCom)", "Login Percentage",
            "Non-Login Percentage", "Top 10 Colleges", "Bottom 10 Colleges", "Zero Login Colleges", "Less than 50% Login Colleges"]


def page_formula(master, current, cfg):
    st.header("2 · Excel Formula & Analysis")
    op = st.selectbox("Choose operation", [f"Lookup · {x}" for x in LOOKUPS] + [f"Calculation · {x}" for x in CALCS]
                      + [f"Analysis · {x}" for x in ANALYSIS], key="f_op")
    group, name = [s.strip() for s in op.split("·")]
    m_on, c_on, pad, lc, lv = eff(cfg)
    tables = {}
    if master is not None:
        tables["Master Data"] = master
    if current is not None:
        tables["Current Data"] = current
    extra_meta = io.load_settings().get("extra")
    with st.expander("➕ Use another Excel file as a table" + (f" (loaded: {extra_meta['orig_name']})" if extra_meta else "")):
        up = st.file_uploader("Extra file", type=["xlsx", "xls", "xlsm", "csv"], key="up_extra")
        if up and st.button("Use this file"):
            guarded(lambda: save_kind("extra", up, 1))
            st.rerun()
    if extra_meta:
        sh = get_sheets("extra")
        if sh:
            tables["Extra file"] = io.combine(sh, extra_meta["sheets"])
    if not tables:
        st.warning("Upload Master Data (option 1) or another file first.")
        return

    def table(label, key, default=0):
        nm = st.selectbox(label, list(tables), index=min(default, len(tables) - 1), key=f"{key}_t")
        return nm, tables[nm]

    run_key = "formula"
    result = None

    if group == "Lookup" and name in ("VLOOKUP", "XLOOKUP", "INDEX MATCH", "MATCH", "Find Missing Records"):
        c1, c2 = st.columns(2)
        with c1:
            an, A = table("Table A (rows to fill)", "fa", 0)
            a_on = pick("Key column(s) in A", A.columns, m_on if an == "Master Data" else None, key="fa_k", multi=True)
        with c2:
            bn, B = table("Table B (lookup table)", "fb", 1)
            b_on = pick("Key column(s) in B (same order as A)", B.columns, c_on if bn == "Current Data" else (m_on if bn == "Master Data" else None), key="fb_k", multi=True)
        ret, nf = None, "#N/A"
        if name in ("VLOOKUP", "XLOOKUP", "INDEX MATCH"):
            ret = pick("Column(s) to return from B", B.columns, None, key="f_ret", multi=True)
            if name == "XLOOKUP":
                nf = st.text_input("If not found, show", "Not found", key="f_nf")
            if name == "INDEX MATCH":
                st.caption("INDEX-MATCH can return columns to the left of the key too - here every column of B is allowed.")
        if st.button("▶️ Execute", type="primary", key="run_f"):
            def go():
                if name == "MATCH":
                    store_result(run_key, "MATCH result", {"MATCH": ops.match_position(A, B, a_on, b_on, pad)},
                                 "Position = row number inside Table B's data (1 = first data row).")
                elif name == "Find Missing Records":
                    store_result(run_key, "Missing records", {"In A, missing in B": ops.not_in(A, B, a_on, b_on, pad),
                                                              "In B, missing in A": ops.not_in(B, A, b_on, a_on, pad)})
                else:
                    r, info = ops.lookup(A, B, a_on, b_on, ret, pad, nf)
                    store_result(run_key, f"{name} result", {name: r},
                                 f"{(r['Lookup Status'] == 'Found').sum():,} found, {(r['Lookup Status'] == 'Not found').sum():,} not found. "
                                 f"First match is used ({info['duplicate_keys_in_lookup_table_ignored']:,} repeated keys in B ignored).")
            guarded(go)
    elif name == "Exact Match":
        _, A = table("Table", "em")
        c1, c2 = st.columns(2)
        ca, cb = c1.selectbox("Column 1", A.columns, key="em_a"), c2.selectbox("Column 2", A.columns, index=min(1, len(A.columns) - 1), key="em_b")
        if st.button("▶️ Execute", type="primary", key="run_f"):
            guarded(lambda: store_result(run_key, "Exact Match", {"Exact Match": ops.exact_match(A, ca, cb, pad)}))
    elif name == "Find Duplicate Records":
        an, A = table("Table", "dup")
        cols = pick("Columns that define a duplicate", A.columns, m_on if an == "Master Data" else None, key="dup_c", multi=True)
        if st.button("▶️ Execute", type="primary", key="run_f"):
            guarded(lambda: store_result(run_key, "Duplicate records", {"Duplicates": ops.duplicate_rows(A, cols, pad)}))
    elif group == "Calculation":
        _, A = table("Table", "calc")
        if name in ("SUM", "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS"):
            n = 1 if name in ("SUMIF", "COUNTIF") else (0 if name == "SUM" else st.number_input("Number of conditions", 1, 5, 2, key="calc_n"))
            sumcol = st.selectbox("Column to sum", A.columns, key="calc_s") if name.startswith("SUM") else None
            conds = cond_builder(A, n, "calc") if n else []
            if st.button("▶️ Execute", type="primary", key="run_f"):
                def go():
                    if name.startswith("SUM"):
                        val, rows = ops.sum_col(A, sumcol, conds)
                        store_result(run_key, f"{name} = {val:,.2f}", {"Result": pd.DataFrame({"Operation": [name], "Column": [sumcol], "Rows used": [len(rows)], "Result": [val]}), "Rows used": rows})
                    else:
                        cnt, rows = ops.count_rows(A, conds)
                        store_result(run_key, f"{name} = {cnt:,}", {"Result": pd.DataFrame({"Operation": [name], "Result": [cnt]}), "Matching rows": rows})
                guarded(go)
        elif name == "IF":
            conds = cond_builder(A, st.number_input("Number of conditions (all must be true)", 1, 5, 1, key="if_n"), "if")
            c1, c2, c3 = st.columns(3)
            t, e, nm = c1.text_input("Value if TRUE", "Yes", key="if_t"), c2.text_input("Value if FALSE", "No", key="if_f"), c3.text_input("New column name", "IF Result", key="if_n2")
            if st.button("▶️ Execute", type="primary", key="run_f"):
                guarded(lambda: store_result(run_key, "IF result", {"IF": ops.if_column(A, conds, t, e, nm)}))
        elif name == "IFERROR":
            col = st.selectbox("Column to check", A.columns, key="ie_c")
            rep = st.text_input("Replace errors (#N/A, #DIV/0!, …) and blanks with", "0", key="ie_r")
            if st.button("▶️ Execute", type="primary", key="run_f"):
                def go():
                    r, n = ops.iferror_column(A, col, rep, f"{col} (IFERROR)")
                    store_result(run_key, f"IFERROR - {n:,} cells replaced", {"IFERROR": r})
                guarded(go)
        elif name == "Percentage Calculation":
            num = st.selectbox("Numerator column", A.columns, key="pc_n")
            use_col = st.radio("Denominator", ["Column", "Fixed number"], horizontal=True, key="pc_m")
            den = st.selectbox("Denominator column", A.columns, key="pc_d") if use_col == "Column" else None
            fixed = st.number_input("Fixed denominator", value=100.0, key="pc_f") if den is None else None
            if st.button("▶️ Execute", type="primary", key="run_f"):
                guarded(lambda: store_result(run_key, "Percentage", {"Percentage": ops.percentage_column(A, num, den, fixed, "Percentage")},
                                             "Percentage = numerator ÷ denominator × 100 (blank when denominator is 0 or text)."))
        else:
            c1, c2 = st.columns(2)
            ca, cb = c1.selectbox("Column A", A.columns, key="df_a"), c2.selectbox("Column B", A.columns, index=min(1, len(A.columns) - 1), key="df_b")
            if st.button("▶️ Execute", type="primary", key="run_f"):
                guarded(lambda: store_result(run_key, "Difference", {"Difference": ops.difference_column(A, ca, cb, "Difference (A - B)")}, "Difference = A − B."))
    elif group == "Analysis":
        if master is None or current is None:
            st.warning("Analysis needs both Master Data (option 1) and Current Data (option 3).")
            return
        if not (m_on and c_on):
            st.warning("Set Master and Current ID columns in the sidebar mapping.")
            return
        is_course = name.startswith("Course")
        is_district = name.startswith("District")
        default = cfg.get("course") if is_course else cfg.get("district") if is_district else cfg.get("college")
        gcols = pick("Group by column(s) in Master" if not is_course else "Course column in Master", master.columns,
                     [default] if default else None, key="an_g", multi=not is_course)
        extra_p = st.number_input("Threshold %", 0.0, 100.0, 50.0, key="an_p") if name.startswith("Less") else None
        topn = st.number_input("How many", 1, 500, 10, key="an_n") if "Top" in name or "Bottom" in name else None
        colcol = None
        if is_district:
            colcol = pick("Count distinct colleges using (optional)", master.columns, cfg.get("college"), key="an_cc", optional=True)
        if st.button("▶️ Execute", type="primary", key="run_f"):
            def go():
                if not gcols:
                    raise ValueError("Select the grouping column.")
                fl = ops.login_flags(master, current, m_on, c_on, pad, lc, lv)
                if is_course:
                    g = ops.course_login(master, fl, gcols)
                else:
                    g = ops.group_login(master, fl, gcols, colcol if is_district else None)
                if name.startswith("Top"):
                    g = ops.rank_colleges(g, int(topn), False)
                elif name.startswith("Bottom"):
                    g = ops.rank_colleges(g, int(topn), True)
                elif name.startswith("Zero"):
                    g = ops.zero_login(g)
                elif name.startswith("Less"):
                    g = ops.below_pct(g, float(extra_p))
                elif name.startswith("Non-Login"):
                    g = g.drop(columns=["Login %"]).sort_values("Non-Login %", ascending=False).reset_index(drop=True)
                store_result(run_key, name, {name[:31]: g}, "Logged in = ID present in Current Data" + (f" with {lc} in selected values." if lc else "."))
            guarded(go)
    show_result(run_key)


# ============================================================ page 4
def page_single():
    st.header("4 · Single Excel Sheet Analysis")
    st.caption("Works on its own - Master Data is not used here.")
    meta = io.load_settings().get("single")
    up = st.file_uploader("Upload one Excel file", type=["xlsx", "xls", "xlsm", "csv"], key="up_single")
    c1, c2 = st.columns([1, 3])
    hdr = c1.number_input("Header row", 1, 50, int(meta["header"]) if meta else 1, key="hdr_single")
    if up and c2.button("📥 Load file", type="primary", key="load_single"):
        guarded(lambda: save_kind("single", up, int(hdr)))
        for k in [k for k in st.session_state if k.startswith("s_")]:
            del st.session_state[k]
        st.rerun()
    if not meta:
        return
    sheets = get_sheets("single")
    st.caption(f"**File:** {meta['orig_name']}  (stored locally; original untouched)")
    st.dataframe(pd.DataFrame([{"Sheet": n, "Rows": len(d), "Columns": len(d.columns)} for n, d in sheets.items()]), hide_index=True)
    sheet = st.selectbox("Work on sheet", list(sheets), key="s_sheet")
    skey = f"s_df_{meta['saved']}_{sheet}"
    if skey not in st.session_state:
        st.session_state[skey] = sheets[sheet].copy()
        st.session_state["s_reports"] = {}
    df = st.session_state[skey]
    reports = st.session_state.setdefault("s_reports", {})
    top = st.columns([3, 1, 1])
    top[0].write(f"**Working data:** {len(df):,} rows × {len(df.columns)} columns  (changes apply to a copy; use Reset to start over)")
    if top[1].button("↩️ Reset to original", key="s_reset"):
        st.session_state[skey] = sheets[sheet].copy()
        reports.clear()
        st.rerun()

    def apply(new, msg):
        st.session_state[skey] = new
        st.session_state["flash"] = msg
        st.rerun()

    def add_report(name, rdf):
        reports[name] = rdf
        st.toast(f"Added '{name}' to download")

    tabs = st.tabs(["🔎 Search", "♊ Duplicates", "⬜ Blanks", "🧹 Clean", "✂️ Split name", "🔁 Find & replace",
                    "％ Percent", "↕️ Sort & filter", "🗂️ Group", "📋 Summary"])
    with tabs[0]:
        q = st.text_input("Search any record", key="s_q")
        cols = st.multiselect("In columns (empty = all)", df.columns, key="s_qc")
        if q:
            r = ops.search_df(df, q, cols or list(df.columns))
            st.write(f"**{len(r):,}** rows found")
            preview(r, key="pv_s_search")
        else:
            preview(df, 300, key="pv_s_all")
    with tabs[1]:
        cols = st.multiselect("Columns that define a duplicate", df.columns, key="s_dc")
        keep = st.radio("Keep", ["first", "last"], horizontal=True, key="s_keep")
        if cols:
            d = guarded(lambda: ops.duplicate_rows(df, cols))
            if d is not None:
                st.write(f"**{len(d):,}** rows involved in duplicates")
                preview(d, 200, key="pv_s_dup")
                b1, b2 = st.columns(2)
                if b1.button("Add duplicate rows to download", key="s_dup_add"):
                    add_report("Duplicates", d)
                if b2.button("🗑️ Remove duplicates from working data", key="s_dup_rm"):
                    key = ops.composite_key(df, cols)
                    drop = key.notna() & key.duplicated(keep=keep)
                    apply(df.loc[~drop].reset_index(drop=True), f"Removed {int(drop.sum()):,} duplicate rows (rows with blank keys are never treated as duplicates).")
        else:
            st.info("Pick one or more columns.")
    with tabs[2]:
        s, rows = ops.blank_report(df)
        st.dataframe(s, hide_index=True, width="stretch")
        st.write(f"**{len(rows):,}** rows have at least one blank cell")
        preview(rows, 200, key="pv_s_blank")
        b1, b2 = st.columns(2)
        if b1.button("Add blank report to download", key="s_bl_add"):
            add_report("Blank cells by column", s)
            add_report("Rows with blanks", rows)
        fillc = b2.multiselect("Fill blanks in columns", df.columns, key="s_fill_c")
        fillv = b2.text_input("with value", key="s_fill_v")
        if fillc and b2.button("Fill blanks", key="s_fill"):
            new = df.copy()
            for c in fillc:
                new[c] = new[c].where(new[c].astype(str).str.strip() != "", fillv)
            apply(new, "Blanks filled.")
    with tabs[3]:
        cols = st.multiselect("Columns to clean (empty = all)", df.columns, key="s_cc")
        o1, o2, o3 = st.columns(3)
        strip = o1.checkbox("Trim spaces", True, key="s_c1")
        coll = o1.checkbox("Collapse repeated spaces", True, key="s_c2")
        case = o2.selectbox("Letter case", ["Keep as is", "UPPER", "lower", "Title Case"], key="s_c3")
        er = o3.checkbox("Remove completely empty rows", True, key="s_c4")
        ec = o3.checkbox("Remove completely empty columns", False, key="s_c5")
        if st.button("🧹 Clean", key="s_clean"):
            new, rep = ops.clean_data(df, cols or list(df.columns), strip, coll, None if case == "Keep as is" else case, er, ec)
            apply(new, f"Cleaned: {rep['cells_changed']:,} cells changed, {rep['empty_rows_removed']} empty rows and {rep['empty_columns_removed']} empty columns removed.")
    with tabs[4]:
        col = st.selectbox("Full name column", df.columns, key="s_sn")
        a, b = st.columns(2)
        fn, ln = a.text_input("First name column", "First Name", key="s_fn"), b.text_input("Last name column", "Last Name", key="s_ln")
        st.caption("First word → first name; everything after → last name.")
        if st.button("✂️ Split", key="s_split"):
            apply(ops.split_name(df, col, fn, ln), "Name split into two columns.")
    with tabs[5]:
        cols = st.multiselect("Columns (empty = all)", df.columns, key="s_frc")
        a, b = st.columns(2)
        f, r_ = a.text_input("Find", key="s_f"), b.text_input("Replace with", key="s_r")
        o1, o2, o3 = st.columns(3)
        cs, wc, rx = o1.checkbox("Match case", key="s_fr1"), o2.checkbox("Whole cell only", key="s_fr2"), o3.checkbox("Regular expression", key="s_fr3")
        if st.button("🔁 Replace all", key="s_fr"):
            def go():
                new, n = ops.find_replace(df, cols or list(df.columns), f, r_, cs, wc, rx)
                apply(new, f"{n:,} cells changed.")
            guarded(go)
    with tabs[6]:
        num = st.selectbox("Numerator column", df.columns, key="s_pn")
        mode = st.radio("Denominator", ["Column", "Fixed number"], horizontal=True, key="s_pm")
        den = st.selectbox("Denominator column", df.columns, key="s_pd") if mode == "Column" else None
        fixed = st.number_input("Fixed denominator", value=100.0, key="s_pf") if mode != "Column" else None
        nm = st.text_input("New column name", "Percentage", key="s_pnm")
        if st.button("％ Add percentage column", key="s_pct"):
            guarded(lambda: apply(ops.percentage_column(df, num, den, fixed, nm), f"Column '{nm}' added."))
    with tabs[7]:
        n = st.number_input("Filter conditions (all must match)", 0, 5, 0, key="s_fn_n")
        conds = cond_builder(df, n, "s_flt") if n else []
        sc = st.multiselect("Sort by", df.columns, key="s_sc")
        asc = st.radio("Order", ["Ascending", "Descending"], horizontal=True, key="s_so") == "Ascending"
        r = guarded(lambda: ops.sort_filter(df, conds, sc, asc))
        if r is not None:
            st.write(f"{len(r):,} rows")
            preview(r, 300, key="pv_s_sf")
            if (n or sc) and st.button("Apply filter/sort to working data", key="s_sf_apply"):
                apply(r, "Applied.")
    with tabs[8]:
        gc = st.multiselect("Group by (e.g. District)", df.columns, key="s_gc")
        agg = st.selectbox("Calculate", ["count", "unique count", "sum", "average", "min", "max"], key="s_ga")
        ac = st.selectbox("On column", df.columns, key="s_gac") if agg != "count" else None
        if gc:
            g = guarded(lambda: ops.group_summary(df, gc, ac, agg))
            if g is not None:
                preview(g, 500, key="pv_s_grp")
                if st.button("Add this summary to download", key="s_g_add"):
                    add_report("Group summary", g)
    with tabs[9]:
        cs = ops.column_summary(df)
        st.dataframe(cs, hide_index=True, width="stretch")
        if st.button("Add column summary to download", key="s_cs_add"):
            add_report("Column summary", cs)

    st.divider()
    sheets_out = {"Processed data": df, **reports}
    st.subheader("⬇️ Download processed Excel")
    if reports:
        st.caption("Includes: " + ", ".join(sheets_out))
    if st.button("Prepare Excel file", type="primary", key="s_prep"):
        guarded(lambda: store_result("single", "Processed file", sheets_out))
    r = st.session_state.get("res_single")
    if r:
        st.download_button("⬇️ Download Excel", r["bytes"], r["name"], "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_single", type="primary")


# ============================================================ page 5
def page_ai(master, current, cfg):
    st.header("5 · AI Data Analyst")
    st.info("🔒 Runs **entirely on your computer** with a built-in rule-based interpreter (English / Hindi / Hinglish). "
            "No data or prompt is sent to any external AI service. It understands the request types listed below; "
            "anything else is declined rather than guessed.")
    if master is None:
        st.warning("Upload Master Data first (option 1).")
        return
    with st.expander("Examples I understand"):
        st.write("\n".join(f"- {x}" for x in ai.SUPPORTED))
    prompt = st.text_area("Type your instruction", height=90, key="ai_prompt", placeholder="e.g. Show the top 10 colleges based on login percentage")
    if st.button("🤖 Understand & run", type="primary", key="ai_run"):
        st.session_state["ai_active"] = prompt
        st.session_state["ai_choices"] = {}
    active = st.session_state.get("ai_active")
    if not active:
        return
    plan = ai.parse(active)
    if plan is None:
        st.error("I could not understand this instruction, so I did nothing. Try one of the examples above (district-wise / college-wise / course-wise login, top/bottom N colleges, zero or below-X% login, compare, missing records, duplicates).")
        return
    st.success(f"Understood: **{plan.title}**")
    if plan.needs_current and current is None:
        st.warning("This needs Current Data - upload it in option 3 first.")
        return
    merged = {**cfg, **{k: v for k, v in st.session_state.get("ai_choices", {}).items()}}
    miss = ai.unresolved(plan, merged, master, current)
    if miss:
        st.warning("I need to know which columns to use before processing:")
        picks = {}
        for m in miss:
            hint = "ambiguous - several columns look right" if len(m["suggested"]) > 1 else ("no obvious column found" if not m["suggested"] else "please confirm")
            picks[m["concept"]] = st.selectbox(f"{m['label']}  ({hint})", m["options"], key=f"ai_q_{m['concept']}")
        if st.button("Use these columns and continue", key="ai_go"):
            st.session_state["ai_choices"] = picks
            st.rerun()
        return
    def go():
        text, sheets = ai.run(plan, merged, master, current)
        store_result("ai", plan.title, sheets, text)
    guarded(go)
    show_result("ai")


# ============================================================ main
def main():
    st.title("📊 Personal Excel Data Manager")
    master, current = get_table("master"), get_table("current")
    st.sidebar.title("Menu")
    page = st.sidebar.radio("Option", PAGES, key="nav", label_visibility="collapsed")
    cfg = mapping_ui(master, current)
    with st.sidebar.expander("🔒 Privacy & temporary files"):
        st.caption("Everything is processed on this computer. Uploaded files are kept as copies in the app's `data` folder "
                   "(never in Git). Your original files are never modified.")
        if st.button("🗑️ Delete temporary uploads (Current / Single / Extra)"):
            n = io.delete_temp_uploads()
            st.cache_data.clear()
            for k in [k for k in st.session_state if k.startswith(("res_", "s_", "kpi"))]:
                del st.session_state[k]
            st.session_state["flash"] = f"Deleted {n} temporary file(s)."
            st.rerun()
        st.caption("Master data is removed from option 1 ('Remove Master Data').")
    dashboard(master, current, cfg)
    if st.session_state.get("flash"):
        st.success(st.session_state.pop("flash"))
    st.divider()
    {PAGES[0]: lambda: page_master(master, current, cfg),
     PAGES[1]: lambda: page_formula(master, current, cfg),
     PAGES[2]: lambda: page_current(master, current, cfg),
     PAGES[3]: page_single,
     PAGES[4]: lambda: page_ai(master, current, cfg)}[page]()


main()
