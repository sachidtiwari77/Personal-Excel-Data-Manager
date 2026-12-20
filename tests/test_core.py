import os
import sys
import tempfile
from pathlib import Path

import pandas as pd
import pytest

TMP = tempfile.mkdtemp()
os.environ["EXCEL_MANAGER_DATA"] = TMP
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))

from core import ai, io_utils as io, ops  # noqa: E402
import make_sample  # noqa: E402


@pytest.fixture(scope="module")
def data():
    out = Path(TMP) / "sample"
    master, cur, logged = make_sample.build(out)
    sheets = io.read_sheets(out / "master.xlsx")
    m = io.combine(sheets, list(sheets))
    c = io.combine(io.read_sheets(out / "current.xlsx"), ["Sheet1"])
    return m, c, logged, out


def test_read_keeps_leading_zeros_and_sheets(data):
    m, c, _, _ = data
    assert len(m) == 600 and "Source Sheet" in m.columns
    assert set(m["Source Sheet"]) == {"BA", "BSc", "BCom"}
    assert m["Enrollment No"].iloc[0] == "00000001"
    assert m["College Code"].iloc[0].startswith("0")


def test_leading_zero_matching_needs_pad(data):
    m, c, logged, _ = data
    # current stored numbers without leading zeros -> no match without padding
    assert ops.login_flags(m, c, ["Enrollment No"], ["Enrollment Number"], 0).sum() == 0
    fl = ops.login_flags(m, c, ["Enrollment No"], ["Enrollment Number"], 8)
    assert fl.sum() == len(logged)


def test_compare_new_missing_duplicates(data):
    m, c, logged, _ = data
    s = ops.compare_summary(m, c, ["Enrollment No"], ["Enrollment Number"], 8).set_index("Metric")["Count"]
    assert s["Master records found in Current"] == len(logged)
    assert s["Current records not in Master (new)"] == 15
    assert s["Blank keys in Master"] == 1
    assert s["Duplicate rows in Current (extra copies)"] == len(c) - c["Enrollment Number"].nunique()
    assert s["Duplicate rows in Master (extra copies)"] == 1
    d = ops.duplicate_rows(m, ["Enrollment No"])
    assert len(d) == 2 and (d["Duplicate Count"] == 2).all()


def test_merge_modes(data):
    m, c, logged, _ = data
    kw = dict(pad=8)
    left, info = ops.merge_tables(m, c, ["Enrollment No"], ["Enrollment Number"], "left", **kw)
    assert len(left) == len(m) and (left["Match Status"] == "Matched").sum() == len(logged)
    assert info["duplicate_keys_in_lookup_table_ignored"] == len(c) - c["Enrollment Number"].nunique()
    inner, _ = ops.merge_tables(m, c, ["Enrollment No"], ["Enrollment Number"], "inner", **kw)
    assert len(inner) == len(logged)
    outer, _ = ops.merge_tables(m, c, ["Enrollment No"], ["Enrollment Number"], "outer", **kw)
    assert len(outer) == len(m) + 15
    new = outer[outer["Match Status"] == "Only in Current"]
    assert len(new) == 15 and new["Enrollment No"].notna().all()
    assert len(ops.append_tables(m, c)) == len(m) + len(c)


def test_group_analysis_matches_independent_count(data):
    m, c, logged, _ = data
    fl = ops.login_flags(m, c, ["Enrollment No"], ["Enrollment Number"], 8)
    g = ops.group_login(m, fl, ["District"], "College Code")
    assert g["Total Students"].sum() == len(m) and g["Login Students"].sum() == len(logged)
    exp = logged.groupby("District").size()
    for _, r in g.iterrows():
        assert r["Login Students"] == exp.get(r["District"], 0)
        assert r["Login %"] == round(r["Login Students"] / r["Total Students"] * 100, 2)
    course = ops.course_login(m, fl, "Course")
    assert set(course["Course"]) == {"BA", "BSc", "BCom"}
    col = ops.group_login(m, fl, ["College Code"])
    assert len(ops.rank_colleges(col, 10)) == 10
    assert (ops.zero_login(col)["Login Students"] == 0).all()
    assert (ops.below_pct(col, 50)["Login %"] < 50).all()


def test_lookup_formulas(data):
    m, c, _, _ = data
    r, _ = ops.lookup(c, m, ["Enrollment Number"], ["Enrollment No"], ["Student Name"], 8, "Not found")
    assert (r["Lookup Status"] == "Not found").sum() == 15
    assert r.loc[r["Lookup Status"] == "Not found", "Student Name"].eq("Not found").all()
    pos = ops.match_position(c, m, ["Enrollment Number"], ["Enrollment No"], 8)
    assert (pos["MATCH Position"] == "#N/A").sum() == 15
    em = ops.exact_match(pd.DataFrame({"a": ["x ", "Y", ""], "b": ["X", "z", ""]}), "a", "b")
    assert list(em["Exact Match"]) == ["Yes", "No", "No"]


def test_calculations():
    df = pd.DataFrame({"d": ["A", "A", "B"], "n": ["10", "5", "1,000"], "t": ["20", "0", "x"]})
    assert ops.sum_col(df, "n")[0] == 1015
    assert ops.sum_col(df, "n", [("d", "=", "a")])[0] == 15
    assert ops.count_rows(df, [("d", "=", "A"), ("n", ">", "6")])[0] == 1
    assert list(ops.if_column(df, [("n", "≥", "10")], "Y", "N", "r")["r"]) == ["Y", "N", "Y"]
    p = ops.percentage_column(df, "n", "t")
    assert p["Percentage"].iloc[0] == 50.0 and pd.isna(p["Percentage"].iloc[1])
    assert list(ops.difference_column(df, "n", "t")["Difference"].fillna(-1)) == [-10, 5, -1]
    r, n = ops.iferror_column(pd.DataFrame({"a": ["#N/A", "", "5"]}), "a", "0")
    assert list(r["a"]) == ["0", "0", "5"] and n == 2


def test_single_sheet_tools():
    df = pd.DataFrame({"Name": [" ramesh  kumar sharma", "Sita", ""], "D": ["x", "x", ""]})
    s = ops.split_name(df, "Name")
    assert s["First Name"].iloc[0] == "ramesh" and s["Last Name"].iloc[0] == "kumar sharma" and s["Last Name"].iloc[1] == ""
    cl, rep = ops.clean_data(df, ["Name"], case="Title Case")
    assert cl["Name"].iloc[0] == "Ramesh Kumar Sharma" and rep["empty_rows_removed"] == 1
    fr, n = ops.find_replace(df, ["D"], "X", "Y")
    assert n == 2 and list(fr["D"]) == ["Y", "Y", ""]
    summ, rows = ops.blank_report(df)
    assert len(rows) == 1
    assert list(ops.group_summary(df, ["D"])["Count"]) == [1, 2]


def test_excel_roundtrip_keeps_zeros(data):
    m, _, _, out = data
    b = io.to_excel_bytes({"A": m.head(3), "Very:Long/Name" * 5: m.head(1)})
    p = Path(TMP) / "rt.xlsx"
    p.write_bytes(b)
    back = io.read_sheets(p)
    assert back["A"]["Enrollment No"].iloc[0] == "00000001"


def test_ai_prompts_and_questions(data):
    m, c, logged, _ = data
    cases = {"Find total login students district-wise.": "district_login",
             "Show the top 10 colleges based on login percentage.": "top_college",
             "Find all colleges where login percentage is zero.": "zero_college",
             "Compare Master Data with Current Data using Enrollment Number.": "compare",
             "Find students who are present in Master Data but missing in Current Data.": "master_not_in_current",
             "Find students present in Current Data but missing in Master Data": "current_not_in_master",
             "Calculate total BA, BSc and BCom students and their login percentages.": "course_login",
             "Show district-wise total colleges, total students and login students.": "district_summary",
             "colleges with login less than 50%": "below_pct",
             "bottom 5 colleges by login": "bottom_college",
             "jila wise login students dikhao": "district_login",
             "duplicate enrollment": "duplicates"}
    for text, intent in cases.items():
        assert ai.parse(text).intent == intent, text
    assert ai.parse("write me a poem") is None
    cfg = {"m_key": "Enrollment No", "c_key": "Enrollment Number", "pad": 8, "district": "District", "college": "College Code", "course": "Course"}
    plan = ai.parse("district wise total colleges total students and login students")
    text, res = ai.run(plan, cfg, m, c)
    assert res["District-wise"]["Login Students"].sum() == len(logged)
    # missing column -> must ask, not guess
    q = ai.unresolved(ai.parse("top 10 colleges login"), {**cfg, "college": None}, m, c)
    assert q and q[0]["concept"] == "college" and "College Code" in q[0]["suggested"]
    assert len(ai.run(ai.parse("master but missing in current"), cfg, m, c)[1]["Missing in Current"]) == len(m) - len(logged)


def test_storage_and_delete(data):
    _, _, _, out = data
    p = io.store_upload("master", "my.xlsx", (out / "master.xlsx").read_bytes())
    io.store_upload("master", "my2.xlsx", (out / "master.xlsx").read_bytes())
    assert len(list((io.DIRS["master"] / "backup").glob("*"))) == 1
    io.store_upload("current", "c.xlsx", (out / "current.xlsx").read_bytes())
    assert io.delete_temp_uploads() == 1 and io.stored_path("current") is None
    with pytest.raises(ValueError):
        io.store_upload("current", "bad.exe", b"x")
