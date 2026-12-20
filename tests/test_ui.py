"""Smoke-test the Streamlit UI end to end with sample files (no browser needed)."""
import os, sys, tempfile
from pathlib import Path

TMP = tempfile.mkdtemp()
os.environ["EXCEL_MANAGER_DATA"] = TMP
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT)); sys.path.insert(0, str(ROOT / "tests"))

import pytest
from streamlit.testing.v1 import AppTest
from core import io_utils as io
import make_sample

APP = str(ROOT / "app.py")


@pytest.fixture(scope="module", autouse=True)
def loaded():
    out = Path(TMP) / "s"
    make_sample.build(out)
    for kind, f in (("master", "master.xlsx"), ("current", "current.xlsx"), ("single", "master.xlsx")):
        p = io.store_upload(kind, f, (out / f).read_bytes())
        sh = io.read_sheets(p)
        io.update_settings(**{kind: {"orig_name": f, "header": 1, "sheets": list(sh), "saved": "t"}})
    io.update_settings(mapping={"m_key": "Enrollment No", "c_key": "Enrollment Number", "district": "District",
                                "college": "College Code", "course": "Course", "name": "Student Name", "pad": 8,
                                "login_mode": "present", "login_col": None, "login_vals": []})


def fresh(page=0):
    at = AppTest.from_file(APP, default_timeout=60).run()
    assert not at.exception, at.exception
    if page:
        at.sidebar.radio[0].set_value(at.sidebar.radio[0].options[page]).run()
        assert not at.exception, at.exception
    return at


def test_dashboard_numbers():
    at = fresh()
    vals = {m.label: m.value for m in at.metric}
    assert vals["Total Master Records"] == "600"
    assert vals["Login Percentage"].endswith("%")


def test_every_page_renders():
    for i in range(5):
        at = fresh(i)
        assert not at.error, [e.value for e in at.error]


def test_page3_run_merge():
    at = fresh(2)
    [b for b in at.button if "Run comparison" in b.label][0].click().run()
    assert not at.exception and not at.error, [e.value for e in at.error]
    assert at.get("download_button")


def test_page2_every_operation_runs():
    at = fresh(1)
    ops_list = at.selectbox[0].options
    assert len(ops_list) == 25
    for op in ops_list:
        at = fresh(1)
        at.selectbox[0].set_value(op).run()
        assert not at.exception, (op, at.exception)
        btn = [b for b in at.button if "Execute" in b.label]
        if not btn:
            continue
        # sensible inputs for the ones that need columns chosen
        if op.endswith(("VLOOKUP", "XLOOKUP", "INDEX MATCH")):
            ret = [m for m in at.multiselect if m.label.startswith("Column(s) to return")][0]
            ret.set_value(["Login Date"]).run()
            tsel = [s for s in at.selectbox if s.label.startswith("Table A")][0]
            kb = [s for s in at.selectbox if s.label.startswith("Table B")][0]
            tsel.set_value("Current Data").run(); kb.set_value("Master Data").run()
            [m for m in at.multiselect if "in A" in m.label][0].set_value(["Enrollment Number"]).run()
            [m for m in at.multiselect if "in B" in m.label][0].set_value(["Enrollment No"]).run()
            ret = [m for m in at.multiselect if m.label.startswith("Column(s) to return")][0]
            ret.set_value(["Student Name"]).run()
        btn = [b for b in at.button if "Execute" in b.label][0]
        btn.click().run()
        assert not at.exception, (op, at.exception)
        errs = [e.value for e in at.error]
        if op.endswith(("VLOOKUP", "XLOOKUP", "INDEX MATCH")):
            assert not errs, (op, errs)
            assert at.get("download_button")


def test_page5_ai_and_question_flow():
    at = fresh(4)
    at.text_area[0].set_value("Show the top 10 colleges based on login percentage").run()
    [b for b in at.button if "Understand" in b.label][0].click().run()
    assert not at.exception and not at.error, [e.value for e in at.error]
    assert at.get("download_button")
    # unknown request must be declined
    at.text_area[0].set_value("write a poem").run()
    [b for b in at.button if "Understand" in b.label][0].click().run()
    assert any("could not understand" in e.value for e in at.error)
    # missing column -> asks the user
    io.update_settings(mapping={**io.load_settings()["mapping"], "college": None})
    at = fresh(4)
    at.text_area[0].set_value("colleges where login percentage is zero").run()
    [b for b in at.button if "Understand" in b.label][0].click().run()
    assert any("which columns" in w.value for w in at.warning)
    assert not at.get("download_button")


def test_page4_single_sheet_tools():
    at = fresh(3)
    # duplicates -> remove
    at.multiselect(key="s_dc").set_value(["Enrollment No"]).run()
    [b for b in at.button if "Remove duplicates" in b.label][0].click().run()
    assert not at.exception and any("Removed 1 duplicate" in x.value for x in at.success), [x.value for x in at.success]
    # split name
    at = fresh(3)
    at.selectbox(key="s_sn").set_value("Student Name").run()
    [b for b in at.button if b.label.endswith("Split")][0].click().run()
    assert not at.exception and any("split" in x.value.lower() for x in at.success)
    # find & replace
    at = fresh(3)
    at.text_input(key="s_f").set_value("Jaipur").run()
    at.text_input(key="s_r").set_value("JAIPUR-X").run()
    [b for b in at.button if "Replace all" in b.label][0].click().run()
    assert not at.exception and any("cells changed" in x.value for x in at.success)
    # prepare download
    at = fresh(3)
    [b for b in at.button if "Prepare Excel" in b.label][0].click().run()
    assert not at.exception and at.get("download_button")
