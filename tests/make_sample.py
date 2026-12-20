"""Create sample Master + Current Excel files for testing:  python tests/make_sample.py <out_dir>"""
import random
import sys
from pathlib import Path

import pandas as pd

DISTRICTS = ["Jaipur", "Jodhpur", "Udaipur", "Kota", "Ajmer"]
COURSES = {"BA": "B.A. Part 1", "BSc": "B.Sc. Part 1", "BCom": "B.Com. Part 1"}


def build(out: Path, n_per_course=200, seed=7):
    random.seed(seed)
    out.mkdir(parents=True, exist_ok=True)
    colleges = [(f"{i:04d}", f"Govt College {i}", DISTRICTS[i % 5]) for i in range(1, 21)]  # codes with leading zeros
    sheets, truth = {}, []
    n = 0
    for sheet, course in COURSES.items():
        rows = []
        for _ in range(n_per_course):
            n += 1
            code, cname, dist = random.choice(colleges)
            rows.append({"Enrollment No": f"{n:08d}", "Student Name": f"Student{n} Kumar Sharma",
                         "College Code": code, "College Name": cname, "District": dist, "Course": course})
        sheets[sheet] = pd.DataFrame(rows)
    # inject problems: a duplicate enrollment and a blank enrollment in BA
    sheets["BA"].loc[5, "Enrollment No"] = sheets["BA"].loc[4, "Enrollment No"]
    sheets["BA"].loc[9, "Enrollment No"] = ""
    with pd.ExcelWriter(out / "master.xlsx") as xw:
        for k, v in sheets.items():
            v.to_excel(xw, sheet_name=k, index=False)
    master = pd.concat(sheets.values(), ignore_index=True)
    # current: ~60% of master logged in; stored as NUMBERS (Excel drops leading zeros) + 15 new + 1 duplicate
    logged = master[master["Enrollment No"] != ""].sample(frac=0.6, random_state=1)
    cur = pd.DataFrame({"Enrollment Number": [int(x) for x in logged["Enrollment No"]],
                        "Login Date": "2026-12-01", "Mobile": "9999999999"})
    new = pd.DataFrame({"Enrollment Number": range(90000001, 90000016), "Login Date": "2026-12-02", "Mobile": "8888888888"})
    cur = pd.concat([cur, new, cur.iloc[[0]]], ignore_index=True)
    cur.to_excel(out / "current.xlsx", index=False)
    return master, cur, logged


if __name__ == "__main__":
    build(Path(sys.argv[1] if len(sys.argv) > 1 else "sample_data"))
    print("Sample files created.")
