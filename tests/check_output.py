#!/usr/bin/env python3
"""
Check the workbook produced from the synthetic backup in tests/make_fake.py.

Usage:
    python3 tests/check_output.py OUTBOX_DIR
Exits 0 when every check passes, 1 otherwise.
"""

import sys
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
from make_fake import EXPECTED_LOG_ROWS  # noqa: E402

EXPECTED_FILE = "BIO 101 W26 (Doe Jane 12345) - Log Extract 20260115-0930.xlsx"

failures = []


def check(label, condition, detail=""):
    print(f"  {'PASS' if condition else 'FAIL'}  {label}" + (f"  ({detail})" if detail and not condition else ""))
    if not condition:
        failures.append(label)


def main(outbox: Path):
    path = outbox / EXPECTED_FILE
    check("workbook named from the backup file name", path.exists(), str(list(outbox.iterdir())))
    if not path.exists():
        return 1
    wb = load_workbook(path, read_only=True)
    check("sheets are Logs, Last Access, About", wb.sheetnames == ["Logs", "Last Access", "About"],
          str(wb.sheetnames))

    rows = list(wb["Logs"].iter_rows(values_only=True))
    header, data = rows[0], rows[1:]
    col = {name: i for i, name in enumerate(header)}
    by_id = {r[col["Log ID"]]: r for r in data}

    check("every log row extracted (course + activity logstores)", len(data) == EXPECTED_LOG_ROWS,
          f"got {len(data)}")
    check("rows sorted by time", [r[col["Log ID"]] for r in data] == list(range(1, EXPECTED_LOG_ROWS + 1)),
          str([r[col["Log ID"]] for r in data]))
    check("dates are real datetimes", all(isinstance(r[0], datetime) for r in data))
    check("epoch converted to Pacific time", by_id[1][0] == datetime(2026, 1, 5, 0, 0, 0), str(by_id[1][0]))

    r = by_id[3]
    check("user shown as L-number (Full Name)", r[col["User (L-Number / Name)"]] == "L00000020 (Alex Rivera)",
          r[col["User (L-Number / Name)"]])
    check("role name falls back to standard name when blank", r[col["Role"]] == "Student", r[col["Role"]])
    check("course context resolved", r[col["Activity / Location"]] == "Course: BIO 101 W26 (Doe 12345)")

    r = by_id[2]
    check("activity context resolved", r[col["Activity / Location"]] == "Quiz: Week 1 Quiz")
    check("section resolved", r[col["Section"]] == "Week 1")
    check("quiz attempt object resolved", r[col["Object"]].startswith("Attempt #2 (finished)"), r[col["Object"]])
    check("details decode quiz and submitter",
          "Quiz: Week 1 Quiz" in r[col["Details"]] and "Submitted by: L00000020 (Alex Rivera)" in r[col["Details"]],
          r[col["Details"]])

    r = by_id[1]
    check("integration account flagged as system event", r[col["System Event"]] == "Yes")
    check("teacher course view not flagged", by_id[3][col["System Event"]] == "No")

    r = by_id[4]
    check("user -1 labelled as system", r[col["User (L-Number / Name)"]] == "System (cron/CLI)")
    check("grade item resolved in details", "Grade item: Week 1 Quiz" in r[col["Details"]], r[col["Details"]])
    check("final grade trimmed", "Final grade: 9.5" in r[col["Details"]], r[col["Details"]])
    check("grade_grades object resolved", r[col["Object"]] == "Week 1 Quiz for L00000020 (Alex Rivera)",
          r[col["Object"]])
    check("related user resolved", r[col["Related User"]] == "L00000020 (Alex Rivera)")

    r = by_id[5]
    check("user missing from users.xml labelled", r[col["User (L-Number / Name)"]] == "Unknown user (ID 44444)")
    check("missing user role noted", r[col["Role"]] == "No course role at backup time")

    r = by_id[6]
    check("calendar event object resolved", r[col["Object"]] == "Week 1 Quiz closes")
    check("timestamps in details converted", "Starts: 2026-01-06 00:00" in r[col["Details"]], r[col["Details"]])
    check("zero repeatid suppressed", "repeatid" not in r[col["Details"]], r[col["Details"]])

    check("group object resolved", by_id[7][col["Object"]] == "Group: Group A", by_id[7][col["Object"]])
    check("nested enrolment summarised",
          by_id[8][col["Details"]].startswith("Enrolment status: Active | Enrolment starts: 2026-01-04"),
          by_id[8][col["Details"]])
    check("'log in as' real user shown", by_id[9][col["Real User (Logged in as)"]] == "L00000010 (Jane Doe)")
    check("forum discussion resolved (HTML entities decoded)", by_id[10][col["Object"]] == "Welcome & syllabus",
          by_id[10][col["Object"]])

    la = list(wb["Last Access"].iter_rows(min_row=2, values_only=True))
    check("last access rows extracted", len(la) == 2, str(la))
    check("last access sorted newest first", [r[0] for r in la] == [10, 20], str([r[0] for r in la]))

    about = {r[0]: r[1] for r in wb["About"].iter_rows(values_only=True) if r and r[0]}
    check("About lists unknown users", about.get("Users in logs not in backup") == "44444",
          str(about.get("Users in logs not in backup")))
    return 1 if failures else 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    code = main(Path(sys.argv[1]))
    print(f"\n{'All checks passed.' if not code else f'{len(failures)} check(s) failed.'}")
    sys.exit(code)
