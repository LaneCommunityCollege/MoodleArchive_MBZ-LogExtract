# Moodle Backup Log Extract

A Python script that turns the activity logs inside Moodle course backups (`.mbz`) into readable Excel workbooks, one per course.

Moodle stores course logs in backups as raw XML: numeric user IDs, context IDs, object IDs and an encoded `other` field. To make them usable, the script looks each ID up elsewhere in the same backup (users, roles, activities, sections, gradebook, quiz attempts, forum posts, calendar, groups). The result shows who did what, where, and to whom, with times in Pacific time.

Built in December 2026 so instructors could review student activity from courses archived during the Moodle-to-Canvas migration, after the production Moodle site was decommissioned. Nothing in the code depends on a live Moodle site.

**This README is the user guide.** Maintainers should also read [docs/CODE_REFERENCE.md](docs/CODE_REFERENCE.md).

### Package contents

| Path | What it is |
| --- | --- |
| `extract_mbz_logs.py` | The script. Reads every `.mbz` in `Inbox/` and writes one workbook per backup to `Outbox/` |
| `requirements.txt` | Python packages (only `openpyxl`) |
| `tests/` | Synthetic backup generator and end-to-end test (`bash tests/run_tests.sh`) |
| `docs/CODE_REFERENCE.md` | How the script resolves IDs, and how to extend it |
| `.gitignore` | Keeps backups, extracted folders and workbooks (all contain student data) out of Git |

---

## Contents

1. [Privacy and data handling](#privacy-and-data-handling)
2. [Assumptions](#assumptions)
3. [Requirements](#requirements)
4. [Quick start](#quick-start)
5. [Step by step](#step-by-step)
6. [Understanding the output](#understanding-the-output)
7. [Reading the Details column](#reading-the-details-column)
8. [System events](#system-events)
9. [Options and customization](#options-and-customization)
10. [Testing](#testing)
11. [Limitations and troubleshooting](#limitations-and-troubleshooting)
12. [Version history](#version-history)

---

## Privacy and data handling

**The backups and the workbooks contain student education records.** Names, L-numbers, IP addresses, grades and activity history are all FERPA-protected.

- Share a workbook only with the instructor of record, or someone with a legitimate educational interest in that course.
- Store backups and workbooks in approved locations (not personal cloud drives) and delete them when the request is complete.
- **Never commit `.mbz` files, extracted backup folders or workbooks to Git.** The supplied `.gitignore` blocks the usual names (`Inbox/`, `Outbox/`, `*.mbz`, `*.xlsx`, `backup-moodle2-*/`). Check `git status` before every commit anyway.
- The **IP Address** column is kept by design for investigations. Delete that column before sharing a workbook if it isn't needed.
- The code holds no credentials, hostnames or student data. Tests use invented people and courses only.

## Assumptions

- **Backups include users and logs.** This is the opposite of the participant-scrubbed backups used for content work. A backup made without "Include course logs" has no logstores and produces an empty Logs sheet, with a warning.
- **Backups are read, never modified.** Archives are streamed. The only thing written to disk is each `logstores.xml`, spooled to a temporary folder that's deleted automatically.
- **Formats:** reads both `.mbz` formats Moodle has used (tar.gz and zip). Developed against Moodle 4.x / Open LMS backups (2024–2026) and written to handle 3.x.
- **Standard log store only.** Rows come from `logstore_standard`. The legacy log (`logs.xml`) is empty in modern backups and isn't read.

## Requirements

- Python 3.9 or newer (`python3 --version`)
- `openpyxl`. On macOS with Homebrew Python, `pip install` is blocked system-wide (PEP 668), so use a virtual environment in the project folder:
  ```
  python3 -m venv .venv
  source .venv/bin/activate        # repeat in every new Terminal window
  pip install -r requirements.txt
  ```
- Everything else uses the Python standard library.
- Memory: the logs for one course are held in memory while sorting. A course with ~64,000 log rows peaked at about 135 MB and ran in about 14 seconds.
- Disk: temporary space roughly equal to the uncompressed size of the logstore files (usually under 50 MB per course).

## Quick start

```bash
# 1. Put the course backups in Inbox/ (next to the script)
# 2. Run the script
python3 extract_mbz_logs.py

# 3. Open the workbooks in Outbox/
```

Example console output:

```
[1/2] backup-moodle2-course-100001-bio_101_w26_(doe_jane_12345)-20260115-0930.mbz
  12,950 log rows, 36 last-access rows -> BIO 101 W26 (Doe Jane 12345) - Log Extract 20260115-0930.xlsx (3.0s)
[2/2] ...
Done. 2 succeeded, 0 failed. Output: /path/to/Outbox
```

## Step by step

### 1. Set up the folder

```
MoodleArchive_MBZ-LogExtract/
├── extract_mbz_logs.py
├── Inbox/      put .mbz files here (created by you)
└── Outbox/     workbooks are written here (created automatically)
```

Any file ending in `.mbz` (any letter case) in `Inbox/` is processed. Subfolders aren't searched.

### 2. Run it

```bash
python3 extract_mbz_logs.py
```

Use other folders with `--inbox` and `--outbox`:

```bash
python3 extract_mbz_logs.py --inbox /Volumes/Archive/requests/2026-12 --outbox ~/Desktop/log_extracts
```

If one backup fails (corrupt or truncated archive), the script reports `ERROR`, keeps going with the rest, and exits with status 1 at the end.

### 3. Check the results

Open the **About** sheet first. It shows the course, the date range of the logs, the row counts, and any user IDs that appear in the logs but weren't in the backup.

### 4. Re-running

Workbooks are overwritten each run. With `--skip-existing`, backups whose workbook already exists are skipped, which is useful when adding a few new backups to a large Inbox.

### Output file names

Workbook names come from the backup file name:

```
backup-moodle2-course-100001-bio_101_w26_(doe_jane_12345)-20260115-0930.mbz
                      └─id─┘ └─course─┘ └──instructor/CRN──┘ └backup date┘
→ BIO 101 W26 (Doe Jane 12345) - Log Extract 20260115-0930.xlsx
```

The course part is upper-cased and the part in parentheses is title-cased. A file that doesn't follow Moodle's naming pattern is named `<original name> - Log Extract.xlsx`.

The output is `.xlsx`. The older `.xls` format can't hold more than 65,536 rows, which busy courses exceed.

## Understanding the output

Each workbook has three sheets. Every sheet has a frozen header row and filter buttons.

### Logs

One row per log entry from the course log and every activity's log, sorted oldest to newest.

| Column | Meaning |
| --- | --- |
| `Date/Time (Pacific)` | When it happened. Converted from Unix time to Pacific time, with daylight saving applied per date. A real Excel date, so it sorts and filters. |
| `Moodle User ID` | The internal Moodle ID of the person who did it |
| `User (L-Number / Name)` | `L00000020 (Alex Rivera)`. Non-L-number accounts show the username, e.g. `svc_sync (Sync Service)`. |
| `Role` | That person's course role **when the backup was made**, not when the event happened |
| `Event Name` | Moodle's event, e.g. `\mod_quiz\event\attempt_submitted` (component, then event) |
| `Component`, `Action`, `Target` | The parts of the event name, for filtering |
| `Activity / Location` | Where it happened: `Course: BIO 101 …`, `Quiz: Week 1 Quiz`, `Block: calendar_month` |
| `Section` | The course section of that activity (blank for course-level events) |
| `Object` | The specific record acted on: `Attempt #2 (finished) — L00000020 (Alex Rivera)`, a forum post subject, a grade, a calendar event, a group |
| `Object Table`, `Object ID` | Moodle's raw table and ID for the object |
| `Related User ID`, `Related User`, `Related User Role` | The person the action was done *to*, e.g. the student who was graded or enrolled |
| `Details` | Moodle's encoded `other` data, decoded, with IDs replaced by names (see below) |
| `CRUD` | Create, Read, Update or Delete |
| `Education Level` | Moodle's classification: Teaching, Participating or Other |
| `IP Address` | The IP the request came from (blank for automated events) |
| `Real User (Logged in as)` | Filled in when an admin used "Log in as" to act as this user |
| `System Event` | `Yes` for automated activity (see [System events](#system-events)) |
| `Anonymous` | `Yes` for events Moodle recorded anonymously (e.g. anonymous feedback) |
| `Log ID` | Moodle's log row ID |
| `Log Source` | Which file in the backup the row came from (`course` or `activities/quiz_7001`) |

**Special user labels**

| Label | Meaning |
| --- | --- |
| `System (cron/CLI)` | User ID -1: scheduled tasks or command-line scripts (e.g. grade recalculation) |
| `Not logged in` | User ID 0: visitors who weren't signed in |
| `Guest` | User ID 1: the guest account |
| `Unknown user (ID n)` | A real account that isn't in the backup's `users.xml`, usually someone unenrolled before the backup was made. The backup has no name for them. |
| `No course role at backup time` | The person had no role in the course when it was backed up (dropped students, admins, integration accounts) |

### Last Access

From `course/loglastaccess.xml`: the last time each user accessed the course, newest first. Columns are `Moodle User ID`, `User (L-Number / Name)`, `Role` and `Last Access (Pacific)`.

### About

Course short and full name, Moodle course ID, source backup, when the workbook was generated, row counts, first and last log dates, user IDs missing from the backup, and short column notes for instructors.

### Useful filters for instructors

- **One student's activity:** filter `User (L-Number / Name)` to that student.
- **Everything done to one student** (grades, enrolment changes, overrides): filter `Related User`.
- **Hide automated noise:** filter `System Event` = `No`.
- **Quiz attempts:** filter `Event Name` containing `mod_quiz\event\attempt`.
- **When work was submitted:** filter `Action` = `submitted`.

## Reading the Details column

`Details` holds the event's extra data as `Label: value` pairs separated by `|`. Examples:

| Event | Details |
| --- | --- |
| `\mod_quiz\event\attempt_submitted` | `Submitted by: L00000020 (Alex Rivera) \| Quiz: Week 1 Quiz \| Student online: Yes` |
| `\core\event\user_graded` | `Grade item: Week 1 Quiz \| Overridden: No \| Final grade: 9.5` |
| `\core\event\calendar_event_updated` | `Starts: 2026-01-06 00:00 \| Name: Week 1 Quiz closes` |
| `\core\event\course_module_completion_updated` | `Related user: L00000020 (Alex Rivera) \| Completion: Complete` |
| `\core\event\user_enrolment_deleted` | `Enrolment status: Active \| Enrolment starts: 2026-01-04 00:00 \| Enrolment method: manual` |

What the decoding does:

- User IDs become `L-number (Name)`; quiz, forum, assignment, discussion, post, activity, grade item, group and section IDs become names.
- Unix timestamps become Pacific `YYYY-MM-DD HH:MM`; zero times ("no end date") are left out.
- Quiz page numbers count from 1, as students see them.
- Forum post and submission text is stripped of HTML and cut to 300 characters.
- Values that repeat other columns (course name, context IDs, backup IDs) are left out.
- Keys without a friendly label appear under Moodle's own name (e.g. `stepindex: 0`).

## System events

Rows are flagged `System Event = Yes` when any of these apply:

- The user is `-1` (cron/CLI).
- The user's username is in `SYSTEM_USERNAMES` (default: `laneonline`, the integration account) or was passed with `--system-user`.
- The event's data has `source` set to `block_conduit` (Open LMS Conduit enrolment/course sync).

System rows are kept so the record is complete; filter them out to see only human activity. In a typical course, Conduit's `course_updated` events make up a large share of course-level rows.

## Options and customization

```
python3 extract_mbz_logs.py [--inbox PATH] [--outbox PATH] [--skip-existing]
                            [--system-user USERNAME ...] [--version]
```

| Option | Default | Effect |
| --- | --- | --- |
| `--inbox PATH` | `Inbox/` next to the script | Folder of `.mbz` files |
| `--outbox PATH` | `Outbox/` next to the script | Where workbooks are written (created if missing) |
| `--skip-existing` | off | Don't rebuild a workbook that already exists |
| `--system-user USERNAME` | none | Also flag this account's actions as System Events. Repeat for more than one. |
| `--version` | | Print the version |

Settings at the top of `extract_mbz_logs.py`:

| Setting | Purpose |
| --- | --- |
| `PACIFIC` | Time zone for all dates (`America/Los_Angeles`) |
| `SYSTEM_USERNAMES`, `SYSTEM_SOURCES` | What counts as a System Event |
| `DETAILS_TEXT_LIMIT` | How much post or submission text is kept in Details (300 characters) |
| `MOD_LABELS` | Friendly activity type names (`resource` → `File`, `lti` → `External tool`) |
| `KEY_LABELS`, `SKIP_KEYS` | Friendly names for Details keys, and keys to leave out |

## Testing

```bash
bash tests/run_tests.sh
```

Builds a synthetic backup in both tar.gz and zip formats (invented course and people), runs the script, and checks 32 things in the workbook: row counts, sorting, Pacific time conversion, name, role, context, section and object resolution, Details decoding, system-event flags, unknown users, and the Last Access and About sheets. Run it after any change to the script.

The script was also validated against six real course backups (13,000–64,000 log rows each). In every case the workbook row count matched the number of `<logstore_standard_log>` entries in the archive.

## Limitations and troubleshooting

- **Unknown users can't be named.** Moodle includes only users who still had a connection to the course in `users.xml`. Anyone unenrolled earlier appears as `Unknown user (ID n)`. Their ID can be looked up in another system (SIS, an older backup of the same course) if needed.
- **Roles are a snapshot.** The `Role` column reflects the backup date. To see role changes over time, filter `Event Name` for `role_assigned` / `role_unassigned`.
- **Some objects can't be resolved.** Records deleted before the backup (deleted groups, calendar events, forum posts) and records Moodle doesn't include in backups (completion records, assignment submission sub-records, forum subscriptions) leave `Object` blank. `Object Table` and `Object ID` are always filled in.
- **Course names in Details can look out of date.** Conduit `course_updated` events record the name the sync sent at that moment, which may be an earlier instructor or section name. This is accurate to the log.
- **Very large courses:** a course with more than 1,048,575 log rows (Excel's limit) is split across `Logs (1)`, `Logs (2)`, and so on.
- **`No .mbz files found`:** check the `--inbox` path, and that files end in `.mbz`.
- **`not a recognized .mbz file`:** the file is neither gzip/tar nor zip, usually a failed or partial download. Re-download it.
- **`No logstores.xml found`:** the backup was made without logs. A new backup with "Include course logs" is needed; the data can't be recovered from this file.
- **`ModuleNotFoundError: openpyxl`:** activate the virtual environment (`source .venv/bin/activate`) or install the requirements.
- **Time zone errors on Windows:** run `pip install tzdata`.

## Version history

| Version | Date | Changes |
| --- | --- | --- |
| 1.0.0 | 2026-12 | First release |
