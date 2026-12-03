#!/usr/bin/env python3
"""
extract_mbz_logs.py

Builds a human-readable Excel log report from each Moodle course backup (.mbz)
in an "Inbox" folder and writes one workbook per backup to an "Outbox" folder.

Each workbook contains:
  * Logs         - every row from course/logstores.xml and activities/*/logstores.xml,
                   with user IDs, contexts, objects and the encoded "other" field
                   resolved against the rest of the backup (users.xml, roles,
                   activities, sections, gradebook, forums, quiz attempts, calendar).
  * Last Access  - course/loglastaccess.xml (last time each user accessed the course).
  * About        - course details, row counts and a short column guide.

Archives are read as a stream; nothing is extracted to disk except the
logstores.xml files, which are spooled to a temporary folder and removed afterward.

Usage:
    python3 extract_mbz_logs.py                      # uses ./Inbox and ./Outbox next to this script
    python3 extract_mbz_logs.py --inbox PATH --outbox PATH
    python3 extract_mbz_logs.py --skip-existing      # do not rebuild workbooks that already exist
    python3 extract_mbz_logs.py --system-user svc_sync   # flag another integration account

See README.md for the full guide.

Requirements: Python 3.9+ and openpyxl  (python3 -m pip install openpyxl)
"""

import argparse
import base64
import html
import json
import re
import sys
import tarfile
import tempfile
import time
import zipfile
from datetime import datetime
from pathlib import Path
import xml.etree.ElementTree as ET

try:
    from zoneinfo import ZoneInfo
except ImportError:  # pragma: no cover
    sys.exit("Python 3.9 or newer is required.")

try:
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:  # pragma: no cover
    sys.exit("openpyxl is required. Install it with:  python3 -m pip install openpyxl")


# --------------------------------------------------------------------------- settings

__version__ = "1.0.0"

PACIFIC = ZoneInfo("America/Los_Angeles")
NULL = "$@NULL@$"

# Accounts whose actions are integrations/automation rather than people.
SYSTEM_USERNAMES = {"laneonline"}
# Values of other['source'] that mark an event as automated.
SYSTEM_SOURCES = {"block_conduit"}
# Moodle's reserved user IDs.
SPECIAL_USERS = {-1: "System (cron/CLI)", 0: "Not logged in", 1: "Guest"}

EXCEL_MAX_DATA_ROWS = 1_048_575  # one row reserved for the header
DETAILS_TEXT_LIMIT = 300         # max characters kept from post/submission text in Details

MOD_LABELS = {
    "assign": "Assignment", "attendance": "Attendance", "book": "Book", "chat": "Chat",
    "choice": "Choice", "data": "Database", "feedback": "Feedback", "folder": "Folder",
    "forum": "Forum", "glossary": "Glossary", "h5pactivity": "H5P", "hvp": "H5P",
    "imscp": "IMS content package", "kalvidassign": "Kaltura assignment",
    "kalvidres": "Kaltura video", "label": "Text and media area", "lesson": "Lesson",
    "lti": "External tool", "page": "Page", "questionnaire": "Questionnaire", "quiz": "Quiz",
    "resource": "File", "scorm": "SCORM", "subsection": "Subsection", "survey": "Survey",
    "turnitintooltwo": "Turnitin", "url": "URL", "wiki": "Wiki", "workshop": "Workshop",
    "zoom": "Zoom",
}

CRUD = {"c": "Create", "r": "Read", "u": "Update", "d": "Delete"}
EDU_LEVEL = {"0": "Other", "1": "Teaching", "2": "Participating"}
COMPLETION = {0: "Incomplete", 1: "Complete", 2: "Complete (pass)", 3: "Complete (fail)"}
STANDARD_ROLES = {
    "manager": "Manager", "coursecreator": "Course creator", "editingteacher": "Teacher",
    "teacher": "Non-editing teacher", "student": "Student", "guest": "Guest",
    "user": "Authenticated user", "frontpage": "Authenticated user on site home",
}

# Records inside activity XML files that log rows can point at (objecttable/objectid).
# (module, element tag) -> objecttable
ACTIVITY_RECORDS = {
    ("quiz", "attempt"): "quiz_attempts",
    ("quiz", "override"): "quiz_overrides",
    ("forum", "discussion"): "forum_discussions",
    ("forum", "post"): "forum_posts",
    ("assign", "submission"): "assign_submission",
    ("assign", "grade"): "assign_grades",
    ("assign", "override"): "assign_overrides",
    ("book", "chapter"): "book_chapters",
    ("glossary", "entry"): "glossary_entries",
    ("lesson", "page"): "lesson_pages",
    ("wiki", "page"): "wiki_pages",
    ("workshop", "submission"): "workshop_submissions",
    ("choice", "answer"): "choice_answers",
    ("data", "record"): "data_records",
    ("feedback", "completed"): "feedback_completed",
}

KEY_LABELS = {
    "quizid": "Quiz", "forumid": "Forum", "discussionid": "Discussion", "postid": "Post",
    "assignid": "Assignment", "cmid": "Activity", "instanceid": "Instance ID",
    "modulename": "Module", "itemid": "Item ID", "finalgrade": "Final grade",
    "overridden": "Overridden", "submitterid": "Submitted by", "relateduserid": "Related user",
    "studentisonline": "Student online", "page": "Quiz page", "sectionnum": "Section",
    "sectionname": "Section name", "completionstate": "Completion", "overrideby": "Overridden by",
    "timestart": "Starts", "timeend": "Ends", "timeopen": "Opens", "timeclose": "Closes",
    "name": "Name", "itemname": "Grade item", "itemtype": "Item type", "itemmodule": "Item module",
    "content": "Content", "pageurl": "Page URL", "reportname": "Report", "mode": "Mode",
    "enrol": "Enrolment method", "component": "Component", "source": "Source",
    "shortname": "Course short name", "fullname": "Course full name", "forumtype": "Forum type",
    "format": "Format", "type": "Type", "operation": "Operation", "originalcourseid": "Original course ID",
    "userid": "User", "status": "Status", "attemptid": "Attempt", "submissionid": "Submission",
    "searchquery": "Search", "triggeredfrom": "Triggered from", "groupid": "Group ID",
    "id": "Record ID", "target": "Target", "samesite": "Same site", "interactive": "Interactive",
    "stepid": "Tour step ID", "stepindex": "Tour step", "lastenrol": "Last enrolment",
}
# Keys that repeat information already in other columns (or carry no meaning for instructors).
SKIP_KEYS = {"courseshortname", "coursefullname", "courseid", "backupid", "contextid",
             "contextlevel", "contextinstanceid", "pathnamehashes"}
USER_KEYS = {"relateduserid", "submitterid", "userid", "overrideby", "studentid", "authorid",
             "graderid", "modifierid", "realuserid", "usermodified"}
TIME_KEYS = {"timestart", "timeend", "timeopen", "timeclose", "timefinish", "timemodified",
             "timecreated", "duedate", "cutoffdate", "allowsubmissionsfromdate", "timeavailable",
             "timedue", "timelimitend"}


# --------------------------------------------------------------------------- small helpers

def val(el, tag):
    """Text of a child element, with Moodle's NULL marker turned into None."""
    v = el.findtext(tag)
    return None if v is None or v == NULL else v


def to_int(v):
    try:
        return int(v)
    except (TypeError, ValueError):
        return None


def to_dt(ts):
    """Unix epoch -> naive Pacific datetime (Excel has no time-zone support)."""
    ts = to_int(ts)
    if ts is None or ts <= 0:
        return None
    return datetime.fromtimestamp(ts, PACIFIC).replace(tzinfo=None)


def dt_text(ts):
    d = to_dt(ts)
    return d.strftime("%Y-%m-%d %H:%M") if d else str(ts)


def plain_text(s, limit=DETAILS_TEXT_LIMIT):
    s = html.unescape(re.sub(r"<[^>]+>", " ", str(s)))
    s = re.sub(r"\s+", " ", s).strip()
    return s if len(s) <= limit else s[: limit - 1] + "…"


def trim_number(v):
    try:
        f = float(v)
    except (TypeError, ValueError):
        return str(v)
    return str(int(f)) if f.is_integer() else f"{f:.2f}".rstrip("0").rstrip(".")


def iter_elements(fileobj, tag, depth=None):
    """Stream elements named `tag` (optionally only at a given nesting depth; root = 1)."""
    d = 0
    for event, el in ET.iterparse(fileobj, events=("start", "end")):
        if event == "start":
            d += 1
            continue
        if el.tag == tag and (depth is None or d == depth):
            yield el
            el.clear()
        d -= 1


# --------------------------------------------------------------------------- PHP unserialize

class _PhpReader:
    """Minimal reader for PHP serialize() output (what Moodle stores in log 'other')."""

    def __init__(self, data: bytes):
        self.b, self.i = data, 0

    def read(self):
        t = self.b[self.i:self.i + 1]
        if t == b"N":
            self.i += 2
            return None
        if t in (b"b", b"i", b"d"):
            j = self.b.index(b";", self.i)
            raw = self.b[self.i + 2:j].decode()
            self.i = j + 1
            if t == b"b":
                return raw == "1"
            return int(raw) if t == b"i" else float(raw)
        if t == b"s":
            j = self.b.index(b":", self.i + 2)
            n = int(self.b[self.i + 2:j])
            start = j + 2
            s = self.b[start:start + n].decode("utf-8", "replace")
            self.i = start + n + 2
            return s
        if t == b"a":
            j = self.b.index(b":", self.i + 2)
            n = int(self.b[self.i + 2:j])
            self.i = j + 2
            out = {}
            for _ in range(n):
                k = self.read()
                out[k] = self.read()
            self.i += 1
            return out
        if t == b"O":
            j = self.b.index(b":", self.i + 2)
            n = int(self.b[self.i + 2:j])
            self.i = j + 2 + n + 2
            j = self.b.index(b":", self.i)
            cnt = int(self.b[self.i:j])
            self.i = j + 2
            out = {}
            for _ in range(cnt):
                k = self.read()
                if isinstance(k, str):
                    k = k.split("\x00")[-1]
                out[k] = self.read()
            self.i += 1
            return out
        raise ValueError(f"unsupported PHP type {t!r}")


def decode_other(raw):
    """Decode the log 'other' field (base64 of PHP-serialized or JSON data)."""
    if raw is None or raw == "":
        return None
    candidates = []
    try:
        candidates.append(base64.b64decode(raw, validate=True))
    except Exception:
        pass
    candidates.append(raw.encode("utf-8", "replace"))
    for data in candidates:
        s = data.strip()
        if s[:1] in (b"{", b"[") or s in (b"null", b"true", b"false"):
            try:
                return json.loads(s.decode("utf-8", "replace"))
            except ValueError:
                pass
        if re.match(rb"^(N;|[bids]:|a:\d+:\{|O:\d+:)", s):
            try:
                return _PhpReader(s).read()
            except Exception:
                pass
    return raw


# --------------------------------------------------------------------------- archive reading

def iter_archive(path: Path):
    """Yield (member path, file object) for every file in a .mbz (gzip tar or zip)."""
    with open(path, "rb") as f:
        magic = f.read(4)
    if magic[:2] == b"\x1f\x8b":
        with tarfile.open(path, "r|gz") as tf:
            for m in tf:
                if m.isfile():
                    yield m.name.lstrip("./") if m.name.startswith("./") else m.name, tf.extractfile(m)
    elif magic == b"PK\x03\x04":
        with zipfile.ZipFile(path) as zf:
            for info in zf.infolist():
                if not info.is_dir():
                    with zf.open(info) as fo:
                        yield info.filename, fo
    else:
        raise ValueError("not a recognized .mbz file (expected gzip/tar or zip)")


# --------------------------------------------------------------------------- backup model

class Backup:
    def __init__(self):
        self.course_id = None
        self.course_ctx = None
        self.shortname = ""
        self.fullname = ""
        self.users = {}           # userid -> (username, firstname, lastname)
        self.role_names = {}      # roleid -> name
        self.user_roles = {}      # userid -> set(roleid)
        self.sections = {}        # sectionid -> label
        self.section_by_num = {}  # section number -> label
        self.cms = {}             # cmid -> {"mod", "name", "sectionid", "instance", "ctx"}
        self.ctx = {}             # contextid -> label
        self.ctx_cm = {}          # contextid -> cmid
        self.instances = {}       # (modname, instanceid) -> name
        self.records = {}         # (objecttable, id) -> dict of fields
        self.grade_items = {}     # grade item id -> name
        self.grade_grades = {}    # grade_grade id -> (itemid, userid)
        self.events = {}          # calendar event id -> name
        self.lastaccess = []      # (userid, timeaccess)
        self.log_files = []       # (spooled path, source label)

    # ---- parsers for individual backup files

    def read_member(self, name, fo, spool_dir: Path):
        parts = name.split("/")
        base = parts[-1]
        if base == "logstores.xml":
            src = "course" if parts[0] == "course" else "/".join(parts[:-1])
            out = spool_dir / f"{len(self.log_files):04d}_logstores.xml"
            with open(out, "wb") as w:
                while True:
                    chunk = fo.read(1 << 20)
                    if not chunk:
                        break
                    w.write(chunk)
            self.log_files.append((out, src))
        elif name == "users.xml":
            self._users(fo)
        elif name == "roles.xml":
            self._role_defs(fo)
        elif name == "course/roles.xml":
            self._course_roles(fo)
        elif name == "course/course.xml":
            self._course(fo)
        elif name == "course/loglastaccess.xml":
            for el in iter_elements(fo, "lastaccess"):
                self.lastaccess.append((to_int(val(el, "userid")), to_int(val(el, "timeaccess"))))
        elif name == "groups.xml":
            for event, el in ET.iterparse(fo, events=("end",)):
                if el.tag in ("group", "grouping") and el.get("id"):
                    table = "groups" if el.tag == "group" else "groupings"
                    self.records[(table, el.get("id"))] = {"title": val(el, "name")}
                    el.clear()
        elif name == "moodle_backup.xml":
            self._backup_index(fo)
        elif name == "gradebook.xml" or (parts[0] == "activities" and base == "grades.xml"):
            self._grades(fo)
        elif base == "calendar.xml" and parts[0] in ("course", "activities"):
            for el in iter_elements(fo, "event"):
                if el.get("id"):
                    self.events[el.get("id")] = val(el, "name") or ""
        elif parts[0] == "sections" and base == "section.xml":
            self._section(fo)
        elif parts[0] == "activities" and len(parts) == 3:
            mod_dir = parts[1]
            modname = mod_dir.rsplit("_", 1)[0]
            if base == "module.xml":
                self._module(fo)
            elif base == f"{modname}.xml":
                self._activity(fo, modname)
        elif parts[0] == "course" and len(parts) == 4 and parts[1] == "blocks" and base == "block.xml":
            for event, el in ET.iterparse(fo, events=("start",)):
                ctx = el.get("contextid")
                if ctx:
                    self.ctx[ctx] = f"Block: {el.get('blockname') or parts[2].rsplit('_', 1)[0]}"
                break

    def _users(self, fo):
        for el in iter_elements(fo, "user", depth=2):
            uid = to_int(el.get("id"))
            self.users[uid] = (val(el, "username") or "", val(el, "firstname") or "",
                               val(el, "lastname") or "")

    def _role_defs(self, fo):
        for el in iter_elements(fo, "role", depth=2):
            short = val(el, "shortname") or ""
            self.role_names[el.get("id")] = val(el, "name") or STANDARD_ROLES.get(short, short)

    def _course_roles(self, fo):
        for el in iter_elements(fo, "assignment"):
            uid = to_int(val(el, "userid"))
            self.user_roles.setdefault(uid, set()).add(val(el, "roleid"))

    def _course(self, fo):
        d = 0
        for event, el in ET.iterparse(fo, events=("start", "end")):
            if event == "start":
                d += 1
                if d == 1:
                    self.course_id = el.get("id")
                    self.course_ctx = el.get("contextid")
                continue
            if d == 2 and el.tag == "shortname":
                self.shortname = el.text or ""
            elif d == 2 and el.tag == "fullname":
                self.fullname = el.text or ""
            if d == 2:
                el.clear()
            d -= 1

    def _backup_index(self, fo):
        for el in iter_elements(fo, "activity"):
            cmid = val(el, "moduleid")
            if cmid:
                cm = self.cms.setdefault(cmid, {})
                cm.setdefault("mod", val(el, "modulename"))
                cm.setdefault("name", val(el, "title"))
                cm.setdefault("sectionid", val(el, "sectionid"))

    def _section(self, fo):
        root = None
        for event, el in ET.iterparse(fo, events=("start", "end")):
            if root is None:
                root = el
        num = to_int(val(root, "number"))
        name = val(root, "name")
        if not name:
            name = "General" if num == 0 else f"Section {num}"
        self.sections[root.get("id")] = name
        self.section_by_num[num] = name

    def _module(self, fo):
        root = None
        for event, el in ET.iterparse(fo, events=("start", "end")):
            if root is None:
                root = el
        cm = self.cms.setdefault(root.get("id"), {})
        cm["mod"] = val(root, "modulename") or cm.get("mod")
        cm["sectionid"] = val(root, "sectionid") or cm.get("sectionid")

    def _activity(self, fo, modname):
        d = 0
        cmid = ctx = inst = None
        name = None
        grade_scope = None
        for event, el in ET.iterparse(fo, events=("start", "end")):
            if event == "start":
                d += 1
                if d == 1:
                    cmid, ctx = el.get("moduleid"), el.get("contextid")
                elif d == 2:
                    inst = el.get("id")
                continue
            tag = el.tag
            if d == 3 and tag == "name":
                name = el.text or ""
            table = ACTIVITY_RECORDS.get((modname, tag))
            if table and el.get("id"):
                self.records[(table, el.get("id"))] = self._record_fields(table, el)
                el.clear()
            elif d == 3 and tag != "name":
                el.clear()
            d -= 1
        name = name or ""
        label = f"{MOD_LABELS.get(modname, modname.title())}: {name}"
        self.instances[(modname, inst)] = name
        if cmid:
            cm = self.cms.setdefault(cmid, {})
            cm.update({"mod": modname, "name": name, "instance": inst, "ctx": ctx})
        if ctx:
            self.ctx[ctx] = label
            self.ctx_cm[ctx] = cmid

    @staticmethod
    def _record_fields(table, el):
        f = {"userid": to_int(val(el, "userid"))}  # groups/groupings are stored separately
        if table == "quiz_attempts":
            f.update(num=val(el, "attemptnum"), state=val(el, "state"))
        elif table == "forum_discussions":
            f.update(title=val(el, "name"))
        elif table == "forum_posts":
            f.update(title=val(el, "subject"))
        elif table == "assign_submission":
            f.update(state=val(el, "status"), num=val(el, "attemptnumber"))
        elif table == "assign_grades":
            f.update(grade=val(el, "grade"))
        elif table in ("book_chapters", "lesson_pages", "wiki_pages", "workshop_submissions"):
            f.update(title=val(el, "title"))
        elif table == "glossary_entries":
            f.update(title=val(el, "concept"))
        return f

    def _grades(self, fo):
        item = None
        for event, el in ET.iterparse(fo, events=("start", "end")):
            if event == "start":
                if el.tag == "grade_item":
                    item = el.get("id")
                continue
            if el.tag == "grade_grade":
                self.grade_grades[el.get("id")] = (item, to_int(val(el, "userid")))
                el.clear()
            elif el.tag == "grade_item":
                itype = val(el, "itemtype")
                name = val(el, "itemname")
                if not name:
                    name = {"course": "Course total", "category": "Category total"}.get(itype, f"Grade item {item}")
                self.grade_items[el.get("id")] = name
                el.clear()

    # ---- lookups used while building rows

    def user_label(self, uid):
        if uid is None:
            return ""
        if uid in self.users:
            username, first, last = self.users[uid]
            ident = username.upper() if re.fullmatch(r"[lL]\d+", username) else username
            full = f"{first} {last}".strip()
            return f"{ident} ({full})" if full else ident
        if uid in SPECIAL_USERS:
            return SPECIAL_USERS[uid]
        return f"Unknown user (ID {uid})"

    def user_role(self, uid):
        if uid is None or uid in SPECIAL_USERS and uid not in self.users:
            return ""
        roles = self.user_roles.get(uid)
        if not roles:
            return "No course role at backup time"
        return ", ".join(sorted(self.role_names.get(r, f"Role {r}") for r in roles))

    def is_system_user(self, uid):
        if uid is not None and uid < 0:
            return True
        return uid in self.users and self.users[uid][0] in SYSTEM_USERNAMES

    def context_label(self, ctxid):
        if not ctxid:
            return ""
        if ctxid == self.course_ctx:
            return f"Course: {self.shortname}"
        return self.ctx.get(ctxid, f"Other context (ID {ctxid})")

    def section_label(self, ctxid):
        cmid = self.ctx_cm.get(ctxid)
        if not cmid:
            return ""
        return self.sections.get(self.cms.get(cmid, {}).get("sectionid"), "")

    def cm_label(self, cmid):
        cm = self.cms.get(str(cmid))
        if not cm:
            return f"Activity {cmid}"
        return f"{MOD_LABELS.get(cm.get('mod'), (cm.get('mod') or '').title())}: {cm.get('name') or ''}"

    def instance_label(self, modname, inst):
        name = self.instances.get((modname, str(inst)))
        return f"{MOD_LABELS.get(modname, modname.title())}: {name}" if name is not None else ""

    def object_label(self, table, oid):
        if not table or oid is None:
            return ""
        oid = str(oid)
        if table == "course":
            return f"Course: {self.shortname}" if oid == self.course_id else f"Course {oid}"
        if table == "user":
            return self.user_label(to_int(oid))
        if table == "role":
            return self.role_names.get(oid, f"Role ID {oid} (not defined in backup)")
        if table == "course_modules":
            return self.cm_label(oid)
        if table == "course_sections":
            return self.sections.get(oid, f"Section ID {oid}")
        if table == "grade_items":
            return self.grade_items.get(oid, "")
        if table == "grade_grades":
            gg = self.grade_grades.get(oid)
            if gg:
                return f"{self.grade_items.get(gg[0], 'Grade item')} for {self.user_label(gg[1])}"
            return ""
        if table == "event":
            return html.unescape(self.events.get(oid, ""))
        if (table, oid) in self.records:
            return self.record_label(table, self.records[(table, oid)])
        modname = table
        if (modname, oid) in self.instances:
            return self.instance_label(modname, oid)
        return ""

    def record_label(self, table, f):
        who = self.user_label(f.get("userid")) if f.get("userid") else ""
        if table == "quiz_attempts":
            s = f"Attempt #{f.get('num') or '?'}"
            if f.get("state"):
                s += f" ({f['state']})"
        elif table in ("quiz_overrides", "assign_overrides"):
            s = "User override" if f.get("userid") else "Group override"
        elif table == "assign_submission":
            s = f"Submission ({f.get('state') or 'unknown status'})"
        elif table == "assign_grades":
            s = f"Grade {trim_number(f.get('grade'))}" if f.get("grade") else "Grade"
        else:
            s = html.unescape(f.get("title") or table)
        if table in ("groups", "groupings"):
            return f"{'Group' if table == 'groups' else 'Grouping'}: {s}"
        return f"{s} — {who}" if who and table not in ("forum_discussions",) else s

    # ---- decoded "other" field -> readable text

    def describe(self, eventname, data):
        if data is None:
            return ""
        if not isinstance(data, dict):
            return plain_text(data) if not isinstance(data, list) else plain_text(json.dumps(data))
        parts = []
        self._describe_into(eventname, data, "", parts)
        return " | ".join(parts)

    def _describe_into(self, eventname, data, prefix, parts):
        is_grade_event = "grade" in eventname
        for k, v in data.items():
            if k in SKIP_KEYS or v is None or v == "" or v == {} or v == []:
                continue
            if k == "repeatid" and to_int(v) == 0:
                continue
            if k == "itemid" and not is_grade_event and to_int(v) == 0:
                continue
            label = KEY_LABELS.get(k, k)
            if k == "userenrolment" and isinstance(v, dict):
                # Keep only what matters to an instructor from the full enrolment record.
                status = {0: "Active", 1: "Suspended"}.get(to_int(v.get("status")), v.get("status"))
                bits = [f"Enrolment status: {status}"]
                if to_int(v.get("timestart")):
                    bits.append(f"Enrolment starts: {dt_text(v['timestart'])}")
                if to_int(v.get("timeend")):
                    bits.append(f"Enrolment ends: {dt_text(v['timeend'])}")
                parts.extend(bits)
                continue
            if isinstance(v, dict):
                self._describe_into(eventname, v, f"{prefix}{label}.", parts)
                continue
            if isinstance(v, list):
                parts.append(f"{prefix}{label}: {plain_text(', '.join(map(str, v)))}")
                continue
            text = self._value_text(k, v, data, is_grade_event)
            if text is None:
                continue
            if k == "itemid" and is_grade_event:
                label = "Grade item"
            parts.append(f"{prefix}{label}: {text}")

    def _value_text(self, k, v, data, is_grade_event):
        if isinstance(v, bool):
            return "Yes" if v else "No"
        if k == "quizid":
            return self.instances.get(("quiz", str(v)), f"ID {v}")
        if k == "forumid":
            return self.instances.get(("forum", str(v)), f"ID {v}")
        if k == "assignid":
            return self.instances.get(("assign", str(v)), f"ID {v}")
        if k == "discussionid":
            r = self.records.get(("forum_discussions", str(v)))
            return html.unescape(r["title"]) if r and r.get("title") else f"ID {v}"
        if k == "postid":
            r = self.records.get(("forum_posts", str(v)))
            return html.unescape(r["title"]) if r and r.get("title") else f"ID {v}"
        if k == "cmid":
            return self.cm_label(v)
        if k == "groupid" and to_int(v) and to_int(v) > 0:
            r = self.records.get(("groups", str(v)))
            return html.unescape(r["title"]) if r and r.get("title") else f"ID {v}"
        if k == "instanceid" and data.get("modulename"):
            return f"{v} ({self.instances.get((data['modulename'], str(v)), '')})".replace(" ()", "")
        if k == "itemid" and is_grade_event:
            return self.grade_items.get(str(v), f"ID {v}")
        if k == "attemptid":
            r = self.records.get(("quiz_attempts", str(v)))
            return self.record_label("quiz_attempts", r) if r else f"ID {v}"
        if k == "finalgrade":
            return trim_number(v)
        if k in USER_KEYS and to_int(v) is not None:
            return self.user_label(to_int(v))
        if k in TIME_KEYS or k.startswith("time"):
            n = to_int(v)
            if n == 0:
                return None
            if n and n > 100_000_000:
                return dt_text(v)
        if k == "page" and to_int(v) is not None:
            return str(to_int(v) + 1)
        if k == "sectionnum" and to_int(v) is not None:
            return self.section_by_num.get(to_int(v), f"Section {v}")
        if k == "completionstate" and to_int(v) is not None:
            return COMPLETION.get(to_int(v), str(v))
        if k in ("content", "message", "text", "onlinetext", "searchquery"):
            return plain_text(v)
        return plain_text(v, 500)


# --------------------------------------------------------------------------- report building

LOG_COLUMNS = [
    ("Date/Time (Pacific)", 19), ("Moodle User ID", 11), ("User (L-Number / Name)", 32),
    ("Role", 18), ("Event Name", 44), ("Component", 16), ("Action", 12), ("Target", 18),
    ("Activity / Location", 40), ("Section", 22), ("Object", 40), ("Object Table", 18),
    ("Object ID", 11), ("Related User ID", 11), ("Related User", 32), ("Related User Role", 18),
    ("Details", 70), ("CRUD", 8), ("Education Level", 13), ("IP Address", 15),
    ("Real User (Logged in as)", 28), ("System Event", 9), ("Anonymous", 9), ("Log ID", 12),
    ("Log Source", 24),
]
LASTACCESS_COLUMNS = [("Moodle User ID", 11), ("User (L-Number / Name)", 32), ("Role", 22),
                      ("Last Access (Pacific)", 20)]


def build_log_rows(b: Backup):
    rows = []
    for path, src in b.log_files:
        with open(path, "rb") as fo:
            for el in iter_elements(fo, "logstore_standard_log"):
                eventname = val(el, "eventname") or ""
                uid = to_int(val(el, "userid"))
                rel = to_int(val(el, "relateduserid"))
                real = to_int(val(el, "realuserid"))
                ctxid = val(el, "contextid")
                table = val(el, "objecttable")
                oid = val(el, "objectid")
                other = decode_other(val(el, "other"))
                system = b.is_system_user(uid) or (
                    isinstance(other, dict) and other.get("source") in SYSTEM_SOURCES)
                crud = val(el, "crud") or ""
                rows.append((
                    to_int(val(el, "timecreated")) or 0,
                    to_int(el.get("id")) or 0,
                    [
                        to_dt(val(el, "timecreated")),
                        uid,
                        b.user_label(uid),
                        b.user_role(uid),
                        eventname,
                        val(el, "component") or "",
                        val(el, "action") or "",
                        val(el, "target") or "",
                        b.context_label(ctxid),
                        b.section_label(ctxid),
                        b.object_label(table, oid),
                        table or "",
                        to_int(oid),
                        rel,
                        b.user_label(rel) if rel is not None else "",
                        b.user_role(rel) if rel is not None else "",
                        b.describe(eventname, other),
                        CRUD.get(crud, crud),
                        EDU_LEVEL.get(val(el, "edulevel") or "", val(el, "edulevel") or ""),
                        val(el, "ip") or "",
                        b.user_label(real) if real is not None else "",
                        "Yes" if system else "No",
                        "Yes" if val(el, "anonymous") == "1" else "No",
                        to_int(el.get("id")),
                        src,
                    ],
                ))
    rows.sort(key=lambda r: (r[0], r[1]))
    return [r[2] for r in rows]


HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")


def add_sheet(wb, title, columns, rows, date_cols=()):
    ws = wb.create_sheet(title)
    for i, (_, width) in enumerate(columns, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{max(len(rows), 1) + 1}"
    header = []
    for name, _ in columns:
        c = WriteOnlyCell(ws, value=name)
        c.font, c.fill = HEADER_FONT, HEADER_FILL
        c.alignment = Alignment(wrap_text=True, vertical="top")
        header.append(c)
    ws.append(header)
    for row in rows:
        out = list(row)
        for idx in date_cols:
            if out[idx] is not None:
                c = WriteOnlyCell(ws, value=out[idx])
                c.number_format = "yyyy-mm-dd hh:mm:ss"
                out[idx] = c
        ws.append(out)
    return ws


def output_name(mbz: Path):
    """backup-moodle2-course-100001-bio_101_w26_(doe_jane_12345)-20260115-0930.mbz
       -> BIO 101 W26 (Doe Jane 12345) - Log Extract 20260115-0930.xlsx"""
    m = re.match(r"backup-moodle2-course-\d+-(.+)-(\d{8}-\d{4})(?:-[a-z]{2})*$", mbz.stem, re.I)
    if not m:
        return f"{mbz.stem} - Log Extract.xlsx"
    slug, stamp = m.groups()
    pm = re.match(r"^(.*?)_?\((.*)\)$", slug)
    if pm:
        code, inner = pm.groups()
        inner = " ".join(w.capitalize() for w in inner.replace("_", " ").split())
        title = f"{code.replace('_', ' ').upper().strip()} ({inner})"
    else:
        title = slug.replace("_", " ").upper()
    title = re.sub(r'[\\/:*?"<>|]', "-", title)
    return f"{title} - Log Extract {stamp}.xlsx"


def process(mbz: Path, outbox: Path, skip_existing=False):
    out_path = outbox / output_name(mbz)
    if skip_existing and out_path.exists():
        print(f"  skipped (exists): {out_path.name}")
        return
    t0 = time.time()
    b = Backup()
    with tempfile.TemporaryDirectory(prefix="mbzlogs_") as tmp:
        for name, fo in iter_archive(mbz):
            b.read_member(name, fo, Path(tmp))
        if not b.log_files:
            print("  warning: no logstores.xml found (backup may have been made without logs)")
        log_rows = build_log_rows(b)

    last_rows = sorted(
        ([uid, b.user_label(uid), b.user_role(uid), to_dt(ts)] for uid, ts in b.lastaccess),
        key=lambda r: r[3] or datetime.min, reverse=True)

    wb = Workbook(write_only=True)
    chunks = [log_rows[i:i + EXCEL_MAX_DATA_ROWS] for i in range(0, len(log_rows), EXCEL_MAX_DATA_ROWS)] or [[]]
    for n, chunk in enumerate(chunks, start=1):
        add_sheet(wb, "Logs" if len(chunks) == 1 else f"Logs ({n})", LOG_COLUMNS, chunk, date_cols=(0,))
    add_sheet(wb, "Last Access", LASTACCESS_COLUMNS, last_rows, date_cols=(3,))

    log_users = {r[1] for r in log_rows}
    unknown = sorted(u for u in log_users if u is not None and u not in b.users and u not in SPECIAL_USERS)
    system_count = sum(1 for r in log_rows if r[21] == "Yes")
    dates = [r[0] for r in log_rows if r[0]]
    about = [
        ["Course", b.shortname], ["Full name", b.fullname], ["Moodle course ID", b.course_id],
        ["Source backup", mbz.name], ["Generated", datetime.now(PACIFIC).strftime("%Y-%m-%d %H:%M %Z")],
        ["Log rows", len(log_rows)], ["  of which System Event = Yes", system_count],
        ["  first entry", dates[0].strftime("%Y-%m-%d %H:%M") if dates else ""],
        ["  last entry", dates[-1].strftime("%Y-%m-%d %H:%M") if dates else ""],
        ["Last Access rows", len(last_rows)],
        ["Users in logs not in backup", ", ".join(map(str, unknown)) or "None"],
        [],
        ["Column notes", ""],
        ["Date/Time", "Converted from Unix time to Pacific time (PST/PDT applied per date)."],
        ["User / Related User", "L-number (username) with full name from users.xml. Users removed from the course before the backup appear as 'Unknown user (ID n)'."],
        ["Role", "Course role at the time the backup was made, not at the time of the event."],
        ["Related User", "The person the action was done to (e.g., the student who was graded)."],
        ["Activity / Location", "Where the event happened (course page, a specific activity, or a block)."],
        ["Object", "The specific record acted on (quiz attempt, forum post, grade, calendar event, etc.)."],
        ["Details", "Moodle's encoded 'other' data, decoded and with IDs replaced by names where possible."],
        ["System Event", "Yes for automated activity: cron/CLI (user -1), integration accounts "
                         f"({', '.join(sorted(SYSTEM_USERNAMES))}) and Conduit sync events."],
        ["Real User", "Filled in when someone used 'Log in as' another user."],
        ["Education Level", "Moodle's classification: Teaching, Participating, or Other."],
    ]
    ws = wb.create_sheet("About")
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 110
    for row in about:
        ws.append(row)

    outbox.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"  {len(log_rows):,} log rows, {len(last_rows):,} last-access rows -> {out_path.name} "
          f"({time.time() - t0:.1f}s)")


def main():
    here = Path(__file__).resolve().parent
    ap = argparse.ArgumentParser(description="Extract Moodle course logs from .mbz backups into Excel.")
    ap.add_argument("--inbox", type=Path, default=here / "Inbox")
    ap.add_argument("--outbox", type=Path, default=here / "Outbox")
    ap.add_argument("--skip-existing", action="store_true", help="skip backups whose workbook already exists")
    ap.add_argument("--system-user", action="append", metavar="USERNAME", default=[],
                    help="treat this Moodle username's actions as System Events (repeatable); "
                         f"defaults already include: {', '.join(sorted(SYSTEM_USERNAMES))}")
    ap.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    args = ap.parse_args()
    SYSTEM_USERNAMES.update(u.strip() for u in args.system_user if u.strip())

    files = sorted(p for p in args.inbox.iterdir() if p.is_file() and p.suffix.lower() == ".mbz") \
        if args.inbox.is_dir() else []
    if not files:
        sys.exit(f"No .mbz files found in {args.inbox}")
    failures = 0
    for i, mbz in enumerate(files, start=1):
        print(f"[{i}/{len(files)}] {mbz.name}")
        try:
            process(mbz, args.outbox, args.skip_existing)
        except Exception as e:  # keep going with the remaining backups
            failures += 1
            print(f"  ERROR: {e}")
    print(f"Done. {len(files) - failures} succeeded, {failures} failed. Output: {args.outbox}")
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
