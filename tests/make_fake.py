#!/usr/bin/env python3
"""
Build a small synthetic Moodle backup (.mbz) for testing extract_mbz_logs.py.

All people, IDs and course names are invented. The archive contains only the
files the extractor reads, laid out the way Moodle 4.x writes them.

Usage:
    python3 tests/make_fake.py OUT_DIR [--zip]
Writes OUT_DIR/backup-moodle2-course-100001-bio_101_w26_(doe_jane_12345)-20260115-0930.mbz
"""

import base64
import io
import sys
import tarfile
import zipfile
from pathlib import Path

NULL = "$@NULL@$"
COURSE_CTX, QUIZ_CTX, FORUM_CTX = 900, 901, 902


def php(value):
    """Tiny PHP serialize() for the shapes Moodle uses in log 'other'."""
    if value is None:
        return "N;"
    if isinstance(value, bool):
        return f"b:{int(value)};"
    if isinstance(value, int):
        return f"i:{value};"
    if isinstance(value, str):
        return f's:{len(value.encode())}:"{value}";'
    if isinstance(value, dict):
        body = "".join(php(k) + php(v) for k, v in value.items())
        return f"a:{len(value)}:{{{body}}}"
    raise TypeError(value)


def other(value):
    return base64.b64encode(php(value).encode()).decode()


def log(i, event, component, action, target, ctx, user, t, objecttable=NULL, objectid=NULL,
        related=NULL, crud="r", edu=2, oth="N;", ip="203.0.113.10", real=NULL):
    oth_b64 = base64.b64encode(oth.encode()).decode() if oth == "N;" else oth
    return f"""      <logstore_standard_log id="{i}">
        <eventname>{event}</eventname>
        <component>{component}</component>
        <action>{action}</action>
        <target>{target}</target>
        <objecttable>{objecttable}</objecttable>
        <objectid>{objectid}</objectid>
        <crud>{crud}</crud>
        <edulevel>{edu}</edulevel>
        <contextid>{ctx}</contextid>
        <userid>{user}</userid>
        <relateduserid>{related}</relateduserid>
        <anonymous>0</anonymous>
        <other>{oth_b64}</other>
        <timecreated>{t}</timecreated>
        <ip>{ip}</ip>
        <realuserid>{real}</realuserid>
      </logstore_standard_log>
"""


def logstore(rows):
    return ('<?xml version="1.0" encoding="UTF-8"?>\n<logstores>\n  <logstore>\n'
            "    <subplugin_logstore_standard_logstore>\n" + "".join(rows) +
            "    </subplugin_logstore_standard_logstore>\n  </logstore>\n</logstores>\n")


def user(uid, username, first, last):
    return f"""  <user id="{uid}" contextid="{5000 + uid}">
    <username>{username}</username>
    <idnumber>{username.upper()}</idnumber>
    <firstname>{first}</firstname>
    <lastname>{last}</lastname>
    <email>{username}@example.edu</email>
    <preferences>
      <preference><name>x</name><value>y</value></preference>
    </preferences>
  </user>
"""


T0 = 1767600000  # 2026-01-05 00:00 PST

FILES = {
    "moodle_backup.xml": f"""<?xml version="1.0" encoding="UTF-8"?>
<moodle_backup><information><contents><activities>
  <activity><moduleid>7001</moduleid><sectionid>300</sectionid><modulename>quiz</modulename>
    <title>Week 1 Quiz</title><directory>activities/quiz_7001</directory></activity>
  <activity><moduleid>7002</moduleid><sectionid>300</sectionid><modulename>forum</modulename>
    <title>Announcements</title><directory>activities/forum_7002</directory></activity>
</activities></contents></information></moodle_backup>
""",
    "users.xml": '<?xml version="1.0" encoding="UTF-8"?>\n<users>\n'
                 + user(10, "l00000010", "Jane", "Doe")          # teacher
                 + user(20, "l00000020", "Alex", "Rivera")       # student
                 + user(30, "l00000030", "Sam", "Lee")           # student
                 + user(99, "svc_sync", "Sync", "Service")       # integration account
                 + "</users>\n",
    "roles.xml": """<?xml version="1.0" encoding="UTF-8"?>
<roles_definition>
  <role id="3"><name>Teacher</name><shortname>editingteacher</shortname></role>
  <role id="5"><name></name><shortname>student</shortname></role>
</roles_definition>
""",
    "groups.xml": """<?xml version="1.0" encoding="UTF-8"?>
<groups><group id="400"><name>Group A</name></group></groups>
""",
    "gradebook.xml": f"""<?xml version="1.0" encoding="UTF-8"?>
<gradebook><grade_items>
  <grade_item id="800"><itemname>{NULL}</itemname><itemtype>course</itemtype><grade_grades></grade_grades></grade_item>
</grade_items></gradebook>
""",
    "course/course.xml": f"""<?xml version="1.0" encoding="UTF-8"?>
<course id="100001" contextid="{COURSE_CTX}">
  <shortname>BIO 101 W26 (Doe 12345)</shortname>
  <fullname>BIO 101: Intro Biology W26 (Doe 12345)</fullname>
</course>
""",
    "course/roles.xml": """<?xml version="1.0" encoding="UTF-8"?>
<roles><role_overrides>
  <override id="1"><roleid>3</roleid><capability>x</capability></override>
</role_overrides><role_assignments>
  <assignment id="1"><roleid>3</roleid><userid>10</userid></assignment>
  <assignment id="2"><roleid>5</roleid><userid>20</userid></assignment>
  <assignment id="3"><roleid>5</roleid><userid>30</userid></assignment>
</role_assignments></roles>
""",
    "course/calendar.xml": """<?xml version="1.0" encoding="UTF-8"?>
<events><event id="600"><name>Week 1 Quiz closes</name></event></events>
""",
    "course/loglastaccess.xml": f"""<?xml version="1.0" encoding="UTF-8"?>
<lastaccesses>
  <lastaccess id="1"><userid>20</userid><timeaccess>{T0 + 7200}</timeaccess></lastaccess>
  <lastaccess id="2"><userid>10</userid><timeaccess>{T0 + 9000}</timeaccess></lastaccess>
</lastaccesses>
""",
    "course/blocks/calendar_month_50/block.xml": f"""<?xml version="1.0" encoding="UTF-8"?>
<block id="50" contextid="903" version="2024100700"><blockname>calendar_month</blockname></block>
""",
    "sections/section_300/section.xml": f"""<?xml version="1.0" encoding="UTF-8"?>
<section id="300"><number>1</number><name>Week 1</name></section>
""",
    "activities/quiz_7001/module.xml": """<?xml version="1.0" encoding="UTF-8"?>
<module id="7001" version="2024100700"><modulename>quiz</modulename><sectionid>300</sectionid></module>
""",
    "activities/quiz_7001/quiz.xml": f"""<?xml version="1.0" encoding="UTF-8"?>
<activity id="70" moduleid="7001" modulename="quiz" contextid="{QUIZ_CTX}">
  <quiz id="70">
    <name>Week 1 Quiz</name>
    <attempts>
      <attempt id="555"><userid>20</userid><attemptnum>2</attemptnum><state>finished</state></attempt>
    </attempts>
  </quiz>
</activity>
""",
    "activities/quiz_7001/grades.xml": """<?xml version="1.0" encoding="UTF-8"?>
<activity_gradebook><grade_items>
  <grade_item id="801"><itemname>Week 1 Quiz</itemname><itemtype>mod</itemtype>
    <grade_grades><grade_grade id="9001"><userid>20</userid></grade_grade></grade_grades>
  </grade_item>
</grade_items></activity_gradebook>
""",
    "activities/forum_7002/module.xml": """<?xml version="1.0" encoding="UTF-8"?>
<module id="7002" version="2024100700"><modulename>forum</modulename><sectionid>300</sectionid></module>
""",
    "activities/forum_7002/forum.xml": f"""<?xml version="1.0" encoding="UTF-8"?>
<activity id="71" moduleid="7002" modulename="forum" contextid="{FORUM_CTX}">
  <forum id="71">
    <name>Announcements</name>
    <discussions>
      <discussion id="650"><name>Welcome &amp; syllabus</name><userid>10</userid>
        <posts><post id="660"><userid>10</userid><subject>Welcome &amp; syllabus</subject></post></posts>
      </discussion>
    </discussions>
  </forum>
</activity>
""",
}

# Logs are written deliberately out of time order to test sorting.
FILES["course/logstores.xml"] = logstore([
    log(3, r"\core\event\course_viewed", "core", "viewed", "course", COURSE_CTX, 20, T0 + 60),
    log(1, r"\core\event\course_updated", "core", "updated", "course", COURSE_CTX, 99, T0,
        "course", 100001, crud="u", edu=1, ip=NULL,
        oth=other({"shortname": "BIO 101", "updatedfields": {}, "source": "block_conduit"})),
    log(4, r"\core\event\user_graded", "core", "graded", "user", COURSE_CTX, -1, T0 + 120,
        "grade_grades", 9001, related=20, crud="u", edu=1, ip=NULL,
        oth=other({"itemid": "801", "overridden": False, "finalgrade": "9.50000"})),
    log(5, r"\core\event\course_viewed", "core", "viewed", "course", COURSE_CTX, 44444, T0 + 180),
    log(6, r"\core\event\calendar_event_updated", "core", "updated", "calendar_event", COURSE_CTX,
        10, T0 + 240, "event", 600, crud="u", edu=0,
        oth=other({"repeatid": 0, "timestart": str(T0 + 86400), "name": "Week 1 Quiz closes"})),
    log(7, r"\core\event\group_member_added", "core", "added", "group_member", COURSE_CTX, 10,
        T0 + 300, "groups", 400, related=30, crud="c", edu=0,
        oth=other({"component": "", "itemid": 0})),
    log(8, r"\core\event\user_enrolment_deleted", "core", "deleted", "user_enrolment", COURSE_CTX,
        99, T0 + 360, "user_enrolments", 1234, related=44444, crud="d", edu=0, ip=NULL,
        oth=other({"userenrolment": {"id": "1234", "status": "0", "timestart": str(T0 - 86400),
                                     "timeend": "0", "modifierid": "99"}, "enrol": "manual"})),
    log(9, r"\core\event\course_viewed", "core", "viewed", "course", COURSE_CTX, 30, T0 + 420,
        real=10),
])
FILES["activities/quiz_7001/logstores.xml"] = logstore([
    log(2, r"\mod_quiz\event\attempt_submitted", "mod_quiz", "submitted", "attempt", QUIZ_CTX, 20,
        T0 + 30, "quiz_attempts", 555, related=20, crud="u",
        oth=other({"submitterid": "20", "quizid": "70", "studentisonline": True})),
])
FILES["activities/forum_7002/logstores.xml"] = logstore([
    log(10, r"\mod_forum\event\discussion_viewed", "mod_forum", "viewed", "discussion", FORUM_CTX,
        30, T0 + 480, "forum_discussions", 650),
])

EXPECTED_LOG_ROWS = 10
NAME = "backup-moodle2-course-100001-bio_101_w26_(doe_jane_12345)-20260115-0930.mbz"


def build(out_dir: Path, as_zip=False) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    path = out_dir / NAME
    if as_zip:
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
            for name, text in FILES.items():
                zf.writestr(name, text)
    else:
        with tarfile.open(path, "w:gz") as tf:
            for name, text in FILES.items():
                data = text.encode()
                info = tarfile.TarInfo(name)
                info.size = len(data)
                tf.addfile(info, io.BytesIO(data))
    return path


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    print(build(Path(sys.argv[1]), as_zip="--zip" in sys.argv))
