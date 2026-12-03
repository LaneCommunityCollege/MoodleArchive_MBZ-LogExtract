# Code reference

For maintainers of `extract_mbz_logs.py`. The user guide is the [README](../README.md).

## Flow

```
main()                         parse options, list Inbox/*.mbz, call process() per file
└─ process(mbz)
   ├─ iter_archive()           stream members from a tar.gz or zip .mbz (no extraction)
   ├─ Backup.read_member()     route each member to a parser; spool logstores.xml to a temp dir
   ├─ build_log_rows()         parse spooled logstores, resolve every ID, sort by time
   ├─ add_sheet() x 2          Logs, Last Access (openpyxl write-only mode)
   └─ About sheet, save        Outbox/<output_name()>.xlsx
```

The archive is read in **one sequential pass**. Member order inside a `.mbz` isn't guaranteed (logstores can come before `users.xml`), so log rows are resolved only after every lookup file has been read. That's why logstores are spooled to disk instead of parsed in the stream.

All XML is parsed with `xml.etree.ElementTree.iterparse` and elements are cleared as they're consumed, so large files (`quiz.xml` can be 30 MB or more because of question usage data) don't build a full tree in memory.

## Where each lookup comes from

| Lookup (`Backup` attribute) | Backup file | Used for |
| --- | --- | --- |
| `users` | `users.xml` (`<user>` at depth 2) | User, Related User and Real User labels; user IDs in Details |
| `role_names` | `roles.xml` | Role names (falls back to `STANDARD_ROLES` by shortname when `<name>` is blank) |
| `user_roles` | `course/roles.xml` → `role_assignments/assignment` | Role column (course-context roles at backup time) |
| `course_id`, `course_ctx`, `shortname`, `fullname` | `course/course.xml` | Course context label; `course` objects |
| `sections`, `section_by_num` | `sections/section_*/section.xml` | Section column; `course_sections` objects; `sectionnum` in Details |
| `cms` | `activities/*/module.xml`, `moodle_backup.xml` | Course module ID → module, name, section |
| `ctx`, `ctx_cm`, `instances` | `activities/<mod>_<cmid>/<mod>.xml` root attributes and `<name>` | Activity / Location column; module-table objects; `quizid`, `forumid`, `assignid` in Details |
| `records` | Records in activity XML (see `ACTIVITY_RECORDS`), plus `groups.xml` | Object labels for quiz attempts, forum posts, submissions, groups, etc. |
| `grade_items`, `grade_grades` | `gradebook.xml`, `activities/*/grades.xml` | `grade_items` and `grade_grades` objects; `itemid` in grade events |
| `events` | `course/calendar.xml`, `activities/*/calendar.xml` | `event` objects |
| `ctx` (blocks) | `course/blocks/*/block.xml` | `Block: <name>` locations |
| `lastaccess` | `course/loglastaccess.xml` | Last Access sheet |
| `log_files` | `course/logstores.xml`, `activities/*/logstores.xml` | Logs sheet |

## Log row fields

Each `<logstore_standard_log>` has: `eventname`, `component`, `action`, `target`, `objecttable`, `objectid`, `crud`, `edulevel`, `contextid`, `userid`, `relateduserid`, `anonymous`, `other`, `timecreated`, `ip`, `realuserid`. Moodle writes SQL NULL as the literal `$@NULL@$`; `val()` turns that into `None`.

### The `other` field

`other` is base64-encoded. In current backups the decoded bytes are PHP `serialize()` output (`a:2:{s:6:"quizid";s:6:"266575";…}`). Some versions store JSON. `decode_other()` tries base64 and then the raw value, as JSON or PHP. `_PhpReader` handles `N`, `b`, `i`, `d`, `s` (byte-length strings), `a` (arrays → dicts) and `O` (objects → dicts). If decoding fails, the raw text is shown.

`Backup.describe()` turns the decoded dict into the Details text:

1. Skip `SKIP_KEYS`, empty values, `repeatid: 0`, and `itemid: 0` outside grade events.
2. Summarise the nested `userenrolment` record (status, start, end).
3. Flatten other nested dicts as `Parent.Child: value`.
4. `_value_text()` resolves IDs and formats values by key name (user keys, time keys, quiz/forum/assign/discussion/post/attempt/group IDs, completion state, quiz page, section number, HTML text).

Note that `itemid` means a grade item only in grade events (`"grade" in eventname`). In role and enrolment events it's an enrolment instance ID, so it's left as a number.

## Extending

**Resolve a new kind of object.** Add `(module, element tag): objecttable` to `ACTIVITY_RECORDS`. Then add the fields to keep in `_record_fields()` and the label in `record_label()`. The element must carry an `id` attribute matching the log's `objectid`. Find a sample with:

```bash
tar -xzOf course.mbz --wildcards '*logstores.xml' | grep -o '<objecttable>[^<]*' | sort | uniq -c | sort -rn
```

**Add a friendly Details label.** Add the key to `KEY_LABELS`. To resolve its value, add a branch to `_value_text()`.

**Add an activity type name.** Add it to `MOD_LABELS`. Unlisted modules are title-cased (`kalvidres` → `Kalvidres`).

**Change what counts as a System Event.** Use `SYSTEM_USERNAMES` / `SYSTEM_SOURCES`, or the `--system-user` option at run time. The test is in `build_log_rows()`.

**Add a column.** Add it to `LOG_COLUMNS` (name, width) **and** to the row list in `build_log_rows()` in the same position. `process()` reads `System Event` by index (`r[21]`) for the About count, so update that index if columns before it move.

After any change, run `bash tests/run_tests.sh` and, when possible, compare row counts on a real backup:

```bash
tar -xzOf course.mbz --wildcards '*logstores.xml' | grep -c '<logstore_standard_log id'
```
