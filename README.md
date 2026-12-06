# BEMS Scheduler

Use this on a Mac to turn BEMS availability responses into an Ambulance and Campus Response schedule. You can set up a block, check the responses, and run the scheduler without editing code.

## 1. Set up the block folder

1. Download the ZIP for your version from [GitHub Releases](https://github.com/noahlangbo/BEMS-Scheduler/releases). Unzip it, rename the folder for your block, and move it where you want to keep it.
2. In that folder, double-click **Set Up Scheduler.command**. Type `y` and press Return. Setup needs an internet connection.
3. When setup finishes, double-click **Open BEMS Editor.command**. Leave its Terminal window open while you use the editor in your browser.

If macOS blocks a launcher, try opening it once, then use **System Settings → Privacy & Security → Open Anyway**. If setup says **Operation not permitted** in Downloads, move the extracted folder to a folder Terminal can read and try again.

## 2. Enter dates and load availability

1. Enter the first and last dates under **Block dates**. Both dates are included.
2. Download the availability responses as a CSV from Google Sheets or as a ZIP from Google Forms.
3. In **Response file and settings**, click **Choose response CSV or ZIP**. Choose the file and click **Check response file**.
4. If the check lists an issue, it tells you which response row and field to fix. Choose the corrected file and check it again.

![The editor showing the response file picker and a successful response check for six example members](docs/images/response-file.png)

## 3. Set supervisor coverage and save

1. In **ALS/BLS coverage**, use the supervisor schedule to choose **ALS**, **BLS**, or **Closed** for every shift. Review the hour targets and block label for this block under **Policy settings**.
2. At the bottom, click **Save configuration**, then **Check inputs**. A successful check means the saved settings, responses, and output locations are ready for a run.

![The editor's supervisor calendar with ALS, BLS, and Closed selected for a three-day example](docs/images/supervisor-calendar.png)

![The editor's save panel showing a successful Check inputs result](docs/images/check-inputs.png)

## 4. Make and review the schedule

1. Double-click **Run Scheduler.command** in the same folder. Press Return to use the default config, enter `3`, then type `EXPORT` when asked.
2. Open **outputs/schedule.xlsx**. Start with **Warnings** for open seats, missing drivers, and hour shortfalls. Use **Hour Summary** to see the shift and hour totals for each person.
3. After reviewing, use **outputs/master_schedule.csv** to update your Master Schedule. If Wellness Wagon is enabled, its shifts are in **outputs/wellness_wagon.xlsx**. You handle the upload or publishing step.

The **Solver** tab is an optional report on how the scheduler made its choices. The default order starts with getting an EMT on as many active ambulance shifts as possible and then works through weekend staffing and ALS driver priorities. It then tries to assign ambulance hours and get more EMTs to their ambulance-hours target before it tries to improve Campus Response coverage. **Optimal** means it proved the best result for that goal given the results already locked in. **Feasible** means it found a schedule that follows the rules while the best possible result is still unproven.

## Optional: Move someone after a run

A manual move is a change you make to the draft schedule in Excel. For example, if Jamie is on Tuesday AM and Tuesday PM has an open seat, you can try moving Jamie to PM without asking the scheduler to fill the whole block again.

1. Open **schedule.xlsx** and save a separate copy for your edits.
2. Open the **Assignments** tab. Copy Jamie's **Member email** into the open PM seat, then clear Jamie's email from the AM seat. Keep both rows and edit only the email cells. For a swap, exchange the two emails.
3. Open **Run Scheduler.command**, choose the same config, enter `4`, then press Return to choose the edited workbook. Type `EXPORT` when asked.
4. The scheduler checks the edited assignments against availability, seat qualifications, hours, and rest rules. When the edits pass, it rebuilds the workbook and export files using your edits. If an edit fails, it tells you what to fix and keeps the previous exports.

![Preview of the sample Assignments tab showing the Member email column and highlighted open seats](docs/images/assignments-preview.png)

<details>
<summary>Advanced settings, scheduling rules, and troubleshooting</summary>

## Manual configuration

Inside `shift_providers`, include `DAY` and `NIGHT` entries for **every date** in
the block. For example, the entries for one date look like this:

```json
"2026-09-21:DAY": "ALS",
"2026-09-21:NIGHT": "ALS"
```

This is an example for one date, not a complete block configuration.

- On Monday–Friday, `DAY` applies to both AM (07:00–13:00) and PM (13:00–19:00).
- On Saturday–Sunday, `DAY` is the full 07:00–19:00 ambulance shift.
- `NIGHT` starts at 19:00 on the named date and ends at 07:00 the next morning.
- Use `"ALS"`, `"BLS"`, or `"CLOSED"`. Enter a value for every active shift.

If weekday AM and PM have different providers, replace that date's `DAY` entry
with separate `AM` and `PM` entries:

```json
"2026-09-21:AM": "ALS",
"2026-09-21:PM": "BLS",
"2026-09-21:NIGHT": "ALS"
```

Do not keep `DAY` alongside `AM`/`PM` for the same date. Remove entries outside the
new block. JSON needs double quotes and commas between entries, with no comma
after the final entry and no comments.

Leave the other settings at their existing values unless you need an optional
correction, blackout, different output location, or longer solve time.

## If something goes wrong

| Message or problem | What to do |
| --- | --- |
| File not found | Check `form_csv` and the actual filename/location. Check that the input is inside this block folder or that the absolute path is correct. |
| No scheduling columns match the configured block dates | Check that the input is this block's response export and that the configured dates match it. |
| Choose ALS or BLS / invalid or outside the block / duplicate provider setting | Complete the provider list, remove old dates, and use either `DAY` or `AM` + `PM` for each weekday. |
| JSON error | Check quotes and commas in `config.json` and any optional local JSON files. |
| Operation not permitted during setup | Move the extracted folder out of Downloads, or allow Terminal access under Privacy & Security → Files and Folders, then retry. |
| Incomplete Python environment | Rename the block folder’s `.venv` as instructed by setup, then re-run setup. Keep the block files and inputs in place. |
| Role or timestamp error | Check the original response export. Changed form wording or timestamp formats may require a parser update. |
| Solver fails with `INFEASIBLE` | Check optional locked assignments for conflicts with availability, hour caps, or work/rest rules. |
| Solver fails with `UNKNOWN` | Increase `solver_time_limit_s` and retry. |
| Cannot write the workbook | Close it in Excel, check the output folder is writable, and rerun. |

## Scheduling rules

- Availability is required. For EMTs, AM makes campus A and B individually
  eligible; PM makes C and D eligible. This does not require assigning both
  campus blocks. Campus-only members use their submitted A–D availability.
- Campus blocks run on weekdays: A 07:00–10:00, B 10:00–13:00,
  C 13:00–16:00, D 16:00–19:00. Campus-only members never count as ambulance EMTs.
- Multiple assignments on the same day must be contiguous, with no overlaps,
  at most 12 continuous hours, and at least 12 hours off between work periods.
  AM+C, AM+C+D, A+B+PM, and AM+PM are allowed; AM+D and A+PM are not.
- A NIGHT assignment excludes daytime work on its starting date and the next
  date. Consecutive nights have 12 hours off and are allowed when hour caps permit.
- Ambulance and campus hours are counted separately. There is no preference for
  spreading or clustering attendance days.
- Volunteer ambulance capacity is 2 for AM/PM, 3 for ordinary nights, and 4 for
  Friday/Saturday nights and Saturday/Sunday days. Supervisors are additional.
- `campus_capacity` is a maximum per block, currently 2, not a required minimum.
  There is no warning just because a campus block has fewer than two responders.

### Driving and priorities

Every shift has a supervisor who can drive the ambulance. On ALS shifts, an
EVDT lets the ALS provider treat in the back during transport; one volunteer
seat is reserved for an EVDT and stays open if none is assigned. An Auth cannot
fill that ALS driving role.

Weekend staffing covers Friday and Saturday nights, followed by Saturday and
Sunday days. Sunday night and Friday daytime follow the ordinary shift rules.
Each weekend category has goals for its ALS driver coverage, crew seats toward
three volunteers, or extra volunteers up to capacity. The full order is listed
under [Built-in priorities](#built-in-priorities). These goals count ambulance
volunteers. Plan any Utility assignments separately.

The scheduler keeps the result it reached for each priority while working on
the next one. Ambulance hours and the number of EMTs reaching the ambulance
target come before Campus Response coverage by default. All availability,
qualification, hour-cap, overlap, and rest rules still apply.

### Wellness Wagon

Set `wellness_wagon.enabled` to `true` in `config.json` to create a separate
`outputs/wellness_wagon.xlsx` file. The scheduler reads the form's **Are you working
for the Wellness Wagon?** response and its weekday AM/PM Wellness Wagon availability
columns. It assigns at most the configured `capacity` people per Wellness shift and at
most one Wellness shift per person in each Monday–Friday week. Wellness is a final,
lower-priority objective: it cannot reduce the attained ambulance or Campus Response
results, does not count toward ambulance/CR requirements, and follows the same overlap
and 12-hour rest rules. It is intentionally excluded from `master_schedule.csv`.

`solver_time_limit_s` is a total search budget shared across stages. `OPTIMAL`
means a stage was proved optimal given earlier attained results; `FEASIBLE`
means a valid result was found without that proof. A later timeout retains the
last complete valid schedule and flags the limit. Open shifts and shortfalls
are not necessarily unavoidable.

For repeatable runs with the same input and dependency versions, set
`solver_workers` to `1` and allow enough solve time. The default of `8` workers
can choose different schedules with equally good objective values.

## Optional corrections and export settings

These files are optional; you do not need to create empty copies to run:

- `driver_status_overrides.local.json`: email-to-credential corrections, for example
  `{"person@example.com": "EVDT"}`. Values may be `EVDT`, `Auth`, or `EMT`.
- `locked_assignments.local.json`: assignments to preserve, for example
  `[{"date": "2026-09-21", "shift": "AM", "email": "person@example.com"}]`.
  Use ambulance shift names or individual campus blocks A–D. Locks must satisfy
  availability and all work rules. On weekdays, lock AM/PM individually.

`blackout_periods` in `config.json` excludes service periods for everyone.
Leave it as `[]` unless needed. For example, this removes September 25 daytime
and night shifts, including overlapping campus blocks:

```json
"blackout_periods": [
  {
    "start_date": "2026-09-25",
    "start_shift": "AM",
    "end_date": "2026-09-25",
    "end_shift": "NIGHT"
  }
]
```

The form's difficulties answers also support structured unavailability such as
`9/25`, `9/25-9/27`, or `9/25 NIGHT; 9/28 AM`. Separate entries with semicolons.
Review free-text notes yourself; arbitrary prose is not reliably interpreted.
Duplicate responses use the latest timestamp for each email, including role changes.

`output_xlsx` sets the workbook path. `master_schedule_export.path` sets the CSV
path; set `master_schedule_export.enabled` to `false` if you only want the workbook.
The CSV columns are `ShiftID, Date, Shift, Vehicle, Seat, Requires, Assigned/Name`.
Every active ambulance shift includes all volunteer seats, including unassigned
seats. Weekday AM/PM shifts have two seats, ordinary nights have three, and
Friday/Saturday nights and Saturday/Sunday days have four. The supervisor is
additional. ALS C1 requires an EVDT; BLS C1 can be filled by a crew member.
Campus Response seats use `CR` and the seat labels `D1`, `D2`, and higher labels when configured. Closed shifts do not produce rows.

Shift IDs use the calendar date (MMDD) and a stable seat suffix: C1 through C4
for ambulance seats, including the Driver row shown as C1 in the sheet. Review
existing rows when importing an updated export: replace the old block rather
than appending duplicate rows. The CSV is ordered AM, PM, then NIGHT so calendar
views that use row order display the shifts correctly.

## What each file is for

| File or folder | Purpose |
| --- | --- |
| `main.py` | Command-line entry point: load, solve, validate, export. |
| `configuration.py` | Read settings and expand the manual ALS/BLS roster. |
| `parse_form.py` | Read CSV/ZIP responses, availability, identities, and credentials. |
| `models.py` | Shared people, shift times, hour caps, and schedule data. |
| `solver.py` | Choose ambulance and campus assignments together. |
| `validation.py` | Independently check the produced assignments before export. |
| `output.py` | Write the workbook and Master Schedule CSV. |
| `config.json` | Settings and provider roster for the current block. |
| `requirements.txt` | Pinned solver and Excel-export dependencies. |
| `tests/` | Checks for parsing/configuration, scheduling rules, validation, and exports. |
| `README.md`, `.gitignore` | Instructions and rules excluding local/generated files from Git. |
| `inputs/`, `outputs/` | Private local responses and generated schedules. Not committed. |
| `.venv/` | Installed Python environment. Local and required for the commands above. |
| `.git/` | Repository history and Git configuration. |

AI-tool settings such as `.claude/`, Python caches, and macOS metadata are not
needed to schedule. They are ignored by Git if tools recreate them. Historical
workbooks can be kept under `outputs/archive/` to distinguish them from new runs.

Run the existing checks after changing code:

```sh
.venv/bin/python -m unittest discover -s tests -v
```

## Required crews for busy shifts (`forced_crews`)

The scheduler can pin a group of ambulance EMTs to a specific shift, then
schedule everyone else around those assignments. This uses the same hard
assignment mechanism as individual locks. Forced members count toward their
hour limits, must be available in the latest local form export, and must satisfy
shift capacity, qualifications, overlap, and rest requirements. A conflict
stops the run rather than quietly dropping a required member. The solver may
fill remaining seats; a force does not freeze the whole shift.

Add `forced_crews` to the selected block config, for example:

```json
"forced_crews": [
  {"date": "2026-09-21", "shift": "AM",
   "members": ["driver@example.com", "crew@example.com"],
   "note": "Busy morning"}
]
```

Use individual weekday `AM` or `PM` shifts, weekend `DAY`, or `NIGHT`.
Emails must match the latest responses. The editor composes these crews from the available-member list. Run `main.py --check` first, then inspect the output before publishing.

**Current model boundary:** Utility vehicle assignments are not modeled by the
solver. A three-person ambulance crew target is not proof of Utility readiness.

## Roster-based member filters

The editor can use roster attributes in both hard requirements and custom
priorities. Export the `Roster` tab as a CSV, save it locally (for example,
`inputs/roster.csv`), and set **Roster attributes file (optional)** in the editor.
The CSV must include `BrownEmail` and may include `ClassYear`, `PrimaryStatus`,
`RoleStatus`, `DriverRank`, `AccessStatus`, `DriverStatus`, `Role`, or
`SchedulerAdmin`. Matching uses email, so names do not need to match exactly.
Include `Full Name` to use the roster display name in exported schedules. Export a fresh roster CSV after changing roster values.

When a roster CSV is configured, choose **Roster attribute** as the member filter
and select a field and value. The same selector is available for soft priorities
and hard requirements. For example, a priority can maximize ambulance hours
assigned to members with `ClassYear = 2027`; a hard requirement can require at
least one member with `RoleStatus = EVDT` on each matching ALS shift. The editor
shows the candidate values found in the CSV. These filters select members for
that rule while existing credential eligibility checks remain in force. A rule
that requires more matching
people than are available will stop the solve rather than silently ignore the
rule.


## Rule and priority catalog

### Built-in priorities

The editor starts with 19 built-in priorities. You can reorder them; a higher
item is optimized before a lower one. They are ordered by default as:

1. Ambulance shifts with an EMT
2. Friday night ALS shifts with an EVDT
3. Friday night crew seats toward three volunteers
4. Saturday night ALS shifts with an EVDT
5. Saturday night crew seats toward three volunteers
6. Saturday day ALS shifts with an EVDT
7. Sunday day ALS shifts with an EVDT
8. Other ALS shifts with an EVDT
9. Saturday day crew seats toward three volunteers
10. Sunday day crew seats toward three volunteers
11. Friday night volunteer seats filled
12. Saturday night volunteer seats filled
13. Saturday day volunteer seats filled
14. Sunday day volunteer seats filled
15. Ambulance hours within caps
16. EMTs who meet their ambulance-hours target
17. Campus blocks with a responder
18. Campus hours within caps
19. Wellness Wagon shifts filled

### Custom priorities (soft preferences)

The editor supports up to 24 additional priorities. Each can maximize or
minimize **assignments**, **covered shifts**, or **hours** for Ambulance,
Campus Response, or Wellness Wagon. Filters include any member, driver, EVDT,
Auth, non-driver, EMT, BERT, or an exact roster field/value. You can also limit
an Ambulance priority to ALS or BLS and choose weekdays and shift kinds. Custom
priorities are ordered alongside the built-in priorities and never override
hard eligibility, availability, rest, or capacity rules.

### Custom hard requirements

The editor supports up to 24 hard requirements. Each sets a minimum of 1–4
matching people on every selected Ambulance or Campus shift. It supports the
same built-in and roster attribute member filters, ALS/BLS provider selection
for Ambulance, weekdays, and shift kinds. A hard requirement can make a block
infeasible; the editor warns about obvious availability/capacity problems and
the solver rejects a truly infeasible combination.

### Optional rule library

These are separate, preimplemented hard limits that can be added independently:

| Rule | Allowed setting | Default behavior |
| --- | --- | --- |
| Wellness shifts per person per week | 1–5 | Maximum of 1, Monday–Friday |
| Maximum ALS shifts per EVDT per week | 1–7 | Not enabled unless added; editor starts it at 2 |

</details>
