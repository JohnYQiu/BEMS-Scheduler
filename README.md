# BEMS Scheduler

Creates an ambulance and Campus Response schedule from the CSV exported from a
Google Form's **Form Responses** sheet. A ZIP containing that CSV also works.
The schedule includes volunteer assignments; supervisors are supplied separately.
Wellness Wagon can be enabled as a separate, manual-entry workbook. It never changes the Master Schedule CSV or writes to Google Sheets.

**Workflow: extract the ZIP → set up the block folder → select the response file → configure and check inputs → solve → review → publish.** The JSON file remains available for advanced manual editing.
The program reads a downloaded file. It does not connect to or update Google Sheets.

The `main` branch includes the local browser configuration editor and a per-block macOS setup launcher. The editor runs on your computer and does not sync live with Google Sheets. The pre-forced-crew version remains on [`legacy-before-forces`](https://github.com/noahlangbo/BEMS-Scheduler/tree/legacy-before-forces).

## 1. Set up a folder for each block on macOS

1. [Download the latest scheduler ZIP](https://github.com/noahlangbo/BEMS-Scheduler/archive/refs/heads/main.zip) and unzip it. Rename and move the extracted folder where you want to keep this block **before** setup, for example `BEMS Block 4`.
2. Inside that folder, double-click **Set Up Scheduler.command**. It sets up this folder in place. If macOS blocks it, try opening it once, then go to **System Settings → Privacy & Security → Open Anyway**.
3. Double-click **Open BEMS Editor.command** in the same folder and leave its window open. Use **Run Scheduler.command** from the same folder to check or generate the schedule.

The folder contains the local configuration, `inputs`, `outputs`, and Python environment. If needed, a verified private Python runtime is downloaded into the folder as well. Setup requires internet and does not change system Python. Keep the folder in its chosen location after setup. For the next block, download a fresh ZIP and repeat; it will not reuse an earlier block's settings. Existing installations are not changed. Windows is not supported by this installer.

## 2. Save the responses for this block

Download the **Form Responses** tab as a CSV, or download the Google Forms ZIP
containing its single CSV. In the editor, open **Policy settings** and use
**Choose response CSV or ZIP**. The editor keeps a local copy in `inputs/` and
fills the configuration path. Save to use this copy. You can also type a path
relative to the chosen config file or an absolute path.

Use **Check response file** with your selected dates to catch response issues before finishing setup. Use **Check inputs** after saving. Preflight checks the file and the saved block
dates, reports response issues together by row and member, checks forced crews,
and tests the output locations. Correct the affected response rows, select the
new file, and save before checking again. Class conflict fields accept blank,
`none`, `NA`, or `N/A`. Specific dates must fall within the saved block.

When starting a new block, use **Remove crews outside this block** in Forced crews after setting the dates. Existing crews remain visible and removable even when the response file cannot load; saving keeps a backup of the previous configuration.

## 3. Configure the block

Open the browser editor from the launcher in your block folder and update these settings for every new block. The editor validates the provider grid and can build supported priorities and hard requirements without JSON editing. You can still open `config.json` in a text editor for advanced changes:

| Setting | What to enter |
| --- | --- |
| `block_start`, `block_end` | First and last schedule dates, inclusive, as `YYYY-MM-DD`. |
| `form_csv` | Path to this block's CSV or ZIP from step 2. |
| `hours.ambulance_emt` | Ambulance hours per EMT; currently `18`. |
| `hours.campus_emt` | Separate Campus Response hours per EMT; currently `6`. |
| `hours.campus_bert` | Campus Response hours per campus-only ERT/BERT member; currently `9`. |
| `shift_providers` | Every date's manually supplied ALS/BLS supervisor type, as explained below. |
| `master_schedule_export.block` | Block label used in exported shift IDs; currently `F26B2`. |
| `master_schedule_export.daynum_start` | First day's sequential ID number; currently `921`. See export details below. |

The hour settings are both targets and hard maximums. A person may finish below
target and will be reported; the solver never exceeds the maximum. Ambulance
hours must be a multiple of 6 and campus hours a multiple of 3.

The checked-in configuration is for **September 21–October 18, 2026**, with that
block's supplied ALS roster and BLS on all remaining shifts. For another block,
replace the dates and provider entries rather than reusing that roster.

### Enter supervisor coverage and closures

In the supervisor calendar, choose **Closed** for a shift when BEMS is closed, or click **Close day** to close all shifts starting that date. Closed shifts produce no ambulance seats, overlapping Campus Response blocks, or Wellness Wagon shifts. A night shift runs from 7 p.m. to 7 a.m. the next day: close the previous night too if the closure starts before that shift ends. Reopen a shift by choosing ALS or BLS. Existing advanced `blackout_periods` continue to apply.

### Manual configuration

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
- Use only `"ALS"` or `"BLS"`. Missing entries stop the run; BLS is not assumed.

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

## 4. Generate and review the schedule

Double-click **Run Scheduler.command** inside this block’s scheduler folder. Choose the configuration (press Return for the default), then choose **1** for preflight, **2** to solve without exporting, or **3** to generate the files. For a full run, type `EXPORT` when prompted.

The program reads responses, solves ambulance and campus assignments together,
and independently checks the resulting assignments before exporting. A successful
run prints `All hard scheduling rules verified against the resulting assignments.`
and the paths to the output files.

| Output | What to review |
| --- | --- |
| `outputs/schedule.xlsx` | Open in Excel or import into Google Sheets. **Schedule** shows ambulance assignments; **Campus Response** shows campus assignments; **Hour Summary** lists each person's hours and shortfalls; **Warnings** lists staffing/driver/hour issues; **Solver** records each objective and result, and **Assignments** lists every configured seat, including open seats. |
| `outputs/master_schedule.csv` | Volunteer seat rows for the Master Schedule. Review before importing into another system. |
| `outputs/wellness_wagon.xlsx` | Separate weekday AM/PM Wellness Wagon grid for manual entry into the V3 monthly view. It is not part of the Master Schedule CSV. |

The `outputs` folder is created automatically. Rerunning overwrites files at the
configured output paths, so save a copy first if you want to keep an earlier run.
Nothing is uploaded or published automatically.

**Passing validation does not mean every staffing target was met.** Review
Warnings and Hour Summary before using the schedule:

- `NO AMBULANCE EMT`: no volunteer EMT was assigned alongside the supervisor.
- `ALS — NO EVDT`: no assigned EVDT to drive while the ALS provider treats during transport.
- `OPEN SEATS`: the listed seats are available to fill. An open seat can be allowed by the scheduling policy.
- `AMBULANCE UNDER HOURS` / `CAMPUS UNDER HOURS`: a person is below that service's target.
- `SOLVER LIMIT`: the solver returned a valid schedule but did not prove all priority stages optimal. Try increasing `solver_time_limit_s` from `30` to `60`.

### Review a manual move

1. Save a separate copy of the generated workbook. In **Assignments**, copy the
   member's email to the intended seat and clear the original email cell. Leave
   the seat rows, labels, and requirements in place. A swap changes both emails.
2. In **Run Scheduler**, choose **4** and select that workbook. The scheduler
   checks eligibility, availability, credentials, caps, rest, and overlap against
   the saved inputs. It generates the workbook and CSV together after validation.
3. Review the regenerated **Warnings**, **Assignments**, and **Hour Summary** before
   publishing. A roster CSV with **BrownEmail** and **Full Name** keeps displayed
   names consistent with the hours tracker. The scheduler flags ambiguous names.

## If something goes wrong

| Message or problem | What to do |
| --- | --- |
| File not found | Check `form_csv` and the actual filename/location. Check that the input is inside this block folder or that the absolute path is correct. |
| No scheduling columns match the configured block dates | Check that the input is this block's response export and that the configured dates match it. |
| Choose ALS or BLS / invalid or outside the block / duplicate provider setting | Complete the provider list, remove old dates, and use either `DAY` or `AM` + `PM` for each weekday. |
| JSON error | Check quotes and commas in `config.json` and any optional local JSON files. |
| Operation not permitted during setup | Move the extracted folder out of Downloads, or allow Terminal access under Privacy & Security → Files and Folders, then retry. |
| Incomplete Python environment | Rename the block folder’s `.venv` as instructed by setup, then re-run setup. Keep the block files and inputs in place. |
| Unknown member role / response timestamp cannot be parsed | Check the original response export. Changed form wording or timestamp formats may require a parser update. |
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

On Friday/Saturday nights and Saturday/Sunday days with a BLS supervisor, an
Auth or EVDT can drive Utility for split crew while the supervisor drives the
ambulance. They are equally eligible for Utility. Weekday BLS shifts have no
driver preference. EVDTs remain eligible for campus work under the usual rules.

Weekend staffing uses exactly these four shift categories:

| Priority | Staffing tier | Shift |
| --- | --- | --- |
| 1 | Nights | Friday NIGHT |
| 2 | Nights | Saturday NIGHT |
| 3 | Days | Saturday DAY |
| 4 | Days | Sunday DAY |

Friday daytime and Sunday night are ordinary shifts for staffing purposes.
A NIGHT shift belongs to the date when it starts at 19:00, even though it ends
at 07:00 the next morning.

A BLS shift is ready for split crew with **three volunteers, including at least
one Auth or EVDT**: supervisor + EMT on the ambulance, driver + EMT on Utility.
An ALS split crew needs three volunteers including an EVDT for the ambulance
and a **second, distinct Auth or EVDT** for Utility.

**Nights are a higher staffing tier than days.** The solver builds Friday-night
split crews first, then Saturday-night split crews. A fourth Friday volunteer
cannot take priority over the third person needed for Saturday-night split crew.
Within each night category, completing a three-person split crew takes priority
over adding fourth volunteers to other shifts in that category.

Once night split crews are protected, ALS driving takes priority over fourth
night volunteers. This preserves the rule that an EVDT can cover weekday ALS
once a BLS night already has three people and a qualified driver. The solver
then builds Saturday/Sunday crews toward three volunteers before adding fourth
Friday/Saturday-night volunteers. Day crews cannot displace a higher-priority
night split crew, but an extra night seat cannot take precedence over baseline
day coverage.

The solver applies these priorities in order, preserving each earlier attained
result while choosing later assignments:

1. Ambulance shifts with at least one EMT alongside the supervisor.
2. Friday nights: ALS EVDT coverage, qualified split crews, staffing toward three volunteers, and BLS Utility driving.
3. Saturday nights: the same goals, after Friday-night results are protected.
4. Remaining ALS driving: Saturday days, Sunday days, then other ALS shifts.
5. Weekend day split crews and staffing toward three: Saturday days, then Sunday days. Drivers must qualify for each vehicle.
6. Extra night volunteers up to the four-person capacity: Friday nights, then Saturday nights.
7. Extra day volunteers up to capacity: Saturday days, then Sunday days.
8. Ambulance hours within individual caps.
9. Campus blocks with at least one responder, then campus hours within individual caps.

These are separate optimization stages, not small score bonuses: extra day
staffing cannot compensate for a worse attained night result. The Solver sheet
reports each category separately. Weekday shifts receive basic coverage, but
filling all weekday seats is not an objective. A person may stay below their
hour target when higher priorities require it; all hour, availability, overlap,
and rest limits remain hard constraints.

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
These fields are loaded from the saved CSV; there is no live Google Sheets
connection. Export a fresh roster CSV after changing roster values.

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
16. Campus blocks with a responder
17. Campus hours within caps
18. Wellness Wagon shifts filled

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
