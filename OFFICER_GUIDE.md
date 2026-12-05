# BEMS Scheduler: an officer's guide

This guide is for officers who do not write code. The scheduler turns members' availability into a proposed schedule. It does **not** decide who the supervisors are, read Google Sheets live, or publish shifts for you.

## Where each piece of information comes from

1. **Member availability and qualifications:** download the Form Responses sheet as CSV (or a ZIP containing one CSV). The program reads the saved file. If the form question wording changes, the parser may need maintenance.
2. **Supervisor shift type:** an officer checks the supervisor calendar and marks each ambulance shift **ALS** or **BLS** in the local editor. This is an input, not something inferred from the member form. Weekdays can have separate AM and PM choices.
3. **Scheduling policy and forced crews:** the selected block's config file stores hour limits, capacities, priority order, optional supported rules, dates, required crews, and file locations. The browser editor changes that file, not Python source code.
4. **The scheduling engine:** the Python solver uses those inputs and the rules implemented in the code. It checks availability, qualifications, hour caps, no overlaps, and rest before weighing preferences. A separate validator checks the resulting assignments.
5. **Outputs:** local Excel workbooks and, if enabled, a Master Schedule CSV. Review these before using them anywhere else; no automatic Google Sheet update occurs.

## Hard rules versus priorities

A **hard rule** is a boundary the schedule cannot cross, such as assigning someone who was unavailable or exceeding their configured hours. The Hard requirements builder can require 1–4 matching, available people on every selected ambulance or Campus Response shift, filtered by service, role/Driver Status, provider, weekday, and shift kind. It warns about no matching shifts, insufficient available candidates, and candidates with no backup. These are screening warnings based on availability alone, not proof: hour caps, rest, and interactions among requirements can still make the rule set infeasible. The solver is authoritative; if requirements cannot all be met, it stops without exporting. Hard requirements should only express genuine must-haves.

Some existing hard limits are also configurable: hours and Campus/Wellness capacity. The supported rule library includes a weekly Wellness limit and an optional weekly cap on ALS shifts for each EVDT. The EVDT cap uses Driver Status from the saved responses or an officer's configured override and may reduce ALS coverage. Core safety, credential, and rest rules remain fixed.

A **priority** is a preference among valid schedules. The solver tries the top goal first, preserves its attained result, then moves to the next goal. For example, if ambulance coverage ranks above Campus coverage, it will not give up an attained ambulance-coverage result just to improve Campus coverage. Reordering changes this tradeoff. You can also create a **custom soft priority** by choosing a service, a count (assignments, shifts covered by a matching member, or hours), filters for provider, weekday, shift type, and member role/Driver Status, and whether to maximize or minimize. For example, prioritize an EVDT on ALS nights or drivers on BLS weekend shifts. Driver Status is normalized from the local form export as EVDT, Auth, or non-driver EMT, with configured overrides taking precedence. The solver only considers eligible assignments; custom preferences never waive hard rules. If a driver-dependent priority or EVDT cap is enabled, the export must have a Driver Status column and recognized answers; blank or ambiguous answers require a corrected export or a verified per-person override. These are **not numerical weights**, free-form formulas, or arbitrary code. All 19 built-in goals remain in the order alongside your custom ones. A goal with no matching eligible assignments may be skipped. A high-priority minimize goal can reduce coverage, and extra stages share the time budget, so review Warnings and Solver.

**Default behavior:** the built-in order preserves weekend staffing priorities and adds the ambulance-hours target before Campus Response coverage. The default Wellness Wagon limit is one shift per member per week. The EVDT weekly cap is off unless added. Simply opening the editor changes nothing. Saving adds explicit choices to the config file and creates a backup.

## Typical block workflow

1. Extract the release ZIP, choose the block folder's final location, then run **Set Up Scheduler.command**. If macOS blocks a launcher, try opening it once and choose **Open Anyway** under **System Settings → Privacy & Security**.
2. Open the editor and choose the downloaded Form Responses CSV or ZIP under **Policy settings**. Enter the block dates and use **Check response file** to review the CSV. Then choose ALS, BLS, or Closed for every shift using the supervisor calendar.
3. Review hour caps, service capacities, and priorities. Save your configuration and choose **Check inputs**. The check lists response problems by row before solving. Select the corrected export, save, and check again.
4. If you need a specific crew, use **Forced crews** after saving the dates and response file. Review any forced members against the available crew list and save.
5. Open **Run Scheduler.command** with the same configuration. Choose **2** to solve and validate without writing files, or **3** to produce a draft workbook and CSV for review.
6. Read **Warnings**, **Hour Summary**, and **Solver**. The default places ambulance hours and the number of EMTs meeting their ambulance-hours target above Campus Response coverage. Weekend coverage and driver objectives still rank ahead of these goals. The Solver tab shows the attained results and whether each was proven optimal.
7. To move a member, save a review copy of the workbook and edit only the emails in **Assignments**. Clear the person's old seat, then use option **4** to validate the move and rebuild every export. Review the updated warnings before publishing the CSV and other views.

## What the editor can and cannot do

- It runs only on your computer at `127.0.0.1`. It saves a local config file and a unique `.bak-...` backup. It never runs the solver itself.
- A forced crew is a set of **required** ambulance assignments, not a frozen entire shift. The scheduler fills any remaining seats if useful. All forced members still count toward hour caps and must satisfy availability, credential, overlap, and rest constraints. If forces conflict, the run fails instead of quietly dropping them.
- It offers a catalogue of **implemented** fields and hard rules, a bounded hard-requirement builder, and a builder for custom soft priorities. You can combine supported filters, not write arbitrary code or a new scoring formula. A genuinely new hard-rule type needs coordinated code in the config loader, solver, and validator, plus tests. Never place a proposed rule in the config and assume it is enforced.
- The current solver does not model Utility vehicle assignments. Do not interpret a plain-language reference to Utility as proof that it created those assignments.
- Keep response exports and generated schedules private. They are excluded from Git, but avoid placing them in shared folders or emailing them casually.

## Installation

On macOS, download and extract a fresh scheduler ZIP for each block. Rename and move the extracted folder to its final location before setup, then double-click **Set Up Scheduler.command** inside it. Setup installs the environment in that folder. Open and run the scheduler using the launchers in the same folder; relative input and output paths resolve against the selected configuration file. If needed, the installer downloads a checksum-verified private Python runtime into the folder. Internet access is required; Windows is not supported. Existing block folders and the previous shared Desktop installation are not modified.

For manual setup or troubleshooting, see the main [README](README.md).

## Release check on a clean Mac

Use a downloaded release ZIP on a Mac or user account that has never run this scheduler.
Have a second officer try the Finder launchers, including any Privacy & Security prompts.
Use a synthetic form export to check the file picker, preflight, one solve, a reviewed move,
and the final workbook and CSV. Record the macOS version and any prompts or failures in the
release review. The automated macOS package check supplements this hands-on check.
