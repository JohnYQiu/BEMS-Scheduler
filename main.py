"""Load responses, solve jointly, validate that result, then export."""

from __future__ import annotations

import argparse
import fcntl
import os
import shutil
import tempfile
from collections import defaultdict
from contextlib import ExitStack
from pathlib import Path
from zipfile import BadZipFile

from configuration import load_config
from forces import validate_forced_crews
from output import (export_master_schedule_csv, export_schedule_xlsx,
                    export_wellness_wagon_xlsx, print_summary, schedule_seats)
from parse_form import load_all_responses
from review import read_reviewed_schedule
from solver import solve_schedule
from validation import validate_schedule
from policy import hard_requirement_warnings
from member_attributes import apply_member_attributes


def preflight(config):
    """Validate inputs and output locations without starting the solver."""
    people = []
    errors = []
    warnings = []
    try:
        volunteers, bert_members = load_all_responses(
            config.form_csv, config.dates[0], config.dates[-1], config.overrides,
            require_driver_status=config.requires_driver_status,
            active_ambulance_dates={d for d, _ in config.providers})
        people = volunteers + bert_members
        if config.member_attributes_csv:
            warnings.extend(apply_member_attributes(config.member_attributes_csv, people))
        names = defaultdict(list)
        for person in people:
            names[person.full_name.casefold()].append(person)
        for matches in names.values():
            if len(matches) > 1:
                emails = ", ".join(person.email for person in matches)
                warnings.append(f"{matches[0].full_name} is shared by {emails}. Confirm the names before publishing the name-only Master Schedule CSV.")
        validate_forced_crews(config, volunteers)
        warnings.extend(hard_requirement_warnings(config.hard_requirements, people, config.providers,
                                                  config.campus_keys, config.campus_capacity))
    except (OSError, ValueError) as exc:
        errors.append(str(exc))

    inputs = {config.form_csv, config.member_attributes_csv}
    destinations = set()
    for path, suffix in ((config.output_xlsx, ".xlsx"),
                         (config.wellness_output_xlsx, ".xlsx"), (config.master_csv, ".csv")):
        if path is None:
            continue
        if path in inputs or path in destinations:
            errors.append(f"Output path {path} overlaps an input or another output. Choose a unique destination.")
            continue
        destinations.add(path)
        if path.suffix.lower() != suffix or path.is_dir():
            errors.append(f"Output path {path} must be a {suffix} file.")
            continue
        try:
            if path.exists():
                with path.open("r+b"):
                    pass
            parent = path.parent
            while not parent.exists():
                parent = parent.parent
            with tempfile.TemporaryFile(dir=parent):
                pass
        except OSError as exc:
            errors.append(f"Cannot write output {path}: {exc}. Choose a writable folder.")

    if errors:
        raise ValueError("Preflight found the following issues:\n" + "\n".join(errors))
    return people, warnings


def publish_exports(config, schedule, people, seats, *, reviewed=False):
    """Generate all views first, then replace the prior files together."""
    jobs = [(config.output_xlsx, "Workbook", lambda path: export_schedule_xlsx(
        schedule, people, config.providers, config.caps, path, config.campus_capacity,
        seats=seats, reviewed=reviewed))]
    if config.wellness_output_xlsx:
        jobs.append((config.wellness_output_xlsx, "Wellness Wagon workbook", lambda path: export_wellness_wagon_xlsx(
            schedule, path, seats=seats, capacity=config.wellness_capacity)))
    if config.master_csv:
        jobs.append((config.master_csv, "Master Schedule CSV", lambda path: export_master_schedule_csv(
            schedule, config.providers, config.dates[0], path, config.block, config.daynum_start,
            config.campus_capacity, seats=seats)))

    with ExitStack() as stack:
        prepared = []
        for output, label, generate in jobs:
            output.parent.mkdir(parents=True, exist_ok=True)
            stage = Path(stack.enter_context(tempfile.TemporaryDirectory(dir=output.parent)))
            candidate = stage / output.name
            generate(candidate)
            backup = stage / "previous"
            if output.exists():
                shutil.copy2(output, backup)
            prepared.append((output, label, candidate, backup))
        published = []
        try:
            for output, label, candidate, backup in prepared:
                os.replace(candidate, output)
                published.append((output, backup))
        except OSError:
            for output, backup in reversed(published):
                if backup.exists():
                    shutil.copy2(backup, output)
                else:
                    output.unlink()
            raise

    for output, label, _ in jobs:
        print(f"{label}: {output}")


def run(config_path, check_only=False, *, preflight_only=False, reviewed_path=None):
    config = load_config(config_path)
    people, warnings = preflight(config)
    print(f"Block: {config.dates[0]} to {config.dates[-1]}")
    print(f"Preflight passed: {len(people)} members and output paths checked.")
    for warning in warnings:
        print(f"WARNING: {warning}")
    if preflight_only:
        return None
    if reviewed_path:
        schedule, seats = read_reviewed_schedule(reviewed_path, config, people)
    else:
        print("Solving ambulance and campus response together...")
        schedule = solve_schedule(
            people, config.providers, config.campus_keys, config.caps,
            config.campus_capacity, config.locks, config.time_limit_s, config.workers,
            config.wellness_keys, config.wellness_capacity, config.objective_order,
            config.wellness_shifts_per_week, config.custom_priorities,
            config.max_evdt_als_shifts_per_week, config.hard_requirements)
        seats = None
    errors = validate_schedule(
        schedule, people, config.providers, config.campus_keys, config.caps,
        config.campus_capacity, config.locks, config.wellness_keys, config.wellness_capacity,
        config.wellness_shifts_per_week, config.max_evdt_als_shifts_per_week,
        config.hard_requirements)
    if errors:
        raise RuntimeError("Schedule failed validation; nothing exported:\n" + "\n".join(errors))
    print("All hard scheduling rules verified against the resulting assignments.")
    print_summary(schedule, people, config.providers, config.caps, seats or ())
    if not check_only:
        if seats is None:
            seats = schedule_seats(schedule, config.providers, config.campus_capacity, config.wellness_capacity)
        lock_path = Path(config_path).resolve().with_suffix(".export.lock")
        with lock_path.open("a") as lock:
            try:
                fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
            except BlockingIOError as exc:
                raise ValueError("Another export for this block is in progress. Retry after it finishes.") from exc
            publish_exports(config, schedule, people, seats, reviewed=bool(reviewed_path))
    return schedule


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("config", nargs="?", default=Path(__file__).with_name("config.json"))
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--preflight", action="store_true", help="validate all inputs and output paths without solving")
    mode.add_argument("--check", action="store_true", help="solve and validate without exporting")
    mode.add_argument("--apply-reviewed", metavar="WORKBOOK", help="validate edited assignments and regenerate all exports")
    args = parser.parse_args()
    try:
        run(args.config, args.check, preflight_only=args.preflight, reviewed_path=args.apply_reviewed)
    except (OSError, ValueError, KeyError, TypeError, RuntimeError, BadZipFile) as error:
        parser.exit(1, f"ERROR: {error}\n")


if __name__ == "__main__":
    main()
