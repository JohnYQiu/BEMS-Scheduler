"""Read back edited seat assignments and rebuild one schedule for validation."""

from __future__ import annotations

from dataclasses import replace
from datetime import date, datetime

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from models import Schedule
from output import ASSIGNMENT_HEADER, schedule_seats


def read_reviewed_schedule(path, config, people):
    services = {
        "Ambulance": {key: [] for key in config.providers},
        "Campus Response": {key: [] for key in config.campus_keys},
        "Wellness Wagon": {key: [] for key in config.wellness_keys},
    }
    schedule = Schedule(*services.values())
    expected = {seat.identity: seat for seat in schedule_seats(
        schedule, config.providers, config.campus_capacity, config.wellness_capacity)}
    roster = {person.email: person for person in people}
    seats = {}
    errors = []
    try:
        workbook = load_workbook(path, read_only=True)
    except InvalidFileException as exc:
        raise ValueError("Choose the .xlsx review copy exported by this scheduler.") from exc
    try:
        if "Assignments" not in workbook:
            raise ValueError("This workbook does not have an Assignments tab. Choose the current block's scheduler workbook.")
        rows = workbook["Assignments"].iter_rows(min_row=2, max_col=len(ASSIGNMENT_HEADER), values_only=True)
        if next(rows, None) != ASSIGNMENT_HEADER:
            raise ValueError("The Assignments headers have changed. Start with a fresh copy and edit only Member email.")
        for number, row in enumerate(rows, 3):
            if not any(value is not None for value in row):
                continue
            service, day, shift, label, requires, email, _, _ = row
            try:
                if isinstance(day, datetime):
                    day = day.date()
                if not isinstance(day, date):
                    day = date.fromisoformat(day)
                key = service, (day, shift), label
                seat = expected.get(key)
            except (ValueError, TypeError):
                seat = None
            if seat is None:
                errors.append(f"Assignments row {number}: unrecognized seat {service} {day} {shift} {label}.")
                continue
            if key in seats:
                errors.append(f"Assignments row {number}: duplicate seat {day} {shift} {label}.")
                continue
            if requires != seat.requires:
                errors.append(f"Assignments row {number}: seat requires {seat.requires}; restore the original requirement.")
            person = roster.get(str(email).strip().casefold()) if email else None
            if email and person is None:
                errors.append(f"Assignments row {number}: email {email!r} is absent from this block's responses.")
            if person is not None and (seat.requires != "EVDT" or person.is_evdt):
                services[seat.service][seat.key].append(person)
            elif person is not None:
                errors.append(f"Assignments row {number}: {person.full_name} cannot fill an EVDT seat.")
            seats[key] = replace(seat, person=person)
    finally:
        workbook.close()
    for service, (day, shift), label in sorted(expected.keys() - seats.keys()):
        errors.append(f"Missing seat {service} {day} {shift} {label}. Restore its row even if it is open.")
    for key, provider in config.providers.items():
        driver = seats.get(("Ambulance", key, "C1"))
        if provider == "ALS" and driver and not driver.person and any(p.is_evdt for p in schedule.ambulance[key]):
            errors.append(f"{key[0]} {key[1]}: move the assigned EVDT to C1 so the ALS driver seat is covered.")
    if errors:
        raise ValueError("Review workbook needs corrections:\n" + "\n".join(errors))

    for seat in seats.values():
        if seat.person is None:
            continue
        if seat.service == "Ambulance":
            if hasattr(seat.person, "assigned"):
                seat.person.assigned.append(seat.key)
        elif seat.service == "Campus Response":
            seat.person.campus_assigned.append(seat.key)
        else:
            seat.person.wellness_assigned.append(seat.key)
    return schedule, [seats[key] for key in expected]
