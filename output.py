"""
output.py
=========
Exports the schedule to a formatted .xlsx and prints console summaries.

Sheets:
  1. Schedule        — week-by-week ambulance grid (Sun -> Sat)
  2. Campus Response — week-by-week campus responder grid (Sun -> Sat)
  3. Hour Summary    — per-person totals (ambulance + campus) vs requirements
  4. Warnings        — unfilled shifts, ALS without EVDT, night/weekend crews
                       without a driver, under-hours volunteers
  5. Solver          — objective stages, attained values, bounds and status
"""

from __future__ import annotations

import csv
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from models import (
    CAMPUS_BLOCK_TIMES,
    BertMember,
    HourCaps,
    ShiftKey,
    Schedule,
    SHIFT_TIMES,
    WELLNESS_SHIFT_TIMES,
    Volunteer,
    ambulance_capacity,
)

# ── Styling ──────────────────────────────────────────────────────────────────

C_HEADER_BG = "1F3864"
C_HEADER_FG = "FFFFFF"
C_DATE_BG = "2E5FA3"
C_DATE_FG = "FFFFFF"
C_EVDT_BG = "E2EFDA"
C_AUTH_BG = "FFF2CC"
C_EMT_BG = "FFFFFF"
C_BERT_BG = "D9E1F2"
C_WARN_BG = "FFE0E0"
C_ALT_ROW = "F8F8F8"

CERT_BG = {"EVDT": C_EVDT_BG, "Auth": C_AUTH_BG, "EMT": C_EMT_BG, "BERT": C_BERT_BG}

_thin = Side(style="thin", color="CCCCCC")
BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)


def _fill(hex_color):
    return PatternFill("solid", start_color=hex_color, fgColor=hex_color)


def _font(bold=False, color="000000", size=10):
    return Font(name="Arial", bold=bold, color=color, size=size)


def _align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)


def _header_row(ws, row, values, widths=None):
    for col, val in enumerate(values, 1):
        c = ws.cell(row=row, column=col, value=val)
        c.font = _font(bold=True, color=C_HEADER_FG)
        c.fill = _fill(C_HEADER_BG)
        c.alignment = _align(h="center")
        c.border = BORDER
    if widths:
        for col, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(col)].width = w


def _week_start_sunday(d: date) -> date:
    return d - timedelta(days=(d.weekday() + 1) % 7)


DAY_NAMES = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]


def _weekly_grid(ws, keys_to_people, sections, slot_rows, cell_for):
    """
    Shared week-by-week grid builder.
      sections:  [(section_key, time_label)] — one band of rows per section
      slot_rows: [slot_label, ...] — rows inside each band
      cell_for:  (people, slot_index) -> (text, fill_hex)
    """
    widths = [10, 12] + [18] * 7
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w
    if not keys_to_people:
        return

    all_dates = sorted({d for (d, _) in keys_to_people})
    current, end = _week_start_sunday(all_dates[0]), all_dates[-1]

    row = 1
    while current <= end:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
        c = ws.cell(row=row, column=1, value=f"Week of {current.isoformat()} (Sun–Sat)")
        c.font = _font(bold=True, color=C_DATE_FG)
        c.fill = _fill(C_DATE_BG)
        c.alignment = _align(h="left")
        c.border = BORDER
        row += 1

        headers = ["", "Slot"] + [
            f"{DAY_NAMES[i]} {(current + timedelta(days=i)).strftime('%m/%d')}" for i in range(7)
        ]
        _header_row(ws, row, headers)
        row += 1

        for section_key, time_label in sections:
            band_start = row
            for slot_idx, slot_label in enumerate(slot_rows):
                c = ws.cell(row=row, column=2, value=slot_label)
                c.border = BORDER
                c.alignment = _align(h="center")
                c.font = _font(bold=True)
                for i in range(7):
                    d = current + timedelta(days=i)
                    people = keys_to_people.get((d, section_key))
                    text, fill_hex = ("", C_EMT_BG)
                    if people is not None:
                        text, fill_hex = cell_for(people, slot_idx)
                    cell = ws.cell(row=row, column=3 + i, value=text)
                    cell.fill = _fill(fill_hex)
                    cell.border = BORDER
                    cell.alignment = _align(h="left", wrap=True)
                    cell.font = _font(size=9, bold=bool(text))
                row += 1

            ws.merge_cells(start_row=band_start, start_column=1, end_row=row - 1, end_column=1)
            c = ws.cell(row=band_start, column=1, value=f"{section_key}\n{time_label}")
            c.alignment = _align(h="center", wrap=True)
            c.font = _font(bold=True)
            for r in range(band_start, row):
                ws.cell(row=r, column=1).border = BORDER
                ws.cell(row=r, column=1).fill = _fill(C_ALT_ROW)
            row += 1  # spacer between bands

        row += 1  # spacer between weeks
        current += timedelta(days=7)


# ── Sheet 1: Ambulance schedule ──────────────────────────────────────────────

def _build_schedule_sheet(ws, assignments):
    ws.title = "Schedule"
    ws.freeze_panes = "C3"
    sections = [(s, f"{SHIFT_TIMES[s][0]}-{SHIFT_TIMES[s][1]}") for s in ("DAY", "AM", "PM", "NIGHT")]
    _weekly_grid(ws, assignments, sections, ["C1 (Driver)", "C2", "C3", "C4"], _seat_grid_cell)


def _build_campus_sheet(ws, assignments, responders_per_block: int):
    ws.title = "Campus Response"
    ws.freeze_panes = "C3"
    sections = [(b, CAMPUS_BLOCK_TIMES[b]) for b in ("A", "B", "C", "D")]
    _weekly_grid(ws, assignments, sections, [f"D{i + 1}" for i in range(responders_per_block)], _seat_grid_cell)


def _seat_grid_cell(seats, index):
    if index >= len(seats):
        return "", C_ALT_ROW
    seat = seats[index]
    if seat.person is None:
        return ("OPEN (EVDT)" if seat.requires == "EVDT" else "OPEN"), C_WARN_BG
    return seat.person.full_name, CERT_BG.get(seat.person.certification, C_EMT_BG)


def _fmt_keys(keys):
    return "; ".join(f"{d.month}/{d.day} {s}" for d, s in sorted(keys))


def _build_wellness_sheet(ws, wellness_assignments, capacity=1):
    ws.title = "Wellness Wagon"
    ws.freeze_panes = "C3"
    sections = [(s, f"{WELLNESS_SHIFT_TIMES[s][0]}-{WELLNESS_SHIFT_TIMES[s][1]}")
                for s in ("WAM", "WPM")]

    _weekly_grid(ws, wellness_assignments, sections, [f"W{i + 1}" for i in range(capacity)], _seat_grid_cell)


def _build_summary_sheet(ws, people, caps):
    ws.title = "Hour Summary"
    ws.freeze_panes = "A2"
    _header_row(ws, 1, ["Name", "Email", "Role", "Certification", "Ambulance Hours",
                       "Ambulance Shifts", "Campus Hours", "Campus Blocks",
                       "Ambulance Shortfall", "Campus Shortfall", "Wellness Wagon Shifts",
                       "Ambulance Availability", "Campus Availability", "Member Warnings"],
                [28, 32, 10, 14, 18, 44, 14, 44, 20, 20, 44, 52, 52, 52])
    for row, p in enumerate(sorted(people, key=lambda p: p.full_name), 2):
        emt = isinstance(p, Volunteer)
        ambulance = p.assigned_hours if emt else 0
        values = [p.full_name, p.email, "EMT" if emt else "ERT/BERT", p.certification,
                  ambulance if emt else "—", _fmt_keys(p.assigned) if emt else "—",
                  p.campus_assigned_hours, _fmt_keys(p.campus_assigned),
                  caps.ambulance - ambulance if emt else "—",
                  caps.campus_for(p) - p.campus_assigned_hours, _fmt_keys(p.wellness_assigned),
                  _fmt_keys(p.available) if emt else "—", _fmt_keys(p.campus_available),
                  "; ".join(text for condition, text in (
                      (emt and ambulance < caps.ambulance, "Ambulance hours below target"),
                      (p.campus_assigned_hours < caps.campus_for(p), "Campus hours below target"),
                      (bool(set(p.campus_assigned) & p.campus_soft_conflicts), "Assigned near class conflict"),
                  ) if condition)]
        for col, value in enumerate(values, 1):
            cell = ws.cell(row, col, value)
            cell.font = _font()
            cell.fill = _fill(C_ALT_ROW if row % 2 == 0 else C_EMT_BG)
            cell.alignment = _align(wrap=col in (6, 8, 11, 12, 13, 14))
            cell.border = BORDER
    ws.auto_filter.ref = ws.dimensions


def collect_warnings(schedule, providers, people, caps, seats=()):
    """Report actual unmet needs, never a fictitious missing BLS truck driver."""
    issues = []
    for key, crew in schedule.ambulance.items():
        d, kind = key
        if not crew:
            issues.append(("NO AMBULANCE EMT", d, kind, "Supervisor is supplied separately"))
        if providers[key] == "ALS" and not any(p.is_evdt for p in crew):
            issues.append(("ALS — NO EVDT", d, kind,
                           "No assigned EVDT to drive while the ALS provider treats during transport"))
    for (service, key), members in group_seats(seats).items():
        vacant = [seat.label for seat in members if seat.person is None]
        if vacant:
            issues.append(("OPEN SEATS", *key, f"{service}: {', '.join(vacant)} available to fill."))
    for p in sorted(people, key=lambda p: p.full_name):
        if isinstance(p, Volunteer) and p.assigned_hours < caps.ambulance:
            issues.append(("AMBULANCE UNDER HOURS", None, "",
                           f"{p.full_name}: {p.assigned_hours}/{caps.ambulance}h. Check offered ambulance shifts in Hour Summary."))
        if p.campus_assigned_hours < caps.campus_for(p):
            issues.append(("CAMPUS UNDER HOURS", None, "",
                           f"{p.full_name}: {p.campus_assigned_hours}/{caps.campus_for(p)}h. Check offered Campus blocks in Hour Summary."))
        for key in sorted(set(p.campus_assigned) & p.campus_soft_conflicts):
            issues.append(("CLASS OVERLAP", *key, f"{p.full_name}: review the overlap of less than one hour."))
    for stage in schedule.stages:
        if stage.status != "OPTIMAL":
            issues.append(("SOLVER LIMIT", None, "", f"{stage.name}: {stage.status}; optimality not proven"))
    return issues


def _build_warnings_sheet(ws, issues):
    ws.title = "Warnings"
    _header_row(ws, 1, ["Type", "Date", "Day", "Shift", "Details"], [28, 13, 12, 10, 85])
    if not issues:
        ws.cell(2, 1, "No coverage, qualification or hour shortfalls reported.")
    for row, (kind, d, shift, detail) in enumerate(issues, 2):
        for col, value in enumerate([kind, d.isoformat() if d else "",
                                     d.strftime("%A") if d else "", shift, detail], 1):
            cell = ws.cell(row, col, value)
            cell.font = _font(bold=col == 1)
            cell.fill = _fill(C_WARN_BG)
            cell.alignment = _align(wrap=True)


def export_schedule_xlsx(schedule: Schedule, people, providers, caps: HourCaps,
                         output_path, campus_capacity=2, *, seats=None, reviewed=False):
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    if seats is None:
        seats = schedule_seats(schedule, providers, campus_capacity,
                               max(map(len, schedule.wellness.values()), default=1))
    grouped = group_seats(seats)
    _build_schedule_sheet(wb.active, {key: values for (service, key), values in grouped.items()
                                      if service == "Ambulance"})
    _build_campus_sheet(wb.create_sheet(), {key: values for (service, key), values in grouped.items()
                                          if service == "Campus Response"}, campus_capacity)
    _build_summary_sheet(wb.create_sheet(), people, caps)
    _build_warnings_sheet(wb.create_sheet(), collect_warnings(schedule, providers, people, caps, seats))
    ws = wb.create_sheet("Solver")
    _header_row(ws, 1, ["Priority", "Objective", "Status", "Achieved", "Bound", "Seconds"],
                [10, 52, 18, 14, 16, 12])
    for row, stage in enumerate(schedule.stages, 2):
        for col, value in enumerate([row - 1, stage.name, stage.status, stage.value,
                                     stage.bound, round(stage.seconds, 3)], 1):
            ws.cell(row, col, value)
    row = len(schedule.stages) + 3
    ws.cell(row, 1, "Each stage preserves earlier attained values. Bound is upper for maximize, lower for minimize. FEASIBLE is not proof of an optimum.")
    ws.cell(row + 2, 1, "Default weekend order: Friday and Saturday nights get early crew priority. Saturday and Sunday days get ALS driving and three-person crew priority before fourth night seats.")
    ws.cell(row + 3, 1, "A shift can only use eligible, available members within the configured work rules. The Hour Summary shows the available shifts for each person.")
    if reviewed:
        ws.cell(row + 5, 1, "Assignments were manually reviewed and validated. This file reports the revised schedule.")
    _build_seats_sheet(wb.create_sheet(), seats)
    wb.save(output_path)
    return str(output_path)


def export_wellness_wagon_xlsx(schedule: Schedule, output_path, *, seats=None, capacity=1):
    """Write the standalone Wellness Wagon schedule for manual monthly-view entry."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    if seats is None:
        seats = schedule_seats(Schedule({}, {}, wellness=schedule.wellness), {}, 0, capacity)
    wellness = {key: values for (service, key), values in group_seats(seats).items() if service == "Wellness Wagon"}
    _build_wellness_sheet(wb.active, wellness, capacity)
    wb.save(output_path)
    return str(output_path)


def print_summary(schedule, people, providers, caps, seats=()):
    print("\nSchedule summary")
    print(f"  Ambulance shifts with an EMT: {sum(bool(p) for p in schedule.ambulance.values())}/{len(schedule.ambulance)}")
    print(f"  Ambulance volunteer seats: {sum(map(len, schedule.ambulance.values()))}")
    print(f"  Campus blocks with a responder: {sum(bool(p) for p in schedule.campus.values())}/{len(schedule.campus)} (no required minimum)")
    if schedule.wellness:
        print(f"  Wellness Wagon shifts filled: {sum(bool(p) for p in schedule.wellness.values())}/{len(schedule.wellness)}")
    for stage in schedule.stages:
        print(f"  {stage.name}: {stage.value}, {stage.status}, bound {stage.bound}, {stage.seconds:.2f}s")
    for kind, d, shift, details in collect_warnings(schedule, providers, people, caps, seats):
        where = f"{d} {shift}: " if d else ""
        print(f"  {kind}: {where}{details}")


MASTER_SCHEDULE_HEADER = [
    "ShiftID", "Date", "Shift", "Vehicle", "Seat", "Requires", "Assigned/Name",
]


def _ambulance_seats(key, people, provider):
    """Export every volunteer seat, including vacancies, in C1–C4 order."""
    remaining = sorted(people, key=lambda p: p.full_name)
    seats = []
    cap = ambulance_capacity(*key, provider)
    driver = None
    if provider == "ALS":
        driver = next((p for p in remaining if p.is_evdt), None)
        seats.append(("R1", "Driver", "EVDT", driver))
    else:
        driver = next((p for p in remaining if p.is_evdt), None)
        if driver is None:
            driver = next((p for p in remaining if p.certification == "Auth"), None)
        if driver is None and len(remaining) == cap:
            driver = remaining[0]
        seats.append(("R1", "Driver", "CREW", driver))
    if driver is not None:
        remaining.remove(driver)
    crew_slots = cap - 1
    for i in range(crew_slots):
        person = remaining[i] if i < len(remaining) else None
        seats.append(("R1", f"C{i + 2}", "CREW", person))
    if len(remaining) > crew_slots:
        raise ValueError(f"Export would exceed capacity for {key}")
    return seats


@dataclass(frozen=True)
class Seat:
    service: str
    key: ShiftKey
    label: str
    requires: str
    person: BertMember | None

    @property
    def identity(self):
        return self.service, self.key, self.label


def schedule_seats(schedule, providers, campus_capacity, wellness_capacity=1):
    """Build one canonical row per configured seat, including vacancies."""
    seats = []
    order = {"AM": 0, "PM": 1, "DAY": 0, "NIGHT": 2}
    for key in sorted(providers, key=lambda key: (key[0], order[key[1]])):
        for _, label, requires, person in _ambulance_seats(
                key, schedule.ambulance.get(key, []), providers[key]):
            seats.append(Seat("Ambulance", key, "C1" if label == "Driver" else label, requires, person))
    for service, prefix, assignments, capacity in (
        ("Campus Response", "D", schedule.campus, campus_capacity),
        ("Wellness Wagon", "W", schedule.wellness, wellness_capacity),
    ):
        for key, people in sorted(assignments.items()):
            ordered = sorted(people, key=lambda p: (p.full_name, p.email))
            if len(ordered) > capacity:
                raise ValueError(f"Export would drop {service} members for {key}")
            for index in range(capacity):
                seats.append(Seat(service, key, f"{prefix}{index + 1}", "CREW",
                                  ordered[index] if index < len(ordered) else None))
    return seats


def group_seats(seats):
    grouped = defaultdict(list)
    for seat in seats:
        grouped[seat.service, seat.key].append(seat)
    return grouped


ASSIGNMENT_HEADER = ("Service", "Date", "Shift", "Seat", "Requires", "Member email", "Name", "Status")


def _build_seats_sheet(ws, seats):
    ws.title = "Assignments"
    ws["A1"] = "To move someone, copy their email to an eligible open seat and clear the original email cell. Save a review copy, then choose Apply reviewed workbook in Run Scheduler."
    ws.merge_cells("A1:H1")
    ws.freeze_panes = "F3"
    _header_row(ws, 2, ASSIGNMENT_HEADER, [22, 14, 11, 11, 13, 36, 28, 15])
    for row, seat in enumerate(seats, 3):
        person = seat.person
        values = (seat.service, seat.key[0].isoformat(), seat.key[1], seat.label, seat.requires,
                  person.email if person else "", person.full_name if person else "",
                  "Assigned" if person else "Open")
        for col, value in enumerate(values, 1):
            cell = ws.cell(row, col, value)
            cell.data_type = "s"
            if person is None:
                cell.fill = _fill(C_WARN_BG)
    ws.auto_filter.ref = f"A2:H{max(2, len(seats) + 2)}"


def export_master_schedule_csv(schedule, providers, block_start, output_path,
                               block, daynum_start=None, campus_capacity=2, *, seats=None):
    """Write ambulance and Campus Response rows in the live V3 schema."""
    if seats is None:
        seats = schedule_seats(schedule, providers, campus_capacity,
                               max(map(len, schedule.wellness.values()), default=1))
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow(MASTER_SCHEDULE_HEADER)
        for seat in seats:
            if seat.service == "Wellness Wagon":
                continue
            d, kind = seat.key
            vehicle = "R1" if seat.service == "Ambulance" else "CR"
            label = "Driver" if seat.label == "C1" else seat.label
            shift_id = f"{block}-{d:%m%d}-{kind}-{vehicle}-{seat.label}"
            writer.writerow([shift_id, f"{d.month}/{d.day}/{d:%y}", kind, vehicle, label,
                             seat.requires, seat.person.full_name if seat.person else ""])
    return str(output_path)
