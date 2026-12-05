"""
parse_form.py
=============
Reads the Google Form CSV export and returns (volunteers, bert_members).

The form has one column per date per question grid:
  - "Day Shifts ... [Mon 4/27]"      cells contain AM and/or PM
  - "Night Shifts [Mon 4/27]"        cells contain NIGHT
  - "Weekend Day [Sat 5/2]"          cells contain DAY
  - BERT availability grid [date]    cells contain A/B/C/D
Cells may also contain "NOT AVAILABLE"; any real shift token in the same cell
still counts as availability.

Duplicate submissions are resolved by keeping the latest timestamp per email.
Ambulance EMTs' campus availability is inferred from their AM/PM availability
(AM -> blocks A,B; PM -> blocks C,D). The optional Block 3 class-conflict
question hard-blocks only Campus Response blocks that overlap reported sessions.
"""

from __future__ import annotations

import csv
import io
import re
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Optional

from models import (
    CAMPUS_BLOCKS,
    BertMember,
    Volunteer,
    is_weekend,
    shift_types_for,
)

# ── Header / role markers ────────────────────────────────────────────────────

COL_ROLE = "Are you an ambulance EMT or BERT member?"
COL_EMAIL = "Email Address"
COL_EMAIL_FALLBACK = "Username"
COL_TIMESTAMP = "Timestamp"
COL_DRIVER = "Driver Status"
COL_DIFFICULTIES = "Do you foresee"   # freeform blackout question (appears once per section)
COL_CLASS_CONFLICTS = "Class/lab/conference conflicts"
COL_WELLNESS_WORKING = "Are you working for the Wellness Wagon?"
EMPTY_RESPONSES = {"", "none", "na", "n/a", "not applicable"}
RESPONSE_EXTENSIONS = {".csv", ".zip"}
CLASS_FORMATS = "Use WEEKLY TUE 10:30-11:50 or YYYY-MM-DD 13:00-14:30. Both times may include AM/PM."

ROLE_EMT_MARKERS = ("ambulance emt", "emt only", "dual-role")
ROLE_BERT_MARKERS = ("bert member", "bert only")

_BRACKET_DATE = re.compile(r"\[(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)\s*(\d{1,2})/(\d{1,2})", re.IGNORECASE)


# ── Small parsing helpers ────────────────────────────────────────────────────

def _safe(row: list[str], idx: int) -> str:
    if idx < 0 or idx >= len(row):
        return ""
    return (row[idx] or "").strip()


def _parse_timestamp(ts_str: str) -> datetime:
    # Strip a trailing timezone code ("EST", "GMT-4") but never an AM/PM marker.
    s = re.sub(r"\s+(?!AM\b|PM\b)[A-Z]{2,4}(?:[+-]\d{1,2})?\s*$", "", (ts_str or "").strip())
    for fmt in (
        "%m/%d/%Y %H:%M:%S",       # Google Sheets CSV export (current forms)
        "%Y/%m/%d %I:%M:%S %p",
        "%m/%d/%Y %I:%M:%S %p",
        "%Y-%m-%d %H:%M:%S",
    ):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    return datetime.min


def _header_date(month: int, day: int, block_start: date, block_end: date) -> Optional[date]:
    """Resolve a M/D header to a date inside the block (handles year rollover)."""
    for year in (block_start.year, block_start.year + 1):
        try:
            d = date(year, month, day)
        except ValueError:
            return None
        if block_start <= d <= block_end:
            return d
    return None


def _tokens(cell: str, pattern: str) -> list[str]:
    if cell.strip(" .").casefold() in EMPTY_RESPONSES | {"not available", "no"}:
        return []
    seen: list[str] = []
    for token in re.findall(pattern, cell, re.IGNORECASE):
        t = token.upper()
        if t not in seen:
            seen.append(t)
    return seen


def _shift_tokens(cell: str) -> list[str]:
    return _tokens(cell, r"\b(AM|PM|NIGHT|DAY)\b")


def _block_tokens(cell: str) -> list[str]:
    return [t for t in _tokens(cell, r"\b([ABCD])\b") if t in CAMPUS_BLOCKS]


def normalise_driver(raw: str, *, strict: bool = False) -> str:
    r = " ".join((raw or "").strip().upper().split())
    if strict:
        # Driver-dependent policies must not infer credentials from fragments
        # such as "not authorized" or from an absent form answer.
        if r in ("EVDT", "EVDT DRIVER", "EVDT - RESCUE 1/UTILITY 1"):
            return "EVDT"
        if r in ("AUTH", "AUTHORIZED", "AUTHORIZED DRIVER", "AUTHORIZED - UTILITY 1"):
            return "Auth"
        if r in ("EMT", "NOT A DRIVER", "NON-DRIVER", "NO", "NONE"):
            return "EMT"
        raise ValueError(f"Unrecognized Driver Status {raw!r}; correct the form export or provide a driver status override")
    if "EVDT" in r:
        return "EVDT"
    if "AUTH" in r:
        return "Auth"
    return "EMT"


def _is_emt_role(role: str) -> bool:
    return any(m in (role or "").lower() for m in ROLE_EMT_MARKERS)


def _is_bert_role(role: str) -> bool:
    return any(m in (role or "").lower() for m in ROLE_BERT_MARKERS)


def _find_nth_header(headers: list[str], exact: str, n: int) -> int:
    """Index of the (n+1)-th header exactly equal to `exact`, or -1."""
    count = 0
    for i, h in enumerate(headers):
        if (h or "").strip() == exact:
            if count == n:
                return i
            count += 1
    return -1


# ── Column map ───────────────────────────────────────────────────────────────

def _build_column_maps(headers: list[str], block_start: date, block_end: date) -> dict:
    emt_day, emt_night, emt_weekend, emt_week, bert, wellness = {}, {}, {}, {}, {}, {}

    def find(exact: str) -> int:
        return next((i for i, h in enumerate(headers) if (h or "").strip() == exact), -1)

    def find_contains(sub: str, after: int = -1) -> int:
        return next((i for i, h in enumerate(headers) if i > after and h and sub in h), -1)

    # The Fall 2026 shopping-period form keeps its visible grid titles generic.
    # Its BERT grids follow the second First Name field, while the EMT grids are
    # explicitly marked Weekdays / Weekend Days / Weekend Nights.
    idx_bert_first = _find_nth_header(headers, "First Name", 1)

    for i, h in enumerate(headers):
        hh = (h or "").strip()
        m = _BRACKET_DATE.search(hh)
        if not m:
            continue
        d = _header_date(int(m.group(1)), int(m.group(2)), block_start, block_end)
        if d is None:
            continue
        low = hh.lower()
        if "wellness wagon availability" in low:
            wellness[i] = d
            continue
        if "wellness wagon" in low:
            continue
        # Legacy form: one grid per shift type.
        if low.startswith("day shifts"):
            emt_day[i] = d
        elif low.startswith("night shifts"):
            emt_night[i] = d
        elif low.startswith("weekend day"):
            emt_weekend[i] = d
        # Current form: labeled ambulance/campus availability grids.
        elif "ambulance availability" in low:
            emt_week[i] = d
        elif "campus response availability" in low or ("availability" in low and "a/b" in low):
            bert[i] = d
        # Shopping-period form: every EMT grid is explicitly labelled with a
        # weekday/weekend qualifier, including the Sunday weekday-night grids.
        elif any(label in low for label in (
            "(weekdays)", "(weekday nights)", "(weekend nights)", "(weekend days)",
        )):
            emt_week[i] = d
        # Its Campus Response grids have the same generic title but appear in
        # the BERT section and contain A/B/C/D response values.
        elif idx_bert_first >= 0 and i > idx_bert_first:
            bert[i] = d

    # The EMT and BERT sections each have their own First/Last Name and
    # difficulties question; BERT's are the second occurrence of each.
    idx_emt_diff = find_contains(COL_DIFFICULTIES)
    return {
        "emt_day": emt_day,
        "emt_night": emt_night,
        "emt_weekend": emt_weekend,
        "emt_week": emt_week,
        "bert": bert,
        "wellness": wellness,
        "idx_role": find_contains(COL_ROLE),
        "idx_email": find(COL_EMAIL) if find(COL_EMAIL) >= 0 else find(COL_EMAIL_FALLBACK),
        "idx_ts": max(find_contains(COL_TIMESTAMP), 0),
        "idx_driver": find_contains(COL_DRIVER),
        "idx_wellness_working": find(COL_WELLNESS_WORKING),
        "idx_emt_first": _find_nth_header(headers, "First Name", 0),
        "idx_emt_last": _find_nth_header(headers, "Last Name", 0),
        "idx_emt_diff": idx_emt_diff,
        "idx_class_conflicts": find_contains(COL_CLASS_CONFLICTS),
        "idx_bert_first": idx_bert_first,
        "idx_bert_last": _find_nth_header(headers, "Last Name", 1),
        "idx_bert_diff": find_contains(COL_DIFFICULTIES, after=idx_emt_diff),
    }


# ── Freeform blackout parsing ────────────────────────────────────────────────

def parse_blackouts(raw: str, year: int) -> tuple[set, set]:
    """
    Parse the freeform "difficulties" answer into (slots, whole_days).
    Understands "5/3", "5/3-5/6", and shift/block tokens next to dates,
    e.g. "5/3 NIGHT; 5/6 AM" or "5/4 A B". Entries split on ';' or newlines.
    """
    slots: set = set()
    days: set = set()
    if not raw or raw.strip(" .\t\r\n").casefold() in EMPTY_RESPONSES:
        return slots, days

    for entry in re.split(r"[;\n]+", raw):
        entry = entry.strip()
        if not entry:
            continue
        shifts = [t.upper() for t in re.findall(r"\b(AM|PM|NIGHT|DAY|[ABCD])\b", entry, re.IGNORECASE)]
        dates: list[date] = []
        range_m = re.search(r"(\d{1,2})/(\d{1,2})\s*[-–]\s*(\d{1,2})/(\d{1,2})", entry)
        if range_m:
            m1, d1, m2, d2 = map(int, range_m.groups())
            try:
                cur, end = date(year, m1, d1), date(year, m2, d2)
            except ValueError:
                continue
            while cur <= end:
                dates.append(cur)
                cur += timedelta(days=1)
        else:
            for m, d in re.findall(r"(\d{1,2})/(\d{1,2})", entry):
                try:
                    dates.append(date(year, int(m), int(d)))
                except ValueError:
                    continue
        for dt in dates:
            if shifts:
                slots.update((dt, s) for s in shifts)
            else:
                days.add(dt)
    return slots, days


# ── Class conflict parsing ───────────────────────────────────────────────────

_WEEKDAY_NUMBERS = {"MON": 0, "TUE": 1, "WED": 2, "THU": 3,
                    "FRI": 4, "SAT": 5, "SUN": 6}
_CLASS_TIME = r"\d{1,2}:\d{2}(?:\s*[AP]M)?"
_CLASS_WEEKLY = re.compile(
    rf"^WEEKLY\s+(MON|TUE|WED|THU|FRI|SAT|SUN)\s+({_CLASS_TIME})\s*[-–]\s*({_CLASS_TIME})$",
    re.IGNORECASE,
)
_CLASS_DATED = re.compile(
    rf"^(\d{{4}}-\d{{2}}-\d{{2}})\s+({_CLASS_TIME})\s*[-–]\s*({_CLASS_TIME})$",
    re.IGNORECASE,
)


def _minutes_since_midnight(value: str) -> int:
    m = re.fullmatch(r"(\d{1,2}):(\d{2})(?:\s*([AP]M))?", value, re.IGNORECASE)
    if not m:
        raise ValueError(f"Invalid class-conflict time {value!r}")
    hour, minute = int(m.group(1)), int(m.group(2))
    suffix = m.group(3)
    if minute > 59 or (suffix and not 1 <= hour <= 12) or (not suffix and hour > 23):
        raise ValueError(f"Invalid class-conflict time {value!r}")
    if suffix:
        hour = hour % 12 + (12 if suffix.upper() == "PM" else 0)
    return hour * 60 + minute


def parse_class_conflict_blocks(raw: str, block_start: date, block_end: date) -> tuple[set, set]:
    """Return (hard conflicts, soft conflicts) for Campus Response blocks.

    Accepted lines are ``WEEKLY TUE 10:30-11:50`` and
    ``2026-10-27 13:00-14:30``. At least 60 minutes of overlap makes
    a block unavailable; shorter positive overlaps are scheduling preferences.
    Ambulance availability is unchanged.
    """
    hard_conflicts: set = set()
    soft_conflicts: set = set()
    if not raw or raw.strip(" .\t\r\n").casefold() in EMPTY_RESPONSES:
        return hard_conflicts, soft_conflicts

    sessions = []
    for entry in re.split(r"[;\n]+", raw):
        line = entry.strip()
        if line.strip(" .").casefold() in EMPTY_RESPONSES:
            continue
        weekly = _CLASS_WEEKLY.fullmatch(line)
        dated = _CLASS_DATED.fullmatch(line)
        if weekly:
            day_code, start_s, end_s = weekly.groups()
            weekday = _WEEKDAY_NUMBERS[day_code.upper()]
            dates = []
            current = block_start
            while current <= block_end:
                if current.weekday() == weekday:
                    dates.append(current)
                current += timedelta(days=1)
        elif dated:
            date_s, start_s, end_s = dated.groups()
            try:
                session_date = date.fromisoformat(date_s)
            except ValueError as exc:
                raise ValueError(f"Invalid class-conflict date {date_s!r}") from exc
            if not block_start <= session_date <= block_end:
                raise ValueError(
                    f"Date {date_s} is outside the saved block ({block_start} through {block_end}). "
                    "Correct or remove the date, or update the block dates if they are wrong."
                )
            dates = [session_date]
        else:
            raise ValueError(
                f"Could not parse class-conflict line {line!r}; use WEEKLY TUE 10:30-11:50 "
                "or YYYY-MM-DD 13:00-14:30"
            )

        if bool(re.search(r"[AP]M$", start_s, re.IGNORECASE)) != bool(re.search(r"[AP]M$", end_s, re.IGNORECASE)):
            raise ValueError(f"Specify AM/PM for both class-conflict times or use 24-hour time: {line!r}")
        start_min, end_min = _minutes_since_midnight(start_s), _minutes_since_midnight(end_s)
        if end_min <= start_min:
            raise ValueError(f"Class-conflict end time must be after start time: {line!r}")
        sessions.extend((session_date, start_min, end_min) for session_date in dates)

    for session_date, class_start, class_end in sessions:
        for index, block in enumerate(CAMPUS_BLOCKS):
            block_start_min = (7 + 3 * index) * 60
            block_end_min = block_start_min + 3 * 60
            overlap = min(class_end, block_end_min) - max(class_start, block_start_min)
            if overlap >= 60:
                hard_conflicts.add((session_date, block))
            elif overlap > 0:
                soft_conflicts.add((session_date, block))
    soft_conflicts.difference_update(hard_conflicts)
    return hard_conflicts, soft_conflicts


def parse_class_conflicts(raw: str, block_start: date, block_end: date) -> set:
    """Return CR blocks with at least one hour of class overlap."""
    return parse_class_conflict_blocks(raw, block_start, block_end)[0]


# ── Row expansion ────────────────────────────────────────────────────────────

def _expand_emt_row(row: list[str], maps: dict) -> set:
    available: set = set()
    for idx, d in maps["emt_day"].items():
        available.update((d, s) for s in _shift_tokens(_safe(row, idx)) if s in ("AM", "PM"))
    for idx, d in maps["emt_night"].items():
        if "NIGHT" in _shift_tokens(_safe(row, idx)):
            available.add((d, "NIGHT"))
    for idx, d in maps["emt_weekend"].items():
        if "DAY" in _shift_tokens(_safe(row, idx)):
            available.add((d, "DAY"))
    for idx, d in maps["emt_week"].items():
        valid = ("DAY", "NIGHT") if is_weekend(d) else ("AM", "PM", "NIGHT")
        available.update((d, s) for s in _shift_tokens(_safe(row, idx)) if s in valid)
    return available


def _apply_blackouts(available: set, blackout_slots: set, blackout_dates: set,
                     block_start: date, block_end: date) -> None:
    for bd in blackout_dates:
        if block_start <= bd <= block_end:
            for s in shift_types_for(bd):
                available.discard((bd, s))
    for key in blackout_slots:
        available.discard(key)


def infer_campus_availability(v: Volunteer) -> set:
    """EMTs' campus availability: AM availability -> blocks A,B; PM -> C,D."""
    result = set()
    for (d, s) in v.available:
        if is_weekend(d):
            continue
        if s == "AM":
            result.update({(d, "A"), (d, "B")})
        elif s == "PM":
            result.update({(d, "C"), (d, "D")})
    for bd in v.blackout_dates:
        for b in CAMPUS_BLOCKS:
            result.discard((bd, b))
    for (d, s) in v.blackout_slots:
        if s == "AM" or s == "DAY":
            result -= {(d, "A"), (d, "B")}
        if s == "PM" or s == "DAY":
            result -= {(d, "C"), (d, "D")}
        if s in CAMPUS_BLOCKS:
            result.discard((d, s))
    return result


def _wellness_availability(row: list[str], maps: dict) -> set:
    """Return weekday Wellness Wagon AM/PM availability for opted-in members."""
    if _safe(row, maps["idx_wellness_working"]).lower() != "yes":
        return set()
    available = set()
    for idx, d in maps["wellness"].items():
        for shift in _shift_tokens(_safe(row, idx)):
            available.add((d, f"W{shift}"))
    return available


# ── Entry point ──────────────────────────────────────────────────────────────

def read_response_rows(path, *, data=None) -> list[list[str]]:
    """Read the CSV inside a Forms export from disk or from the local editor."""
    path = Path(path)
    if path.suffix.lower() not in RESPONSE_EXTENSIONS:
        raise ValueError(f"{path.name} is not a CSV or ZIP. Download the form responses as CSV.")
    try:
        source = path.read_bytes() if data is None else data
        if path.suffix.lower() == ".zip":
            with zipfile.ZipFile(io.BytesIO(source)) as archive:
                files = [entry for entry in archive.infolist() if not entry.is_dir()
                         and not entry.filename.startswith("__MACOSX/")
                         and entry.filename.lower().endswith(".csv")]
                if len(files) != 1:
                    raise ValueError("Response ZIP must contain exactly one CSV. Select the Google Forms response download.")
                if files[0].file_size > 25_000_000:
                    raise ValueError("The CSV inside this ZIP exceeds 25 MB. Select the individual form export.")
                source = archive.read(files[0])
        elif source.startswith(b"PK\x03\x04"):
            raise ValueError(f"{path.name} contains a ZIP archive. Select the original .zip or extract its CSV.")
        if b"\x00" in source:
            raise ValueError(f"{path.name} is not a text CSV. Download the form responses as CSV.")
        rows = list(csv.reader(io.StringIO(source.decode("utf-8-sig"), newline=""), strict=True))
    except FileNotFoundError as exc:
        raise ValueError(f"Response file not found: {path}. Select the actual downloaded .csv or .zip in the editor.") from exc
    except PermissionError as exc:
        raise ValueError(f"Cannot read {path}: {exc.strerror}. Use a folder Terminal can access or allow Downloads access in macOS Privacy & Security.") from exc
    except (UnicodeError, csv.Error, zipfile.BadZipFile, RuntimeError) as exc:
        raise ValueError(f"Cannot read {path.name} as a Google Forms CSV or ZIP: {exc}. Download the responses again.") from exc
    if not rows or not any(rows[0]):
        raise ValueError(f"{path.name} is empty. Download the completed form responses.")
    return rows


def load_all_responses(
    csv_path: str,
    block_start: date,
    block_end: date,
    driver_status_overrides: Optional[dict[str, str]] = None,
    require_driver_status: bool = False,
    *,
    active_ambulance_dates: set[date] | None = None,
) -> tuple[list[Volunteer], list[BertMember]]:
    headers, *data_rows = read_response_rows(csv_path)
    maps = _build_column_maps(headers, block_start, block_end)
    setup_errors = []
    if maps["idx_email"] < 0 or maps["idx_role"] < 0 or COL_TIMESTAMP not in {h.strip() for h in headers}:
        setup_errors.append("Expected Google Forms response columns: Timestamp, Email Address (or Username), and the ambulance EMT/BERT role question.")
    if require_driver_status and maps["idx_driver"] < 0:
        setup_errors.append("Driver-dependent policy requires a Driver Status column in the response CSV.")
    if not any(maps[k] for k in ("emt_day", "emt_night", "emt_weekend", "emt_week", "bert")):
        setup_errors.append(f"No scheduling columns match the saved block ({block_start} through {block_end}). "
                            "Check the dates and select the response export for this block.")
    ambulance_dates = {d for field in ("emt_day", "emt_night", "emt_weekend", "emt_week") for d in maps[field].values()}
    missing_dates = sorted((active_ambulance_dates or set()) - ambulance_dates)
    if missing_dates and ambulance_dates:
        setup_errors.append(f"The response export has no ambulance columns for {', '.join(map(str, missing_dates))}. "
                            "Check the dates and the form download.")
    if setup_errors:
        raise ValueError(f"{Path(csv_path).name}: " + "\n".join(setup_errors))
    overrides = {
        email.strip().casefold(): {"EVDT": "EVDT", "AUTH": "Auth", "EMT": "EMT"}.get(str(status).upper())
        for email, status in (driver_status_overrides or {}).items()
    }
    if any(status is None for status in overrides.values()):
        raise ValueError("Driver overrides must be EVDT, Auth or EMT")

    errors = []
    latest = {}
    for number, row in enumerate(data_rows, 2):
        if not any(cell.strip() for cell in row):
            continue
        email = _safe(row, maps["idx_email"]).casefold()
        name = " ".join(filter(None, (
            _safe(row, maps["idx_emt_first"]) or _safe(row, maps["idx_bert_first"]),
            _safe(row, maps["idx_emt_last"]) or _safe(row, maps["idx_bert_last"]),
        )))
        label = f"Response row {number} ({name or email or 'unknown member'})"
        if not re.fullmatch(r"[^@\s]+@[^@\s]+", email):
            errors.append(f"{label} | Email Address = {email!r}. Enter the member's complete email address.")
        ts_raw = _safe(row, maps["idx_ts"])
        ts = _parse_timestamp(ts_raw)
        if ts == datetime.min:
            errors.append(f"{label} | Timestamp = {ts_raw!r}. Use the original form timestamp, such as 12/5/2026 14:30:00.")
        if email not in latest or ts >= latest[email][0]:
            latest[email or number] = (ts, row, label)

    volunteers, bert_members = [], []
    for email, (_, row, label) in latest.items():
        role = _safe(row, maps["idx_role"])
        bert = _is_bert_role(role)
        if not bert and not _is_emt_role(role):
            errors.append(f"{label} | Role = {role!r}. Select Ambulance EMT or BERT member as shown on the form.")
        availability_groups = ("bert",) if bert else ("emt_day", "emt_night", "emt_weekend", "emt_week")
        for group in (*availability_groups, "wellness"):
            for index, day in maps[group].items():
                value = _safe(row, index)
                if value.strip(" .").casefold() in EMPTY_RESPONSES | {"not available", "no"}:
                    continue
                options = {
                    "bert": CAMPUS_BLOCKS, "wellness": ("AM", "PM"), "emt_day": ("AM", "PM"),
                    "emt_night": ("NIGHT",), "emt_weekend": ("DAY",), "emt_week": shift_types_for(day),
                }[group]
                selected = _block_tokens(value) if group == "bert" else _shift_tokens(value)
                if not selected or set(selected) - set(options):
                    errors.append(f"{label} | {headers[index]} = {value!r}. Use {', '.join(options)} or leave it blank.")
        prefix = "bert" if bert else "emt"
        first, last = (_safe(row, maps[f"idx_{prefix}_{part}"]) for part in ("first", "last"))
        for field, value in (("First Name", first), ("Last Name", last)):
            if not value:
                errors.append(f"{label} | {field} = {value!r}. Enter the name in the member's role section.")
        blackout_slots, blackout_dates = parse_blackouts(_safe(row, maps[f"idx_{prefix}_diff"]), block_start.year)
        wellness = _wellness_availability(row, maps)
        if bert:
            campus = {(d, b) for idx, d in maps["bert"].items() for b in _block_tokens(_safe(row, idx))}
            campus = {key for key in campus - blackout_slots if key[0] not in blackout_dates}
            bert_members.append(BertMember(first, last, str(email), campus_available=campus,
                                           wellness_available=wellness, blackout_slots=blackout_slots,
                                           blackout_dates=blackout_dates))
            continue

        certification = overrides.get(email)
        if certification is None:
            driver_value = _safe(row, maps["idx_driver"])
            try:
                certification = normalise_driver(driver_value, strict=require_driver_status)
            except ValueError as exc:
                errors.append(f"{label} | Driver Status = {driver_value!r}. {exc}")
                certification = "EMT"
        available = _expand_emt_row(row, maps)
        _apply_blackouts(available, blackout_slots, blackout_dates, block_start, block_end)
        person = Volunteer(first, last, str(email), certification, available=available,
                           blackout_slots=blackout_slots, blackout_dates=blackout_dates,
                           wellness_available=wellness)
        person.campus_available = infer_campus_availability(person)
        for entry in re.split(r"[;\n]+", _safe(row, maps["idx_class_conflicts"])):
            try:
                hard, soft = parse_class_conflict_blocks(entry, block_start, block_end)
            except ValueError as exc:
                reason = str(exc).split("; use WEEKLY", 1)[0].rstrip(".")
                errors.append(f"{label} | Class/lab/conference conflicts = {entry.strip()!r}. {reason}. {CLASS_FORMATS}")
                continue
            person.campus_available.difference_update(hard)
            person.campus_soft_conflicts.update(soft)
        person.campus_soft_conflicts.intersection_update(person.campus_available)
        volunteers.append(person)

    if errors:
        raise ValueError(f"{len(errors)} issues in {Path(csv_path).name}:\n" + "\n".join(errors))
    if not volunteers and not bert_members:
        raise ValueError(f"{Path(csv_path).name} has no form responses. Download the completed form responses.")
    return volunteers, bert_members
