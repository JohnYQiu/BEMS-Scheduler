"""Load optional, email-keyed roster fields for declarative scheduling rules."""

from __future__ import annotations

import csv
import re
from pathlib import Path
from unicodedata import normalize


SUPPORTED_FIELDS = {
    "accessstatus", "classyear", "driverstatus", "driverrank", "primarystatus",
    "rolestatus", "role", "scheduleradmin",
}


def _key(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", value.lower())


def _rows(path: str | Path):
    with Path(path).open(newline="", encoding="utf-8-sig") as file:
        reader = csv.DictReader(file)
        if not reader.fieldnames:
            raise ValueError("Roster CSV must have a header row")
        headers = {name: _key(name) for name in reader.fieldnames if name}
        email_header = next((name for name, key in headers.items()
                             if key in {"brownemail", "email", "emailaddress"}), None)
        if email_header is None:
            raise ValueError("Roster CSV must include a BrownEmail or Email column")
        fields = [name for name, key in headers.items()
                  if key in SUPPORTED_FIELDS]
        name_header = next((name for name, key in headers.items() if key == "fullname"), None)
        return email_header, name_header, fields, list(reader)


def load_attribute_catalog(path: str | Path) -> dict[str, list[str]]:
    """Return supported roster fields and their nonblank values for editor choices."""
    _, _, fields, rows = _rows(path)
    return {
        name: sorted({str(row.get(name, "")).strip() for row in rows
                      if str(row.get(name, "")).strip()}, key=str.casefold)
        for name in fields
    }


def apply_member_attributes(path: str | Path, people) -> list[str]:
    """Attach roster fields to scheduler members by email; warn on unmatched rows."""
    email_header, name_header, fields, rows = _rows(path)
    by_email = {}
    by_name = {}
    for row in rows:
        email = str(row.get(email_header, "")).strip().casefold()
        if not email:
            continue
        if email in by_email:
            raise ValueError(f"Duplicate email in roster CSV: {email}")
        roster_name = " ".join(normalize("NFC", row.get(name_header, "") or "").split())
        by_email[email] = (roster_name, {name: str(row.get(name) or "").strip() for name in fields})
        if roster_name:
            by_name.setdefault(roster_name.casefold(), []).append(email)
    warnings = []
    for person in people:
        matches = by_email.get(person.email)
        if matches is None:
            possible = by_name.get(person.full_name.casefold(), [])
            detail = f" Possible roster email(s) to confirm: {', '.join(possible)}." if possible else ""
            warnings.append(f"{person.full_name} ({person.email}) has no matching roster email.{detail}")
            continue
        name, attributes = matches
        if name and name != person.full_name:
            warnings.append(f"{person.full_name} ({person.email}) exports as {name}, using the roster Full Name.")
        person.roster_name = name
        person.attributes.update(attributes)
    return warnings
