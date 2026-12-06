import contextlib
import csv
import io
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

from editor import check_response_draft, import_response_file
from main import run
from member_attributes import apply_member_attributes
from models import HourCaps, Volunteer
from policy import DEFAULT_OBJECTIVE_ORDER, validate_objective_order
from solver import solve_schedule
from test_input import D, HEADERS


def responses(*conflicts):
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(HEADERS)
    for i, conflict in enumerate(conflicts):
        writer.writerow(["9/18/2026 10:00:00", f"example{i}@example.com",
                         "Ambulance EMT", f"Person{i}", "Example", "EVDT - Rescue 1/Utility 1",
                         "AM;PM", "", "", "", "", conflict])
    return output.getvalue().encode()


class ReleaseWorkflowTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.config = self.root / "config.json"
        self.output = self.root / "outputs"
        self.config.write_text(json.dumps({
            "block_start": str(D), "block_end": str(D), "form_csv": "responses.csv",
            "shift_providers": {f"{D}:DAY": "ALS", f"{D}:NIGHT": "BLS"},
            "hours": {"ambulance_emt": 6, "campus_emt": 3},
            "solver_workers": 1, "solver_time_limit_s": 4,
        }))
        (self.root / "responses.csv").write_bytes(responses("None."))

    def test_picker_validates_export_type_and_keeps_local_copy(self):
        with self.assertRaisesRegex(ValueError, "response columns"):
            import_response_file(self.config, "roster.csv", b"Name,Email\n")
        with self.assertRaisesRegex(ValueError, "CSV or ZIP"):
            import_response_file(self.config, "responses.xlsx", b"wrong")
        with self.assertRaisesRegex(ValueError, "original .zip"):
            import_response_file(self.config, "responses.csv", b"PK\x03\x04data")
        filename = import_response_file(self.config, "Block Form.csv", responses("N/A"))
        self.assertTrue(filename.startswith("inputs/"))
        self.assertEqual((self.root / filename).read_bytes(), responses("N/A"))

    def test_check_response_draft_requires_no_saved_provider_config(self):
        self.config.write_text("{}")
        draft = {"form_csv": "responses.csv", "block_start": str(D), "block_end": str(D)}
        self.assertEqual(check_response_draft(self.config, draft), 1)
        draft["block_end"] = "2026-09-20"
        with self.assertRaisesRegex(ValueError, "Invalid block dates"):
            check_response_draft(self.config, draft)

    def test_roster_name_uses_email_and_flags_unconfirmed_matches(self):
        roster = self.root / "roster.csv"
        roster.write_text(
            "BrownEmail,Full Name,PrimaryStatus\nexample@example.com,Canonical Example,Primary\n"
            "other@example.com,Similar Example,Primary\n"
        )
        member = Volunteer("Alternate", "Example", " EXAMPLE@example.com ")
        unmatched = Volunteer("Similar", "Example", "different@example.com")
        warnings = apply_member_attributes(roster, [member, unmatched])
        self.assertEqual(member.full_name, "Canonical Example")
        self.assertEqual(member.attributes["PrimaryStatus"], "Primary")
        self.assertEqual(unmatched.email, "different@example.com")
        self.assertIn("Possible roster email(s) to confirm: other@example.com", warnings[1])

    def test_preflight_reports_all_bad_conflicts_without_solving(self):
        source = self.root / "responses.csv"
        source.write_bytes(responses("None.; malformed; 2026-10-14 13:00-14:00", "N/A; WEEKLY TUE 55:00-57:00"))
        with patch("main.solve_schedule") as solve, self.assertRaises(ValueError) as error:
            run(self.config, preflight_only=True)
        solve.assert_not_called()
        self.assertFalse(self.output.exists())
        for phrase in ("3 issues", "Response row 2", "Response row 3", "malformed",
                       "outside the saved block", "55:00", "WEEKLY TUE"):
            self.assertIn(phrase, str(error.exception))

    def test_valid_review_regenerates_all_views_invalid_review_preserves_outputs(self):
        with contextlib.redirect_stdout(io.StringIO()):
            run(self.config)
        output_workbook = self.output / "schedule.xlsx"
        output_csv = self.output / "master_schedule.csv"
        original = output_csv.read_bytes()
        review = self.root / "review.xlsx"
        workbook = load_workbook(output_workbook)
        seats = workbook["Assignments"]
        assigned, vacant = None, None
        for cells in seats.iter_rows(min_row=3):
            service, _, shift, label, requires, email, _, _ = (cell.value for cell in cells)
            if service == "Campus Response":
                cells[5].value = None
            if service == "Ambulance" and label == "C1":
                if email:
                    assigned = cells
                elif requires == "EVDT" and shift in ("AM", "PM"):
                    vacant = cells
        self.assertIsNotNone(assigned)
        self.assertIsNotNone(vacant)
        vacant[5].value = assigned[5].value
        workbook.save(review)
        with self.assertRaisesRegex(RuntimeError, "validation"):
            run(self.config, reviewed_path=review)
        self.assertEqual(output_csv.read_bytes(), original)

        assigned[5].value = None
        workbook.save(review)
        workbook.close()
        with contextlib.redirect_stdout(io.StringIO()):
            run(self.config, reviewed_path=review)
        with output_csv.open(newline="") as file:
            master = list(csv.DictReader(file))
        current = load_workbook(output_workbook, read_only=True)
        ledger = list(current["Assignments"].iter_rows(min_row=3, values_only=True))
        self.assertEqual(len(master), len(ledger))
        for row, (service, _, shift, seat, requirement, _, name, _) in zip(master, ledger, strict=True):
            self.assertEqual(row["Seat"], "Driver" if seat == "C1" else seat)
            self.assertEqual(row["Shift"], shift)
            self.assertEqual(row["Requires"], requirement)
            self.assertEqual(row["Assigned/Name"], name or "")
            if service == "Campus Response":
                self.assertIn(seat, {"D1", "D2"})
                self.assertTrue(row["ShiftID"].endswith(seat))
        for shift in ("AM", "PM", "NIGHT"):
            self.assertEqual(sum(row["Shift"] == shift for row in master), 3 if shift == "NIGHT" else 2)
        amb_assigned = [row for row in master if row["Assigned/Name"]]
        self.assertEqual(len(amb_assigned), 1)
        self.assertEqual(amb_assigned[0]["Shift"], vacant[2].value)
        self.assertEqual(current["Hour Summary"]["E2"].value, 6)
        self.assertTrue(any(value and "OPEN" in str(value) for row in current["Schedule"].values for value in row))
        current.close()

    def test_existing_priority_order_migrates_and_prefers_completing_target(self):
        legacy = tuple(x for x in DEFAULT_OBJECTIVE_ORDER if x != "ambulance_targets")
        self.assertEqual(validate_objective_order(legacy), DEFAULT_OBJECTIVE_ORDER)
        am, pm = (D, "AM"), (D, "PM")
        together = Volunteer("Together", "Person", "both@example.com", available={am, pm})
        alternative = Volunteer("Split", "Person", "other@example.com", available={pm})
        schedule = solve_schedule([together, alternative], {am: "ALS", pm: "ALS"}, [],
                                  HourCaps(12, 0, 0), time_limit_s=3, workers=1)
        self.assertEqual(together.assigned_hours, 12)
        self.assertEqual(alternative.assigned_hours, 0)
        self.assertEqual(next(stage.value for stage in schedule.stages if "target" in stage.name), 1)


if __name__ == "__main__":
    unittest.main()
