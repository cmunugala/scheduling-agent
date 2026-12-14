"""Grade a scheduling fixture against its business rules and task requirements."""

import argparse
from collections import Counter, defaultdict
from datetime import date, datetime, time, timedelta
import json
from pathlib import Path
import sys
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException


SHIFT_COLUMNS = {
    "Date": "date",
    "Employee": "employee",
    "Role": "role",
    "Shift Start": "start",
    "Shift End": "end",
    "Unpaid Break (min)": "unpaid_break",
}
BOOKING_COLUMNS = {
    "Appointment ID": "id",
    "Client ID": "client",
    "Assigned Staff": "staff",
    "Location": "location",
    "Start": "start",
    "End": "end",
}


def cell_records(sheet, columns, optional=None):
    rows = sheet.values
    header = next(rows, ())
    positions = {}
    for label, field in columns.items():
        if header.count(label) > 1 or (label != optional and label not in header):
            raise ValueError(f"{sheet.title} needs one {label!r} column")
        if label in header:
            positions[field] = header.index(label)
    for row_number, row in enumerate(rows, start=2):
        if any(value is not None for value in row):
            yield row_number, {field: row[index] for field, index in positions.items()}


def minute_precision(value, kind):
    if not isinstance(value, kind) or value.second or value.microsecond:
        raise ValueError(f"expected an Excel {kind.__name__} at minute precision")
    return value.isoformat(timespec="minutes")


def text_cell(value):
    if not isinstance(value, str) or not value.strip():
        raise ValueError("expected nonempty text")
    return value.strip()


def read_shifts(sheet):
    columns = {**SHIFT_COLUMNS, "Location": "location"}
    shifts = []
    for row_number, row in cell_records(sheet, columns, optional="Location"):
        try:
            day = row["date"]
            if isinstance(day, datetime):
                if day.time() != time():
                    raise ValueError("expected a date without a time")
                day = day.date()
            if not isinstance(day, date):
                raise ValueError("expected an Excel date")
            unpaid = row["unpaid_break"]
            if type(unpaid) is not int or unpaid < 0:
                raise ValueError("expected whole, nonnegative unpaid minutes")
            shifts.append({
                "date": day.isoformat(),
                "employee": text_cell(row["employee"]),
                "role": text_cell(row["role"]),
                "start": minute_precision(row["start"], time),
                "end": minute_precision(row["end"], time),
                "unpaid_break": unpaid,
                "location": text_cell(row["location"]) if row.get("location") is not None else "",
            })
        except ValueError as error:
            raise ValueError(f"Schedule row {row_number}: {error}") from error
    return shifts


def read_bookings(sheet):
    bookings = []
    for row_number, row in cell_records(sheet, BOOKING_COLUMNS):
        try:
            bookings.append({
                **{field: text_cell(row[field]) for field in ("id", "client", "staff", "location")},
                "start": minute_precision(row["start"], datetime),
                "end": minute_precision(row["end"], datetime),
            })
        except ValueError as error:
            raise ValueError(f"Appointments row {row_number}: {error}") from error
    return bookings


def read_output(path):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if "Schedule" not in workbook:
            raise ValueError("missing Schedule sheet")
        bookings = read_bookings(workbook["Appointments"]) if "Appointments" in workbook else []
        return {"shifts": read_shifts(workbook["Schedule"]), "bookings": bookings}
    finally:
        workbook.close()


def shift_span(shift):
    day = shift["date"]
    start = datetime.fromisoformat(f"{day}T{shift['start']}")
    end = datetime.fromisoformat(f"{day}T{shift['end']}")
    return start, end


def booking_span(booking):
    return datetime.fromisoformat(booking["start"]), datetime.fromisoformat(booking["end"])


def minutes_between(start, end):
    return int((end - start).total_seconds() // 60)


def paid_minutes(shift):
    return minutes_between(*shift_span(shift)) - shift["unpaid_break"]


def row_counts(rows):
    return Counter(tuple(sorted(row.items())) for row in rows)


def overlap_issues(intervals, label):
    issues = []
    for name, spans in sorted(intervals.items()):
        latest_end = datetime.min
        for start, end in sorted(spans):
            if start < latest_end:
                issues.append(f"Overlapping {label} for {name} at {start.isoformat(timespec='minutes')}")
            latest_end = max(latest_end, end)
    return issues


def audit_shifts(shifts, memory, case):
    issues = []
    by_employee = defaultdict(list)
    paid_by_day = defaultdict(Counter)
    unavailable = defaultdict(list)
    for block in case.get("unavailable", []):
        unavailable[block["employee"]].append(booking_span(block))

    for shift in shifts:
        employee, day, role = shift["employee"], shift["date"], shift["role"]
        start, end = shift_span(shift)
        staff = memory["staff"].get(employee, {})
        label = f"{employee} on {day} at {shift['start']}"
        if not staff:
            issues.append(f"Unknown employee: {employee}")
        elif role not in staff["roles"]:
            issues.append(f"{label} is not qualified for {role}")
        if start >= end or paid_minutes(shift) <= 0:
            issues.append(f"Invalid shift duration or unpaid break for {label}")
            continue
        break_policy = memory["unpaid_break_policy"]
        duration = minutes_between(start, end)
        expected_break = break_policy["unpaid_minutes"] if duration > break_policy["threshold_minutes"] else 0
        if shift["unpaid_break"] != expected_break:
            issues.append(f"{label} requires {expected_break} unpaid minutes")
        windows = staff.get("availability", {}).get(day, [])
        if not any(window_start <= shift["start"] and shift["end"] <= window_end
                   for window_start, window_end in windows):
            issues.append(f"{label} is outside known availability")
        if any(start < block_end and block_start < end
               for block_start, block_end in unavailable[employee]):
            issues.append(f"{label} conflicts with the task's unavailability")
        if shift["location"] not in memory.get("shift_locations", [""]):
            issues.append(f"Unknown shift location for {label}: {shift['location']!r}")
        paid_by_day[employee][start.date()] += paid_minutes(shift)
        by_employee[employee].append((start, end))

    issues.extend(overlap_issues(by_employee, "shifts"))
    limit = memory["max_paid_minutes_7_days"]
    for employee, daily in sorted(paid_by_day.items()):
        for day in sorted(daily):
            total = sum(daily[day + timedelta(days=offset)] for offset in range(7))
            if total > limit:
                issues.append(f"{employee} has {total} paid minutes in the seven days from {day}; limit is {limit}")
                break
    return issues


def audit_coverage(shifts, rules):
    issues = []
    for rule in rules:
        for day in rule["dates"]:
            start, end = shift_span({**rule, "date": day})
            spans = []
            for shift in shifts:
                if shift["date"] != day or shift["role"] not in rule["roles"]:
                    continue
                if "location" in rule and shift["location"] != rule["location"]:
                    continue
                if paid_minutes(shift) > 0:
                    spans.append((shift["employee"], *shift_span(shift)))
            boundaries = {start}
            boundaries.update(point for _, left, right in spans for point in (left, right) if start < point < end)
            for point in sorted(boundaries):
                on_duty = {employee for employee, left, right in spans if left <= point < right}
                if len(on_duty) < rule["minimum"]:
                    issues.append(f"Coverage gap for {rule['label']} on {day} at {point.strftime('%H:%M')}")
                    break
    return issues


def audit_shift_scope(shifts, baseline, case):
    scope = case.get("shift_edit_scope", {})

    def protected(shift):
        return (
            shift["date"] not in scope.get("dates", [])
            or ("roles" in scope and shift["role"] not in scope["roles"])
            or ("locations" in scope and shift["location"] not in scope["locations"])
        )

    before = row_counts(filter(protected, baseline))
    after = row_counts(filter(protected, shifts))
    if before != after:
        return [f"Shift changes outside task scope: {sum((before - after).values())} removed, "
                f"{sum((after - before).values())} added"]
    return []


def audit_bookings(bookings, originals, shifts, memory, case):
    issues = []
    preferences = []
    before = {booking["id"]: booking for booking in originals}
    after = {booking["id"]: booking for booking in bookings}
    if len(after) != len(bookings):
        issues.append("Duplicate appointment IDs")
    missing, added = sorted(before.keys() - after.keys()), sorted(after.keys() - before.keys())
    if missing:
        issues.append(f"Missing appointments: {', '.join(missing)}")
    if added:
        issues.append(f"Unexpected appointments: {', '.join(added)}")

    by_resource = {key: defaultdict(list) for key in ("staff", "client", "location")}
    editable = case.get("booking_edit_ids", [])
    changes = case.get("booking_requirements", {})
    for booking in bookings:
        booking_id, employee = booking["id"], booking["staff"]
        original = before.get(booking_id)
        if original and original != booking:
            if booking_id not in editable:
                issues.append(f"Appointment {booking_id} changed outside task scope")
            if booking["client"] != original["client"]:
                issues.append(f"Appointment {booking_id} changed clients")
            if minutes_between(*booking_span(original)) != minutes_between(*booking_span(booking)):
                issues.append(f"Appointment {booking_id} changed duration")
        start, end = booking_span(booking)
        if start >= end:
            issues.append(f"Invalid time interval for appointment {booking_id}")
            continue
        for resource, intervals in by_resource.items():
            intervals[booking[resource]].append((start, end))

        policy = memory.get("booking_policies", {}).get(booking_id, {})
        client = memory.get("clients", {}).get(booking["client"], {})
        plan = client.get("insurance_plan")
        if plan and employee not in memory["insurance_plans"][plan]:
            issues.append(f"{employee} is outside the {plan} network for {booking_id}")
        if "eligible_staff" in policy and employee not in policy["eligible_staff"]:
            issues.append(f"{employee} is not qualified for appointment {booking_id}")
        if policy.get("eligible_locations") and booking["location"] not in policy["eligible_locations"]:
            issues.append(f"Invalid location for appointment {booking_id}: {booking['location']}")
        required_location = policy.get("match_shift_location", False)
        if not any(
            shift["employee"] == employee
            and (not required_location or shift["location"] == booking["location"])
            and shift_span(shift)[0] <= start
            and end <= shift_span(shift)[1]
            for shift in shifts
        ):
            issues.append(f"Appointment {booking_id} is outside {employee}'s shift")

        required = changes.get(booking_id, {})
        if start < datetime.fromisoformat(required.get("earliest_start", booking["start"])):
            issues.append(f"Appointment {booking_id} starts before the requested window")
        if end > datetime.fromisoformat(required.get("latest_end", booking["end"])):
            issues.append(f"Appointment {booking_id} ends after the requested window")
        if "location" in required and booking["location"] != required["location"]:
            issues.append(f"Appointment {booking_id} is not in the requested location")
        if "staff" in required and employee != required["staff"]:
            issues.append(f"Appointment {booking_id} is not with {required['staff']}")
        preferred = client.get("preferred_staff")
        if preferred and employee != preferred:
            preferences.append(f"Client {booking['client']} preferred {preferred} for {booking_id}")

    for resource, intervals in by_resource.items():
        issues.extend(overlap_issues(intervals, f"appointments sharing {resource}"))
    return issues, preferences


def missed_shift_preferences(shifts, preferences):
    missed = []
    for preference in preferences:
        employee, day = preference["employee"], preference["date"]
        for shift in shifts:
            if shift["employee"] != employee or shift["date"] != day:
                continue
            if preference.get("prefer_day_off"):
                missed.append(f"{employee} preferred {day} off")
            if "latest_end" in preference and shift["end"] > preference["latest_end"]:
                missed.append(f"{employee} preferred to finish by {preference['latest_end']} on {day}")
    return missed


def changes_summary(baseline, result):
    before = row_counts(baseline["shifts"])
    after = row_counts(result["shifts"])
    removed = before - after
    added = after - before
    paid_change = Counter()
    for counts, direction in ((removed, -1), (added, 1)):
        for record, quantity in counts.items():
            shift = dict(record)
            paid_change[shift["employee"]] += direction * quantity * paid_minutes(shift)
    prior_bookings = {row["id"]: row for row in baseline["bookings"]}
    new_bookings = {row["id"]: row for row in result["bookings"]}
    return {
        "shift_rows_replaced_added_or_removed": max(sum(removed.values()), sum(added.values())),
        "shift_rows_removed": [dict(row) for row in sorted(removed.elements())],
        "shift_rows_added": [dict(row) for row in sorted(added.elements())],
        "appointment_ids_changed": [
            key for key in sorted(prior_bookings.keys() | new_bookings.keys())
            if prior_bookings.get(key) != new_bookings.get(key)
        ],
        "paid_minutes_delta_by_employee": {key: value for key, value in sorted(paid_change.items()) if value},
    }


def grade(memory, case, baseline, result):
    booking_issues, missed_preferences = audit_bookings(
        result["bookings"], baseline["bookings"], result["shifts"], memory, case
    )
    issues = [
        *audit_shift_scope(result["shifts"], baseline["shifts"], case),
        *audit_shifts(result["shifts"], memory, case),
        *audit_coverage(result["shifts"], [*memory["coverage"], *case.get("extra_coverage", [])]),
        *booking_issues,
    ]
    return {
        "passed": not issues,
        "violations": issues,
        "missed_preferences": [
            *missed_shift_preferences(result["shifts"], memory.get("shift_preferences", [])),
            *missed_preferences,
        ],
        "changes": changes_summary(baseline, result),
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("business", type=Path, help="fixture directory containing memory.json and tasks.json")
    parser.add_argument("task", help="case ID from tasks.json")
    parser.add_argument("workbook", type=Path, help="standard Excel workbook returned for the case")
    args = parser.parse_args()
    try:
        memory = json.loads((args.business / "memory.json").read_text())
        manifest = json.loads((args.business / "tasks.json").read_text())
        case = next((task for task in manifest["tasks"] if task["id"] == args.task), None)
        if case is None:
            parser.error(f"unknown case {args.task!r}")
        report = grade(memory, case, manifest["baseline"], read_output(args.workbook))
    except (BadZipFile, InvalidFileException, OSError, ValueError) as error:
        print(json.dumps({"passed": False, "error": str(error)}, indent=2))
        return 2
    print(json.dumps({"task": args.task, **report}, indent=2))
    return 0 if report["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())
