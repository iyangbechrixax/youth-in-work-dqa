"""Validate three Youth in Work registers and export an Excel review workbook."""

import argparse
import csv
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


SCHEMAS = {
    "yof": ("ip", "sip", "farmer_id", "full_name", "ta_number", "agent_name"),
    "transition": ("ip", "sip", "farmer_id", "full_name", "ta_number", "agent_name"),
    "worker": (
        "ip", "sip", "worker_id", "worker_name", "farmer_id",
        "linked_farmer", "linked_ta_number", "linked_agent_name",
    ),
}
IDS = {"yof": "farmer_id", "transition": "farmer_id", "worker": "worker_id"}
NO_TRANSITION = "No transition record found"
NO_WORKER = "No linked worker upload found"


def normalize(value):
    return " ".join(value.casefold().split())


def key(row, id_field):
    return tuple(normalize(row[field]) for field in ("ip", "sip", id_field))


def load(path, fields):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream)
        if set(reader.fieldnames or ()) != set(fields) or len(reader.fieldnames) != len(fields):
            raise ValueError(f"{path.name} must contain these columns: {', '.join(fields)}")
        rows = []
        for record_number, row in enumerate(reader, 2):
            if None in row or any(value is None for value in row.values()):
                raise ValueError(f"{path.name}, record {record_number}: incorrect field count")
            rows.append({**{field: row[field].strip() for field in fields}, "record": record_number})
        return rows


def review(registers):
    farmer_index = defaultdict(list)
    for row in registers["yof"]:
        farmer_key = key(row, "farmer_id")
        if all(farmer_key):
            farmer_index[farmer_key].append(row)

    linked_keys = {
        name: {key(row, "farmer_id") for row in registers[name]}
        for name in ("transition", "worker")
    }
    findings = {}
    for name, rows in registers.items():
        counts = Counter(key(row, IDS[name]) for row in rows)
        for row in rows:
            issues = []
            missing = [field for field in SCHEMAS[name] if not row[field]]
            if missing:
                issues.append(("Missing mandatory values", ", ".join(missing)))
            identity = key(row, IDS[name])
            farmer_key = key(row, "farmer_id")
            if all(identity) and counts[identity] > 1:
                issues.append(("Duplicate ID within partner and SIP", row[IDS[name]]))
            if all(farmer_key):
                matches = farmer_index.get(farmer_key, [])
                if name == "yof":
                    names = {normalize(match["full_name"]) for match in matches if match["full_name"]}
                    if len(names) > 1:
                        issues.append(("Conflicting YOF names", "Multiple names on this farmer ID"))
                    if farmer_key not in linked_keys["transition"]:
                        issues.append((NO_TRANSITION, "Check the transition register"))
                    if farmer_key not in linked_keys["worker"]:
                        issues.append((NO_WORKER, "Check the worker register"))
                elif not matches:
                    issues.append(("Farmer ID absent from YOF register", row["farmer_id"]))
                elif len(matches) > 1:
                    issues.append(("Ambiguous farmer link", "Multiple matching YOF rows"))
            findings[name, row["record"]] = issues
    return findings


def add_sheet(book, name, headers, rows):
    sheet = book.create_sheet(name)
    sheet.append(headers)
    for row in rows:
        sheet.append(row)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.row_dimensions[1].height = 22
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="143844")
        cell.font = Font(name="Calibri", bold=True, color="FFFFFF")
        cell.alignment = Alignment(vertical="center")
    for column in sheet.columns:
        for cell in column[1:]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
        width = max(len(str(cell.value or "")) for cell in column)
        sheet.column_dimensions[get_column_letter(column[0].column)].width = min(56, width + 4)


def summary_rows(registers, findings):
    for name, rows in registers.items():
        groups = defaultdict(list)
        for row in rows:
            ip, sip, _ = key(row, IDS[name])
            groups[ip, sip].append(row)
        for (ip, sip), group in sorted(groups.items()):
            first = group[0]
            unique = {key(row, IDS[name]) for row in group if all(key(row, IDS[name]))}
            passing = sum(not findings[name, row["record"]] for row in group)
            yield (
                first["ip"] if ip else "(Missing)", first["sip"] if sip else "(Missing)",
                name.upper(), len(group), len(unique), passing, len(group) - passing,
            )


def export(registers, findings, destination):
    book = Workbook()
    book.remove(book.active)
    add_sheet(book, "Summary", (
        "IP", "SIP", "Register", "Total rows", "Unique scoped IDs",
        "Rows passing checks", "Rows needing review",
    ), summary_rows(registers, findings))

    for name, fields in SCHEMAS.items():
        add_sheet(book, f"{name.upper()} exceptions", ("Source record", *fields, "Issue", "Detail"), (
            (row["record"], *(row[field] for field in fields), issue, detail)
            for row in registers[name]
            for issue, detail in findings[name, row["record"]]
        ))

    fields = SCHEMAS["yof"]
    for tab, wanted_issue in (
        ("YOF without transition", NO_TRANSITION),
        ("YOF without workers", NO_WORKER),
    ):
        seen = set()
        rows = []
        for row in registers["yof"]:
            farmer_key = key(row, "farmer_id")
            if farmer_key not in seen and any(
                issue == wanted_issue for issue, _ in findings["yof", row["record"]]
            ):
                rows.append((row["record"], *(row[field] for field in fields)))
                seen.add(farmer_key)
        add_sheet(book, tab, ("Source record", *fields), rows)

    destination.parent.mkdir(parents=True, exist_ok=True)
    book.save(destination)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input-dir", type=Path, default=Path("sample"))
    parser.add_argument("--output", type=Path, default=Path("output/Youth_in_Work_DQA_Demo.xlsx"))
    args = parser.parse_args()
    try:
        registers = {name: load(args.input_dir / f"{name}.csv", fields) for name, fields in SCHEMAS.items()}
        export(registers, review(registers), args.output)
    except (OSError, ValueError) as error:
        parser.exit(2, f"{error}\n")
    print(f"Wrote {args.output}")


if __name__ == "__main__":
    main()
