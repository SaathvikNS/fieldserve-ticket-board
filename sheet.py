import argparse
import csv
import os
import tempfile
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

from api import FieldServeClient
from workflow import build_agent_indexes, evaluate_ticket, is_valid_url

WORKBOOK_PATH = Path("fieldserve.xlsx")

TICKET_HEADERS = [
    "Ticket ID",
    "Subject",
    "Status",
    "Engineer",
    "Manager",
    "Purchase Order",
    "Delivery Note",
    "Work Report",
    "Invoice",
    "Stage",
    "Action Owner",
    "Integrity Flags",
]

TICKET_SHEET = "Tickets"

BASELINE_SHEET = "_Baseline"

BASELINE_HEADERS = [
    "Ticket ID",
    "Subject",
    "Status",
    "Engineer ID",
    "Manager",
    "Purchase Order",
    "Delivery Note",
    "Work Report",
    "Invoice",
]


def atomic_save_workbook(workbook, path):
    """Save to a sibling temporary file, then atomically replace the target."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary_path = None

    try:
        with tempfile.NamedTemporaryFile(
            prefix=f".{path.stem}_",
            suffix=path.suffix,
            dir=path.parent,
            delete=False,
        ) as temporary_file:
            temporary_path = Path(temporary_file.name)

        workbook.save(temporary_path)
        os.replace(temporary_path, path)
    except Exception:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)
        raise


def create_workbook(path=WORKBOOK_PATH):
    workbook = Workbook()

    tickets = workbook.active
    tickets.title = TICKET_SHEET
    tickets.append(TICKET_HEADERS)

    summary = workbook.create_sheet("Summary")
    summary.append(["Action Owner", "Pending Tickets"])

    reference = workbook.create_sheet("Reference")
    reference.append(["Agent ID", "Agent Name", "Role", "Team", "Reports To"])

    baseline = workbook.create_sheet(BASELINE_SHEET)
    baseline.append(BASELINE_HEADERS)
    baseline.sheet_state = "hidden"

    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2"
        worksheet.sheet_view.showGridLines = False

        for cell in worksheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(
                fill_type="solid",
                fgColor="1F4E78",
            )
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
            )

        worksheet.row_dimensions[1].height = 25

    tickets_widths = {
        "A": 14,
        "B": 65,
        "C": 15,
        "D": 25,
        "E": 25,
        "F": 45,
        "G": 45,
        "H": 45,
        "I": 45,
        "J": 20,
        "K": 25,
    }

    for column, width in tickets_widths.items():
        tickets.column_dimensions[column].width = width

    summary.column_dimensions["A"].width = 30
    summary.column_dimensions["B"].width = 20

    for column, width in {
        "A": 14,
        "B": 25,
        "C": 20,
        "D": 25,
        "E": 25,
    }.items():
        reference.column_dimensions[column].width = width

    for column, width in {
        "A": 14,
        "B": 65,
        "C": 15,
        "D": 14,
        "E": 25,
        "F": 45,
        "G": 45,
        "H": 45,
        "I": 45,
    }.items():
        baseline.column_dimensions[column].width = width

    try:
        atomic_save_workbook(workbook, path)
    finally:
        workbook.close()
    return path


def populate_workbook(path=WORKBOOK_PATH):
    client = FieldServeClient()

    print("Fetching agents...")
    agents = client.get_agents()

    print("Fetching tickets...")
    tickets = client.get_all_tickets()

    indexes = build_agent_indexes(agents)

    workbook = Workbook()
    tickets_sheet = workbook.active
    tickets_sheet.title = TICKET_SHEET

    summary_sheet = workbook.create_sheet("Summary")
    reference_sheet = workbook.create_sheet("Reference")
    baseline_sheet = workbook.create_sheet(BASELINE_SHEET)

    tickets_sheet.append(TICKET_HEADERS)
    summary_sheet.append(["Action Owner", "Pending Tickets"])
    reference_sheet.append(["Agent ID", "Agent Name", "Role", "Team", "Reports To"])
    baseline_sheet.append(BASELINE_HEADERS)

    for agent in sorted(agents, key=lambda a: a["name"].casefold()):
        reference_sheet.append(
            [
                agent.get("id"),
                agent.get("name"),
                agent.get("role"),
                agent.get("team"),
                agent.get("reports_to"),
            ]
        )

    owner_counts = {}

    for ticket in tickets:
        evaluation = evaluate_ticket(ticket, indexes)
        engineer = indexes["by_id"].get(ticket.get("engineer_id"))
        engineer_name = engineer["name"] if engineer else ""

        tickets_sheet.append(
            [
                ticket["id"],
                ticket.get("subject") or "",
                evaluation["status_label"],
                engineer_name,
                ticket.get("manager") or "",
                ticket.get("purchase_order") or "",
                ticket.get("delivery_note") or "",
                ticket.get("work_report") or "",
                ticket.get("invoice") or "",
                evaluation["stage"],
                evaluation["action_owner"],
                "; ".join(evaluation["integrity_flags"])
                if evaluation["integrity_flags"]
                else "OK",
            ]
        )

        baseline_sheet.append(
            [
                ticket["id"],
                ticket.get("subject") or "",
                ticket.get("status"),
                ticket.get("engineer_id"),
                ticket.get("manager") or "",
                ticket.get("purchase_order") or "",
                ticket.get("delivery_note") or "",
                ticket.get("work_report") or "",
                ticket.get("invoice") or "",
            ]
        )

        owner = evaluation["action_owner"]
        if owner:
            owner_counts[owner] = owner_counts.get(owner, 0) + 1

    for owner, count in sorted(owner_counts.items()):
        summary_sheet.append([owner, count])

    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2"
        worksheet.sheet_view.showGridLines = False

        for cell in worksheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(
                fill_type="solid",
                fgColor="1F4E78",
            )
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
            )

        worksheet.row_dimensions[1].height = 25

    baseline_sheet.sheet_state = "hidden"

    try:
        atomic_save_workbook(workbook, path)
    finally:
        workbook.close()

    print(f"\nWorkbook saved: {Path(path).resolve()}")
    print(f"Agents loaded: {len(agents)}")
    print(f"Tickets loaded: {len(tickets)}")
    print(f"Ticket rows written: {tickets_sheet.max_row - 1}")


def export_csv(output_path, workbook_path=WORKBOOK_PATH):
    if not Path(workbook_path).exists():
        raise FileNotFoundError(f"Workbook not found: {workbook_path}")

    workbook = load_workbook(workbook_path, data_only=True)

    if TICKET_SHEET not in workbook.sheetnames:
        raise ValueError(f"Missing worksheet: {TICKET_SHEET}")

    sheet = workbook[TICKET_SHEET]

    headers = [cell.value for cell in sheet[1]]
    if headers != TICKET_HEADERS:
        raise ValueError("Ticket worksheet headers do not match the required schema.")

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with output_path.open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.writer(file)
        writer.writerow(TICKET_HEADERS)

        for row in sheet.iter_rows(min_row=2, values_only=True):
            if row[0] is None:
                continue

            writer.writerow(
                ["" if value is None else value for value in row[: len(TICKET_HEADERS)]]
            )

    workbook.close()
    print(f"CSV exported: {output_path.resolve()}")


def _refresh_derived_fields(workbook):
    """Recalculate workflow columns and Summary after local CSV edits."""
    required_sheets = {TICKET_SHEET, "Summary", "Reference"}
    missing = required_sheets - set(workbook.sheetnames)
    if missing:
        raise ValueError(f"Missing worksheets: {sorted(missing)}")

    tickets = workbook[TICKET_SHEET]
    summary = workbook["Summary"]
    reference = workbook["Reference"]

    agents = []
    for row in reference.iter_rows(min_row=2, values_only=True):
        agent_id, name, role, team, reports_to = (list(row) + [None] * 5)[:5]
        if agent_id is None or not name or not role:
            continue
        agents.append({
            "id": int(agent_id),
            "name": str(name).strip(),
            "role": str(role).strip(),
            "team": team or "",
            "reports_to": reports_to or "",
        })

    indexes = build_agent_indexes(agents)
    columns = {cell.value: cell.column for cell in tickets[1]}
    required_headers = set(TICKET_HEADERS)
    if not required_headers.issubset(columns):
        raise ValueError("Ticket worksheet is missing required columns.")

    status_codes = {"open": 2, "pending": 3, "resolved": 4, "closed": 5}
    owner_counts = {}

    for row_number in range(2, tickets.max_row + 1):
        ticket_id = tickets.cell(row_number, columns["Ticket ID"]).value
        if ticket_id is None:
            continue

        engineer_name = str(
            tickets.cell(row_number, columns["Engineer"]).value or ""
        ).strip()
        engineer = indexes["by_name"].get(engineer_name.casefold())

        status_label = str(
            tickets.cell(row_number, columns["Status"]).value or ""
        ).strip().casefold()

        ticket = {
            "id": int(ticket_id),
            "subject": tickets.cell(row_number, columns["Subject"]).value or "",
            "status": status_codes.get(status_label),
            "engineer_id": engineer["id"] if engineer else None,
            "manager": tickets.cell(row_number, columns["Manager"]).value or "",
            "purchase_order": tickets.cell(row_number, columns["Purchase Order"]).value,
            "delivery_note": tickets.cell(row_number, columns["Delivery Note"]).value,
            "work_report": tickets.cell(row_number, columns["Work Report"]).value,
            "invoice": tickets.cell(row_number, columns["Invoice"]).value,
        }
        result = evaluate_ticket(ticket, indexes)

        tickets.cell(row_number, columns["Stage"], result["stage"])
        tickets.cell(row_number, columns["Action Owner"], result["action_owner"])
        tickets.cell(
            row_number,
            columns["Integrity Flags"],
            "; ".join(result["integrity_flags"]) if result["integrity_flags"] else "OK",
        )

        if result["action_owner"]:
            owner = result["action_owner"]
            owner_counts[owner] = owner_counts.get(owner, 0) + 1

    if summary.max_row > 1:
        summary.delete_rows(2, summary.max_row - 1)

    for owner, count in sorted(owner_counts.items()):
        summary.append([owner, count])


def apply_csv(input_path, workbook_path=WORKBOOK_PATH):
    input_path = Path(input_path)
    workbook_path = Path(workbook_path)

    if not input_path.exists():
        raise FileNotFoundError(f"Edit CSV not found: {input_path}")
    if not workbook_path.exists():
        raise FileNotFoundError(f"Workbook not found: {workbook_path}")

    editable_columns = {
        "Status",
        "Engineer",
        "Manager",
        "Purchase Order",
        "Delivery Note",
        "Work Report",
        "Invoice",
    }
    document_rules = {
        "Purchase Order": False,
        "Delivery Note": True,
        "Work Report": False,
        "Invoice": True,
    }
    valid_statuses = {
        "open": "Open",
        "pending": "Pending",
        "resolved": "Resolved",
        "closed": "Closed",
    }

    updates = []
    with input_path.open("r", newline="", encoding="utf-8-sig") as file:
        reader = csv.DictReader(file)
        required_headers = {"Ticket ID", "Column", "Value"}
        if (
            not reader.fieldnames
            or len(reader.fieldnames) != len(set(reader.fieldnames))
            or not required_headers.issubset(reader.fieldnames)
        ):
            raise ValueError("Edit CSV must contain unique Ticket ID, Column, and Value headers.")

        seen = set()
        for line_number, row in enumerate(reader, start=2):
            if None in row:
                raise ValueError(f"Unexpected extra CSV values on line {line_number}.")

            try:
                ticket_id = int((row.get("Ticket ID") or "").strip())
            except ValueError:
                raise ValueError(f"Invalid Ticket ID on CSV line {line_number}") from None

            column = (row.get("Column") or "").strip()
            value = (row.get("Value") or "").strip()

            if column not in editable_columns:
                raise ValueError(
                    f"Column '{column}' cannot be edited (CSV line {line_number})"
                )

            key = (ticket_id, column)
            if key in seen:
                raise ValueError(
                    f"Duplicate edit for ticket {ticket_id}, column '{column}'"
                )
            seen.add(key)
            updates.append((ticket_id, column, value))

    workbook = load_workbook(workbook_path)
    try:
        required_sheets = {TICKET_SHEET, BASELINE_SHEET, "Reference", "Summary"}
        missing_sheets = required_sheets - set(workbook.sheetnames)
        if missing_sheets:
            raise ValueError(f"Missing worksheets: {sorted(missing_sheets)}")

        sheet = workbook[TICKET_SHEET]
        headers = [cell.value for cell in sheet[1]]
        if headers != TICKET_HEADERS:
            raise ValueError("Ticket worksheet headers do not match the required schema.")
        column_numbers = {header: index + 1 for index, header in enumerate(headers)}

        reference_sheet = workbook["Reference"]
        valid_agents = {}
        valid_managers = {}
        for row in reference_sheet.iter_rows(min_row=2, values_only=True):
            agent_name = row[1]
            role = row[2]
            if not isinstance(agent_name, str) or not isinstance(role, str):
                continue
            normalized_name = agent_name.strip().casefold()
            valid_agents[normalized_name] = agent_name.strip()
            if role.strip().casefold() == "manager":
                valid_managers[normalized_name] = agent_name.strip()

        ticket_rows = {}
        for row_number in range(2, sheet.max_row + 1):
            raw_ticket_id = sheet.cell(row_number, 1).value
            if raw_ticket_id is None:
                continue
            ticket_id = int(raw_ticket_id)
            if ticket_id in ticket_rows:
                raise ValueError(f"Duplicate ticket ID in workbook: {ticket_id}")
            ticket_rows[ticket_id] = row_number

        missing_ids = sorted(
            {ticket_id for ticket_id, _, _ in updates if ticket_id not in ticket_rows}
        )
        if missing_ids:
            raise ValueError(f"Ticket IDs not found in workbook: {missing_ids}")

        validated_updates = []
        for ticket_id, column, value in updates:
            if column == "Status" and value:
                canonical = valid_statuses.get(value.casefold())
                if canonical is None:
                    raise ValueError(f"Invalid status '{value}' for ticket {ticket_id}")
                value = canonical
            elif column == "Engineer" and value:
                canonical = valid_agents.get(value.casefold())
                if canonical is None:
                    raise ValueError(f"Unknown engineer '{value}' for ticket {ticket_id}")
                value = canonical
            elif column == "Manager" and value:
                canonical = valid_managers.get(value.casefold())
                if canonical is None:
                    raise ValueError(f"Unknown manager '{value}' for ticket {ticket_id}")
                value = canonical
            elif column in document_rules and value:
                if value == "NA" and document_rules[column]:
                    pass
                elif not is_valid_url(value):
                    raise ValueError(
                        f"Invalid document value for '{column}' on ticket {ticket_id}: {value}"
                    )
            validated_updates.append((ticket_id, column, value))

        for ticket_id, column, value in validated_updates:
            sheet.cell(
                row=ticket_rows[ticket_id],
                column=column_numbers[column],
                value=value or None,
            )

        _refresh_derived_fields(workbook)
        atomic_save_workbook(workbook, workbook_path)
        print(f"Edits applied: {len(updates)}")
        print(f"Workbook updated: {workbook_path.resolve()}")
    finally:
        workbook.close()


def main():
    parser = argparse.ArgumentParser(description="FieldServe workbook utilities")
    subparsers = parser.add_subparsers(dest="command")

    export_parser = subparsers.add_parser("export", help="Export workbook to CSV")
    export_parser.add_argument("output_csv")

    apply_parser = subparsers.add_parser("apply", help="Apply CSV edits to workbook")
    apply_parser.add_argument("input_csv")

    args = parser.parse_args()

    if args.command == "export":
        export_csv(args.output_csv)

    elif args.command == "apply":
        apply_csv(args.input_csv)

    else:
        populate_workbook()


if __name__ == "__main__":
    main()
