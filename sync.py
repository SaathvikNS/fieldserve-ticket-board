import json
import os
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urlparse

from openpyxl import load_workbook

from api import FieldServeClient
from processor import process_ticket
from sheet import (
    BASELINE_HEADERS,
    BASELINE_SHEET,
    TICKET_HEADERS,
    TICKET_SHEET,
    WORKBOOK_PATH,
)
from workflow import build_agent_indexes, evaluate_ticket


def atomic_save_workbook(workbook, workbook_path):
    """
    Save workbook safely without risking the existing file.
    The temporary file is created in the same directory
    so os.replace() can perform an atomic replacement.
    """
    workbook_path = Path(workbook_path)
    temp_path = None

    try:
        with tempfile.NamedTemporaryFile(
            prefix=f".{workbook_path.stem}_",
            suffix=workbook_path.suffix,
            dir=workbook_path.parent,
            delete=False,
        ) as temp_file:
            temp_path = Path(temp_file.name)

        workbook.save(temp_path)
        os.replace(temp_path, workbook_path)

    except Exception:
        if temp_path is not None and temp_path.exists():
            temp_path.unlink()
        raise


def write_sync_report(report, workbook_path):
    """
    Persist the sync report beside the workbook.
    Uses atomic replacement to avoid leaving a partial JSON file.
    """
    workbook_path = Path(workbook_path)
    report_path = workbook_path.parent / "sync_report.json"
    temp_path = None

    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            encoding="utf-8",
            prefix=".sync_report_",
            suffix=".json",
            dir=report_path.parent,
            delete=False,
        ) as temp_file:
            temp_path = Path(temp_file.name)
            json.dump(report, temp_file, indent=2, ensure_ascii=False)
            temp_file.write("\n")

        os.replace(temp_path, report_path)

    except Exception:
        if temp_path is not None and temp_path.exists():
            temp_path.unlink()
        raise

    return report_path


STATUS_TO_CODE = {
    "open": 2,
    "pending": 3,
    "resolved": 4,
    "closed": 5,
}

CODE_TO_STATUS = {code: label.title() for label, code in STATUS_TO_CODE.items()}

FIELD_COLUMNS = {
    "status": "Status",
    "engineer_id": "Engineer",
    "manager": "Manager",
    "purchase_order": "Purchase Order",
    "delivery_note": "Delivery Note",
    "work_report": "Work Report",
    "invoice": "Invoice",
}

BASELINE_COLUMNS = {
    "status": "Status",
    "engineer_id": "Engineer ID",
    "manager": "Manager",
    "purchase_order": "Purchase Order",
    "delivery_note": "Delivery Note",
    "work_report": "Work Report",
    "invoice": "Invoice",
}

DOCUMENT_RULES = {
    "purchase_order": False,
    "delivery_note": True,
    "work_report": False,
    "invoice": True,
}


def validate_local_value(field, value, engineer_ids, manager_names):
    if field == "status":
        if value is None or str(value).strip() == "":
            return True, None, None

        code = STATUS_TO_CODE.get(str(value).strip().casefold())

        if code is None:
            return False, None, f"Invalid status: {value}"

        return True, code, None

    if field == "engineer_id":
        if value is None or str(value).strip() == "":
            return True, None, None

        engineer_id = engineer_ids.get(str(value).strip().casefold())

        if engineer_id is None:
            return False, None, f"Unknown engineer: {value}"

        return True, engineer_id, None

    if field == "manager":
        if value is None or str(value).strip() == "":
            return True, None, None

        manager = str(value).strip()

        if manager.casefold() not in manager_names:
            return False, None, f"Unknown manager: {value}"

        return True, manager.casefold(), None

    if field in DOCUMENT_RULES:
        if value is None or str(value).strip() == "":
            return True, None, None

        document = str(value).strip()

        if document == "NA" and DOCUMENT_RULES[field]:
            return True, "NA", None

        try:
            parsed = urlparse(document)
            valid_url = parsed.scheme in ("http", "https") and bool(parsed.hostname)
        except ValueError:
            valid_url = False

        if not valid_url:
            return False, None, f"Invalid document value for {field}: {value}"

        return True, document, None

    return False, None, f"Unsupported field: {field}"


def validate_server_value(field, value, engineer_id_set, manager_names):
    if value is None or value == "":
        return True, None, None

    if field == "status":
        try:
            code = int(value)
        except (TypeError, ValueError):
            return False, None, f"Invalid server status: {value}"

        if code not in CODE_TO_STATUS:
            return False, None, f"Unknown server status: {value}"

        return True, code, None

    if field == "engineer_id":
        try:
            engineer_id = int(value)
        except (TypeError, ValueError):
            return False, None, f"Invalid server engineer ID: {value}"

        if engineer_id not in engineer_id_set:
            return False, None, f"Unknown server engineer ID: {value}"

        return True, engineer_id, None

    if field == "manager":
        manager = str(value).strip()

        if manager.casefold() not in manager_names:
            return False, None, f"Unknown server manager: {value}"

        return True, manager.casefold(), None

    if field in DOCUMENT_RULES:
        valid, normalized, error = validate_local_value(
            field,
            value,
            {},
            manager_names,
        )

        if not valid:
            return False, None, f"Invalid server document: {error}"

        return True, normalized, None

    return False, None, f"Unsupported server field: {field}"


def build_sync_plan(local, baseline, server, engineer_ids, manager_names):
    plan = {
        "updates": {},
        "server_changes": {},
        "conflicts": [],
        "invalid_edits": [],
        "invalid_server_data": [],
        "new_server_tickets": [],
        "missing_server_tickets": [],
        "missing_local_tickets": [],
        "local_only_tickets": [],
        "legacy_data_warnings": [],
        "baseline_only_updates": {},
    }

    engineer_id_set = set(engineer_ids.values())

    for ticket_id, server_ticket in server.items():
        if ticket_id not in baseline:
            plan["new_server_tickets"].append(ticket_id)
            continue

        if ticket_id not in local:
            plan["missing_local_tickets"].append(ticket_id)
            continue

        local_ticket = local[ticket_id]
        baseline_ticket = baseline[ticket_id]

        for field in FIELD_COLUMNS:
            local_raw = local_ticket.get(field)
            baseline_raw = baseline_ticket.get(field)
            server_raw = server_ticket.get(field)

            # Validate each representation independently.
            local_valid, local_value, local_error = validate_local_value(
                field, local_raw, engineer_ids, manager_names
            )

            baseline_valid, baseline_value, _ = validate_server_value(
                field, baseline_raw, engineer_id_set, manager_names
            )

            server_valid, server_value, server_error = validate_server_value(
                field, server_raw, engineer_id_set, manager_names
            )

            # Compare raw values first. This preserves unchanged legacy
            # values even when they are not valid workflow values.
            local_same_as_baseline = local_raw == baseline_raw
            if not local_same_as_baseline and local_valid and baseline_valid:
                local_same_as_baseline = local_value == baseline_value

            server_same_as_baseline = server_raw == baseline_raw
            if not server_same_as_baseline and server_valid and baseline_valid:
                server_same_as_baseline = server_value == baseline_value

            local_same_as_server = local_raw == server_raw
            if not local_same_as_server and local_valid and server_valid:
                local_same_as_server = local_value == server_value

            # Neither side changed: preserve existing data.
            if local_same_as_baseline and server_same_as_baseline:
                if not local_valid or not server_valid:
                    plan["legacy_data_warnings"].append(
                        {
                            "ticket_id": ticket_id,
                            "field": field,
                            "baseline_value": baseline_raw,
                            "local_value": local_raw,
                            "server_value": server_raw,
                            "error": local_error if not local_valid else server_error,
                        }
                    )
                continue

            # Only the server changed: accept its valid value.
            if local_same_as_baseline:
                if not server_valid:
                    plan["invalid_server_data"].append(
                        {
                            "ticket_id": ticket_id,
                            "field": field,
                            "baseline_value": baseline_raw,
                            "server_value": server_raw,
                            "error": server_error,
                        }
                    )
                    continue

                plan["server_changes"].setdefault(ticket_id, {})[field] = server_value
                continue

            # Only the spreadsheet changed: push a valid local edit.
            if server_same_as_baseline:
                if not local_valid:
                    plan["invalid_edits"].append(
                        {
                            "ticket_id": ticket_id,
                            "field": field,
                            "local_value": local_raw,
                            "error": local_error,
                        }
                    )
                    continue

                plan["updates"].setdefault(ticket_id, {})[field] = local_value
                continue

            # Both sides changed to the same effective value.
            if local_same_as_server:
                if not server_valid:
                    plan["invalid_server_data"].append(
                        {
                            "ticket_id": ticket_id,
                            "field": field,
                            "baseline_value": baseline_raw,
                            "server_value": server_raw,
                            "error": server_error,
                        }
                    )
                continue

            # Both sides changed differently. Invalid server data must
            # not overwrite a valid local correction.
            if not server_valid:
                plan["invalid_server_data"].append(
                    {
                        "ticket_id": ticket_id,
                        "field": field,
                        "baseline_value": baseline_raw,
                        "server_value": server_raw,
                        "error": server_error,
                    }
                )

                if local_valid:
                    plan["updates"].setdefault(ticket_id, {})[field] = local_value
                else:
                    plan["invalid_edits"].append(
                        {
                            "ticket_id": ticket_id,
                            "field": field,
                            "local_value": local_raw,
                            "error": local_error,
                        }
                    )
                continue

            # Valid server change wins a genuine conflict.
            if not local_valid:
                plan["invalid_edits"].append(
                    {
                        "ticket_id": ticket_id,
                        "field": field,
                        "local_value": local_raw,
                        "error": local_error,
                    }
                )

            plan["conflicts"].append(
                {
                    "ticket_id": ticket_id,
                    "field": field,
                    "baseline_value": baseline_raw,
                    "local_value": local_raw,
                    "server_value": server_raw,
                    "resolution": "server_wins",
                }
            )

    server_ids = set(server)
    local_ids = set(local)
    baseline_ids = set(baseline)

    plan["missing_server_tickets"] = sorted(baseline_ids - server_ids)

    plan["local_only_tickets"] = sorted(local_ids - server_ids - baseline_ids)

    return plan


def read_workbook_state(path=WORKBOOK_PATH):
    path = Path(path)

    if not path.exists():
        raise FileNotFoundError(f"Workbook not found: {path}")

    workbook = load_workbook(path, data_only=True)

    try:
        required_sheets = {
            TICKET_SHEET,
            BASELINE_SHEET,
            "Reference",
        }

        missing_sheets = required_sheets - set(workbook.sheetnames)

        if missing_sheets:
            raise ValueError(f"Missing worksheets: {sorted(missing_sheets)}")

        tickets_sheet = workbook[TICKET_SHEET]
        baseline_sheet = workbook[BASELINE_SHEET]
        reference_sheet = workbook["Reference"]

        ticket_headers = [cell.value for cell in tickets_sheet[1]]

        baseline_headers = [cell.value for cell in baseline_sheet[1]]

        if ticket_headers != TICKET_HEADERS:
            raise ValueError("Invalid Tickets worksheet headers.")

        if baseline_headers != BASELINE_HEADERS:
            raise ValueError("Invalid Baseline worksheet headers.")

        engineer_ids = {}
        manager_names = set()

        for row in reference_sheet.iter_rows(min_row=2, values_only=True):
            agent_id, name, role = row[:3]

            if not name or not role:
                continue

            normalized_name = str(name).strip().casefold()
            normalized_role = str(role).strip().casefold()

            if agent_id is not None:
                engineer_ids[normalized_name] = int(agent_id)

            if normalized_role == "manager":
                manager_names.add(normalized_name)

        local = {}

        for row in tickets_sheet.iter_rows(min_row=2, values_only=True):
            if row[0] is None:
                continue

            ticket_id = int(row[0])

            if ticket_id in local:
                raise ValueError(f"Duplicate ticket ID in workbook: {ticket_id}")

            local[ticket_id] = {
                field: row[ticket_headers.index(column)]
                for field, column in FIELD_COLUMNS.items()
            }

        baseline = {}

        for row in baseline_sheet.iter_rows(min_row=2, values_only=True):
            if row[0] is None:
                continue

            ticket_id = int(row[0])

            if ticket_id in baseline:
                raise ValueError(f"Duplicate ticket ID in baseline: {ticket_id}")

            baseline[ticket_id] = {
                field: row[baseline_headers.index(column)]
                for field, column in BASELINE_COLUMNS.items()
            }

        return local, baseline, engineer_ids, manager_names

    finally:
        workbook.close()


def _ticket_to_sheet_row(ticket, indexes):
    """Convert an API ticket into a visible Tickets worksheet row."""
    evaluation = evaluate_ticket(ticket, indexes)

    engineer = indexes["by_id"].get(ticket.get("engineer_id"))
    engineer_name = engineer["name"] if engineer else ""

    status = ticket.get("status")
    status_label = CODE_TO_STATUS.get(status, f"Unknown ({status})")

    return [
        ticket["id"],
        ticket.get("subject") or "",
        status_label,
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


def _ticket_to_baseline_row(ticket):
    """Convert an API ticket into a hidden baseline worksheet row."""
    return [
        ticket["id"],
        ticket.get("subject"),
        ticket.get("status"),
        ticket.get("engineer_id"),
        ticket.get("manager"),
        ticket.get("purchase_order"),
        ticket.get("delivery_note"),
        ticket.get("work_report"),
        ticket.get("invoice"),
    ]


def _display_value(field, value, indexes):
    """Convert an API field into its visible spreadsheet representation."""
    if field == "status":
        return CODE_TO_STATUS.get(value, f"Unknown ({value})")

    if field == "engineer_id":
        engineer = indexes["by_id"].get(value)
        return engineer["name"] if engineer else ""

    if field == "manager":
        if value is None:
            return ""

        manager = indexes["by_name"].get(str(value).strip().casefold())
        return manager["name"] if manager else value

    return value if value is not None else ""


def _values_equivalent(field, first, second, engineer_id_set, manager_names):
    """Compare two values using the field's validation rules."""
    first_valid, first_value, _ = validate_server_value(
        field, first, engineer_id_set, manager_names
    )
    second_valid, second_value, _ = validate_server_value(
        field, second, engineer_id_set, manager_names
    )

    if first_valid and second_valid:
        return first_value == second_value

    return first == second


def push_ticket_updates(
    client,
    ticket_id,
    changes,
    initial_server_ticket,
    engineer_id_set,
    manager_names,
):
    """
    Safely push local changes using a fresh server read.

    Fields changed on the server since the initial fetch are skipped.
    Successful PUTs are verified with another GET.
    """
    if not changes:
        return {
            "verified": {},
            "raced": {},
            "verification_failed": {},
        }

    latest_ticket = client.get_ticket(ticket_id)

    safe_changes = {}
    raced = {}

    # Recheck each field independently before writing.
    for field, desired_value in changes.items():
        initial_value = initial_server_ticket.get(field)
        latest_value = latest_ticket.get(field)

        if not _values_equivalent(
            field,
            initial_value,
            latest_value,
            engineer_id_set,
            manager_names,
        ):
            raced[field] = {
                "initial_server_value": initial_value,
                "latest_server_value": latest_value,
                "local_value": desired_value,
            }
            continue

        safe_changes[field] = desired_value

    if not safe_changes:
        return {
            "verified": {},
            "raced": raced,
            "verification_failed": {},
        }

    # Partial PUT: only fields that passed the fresh-read check.
    client.update_ticket(ticket_id, safe_changes)

    # Never assume a successful HTTP response means the data was saved.
    verified_ticket = client.get_ticket(ticket_id)

    verified = {}
    verification_failed = {}

    for field, desired_value in safe_changes.items():
        actual_value = verified_ticket.get(field)

        if _values_equivalent(
            field,
            desired_value,
            actual_value,
            engineer_id_set,
            manager_names,
        ):
            verified[field] = actual_value
        else:
            verification_failed[field] = {
                "expected": desired_value,
                "actual": actual_value,
            }

    return {
        "verified": verified,
        "raced": raced,
        "verification_failed": verification_failed,
    }


def reconcile_workbook(plan, server, agents, workbook_path=WORKBOOK_PATH):
    """
    Apply accepted server changes to the workbook.

    Does not perform API requests or push local edits.
    Local edits remain in the Tickets sheet until the PUT phase.
    """
    workbook_path = Path(workbook_path)

    if not workbook_path.exists():
        raise FileNotFoundError(f"Workbook not found: {workbook_path}")

    indexes = build_agent_indexes(agents)

    workbook = load_workbook(workbook_path)

    try:
        required_sheets = {
            TICKET_SHEET,
            BASELINE_SHEET,
            "Summary",
        }

        missing = required_sheets - set(workbook.sheetnames)
        if missing:
            raise ValueError(f"Missing worksheets: {sorted(missing)}")

        tickets_sheet = workbook[TICKET_SHEET]
        baseline_sheet = workbook[BASELINE_SHEET]
        summary_sheet = workbook["Summary"]

        ticket_headers = [cell.value for cell in tickets_sheet[1]]
        baseline_headers = [cell.value for cell in baseline_sheet[1]]

        if ticket_headers != TICKET_HEADERS:
            raise ValueError("Invalid Tickets worksheet headers.")

        if baseline_headers != BASELINE_HEADERS:
            raise ValueError("Invalid Baseline worksheet headers.")

        ticket_columns = {
            header: index + 1 for index, header in enumerate(ticket_headers)
        }

        baseline_columns = {
            header: index + 1 for index, header in enumerate(baseline_headers)
        }

        ticket_rows = {}
        for row_number in range(2, tickets_sheet.max_row + 1):
            ticket_id = tickets_sheet.cell(row_number, 1).value
            if ticket_id is None:
                continue

            ticket_id = int(ticket_id)
            if ticket_id in ticket_rows:
                raise ValueError(f"Duplicate ticket ID: {ticket_id}")

            ticket_rows[ticket_id] = row_number

        baseline_rows = {}
        for row_number in range(2, baseline_sheet.max_row + 1):
            ticket_id = baseline_sheet.cell(row_number, 1).value
            if ticket_id is None:
                continue

            ticket_id = int(ticket_id)
            if ticket_id in baseline_rows:
                raise ValueError(f"Duplicate baseline ticket ID: {ticket_id}")

            baseline_rows[ticket_id] = row_number

        # Include both ordinary server changes and server-wins conflicts.
        accepted_server_fields = {
            ticket_id: dict(fields)
            for ticket_id, fields in plan["server_changes"].items()
        }

        for conflict in plan["conflicts"]:
            if conflict["resolution"] != "server_wins":
                continue

            ticket_id = conflict["ticket_id"]
            field = conflict["field"]

            accepted_server_fields.setdefault(ticket_id, {})[field] = server[ticket_id][
                field
            ]

        # Restore missing local rows and add genuinely new server tickets.
        restored_or_new = set(plan["missing_local_tickets"])
        restored_or_new.update(plan["new_server_tickets"])

        for ticket_id in sorted(restored_or_new):
            ticket = server[ticket_id]

            if ticket_id not in ticket_rows:
                tickets_sheet.append(_ticket_to_sheet_row(ticket, indexes))
                ticket_rows[ticket_id] = tickets_sheet.max_row

            if ticket_id not in baseline_rows:
                baseline_sheet.append(_ticket_to_baseline_row(ticket))
                baseline_rows[ticket_id] = baseline_sheet.max_row

        # Subject is server-owned, not a user-editable field.
        # Apply server changes and advance its baseline.
        for ticket_id, server_ticket in server.items():
            if ticket_id not in ticket_rows or ticket_id not in baseline_rows:
                continue

            ticket_row = ticket_rows[ticket_id]
            baseline_row = baseline_rows[ticket_id]

            subject_column = ticket_columns["Subject"]
            baseline_subject_column = baseline_columns["Subject"]

            server_subject = server_ticket.get("subject") or ""
            baseline_subject = (
                baseline_sheet.cell(baseline_row, baseline_subject_column).value or ""
            )

            if server_subject != baseline_subject:
                tickets_sheet.cell(ticket_row, subject_column, server_subject)
                baseline_sheet.cell(
                    baseline_row, baseline_subject_column, server_subject
                )

        # Apply accepted server fields to visible rows and baseline.
        for ticket_id, fields in accepted_server_fields.items():
            if ticket_id not in server:
                raise ValueError(f"Server snapshot missing ticket {ticket_id}")

            if ticket_id not in ticket_rows or ticket_id not in baseline_rows:
                raise ValueError(
                    f"Cannot reconcile ticket {ticket_id}: missing worksheet row"
                )

            ticket_row = ticket_rows[ticket_id]
            baseline_row = baseline_rows[ticket_id]
            server_ticket = server[ticket_id]

            for field in fields:
                if field not in FIELD_COLUMNS:
                    raise ValueError(f"Unsupported reconciliation field: {field}")

                raw_server_value = server_ticket.get(field)

                tickets_sheet.cell(
                    ticket_row,
                    ticket_columns[FIELD_COLUMNS[field]],
                    _display_value(field, raw_server_value, indexes),
                )

                baseline_sheet.cell(
                    baseline_row,
                    baseline_columns[BASELINE_COLUMNS[field]],
                    raw_server_value,
                )

        # Advance baseline for failed/unverified pushes without overwriting
        # the local spreadsheet edit. This leaves the local value pending
        # for another attempt on the next sync cycle.
        for ticket_id, fields in plan.get("baseline_only_updates", {}).items():
            if ticket_id not in baseline_rows or ticket_id not in server:
                continue

            baseline_row = baseline_rows[ticket_id]
            server_ticket = server[ticket_id]

            for field in fields:
                if field not in BASELINE_COLUMNS:
                    continue

                baseline_sheet.cell(
                    baseline_row,
                    baseline_columns[BASELINE_COLUMNS[field]],
                    server_ticket.get(field),
                )

        # Recalculate derived workflow columns using the current visible rows.
        owner_counts = {}

        engineer_ids = {
            agent["name"].strip().casefold(): agent["id"]
            for agent in agents
            if agent.get("name") and agent.get("id") is not None
        }

        for ticket_id, row_number in ticket_rows.items():
            row = {
                header: tickets_sheet.cell(row_number, column).value
                for header, column in ticket_columns.items()
            }

            status_label = str(row["Status"] or "").strip().casefold()
            status_code = STATUS_TO_CODE.get(status_label)

            engineer_name = str(row["Engineer"] or "").strip().casefold()
            engineer_id = engineer_ids.get(engineer_name)

            ticket = {
                "id": ticket_id,
                "subject": row["Subject"],
                "status": status_code,
                "engineer_id": engineer_id,
                "manager": row["Manager"],
                "purchase_order": row["Purchase Order"],
                "delivery_note": row["Delivery Note"],
                "work_report": row["Work Report"],
                "invoice": row["Invoice"],
            }

            evaluation = evaluate_ticket(ticket, indexes)

            tickets_sheet.cell(
                row_number,
                ticket_columns["Stage"],
                evaluation["stage"],
            )

            tickets_sheet.cell(
                row_number,
                ticket_columns["Action Owner"],
                evaluation["action_owner"],
            )

            tickets_sheet.cell(
                row_number,
                ticket_columns["Integrity Flags"],
                "; ".join(evaluation["integrity_flags"])
                if evaluation["integrity_flags"]
                else "OK",
            )

            owner = evaluation["action_owner"]
            if owner:
                owner_counts[owner] = owner_counts.get(owner, 0) + 1

        # Rebuild Summary rather than incrementing stale counts.
        if summary_sheet.max_row > 1:
            summary_sheet.delete_rows(2, summary_sheet.max_row - 1)

        for owner, count in sorted(owner_counts.items()):
            summary_sheet.append([owner, count])

        # Keep the baseline hidden.
        baseline_sheet.sheet_state = "hidden"

        atomic_save_workbook(workbook, workbook_path)

        return {
            "restored_or_new": len(restored_or_new),
            "server_updated_tickets": len(accepted_server_fields),
            "server_updated_fields": sum(
                len(fields) for fields in accepted_server_fields.values()
            ),
            "summary_owners": len(owner_counts),
        }

    finally:
        workbook.close()


def run_sync(workbook_path=WORKBOOK_PATH, client=None):
    """
    Execute one safe two-way synchronization cycle.

    Concurrent valid server changes win.
    Invalid server values never overwrite valid local corrections.
    Every successful write is verified.
    Unverified local edits remain pending for the next sync.
    """
    client = client or FieldServeClient()

    print("Fetching agents...")
    agents = client.get_agents()

    print("Fetching server tickets...")
    tickets = client.get_all_tickets()

    server = {int(ticket["id"]): ticket for ticket in tickets}

    noise_candidates = []

    for ticket_id, ticket in server.items():
        processed = process_ticket(ticket)

        if processed["is_noise"]:
            noise_candidates.append(
                {
                    "ticket_id": ticket_id,
                    "subject": ticket.get("subject", ""),
                    "reason": processed["noise_reason"],
                }
            )

    print(f"Server tickets fetched: {len(server)}")

    local, baseline, engineer_ids, manager_names = read_workbook_state(workbook_path)

    print(f"Local tickets: {len(local)}")
    print(f"Baseline tickets: {len(baseline)}")

    plan = build_sync_plan(
        local,
        baseline,
        server,
        engineer_ids,
        manager_names,
    )

    engineer_id_set = set(engineer_ids.values())

    push_verified = 0
    push_raced = 0
    push_failed = 0
    push_errors = []
    recovered_exceptions = []

    def record_server_conflict(ticket_id, field, local_value, server_value):
        plan["conflicts"].append(
            {
                "ticket_id": ticket_id,
                "field": field,
                "baseline_value": baseline[ticket_id].get(field),
                "local_value": local_value,
                "server_value": server_value,
                "resolution": "server_wins",
            }
        )

    def record_invalid_server(ticket_id, field, value, error):
        plan["invalid_server_data"].append(
            {
                "ticket_id": ticket_id,
                "field": field,
                "baseline_value": baseline[ticket_id].get(field),
                "server_value": value,
                "error": error,
            }
        )

    # Push only fields identified as valid local-only edits.
    for ticket_id, changes in plan["updates"].items():
        print(f"Pushing ticket {ticket_id} ({len(changes)} field(s))...")

        initial_ticket = dict(server[ticket_id])

        try:
            result = push_ticket_updates(
                client=client,
                ticket_id=ticket_id,
                changes=changes,
                initial_server_ticket=initial_ticket,
                engineer_id_set=engineer_id_set,
                manager_names=manager_names,
            )

            # Successfully verified writes.
            if result["verified"]:
                server[ticket_id].update(result["verified"])

                plan["baseline_only_updates"].setdefault(ticket_id, {}).update(
                    result["verified"]
                )

                push_verified += len(result["verified"])

            # Recheck fields where the server changed between reads.
            for field, race in result["raced"].items():
                latest_value = race["latest_server_value"]
                desired_value = race["local_value"]

                server[ticket_id][field] = latest_value

                # Another writer may have independently applied our value.
                if _values_equivalent(
                    field,
                    desired_value,
                    latest_value,
                    engineer_id_set,
                    manager_names,
                ):
                    plan["baseline_only_updates"].setdefault(ticket_id, {})[field] = (
                        latest_value
                    )

                    push_verified += 1
                    continue

                valid, normalized, error = validate_server_value(
                    field,
                    latest_value,
                    engineer_id_set,
                    manager_names,
                )

                if valid:
                    # Valid concurrent server change: server wins.
                    record_server_conflict(
                        ticket_id,
                        field,
                        desired_value,
                        latest_value,
                    )
                else:
                    # Invalid server data must not overwrite the local edit.
                    record_invalid_server(
                        ticket_id,
                        field,
                        latest_value,
                        error,
                    )

                    # Advance only the baseline. Keep the local correction.
                    plan["baseline_only_updates"].setdefault(ticket_id, {})[field] = (
                        latest_value
                    )

                push_raced += 1

            # Handle fields whose PUT response could not be verified.
            for field, failure in result["verification_failed"].items():
                actual_value = failure["actual"]
                desired_value = failure["expected"]
                initial_value = initial_ticket.get(field)

                server[ticket_id][field] = actual_value

                valid, normalized, error = validate_server_value(
                    field,
                    actual_value,
                    engineer_id_set,
                    manager_names,
                )

                if valid and not _values_equivalent(
                    field,
                    initial_value,
                    actual_value,
                    engineer_id_set,
                    manager_names,
                ):
                    # A valid server-side change occurred after our initial read.
                    record_server_conflict(
                        ticket_id,
                        field,
                        desired_value,
                        actual_value,
                    )

                elif not valid:
                    record_invalid_server(
                        ticket_id,
                        field,
                        actual_value,
                        error,
                    )

                    # Preserve the local edit while recording actual server state.
                    plan["baseline_only_updates"].setdefault(ticket_id, {})[field] = (
                        actual_value
                    )

                # If the server is still at its original value, leave the
                # baseline unchanged so the local edit remains pending.

                push_failed += 1

                push_errors.append(
                    {
                        "ticket_id": ticket_id,
                        "field": field,
                        "error": (
                            f"Verification failed: expected "
                            f"{desired_value!r}, got {actual_value!r}"
                        ),
                    }
                )

        except Exception as exc:
            # Recover by checking what actually reached the server.
            try:
                latest = client.get_ticket(ticket_id)

                for field, desired_value in changes.items():
                    initial_value = initial_ticket.get(field)
                    latest_value = latest.get(field)

                    server[ticket_id][field] = latest_value

                    valid, normalized, error = validate_server_value(
                        field,
                        latest_value,
                        engineer_id_set,
                        manager_names,
                    )

                    # The write may have succeeded even though a later
                    # request failed. Confirm that before counting it failed.
                    if valid and _values_equivalent(
                        field,
                        desired_value,
                        latest_value,
                        engineer_id_set,
                        manager_names,
                    ):
                        plan["baseline_only_updates"].setdefault(ticket_id, {})[
                            field
                        ] = latest_value

                        push_verified += 1
                        continue

                    # A different valid server change wins.
                    if valid and not _values_equivalent(
                        field,
                        initial_value,
                        latest_value,
                        engineer_id_set,
                        manager_names,
                    ):
                        record_server_conflict(
                            ticket_id,
                            field,
                            desired_value,
                            latest_value,
                        )

                    # Invalid server data cannot replace a valid local edit.
                    elif not valid:
                        record_invalid_server(
                            ticket_id,
                            field,
                            latest_value,
                            error,
                        )

                        plan["baseline_only_updates"].setdefault(ticket_id, {})[
                            field
                        ] = latest_value

                    # If the server is unchanged, leave the local edit
                    # pending against the existing baseline.

                    push_failed += 1

                recovered_exceptions.append(
                    {
                        "ticket_id": ticket_id,
                        "error": str(exc),
                        "recovery": "Recovery GET succeeded; server state inspected",
                    }
                )

            except Exception as recovery_error:
                # Recovery failed: do not advance the baseline.
                # Local edits remain pending for a later retry.
                push_failed += len(changes)
                push_errors.append(
                    {
                        "ticket_id": ticket_id,
                        "field": "*",
                        "error": f"Original error: {exc}; recovery failed: {recovery_error}",
                    }
                )

    print("\nReconciling workbook...")

    reconciliation = reconcile_workbook(
        plan=plan,
        server=server,
        agents=agents,
        workbook_path=workbook_path,
    )

    report = {
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "workbook": str(Path(workbook_path).resolve()),
        "counts": {
            "server_tickets": len(server),
            "local_tickets": len(local),
            "baseline_tickets": len(baseline),
            "push_verified": push_verified,
            "push_raced": push_raced,
            "push_failed": push_failed,
            "server_only_changes": sum(
                len(fields) for fields in plan["server_changes"].values()
            ),
            "conflicts": len(plan["conflicts"]),
            "invalid_local_edits": len(plan["invalid_edits"]),
            "invalid_server_values": len(plan["invalid_server_data"]),
            "legacy_data_warnings": len(plan["legacy_data_warnings"]),
            "new_server_tickets": len(plan["new_server_tickets"]),
            "missing_local_tickets": len(plan["missing_local_tickets"]),
            "missing_server_tickets": len(plan["missing_server_tickets"]),
            "local_only_tickets": len(plan["local_only_tickets"]),
        },
        "conflicts": plan["conflicts"],
        "invalid_local_edits": plan["invalid_edits"],
        "invalid_server_data": plan["invalid_server_data"],
        "legacy_data_warnings": plan["legacy_data_warnings"],
        "new_server_tickets": plan["new_server_tickets"],
        "missing_local_tickets": plan["missing_local_tickets"],
        "missing_server_tickets": plan["missing_server_tickets"],
        "local_only_tickets": plan["local_only_tickets"],
        "push_errors": push_errors,
        "recovered_exceptions": recovered_exceptions,
        "reconciliation": reconciliation,
        "noise_candidates": noise_candidates,
        "excluded_tickets": [],
    }

    report_path = write_sync_report(report, workbook_path)
    print(f"\nDetailed report saved: {report_path}")

    print("\n========== SYNC REPORT ==========")
    print(f"Server tickets: {len(server)}")
    print(f"Local edits verified: {push_verified}")
    print(f"Concurrent changes protected: {push_raced}")
    print(f"Failed/unverified fields: {push_failed}")
    print(
        f"Server-only changes: {sum(len(v) for v in plan['server_changes'].values())}"
    )
    print(f"Conflicts: {len(plan['conflicts'])}")
    print(f"Invalid local edits: {len(plan['invalid_edits'])}")
    print(f"Invalid server values: {len(plan['invalid_server_data'])}")
    print(f"Legacy data warnings: {len(plan['legacy_data_warnings'])}")
    print(f"New server tickets: {len(plan['new_server_tickets'])}")
    print(f"Missing local tickets restored: {len(plan['missing_local_tickets'])}")
    print(f"Missing server tickets preserved: {len(plan['missing_server_tickets'])}")
    print(f"Local-only tickets preserved: {len(plan['local_only_tickets'])}")

    print("\nReconciliation:")
    for key, value in reconciliation.items():
        print(f"{key}: {value}")

    if recovered_exceptions:
        print("\nRecovered exceptions:")
        for error in recovered_exceptions:
            print(error)

    if push_errors:
        print("\nPush errors:")
        for error in push_errors:
            print(error)

    return {
        "plan": plan,
        "push_verified": push_verified,
        "push_raced": push_raced,
        "push_failed": push_failed,
        "push_errors": push_errors,
        "reconciliation": reconciliation,
        "recovered_exceptions": recovered_exceptions,
        "report": report,
        "report_path": str(report_path),
    }


if __name__ == "__main__":
    run_sync()
