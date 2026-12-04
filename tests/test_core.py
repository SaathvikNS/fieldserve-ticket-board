import csv
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from merge import merge_field
from sheet import (
    BASELINE_HEADERS,
    BASELINE_SHEET,
    TICKET_HEADERS,
    TICKET_SHEET,
    apply_csv,
    create_workbook,
)
from sync import build_sync_plan, push_ticket_updates, run_sync
from workflow import build_agent_indexes, evaluate_ticket


AGENTS = [
    {"id": 1, "name": "Coordinator A", "role": "Coordinator", "team": "", "reports_to": ""},
    {"id": 2, "name": "Manager A", "role": "Manager", "team": "", "reports_to": ""},
    {"id": 3, "name": "Engineer A", "role": "Engineer", "team": "", "reports_to": "Manager A"},
    {"id": 4, "name": "Finance A", "role": "Finance", "team": "", "reports_to": ""},
]


def server_ticket(**overrides):
    ticket = {
        "id": 101,
        "subject": "Synthetic service ticket",
        "status": 2,
        "engineer_id": 3,
        "manager": "Manager A",
        "purchase_order": None,
        "delivery_note": "NA",
        "work_report": None,
        "invoice": "NA",
    }
    ticket.update(overrides)
    return ticket


def local_ticket(**overrides):
    ticket = {
        "status": "Open",
        "engineer_id": "Engineer A",
        "manager": "Manager A",
        "purchase_order": None,
        "delivery_note": "NA",
        "work_report": None,
        "invoice": "NA",
    }
    ticket.update(overrides)
    return ticket


class FakeClient:
    def __init__(self, ticket, race=None, verify_override=None):
        self.ticket = dict(ticket)
        self.race = race
        self.verify_override = verify_override
        self.put_calls = []

    def get_ticket(self, ticket_id):
        if self.race:
            self.ticket.update(self.race)
            self.race = None
        result = dict(self.ticket)
        if self.verify_override is not None and self.put_calls:
            result.update(self.verify_override)
        return result

    def update_ticket(self, ticket_id, changes):
        self.put_calls.append(dict(changes))
        self.ticket.update(changes)




class FakeServiceClient(FakeClient):
    def __init__(self, agents, ticket, fail_after_put=False):
        super().__init__(ticket)
        self.agents = [dict(agent) for agent in agents]
        self.fail_after_put = fail_after_put

    def get_agents(self):
        return [dict(agent) for agent in self.agents]

    def get_all_tickets(self):
        return [dict(self.ticket)]

    def update_ticket(self, ticket_id, changes):
        super().update_ticket(ticket_id, changes)
        if self.fail_after_put:
            self.fail_after_put = False
            raise RuntimeError("Synthetic connection failure after accepted PUT")


class SyncPlanTests(unittest.TestCase):
    def setUp(self):
        self.engineers = {"engineer a": 3}
        self.managers = {"manager a"}

    def test_local_only_edit_is_planned(self):
        baseline = server_ticket()
        server = server_ticket()
        local = local_ticket(purchase_order="https://example.test/po")

        plan = build_sync_plan(
            {101: local}, {101: baseline}, {101: server},
            self.engineers, self.managers,
        )
        self.assertEqual(
            plan["updates"][101]["purchase_order"],
            "https://example.test/po",
        )

    def test_conflicting_valid_server_change_wins(self):
        baseline = server_ticket(purchase_order="https://example.test/old")
        server = server_ticket(purchase_order="https://example.test/server")
        local = local_ticket(purchase_order="https://example.test/local")

        plan = build_sync_plan(
            {101: local}, {101: baseline}, {101: server},
            self.engineers, self.managers,
        )
        self.assertEqual(len(plan["conflicts"]), 1)
        self.assertEqual(plan["conflicts"][0]["resolution"], "server_wins")
        self.assertFalse(plan["updates"])

    def test_invalid_local_document_is_not_pushed(self):
        baseline = server_ticket()
        server = server_ticket()
        local = local_ticket(purchase_order="not-a-url")

        plan = build_sync_plan(
            {101: local}, {101: baseline}, {101: server},
            self.engineers, self.managers,
        )
        self.assertFalse(plan["updates"])
        self.assertEqual(len(plan["invalid_edits"]), 1)

    def test_legacy_unchanged_value_is_preserved(self):
        baseline = server_ticket(purchase_order="legacy note")
        server = server_ticket(purchase_order="legacy note")
        local = local_ticket(purchase_order="legacy note")

        plan = build_sync_plan(
            {101: local}, {101: baseline}, {101: server},
            self.engineers, self.managers,
        )
        self.assertEqual(len(plan["legacy_data_warnings"]), 1)
        self.assertFalse(plan["updates"])


class SafePushTests(unittest.TestCase):
    def test_update_is_verified(self):
        initial = server_ticket()
        client = FakeClient(initial)
        result = push_ticket_updates(
            client, 101, {"purchase_order": "https://example.test/po"},
            initial, {3}, {"manager a"},
        )
        self.assertEqual(
            result["verified"]["purchase_order"],
            "https://example.test/po",
        )
        self.assertEqual(len(client.put_calls), 1)

    def test_concurrent_change_is_not_overwritten(self):
        initial = server_ticket()
        client = FakeClient(
            initial,
            race={"purchase_order": "https://example.test/server"},
        )
        result = push_ticket_updates(
            client, 101, {"purchase_order": "https://example.test/local"},
            initial, {3}, {"manager a"},
        )
        self.assertIn("purchase_order", result["raced"])
        self.assertFalse(client.put_calls)

    def test_unverified_write_is_reported(self):
        initial = server_ticket()
        client = FakeClient(
            initial,
            verify_override={"purchase_order": "https://example.test/other"},
        )
        result = push_ticket_updates(
            client, 101, {"purchase_order": "https://example.test/po"},
            initial, {3}, {"manager a"},
        )
        self.assertIn("purchase_order", result["verification_failed"])


class WorkbookTests(unittest.TestCase):
    def _workbook(self, path):
        create_workbook(path)
        workbook = load_workbook(path)
        tickets = workbook[TICKET_SHEET]
        reference = workbook["Reference"]
        baseline = workbook[BASELINE_SHEET]

        for agent in AGENTS:
            reference.append([
                agent["id"], agent["name"], agent["role"],
                agent["team"], agent["reports_to"],
            ])

        ticket = server_ticket()
        indexes = build_agent_indexes(AGENTS)
        evaluation = evaluate_ticket(ticket, indexes)
        tickets.append([
            ticket["id"], ticket["subject"], "Open", "Engineer A", "Manager A",
            None, "NA", None, "NA", evaluation["stage"],
            evaluation["action_owner"], "OK",
        ])
        baseline.append([
            ticket["id"], ticket["subject"], 2, 3, "Manager A",
            None, "NA", None, "NA",
        ])
        workbook.save(path)
        workbook.close()

    def test_csv_edit_validates_and_refreshes_workflow(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "tickets.xlsx"
            edits = Path(directory) / "edits.csv"
            self._workbook(path)

            with edits.open("w", newline="", encoding="utf-8") as file:
                writer = csv.writer(file)
                writer.writerow(["Ticket ID", "Column", "Value"])
                writer.writerow([101, "Purchase Order", "https://example.test/po"])

            apply_csv(edits, path)
            workbook = load_workbook(path, data_only=True)
            try:
                sheet = workbook[TICKET_SHEET]
                headers = {cell.value: cell.column for cell in sheet[1]}
                self.assertEqual(
                    sheet.cell(2, headers["Purchase Order"]).value,
                    "https://example.test/po",
                )
                self.assertEqual(
                    sheet.cell(2, headers["Stage"]).value,
                    "Work Report",
                )
                self.assertEqual(
                    sheet.cell(2, headers["Action Owner"]).value,
                    "Engineer A",
                )
                self.assertEqual(workbook["Summary"].cell(2, 1).value, "Engineer A")
            finally:
                workbook.close()


    def test_sync_recovers_when_put_succeeds_but_client_raises(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "tickets.xlsx"
            self._workbook(path)

            workbook = load_workbook(path)
            try:
                sheet = workbook[TICKET_SHEET]
                headers = {cell.value: cell.column for cell in sheet[1]}
                sheet.cell(2, headers["Purchase Order"], "https://example.test/recovered")
                workbook.save(path)
            finally:
                workbook.close()

            client = FakeServiceClient(AGENTS, server_ticket(), fail_after_put=True)
            result = run_sync(path, client=client)

            self.assertEqual(result["push_verified"], 1)
            self.assertEqual(result["push_failed"], 0)
            self.assertEqual(len(result["recovered_exceptions"]), 1)
            self.assertEqual(
                client.ticket["purchase_order"],
                "https://example.test/recovered",
            )

            workbook = load_workbook(path, data_only=True)
            try:
                tickets = workbook[TICKET_SHEET]
                baseline = workbook[BASELINE_SHEET]
                ticket_headers = {cell.value: cell.column for cell in tickets[1]}
                baseline_headers = {cell.value: cell.column for cell in baseline[1]}
                self.assertEqual(
                    tickets.cell(2, ticket_headers["Purchase Order"]).value,
                    "https://example.test/recovered",
                )
                self.assertEqual(
                    baseline.cell(2, baseline_headers["Purchase Order"]).value,
                    "https://example.test/recovered",
                )
            finally:
                workbook.close()

    def test_invalid_document_csv_does_not_modify_workbook(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "tickets.xlsx"
            edits = Path(directory) / "edits.csv"
            self._workbook(path)

            with edits.open("w", newline="", encoding="utf-8") as file:
                writer = csv.writer(file)
                writer.writerow(["Ticket ID", "Column", "Value"])
                writer.writerow([101, "Purchase Order", "not a URL"])

            with self.assertRaises(ValueError):
                apply_csv(edits, path)

            workbook = load_workbook(path, data_only=True)
            try:
                headers = {cell.value: cell.column for cell in workbook[TICKET_SHEET][1]}
                self.assertIsNone(
                    workbook[TICKET_SHEET].cell(2, headers["Purchase Order"]).value
                )
            finally:
                workbook.close()


class UtilityTests(unittest.TestCase):
    def test_generic_three_way_merge(self):
        self.assertEqual(merge_field("old", "server", "local"), ("server", "conflict"))

    def test_agent_names_are_case_insensitive(self):
        indexes = build_agent_indexes(AGENTS)
        self.assertIn("engineer a", indexes["by_name"])
        result = evaluate_ticket(server_ticket(manager="manager a"), indexes)
        self.assertEqual(result["stage"], "Purchase Order")


if __name__ == "__main__":
    unittest.main()
