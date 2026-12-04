import logging
import os
import time
from datetime import datetime, timedelta, timezone
from email.utils import parsedate_to_datetime

import requests
from dotenv import load_dotenv
from requests.auth import HTTPBasicAuth

load_dotenv()

BASE_URL = (os.getenv("FIELDOPS_BASE_URL") or os.getenv("BASE_URL", "")).rstrip("/")
API_KEY = os.getenv("FIELDOPS_API_KEY") or os.getenv("API_KEY")

PAGE_SIZE = 50
MAX_PAGES = 10
MAX_RETRIES = 5
REQUEST_INTERVAL = 1.05

logger = logging.getLogger(__name__)


class FieldServeAPIError(Exception):
    pass


class FieldServeClient:
    def __init__(self):
        if not BASE_URL or not API_KEY:
            raise RuntimeError(
                "FIELDOPS_BASE_URL/FIELDOPS_API_KEY (or BASE_URL/API_KEY) must be configured"
            )

        self.session = requests.Session()
        self.session.auth = HTTPBasicAuth(API_KEY, "x")
        self.session.headers.update(
            {
                "Accept": "application/json",
                "Content-Type": "application/json",
            }
        )

        self.last_request_time = 0.0

    def _request(self, method, endpoint, **kwargs):
        url = f"{BASE_URL}{endpoint}"

        for attempt in range(MAX_RETRIES):
            elapsed = time.monotonic() - self.last_request_time

            if elapsed < REQUEST_INTERVAL:
                time.sleep(REQUEST_INTERVAL - elapsed)

            try:
                response = self.session.request(method, url, timeout=30, **kwargs)
                self.last_request_time = time.monotonic()

            except requests.RequestException:
                if attempt == MAX_RETRIES - 1:
                    raise

                time.sleep(min(2**attempt, 30))
                continue

            if response.status_code == 429:
                retry_after = response.headers.get("Retry-After", "5")

                try:
                    wait = float(retry_after)
                except ValueError:
                    try:
                        retry_date = parsedate_to_datetime(retry_after)
                        wait = max(
                            0, (retry_date - datetime.now(timezone.utc)).total_seconds()
                        )
                    except (TypeError, ValueError):
                        wait = 5

                if attempt == MAX_RETRIES - 1:
                    raise FieldServeAPIError(
                        f"Rate limit persisted after retries: {response.text}"
                    )

                time.sleep(wait)
                continue

            if response.status_code >= 500:
                if attempt == MAX_RETRIES - 1:
                    response.raise_for_status()

                time.sleep(min(2**attempt, 30))
                continue

            response.raise_for_status()

            if response.status_code == 204 or not response.content:
                return None

            return response.json()

        raise FieldServeAPIError(f"Request failed: {method} {endpoint}")

    def get_agents(self):
        data = self._request("GET", "/api/v2/agents")

        if not isinstance(data, list):
            raise FieldServeAPIError("Unexpected agents response format")

        return data

    def get_ticket(self, ticket_id):
        data = self._request("GET", f"/api/v2/tickets/{ticket_id}")

        if not isinstance(data, dict):
            raise FieldServeAPIError(
                f"Unexpected ticket detail response for {ticket_id}"
            )

        return data

    def update_ticket(self, ticket_id, changes):
        if not changes:
            return None

        allowed_fields = {
            "status",
            "engineer_id",
            "manager",
            "purchase_order",
            "delivery_note",
            "work_report",
            "invoice",
        }

        invalid = set(changes) - allowed_fields

        if invalid:
            raise ValueError(f"Invalid writable fields: {invalid}")

        return self._request("PUT", f"/api/v2/tickets/{ticket_id}", json=changes)

    def _fetch_window(self, updated_since=None):
        records = []
        seen_ids = set()

        for page in range(1, MAX_PAGES + 1):
            params = {
                "page": page,
                "per_page": PAGE_SIZE,
            }

            if updated_since is not None:
                params["updated_since"] = updated_since

            batch = self._request("GET", "/api/v2/tickets", params=params)

            if not isinstance(batch, list):
                raise FieldServeAPIError("Unexpected ticket-list response format")

            for ticket in batch:
                ticket_id = ticket.get("id")

                if ticket_id is None:
                    raise FieldServeAPIError("Ticket without ID received")

                if ticket_id not in seen_ids:
                    records.append(ticket)
                    seen_ids.add(ticket_id)

            if len(batch) < PAGE_SIZE:
                return records, False

        return records, True

    def get_all_tickets(self):
        all_tickets = {}
        updated_since = None
        previous_cursor = None

        while True:
            window, saturated = self._fetch_window(updated_since)

            for ticket in window:
                all_tickets[ticket["id"]] = ticket

            if not saturated:
                break

            if not window:
                raise FieldServeAPIError("Saturated ticket window returned no records")

            latest = max(ticket["updated_at"] for ticket in window)

            if latest == previous_cursor or latest == updated_since:
                raise FieldServeAPIError(
                    "Cannot advance pagination cursor. "
                    "More than 500 tickets may share the same timestamp."
                )

            previous_cursor = updated_since
            updated_since = latest

        return list(all_tickets.values())
