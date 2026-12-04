from urllib.parse import urlparse

STATUS_LABELS = {
    2: "Open",
    3: "Pending",
    4: "Resolved",
    5: "Closed",
}

DOCUMENT_FIELDS = (
    "purchase_order",
    "delivery_note",
    "work_report",
    "invoice",
)


def is_valid_url(value):
    if not isinstance(value, str):
        return False

    try:
        parsed = urlparse(value.strip())
        return (
            parsed.scheme.lower() in {"http", "https"}
            and bool(parsed.hostname)
            and not any(character.isspace() for character in value)
        )
    except ValueError:
        return False


def document_is_complete(value, allow_na=False):
    if allow_na and isinstance(value, str) and value.strip().upper() == "NA":
        return True
    return is_valid_url(value)


def build_agent_indexes(agents):
    by_id = {}
    by_name = {}

    for agent in agents:
        agent_id = agent.get("id")
        name = agent.get("name")
        role = agent.get("role")
        if agent_id is None or not isinstance(name, str) or not name.strip():
            continue
        if not isinstance(role, str) or not role.strip():
            continue
        normalized_name = name.strip().casefold()
        by_id[agent_id] = agent
        by_name[normalized_name] = agent

    coordinators = sorted(
        (
            agent for agent in agents
            if str(agent.get("role") or "").strip().casefold() == "coordinator"
        ),
        key=lambda agent: str(agent.get("name") or "").casefold(),
    )
    finance_agents = sorted(
        (
            agent for agent in agents
            if str(agent.get("role") or "").strip().casefold() == "finance"
        ),
        key=lambda agent: str(agent.get("name") or "").casefold(),
    )
    managers = {
        str(agent["name"]).strip().casefold()
        for agent in agents
        if agent.get("name")
        and str(agent.get("role") or "").strip().casefold() == "manager"
    }

    return {
        "by_id": by_id,
        "by_name": by_name,
        "coordinators": coordinators,
        "finance": finance_agents[0]["name"] if finance_agents else "",
        "managers": managers,
    }


def calculate_stage(ticket, indexes):
    ticket_id = int(ticket["id"])
    coordinators = indexes["coordinators"]
    if not coordinators:
        raise ValueError("No coordinators found in agent roster")

    coordinator = coordinators[ticket_id % len(coordinators)]
    manager = str(ticket.get("manager") or "").strip()
    engineer_id = ticket.get("engineer_id")
    engineer = indexes["by_id"].get(engineer_id)
    finance = indexes["finance"]

    engineer_name = (
        engineer["name"]
        if engineer
        else (f"Unknown engineer ({engineer_id})" if engineer_id is not None else "")
    )

    steps = [
        (bool(manager), "Assign Manager", coordinator["name"]),
        (engineer_id is not None, "Assign Engineer", manager),
        (document_is_complete(ticket.get("purchase_order")), "Purchase Order", manager),
        (
            document_is_complete(ticket.get("delivery_note"), allow_na=True),
            "Delivery Note",
            finance,
        ),
        (document_is_complete(ticket.get("work_report")), "Work Report", engineer_name),
        (
            document_is_complete(ticket.get("invoice"), allow_na=True),
            "Invoice",
            finance,
        ),
    ]

    for completed, stage, owner in steps:
        if not completed:
            return stage, owner
    return "Done", ""


def calculate_integrity(ticket, indexes):
    warnings = []
    status = ticket.get("status")
    manager = str(ticket.get("manager") or "").strip()
    engineer_id = ticket.get("engineer_id")
    engineer = indexes["by_id"].get(engineer_id)

    if status not in STATUS_LABELS:
        warnings.append(f"Unknown status code: {status}")

    if not manager:
        warnings.append("Missing manager")
    elif manager.casefold() not in indexes["managers"]:
        warnings.append(f"Unknown manager: {manager}")

    if engineer_id is None:
        warnings.append("Missing engineer")
    elif engineer is None:
        warnings.append(f"Unknown engineer ID: {engineer_id}")

    if engineer and manager:
        reports_to = str(engineer.get("reports_to") or "").strip()
        if reports_to and reports_to.casefold() != manager.casefold():
            warnings.append(
                f"Engineer reports to {reports_to}, not assigned manager {manager}"
            )

    for field in DOCUMENT_FIELDS:
        value = ticket.get(field)
        allow_na = field in {"delivery_note", "invoice"}

        if isinstance(value, str) and value.strip().upper() == "NA" and not allow_na:
            warnings.append(f"{field}: NA is not allowed")
        elif value and not document_is_complete(value, allow_na=allow_na):
            warnings.append(f"{field}: invalid document value")

    stage, _ = calculate_stage(ticket, indexes)
    if status == 5 and stage != "Done":
        warnings.append(f"Closed ticket has incomplete workflow: {stage}")
    if status == 4 and not document_is_complete(ticket.get("work_report")):
        warnings.append("Resolved ticket has no valid work report")

    return warnings


def evaluate_ticket(ticket, indexes):
    stage, owner = calculate_stage(ticket, indexes)
    return {
        "stage": stage,
        "action_owner": owner,
        "status_label": STATUS_LABELS.get(
            ticket.get("status"), f"Unknown ({ticket.get('status')})"
        ),
        "integrity_flags": calculate_integrity(ticket, indexes),
    }
