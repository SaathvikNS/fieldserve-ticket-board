import re

STORE_CODE_PATTERN = re.compile(r"(?<![A-Za-z0-9])[A-Za-z0-9]{6}(?![A-Za-z0-9])")

EMAIL_STORE_CODE_PATTERN = re.compile(
    r"store\.([A-Za-z0-9]{6})@",
    re.IGNORECASE,
)

MAINTENANCE_PATTERN = re.compile(
    r"(?<![A-Za-z])(?:PM|AMC)(?![A-Za-z])",
    re.IGNORECASE,
)

INSTALLATION_PATTERN = re.compile(
    r"(?<![A-Za-z])install(?:ation|ations|ed|ing)?(?![A-Za-z])",
    re.IGNORECASE,
)

SERVICE_CALL_PATTERN = re.compile(
    r"(?<![A-Za-z])(?:faults?|faulty|not[\s_-]+working|complaints?)(?![A-Za-z])",
    re.IGNORECASE,
)

NOISE_PATTERNS = {
    "Newsletter or subscription message": re.compile(
        r"\bnewsletter\b|\bunsubscribe\b",
        re.IGNORECASE,
    ),
    "Promotional or marketing message": re.compile(
        r"\bmarketing campaign\b|\bpromotional offer\b",
        re.IGNORECASE,
    ),
    "Automated notification with no service request": re.compile(
        r"\bautomated alert\b|\bsystem notification\b",
        re.IGNORECASE,
    ),
}


def _is_store_code(value):
    return (
        len(value) == 6
        and value.isalnum()
        and any(char.isalpha() for char in value)
        and any(char.isdigit() for char in value)
    )


def extract_store_code(ticket):
    subject = str(ticket.get("subject") or "")
    email = str(ticket.get("requester_email") or "")

    for match in STORE_CODE_PATTERN.finditer(subject):
        candidate = match.group(0)

        if _is_store_code(candidate):
            return candidate.upper()

    email_match = EMAIL_STORE_CODE_PATTERN.search(email)

    if email_match:
        candidate = email_match.group(1)

        if _is_store_code(candidate):
            return candidate.upper()

    return ""


def classify_job_type(subject):
    subject = str(subject or "")

    if MAINTENANCE_PATTERN.search(subject):
        return "Maintenance"

    if INSTALLATION_PATTERN.search(subject):
        return "Installation"

    if SERVICE_CALL_PATTERN.search(subject):
        return "Service Call"

    return "Other"


def classify_noise(ticket):
    subject = str(ticket.get("subject") or "")

    for reason, pattern in NOISE_PATTERNS.items():
        if pattern.search(subject):
            return True, reason

    return False, ""


def process_ticket(ticket):
    is_noise, noise_reason = classify_noise(ticket)

    return {
        "store_code": extract_store_code(ticket),
        "job_type": classify_job_type(ticket.get("subject")),
        "is_noise": is_noise,
        "noise_reason": noise_reason,
    }
