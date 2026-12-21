"""
bounce_scraper_2.py
-----------------
Reads a .pst file exported from Outlook, identifies bounce-back / NDR
messages, extracts the failed recipient address and bounce reason,
and writes one row per bounce to a CSV.

Columns: email_address, bounce_date, reason_category, reason_raw

Requirements:
    pip install libpff-python

Usage:
    python bounce_scraper.py "C:\\path\\to\\export.pst"
    python bounce_scraper.py "C:\\path\\to\\export.pst" your@email.com
"""

import csv
import email
import re
import sys
import pypff
from html.parser import HTMLParser
from pathlib import Path

# ─────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────

OUTPUT_CSV = "bounced_emails_2.csv"

# ─────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────

EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")

BOUNCE_KEYWORDS = [
    "undeliverable", "delivery failed", "delivery failure",
    "mail delivery", "returned mail", "non-delivery",
    "failure notice", "unable to deliver", "bounce", "ndr",
]

NDR_HEADERS = [
    "x-failed-recipients", "final-recipient",
    "x-original-to", "original-recipient",
]

NOISE_LOCALS = {"postmaster", "mailer-daemon", "noreply", "no-reply", "abuse"}

NOISE_DOMAIN_FRAGMENTS = [
    "prod.outlook.com", "namprd", "eurprd", "apcprd",
    "protection.outlook.com", "mail.protection.outlook.com",
]

# Matches the failed address in Microsoft HTML NDR bodies
RECIPIENT_CONTEXT_RE = re.compile(
    r"(?:following recipients?|failed recipients?|undeliverable to|"
    r"could not be delivered to|delivery failed to|couldn't deliver[^:]*to"
    r"|message to)\W{0,30}?([a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,})",
    re.IGNORECASE,
)

# Extracts reason text from bounce bodies
REASON_PATTERNS = [
    re.compile(r"(5\d\d\s+\d\.\d\.\d[^\n\r]{0,120})", re.IGNORECASE),
    re.compile(r"reason[^\w]{0,10}:?\s*(.{10,120}?)(?:\.|$)", re.IGNORECASE | re.MULTILINE),
    re.compile(r"(mailbox[^\n\r]{0,80}|user unknown[^\n\r]{0,80}|"
               r"account[^\n\r]{0,80}does not exist[^\n\r]{0,40}|"
               r"domain[^\n\r]{0,80}not found[^\n\r]{0,40}|"
               r"recipients? wasn.t found[^\n\r]{0,80}|"
               r"couldn.t deliver[^\n\r]{0,80}|"
               r"address rejected[^\n\r]{0,80}|"
               r"permanent error[^\n\r]{0,80}|"
               r"given up[^\n\r]{0,80})", re.IGNORECASE),
]

CATEGORY_MAP = [
    (re.compile(r"does not exist|no such user|unknown user|user unknown|"
                r"invalid address|bad destination|address rejected|"
                r"recipient rejected|5\.1\.1|5\.1\.0", re.I), "Invalid address"),
    (re.compile(r"mailbox full|over quota|quota exceeded|"
                r"storage limit|5\.2\.2", re.I),               "Mailbox full"),
    (re.compile(r"domain.{0,20}not found|domain.{0,20}does not exist|"
                r"no such domain|host not found|5\.1\.2", re.I),"Domain not found"),
    (re.compile(r"blocked|blacklist|spam|policy|rejected by|"
                r"5\.7\.", re.I),                               "Blocked / policy"),
    (re.compile(r"permanent error|given up|wasn.t found|couldn.t find|"
                r"not found|unavailable|undeliverable", re.I),  "Address not found"),
    (re.compile(r"timeout|connection|refused|relay", re.I),     "Server / connection error"),
]


# ─────────────────────────────────────────────
# TEXT EXTRACTION
# ─────────────────────────────────────────────

class HTMLStripper(HTMLParser):
    def __init__(self):
        super().__init__()
        self.parts = []

    def handle_data(self, data):
        stripped = data.strip()
        if stripped:
            self.parts.append(stripped)

    def get_text(self):
        return " ".join(self.parts)


def strip_html(html: str) -> str:
    stripper = HTMLStripper()
    try:
        stripper.feed(html)
        return stripper.get_text()
    except Exception:
        return re.sub(r"<[^>]+>", " ", html)


def strip_rtf(rtf: str) -> str:
    """
    Extract plain text from RTF by removing control words and braces.
    Handles the simple RTF format that Outlook uses to wrap Yahoo NDRs.
    """
    # Replace \line and \par with newlines for readability
    text = re.sub(r"\\line\b|\\par\b", "\n", rtf)
    # Remove all other RTF control words (backslash + letters + optional number)
    text = re.sub(r"\\[a-zA-Z]+\-?\d*\s?", "", text)
    # Remove RTF groups and braces
    text = re.sub(r"[{}]", "", text)
    # Collapse whitespace
    text = re.sub(r"\n{3,}", "\n\n", text).strip()
    return text


# ─────────────────────────────────────────────
# NOISE FILTERING
# ─────────────────────────────────────────────

def is_noise_address(addr: str) -> bool:
    local, _, domain = addr.partition("@")
    if local in NOISE_LOCALS:
        return True
    if any(frag in domain for frag in NOISE_DOMAIN_FRAGMENTS):
        return True
    if len(local) > 40 and re.fullmatch(r"[a-f0-9]+", local):
        return True
    return False


def is_bounce(subject: str, headers_text: str) -> bool:
    if any(kw in (subject or "").lower() for kw in BOUNCE_KEYWORDS):
        return True
    h = (headers_text or "").lower()
    if "content-type: multipart/report" in h:
        return True
    if any(hdr in h for hdr in NDR_HEADERS):
        return True
    return False


# ─────────────────────────────────────────────
# ADDRESS EXTRACTION
# ─────────────────────────────────────────────

def extract_address(headers_text: str, body_text: str, html_body: str,
                    rtf_body: str, owner_email: str) -> str:
    candidates = []

    # Pass 1: structured NDR headers
    if headers_text:
        parsed = email.message_from_string("From: x\r\n" + headers_text)
        for h in NDR_HEADERS:
            val = parsed.get(h, "") or ""
            candidates.extend(EMAIL_RE.findall(val))

    # Pass 2: plain text body
    if not candidates and body_text:
        candidates.extend(EMAIL_RE.findall(body_text))

    # Pass 3: context-aware HTML scan (Microsoft NDR format)
    if not candidates and html_body:
        stripped = strip_html(html_body)
        context_hits = RECIPIENT_CONTEXT_RE.findall(stripped)
        if context_hits:
            candidates.extend(context_hits)
        else:
            candidates.extend(EMAIL_RE.findall(stripped))

    # Pass 4: RTF body — Yahoo MAILER-DAEMON format
    # The address appears on a "To: address@domain.com" line in the RTF
    if not candidates and rtf_body:
        rtf_text = strip_rtf(rtf_body)
        # Look for explicit "To:" line first (most reliable in Yahoo NDRs)
        to_match = re.search(
            r"^To:\s*([a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,})",
            rtf_text, re.MULTILINE
        )
        if to_match:
            candidates.append(to_match.group(1))
        else:
            candidates.extend(EMAIL_RE.findall(rtf_text))

    # Filter noise and owner
    owner = (owner_email or "").lower().strip()
    for addr in candidates:
        addr = addr.lower().strip()
        if addr == owner:
            continue
        if is_noise_address(addr):
            continue
        return addr

    return ""


# ─────────────────────────────────────────────
# REASON EXTRACTION
# ─────────────────────────────────────────────

def extract_reason(body_text: str, html_body: str, rtf_body: str) -> tuple:
    """Return (reason_raw, reason_category)."""
    # Build the best available plain text to search
    if body_text.strip():
        text = body_text
    elif html_body:
        text = strip_html(html_body)
    elif rtf_body:
        text = strip_rtf(rtf_body)
    else:
        text = ""

    reason_raw = ""
    for pattern in REASON_PATTERNS:
        m = pattern.search(text)
        if m:
            reason_raw = m.group(1).strip()[:200]
            break

    if not reason_raw:
        reason_raw = "No reason extracted"

    reason_category = "Other"
    for cat_pattern, label in CATEGORY_MAP:
        if cat_pattern.search(reason_raw) or cat_pattern.search(text[:500]):
            reason_category = label
            break

    return reason_raw, reason_category


def get_date(msg) -> str:
    try:
        dt = msg.get_delivery_time()
        return dt.strftime("%Y-%m-%d %H:%M:%S") if dt else "unknown"
    except Exception:
        return "unknown"


# ─────────────────────────────────────────────
# PST TRAVERSAL
# ─────────────────────────────────────────────

def walk_folder(folder, rows: list, stats: dict, owner_email: str) -> None:
    for i in range(folder.number_of_sub_messages):
        msg = folder.get_sub_message(i)
        stats["total"] += 1

        subject      = msg.subject or ""
        headers_text = msg.transport_headers or ""
        body_text    = msg.plain_text_body or ""
        html_body    = msg.html_body or ""
        rtf_body     = msg.rtf_body or ""

        if isinstance(body_text, bytes):
            body_text = body_text.decode(errors="replace")
        if isinstance(headers_text, bytes):
            headers_text = headers_text.decode(errors="replace")
        if isinstance(html_body, bytes):
            html_body = html_body.decode(errors="replace")
        if isinstance(rtf_body, bytes):
            rtf_body = rtf_body.decode(errors="replace")

        if not is_bounce(subject, headers_text):
            continue

        stats["bounces"] += 1
        date_str = get_date(msg)

        address = extract_address(
            headers_text, body_text, html_body, rtf_body, owner_email
        )
        reason_raw, reason_category = extract_reason(body_text, html_body, rtf_body)

        if address:
            stats["found"] += 1
            print(f"  [bounce]  {date_str}  {address:<45}  {reason_category}")
        else:
            stats["no_addr"] += 1
            print(f"  [no addr] {date_str}  subject: {subject[:60]!r}")

        rows.append({
            "email_address":   address if address else "(not extracted)",
            "bounce_date":     date_str,
            "reason_category": reason_category,
            "reason_raw":      reason_raw,
        })

    for i in range(folder.number_of_sub_folders):
        sub = folder.get_sub_folder(i)
        print(f"  [folder] {sub.name}")
        walk_folder(sub, rows, stats, owner_email)


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────

def main():
    if len(sys.argv) < 2:
        sys.exit(
            'Usage: python bounce_scraper.py "C:\\path\\to\\export.pst" [your@email.com]\n'
            'Example: python bounce_scraper.py bounces.pst daniel.melia@manhattan.edu'
        )

    pst_path = Path(sys.argv[1])
    if not pst_path.exists():
        sys.exit(f"ERROR: File not found: {pst_path}")

    owner_email = ""
    if len(sys.argv) >= 3:
        owner_email = sys.argv[2].lower().strip()
    else:
        stem = pst_path.stem
        if "@" in stem:
            owner_email = stem.lower().strip()

    if owner_email:
        print(f"Owner address (excluded from output): {owner_email}\n")

    print(f"Opening PST: {pst_path} …\n")

    pff_file = pypff.file()
    pff_file.open(str(pst_path))
    root = pff_file.get_root_folder()

    rows = []
    stats = {"total": 0, "bounces": 0, "found": 0, "no_addr": 0}

    walk_folder(root, rows, stats, owner_email)
    pff_file.close()

    rows.sort(key=lambda r: (
        r["email_address"] == "(not extracted)",
        r["email_address"],
        r["bounce_date"],
    ))

    output_path = pst_path.parent / OUTPUT_CSV
    print(f"\nWriting results to: {output_path} …")

    with open(output_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f, fieldnames=["email_address", "bounce_date", "reason_category", "reason_raw"]
        )
        writer.writeheader()
        writer.writerows(rows)

    print(f"\n✓ Done.")
    print(f"  Messages scanned        : {stats['total']}")
    print(f"  Bounces detected        : {stats['bounces']}")
    print(f"  Addresses extracted     : {stats['found']}")
    print(f"  Addresses not extracted : {stats['no_addr']}")
    print(f"  CSV rows written        : {len(rows)}")
    print(f"  Output                  : {output_path.resolve()}")


if __name__ == "__main__":
    main()