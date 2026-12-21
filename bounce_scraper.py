"""
bounce_scraper.py
-----------------
Reads a .pst file exported from Outlook, identifies bounce-back / NDR
(Non-Delivery Report) messages, extracts the failed recipient addresses,
and writes every occurrence to a CSV — so you can track frequency.

Requirements:
    pip install libpff-python

Usage:
    python bounce_scraper.py path/to/your/export.pst [your@email.com]

The second argument (your own email address) is optional but recommended —
it prevents your address from appearing in the output.
"""

import csv
import email
import re
import sys
from collections import defaultdict
from html.parser import HTMLParser
from pathlib import Path
import pypff

# ─────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────

OUTPUT_CSV = "bounced_emails.csv"

# ─────────────────────────────────────────────
# FILTERS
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

# Locals that are always system/noise accounts
NOISE_LOCALS = {"postmaster", "mailer-daemon", "noreply", "no-reply", "abuse"}

# Domain fragments that identify internal Exchange routing addresses
NOISE_DOMAIN_FRAGMENTS = [
    "prod.outlook.com", "namprd", "eurprd", "apcprd",
    "protection.outlook.com", "mail.protection.outlook.com",
]

# Patterns that identify the failed address in Yahoo/generic NDR HTML bodies
# e.g. "unable to deliver your message to the following address: foo@bar.com"
FAILED_ADDR_CONTEXT_RE = re.compile(
    r"(?:following address|failed recipient|undeliverable to|"
    r"could not be delivered to|delivery failed to|"
    r"message to)\W{0,30}?([a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,})",
    re.IGNORECASE,
)


class HTMLStripper(HTMLParser):
    def __init__(self):
        super().__init__()
        self.parts = []

    def handle_data(self, data):
        self.parts.append(data)

    def get_text(self):
        return " ".join(self.parts)


def strip_html(html: str) -> str:
    stripper = HTMLStripper()
    try:
        stripper.feed(html)
        return stripper.get_text()
    except Exception:
        return re.sub(r"<[^>]+>", " ", html)


def is_noise_address(addr: str) -> bool:
    """Return True if the address is a system/routing artifact to discard."""
    local, _, domain = addr.partition("@")
    if local in NOISE_LOCALS:
        return True
    if any(frag in domain for frag in NOISE_DOMAIN_FRAGMENTS):
        return True
    # Exchange-generated message IDs used as addresses are very long hex strings
    if len(local) > 40 and re.fullmatch(r"[0-9a-f]+", local):
        return True
    return False


def is_bounce(subject: str, headers_text: str) -> bool:
    subj_lower = (subject or "").lower()
    if any(kw in subj_lower for kw in BOUNCE_KEYWORDS):
        return True
    if "content-type: multipart/report" in (headers_text or "").lower():
        return True
    if any(h in (headers_text or "").lower() for h in NDR_HEADERS):
        return True
    return False


def extract_addresses(headers_text: str, body_text: str, html_body: str) -> list:
    found = []

    # Pass 1: structured NDR headers
    if headers_text:
        parsed = email.message_from_string("From: x\r\n" + headers_text)
        for h in NDR_HEADERS:
            val = parsed.get(h, "")
            if val:
                found.extend(EMAIL_RE.findall(val))

    # Pass 2: plain text body
    if not found and body_text:
        found.extend(EMAIL_RE.findall(body_text))

    # Pass 3: HTML body — context-aware extraction first (e.g. Yahoo NDRs),
    # then fall back to full stripped-text scan
    if not found and html_body:
        stripped = strip_html(html_body)

        # Try context-aware pattern first (much lower false-positive rate)
        context_matches = FAILED_ADDR_CONTEXT_RE.findall(stripped)
        if context_matches:
            found.extend(context_matches)
        else:
            # Fall back to scanning all addresses in the stripped text
            found.extend(EMAIL_RE.findall(stripped))

    return found


def clean_addresses(raw: list, owner_email: str) -> list:
    """Deduplicate, remove noise, and remove the PST owner's own address."""
    seen = set()
    clean = []
    owner = (owner_email or "").lower().strip()
    for addr in raw:
        addr = addr.lower().strip()
        if addr == owner:
            continue
        if is_noise_address(addr):
            continue
        if addr in seen:
            continue
        seen.add(addr)
        clean.append(addr)
    return clean


# ─────────────────────────────────────────────
# PST TRAVERSAL
# ─────────────────────────────────────────────

def walk_folder(folder, bounce_log: dict, stats: dict, owner_email: str) -> None:
    for i in range(folder.number_of_sub_messages):
        msg = folder.get_sub_message(i)
        stats["total"] += 1

        subject      = msg.subject or ""
        headers_text = msg.transport_headers or ""
        body_text    = msg.plain_text_body or ""
        html_body    = msg.html_body or ""

        if isinstance(body_text, bytes):
            body_text = body_text.decode(errors="replace")
        if isinstance(headers_text, bytes):
            headers_text = headers_text.decode(errors="replace")
        if isinstance(html_body, bytes):
            html_body = html_body.decode(errors="replace")

        if not is_bounce(subject, headers_text):
            continue

        stats["bounces"] += 1

        if stats["bounces"] <= 3:
            print(f"\n===== DEBUG: BOUNCE {stats['bounces']} =====")
            print(f"--- SUBJECT ---")
            print(subject)
            print(f"--- STRIPPED HTML ---")
            from html.parser import HTMLParser
            class S(HTMLParser):
                def __init__(self): super().__init__(); self.parts = []
                def handle_data(self, d): self.parts.append(d)
            p = S(); p.feed(html_body)
            stripped = " ".join(p.parts)
            print(stripped[:2000])
            print(f"--- PLAIN TEXT ---")
            print(body_text[:2000])
            print(f"===== END DEBUG {stats['bounces']} =====\n")
            if "mailer-daemon@yahoo" in (headers_text or "").lower() and not stats.get("yahoo_debug_done"):
                stats["yahoo_debug_done"] = True
                print("\n===== DEBUG: FULL RTF BODY =====")
                rtf = msg.rtf_body or b""
                if isinstance(rtf, bytes):
                    rtf = rtf.decode(errors="replace")
                print(rtf[:3000])
                print("===== END DEBUG =====")
                sys.exit("Stopping after Yahoo RTF debug.")

        dt = msg.get_delivery_time()
        date_str = dt.strftime("%Y-%m-%d %H:%M:%S") if dt else "unknown"

        raw_addrs = extract_addresses(headers_text, body_text, html_body)
        addrs = clean_addresses(raw_addrs, owner_email)

        if addrs:
            for addr in addrs:
                bounce_log[addr].append(date_str)
            print(f"  [bounce] {date_str}  →  {', '.join(addrs)}")
        else:
            stats["no_addr"] += 1
            print(f"  [no addr] {date_str}  subject: {subject[:60]!r}")

    for i in range(folder.number_of_sub_folders):
        sub = folder.get_sub_folder(i)
        print(f"  [folder] {sub.name}")
        walk_folder(sub, bounce_log, stats, owner_email)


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

    # Owner email can be passed as second argument or inferred from PST filename
    owner_email = ""
    if len(sys.argv) >= 3:
        owner_email = sys.argv[2].lower().strip()
    else:
        # PST is often named after the mailbox e.g. daniel.melia@manhattan.edu.pst
        stem = pst_path.stem
        if "@" in stem:
            owner_email = stem.lower().strip()

    if owner_email:
        print(f"Owner address (will be excluded): {owner_email}")

    print(f"Opening PST: {pst_path} …\n")

    pff_file = pypff.file()
    pff_file.open(str(pst_path))
    root = pff_file.get_root_folder()

    bounce_log = defaultdict(list)
    stats = {"total": 0, "bounces": 0, "no_addr": 0}

    walk_folder(root, bounce_log, stats, owner_email)
    pff_file.close()

    # ── Write CSV ──
    output_path = pst_path.parent / OUTPUT_CSV
    print(f"\nWriting results to: {output_path} …")

    rows = []
    for addr, dates in bounce_log.items():
        for d in sorted(dates):
            rows.append({
                "email_address": addr,
                "bounce_date":   d,
                "total_bounces": len(dates),
            })

    rows.sort(key=lambda r: (r["email_address"], r["bounce_date"]))

    with open(output_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f, fieldnames=["email_address", "bounce_date", "total_bounces"]
        )
        writer.writeheader()
        writer.writerows(rows)

    print(f"\n✓ Done.")
    print(f"  Messages scanned       : {stats['total']}")
    print(f"  Bounces detected       : {stats['bounces']}")
    print(f"  Bounces missing address: {stats['no_addr']}")
    print(f"  Unique addresses found : {len(bounce_log)}")
    print(f"  CSV rows written       : {len(rows)}")
    print(f"  Output                 : {output_path.resolve()}")


if __name__ == "__main__":
    main()