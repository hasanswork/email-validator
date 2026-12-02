#!/usr/bin/env python3
"""
Free email list validator engine.

Checks every address in an Excel/CSV file through several layers and writes a
cleaned workbook so only deliverable addresses reach your bulk-sending system.

Layers (all free, no paid API):
  1. Cleanup      - trims spaces, "mailto:", <brackets>, quotes; lowercases
  2. Syntax       - RFC-style rules (length, dots, allowed characters, TLD)
  3. Duplicates   - same address seen earlier in the file
  4. Typo domains - gmial.com, hotmial.com, yahooo.com ... (suggests the fix)
  5. Disposable   - mailinator, 10minutemail, guerrillamail ...
  6. Role / no-reply - noreply@ is rejected, info@/admin@ etc. flagged risky
  7. DNS / MX     - domain must exist and accept mail (MX or A record)
  8. SMTP mailbox - OPTIONAL (--smtp): asks the mail server whether the mailbox
                    exists, without sending any email. Also detects catch-all
                    domains. Needs outbound port 25 (often blocked on home ISPs).

Result per address: VALID / RISKY / INVALID, with the reason.

Usage:
  python validate_emails.py input.xlsx
  python validate_emails.py input.xlsx --smtp
  python validate_emails.py input.xlsx --column "Email Address" --sheet Sheet1
"""

import argparse
import csv
import os
import random
import re
import smtplib
import socket
import string
import sys
import time
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed

try:
    import dns.resolver
    import dns.exception
except ImportError:
    sys.exit("Missing dependency: pip install dnspython")
try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
except ImportError:
    sys.exit("Missing dependency: pip install openpyxl")

HERE = os.path.dirname(os.path.abspath(__file__))

VALID, RISKY, INVALID = "VALID", "RISKY", "INVALID"

# --------------------------------------------------------------------------- #
# Reference data
# --------------------------------------------------------------------------- #

# Common disposable / temporary-mail domains. Add more in disposable_domains.txt
DISPOSABLE_DOMAINS = {
    "mailinator.com", "mailinator.net", "mailinator2.com", "10minutemail.com",
    "10minutemail.net", "10minemail.com", "guerrillamail.com", "guerrillamail.net",
    "guerrillamail.org", "guerrillamail.biz", "guerrillamail.de", "sharklasers.com",
    "grr.la", "guerrillamailblock.com", "pokemail.net", "spam4.me", "yopmail.com",
    "yopmail.net", "yopmail.fr", "cool.fr.nf", "jetable.fr.nf", "nospam.ze.tc",
    "trashmail.com", "trashmail.net", "trashmail.de", "trashmail.me", "trash-mail.com",
    "tempmail.com", "temp-mail.org", "temp-mail.io", "tempmail.net", "tempmailo.com",
    "tempmail.dev", "tempr.email", "tempinbox.com", "throwawaymail.com",
    "throwam.com", "getnada.com", "nada.email", "dispostable.com", "maildrop.cc",
    "mailnesia.com", "mailcatch.com", "mintemail.com", "mohmal.com", "fakeinbox.com",
    "fakemail.net", "emailondeck.com", "spamgourmet.com", "spambox.us", "spamex.com",
    "mytemp.email", "mailpoof.com", "burnermail.io", "33mail.com", "anonbox.net",
    "discard.email", "discardmail.com", "dropmail.me", "emailfake.com",
    "emailtemporanea.net", "fakemailgenerator.com", "harakirimail.com", "inboxkitten.com",
    "incognitomail.org", "mail-temp.com", "mailforspam.com", "mailtemp.net",
    "moakt.com", "mt2015.com", "mvrht.com", "nwytg.net", "owlymail.com", "spamdecoy.net",
    "tmail.ws", "tmails.net", "tmpmail.org", "tmpmail.net", "wegwerfmail.de",
    "wegwerfmail.net", "einrot.com", "byom.de", "trbvm.com", "kasmail.com",
    "getairmail.com", "airmail.cc", "mailbox52.ga", "luxusmail.org", "linshiyouxiang.net",
    "minuteinbox.com", "emailnax.com", "zetmail.com", "vomoto.com", "boximail.com",
    "fexpost.com", "fextemp.com", "1secmail.com", "1secmail.net", "1secmail.org",
    "esiix.com", "wwjmp.com", "xojxe.com", "yoggm.com", "rteet.com", "dpptd.com",
    "laafd.com", "txcct.com", "spymail.one", "tempail.com", "guerrillamail.info",
    "mailinater.com", "mailinator.org", "sogetthis.com", "spamherelots.com",
    "thisisnotmyrealemail.com", "binkmail.com", "bobmail.info", "chammy.info",
    "devnullmail.com", "letthemeatspam.com", "mailin8r.com", "safetymail.info",
    "suremail.info", "tradermail.info", "veryrealemail.com", "zippymail.info",
    "emltmp.com", "cuvox.de", "dayrep.com", "einrot.de", "fleckens.hu", "gustr.com",
    "jourrapide.com", "rhyta.com", "superrito.com", "teleworm.us", "armyspy.com",
}

# Typo -> correct domain
TYPO_DOMAINS = {
    "gmial.com": "gmail.com", "gmai.com": "gmail.com", "gamil.com": "gmail.com",
    "gmal.com": "gmail.com", "gmail.co": "gmail.com", "gmail.con": "gmail.com",
    "gmail.cm": "gmail.com", "gmail.om": "gmail.com", "gmaill.com": "gmail.com",
    "gmail.comm": "gmail.com", "gmaul.com": "gmail.com", "gnail.com": "gmail.com",
    "gmail.cim": "gmail.com", "gmail.vom": "gmail.com", "gmail.xom": "gmail.com",
    "gmali.com": "gmail.com", "gmeil.com": "gmail.com", "gimail.com": "gmail.com",
    "gemail.com": "gmail.com", "gmail.c": "gmail.com", "gmail.net": "gmail.com",
    "gmsil.com": "gmail.com", "gmil.com": "gmail.com", "gmail.coom": "gmail.com",
    "hotmial.com": "hotmail.com", "hotmai.com": "hotmail.com", "hotmal.com": "hotmail.com",
    "hotmil.com": "hotmail.com", "hotmail.co": "hotmail.com", "hotmail.con": "hotmail.com",
    "hotamil.com": "hotmail.com", "homail.com": "hotmail.com", "hormail.com": "hotmail.com",
    "hotmaill.com": "hotmail.com", "hptmail.com": "hotmail.com",
    "yaho.com": "yahoo.com", "yahooo.com": "yahoo.com", "yahoo.co": "yahoo.com",
    "yahoo.con": "yahoo.com", "yhoo.com": "yahoo.com", "yahho.com": "yahoo.com",
    "yaoo.com": "yahoo.com", "yahoo.cm": "yahoo.com", "yahool.com": "yahoo.com",
    "outlok.com": "outlook.com", "outlook.co": "outlook.com", "outlook.con": "outlook.com",
    "outllook.com": "outlook.com", "otlook.com": "outlook.com", "outloo.com": "outlook.com",
    "iclod.com": "icloud.com", "icloud.co": "icloud.com", "icoud.com": "icloud.com",
    "icluod.com": "icloud.com", "icloud.con": "icloud.com",
    "aol.co": "aol.com", "aol.con": "aol.com", "aoll.com": "aol.com",
    "live.co": "live.com", "live.con": "live.com",
    "protonmail.co": "protonmail.com", "protonmal.com": "protonmail.com",
}

# Local parts that are never a person
NO_REPLY_LOCALS = {
    "noreply", "no-reply", "no_reply", "donotreply", "do-not-reply", "do_not_reply",
    "mailer-daemon", "postmaster", "bounce", "bounces", "devnull", "null",
}

# Shared / role inboxes: deliverable, but higher complaint & bounce risk
ROLE_LOCALS = {
    "admin", "administrator", "info", "information", "support", "help", "helpdesk",
    "sales", "contact", "contactus", "office", "hello", "hr", "jobs", "careers",
    "billing", "accounts", "accounting", "finance", "marketing", "webmaster",
    "hostmaster", "abuse", "security", "root", "team", "enquiries", "enquiry",
    "inquiries", "service", "customerservice", "feedback", "newsletter", "media",
    "press", "legal", "compliance", "it", "tech", "privacy", "all", "everyone",
    "staff", "mail", "email", "test", "example",
}

# Placeholder / junk values commonly found in CRM/DMS exports
JUNK_DOMAINS = {
    "example.com", "example.org", "example.net", "test.com", "test.test",
    "domain.com", "email.com", "mail.test", "localhost", "invalid", "none.com",
    "na.com", "nomail.com", "noemail.com", "abc.com", "xyz.com", "asdf.com",
    "sample.com", "yourdomain.com", "company.com",
}

LOCAL_RE = re.compile(r"^[a-z0-9!#$%&'*+/=?^_`{|}~-]+(\.[a-z0-9!#$%&'*+/=?^_`{|}~-]+)*$")
LABEL_RE = re.compile(r"^(?!-)[a-z0-9-]{1,63}(?<!-)$")
TLD_RE = re.compile(r"^(xn--[a-z0-9-]{2,59}|[a-z]{2,63})$")
SPLIT_RE = re.compile(r"[;,\s/|]+")


def load_extra_disposable():
    path = os.path.join(HERE, "disposable_domains.txt")
    if os.path.exists(path):
        with open(path, encoding="utf-8") as fh:
            for line in fh:
                d = line.strip().lower()
                if d and not d.startswith("#"):
                    DISPOSABLE_DOMAINS.add(d)


# --------------------------------------------------------------------------- #
# Layer 1-6: offline checks
# --------------------------------------------------------------------------- #

def clean_email(raw):
    s = str(raw).strip()
    s = s.replace("​", "").replace("\xa0", "")
    if s.lower().startswith("mailto:"):
        s = s[7:]
    # "John Doe <john@x.com>" -> john@x.com
    m = re.search(r"<([^<>]+@[^<>]+)>", s)
    if m:
        s = m.group(1)
    s = s.strip(" \t\r\n\"'`<>()[]{},;:.")
    return s.lower()


def check_syntax(email):
    """Return reason string if invalid, else None."""
    if not email:
        return "Empty"
    if email.count("@") != 1:
        return "Must contain exactly one @"
    if len(email) > 254:
        return "Address longer than 254 characters"
    local, domain = email.split("@")
    if not local:
        return "Missing name before @"
    if not domain:
        return "Missing domain after @"
    if len(local) > 64:
        return "Name part longer than 64 characters"
    if not LOCAL_RE.match(local):
        return "Invalid characters or dots in name part"
    if "." not in domain:
        return "Domain has no extension (e.g. .com)"
    labels = domain.split(".")
    for lab in labels:
        if not LABEL_RE.match(lab):
            return "Invalid domain format"
    if not TLD_RE.match(labels[-1]):
        return "Invalid domain extension"
    return None


def offline_checks(email):
    """Return (status, reason, suggestion) or None when DNS check is still needed."""
    reason = check_syntax(email)
    if reason:
        return INVALID, "Syntax: " + reason, ""
    local, domain = email.split("@")
    if domain in TYPO_DOMAINS:
        fix = local + "@" + TYPO_DOMAINS[domain]
        return INVALID, "Typo in domain", fix
    if domain in JUNK_DOMAINS:
        return INVALID, "Placeholder / fake domain", ""
    if domain in DISPOSABLE_DOMAINS or any(domain.endswith("." + d) for d in DISPOSABLE_DOMAINS):
        return INVALID, "Disposable / temporary mailbox", ""
    base_local = local.split("+")[0]
    if base_local in NO_REPLY_LOCALS:
        return INVALID, "No-reply / system address", ""
    if re.fullmatch(r"(.)\1{3,}", base_local) or base_local in {"test", "asdf", "qwerty", "abc", "xxx", "na", "none", "nil"}:
        return INVALID, "Placeholder / fake name", ""
    return None


# --------------------------------------------------------------------------- #
# Layer 7: DNS / MX
# --------------------------------------------------------------------------- #

def make_resolver(nameservers=None):
    r = dns.resolver.Resolver()
    if nameservers:
        r.nameservers = nameservers
    r.timeout = 4
    r.lifetime = 8
    return r


def check_domain(domain, resolver):
    """
    Return dict: {status, reason, mx: [hosts sorted by priority]}
    status VALID  -> domain accepts mail
           INVALID-> domain does not exist / cannot receive mail
           RISKY  -> lookup failed temporarily (unknown)
    """
    for attempt in range(2):
        try:
            ans = resolver.resolve(domain, "MX")
            recs = sorted(((r.preference, str(r.exchange).rstrip(".").lower()) for r in ans))
            hosts = [h for _, h in recs if h and h != "."]
            if not hosts:
                return {"status": INVALID, "reason": "Domain refuses all email (null MX)", "mx": []}
            return {"status": VALID, "reason": "", "mx": hosts}
        except dns.resolver.NXDOMAIN:
            return {"status": INVALID, "reason": "Domain does not exist", "mx": []}
        except dns.resolver.NoAnswer:
            # No MX: RFC 5321 falls back to A/AAAA record
            for rtype in ("A", "AAAA"):
                try:
                    resolver.resolve(domain, rtype)
                    return {"status": RISKY, "reason": "No MX record (only A record) - weak mail setup", "mx": [domain]}
                except (dns.resolver.NoAnswer, dns.resolver.NXDOMAIN):
                    continue
                except dns.exception.DNSException:
                    break
            return {"status": INVALID, "reason": "Domain has no mail server", "mx": []}
        except dns.resolver.NoNameservers:
            return {"status": INVALID, "reason": "Domain DNS is broken (no working nameservers)", "mx": []}
        except (dns.exception.Timeout, dns.exception.DNSException):
            time.sleep(1)
            continue
    return {"status": RISKY, "reason": "DNS lookup timed out - could not verify", "mx": []}


# --------------------------------------------------------------------------- #
# Layer 8: SMTP mailbox probe (optional)
# --------------------------------------------------------------------------- #

BLOCK_HINTS = ("spam", "block", "blacklist", "listed", "policy", "reputation",
               "rbl", "spamhaus", "denied", "not allowed", "rejected due", "abuse",
               "too many", "rate", "client host", "ptr", "reverse")


def port25_open(timeout=6):
    for host in ("gmail-smtp-in.l.google.com", "mx1.hotmail.com"):
        try:
            s = socket.create_connection((host, 25), timeout=timeout)
            s.close()
            return True
        except OSError:
            continue
    return False


def classify_rcpt(code, msg):
    text = (msg or b"").decode("utf-8", "ignore").lower() if isinstance(msg, bytes) else str(msg).lower()
    if code in (250, 251):
        return "exists"
    if code in (550, 551, 553, 554, 511) or (500 <= code < 600 and ("5.1.1" in text or "5.1.10" in text)):
        if any(h in text for h in BLOCK_HINTS) and "5.1.1" not in text and "user" not in text:
            return "blocked"
        if any(k in text for k in ("does not exist", "no such user", "user unknown", "unknown user",
                                   "mailbox unavailable", "not found", "invalid recipient",
                                   "recipient rejected", "5.1.1", "unknown recipient",
                                   "no mailbox", "address rejected", "undeliverable",
                                   "recipient not found", "doesn't exist", "disabled", "inactive")):
            return "missing"
        if code in (550, 551, 553):
            return "missing"
        return "blocked"
    if code == 552:
        return "full"
    return "unknown"  # 4xx greylisting, timeouts, etc.


def smtp_probe_domain(domain, mx_hosts, emails, helo, mail_from, per_conn=25):
    """Return {email: (status, reason)} for all emails on one domain."""
    results = {}
    rand_local = "zz" + "".join(random.choices(string.ascii_lowercase + string.digits, k=14))
    catch_all = None
    pending = list(emails)

    for mx in mx_hosts[:2]:
        if not pending:
            break
        try:
            while pending:
                batch, pending = pending[:per_conn], pending[per_conn:]
                server = smtplib.SMTP(timeout=15)
                server.connect(mx, 25)
                server.ehlo(helo)
                if server.has_extn("starttls"):
                    try:
                        server.starttls()
                        server.ehlo(helo)
                    except Exception:
                        pass
                code, msg = server.mail(mail_from)
                if code >= 400:
                    server.close()
                    raise smtplib.SMTPException("MAIL FROM rejected: %s" % code)
                if catch_all is None:
                    c, m = server.rcpt(rand_local + "@" + domain)
                    catch_all = classify_rcpt(c, m) == "exists"
                for e in batch:
                    c, m = server.rcpt(e)
                    verdict = classify_rcpt(c, m)
                    if verdict == "exists":
                        if catch_all:
                            results[e] = (RISKY, "Catch-all domain - server accepts any address, mailbox not confirmed")
                        else:
                            results[e] = (VALID, "Mailbox confirmed by mail server")
                    elif verdict == "missing":
                        results[e] = (INVALID, "Mailbox does not exist (server said %s)" % c)
                    elif verdict == "full":
                        results[e] = (RISKY, "Mailbox full")
                    elif verdict == "blocked":
                        results[e] = (None, "Server blocked verification")
                    else:
                        results[e] = (None, "Server gave temporary/unknown answer (%s)" % c)
                try:
                    server.quit()
                except Exception:
                    pass
                time.sleep(0.5)
            break
        except (OSError, smtplib.SMTPException) as ex:
            # Try next MX with what is left of this batch
            pending = [e for e in emails if e not in results]
            continue

    for e in emails:
        if e not in results:
            results[e] = (None, "Could not connect to mail server")
    return results


# --------------------------------------------------------------------------- #
# File I/O
# --------------------------------------------------------------------------- #

def read_rows(path, sheet=None):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".csv", ".txt"):
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as fh:
            sample = fh.read(4096)
            fh.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
            except csv.Error:
                dialect = csv.excel
            rows = [list(r) for r in csv.reader(fh, dialect)]
    elif ext in (".xlsx", ".xlsm"):
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = [["" if v is None else v for v in r] for r in ws.iter_rows(values_only=True)]
        wb.close()
    elif ext == ".xls":
        sys.exit("Old .xls format: open it in Excel and 'Save As' .xlsx (or .csv), then run again.")
    else:
        sys.exit("Unsupported file type: " + ext)
    rows = [r for r in rows if any(str(c).strip() for c in r)]
    if not rows:
        sys.exit("The file is empty.")
    return rows


def detect_email_column(rows, wanted=None):
    header = [str(h).strip() for h in rows[0]]
    if wanted:
        for i, h in enumerate(header):
            if h.lower() == wanted.lower():
                return i, True
        if wanted.isdigit():
            return int(wanted) - 1, True
        sys.exit("Column '%s' not found. Columns are: %s" % (wanted, header))
    for i, h in enumerate(header):
        if re.search(r"e-?mail", h, re.I):
            return i, True
    # No header match: pick the column with the most '@'
    counts = defaultdict(int)
    for r in rows[:500]:
        for i, c in enumerate(r):
            if "@" in str(c):
                counts[i] += 1
    if not counts:
        sys.exit("Could not find any column with email addresses.")
    col = max(counts, key=counts.get)
    has_header = "@" not in str(rows[0][col]) if col < len(rows[0]) else True
    return col, has_header


# --------------------------------------------------------------------------- #
# Main engine
# --------------------------------------------------------------------------- #

def progress(label, done, total):
    pct = int(done * 100 / total) if total else 100
    bar = "#" * (pct // 4)
    sys.stdout.write("\r  %-22s [%-25s] %3d%%  (%d/%d)" % (label, bar, pct, done, total))
    sys.stdout.flush()
    if done >= total:
        sys.stdout.write("\n")


def run(args):
    load_extra_disposable()
    rows = read_rows(args.input, args.sheet)
    col, has_header = detect_email_column(rows, args.column)
    header = [str(h) for h in rows[0]] if has_header else ["Column %d" % (i + 1) for i in range(len(rows[0]))]
    data = rows[1:] if has_header else rows
    width = max(len(header), max(len(r) for r in data) if data else 0)
    header += ["Column %d" % (i + 1) for i in range(len(header), width)]
    print("\nInput: %s" % args.input)
    print("Email column: '%s'   Data rows: %d" % (header[col], len(data)))

    # Expand cells that hold several emails ("a@x.com; b@y.com")
    records = []  # dict(row, raw, email)
    for r in data:
        r = list(r) + [""] * (width - len(r))
        cell = str(r[col]).strip()
        parts = [p for p in SPLIT_RE.split(cell) if p] if "@" in cell and len(re.findall("@", cell)) > 1 else [cell]
        for p in parts:
            records.append({"row": r, "raw": p, "email": clean_email(p)})

    # Offline layers + duplicates
    seen = set()
    domains_needed = set()
    for rec in records:
        e = rec["email"]
        res = offline_checks(e)
        if res:
            rec["status"], rec["reason"], rec["suggestion"] = res
            continue
        if e in seen:
            rec["status"], rec["reason"], rec["suggestion"] = INVALID, "Duplicate (already in list)", ""
            rec["duplicate"] = True
            continue
        seen.add(e)
        local = e.split("@")[0].split("+")[0]
        rec["role"] = local in ROLE_LOCALS
        rec["status"] = None
        domains_needed.add(e.split("@")[1])

    # DNS layer, one lookup per unique domain, in parallel
    print("Checking %d unique domains (DNS/MX)..." % len(domains_needed))
    resolver = make_resolver(args.dns.split(",") if args.dns else None)
    domain_info = {}
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        futs = {pool.submit(check_domain, d, resolver): d for d in domains_needed}
        for i, f in enumerate(as_completed(futs), 1):
            domain_info[futs[f]] = f.result()
            if i % 10 == 0 or i == len(futs):
                progress("DNS", i, len(futs))

    for rec in records:
        if rec.get("status") is not None:
            continue
        info = domain_info[rec["email"].split("@")[1]]
        rec["suggestion"] = ""
        if info["status"] == INVALID:
            rec["status"], rec["reason"] = INVALID, info["reason"]
        elif info["status"] == RISKY:
            rec["status"], rec["reason"] = RISKY, info["reason"]
        elif rec["role"]:
            rec["status"], rec["reason"] = RISKY, "Role / shared inbox (info@, sales@ ...)"
        else:
            rec["status"], rec["reason"] = VALID, "Domain accepts mail (MX ok)"

    # Optional SMTP layer
    if args.smtp:
        print("Testing outbound port 25 ...")
        if not port25_open():
            print("  ! Port 25 is blocked on this network (normal for home/office ISPs).")
            print("    SMTP mailbox check skipped - results are based on layers 1-7.")
            print("    Run on a cloud VPS with port 25 open to enable it.")
        else:
            by_domain = defaultdict(list)
            for rec in records:
                if rec["status"] in (VALID, RISKY) and not rec.get("duplicate"):
                    d = rec["email"].split("@")[1]
                    if domain_info.get(d, {}).get("mx"):
                        by_domain[d].append(rec["email"])
            print("Probing mailboxes on %d domains (no emails are sent)..." % len(by_domain))
            smtp_res = {}
            helo = args.helo or socket.getfqdn() or "localhost"
            with ThreadPoolExecutor(max_workers=min(args.workers, 8)) as pool:
                futs = {pool.submit(smtp_probe_domain, d, domain_info[d]["mx"], em, helo, args.mail_from): d
                        for d, em in by_domain.items()}
                for i, f in enumerate(as_completed(futs), 1):
                    smtp_res.update(f.result())
                    progress("SMTP", i, len(futs))
            for rec in records:
                r = smtp_res.get(rec["email"])
                if not r or rec.get("duplicate"):
                    continue
                st, why = r
                if st is None:
                    rec["reason"] += " | SMTP: " + why
                elif st == VALID and rec.get("role"):
                    rec["status"], rec["reason"] = RISKY, "Role inbox, mailbox confirmed"
                else:
                    rec["status"], rec["reason"] = st, why

    write_outputs(args, header, records)


def write_outputs(args, header, records):
    base = os.path.splitext(os.path.basename(args.input))[0]
    out_dir = args.out or os.path.dirname(os.path.abspath(args.input))
    xlsx_path = os.path.join(out_dir, base + "_validated.xlsx")
    csv_path = os.path.join(out_dir, base + "_CLEAN.csv")

    valid = [r for r in records if r["status"] == VALID]
    risky = [r for r in records if r["status"] == RISKY]
    invalid = [r for r in records if r["status"] == INVALID]
    clean = valid + (risky if args.include_risky else [])

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    bold = Font(bold=True)
    total = len(records)
    ws.append(["Email validation report"]); ws["A1"].font = Font(bold=True, size=14)
    ws.append(["Source file", os.path.basename(args.input)])
    ws.append(["Checked on", time.strftime("%Y-%m-%d %H:%M")])
    ws.append(["SMTP mailbox check", "requested" if args.smtp else "off"])
    ws.append([])
    ws.append(["Result", "Count", "Share"])
    for c in ws[6]:
        c.font = bold
    for label, items in (("VALID (safe to send)", valid), ("RISKY (send with care)", risky),
                         ("INVALID (removed)", invalid), ("TOTAL", records)):
        ws.append([label, len(items), "%.1f%%" % (100.0 * len(items) / total if total else 0)])
    ws.append([])
    ws.append(["Reasons breakdown", "Count"])
    ws.cell(ws.max_row, 1).font = bold
    ws.cell(ws.max_row, 2).font = bold
    reasons = defaultdict(int)
    for r in records:
        reasons["%s - %s" % (r["status"], r["reason"].split(" | ")[0].split(" (server")[0])] += 1
    for k, v in sorted(reasons.items(), key=lambda kv: -kv[1]):
        ws.append([k, v])
    ws.column_dimensions["A"].width = 70
    ws.column_dimensions["B"].width = 12

    fills = {VALID: "E2F0D9", RISKY: "FFF2CC", INVALID: "F8CBAD"}
    extra = ["Clean Email", "Status", "Reason", "Suggested Fix"]

    def sheet(title, items, color):
        s = wb.create_sheet(title)
        s.append(extra + header)
        for c in s[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=color)
        for r in items:
            s.append([r["email"], r["status"], r["reason"], r.get("suggestion", "")] +
                     [str(v) if v is not None else "" for v in r["row"]])
        s.freeze_panes = "A2"
        s.auto_filter.ref = s.dimensions
        for i, w in enumerate([34, 10, 48, 28], 1):
            s.column_dimensions[s.cell(1, i).column_letter].width = w
        return s

    sheet("Clean List", clean, "548235")
    sheet("Risky", risky, "BF8F00")
    sheet("Invalid", invalid, "C00000")
    s = sheet("All Results", records, "305496")
    for row in s.iter_rows(min_row=2, min_col=2, max_col=2):
        for c in row:
            c.fill = PatternFill("solid", fgColor=fills.get(c.value, "FFFFFF"))
    wb.save(xlsx_path)

    with open(csv_path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["email"] + header)
        for r in clean:
            w.writerow([r["email"]] + [str(v) if v is not None else "" for v in r["row"]])

    print("\n================  RESULT  ================")
    print("  VALID   : %6d  (safe to send)" % len(valid))
    print("  RISKY   : %6d  (%s)" % (len(risky), "included in clean list" if args.include_risky else "kept aside"))
    print("  INVALID : %6d  (removed)" % len(invalid))
    print("  TOTAL   : %6d" % total)
    print("==========================================")
    print("Full report : " + xlsx_path)
    print("Fresh list  : " + csv_path + "  (%d addresses)" % len(clean))


def main():
    p = argparse.ArgumentParser(description="Free bulk email validator")
    p.add_argument("input", help="Excel (.xlsx) or CSV file with emails")
    p.add_argument("--column", help="Name (or 1-based number) of the email column; auto-detected if omitted")
    p.add_argument("--sheet", help="Excel sheet name (default: first sheet)")
    p.add_argument("--smtp", action="store_true", help="Also verify mailboxes via SMTP (needs port 25 open)")
    p.add_argument("--include-risky", action="store_true", help="Put RISKY addresses in the clean list too")
    p.add_argument("--workers", type=int, default=30, help="Parallel DNS lookups (default 30)")
    p.add_argument("--dns", help="Comma-separated DNS servers, e.g. 1.1.1.1,8.8.8.8")
    p.add_argument("--helo", help="Hostname to announce in SMTP check")
    p.add_argument("--mail-from", default="verify@example.com", help="Sender used in SMTP check (use one on your domain)")
    p.add_argument("--out", help="Output folder (default: next to input file)")
    args = p.parse_args()
    if not os.path.exists(args.input):
        sys.exit("File not found: " + args.input)
    t = time.time()
    run(args)
    print("Done in %.0f seconds." % (time.time() - t))


if __name__ == "__main__":
    main()
