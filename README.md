# Email Validator

A free, offline-first engine that cleans an email list (Excel or CSV) before you send a bulk campaign, so bad addresses don't hurt your sender reputation.

It needs no paid API or account. Everything runs on your own computer, and the only network traffic is ordinary public DNS lookups.

## What it checks

Each address goes through these checks, from cheapest to most thorough:

1. **Cleanup:** trims spaces, `mailto:`, `Name <email>` wrappers and quotes, and lowercases. A cell holding several addresses (`a@x.com; b@y.com`) is split.
2. **Syntax:** one `@`, length limits, no double dots, allowed characters, real-looking top-level domain.
3. **Duplicates:** the same address seen earlier in the file.
4. **Typo domains:** `gmial.com`, `hotmail.con`, `yahooo.com` and more, with the suggested fix.
5. **Disposable domains:** Mailinator, 10MinuteMail, Guerrilla Mail and more. Add your own in `disposable_domains.txt` (one domain per line).
6. **No-reply and role inboxes:** `noreply@` is rejected; `info@`, `sales@`, `admin@` and similar are flagged as risky.
7. **DNS / MX:** the domain must exist and accept mail.
8. **SMTP mailbox (optional, `--smtp`):** asks the mail server whether the mailbox exists, without sending an email, and detects catch-all domains. Needs outbound port 25, which many home and office networks block.

Each address ends up **VALID**, **RISKY** or **INVALID**, with the reason.

## Install

Requires Python 3.9 or newer.

```bash
git clone https://github.com/hasanswork/email-validator.git
cd email-validator
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Use

```bash
python validate_emails.py your_list.xlsx
```

The email column is detected automatically. Two files are written next to your input:

- `your_list_validated.xlsx`: a full report with a sheet for each result and the reason for every address.
- `your_list_CLEAN.csv`: only the VALID addresses, with all your original columns, ready to import into your sending tool.

Try it on the included sample:

```bash
python validate_emails.py sample/sample_emails.csv
```

### Options

| Option | What it does |
|---|---|
| `--column "Email Address"` | Email column name or 1-based number, if auto-detect picks the wrong one |
| `--sheet Sheet1` | Excel sheet to read (default: first sheet) |
| `--include-risky` | Put RISKY addresses in the clean list too |
| `--smtp` | Also verify mailboxes over SMTP (needs port 25 open) |
| `--mail-from you@yourdomain.com` | Sender used during the SMTP check; use one on your own domain |
| `--helo mail.yourdomain.com` | Hostname announced during the SMTP check |
| `--dns 1.1.1.1,8.8.8.8` | DNS servers to use |
| `--workers 30` | Parallel DNS lookups |
| `--out folder` | Where to write the results |

## Limits

No free method can confirm every mailbox before you send. Gmail, Outlook and Yahoo accept any address during an SMTP check, and many company servers are catch-all. For the best results, send to a new list in small batches first and remove anything that bounces.

## License

MIT. See [LICENSE](LICENSE).
