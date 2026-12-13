# Excel → Outlook Web Mail Automation

A small Python tool that sends personalised, formatted emails (with the right attachment) from an Excel sheet, by driving **Outlook on the web** in a browser.

> Built for an internal admissions workflow at "ABC Organization". All names, numbers, emails and templates in this repo are **dummy data**.

## The problem
Admissions mails of two types (a deadline reminder and a counsellor-introduction mail with a program brochure) were typed and attached by hand, one by one. Only a few details change per mail (counsellor name/number, deadline time, program), so this is ideal to automate.

## What it does
- Reads pending rows from an Excel workbook (rows with an empty `Status`)
- Fills a mail template with each row's details
- Opens a compose window in Outlook web, inserts the formatted body (bold headings, lines, bullets) and a signature with logo
- Attaches the correct brochure for the chosen program and **verifies the attachment is visible before sending**
- Clicks Send and writes `Sent` / `Error` back into Excel, so a run can be safely repeated
- **Preview mode** (`TEST_MODE = True`, the default) fills each mail but never sends

## Why browser automation?
The usual routes were not available in this setup:
| Option | Why it didn't work |
|---|---|
| VBA macro + classic Outlook | The mailbox only exists in Outlook on the web |
| Power Automate | Blocked by the organisation's tenant isolation policy |
| **Python + Playwright** | Works with an already logged-in browser session, no admin rights needed |

## How it works
```
mails.xlsx ──► pandas reads pending rows
                 │
templates (.txt) ┤  {placeholders} filled per row, **bold** / --- / * bullets → HTML
                 ▼
Playwright opens Outlook web compose link (To + Subject pre-filled)
                 ▼
body + signature inserted  →  brochure attached & verified  →  Send
                 ▼
openpyxl writes Status back to Excel
```

## Project structure
```
send_mails.py      main script
deadline.txt       template for mail type 1 (first line = subject)
auth.txt           template for mail type 2 (with brochure)
mails.xlsx         sample data: sheets Deadline, Authentication, Programs
Brochures/         dummy brochure PDFs
logo.png           dummy logo used in the signature
```

## Setup
```
pip install -r requirements.txt
playwright install chromium
```

## Usage
1. Fill `mails.xlsx` (leave `Status` empty). Close the file in Excel.
2. Run `python send_mails.py`
3. Log in to Outlook in the browser window that opens (the session is remembered in `browser_profile/`), then press Enter.
4. Choose `1` Deadline, `2` Authentication or `3` Both.
5. Keep `TEST_MODE = True` to preview mails first. Set it to `False` to actually send.

## Template syntax
| Write | Result |
|---|---|
| `{name}`, `{number}`, `{day}`, `{time}`, `{program}`, `{duration}`, `{semesters}` | values from the Excel row |
| `**text**` | bold |
| `---` | horizontal line |
| `* item` | bullet point |

## Things I ran into (and fixed)
- **Outlook blocks `innerHTML`** (Trusted Types error) → insert the body via `execCommand`, with paste-event and plain-text fallbacks
- **Login redirects** interrupt navigation → navigate with `wait_until="commit"` and wait for the editor instead
- **Attachments silently not attaching** → use the real *Attach file → Browse this computer* flow and refuse to send if the file name does not appear in the mail
- **Excel mangles times and phone numbers** → read every cell as text and format those columns as Text
- **Full file paths break on other machines** → only the file name is taken from the `Brochure Path` column

## Limitations
- Depends on Outlook web's page structure; if Microsoft changes labels or layout, the selectors in `send_mails.py` may need a small update
- Sends at the speed of a browser, so use modest batch sizes (about 20–30 mails)
- Intended only for mails you are authorised to send from the mailbox in use

## Notes
Built while learning Python, with AI assistance for parts of the code. Not production software.
