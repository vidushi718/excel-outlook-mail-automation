import base64
import re
import pandas as pd
import openpyxl
from pathlib import Path
from urllib.parse import quote
from playwright.sync_api import sync_playwright

TEST_MODE = False       # True = preview only: fills the mail but does NOT click Send
ADD_SIGNATURE = True   # True = adds the signature below to every mail

# --- Mailbox / browser settings -------------------------------------------
MAILBOX_TYPE = "personal"      # "work" = Microsoft 365 (outlook.office.com), "personal" = outlook.com / hotmail
BROWSER_CHANNEL = "chrome"     # None = bundled Chromium; "chrome" = your installed Google Chrome (often logs in more smoothly)
OUTLOOK_URLS = {
    # type: (inbox page, compose link)
    "work": ("https://outlook.office.com/mail/", "https://outlook.office.com/mail/deeplink/compose"),
    "personal": ("https://outlook.live.com/mail/", "https://outlook.live.com/mail/0/deeplink/compose"),
}

LOGO_URL = ""          # Optional: paste a direct web link to the logo here
LOGO_WIDTH = 180       # logo width in pixels; change to make it bigger/smaller

SIGNATURE_TOP = (
    "<b>Admissions Department</b><br>"
    "<b>ABC Organization</b><br>"
    "Website: www.abc-example.org<br>"
    "Email: counsellor@abc-example.org<br><br>"
    "<i>Celebrating 25 Years of Excellence in Online Education</i><br><br>"
)
BASE = Path(__file__).parent
# Works with either mails.xlsm (has the button) or mails.xlsx
EXCEL = BASE / "mails.xlsm" if (BASE / "mails.xlsm").exists() else BASE / "mails.xlsx"


# Hooks for logging and confirmations (can be replaced by a GUI later).
def _cli_confirm(msg):
    input(msg + "  Press Enter to continue... ")
    return True


LOG = print
CONFIRM = _cli_confirm


def build_signature():
    src = ""
    logo_file = BASE / "logo.png"
    if LOGO_URL:
        src = LOGO_URL
    elif logo_file.exists():
        data = base64.b64encode(logo_file.read_bytes()).decode()
        src = "data:image/png;base64," + data
    sig = SIGNATURE_TOP
    if src:
        sig += ("<a href='https://www.abc-example.org'><img src='" + src + "' width='"
                + str(LOGO_WIDTH) + "' alt='ABC'></a><br>")
    sig += "\U0001F310 <a href='https://www.abc-example.org'>www.abc-example.org</a>"
    return sig


def load_template(fname):
    text = (BASE / fname).read_text(encoding="utf-8")
    first, body = text.split("\n", 1)
    return first.replace("Subject:", "").strip(), body.strip()


def to_html(text):
    """Turn the template text into HTML.
    **bold**  -> bold text
    ---       -> horizontal line
    * item    -> bullet point
    Everything else is kept as normal text."""
    text = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    text = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", text)
    out, bullets = [], []

    def flush():
        if bullets:
            out.append("<ul>" + "".join("<li>" + b + "</li>" for b in bullets) + "</ul>")
            bullets.clear()

    for line in text.split("\n"):
        stripped = line.strip()
        if stripped.startswith("* "):
            bullets.append(stripped[2:])
            continue
        flush()
        if stripped == "---":
            out.append("<hr>")
        else:
            lead = len(line) - len(line.lstrip(" "))
            out.append("&nbsp;" * lead + stripped + "<br>")
    flush()
    html = "".join(out)
    # no extra blank gap around lines and bullet lists
    html = html.replace("<br><hr>", "<hr>").replace("<hr><br>", "<hr>")
    html = html.replace("</ul><br>", "</ul>").replace("<br><ul>", "<ul>")
    return html


def insert_html(page, editor, html):
    """Outlook blocks direct innerHTML, so we try several safe methods in order."""
    plain = html.replace("<br>", "\n")
    page.keyboard.press("Control+Home")
    # Method 1: execCommand (the browser's own insert)
    try:
        ok = editor.evaluate(
            "(el, html) => { el.focus(); return document.execCommand('insertHTML', false, html); }",
            html)
        if ok:
            return
    except Exception:
        pass
    # Method 2: simulated paste event
    try:
        editor.evaluate(
            "(el, html) => { el.focus(); const dt = new DataTransfer(); "
            "dt.setData('text/html', html); dt.setData('text/plain', html); "
            "el.dispatchEvent(new ClipboardEvent('paste', "
            "{clipboardData: dt, bubbles: true, cancelable: true})); }",
            html)
        page.wait_for_timeout(1500)
        if len(editor.inner_text().strip()) > 20:
            return
    except Exception:
        pass
    # Method 3: plain text (formatting will be lost)
    page.keyboard.insert_text(plain)


def attach_file(page, attachment):
    """Attach the brochure and verify that it was really attached."""
    name = Path(attachment).name
    done = False

    # Method 1: Attach file -> Browse this computer (the real menu)
    try:
        with page.expect_file_chooser(timeout=20000) as fc:
            page.get_by_role("button", name="Attach file").first.click()
            page.wait_for_timeout(1000)
            page.get_by_text("Browse this computer").first.click()
        fc.value.set_files(str(attachment))
        done = True
    except Exception as e:
        LOG("  Attach method 1 failed: " + str(e).splitlines()[0])

    # Method 2: hidden file input
    if not done:
        try:
            page.locator('input[type="file"]').first.set_input_files(
                str(attachment), timeout=5000)
            done = True
        except Exception as e:
            LOG("  Attach method 2 failed: " + str(e).splitlines()[0])

    # Make sure the file name is visible in the mail
    try:
        page.get_by_text(name).first.wait_for(timeout=25000)
    except Exception:
        raise RuntimeError("Brochure was not attached: " + name)
    page.wait_for_timeout(2000)


def compose(page, to, subject, body, attachment=None):
    url = (OUTLOOK_URLS[MAILBOX_TYPE][1] + "?to="
           + quote(to) + "&subject=" + quote(subject))
    try:
        page.goto(url, wait_until="commit")
    except Exception:
        pass   # Can happen because of Microsoft's login redirect; carry on
    editor = page.locator('div[aria-label="Message body"]').first
    editor.wait_for(timeout=90000)
    page.wait_for_timeout(3000)
    editor.click()
    html = to_html(body) + ("<br><br>" + build_signature() if ADD_SIGNATURE else "")
    insert_html(page, editor, html)
    if attachment:
        attach_file(page, attachment)


def run_sheet(page, wb, sheet, template, build):
    """Process one sheet. Returns counts: sent / preview / error / stopped."""
    counts = {"sent": 0, "preview": 0, "error": 0, "stopped": False}
    df = pd.read_excel(EXCEL, sheet_name=sheet, dtype=str).fillna("")
    ws = wb[sheet]
    status_col = list(df.columns).index("Status") + 1
    subject, body_t = template

    for idx, row in df.iterrows():
        if row["Status"].strip() or not row["Email"].strip():
            continue
        excel_row = idx + 2
        email = row["Email"].strip()
        changed = False
        try:
            data = build(row)
            if data is None:
                ws.cell(excel_row, status_col).value = "Check program/brochure"
                changed = True
                counts["error"] += 1
                LOG(f"[{sheet}] Row {excel_row} ({email}): program or brochure not found, skipped")
            else:
                body = body_t.format(**data["fields"])
                compose(page, email, subject, body, data.get("file"))
                if TEST_MODE:
                    counts["preview"] += 1
                    LOG(f"[{sheet}] Row {excel_row} ({email}): preview opened (not sent)")
                    if not CONFIRM(f"[{sheet}] Row {excel_row} ({email}): check the mail in the browser. "
                                   f"Show the next one? (This mail will NOT be sent.)"):
                        counts["stopped"] = True
                else:
                    page.get_by_role("button", name="Send").first.click()
                    page.wait_for_timeout(5000)
                    ws.cell(excel_row, status_col).value = "Sent"
                    changed = True
                    counts["sent"] += 1
                    LOG(f"[{sheet}] Row {excel_row} ({email}): SENT")
        except Exception as e:
            LOG(f"[{sheet}] Row {excel_row} ({email}) failed: {str(e).splitlines()[0]}")
            try:
                page.screenshot(path=str(BASE / "error.png"))
            except Exception:
                pass
            ws.cell(excel_row, status_col).value = "Error"
            changed = True
            counts["error"] += 1
        if changed:
            wb.save(EXCEL)
        if counts["stopped"]:
            break
    return counts


def make_builders(programs):
    def build_deadline(r):
        return {"fields": {"name": r["Counsellor Name"], "number": r["Counsellor Number"],
                           "day": r["Day"], "time": r["Time"]}}

    def build_auth(r):
        m = programs[programs["Program"].str.strip() == r["Program"].strip()]
        if m.empty:
            return None
        p = m.iloc[0]
        # Use only the file name, even if a full path was typed in Excel
        fname = p["Brochure Path"].strip().strip('"').replace("/", "\\").split("\\")[-1]
        f = BASE / "Brochures" / fname
        if not f.exists():
            return None
        return {"fields": {"name": r["Counsellor Name"], "number": r["Counsellor Number"],
                           "program": r["Program"], "duration": p["Duration"],
                           "semesters": p["Semesters"]},
                "file": f}

    return build_deadline, build_auth


def pending_counts():
    """How many rows are waiting (Email filled, Status empty) in each sheet."""
    res = {}
    for sheet in ("Deadline", "Authentication"):
        df = pd.read_excel(EXCEL, sheet_name=sheet, dtype=str).fillna("")
        res[sheet] = int(((df["Status"].str.strip() == "") & (df["Email"].str.strip() != "")).sum())
    return res


def process(page, which):
    """which: '1' = Deadline, '2' = Authentication, '3' = Both."""
    wb = openpyxl.load_workbook(EXCEL, keep_vba=(EXCEL.suffix.lower() == ".xlsm"))
    programs = pd.read_excel(EXCEL, sheet_name="Programs", dtype=str).fillna("")
    build_deadline, build_auth = make_builders(programs)
    total = {"sent": 0, "preview": 0, "error": 0, "stopped": False}

    jobs = []
    if which in ("1", "3"):
        jobs.append(("Deadline", "deadline.txt", build_deadline))
    if which in ("2", "3"):
        jobs.append(("Authentication", "auth.txt", build_auth))

    for sheet, tfile, builder in jobs:
        c = run_sheet(page, wb, sheet, load_template(tfile), builder)
        for k in ("sent", "preview", "error"):
            total[k] += c[k]
        if c["stopped"]:
            total["stopped"] = True
            break
    return total


def main():
    with sync_playwright() as p:
        launch_args = {"headless": False}
        if BROWSER_CHANNEL:
            launch_args["channel"] = BROWSER_CHANNEL
        ctx = p.chromium.launch_persistent_context(
            str(BASE / "browser_profile"), **launch_args)
        page = ctx.new_page()
        page.goto(OUTLOOK_URLS[MAILBOX_TYPE][0])
        input("Log in with the sender mailbox. When the inbox is visible, press Enter here... ")

        which = input("Which mails? 1 = Deadline, 2 = Authentication, 3 = Both: ").strip()
        process(page, which)
        ctx.close()
    print("Done!")


if __name__ == "__main__":
    main()
