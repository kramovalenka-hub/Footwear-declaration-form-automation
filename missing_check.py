#!/usr/bin/env python3
"""Answer FedEx's footwear declaration requests.

    python missing_check.py preview   show the result, change nothing
    python missing_check.py write     do it (SENDS EMAILS)

Finds FedEx's footwear requests in Inbox > AA My team > Central OPS and, for each tracking number:
  already in Sent       -> nothing to do
  PDF in the PDF folder -> it is emailed (whatever its date) and moved to Sent
  no PDF                -> it is added to Missing.xlsx

Nothing is ever moved out of Sent. Emails are not opened, so they stay unread.
"""

from __future__ import annotations

# Libraries used below
import io
import re
import sys
import tempfile
from datetime import datetime
from pathlib import Path

# Reuse the SharePoint, Outlook and log code of the sending script
import footwear_declaration as fd

# Settings: mail folder (the path to click through in Outlook), Missing.xlsx, and its columns
REQUEST_FOLDER = ["Inbox", "AA My team", "Central OPS"]
MISSING_ID = "B376D24C-64E5-442A-94CD-1FCBCEBBDD0C"  # "sourcedoc" in the Missing.xlsx link
HEADERS = ["Tracking ID", "FedEx email", "FedEx status", "Declaration PDF", "Added on"]
COLUMN_WIDTHS = (18, 58, 24, 28, 18)

# What is searched for in that folder. The search also looks inside the emails, without opening them.
SEARCHES = ['from:fedex "footwear declaration required"', 'from:fedex "information request" footwear']
# Subjects that count as a FedEx request; the first group is the tracking number.
REQUESTS = [
    r"Footwear Declaration Required\s*-\s*([A-Z0-9]{10,15})\b",
    r"Information request for FedEx Shipment:?\s*([A-Z0-9]{10,15})\b",
]


# Find the tracking numbers in FedEx's footwear requests
def find_requests(rows: list[str]) -> dict[str, str]:
    """Tracking number -> subject, for emails that mention footwear."""
    found: dict[str, str] = {}
    # Look at each email in the search results (its text as shown in the mail list)
    for text in rows:
        text = re.sub(r"\s+", " ", text)  # put the text on one line
        # An "Information request" can also be about something else, e.g. the invoice
        if "footwear" not in text.lower():
            continue
        # Take the tracking number out of the subject
        for pattern in REQUESTS:
            for match in re.finditer(pattern, text, re.I):
                # Add each number once
                found.setdefault(match.group(1).upper(), match.group(0))
    return found


# Find the next folder of a path in Outlook's folder list, only looking inside the folder before it
FIND_FOLDER = r"""names => {
    const items = [...document.querySelectorAll('[role="treeitem"]')];
    const level = e => +e.getAttribute('aria-level'), name = e => (e.dataset.folderName || '').trim().toLowerCase();
    const inside = (i, wanted) => {
        for (let k = i + 1; k < items.length && level(items[k]) > level(items[i]); k++)
            if (level(items[k]) === level(items[i]) + 1 && name(items[k]) === wanted) return k;
        return -1;
    };
    // The Inbox with subfolders, not a shortcut to it under Favorites
    let at = items.findIndex(e => name(e) === names[0] && e.hasAttribute('aria-expanded'));
    for (const n of names.slice(1)) at = at < 0 ? -1 : inside(at, n);
    return at < 0 ? null : items[at];
}"""


# Open one mail folder
def open_folder(page, path: list[str]) -> None:
    # Start in Outlook's Inbox
    fd.Outlook(page).open_inbox()
    folder = None
    # Click through the path one folder at a time: Inbox, then AA My team, then Central OPS
    for depth in range(1, len(path) + 1):
        # Wait for this folder to appear in the folder list
        for _ in range(30):
            folder = page.evaluate_handle(FIND_FOLDER, [n.lower() for n in path[:depth]]).as_element()
            if folder:
                break
            page.wait_for_timeout(1_000)
        else:
            raise RuntimeError(f"Outlook folder not found: {' > '.join(path[:depth])}")
        # Show its subfolders if they are hidden
        if depth < len(path) and folder.get_attribute("aria-expanded") == "false":
            folder.query_selector("button").click()
    # Click the last folder (Central OPS) to open it
    folder.scroll_into_view_if_needed()
    folder.click()
    # Wait until Outlook really shows that folder
    for _ in range(30):
        if page.title().startswith(path[-1]):
            break
        page.wait_for_timeout(1_000)
    else:
        raise RuntimeError(f"Outlook did not open the {path[-1]} folder.")
    page.wait_for_timeout(4_000)


# Search the open folder and read all the results
def search(page, words: str) -> list[str]:
    # Find Outlook's search box at the top
    box = page.locator('#topSearchInput, [role="combobox"][aria-label*="Search"]').first
    box.wait_for(state="visible", timeout=30_000)
    # Clear it, type the search words and press Enter
    box.click()
    page.keyboard.press("Control+A")
    page.keyboard.type(words)
    page.keyboard.press("Enter")
    # Give Outlook time to show the results, then read them all
    page.wait_for_timeout(9_000)
    return scroll_list(page)


# Scroll down the message list and collect every row (Outlook loads it bit by bit)
def scroll_list(page) -> list[str]:
    """Scroll through the message list and return the text of every row."""
    # Wait for the first email in the list; no email within a minute means no results
    try:
        page.locator('[role="option"]').first.wait_for(state="visible", timeout=60_000)
    except Exception:
        return []  # an empty list
    page.wait_for_timeout(4_000)
    rows: dict[str, str] = {}  # every email seen so far
    still = 0  # how many times in a row nothing new appeared
    for _ in range(2_000):
        # Read the rows on screen with their date, then scroll a little
        step = page.evaluate(r"""() => {
            const items = [...document.querySelectorAll('[role="option"]')];
            let box = items[0];
            while (box && !(box.scrollHeight > box.clientHeight + 50 && /auto|scroll/.test(getComputedStyle(box).overflowY)))
                box = box.parentElement;
            const before = box ? box.scrollTop : 0;
            if (box) box.scrollTop += Math.max(200, box.clientHeight * 0.6);
            return {rows: items.map(e => {
                        // Outlook keeps the full date in a tooltip, e.g. "Mon 11/23/2026 7:29 PM".
                        const date = [...e.querySelectorAll('[title]')].map(x => x.title)
                            .find(t => /^\w{3} \d+\/\d+\/\d{4} /.test(t)) || '';
                        return [(e.getAttribute('data-convid') || '') + e.innerText, e.innerText + '\n[' + date + ']'];
                    }),
                    moved: !!box && box.scrollTop > before};
        }""")
        # Remember the new rows
        new = [k for k, _ in step["rows"] if k not in rows]
        rows.update(dict(step["rows"]))
        # Stop at the end of the list
        still = 0 if (new or step["moved"]) else still + 1
        if still >= 8:
            return list(rows.values())
        page.wait_for_timeout(400)
    raise RuntimeError("The mail list did not finish loading; nothing was written.")


# Update the contents of Missing.xlsx
def update_rows(content: bytes, missing: list[list[str]], have_pdf: set[str]) -> tuple[bytes, int, int]:
    """Remove rows that now have a PDF and add the new ones. Returns file, added, removed."""
    import openpyxl  # library that reads and writes Excel files

    # Open Missing.xlsx (downloaded from SharePoint) and use its first sheet
    book = openpyxl.load_workbook(io.BytesIO(content))
    sheet = book.worksheets[0]
    # The tracking number in a row
    key = lambda n: str(sheet.cell(n, 1).value or "").strip().upper()
    # Empty file: add the headings. Unknown layout: stop and change nothing
    if all(c.value is None for row in sheet.iter_rows() for c in row):
        for col, title in enumerate(HEADERS, 1):
            sheet.cell(1, col, title).font = openpyxl.styles.Font(bold=True)
        for col, width in zip("ABCDE", COLUMN_WIDTHS):
            sheet.column_dimensions[col].width = width
        sheet.freeze_panes = "A2"
    elif str(sheet.cell(1, 1).value).strip() != HEADERS[0]:
        raise RuntimeError("Missing.xlsx has a different layout than expected; it was not changed.")
    # Remove the rows that now have a PDF
    removed = 0
    for n in range(sheet.max_row, 1, -1):
        if key(n) in have_pdf:
            sheet.delete_rows(n)
            removed += 1
    # Add the new tracking numbers, without repeating any
    present = {key(n) for n in range(2, sheet.max_row + 1)}
    new = [r for r in missing if r[0] not in present]
    at = sheet.max_row
    for i, values in enumerate(new, 1):
        for col, value in enumerate(values, 1):
            sheet.cell(at + i, col, value).number_format = "@"  # text: keeps long numbers intact
    # Give back the changed file
    out = io.BytesIO()
    book.save(out)
    return out.getvalue(), len(new), removed


# Download Missing.xlsx, update it, and save it back to SharePoint
def save_to_sharepoint(sp, missing: list[list[str]], have_pdf: set[str]) -> tuple[int, int]:
    # Where Missing.xlsx is in SharePoint
    file = f"{sp.api}/web/GetFileById('{MISSING_ID}')"
    accept = {"Accept": "application/json;odata=nometadata"}
    # Note the version of the file before changing it
    etag = sp._get(f"/web/GetFileById('{MISSING_ID}')?$select=ETag,Name")["ETag"]
    # Download the file
    r = sp._again(lambda: sp.req.get(f"{file}/$value", timeout=120_000))
    if not r.ok:
        raise RuntimeError(f"could not read Missing.xlsx ({r.status})")
    # Change the rows; nothing changed means nothing to save
    content, added, removed = update_rows(r.body(), missing, have_pdf)
    if not added and not removed:
        return 0, 0
    # If someone changed the file since it was read, stop rather than overwrite their change.
    if sp._get(f"/web/GetFileById('{MISSING_ID}')?$select=ETag,Name")["ETag"] != etag:
        raise RuntimeError("Missing.xlsx was changed by someone else just now; run this again.")
    # Save the new version
    r = sp._again(lambda: sp.req.post(
        f"{file}/$value", data=content, timeout=120_000,
        headers={**accept, "X-RequestDigest": sp._digest(), "X-HTTP-Method": "PUT",
                 "Content-Type": "application/octet-stream"}))
    # 423 means the file is open somewhere and SharePoint won't let it be changed
    if r.status == 423:
        raise RuntimeError("Missing.xlsx is open or locked. Close it everywhere and run this again.")
    if not r.ok:
        raise RuntimeError(f"could not save Missing.xlsx ({r.status}): {r.text()[:300]}")
    return added, removed


# Sort the numbers into: PDF to send, or no PDF
def decide(requests: dict[str, str], sent: dict[str, dict], main: dict[str, dict]) -> tuple[list[str], list[str]]:
    """(numbers whose PDF is still to be sent, numbers without a PDF); those in Sent are left out."""
    # Numbers already in Sent need nothing; the others either have a PDF (send) or not (missing)
    todo = [t for t in requests if t not in sent]
    return [t for t in todo if t in main], [t for t in todo if t not in main]


# Start of the program
def main() -> int:
    # What was asked for: preview or write
    mode = sys.argv[1] if len(sys.argv) == 2 else ""
    if mode not in ("preview", "write"):
        print(__doc__)
        return 1
    import openpyxl  # noqa: F401  fail now, not after the slow part
    from playwright.sync_api import sync_playwright

    if sys.platform == "win32":  # no idle sleep while this runs; ends with the process
        import ctypes
        ctypes.windll.kernel32.SetThreadExecutionState(0x80000001)

    # Open Edge with your saved sign-in
    with sync_playwright() as p, tempfile.TemporaryDirectory() as tmp:
        ctx = p.chromium.launch_persistent_context(
            str(fd.PROFILE), channel=fd.CHANNEL, headless=False, viewport={"width": 1600, "height": 1000},
            ignore_default_args=["--enable-automation"],
            args=["--disable-blink-features=AutomationControlled"])
        try:
            # Use the Edge tab, and sign in to SharePoint
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            sp = fd.SharePoint(ctx, page)
            # Step 1: find FedEx's footwear requests
            fd.say(f"Searching {' > '.join(REQUEST_FOLDER)} for FedEx footwear requests...")
            open_folder(page, REQUEST_FOLDER)
            requests = find_requests([row for words in SEARCHES for row in search(page, words)])
            if not requests:
                fd.say("STOPPED: no FedEx footwear requests found, which is unexpected.")
                return 1
            # Step 2: list the PDFs in Sent and in the main folder, by tracking number
            by_number = lambda files: {n.upper(): f for f in files if (n := fd.declaration_number(f["Name"]))}
            sent_files = sp.pdfs(fd.SENT_FOLDER)
            sent, main_ = by_number(sent_files), by_number(sp.pdfs(fd.PDF_FOLDER))
            # Step 3: decide what to do, and show it
            send, none = decide(requests, sent, main_)
            fd.say(f"\nFedEx footwear requests: {len(requests)} tracking numbers.")
            for t in requests:
                fd.say(f"  {'SEND' if t in send else 'NO PDF' if t in none else 'in Sent':8} {t}")
            # The same checks as in the sending script, so nothing is emailed twice
            rows = fd.plan([main_[t] for t in send], [f["Name"] for f in sent_files], fd.read_log())
            # 'preview' stops here
            if mode == "preview":
                fd.say("Preview only: nothing was sent, moved or changed.")
                return 0

            # Step 4: email the PDFs and move them to Sent
            problems = 0
            if rows:
                fd.show(rows)
                problems = fd.process(sp, fd.Outlook(page), rows, Path(tmp))

            # Step 5: update Missing.xlsx with the numbers that have no PDF
            today = datetime.now().strftime("%d/%m/%Y")
            lines = [[t, requests[t], "Footwear information requested", "No PDF", today] for t in none]
            added, removed = save_to_sharepoint(sp, lines, set(sent) | set(main_))
            fd.say(f"Missing.xlsx: {added} row(s) added, {removed} removed because they now have a PDF.")
            return 1 if problems else 0
        finally:
            ctx.close()


# Start the program; show a short message if something goes wrong
if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as error:
        print(f"STOPPED: {error}", flush=True)
        sys.exit(1)
