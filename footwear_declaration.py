#!/usr/bin/env python3
"""Footwear declarations: generate the PDFs, email each one to FedEx, move it to Sent.

Run from Footwear_Declaration.ipynb, or directly:
    python footwear_declaration.py preview   list the files and their email subjects (changes nothing)
    python footwear_declaration.py draft     fill in ONE email as a check; it stays in Drafts, nothing is sent
    python footwear_declaration.py draft FILE.pdf   the same for one named file (ignores SEND_FROM)
    python footwear_declaration.py one FILE.pdf     REALLY email and move only this file (ignores SEND_FROM)
    python footwear_declaration.py looker    only get yesterday's Looker data and upload it to Raw Data
    python footwear_declaration.py run       Looker data -> macro -> email every file -> move each one to Sent
    python footwear_declaration.py send      same as run, without the Looker data and the macro

How double emails are avoided:
  * a file is moved to Sent as soon as its email is confirmed in Outlook's Sent Items;
  * a file is skipped if its name or declaration number is already in the Sent folder
    (the macro may generate old PDFs again);
  * sent_log.csv remembers every step. An email that went out but whose file could not be
    moved is only moved next time; one that could not be confirmed is left for you to check.
"""

from __future__ import annotations

# Libraries used below (all standard Python)
import csv
import json
import re
import sys
import tempfile
import time
from collections import Counter
from datetime import datetime, timedelta
from pathlib import Path
from urllib.parse import quote

# ----------------------------------------------------------------- settings
# Who receives each email
TO = ["pickup_zd1@fedex.com", "paperwork@fedex.com"]
CC = ["Central_Ops_Logistics@eshopworld.com"]

# SharePoint site, workbook and folders
HOST = "https://eshopworldirl.sharepoint.com"
SITE = "/sites/OperationsSharepoint"
WORKBOOK_ID = "ECCE3C0D-1A2F-4D22-B1BE-8488ECCA3F1A"  # "sourcedoc" in the workbook link
PDF_FOLDER = (SITE + "/Shared Documents/Weekly Exec Reporting/2026 - Weekly Exec Reporting"
              "/Footwear Declaration/PDF Footwear Declarations")
SENT_FOLDER = PDF_FOLDER + "/Sent"
RAW_FOLDER = (SITE + "/Shared Documents/Weekly Exec Reporting/2026 - Weekly Exec Reporting"
              "/Footwear Declaration/Raw Data")

# Looker report that gives the raw data for the macro
LOOK_URL = "https://eshopworldgcp.cloud.looker.com/looks/12870"
LOOK_NAME = "Moonboot-Alohas Footwear Declaration"  # saved as LOOK_NAME_yyyymmdd (yesterday)
LOOK_DATE_FILTER = "Manifest Date"  # this filter is set to yesterday
LOOK_FORMAT = "Excel Spreadsheet"  # as shown in Looker's File Format list; "" keeps Looker's default
DOWNLOADS = Path.home() / "Downloads"

# Which Excel button is used
BUTTON_SHEET = "Template"     # only buttons on this sheet are ever used
BUTTON_TEXT = "Generate PDF"  # part of the text on the macro button
MACRO_NAME = ""               # only needed if the button can't be found, e.g. "Module1.GeneratePDFs"

# The folder also holds thousands of old PDFs. Only files CREATED on or after this moment are
# emailed (regenerating an old PDF does not change its created date). Write it as UTC:
# "2026-11-23" or "2026-11-23T14:00". While it is empty, nothing can be sent.
SEND_FROM = "2026-11-23"
MAX_EMAILS = 0  # emails per run; 0 = no limit

# File names look like Footwear_Declarations_385264769874.pdf; the last part is the number (AWB).
DECLARATION_REGEX = r"^Footwear_Declarations_([A-Za-z0-9]+)$"

# Edge profile that keeps you signed in, and the files written next to this script
PROFILE = Path.home() / ".smt_deck_browser_profile_auto"  # same sign-in as the weekly deck
CHANNEL = "msedge"
HERE = Path(__file__).resolve().parent
LOG_FILE = HERE / "sent_log.csv"
SHOTS = HERE / "screenshots"

# Outlook pages, and how long to wait (in milliseconds)
INBOX_URL = "https://outlook.office.com/mail/"
SENT_URL = "https://outlook.office.com/mail/sentitems"
SIGN_IN_MS = 300_000
UNDO_SEND_MS = 15_000  # keep Outlook open after Send: it may hold the message before sending


# Error: the email was NOT sent, so the next run can safely try again
class NotSent(Exception):
    """Failed before Send was pressed: safe to try again."""


# Error: Send was pressed, but we can't prove the email went out
class NotConfirmed(Exception):
    """Send was pressed but the email was not found in Sent Items."""


# Show a progress message straight away in the notebook
def say(message: str) -> None:
    print(message, flush=True)


# ----------------------------------------------------------------- file names and log
# Get the tracking number out of the file name (it becomes the email subject)
def declaration_number(file_name: str) -> str | None:
    """The declaration number in the file name, or None if it isn't clear."""
    stem = Path(file_name).stem
    match = re.search(DECLARATION_REGEX, stem)
    return match.group(1) if match else None


# Read sent_log.csv: what happened last to each file
def read_log() -> dict[str, str]:
    """Latest status per file name: SENDING, SENT or MOVED."""
    if not LOG_FILE.exists():
        return {}
    with LOG_FILE.open(newline="", encoding="utf-8") as f:
        return {row["file"].lower(): row["status"] for row in csv.DictReader(f)}


# Add one line to sent_log.csv (the file is created the first time)
def write_log(file_name: str, number: str, status: str) -> None:
    new = not LOG_FILE.exists()
    with LOG_FILE.open("a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        if new:
            writer.writerow(["time", "file", "declaration", "status"])
        writer.writerow([datetime.now().isoformat(timespec="seconds"), file_name, number, status])


# Decide what to do with each PDF: send, only move, or skip
def plan(files: list[dict], sent_names: list[str], log: dict[str, str]) -> list[tuple[dict, str | None, str, str]]:
    """Decide for every file: (file, number, action, reason). Action is send, move or skip."""
    # What is already in the Sent folder, by name and by number
    done_names = {n.lower() for n in sent_names}
    done_numbers = {declaration_number(n) for n in sent_names} - {None}
    result = []
    for f in files:
        name, number = f["Name"], declaration_number(f["Name"])
        status = log.get(name.lower())
        # Check the reasons not to send first; only a file that passes them all is sent
        if name.lower() in done_names:
            row = ("skip", "a file with this name is already in Sent")
        elif status == "SENT":
            row = ("move", "already emailed, only needs moving")
        elif status == "SENDING":
            row = ("skip", "an earlier send was NOT confirmed - check Outlook Sent Items / Drafts (see README)")
        elif number is None:
            row = ("skip", "no clear declaration number in the file name")
        elif number in done_numbers:
            row = ("skip", f"declaration {number} is already in Sent")
        elif int(f["Length"]) == 0:
            row = ("skip", "the file is empty")
        else:
            row = ("send", "")
        result.append((f, number, *row))
    return result


# ----------------------------------------------------------------- SharePoint
# Make a folder or file name safe to use in a SharePoint address
def odata(value: str) -> str:
    return quote(value.replace("'", "''"), safe="")


# Everything that talks to SharePoint: list, download and move files
class SharePoint:
    # Remember the browser connection and sign in
    def __init__(self, ctx, page):
        self.req = ctx.request
        self.api = HOST + SITE + "/_api"
        self.page = page
        self.sign_in()

    # Open the SharePoint site; wait for you to sign in if needed
    def sign_in(self) -> None:
        """Visit the site, which also renews an expired SharePoint session."""
        page = self.page
        # Open the site; if Microsoft shows a sign-in page, wait up to 5 minutes
        page.goto(HOST + SITE, wait_until="domcontentloaded", timeout=120_000)
        if not page.url.startswith(HOST):
            say("Sign in with your work account in the Edge window - this carries on once you're in.")
            page.wait_for_url(f"{HOST}/**", timeout=SIGN_IN_MS)
            page.wait_for_load_state("domcontentloaded")

    # Ask SharePoint something; sign in again and retry once if the sign-in has run out
    def _again(self, call):
        """Make a request; if the session has expired (401/403), renew it and try once more."""
        r = call()
        if r.status in (401, 403):
            say("  SharePoint session expired - renewing it...")
            self.sign_in()
            r = call()
        return r

    # Read information from SharePoint
    def _get(self, path: str) -> dict:
        r = self.req.get(self.api + path, headers={"Accept": "application/json;odata=nometadata"}, timeout=120_000)
        if not r.ok:
            raise RuntimeError(f"SharePoint returned {r.status}: {r.text()[:300]}")
        return r.json()

    # Find where the workbook is stored
    def workbook_path(self) -> str:
        return self._get(f"/web/GetFileById('{WORKBOOK_ID}')?$select=ServerRelativeUrl")["ServerRelativeUrl"]

    # Get the security code SharePoint needs before it accepts a change
    def _digest(self) -> str:
        info = self._again(lambda: self.req.post(
            f"{self.api}/contextinfo", headers={"Accept": "application/json;odata=nometadata"}))
        if not info.ok:
            raise RuntimeError(f"SharePoint refused the sign-in check ({info.status})")
        return info.json()["FormDigestValue"]

    # List the PDFs in a SharePoint folder (name, size, created and modified dates)
    def pdfs(self, folder: str, since: str = "") -> list[dict]:
        """PDFs in a folder, newest first, optionally only those created since a UTC time.

        Reads the library page by page: plain folder listings fail above 5,000 files.
        """
        url = f"{self.api}/web/GetList(@l)/RenderListDataAsStream?@l='{odata(SITE + '/Shared Documents')}'"
        # Which details to read for each file, newest file first, 1,000 files per page
        fields = "".join(f"<FieldRef Name='{n}'/>" for n in
                         ("FileLeafRef", "FileRef", "FSObjType", "File_x0020_Size", "Created", "Modified"))
        view = ("<View><Query><OrderBy><FieldRef Name='Modified' Ascending='FALSE'/></OrderBy></Query>"
                f"<ViewFields>{fields}</ViewFields><RowLimit Paged='TRUE'>1000</RowLimit></View>")
        params = {"RenderOptions": 2, "FolderServerRelativeUrl": folder, "ViewXml": view}
        headers = {"Accept": "application/json;odata=nometadata", "X-RequestDigest": self._digest(),
                   "Content-Type": "application/json;odata=nometadata"}
        result = []
        # Read page after page until the end, or until the files are too old
        while True:
            r = self.req.post(url, headers=headers, data=json.dumps({"parameters": params}), timeout=120_000)
            data = r.json() if r.ok else {}
            if "Row" not in data:
                raise RuntimeError(f"could not list {folder} ({r.status}): {r.text()[:300]}")
            for row in data["Row"]:
                if since and row["Modified."] < since:
                    return result  # sorted by Modified, and nothing is created after it was modified
                # Keep only PDF files created on or after the start date
                if (str(row["FSObjType"]) == "0" and row["FileLeafRef"].lower().endswith(".pdf")
                        and row["Created."] >= since):
                    result.append({"Name": row["FileLeafRef"], "ServerRelativeUrl": row["FileRef"],
                                   "Length": row["File_x0020_Size"] or 0,
                                   "TimeLastModified": row["Modified."], "Created": row["Created."]})
            # No next page: the whole folder has been read
            if not data.get("NextHref"):
                return result
            # Ask for the next page of 1,000 files
            params["Paging"] = data["NextHref"].lstrip("?")

    # Download one PDF and check it really is a PDF
    def download(self, f: dict, target: Path) -> None:
        r = self._again(lambda: self.req.get(
            f"{self.api}/web/GetFileByServerRelativeUrl('{odata(f['ServerRelativeUrl'])}')/$value", timeout=120_000))
        if not r.ok:
            raise NotSent(f"could not download it ({r.status})")
        if not r.body().startswith(b"%PDF"):
            raise NotSent("it is not a valid PDF")
        target.write_bytes(r.body())

    # Move an emailed PDF to the Sent folder
    def move_to_sent(self, f: dict) -> None:
        self.move(f, SENT_FOLDER)

    # Move a file to any of the folders
    def move(self, f: dict, folder: str) -> None:
        # The paths go in the body: in the address they exceed SharePoint's URL length limit.
        # overwrite=false: never replace a file that is already there.
        body = {"srcPath": {"DecodedUrl": HOST + f["ServerRelativeUrl"]},
                "destPath": {"DecodedUrl": f"{HOST}{folder}/{f['Name']}"},
                "options": {"KeepBoth": False, "ResetAuthorAndCreatedOnCopy": False, "ShouldBypassSharedLocks": False}}
        r = self._again(lambda: self.req.post(
            f"{self.api}/SP.MoveCopyUtil.MoveFileByPath(overwrite=@o)?@o=false",
            headers={"Accept": "application/json;odata=nometadata", "Content-Type": "application/json;odata=nometadata",
                     "X-RequestDigest": self._digest()},
            data=json.dumps(body), timeout=120_000))
        if not r.ok:
            raise RuntimeError(f"move failed ({r.status}): {r.text()[:300]}")

    # Upload a file from this computer to a folder (a file with the same name is replaced)
    def upload(self, local: Path, folder: str) -> None:
        # Read the file from this computer and send it to the SharePoint folder
        data = local.read_bytes()
        r = self._again(lambda: self.req.post(
            f"{self.api}/web/GetFolderByServerRelativePath(decodedurl='{odata(folder)}')"
            f"/Files/AddUsingPath(decodedurl='{odata(local.name)}',overwrite=true)",
            headers={"Accept": "application/json;odata=nometadata", "X-RequestDigest": self._digest()},
            data=data, timeout=600_000))
        # Stop if SharePoint refused the upload
        if not r.ok:
            raise RuntimeError(f"upload of {local.name} failed ({r.status}): {r.text()[:300]}")
        # SharePoint adds its own details to Office files, so the size can grow a little; never shrink
        if int(r.json().get("Length", -1)) < len(data):
            raise RuntimeError(f"{local.name} did not arrive complete in SharePoint")


# ----------------------------------------------------------------- Looker raw data
# Find the part of the page that shows the report (Looker may draw it inside an iframe)
def _look_frame(page, text: str, timeout_s: int = 120):
    """The frame that shows the Look (Looker may draw it inside an iframe)."""
    # Check every part of the page once a second until one shows the text (max 2 minutes)
    for _ in range(timeout_s):
        for frame in page.frames:
            try:
                if frame.get_by_text(text).count():
                    return frame
            except Exception:  # a frame that is still loading
                pass
        page.wait_for_timeout(1_000)
    raise RuntimeError(f"the Looker page never showed '{text}'")


# Open the Looker report, set Manifest Date to yesterday, run it and download all rows as .xlsx
def download_look(ctx) -> Path:
    """Run the Look with Manifest Date on or after yesterday and download all results."""
    # Yesterday's date, and a new Edge tab for Looker
    day = (datetime.now() - timedelta(days=1)).date()
    page = ctx.new_page()
    try:
        # Open the Look; sign in if Looker asks
        say(f"Opening the Looker report (Manifest Date on or after {day:%Y/%m/%d})...")
        page.goto(LOOK_URL, wait_until="domcontentloaded", timeout=120_000)
        # Looker sent us to its sign-in page: click Authenticate and wait for the report
        if "/looks/" not in page.url:
            auth = page.get_by_role("button", name=re.compile("authenticate", re.I)).first
            if auth.is_visible():
                auth.click()
            say("Sign in to Looker in the Edge window - this carries on once you're in.")
            page.wait_for_url(re.compile(r"/looks/"), timeout=SIGN_IN_MS)
        # Wait until the report with its Filters section has loaded
        frame = _look_frame(page, "Filters")
        page.wait_for_timeout(3_000)

        # Open the Filters section if it is folded shut (no date chip can be seen)
        if not frame.locator('[role="button"][class*="DateInput"]:visible').count():
            frame.get_by_text("Filters", exact=True).first.click(timeout=15_000)
            frame.locator('[role="button"][class*="DateInput"]:visible').first.wait_for(timeout=30_000)

        # The date chip in the Manifest Date filter row (the only date chip in that row).
        # This small piece of JavaScript runs inside the page: it finds the chip and puts a
        # label 'data-footwear=date' on it, so the code below can click exactly that chip.
        marked = frame.evaluate("""label => {
            const chips = [...document.querySelectorAll('[role="button"][class*="DateInput"]')];
            for (const chip of chips) {
                for (let e = chip.parentElement, k = 0; e && k < 12; e = e.parentElement, k++) {
                    if ((e.innerText || '').includes(label)) {
                        if (chips.some(c => c !== chip && e.contains(c))) break;  // more than one row: no
                        chip.setAttribute('data-footwear', 'date');
                        return true;
                    }
                }
            }
            return false;
        }""", LOOK_DATE_FILTER)
        # Stop if the Manifest Date filter was not found
        if not marked:
            raise RuntimeError(f"could not find the date of the '{LOOK_DATE_FILTER}' filter")
        chip = frame.locator('[data-footwear="date"]')
        wanted = f"{day:%Y/%m/%d}"  # the date as Looker writes it, e.g. 2026/11/29

        # Click the date; a small box opens with the date in a text field: type yesterday there
        chip.click(timeout=15_000)
        page.wait_for_timeout(1_000)
        # Find that text field: the visible box whose text looks like a date (yyyy/mm/dd)
        box = None
        for candidate in frame.locator("input:visible").all():
            if re.fullmatch(r"\d{4}/\d{2}/\d{2}", candidate.input_value().strip()):
                box = candidate
        if box is None:
            raise RuntimeError("the date box did not open after clicking the Manifest Date")
        # Select the old date, type yesterday's date over it and confirm with Enter
        box.click(click_count=3)
        box.fill(wanted)
        box.press("Enter")
        page.wait_for_timeout(1_000)
        page.keyboard.press("Escape")  # close the small box
        page.wait_for_timeout(1_000)
        # Check the filter really shows yesterday's date now
        if chip.inner_text().strip() != wanted:
            raise RuntimeError(f"the {LOOK_DATE_FILTER} filter shows {chip.inner_text()!r}, not {wanted}")

        # Run the Look with the new date: click the Run button (top right)
        run = frame.locator("button:visible", has_text=re.compile(r"^\s*Run\s*$")).first
        if run.count():
            run.click(timeout=30_000)
        else:
            frame.locator("body").press("Control+Enter")  # Looker's shortcut for Run
        # Wait until Looker has finished loading the results (max 10 minutes)
        page.wait_for_timeout(5_000)
        frame.locator('[role="progressbar"]:visible').first.wait_for(state="hidden", timeout=600_000)
        # Check the date is still yesterday after the run
        if chip.inner_text().strip() != wanted:
            raise RuntimeError(f"the {LOOK_DATE_FILTER} filter changed back to {chip.inner_text()!r}")

        # Open the Download window from the gear menu (or Looker's shortcut Ctrl+Shift+L)
        dialog = frame.get_by_role("dialog").filter(has_text=re.compile("download", re.I)).first
        try:
            # Gear icon -> Download
            frame.get_by_role("button", name=re.compile(r"actions|settings|gear", re.I)).first.click(timeout=15_000)
            frame.get_by_role("menuitem", name=re.compile(r"^\s*download", re.I)).first.click(timeout=15_000)
            dialog.wait_for(state="visible", timeout=15_000)
        except Exception:
            # The gear menu didn't work: close any open menu and use the keyboard shortcut
            page.keyboard.press("Escape")
            frame.locator("body").press("Control+Shift+L")
            dialog.wait_for(state="visible", timeout=15_000)

        # The file name: Moonboot-Alohas Footwear Declaration_yyyymmdd (yesterday)
        name = f"{LOOK_NAME}_{day:%Y%m%d}"
        # File format: open the format list and pick the option that mentions Excel / xlsx
        if LOOK_FORMAT:
            dialog.get_by_role("combobox").first.click(timeout=15_000)
            page.wait_for_timeout(1_000)
            options = frame.get_by_role("option")
            texts = [t.strip() for t in options.all_inner_texts()]
            wanted_format = re.compile(r"excel|xlsx", re.I) if "excel" in LOOK_FORMAT.lower() else re.compile(
                re.escape(LOOK_FORMAT), re.I)
            pick = next((i for i, t in enumerate(texts) if wanted_format.search(t)), None)
            # Stop if the format is not in the list, and show which formats there are
            if pick is None:
                raise RuntimeError(f"no '{LOOK_FORMAT}' in Looker's file formats: {texts}")
            options.nth(pick).click(timeout=15_000)
        # "Number of rows ... to include": All results (it may sit under Advanced data options)
        all_results = dialog.get_by_role("radio", name=re.compile(r"all results", re.I)).first
        if not all_results.is_visible():
            dialog.get_by_text(re.compile(r"advanced data options", re.I)).first.click(timeout=15_000)
        all_results.check(timeout=15_000)
        # Without All results only 500 rows would be downloaded, so stop if it isn't chosen
        if not all_results.is_checked():
            raise RuntimeError("could not choose 'All results' in the Download window")
        # Type the file name in the Download window, if it has a file name box
        file_box = dialog.get_by_label(re.compile(r"file ?name", re.I)).first
        if file_box.count():
            file_box.fill(name)

        # Download and save it in Downloads under the right name
        say("Downloading all results from Looker...")
        with page.expect_download(timeout=600_000) as info:
            dialog.get_by_role("button", name="Download", exact=True).first.click(timeout=15_000)
        download = info.value
        if download.failure():
            raise RuntimeError(f"the Looker download failed: {download.failure()}")
        # Save it in Downloads as the name + the extension Looker gave (.xlsx)
        target = DOWNLOADS / (name + Path(download.suggested_filename).suffix)
        download.save_as(str(target))
        # An empty file means something went wrong: stop before uploading it
        if target.stat().st_size == 0:
            raise RuntimeError(f"{target.name} is empty")
        say(f"  Saved {target}")
        return target
    finally:
        # Always close the Looker tab, also when something went wrong
        page.close()


# Step 1 of 'run': get yesterday's Looker data and put it in SharePoint for the macro
def get_raw_data(ctx, sp: SharePoint) -> None:
    """Download yesterday's data from Looker and put it in the Raw Data folder in SharePoint."""
    # Download the report from Looker into Downloads
    path = download_look(ctx)
    # Upload that file from Downloads to the Raw Data folder
    say(f"Uploading {path.name} to Raw Data in SharePoint...")
    sp.upload(path, RAW_FOLDER)
    say("  Uploaded.")


# ----------------------------------------------------------------- Excel macro
# Simplify text so 'Generate PDFs' and 'generate pdf' can be compared
def plain(text: str) -> str:
    return re.sub(r"[^a-z0-9]", "", (text or "").lower())


# Collect every button on the Template sheet that runs a macro
def find_buttons(wb) -> list[dict]:
    """Every button / shape on the Template sheet that runs something."""
    found = []

    # Read a property, or return nothing if this kind of shape doesn't have it
    def attempt(getter):
        try:
            return getter() or ""
        except Exception:  # not every kind of shape has every property
            return ""

    # Check one shape: is it a button that runs a macro?
    def look(sheet, shape):
        if attempt(lambda: shape.Type) == 6:  # a group of shapes
            for i in range(1, shape.GroupItems.Count + 1):
                look(sheet, shape.GroupItems(i))
        macro = attempt(lambda: shape.OnAction)
        active_x = attempt(lambda: shape.Type) == 12
        if not macro and not active_x:
            return
        # Collect every text that could be the button's label
        texts = [attempt(lambda: shape.TextFrame.Characters().Text),
                 attempt(lambda: shape.TextFrame2.TextRange.Text),
                 attempt(lambda: shape.OLEFormat.Object.Object.Caption) if active_x else "",
                 attempt(lambda: shape.AlternativeText), attempt(lambda: shape.Name)]
        found.append({"sheet": sheet, "shape": shape, "macro": macro, "active_x": active_x,
                      "texts": [t for t in texts if isinstance(t, str) and t]})

    # Only the Template sheet is searched
    sheet = wb.Worksheets(BUTTON_SHEET)
    for shape in sheet.Shapes:
        look(sheet, shape)
    return found


# Pick the Generate PDF button; stop if there isn't exactly one
def choose_button(buttons: list[dict], wanted: str) -> dict:
    hits = [b for b in buttons if any(plain(wanted) in plain(t) for t in [*b["texts"], b["macro"].split("!")[-1]])]
    if hits and len({(b["macro"] or id(b)) for b in hits}) == 1:
        return hits[0]
    listing = "\n".join(f"   sheet '{b['sheet'].Name}': {b['texts'][:1]} -> {b['macro'] or 'ActiveX button'}" for b in buttons)
    raise RuntimeError(f"Found {len(hits)} buttons matching '{wanted}'. Set MACRO_NAME in footwear_declaration.py. "
                       f"Buttons on the sheet:\n{listing or '   none'}")


# Open the workbook in Excel and run the Generate PDF macro
def run_macro(server_path: str) -> None:
    # Excel control (needs pywin32)
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    name = server_path.rsplit("/", 1)[-1]
    excel = win32com.client.Dispatch("Excel.Application")  # joins Excel if it is already open
    excel.Visible = True
    excel.UserControl = True  # Excel stays open afterwards, as when you click the button yourself
    # Use the workbook if it is already open, otherwise open it from SharePoint
    wb = next((w for w in excel.Workbooks if w.Name.lower() == name.lower()), None)
    if wb is None:
        say(f"Opening {name} in Excel (sign in there if it asks)...")
        wb = excel.Workbooks.Open(HOST + quote(server_path))
    if wb is None:
        raise RuntimeError("Excel did not open the workbook.")
    if wb.ReadOnly:
        say("  Note: the workbook opened read-only (someone else may have it locked).")

    say("Running the macro. If it shows a message in Excel, click it (it may be behind other windows)...")
    # Go to the Template sheet, then run the macro behind the button
    wb.Activate()
    wb.Worksheets(BUTTON_SHEET).Activate()
    if MACRO_NAME:
        excel.Run(f"'{wb.Name}'!{MACRO_NAME}")
    else:
        button = choose_button(find_buttons(wb), BUTTON_TEXT)
        if button["active_x"]:
            button["shape"].OLEFormat.Object.Object.Value = True  # this clicks an ActiveX button
        else:
            macro = button["macro"]
            excel.Run(macro if "!" in macro else f"'{wb.Name}'!{macro}")
    say("Macro finished. The workbook is left open in Excel.")


# After the macro: wait until all new PDFs have arrived in SharePoint
def wait_until_stable(sp: SharePoint, quiet_seconds: int = 60, limit_seconds: int = 1800) -> None:
    """Wait until the PDF folder stops changing (PDFs saved via OneDrive arrive with a delay)."""
    say("Waiting for the PDFs to finish arriving in SharePoint...")
    # Compare the folder every 5 seconds; finished after 60 seconds without changes
    previous, since, start = None, time.time(), time.time()
    while time.time() - start < limit_seconds:
        now = [(f["Name"], f["Length"], f["TimeLastModified"]) for f in sp.pdfs(PDF_FOLDER, SEND_FROM)]
        if now != previous:
            previous, since = now, time.time()
        elif time.time() - since >= quiet_seconds:
            return
        time.sleep(5)
    raise RuntimeError("The PDF folder was still changing after 30 minutes; nothing was sent.")


# ----------------------------------------------------------------- Outlook on the web
# Everything that talks to Outlook on the web
class Outlook:
    def __init__(self, page):
        self.page = page

    # Open the inbox; wait for a sign-in if Outlook asks for one
    def open_inbox(self) -> None:
        self.page.goto(INBOX_URL, wait_until="domcontentloaded", timeout=120_000)
        button = self.page.get_by_role("button", name="New mail").first
        try:
            button.wait_for(state="visible", timeout=60_000)
        except Exception:
            say("Sign in to Outlook in the Edge window - this carries on once you're in.")
            button.wait_for(state="visible", timeout=SIGN_IN_MS)

    # Count the emails with this subject in Sent Items
    def count_sent(self, subject: str) -> int:
        self.page.goto(SENT_URL, wait_until="domcontentloaded", timeout=120_000)
        rows = self.page.locator('[role="option"]')
        rows.first.wait_for(state="visible", timeout=90_000)
        self.page.wait_for_timeout(5_000)
        labels = rows.evaluate_all("els => els.map(e => e.getAttribute('aria-label') || e.innerText)")
        # Match the whole number only, so 123 doesn't match 1234
        whole = re.compile(rf"(?<![A-Za-z0-9]){re.escape(subject)}(?![A-Za-z0-9])")
        return sum(bool(whole.search(label)) for label in labels)

    # Find a box in the email form (To, Cc, Subject, body)
    def _box(self, selector: str, what: str, timeout: int = 30_000):
        box = self.page.locator(selector).first
        try:
            box.wait_for(state="visible", timeout=timeout)
        except Exception:
            raise NotSent(f"couldn't find the {what} box in Outlook") from None
        return box

    # Type the addresses into To or Cc and check they arrived
    def _recipients(self, label: str, addresses: list[str]) -> None:
        selector = f'div[role="textbox"][aria-label="{label}"], [aria-label="{label}"][contenteditable="true"]'
        # Outlook hides the Cc box until its button is clicked
        if label == "Cc" and not self.page.locator(selector).first.is_visible():
            self.page.get_by_role("button", name="Cc", exact=True).first.click(timeout=15_000)
        box = self._box(selector, label)
        box.click()
        # The ';' makes Outlook turn the text into a recipient
        for address in addresses:
            self.page.keyboard.type(address + ";", delay=10)
            self.page.wait_for_timeout(700)
        self.page.wait_for_timeout(1_500)
        content = box.evaluate("e => e.innerHTML").lower()
        missing = [a for a in addresses if a.lower() not in content]
        # Colleagues and groups are replaced by their display name, so for Cc only check it isn't empty.
        if (label == "To" and missing) or not box.inner_text().strip():
            raise NotSent(f"the {label} box doesn't show: {', '.join(missing or addresses)}")

    # Attach the PDF and wait until the upload has finished
    def _attach(self, pdf: Path) -> None:
        page = self.page
        attach = page.get_by_role("button", name=re.compile(r"^Attach( file)?", re.I)).first
        # If the paperclip isn't visible, it is on the Insert tab
        if not attach.is_visible():
            page.get_by_role("tab", name="Insert", exact=True).first.click(timeout=15_000)
        attach.click(timeout=15_000)
        browse = page.get_by_role("menuitem", name=re.compile("Browse this computer", re.I)).first
        browse.wait_for(state="visible", timeout=15_000)
        # Give Outlook the file instead of using the Windows file window
        with page.expect_file_chooser(timeout=30_000) as chooser:
            browse.click()
        chooser.value.set_files(str(pdf))

        # The full file name must be shown, and any upload progress must have ended.
        for _ in range(90):
            shown = page.evaluate(
                """name => [...document.querySelectorAll('[aria-label],[title]')].some(e =>
                       ((e.getAttribute('aria-label') || '') + ' ' + (e.title || '')).includes(name))
                   || document.body.innerText.includes(name)""", pdf.name)
            uploading = page.locator('[role="progressbar"]:visible').count()
            if shown and not uploading:
                page.wait_for_timeout(3_000)
                return
            page.wait_for_timeout(1_000)
        raise NotSent("the PDF did not finish attaching")

    # Fill in a new email: To, Cc, subject (the tracking number) and the PDF
    def compose(self, subject: str, pdf: Path):
        """Fill in a new email and return its Send button and message body."""
        page = self.page
        # Open a new email
        page.get_by_role("button", name="New mail").first.click(timeout=60_000)
        send = page.get_by_role("button", name="Send", exact=True).first
        send.wait_for(state="visible", timeout=60_000)
        # Fill in To, Cc, subject and attachment
        self._recipients("To", TO)
        self._recipients("Cc", CC)
        box = self._box('input[aria-label="Subject"], input[placeholder="Add a subject"]', "Subject")
        box.fill(subject)
        self._attach(pdf)
        # Last check before sending, and a screenshot as proof
        if box.input_value() != subject:
            raise NotSent("the subject did not stay filled in")
        body = self._box('div[role="textbox"][aria-label^="Message body"], [aria-label^="Message body"]', "message body")
        SHOTS.mkdir(exist_ok=True)
        page.screenshot(path=str(SHOTS / f"{re.sub(r'[^A-Za-z0-9-]', '_', subject)}.png"))
        return send, body

    # Fill in an email but leave it in Drafts (used for testing)
    def prepare_draft(self, subject: str, pdf: Path) -> None:
        self.open_inbox()
        self.compose(subject, pdf)
        self.page.wait_for_timeout(10_000)  # let Outlook save it in Drafts

    # Send one email and prove that it is in Sent Items
    def send(self, subject: str, pdf: Path, about_to_send) -> None:
        page = self.page
        # Step 1: prepare the email. Any problem here means nothing was sent
        try:
            self.open_inbox()
            before = self.count_sent(subject)
            send, body = self.compose(subject, pdf)
        except NotSent:
            raise
        except Exception as exc:
            raise NotSent(str(exc).splitlines()[0]) from exc
        about_to_send()  # from here on a problem means "not confirmed", never "not sent"
        # Step 2: press Send, and confirm if Outlook asks 'Send anyway'
        try:
            send.click()
            anyway = page.get_by_role("button", name="Send anyway", exact=True).first
            for _ in range(90):
                page.wait_for_timeout(1_000)
                if anyway.is_visible():
                    anyway.click(timeout=3_000)
                elif body.count() == 0:
                    break
            else:
                raise RuntimeError("the email was still open after pressing Send")
            # Step 3: wait, then look for the email in Sent Items (up to 3 times)
            page.wait_for_timeout(UNDO_SEND_MS)
            for _ in range(3):
                if self.count_sent(subject) > before:
                    return
                page.wait_for_timeout(10_000)
        except Exception as exc:
            raise NotConfirmed(str(exc).splitlines()[0]) from exc
        raise NotConfirmed("it is not in Sent Items")


# ----------------------------------------------------------------- main steps
# Print the list of PDFs and what will happen to each one
def show(rows) -> None:
    say(f"\n{len(rows)} PDF(s) in the folder:")
    for f, number, action, reason in rows:
        say(f"  {action.upper():4}  {f['Name']}   subject: {number or '???'}{'   (' + reason + ')' if reason else ''}")
    say("")


# Go through the list: download each PDF, email it, then move it to Sent
def process(sp, outlook, rows, tmp: Path) -> int:
    """Email and move every file, one at a time. Returns the number of problems."""
    sent = problems = failures = 0  # failures: in a row
    for f, number, action, reason in rows:
        name = f["Name"]
        # Stop when the limit of emails per run is reached
        if action == "send" and MAX_EMAILS and sent >= MAX_EMAILS:
            say(f"Stopped at the limit of {MAX_EMAILS} email(s) (MAX_EMAILS); the rest wait for the next run.")
            break
        # Leave this file alone
        if action == "skip":
            problems += "already in Sent" not in reason
            continue
        # Something is wrong in general: stop instead of failing on every file
        if failures >= 3:
            say("Stopped after 3 failures in a row; the rest wait for the next run.")
            break
        try:
            # Download the PDF, email it, and note every step in the log
            if action == "send":
                pdf = tmp / name
                sp.download(f, pdf)
                say(f"Emailing {name} ...")
                outlook.send(number, pdf, lambda: write_log(name, number, "SENDING"))
                write_log(name, number, "SENT")
                sent += 1
                pdf.unlink()
            # The email is confirmed (or was sent earlier), so move the PDF to Sent
            sp.move_to_sent(f)
            write_log(name, number or "", "MOVED")
            failures = 0
            say(f"  Done: {name} {'sent and ' if action == 'send' else ''}moved to Sent.")
        # Not sent: leave the file for the next run and go on
        except NotSent as exc:
            problems += 1
            failures += 1
            say(f"  NOT sent: {name} - {exc}. It stays in the folder for the next run.")
        # Not sure if it was sent: stop everything so you can check
        except NotConfirmed as exc:
            say(f"  NOT CONFIRMED: {name} - {exc}. Check Sent Items and Drafts before doing anything else.")
            say("Stopping here so nothing is sent twice.")
            problems += 1
            break
        # Any other problem (e.g. the move failed): report it and go on
        except Exception as exc:
            problems += 1
            failures += 1
            say(f"  PROBLEM with {name}: {exc}")
    say(f"\nEmails sent: {sent}. Problems to look at: {problems}.")
    return problems


# Start of the program
def main() -> int:
    # What was asked for: preview, draft, one, run or send (and a file name, if given)
    mode = sys.argv[1] if len(sys.argv) in (2, 3) else ""
    only = sys.argv[2] if len(sys.argv) == 3 else ""
    if (mode not in ("preview", "draft", "one", "run", "send", "looker")
            or (mode == "one") != bool(only) and mode != "draft"):
        print(__doc__)
        return 1
    # Safety: never send without a start date
    if mode not in ("preview", "looker") and not only and not SEND_FROM:
        say("STOPPED: set SEND_FROM at the top of footwear_declaration.py first, so old PDFs are not emailed.")
        return 1
    if sys.platform == "win32":  # no idle sleep while this runs; ends with the process
        import ctypes
        ctypes.windll.kernel32.SetThreadExecutionState(0x80000001)
    from playwright.sync_api import sync_playwright

    # Open Edge with your saved sign-in
    # (a temporary folder holds each PDF while it is being emailed; it is removed at the end)
    with sync_playwright() as p, tempfile.TemporaryDirectory() as tmp:
        ctx = p.chromium.launch_persistent_context(
            str(PROFILE), channel=CHANNEL, headless=False, viewport={"width": 1600, "height": 1000},
            ignore_default_args=["--enable-automation"], accept_downloads=True,
            args=["--disable-blink-features=AutomationControlled"])
        try:
            # Use the Edge tab, and sign in to SharePoint
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            sp = SharePoint(ctx, page)
            # 'looker' only gets the raw data
            if mode == "looker":
                get_raw_data(ctx, sp)
                return 0
            sp.pdfs(SENT_FOLDER, "2100")  # the Sent folder must be reachable before anything is generated
            # Only 'run' gets the Looker data and generates new PDFs with the macro
            if mode == "run":
                get_raw_data(ctx, sp)          # 1. Looker -> Downloads -> Raw Data
                run_macro(sp.workbook_path())  # 2. the Generate PDF macro in Excel
                wait_until_stable(sp)          # 3. wait for the new PDFs in SharePoint
            # List the PDFs waiting in the PDF folder
            files = sp.pdfs(PDF_FOLDER, "" if only else SEND_FROM)
            # A single named file was asked for
            if only:
                files = [f for f in files if f["Name"].lower() == only.lower()]
                if len(files) != 1:
                    say(f"STOPPED: {only} is not in the PDF folder.")
                    return 1
            # No start date yet: only show how many PDFs there are per day
            elif not SEND_FROM:
                say("SEND_FROM is not set. PDFs in the folder by created date (UTC):")
                for day, count in sorted(Counter(f["Created"][:10] for f in files).items()):
                    say(f"  {day}: {count}")
                return 0
            # Decide what happens to each file and show the list
            rows = plan(files, [f["Name"] for f in sp.pdfs(SENT_FOLDER)], read_log())
            show(rows)
            # 'preview' stops here
            if mode == "preview":
                say(f"Workbook for the macro: {sp.workbook_path()}")
                say("Preview only: nothing was generated, sent or moved.")
                return 0
            # 'draft': fill in one email without sending it
            if mode == "draft":
                row = next((r for r in rows if r[2] == "send"), None)
                if row is None:
                    say("There is no file to send, so there is nothing to draft.")
                    return 0
                pdf = Path(tmp) / row[0]["Name"]
                sp.download(row[0], pdf)
                Outlook(page).prepare_draft(row[1], pdf)
                say(f"Draft filled in but NOT sent: {pdf.name}. Check it in Drafts / {SHOTS}, then delete it.")
                return 0
            # 'run', 'send' and 'one': send the emails and move the files
            return 1 if process(sp, Outlook(page), rows, Path(tmp)) else 0
        finally:
            ctx.close()


# Start the program; show a short message if something goes wrong
if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as error:
        print(f"STOPPED: {error}", flush=True)
        sys.exit(1)
