"""Monthly Billing and SAP Ariba SES status tabs for Ekta Live dashboard.

SES collection uses three separate local Playwright browser profiles. "Open Ariba account N"
opens that account's browser, clicks Supplier, types the email and password read from the local
file SES_Credential.xlsx into the Ariba login page, then clicks Fulfillment > Service Sheets.
The credentials are never shown on screen, logged or saved by this app, and any MFA / security
code is still entered by the user in the browser window.
This is intended for a locally run Streamlit dashboard. Check company/SAP policy before
automating access, and prefer an approved SAP API if access becomes available.
"""
from __future__ import annotations

import re
import html
import queue
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from datetime import datetime

import pandas as pd
import streamlit as st

import ui_kit   # shared cards, chips and drop-downs (ui_kit.py, same folder)
import config   # every folder and database setting lives in config.py

from analysis_tabs import placeholder_tab

ARIBA_SES_URL = "https://service.ariba.com/"
PROFILE_ROOT = config.PROJECT_DIR / "ariba_browser_profiles"      # saved logins - never upload this folder
EXPECTED_COLUMNS = [
    "Account", "Service Sheet #", "Customer", "Related PO", "Date", "Amount",
    "Currency", "Routing Status", "Status"
]
BROWSER_CHANNEL = "msedge"                       # the browser used for the Ariba windows
BROWSER_HEADLESS = False                         # False = you can see the windows (needed for any security code)
CREDENTIAL_FILE_NAME = "SES_Credential.xlsx"     # looked for in Worksheets, then next to this file, then its parent folder
LOGIN_WAIT_MS = 180_000                          # how long to wait for the Ariba menu (time for any MFA code)
ACCOUNT_SCAN_MAX = 20                            # highest account number looked for in SES_Credential.xlsx
OPEN_STAGGER_SECONDS = 2.0                       # gap between starting each account's window (Edge starts cleaner)
PAGE_LOAD_TIMEOUT_MS = 60_000                    # how long to wait for an Ariba page to finish loading
MAX_ROWS_PER_ACCOUNT = 500                       # safety cap only: ALL pages are read, up to this many rows per account
BROWSER_ARGS = [                                 # keep a window fully alive even when another window covers it
    "--disable-background-timer-throttling",
    "--disable-renderer-backgrounding",
    "--disable-backgrounding-occluded-windows",
]
SES_CACHE_FILE = config.WORKSHEETS_DIR / "ses_status_cache.csv"        # rows from the last refresh
SES_CHANGELOG_FILE = config.WORKSHEETS_DIR / "ses_status_changes.csv"  # every status change seen
CHANGELOG_COLUMNS = ["Changed At", "Account", "Service Sheet #", "Customer", "Related PO",
                     "Amount", "Currency", "Previous Status", "New Status"]
SKIPPED_ROWS = {}                                # account label -> rows that looked misread and were left out

# Display name for each Ariba account number. ONLY the label changes: sign-in, the saved browser
# profiles (ariba_browser_profiles/account_N) and SES_Credential.xlsx still use the account NUMBER,
# so nothing has to be logged in again.
# For a 4th / 5th ... ID in SES_Credential.xlsx, add  4: "Name", 5: "Name"  here (otherwise it shows as "Account 4").
ACCOUNT_NAMES = {1: "Rajasthan", 2: "Haryana", 3: "Gujarat"}
_LEGACY_ACCOUNT_LABELS = {f"Account {n}": name for n, name in ACCOUNT_NAMES.items()}


def _account_name(n) -> str:
    """1 -> 'Rajasthan', 2 -> 'Haryana', 3 -> 'Gujarat' (anything else -> 'Account N')."""
    try:
        return ACCOUNT_NAMES.get(int(n), f"Account {n}")
    except (TypeError, ValueError):
        return f"Account {n}"


def _relabel_accounts(df: pd.DataFrame) -> pd.DataFrame:
    """Files saved before this change say 'Account 1/2/3'. Rename them on load so old rows still
    match the new state labels (otherwise every sheet would look 'new' and status changes be missed)."""
    if "Account" in df.columns and len(df):
        df = df.copy()
        df["Account"] = df["Account"].replace(_LEGACY_ACCOUNT_LABELS)
    return df
# Status words as Ariba shows them (compared in lower case). Anything not listed shows as a grey dot.
ATTENTION_STATUSES = {"failed", "rejected"}          # these need you to act
STATUS_ICON = {
    "invoiced": "✅", "approved": "🟢", "submitted": "🟡", "pending": "🟡",
    "failed": "❌", "rejected": "❌", "sent": "📤", "draft": "⚪", "cancelled": "⚫",
}
# Ariba prints the currency (INR) in its own cell right after Amount, with no header.
CURRENCY_CODES = {"INR", "USD", "EUR", "GBP", "AED", "SGD", "CAD", "AUD", "JPY", "CNY",
                  "CHF", "SAR", "QAR", "HKD"}
_CURRENCY_RE = "|".join(sorted(CURRENCY_CODES))
# Column titles (and the currency word) are never real data. Ariba's sortable header cells
# are links too, so they can look like a service sheet unless we recognise and drop them.
HEADER_LABELS = {
    "service sheet", "service sheet number", "customer", "related po", "related purchase order",
    "purchase order", "date", "amount", "currency", "routing status", "status", "inr",
}


def render_monthly_billing(conn_str: str):
    placeholder_tab(
        "💰 Monthly Billing",
        "What can be billed for each machine and site this month, and is anything "
        "holding the bill back?",
        planned=[
            "Billing data per machine and month: closing HMR, hours run, diesel issued, "
            "containers moved (whatever each site bills on)",
            "Per-site billing method, because every site verifies and receives its data differently",
            "Deductions to check before invoicing: breakdown above the allowed limit, "
            "hours below the minimum",
            "A ready table to hand over to the invoice department",
        ],
        needs=[
            "Total HMR, diesel and breakdown (available in SQL)",
            "Containers moved (to be confirmed in raw_fetched)",
            "Hiring charges, rates and allowed / minimum hours (PO register - parked for later)",
        ],
    )


def _clean_cell(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()


# ------------------------------------------------------------
# AUTO SIGN-IN: read SES_Credential.xlsx, click Supplier, log in, open Service Sheets
# ------------------------------------------------------------

class _AutoLoginError(RuntimeError):
    """A sign-in step that failed; .step names it so the dashboard can say where it stopped."""

    def __init__(self, step: str, message: str):
        super().__init__(f"{step} - {message}")
        self.step = step


def _norm_text(value) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip().lower()


_EMAIL_LABEL = r"e-?mail|user ?name|user ?id"
_LABEL_ONLY = re.compile(
    r"^(?:\d+\s*)?(?:account\s*\d*\s*)?(?:e-?mail(?: id| address)?|user ?name|user ?id|password|pass)(?:\s*\d+)?\s*:?$")


def _find_credential_file() -> Path:
    here = Path(__file__).resolve().parent
    for folder in (config.WORKSHEETS_DIR, here, here.parent):
        candidate = folder / CREDENTIAL_FILE_NAME
        if candidate.exists():
            return candidate
    raise _AutoLoginError("Read credentials", f"{CREDENTIAL_FILE_NAME} was not found in {config.WORKSHEETS_DIR}, {here} or {here.parent}")


def _creds_from_table(raw: pd.DataFrame, n: int):
    """Layout A: a header row (Email Id | Password, optionally an Account / No column) and one row per account."""
    for hr in range(min(len(raw), 10)):
        heads = [_norm_text(v) for v in raw.iloc[hr].tolist()]
        email_col = next((i for i, h in enumerate(heads) if re.search(_EMAIL_LABEL, h) and not re.search(r"\d", h)), None)
        pass_col = next((i for i, h in enumerate(heads) if "pass" in h and not re.search(r"\d", h)), None)
        if email_col is None or pass_col is None:
            continue
        acct_col = next((i for i, h in enumerate(heads) if i not in (email_col, pass_col) and re.fullmatch(
            r"(account( no\.?| number)?|acct|a/c|sr\.? ?no\.?|s\.? ?no\.?|sl\.? ?no\.?|no\.?|#|id)", h)), None)
        data = raw.iloc[hr + 1:]
        if acct_col is not None:
            hit = data[data.iloc[:, acct_col].map(lambda v: re.sub(r"\D", "", str(v)) == str(n))]
        else:
            hit = data.iloc[n - 1:n]                       # no account column: the Nth row is account N
        if hit.empty:
            continue
        email, pwd = str(hit.iloc[0, email_col]).strip(), str(hit.iloc[0, pass_col]).strip()
        if email and pwd:
            return email, pwd
    return None


def _creds_from_labels(raw: pd.DataFrame, n: int):
    """Layout B: labels that carry the account number ('1 Email Id', 'Password 1'), value to the right or below."""
    def value_for(kind_regex):
        rows, cols = raw.shape
        for r in range(rows):
            for c in range(cols):
                text = _norm_text(raw.iat[r, c])
                if not text or len(text) > 40 or re.sub(r"\D", "", text) != str(n) or not re.search(kind_regex, text):
                    continue
                for cc in range(c + 1, min(c + 3, cols)):                     # to the right
                    cand = str(raw.iat[r, cc]).strip()
                    if cand and not _LABEL_ONLY.fullmatch(_norm_text(cand)):
                        return cand
                if r + 1 < rows:                                              # or just below
                    cand = str(raw.iat[r + 1, c]).strip()
                    if cand and not _LABEL_ONLY.fullmatch(_norm_text(cand)):
                        return cand
        return None
    email, pwd = value_for(_EMAIL_LABEL), value_for(r"pass")
    return (email, pwd) if email and pwd else None


def _creds_transposed(raw: pd.DataFrame, n: int):
    """Layout C: rows labelled 'Email Id' / 'Password', one column per account (1, 2, 3 or 'Account 1')."""
    email_row = pass_row = None
    for r in range(len(raw)):
        label = next((_norm_text(v) for v in raw.iloc[r].tolist() if _norm_text(v)), "")
        if re.fullmatch(rf"(?:{_EMAIL_LABEL})(?: id| address)?\s*:?", label) and email_row is None:
            email_row = r
        elif re.fullmatch(r"password\s*:?", label) and pass_row is None:
            pass_row = r
    if email_row is None or pass_row is None:
        return None
    for r in range(min(email_row, pass_row)):
        for c in range(raw.shape[1]):
            if re.fullmatch(r"(?:account|acct|a/c)?\s*0*" + str(n), _norm_text(raw.iat[r, c])):
                email, pwd = str(raw.iat[email_row, c]).strip(), str(raw.iat[pass_row, c]).strip()
                if email and pwd:
                    return email, pwd
    return None


def _creds_from_account_rows(raw: pd.DataFrame, n: int):
    """Layout E: no headers, each row is  'Account 1 | email | password'."""
    for r in range(len(raw)):
        cells = [str(v).strip() for v in raw.iloc[r].tolist()]
        non_empty = [c for c in cells if c]
        if not non_empty or not re.fullmatch(r"(?:account|acct|a/c)?\s*0*" + str(n), _norm_text(non_empty[0])):
            continue
        for i, cell in enumerate(non_empty[1:], start=1):
            if "@" in cell and i + 1 < len(non_empty):
                return cell, non_empty[i + 1]
    return None


def _load_credential_sheets():
    """Open SES_Credential.xlsx once -> (path, {sheet name: raw table}). Never printed or logged."""
    path = _find_credential_file()
    try:
        sheets = pd.read_excel(path, sheet_name=None, header=None, dtype=str, keep_default_na=False)
    except Exception as exc:
        raise _AutoLoginError("Read credentials", f"could not open {path.name} ({type(exc).__name__}). Close it in Excel and try again.")
    return path, sheets


def _read_credentials(account_no: int, loaded=None):
    """Return (email, password) for this account from SES_Credential.xlsx. Never printed or logged."""
    path, sheets = loaded or _load_credential_sheets()
    for raw in sheets.values():
        for reader in (_creds_from_table, _creds_from_labels, _creds_transposed, _creds_from_account_rows):
            found = reader(raw, account_no)
            if found:
                return found
    raise _AutoLoginError(
        "Read credentials",
        f"no email and password for account {account_no} ({_account_name(account_no)}) found in {path.name}. "
        "Expected columns like  Account | Email Id | Password  with one row per account.")


def _discover_accounts() -> list:
    """Every account number that has BOTH an email and a password in SES_Credential.xlsx, e.g. [1, 2, 3, 4, 5].
    Stops after 3 empty numbers in a row, so a gap (1, 2, 4) is still handled."""
    loaded = _load_credential_sheets()
    found, misses = [], 0
    for n in range(1, ACCOUNT_SCAN_MAX + 1):
        try:
            _read_credentials(n, loaded)
            found.append(n)
            misses = 0
        except _AutoLoginError:
            misses += 1
            if found and misses >= 3:
                break
    if not found:
        raise _AutoLoginError("Read credentials",
                              f"no account with an email and password was found in {loaded[0].name}. "
                              "Expected columns like  Account | Email Id | Password  with one row per account.")
    return found


def _first_visible(page, make_candidates, timeout_ms: int):
    """Wait until one of several possible locators is visible; return it, or None on timeout."""
    deadline = time.monotonic() + timeout_ms / 1000
    while True:
        for loc in make_candidates(page):
            try:
                first = loc.first
                if first.is_visible():
                    return first
            except Exception:
                pass
        if time.monotonic() >= deadline:
            return None
        page.wait_for_timeout(300)


def _named(page, words: str, roles=("link", "button", "menuitem", "tab")):
    rx = re.compile(rf"^\s*(?:{words})\s*$", re.I)
    return [page.get_by_role(r, name=rx) for r in roles] + [page.get_by_text(rx)]


def _supplier_candidates(p):
    return _named(p, r"supplier(?:\s+(?:log ?in|sign ?in))?")


def _login_opener_candidates(p):
    return _named(p, r"log ?in|sign ?in", roles=("button", "link"))


def _email_candidates(p, strict=False):
    found = [p.locator("input[type='email']"),
             p.get_by_label(re.compile(r"user ?name|e-?mail|user ?id", re.I)),
             p.locator("input[name*='user' i], input[name*='mail' i], input[id*='user' i], input[id*='mail' i]")]
    if not strict:
        found.append(p.locator("input[type='text']"))          # last resort once we know it is the login page
    return found


def _password_candidates(p):
    return [p.locator("input[type='password']")]


def _submit_candidates(p):
    rx = re.compile(r"^\s*(?:log ?in|sign ?in|submit|continue|next)\s*$", re.I)
    return [p.get_by_role("button", name=rx), p.locator("input[type='submit']"), p.get_by_role("link", name=rx)]


def _fulfillment_candidates(p):
    return _named(p, r"fulfil?lment")


def _service_sheet_candidates(p):
    return _named(p, r"service sheets?", roles=("link", "menuitem", "button", "tab"))


def _switch_to_newest_tab(context, page, tabs_before: int):
    """Clicking Supplier may open the login in a NEW tab. If so, carry on in that tab."""
    page.wait_for_timeout(2500)
    open_pages = [pg for pg in context.pages if not pg.is_closed()]
    if len(open_pages) > tabs_before:
        newest = open_pages[-1]
        try:
            newest.wait_for_load_state("domcontentloaded", timeout=20000)
        except Exception:
            pass
        newest.bring_to_front()
        return newest
    return page


_BUSY_SELECTOR = ("[class*='spinner' i], [class*='loading' i], [class*='busy' i], "
                  "[class*='progress' i], [aria-busy='true']")


def _wait_fully_loaded(page, timeout_ms: int = PAGE_LOAD_TIMEOUT_MS) -> None:
    """Wait until the page has REALLY finished loading: document loaded, network quiet, no spinner showing.
    Every step is best effort and time-limited, so a page that keeps polling in the background cannot hang us."""
    deadline = time.monotonic() + timeout_ms / 1000

    def left_ms() -> int:
        return max(1000, int((deadline - time.monotonic()) * 1000))

    for state in ("domcontentloaded", "load"):
        try:
            page.wait_for_load_state(state, timeout=left_ms())
        except Exception:
            pass
    try:
        page.wait_for_load_state("networkidle", timeout=min(left_ms(), 12000))
    except Exception:
        pass                                   # Ariba keeps small background requests going; that is fine
    busy_until = min(deadline, time.monotonic() + 8)          # never wait long for a spinner that does not go away
    while time.monotonic() < busy_until:
        try:
            busy = page.locator(_BUSY_SELECTOR).evaluate_all(
                """nodes => nodes.some(n => {
                    const r = n.getBoundingClientRect(); const s = getComputedStyle(n);
                    return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' &&
                           s.display !== 'none' && s.opacity !== '0';})""")
        except Exception:
            busy = False
        if not busy:
            break
        page.wait_for_timeout(500)


def _wait_for_list_ready(page, account_label: str = "", timeout_ms: int = PAGE_LOAD_TIMEOUT_MS) -> bool:
    """True once the Service Sheets list is drawn and its row count has stopped changing."""
    deadline = time.monotonic() + timeout_ms / 1000
    previous = -1
    while time.monotonic() < deadline:
        try:
            df, _ = _extract_rows(page, account_label or "x")
            n = len(df) if df is not None else 0
        except Exception:
            n = 0
        total = _ariba_total_count(page)
        if total == 0:
            return True                                    # an account with no service sheets at all
        if n and n == previous:
            return True
        previous = n
        page.wait_for_timeout(1000)
    return False


def _auto_login_and_open_service_sheets(context, state: dict, account_no: int, steps: list) -> None:
    """Supplier -> email -> password -> Fulfillment -> Service Sheets.
    state['page'] always holds the tab we are working in. Raises _AutoLoginError(step, ...)."""
    page = state["page"]

    already_in = _first_visible(page, _fulfillment_candidates, 3000) is not None
    if already_in:
        steps.append("Already signed in")
    else:
        at_login = _first_visible(page, lambda p: _password_candidates(p) + _email_candidates(p, strict=True), 2500)
        if at_login is None:
            # 1. click Supplier (it may sit inside a 'Log in' menu)
            sup = _first_visible(page, _supplier_candidates, 6000)
            if sup is None:
                opener = _first_visible(page, _login_opener_candidates, 3000)
                if opener is not None:
                    opener.click()
                    sup = _first_visible(page, _supplier_candidates, 6000)
            if sup is None:
                raise _AutoLoginError("Step 1 (click Supplier)", "no 'Supplier' link or button was found on the page")
            tabs_before = len([pg for pg in context.pages if not pg.is_closed()])
            sup.click()
            page = state["page"] = _switch_to_newest_tab(context, page, tabs_before)
            _wait_fully_loaded(page, 30000)                   # let the login page finish before typing into it
            steps.append("Clicked Supplier")

        # 2 + 3. read the credentials and type them in
        email, password = _read_credentials(account_no)
        steps.append(f"Read email and password for account {account_no} ({_account_name(account_no)}) from {CREDENTIAL_FILE_NAME}")
        email_box = _first_visible(page, _email_candidates, 25000)
        if email_box is None:
            raise _AutoLoginError("Step 2 (enter email)", "the email / user name box did not appear")
        email_box.click()
        email_box.fill(email)
        steps.append("Entered email")

        pwd_box = _first_visible(page, _password_candidates, 2500)
        if pwd_box is None:                                   # two-step login: email, Next, then password
            nxt = _first_visible(page, _submit_candidates, 3000)
            if nxt is not None:
                nxt.click()
            pwd_box = _first_visible(page, _password_candidates, 25000)
        if pwd_box is None:
            raise _AutoLoginError("Step 3 (enter password)", "the password box did not appear")
        pwd_box.click()
        pwd_box.fill(password)
        submit = _first_visible(page, _submit_candidates, 3000)
        if submit is not None:
            submit.click()
        else:
            pwd_box.press("Enter")
        steps.append("Entered password and pressed Log in")
        _wait_fully_loaded(page, 30000)

    # 4. Fulfillment (generous wait: any MFA / security code is typed by you in the browser)
    fulfil = _first_visible(page, _fulfillment_candidates, LOGIN_WAIT_MS)
    if fulfil is None:
        raise _AutoLoginError(
            "Step 4 (click Fulfillment)",
            "the Fulfillment menu did not appear. If Ariba asked for a code or security check, finish it "
            "in the browser window, then click 'Open Ariba account' again")
    fulfil.click()
    steps.append("Clicked Fulfillment")

    # 5. Service Sheets
    sheets = _first_visible(page, _service_sheet_candidates, 15000)
    if sheets is None:
        try:
            fulfil.hover()                                    # some menus only open on hover
        except Exception:
            pass
        sheets = _first_visible(page, _service_sheet_candidates, 6000)
    if sheets is None:
        raise _AutoLoginError("Step 5 (click Service Sheets)", "no 'Service Sheets' item appeared under Fulfillment")
    sheets.click()
    _wait_fully_loaded(page)
    try:                                                      # let the list itself finish loading
        page.wait_for_selector("table, [role='grid'], [role='table']", state="visible", timeout=30000)
    except Exception:
        pass
    if _wait_for_list_ready(page):
        steps.append("Clicked Service Sheets - list fully loaded")
    else:
        steps.append("Clicked Service Sheets - list is slow to load, will be checked again when reading")


class _AribaBrowserWorker:
    """Own all Playwright objects on one dedicated thread to avoid greenlet/thread errors."""

    def __init__(self):
        self.jobs = queue.Queue()
        self.ready = threading.Event()
        self.start_error = None
        self.thread = threading.Thread(target=self._run, name="ariba-playwright-worker", daemon=True)
        self.thread.start()
        if not self.ready.wait(timeout=15):
            raise RuntimeError("Ariba browser worker did not start in time.")
        if self.start_error:
            raise RuntimeError(self.start_error)

    def _run(self):
        try:
            from playwright.sync_api import sync_playwright
            self.pw = sync_playwright().start()
            self.contexts = {}
            self.pages = {}
        except Exception as exc:
            self.start_error = str(exc)
            self.ready.set()
            return
        self.ready.set()
        while True:
            job = self.jobs.get()
            if job is None:
                break
            action, account_no, result_queue = job
            try:
                if action == "open":
                    result = self._open(account_no)
                elif action == "refresh":
                    page = self.pages.get(account_no)
                    if page is None:
                        raise RuntimeError("Browser not opened yet. Open it and sign in first.")
                    if page.is_closed():
                        raise RuntimeError("Browser was closed. Reopen it and sign in again.")
                    result = _read_service_sheet_tables(page, f"{_account_name(account_no)}")
                else:
                    raise RuntimeError("Unknown browser action.")
                result_queue.put((True, result))
            except Exception as exc:
                result_queue.put((False, str(exc)))

    def _open(self, account_no):
        """Open (or reuse) the account's browser, then sign in and go to Service Sheets."""
        steps = []
        existing = self.pages.get(account_no)
        if existing is not None and not existing.is_closed():
            context = self.contexts[account_no]
            existing.bring_to_front()
            state = {"page": existing}
        else:
            PROFILE_ROOT.mkdir(parents=True, exist_ok=True)
            profile = PROFILE_ROOT / f"account_{account_no}"
            context = self.pw.chromium.launch_persistent_context(
                user_data_dir=str(profile),
                channel=BROWSER_CHANNEL,
                headless=BROWSER_HEADLESS,
                viewport={"width": 1440, "height": 900},
                args=BROWSER_ARGS + [f"--window-position={40 * (account_no - 1)},{30 * (account_no - 1)}"],
            )
            page = context.pages[0] if context.pages else context.new_page()
            page.goto(ARIBA_SES_URL, wait_until="domcontentloaded", timeout=60000)
            _wait_fully_loaded(page, 45000)
            self.contexts[account_no] = context
            self.pages[account_no] = page
            state = {"page": page}
            steps.append("Opened Ariba")

        try:
            _auto_login_and_open_service_sheets(context, state, account_no, steps)
            ok = True
            message = f"{_account_name(account_no)}: signed in and Service Sheets is open."
        except _AutoLoginError as exc:
            ok = False
            message = (f"{_account_name(account_no)} stopped at {exc}. The browser is still open - finish the "
                       "remaining steps by hand, then click Refresh.")
        except Exception as exc:
            ok = False
            message = (f"{_account_name(account_no)} stopped unexpectedly ({type(exc).__name__}: {exc}). "
                       "The browser is still open - continue by hand, then click Refresh.")
        finally:
            self.pages[account_no] = state["page"]          # keep the tab that is actually in use
        return {"ok": ok, "message": message, "steps": steps}

    def call(self, action, account_no, timeout=90):
        if not self.thread.is_alive():
            raise RuntimeError("Ariba browser worker stopped. Restart Streamlit and try again.")
        result_queue = queue.Queue(maxsize=1)
        self.jobs.put((action, account_no, result_queue))
        try:
            ok, result = result_queue.get(timeout=timeout)
        except queue.Empty:
            raise RuntimeError("Timed out waiting for the Ariba browser. Check that Edge is responsive.")
        if not ok:
            raise RuntimeError(result)
        return result


# One worker per Ariba account, each with its OWN thread and its OWN Playwright instance.
# (The Playwright sync API must stay on the thread that created it, so a single shared worker could only
# do one account at a time. With one worker per account the three accounts run side by side.)
# Kept at module scope, not in Streamlit session_state: Streamlit reruns run on new threads.
_ARIBA_WORKERS = {}
_ARIBA_WORKERS_LOCK = threading.Lock()


def _get_ariba_worker(account_no: int):
    with _ARIBA_WORKERS_LOCK:
        worker = _ARIBA_WORKERS.get(account_no)
    if worker is None or not worker.thread.is_alive():
        worker = _AribaBrowserWorker()                     # ~1 s to start; done outside the lock so 3 can start together
        with _ARIBA_WORKERS_LOCK:
            _ARIBA_WORKERS[account_no] = worker
    return worker


def _launch_account_browser(account_no: int):
    """Open/reuse a persistent Microsoft Edge profile via the dedicated browser thread."""
    try:
        from playwright.sync_api import sync_playwright  # noqa: F401
    except ImportError as exc:
        raise RuntimeError(
            "Playwright is not installed. In the same Python environment as Streamlit, "
            "run: python -m pip install playwright. Microsoft Edge must also be installed."
        ) from exc
    # long timeout: the sign-in may wait for you to type an MFA code in the browser
    return _get_ariba_worker(account_no).call("open", account_no, timeout=LOGIN_WAIT_MS / 1000 + 300)


def _extract_rows(page, account_label: str):
    """Read the rows of the Service Sheets grid that is on screen RIGHT NOW (one page of the list).
    Returns (DataFrame or None, number of misread rows left out)."""
    # Only inspect visible table/grid elements. Ariba has unrelated navigation,
    # footer and hidden accessibility tables that must not become SES records.
    table_data = page.locator(
        "table, [role='table'], [role='grid']"
    ).evaluate_all(
        """nodes => nodes.filter(node => {
            const r = node.getBoundingClientRect();
            const s = window.getComputedStyle(node);
            return r.width > 0 && r.height > 0 &&
                   s.display !== 'none' && s.visibility !== 'hidden';
        }).map(node => {
            const rowNodes = Array.from(node.querySelectorAll(
                ":scope > tbody > tr, :scope > thead > tr, :scope > tr, :scope > [role='row'], " +
                "tbody tr, thead tr, [role='row']"
            ));
            const rows = rowNodes.map(row => {
                const cells = Array.from(row.querySelectorAll(
                    ":scope > th, :scope > td, :scope > [role='columnheader'], " +
                    ":scope > [role='gridcell'], :scope > [role='cell'], " +
                    "th, td, [role='columnheader'], [role='gridcell'], [role='cell']"
                ));
                return cells.map(cell => ({
                    text: (cell.innerText || cell.textContent || '').trim(),
                    hasLink: !!cell.querySelector('a[href]')
                }));
            }).filter(row => row.length);
            return { rows };
        })"""
    )

    def norm(value):
        return re.sub(r"[^a-z0-9]+", " ", _clean_cell(value).lower()).strip()

    # Exact matches matter: using "status" as a substring accidentally selected
    # "Routing Status" for both columns, and "amount" cells can contain INR.
    aliases = {
        "Service Sheet #": {"service sheet", "service sheet number"},
        "Customer": {"customer"},
        "Related PO": {"related po", "related purchase order", "purchase order"},
        "Date": {"date"},
        "Amount": {"amount"},
        "Routing Status": {"routing status"},
        "Status": {"status"},
    }
    required = ("Service Sheet #", "Customer", "Related PO", "Amount", "Status")
    candidates = []
    skipped = 0                      # rows that look misread (values sitting in the wrong columns)

    for table in table_data:
        rows = table.get("rows", [])
        if len(rows) < 2:
            continue

        header_idx = None
        indexes = None
        header_len = 0
        for ri, row in enumerate(rows[:15]):
            headers = [norm(c["text"]) for c in row]
            idx = {}
            for col_name, accepted in aliases.items():
                idx[col_name] = next(
                    (i for i, h in enumerate(headers) if h in accepted),
                    None
                )
            # Real header row must contain exact labels and must have distinct
            # indexes for the Service Sheet, Customer, PO, Amount and Status.
            core_indexes = [idx[name] for name in required]
            if (
                all(i is not None for i in core_indexes)
                and len(set(core_indexes)) == len(core_indexes)
                and idx["Routing Status"] is not None
            ):
                header_idx, indexes, header_len = ri, idx, len(row)
                break
        if header_idx is None:
            continue

        output_rows = []
        for row in rows[header_idx + 1:]:
            cells = [c["text"] for c in row]
            service_idx = indexes["Service Sheet #"]
            if service_idx >= len(cells):
                continue
            service_sheet = _clean_cell(cells[service_idx])
            service_norm = norm(service_sheet)

            # Actual SES IDs are clickable links in the Ariba Service Sheets grid.
            # This excludes headings, menu items, footer text and filter controls.
            has_service_link = (
                service_idx < len(row) and bool(row[service_idx].get("hasLink"))
            )
            if not has_service_link or not service_sheet:
                continue
            if any(term in service_norm for term in (
                "service sheet", "search filter", "create invoice",
                "home enablement", "discovery workbench", "fulfillment",
                "invoices payments", "orders catalog", "track pending queue",
                "document archive", "privacy statement", "terms of use",
            )):
                continue

            # --- the column shift fix ---------------------------------------------
            # In the data rows Ariba puts the currency (INR) in an extra cell directly
            # after Amount, and that cell has no header. Every column to the RIGHT of
            # it (Routing Status, Status) is therefore one cell further right in the
            # data row than in the header row. Without this fix "INR" lands in Routing
            # Status, the routing value lands in Status, and Currency stays empty.
            amount_idx = indexes["Amount"]
            currency = ""
            split_at = None                      # position of the extra currency cell
            for pos in range(amount_idx + 1, min(amount_idx + 3, len(cells))):
                if _clean_cell(cells[pos]).upper() in CURRENCY_CODES:
                    split_at = pos
                    currency = _clean_cell(cells[pos]).upper()
                    break
            if (split_at is None and header_len and len(cells) == header_len + 1
                    and amount_idx + 1 < len(cells)):
                # one extra cell but no recognisable currency code (e.g. it is blank)
                split_at = amount_idx + 1
                guess = _clean_cell(cells[split_at]).upper()
                currency = guess if re.fullmatch(r"[A-Z]{3}", guess) else ""

            def get_value(name):
                idx = indexes.get(name)
                if idx is None:
                    return ""
                if split_at is not None and idx >= split_at:
                    idx += 1                     # skip over the extra currency cell
                return _clean_cell(cells[idx]) if idx < len(cells) else ""

            # Drop the header-label rows (e.g. "Related PO", "Status", "Routing Status", "Amount")
            # that were showing up as fake service sheets, plus any row missing its customer or PO.
            customer = get_value("Customer")
            related_po = get_value("Related PO")
            routing_status = get_value("Routing Status")
            status_value = get_value("Status")
            if service_norm in HEADER_LABELS:
                continue
            if not customer or not related_po:
                continue
            if any(norm(v) in HEADER_LABELS for v in (customer, related_po, routing_status, status_value)):
                continue

            amount_text = get_value("Amount")
            date_text = get_value("Date")

            # Skip rows whose values sit in the wrong columns. Ariba can show the same grid twice
            # (e.g. a scrolling copy without the first columns); read from it, the PO lands in
            # "Service Sheet #", the date in "Customer", the amount in "Related PO" and Amount and
            # Date come out empty. Those rows are copies of real sheets that were read correctly.
            date_like = re.compile(r"^\d{1,2}[ /-][A-Za-z0-9]{1,9}[ /-]\d{2,4}$")
            amount_like = re.compile(r"^[\d,]+\.\d{2}$")
            if (date_like.match(customer) or amount_like.match(related_po)
                    or not re.search(r"\d", amount_text) or not re.search(r"\d", date_text)):
                skipped += 1
                continue

            # Some Ariba versions print the currency inside the Amount cell instead.
            currency_match = re.search(rf"\b({_CURRENCY_RE})\b", amount_text, re.I)
            if currency_match:
                currency = currency_match.group(1).upper()
                amount_text = re.sub(
                    rf"\s*\b(?:{_CURRENCY_RE})\b\s*", " ", amount_text, flags=re.I
                ).strip()

            output_rows.append({
                "Account": account_label,
                "Service Sheet #": service_sheet,
                "Customer": customer,
                "Related PO": related_po,
                "Date": date_text,
                "Amount": amount_text,
                "Currency": currency,
                "Routing Status": routing_status,
                "Status": status_value,
            })

        if output_rows:
            candidates.append(pd.DataFrame(output_rows, columns=EXPECTED_COLUMNS))

    if not candidates:
        return None, skipped
    result = pd.concat(candidates, ignore_index=True)
    return result.drop_duplicates(subset=EXPECTED_COLUMNS).reset_index(drop=True), skipped


# ------------------------------------------------------------
# PAGING: Ariba shows 20 service sheets per page ("Service Sheets (35)", Page [1 v] >>)
# ------------------------------------------------------------

EXPECTED_TOTALS = {}                 # account label -> the "(35)" count Ariba shows above the list


def _ariba_total_count(page):
    """The number in the list heading, e.g. 'Service Sheets (35)' -> 35."""
    try:
        text = page.locator("body").inner_text(timeout=8000)
    except Exception:
        return None
    m = re.search(r"Service Sheets\s*\((\d[\d,]*)\)", text)
    return int(m.group(1).replace(",", "")) if m else None


def _page_select(page):
    """The 'Page [1 v]' drop-down: a <select> whose options are the page numbers. -> (select, [options])"""
    try:
        for sel in page.locator("select").all():
            try:
                if not sel.is_visible():
                    continue
                opts = [o.strip() for o in sel.locator("option").all_inner_texts()]
                if opts and all(re.fullmatch(r"\d+", o) for o in opts):
                    return sel, opts
            except Exception:
                continue
    except Exception:
        pass
    return None, []


def _selected_text(sel) -> str:
    try:
        return sel.evaluate("e => e.options[e.selectedIndex] ? e.options[e.selectedIndex].text.trim() : ''")
    except Exception:
        return ""


def _page_signature(page, account_label: str):
    """The first few service sheet numbers on screen - used to notice that the list changed page."""
    df, _ = _extract_rows(page, account_label)
    return tuple(df["Service Sheet #"].head(3)) if df is not None and len(df) else ()


def _settle_rows(page, account_label: str, max_ms: int = 6000) -> None:
    """After the list changed, wait until it has finished drawing (the row count stops changing)."""
    previous, waited = -1, 0
    while waited < max_ms:
        try:
            df, _ = _extract_rows(page, account_label)
            n = len(df) if df is not None else 0
        except Exception:
            n = 0
        if n and n == previous:
            return
        previous = n
        page.wait_for_timeout(500)
        waited += 500


def _wait_for_new_page(page, account_label: str, old_signature, tries: int = 20) -> bool:
    for _ in range(tries):                                # 20 tries = up to ~14 s
        page.wait_for_timeout(700)
        sig = _page_signature(page, account_label)
        if sig and sig != old_signature:
            _settle_rows(page, account_label)             # the new page must be fully drawn before we read it
            return True
    return False


def _next_page_control(page):
    """The '>>' control, for lists that have no page drop-down."""
    rx = re.compile(r"^\s*(?:next(?: page)?|>>|»|›)\s*$", re.I)
    return _first_visible(page, lambda p: [
        p.locator("a[title*='next' i], button[title*='next' i], [aria-label*='next' i], img[alt*='next' i]"),
        p.locator("a[class*='next' i], button[class*='next' i], a[id*='next' i]"),
        p.locator("img[src*='next' i]").locator("xpath=ancestor::a[1]"),
        p.get_by_role("link", name=rx), p.get_by_role("button", name=rx),
        p.get_by_text(re.compile(r"^\s*(?:>>|»|›)\s*$")),
        p.locator("xpath=//*[normalize-space(text())='Page']/following::a[not(contains(@class,'awmenuLink'))][1]"),
    ], 1500)


# ---- Ariba's "Page [1 v]" is a POP-UP MENU (not a <select>): click the arrow, then click a page number ----
_PAGE_ARROW = "xpath=//*[normalize-space(text())='Page']/following::a[contains(@class,'awmenuLink')][1]"


def _dismiss_open_menus(page) -> None:
    """Close any pop-up menu left open. An open menu sits on top of the page and makes every click
    time out with 'subtree intercepts pointer events'."""
    try:
        page.keyboard.press("Escape")
        page.wait_for_timeout(200)
    except Exception:
        pass


def _safe_click(locator, page, timeout_ms: int = 4000) -> bool:
    """Click. If something is in the way, close open menus and retry, then fall back to a script click."""
    try:
        locator.click(timeout=timeout_ms)
        return True
    except Exception:
        pass
    _dismiss_open_menus(page)
    try:
        locator.click(timeout=timeout_ms)
        return True
    except Exception:
        pass
    try:
        locator.evaluate("e => e.click()")
        return True
    except Exception:
        return False


_PAGE_ITEM_RX = re.compile(r"^(?:page\s*)?\d+(?:\s*(?:-|–|—|to)\s*\d+)?$", re.I)
PAGER_DEBUG = {}                     # state -> what the pager looked like when paging failed (shown in the dashboard)


def _visible_popup_links(page):
    """Every visible item of the pop-up menu that is open right now -> [(text, link)]."""
    links = []
    for sel in ("div[id$='_MovedCopy'] a[bh='PMI']", "a.w-pmi-item", "a[bh='PMI']"):
        try:
            loc = page.locator(sel)
            for i in range(loc.count()):
                el = loc.nth(i)
                try:
                    if not el.is_visible():
                        continue
                    text = " ".join(el.inner_text(timeout=1000).split())
                    if text:
                        links.append((text, el))
                except Exception:
                    continue
        except Exception:
            pass
        if links:
            break
    return links


def _page_menu_items(page):
    """The page entries of the open 'Page' menu -> [(label, link)]. Labels can be '2', 'Page 2' or '21 - 40'."""
    links = _visible_popup_links(page)
    pages = [(t, el) for t, el in links if _PAGE_ITEM_RX.match(t)]
    if len(pages) >= 2:
        return pages
    # a menu opened from the Page arrow that holds several short, similar labels is the page list
    if len(links) >= 2 and all(len(t) <= 14 for t, _ in links):
        return links
    return pages


def _open_page_menu(page):
    """Return the page entries, opening the menu first if it is not already open."""
    items = _page_menu_items(page)
    if items:
        return items
    if not _safe_click(page.locator(_PAGE_ARROW).first, page):
        return []
    for _ in range(10):
        page.wait_for_timeout(250)
        items = _page_menu_items(page)
        if items:
            return items
    return []


def _page_menu_labels(page):
    """All page labels offered by the 'Page' menu (empty list if this list has no such menu)."""
    labels = [t for t, _ in _open_page_menu(page)]
    _dismiss_open_menus(page)
    return labels


def _first_number(text: str) -> str:
    m = re.search(r"\d+", text or "")
    return m.group(0) if m else ""


def _current_page_text(page) -> str:
    try:
        return page.locator(_PAGE_ARROW).first.inner_text(timeout=1500)
    except Exception:
        return ""


def _go_to_page(page, label: str) -> bool:
    for text, link in _open_page_menu(page):
        if text == label:
            return _safe_click(link, page)
    _dismiss_open_menus(page)
    return False


def _read_pages_via_menu(page, account_label: str, labels, add, total: int = 0, have=lambda: 0) -> None:
    """Read the page we are on, then every other page in the menu (stop early once all rows are read)."""
    add(*_extract_rows(page, account_label))
    current = _first_number(_current_page_text(page))
    done = set()
    for label in labels:
        if total and have() >= total:
            break
        if _first_number(label) == current and not done:         # this is the page we already read
            done.add(label)
            continue
        old_sig = _page_signature(page, account_label)
        if not _go_to_page(page, label):
            continue
        _wait_for_new_page(page, account_label, old_sig)
        add(*_extract_rows(page, account_label))
        done.add(label)


def _capture_pager_debug(page, account_label: str, rows_read=None, total=None) -> None:
    """Paging did not reach every row: remember what the pager looks like, so it can be fixed from facts."""
    info = [f"Rows read: {rows_read} | Count Ariba shows: {total}"]
    try:
        html_text = page.locator(
            "xpath=//*[normalize-space(text())='Page']/ancestor::*[self::tr or self::table or self::div][2]"
        ).first.evaluate("e => e.outerHTML")
        info.append("Pager HTML: " + re.sub(r"\s+", " ", html_text)[:2500])
    except Exception as exc:
        info.append(f"Could not read the area around the word 'Page' ({type(exc).__name__}).")
    info.append("Page arrow text: " + repr(_current_page_text(page)))
    try:
        layout = _pager_layout(page)
        if layout is None:
            info.append("The word 'Page' was not found on screen.")
        else:
            _lab, _right, _left = layout
            fmt = lambda items: [(o["tag"], o["text"], o["cls"], round(o["left"]), round(o["top"])) for o in items]
            info.append("Controls right of 'Page': " + str(fmt(_right)))
            info.append("Controls left of 'Page': " + str(fmt(_left)))
    except Exception as exc:
        info.append(f"Could not map the pager controls ({type(exc).__name__}).")
    try:
        _dismiss_open_menus(page)
        _safe_click(page.locator(_PAGE_ARROW).first, page)
        page.wait_for_timeout(700)
        info.append("Open menu items: " + str([t for t, _ in _visible_popup_links(page)][:40]))
    except Exception as exc:
        info.append(f"Could not open the Page menu ({type(exc).__name__}).")
    _dismiss_open_menus(page)
    try:
        shot = config.WORKSHEETS_DIR / f"ariba_pager_debug_{re.sub(r'[^A-Za-z0-9]+', '_', account_label)}.png"
        page.screenshot(path=str(shot))
        info.append(f"Screenshot of the page saved as: {shot}")
    except Exception:
        pass
    PAGER_DEBUG[account_label] = "\n".join(info)


# ---- Paging by SCREEN POSITION: finds the pager from the word "Page" and clicks what sits next to it,
# so it does not depend on Ariba's CSS class names (which differ between Ariba versions). ----
_PAGER_JS = """() => {
  const vis = e => { const r = e.getBoundingClientRect(); const s = getComputedStyle(e);
      return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none'; };
  const labels = Array.from(document.querySelectorAll('body *')).filter(
      e => vis(e) && e.children.length === 0 && (e.textContent || '').trim() === 'Page');
  if (!labels.length) return null;
  const lab = labels[0];
  lab.scrollIntoView({block: 'center', inline: 'nearest'});
  const lr = lab.getBoundingClientRect(); const cy = lr.top + lr.height / 2;
  const cls = e => { const c = e.className; return (c && c.baseVal !== undefined) ? c.baseVal : (c || ''); };
  const items = Array.from(document.querySelectorAll(
      'a, button, select, input, img, svg, [role=button], [onclick], [tabindex]')).filter(vis).map(e => {
      const r = e.getBoundingClientRect();
      const text = ((e.innerText || '') + ' ' + (e.value || '') + ' ' + (e.getAttribute('title') || '') + ' ' +
                    (e.getAttribute('aria-label') || '') + ' ' + (e.getAttribute('alt') || ''))
                   .replace(/\\s+/g, ' ').trim().slice(0, 40);
      return {tag: e.tagName.toLowerCase(), text: text, cls: String(cls(e)).slice(0, 60),
              left: r.left, right: r.right, top: r.top, bottom: r.bottom};
  }).filter(o => Math.abs((o.top + o.bottom) / 2 - cy) < 28 && (o.right - o.left) < 200);
  return {label: {left: lr.left, right: lr.right, top: lr.top, bottom: lr.bottom}, items: items};
}"""

_MENU_ITEMS_JS = """(box) => {
  const vis = e => { const r = e.getBoundingClientRect(); const s = getComputedStyle(e);
      return r.width > 0 && r.height > 0 && s.visibility !== 'hidden' && s.display !== 'none'; };
  return Array.from(document.querySelectorAll('body *')).filter(e => vis(e) && e.children.length === 0)
    .map(e => ({text: (e.textContent || '').trim().replace(/\\s+/g, ' '), r: e.getBoundingClientRect()}))
    .filter(o => /^(page\\s*)?\\d{1,3}(\\s*(-|–|—|to)\\s*\\d{1,3})?$/i.test(o.text) &&
                 o.r.top >= box.top - 4 && o.r.top < box.top + 500 &&
                 o.r.left >= box.left && o.r.right <= box.right)
    .map(o => ({text: o.text, left: o.r.left, right: o.r.right, top: o.r.top, bottom: o.r.bottom}));
}"""

_NEXT_RX = re.compile(r"next|>>|»|›|chevron.?right|arrow.?right|forward", re.I)
_PREV_RX = re.compile(r"\bprev|previous|<<|«|‹|chevron.?left|arrow.?left", re.I)


def _pager_layout(page):
    """Where the pager is on screen -> (label box, controls right of 'Page', controls left of 'Page') or None.
    Each control is listed once (an icon inside a link counts as part of that link)."""
    try:
        info = page.evaluate(_PAGER_JS)
    except Exception:
        return None
    if not info:
        return None
    lab = info["label"]

    def one_per_control(items):
        items = sorted(items, key=lambda o: (o["left"], -(o["right"] - o["left"])))
        kept = []
        for o in items:
            if kept and o["left"] < kept[-1]["right"] - 1:
                continue                                   # sits inside the previous control
            kept.append(o)
        return kept

    right = one_per_control([o for o in info["items"] if o["left"] >= lab["right"] - 2])
    left = one_per_control([o for o in info["items"] if o["right"] <= lab["left"] + 2])
    left.reverse()                                         # nearest to the word 'Page' first
    return lab, right, left


def _click_at(page, box) -> bool:
    try:
        page.mouse.click((box["left"] + box["right"]) / 2, (box["top"] + box["bottom"]) / 2)
        page.wait_for_timeout(250)
        return True
    except Exception:
        return False


def _ensure_on_list(page, account_label: str) -> None:
    """If an earlier step left the browser on some other page, go back to the Service Sheets list."""
    for _ in range(3):
        if _page_signature(page, account_label):
            return
        _dismiss_open_menus(page)
        try:
            page.go_back(wait_until="domcontentloaded", timeout=15000)
        except Exception:
            return
        _wait_fully_loaded(page, 20000)


def _walk_with_geometry(page, account_label: str, add, target: int, have, direction: str = "next") -> None:
    """Click the pager's next (or previous) arrow again and again, reading every page, until nothing changes.
    Every click is checked: if the list did not change, that control was the wrong one and the next is tried."""
    preferred = None                                        # where the working arrow sat, relative to the word 'Page'
    for _ in range(80):
        if (target and have() >= target) or have() >= MAX_ROWS_PER_ACCOUNT:
            return
        layout = _pager_layout(page)
        if layout is None:
            return
        lab, right, left = layout
        if direction == "next":
            explicit = [o for o in right if _NEXT_RX.search(f"{o['text']} {o['cls']}")]
            rest = right[1:]                                # right[0] is normally the 'Page [1 v]' drop-down itself
            if len(rest) >= 2:
                rest = rest[:-1]                            # the last control is the table-settings icon
            cands = explicit + [o for o in rest if o not in explicit] + [o for o in right[:1] if o not in explicit]
        else:
            explicit = [o for o in left if _PREV_RX.search(f"{o['text']} {o['cls']}")]
            cands = explicit + [o for o in left[:2] if o not in explicit]
        if preferred is not None:
            cands.sort(key=lambda o: abs((o["left"] - lab["right"]) - preferred))
        cands = cands[:5]
        if not cands:
            return
        old_sig = _page_signature(page, account_label)
        moved = False
        for o in cands:
            _dismiss_open_menus(page)
            if not _click_at(page, o):
                continue
            if _wait_for_new_page(page, account_label, old_sig, tries=10):
                preferred = o["left"] - lab["right"]
                moved = True
                break
            _dismiss_open_menus(page)
            add(*_extract_rows(page, account_label))        # a slow page may have arrived just after the wait
        if not moved:
            return
        add(*_extract_rows(page, account_label))


def _menu_items_by_geometry(page, control):
    """Page numbers shown in the drop-down that is open under the control -> [{'text', left, right, top, bottom}]."""
    try:
        items = page.evaluate(_MENU_ITEMS_JS, {"top": control["bottom"], "left": control["left"] - 80,
                                               "right": control["right"] + 80})
    except Exception:
        return []
    seen, out = set(), []
    for it in sorted(items, key=lambda o: o["top"]):
        if it["text"] not in seen:
            seen.add(it["text"])
            out.append(it)
    return out


def _read_pages_via_geometry_menu(page, account_label: str, add, target: int, have) -> None:
    """Open the 'Page [1 v]' drop-down by position and click each page number in turn."""
    layout = _pager_layout(page)
    if not layout or not layout[1]:
        return
    control = layout[1][0]
    _click_at(page, control)
    page.wait_for_timeout(600)
    labels = [i["text"] for i in _menu_items_by_geometry(page, control)]
    _dismiss_open_menus(page)
    if len(labels) < 2:
        return
    for label in labels:
        if target and have() >= target:
            return
        layout = _pager_layout(page)
        if not layout or not layout[1]:
            return
        control = layout[1][0]
        if _first_number(control["text"]) == _first_number(label):
            continue                                        # we are already on this page
        old_sig = _page_signature(page, account_label)
        _click_at(page, control)
        page.wait_for_timeout(600)
        pick = next((i for i in _menu_items_by_geometry(page, control) if i["text"] == label), None)
        if pick is None:
            _dismiss_open_menus(page)
            continue
        _click_at(page, pick)
        _wait_for_new_page(page, account_label, old_sig, tries=10)
        add(*_extract_rows(page, account_label))


def _read_service_sheet_tables(page, account_label: str) -> pd.DataFrame:
    """Read EVERY page of the Service Sheets list (Ariba shows 20 per page) and join them."""
    _wait_for_list_ready(page, account_label)             # the first page must be fully drawn before we count anything
    total = _ariba_total_count(page)
    EXPECTED_TOTALS[account_label] = total
    target = min(total, MAX_ROWS_PER_ACCOUNT) if total else 0
    frames = []
    skipped_by_page = {}                                   # one count per distinct page, however often it was read

    def add(df, skipped):
        if df is not None and len(df):
            skipped_by_page[tuple(df["Service Sheet #"].head(3))] = skipped
            frames.append(df)

    def have_rows() -> int:
        return len(pd.concat(frames, ignore_index=True).drop_duplicates()) if frames else 0

    def still_short() -> bool:
        # If Ariba's "(73)" count could not be read, one page (20 rows) or less means we cannot be sure yet.
        return have_rows() < target if target else have_rows() <= 20

    _dismiss_open_menus(page)                          # a menu left open by an earlier step would block every click
    menu_labels = []

    # Strategy 1: a real <select> drop-down of page numbers
    sel, opts = _page_select(page)
    if sel is not None and len(opts) > 1:
        for opt in opts:
            sel, _ = _page_select(page)                    # look it up again: Ariba may redraw the control
            if sel is None:
                break
            if _selected_text(sel) != opt:
                old_sig = _page_signature(page, account_label)
                sel.select_option(label=opt)
                _wait_for_new_page(page, account_label, old_sig)
            add(*_extract_rows(page, account_label))
    else:
        add(*_extract_rows(page, account_label))           # always keep what is on screen first

    # Strategy 2: Ariba's "Page [1 v]" pop-up menu found by its CSS classes (only if rows are still missing)
    if still_short():
        menu_labels = _page_menu_labels(page)
        if len(menu_labels) > 1:
            _read_pages_via_menu(page, account_label, menu_labels, add, target, have=have_rows)

    # Strategy 3: find the pager by SCREEN POSITION next to the word "Page" and click its arrows.
    # Go back to page 1 first (previous arrow), then forward page by page until every row is read.
    if still_short():
        _ensure_on_list(page, account_label)
        _walk_with_geometry(page, account_label, add, target, have_rows, "prev")
        _walk_with_geometry(page, account_label, add, target, have_rows, "next")

    # Strategy 4: open the "Page [1 v]" drop-down by position and click each page number
    if still_short():
        _ensure_on_list(page, account_label)
        _read_pages_via_geometry_menu(page, account_label, add, target, have_rows)

    # Strategy 5 (last resort): the older ">>" lookup. Start again from page 1 so that the earlier
    # strategies cannot leave the browser on the last page.
    if still_short():
        _ensure_on_list(page, account_label)
        if menu_labels:
            _go_to_page(page, menu_labels[0])
            page.wait_for_timeout(1200)
        for _ in range(60):
            if target and have_rows() >= target:
                break
            nxt = _next_page_control(page)
            if nxt is None:
                break
            old_sig = _page_signature(page, account_label)
            if not _safe_click(nxt, page):
                break
            if not _wait_for_new_page(page, account_label, old_sig):
                break
            add(*_extract_rows(page, account_label))

    PAGER_DEBUG.pop(account_label, None)
    if frames and still_short():
        _capture_pager_debug(page, account_label, have_rows(), total)

    if not frames:
        raise RuntimeError(
            "Could not find the visible Ariba Service Sheets grid with its exact "
            "column headers. Make sure Fulfillment > Service Sheets is open and "
            "the service-sheet list has finished loading."
        )
    SKIPPED_ROWS[account_label] = sum(skipped_by_page.values())
    result = pd.concat(frames, ignore_index=True)
    return result.drop_duplicates(subset=EXPECTED_COLUMNS).reset_index(drop=True)


def _load_ses_cache() -> pd.DataFrame:
    """Rows saved by the last refresh. They are the 'before' picture, so a status change is still
    noticed after the dashboard was closed and opened again."""
    try:
        if SES_CACHE_FILE.exists():
            df = pd.read_csv(SES_CACHE_FILE, dtype=str, keep_default_na=False)
            if all(c in df.columns for c in EXPECTED_COLUMNS):
                return _relabel_accounts(df[EXPECTED_COLUMNS])
    except Exception:
        pass
    return pd.DataFrame(columns=EXPECTED_COLUMNS)


def _save_ses_cache(df: pd.DataFrame) -> None:
    try:
        df.to_csv(SES_CACHE_FILE, index=False, encoding="utf-8-sig")
    except Exception:
        pass            # a convenience only - never break the tab because of it


def _detect_status_changes(old: pd.DataFrame, new: pd.DataFrame) -> pd.DataFrame:
    """Service sheets that were in the previous data AND in the new data (same account and service
    sheet number) but now have a different Status. A first load has nothing to compare, so no changes."""
    empty = pd.DataFrame(columns=["Account", "Service Sheet #", "Customer", "Related PO", "Amount",
                                  "Currency", "Previous Status", "New Status"])
    if old is None or old.empty or new.empty:
        return empty
    old = old[old["Account"].isin(set(new["Account"]))]          # only the accounts that were just read
    if old.empty:
        return empty
    key = ["Account", "Service Sheet #"]
    before = old.drop_duplicates(key, keep="last")[key + ["Status"]].rename(columns={"Status": "Previous Status"})
    after = new.drop_duplicates(key, keep="last").rename(columns={"Status": "New Status"})
    both = after.merge(before, on=key, how="inner")
    same = (both["Previous Status"].astype(str).str.strip().str.lower()
            == both["New Status"].astype(str).str.strip().str.lower())
    changed = both[~same]
    return changed[["Account", "Service Sheet #", "Customer", "Related PO", "Amount", "Currency",
                    "Previous Status", "New Status"]].reset_index(drop=True)


def _append_changelog(changes: pd.DataFrame, when: datetime) -> None:
    try:
        log = changes.copy()
        log.insert(0, "Changed At", when.strftime("%d %b %Y, %I:%M %p"))
        log[CHANGELOG_COLUMNS].to_csv(SES_CHANGELOG_FILE, mode="a", index=False, encoding="utf-8-sig",
                                      header=not SES_CHANGELOG_FILE.exists())
    except Exception:
        pass


def _load_changelog() -> pd.DataFrame:
    try:
        if SES_CHANGELOG_FILE.exists():
            return _relabel_accounts(pd.read_csv(SES_CHANGELOG_FILE, dtype=str, keep_default_na=False))
    except Exception:
        pass
    return pd.DataFrame(columns=CHANGELOG_COLUMNS)


def _with_icon(status) -> str:
    return f"{STATUS_ICON.get(str(status).strip().lower(), '⚪')} {status}".strip()


def _notify_status_changes(changes: pd.DataFrame) -> None:
    """Pop-up (a modal window) listing the service sheets whose status changed, plus a toast."""
    n = len(changes)
    try:
        st.toast(f"{n} service sheet(s) changed status", icon="🔔")
    except Exception:
        pass
    shown = changes.copy()
    shown["Previous Status"] = shown["Previous Status"].map(_with_icon)
    shown["New Status"] = shown["New Status"].map(_with_icon)
    shown = shown[["Account", "Service Sheet #", "Customer", "Related PO", "Amount", "Currency",
                   "Previous Status", "New Status"]].rename(columns={"Account": "State"})
    bad = int(changes["New Status"].astype(str).str.strip().str.lower().isin(ATTENTION_STATUSES).sum())

    def body():
        st.markdown(f"**{n} service sheet{'s' if n != 1 else ''} changed status since the last refresh.**")
        if bad:
            st.error(f"❌ {bad} of them moved to Failed / Rejected and need attention.")
        st.dataframe(shown, use_container_width=True, hide_index=True)
        if st.button("OK", key="ses_popup_ok", type="primary"):
            st.rerun()

    dialog = getattr(st, "dialog", None) or getattr(st, "experimental_dialog", None)
    if dialog is None:                       # old Streamlit without pop-up windows: show a banner instead
        st.warning(f"🔔 {n} service sheet(s) changed status since the last refresh.")
        body()
        return
    dialog("🔔 SES status changed", width="large")(body)()


def _read_account(account_no: int, retries: int = 0):
    """Read ONE account's Service Sheets (all pages). Safe to run in a helper thread: it touches no
    Streamlit state. Returns (DataFrame or None, error message or None)."""
    with _ARIBA_WORKERS_LOCK:
        worker = _ARIBA_WORKERS.get(account_no)
    if worker is None or not worker.thread.is_alive() or account_no not in worker.pages:
        return None, f"{_account_name(account_no)}: browser not opened yet. Open it and sign in first."
    for attempt in range(retries + 1):
        try:
            return worker.call("refresh", account_no, timeout=480), None
        except Exception as exc:
            # right after sign-in the list may still be loading: wait a little and try again
            if attempt < retries and "Could not find the visible Ariba Service Sheets grid" in str(exc):
                time.sleep(4)
                continue
            return None, f"{_account_name(account_no)}: {exc}"
    return None, f"{_account_name(account_no)}: could not be read."


def _open_and_read_account(account_no: int, start_delay: float = 0.0):
    """Everything for ONE account, in a helper thread: sign in, open Service Sheets, read all pages.
    All accounts run this at the same time (each starts a couple of seconds after the one before)."""
    if start_delay:
        time.sleep(start_delay)
    try:
        opened = _launch_account_browser(account_no)
    except Exception as exc:
        opened = {"ok": False, "message": f"{_account_name(account_no)}: {exc}", "steps": []}
    df = error = None
    if opened["ok"]:
        df, error = _read_account(account_no, retries=2)
    return {"account": account_no, "open": opened, "df": df, "error": error}


def _open_account_numbers() -> list:
    """Accounts whose browser window is open right now."""
    with _ARIBA_WORKERS_LOCK:
        workers = dict(_ARIBA_WORKERS)
    return sorted(n for n, w in workers.items() if w.thread.is_alive() and n in getattr(w, "pages", {}))


def _known_accounts() -> list:
    """Account numbers found in SES_Credential.xlsx (looked up once per session); 1-3 if the file cannot be read."""
    cached = st.session_state.get("_ariba_account_numbers")
    if cached:
        return cached
    try:
        found = _discover_accounts()
    except Exception:
        return [1, 2, 3]
    st.session_state["_ariba_account_numbers"] = found
    return found


def _apply_refreshed(frames) -> int:
    """Main thread: merge freshly read accounts into st.session_state, detect status changes, save.
    Only the accounts that were read are replaced; the others keep their earlier rows.
    Returns the number of rows fetched."""
    frames = [f for f in frames if f is not None and len(f)]
    if not frames:
        return 0
    new = pd.concat(frames, ignore_index=True)
    old = st.session_state["_ariba_ses_data"]
    now = datetime.now()
    changes = _detect_status_changes(old, new)               # compare BEFORE the old rows are replaced
    st.session_state["_ariba_ses_last_changes"] = changes
    if len(changes):
        st.session_state["_ariba_ses_popup"] = changes       # shown once, right after the refresh
        _append_changelog(changes, now)
    kept = old[~old["Account"].isin(set(new["Account"]))]
    st.session_state["_ariba_ses_data"] = pd.concat([kept, new], ignore_index=True) if len(kept) else new
    _save_ses_cache(st.session_state["_ariba_ses_data"])
    st.session_state["_ariba_ses_last_refresh"] = now.strftime("%d %b %Y, %I:%M:%S %p")
    times = st.session_state.setdefault("_ariba_ses_account_times", {})
    for account in set(new["Account"]):
        times[account] = now
    return len(new)


def _refresh_accounts(accounts, retries: int = 0):
    """Read the given accounts AT THE SAME TIME and merge them into st.session_state.
    Returns (rows_fetched, errors)."""
    accounts = list(accounts)
    frames, errors = [], []
    with ThreadPoolExecutor(max_workers=max(1, len(accounts))) as pool:
        futures = [pool.submit(_read_account, n, retries) for n in accounts]
        for fut in futures:
            df, err = fut.result()
            if err:
                errors.append(err)
            elif df is not None:
                frames.append(df)
    return _apply_refreshed(frames), errors


def _fmt_money(x: float, currency: str = "") -> str:
    """Indian digit grouping: 1234567.5 -> ₹ 12,34,567.50"""
    whole, dec = f"{abs(x):.2f}".split(".")
    if len(whole) > 3:
        head, tail = whole[:-3], whole[-3:]
        whole = re.sub(r"(\d)(?=(\d\d)+$)", r"\1,", head) + "," + tail
    prefix = "₹ " if currency in ("", "INR") else f"{currency} "
    return f"{'-' if x < 0 else ''}{prefix}{whole}.{dec}"


def _prepare_ses(data: pd.DataFrame) -> pd.DataFrame:
    """Add clean helper columns: numeric amount, real date, status key, status with icon."""
    d = data.copy()
    d["Amount Value"] = pd.to_numeric(
        d["Amount"].astype(str).str.replace(r"[^0-9.\-]", "", regex=True), errors="coerce")
    parsed = pd.to_datetime(d["Date"], errors="coerce", dayfirst=True)
    d["Date Value"] = parsed if parsed.notna().mean() >= 0.8 else pd.NaT       # keep the text if most dates fail
    d["Status Key"] = d["Status"].fillna("").astype(str).str.strip().str.lower()
    d["Attention"] = d["Status Key"].isin(ATTENTION_STATUSES)
    d["Status Label"] = [f"{STATUS_ICON.get(k, '⚪')} {v}".strip() for k, v in zip(d["Status Key"], d["Status"])]
    return d


# Colour rule (same as every tab): green = good, amber = watch, red = act
STATUS_COLOR = {
    "invoiced": "#00873e", "approved": "#6cc08f", "sent": "#f9a825", "submitted": "#f9a825",
    "pending": "#f9a825", "failed": "#d32f2f", "rejected": "#d32f2f",
}


def _inr_short(value: float, currency: str = "INR") -> str:
    """Short Indian money text for cards: 12850000 -> ₹ 1.29 Cr, 456000 -> ₹ 4.56 L, 8501 -> ₹ 8,501."""
    if currency not in ("", "INR"):
        return f"{currency} {value:,.0f}"
    v = abs(value)
    sign = "-" if value < 0 else ""
    if v >= 1e7:
        return f"{sign}₹ {v / 1e7:.2f} Cr"
    if v >= 1e5:
        return f"{sign}₹ {v / 1e5:.2f} L"
    return f"{sign}₹ {v:,.0f}"


def _money_short(frame: pd.DataFrame) -> str:
    cur = frame["Currency"].fillna("").astype(str).str.strip().replace("", "INR")
    vals = frame.groupby(cur)["Amount Value"].sum()
    vals = vals[vals.notna() & (vals != 0)]
    return " + ".join(_inr_short(v, c) for c, v in vals.items()) if len(vals) else "₹ 0"


def _card(label: str, value: str, sub: str = "", accent: str = "#0e3d30") -> None:
    """KPI card with a coloured left edge (green good / amber watch / red act)."""
    st.markdown(
        f'<div class="kpi" style="border-left:5px solid {accent}">'
        f'<div class="kpi-label">{html.escape(label)}</div><div class="kpi-value">{html.escape(value)}</div>'
        f'<div class="kpi-sub">{html.escape(sub)}</div></div>', unsafe_allow_html=True)


def _health_card(state: str, read: int, expected, skipped: int, refreshed) -> None:
    """One card per state: rows read vs the count Ariba shows."""
    value = f"{read:,}" + (f" / {expected:,}" if expected else "")
    if expected and read == expected:
        chip, accent = ui_kit.chip("Complete", "ok"), "#00873e"
    elif expected:
        chip, accent = ui_kit.chip(f"{abs(expected - read)} rows {'not read' if read < expected else 'extra'}", "warn"), "#f9a825"
    else:
        chip, accent = ui_kit.chip("Ariba count unknown", "info"), "#9aa9a3"
    notes = []
    if skipped:
        notes.append(f"{skipped} misread rows left out")
    if refreshed:
        notes.append(f"refreshed {refreshed:%I:%M %p}")
    st.markdown(
        f'<div class="kpi" style="border-left:5px solid {accent}">'
        f'<div class="kpi-label">📍 {html.escape(state)} · rows read</div><div class="kpi-value">{value}</div>'
        f'<div style="margin-top:3px">{chip}</div>'
        f'<div class="kpi-sub">{html.escape(" · ".join(notes))}</div></div>', unsafe_allow_html=True)


def render_ses_status(conn_str: str):
    ui_kit.inject_css()
    st.markdown('<div class="section-heading">📝 SES Status Update</div>', unsafe_allow_html=True)
    st.caption(
        "Service sheets from all your SAP Ariba accounts (every email and password listed in SES_Credential.xlsx). One click signs in to each account "
        "using SES_Credential.xlsx and loads the list; the passwords are never shown or saved by the dashboard."
    )

    if "_ariba_ses_data" not in st.session_state:
        st.session_state["_ariba_ses_data"] = _load_ses_cache()          # the 'before' picture survives a restart
    if "_ariba_ses_last_refresh" not in st.session_state:
        st.session_state["_ariba_ses_last_refresh"] = (
            datetime.fromtimestamp(SES_CACHE_FILE.stat().st_mtime).strftime("%d %b %Y, %I:%M:%S %p")
            if SES_CACHE_FILE.exists() and not st.session_state["_ariba_ses_data"].empty else None)
    if "_ariba_ses_account_times" not in st.session_state:
        st.session_state["_ariba_ses_account_times"] = {}

    # ---- action bar: ONE button to sign in to all 3 accounts and load the data ----
    b1, b2, b3 = st.columns([2.3, 1.5, 2])
    with b1:
        run_all = st.button("🚀 Open all accounts and refresh SES status", type="primary",
                            key="ariba_all_in_one", use_container_width=True)
    with b2:
        run_refresh = st.button("🔄 Refresh only", key="refresh_ariba_ses", use_container_width=True,
                                help="Use when the account windows are already open and signed in")
    with b3:
        last_refresh = st.session_state.get("_ariba_ses_last_refresh")
        st.markdown(f"<div style='padding-top:0.55rem;opacity:0.7'>🕒 Last refreshed: "
                    f"<b>{last_refresh or 'not yet'}</b></div>", unsafe_allow_html=True)

    if run_all:
        try:
            account_numbers = _discover_accounts()
            st.session_state["_ariba_account_numbers"] = account_numbers
        except Exception as exc:
            account_numbers = []
            st.error(str(exc))
        frames, problems = [], []
        if account_numbers:
            names = ", ".join(_account_name(n) for n in account_numbers)
            with st.status(f"Opening {len(account_numbers)} Ariba accounts at the same time...", expanded=True) as progress:
                st.write(f"Found {len(account_numbers)} accounts in {CREDENTIAL_FILE_NAME}: {names}. Each one gets its own Edge window "
                         "(a separate window keeps the logins apart) and signs in side by side. If Ariba asks for a code or "
                         "security check, enter it in that account's own window.")
                with ThreadPoolExecutor(max_workers=len(account_numbers)) as pool:
                    futures = {pool.submit(_open_and_read_account, n, k * OPEN_STAGGER_SECONDS): n
                               for k, n in enumerate(account_numbers)}
                    for fut in as_completed(futures):             # report each account the moment it finishes
                        i = futures[fut]
                        try:
                            res = fut.result()
                        except Exception as exc:
                            res = {"account": i, "df": None, "error": None,
                                   "open": {"ok": False, "message": f"{_account_name(i)}: {exc}", "steps": []}}
                        if not res["open"]["ok"]:
                            problems.append(res["open"]["message"])
                            st.write(f"⚠️ {res['open']['message']}")
                        elif res["df"] is not None:
                            frames.append(res["df"])
                            expected = EXPECTED_TOTALS.get(_account_name(i))
                            of = f" of {expected}" if expected else ""
                            st.write(f"✅ {_account_name(i)}: signed in, {len(res['df'])}{of} service sheets read")
                        else:
                            problems.append(res["error"])
                            st.write(f"⚠️ {res['error']}")
                fetched = _apply_refreshed(frames)
                done_ok = bool(fetched) and not problems
                progress.update(
                    label=(f"Done - {fetched:,} service sheets loaded from {len(frames)} account(s)" if done_ok
                           else "Finished with problems - see below"),
                    state="complete" if done_ok else "error", expanded=not done_ok)
            if fetched:
                st.success(f"Fetched {fetched:,} service-sheet rows.")
            if problems:
                with st.expander(f"Account issues ({len(problems)})", expanded=True):
                    for msg in problems:
                        st.warning(msg)

    if run_refresh:
        open_now = _open_account_numbers()
        if not open_now:
            st.warning("No Ariba account window is open yet. Click **Open all accounts and refresh SES status** first.")
        else:
            fetched, errors = _refresh_accounts(open_now)
            if fetched:
                st.success(f"Fetched {fetched:,} service-sheet rows.")
            if errors:
                with st.expander(f"Account issues ({len(errors)})", expanded=True):
                    for err in errors:
                        st.warning(err)
            if not fetched and not errors:
                st.warning("No service-sheet rows were found.")

    # ---- pop-up when any status changed in the refresh that just finished ----
    popup = st.session_state.pop("_ariba_ses_popup", None)
    if popup is not None and len(popup):
        _notify_status_changes(popup)

    with st.expander("⚙️ Setup and manual controls", expanded=False):
        st.write(
            "The big button above does everything for every account in the credential file. Use these only to retry one account. "
            "Each button opens that account's Microsoft Edge profile, clicks **Supplier**, signs in with the "
            "email and password from **SES_Credential.xlsx**, then opens **Fulfillment → Service Sheets**. "
            "If Ariba asks for a code or security check, enter it in the browser window."
        )
        account_numbers = _known_accounts()
        launch_cols = st.columns(min(len(account_numbers), 5) or 1)
        for k, i in enumerate(account_numbers):
            with launch_cols[k % len(launch_cols)]:
                if st.button(f"Open {_account_name(i)}", key=f"open_ariba_account_{i}", use_container_width=True):
                    try:
                        with st.spinner(f"Opening Ariba account {i} and signing in..."):
                            result = _launch_account_browser(i)
                        (st.success if result["ok"] else st.warning)(result["message"])
                        if result["steps"]:
                            st.caption(" → ".join(result["steps"]))
                    except Exception as exc:
                        st.error(str(exc))
        st.caption(
            "Microsoft Edge is used for every account window. Run Streamlit on your own Windows computer "
            "for the sign-in windows to appear. All accounts are signed in at the same time. "
            "If your company policy prohibits browser automation, use an approved export workflow instead."
        )

    data = st.session_state["_ariba_ses_data"].copy()
    if data.empty:
        st.info("No SES data loaded yet. Click **Open all accounts and refresh SES status** to load it.")
        return
    data = _prepare_ses(data)

    # ---- status change log (stays here after the pop-up is closed) ----
    latest = st.session_state.get("_ariba_ses_last_changes")
    latest_n = 0 if latest is None else len(latest)
    log = _load_changelog()
    if len(log):
        with st.expander(f"🔔 Status changes - {latest_n} at the last refresh, {len(log)} in the log",
                         expanded=latest_n > 0):
            st.caption("Every time a service sheet's Status changed between two refreshes. Newest first.")
            st.dataframe(log.iloc[::-1].head(200).reset_index(drop=True), use_container_width=True, hide_index=True)

    # ---- data health: rows read vs the count Ariba shows, one card per state ----
    times = st.session_state["_ariba_ses_account_times"]
    counts = data.groupby("Account").size()
    st.markdown('<div class="section-heading" style="font-size:1rem">🩺 Data health</div>', unsafe_allow_html=True)
    hcols = st.columns(max(len(counts), 1))
    for col, (acc, n) in zip(hcols, counts.items()):
        with col:
            _health_card(acc, int(n), EXPECTED_TOTALS.get(acc), int(SKIPPED_ROWS.get(acc, 0) or 0), times.get(acc))
    if any(EXPECTED_TOTALS.get(a) and int(n) != EXPECTED_TOTALS[a] for a, n in counts.items()):
        st.caption("Amber means the number of rows read differs from the count Ariba shows, so the figures below may be "
                   "incomplete for that state. Refresh again; if it stays amber, the paging needs checking.")
    if PAGER_DEBUG:
        with st.expander("🔧 Paging details (copy this and send it if a state stays amber)", expanded=True):
            for _acc, _info in PAGER_DEBUG.items():
                st.markdown(f"**{_acc}**")
                st.code(_info, language="text")

    # ---- filters: State, Status, Month, one drop-down, failed-only switch ----
    st.markdown("")
    month_dates = pd.to_datetime(data["Date"], errors="coerce", dayfirst=True)
    available_months = sorted(month_dates.dt.to_period("M").dropna().unique(), reverse=True)
    month_labels = {str(p): p.strftime("%B %Y") for p in available_months}
    month_options = ["All months"] + [month_labels[str(p)] for p in available_months]
    label_to_period = {month_labels[str(p)]: p for p in available_months}

    f1, f2, f3, f4, f5 = st.columns([2, 2, 2, 3, 1.6])
    accounts = sorted(data["Account"].dropna().astype(str).unique().tolist())
    selected_accounts = f1.multiselect("State", accounts, key="ses_account_filter", placeholder="All states")
    status_options = sorted([x for x in data["Status"].dropna().astype(str).unique().tolist() if x.strip()])
    selected_statuses = f2.multiselect("Status", status_options, key="ses_status_filter", placeholder="All statuses")
    selected_month = f3.selectbox("Month", month_options, key="ses_month_filter")
    with f4:
        search_pick = ui_kit.dropdown(
            "Service sheet / PO / customer",
            pd.concat([data[c].astype(str) for c in ["Service Sheet #", "Related PO", "Customer"]]),
            key="ses_pick_filter", all_label="All")
    with f5:
        st.write("")
        only_attention = st.checkbox("Only failed / rejected", key="ses_only_attention")

    view = data.copy()
    view_dates = pd.to_datetime(view["Date"], errors="coerce", dayfirst=True)
    if selected_month != "All months":
        view = view[view_dates.dt.to_period("M") == label_to_period[selected_month]]
    if selected_accounts:
        view = view[view["Account"].isin(selected_accounts)]
    if selected_statuses:
        view = view[view["Status"].isin(selected_statuses)]
    if search_pick:
        cols = ["Service Sheet #", "Related PO", "Customer"]
        view = view[view[cols].astype(str).apply(lambda col: col.str.strip() == search_pick).any(axis=1)]
    if only_attention:
        view = view[view["Attention"]]

    if view.empty:
        st.info("No service sheets match the filters.")
        return

    # ---- age of every sheet that is not invoiced yet (days since its date) ----
    today = pd.Timestamp.now().normalize()
    view = view.copy()
    view["Age (days)"] = ((today - view["Date Value"]).dt.days.where(view["Status Key"] != "invoiced")
                          if view["Date Value"].notna().any() else float("nan"))

    # ---- KPI cards: coloured edge = green good / amber watch / red act ----
    k_inv = view[view["Status Key"] == "invoiced"]
    k_app = view[view["Status Key"] == "approved"]
    k_bad = view[view["Attention"]]
    k_pend = view[~view["Status Key"].isin({"invoiced", "approved"}) & ~view["Attention"]]
    share = (len(k_inv) / len(view) * 100) if len(view) else 0
    oldest = k_pend["Age (days)"].max() if len(k_pend) and k_pend["Age (days)"].notna().any() else None

    c1, c2, c3, c4, c5 = st.columns(5)
    with c1:
        _card("📝 Service sheets", f"{len(view):,}", f"Worth {_money_short(view)} in total", "#0e3d30")
    with c2:
        _card("✅ Invoiced", f"{len(k_inv):,}", f"{_money_short(k_inv)} · {share:.0f}% of sheets", "#00873e")
    with c3:
        _card("🟢 Approved", f"{len(k_app):,}", f"{_money_short(k_app)} ready to invoice", "#6cc08f")
    with c4:
        _card("📤 Sent / in progress", f"{len(k_pend):,}",
              f"{_money_short(k_pend)}" + (f" · oldest {int(oldest)} days" if oldest is not None else ""), "#f9a825")
    with c5:
        _card("❌ Failed / rejected", f"{len(k_bad):,}", f"{_money_short(k_bad)} at risk", "#d32f2f")

    # ---- status by state (counts) next to value by status ----
    st.markdown('<div class="section-heading" style="font-size:1rem">📊 Where the sheets stand</div>',
                unsafe_allow_html=True)
    left, right = st.columns([1.15, 1])
    with left:
        matrix = view.pivot_table(index="Status", columns="Account", values="Service Sheet #",
                                  aggfunc="count", fill_value=0)
        matrix["Total"] = matrix.sum(axis=1)
        matrix.loc["Total"] = matrix.sum()
        matrix.index = [i if i == "Total" else f"{STATUS_ICON.get(str(i).strip().lower(), '⚪')} {i}" for i in matrix.index]
        matrix.index.name = "Status"
        st.dataframe(matrix.reset_index(), use_container_width=True, hide_index=True)
    with right:
        # Outcome of the sheets that were sent: how many reached invoicing, how many are still waiting, how many were rejected.
        basis = st.radio("Show the chart by", ["Sheets", "Value (₹)"], horizontal=True, key="ses_outcome_basis")
        BUCKETS = [("Invoiced", "#00873e"), ("Approved", "#6cc08f"),
                   ("Sent / in progress", "#f9a825"), ("Failed / rejected", "#d32f2f")]

        def _bucket(key: str) -> str:
            if key == "invoiced":
                return "Invoiced"
            if key == "approved":
                return "Approved"
            if key in ATTENTION_STATUSES:
                return "Failed / rejected"
            return "Sent / in progress"

        v = view.copy()
        v["Bucket"] = v["Status Key"].map(_bucket)
        v["_val"] = v["Amount Value"].where(
            v["Currency"].fillna("").astype(str).str.strip().isin(["", "INR"]), 0).fillna(0)
        groups = [("All states", v)] + [(acc, g) for acc, g in sorted(v.groupby("Account"), key=lambda x: x[0])]
        use_value = basis.startswith("Value")
        records = []
        for name, g in groups:
            base = g["_val"].sum() if use_value else len(g)
            for label, _color in BUCKETS:
                gb = g[g["Bucket"] == label]
                n, val = len(gb), float(gb["_val"].sum())
                share = ((val if use_value else n) / base * 100) if base else 0.0
                records.append({"state": name, "bucket": label, "n": n, "val": val, "share": share})
        out = pd.DataFrame(records)

        try:
            import plotly.graph_objects as go
            fig = go.Figure()
            for label, color in BUCKETS:
                d = out[out["bucket"] == label]
                fig.add_trace(go.Bar(
                    name=label, y=d["state"], x=d["share"], orientation="h", marker_color=color,
                    text=[(_inr_short(r.val) if use_value else f"{r.n}") if r.share >= (14 if use_value else 7) else ""
                          for r in d.itertuples()],
                    textposition="inside", insidetextanchor="middle",
                    customdata=list(zip(d["n"], d["val"])),
                    hovertemplate="%{y}<br>" + label + ": %{customdata[0]} sheets · ₹ %{customdata[1]:,.0f} (%{x:.0f}%)<extra></extra>"))
            fig.update_layout(
                barmode="stack", height=max(240, 62 * len(groups) + 90),
                title=dict(text="Outcome of the service sheets sent" + (" (share of value)" if use_value else " (number of sheets)"),
                           font=dict(size=13)),
                margin=dict(l=0, r=0, t=70, b=0), yaxis=dict(autorange="reversed"),
                xaxis=dict(range=[0, 100], ticksuffix="%", showgrid=False),
                legend=dict(orientation="h", y=1.18, x=0), paper_bgcolor="rgba(0,0,0,0)",
                plot_bgcolor="rgba(0,0,0,0)", font=dict(color="#173c30"))
            st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
        except ImportError:
            st.bar_chart(out.pivot(index="state", columns="bucket", values="share")[[b for b, _ in BUCKETS]])

        top = out[out["state"] == "All states"].set_index("bucket")
        tot_sheets = int(top["n"].sum())
        if tot_sheets:
            pct = {b: top.loc[b, "n"] / tot_sheets * 100 for b, _ in BUCKETS}
            st.caption(f"Of **{tot_sheets}** sheets sent: **{pct['Invoiced']:.0f}% invoiced**, {pct['Approved']:.0f}% approved, "
                       f"{pct['Sent / in progress']:.0f}% still waiting, {pct['Failed / rejected']:.0f}% failed or rejected.")

    # ---- needs attention (oldest first) ----
    bad = view[view["Attention"]].sort_values("Age (days)", ascending=False, na_position="last")
    if len(bad):
        with st.expander(f"❌ Needs attention - {len(bad)} failed / rejected service sheet(s), "
                         f"{_money_short(bad)} at risk", expanded=True):
            st.caption("Fix these in Ariba (the routing status tells you where each one is stuck), then refresh. Oldest first.")
            st.dataframe(
                bad[["Account", "Service Sheet #", "Customer", "Related PO", "Date", "Amount", "Currency",
                     "Routing Status", "Status", "Age (days)"]].rename(columns={"Account": "State"}).reset_index(drop=True),
                use_container_width=True, hide_index=True,
                column_config={"Age (days)": st.column_config.NumberColumn("Age (days)", format="%d")})

    # ---- main table: failed first, then newest ----
    latest = st.session_state.get("_ariba_ses_last_changes")
    latest_n = 0 if latest is None else len(latest)
    view["_order"] = (~view["Attention"]).astype(int)
    sort_cols, sort_asc = ["_order"], [True]
    if view["Date Value"].notna().any():
        sort_cols.append("Date Value")
        sort_asc.append(False)
    show = view.sort_values(sort_cols, ascending=sort_asc)
    date_col = "Date Value" if view["Date Value"].notna().any() else "Date"
    changed_keys = (set(zip(latest["Account"], latest["Service Sheet #"])) if latest_n else set())
    status_col = [(" 🔔 " if (a, n) in changed_keys else "") + lab
                  for a, n, lab in zip(show["Account"], show["Service Sheet #"], show["Status Label"])]
    table = pd.DataFrame({
        "Status": status_col, "Service Sheet #": show["Service Sheet #"],
        "Customer": show["Customer"], "Related PO": show["Related PO"], "Date": show[date_col],
        "Age (days)": show["Age (days)"], "Amount": show["Amount Value"], "Currency": show["Currency"],
        "Routing Status": show["Routing Status"], "State": show["Account"],
    }).reset_index(drop=True)

    h1, h2 = st.columns([4, 1])
    with h1:
        st.markdown(f"**Service sheets** · {len(table):,} row(s), failed first then newest")
    with h2:
        st.download_button(
            "⬇️ Download CSV",
            data=view[EXPECTED_COLUMNS].to_csv(index=False).encode("utf-8-sig"),
            file_name="ariba_ses_status.csv", mime="text/csv",
            key="download_ariba_ses_csv", use_container_width=True)
    cfg = {
        "Status": st.column_config.TextColumn("Status", width="medium", help="🔔 = status changed at the last refresh"),
        "Age (days)": st.column_config.NumberColumn("Age (days)", format="%d",
                                                    help="Days since the service sheet date; blank once invoiced"),
        "Amount": st.column_config.NumberColumn("Amount", format="%.2f"),
        "Currency": st.column_config.TextColumn("Currency", width="small"),
        "State": st.column_config.TextColumn("State", width="small"),
    }
    if date_col == "Date Value":
        cfg["Date"] = st.column_config.DateColumn("Date", format="DD-MM-YYYY")
    st.dataframe(table, use_container_width=True, hide_index=True, column_config=cfg)