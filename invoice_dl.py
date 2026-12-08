"""Invoice Downloader: pick dates, find invoice emails in Gmail, save their attachments."""
import base64
import csv
import datetime as dt
import json
import os
import re
import shutil
import ssl
import sys
import threading
import webbrowser
from email.utils import parseaddr
from pathlib import Path

APP_DIR = Path(os.environ.get("APPDATA", Path.home())) / "InvoiceDownloader"
SETTINGS_FILE = APP_DIR / "settings.json"
CRED_FILE = APP_DIR / "credentials.json"
TOKEN_FILE = APP_DIR / "token.json"  # where version 1 kept the sign-in as plain text
SCOPES = ["https://www.googleapis.com/auth/gmail.readonly"]
KEYRING_SERVICE = "InvoiceDownloader-Google"  # entries in Windows Credential Manager
TOKEN_ENTRY, ADDRESS_ENTRY = "refresh-token", "address"
GUIDE_URL = "https://github.com/nemoneverfound/email-tools/blob/oauth/docs/SETUP_GOOGLE.md"
PERMISSIONS_URL = "https://myaccount.google.com/permissions"
PRIVACY_NOTE = ("The app can only read your email. It cannot send, delete or change anything. "
                "Your sign-in is stored in Windows Credential Manager.")
ACCENT, MUTED, BORDER, DANGER = "#005fb8", "#6b6b6b", "#d6d6d6", "#c42b1c"
INDEX_NAME = "downloaded.csv"
INDEX_COLUMNS = ["date", "sender", "subject", "file", "gmail_id", "gmail_msgid"]

FILE_GROUPS = {
    "PDF": ["pdf"],
    "E-invoice XML": ["xml"],
    "Excel": ["xlsx", "xls", "xlsm", "csv", "ods"],
    "Word": ["docx", "doc", "odt", "rtf"],
    "PowerPoint": ["pptx", "ppt", "odp"],
    "Archives (zip, rar)": ["zip", "rar", "7z"],
    "Images": ["jpg", "jpeg", "png", "heic", "tif", "tiff"],
}

MATCH_CHOICES = {"or": "any", "and": "all"}  # what the screen shows -> what settings.json stores
SHORT_NAMES = {"E-invoice XML": "XML", "Archives (zip, rar)": "ZIP/RAR"}


def documents_dir():
    # Documents is often redirected to OneDrive, so ~/Documents can be the wrong folder.
    try:
        import winreg
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                             r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders")
        return Path(os.path.expandvars(winreg.QueryValueEx(key, "Personal")[0]))
    except Exception:
        return Path.home() / "Documents"


DEFAULTS = {
    "keywords": ["invoice", "hóa đơn", "receipt"],
    "senders": [],
    "match": "any",
    "groups": ["PDF", "E-invoice XML", "Excel", "Word"],
    "other_ext": "",
    "save_root": str(documents_dir() / "Invoices"),
}


def load_settings():
    try:
        return {**DEFAULTS, **json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))}
    except Exception:
        return dict(DEFAULTS)


def save_settings(s):
    APP_DIR.mkdir(parents=True, exist_ok=True)
    try:  # keep what the App Password version stores in the same file
        s = {**json.loads(SETTINGS_FILE.read_text(encoding="utf-8")), **s}
    except Exception:
        pass
    SETTINGS_FILE.write_text(json.dumps(s, ensure_ascii=False, indent=2), encoding="utf-8")


# ---------- pure logic (covered by --selftest) ----------

def extensions(s):
    exts = {e for g in s["groups"] for e in FILE_GROUPS.get(g, [])}
    exts |= {e.strip(". ").lower() for e in re.split(r"[,\s]+", s["other_ext"]) if e.strip(". ")}
    return exts


def split_list(text):
    return [x.strip() for x in re.split(r"[,;\n]+", text) if x.strip()]


def ext_allowed(name, exts):
    return Path(name).suffix.lower().lstrip(".") in exts


def build_query(s, d_from, d_to):
    # Epoch seconds = local midnight; Gmail reads plain YYYY/MM/DD as Pacific time.
    start = int(dt.datetime.combine(d_from, dt.time()).timestamp())
    end = int(dt.datetime.combine(d_to + dt.timedelta(days=1), dt.time()).timestamp())  # before: is exclusive
    q = [f"after:{start}", f"before:{end}", "has:attachment"]
    kws = [f'subject:"{k.replace(chr(34), "")}"' for k in s["keywords"] if k.strip()]
    frm = [f"from:{x.strip().lstrip('@')}" for x in s["senders"] if x.strip()]
    parts = ["(" + " OR ".join(p) + ")" for p in (kws, frm) if p]
    if len(parts) == 2:
        q.append(f"({parts[0]} OR {parts[1]})" if s["match"] == "any" else f"{parts[0]} {parts[1]}")
    elif parts:
        q.append(parts[0])
    exts = sorted(extensions(s))
    if exts:
        q.append("(" + " OR ".join(f"filename:{e}" for e in exts) + ")")
    return " ".join(q)


def safe_filename(name):
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip(" .")
    stem, ext = os.path.splitext(name)
    return (stem[:150].rstrip(" .") or "file") + ext  # trim the name, never the extension


def unique_path(p):
    n, out = 2, p
    while out.exists():
        out = p.with_name(f"{p.stem}_{n}{p.suffix}")
        n += 1
    return out


# ---------- Gmail API ----------

class MailError(Exception):
    """An error whose text is already written for the user."""


class LoginError(MailError):
    """The user has to sign in again."""


def client_config(path):
    """Return the "installed" section of a credentials.json, or explain what is wrong with the file."""
    try:
        info = json.loads(Path(path).read_text(encoding="utf-8-sig"))["installed"]
        assert info["client_id"] and info["client_secret"] and info["token_uri"]
    except Exception:
        raise MailError("That is not a Desktop app credentials file.\n"
                        "In Google Cloud, create a client of type Desktop app and download its JSON.") from None
    return info


def google_sign_in():
    """Open Google's sign-in page in the browser and wait for the answer. Returns credentials."""
    from google_auth_oauthlib.flow import InstalledAppFlow
    flow = InstalledAppFlow.from_client_secrets_file(str(CRED_FILE), SCOPES)
    try:
        return flow.run_local_server(
            host="127.0.0.1", port=0, timeout_seconds=300, authorization_prompt_message="",
            success_message="Signed in. You can close this tab and go back to Invoice Downloader.",
            prompt="select_account")  # so that "Sign out" can lead to a different account
    except Warning as e:  # oauthlib: the permissions granted differ from the ones asked for
        raise LoginError("Allow the app to read your email: tick that box on Google's page.") from e


def stored_credentials(token):
    from google.oauth2.credentials import Credentials
    info = client_config(CRED_FILE)
    return Credentials(None, refresh_token=token, token_uri=info["token_uri"], client_id=info["client_id"],
                       client_secret=info["client_secret"], scopes=SCOPES)


def gmail_service(creds):
    from googleapiclient.discovery import build
    return build("gmail", "v1", credentials=creds, cache_discovery=False)


def refreshed_service(token):
    """A Gmail connection from the stored sign-in. Raises LoginError if Google no longer accepts it."""
    from google.auth.exceptions import RefreshError
    from google.auth.transport.requests import Request
    if not token:
        raise LoginError("Sign in with Google to continue.")
    creds = stored_credentials(token)
    try:
        creds.refresh(Request())
    except RefreshError as e:
        if any(word in str(e) for word in ("invalid_grant", "invalid_client", "deleted_client")):
            raise LoginError("Google ended this sign-in. Click Sign in with Google again.") from e
        raise
    return gmail_service(creds)


def find_attachments(payload, exts):
    stack, out = [payload], []
    while stack:
        p = stack.pop()
        stack += reversed(p.get("parts", []))
        name = p.get("filename")
        if not name or not ext_allowed(name, exts):
            continue
        disp = next((h["value"] for h in p.get("headers", []) if h["name"].lower() == "content-disposition"), "")
        if disp.lower().startswith("inline") and ext_allowed(name, FILE_GROUPS["Images"]):
            continue  # signature logos etc.
        out.append((name, p.get("body", {})))
    return out


def sender_of(header):
    name, addr = parseaddr(header)
    return name or addr, addr.split("@")[-1] or "unknown"


def search(service, query, exts, progress):
    ids, token = [], None
    while True:
        r = service.users().messages().list(userId="me", q=query, pageToken=token, maxResults=500).execute()
        ids += [m["id"] for m in r.get("messages", [])]
        token = r.get("nextPageToken")
        if not token:
            break
    mails = []
    # ponytail: one request per email, fine for hundreds; switch to batch requests if people search thousands.
    for i, mid in enumerate(ids, 1):
        progress(f"Reading email {i} of {len(ids)}…")
        m = service.users().messages().get(userId="me", id=mid, format="full").execute()
        parts = find_attachments(m["payload"], exts)
        if not parts:
            continue
        h = {x["name"].lower(): x["value"] for x in m["payload"].get("headers", [])}
        sender, domain = sender_of(h.get("from", ""))
        mails.append({
            "id": mid,
            "date": dt.datetime.fromtimestamp(int(m["internalDate"]) / 1000).date(),
            "sender": sender,
            "domain": domain,
            "subject": h.get("subject", "(no subject)"),
            "files": [name for name, _ in parts],
            "parts": parts,
        })
    return sorted(mails, key=lambda m: m["date"])


def read_index(root):
    try:
        with open(root / INDEX_NAME, encoding="utf-8-sig", newline="") as f:
            return {row["gmail_id"] for row in csv.DictReader(f)}
    except FileNotFoundError:
        return set()


def upgrade_index(index):
    """Add the gmail_msgid column to a list written by version 1. Old rows leave it empty."""
    try:
        with open(index, encoding="utf-8-sig", newline="") as f:
            rows = list(csv.reader(f))
    except FileNotFoundError:
        return
    if not rows or "gmail_msgid" in rows[0]:
        return
    rows = [rows[0] + ["gmail_msgid"]] + [r + [""] for r in rows[1:]]
    tmp = index.with_suffix(".tmp")
    with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows(rows)
    os.replace(tmp, index)  # all or nothing, so the list is never left half written


def attachment_data(service, mail):
    """Return [(name, bytes)] for one email, or None if it is gone."""
    from googleapiclient.errors import HttpError
    out = []
    for name, body in mail["parts"]:
        data = body.get("data")
        if not data and body.get("attachmentId"):
            try:
                data = service.users().messages().attachments().get(
                    userId="me", messageId=mail["id"], id=body["attachmentId"]).execute()["data"]
            except HttpError as e:
                if e.resp.status == 404:
                    return None
                raise
        if data:
            out.append((name, base64.urlsafe_b64decode(data + "=" * (-len(data) % 4))))
    return out


def download(service, mail, root):
    """Save one email's attachments. Return how many, or None if the email is gone."""
    files = attachment_data(service, mail)
    if files is None:
        return None
    root.mkdir(parents=True, exist_ok=True)
    index = root / INDEX_NAME
    upgrade_index(index)
    folder = root / mail["date"].strftime("%Y-%m")
    folder.mkdir(exist_ok=True)
    saved = []
    for name, data in files:
        path = unique_path(folder / safe_filename(f"{mail['date']}_{mail['domain']}_{name}"))
        path.write_bytes(data)
        saved.append(path)
    new = not index.exists()
    with open(index, "a", encoding="utf-8-sig" if new else "utf-8", newline="") as f:
        w = csv.writer(f)
        if new:
            w.writerow(INDEX_COLUMNS)
        for p in saved:
            w.writerow([mail["date"], mail["sender"], mail["subject"], str(p.relative_to(root)),
                        mail["id"], int(mail["id"], 16)])
    return len(saved)


def friendly(e):
    if isinstance(e, MailError):
        return str(e)
    if isinstance(e, OSError) and e.filename:
        return (f"Windows would not let the app use this file:\n{e.filename}\n\n"
                f"If {INDEX_NAME} is open in Excel, close it and try again.")
    if isinstance(e, ssl.SSLCertVerificationError):
        return ("The secure connection to Google could not be verified.\n"
                "An antivirus or company proxy may be intercepting it.")
    text, kind = str(e), type(e).__name__
    if kind == "WSGITimeoutError":
        return "The sign-in was not finished in time. Click Sign in with Google to try again."
    if "access_denied" in text:
        return ("Google refused the sign-in.\nOn the warning page choose Advanced, then continue. "
                "If your project is in Testing, add your address as a test user.")
    if "accessNotConfigured" in text or "Gmail API has not been used" in text:
        return "The Gmail API is turned off in your Google project. See step 2 of the setup guide."
    if "insufficient" in text.lower() and "403" in text:
        return "The app was not allowed to read your email. Sign out, sign in again and tick that box."
    if isinstance(e, OSError) or kind in ("TransportError", "ServerNotFoundError"):
        return "Cannot reach Google. Check your internet connection and try again."
    return f"Something went wrong:\n\n{text}"


# ---------- UI ----------

def apply_theme(root):
    """Windows 11 look, sharp on scaled screens. Return a function that scales pixel sizes."""
    import sv_ttk
    from tkinter import font, ttk
    sv_ttk.set_theme("light", root)
    scale = root.winfo_fpixels("1i") / 96
    px = lambda n: round(n * scale)
    # the theme gives its fonts in pixels, which do not grow with the screen's scaling
    for name in font.names(root):
        if name.startswith("SunValley"):
            f = font.nametofont(name, root=root)
            f.configure(size=px(f.cget("size")))
    style = ttk.Style(root)
    row = font.nametofont("SunValleyBodyFont", root=root).metrics("linespace") + px(14)
    style.configure("Treeview", rowheight=row)
    style.configure("Strong.TLabel", font="SunValleyBodyStrongFont")
    return px


def app_icon(tk):
    """A white download arrow on a blue square, so the window does not show Tk's feather."""
    img = tk.PhotoImage(width=32, height=32)
    img.put(ACCENT, to=(1, 1, 31, 31))
    img.put("white", to=(13, 6, 19, 17))
    for i in range(8):
        img.put("white", to=(8 + i, 16 + i, 24 - i, 17 + i))
    img.put("white", to=(8, 25, 24, 28))
    return img


def run_app():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    import keyring
    from tkcalendar import DateEntry

    s = load_settings()
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)  # must come before the window exists
    except (AttributeError, OSError):
        pass
    root = tk.Tk()
    root.withdraw()  # stay hidden until it is built, sized and placed
    root.title("Invoice Downloader")
    px = apply_theme(root)
    icon = app_icon(tk)
    root.iconphoto(True, icon)
    width = min(px(980), root.winfo_screenwidth() - px(40))
    height = min(px(640), root.winfo_screenheight() - px(90))
    left = (root.winfo_screenwidth() - width) // 2
    top_edge = max(0, (root.winfo_screenheight() - height - px(80)) // 2)  # leaves room for the taskbar
    root.geometry(f"{width}x{height}+{left}+{top_edge}")
    root.minsize(min(px(920), width), min(px(540), height))
    state = {"mails": {}, "checked": set(), "found": None, "email": "", "save_root": s["save_root"]}

    def ui(fn, *a, **kw):
        root.after(0, lambda: fn(*a, **kw))

    login_view = ttk.Frame(root)
    main_view = ttk.Frame(root, padding=(px(20), px(14), px(20), px(12)))

    def show_view(view):
        login_view.pack_forget()
        main_view.pack_forget()
        view.pack(fill="both", expand=True)

    # ---------- account ----------

    def saved_token():
        return keyring.get_password(KEYRING_SERVICE, TOKEN_ENTRY)

    def forget_sign_in():
        for entry in (TOKEN_ENTRY, ADDRESS_ENTRY):
            if keyring.get_password(KEYRING_SERVICE, entry):
                keyring.delete_password(KEYRING_SERVICE, entry)
        TOKEN_FILE.unlink(missing_ok=True)
        state["email"] = ""

    def choose_credentials():
        """Ask for credentials.json and keep a copy. Returns True if a good file was chosen."""
        chosen = filedialog.askopenfilename(title="Choose your credentials.json",
                                            filetypes=[("Google credentials", "*.json")])
        if not chosen:
            return False
        try:
            client_config(chosen)
            APP_DIR.mkdir(parents=True, exist_ok=True)
            if Path(chosen).resolve() != CRED_FILE.resolve():
                shutil.copy(chosen, CRED_FILE)
        except Exception as e:
            messagebox.showerror("Invoice Downloader", friendly(e))
            return False
        return True

    # ---------- sign-in screen ----------

    welcome = ttk.Frame(login_view)
    welcome.place(relx=0.5, rely=0.5, anchor="center")
    logo = icon.zoom(max(1, round(px(48) / 32)))
    brand = ttk.Frame(welcome)
    brand.grid(row=0, column=0, columnspan=2, pady=(0, px(16)))
    ttk.Label(brand, image=logo).pack(side="left", padx=(0, px(12)))
    titles = ttk.Frame(brand)
    titles.pack(side="left")
    ttk.Label(titles, text="Invoice Downloader", font="SunValleySubtitleFont").pack(anchor="w")
    ttk.Label(titles, text="Save invoice attachments from your Gmail", foreground=MUTED).pack(anchor="w")

    sign_in_card = ttk.Frame(welcome, style="Card.TFrame", padding=px(22))
    sign_in_card.grid(row=1, column=0, sticky="nsew", padx=(0, px(8)))
    ttk.Label(sign_in_card, text="Sign in", font="SunValleyBodyLargeFont").pack(anchor="w", pady=(0, px(12)))
    ttk.Label(sign_in_card, text="Google sign-in file", style="Strong.TLabel").pack(anchor="w")
    file_state = ttk.Label(sign_in_card, foreground=MUTED, width=40)
    file_state.pack(anchor="w")
    file_btn = ttk.Button(sign_in_card)
    file_btn.pack(anchor="w", pady=(px(6), px(16)))
    google_btn = ttk.Button(sign_in_card, style="Accent.TButton")
    google_btn.pack(fill="x")
    note = ttk.Label(sign_in_card, wraplength=px(320), foreground=DANGER)
    note.pack(anchor="w", pady=(px(8), 0))
    attempt = [0]  # only the latest browser attempt may report a failure

    def refresh_login():
        ready = CRED_FILE.exists()
        file_state.config(text="credentials.json is ready" if ready else "Choose your credentials.json first")
        file_btn.config(text="Change file…" if ready else "Choose credentials.json…")
        google_btn.config(text="Sign in with Google")
        google_btn.state(["!disabled"] if ready else ["disabled"])

    def pick_for_login():
        if choose_credentials():
            attempt[0] += 1
            note.config(text="")
            refresh_login()

    def signed_in(creds, address):
        try:
            keyring.set_password(KEYRING_SERVICE, TOKEN_ENTRY, creds.refresh_token)
            keyring.set_password(KEYRING_SERVICE, ADDRESS_ENTRY, address)
        except Exception as e:
            return note.config(text=f"Could not save the sign-in in Windows Credential Manager: {e}",
                               foreground=DANGER)
        TOKEN_FILE.unlink(missing_ok=True)
        attempt[0] += 1
        state["email"] = address
        show_main()
        root.lift()
        root.focus_force()

    def sign_in_failed(number, text):
        if number == attempt[0] and login_view.winfo_manager():  # still true when minimised
            note.config(text=text, foreground=DANGER)
            refresh_login()

    def accept(creds, address):
        if login_view.winfo_manager():  # the window may be minimised while the browser is in front
            signed_in(creds, address)

    def start_sign_in():
        attempt[0] += 1
        number = attempt[0]
        note.config(text="Finish signing in on the page that opened in your browser.", foreground=MUTED)
        google_btn.config(text="Open the sign-in page again")

        def run():
            try:
                creds = google_sign_in()
                address = gmail_service(creds).users().getProfile(userId="me").execute()["emailAddress"]
            except Exception as e:
                ui(sign_in_failed, number, friendly(e))
            else:
                ui(accept, creds, address)
        threading.Thread(target=run, daemon=True).start()

    file_btn.config(command=pick_for_login)
    google_btn.config(command=start_sign_in)

    help_card = ttk.Frame(welcome, style="Card.TFrame", padding=px(22))
    help_card.grid(row=1, column=1, sticky="nsew", padx=(px(8), 0))
    ttk.Label(help_card, text="First time?", font="SunValleyBodyLargeFont").pack(anchor="w", pady=(0, px(4)))

    def step(title, text, link=None, url=None):
        ttk.Label(help_card, text=title, style="Strong.TLabel").pack(anchor="w", pady=(px(8), 0))
        ttk.Label(help_card, text=text, wraplength=px(320)).pack(anchor="w")
        if link:
            ttk.Button(help_card, text=link, command=lambda: webbrowser.open(url)).pack(anchor="w", pady=(px(4), 0))

    step("1. Get credentials.json", "Use the file you were sent, or make your own once.",
         "Open the setup guide", GUIDE_URL)
    step("2. Sign in with Google", "Choose the account that receives your invoices.")
    step("3. Pass the warning", "On \"Google hasn't verified this app\", choose Advanced, then continue "
                               "to the app. Tick the box to let it read your email.")
    ttk.Label(welcome, text=PRIVACY_NOTE, wraplength=px(700), justify="center",
              foreground=MUTED).grid(row=2, column=0, columnspan=2, pady=(px(14), 0))

    def show_login(message="", color=DANGER):
        clear_results()
        attempt[0] += 1
        note.config(text=message, foreground=color)
        refresh_login()
        show_view(login_view)

    # ---------- main screen ----------

    header = ttk.Frame(main_view)
    header.pack(fill="x", pady=(0, px(10)))
    ttk.Label(header, text="Invoice Downloader", font="SunValleySubtitleFont").pack(side="left")
    settings_btn = ttk.Menubutton(header, text="Settings  ")
    settings_btn.pack(side="right")
    account = ttk.Label(header, foreground=MUTED)
    account.pack(side="right", padx=px(12))

    filters = ttk.Frame(main_view, style="Card.TFrame", padding=px(14))
    filters.pack(fill="x")
    filters.columnconfigure(1, weight=1)

    def filter_row(row, label):
        ttk.Label(filters, text=label, style="Strong.TLabel").grid(row=row, column=0, sticky="w", padx=(0, px(14)))
        f = ttk.Frame(filters)
        f.grid(row=row, column=1, sticky="ew", pady=px(3))
        return f

    # dates
    dates = filter_row(0, "Dates")
    today = dt.date.today()

    def date_field(label, value, gap):
        ttk.Label(dates, text=label, foreground=MUTED).pack(side="left", padx=(gap, px(6)))
        d = DateEntry(dates, date_pattern="yyyy-mm-dd", width=11, font="SunValleyBodyFont",
                      background=ACCENT, foreground="white", selectbackground=ACCENT,
                      headersbackground="#f3f3f3", weekendbackground="white")
        d.set_date(value)
        d.pack(side="left")
        return d

    d_from = date_field("From", today.replace(day=1), 0)
    d_to = date_field("To", today, px(10))

    def set_range(first, last):
        d_from.set_date(first)
        d_to.set_date(last)

    def last_month():
        end = today.replace(day=1) - dt.timedelta(days=1)
        set_range(end.replace(day=1), end)

    ttk.Button(dates, text="This month",
               command=lambda: set_range(today.replace(day=1), today)).pack(side="left", padx=(px(12), px(6)))
    ttk.Button(dates, text="Last month", command=last_month).pack(side="left")
    search_btn = ttk.Button(dates, text="Search", style="Accent.TButton", width=10)
    search_btn.pack(side="right")

    # which emails
    words = filter_row(1, "Subject")
    words.columnconfigure((0, 3), weight=1, uniform="words")
    subject = tk.StringVar(value=", ".join(s["keywords"]))
    ttk.Entry(words, textvariable=subject, font="SunValleyBodyFont", width=10).grid(row=0, column=0, sticky="ew")
    match = ttk.Combobox(words, values=list(MATCH_CHOICES), state="readonly", width=4, font="SunValleyBodyFont")
    match.set(next(k for k, v in MATCH_CHOICES.items() if v == s["match"]) if s["match"] in MATCH_CHOICES.values()
              else "or")
    match.bind("<<ComboboxSelected>>", lambda _e: match.selection_clear())
    match.grid(row=0, column=1, padx=px(8))
    ttk.Label(words, text="Sender", style="Strong.TLabel").grid(row=0, column=2, padx=(0, px(8)))
    senders = tk.StringVar(value=", ".join(s["senders"]))
    ttk.Entry(words, textvariable=senders, font="SunValleyBodyFont", width=10).grid(row=0, column=3, sticky="ew")
    ttk.Label(filters, foreground=MUTED,
              text="Separate with commas, for example: invoice, hóa đơn  or  @abc.com. An empty box is ignored."
              ).grid(row=2, column=1, sticky="w")

    # which files
    types = filter_row(3, "Files")
    group_vars = {}
    for g in FILE_GROUPS:
        group_vars[g] = tk.BooleanVar(value=g in s["groups"])
        ttk.Checkbutton(types, text=SHORT_NAMES.get(g, g), variable=group_vars[g]).pack(side="left", padx=(0, px(6)))
    other = tk.StringVar(value=s["other_ext"])
    ttk.Label(types, text="Other", foreground=MUTED).pack(side="left", padx=(px(6), px(6)))
    ttk.Entry(types, textvariable=other, font="SunValleyBodyFont", width=8).pack(side="left", fill="x", expand=True)

    def current_settings():
        return {"keywords": split_list(subject.get()), "senders": split_list(senders.get()),
                "match": MATCH_CHOICES[match.get()], "groups": [g for g, v in group_vars.items() if v.get()],
                "other_ext": other.get(), "save_root": state["save_root"]}

    # packed from the bottom up, so a small window shrinks the table and never hides the buttons
    footer = ttk.Frame(main_view)
    footer.pack(side="bottom", fill="x", pady=(px(8), 0))
    bottom = ttk.Frame(main_view)
    bottom.pack(side="bottom", fill="x", pady=(px(10), 0))

    table = ttk.Frame(main_view)
    table.pack(side="top", fill="both", expand=True, pady=(px(10), 0))
    cols = ("pick", "date", "from", "subject", "files")
    tree = ttk.Treeview(table, columns=cols, show="headings", selectmode="none", height=3)
    for c, title, w in zip(cols, ("✔", "Date", "From", "Subject", "Files"), (44, 100, 180, 300, 220)):
        anchor = "center" if c == "pick" else "w"
        tree.heading(c, text=title, anchor=anchor)
        tree.column(c, width=px(w), minwidth=px(40), stretch=c in ("subject", "files"), anchor=anchor)
    tree.tag_configure("done", foreground="#8a8a8a")
    sb = ttk.Scrollbar(table, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=sb.set)
    sb.pack(side="right", fill="y")
    tree.pack(side="left", fill="both", expand=True)
    placeholder = ttk.Label(table, foreground=MUTED, justify="center")

    def show_placeholder(text="Pick a date range, then click Search."):
        if tree.get_children():
            placeholder.place_forget()
        else:
            placeholder.config(text=text)
            placeholder.place(relx=0.5, rely=0.5, anchor="center")

    def clear_results():
        tree.delete(*tree.get_children())
        state["mails"], state["checked"], state["found"] = {}, set(), None
        show_placeholder()

    def set_checked(iid, on):
        (state["checked"].add if on else state["checked"].discard)(iid)
        tree.set(iid, "pick", "✔" if on else "☐")

    def toggle(e):
        iid = tree.identify_row(e.y)
        if iid:
            set_checked(iid, iid not in state["checked"])

    tree.bind("<Button-1>", toggle)

    ttk.Button(bottom, text="Select all", command=lambda: [set_checked(i, True) for i in tree.get_children()]
               ).pack(side="left")
    ttk.Button(bottom, text="Select none", command=lambda: [set_checked(i, False) for i in tree.get_children()]
               ).pack(side="left", padx=px(8))

    def open_folder():
        p = Path(state["save_root"])
        p.mkdir(parents=True, exist_ok=True)
        os.startfile(p)

    dl_btn = ttk.Button(bottom, text="Download selected", style="Accent.TButton")
    dl_btn.pack(side="right")
    ttk.Button(bottom, text="Open folder", command=open_folder).pack(side="right", padx=px(8))
    folder_label = ttk.Label(bottom, foreground=MUTED)
    folder_label.pack(side="right", padx=px(4))
    bar = ttk.Progressbar(footer, length=px(180))  # shown only while working
    status = ttk.Label(footer, text="Ready.", foreground=MUTED)
    status.pack(side="left", fill="x", expand=True)

    def show_folder():
        path = state["save_root"]
        folder_label.config(text="Saves to " + (path if len(path) <= 40 else "…" + path[-39:]))

    def show_main():
        account.config(text=state["email"])
        clear_results()
        show_folder()
        status.config(text="Ready.")
        show_view(main_view)

    def busy(on):
        for b in (search_btn, dl_btn, settings_btn):
            b.state(["disabled"] if on else ["!disabled"])
        if on:
            bar.config(mode="indeterminate")
            bar.pack(side="right", before=status)
            bar.start(12)
        else:
            bar.stop()
            bar.pack_forget()

    def worker(job):
        def run():
            try:
                ui(status.config, text="Connecting to Gmail…")
                job(refreshed_service(saved_token()))  # a new connection each time: it is not thread-safe
            except LoginError as e:  # e.g. access was removed in the Google Account
                ui(show_login, friendly(e))
            except Exception as e:
                ui(messagebox.showerror, "Invoice Downloader", friendly(e))
                ui(status.config, text="Stopped.")
            finally:
                ui(busy, False)
        busy(True)
        threading.Thread(target=run, daemon=True).start()

    def show_results(mails, done_ids):
        clear_results()
        state["found"] = mails
        for m in mails:
            done = m["id"] in done_ids
            tree.insert("", "end", iid=m["id"], tags=("done",) if done else (),
                        values=("☐", m["date"], m["sender"], m["subject"] + ("  (already downloaded)" if done else ""),
                                ", ".join(m["files"])))
            state["mails"][m["id"]] = m
            set_checked(m["id"], not done)
        show_placeholder("No emails with matching files. Try a wider date range or fewer filters.")
        new = len(mails) - sum(m["id"] in done_ids for m in mails)
        status.config(text=f"Found {len(mails)} emails ({new} new). Tick the ones you want and click Download.")

    def on_search():
        cur = current_settings()
        if not extensions(cur):
            return messagebox.showwarning("Invoice Downloader", "Tick at least one file type.")
        if d_from.get_date() > d_to.get_date():
            return messagebox.showwarning("Invoice Downloader", "The From date is after the To date.")
        save_settings(cur)
        if not saved_token():
            return show_login("Sign in again to continue.")
        query, exts, root_dir = build_query(cur, d_from.get_date(), d_to.get_date()), extensions(cur), Path(cur["save_root"])

        def job(service):
            mails = search(service, query, exts, lambda t: ui(status.config, text=t))
            ui(show_results, mails, read_index(root_dir))
        status.config(text="Searching…")
        worker(job)

    def on_download():
        picked = [state["mails"][i] for i in tree.get_children() if i in state["checked"]]
        if not picked:
            return messagebox.showinfo("Invoice Downloader", "Nothing ticked. Click a row to tick it.")
        if not saved_token():
            return show_login("Sign in again to continue.")
        root_dir = Path(state["save_root"])

        def job(service):
            total, saved = 0, []
            ui(bar.stop)
            ui(bar.config, mode="determinate", maximum=len(picked), value=0)
            for i, m in enumerate(picked, 1):
                ui(status.config, text=f"Downloading {i} of {len(picked)} emails…")
                count = download(service, m, root_dir)
                if count is not None:
                    total += count
                    saved.append(m)
                ui(bar.config, value=i)
            gone = len(picked) - len(saved)
            note = f" {gone} emails are no longer there; click Search again." if gone else ""
            ui(status.config, text=f"Done. Saved {total} files to {root_dir}.{note}")
            ui(lambda: [tree.item(m["id"], tags=("done",)) or set_checked(m["id"], False) for m in saved])
        worker(job)

    search_btn.config(command=on_search)
    dl_btn.config(command=on_download)

    # ---------- Settings menu ----------

    def change_folder():
        chosen = filedialog.askdirectory(title="Save files to", initialdir=state["save_root"])
        if not chosen:
            return
        state["save_root"] = str(Path(chosen))
        save_settings(current_settings())
        show_folder()
        if state["found"] is not None:  # "already downloaded" depends on the folder's list
            show_results(state["found"], read_index(Path(state["save_root"])))
        else:
            status.config(text=f"Files will be saved to {state['save_root']}")

    def change_credentials():
        if choose_credentials():
            forget_sign_in()  # the old sign-in belongs to the old file
            show_login("Sign in again with the new file.", MUTED)

    def sign_out():
        if not messagebox.askyesno("Sign out", f"Sign out of {state['email']}?\n\n"
                                               "The saved sign-in is deleted from this computer."):
            return
        forget_sign_in()
        show_login("Signed out. To remove the app's access completely, visit myaccount.google.com/permissions.",
                   MUTED)

    menu = tk.Menu(settings_btn, tearoff=False)
    menu.add_command(label="Save folder…", command=change_folder)
    menu.add_command(label="Change credentials file…", command=change_credentials)
    menu.add_separator()
    menu.add_command(label="Sign out", command=sign_out)
    settings_btn["menu"] = menu

    root.protocol("WM_DELETE_WINDOW", lambda: (save_settings(current_settings()), root.destroy()))
    # a saved sign-in goes straight to the main screen
    try:
        signed_in_before = bool(saved_token()) and CRED_FILE.exists()
        state["email"] = keyring.get_password(KEYRING_SERVICE, ADDRESS_ENTRY) or ""
    except Exception as e:
        signed_in_before = False
        root.after(0, show_login, f"Could not read Windows Credential Manager: {e}")
    if signed_in_before:
        show_main()
    else:
        show_login()
    root.deiconify()
    root.mainloop()


def selftest():
    import tempfile
    s = {**DEFAULTS, "keywords": ["invoice", 'hóa "đơn'], "senders": ["@abc.com", "x@y.com"],
         "groups": ["PDF", "Word"], "other_ext": ".TXT, json"}
    assert split_list(" invoice, hóa đơn;receipt\n,") == ["invoice", "hóa đơn", "receipt"]
    d = dt.date(2026, 10, 1)
    q = build_query(s, d, d)
    start = int(dt.datetime(2026, 10, 1).timestamp())
    assert q.startswith(f"after:{start} before:{start + 86400} has:attachment"), q
    assert '((subject:"invoice" OR subject:"hóa đơn") OR (from:abc.com OR from:x@y.com))' in q, q
    assert "filename:docx" in q and "filename:txt" in q and "filename:json" in q, q
    q_all = build_query({**s, "match": "all"}, d, d)
    assert '(subject:"invoice" OR subject:"hóa đơn") (from:abc.com OR from:x@y.com)' in q_all, q_all
    assert "from:" not in build_query({**s, "senders": []}, d, d)
    exts = extensions(s)
    assert ext_allowed("report.docx", exts) and ext_allowed("INV.PDF", exts) and ext_allowed("a.txt", exts)
    assert not ext_allowed("logo.png", exts) and not ext_allowed("doc_scan.xlsx", exts)
    assert safe_filename('a<b>:c"/d\\e|f?g*.pdf') == "a_b__c__d_e_f_g_.pdf"
    assert safe_filename(" .. ") == "file"
    long_name = safe_filename("x" * 300 + ".xlsx")
    assert long_name.endswith(".xlsx") and len(long_name) == 155, long_name
    payload = {"parts": [
        {"filename": "hóa đơn 1.pdf", "body": {"attachmentId": "A"}, "headers": []},
        {"filename": "logo.png", "body": {"data": "x"},
         "headers": [{"name": "Content-Disposition", "value": "inline"}]},
        {"parts": [{"filename": "list.docx", "body": {"data": "eA"}, "headers": []}]},
    ]}
    assert [n for n, _ in find_attachments(payload, exts | {"png"})] == ["hóa đơn 1.pdf", "list.docx"]
    assert sender_of('"Công ty ABC, JSC" <billing@abc.com>') == ("Công ty ABC, JSC", "abc.com")
    with tempfile.TemporaryDirectory() as tmp:
        index = Path(tmp) / INDEX_NAME
        index.write_text("date,sender,subject,file,gmail_id\n2026-10-05,A,B,c.pdf,18c2f\n", encoding="utf-8-sig")
        upgrade_index(index)
        upgrade_index(index)  # a second run changes nothing
        assert index.read_text(encoding="utf-8-sig").splitlines() == [
            ",".join(INDEX_COLUMNS), "2026-10-05,A,B,c.pdf,18c2f,"]
        assert read_index(Path(tmp)) == {"18c2f"}
        bad = Path(tmp) / "web.json"
        bad.write_text('{"web": {}}', encoding="utf-8")
        try:
            client_config(bad)
        except MailError:
            pass
        else:
            raise AssertionError("a web client file must be refused")
    print("selftest ok")


if __name__ == "__main__":
    selftest() if "--selftest" in sys.argv else run_app()
