"""Invoice Downloader: pick dates, find invoice emails in Gmail, save their attachments."""
import csv
import datetime as dt
import email
import imaplib
import json
import os
import re
import ssl
import sys
import threading
import webbrowser
from email import policy
from email.utils import parseaddr
from pathlib import Path

APP_DIR = Path(os.environ.get("APPDATA", Path.home())) / "InvoiceDownloader"
SETTINGS_FILE = APP_DIR / "settings.json"
IMAP_HOST = "imap.gmail.com"
KEYRING_SERVICE = "InvoiceDownloader"  # entry name in Windows Credential Manager
APP_PASSWORD_URL = "https://myaccount.google.com/apppasswords"
TWO_STEP_URL = "https://myaccount.google.com/signinoptions/two-step-verification"
PRIVACY_NOTE = ("The app only reads your email. The App Password, however, gives full access to your Gmail "
                "account. It is stored in Windows Credential Manager, and you can revoke it at any time in "
                "your Google Account.")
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
    "email": "",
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


# ---------- Gmail over IMAP ----------

class MailError(Exception):
    """An error whose text is already written for the user."""


class LoginError(MailError):
    """Gmail refused the sign-in."""


def connect(address, password):
    # Pass a context: without one, imaplib does not verify the server's certificate.
    imap = imaplib.IMAP4_SSL(IMAP_HOST, ssl_context=ssl.create_default_context(), timeout=60)
    try:
        imap.login(address, password)
    except imaplib.IMAP4.abort:
        raise
    except imaplib.IMAP4.error as e:
        if "not enabled for IMAP" in str(e) or "IMAP access is disabled" in str(e):
            raise LoginError("IMAP is turned off for this Google account.\nIf it is a work or school account, "
                            "ask your admin.") from e
        raise LoginError("Gmail did not accept this address and App Password.\n\n"
                        "Use the 16-letter App Password, not your normal Gmail password. App Passwords need "
                        "2-Step Verification, and changing your Google password cancels them.") from e
    return imap


def disconnect(imap):
    try:
        imap.logout()
    except Exception:
        pass  # the work is done; a failed goodbye does not matter


def open_all_mail(imap):
    # Gmail translates folder names, so find All Mail by its \All flag rather than by name.
    name = '"[Gmail]/All Mail"'
    for line in imap.list()[1]:
        m = re.match(rb'\(([^)]*)\) "[^"]*" (.+)$', line) if isinstance(line, bytes) else None
        if m and rb"\All" in m[1].split():
            name = m[2].decode("ascii")
            break
    # readonly: the server refuses any change to the mailbox on this connection
    if imap.select(name, readonly=True)[0] != "OK":
        raise MailError('Cannot open "All Mail".\nIn Gmail, go to Settings > Labels and tick "Show in IMAP" '
                        'for All Mail.')


def search_uids(imap, query):
    # X-GM-RAW takes Gmail search syntax. Send it as a literal so "hóa đơn" and quotes survive.
    imap.literal = query.encode("utf-8")
    typ, data = imap.uid("SEARCH", "CHARSET", "UTF-8", "X-GM-RAW")
    if typ != "OK":
        raise MailError("Gmail rejected the search. Shorten the subject or sender list, then try again.")
    return data[0].split() if data and data[0] else []


def fetch(imap, uid):
    """Return (message id, date, parsed message), or None if the email is gone."""
    # BODY.PEEK leaves unread emails unread.
    typ, data = imap.uid("FETCH", uid, "(X-GM-MSGID INTERNALDATE BODY.PEEK[])")
    raw = next((d[1] for d in data if isinstance(d, tuple)), None)
    if typ != "OK" or raw is None:
        return None
    # The server may list the attributes before or after the message itself.
    meta = b" ".join(d[0] if isinstance(d, tuple) else d for d in data if d)
    msgid = int(re.search(rb"X-GM-MSGID (\d+)", meta)[1])
    date = dt.date(*imaplib.Internaldate2tuple(meta)[:3])  # local date
    return msgid, date, email.message_from_bytes(raw, policy=policy.default)


def find_attachments(msg, exts):
    out = []
    for part in msg.walk():
        name = part.get_filename()
        if not name or not ext_allowed(name, exts):
            continue
        if part.get_content_disposition() == "inline" and ext_allowed(name, FILE_GROUPS["Images"]):
            continue  # signature logos etc.
        if part.get_content_type() == "message/rfc822":
            data = part.get_payload(0).as_bytes()
        else:
            data = part.get_payload(decode=True)
        if data:
            out.append((name, data))
    return out


def sender_of(msg):
    try:
        a = next(a for a in msg["from"].addresses if a.domain)  # skips junk from an unquoted comma
        name, addr = a.display_name, a.addr_spec
    except Exception:  # missing or malformed From header
        name, addr = parseaddr(str(msg.get("from", "")))
    return name or addr, addr.split("@")[-1] or "unknown"


def search(imap, query, exts, progress):
    """Return (emails with matching attachments, number of emails that could not be read)."""
    uids = search_uids(imap, query)
    mails, unreadable = [], 0
    # ponytail: fetches each matching email in full, and again on Download; read BODYSTRUCTURE if searches get slow.
    for i, uid in enumerate(uids, 1):
        progress(f"Reading email {i} of {len(uids)}…")
        got = fetch(imap, uid)
        if not got:
            continue
        msgid, date, msg = got
        try:
            files = [name for name, _ in find_attachments(msg, exts)]
            if not files:
                continue
            sender, domain = sender_of(msg)
            subject = str(msg.get("subject", "(no subject)"))
        except Exception:  # one badly formed email must not stop the search
            unreadable += 1
            continue
        mails.append({
            "id": format(msgid, "x"),  # hex, the same ID the Gmail API version stored
            "msgid": msgid,
            "uid": uid,
            "date": date,
            "sender": sender,
            "domain": domain,
            "subject": subject,
            "files": files,
            "exts": exts,
        })
    return sorted(mails, key=lambda m: m["date"]), unreadable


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


def download(imap, mail, root):
    """Save one email's attachments. Return how many, or None if the email is gone."""
    got = fetch(imap, mail["uid"])
    if not got or got[0] != mail["msgid"]:
        return None
    root.mkdir(parents=True, exist_ok=True)
    index = root / INDEX_NAME
    upgrade_index(index)
    folder = root / mail["date"].strftime("%Y-%m")
    folder.mkdir(exist_ok=True)
    saved = []
    for name, data in find_attachments(got[2], mail["exts"]):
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
                        mail["id"], mail["msgid"]])
    return len(saved)


def friendly(e):
    if isinstance(e, MailError):
        return str(e)
    if isinstance(e, OSError) and e.filename:
        return (f"Windows would not let the app use this file:\n{e.filename}\n\n"
                f"If {INDEX_NAME} is open in Excel, close it and try again.")
    if isinstance(e, ssl.SSLCertVerificationError):
        return ("The secure connection to Gmail could not be verified.\n"
                "An antivirus or company proxy may be intercepting it.")
    if isinstance(e, (OSError, imaplib.IMAP4.abort)):
        return "Cannot reach Gmail. Check your internet connection and try again."
    return f"Something went wrong:\n\n{e}"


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
    state = {"mails": {}, "checked": set(), "found": None, "email": s["email"], "save_root": s["save_root"]}

    def ui(fn, *a, **kw):
        root.after(0, lambda: fn(*a, **kw))

    login_view = ttk.Frame(root)
    main_view = ttk.Frame(root, padding=(px(20), px(14), px(20), px(12)))

    def show_view(view):
        login_view.pack_forget()
        main_view.pack_forget()
        view.pack(fill="both", expand=True)

    # ---------- account ----------

    def saved_password():
        return keyring.get_password(KEYRING_SERVICE, state["email"]) if state["email"] else None

    def forget_password(address):
        if address and keyring.get_password(KEYRING_SERVICE, address):
            keyring.delete_password(KEYRING_SERVICE, address)

    def credential_form(parent, button_text, connected):
        """Address and App Password fields. Calls connected() once Gmail accepts them and they are saved.

        Returns the form and a reset(message, color) function.
        """
        form = ttk.Frame(parent)
        address, password, reveal = tk.StringVar(), tk.StringVar(), tk.BooleanVar()
        ttk.Label(form, text="Gmail address", style="Strong.TLabel").pack(anchor="w")
        first = ttk.Entry(form, textvariable=address, width=34, font="SunValleyBodyFont")
        first.pack(fill="x", pady=(px(4), px(12)))
        ttk.Label(form, text="App Password", style="Strong.TLabel").pack(anchor="w")
        secret = ttk.Entry(form, textvariable=password, show="•", font="SunValleyBodyFont")
        secret.pack(fill="x", pady=(px(4), px(2)))
        ttk.Checkbutton(form, text="Show password", variable=reveal,
                        command=lambda: secret.config(show="" if reveal.get() else "•")).pack(anchor="w")
        ok = ttk.Button(form, text=button_text, style="Accent.TButton")
        ok.pack(fill="x", pady=(px(10), 0))
        note = ttk.Label(form, wraplength=px(320), foreground=DANGER)
        note.pack(anchor="w", pady=(px(8), 0))

        def reset(message="", color=DANGER):
            address.set(state["email"])
            password.set("")
            reveal.set(False)
            secret.config(show="•")
            note.config(text=message, foreground=color)
            ok.state(["!disabled"])
            (secret if state["email"] else first).focus_set()

        def failed(text):
            if form.winfo_exists():
                note.config(text=text, foreground=DANGER)
                ok.state(["!disabled"])

        def done(addr, pw):
            if not form.winfo_exists():  # the popup was closed while connecting
                return
            previous = state["email"]
            try:
                keyring.set_password(KEYRING_SERVICE, addr, pw)
                if previous != addr:
                    forget_password(previous)
            except Exception as e:
                return failed(f"Could not save the password in Windows Credential Manager: {e}")
            state["email"] = addr
            reset()
            connected()

        def submit(_event=None):
            addr, pw = address.get().strip(), "".join(password.get().split())  # Google shows it with spaces
            if ok.instate(["disabled"]):
                return
            if "@" not in addr or " " in addr or not pw or not (addr + pw).isascii():
                return note.config(text="Enter your Gmail address and the App Password.", foreground=DANGER)
            ok.state(["disabled"])
            note.config(text="Connecting to Gmail…", foreground=MUTED)

            def run():
                try:
                    imap = connect(addr, pw)
                    try:
                        open_all_mail(imap)
                    finally:
                        disconnect(imap)
                except Exception as e:
                    ui(failed, friendly(e))
                else:
                    ui(done, addr, pw)
            threading.Thread(target=run, daemon=True).start()

        ok.config(command=submit)
        for entry in (first, secret):
            entry.bind("<Return>", submit)
        return form, reset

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

    def signed_in():
        save_settings(current_settings())
        show_main()

    login_form, reset_login = credential_form(sign_in_card, "Sign in", signed_in)
    login_form.pack(fill="x")

    help_card = ttk.Frame(welcome, style="Card.TFrame", padding=px(22))
    help_card.grid(row=1, column=1, sticky="nsew", padx=(px(8), 0))
    ttk.Label(help_card, text="Need an App Password?", font="SunValleyBodyLargeFont").pack(anchor="w")
    ttk.Label(help_card, text="A 16-letter password Google makes for one app.",
              foreground=MUTED).pack(anchor="w", pady=(0, px(8)))

    def step(title, text, link=None, url=None):
        ttk.Label(help_card, text=title, style="Strong.TLabel").pack(anchor="w", pady=(px(8), 0))
        ttk.Label(help_card, text=text, wraplength=px(320)).pack(anchor="w")
        if link:
            ttk.Button(help_card, text=link, command=lambda: webbrowser.open(url)).pack(anchor="w", pady=(px(4), 0))

    step("1. Turn on 2-Step Verification", "Skip this if it is already on.",
         "Open 2-Step Verification", TWO_STEP_URL)
    step("2. Create the App Password", "Name it Invoice Downloader, then click Create.",
         "Open App passwords", APP_PASSWORD_URL)
    step("3. Paste it here", "Copy the 16 letters into the App Password box. Spaces are fine.")
    ttk.Label(help_card, wraplength=px(320), foreground=MUTED,
              text="No App passwords page? Google hides it for work or school accounts, Advanced "
                   "Protection, and sign-in with security keys only.").pack(anchor="w", pady=(px(12), 0))
    ttk.Label(welcome, text=PRIVACY_NOTE, wraplength=px(700), justify="center",
              foreground=MUTED).grid(row=2, column=0, columnspan=2, pady=(px(14), 0))

    def show_login(message="", color=DANGER):
        clear_results()
        show_view(login_view)
        reset_login(message, color)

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
        return {"email": state["email"], "keywords": split_list(subject.get()), "senders": split_list(senders.get()),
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
        address = state["email"]

        def run():
            imap = None
            try:
                ui(status.config, text="Connecting to Gmail…")
                imap = connect(address, keyring.get_password(KEYRING_SERVICE, address))
                open_all_mail(imap)
                job(imap)
            except LoginError as e:  # e.g. the App Password was revoked
                ui(show_login, friendly(e))
            except Exception as e:
                ui(messagebox.showerror, "Invoice Downloader", friendly(e))
                ui(status.config, text="Stopped.")
            finally:
                if imap:
                    disconnect(imap)
                ui(busy, False)
        busy(True)
        threading.Thread(target=run, daemon=True).start()

    def show_results(mails, unreadable, done_ids):
        clear_results()
        state["found"] = (mails, unreadable)
        for m in mails:
            done = m["id"] in done_ids
            tree.insert("", "end", iid=m["id"], tags=("done",) if done else (),
                        values=("☐", m["date"], m["sender"], m["subject"] + ("  (already downloaded)" if done else ""),
                                ", ".join(m["files"])))
            state["mails"][m["id"]] = m
            set_checked(m["id"], not done)
        show_placeholder("No emails with matching files. Try a wider date range or fewer filters.")
        new = len(mails) - sum(m["id"] in done_ids for m in mails)
        skipped = f" {unreadable} emails could not be read." if unreadable else ""
        status.config(text=f"Found {len(mails)} emails ({new} new).{skipped} Tick the ones you want and click Download.")

    def on_search():
        cur = current_settings()
        if not extensions(cur):
            return messagebox.showwarning("Invoice Downloader", "Tick at least one file type.")
        if d_from.get_date() > d_to.get_date():
            return messagebox.showwarning("Invoice Downloader", "The From date is after the To date.")
        save_settings(cur)
        if not saved_password():
            return show_login("Sign in again to continue.")
        query, exts, root_dir = build_query(cur, d_from.get_date(), d_to.get_date()), extensions(cur), Path(cur["save_root"])

        def job(imap):
            mails, unreadable = search(imap, query, exts, lambda t: ui(status.config, text=t))
            ui(show_results, mails, unreadable, read_index(root_dir))
        status.config(text="Searching…")
        worker(job)

    def on_download():
        picked = [state["mails"][i] for i in tree.get_children() if i in state["checked"]]
        if not picked:
            return messagebox.showinfo("Invoice Downloader", "Nothing ticked. Click a row to tick it.")
        if not saved_password():
            return show_login("Sign in again to continue.")
        root_dir = Path(state["save_root"])

        def job(imap):
            total, saved = 0, []
            ui(bar.stop)
            ui(bar.config, mode="determinate", maximum=len(picked), value=0)
            for i, m in enumerate(picked, 1):
                ui(status.config, text=f"Downloading {i} of {len(picked)} emails…")
                count = download(imap, m, root_dir)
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
        if state["found"]:  # "already downloaded" depends on the folder's list
            show_results(*state["found"], read_index(Path(state["save_root"])))
        else:
            status.config(text=f"Files will be saved to {state['save_root']}")

    def change_password():
        win = tk.Toplevel(root)
        win.title("Change App Password")
        win.transient(root)
        win.resizable(False, False)
        f = ttk.Frame(win, padding=px(24))
        f.pack(fill="both", expand=True)

        def updated():
            win.destroy()
            save_settings(current_settings())
            account.config(text=state["email"])
            clear_results()  # they may belong to another account
            status.config(text="App Password updated.")

        form, reset = credential_form(f, "Save", updated)
        form.pack(fill="x")
        row = ttk.Frame(f)
        row.pack(fill="x", pady=(px(6), 0))
        ttk.Button(row, text="Create an App Password…",
                   command=lambda: webbrowser.open(APP_PASSWORD_URL)).pack(side="left")
        ttk.Button(row, text="Cancel", command=win.destroy).pack(side="right")
        win.bind("<Escape>", lambda _e: win.destroy())
        win.update_idletasks()  # now its size is known, so it can be centred on the main window
        win.geometry(f"+{root.winfo_rootx() + (root.winfo_width() - win.winfo_reqwidth()) // 2}"
                     f"+{root.winfo_rooty() + px(60)}")
        win.grab_set()
        reset()

    def sign_out():
        if not messagebox.askyesno("Sign out", f"Sign out of {state['email']}?\n\n"
                                               "The saved App Password is deleted from this computer."):
            return
        forget_password(state["email"])
        state["email"] = ""
        save_settings(current_settings())
        show_login("Signed out. To cancel the App Password completely, remove it in your Google Account.", MUTED)

    menu = tk.Menu(settings_btn, tearoff=False)
    menu.add_command(label="Save folder…", command=change_folder)
    menu.add_command(label="Change App Password…", command=change_password)
    menu.add_separator()
    menu.add_command(label="Sign out", command=sign_out)
    settings_btn["menu"] = menu

    root.protocol("WM_DELETE_WINDOW", lambda: (save_settings(current_settings()), root.destroy()))
    # a saved App Password goes straight to the main screen
    try:
        signed_in_before = bool(saved_password())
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
    from email.message import EmailMessage
    msg = EmailMessage()
    msg["From"] = '"Công ty ABC, JSC" <billing@abc.com>'
    msg.set_content("hi")
    msg.add_attachment(b"pdf", maintype="application", subtype="pdf", filename="hóa đơn 1.pdf")
    msg.add_attachment(b"logo", maintype="image", subtype="png", filename="logo.png", disposition="inline")
    msg.add_attachment(b"docx", maintype="application", subtype="octet-stream", filename="list.docx")
    parsed = email.message_from_bytes(msg.as_bytes(), policy=policy.default)
    assert find_attachments(parsed, exts | {"png"}) == [("hóa đơn 1.pdf", b"pdf"), ("list.docx", b"docx")]
    assert sender_of(parsed) == ("Công ty ABC, JSC", "abc.com"), sender_of(parsed)
    with tempfile.TemporaryDirectory() as tmp:
        index = Path(tmp) / INDEX_NAME
        index.write_text("date,sender,subject,file,gmail_id\n2026-10-05,A,B,c.pdf,18c2f\n", encoding="utf-8-sig")
        upgrade_index(index)
        upgrade_index(index)  # a second run changes nothing
        assert index.read_text(encoding="utf-8-sig").splitlines() == [
            ",".join(INDEX_COLUMNS), "2026-10-05,A,B,c.pdf,18c2f,"]
        assert read_index(Path(tmp)) == {"18c2f"}
    print("selftest ok")


if __name__ == "__main__":
    selftest() if "--selftest" in sys.argv else run_app()
