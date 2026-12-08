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
PRIVACY_NOTE = ("The app only reads your email. The App Password, however, gives full access to your Gmail "
                "account. It is stored in Windows Credential Manager, and you can revoke it at any time in "
                "your Google Account.")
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


def connect(address, password):
    # Pass a context: without one, imaplib does not verify the server's certificate.
    imap = imaplib.IMAP4_SSL(IMAP_HOST, ssl_context=ssl.create_default_context(), timeout=60)
    try:
        imap.login(address, password)
    except imaplib.IMAP4.abort:
        raise
    except imaplib.IMAP4.error as e:
        if "not enabled for IMAP" in str(e) or "IMAP access is disabled" in str(e):
            raise MailError("IMAP is turned off for this Google account.\nIf it is a work or school account, "
                            "ask your admin.") from e
        raise MailError("Gmail did not accept this address and App Password.\n\n"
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

def run_app():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    import keyring
    from tkcalendar import DateEntry

    s = load_settings()
    root = tk.Tk()
    root.title("Invoice Downloader")
    root.geometry("900x560")
    state = {"mails": {}, "checked": set(), "email": s["email"]}

    def ui(fn, *a, **kw):
        root.after(0, lambda: fn(*a, **kw))

    nb = ttk.Notebook(root)
    nb.pack(fill="both", expand=True, padx=8, pady=8)
    tab_dl, tab_rules = ttk.Frame(nb, padding=8), ttk.Frame(nb, padding=8)
    nb.add(tab_dl, text="  Download  ")
    nb.add(tab_rules, text="  Rules & Settings  ")

    # --- Rules tab ---
    def labeled_text(row, label, lines, hint):
        ttk.Label(tab_rules, text=label, font=("", 10, "bold")).grid(row=row, column=0, sticky="nw", pady=4)
        t = tk.Text(tab_rules, height=4, width=40, font=("", 10))
        t.insert("1.0", "\n".join(lines))
        t.grid(row=row, column=1, sticky="we", pady=4)
        ttk.Label(tab_rules, text=hint, foreground="gray").grid(row=row, column=2, sticky="nw", padx=8)
        return t

    kw_box = labeled_text(0, "Subject contains", s["keywords"], "One word or phrase per line.\nExample: invoice")
    from_box = labeled_text(1, "From these senders", s["senders"],
                            "One per line. A full address\n(billing@abc.com) or a whole\ncompany (@abc.com).")
    match = tk.StringVar(value=s["match"])
    mf = ttk.Frame(tab_rules)
    ttk.Label(tab_rules, text="Match", font=("", 10, "bold")).grid(row=2, column=0, sticky="w", pady=4)
    ttk.Radiobutton(mf, text="Any rule (subject OR sender)", variable=match, value="any").pack(side="left")
    ttk.Radiobutton(mf, text="All rules (subject AND sender)", variable=match, value="all").pack(side="left", padx=12)
    mf.grid(row=2, column=1, columnspan=2, sticky="w")

    ttk.Label(tab_rules, text="File types", font=("", 10, "bold")).grid(row=3, column=0, sticky="nw", pady=4)
    gf = ttk.Frame(tab_rules)
    group_vars = {}
    for i, g in enumerate(FILE_GROUPS):
        group_vars[g] = tk.BooleanVar(value=g in s["groups"])
        ttk.Checkbutton(gf, text=g, variable=group_vars[g]).grid(row=i // 4, column=i % 4, sticky="w", padx=(0, 14))
    gf.grid(row=3, column=1, columnspan=2, sticky="w")
    ttk.Label(tab_rules, text="Other file types", font=("", 10, "bold")).grid(row=4, column=0, sticky="w", pady=4)
    other = tk.StringVar(value=s["other_ext"])
    ttk.Entry(tab_rules, textvariable=other).grid(row=4, column=1, sticky="we")
    ttk.Label(tab_rules, text="Example: txt, json", foreground="gray").grid(row=4, column=2, sticky="w", padx=8)

    ttk.Label(tab_rules, text="Save files to", font=("", 10, "bold")).grid(row=5, column=0, sticky="w", pady=4)
    save_root = tk.StringVar(value=s["save_root"])
    ttk.Entry(tab_rules, textvariable=save_root).grid(row=5, column=1, sticky="we")
    ttk.Button(tab_rules, text="Browse…",
               command=lambda: save_root.set(filedialog.askdirectory(initialdir=save_root.get()) or save_root.get())
               ).grid(row=5, column=2, sticky="w", padx=8)
    tab_rules.columnconfigure(1, weight=1)

    def current_settings():
        lines = lambda t: [x.strip() for x in t.get("1.0", "end").splitlines() if x.strip()]
        return {"email": state["email"], "keywords": lines(kw_box), "senders": lines(from_box), "match": match.get(),
                "groups": [g for g, v in group_vars.items() if v.get()], "other_ext": other.get(),
                "save_root": save_root.get()}

    def saved_password():
        return keyring.get_password(KEYRING_SERVICE, state["email"]) if state["email"] else None

    def forget_password():
        if saved_password():
            keyring.delete_password(KEYRING_SERVICE, state["email"])

    def account_text():
        return f"Connected as {state['email']}" if state["email"] else "Not connected to Gmail."

    def account_changed():
        # results belong to the previous account
        tree.delete(*tree.get_children())
        state["mails"], state["checked"] = {}, set()
        account.config(text=account_text())
        save_settings(current_settings())

    def connect_dialog(then=None):
        win = tk.Toplevel(root)
        win.title("Connect to Gmail")
        win.transient(root)
        win.resizable(False, False)
        f = ttk.Frame(win, padding=16)
        f.pack(fill="both", expand=True)
        address, password = tk.StringVar(value=state["email"]), tk.StringVar()
        ttk.Label(f, text="Gmail address", font=("", 10, "bold")).pack(anchor="w")
        first = ttk.Entry(f, textvariable=address, width=48)
        first.pack(fill="x", pady=(2, 10))
        ttk.Label(f, text="App Password", font=("", 10, "bold")).pack(anchor="w")
        ttk.Entry(f, textvariable=password, show="•").pack(fill="x", pady=2)
        ttk.Label(f, text="16 letters from Google. Not your normal Gmail password.",
                  foreground="gray").pack(anchor="w")
        ttk.Label(f, text=PRIVACY_NOTE, wraplength=360).pack(anchor="w", pady=10)
        note = ttk.Label(f, wraplength=360, foreground="#b00020")
        note.pack(anchor="w")
        row = ttk.Frame(f)
        row.pack(fill="x", pady=(8, 0))

        def failed(text):
            if win.winfo_exists():
                note.config(text=text)
                ok.state(["!disabled"])

        def done(addr, pw):
            if not win.winfo_exists():  # cancelled while connecting
                return
            try:
                keyring.set_password(KEYRING_SERVICE, addr, pw)
                if addr != state["email"]:
                    forget_password()  # the previous account's
            except Exception as e:
                return failed(f"Could not save the password in Windows Credential Manager: {e}")
            state["email"] = addr
            account_changed()
            win.destroy()
            status.config(text=account_text())
            if then:
                then()

        def submit(_event=None):
            addr, pw = address.get().strip(), "".join(password.get().split())  # Google shows it with spaces
            if "@" not in addr or " " in addr or not pw or not (addr + pw).isascii():
                return note.config(text="Enter your Gmail address and the App Password.")
            if ok.instate(["disabled"]):
                return
            ok.state(["disabled"])
            note.config(text="Connecting to Gmail…")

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

        ok = ttk.Button(row, text="Connect", command=submit)
        ok.pack(side="left")
        ttk.Button(row, text="Create an App Password…",
                   command=lambda: webbrowser.open(APP_PASSWORD_URL)).pack(side="left", padx=8)
        ttk.Button(row, text="Cancel", command=win.destroy).pack(side="right")
        win.bind("<Return>", submit)
        win.bind("<Escape>", lambda _e: win.destroy())
        first.focus_set()
        win.grab_set()

    def sign_out():
        forget_password()
        state["email"] = ""
        account_changed()
        status.config(text=account_text())
        messagebox.showinfo("Invoice Downloader",
                            "Signed out. The saved App Password is deleted from this computer.\n"
                            "To cancel it completely, remove it in your Google Account.")

    af = ttk.Frame(tab_rules)
    ttk.Button(af, text="Save rules", command=lambda: (save_settings(current_settings()),
                                                       messagebox.showinfo("Invoice Downloader", "Rules saved."))
               ).pack(side="left")
    password_btn = ttk.Button(af, text="Change App Password…", command=connect_dialog)
    password_btn.pack(side="left", padx=8)
    signout_btn = ttk.Button(af, text="Sign out", command=sign_out)
    signout_btn.pack(side="left")
    af.grid(row=6, column=0, columnspan=3, sticky="w", pady=(16, 4))
    account = ttk.Label(tab_rules, text=account_text(), foreground="gray")
    account.grid(row=7, column=0, columnspan=3, sticky="w")

    # --- Download tab ---
    top = ttk.Frame(tab_dl)
    top.pack(fill="x")
    today = dt.date.today()
    ttk.Label(top, text="From").pack(side="left")
    d_from = DateEntry(top, date_pattern="yyyy-mm-dd", width=12)
    d_from.set_date(today.replace(day=1))
    d_from.pack(side="left", padx=4)
    ttk.Label(top, text="To").pack(side="left", padx=(8, 0))
    d_to = DateEntry(top, date_pattern="yyyy-mm-dd", width=12)
    d_to.pack(side="left", padx=4)

    def set_range(first, last):
        d_from.set_date(first)
        d_to.set_date(last)

    def last_month():
        end = today.replace(day=1) - dt.timedelta(days=1)
        set_range(end.replace(day=1), end)

    ttk.Button(top, text="This month", command=lambda: set_range(today.replace(day=1), today)).pack(side="left", padx=4)
    ttk.Button(top, text="Last month", command=last_month).pack(side="left")
    search_btn = ttk.Button(top, text="🔍 Search")
    search_btn.pack(side="left", padx=12)

    cols = ("pick", "date", "from", "subject", "files")
    tree = ttk.Treeview(tab_dl, columns=cols, show="headings", selectmode="none")
    for c, title, w in zip(cols, ("✔", "Date", "From", "Subject", "Files"), (40, 90, 180, 330, 220)):
        tree.heading(c, text=title)
        tree.column(c, width=w, stretch=c in ("subject", "files"), anchor="center" if c == "pick" else "w")
    tree.tag_configure("done", foreground="gray")
    sb = ttk.Scrollbar(tab_dl, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=sb.set)
    tree.pack(side="top", fill="both", expand=True, pady=8)

    def set_checked(iid, on):
        (state["checked"].add if on else state["checked"].discard)(iid)
        tree.set(iid, "pick", "☑" if on else "☐")

    def toggle(e):
        iid = tree.identify_row(e.y)
        if iid:
            set_checked(iid, iid not in state["checked"])

    tree.bind("<Button-1>", toggle)

    bottom = ttk.Frame(tab_dl)
    bottom.pack(fill="x")
    ttk.Button(bottom, text="Select all", command=lambda: [set_checked(i, True) for i in tree.get_children()]
               ).pack(side="left")
    ttk.Button(bottom, text="Select none", command=lambda: [set_checked(i, False) for i in tree.get_children()]
               ).pack(side="left", padx=4)
    dl_btn = ttk.Button(bottom, text="⬇ Download selected")
    dl_btn.pack(side="left", padx=12)

    def open_folder():
        p = Path(save_root.get())
        p.mkdir(parents=True, exist_ok=True)
        os.startfile(p)

    ttk.Button(bottom, text="📂 Open folder", command=open_folder).pack(side="left")
    bar = ttk.Progressbar(bottom, length=160)
    bar.pack(side="right")
    status = ttk.Label(tab_dl, text="Pick dates and click Search.")
    status.pack(fill="x", pady=(6, 0))

    def busy(on):
        for b in (search_btn, dl_btn, password_btn, signout_btn):
            b.state(["disabled"] if on else ["!disabled"])

    def worker(job):
        address = state["email"]

        def run():
            imap = None
            try:
                ui(status.config, text="Connecting to Gmail…")
                imap = connect(address, keyring.get_password(KEYRING_SERVICE, address))
                open_all_mail(imap)
                job(imap)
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
        tree.delete(*tree.get_children())
        state["mails"], state["checked"] = {}, set()
        for m in mails:
            done = m["id"] in done_ids
            tree.insert("", "end", iid=m["id"], tags=("done",) if done else (),
                        values=("☐", m["date"], m["sender"], m["subject"] + ("  (already downloaded)" if done else ""),
                                ", ".join(m["files"])))
            state["mails"][m["id"]] = m
            set_checked(m["id"], not done)
        new = len(mails) - sum(m["id"] in done_ids for m in mails)
        skipped = f" {unreadable} emails could not be read." if unreadable else ""
        status.config(text=f"Found {len(mails)} emails ({new} new).{skipped} Tick the ones you want and click Download.")

    def on_search():
        cur = current_settings()
        if not extensions(cur):
            return messagebox.showwarning("Invoice Downloader", "Tick at least one file type under Rules & Settings.")
        if d_from.get_date() > d_to.get_date():
            return messagebox.showwarning("Invoice Downloader", "The From date is after the To date.")
        save_settings(cur)
        if not saved_password():
            return connect_dialog(then=on_search)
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
            return connect_dialog(then=on_download)
        root_dir = Path(save_root.get())

        def job(imap):
            total, saved = 0, []
            ui(bar.config, maximum=len(picked), value=0)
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
    root.protocol("WM_DELETE_WINDOW", lambda: (save_settings(current_settings()), root.destroy()))
    root.mainloop()


def selftest():
    import tempfile
    s = {**DEFAULTS, "keywords": ["invoice", 'hóa "đơn'], "senders": ["@abc.com", "x@y.com"],
         "groups": ["PDF", "Word"], "other_ext": ".TXT, json"}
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
