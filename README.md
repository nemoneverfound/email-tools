# Invoice Downloader for Gmail (Windows)

Pick a date range, find your invoice emails in Gmail, and save all their attachments (PDF, XML e-invoices, Excel, Word, and more) into tidy monthly folders on your computer.

> **This is the Google sign-in version** (`oauth` branch). It has read-only access to your mail. There is no `.exe` to download for it: you run it from source. The [releases](https://github.com/nemoneverfound/email-tools/releases/latest) are built from the [App Password version](https://github.com/nemoneverfound/email-tools), which is quicker to set up.

## Quick start

1. **Get the app**: install [Python 3.12](https://www.python.org/downloads/) or newer (tick **Add python.exe to PATH**). Then [download this branch as a ZIP](https://github.com/nemoneverfound/email-tools/archive/refs/heads/oauth.zip), unzip it, open a terminal in that folder and run:

   ```
   pip install -r requirements.txt
   python invoice_dl.py
   ```
2. **Connect Google (one time, about 10 minutes)**: follow [docs/SETUP_GOOGLE.md](docs/SETUP_GOOGLE.md). You end up with a file called `credentials.json`.
3. **Sign in**: on the app's first screen click **Choose credentials.json…**, then **Sign in with Google**. Your browser opens; choose your account and allow it to read your email.
4. **Use it**: pick **From** and **To** dates → **Search** → **Download selected** → **Open folder**.

After the first sign-in the app remembers you.

## Where are my files?

```
Documents\Invoices\
  2026-10\
    2026-10-05_vendor.com_INV-1234.pdf
    2026-10-05_vendor.com_INV-1234.xml
  downloaded.csv      ← list of everything downloaded (opens in Excel)
```

- One folder per month. Each file name starts with the email date and the sender's company.
- Emails you've already downloaded show up grey and are not ticked, so you never get duplicates.
- You can change the folder under **Settings → Save folder…**.

## Choosing which emails count as invoices

The filters sit at the top of the main screen. You can set:
- words the **subject** must contain (e.g. `invoice`, `hóa đơn`)
- **senders** (e.g. `billing@abc.com` or a whole company `@abc.com`)
- which **file types** to save (PDF, XML, Excel, Word, PowerPoint, ZIP, images, or your own)

Examples and tips: [docs/RULES.md](docs/RULES.md).

## Problems?

See [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md).

## Privacy

- The app only asks Google for **read-only** access. It cannot send, delete or change emails.
- Your sign-in is stored in Windows Credential Manager. **Settings → Sign out** deletes it. To remove the app's access completely, use your [Google Account permissions](https://myaccount.google.com/permissions).
- A copy of your `credentials.json` is kept in `%APPDATA%\InvoiceDownloader\`.
- Everything stays on your computer. The app talks only to Google, using your own Google Cloud project.

## For developers

```bash
pip install -r requirements.txt
python invoice_dl.py            # run the app
python invoice_dl.py --selftest # quick logic checks
```

To make your own `.exe` (do not put `credentials.json` inside it):

```bash
pip install pyinstaller
pyinstaller --onefile --windowed --name InvoiceDownloader --hidden-import babel.numbers --collect-data sv_ttk invoice_dl.py
```
