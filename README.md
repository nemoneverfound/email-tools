# Invoice Downloader for Gmail (Windows)

Pick a date range, find your invoice emails in Gmail, and save all their attachments (PDF, XML e-invoices, Excel, Word, and more) into tidy monthly folders on your computer.

No coding or installation needed: it's a single `.exe` file.

![screenshot](docs/img/app.png)

## Quick start

1. **Download** `InvoiceDownloader.exe` from the [Releases page](https://github.com/nemoneverfound/email-tools/releases/latest).
2. **Create an App Password (one time, a few minutes)**: follow [docs/SETUP_APP_PASSWORD.md](docs/SETUP_APP_PASSWORD.md). You end up with 16 letters from Google.
3. **Use it**: double-click `InvoiceDownloader.exe` → **Sign in** → pick **From** and **To** dates → **Search** → **Download selected** → **Open folder**.

The sign-in screen asks for your Gmail address and the App Password, and shows how to create one. After that the app remembers you.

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

- The app only reads your email. The App Password, however, gives **full access** to your Gmail account.
- The password is stored in Windows Credential Manager. **Sign out** in the app deletes it, and you can revoke it at any time in your [Google Account](https://myaccount.google.com/apppasswords).
- Everything stays on your computer. The app talks only to `imap.gmail.com`.
- Google [does not recommend App Passwords](https://support.google.com/accounts/answer/185833) where "Sign in with Google" is available. If you want that instead (read-only access, more setup), use the [`oauth` branch](../../tree/oauth).

## For developers

```bash
pip install -r requirements.txt
python invoice_dl.py            # run the app
python invoice_dl.py --selftest # quick logic checks
```

Pushing a tag such as `v1.0.0` makes GitHub Actions build `InvoiceDownloader.exe` and attach it to a Release.
