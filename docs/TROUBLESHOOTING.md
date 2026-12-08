# Troubleshooting

### "Windows protected your PC"
The app isn't signed with a paid certificate, so Windows warns about it. Click **More info** → **Run anyway**.

### My antivirus deleted or blocked the app
Some antivirus programs distrust apps packed with PyInstaller. Add an exception for `InvoiceDownloader.exe`, or download it again from the official [Releases page](https://github.com/nemoneverfound/email-tools/releases).

### "Gmail did not accept this address and App Password"
- Use the 16-letter App Password, not your normal Gmail password.
- Check the address is the account that created the App Password.
- If it worked before: changing your Google password cancels App Passwords. [Create a new one](SETUP_APP_PASSWORD.md#step-2-create-the-app-password), then enter it on the sign-in screen or under **Settings → Change App Password…**

### I can't find "App passwords" in my Google Account
It needs 2-Step Verification. Google also hides it for work or school accounts, accounts with Advanced Protection, and accounts whose 2-Step Verification uses only security keys. For those, try the [`oauth` branch](../../../tree/oauth).

### "IMAP is turned off for this Google account"
Usually a work or school account. Ask your admin to allow IMAP.

### 'Cannot open "All Mail"'
In Gmail on the web: **Settings → See all settings → Labels** → tick **Show in IMAP** next to **All Mail**.

### "Cannot reach Gmail"
Check your internet connection. A company firewall may be blocking `imap.gmail.com` (port 993).

### "The secure connection to Gmail could not be verified"
An antivirus "mail shield" or a company proxy is intercepting the connection. Turn off mail scanning for this app, or ask IT.

### "Windows would not let the app use this file"
`downloaded.csv` is probably open in Excel. Close it and download again.

### Found 0 emails
See ["Found nothing?" in RULES.md](RULES.md#found-nothing).

### An email shows up but a file isn't saved
That file type isn't ticked in the **Files** row. Tick it, or type it in the **Other** box.

### I want to download something again
Rows already downloaded are grey and unticked. Click a row to tick it again. The new copy is saved with `_2` at the end of its name.

### Start completely fresh
Choose **Settings → Sign out** in the app, close it, then delete the folder `%APPDATA%\InvoiceDownloader` (paste that into the File Explorer address bar). Your downloaded files are not affected.

If you used version 1, that folder also holds your old `token.json` and `credentials.json`. This version does not use them.
