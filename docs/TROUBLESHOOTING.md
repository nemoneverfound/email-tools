# Troubleshooting

### `python` is not recognised, or a module is missing
Install Python again with **Add python.exe to PATH** ticked, then run `pip install -r requirements.txt` in the app's folder.

### "Sign in with Google" is greyed out
Choose your `credentials.json` first, with the button above it. No file yet? Follow [SETUP_GOOGLE.md](SETUP_GOOGLE.md).

### "That is not a Desktop app credentials file" / `invalid_client`
In Step 6 of the setup you must choose **Desktop app**, not "Web application". Create a new Desktop client, download it, then choose it with **Change file…** on the sign-in screen or **Settings → Change credentials file…**

### "Google hasn't verified this app"
Normal, because it's your own private app. Click **Advanced → Go to Invoice Downloader (unsafe)**.

### "Access blocked … has not completed the Google verification process" / "Google refused the sign-in"
Your project is probably still in **Testing**. Do [Step 4 of the setup](SETUP_GOOGLE.md#step-4-publish-the-app-only-if-you-chose-external). With an **Internal** project, sign in with an account from your own company.

### "Allow the app to read your email: tick that box"
On Google's permission page, tick the box for reading your email before you continue.

### "Google ended this sign-in"
Just click **Sign in with Google** again. This happens if you removed the app's access, changed your Google password, or did not use the app for six months.

If it happens every week, your project is still in **Testing**: do [Step 4 of the setup](SETUP_GOOGLE.md#step-4-publish-the-app-only-if-you-chose-external), then sign in once more.

### "The Gmail API is turned off in your Google project"
Do [Step 2 of the setup](SETUP_GOOGLE.md#step-2-turn-on-the-gmail-api), wait a minute and try again.

### "The sign-in was not finished in time"
The app waits five minutes for the browser. Click **Sign in with Google** again.

### The browser says "This site can't be reached" after I click Continue
Click **Open the sign-in page again** in the app. If it keeps happening, a firewall may be blocking `127.0.0.1`. Ask IT to allow it.

### "Cannot reach Google"
Check your internet connection. On a company network, a proxy may be blocking `googleapis.com`.

### "The secure connection to Google could not be verified"
An antivirus or a company proxy is intercepting the connection. Ask IT.

### "Windows would not let the app use this file"
`downloaded.csv` is probably open in Excel. Close it and download again.

### Found 0 emails
See ["Found nothing?" in RULES.md](RULES.md#found-nothing).

### An email shows up but a file isn't saved
That file type isn't ticked in the **Files** row. Tick it, or type it in the **Other** box.

### I want to download something again
Rows already downloaded are grey and unticked. Click a row to tick it again. The new copy is saved with `_2` at the end of its name.

### Start completely fresh
Choose **Settings → Sign out** in the app, close it, then delete the folder `%APPDATA%\InvoiceDownloader` (paste that into the File Explorer address bar). Your downloaded files are not affected. The App Password version uses the same folder for its settings.
