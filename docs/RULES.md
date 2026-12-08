# Choosing which emails to download

The filters are at the top of the main screen. They are saved automatically when you click Search or close the app.

## The filters

| Setting | What it means | Example |
|---|---|---|
| **Subject** | The email subject has one of these words. Separate with commas. Upper/lower case doesn't matter. | `invoice, hóa đơn, receipt` |
| **Sender** | The email comes from one of these. Separate with commas. Use a full address, or `@company.com` for anyone at that company. | `billing@abc.com, @vnpt-invoice.com.vn` |
| **or / and** | How the two boxes above work together (see below). | or |
| **Files** | Which attachments to save. Emails without these files are not shown. | PDF, XML |
| **Other** | Any file type without its own box, separated by commas. | `txt, json` |

To change where files go, use **Settings → Save folder…**.

## "or" vs "and"

Say the subject words are `invoice` and the senders are `@abc.com`:

| Email | or | and |
|---|---|---|
| From abc.com, subject "Invoice #12" | ✅ | ✅ |
| From abc.com, subject "Monthly statement" | ✅ | ❌ |
| From xyz.com, subject "Invoice #99" | ✅ | ❌ |
| From xyz.com, subject "Hello" | ❌ | ❌ |

- **or** finds more emails. Good to start with.
- **and** is stricter. Use it if you get too many unrelated emails.
- If you leave one box **empty**, only the other box is used.
- If you leave **both empty**, every email with a matching attachment in the date range is shown.

## File type groups

| Box | Saves |
|---|---|
| PDF | `.pdf` |
| XML | `.xml` (Vietnamese hóa đơn điện tử, EU e-invoices) |
| Excel | `.xlsx .xls .xlsm .csv .ods` |
| Word | `.docx .doc .odt .rtf` |
| PowerPoint | `.pptx .ppt .odp` |
| ZIP/RAR | `.zip .rar .7z` |
| Images | `.jpg .jpeg .png .heic .tif .tiff` (photos/scans of receipts) |

Logos embedded in email signatures are skipped automatically, even when Images is ticked.

## Recipes

**"My supplier always sends from billing@abc.com"**
→ Sender: `billing@abc.com`. Leave Subject empty.

**"Vietnamese e-invoices (hóa đơn điện tử) with PDF + XML"**
→ Subject: `hóa đơn` and `hoá đơn` (both spellings are used) and `invoice`. Tick **PDF** and **XML**.

**"Accounting sends statements in Excel"**
→ Subject: `statement` or `sao kê`. Tick **Excel**.

**"Only invoices from 3 vendors, nothing else"**
→ Subject: `invoice`. Sender: the 3 vendors. Choose **and**.

**"I get scanned receipts as photos"**
→ Tick **Images**.

## Found nothing?

1. Widen the date range (try **Last month**).
2. Switch **and** to **or**.
3. Check the sender spelling. Copy it straight from the email.
4. Make sure the right **file types** are ticked.
5. Try with Subject and Sender empty to see *all* attachments, then narrow it down.
6. Check you are signed in to the right Gmail account (shown at the top right).
