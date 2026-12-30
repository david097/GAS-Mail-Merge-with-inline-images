# GAS Mail Merge with inline images

**English** | [한국어](README.ko.md)

Send personalised emails to everyone in a Google Sheet, using a Gmail draft as the template — with inline images, attachments, emoji and "Send mail as" aliases. Built with Google Apps Script, no add-on install required.

## Features

- **Gmail draft as template** — write the email in Gmail and use `{{Column Name}}` merge fields in the subject and body.
- **Inline images & attachments** are kept exactly as in the draft.
- **Emoji-safe** — subject, body and sender name are sent as proper UTF-8 MIME via the Gmail API, so 🎄🎁 don't turn into `��`.
- **Send from an alias** configured in Gmail ("Send mail as"), with Reply-To set to the same address.
- **Preview and test email** — see the merged email in a dialog, or send one to yourself, before sending to everyone.
- **Pre-send checks** — warns about merge fields missing from the sheet and duplicate addresses before you send.
- **Resumable** — sent rows are marked `EMAIL_SENT`; failures are recorded per row and don't stop the run. Long lists stop safely before the 6-minute limit and continue on the next run.
- **Scheduled sending** — pick a date and time; you get a confirmation email, it runs on Google's servers, and a summary is emailed afterwards.
- **Personalised slide image** (optional) — render the first slide of a Google Slides file per recipient and embed it with `{{SlideImage}}`.
- **Multilingual UI** — English and Korean, auto-detected from the Google account language and switchable in the sidebar.

## Installation

### Option A — copy the sample spreadsheet

1. Open the [sample spreadsheet](https://docs.google.com/spreadsheets/d/1Q1C58AiZP-FGIE9f8R8t_D256GgbxL9b04Lhss0Bo_M/copy) and click **Make a copy**.
2. Open your copy and reload it. A **▼Mail Merge▼** menu appears.
3. The first time you run it, Google asks for authorisation. If you see "Google hasn't verified this app", click **Advanced → Go to (project name)**. The script runs only in your account.

### Option B — install manually

1. Create a Google Sheet and open **Extensions → Apps Script**.
2. Add the files from this repository (keep the same names):

   | File | Type |
   |---|---|
   | `Code.gs`, `i18n.gs`, `Lang_en.gs`, `Lang_ko.gs` | Script |
   | `MailMerge.html`, `Manage.html`, `Manual_en.html`, `Manual_ko.html` | HTML |

3. **Project Settings → Show "appsscript.json" manifest file in editor**, then replace its content with [`appsscript.json`](appsscript.json). This enables the **Gmail API** and **Google Slides API** advanced services.
   (Alternatively add them under **Services (+)**.)
4. Reload the spreadsheet.

### Time zone

Check **File → Settings → Time zone** in your spreadsheet. It is used for the draft dates in the sidebar, the `Mail Merge Sent At` column and the time in the scheduled-send email. (Scheduled sends themselves always run at the time you picked, in your computer's time zone.)

## Usage

1. **Create a draft in Gmail.** Use the sheet's column headers as merge fields:

   ```
   Subject: 🎄 {{Name}}, you're invited to our year-end party
   Body:    Hi {{Name}} from {{Company}}, ...
   ```

   Matching ignores case, spaces and symbols: `{{Email Address}}` = `{{emailaddress}}`.

2. **List recipients in a sheet.** Row 1 is the header. The email column must be named `Email` or `Email Address` (`이메일` also works).

   | Company | Name | Email | Mail Merge Status | Mail Merge Sent At |
   |---|---|---|---|---|
   | Acme | Jane | jane@example.com | | |

3. **▼Mail Merge▼ → Open Mail Merge**, choose the draft, sheet and From address.
4. Check the line under the sheet (recipient count and warnings), click **Preview**, then choose **Send a test email** and check it in your inbox.
5. Choose **Run mail merge** → **RUN**. The button shows how many people will receive it; click again to send.

### Results

| Status | Meaning |
|---|---|
| `EMAIL_SENT` | Sent. This row is skipped next time. (Case-insensitive: `Email_Sent` also counts.) |
| `ERROR: …` | Failed, with the reason. Fix it and click RUN again. |

**Resending:** to send again to *everyone*, tick **Also resend to people already sent to** before RUN (statuses are reset when sending starts; the box unticks itself afterwards). To resend to *a few people*, select their rows and use **▼Mail Merge▼ → Clear send status of selected rows**.

The **`Mail Merge Sent At`** column (created next to the status column) records the time of the last successful send. Test emails don't change the sheet.

### Scheduled sending

1. Choose **Schedule mail merge**, pick the date and time, click **SCHEDULE**, then click again to confirm.
2. You can close the spreadsheet. The send runs on Google's servers and may start a few minutes after the chosen time.
3. A **confirmation email** with the details arrives. Scheduled sends are also listed at the bottom of the sidebar, where you can **Cancel** them.
4. When it finishes, a summary (sent / skipped / failed) is emailed to you. Long lists continue automatically in follow-up runs.

Notes: the draft and the recipient sheet are read **at send time** — edits made before then are included, and a deleted draft makes the send fail (you'll get an email). Up to 10 scheduled sends, at most 60 days ahead. The first time you schedule, Google asks for one extra permission (to manage triggers).

### Slide image (optional)

1. In a Google Slides file, design the **first slide** with fields such as `{{Name}}`.
2. Put `{{SlideImage}}` in the email body.
3. Tick **Insert slide image** in the sidebar and pick the presentation.

## Troubleshooting

| Problem | Solution |
|---|---|
| `Gmail API service is not added` | Add **Gmail API** under Services (+), or use the provided `appsscript.json`. |
| `… API has not been used in project … or it is disabled` | Your script is linked to a standard Google Cloud project. Open the link in the message and click **Enable** (for Gmail API and, if used, Google Slides API). |
| `Email column not found` | Name the email column's header `Email`. |
| A field is blank in the sent email | The result dialog lists merge fields not found in the sheet — check the spelling against the header row. |
| Daily limit | Gmail's own sending limits apply (about 2,000/day for Google Workspace accounts, lower for personal Gmail accounts). |
| Large attachments fail | Gmail API requests have a size limit; share large files as Drive links instead. |

## Adding a language

1. Copy `Lang_en.gs` to `Lang_<code>.gs` (e.g. `Lang_ja.gs`) and change `LANGS.en` to `LANGS.ja`.
2. Translate the values. Keep `{placeholders}` and `{{merge fields}}` unchanged. Missing keys fall back to English.
3. Copy `Manual_en.html` to `Manual_<code>.html` and translate it.

The language is chosen automatically from the user's Google account language when it is supported, otherwise English.

## Project structure

```
Code.gs           Main logic: sheet reading, merge fields, MIME building, sending
i18n.gs           Translation helper t(), language detection and selection
Lang_en.gs        English strings (default / fallback)
Lang_ko.gs        Korean strings
MailMerge.html    Sidebar UI (HtmlService template)
Manage.html       Change/cancel page for a scheduled send (optional web app)
Manual_en.html    In-app manual (English)
Manual_ko.html    In-app manual (Korean)
appsscript.json   Manifest: V8 runtime, Gmail & Slides advanced services, web app access "Only myself"
```

## Advanced: change or cancel from the confirmation email (optional)

By default you change or cancel a scheduled send in the sidebar. If you deploy the script as a **web app**, the confirmation email also gets a **Change or cancel** button that opens a small page where you can move the send time or cancel it.

1. In the Apps Script editor: **Deploy → New deployment** → type **Web app**.
2. **Execute as: Me**, **Who has access: Only myself** (these are also the defaults in `appsscript.json`). Click **Deploy**.
3. Copy the **Web app URL** shown in **Deploy → Manage deployments** (it ends with `/exec`), then in the spreadsheet choose **▼Mail Merge▼ → Set web app URL (email buttons)** and paste it.
4. Schedule a send again — the next confirmation email contains the button.

Please note:

- ⚠️ **Keep access on "Only myself".** The page runs with your permissions; "Anyone" would let anyone holding a link change your schedule.
- The URL must be pasted by hand: Apps Script's own `getUrl()` can return a wrong address for spreadsheet-bound scripts.
- Opening the link changes nothing by itself — you must press a button (cancel needs two clicks), so mail scanners that pre-open links can't cancel a send. Each link carries a random token and stops working once the send is done or cancelled.
- After updating the code, update the deployment: **Deploy → Manage deployments → Edit → Version: New version**. Creating a *new* deployment changes the URL, and links in older emails stop working.
- If you're signed in to several Google accounts in one browser, the page may say "Sorry, unable to open the file". Open it in a browser profile or private window signed in to the account that owns the sheet.
- Without a web app deployment everything else works the same; the email simply has an **Open the spreadsheet** link instead.

## Changelog

See [CHANGELOG.md](CHANGELOG.md).

## Author

© David Sung (2019–2026)
