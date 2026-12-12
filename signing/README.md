# Signature confirmation (magic link)

The site stays a static GitHub Pages site. The signing flow:

1. "Sign the letter" opens the Tally form as a pop-up on the letter page (Tally's free embed widget).
   After submitting, the pop-up closes and a thank-you message is shown on the page.
2. Tally's Google Sheets integration writes the submission to a Google Sheet.
3. `Code.gs` (Apps Script bound to that sheet) checks for new rows every minute and emails each signer
   a confirmation link: `https://swiss-academia-on-ai-risks.github.io/?confirm=<Submission ID>&t=<token>#<lang>`.
4. Opening the link lands on the letter page, which calls the Apps Script web app. The script checks the
   token and fills in "Confirmed at" in the sheet. The page shows "your signature is confirmed".

Signing again with the same email address replaces the earlier submission: the older row gets the newer
Submission ID in "Replaced by", its link stops working, and only the newest submission is emailed. A signature
counts when **"Confirmed at" is filled and "Replaced by" is empty**.

Confirmation runs through page JavaScript and not a plain GET to the script, so email security scanners
(e.g. Microsoft Safe Links) that only fetch links do not confirm signatures by accident.

## Setup (once)

1. **Tally → Integrations → Google Sheets**: connect the form to a new sheet.
2. **Tally form → add a hidden field** named `lang` (the page passes `en`/`de`/`fr`/`it`; the email is sent in that language).
3. **Tally → Settings → Email notifications → Respondent**: turn off the "reply to confirm" email (if it is enabled),
   and change the form intro text from "reply to confirm" to "click the link in the email".
   While editing the intro, also check the link to the letter: it currently points to swiss-faculty-on-ai-risks.github.io.
4. Open the sheet → **Extensions → Apps Script**, paste `Code.gs`, set `REPLY_TO` if you want, save.
5. In the editor run `setup` once (grant the permissions). It adds the columns "Confirmation email sent" and "Confirmed at"
   and a 1-minute trigger.
6. **Deploy → New deployment → Web app**: Execute as *Me*, Who has access *Anyone*. Copy the `…/exec` URL.
7. Put that URL into `CONFIRM_ENDPOINT` in `index.html` and push.

Test with your own address: submit the form, wait ≤1 min for the email, click the link, check the sheet.

## Limits

- MailApp sends at most **100 emails/day** from a normal Gmail account (1,500 with Google Workspace).
  Rows that do not fit within the quota are sent the next day automatically.
- Emails come from the Google account that runs the script.
- Submissions that already exist when you run `setup` will also get an email on the next run. To skip them,
  fill in their "Confirmation email sent" cell by hand before running `setup`.
