# Vee Tattoo request form

Your own bilingual (PT-PT / EN) tattoo request form. Answers go only to your Google account:
a row in a Google Sheet, a Drive folder per request (uploads + a PDF of the answers), and an email to you
with everything attached. Reply to that email and it goes straight to the client.

Files:
- `index.html` — the form page (questions, logic, translations, brand styling)
- `logo.svg` — the VEE_/TATTOO lockup
- `apps-script/Code.gs` — the backend that runs inside your Google account

## Setup, once (about 10 minutes)

### 1. The Google side
1. Go to https://sheets.new and name the sheet "Vee TTT — leads".
2. In the menu: **Extensions → Apps Script**.
3. Delete what's there, paste everything from `apps-script/Code.gs`, and click **Save**.
4. In the function dropdown at the top pick **setupAndTest** and click **Run**.
   Google asks for permission (Sheets, Drive, Gmail): click through and allow.
   You should get a test email, a TEST row in the "Pedidos" tab and a "Stats" tab. Delete the TEST row.
5. Click **Deploy → New deployment**, gear icon → **Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone**
   Click **Deploy** and copy the **Web app URL**.
6. Send that URL to Claude (or paste it into `index.html`, at `endpoint: ""`).

"Anyone" only means anyone can *send* a request to it. Nobody can read the sheet except you.

### 2. Putting the page online
Claude publishes the folder on GitHub Pages (free) and points book.veemateus.tattoo at it.
You'll only need to change one DNS record where your domain is registered; Claude will give you the exact value.

## Stats
The "Stats" tab updates on its own: requests, Lisbon/Oslo, travellers, deposits paid and conversion month by month,
plus all-time counts by source, post, budget, type, stage and language.
Drop-off (right side): how many visits reached each step in the last 30 days and where people quit,
open→sent rate, median minutes to fill, phone share, visits from Instagram, reply speed and deposits by source.
Step counts are anonymous (the "Events" tab holds no answers, names or emails). Deposit numbers count once the
"Deposit paid on" column is filled in. If the tab ever breaks, run **setupStats** from Apps Script to rebuild it.

## Changing things later
Ask Claude. Questions, wording and logic all live in `index.html` (the `T` copy block and the `STEPS` list).
Budget anchor line: set `priceFrom` and `priceDay` in `CONFIG` once you've confirmed the figures (it stays hidden until then).

Track a post: link to the form with `?from=` and a name, e.g. `book.veemateus.tattoo/?from=reel-collage-dec`.
It lands in the "Which post / who" column.

If you edit `Code.gs` later, use **Deploy → Manage deployments → Edit → New version** so the URL stays the same.

## Privacy and accessibility (15 Dec 2026)
- Fonts are served from `fonts/` (no calls to Google Fonts, so visitors' IP addresses don't go to Google).
- The last step has two required boxes: consent to the privacy policy (incl. body photos) and 18+. What was ticked goes to the "Consent" column.
- `privacidade.html` is the privacy policy for the form and the Instagram automation. Keep it true: if a new service starts handling leads, add it there.
- `Code.gs` limits requests to 15 an hour and step events to 1500 an hour, and `cleanUpOldEvents` deletes anonymous step events after 90 days.
  After pasting a new `Code.gs`, run **installCleanUp** once from the editor, then deploy a **New version** (see above).
