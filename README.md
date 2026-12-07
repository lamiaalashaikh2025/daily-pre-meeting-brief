# Daily Pre-Meeting Brief & Follow-Up Reminder

Walk into every customer meeting **100% prepared** — without spending your morning digging through Gmail, Calendar, and Google Drive.

## The Story

Customer-facing teams routinely have packed calendars — often **4 to 5 lengthy customer meetings in a single day**. Switching context between accounts every 45 minutes makes it easy to miss a recent email reply, forget an open action item, or scramble for the right slide deck or sizing spreadsheet five minutes before a call starts.

**Daily Pre-Meeting Brief** solves this with a lightweight, zero-server **Google Apps Script** that runs every morning before your day starts. For every meeting on your calendar, it automatically pulls together:

- **Account & Attendees:** Who you are meeting and when.
- **Latest Touchpoints:** Recent Gmail threads with the customer (with direct links).
- **Open / Pending Actions:** Unanswered external threads and follow-up reminders (enhanced with optional **Gemini AI** summarization).
- **Related Engagement Assets:** Recent **Google Slides, Sheets, and Docs** tied to that account.

All delivered as a clean, scannable brief to your **Gmail inbox** (and optionally a **Google Chat** space).

---

## How It Works

```text
  Google Calendar (Today's Meetings)
           │
           ├──► Gmail (Latest threads with attendees / account domain)
           ├──► Google Drive (Recent Slides, Sheets & Docs for the account)
           └──► Optional: Gemini API (Executive prep overview & pending actions)
           │
           ▼
  Morning Brief delivered via Gmail (HTML) and/or Google Chat Webhook
```

---

## 5-Minute Setup (No Servers Required)

1. Open [Google Apps Script](https://script.google.com/) and click **New project**.
2. Name the project `Daily Pre-Meeting Brief`.
3. Copy the contents of [`src/Code.gs`](src/Code.gs) into the default `Code.gs` file.
4. *(Optional)* In **Project Settings** (gear icon), enable **Show "appsscript.json" manifest file in editor**, and replace its contents with [`src/appsscript.json`](src/appsscript.json).
5. Update `INTERNAL_DOMAINS` at the top of `Code.gs` with your organization's domain (e.g., `['mycompany.com']`).
6. Run `sendDailyMeetingBrief` once from the toolbar and grant the requested Google Workspace permissions.
7. Run `setupDailyTrigger` once to schedule your automatic morning brief (default: **7:00 AM** daily).

### Optional Enhancements (Script Properties)

In Apps Script, go to **Project Settings → Script Properties** and add either (or both):

| Property Name | Purpose | Required? |
| :--- | :--- | :--- |
| `GEMINI_API_KEY` | Enables AI-generated prep summaries and action item extraction using Gemini (`gemini-2.5-flash`). Without it, the script uses a built-in rule-based fallback. | Optional |
| `CHAT_WEBHOOK_URL` | Also posts a compact summary of your daily brief to a Google Chat space webhook. | Optional |

---

## Configuration Reference

Edit the `CONFIG` object at the top of [`src/Code.gs`](src/Code.gs):

| Option | Default | Description |
| :--- | :--- | :--- |
| `INTERNAL_DOMAINS` | `['yourcompany.com']` | Domains treated as internal so external customer calls are automatically identified. |
| `INCLUDE_INTERNAL_MEETINGS` | `false` | Set to `true` to also generate briefs for internal-only meetings. |
| `LOOKBACK_DAYS` | `21` | Number of days to search back in Gmail (Drive searches `3x` this window). |
| `MAX_EMAILS_PER_MEETING` | `3` | Maximum recent email threads displayed per meeting card. |
| `MAX_FILES_PER_MEETING` | `5` | Maximum Drive files (Slides/Sheets/Docs) displayed per meeting card. |
| `DAILY_BRIEF_HOUR` | `7` | Hour of the day (0–23) for the automated trigger. |
| `SEND_EMAIL` | `true` | Sends the formatted HTML brief to your Gmail inbox. |

---

## Sample Output

See [`docs/SAMPLE_BRIEF.md`](docs/SAMPLE_BRIEF.md) for an example of what a morning brief looks like for customer-facing teams with back-to-back customer meetings.

---

## Privacy & Security

- Runs **entirely inside your own Google account** via Google Apps Script — no third-party servers or databases.
- Secrets (`GEMINI_API_KEY`, `CHAT_WEBHOOK_URL`) are stored in Apps Script **Script Properties**, never hardcoded in source control.
- Uses read-only scopes for Calendar, Gmail, and Drive (plus `gmail.send` to email yourself the brief).

---

## License

MIT License — see [`LICENSE`](LICENSE).
