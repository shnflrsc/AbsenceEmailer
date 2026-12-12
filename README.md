# AbsenceEmailer

**Automated absence follow-ups from Google Sheets using Google Apps Script.**

Reads an attendance matrix, identifies recent absences that have not yet prompted a notification, and sends personalized email messages. A persistent notification log avoids contacting the same learner about the same absence date repeatedly.

## Tech stack

JavaScript · Google Apps Script · SpreadsheetApp · MailApp · PropertiesService · LockService · ScriptApp

## Workflow

1. Reads a configurable Google Sheet with one row per learner and date columns for sessions.
2. Interprets session-date headers, ignores future dates and dates outside a configurable lookback window, and optionally skips selected weekdays.
3. Recognizes configured absence markers (for example `A`, `ABS`, `ABSENT`) without case sensitivity.
4. Uses an automatically created, hidden `Notified` tab to identify previously contacted email/date pairs.
5. Combines multiple fresh absence dates for a learner into one personalized message per row.
6. Sends a customizable message with optional CC, reply-to address, and HTML signature.
7. Records successfully notified dates to avoid duplicate follow-ups.

A script lock prevents overlapping runs. Email failures are logged but not marked notified, allowing another run to retry them.

## Expected sheet structure

| Name | Email | Oct 12, 2026 | Oct 13, 2026 | Oct 14, 2026 |
| --- | --- | --- | --- | --- |
| Alex Rivera | alex@example.com | PRESENT | ABSENT | PRESENT |
| Sam Cruz | sam@example.com | A | PRESENT | ABSENT |

Positions of names, email addresses, and date columns can be configured. Date headers support real spreadsheet dates and several text formats, including `Oct 14`, `14 Oct`, `10/14/2026`, and `2026-10-14`. For text dates without a year, the code chooses a nearby year relative to the current date. Date filtering uses the spreadsheet's timezone.

## Configuration

Add [`code.gs`](code.gs) to a Google Apps Script project attached to an attendance spreadsheet. Run `setupConfig()` once; it creates any missing entries under **Project Settings → Script Properties** without overwriting existing values.

| Property | Default | Description |
| --- | --- | --- |
| `SPREADSHEET_ID` | blank | Use active bound spreadsheet, or specify a spreadsheet ID. |
| `SHEET_NAME` | `Attendance` | Attendance worksheet. |
| `NOTIFIED_SHEET_NAME` | `Notified` | Automatically created hidden notification log. |
| `HEADER_ROW` | `1` | Row of date headers. |
| `FIRST_DATA_ROW` | `2` | First learner row. |
| `NAME_COL` | `1` | Name column (1-based). |
| `EMAIL_COL` | `2` | Email column (1-based). |
| `FIRST_DATE_COL` | `3` | First date column (1-based). |
| `ABSENT_VALUES` | `A, ABS, ABSENT` | Comma-separated absence markers. |
| `SKIP_WEEKDAYS` | `FRI` | Comma-separated skipped days, e.g. `FRI`; blank for none. |
| `LOOKBACK_DAYS` | `7` | Eligible attendance-history window. |
| `DATE_FORMAT` | `EEE, MMM d` | Date formatting in email text. |
| `TRIGGER_HOUR` | `8` | Daily schedule hour, 0–23. |
| `DRY_RUN` | `true` | Preview without sending or recording notifications. |
| `MAX_EMAILS_PER_RUN` | `50` | Per-execution successful send limit, subject to Google quota. |
| `SENDER_NAME` | `Scholars Program` | Display sender name. |
| `REPLY_TO` | blank | Optional reply-to address. |
| `CC` | blank | Optional CC address(es). |
| `SIGNATURE` | configured default | Email signature text or HTML. |
| `SUBJECT` | `We missed you: attendance on {{dates}}` | Email subject template. |
| `BODY` | configured default | Email message template. |

Template variables: `{{name}}`, `{{firstName}}`, `{{dates}}`, and `{{signature}}`. For multiline Script Properties, type the literal sequence `\n` at intended line breaks. Revise the default message before communicating with real learners.

## Setup and usage

1. Prepare a Google Sheet with learner names, valid email addresses, and session dates as column headers.
2. Open **Extensions → Apps Script** and paste in `code.gs`. The included [`appsscript.json`](appsscript.json) uses the V8 runtime and `Asia/Manila` timezone.
3. Run `setupConfig()` and review the generated Script Properties, especially columns, sheet name, skipped weekdays, and message copy.
4. Leave `DRY_RUN=true`; run `diagnose()` to inspect how dates, rows, and absences are interpreted. This does not send emails.
5. Run `testDryRun()` to preview proposed recipients and message contents in execution logs.
6. Once satisfied, set `DRY_RUN=false` and manually run `checkAbsences()` with a controlled test dataset. **This sends real email.**
7. Run `installTrigger()` to install a recurring daily schedule; use `removeTriggers()` to remove it.

When used as a bound spreadsheet script, the **Absence Emailer** menu also offers a preview, manual run, and trigger controls. The script will request appropriate Google permissions. Google time-based triggers operate within a scheduling window, not at an exact minute.

## Reliability and limitations

- **Deduplication:** Tracks notifications by lowercased learner email plus session date in a hidden worksheet.
- **Batching:** Multiple previously unnotified absences in the same learner row are included in one email.
- **Concurrency:** Uses `LockService` to skip overlapping executions.
- **Safe previews:** `testDryRun()` always previews; `DRY_RUN=true` prevents sending and ledger writes. A preview may still create an empty `Notified` tab.
- **Quota-aware:** Respects both `MAX_EMAILS_PER_RUN` and `MailApp.getRemainingDailyQuota()`.
- **Retry:** Unsent notifications remain eligible for future runs while within the lookback window.
- **Ledger-write failure:** An email can be sent before the notification record is written. If writing fails, the script logs dates for manual reconciliation, because a later run could resend.
- **Privacy:** Attendance data and email addresses are personal information. Restrict access to sheets and logs, and only notify recipients when appropriately authorized.

## Background

Created during a **Technical Community Officer internship at Edukasyon.ph** to streamline attendance follow-up in a training program. The code demonstrates spreadsheet processing, email templating, scheduled automation, duplicate prevention, concurrency handling, and operational diagnostics.

## License

See [LICENSE](LICENSE).
