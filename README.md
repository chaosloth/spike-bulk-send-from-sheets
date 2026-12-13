# Bulk SMS via Twilio: CSV (Node.js) or Google Sheets (Apps Script)

High-volume take on [Send SMS from Google Sheets with Twilio](https://www.twilio.com/en-us/blog/send-sms-google-sheets-twilio). There are two senders. Both use the same file layout, the same row statuses and the same retry rules:

| | `send-sms.js` (Node.js) | `apps-script/Code.gs` (Apps Script) |
|---|---|---|
| Recipients | Local CSV file | The Google Sheet itself |
| Needs | Node 22+, no npm packages, no Google credentials | Only a Google account; nothing to install |
| Volume | Hundreds of thousands per run, no daily cap | Capped by Google's UrlFetch quota: **~20k/day** (consumer Gmail) or **~100k/day** (Google Workspace) |
| Speed | Up to thousands of requests/s (adaptive) | Parallel batches of 50 per `fetchAll`; real rate depends on Twilio latency and sheet writes |
| Long runs | Runs until done | Pauses before the 6-min execution limit and continues automatically via triggers |

**Use the Node script for 500k-scale sends.** Use the Apps Script version when the list fits within the daily quota and you can't or don't want to run Node.

## CSV template

[`recipients-template.csv`](recipients-template.csv) works for both senders:

```csv
phone,name,order_id,message,status,message_sid,attempts,last_error,updated_at
0491 570 006,Sam,100001,"Hi Sam, your order 100001 is ready for pickup. Reply STOP to opt out.",,,,,
0491 570 157,Jordan,100003,,,,,,
```

- `phone` is required. E.164 (`+61491570006`) works, and so do local numbers (`0491 570 006`) when `DEFAULT_COUNTRY_CODE` is set. Also accepted as the header: `phone_number`, `mobile`, `to`.
- `message` is optional. If a row's message is blank, `MESSAGE_TEMPLATE` is used instead. `{{header}}` placeholders are filled in from that row, e.g. `Hi {{name}}, your order {{order_id}} is ready.`
- Add any other columns you want to use in the template.
- The last five columns are managed by the scripts and should start out empty. If they're missing, they get appended to the header row.
- The template's phone numbers come from ACMA's range reserved for fiction, so they never reach a real person.

> **Leading zeros:** Excel and Sheets turn `0491570006` into the number `491570006`, which would then be sent to the wrong country. Keep the phone column as **text**. That means numbers with spaces as in the template, E.164 with `+`, or a column formatted as *Plain text*. The Apps Script version rejects numeric phone cells that look like this. The Node script can't detect it, so check your CSV with `--dry-run`. Also close the CSV in Excel before running the Node script, because Excel locks the file.

## Option 1: Node.js script with a CSV file

1. Install Node 22+. There's nothing to `npm install`.
2. Copy the template and fill it in: `cp recipients-template.csv recipients.csv`
3. Run `cp .env.example .env` and fill in the Twilio settings.

```bash
npm run dry-run                       # validates everything and shows sample messages
node send-sms.js --limit 20           # small live test
node send-sms.js                      # full send
node send-sms.js --file other.csv     # a different CSV (default: CSV_FILE or ./recipients.csv)
```

Statuses are written back into the CSV every 10s (`FLUSH_INTERVAL_MS`) and once more at the end. The file is rewritten atomically (temp file and rename), so it's never left half-written. Open it in Excel or Sheets afterwards to see each row's result.

To stop cleanly, press Ctrl-C. In-flight requests finish and their statuses are saved. Then re-run to resume.

`*.csv` files other than the template are git-ignored, because they contain customer phone numbers.

## Option 2: Apps Script inside Google Sheets (no Node.js)

1. Create a Google Sheet and import the template with **File → Import → Upload → `recipients-template.csv`** (choose *Replace current sheet*). **Untick "Convert text to numbers, dates, and formulas"** so phone numbers keep their leading 0. Then replace the sample rows with your own.
2. Open **Extensions → Apps Script**. Replace the contents of `Code.gs` with [`apps-script/Code.gs`](apps-script/Code.gs) and save.
   - Optional: under Project Settings, tick *Show "appsscript.json"* and paste [`apps-script/appsscript.json`](apps-script/appsscript.json) to pin the OAuth scopes. Alternatively, push both files with [clasp](https://github.com/google/clasp).
3. In **Project Settings → Script Properties**, add:

   | Property | Required | Example / default |
   |---|---|---|
   | `TWILIO_ACCOUNT_SID` | yes | `ACxxxxxxxx…` |
   | `TWILIO_API_KEY_SID` + `TWILIO_API_KEY_SECRET` | yes, or `TWILIO_AUTH_TOKEN` | `SKxxxxxxxx…` |
   | `TWILIO_MESSAGING_SERVICE_SID` | yes, or `TWILIO_FROM` | `MGxxxxxxxx…` |
   | `DEFAULT_COUNTRY_CODE` | recommended | `61` |
   | `MESSAGE_TEMPLATE` | if any row's message is blank | `Hi {{name}}, your order {{order_id}} is ready. Reply STOP to opt out.` |
   | `SHEET_NAME` | no | first tab |
   | `BATCH_SIZE` | no | `50` parallel requests per batch (max 500) |
   | `MAX_MPS` | no | `0` (no pacing beyond the batch size) |
   | `MAX_ATTEMPTS` | no | `10` per message, for 429/503/queue-full |
   | `MAX_RUNTIME_SECONDS` | no | `240`. Pause and hand off to a trigger after this long |
   | `CONTINUE_AFTER_SECONDS` | no | `60`. Delay before the next execution |
   | `QUOTA_RESUME_HOURS` | no | `24`. When the daily UrlFetch quota runs out |
   | `VALIDITY_PERIOD_SECONDS`, `STATUS_CALLBACK_URL`, `TWILIO_API_BASE` | no | same as the Node script |

   Script Properties keep the credentials out of the code. Anyone with edit access to the script can still read them, so share the sheet's script project carefully.
4. Reload the sheet. A **Bulk SMS** menu appears. Run **Validate (dry run)** first, and approve the authorization prompt.
5. Run **Bulk SMS → Start sending**.

How it runs:

- Each execution sends parallel batches with `UrlFetchApp.fetchAll` and writes the batch's statuses to the sheet as soon as the batch finishes. After about 4 minutes it schedules a `continueSending` trigger and exits. The next execution picks up from the remaining rows, and this repeats until every row is done. You can close the sheet while it runs.
- **Stop sending** stops after the current batch. **Show status** shows the summary of the last execution. Execution logs are under **Apps Script → Executions**.
- Before a batch is sent its rows are marked `SENDING`. If an execution is killed mid-batch, the next run turns those rows into `UNCERTAIN` instead of resending them.
- If a 429 comes back, the batch size halves and the script backs off. It grows back after three clean batches.
- When the daily UrlFetch quota is used up, the batch that hit the limit is marked `UNCERTAIN`, because Google doesn't say which requests went out. The run then resumes automatically after `QUOTA_RESUME_HOURS`. Triggers also count against a daily runtime quota: 90 min/day on consumer accounts, 6 h/day on Workspace.

## Row statuses (both scripts)

| Status | Meaning | Re-run behaviour |
|---|---|---|
| *(blank)* / `PENDING` | Not sent yet | Sent |
| `SENT` | Twilio accepted it. `message_sid` is set | Never resent |
| `RETRY` | Still throttled after `MAX_ATTEMPTS`, or the run was stopped | Sent automatically |
| `FAILED` | Permanent error (invalid number, opted out with 21610, …) | Only with `--retry-failed` / *Start sending (include FAILED rows)* |
| `UNCERTAIN` | Timeout or 5xx, so Twilio may have sent it | Only with `--retry-uncertain` / *Start sending (include UNCERTAIN rows)*, after checking the Twilio logs |
| `SENDING` | Apps Script only: request in flight | Becomes `UNCERTAIN` if the execution died |

To fully resend a row, clear its `status` cell.

## How retries work

- **429, 503 and 21611 (sender queue full):** Twilio rejected the request, so a retry can't create a duplicate. The scripts wait for `Retry-After`, or use exponential backoff with jitter. They also cut the send rate: the Node script cuts the request rate by 30%, and Apps Script halves the batch size. The rate then recovers gradually, so it settles at the fastest rate your account accepts.
- **Timeouts and 500/502/504:** these are **not** retried automatically, because the message may already exist. Each row is marked `UNCERTAIN`.
- **401/403 and account-wide errors** (bad From or Messaging Service, trial account): the run stops immediately so it doesn't burn through the list marking every row FAILED. It also stops after 50 consecutive failures.
- **Crash safety (Node):** every attempt and result is appended to `journal/*.jsonl` before it's written to the CSV. On the next run the journal is replayed first. A request that was in flight when the process died is marked `UNCERTAIN` and not resent.

## Throughput

Two separate limits apply:

1. **API request rate.** This is what causes 429s, and it's what these scripts manage.
2. **Sender throughput (MPS).** Twilio queues accepted messages and drains them at your senders' MPS. Each sender queues up to about 4 hours of messages before returning 21611.

For 500k in a short window, use a **Messaging Service** whose senders have enough combined MPS. At 100 MPS, 500k messages take about 83 minutes to deliver. A single long code (about 1 MPS) is nowhere near enough. Ask your Twilio account team to confirm your account's API concurrency and sender MPS, and set `MAX_MPS` to match.

Set `VALIDITY_PERIOD_SECONDS` if messages that would arrive too late should be dropped instead of delivered. Set `STATUS_CALLBACK_URL` to receive final delivery status (delivered/undelivered) per message.

## How long will it take?

> **Assumption: 300 MPS.** All estimates below assume the senders in your Messaging Service have a **combined throughput of 300 messages per second (MPS)**. If your MPS is different, scale the delivery times to match: delivery time = records ÷ MPS. Ask your Twilio account team to confirm your actual MPS.

Submitting a message (the API call) and delivering it (the sender draining Twilio's queue) happen at the same time. A send is finished once both have caught up, so the slower of the two sets the total time. At 300 MPS a sender's ~4-hour queue holds about 4.3 million messages, so none of these volumes hit the queue-full limit (21611).

| Records | Delivery at 300 MPS | Node script: total | Apps Script on Google Workspace: total | Apps Script on consumer Gmail: total |
|---|---|---|---|---|
| 10,000 | ~35 s | **~35 s** | **~5–10 min** | **~5–10 min** |
| 100,000 | ~5.5 min | **~6 min** | **~1–1.5 h**, possibly spilling into day 2 (daily quota) | **~5 days** (20k/day quota) |
| 500,000 | ~28 min | **~28 min** | **~5–6 days** (100k/day quota) | **~25 days**, so use the Node script |

How the totals are worked out:

- **Node script.** This assumes the Twilio API accepts about 500 requests/s, which is typical for ~100 concurrent requests at ~200 ms latency. That's faster than 300 MPS, so delivery sets the total time. Submission alone takes about 20 s, 3.5 min and 17 min for 10k, 100k and 500k. If your account's API limit is below 300 requests/s, submission becomes the slower step instead, so confirm the limit with Twilio.
- **Apps Script.** This assumes ~1–2 s per batch of 50 (fetchAll plus sheet writes), or 25–50 messages/s while running. Each execution runs ~4 min and the next starts about a minute later, so the effective rate is ~20–35 messages/s. That's far below 300 MPS, so submission sets the total time and delivery keeps up.
- **Apps Script quotas.** Google caps outbound requests at about 100k a day on Workspace (with 6 h of trigger runtime a day) and about 20k a day on consumer Gmail (90 min a day). The cap is shared with any other scripts on the same Google account, so leave headroom. For anything above ~80k in a day, use the Node script.

## Tests

```bash
npm test
```

This covers the Node script and `Code.gs`. The Apps Script file runs in a Node `vm` against in-memory fakes of SpreadsheetApp, UrlFetchApp, PropertiesService, LockService and ScriptApp.
