# Bulk SMS via Twilio: CSV (Node.js) or Google Sheets (Apps Script)

High-volume take on [Send SMS from Google Sheets with Twilio](https://www.twilio.com/en-us/blog/send-sms-google-sheets-twilio).

There are **two versions**. Pick one with `SEND_MODE`:

| | **Personalised bulk** (`SEND_MODE=bulk`, default) | **Unique per row** (`SEND_MODE=single`) |
|---|---|---|
| Message | **One** `MESSAGE_TEMPLATE` for everyone, personalised per row: `Hi {{name}}, your order {{order_id}} is ready at {{store}}.` | **Each row's own text** in the `message` column. Every message can be completely different |
| CSV / sheet layout | [`recipients-bulk-template.csv`](recipients-bulk-template.csv): phone and data columns, no `message` column | [`recipients-unique-template.csv`](recipients-unique-template.csv): phone and `message` |
| Twilio API | [Bulk Messaging API](https://www.twilio.com/docs/bulk-messaging): up to **10,000 recipients per request** | Programmable Messaging: **one request per message** |
| Requests for 500k | ~50 | 500,000 |
| Sender | `TWILIO_FROM` (phone number), `TWILIO_SENDER_POOL_ID` or `TWILIO_SENDER_ID` | `TWILIO_MESSAGING_SERVICE_SID` or `TWILIO_FROM` |
| Result per row | Recorded once Twilio finishes processing the request (see below) | Recorded straight away |
| API status | **Public Beta**, no SLA. Features may change before GA | GA |

Bulk mode refuses a file whose `message` column has text, so the two versions can't be mixed up by accident.

Each version runs from either of two scripts. Both scripts use the same layouts, row statuses and retry rules:

| | `send-sms.js` (Node.js) | `apps-script/Code.gs` (Apps Script) |
|---|---|---|
| Recipients | Local CSV file | The Google Sheet itself |
| Needs | Node 22+, no npm packages, no Google credentials | Only a Google account; nothing to install |
| Volume | 500k+ per run | 500k+ per run in bulk mode (about 50 requests). Single mode is capped by Google's UrlFetch quota |
| Long runs | Runs until done | Pauses before the 6-min execution limit and continues automatically via triggers |

> **Bulk mode is Public Beta.** Before a large customer send, check with your Twilio account team that your account has access to the Bulk Messaging API, which sender to use, and what your rate limits are. Test with `--limit 20` first. The unique-per-row version (`SEND_MODE=single`) uses the GA Messaging API, and it accepts the bulk CSV too: with no `message` column, it renders `MESSAGE_TEMPLATE` locally for each row. So you can fall back to it without changing your file.

**How personalised bulk works**

1. Rows are grouped into requests of up to 10,000 recipients and under 9 MB. A phone number appears at most once per request, so results can be matched back to rows. If the same number is on two rows, the second row goes in a later request.
2. `MESSAGE_TEMPLATE` is sent once per request as the Liquid content (`content.text`). Each recipient carries `variables` taken from their row's columns, for example `{"name": "Sam", "order_id": "100001", "store": "Bondi Junction"}`, and Twilio renders the personalised text per recipient. Placeholders are matched to headers case-insensitively. A header with spaces, such as `{{Store Name}}`, becomes the variable `store_name`. A blank cell renders as empty text. Run `--dry-run` (or *Validate*) to see the exact template and variables that will be sent.
3. Twilio replies `202 Accepted` with an operation ID. The request's rows become `SUBMITTED`, and `message_sid` holds the operation ID.
4. The script polls the operation until it is `COMPLETED`. It then lists the operation's messages and sets each row to `SENT` or `FAILED`, with `message_sid` set to Twilio's message ID. A row Twilio created no message for (for example, an unaddressable number) becomes `FAILED`.
5. If the operation is still processing when the script stops, re-run it (Node) or let the trigger fire (Apps Script). `SUBMITTED` rows are checked again and **never resent**.

If a request is rejected with `400` because of specific recipients (Twilio reports these as `$.to[17].address`), those rows are marked `FAILED` and the request is resent without them. Every request carries a unique `batch` tag. If a request's outcome is unknown (timeout or 500), its rows become `UNCERTAIN` and `last_error` gives the lookup to check before resending: `GET /v1/Messages?tags=batch:<tag>`.

## CSV templates

Both templates work with both scripts: Node reads the CSV, and Apps Script uses it imported into a sheet.

**Personalised bulk:** [`recipients-bulk-template.csv`](recipients-bulk-template.csv), used with `MESSAGE_TEMPLATE=Hi {{name}}, your order {{order_id}} is ready for pickup at {{store}}. Reply STOP to opt out.`

```csv
phone,name,order_id,store,status,message_sid,attempts,last_error,updated_at
0491 570 006,Sam,100001,Bondi Junction,,,,,
+61 491 570 156,Alex,100002,Chatswood,,,,,
```

- Add any columns you want to use as `{{placeholders}}`. There's no `message` column.

**Unique per row:** [`recipients-unique-template.csv`](recipients-unique-template.csv)

```csv
phone,name,message,status,message_sid,attempts,last_error,updated_at
0491 570 006,Sam,"Hi Sam, your order 100001 is ready for pickup. Reply STOP to opt out.",,,,,
+61 491 570 156,Alex,"Alex, your delivery is arriving between 2pm and 4pm today. Reply STOP to opt out.",,,,,
```

- `message` holds the full text for that row. Text with commas must be in double quotes, which Excel and Sheets add automatically when they save a CSV.
- If a row's `message` is blank, `MESSAGE_TEMPLATE` is rendered for that row instead.

**Both:**

- `phone` is required. E.164 (`+61491570006`) works, and so do local numbers (`0491 570 006`) when `DEFAULT_COUNTRY_CODE` is set. Also accepted as the header: `phone_number`, `mobile`, `to`.
- The last five columns are managed by the scripts and should start out empty. If they're missing, they get appended to the header row.
- The template's phone numbers come from ACMA's range reserved for fiction, so they never reach a real person.

> **Leading zeros:** Excel and Sheets turn `0491570006` into the number `491570006`, which would then be sent to the wrong country. Keep the phone column as **text**. That means numbers with spaces as in the template, E.164 with `+`, or a column formatted as *Plain text*. The Apps Script version rejects numeric phone cells that look like this. The Node script can't detect it, so check your CSV with `--dry-run`. Also close the CSV in Excel before running the Node script, because Excel locks the file.

## Option 1: Node.js script with a CSV file

1. Install Node 22+. There's nothing to `npm install`.
2. Copy the template for your version and fill it in:
   - Personalised bulk: `cp recipients-bulk-template.csv recipients.csv`, and set `MESSAGE_TEMPLATE`.
   - Unique per row: `cp recipients-unique-template.csv recipients.csv`, and set `SEND_MODE=single`.
3. Run `cp .env.example .env` and fill in the Twilio settings.

```bash
npm run dry-run                       # validates everything; shows sample messages and the bulk request count
node send-sms.js --limit 20           # small live test
node send-sms.js                      # full send
node send-sms.js --file other.csv     # a different CSV (default: CSV_FILE or ./recipients.csv)
```

In bulk mode, the script sends up to `BULK_CONCURRENCY` (4) requests at a time. It then polls every `BULK_POLL_SECONDS` (5) for up to `BULK_MAX_WAIT_SECONDS` (1800) to record results. Anything still `SUBMITTED` after that is recorded on the next run.

Statuses are written back into the CSV every 10s (`FLUSH_INTERVAL_MS`) and once more at the end. The file is rewritten atomically (temp file and rename), so it's never left half-written. Open it in Excel or Sheets afterwards to see each row's result.

To stop cleanly, press Ctrl-C. In-flight requests finish and their statuses are saved. Then re-run to resume.

`*.csv` files other than the template are git-ignored, because they contain customer phone numbers.

## Option 2: Apps Script inside Google Sheets (no Node.js)

1. Create a Google Sheet and import the template for your version (`recipients-bulk-template.csv` or `recipients-unique-template.csv`) with **File → Import → Upload** (choose *Replace current sheet*). **Untick "Convert text to numbers, dates, and formulas"** so phone numbers keep their leading 0. Then replace the sample rows with your own.
2. Open **Extensions → Apps Script**. Replace the contents of `Code.gs` with [`apps-script/Code.gs`](apps-script/Code.gs) and save.
   - Optional: under Project Settings, tick *Show "appsscript.json"* and paste [`apps-script/appsscript.json`](apps-script/appsscript.json) to pin the OAuth scopes. Alternatively, push both files with [clasp](https://github.com/google/clasp).
3. In **Project Settings → Script Properties**, add:

   | Property | Required | Example / default |
   |---|---|---|
   | `TWILIO_ACCOUNT_SID` | yes | `ACxxxxxxxx…` |
   | `TWILIO_API_KEY_SID` + `TWILIO_API_KEY_SECRET` | yes, or `TWILIO_AUTH_TOKEN` | `SKxxxxxxxx…` |
   | `SEND_MODE` | no | `bulk` (personalised bulk, default), or `single` (unique per row) |
   | `TWILIO_FROM` / `TWILIO_SENDER_POOL_ID` / `TWILIO_SENDER_ID` | bulk mode: recommended (otherwise Twilio uses the account default) | `+61…` / `comms_senderpool_…` / `comms_sender_…` |
   | `TWILIO_MESSAGING_SERVICE_SID` | single mode: yes, or `TWILIO_FROM` | `MGxxxxxxxx…` |
   | `DEFAULT_COUNTRY_CODE` | recommended | `61` |
   | `MESSAGE_TEMPLATE` | bulk: yes. Single: only for rows with a blank message | `Hi {{name}}, your order {{order_id}} is ready for pickup at {{store}}. Reply STOP to opt out.` |
   | `SHEET_NAME` | no | first tab |
   | `BULK_CHUNK_SIZE` | no | `10000` recipients per bulk request (max 10,000) |
   | `BULK_POLL_SECONDS` | no | `15`. How often to check whether a bulk request has finished |
   | `BATCH_SIZE` | no | single mode: `50` parallel requests per batch (max 500) |
   | `MAX_MPS` | no | single mode: `0` (no pacing beyond the batch size) |
   | `MAX_ATTEMPTS` | no | `10`, for 429/503/queue-full |
   | `MAX_RUNTIME_SECONDS` | no | `240`. Pause and hand off to a trigger after this long |
   | `CONTINUE_AFTER_SECONDS` | no | `60`. Delay before the next execution |
   | `QUOTA_RESUME_HOURS` | no | `24`. When the daily UrlFetch quota runs out |
   | `VALIDITY_PERIOD_SECONDS`, `STATUS_CALLBACK_URL`, `TWILIO_API_BASE` | no | single mode only; same as the Node script |
   | `TWILIO_BULK_API_BASE` | no | `https://comms.twilio.com/v1` |

   Script Properties keep the credentials out of the code. Anyone with edit access to the script can still read them, so share the sheet's script project carefully.
4. Reload the sheet. A **Bulk SMS** menu appears. Run **Validate (dry run)** first, and approve the authorization prompt.
5. Run **Bulk SMS → Start sending**.

How it runs:

- **Bulk mode:** the script submits one request per 10,000 rows, marking each row `SENDING` and then `SUBMITTED`. It then checks the operations every `BULK_POLL_SECONDS` and writes `SENT`/`FAILED` per row as each operation completes. Operations are checked oldest first, and checking stops at the first one still processing, to keep UrlFetch calls low. If it's still waiting after about 4 minutes, a `continueSending` trigger picks it up a minute later.
- **Single mode:** each execution sends parallel batches with `UrlFetchApp.fetchAll` and writes each batch's statuses straight away. After about 4 minutes it hands over to a `continueSending` trigger, and this repeats until every row is done. If a 429 comes back, the batch size halves and the script backs off. It grows back after three clean batches.
- **Both modes:**
  - You can close the sheet while the script runs.
  - **Stop sending** stops after the current request. **Show status** shows the summary of the last execution. Execution logs are under **Apps Script → Executions**.
  - Rows are marked `SENDING` before their request goes out. If an execution is killed mid-request, the next run turns those rows into `UNCERTAIN` instead of resending them.
  - When the daily UrlFetch quota is used up, the rows in the request that hit the limit are marked `UNCERTAIN`, because Google doesn't say whether the request went out. The run then resumes automatically after `QUOTA_RESUME_HOURS`. Bulk mode makes so few requests that this is unlikely.

## Row statuses (both scripts)

| Status | Meaning | Re-run behaviour |
|---|---|---|
| *(blank)* / `PENDING` | Not sent yet | Sent |
| `SUBMITTED` | Bulk mode: accepted in a bulk request. `message_sid` is the operation ID | Never resent. Its result is recorded once the operation completes |
| `SENT` | Twilio accepted or created the message. `message_sid` is set | Never resent |
| `RETRY` | Still throttled after `MAX_ATTEMPTS`, or the run was stopped | Sent automatically |
| `FAILED` | Permanent error (invalid number, opted out with 21610, unaddressable, undelivered, …) | Only with `--retry-failed` / *Start sending (include FAILED rows)* |
| `UNCERTAIN` | Timeout or 5xx, so Twilio may have sent it | Only with `--retry-uncertain` / *Start sending (include UNCERTAIN rows)*, after checking the Twilio logs |
| `SENDING` | Apps Script only: request in flight | Becomes `UNCERTAIN` if the execution died |

To fully resend a row, clear its `status` cell.

In bulk mode, `SENT` reflects the message's state when the operation was checked, which is usually `QUEUED`. Delivery then continues at your senders' MPS. A message that has already failed or come back undelivered by then is recorded as `FAILED`.

## How retries work

- **429 and 503 (both modes), and 21611 sender queue full (single mode):** Twilio rejected the request, so a retry can't create a duplicate. The scripts wait for `Retry-After`, or use exponential backoff with jitter. In single mode they also cut the send rate: the Node script cuts the request rate by 30%, and Apps Script halves the batch size. The rate then recovers gradually.
- **Timeouts and 500/502/504:** these are **not** retried automatically, because the message (or bulk operation) may already exist. The affected rows are marked `UNCERTAIN`.
- **Bulk 400 for specific recipients:** those rows are marked `FAILED` and the rest of the request is resent.
- **401/403 and request-wide errors** (bad sender, trial account, malformed bulk request): the run stops immediately so it doesn't burn through the list marking every row FAILED. Single mode also stops after 50 consecutive failures.
- **Crash safety (Node):** every attempt and result is appended to `journal/*.jsonl` before it's written to the CSV. On the next run the journal is replayed first. A request that was in flight when the process died is marked `UNCERTAIN` and not resent.

## Throughput

Two separate limits apply:

1. **API request rate.** This is what causes 429s, and it's what these scripts manage. In bulk mode it barely matters, since 500k messages take only ~50 requests.
2. **Sender throughput (MPS).** Twilio queues accepted messages and drains them at your senders' MPS. This limit still applies in bulk mode. Each sender queues up to about 4 hours of messages.

Ask your Twilio account team to confirm your sender MPS. In single mode, also confirm your API concurrency and set `MAX_MPS` to match.

## How long will it take?

> **Assumption: 300 MPS.** All estimates below assume your senders have a **combined throughput of 300 messages per second (MPS)**. If your MPS is different, scale the delivery times to match: delivery time = records ÷ MPS. Ask your Twilio account team to confirm your actual MPS.

The last message is delivered once your senders have worked through the queue at 300 MPS. That's the same for both scripts in bulk mode, because the requests themselves take only seconds to minutes. At 300 MPS a sender's ~4-hour queue holds about 4.3 million messages, so none of these volumes hit the queue-full limit.

**Personalised bulk (`SEND_MODE=bulk`, default)**

| Records | Bulk requests | Submitting: Node | Submitting: Apps Script | Delivery at 300 MPS (≈ total) |
|---|---|---|---|---|
| 10,000 | 1 | seconds | seconds | **~35 s** |
| 100,000 | 10 | < 1 min | ~1 min | **~5.5 min** |
| 500,000 | 50 | ~1 min | ~4–5 min | **~28 min** |

- Submission times assume a few seconds per 10,000-recipient request. Node sends 4 requests at a time. Apps Script sends them one after another and writes 10k rows to the sheet before and after each request. The real time per request isn't documented for the beta API, so measure it with a test send.
- Each row's final `SENT`/`FAILED` is recorded once its operation completes. That can be before delivery finishes, so the script may finish before the last message is delivered.
- **Apps Script quotas aren't a concern in bulk mode.** 500k rows need about 50 POSTs, about 500 list pages (1,000 messages each) and some polling, well under 1,000 UrlFetch calls. That fits even the consumer Gmail limit of ~20k/day. Polling time counts toward the daily trigger runtime limit (90 min/day consumer, 6 h/day Workspace), which a 30-minute send also stays within.

**Unique per row (`SEND_MODE=single`)**

| Records | Node script: total | Apps Script on Google Workspace: total | Apps Script on consumer Gmail: total |
|---|---|---|---|
| 10,000 | **~35 s** | **~5–10 min** | **~5–10 min** |
| 100,000 | **~6 min** | **~1–1.5 h**, possibly spilling into day 2 (daily quota) | **~5 days** (20k/day quota) |
| 500,000 | **~28 min** | **~5–6 days** (100k/day quota) | **~25 days** |

- **Node, single mode:** this assumes the Twilio API accepts about 500 requests/s. That's faster than 300 MPS, so delivery sets the total time.
- **Apps Script, single mode:** this assumes ~1–2 s per batch of 50, or an effective ~20–35 messages/s once trigger gaps are included. Google also caps outbound requests at ~100k/day on Workspace and ~20k/day on consumer Gmail, and each message is one request.

## Tests

```bash
npm test
```

This covers the Node script and `Code.gs`, in both modes. The Apps Script file runs in a Node `vm` against in-memory fakes of SpreadsheetApp, UrlFetchApp, PropertiesService, LockService and ScriptApp. A fake Bulk Messaging API stands in for Twilio.
