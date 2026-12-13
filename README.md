# Bulk SMS from Google Sheets via Twilio

High-volume take on [Send SMS from Google Sheets with Twilio](https://www.twilio.com/en-us/blog/send-sms-google-sheets-twilio).
It reads the same kind of sheet, but runs as a Node.js script (not Apps Script) so it can send hundreds of thousands of messages.

## Why not Apps Script?

The blog's Apps Script approach can't handle about 500k messages:

| Limit | Apps Script | This script |
|---|---|---|
| Outbound HTTP calls/day | 20k (consumer) / 100k (Workspace) | No limit |
| Max run time | 6 min per execution | Runs until done |
| Concurrency | Sequential `UrlFetchApp` | 40+ parallel requests |
| Retry on 429 | None | Backoff + adaptive rate |
| Status writes | All at the end (lost if it times out) | Batched every 3s + local journal |

## Setup

1. Run `npm install` (requires Node 22+).
2. Create a Google Cloud service account, enable the **Google Sheets API**, download the JSON key, and **share the sheet with the service account email** as Editor.
3. Run `cp .env.example .env` and fill it in.
4. Build the sheet. Row 1 is the header row:

   | phone | name | order_id | … | status | message_sid | attempts | last_error | updated_at |
   |---|---|---|---|---|---|---|---|---|

   - `phone` is required. E.164 works, and so do local numbers when `DEFAULT_COUNTRY_CODE` is set.
   - Add a `message` column with the full text per row, or set `MESSAGE_TEMPLATE` using `{{header}}` placeholders.
   - The last five columns are managed by the script. If they're missing they get appended to the header row.

## Running

```bash
npm run dry-run                  # validates everything and shows sample messages
node send-sms.js --limit 20      # small live test
node send-sms.js                 # full send
```

To stop cleanly, press Ctrl-C. In-flight requests finish and their statuses are saved. Then re-run to resume.

## Row statuses

| Status | Meaning | Re-run behaviour |
|---|---|---|
| *(blank)* / `PENDING` | Not sent yet | Sent |
| `SENT` | Twilio accepted it. `message_sid` is set | Never resent |
| `RETRY` | Still throttled after `MAX_ATTEMPTS`, or the run was stopped | Sent automatically |
| `FAILED` | Permanent error (invalid number, opted out with 21610, …) | Only with `--retry-failed` |
| `UNCERTAIN` | Timeout or 5xx, so Twilio may have sent it | Only with `--retry-uncertain`, after checking the Twilio logs |

To fully resend a row, clear its `status` cell.

## How retries work

- **429, 503 and 21611 (sender queue full):** Twilio rejected the request, so a retry can't create a duplicate. The script waits for `Retry-After`, or uses exponential backoff with jitter. It also cuts the global send rate by 30% and recovers it gradually, so it settles at the fastest rate your account accepts.
- **Timeouts and 500/502/504:** these are **not** retried automatically, because the message may already exist. Each row is marked `UNCERTAIN`.
- **401/403 and account-wide errors** (bad From or Messaging Service, trial account): the run stops immediately so it doesn't burn through the list marking every row FAILED. It also stops after 50 consecutive failures.
- **Crash safety:** every attempt and result is appended to `journal/*.jsonl` before it's batched to the sheet. On the next run the journal is replayed first. A request that was in flight when the process died is marked `UNCERTAIN` and not resent.

## Throughput

Two separate limits apply:

1. **API request rate.** This is what causes 429s, and it's what this script manages.
2. **Sender throughput (MPS).** Twilio queues accepted messages and drains them at your senders' MPS. Each sender queues up to about 4 hours of messages before returning 21611.

For 500k in a short window, use a **Messaging Service** whose senders have enough combined MPS. At 100 MPS, 500k messages take about 83 minutes to deliver. A single long code (about 1 MPS) is nowhere near enough. Ask your Twilio account team to confirm your account's API concurrency and sender MPS, and set `MAX_MPS` to match.

Set `VALIDITY_PERIOD_SECONDS` if messages that would arrive too late should be dropped instead of delivered. Set `STATUS_CALLBACK_URL` to receive final delivery status (delivered/undelivered) per message.

## Tests

```bash
npm test
```
