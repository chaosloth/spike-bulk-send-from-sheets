#!/usr/bin/env node
// Bulk SMS sender: reads recipients from a CSV file, sends through Twilio,
// retries 429s with backoff, and writes a per-row status back into the CSV so
// any run can be safely resumed.
//
// Two versions (SEND_MODE):
//   bulk   (default) Personalised bulk: one MESSAGE_TEMPLATE for everyone, sent with the
//          Twilio Bulk Messaging API (up to 10,000 recipients per request); each row's
//          columns fill the template's {{placeholders}}.
//          CSV layout: recipients-bulk-template.csv
//   single Unique per row: one CSV row = one message with its own text (`message`
//          column), sent with the Twilio Messages API, one request per message.
//          CSV layout: recipients-unique-template.csv
//
// Usage:
//   node send-sms.js --dry-run            # validate CSV + config, send nothing
//   node send-sms.js --file list.csv      # use a different CSV (default: CSV_FILE or ./recipients.csv)
//   node send-sms.js --limit 20           # send to the first 20 eligible rows
//   node send-sms.js                      # send to every eligible row
//   node send-sms.js --retry-failed       # also resend rows marked FAILED
//   node send-sms.js --retry-uncertain    # also resend rows marked UNCERTAIN
//
// See README.md for CSV layout and configuration.
// Requires Node 22+ and has no npm dependencies.

import fs from 'node:fs';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

// Columns the script owns. They must sit next to each other, in this order.
// If the CSV has no `status` header they are appended to the header row.
export const MANAGED_COLUMNS = ['status', 'message_sid', 'attempts', 'last_error', 'updated_at'];

export const STATUS = {
  SENT: 'SENT', // Twilio accepted the message (queued for delivery). Never resent.
  FAILED: 'FAILED', // Permanent rejection (bad number, opted out...). Resent only with --retry-failed.
  RETRY: 'RETRY', // Still throttled after max attempts, or run was stopped. Picked up automatically next run.
  UNCERTAIN: 'UNCERTAIN', // Request may or may not have reached Twilio. Check logs; resent only with --retry-uncertain.
  SUBMITTED: 'SUBMITTED', // Bulk mode: accepted in a bulk request (message_sid = operation ID), result not recorded yet. Never resent.
};

// Error codes that mean every request will fail, so the run should stop rather
// than burn through the list marking rows FAILED.
// 20003 auth, 21212 invalid From, 21606 From not SMS-capable, 21608 trial account.
const FATAL_CODES = new Set([20003, 21212, 21606, 21608]);

// Connection errors where the request provably never left this machine.
// EMFILE/ENFILE happen at high concurrency when the OS runs out of sockets.
const SAFE_NETWORK_ERRORS = new Set([
  'ECONNREFUSED', 'ENOTFOUND', 'EAI_AGAIN', 'ENETUNREACH', 'EHOSTUNREACH',
  'EMFILE', 'ENFILE', 'EADDRNOTAVAIL', 'UND_ERR_CONNECT_TIMEOUT',
]);

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

export function loadConfig(env = process.env, { dryRun = false, file } = {}) {
  const need = (key) => {
    const value = env[key];
    if (!value) throw new Error(`Missing required environment variable ${key}`);
    return value;
  };
  const num = (key, fallback) => (env[key] ? Number(env[key]) : fallback);

  const cfg = {
    csvFile: file || env.CSV_FILE || './recipients.csv',
    messageTemplate: env.MESSAGE_TEMPLATE || '',
    defaultCountryCode: (env.DEFAULT_COUNTRY_CODE || '').replace(/^\+/, ''),
    maxMps: num('MAX_MPS', 10_000),
    minMps: num('MIN_MPS', 5),
    concurrency: num('MAX_CONCURRENCY', 10_000),
    maxAttempts: num('MAX_ATTEMPTS', 10),
    baseBackoffMs: num('BASE_BACKOFF_MS', 500),
    maxBackoffMs: num('MAX_BACKOFF_MS', 30_000),
    requestTimeoutMs: num('REQUEST_TIMEOUT_MS', 30_000),
    flushIntervalMs: num('FLUSH_INTERVAL_MS', 10_000),
    maxConsecutiveFailures: num('MAX_CONSECUTIVE_FAILURES', 50),
    statusCallback: env.STATUS_CALLBACK_URL || '',
    validityPeriod: env.VALIDITY_PERIOD_SECONDS || '',
    journalDir: env.JOURNAL_DIR || './journal',
    sendMode: (env.SEND_MODE || 'bulk').toLowerCase(),
    bulkBase: (env.TWILIO_BULK_API_BASE || 'https://comms.twilio.com/v1').replace(/\/$/, ''),
    bulkChunkSize: Math.min(num('BULK_CHUNK_SIZE', 10_000), 10_000),
    bulkMaxBytes: num('BULK_MAX_BYTES', 9_000_000), // the API rejects bodies over 10MB
    bulkConcurrency: num('BULK_CONCURRENCY', 4),
    bulkTimeoutMs: num('BULK_REQUEST_TIMEOUT_MS', 120_000),
    bulkPollMs: num('BULK_POLL_SECONDS', 5) * 1000,
    bulkMaxWaitMs: num('BULK_MAX_WAIT_SECONDS', 1800) * 1000,
  };
  if (!['bulk', 'single'].includes(cfg.sendMode)) throw new Error('SEND_MODE must be "bulk" or "single"');

  // Bulk API sender: a sender pool, a sender ID, or a phone number. If none is
  // set the request has no `from` and Twilio picks the account's default.
  if (env.TWILIO_SENDER_POOL_ID) cfg.bulkFrom = { senderPoolId: env.TWILIO_SENDER_POOL_ID, channels: { filterIn: ['SMS'] } };
  else if (env.TWILIO_SENDER_ID) cfg.bulkFrom = { senderId: env.TWILIO_SENDER_ID };
  else if (env.TWILIO_FROM) cfg.bulkFrom = { address: env.TWILIO_FROM, channel: 'SMS' };
  else cfg.bulkFrom = null;

  if (dryRun) return cfg;

  const accountSid = need('TWILIO_ACCOUNT_SID');
  // Prefer an API key; fall back to the account auth token.
  const user = env.TWILIO_API_KEY_SID || accountSid;
  const secret = env.TWILIO_API_KEY_SECRET || need('TWILIO_AUTH_TOKEN');
  const apiBase = (env.TWILIO_API_BASE || 'https://api.twilio.com').replace(/\/$/, '');

  cfg.messagesUrl = `${apiBase}/2010-04-01/Accounts/${accountSid}/Messages.json`;
  cfg.authHeader = 'Basic ' + Buffer.from(`${user}:${secret}`).toString('base64');
  cfg.messagingServiceSid = env.TWILIO_MESSAGING_SERVICE_SID || '';
  cfg.from = env.TWILIO_FROM || '';
  if (cfg.sendMode === 'single' && !cfg.messagingServiceSid && !cfg.from) {
    throw new Error('Set TWILIO_MESSAGING_SERVICE_SID (recommended) or TWILIO_FROM');
  }
  return cfg;
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

export function backoffMs(attempt, cfg) {
  // Exponential backoff with "equal jitter": half fixed, half random, so
  // retries from many workers spread out instead of stampeding together.
  const ceiling = Math.min(cfg.maxBackoffMs, cfg.baseBackoffMs * 2 ** (attempt - 1));
  return ceiling / 2 + Math.random() * (ceiling / 2);
}

export function parseRetryAfter(value) {
  if (!value) return undefined;
  const seconds = Number(value);
  if (Number.isFinite(seconds)) return Math.max(0, seconds * 1000);
  const date = Date.parse(value);
  return Number.isNaN(date) ? undefined : Math.max(0, date - Date.now());
}

export function normalizePhone(raw, defaultCountryCode) {
  let phone = String(raw ?? '').replace(/[\s()\-.]/g, '');
  if (!phone) return null;
  if (phone.startsWith('00')) phone = '+' + phone.slice(2);
  else if (phone.startsWith('0') && defaultCountryCode) phone = `+${defaultCountryCode}${phone.slice(1)}`;
  else if (!phone.startsWith('+')) phone = '+' + phone;
  return /^\+[1-9]\d{6,14}$/.test(phone) ? phone : null;
}

export function columnLetter(index) {
  let n = index + 1;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

export function renderTemplate(template, header, row) {
  return template.replace(/\{\{\s*([\w ]+?)\s*\}\}/g, (_, key) => {
    const idx = header.indexOf(key.toLowerCase());
    return idx === -1 ? '' : String(row[idx] ?? '');
  });
}

// ---------------------------------------------------------------------------
// Adaptive rate limiter (token bucket + AIMD)
// ---------------------------------------------------------------------------

// Starts at maxMps. On a 429 the rate is cut by 30% (at most once a second)
// and all workers pause briefly; after 5s without throttling it climbs back
// by 10% of max per second. This converges on whatever rate Twilio will
// accept for the account instead of hammering it with retries.
export class RateLimiter {
  constructor(maxMps, minMps) {
    this.max = maxMps;
    this.min = Math.min(minMps, maxMps);
    this.rate = maxMps;
    this.tokens = 1;
    this.lastRefill = Date.now();
    this.lastCut = 0;
    this.lastRaise = 0;
    this.pausedUntil = 0;
  }

  async take() {
    for (;;) {
      const now = Date.now();
      if (now < this.pausedUntil) {
        await sleep(this.pausedUntil - now);
        continue;
      }
      if (this.rate < this.max && now - this.lastCut >= 5_000 && now - this.lastRaise >= 1_000) {
        this.rate = Math.min(this.max, this.rate + this.max * 0.1);
        this.lastRaise = now;
      }
      this.tokens = Math.min(Math.max(1, this.rate), this.tokens + ((now - this.lastRefill) / 1000) * this.rate);
      this.lastRefill = now;
      if (this.tokens >= 1) {
        this.tokens -= 1;
        return;
      }
      await sleep(Math.ceil(((1 - this.tokens) / this.rate) * 1000));
    }
  }

  onThrottle() {
    const now = Date.now();
    if (now - this.lastCut >= 1_000) {
      this.rate = Math.max(this.min, this.rate * 0.7);
      this.lastCut = now;
      this.pausedUntil = Math.max(this.pausedUntil, now + 1_000);
    }
  }
}

// ---------------------------------------------------------------------------
// Twilio
// ---------------------------------------------------------------------------

export function classifyResponse(status, data, retryAfterHeader) {
  const code = Number(data?.code) || undefined;
  const error = `HTTP ${status}${code ? ` code ${code}` : ''}${data?.message ? `: ${data.message}` : ''}`;

  if (status >= 200 && status < 300) return { kind: 'sent', sid: data?.sid ?? '' };
  // 429 = API rate/concurrency limit, 503 = Twilio busy, 21611 = sender's queue full.
  // In all three Twilio rejected the request, so retrying cannot double-send.
  if (status === 429 || status === 503 || code === 21611) {
    return { kind: 'throttle', error, retryAfterMs: parseRetryAfter(retryAfterHeader) };
  }
  if (status === 401 || status === 403 || FATAL_CODES.has(code)) return { kind: 'fatal', error };
  if (status >= 400 && status < 500) return { kind: 'failed', error };
  // 500/502/504: the message may have been created before the error.
  return { kind: 'uncertain', error };
}

function classifyNetworkError(err) {
  const netCode = err.cause?.code;
  if (SAFE_NETWORK_ERRORS.has(netCode)) return { kind: 'throttle', error: `network error ${netCode}` };
  const reason = err.name === 'TimeoutError' ? 'request timed out' : netCode || err.message;
  return { kind: 'uncertain', error: `network error: ${reason}` };
}

async function postMessage(job, cfg) {
  const body = new URLSearchParams({ To: job.phone, Body: job.body });
  if (cfg.messagingServiceSid) body.set('MessagingServiceSid', cfg.messagingServiceSid);
  else body.set('From', cfg.from);
  if (cfg.statusCallback) body.set('StatusCallback', cfg.statusCallback);
  if (cfg.validityPeriod) body.set('ValidityPeriod', cfg.validityPeriod);

  let res;
  try {
    res = await fetch(cfg.messagesUrl, {
      method: 'POST',
      headers: { Authorization: cfg.authHeader, 'Content-Type': 'application/x-www-form-urlencoded' },
      body,
      signal: AbortSignal.timeout(cfg.requestTimeoutMs),
    });
  } catch (err) {
    return classifyNetworkError(err);
  }

  let data = {};
  try {
    data = await res.json();
  } catch {
    // Non-JSON body; classify on status alone.
  }
  return classifyResponse(res.status, data, res.headers.get('retry-after'));
}

// Sends one message, retrying throttled attempts. Returns the row's new state,
// or null if the run was stopped before any attempt was made.
export async function sendOne(job, ctx) {
  const { cfg, limiter, journal, stats } = ctx;
  let lastError = '';

  for (let attempt = 1; attempt <= cfg.maxAttempts; attempt++) {
    if (ctx.stopping) {
      return attempt === 1 ? null : { status: STATUS.RETRY, sid: '', error: `stopped: ${lastError}`, attempts: attempt - 1 };
    }
    await limiter.take();
    journal.write({ t: 'attempt', row: job.row, phone: job.phone });
    const outcome = await postMessage(job, cfg);
    stats.requests++;

    switch (outcome.kind) {
      case 'sent':
        return { status: STATUS.SENT, sid: outcome.sid, error: '', attempts: attempt };
      case 'failed':
        return { status: STATUS.FAILED, sid: '', error: outcome.error, attempts: attempt };
      case 'uncertain':
        return { status: STATUS.UNCERTAIN, sid: '', error: outcome.error, attempts: attempt };
      case 'fatal':
        ctx.abort(outcome.error);
        return { status: STATUS.RETRY, sid: '', error: outcome.error, attempts: attempt };
      case 'throttle':
        stats.throttled++;
        journal.write({ t: 'throttled', row: job.row });
        limiter.onThrottle();
        lastError = outcome.error;
        await sleep(outcome.retryAfterMs ?? backoffMs(attempt, cfg));
        break;
    }
  }
  return { status: STATUS.RETRY, sid: '', error: `gave up after ${cfg.maxAttempts} attempts: ${lastError}`, attempts: cfg.maxAttempts };
}

// ---------------------------------------------------------------------------
// Twilio Bulk Messaging API (SEND_MODE=bulk, Public Beta)
// https://www.twilio.com/docs/bulk-messaging
//
// One POST carries up to 10,000 recipients and returns 202 with an operation
// ID. Twilio then creates one Message per recipient in the background, so rows
// go to SUBMITTED first and get their final SENT/FAILED once the operation
// completes and its Messages are listed.
// ---------------------------------------------------------------------------

export const phoneKey = (address) => String(address ?? '').replace(/\D/g, '');

const MESSAGE_FAILED_STATUSES = new Set(['FAILED', 'UNDELIVERED', 'CANCELED']);

// Splits jobs into requests of at most bulkChunkSize recipients and about
// bulkMaxBytes of JSON. A phone number appears at most once per request, so
// results can be matched back to rows by address; repeats move to a later request.
export function buildChunks(jobs, cfg) {
  const chunks = [];
  let pending = jobs;
  while (pending.length) {
    const deferred = [];
    let chunk = [];
    let seen = new Set();
    let bytes = 0;
    for (const job of pending) {
      const key = phoneKey(job.phone);
      if (seen.has(key)) {
        deferred.push(job);
        continue;
      }
      const size = Buffer.byteLength(JSON.stringify(job.variables ?? job.body)) + 80;
      if (chunk.length && (chunk.length >= cfg.bulkChunkSize || bytes + size > cfg.bulkMaxBytes)) {
        chunks.push(chunk);
        chunk = [];
        seen = new Set();
        bytes = 0;
      }
      chunk.push(job);
      seen.add(key);
      bytes += size;
    }
    if (chunk.length) chunks.push(chunk);
    pending = deferred;
  }
  return chunks;
}

// Converts MESSAGE_TEMPLATE into the Liquid text the Bulk Messaging API renders
// per recipient. {{ Order ID }} becomes {{order_id}}; `vars` lists which CSV
// column fills each Liquid variable.
export function toLiquid(template) {
  if (template.includes('{%')) throw new Error('MESSAGE_TEMPLATE cannot contain "{%" in bulk mode');
  const vars = [];
  const text = template.replace(/\{\{\s*([\w ]+?)\s*\}\}/g, (_, key) => {
    const column = key.toLowerCase();
    let v = vars.find((x) => x.column === column);
    if (!v) {
      let name = column.replace(/\W+/g, '_');
      while (vars.some((x) => x.name === name)) name += '_';
      v = { name, column };
      vars.push(v);
    }
    return `{{${v.name}}}`;
  });
  return { text, vars };
}

export function bulkVariables(liquid, header, row) {
  return Object.fromEntries(liquid.vars.map((v) => [v.name, String(row[header.indexOf(v.column)] ?? '')]));
}

// One templated message for the whole request; each recipient carries the
// variables that personalise it.
export function bulkPayload(chunk, cfg, tag) {
  const payload = {
    to: chunk.map((job) => ({ address: job.phone, channel: 'PHONE', variables: job.variables })),
    content: { text: cfg.bulkText },
    tags: { batch: tag },
  };
  if (cfg.bulkFrom) payload.from = cfg.bulkFrom;
  return payload;
}

export function classifyBulkSubmit(status, data, header = () => undefined) {
  const errors = Array.isArray(data?.errors) ? data.errors : [];
  const describe = (e) => `code ${e.code}${e.message ? `: ${e.message}` : ''}`;
  const error = `HTTP ${status}${errors.length ? ' ' + errors.map(describe).join('; ') : ''}`;

  if (status >= 200 && status < 300) {
    const location = String(header('location') ?? '');
    const operationId = data?.operationId || header('operationid') || location.split('/').pop();
    return operationId ? { kind: 'accepted', operationId } : { kind: 'uncertain', error: `HTTP ${status} without an operation ID` };
  }
  // 429/503: Twilio rejected the whole request, so retrying cannot double-send.
  if (status === 429 || status === 503) {
    return { kind: 'throttle', error, retryAfterMs: parseRetryAfter(header('retry-after')) };
  }
  // 400 naming specific recipients ($.to[17].address): drop those rows and resend the rest.
  // Any other 400 is about the request itself and would fail every request.
  if (status === 400 && errors.length) {
    const invalid = new Map();
    for (const e of errors) {
      const m = /^\$\.to\[(\d+)\]/.exec(e.context ?? '');
      if (!m) return { kind: 'fatal', error };
      const i = Number(m[1]);
      invalid.set(i, invalid.has(i) ? `${invalid.get(i)}; ${describe(e)}` : describe(e));
    }
    return { kind: 'invalid', error, invalid };
  }
  if (status >= 400 && status < 500) return { kind: 'fatal', error };
  // 500: the docs say not to retry; the operation may or may not exist.
  return { kind: 'uncertain', error };
}

async function bulkFetch(method, url, cfg, body) {
  const res = await fetch(url, {
    method,
    headers: { Authorization: cfg.authHeader, ...(body ? { 'Content-Type': 'application/json' } : {}) },
    body: body ? JSON.stringify(body) : undefined,
    signal: AbortSignal.timeout(cfg.bulkTimeoutMs),
  });
  let data = {};
  try {
    data = await res.json();
  } catch {
    // Empty or non-JSON body (202 has an empty body).
  }
  return { status: res.status, data, header: (name) => res.headers.get(name) };
}

// GETs are safe to retry, so any throttle, 5xx or network error is retried.
async function bulkGet(url, ctx) {
  const { cfg } = ctx;
  for (let attempt = 1; ; attempt++) {
    let res;
    try {
      res = await bulkFetch('GET', url, cfg);
    } catch (err) {
      if (attempt >= cfg.maxAttempts) throw err;
      await sleep(backoffMs(attempt, cfg));
      continue;
    }
    ctx.stats.requests++;
    if (res.status >= 200 && res.status < 300) return res.data;
    const retryable = res.status === 429 || res.status >= 500;
    if (!retryable || attempt >= cfg.maxAttempts) {
      const detail = (res.data?.errors ?? []).map((e) => `code ${e.code}: ${e.message}`).join('; ');
      throw Object.assign(new Error(`GET ${url} -> HTTP ${res.status}${detail ? ` ${detail}` : ''}`), { status: res.status });
    }
    await sleep(parseRetryAfter(res.header('retry-after')) ?? backoffMs(attempt, cfg));
  }
}

// Submits one chunk. Returns per-row results ({ job, status, sid, error }) and
// the operation ID if Twilio accepted it.
export async function submitChunk(chunk, ctx) {
  const { cfg, journal, stats } = ctx;
  const tag = `b${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;
  const results = [];
  const finish = (jobs, status, error, sid = '') => {
    for (const job of jobs) results.push({ job, status, sid, error });
  };
  let remaining = chunk;
  let throttles = 0;
  let lastError = '';

  while (remaining.length) {
    if (ctx.stopping) {
      // Rows never attempted stay untouched; rows already tried go to RETRY.
      finish(remaining.filter((job) => job.tries), STATUS.RETRY, `stopped: ${lastError}`);
      break;
    }
    for (const job of remaining) {
      job.tries = (job.tries ?? 0) + 1;
      journal.write({ t: 'attempt', row: job.row, phone: job.phone });
    }
    let outcome;
    try {
      const res = await bulkFetch('POST', `${cfg.bulkBase}/Messages`, cfg, bulkPayload(remaining, cfg, tag));
      outcome = classifyBulkSubmit(res.status, res.data, res.header);
    } catch (err) {
      outcome = classifyNetworkError(err);
    }
    stats.requests++;

    switch (outcome.kind) {
      case 'accepted':
        finish(remaining, STATUS.SUBMITTED, '', outcome.operationId);
        return { operationId: outcome.operationId, results };
      case 'invalid': {
        const keep = remaining.filter((job, i) => {
          if (!outcome.invalid.has(i)) return true;
          finish([job], STATUS.FAILED, outcome.invalid.get(i));
          return false;
        });
        if (keep.length === remaining.length) {
          ctx.abort(outcome.error);
          finish(remaining, STATUS.RETRY, outcome.error);
          return { results };
        }
        remaining = keep;
        break;
      }
      case 'throttle':
        stats.throttled++;
        lastError = outcome.error;
        if (++throttles >= cfg.maxAttempts) {
          finish(remaining, STATUS.RETRY, `gave up after ${throttles} attempts: ${outcome.error}`);
          return { results };
        }
        for (const job of remaining) journal.write({ t: 'throttled', row: job.row });
        await sleep(outcome.retryAfterMs ?? backoffMs(throttles, cfg));
        break;
      case 'fatal':
        ctx.abort(outcome.error);
        finish(remaining, STATUS.RETRY, outcome.error);
        return { results };
      default:
        finish(remaining, STATUS.UNCERTAIN,
          `${outcome.error}; check GET ${cfg.bulkBase}/Messages?tags=batch:${tag} before resending`);
        return { results };
    }
  }
  return { results };
}

// Returns { done: false } while the operation is still processing, otherwise
// { done: true, status, messages: Map<phoneKey, message> }.
export async function fetchOperationResults(operationId, ctx) {
  const { cfg } = ctx;
  const op = await bulkGet(`${cfg.bulkBase}/Messages/Operations/${encodeURIComponent(operationId)}`, ctx);
  if (op.status !== 'COMPLETED' && op.status !== 'CANCELED') return { done: false, status: op.status };
  const messages = new Map();
  let pageToken;
  do {
    const qs = new URLSearchParams({ operationId, pageSize: '1000' });
    if (pageToken) qs.set('pageToken', pageToken);
    const page = await bulkGet(`${cfg.bulkBase}/Messages?${qs}`, ctx);
    for (const message of page.messages ?? []) {
      for (const to of message.to ?? []) messages.set(phoneKey(to.address), message);
    }
    pageToken = page.pagination?.next;
  } while (pageToken);
  return { done: true, status: op.status, messages };
}

// Maps a finished operation's Messages back onto the rows that were in it.
export function resolveOperation(jobs, result) {
  return jobs.map((job) => {
    const message = result.messages.get(phoneKey(job.phone));
    if (!message) {
      const why = result.status === 'CANCELED' ? 'operation was canceled' : 'unaddressable: no route from the sender to this number';
      return { job, status: STATUS.FAILED, sid: '', error: `no message created (${why})` };
    }
    if (MESSAGE_FAILED_STATUSES.has(message.status)) {
      return { job, status: STATUS.FAILED, sid: message.id, error: `Twilio message status ${message.status}` };
    }
    return { job, status: STATUS.SENT, sid: message.id, error: '' };
  });
}

// ---------------------------------------------------------------------------
// Journal: local append-only log so nothing is lost if the process dies
// before buffered statuses reach the CSV.
// ---------------------------------------------------------------------------

export class Journal {
  constructor(file) {
    this.file = file;
    this.fd = file ? fs.openSync(file, 'a') : null;
  }

  write(event) {
    if (this.fd !== null) fs.writeSync(this.fd, JSON.stringify({ ...event, ts: Date.now() }) + '\n');
  }

  close() {
    if (this.fd !== null) fs.closeSync(this.fd);
    this.fd = null;
  }

  // Returns Map<row, lastEvent> from a previous (possibly crashed) run.
  static replay(file) {
    const last = new Map();
    if (!fs.existsSync(file)) return last;
    for (const line of fs.readFileSync(file, 'utf8').split('\n')) {
      if (!line.trim()) continue;
      try {
        const event = JSON.parse(line);
        last.set(event.row, event);
      } catch {
        // A torn final line from a hard kill; ignore it.
      }
    }
    return last;
  }
}

// ---------------------------------------------------------------------------
// CSV
// ---------------------------------------------------------------------------

// RFC 4180 parser: quoted fields, "" escapes, commas and newlines inside quotes,
// CRLF or LF line endings, optional UTF-8 BOM. Returns an array of string arrays.
export function parseCsv(text) {
  const records = [];
  let record = [];
  let field = '';
  let inQuotes = false;
  let i = text.charCodeAt(0) === 0xfeff ? 1 : 0;
  for (; i < text.length; i++) {
    const c = text[i];
    if (inQuotes) {
      if (c !== '"') field += c;
      else if (text[i + 1] === '"') {
        field += '"';
        i++;
      } else inQuotes = false;
    } else if (c === '"') inQuotes = true;
    else if (c === ',') {
      record.push(field);
      field = '';
    } else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++;
      record.push(field);
      records.push(record);
      record = [];
      field = '';
    } else field += c;
  }
  if (inQuotes) throw new Error('CSV has an unterminated quoted field');
  if (field !== '' || record.length) {
    record.push(field);
    records.push(record);
  }
  return records;
}

const escapeCsv = (value) => {
  const s = String(value ?? '');
  return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
};

export const toCsv = (records, eol = '\r\n') => records.map((r) => r.map(escapeCsv).join(',')).join(eol) + eol;

export function readCsv(file) {
  if (!fs.existsSync(file)) throw new Error(`CSV file not found: ${file}`);
  const text = fs.readFileSync(file, 'utf8');
  const records = parseCsv(text);
  const rawHeader = (records[0] ?? []).map((h) => h.trim());
  const header = rawHeader.map((h) => h.toLowerCase());
  if (!header.some(Boolean)) throw new Error('Header row (row 1) is empty');
  const rows = records.slice(1);
  while (rows.length && rows.at(-1).every((v) => v === '')) rows.pop();
  const nl = text.indexOf('\n');
  return {
    rawHeader,
    header,
    rows,
    bom: text.charCodeAt(0) === 0xfeff,
    eol: nl > 0 && text[nl - 1] === '\r' ? '\r\n' : '\n',
  };
}

export function resolveColumns(header) {
  const find = (...names) => {
    for (const n of names) {
      const i = header.indexOf(n);
      if (i !== -1) return i;
    }
    return -1;
  };
  const phone = find('phone', 'phone_number', 'phone number', 'mobile', 'to');
  if (phone === -1) throw new Error('No phone column found. Add a header named "phone".');
  const message = find('message', 'body');

  let status = header.indexOf('status');
  const addManagedHeaders = status === -1;
  if (addManagedHeaders) {
    status = header.length;
  } else {
    MANAGED_COLUMNS.forEach((name, offset) => {
      if (header[status + offset] !== name) {
        throw new Error(`Expected column "${name}" directly after "${MANAGED_COLUMNS[offset - 1] ?? 'status'}". ` +
          `Required consecutive headers: ${MANAGED_COLUMNS.join(', ')}`);
      }
    });
  }
  return { phone, message: message === -1 ? null : message, status, attempts: status + 2, addManagedHeaders };
}

// Holds the CSV in memory and periodically rewrites the whole file with the
// latest statuses. Writes go to a temp file that is then renamed over the
// original, so a crash mid-write never leaves a truncated CSV.
export class CsvWriter {
  constructor(file, csv, statusCol) {
    this.file = file;
    this.csv = csv;
    this.statusCol = statusCol;
    this.pending = new Set();
    this.flushing = null;
  }

  // `row` is the 1-based CSV row number (the header is row 1).
  set(row, values) {
    const r = this.csv.rows[row - 2];
    while (r.length < this.statusCol) r.push('');
    r.splice(this.statusCol, MANAGED_COLUMNS.length, ...values.map((v) => String(v ?? '')));
    this.pending.add(row);
  }

  async flush({ force = false } = {}) {
    while (this.flushing) await this.flushing;
    if (!this.pending.size && !force) return;
    const { rawHeader, rows, bom, eol } = this.csv;
    const text = (bom ? '\ufeff' : '') + toCsv([rawHeader, ...rows], eol);
    const rowsInFlush = [...this.pending];
    this.pending.clear();
    const tmp = `${this.file}.tmp`;
    this.flushing = fs.promises
      .writeFile(tmp, text)
      .then(() => fs.promises.rename(tmp, this.file))
      .catch((err) => {
        for (const row of rowsInFlush) this.pending.add(row);
        throw err;
      })
      .finally(() => {
        this.flushing = null;
      });
    return this.flushing;
  }
}

// ---------------------------------------------------------------------------
// Main
// ---------------------------------------------------------------------------

function parseArgs(argv) {
  const args = { dryRun: false, limit: Infinity, retryFailed: false, retryUncertain: false, file: undefined };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--dry-run') args.dryRun = true;
    else if (a === '--retry-failed') args.retryFailed = true;
    else if (a === '--retry-uncertain') args.retryUncertain = true;
    else if (a === '--limit') args.limit = Number(argv[++i]);
    else if (a === '--file') args.file = argv[++i];
    else throw new Error(`Unknown argument: ${a}`);
  }
  if (!(args.limit > 0)) throw new Error('--limit must be a positive number');
  return args;
}

const managedValues = (status, sid, attempts, error) => [status, sid, attempts, error, new Date().toISOString()];

async function main() {
  try {
    process.loadEnvFile();
  } catch {
    // No .env file; rely on the real environment.
  }
  const args = parseArgs(process.argv.slice(2));
  const cfg = loadConfig(process.env, { dryRun: args.dryRun, file: args.file });

  const csv = readCsv(cfg.csvFile);
  const { header, rows } = csv;
  const cols = resolveColumns(header);
  console.log(`Read ${rows.length} rows from ${cfg.csvFile}`);

  let liquid = null;
  if (cfg.sendMode === 'bulk') {
    // Personalised bulk: one template for everyone. Per-row text belongs in single mode.
    if (cols.message !== null && rows.some((r) => String(r[cols.message] ?? '').trim())) {
      throw new Error('Bulk mode sends one MESSAGE_TEMPLATE to everyone, but this CSV has per-row text in its ' +
        '"message" column. Use SEND_MODE=single for unique messages per row, or remove the message column.');
    }
    if (!cfg.messageTemplate) throw new Error('Bulk mode needs MESSAGE_TEMPLATE, e.g. "Hi {{name}}, your order {{order_id}} is ready."');
    cols.message = null;
    liquid = toLiquid(cfg.messageTemplate);
    cfg.bulkText = liquid.text;
  }
  if (cols.message === null) {
    if (!cfg.messageTemplate) throw new Error('No "message" column in the CSV and MESSAGE_TEMPLATE is not set');
    const unknown = [...cfg.messageTemplate.matchAll(/\{\{\s*([\w ]+?)\s*\}\}/g)]
      .map((m) => m[1].toLowerCase())
      .filter((k) => !header.includes(k));
    if (unknown.length) throw new Error(`MESSAGE_TEMPLATE references unknown columns: ${unknown.join(', ')}`);
  }

  const writer = new CsvWriter(cfg.csvFile, csv, cols.status);
  if (cols.addManagedHeaders && !args.dryRun) {
    csv.rawHeader.push(...MANAGED_COLUMNS);
    console.log(`Adding status columns starting at column ${columnLetter(cols.status)}`);
  }

  // Recover results from a previous run that died before writing them to the CSV.
  fs.mkdirSync(cfg.journalDir, { recursive: true });
  const journalFile = path.join(cfg.journalDir, `${path.basename(cfg.csvFile).replace(/[^\w.-]/g, '_')}.jsonl`);
  const replay = Journal.replay(journalFile);

  const eligible = new Set(['', 'PENDING', STATUS.RETRY]);
  if (args.retryFailed) eligible.add(STATUS.FAILED);
  if (args.retryUncertain) eligible.add(STATUS.UNCERTAIN);

  const jobs = [];
  const awaiting = new Map(); // bulk operation ID -> rows submitted in it, still without a final result
  const skipped = {};
  let recovered = 0;
  let invalid = 0;

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const row = i + 2;
    if (r.every((v) => v === '' || v == null)) continue;

    const phone = normalizePhone(r[cols.phone], cfg.defaultCountryCode);
    let status = String(r[cols.status] ?? '').trim().toUpperCase();
    let sid = String(r[cols.status + 1] ?? '').trim();
    let prevAttempts = Number(r[cols.attempts]) || 0;

    const event = replay.get(row);
    if (event && event.phone === phone) {
      if (event.t === 'result') {
        writer.set(row, event.values);
        [status, sid, prevAttempts] = event.values;
        recovered++;
      } else if (event.t === 'attempt') {
        // Process died with this request in flight: it may have been sent.
        prevAttempts += 1;
        status = STATUS.UNCERTAIN;
        writer.set(row, managedValues(status, '', prevAttempts, 'run interrupted mid-request; check Twilio logs before resending'));
        recovered++;
      }
    }

    if (status === STATUS.SUBMITTED && sid && phone) {
      // Accepted in an earlier bulk request; fetch its result instead of resending.
      if (!awaiting.has(sid)) awaiting.set(sid, []);
      awaiting.get(sid).push({ row, phone, prevAttempts });
      continue;
    }
    if (!eligible.has(status)) {
      skipped[status] = (skipped[status] ?? 0) + 1;
      continue;
    }
    if (!phone) {
      writer.set(row, managedValues(STATUS.FAILED, '', prevAttempts, `invalid phone number: ${r[cols.phone] ?? ''}`));
      invalid++;
      continue;
    }
    const message = cols.message !== null ? r[cols.message] : '';
    const body = message ? String(message) : renderTemplate(cfg.messageTemplate, header, r);
    if (!body.trim()) {
      writer.set(row, managedValues(STATUS.FAILED, '', prevAttempts, 'empty message body'));
      invalid++;
      continue;
    }
    const job = { row, phone, body, prevAttempts };
    if (liquid) job.variables = bulkVariables(liquid, header, r);
    if (jobs.length < args.limit) jobs.push(job);
  }

  const awaitingRows = [...awaiting.values()].reduce((n, list) => n + list.length, 0);
  console.log(
    `Mode: ${cfg.sendMode === 'bulk' ? 'personalised bulk' : 'unique per row'} | rows: ${rows.length} | to send: ${jobs.length} | invalid: ${invalid} | ` +
      `recovered from journal: ${recovered}` +
      (awaitingRows ? ` | SUBMITTED awaiting result: ${awaitingRows} in ${awaiting.size} operation(s)` : ''),
  );
  if (Object.keys(skipped).length) console.log('Skipped by status:', skipped);

  if (args.dryRun) {
    for (const job of jobs.slice(0, 3)) console.log(`  row ${job.row} -> ${job.phone}: ${job.body}`);
    if (cfg.sendMode === 'bulk') {
      const chunks = buildChunks(jobs, cfg);
      console.log(`  Liquid template sent to Twilio: ${cfg.bulkText}`);
      if (jobs[0]) console.log(`  variables for row ${jobs[0].row}: ${JSON.stringify(jobs[0].variables)}`);
      console.log(`  ${chunks.length} bulk request(s), largest ${Math.max(0, ...chunks.map((c) => c.length))} recipients` +
        (cfg.bulkFrom ? ` | from ${JSON.stringify(cfg.bulkFrom)}` : ' | no sender set: Twilio uses the account default'));
    }
    console.log('Dry run: nothing sent, CSV not modified.');
    return;
  }

  // Persist recovered/invalid rows, then start a fresh journal for this run.
  await writer.flush({ force: cols.addManagedHeaders });
  if (fs.existsSync(journalFile)) fs.renameSync(journalFile, `${journalFile}.replayed-${Date.now()}`);
  if (!jobs.length && !awaiting.size) return;

  const journal = new Journal(journalFile);
  const stats = {
    requests: 0, throttled: 0,
    [STATUS.SENT]: 0, [STATUS.FAILED]: 0, [STATUS.RETRY]: 0, [STATUS.UNCERTAIN]: 0, [STATUS.SUBMITTED]: 0,
  };
  const ctx = {
    cfg,
    journal,
    stats,
    limiter: new RateLimiter(cfg.maxMps, cfg.minMps),
    stopping: false,
    fatal: null,
    abort(reason) {
      if (!this.fatal) {
        this.fatal = reason;
        console.error(`\nStopping run: ${reason}`);
      }
      this.stopping = true;
    },
  };

  // Records a row's new state: journal first, then the CSV buffer.
  const resultRows = new Set();
  const record = ({ job, status, sid, error, attempts }) => {
    const total = job.prevAttempts + (attempts ?? job.tries ?? 0);
    job.prevAttempts = total;
    job.tries = 0;
    const values = managedValues(status, sid, total, error);
    journal.write({ t: 'result', row: job.row, phone: job.phone, values });
    writer.set(job.row, values);
    if (job.submitted) stats.SUBMITTED--;
    job.submitted = status === STATUS.SUBMITTED;
    stats[status]++;
    resultRows.add(job.row);
  };

  process.on('SIGINT', () => {
    if (ctx.stopping) process.exit(130); // second Ctrl-C: journal has everything
    console.log('\nFinishing in-flight requests and saving status (Ctrl-C again to force)...');
    ctx.stopping = true;
  });

  const started = Date.now();
  const flushTimer = setInterval(() => writer.flush().catch((err) => console.error(`CSV write failed, will retry: ${err.message}`)), cfg.flushIntervalMs);
  const progressTimer = setInterval(() => {
    const elapsed = (Date.now() - started) / 1000;
    const rate = cfg.sendMode === 'bulk' ? '' : ` | rate ${ctx.limiter.rate.toFixed(1)}/s (avg ${(stats.SENT / elapsed).toFixed(1)}/s)`;
    console.log(
      `[${elapsed.toFixed(0)}s] ${resultRows.size}/${jobs.length + awaitingRows} | sent ${stats.SENT} submitted ${stats.SUBMITTED} ` +
        `failed ${stats.FAILED} retry ${stats.RETRY} uncertain ${stats.UNCERTAIN} | 429s ${stats.throttled}${rate} | unsaved ${writer.pending.size}`,
    );
  }, 10_000);

  if (cfg.sendMode === 'bulk') await runBulk(jobs, awaiting, ctx, record);
  else await runSingle(jobs, ctx, record);

  clearInterval(progressTimer);
  clearInterval(flushTimer);
  let saved = false;
  for (let i = 0; i < 5 && !saved; i++) {
    try {
      await writer.flush();
      saved = writer.pending.size === 0;
    } catch (err) {
      console.error(`Final CSV write failed (${err.message}), retrying...`);
      await sleep(5_000);
    }
  }
  journal.close();
  if (saved) fs.renameSync(journalFile, `${journalFile}.done-${Date.now()}`);
  else console.error(`Could not save all statuses to ${cfg.csvFile}. They are in ${journalFile} and will be applied on the next run.`);

  const secs = (Date.now() - started) / 1000;
  const notAttempted = jobs.filter((job) => !resultRows.has(job.row)).length;
  const stillSubmitted = [...awaiting.values()].reduce((n, list) => n + list.length, 0);
  console.log(
    `\nDone in ${secs.toFixed(0)}s: sent ${stats.SENT}, failed ${stats.FAILED}, retry ${stats.RETRY}, ` +
      `uncertain ${stats.UNCERTAIN}, awaiting result ${stillSubmitted}, 429s ${stats.throttled}, not attempted ${notAttempted}`,
  );
  if (stats.RETRY || notAttempted) console.log('Re-run the script to continue with RETRY / unsent rows.');
  if (stillSubmitted) console.log('Some bulk operations are still processing. Re-run later to record their results (nothing is resent).');
  if (ctx.fatal) process.exitCode = 1;
}

async function runSingle(jobs, ctx, record) {
  const { cfg } = ctx;
  let next = 0;
  let consecutiveFailures = 0;
  const worker = async () => {
    while (!ctx.stopping && next < jobs.length) {
      const job = jobs[next++];
      const result = await sendOne(job, ctx);
      if (!result) continue;
      record({ job, ...result });

      if (result.status === STATUS.SENT) consecutiveFailures = 0;
      else if (result.status !== STATUS.RETRY && ++consecutiveFailures >= cfg.maxConsecutiveFailures) {
        ctx.abort(`${consecutiveFailures} consecutive failures, last: ${result.error}`);
      }
    }
  };
  await Promise.all(Array.from({ length: Math.min(cfg.concurrency, jobs.length) }, worker));
}

// Submits chunks (a few requests in parallel), then polls each operation until
// it completes and records every row's final result. `awaiting` starts with
// operations left SUBMITTED by earlier runs; whatever is still processing at
// the end stays in it.
async function runBulk(jobs, awaiting, ctx, record) {
  const { cfg } = ctx;
  const chunks = buildChunks(jobs, cfg);
  if (chunks.length) console.log(`Submitting ${jobs.length} messages in ${chunks.length} bulk request(s)`);

  let next = 0;
  const worker = async () => {
    while (!ctx.stopping && next < chunks.length) {
      const index = next++;
      const { operationId, results } = await submitChunk(chunks[index], ctx);
      for (const result of results) record(result);
      const submitted = results.filter((r) => r.status === STATUS.SUBMITTED).map((r) => r.job);
      if (operationId) {
        awaiting.set(operationId, submitted);
        console.log(`  request ${index + 1}/${chunks.length}: ${submitted.length} accepted as ${operationId}` +
          (results.length > submitted.length ? `, ${results.length - submitted.length} rejected` : ''));
      }
    }
  };
  await Promise.all(Array.from({ length: Math.min(cfg.bulkConcurrency, chunks.length) }, worker));

  const deadline = Date.now() + cfg.bulkMaxWaitMs;
  while (awaiting.size && !ctx.stopping) {
    for (const [operationId, opJobs] of awaiting) {
      if (ctx.stopping) break;
      let result;
      try {
        result = await fetchOperationResults(operationId, ctx);
      } catch (err) {
        if (err.status === 404) {
          for (const job of opJobs) record({ job, status: STATUS.UNCERTAIN, sid: operationId, error: `operation not found: ${err.message}`, attempts: 0 });
          awaiting.delete(operationId);
        } else console.error(`Could not check ${operationId}, will retry: ${err.message}`);
        continue;
      }
      if (!result.done) continue;
      const resolved = resolveOperation(opJobs, result);
      for (const r of resolved) record({ ...r, attempts: 0 });
      awaiting.delete(operationId);
      const failed = resolved.filter((r) => r.status === STATUS.FAILED).length;
      console.log(`  ${operationId} ${result.status}: ${resolved.length - failed} sent, ${failed} failed`);
    }
    if (!awaiting.size) break;
    if (Date.now() > deadline) {
      console.log(`${awaiting.size} operation(s) still processing after ${cfg.bulkMaxWaitMs / 1000}s.`);
      break;
    }
    await sleep(cfg.bulkPollMs);
  }
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) {
  main().catch((err) => {
    console.error(err.message ?? err);
    process.exit(1);
  });
}
