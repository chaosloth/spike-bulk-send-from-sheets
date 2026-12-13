import { test, beforeEach, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import {
  STATUS,
  RateLimiter,
  SheetWriter,
  classifyResponse,
  columnLetter,
  loadConfig,
  normalizePhone,
  parseRetryAfter,
  renderTemplate,
  resolveColumns,
  sendOne,
} from '../send-sms.js';

const cfg = loadConfig({
  SPREADSHEET_ID: 'sheet123',
  TWILIO_ACCOUNT_SID: 'AC123',
  TWILIO_AUTH_TOKEN: 'secret',
  TWILIO_MESSAGING_SERVICE_SID: 'MG123',
  BASE_BACKOFF_MS: '1',
  MAX_BACKOFF_MS: '5',
  MAX_ATTEMPTS: '4',
  MAX_MPS: '10000',
});

const realFetch = globalThis.fetch;
let calls;

function mockFetch(responses) {
  calls = [];
  globalThis.fetch = async (url, init) => {
    calls.push({ url, body: Object.fromEntries(init.body) });
    const next = responses.shift();
    if (next instanceof Error) throw next;
    return new Response(JSON.stringify(next.body ?? {}), { status: next.status, headers: next.headers });
  };
}

function makeCtx() {
  const events = [];
  return {
    cfg,
    limiter: new RateLimiter(cfg.maxMps, cfg.minMps),
    journal: { write: (e) => events.push(e) },
    stats: { requests: 0, throttled: 0 },
    stopping: false,
    fatal: null,
    events,
    abort(reason) {
      this.fatal = reason;
      this.stopping = true;
    },
  };
}

const job = { row: 2, phone: '+61412345678', body: 'hello', prevAttempts: 0 };

beforeEach(() => {
  calls = [];
});
afterEach(() => {
  globalThis.fetch = realFetch;
});

test('retries 429s and succeeds', async () => {
  mockFetch([
    { status: 429, body: { code: 20429, message: 'Too Many Requests' } },
    { status: 429, body: { code: 20429 }, headers: { 'Retry-After': '0' } },
    { status: 201, body: { sid: 'SM1', status: 'accepted' } },
  ]);
  const ctx = makeCtx();
  ctx.limiter.lastCut = -Infinity;
  const result = await sendOne(job, ctx);
  assert.deepEqual(result, { status: STATUS.SENT, sid: 'SM1', error: '', attempts: 3 });
  assert.equal(ctx.stats.throttled, 2);
  assert.equal(calls.length, 3);
  assert.equal(calls[0].body.MessagingServiceSid, 'MG123');
  assert.equal(calls[0].body.To, '+61412345678');
  assert.deepEqual(ctx.events.map((e) => e.t), ['attempt', 'throttled', 'attempt', 'throttled', 'attempt']);
});

test('marks RETRY after exhausting attempts on persistent 429', async () => {
  mockFetch(Array.from({ length: 4 }, () => ({ status: 429, body: { code: 20429 }, headers: { 'Retry-After': '0' } })));
  const result = await sendOne(job, makeCtx());
  assert.equal(result.status, STATUS.RETRY);
  assert.equal(result.attempts, 4);
  assert.match(result.error, /gave up after 4 attempts/);
});

test('permanent 400 is FAILED without retry', async () => {
  mockFetch([{ status: 400, body: { code: 21211, message: "Invalid 'To' Phone Number" } }]);
  const result = await sendOne(job, makeCtx());
  assert.equal(result.status, STATUS.FAILED);
  assert.match(result.error, /21211/);
  assert.equal(calls.length, 1);
});

test('auth failure aborts the run', async () => {
  mockFetch([{ status: 401, body: { code: 20003, message: 'Authenticate' } }]);
  const ctx = makeCtx();
  const result = await sendOne(job, ctx);
  assert.equal(result.status, STATUS.RETRY);
  assert.ok(ctx.stopping);
  assert.match(ctx.fatal, /20003/);
});

test('timeout and 5xx are UNCERTAIN (never auto-resent)', async () => {
  const timeout = new DOMException('timed out', 'TimeoutError');
  mockFetch([timeout]);
  assert.equal((await sendOne(job, makeCtx())).status, STATUS.UNCERTAIN);
  mockFetch([{ status: 502, body: {} }]);
  assert.equal((await sendOne(job, makeCtx())).status, STATUS.UNCERTAIN);
});

test('connection refused is retried', async () => {
  const refused = new TypeError('fetch failed', { cause: { code: 'ECONNREFUSED' } });
  mockFetch([refused, { status: 201, body: { sid: 'SM2' } }]);
  const result = await sendOne(job, makeCtx());
  assert.equal(result.status, STATUS.SENT);
  assert.equal(result.attempts, 2);
});

test('stopping before first attempt leaves row untouched', async () => {
  mockFetch([]);
  const ctx = makeCtx();
  ctx.stopping = true;
  assert.equal(await sendOne(job, ctx), null);
});

test('classifyResponse treats queue-full 21611 as throttle', () => {
  assert.equal(classifyResponse(400, { code: 21611 }).kind, 'throttle');
  assert.equal(classifyResponse(503, {}).kind, 'throttle');
  assert.equal(classifyResponse(400, { code: 21610 }).kind, 'failed');
});

test('rate limiter cuts rate on throttle and respects floor', () => {
  const limiter = new RateLimiter(100, 5);
  limiter.onThrottle();
  assert.equal(limiter.rate, 70);
  limiter.lastCut = 0;
  for (let i = 0; i < 20; i++) {
    limiter.onThrottle();
    limiter.lastCut = 0;
  }
  assert.equal(limiter.rate, 5);
});

test('rate limiter paces requests', async () => {
  const limiter = new RateLimiter(50, 5);
  const start = Date.now();
  for (let i = 0; i < 26; i++) await limiter.take();
  const elapsed = Date.now() - start;
  assert.ok(elapsed >= 450 && elapsed < 800, `expected ~500ms, got ${elapsed}`);
});

test('helpers', () => {
  assert.equal(normalizePhone('0412 345 678', '61'), '+61412345678');
  assert.equal(normalizePhone('61412345678', '61'), '+61412345678');
  assert.equal(normalizePhone('+61 (412) 345-678', ''), '+61412345678');
  assert.equal(normalizePhone('0061412345678', ''), '+61412345678');
  assert.equal(normalizePhone('abc', '61'), null);
  assert.equal(normalizePhone('', '61'), null);
  assert.equal(columnLetter(0), 'A');
  assert.equal(columnLetter(25), 'Z');
  assert.equal(columnLetter(26), 'AA');
  assert.equal(columnLetter(701), 'ZZ');
  assert.equal(renderTemplate('Hi {{Name}}, {{ code }}!', ['name', 'code'], ['Sam', 'X1']), 'Hi Sam, X1!');
  assert.equal(parseRetryAfter('2'), 2000);
  assert.equal(parseRetryAfter(undefined), undefined);
});

test('resolveColumns validates managed column layout', () => {
  const fresh = resolveColumns(['phone', 'name']);
  assert.equal(fresh.status, 2);
  assert.ok(fresh.addManagedHeaders);
  const existing = resolveColumns(['phone', 'message', 'status', 'message_sid', 'attempts', 'last_error', 'updated_at']);
  assert.equal(existing.status, 2);
  assert.equal(existing.message, 1);
  assert.throws(() => resolveColumns(['phone', 'status', 'attempts']), /message_sid/);
  assert.throws(() => resolveColumns(['name']), /phone/);
});

test('SheetWriter merges consecutive rows into ranges', async () => {
  const requests = [];
  const sheets = { spreadsheets: { values: { batchUpdate: async (req) => requests.push(req) } } };
  const writer = new SheetWriter(sheets, { ...cfg, sheetName: "Bob's Sheet" }, 2);
  for (const row of [5, 3, 4, 10]) writer.set(row, [`S${row}`, '', 1, '', 't']);
  await writer.flush();
  const data = requests[0].requestBody.data;
  assert.deepEqual(data.map((d) => d.range), ["'Bob''s Sheet'!C3:G5", "'Bob''s Sheet'!C10:G10"]);
  assert.deepEqual(data[0].values.map((v) => v[0]), ['S3', 'S4', 'S5']);
  assert.equal(writer.pending.size, 0);
});

test('SheetWriter keeps updates when write fails', async () => {
  const err = Object.assign(new Error('bad request'), { response: { status: 400 } });
  const sheets = { spreadsheets: { values: { batchUpdate: async () => { throw err; } } } };
  const writer = new SheetWriter(sheets, cfg, 2);
  writer.set(2, ['SENT', 'SM1', 1, '', 't']);
  await assert.rejects(writer.flush(), /bad request/);
  assert.equal(writer.pending.size, 1);
});
