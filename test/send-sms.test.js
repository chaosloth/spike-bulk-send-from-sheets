import { test, beforeEach, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import {
  STATUS,
  CsvWriter,
  RateLimiter,
  buildChunks,
  bulkPayload,
  bulkVariables,
  classifyBulkSubmit,
  classifyResponse,
  fetchOperationResults,
  resolveOperation,
  submitChunk,
  columnLetter,
  loadConfig,
  normalizePhone,
  parseCsv,
  parseRetryAfter,
  readCsv,
  renderTemplate,
  resolveColumns,
  sendOne,
  toCsv,
  toLiquid,
} from '../send-sms.js';

const cfg = loadConfig({
  TWILIO_ACCOUNT_SID: 'AC123',
  TWILIO_AUTH_TOKEN: 'secret',
  TWILIO_MESSAGING_SERVICE_SID: 'MG123',
  BASE_BACKOFF_MS: '1',
  MAX_BACKOFF_MS: '5',
  MAX_ATTEMPTS: '4',
  MAX_MPS: '10000',
  TWILIO_FROM: '+61400000000',
});

const realFetch = globalThis.fetch;
let calls;

function mockFetch(responses) {
  calls = [];
  globalThis.fetch = async (url, init) => {
    const body = typeof init.body === 'string' ? JSON.parse(init.body) : init.body ? Object.fromEntries(init.body) : undefined;
    calls.push({ url: String(url), method: init.method, body });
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

const tmpCsv = (text) => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'sms-csv-'));
  const file = path.join(dir, 'list.csv');
  fs.writeFileSync(file, text);
  return file;
};

test('parseCsv handles quotes, embedded commas/newlines, CRLF and BOM', () => {
  const text = '\ufeffphone,message\r\n0491 570 006,"Hi, ""Sam""\nline 2"\r\n+61491570156,plain\r\n';
  assert.deepEqual(parseCsv(text), [
    ['phone', 'message'],
    ['0491 570 006', 'Hi, "Sam"\nline 2'],
    ['+61491570156', 'plain'],
  ]);
  assert.deepEqual(parseCsv('a,b\n1,'), [['a', 'b'], ['1', '']]);
  assert.throws(() => parseCsv('a\n"open'), /unterminated/);
});

test('toCsv round-trips through parseCsv', () => {
  const records = [['phone', 'message'], ['+61491570006', 'He said "hi", then\nleft'], ['x', '']];
  assert.deepEqual(parseCsv(toCsv(records)), records);
});

for (const name of ['recipients-bulk-template.csv', 'recipients-unique-template.csv']) {
  test(`repo CSV template ${name} is valid for the script`, () => {
    const csv = readCsv(new URL(`../${name}`, import.meta.url).pathname);
    const cols = resolveColumns(csv.header);
    assert.equal(cols.addManagedHeaders, false);
    assert.ok(csv.rows.length > 0);
    for (const r of csv.rows) assert.ok(normalizePhone(r[cols.phone], '61'), `bad phone ${r[cols.phone]}`);
    if (name.includes('unique')) for (const r of csv.rows) assert.ok(r[cols.message].trim(), 'every row has its own message');
    else assert.equal(cols.message, null, 'bulk template has no per-row message column');
  });
}

test('toLiquid maps template placeholders to per-recipient variables', () => {
  const liquid = toLiquid('Hi {{ Name }}, order {{order_id}} at {{Store Name}}. {{name}}!');
  assert.equal(liquid.text, 'Hi {{name}}, order {{order_id}} at {{store_name}}. {{name}}!');
  assert.deepEqual(liquid.vars, [
    { name: 'name', column: 'name' },
    { name: 'order_id', column: 'order_id' },
    { name: 'store_name', column: 'store name' },
  ]);
  assert.deepEqual(bulkVariables(liquid, ['phone', 'store name', 'name'], ['+61', 'Bondi', 'Sam']),
    { name: 'Sam', order_id: '', store_name: 'Bondi' });
  assert.throws(() => toLiquid('{% if x %}hi{% endif %}'), /\{%/);
});

test('CsvWriter updates rows in place and preserves other columns', async () => {
  const file = tmpCsv('Phone,Message\r\n0491 570 006,"Hi, Sam"\r\n0491 570 156,Yo\r\n');
  const csv = readCsv(file);
  const cols = resolveColumns(csv.header);
  assert.ok(cols.addManagedHeaders);
  csv.rawHeader.push('status', 'message_sid', 'attempts', 'last_error', 'updated_at');
  const writer = new CsvWriter(file, csv, cols.status);
  writer.set(3, ['SENT', 'SM1', 1, '', 't']);
  assert.equal(writer.pending.size, 1);
  await writer.flush();
  assert.equal(writer.pending.size, 0);
  assert.equal(
    fs.readFileSync(file, 'utf8'),
    'Phone,Message,status,message_sid,attempts,last_error,updated_at\r\n' +
      '0491 570 006,"Hi, Sam"\r\n' +
      '0491 570 156,Yo,SENT,SM1,1,,t\r\n',
  );
  assert.ok(!fs.existsSync(`${file}.tmp`));
});

test('CsvWriter keeps updates when write fails', async () => {
  const file = tmpCsv('phone\n0491 570 006\n');
  const csv = readCsv(file);
  const writer = new CsvWriter(path.join(file, 'missing-dir', 'x.csv'), csv, 1);
  writer.set(2, ['SENT', 'SM1', 1, '', 't']);
  await assert.rejects(writer.flush(), /ENOENT|ENOTDIR/);
  assert.equal(writer.pending.size, 1);
});

// ---------------------------------------------------------------------------
// Bulk Messaging API
// ---------------------------------------------------------------------------

const bulkJobs = (n) => Array.from({ length: n }, (_, i) => ({ row: i + 2, phone: `+6149157${String(i).padStart(4, '0')}`, body: `msg ${i}`, prevAttempts: 0 }));

test('defaults to bulk mode; single mode still needs a sender', () => {
  assert.equal(cfg.sendMode, 'bulk');
  assert.deepEqual(cfg.bulkFrom, { address: '+61400000000', channel: 'SMS' });
  const base = { TWILIO_ACCOUNT_SID: 'AC1', TWILIO_AUTH_TOKEN: 'x' };
  assert.equal(loadConfig(base).bulkFrom, null);
  assert.deepEqual(loadConfig({ ...base, TWILIO_SENDER_POOL_ID: 'comms_senderpool_1' }).bulkFrom,
    { senderPoolId: 'comms_senderpool_1', channels: { filterIn: ['SMS'] } });
  assert.throws(() => loadConfig({ ...base, SEND_MODE: 'single' }), /MESSAGING_SERVICE_SID/);
  assert.throws(() => loadConfig({ ...base, SEND_MODE: 'turbo' }), /SEND_MODE/);
});

test('buildChunks respects size, byte budget and unique phones', () => {
  const jobs = bulkJobs(25);
  assert.deepEqual(buildChunks(jobs, { bulkChunkSize: 10, bulkMaxBytes: 1e9 }).map((c) => c.length), [10, 10, 5]);
  assert.deepEqual(buildChunks(jobs, { bulkChunkSize: 100, bulkMaxBytes: 900 }).map((c) => c.length), [10, 10, 5]);
  const dup = [...bulkJobs(3), { ...bulkJobs(1)[0], row: 99, body: 'second message' }];
  const chunks = buildChunks(dup, { bulkChunkSize: 10, bulkMaxBytes: 1e9 });
  assert.deepEqual(chunks.map((c) => c.map((j) => j.row)), [[2, 3, 4], [99]]);
});

test('bulkPayload sends one template with per-recipient variables', () => {
  const jobs = bulkJobs(2).map((job, i) => ({ ...job, variables: { name: `N${i}` } }));
  const payload = bulkPayload(jobs, { ...cfg, bulkText: 'Hi {{name}}' }, 'btag');
  assert.deepEqual(payload, {
    to: [
      { address: '+61491570000', channel: 'PHONE', variables: { name: 'N0' } },
      { address: '+61491570001', channel: 'PHONE', variables: { name: 'N1' } },
    ],
    content: { text: 'Hi {{name}}' },
    tags: { batch: 'btag' },
    from: { address: '+61400000000', channel: 'SMS' },
  });
});

test('classifyBulkSubmit', () => {
  const h = (map) => (name) => map[name];
  assert.deepEqual(classifyBulkSubmit(202, {}, h({ operationid: 'comms_operation_1' })), { kind: 'accepted', operationId: 'comms_operation_1' });
  assert.equal(classifyBulkSubmit(202, { operationId: 'comms_operation_2' }).operationId, 'comms_operation_2');
  assert.equal(classifyBulkSubmit(202, {}, h({ location: 'https://x/v1/Messages/Operations/comms_operation_3' })).operationId, 'comms_operation_3');
  assert.equal(classifyBulkSubmit(202, {}).kind, 'uncertain');
  assert.equal(classifyBulkSubmit(429, {}, h({ 'retry-after': '3' })).retryAfterMs, 3000);
  assert.equal(classifyBulkSubmit(503, {}).kind, 'throttle');
  const invalid = classifyBulkSubmit(400, { errors: [
    { code: 21614, message: 'not a mobile', context: '$.to[1].address' },
    { code: 21211, message: 'invalid', context: '$.to[3].address' },
  ] });
  assert.equal(invalid.kind, 'invalid');
  assert.deepEqual([...invalid.invalid.keys()], [1, 3]);
  assert.equal(classifyBulkSubmit(400, { errors: [{ code: 21617, context: '$.content.text' }] }).kind, 'fatal');
  assert.equal(classifyBulkSubmit(401, {}).kind, 'fatal');
  assert.equal(classifyBulkSubmit(500, {}).kind, 'uncertain');
});

test('submitChunk: drops invalid recipients, retries 429, then accepts', async () => {
  mockFetch([
    { status: 400, body: { errors: [{ code: 21211, message: 'Invalid To', context: '$.to[1].address' }] } },
    { status: 429, body: { errors: [{ code: 20429 }] }, headers: { 'Retry-After': '0' } },
    { status: 202, body: { operationId: 'comms_operation_A' } },
  ]);
  const ctx = makeCtx();
  const jobs = bulkJobs(3);
  const { operationId, results } = await submitChunk(jobs, ctx);
  assert.equal(operationId, 'comms_operation_A');
  assert.equal(calls.length, 3);
  assert.equal(calls[0].url, 'https://comms.twilio.com/v1/Messages');
  assert.equal(calls[0].body.to.length, 3);
  assert.equal(calls[2].body.to.length, 2);
  assert.equal(calls[0].body.tags.batch, calls[2].body.tags.batch);
  const byRow = Object.fromEntries(results.map((r) => [r.job.row, r]));
  assert.equal(byRow[3].status, STATUS.FAILED);
  assert.match(byRow[3].error, /21211/);
  assert.equal(byRow[2].status, STATUS.SUBMITTED);
  assert.equal(byRow[2].sid, 'comms_operation_A');
  assert.equal(byRow[2].job.tries, 3);
  assert.equal(ctx.stats.throttled, 1);
});

test('submitChunk: 500 or timeout makes the whole chunk UNCERTAIN; 401 aborts', async () => {
  mockFetch([{ status: 500, body: { errors: [{ code: 20500 }] } }]);
  let { results } = await submitChunk(bulkJobs(2), makeCtx());
  assert.deepEqual(results.map((r) => r.status), [STATUS.UNCERTAIN, STATUS.UNCERTAIN]);
  assert.match(results[0].error, /tags=batch:b/);

  mockFetch([new DOMException('timed out', 'TimeoutError')]);
  ({ results } = await submitChunk(bulkJobs(1), makeCtx()));
  assert.equal(results[0].status, STATUS.UNCERTAIN);

  mockFetch([{ status: 401, body: { errors: [{ code: 20003 }] } }]);
  const ctx = makeCtx();
  ({ results } = await submitChunk(bulkJobs(1), ctx));
  assert.equal(results[0].status, STATUS.RETRY);
  assert.ok(ctx.stopping);
});

test('fetchOperationResults waits for completion and pages through messages', async () => {
  mockFetch([{ status: 200, body: { id: 'op', status: 'PROCESSING' } }]);
  assert.deepEqual(await fetchOperationResults('comms_operation_A', makeCtx()), { done: false, status: 'PROCESSING' });

  mockFetch([
    { status: 200, body: { id: 'op', status: 'COMPLETED' } },
    { status: 200, body: { messages: [{ id: 'comms_message_1', status: 'QUEUED', to: [{ address: '+61491570000' }] }], pagination: { next: 'p2' } } },
    { status: 429, body: {}, headers: { 'Retry-After': '0' } },
    { status: 200, body: { messages: [{ id: 'comms_message_2', status: 'UNDELIVERED', to: [{ address: '+61491570001' }] }], pagination: { next: null } } },
  ]);
  const result = await fetchOperationResults('comms_operation_A', makeCtx());
  assert.equal(calls[1].url, 'https://comms.twilio.com/v1/Messages?operationId=comms_operation_A&pageSize=1000');
  assert.match(calls[3].url, /pageToken=p2/);
  const resolved = resolveOperation(bulkJobs(3), result);
  assert.deepEqual(resolved.map((r) => [r.status, r.sid]), [
    [STATUS.SENT, 'comms_message_1'],
    [STATUS.FAILED, 'comms_message_2'],
    [STATUS.FAILED, ''],
  ]);
  assert.match(resolved[2].error, /unaddressable/);
});
