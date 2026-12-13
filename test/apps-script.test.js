// Runs apps-script/Code.gs inside a Node vm with in-memory fakes of the Apps
// Script services it uses (SpreadsheetApp, UrlFetchApp, PropertiesService...).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
import { parseCsv } from '../send-sms.js';

const source = fs.readFileSync(new URL('../apps-script/Code.gs', import.meta.url), 'utf8');

function makeSheet(grid) {
  const cell = (r, c) => grid[r]?.[c] ?? '';
  const width = () => Math.max(...grid.map((r) => r.length));
  return {
    grid,
    getDataRange: () => ({
      getValues: () => grid.map((r) => Array.from({ length: width() }, (_, c) => (r[c] === undefined ? '' : r[c]))),
      getDisplayValues: () => grid.map((r) => Array.from({ length: width() }, (_, c) => String(cell(grid.indexOf(r), c)))),
    }),
    getRange: (row, col, numRows, numCols) => ({
      setValues(values) {
        assert.equal(values.length, numRows);
        for (let i = 0; i < numRows; i++) {
          assert.equal(values[i].length, numCols);
          grid[row - 1 + i] ??= [];
          for (let j = 0; j < numCols; j++) grid[row - 1 + i][col - 1 + j] = values[i][j];
        }
      },
    }),
  };
}

function load({ grid, props = {}, fetchAll, fetch }) {
  const sheet = makeSheet(grid);
  const store = { ...props };
  const triggers = [];
  const sleeps = [];
  const requests = [];
  const toasts = [];
  const ctx = {
    console: { log() {} },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({ getSheets: () => [sheet], getSheetByName: () => sheet, toast: (m) => toasts.push(m) }),
      flush() {},
      getUi: () => ({ alert() {}, ButtonSet: { OK: 1 } }),
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperties: () => ({ ...store }),
        getProperty: (k) => store[k] ?? null,
        setProperty: (k, v) => (store[k] = String(v)),
        deleteProperty: (k) => delete store[k],
      }),
    },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: (t) => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: (handler) => ({
        timeBased: () => ({
          after: (ms) => ({ create: () => triggers.push({ handler, ms, getHandlerFunction: () => handler }) }),
        }),
      }),
    },
    UrlFetchApp: {
      fetch(url, opts = {}) {
        requests.push({ url, ...opts });
        const r = fetch(url, opts);
        return {
          getResponseCode: () => r.status,
          getContentText: () => (r.body === undefined ? '' : JSON.stringify(r.body)),
          getHeaders: () => r.headers ?? {},
        };
      },
      fetchAll(reqs) {
        requests.push(...reqs);
        return fetchAll(reqs).map((r) => ({
          getResponseCode: () => r.status,
          getContentText: () => JSON.stringify(r.body ?? {}),
          getHeaders: () => r.headers ?? {},
        }));
      },
    },
    Utilities: { sleep: (ms) => sleeps.push(ms), base64Encode: (s) => Buffer.from(s).toString('base64') },
  };
  vm.createContext(ctx);
  vm.runInContext(source, ctx);
  return { ctx, sheet, store, triggers, sleeps, requests, toasts };
}

const TWILIO = {
  TWILIO_ACCOUNT_SID: 'AC123',
  TWILIO_AUTH_TOKEN: 'secret',
  TWILIO_MESSAGING_SERVICE_SID: 'MG123',
  DEFAULT_COUNTRY_CODE: '61',
  MESSAGE_TEMPLATE: 'Hi {{name}}, order {{order_id}} is ready.',
  BATCH_SIZE: '2',
  MIN_BATCH_SIZE: '1',
  SEND_MODE: 'single',
};

const readGrid = (name) => parseCsv(fs.readFileSync(new URL(`../${name}`, import.meta.url), 'utf8'));
const uniqueGrid = () => readGrid('recipients-unique-template.csv');
const bulkGrid = () => readGrid('recipients-bulk-template.csv');

const decode = (payload) => Object.fromEntries(new URLSearchParams(payload));

test('sends every row of the CSV template and writes statuses', () => {
  let n = 0;
  const env = load({
    grid: uniqueGrid(),
    props: TWILIO,
    fetchAll: (reqs) => reqs.map(() => ({ status: 201, body: { sid: `SM${++n}` } })),
  });
  env.ctx.startSending();
  const rows = env.sheet.grid.slice(1);
  assert.deepEqual(rows.map((r) => r[3]), ['SENT', 'SENT', 'SENT', 'SENT']);
  assert.deepEqual(rows.map((r) => r[4]), ['SM1', 'SM2', 'SM3', 'SM4']);
  assert.deepEqual(rows.map((r) => r[5]), [1, 1, 1, 1]);
  const bodies = env.requests.map((r) => decode(r.payload));
  assert.equal(bodies[0].To, '+61491570006');
  assert.equal(bodies[1].To, '+61491570156');
  assert.match(bodies[0].Body, /^Hi Sam, your order 100001/); // each row's own message
  assert.match(bodies[2].Body, /^Jordan, we couldn't take payment/);
  assert.equal(bodies[0].MessagingServiceSid, 'MG123');
  assert.equal(env.requests[0].headers.Authorization, 'Basic ' + Buffer.from('AC123:secret').toString('base64'));
  assert.equal(env.store.BULK_SMS_RUN, undefined, 'run cleared when finished');
  assert.equal(env.triggers.length, 0);

  // A second run sends nothing: every row is SENT.
  env.ctx.startSending();
  assert.equal(env.requests.length, 4);
});

test('retries 429s with backoff and smaller batches', () => {
  let call = 0;
  const env = load({
    grid: uniqueGrid(),
    props: TWILIO,
    fetchAll: (reqs) => {
      call++;
      return reqs.map((_, i) =>
        call === 1 && i === 1
          ? { status: 429, body: { code: 20429, message: 'Too Many Requests' }, headers: { 'Retry-After': '2' } }
          : { status: 201, body: { sid: `SM${call}${i}` } },
      );
    },
  });
  env.ctx.startSending();
  assert.deepEqual(env.sheet.grid.slice(1).map((r) => r[3]), ['SENT', 'SENT', 'SENT', 'SENT']);
  assert.equal(env.sheet.grid[2][5], 2, 'throttled row took two attempts');
  assert.ok(env.sleeps[0] >= 2000, 'honours Retry-After');
  assert.equal(env.requests.length, 5);
});

test('permanent errors FAIL, 5xx are UNCERTAIN, and neither is resent', () => {
  const env = load({
    grid: uniqueGrid(),
    props: TWILIO,
    fetchAll: (reqs) =>
      reqs.map((r) => {
        const to = decode(r.payload).To;
        if (to.endsWith('006')) return { status: 400, body: { code: 21211, message: 'Invalid To' } };
        if (to.endsWith('156')) return { status: 502, body: {} };
        return { status: 201, body: { sid: 'SMx' } };
      }),
  });
  env.ctx.startSending();
  assert.deepEqual(env.sheet.grid.slice(1).map((r) => r[3]), ['FAILED', 'UNCERTAIN', 'SENT', 'SENT']);
  env.ctx.startSending();
  assert.equal(env.requests.length, 4);
  env.ctx.startSendingRetryFailed();
  assert.equal(env.requests.length, 5);
});

test('auth failure stops the run', () => {
  const env = load({
    grid: uniqueGrid(),
    props: TWILIO,
    fetchAll: (reqs) => reqs.map(() => ({ status: 401, body: { code: 20003, message: 'Authenticate' } })),
  });
  env.ctx.startSending();
  assert.equal(env.requests.length, 2, 'only the first batch is sent');
  assert.equal(env.store.BULK_SMS_RUN, undefined);
  assert.match(env.store.BULK_SMS_LAST_RESULT, /stopped: HTTP 401 code 20003/);
});

test('rows left SENDING by a dead execution become UNCERTAIN, not resent', () => {
  const grid = uniqueGrid();
  grid[1][3] = 'SENDING';
  const env = load({ grid, props: TWILIO, fetchAll: (reqs) => reqs.map(() => ({ status: 201, body: { sid: 'SM' } })) });
  env.ctx.startSending();
  assert.equal(env.sheet.grid[1][3], 'UNCERTAIN');
  assert.equal(env.requests.length, 3);
});

test('pauses near the time limit and schedules a continuation trigger', () => {
  const env = load({
    grid: uniqueGrid(),
    props: { ...TWILIO, MAX_RUNTIME_SECONDS: '-1' },
    fetchAll: (reqs) => reqs.map(() => ({ status: 201, body: { sid: 'SM' } })),
  });
  env.ctx.startSending();
  assert.equal(env.requests.length, 0);
  assert.equal(env.triggers.length, 1);
  assert.equal(env.triggers[0].handler, 'continueSending');
  assert.ok(env.store.BULK_SMS_RUN, 'run still active');

  env.store.MAX_RUNTIME_SECONDS = '240';
  env.ctx.continueSending();
  assert.equal(env.requests.length, 4);
  assert.equal(env.triggers.length, 0);
});

test('fetchAll exception marks the batch UNCERTAIN; quota error schedules resume', () => {
  const env = load({
    grid: uniqueGrid(),
    props: TWILIO,
    fetchAll: () => {
      throw new Error('Service invoked too many times for one day: urlfetch.');
    },
  });
  env.ctx.startSending();
  assert.deepEqual(env.sheet.grid.slice(1).map((r) => r[3]), ['UNCERTAIN', 'UNCERTAIN', '', '']);
  assert.equal(env.triggers.length, 1);
  assert.equal(env.triggers[0].ms, 24 * 3600 * 1000);
});

test('adds managed headers, rejects numeric phones that lost their leading 0', () => {
  const grid = [
    ['Phone', 'Name', 'Message'],
    [491570006, 'Lost zero', 'hi'],
    [61491570006, 'E.164 as number', 'hi'],
    ['not a number', 'Bad', 'hi'],
  ];
  const env = load({ grid, props: TWILIO, fetchAll: (reqs) => reqs.map(() => ({ status: 201, body: { sid: 'SM' } })) });
  env.ctx.startSending();
  assert.deepEqual(env.sheet.grid[0], ['Phone', 'Name', 'Message', 'status', 'message_sid', 'attempts', 'last_error', 'updated_at']);
  assert.equal(env.sheet.grid[1][3], 'FAILED');
  assert.match(env.sheet.grid[1][6], /leading 0/);
  assert.equal(env.sheet.grid[2][3], 'SENT');
  assert.equal(env.sheet.grid[3][3], 'FAILED');
  assert.equal(env.requests.length, 1);
});

// ---------------------------------------------------------------------------
// Bulk mode (Twilio Bulk Messaging API)
// ---------------------------------------------------------------------------

const BULK = {
  ...TWILIO,
  SEND_MODE: 'bulk',
  TWILIO_FROM: '+61400000000',
  BULK_POLL_SECONDS: '0',
  MESSAGE_TEMPLATE: 'Hi {{name}}, order {{ Order_ID }} is ready at {{store}}.',
};

// Fake comms API: POST creates an operation that completes after `pollsToComplete` polls.
function fakeComms({ pollsToComplete = 1, onPost } = {}) {
  const ops = new Map();
  let n = 0;
  return (url, opts) => {
    const u = new URL(url);
    if (opts.method === 'post') {
      const body = JSON.parse(opts.payload);
      const custom = onPost?.(body);
      if (custom) return custom;
      const id = `comms_operation_${++n}`;
      ops.set(id, {
        polls: 0,
        messages: body.to.map((t, i) => ({ id: `comms_message_${n}_${i}`, status: t.address.endsWith('157') ? 'UNDELIVERED' : 'QUEUED', to: [{ address: t.address }] })),
      });
      return { status: 202, headers: { operationId: id } };
    }
    const m = u.pathname.match(/\/Operations\/(.+)$/);
    if (m) {
      const op = ops.get(m[1]);
      if (!op) return { status: 404, body: { errors: [{ code: 20404 }] } };
      return { status: 200, body: { id: m[1], status: ++op.polls >= pollsToComplete ? 'COMPLETED' : 'PROCESSING' } };
    }
    const op = ops.get(u.searchParams.get('operationId'));
    return { status: 200, body: { messages: op.messages, pagination: { next: null } } };
  };
}

test('bulk: one request for the whole sheet, results recorded per row', () => {
  const env = load({ grid: bulkGrid(), props: BULK, fetch: fakeComms() });
  env.ctx.startSending();
  const posts = env.requests.filter((r) => r.method === 'post');
  assert.equal(posts.length, 1);
  const body = JSON.parse(posts[0].payload);
  assert.equal(posts[0].url, 'https://comms.twilio.com/v1/Messages');
  assert.equal(posts[0].contentType, 'application/json');
  assert.deepEqual(body.from, { address: '+61400000000', channel: 'SMS' });
  assert.deepEqual(body.content, { text: 'Hi {{name}}, order {{order_id}} is ready at {{store}}.' });
  assert.deepEqual(body.to.map((t) => t.address), ['+61491570006', '+61491570156', '+61491570157', '+61491570158']);
  assert.deepEqual(body.to[2].variables, { name: 'Jordan', order_id: '100003', store: 'Parramatta' });
  assert.match(body.tags.batch, /^b[a-z0-9]+$/);
  const rows = env.sheet.grid.slice(1);
  assert.deepEqual(rows.map((r) => r[4]), ['SENT', 'SENT', 'FAILED', 'SENT']);
  assert.deepEqual(rows.map((r) => r[5]), ['comms_message_1_0', 'comms_message_1_1', 'comms_message_1_2', 'comms_message_1_3']);
  assert.match(rows[2][7], /UNDELIVERED/);
  assert.equal(env.store.BULK_SMS_RUN, undefined);
  assert.equal(env.triggers.length, 0);
});

test('bulk: rows stay SUBMITTED while processing and are resolved by the next execution', () => {
  const env = load({ grid: bulkGrid(), props: { ...BULK, MAX_RUNTIME_SECONDS: '0', BULK_POLL_SECONDS: '1' }, fetch: fakeComms({ pollsToComplete: 2 }) });
  env.ctx.startSending();
  assert.deepEqual(env.sheet.grid.slice(1).map((r) => r[4]), ['SUBMITTED', 'SUBMITTED', 'SUBMITTED', 'SUBMITTED']);
  assert.equal(env.sheet.grid[1][5], 'comms_operation_1');
  assert.equal(env.triggers.length, 1);

  env.ctx.continueSending();
  assert.deepEqual(env.sheet.grid.slice(1).map((r) => r[4]), ['SENT', 'SENT', 'FAILED', 'SENT']);
  assert.equal(env.requests.filter((r) => r.method === 'post').length, 1, 'never resent');
  assert.equal(env.triggers.length, 0);
});

test('bulk: invalid recipients are FAILED and the rest resent; chunks respect BULK_CHUNK_SIZE', () => {
  let first = true;
  const env = load({
    grid: bulkGrid(),
    props: { ...BULK, BULK_CHUNK_SIZE: '3' },
    fetch: fakeComms({
      onPost: (body) => {
        if (!first) return null;
        first = false;
        return { status: 400, body: { errors: [{ code: 21211, message: 'Invalid To', context: '$.to[1].address' }] } };
      },
    }),
  });
  env.ctx.startSending();
  const posts = env.requests.filter((r) => r.method === 'post').map((r) => JSON.parse(r.payload).to.length);
  assert.deepEqual(posts, [3, 2, 1]);
  const rows = env.sheet.grid.slice(1);
  assert.deepEqual(rows.map((r) => r[4]), ['SENT', 'FAILED', 'FAILED', 'SENT']);
  assert.match(rows[1][7], /21211/);
  assert.equal(rows[0][6], 2, 'resent row counts both attempts');
});

test('bulk: 429 is retried, 500 makes the chunk UNCERTAIN with a lookup hint, 401 stops', () => {
  let posts = 0;
  let env = load({
    grid: bulkGrid(),
    props: BULK,
    fetch: fakeComms({ onPost: () => (++posts === 1 ? { status: 429, headers: { 'Retry-After': '1' } } : null) }),
  });
  env.ctx.startSending();
  assert.deepEqual(env.sheet.grid.slice(1).map((r) => r[4]), ['SENT', 'SENT', 'FAILED', 'SENT']);
  assert.ok(env.sleeps.includes(1000));

  env = load({ grid: bulkGrid(), props: BULK, fetch: fakeComms({ onPost: () => ({ status: 500, body: { errors: [{ code: 20500 }] } }) }) });
  env.ctx.startSending();
  const rows = env.sheet.grid.slice(1);
  assert.deepEqual(rows.map((r) => r[4]), ['UNCERTAIN', 'UNCERTAIN', 'UNCERTAIN', 'UNCERTAIN']);
  assert.match(rows[0][7], /tags=batch:b/);
  assert.match(rows[0][5], /^batch:b/);
  env.ctx.startSending();
  assert.equal(env.requests.filter((r) => r.method === 'post').length, 1, 'UNCERTAIN not resent');

  env = load({ grid: bulkGrid(), props: BULK, fetch: fakeComms({ onPost: () => ({ status: 401, body: { errors: [{ code: 20003 }] } }) }) });
  env.ctx.startSending();
  assert.deepEqual(env.sheet.grid.slice(1).map((r) => r[4]), ['RETRY', 'RETRY', 'RETRY', 'RETRY']);
  assert.equal(env.store.BULK_SMS_RUN, undefined);
  assert.match(env.store.BULK_SMS_LAST_RESULT, /stopped: HTTP 401/);
});

test('bulk: duplicate phone numbers go in separate requests', () => {
  const grid = bulkGrid();
  grid.push(['0491 570 006', 'Sam again', '100005', 'Newtown', '', '', '', '', '']);
  const env = load({ grid, props: BULK, fetch: fakeComms() });
  env.ctx.startSending();
  const posts = env.requests.filter((r) => r.method === 'post').map((r) => JSON.parse(r.payload).to.length);
  assert.deepEqual(posts, [4, 1]);
  assert.deepEqual(env.sheet.grid.slice(1).map((r) => r[4]), ['SENT', 'SENT', 'FAILED', 'SENT', 'SENT']);
  assert.equal(env.sheet.grid[5][5], 'comms_message_2_0');
});

test('bulk: rejects a sheet with per-row message text (that is the unique-per-row version)', () => {
  const env = load({ grid: uniqueGrid(), props: BULK, fetch: fakeComms() });
  assert.throws(() => env.ctx.startSending(), /SEND_MODE=single/);
  assert.equal(env.requests.length, 0);
});

test('bulk: needs MESSAGE_TEMPLATE', () => {
  const env = load({ grid: bulkGrid(), props: { ...BULK, MESSAGE_TEMPLATE: '' }, fetch: fakeComms() });
  assert.throws(() => env.ctx.startSending(), /needs Script Property MESSAGE_TEMPLATE/);
});
