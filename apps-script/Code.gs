/**
 * Bulk SMS from Google Sheets via Twilio: Apps Script edition (no Node.js).
 *
 * Paste this file into Extensions > Apps Script on the sheet that holds the
 * recipients. It adds a "Bulk SMS" menu to the sheet. It:
 *   - SEND_MODE=bulk (default), personalised bulk: one MESSAGE_TEMPLATE for everyone,
 *     filled in from each row's columns, sent to up to 10,000 recipients per request with
 *     the Twilio Bulk Messaging API. Sheet layout: recipients-bulk-template.csv
 *   - SEND_MODE=single, unique per row: each row's own `message` text, one request per
 *     message, in parallel batches with UrlFetchApp.fetchAll. Sheet layout:
 *     recipients-unique-template.csv
 *   - retries 429/503/21611 with backoff (single mode also halves the batch size while throttled)
 *   - writes a per-row status after every batch, so a run can always be resumed
 *   - stops before the 6-minute execution limit and schedules a trigger to
 *     continue, so it keeps going until every row is done
 *
 * Configuration goes in Project Settings > Script Properties (see README.md).
 * The sheet layouts and statuses match the Node script.
 */

// Columns the script owns. They must sit next to each other, in this order.
// If the sheet has no `status` header they are appended to the header row.
var MANAGED_COLUMNS = ['status', 'message_sid', 'attempts', 'last_error', 'updated_at'];

var STATUS = {
  SENT: 'SENT', // Twilio accepted the message (queued for delivery). Never resent.
  FAILED: 'FAILED', // Permanent rejection (bad number, opted out...). Resent only via "include FAILED".
  RETRY: 'RETRY', // Throttled / not finished. Picked up automatically.
  UNCERTAIN: 'UNCERTAIN', // Request may or may not have reached Twilio. Check logs; resent only via "include UNCERTAIN".
  SENDING: 'SENDING', // Request in flight. Becomes UNCERTAIN if the execution died before writing a result.
  SUBMITTED: 'SUBMITTED', // Bulk mode: accepted in a bulk request (message_sid = operation ID), result not recorded yet. Never resent.
};

var MESSAGE_FAILED_STATUSES = ['FAILED', 'UNDELIVERED', 'CANCELED'];

// 20003 auth, 21212 invalid From, 21606 From not SMS-capable, 21608 trial account.
var FATAL_CODES = [20003, 21212, 21606, 21608];

var RUN_KEY = 'BULK_SMS_RUN'; // Script property holding the active run's options. Deleting it stops the run.
var LAST_RESULT_KEY = 'BULK_SMS_LAST_RESULT';
var CONTINUE_HANDLER = 'continueSending';

// ---------------------------------------------------------------------------
// Menu actions
// ---------------------------------------------------------------------------

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Bulk SMS')
    .addItem('Validate (dry run)', 'dryRun')
    .addItem('Start sending', 'startSending')
    .addItem('Stop sending', 'stopSending')
    .addItem('Show status', 'showStatus')
    .addSeparator()
    .addItem('Start sending (include FAILED rows)', 'startSendingRetryFailed')
    .addItem('Start sending (include UNCERTAIN rows)', 'startSendingRetryUncertain')
    .addToUi();
}

function startSending() {
  startRun_({ retryFailed: false, retryUncertain: false });
}

function startSendingRetryFailed() {
  startRun_({ retryFailed: true, retryUncertain: false });
}

function startSendingRetryUncertain() {
  startRun_({ retryFailed: false, retryUncertain: true });
}

function stopSending() {
  PropertiesService.getScriptProperties().deleteProperty(RUN_KEY);
  deleteContinuationTriggers_();
  SpreadsheetApp.getActiveSpreadsheet().toast('Stopping after the current batch. Rows not yet sent stay eligible for the next run.', 'Bulk SMS', 10);
}

function showStatus() {
  var props = PropertiesService.getScriptProperties();
  var running = props.getProperty(RUN_KEY) ? 'A run is active (it continues automatically via triggers).' : 'No run is active.';
  SpreadsheetApp.getUi().alert('Bulk SMS', running + '\n\nLast execution: ' + (props.getProperty(LAST_RESULT_KEY) || 'none'), SpreadsheetApp.getUi().ButtonSet.OK);
}

function dryRun() {
  var cfg = loadConfig_(false);
  var data = loadSheet_(cfg);
  var plan = planJobs_(data, cfg, { retryFailed: false, retryUncertain: false });
  var lines = [
    'Mode: ' + (cfg.sendMode === 'bulk' ? 'personalised bulk' : 'unique per row') + ' | rows: ' + data.rowCount + ' | to send: ' + plan.jobs.length + ' | invalid: ' + plan.invalid + ' | interrupted (will become UNCERTAIN): ' + plan.recovered,
    'Skipped by status: ' + JSON.stringify(plan.skipped),
    '',
  ];
  plan.jobs.slice(0, 3).forEach(function (job) {
    lines.push('Row ' + job.row + ' -> ' + job.phone + ': ' + job.body);
  });
  if (cfg.sendMode === 'bulk') {
    var chunks = buildChunks_(plan.jobs, cfg);
    lines.push('Template sent to Twilio: ' + cfg.bulkText);
    if (plan.jobs[0]) lines.push('Variables for row ' + plan.jobs[0].row + ': ' + JSON.stringify(plan.jobs[0].variables));
    lines.push(chunks.length + ' bulk request(s)' +
      (cfg.bulkFrom ? ' from ' + JSON.stringify(cfg.bulkFrom) : '; no sender set, so Twilio uses the account default'));
  }
  plan.problems.slice(0, 5).forEach(function (p) {
    lines.push('Row ' + p.row + ' would be FAILED: ' + p.error);
  });
  lines.push('', 'Dry run: nothing sent, sheet not modified.');
  try {
    loadConfig_(true);
  } catch (err) {
    lines.push('Config problem for live sending: ' + err.message);
  }
  console.log(lines.join('\n'));
  SpreadsheetApp.getUi().alert('Bulk SMS dry run', lines.join('\n'), SpreadsheetApp.getUi().ButtonSet.OK);
}

// Time-driven trigger handler. Picks up where the previous execution stopped.
function continueSending() {
  var run = getRun_();
  if (!run) return;
  runBatches_(run);
}

function startRun_(options) {
  loadConfig_(true); // fail fast on missing credentials
  var run = { retryFailed: options.retryFailed, retryUncertain: options.retryUncertain, startedAt: new Date().toISOString() };
  PropertiesService.getScriptProperties().setProperty(RUN_KEY, JSON.stringify(run));
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.toast('Sending started. It continues in the background; see the status column.', 'Bulk SMS', 10);
  var summary = runBatches_(run);
  if (summary) ss.toast(summary, 'Bulk SMS', 15);
}

// ---------------------------------------------------------------------------
// Config
// ---------------------------------------------------------------------------

function loadConfig_(requireTwilio) {
  var p = PropertiesService.getScriptProperties().getProperties();
  var num = function (key, fallback) {
    return p[key] ? Number(p[key]) : fallback;
  };
  var cfg = {
    sheetName: p.SHEET_NAME || '',
    messageTemplate: p.MESSAGE_TEMPLATE || '',
    defaultCountryCode: (p.DEFAULT_COUNTRY_CODE || '').replace(/^\+/, ''),
    batchSize: Math.min(num('BATCH_SIZE', 50), 500), // parallel requests per fetchAll
    minBatchSize: num('MIN_BATCH_SIZE', 5),
    maxMps: num('MAX_MPS', 0), // 0 = no pacing beyond batch size
    maxAttempts: num('MAX_ATTEMPTS', 10),
    baseBackoffMs: num('BASE_BACKOFF_MS', 1000),
    maxBackoffMs: num('MAX_BACKOFF_MS', 30000),
    maxRuntimeMs: num('MAX_RUNTIME_SECONDS', 240) * 1000, // Apps Script hard limit is 360s; leave room for one slow batch
    continueAfterMs: num('CONTINUE_AFTER_SECONDS', 60) * 1000,
    quotaResumeMs: num('QUOTA_RESUME_HOURS', 24) * 3600 * 1000,
    maxConsecutiveFailures: num('MAX_CONSECUTIVE_FAILURES', 50),
    statusCallback: p.STATUS_CALLBACK_URL || '',
    validityPeriod: p.VALIDITY_PERIOD_SECONDS || '',
    sendMode: (p.SEND_MODE || 'bulk').toLowerCase(),
    bulkBase: (p.TWILIO_BULK_API_BASE || 'https://comms.twilio.com/v1').replace(/\/$/, ''),
    bulkChunkSize: Math.min(num('BULK_CHUNK_SIZE', 10000), 10000),
    bulkMaxBytes: num('BULK_MAX_BYTES', 9000000), // the API rejects bodies over 10MB
    bulkPollMs: num('BULK_POLL_SECONDS', 15) * 1000,
  };
  if (cfg.sendMode !== 'bulk' && cfg.sendMode !== 'single') throw new Error('SEND_MODE must be "bulk" or "single"');

  // Bulk API sender: a sender pool, a sender ID, or a phone number. If none is
  // set the request has no `from` and Twilio picks the account's default.
  if (p.TWILIO_SENDER_POOL_ID) cfg.bulkFrom = { senderPoolId: p.TWILIO_SENDER_POOL_ID, channels: { filterIn: ['SMS'] } };
  else if (p.TWILIO_SENDER_ID) cfg.bulkFrom = { senderId: p.TWILIO_SENDER_ID };
  else if (p.TWILIO_FROM) cfg.bulkFrom = { address: p.TWILIO_FROM, channel: 'SMS' };
  else cfg.bulkFrom = null;
  if (!requireTwilio) return cfg;

  var need = function (key) {
    if (!p[key]) throw new Error('Missing Script Property ' + key + ' (Project Settings > Script Properties)');
    return p[key];
  };
  var accountSid = need('TWILIO_ACCOUNT_SID');
  // Prefer an API key; fall back to the account auth token.
  var user = p.TWILIO_API_KEY_SID || accountSid;
  var secret = p.TWILIO_API_KEY_SECRET || need('TWILIO_AUTH_TOKEN');
  var apiBase = (p.TWILIO_API_BASE || 'https://api.twilio.com').replace(/\/$/, '');
  cfg.messagesUrl = apiBase + '/2010-04-01/Accounts/' + accountSid + '/Messages.json';
  cfg.authHeader = 'Basic ' + Utilities.base64Encode(user + ':' + secret);
  cfg.messagingServiceSid = p.TWILIO_MESSAGING_SERVICE_SID || '';
  cfg.from = p.TWILIO_FROM || '';
  if (cfg.sendMode === 'single' && !cfg.messagingServiceSid && !cfg.from) {
    throw new Error('Set Script Property TWILIO_MESSAGING_SERVICE_SID (recommended) or TWILIO_FROM');
  }
  return cfg;
}

function getRun_() {
  var raw = PropertiesService.getScriptProperties().getProperty(RUN_KEY);
  return raw ? JSON.parse(raw) : null;
}

// ---------------------------------------------------------------------------
// Helpers (kept in sync with send-sms.js)
// ---------------------------------------------------------------------------

function backoffMs_(attempt, cfg) {
  // Exponential backoff with "equal jitter": half fixed, half random.
  var ceiling = Math.min(cfg.maxBackoffMs, cfg.baseBackoffMs * Math.pow(2, attempt - 1));
  return ceiling / 2 + Math.random() * (ceiling / 2);
}

function parseRetryAfter_(value) {
  if (!value) return undefined;
  var seconds = Number(value);
  if (isFinite(seconds)) return Math.max(0, seconds * 1000);
  var date = Date.parse(value);
  return isNaN(date) ? undefined : Math.max(0, date - Date.now());
}

function normalizePhone_(raw, defaultCountryCode) {
  var phone = String(raw == null ? '' : raw).replace(/[\s()\-.]/g, '');
  if (!phone) return null;
  if (phone.indexOf('00') === 0) phone = '+' + phone.slice(2);
  else if (phone.charAt(0) === '0' && defaultCountryCode) phone = '+' + defaultCountryCode + phone.slice(1);
  else if (phone.charAt(0) !== '+') phone = '+' + phone;
  return /^\+[1-9]\d{6,14}$/.test(phone) ? phone : null;
}

function renderTemplate_(template, header, row) {
  return template.replace(/\{\{\s*([\w ]+?)\s*\}\}/g, function (_, key) {
    var idx = header.indexOf(key.toLowerCase());
    return idx === -1 ? '' : String(row[idx] == null ? '' : row[idx]);
  });
}

function classifyResponse_(status, data, retryAfterHeader) {
  var code = Number(data && data.code) || undefined;
  var error = 'HTTP ' + status + (code ? ' code ' + code : '') + (data && data.message ? ': ' + data.message : '');
  if (status >= 200 && status < 300) return { kind: 'sent', sid: (data && data.sid) || '' };
  // 429 = API rate/concurrency limit, 503 = Twilio busy, 21611 = sender's queue full.
  // In all three Twilio rejected the request, so retrying cannot double-send.
  if (status === 429 || status === 503 || code === 21611) {
    return { kind: 'throttle', error: error, retryAfterMs: parseRetryAfter_(retryAfterHeader) };
  }
  if (status === 401 || status === 403 || FATAL_CODES.indexOf(code) !== -1) return { kind: 'fatal', error: error };
  if (status >= 400 && status < 500) return { kind: 'failed', error: error };
  // 500/502/504: the message may have been created before the error.
  return { kind: 'uncertain', error: error };
}

function headerValue_(headers, name) {
  for (var key in headers) if (key.toLowerCase() === name) return headers[key];
  return undefined;
}

// ---------------------------------------------------------------------------
// Sheet
// ---------------------------------------------------------------------------

function loadSheet_(cfg) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = cfg.sheetName ? ss.getSheetByName(cfg.sheetName) : ss.getSheets()[0];
  if (!sheet) throw new Error('Sheet tab "' + cfg.sheetName + '" not found');
  var range = sheet.getDataRange();
  var values = range.getValues(); // typed: used to detect numeric phone cells
  var display = range.getDisplayValues(); // what the user sees: used for text
  var header = (display[0] || []).map(function (h) {
    return String(h).trim().toLowerCase();
  });
  if (!header.some(Boolean)) throw new Error('Header row (row 1) is empty');
  var cols = resolveColumns_(header);

  // In-memory copy of the managed columns for every data row (index = row - 2).
  var managed = [];
  for (var i = 1; i < display.length; i++) {
    var r = [];
    for (var c = 0; c < MANAGED_COLUMNS.length; c++) {
      var v = display[i][cols.status + c];
      r.push(v == null ? '' : v);
    }
    managed.push(r);
  }
  return { sheet: sheet, header: header, values: values, display: display, cols: cols, managed: managed, rowCount: display.length - 1 };
}

function resolveColumns_(header) {
  var find = function (names) {
    for (var i = 0; i < names.length; i++) {
      var idx = header.indexOf(names[i]);
      if (idx !== -1) return idx;
    }
    return -1;
  };
  var phone = find(['phone', 'phone_number', 'phone number', 'mobile', 'to']);
  if (phone === -1) throw new Error('No phone column found. Add a header named "phone".');
  var message = find(['message', 'body']);

  var status = header.indexOf('status');
  var addManagedHeaders = status === -1;
  if (addManagedHeaders) {
    status = header.length;
  } else {
    MANAGED_COLUMNS.forEach(function (name, offset) {
      if (header[status + offset] !== name) {
        throw new Error('Expected column "' + name + '" directly after "' + (MANAGED_COLUMNS[offset - 1] || 'status') + '". ' +
          'Required consecutive headers: ' + MANAGED_COLUMNS.join(', '));
      }
    });
  }
  return { phone: phone, message: message === -1 ? null : message, status: status, addManagedHeaders: addManagedHeaders };
}

function setManaged_(data, row, status, sid, attempts, error) {
  data.managed[row - 2] = [status, sid, attempts, String(error || '').slice(0, 500), new Date().toISOString()];
}

// Writes the managed columns for the given rows, merging consecutive rows
// into one setValues call.
function writeRows_(data, rows) {
  if (!rows.length) return;
  var sorted = rows.slice().sort(function (a, b) {
    return a - b;
  });
  var col = data.cols.status + 1;
  var start = sorted[0];
  var prev = start;
  var flushRun = function (from, to) {
    data.sheet.getRange(from, col, to - from + 1, MANAGED_COLUMNS.length).setValues(data.managed.slice(from - 2, to - 1));
  };
  for (var i = 1; i < sorted.length; i++) {
    var row = sorted[i];
    if (row === prev || row === prev + 1) {
      prev = row;
      continue;
    }
    flushRun(start, prev);
    start = prev = row;
  }
  flushRun(start, prev);
}

// Works out which rows to send. Also returns rows that need a status update
// before sending starts (invalid rows, rows left SENDING by a dead execution).
function planJobs_(data, cfg, run) {
  var cols = data.cols;
  var liquid = null;
  if (cfg.sendMode === 'bulk') {
    // Personalised bulk: one template for everyone. Per-row text belongs in single mode.
    var hasRowText = cols.message !== null && data.display.slice(1).some(function (r) {
      return String(r[cols.message] || '').trim() !== '';
    });
    if (hasRowText) {
      throw new Error('Bulk mode sends one MESSAGE_TEMPLATE to everyone, but this sheet has per-row text in its ' +
        '"message" column. Set SEND_MODE=single for unique messages per row, or remove the message column.');
    }
    if (!cfg.messageTemplate) throw new Error('Bulk mode needs Script Property MESSAGE_TEMPLATE, e.g. "Hi {{name}}, your order {{order_id}} is ready."');
    cols = Object.assign({}, cols, { message: null });
    liquid = toLiquid_(cfg.messageTemplate);
    cfg.bulkText = liquid.text;
  }
  if (cols.message === null) {
    if (!cfg.messageTemplate) throw new Error('No "message" column in the sheet and Script Property MESSAGE_TEMPLATE is not set');
    var unknown = [];
    cfg.messageTemplate.replace(/\{\{\s*([\w ]+?)\s*\}\}/g, function (_, key) {
      if (data.header.indexOf(key.toLowerCase()) === -1) unknown.push(key);
    });
    if (unknown.length) throw new Error('MESSAGE_TEMPLATE references unknown columns: ' + unknown.join(', '));
  }

  var eligible = { '': true, PENDING: true, RETRY: true };
  if (run.retryFailed) eligible.FAILED = true;
  if (run.retryUncertain) eligible.UNCERTAIN = true;

  var jobs = [];
  var updates = [];
  var problems = [];
  var skipped = {};
  var invalid = 0;
  var recovered = 0;

  for (var i = 1; i < data.display.length; i++) {
    var row = i + 1;
    var r = data.display[i];
    if (r.every(function (v) { return v === '' || v == null; })) continue;

    var m = data.managed[row - 2];
    var status = String(m[0] || '').trim().toUpperCase();
    var prevAttempts = Number(m[2]) || 0;

    if (status === STATUS.SENDING) {
      // A previous execution died with this request in flight: it may have been sent.
      // Keeps message_sid, which holds the bulk request's batch tag in bulk mode.
      setManaged_(data, row, STATUS.UNCERTAIN, m[1] || '', prevAttempts, 'run interrupted mid-request; check Twilio logs before resending');
      updates.push(row);
      recovered++;
      status = STATUS.UNCERTAIN;
    }
    if (!eligible[status]) {
      skipped[status] = (skipped[status] || 0) + 1;
      continue;
    }

    var fail = function (error) {
      setManaged_(data, row, STATUS.FAILED, '', prevAttempts, error);
      updates.push(row);
      problems.push({ row: row, error: error });
      invalid++;
    };
    var rawPhone = data.values[i][cols.phone];
    var phone = normalizePhone_(r[cols.phone], cfg.defaultCountryCode);
    if (typeof rawPhone === 'number' && cfg.defaultCountryCode && String(rawPhone).indexOf(cfg.defaultCountryCode) !== 0) {
      // e.g. 0491570006 typed or imported as a number becomes 491570006 and would
      // otherwise be sent to the wrong country.
      fail('phone cell is a number and has probably lost its leading 0; format the column as Plain text and re-enter it');
      continue;
    }
    if (!phone) {
      fail('invalid phone number: ' + r[cols.phone]);
      continue;
    }
    var message = cols.message !== null ? r[cols.message] : '';
    var body = message ? String(message) : renderTemplate_(cfg.messageTemplate, data.header, r);
    if (!body.trim()) {
      fail('empty message body');
      continue;
    }
    var job = { row: row, phone: phone, body: body, attempts: prevAttempts, tries: 0, prevStatus: status };
    if (liquid) job.variables = bulkVariables_(liquid, data.header, r);
    jobs.push(job);
  }
  return { jobs: jobs, updates: updates, problems: problems, skipped: skipped, invalid: invalid, recovered: recovered };
}

// ---------------------------------------------------------------------------
// Sending
// ---------------------------------------------------------------------------

function buildRequest_(job, cfg) {
  var payload = { To: job.phone, Body: job.body };
  if (cfg.messagingServiceSid) payload.MessagingServiceSid = cfg.messagingServiceSid;
  else payload.From = cfg.from;
  if (cfg.statusCallback) payload.StatusCallback = cfg.statusCallback;
  if (cfg.validityPeriod) payload.ValidityPeriod = cfg.validityPeriod;
  var encoded = Object.keys(payload).map(function (k) {
    return encodeURIComponent(k) + '=' + encodeURIComponent(payload[k]);
  }).join('&');
  return {
    url: cfg.messagesUrl,
    method: 'post',
    headers: { Authorization: cfg.authHeader },
    contentType: 'application/x-www-form-urlencoded; charset=utf-8',
    payload: encoded,
    muteHttpExceptions: true,
    followRedirects: false,
  };
}

function deleteContinuationTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === CONTINUE_HANDLER) ScriptApp.deleteTrigger(t);
  });
}

function scheduleContinuation_(afterMs) {
  deleteContinuationTriggers_();
  ScriptApp.newTrigger(CONTINUE_HANDLER).timeBased().after(afterMs).create();
}

// ---------------------------------------------------------------------------
// Twilio Bulk Messaging API (SEND_MODE=bulk, Public Beta)
// https://www.twilio.com/docs/bulk-messaging
//
// One POST carries up to 10,000 recipients and returns 202 with an operation
// ID. Twilio then creates one Message per recipient in the background, so rows
// go to SUBMITTED first and get their final SENT/FAILED once the operation
// completes and its Messages are listed. 500k rows take about 50 requests,
// far below the daily UrlFetch quota.
// ---------------------------------------------------------------------------

function phoneKey_(address) {
  return String(address == null ? '' : address).replace(/\D/g, '');
}

// Splits jobs into requests of at most bulkChunkSize recipients and about
// bulkMaxBytes of JSON. A phone number appears at most once per request, so
// results can be matched back to rows by address; repeats move to a later request.
function buildChunks_(jobs, cfg) {
  var chunks = [];
  var pending = jobs;
  while (pending.length) {
    var deferred = [];
    var chunk = [];
    var seen = {};
    var bytes = 0;
    pending.forEach(function (job) {
      var key = phoneKey_(job.phone);
      if (seen[key]) {
        deferred.push(job);
        return;
      }
      var size = JSON.stringify(job.variables || job.body).length * 3 + 80; // worst-case UTF-8 size
      if (chunk.length && (chunk.length >= cfg.bulkChunkSize || bytes + size > cfg.bulkMaxBytes)) {
        chunks.push(chunk);
        chunk = [];
        seen = {};
        bytes = 0;
      }
      chunk.push(job);
      seen[key] = true;
      bytes += size;
    });
    if (chunk.length) chunks.push(chunk);
    pending = deferred;
  }
  return chunks;
}

// Converts MESSAGE_TEMPLATE into the Liquid text the Bulk Messaging API renders
// per recipient. {{ Order ID }} becomes {{order_id}}; `vars` lists which sheet
// column fills each Liquid variable.
function toLiquid_(template) {
  if (template.indexOf('{%') !== -1) throw new Error('MESSAGE_TEMPLATE cannot contain "{%" in bulk mode');
  var vars = [];
  var text = template.replace(/\{\{\s*([\w ]+?)\s*\}\}/g, function (_, key) {
    var column = key.toLowerCase();
    var v = vars.filter(function (x) { return x.column === column; })[0];
    if (!v) {
      var name = column.replace(/\W+/g, '_');
      while (vars.some(function (x) { return x.name === name; })) name += '_';
      v = { name: name, column: column };
      vars.push(v);
    }
    return '{{' + v.name + '}}';
  });
  return { text: text, vars: vars };
}

function bulkVariables_(liquid, header, row) {
  var variables = {};
  liquid.vars.forEach(function (v) {
    var value = row[header.indexOf(v.column)];
    variables[v.name] = String(value == null ? '' : value);
  });
  return variables;
}

// One templated message for the whole request; each recipient carries the
// variables that personalise it.
function bulkPayload_(chunk, cfg, tag) {
  var payload = {
    to: chunk.map(function (job) {
      return { address: job.phone, channel: 'PHONE', variables: job.variables };
    }),
    content: { text: cfg.bulkText },
    tags: { batch: tag },
  };
  if (cfg.bulkFrom) payload.from = cfg.bulkFrom;
  return payload;
}

function classifyBulkSubmit_(status, data, header) {
  var errors = data && Array.isArray(data.errors) ? data.errors : [];
  var describe = function (e) {
    return 'code ' + e.code + (e.message ? ': ' + e.message : '');
  };
  var error = 'HTTP ' + status + (errors.length ? ' ' + errors.map(describe).join('; ') : '');

  if (status >= 200 && status < 300) {
    var operationId = (data && data.operationId) || header('operationid') || String(header('location') || '').split('/').pop();
    return operationId ? { kind: 'accepted', operationId: operationId } : { kind: 'uncertain', error: 'HTTP ' + status + ' without an operation ID' };
  }
  // 429/503: Twilio rejected the whole request, so retrying cannot double-send.
  if (status === 429 || status === 503) return { kind: 'throttle', error: error, retryAfterMs: parseRetryAfter_(header('retry-after')) };
  // 400 naming specific recipients ($.to[17].address): drop those rows and resend the rest.
  // Any other 400 is about the request itself and would fail every request.
  if (status === 400 && errors.length) {
    var invalid = {};
    for (var i = 0; i < errors.length; i++) {
      var m = /^\$\.to\[(\d+)\]/.exec(errors[i].context || '');
      if (!m) return { kind: 'fatal', error: error };
      invalid[m[1]] = invalid[m[1]] ? invalid[m[1]] + '; ' + describe(errors[i]) : describe(errors[i]);
    }
    return { kind: 'invalid', error: error, invalid: invalid };
  }
  if (status >= 400 && status < 500) return { kind: 'fatal', error: error };
  // 500: the docs say not to retry; the operation may or may not exist.
  return { kind: 'uncertain', error: error };
}

// Submits one chunk and writes its rows' statuses. Returns { fatal } or
// { quota } when the run should stop, otherwise {}.
function submitChunk_(chunk, cfg, data, stats) {
  var tag = 'b' + Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
  var lookup = 'check GET ' + cfg.bulkBase + '/Messages?tags=batch:' + tag + ' before resending';
  var remaining = chunk;
  var throttles = 0;
  var mark = function (jobs, status, error, sid) {
    jobs.forEach(function (job) {
      setManaged_(data, job.row, status, sid || '', job.attempts, error);
    });
    writeRows_(data, jobs.map(function (job) { return job.row; }));
  };

  while (remaining.length) {
    // Record the in-flight state first, so a hard kill leaves SENDING (later UNCERTAIN) rather than a resend.
    remaining.forEach(function (job) { job.attempts++; });
    mark(remaining, STATUS.SENDING, '', 'batch:' + tag);
    SpreadsheetApp.flush();

    var res;
    try {
      res = UrlFetchApp.fetch(cfg.bulkBase + '/Messages', {
        method: 'post',
        contentType: 'application/json',
        headers: { Authorization: cfg.authHeader },
        payload: JSON.stringify(bulkPayload_(remaining, cfg, tag)),
        muteHttpExceptions: true,
        followRedirects: false,
      });
    } catch (err) {
      // The request threw, so we can't tell whether Twilio created the operation.
      var msg = String(err && err.message ? err.message : err);
      mark(remaining, STATUS.UNCERTAIN, 'request error: ' + msg + '; ' + lookup, 'batch:' + tag);
      stats.uncertain += remaining.length;
      return /too many times|quota|limit exceeded/i.test(msg) ? { quota: msg } : {};
    }
    var body = {};
    try {
      body = JSON.parse(res.getContentText() || '{}');
    } catch (e) {
      // Empty or non-JSON body (202 has an empty body).
    }
    var headers = res.getHeaders();
    var outcome = classifyBulkSubmit_(res.getResponseCode(), body, function (name) { return headerValue_(headers, name); });

    switch (outcome.kind) {
      case 'accepted':
        mark(remaining, STATUS.SUBMITTED, '', outcome.operationId);
        stats.submitted += remaining.length;
        return {};
      case 'invalid':
        var rejected = remaining.filter(function (job, i) { return outcome.invalid[i]; });
        if (!rejected.length) {
          mark(remaining, STATUS.RETRY, outcome.error);
          stats.retry += remaining.length;
          return { fatal: outcome.error };
        }
        remaining.forEach(function (job, i) {
          if (outcome.invalid[i]) setManaged_(data, job.row, STATUS.FAILED, '', job.attempts, outcome.invalid[i]);
        });
        writeRows_(data, rejected.map(function (job) { return job.row; }));
        stats.failed += rejected.length;
        remaining = remaining.filter(function (job, i) { return !outcome.invalid[i]; });
        break;
      case 'throttle':
        stats.throttled++;
        throttles++;
        // RETRY on the sheet so the rows are picked up again if this execution ends first.
        var gaveUp = throttles >= cfg.maxAttempts;
        mark(remaining, STATUS.RETRY, (gaveUp ? 'gave up after ' + throttles + ' attempts: ' : '') + outcome.error);
        if (gaveUp) {
          stats.retry += remaining.length;
          return {};
        }
        Utilities.sleep(Math.min(cfg.maxBackoffMs, Math.max(outcome.retryAfterMs || 0, backoffMs_(throttles, cfg))));
        break;
      case 'fatal':
        mark(remaining, STATUS.RETRY, outcome.error);
        stats.retry += remaining.length;
        return { fatal: outcome.error };
      default:
        mark(remaining, STATUS.UNCERTAIN, outcome.error + '; ' + lookup, 'batch:' + tag);
        stats.uncertain += remaining.length;
        return {};
    }
  }
  return {};
}

// GETs are safe to retry. Returns the parsed body, { notFound: true } on 404,
// or null if Twilio couldn't be reached right now.
function bulkGet_(url, cfg) {
  for (var attempt = 1; attempt <= 3; attempt++) {
    var res;
    try {
      res = UrlFetchApp.fetch(url, { headers: { Authorization: cfg.authHeader }, muteHttpExceptions: true });
    } catch (err) {
      console.log('GET ' + url + ' failed: ' + err);
      Utilities.sleep(backoffMs_(attempt, cfg));
      continue;
    }
    var code = res.getResponseCode();
    if (code >= 200 && code < 300) return JSON.parse(res.getContentText() || '{}');
    if (code === 404) return { notFound: true };
    if (code !== 429 && code < 500) throw new Error('GET ' + url + ' -> HTTP ' + code + ' ' + res.getContentText());
    Utilities.sleep(Math.min(cfg.maxBackoffMs, parseRetryAfter_(headerValue_(res.getHeaders(), 'retry-after')) || backoffMs_(attempt, cfg)));
  }
  return null;
}

// Returns { done: false } while processing (or unreachable), { notFound: true },
// or { done: true, status, messages: { phoneKey: message } }.
function fetchOperationResults_(operationId, cfg) {
  var op = bulkGet_(cfg.bulkBase + '/Messages/Operations/' + encodeURIComponent(operationId), cfg);
  if (!op) return { done: false };
  if (op.notFound) return op;
  if (op.status !== 'COMPLETED' && op.status !== 'CANCELED') return { done: false };
  var messages = {};
  var pageToken = null;
  do {
    var url = cfg.bulkBase + '/Messages?operationId=' + encodeURIComponent(operationId) + '&pageSize=1000' +
      (pageToken ? '&pageToken=' + encodeURIComponent(pageToken) : '');
    var page = bulkGet_(url, cfg);
    if (!page || page.notFound) return { done: false };
    (page.messages || []).forEach(function (message) {
      (message.to || []).forEach(function (to) { messages[phoneKey_(to.address)] = message; });
    });
    pageToken = page.pagination && page.pagination.next;
  } while (pageToken);
  return { done: true, status: op.status, messages: messages };
}

// Records results for SUBMITTED rows whose operation has completed. Checks
// operations oldest first and stops at the first one still processing (later
// ones almost certainly are too), to keep UrlFetch calls low.
// Returns the number of operations still waiting.
function reconcileBulk_(cfg, data, stats) {
  var ops = [];
  var rowsByOp = {};
  data.managed.forEach(function (m, i) {
    if (String(m[0]).toUpperCase() !== STATUS.SUBMITTED || !m[1]) return;
    var id = String(m[1]);
    if (!rowsByOp[id]) {
      rowsByOp[id] = [];
      ops.push(id);
    }
    rowsByOp[id].push(i + 2);
  });

  for (var k = 0; k < ops.length; k++) {
    var rows = rowsByOp[ops[k]];
    var result = fetchOperationResults_(ops[k], cfg);
    if (!result.done && !result.notFound) return ops.length - k;
    rows.forEach(function (row) {
      var attempts = Number(data.managed[row - 2][2]) || 0;
      if (result.notFound) {
        setManaged_(data, row, STATUS.UNCERTAIN, ops[k], attempts, 'operation not found; check the Twilio console before resending');
        stats.uncertain++;
        return;
      }
      var phone = normalizePhone_(data.display[row - 1][data.cols.phone], cfg.defaultCountryCode);
      var message = result.messages[phoneKey_(phone)];
      if (!message) {
        var why = result.status === 'CANCELED' ? 'operation was canceled' : 'unaddressable: no route from the sender to this number';
        setManaged_(data, row, STATUS.FAILED, '', attempts, 'no message created (' + why + ')');
        stats.failed++;
      } else if (MESSAGE_FAILED_STATUSES.indexOf(message.status) !== -1) {
        setManaged_(data, row, STATUS.FAILED, message.id, attempts, 'Twilio message status ' + message.status);
        stats.failed++;
      } else {
        setManaged_(data, row, STATUS.SENT, message.id, attempts, '');
        stats.sent++;
      }
    });
    writeRows_(data, rows);
  }
  return 0;
}

// Bulk mode: submit every chunk, then wait for the operations to complete
// and record results. Hands over to a trigger if time runs out.
// Returns this execution's outcome text.
function runBulk_(cfg, data, plan, started, stats) {
  var props = PropertiesService.getScriptProperties();
  var timeLeft = function () {
    return cfg.maxRuntimeMs - (Date.now() - started);
  };
  var chunks = buildChunks_(plan.jobs, cfg);
  for (var c = 0; c < chunks.length; c++) {
    if (!getRun_()) return 'stopped by user';
    if (timeLeft() < 0) {
      scheduleContinuation_(cfg.continueAfterMs);
      return 'paused for the execution time limit after ' + c + ' of ' + chunks.length + ' bulk requests; continuing in ' + cfg.continueAfterMs / 1000 + 's';
    }
    var res = submitChunk_(chunks[c], cfg, data, stats);
    if (res.fatal) {
      props.deleteProperty(RUN_KEY);
      return 'stopped: ' + res.fatal;
    }
    if (res.quota) {
      scheduleContinuation_(cfg.quotaResumeMs);
      return 'daily UrlFetch quota reached; resuming in ' + cfg.quotaResumeMs / 3600000 + 'h (' + res.quota + ')';
    }
  }

  for (;;) {
    var waiting = reconcileBulk_(cfg, data, stats);
    if (!waiting) {
      // Rows left RETRY (still throttled after MAX_ATTEMPTS) are sent by the next Start sending.
      props.deleteProperty(RUN_KEY);
      return 'finished';
    }
    if (!getRun_()) return 'stopped by user';
    if (timeLeft() < cfg.bulkPollMs) {
      scheduleContinuation_(cfg.continueAfterMs);
      return waiting + ' bulk operation(s) still processing; checking again in ' + cfg.continueAfterMs / 1000 + 's';
    }
    Utilities.sleep(cfg.bulkPollMs);
  }
}

// One request per message (SEND_MODE=single): parallel batches via fetchAll.
// Returns this execution's outcome text.
function runSingle_(cfg, data, plan, started, stats) {
  var props = PropertiesService.getScriptProperties();
  var jobs = plan.jobs;
  var next = 0;
  var retryQueue = [];
  var batchSize = cfg.batchSize;
  var cleanBatches = 0;
  var throttleStreak = 0;
  var consecutiveFailures = 0;

  for (;;) {
    if (!getRun_()) {
      return 'stopped by user';
    }
    if (Date.now() - started > cfg.maxRuntimeMs) {
      scheduleContinuation_(cfg.continueAfterMs);
      return 'paused for the execution time limit; continuing in ' + cfg.continueAfterMs / 1000 + 's';
    }

    var batch = retryQueue.splice(0, batchSize);
    while (batch.length < batchSize && next < jobs.length) batch.push(jobs[next++]);
    if (!batch.length) {
      props.deleteProperty(RUN_KEY);
      return 'finished';
    }

    // Record the in-flight state first, so a hard kill leaves SENDING (later UNCERTAIN) rather than a resend.
    var rows = batch.map(function (job) {
      setManaged_(data, job.row, STATUS.SENDING, '', job.attempts + 1, '');
      return job.row;
    });
    writeRows_(data, rows);
    SpreadsheetApp.flush();

    var batchStarted = Date.now();
    var responses;
    try {
      responses = UrlFetchApp.fetchAll(batch.map(function (job) { return buildRequest_(job, cfg); }));
    } catch (err) {
      // fetchAll threw, so we can't tell which requests reached Twilio.
      var msg = String(err && err.message ? err.message : err);
      batch.forEach(function (job) {
        job.attempts++;
        setManaged_(data, job.row, STATUS.UNCERTAIN, '', job.attempts, 'request error: ' + msg);
        stats.uncertain++;
      });
      writeRows_(data, rows);
      if (/too many times|quota|limit exceeded/i.test(msg)) {
        // Daily UrlFetch quota is used up. Try again once it has reset.
        scheduleContinuation_(cfg.quotaResumeMs);
        return 'daily UrlFetch quota reached; resuming in ' + cfg.quotaResumeMs / 3600000 + 'h (' + msg + ')';
      }
      consecutiveFailures += batch.length;
      if (consecutiveFailures >= cfg.maxConsecutiveFailures) {
        props.deleteProperty(RUN_KEY);
        return 'stopped after repeated request errors: ' + msg;
      }
      continue;
    }

    var fatal = null;
    var throttled = 0;
    var waitMs = 0;
    batch.forEach(function (job, i) {
      var res = responses[i];
      var data_ = {};
      try {
        data_ = JSON.parse(res.getContentText());
      } catch (e) {
        // Non-JSON body; classify on status alone.
      }
      var result = classifyResponse_(res.getResponseCode(), data_, headerValue_(res.getHeaders(), 'retry-after'));
      job.attempts++;
      job.tries++;
      switch (result.kind) {
        case 'sent':
          setManaged_(data, job.row, STATUS.SENT, result.sid, job.attempts, '');
          stats.sent++;
          consecutiveFailures = 0;
          break;
        case 'failed':
          setManaged_(data, job.row, STATUS.FAILED, '', job.attempts, result.error);
          stats.failed++;
          consecutiveFailures++;
          break;
        case 'uncertain':
          setManaged_(data, job.row, STATUS.UNCERTAIN, '', job.attempts, result.error);
          stats.uncertain++;
          consecutiveFailures++;
          break;
        case 'fatal':
          fatal = result.error;
          setManaged_(data, job.row, STATUS.RETRY, '', job.attempts, result.error);
          stats.retry++;
          break;
        case 'throttle':
          throttled++;
          stats.throttled++;
          if (job.tries >= cfg.maxAttempts) {
            setManaged_(data, job.row, STATUS.RETRY, '', job.attempts, 'gave up after ' + job.tries + ' attempts: ' + result.error);
            stats.retry++;
          } else {
            // RETRY on the sheet so the row is picked up again if this execution ends first.
            setManaged_(data, job.row, STATUS.RETRY, '', job.attempts, result.error);
            retryQueue.push(job);
          }
          if (result.retryAfterMs) waitMs = Math.max(waitMs, result.retryAfterMs);
          break;
      }
    });
    writeRows_(data, rows);

    if (fatal) {
      props.deleteProperty(RUN_KEY);
      return 'stopped: ' + fatal;
    }
    if (consecutiveFailures >= cfg.maxConsecutiveFailures) {
      props.deleteProperty(RUN_KEY);
      return 'stopped after ' + consecutiveFailures + ' consecutive failures';
    }

    if (throttled) {
      // Back off and shrink the batch, so fewer requests are in flight at once.
      batchSize = Math.max(cfg.minBatchSize, Math.floor(batchSize / 2));
      cleanBatches = 0;
      throttleStreak++;
      Utilities.sleep(Math.min(cfg.maxBackoffMs, Math.max(waitMs, backoffMs_(throttleStreak, cfg))));
    } else {
      throttleStreak = 0;
      if (++cleanBatches >= 3 && batchSize < cfg.batchSize) {
        batchSize = Math.min(cfg.batchSize, batchSize + Math.max(1, Math.ceil(cfg.batchSize / 10)));
        cleanBatches = 0;
      }
      if (cfg.maxMps > 0) {
        var minMs = (batch.length / cfg.maxMps) * 1000;
        var elapsed = Date.now() - batchStarted;
        if (elapsed < minMs) Utilities.sleep(minMs - elapsed);
      }
    }
  }
}

// Sends until done, stopped, or close to the execution time limit.
// Returns a one-line summary of this execution.
function runBatches_(run) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    console.log('Another execution is already sending; exiting.');
    return 'Another execution is already sending.';
  }
  var started = Date.now();
  var props = PropertiesService.getScriptProperties();
  var stats = { sent: 0, failed: 0, retry: 0, uncertain: 0, submitted: 0, throttled: 0 };
  var outcome = '';
  try {
    deleteContinuationTriggers_();
    var cfg = loadConfig_(true);
    var data = loadSheet_(cfg);
    if (data.cols.addManagedHeaders) {
      data.sheet.getRange(1, data.cols.status + 1, 1, MANAGED_COLUMNS.length).setValues([MANAGED_COLUMNS]);
    }
    var plan = planJobs_(data, cfg, run);
    writeRows_(data, plan.updates);
    SpreadsheetApp.flush();

    outcome = cfg.sendMode === 'bulk' ? runBulk_(cfg, data, plan, started, stats) : runSingle_(cfg, data, plan, started, stats);
  } catch (err) {
    outcome = 'error: ' + (err && err.message ? err.message : err);
    throw err;
  } finally {
    var summary = new Date().toISOString() + ' | ' + outcome + ' | sent ' + stats.sent + ', failed ' + stats.failed +
      ', retry ' + stats.retry + ', uncertain ' + stats.uncertain + ', submitted ' + stats.submitted + ', 429s ' + stats.throttled +
      ' in ' + Math.round((Date.now() - started) / 1000) + 's';
    console.log(summary);
    props.setProperty(LAST_RESULT_KEY, summary);
    lock.releaseLock();
  }
  return summary;
}
