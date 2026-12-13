/**
 * Bulk SMS from Google Sheets via Twilio: Apps Script edition (no Node.js).
 *
 * Paste this file into Extensions > Apps Script on the sheet that holds the
 * recipients. It adds a "Bulk SMS" menu to the sheet. It:
 *   - sends in parallel batches with UrlFetchApp.fetchAll
 *   - retries 429/503/21611 with backoff and halves the batch size while throttled
 *   - writes a per-row status after every batch, so a run can always be resumed
 *   - stops before the 6-minute execution limit and schedules a trigger to
 *     continue, so it keeps going until every row is done
 *
 * Configuration goes in Project Settings > Script Properties (see README.md).
 * The sheet layout matches recipients-template.csv and the Node script.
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
};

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
    'Rows: ' + data.rowCount + ' | to send: ' + plan.jobs.length + ' | invalid: ' + plan.invalid + ' | interrupted (will become UNCERTAIN): ' + plan.recovered,
    'Skipped by status: ' + JSON.stringify(plan.skipped),
    '',
  ];
  plan.jobs.slice(0, 3).forEach(function (job) {
    lines.push('Row ' + job.row + ' -> ' + job.phone + ': ' + job.body);
  });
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
  };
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
  if (!cfg.messagingServiceSid && !cfg.from) {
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
      setManaged_(data, row, STATUS.UNCERTAIN, '', prevAttempts, 'run interrupted mid-request; check Twilio logs before resending');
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
    jobs.push({ row: row, phone: phone, body: body, attempts: prevAttempts, tries: 0, prevStatus: status });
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

// Sends batches until done, stopped, or close to the execution time limit.
// Returns a one-line summary of this execution.
function runBatches_(run) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    console.log('Another execution is already sending; exiting.');
    return 'Another execution is already sending.';
  }
  var started = Date.now();
  var props = PropertiesService.getScriptProperties();
  var stats = { sent: 0, failed: 0, retry: 0, uncertain: 0, throttled: 0 };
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

    var jobs = plan.jobs;
    var next = 0;
    var retryQueue = [];
    var batchSize = cfg.batchSize;
    var cleanBatches = 0;
    var throttleStreak = 0;
    var consecutiveFailures = 0;

    for (;;) {
      if (!getRun_()) {
        outcome = 'stopped by user';
        break;
      }
      if (Date.now() - started > cfg.maxRuntimeMs) {
        scheduleContinuation_(cfg.continueAfterMs);
        outcome = 'paused for the execution time limit; continuing in ' + cfg.continueAfterMs / 1000 + 's';
        break;
      }

      var batch = retryQueue.splice(0, batchSize);
      while (batch.length < batchSize && next < jobs.length) batch.push(jobs[next++]);
      if (!batch.length) {
        props.deleteProperty(RUN_KEY);
        outcome = 'finished';
        break;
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
          outcome = 'daily UrlFetch quota reached; resuming in ' + cfg.quotaResumeMs / 3600000 + 'h (' + msg + ')';
          break;
        }
        consecutiveFailures += batch.length;
        if (consecutiveFailures >= cfg.maxConsecutiveFailures) {
          props.deleteProperty(RUN_KEY);
          outcome = 'stopped after repeated request errors: ' + msg;
          break;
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
        outcome = 'stopped: ' + fatal;
        break;
      }
      if (consecutiveFailures >= cfg.maxConsecutiveFailures) {
        props.deleteProperty(RUN_KEY);
        outcome = 'stopped after ' + consecutiveFailures + ' consecutive failures';
        break;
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
  } catch (err) {
    outcome = 'error: ' + (err && err.message ? err.message : err);
    throw err;
  } finally {
    var summary = new Date().toISOString() + ' | ' + outcome + ' | sent ' + stats.sent + ', failed ' + stats.failed +
      ', retry ' + stats.retry + ', uncertain ' + stats.uncertain + ', 429s ' + stats.throttled +
      ' in ' + Math.round((Date.now() - started) / 1000) + 's';
    console.log(summary);
    props.setProperty(LAST_RESULT_KEY, summary);
    lock.releaseLock();
  }
  return summary;
}
