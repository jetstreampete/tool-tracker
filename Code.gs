// ═══════════════════════════════════════════════════════════════
//  Tool Tracker — Google Apps Script  (v3, 2026-09-01)
//
//  v3 adds multi-tool batches:
//   • logBatch  — check out or return several tools in one submit
//   • Per-tool validation: good tools are logged, conflicts are
//     reported back and skipped (the batch is never all-or-nothing)
//   • One Slack message per batch, not one per tool
//  Carried over from v2:
//   • Double-checkout blocked, LockService against races
//   • Returns validated and attributed (col 6 = who returned it)
//   • Optional shared-secret token on writes
//   • daysOut on every tool so overdue is visible
//
//  SETUP — Project Settings → Script Properties (then redeploy):
//    SHEET_ID       your Google Sheet ID              (required)
//    API_TOKEN      long random string; must match index.html (optional)
//    SLACK_WEBHOOK  Slack Incoming Webhook URL        (optional)
//  If you'd rather not use Script Properties, paste the Sheet ID
//  into the fallback on the SHEET_ID line below.
//
//  LOGS SHEET COLUMNS (add col 6 — existing rows can stay blank):
//    1 Timestamp | 2 Type | 3 Mechanic | 4 Tool | 5 Job | 6 ReturnedBy
//
//  REDEPLOY: Deploy → Manage deployments → Edit → New version.
//  A *new deployment* issues a NEW URL and would orphan every
//  printed QR code. Always edit the existing one.
// ═══════════════════════════════════════════════════════════════

const PROPS         = PropertiesService.getScriptProperties();
const SHEET_ID      = PROPS.getProperty('SHEET_ID') || 'PASTE_YOUR_SHEET_ID_HERE';
const API_TOKEN     = PROPS.getProperty('API_TOKEN');      // null = no token required
const SLACK_WEBHOOK = PROPS.getProperty('SLACK_WEBHOOK');

// ── GET (reads) ────────────────────────────────────────────────
function doGet(e) {
  const action = e.parameter.action;
  if (action === 'getTools')  return respond(getTools());
  if (action === 'getStatus') return respond(getStatus());
  return respond({ error: 'Unknown action' });
}

// ── POST (writes) ──────────────────────────────────────────────
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);

    if (API_TOKEN && payload.token !== API_TOKEN) {
      return respond({ error: 'Not authorized.' });
    }
    if (payload.action === 'logBatch') return respond(logBatch(payload));
    if (payload.action === 'logEntry') return respond(logBatch(               // v1 compatibility
      { mechanic: payload.mechanic, type: payload.type, job: payload.job, tools: [payload.tool] }));

    return respond({ error: 'Unknown action' });
  } catch (err) {
    return respond({ error: err.message });
  }
}

// ── Tool list ──────────────────────────────────────────────────
function getTools() {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Tools');
  if (!sheet || sheet.getLastRow() < 2) return { tools: [] };

  const tools = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1)
    .getValues()
    .map(r => r[0])
    .filter(v => v && String(v).trim() !== '')
    .map(v => String(v).trim());

  return { tools };
}

// ── Current status of every tool (single pass over the log) ────
function buildStatusMap() {
  const ss        = SpreadsheetApp.openById(SHEET_ID);
  const toolSheet = ss.getSheetByName('Tools');
  const logSheet  = ss.getSheetByName('Logs');
  if (!toolSheet || !logSheet) return {};

  const status = {};
  const blank = t => ({ tool: t, status: 'Available', mechanic: '', job: '', since: '', daysOut: 0 });

  if (toolSheet.getLastRow() >= 2) {
    toolSheet.getRange(2, 1, toolSheet.getLastRow() - 1, 1).getValues()
      .map(r => r[0]).filter(v => v && String(v).trim() !== '')
      .forEach(t => { status[String(t).trim()] = blank(String(t).trim()); });
  }

  const lastRow = logSheet.getLastRow();
  if (lastRow >= 2) {
    logSheet.getRange(2, 1, lastRow - 1, 5).getValues().forEach(row => {
      const [timestamp, type, mechanic, tool, job] = row;
      if (!tool) return;
      const key = String(tool).trim();

      if (type === 'Check Out') {
        status[key] = {
          tool: key, status: 'Out', mechanic: mechanic, job: job,
          since: formatDate(timestamp), daysOut: daysSince(timestamp),
        };
      } else if (type === 'Return') {
        status[key] = blank(key);
      }
    });
  }
  return status;
}

function getStatus() {
  return { status: Object.values(buildStatusMap()) };
}

// ── Log a batch of tools ───────────────────────────────────────
//  Returns { ok: [toolName...], skipped: [{tool, reason}...] }
function logBatch(payload) {
  const mechanic = String(payload.mechanic || '').trim();
  const type     = payload.type;                       // 'Check Out' | 'Return'
  const job      = payload.job || '—';
  const tools    = (payload.tools || [])
    .map(t => String(t || '').trim())
    .filter(Boolean)
    .filter((t, i, a) => a.indexOf(t) === i);          // de-duplicate

  if (!mechanic)      return { error: 'Please enter your name.' };
  if (!tools.length)  return { error: 'No tools selected.' };
  if (type !== 'Check Out' && type !== 'Return') return { error: 'Unknown action type.' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: 'Server busy — please try again.' };

  try {
    const status  = buildStatusMap();
    const ok      = [];
    const skipped = [];
    const rows    = [];
    const now     = new Date();

    tools.forEach(tool => {
      const cur = status[tool];

      if (!cur) {
        skipped.push({ tool: tool, reason: 'Not on the tool list.' });
        return;
      }
      if (type === 'Check Out' && cur.status === 'Out') {
        skipped.push({
          tool: tool,
          reason: 'Already checked out to ' + (cur.mechanic || 'someone else') +
                  (cur.job && cur.job !== '—' ? ' — ' + cur.job : '') +
                  (cur.since ? ' (since ' + cur.since + ')' : '') + '.',
        });
        return;
      }
      if (type === 'Return' && cur.status === 'Available') {
        skipped.push({ tool: tool, reason: 'Not checked out to anyone — nothing to return.' });
        return;
      }

      rows.push([
        now,
        type,
        type === 'Return' ? (cur.mechanic || mechanic) : mechanic,  // col 3 = who had it
        tool,
        type === 'Check Out' ? job : '—',
        type === 'Return' ? mechanic : '',                          // col 6 = who returned it
      ]);
      ok.push(tool);
    });

    if (rows.length) {
      const logSheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Logs');
      logSheet.getRange(logSheet.getLastRow() + 1, 1, rows.length, 6).setValues(rows);
      notifySlack(type, mechanic, job, ok, skipped, status);
    }

    return { ok: ok, skipped: skipped };

  } finally {
    lock.releaseLock();
  }
}

// ── Slack: one message per batch ───────────────────────────────
function notifySlack(type, mechanic, job, ok, skipped, status) {
  if (!SLACK_WEBHOOK || !ok.length) return;

  const n = ok.length;
  const noun = n + ' tool' + (n === 1 ? '' : 's');
  let text;

  if (type === 'Check Out') {
    text = ':wrench: *' + mechanic + '* checked out ' + (n === 1 ? '*' + ok[0] + '*' : '*' + noun + '*');
    if (job && job !== '—') text += ' — ' + job;
  } else {
    text = ':white_check_mark: *' + mechanic + '* returned ' + (n === 1 ? '*' + ok[0] + '*' : '*' + noun + '*');
    const late = ok.map(t => status[t]).filter(s => s && s.daysOut >= 7);
    if (late.length) text += ' (' + late.map(s => s.tool + ': ' + s.daysOut + 'd').join(', ') + ')';
  }
  if (n > 1) text += '\n' + ok.map(t => '• ' + t).join('\n');
  if (skipped.length) text += '\n_Skipped: ' + skipped.map(s => s.tool).join(', ') + '_';

  try {
    UrlFetchApp.fetch(SLACK_WEBHOOK, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({ text: text }),
      muteHttpExceptions: true,
    });
  } catch (err) {
    console.error('Slack notify failed: ' + err.message);   // never block a checkout
  }
}

// ── Helpers ────────────────────────────────────────────────────
function daysSince(d) {
  if (!d) return 0;
  return Math.floor((Date.now() - new Date(d).getTime()) / 86400000);
}

function formatDate(d) {
  if (!d) return '';
  return Utilities.formatDate(new Date(d), Session.getScriptTimeZone(), 'MMM d, h:mm a');
}

function respond(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
