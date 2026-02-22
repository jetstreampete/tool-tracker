// ═══════════════════════════════════════════════════════
//  Tool Tracker — Google Apps Script
//  Paste this entire file into your Apps Script editor.
// ═══════════════════════════════════════════════════════

const SHEET_ID = 'YOUR_GOOGLE_SHEET_ID'; // Replace with your Sheet ID (from the URL)

// Column layout for the Logs sheet
const COL = {
  TIMESTAMP: 1,
  TYPE:      2,  // "Check Out" or "Return"
  MECHANIC:  3,
  TOOL:      4,
  JOB:       5,
};

// ── Handle GET requests (read data) ──────────────────────
function doGet(e) {
  const action = e.parameter.action;

  if (action === 'getTools') {
    return respond(getTools());
  }

  if (action === 'getStatus') {
    return respond(getStatus());
  }

  return respond({ error: 'Unknown action' });
}

// ── Handle POST requests (write data) ────────────────────
function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);

    if (payload.action === 'logEntry') {
      logEntry(payload);
      return respond({ success: true });
    }

    return respond({ error: 'Unknown action' });
  } catch (err) {
    return respond({ error: err.message });
  }
}

// ── Get list of tools from the Tools sheet ───────────────
function getTools() {
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('Tools');
  if (!sheet) return { tools: [] };

  const data = sheet.getRange('A2:A' + sheet.getLastRow()).getValues();
  const tools = data
    .map(row => row[0])
    .filter(v => v && String(v).trim() !== '');

  return { tools };
}

// ── Get current status of every tool ────────────────────
function getStatus() {
  const ss        = SpreadsheetApp.openById(SHEET_ID);
  const toolSheet = ss.getSheetByName('Tools');
  const logSheet  = ss.getSheetByName('Logs');

  if (!toolSheet || !logSheet) return { status: [] };

  // Get all tools
  const toolData = toolSheet.getRange('A2:A' + Math.max(toolSheet.getLastRow(), 2)).getValues();
  const tools = toolData.map(r => r[0]).filter(v => v && String(v).trim() !== '');

  // Get all log entries
  const lastRow = logSheet.getLastRow();
  const status  = {};

  // Initialize all tools as available
  tools.forEach(t => { status[t] = { tool: t, status: 'Available', mechanic: '', job: '', since: '' }; });

  if (lastRow >= 2) {
    const logs = logSheet.getRange(2, 1, lastRow - 1, 5).getValues();

    // Walk through logs chronologically; last entry per tool wins
    logs.forEach(row => {
      const [timestamp, type, mechanic, tool, job] = row;
      if (!tool) return;

      if (type === 'Check Out') {
        status[tool] = {
          tool,
          status:   'Out',
          mechanic: mechanic,
          job:      job,
          since:    formatDate(timestamp),
        };
      } else if (type === 'Return') {
        status[tool] = {
          tool,
          status:   'Available',
          mechanic: '',
          job:      '',
          since:    '',
        };
      }
    });
  }

  return { status: Object.values(status) };
}

// ── Write a log entry ────────────────────────────────────
function logEntry(payload) {
  const ss    = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('Logs');
  if (!sheet) throw new Error('Logs sheet not found');

  sheet.appendRow([
    new Date(),
    payload.type,     // "Check Out" or "Return"
    payload.mechanic,
    payload.tool,
    payload.job || '—',
  ]);
}

// ── Helpers ──────────────────────────────────────────────
function formatDate(d) {
  if (!d) return '';
  const dt = new Date(d);
  return dt.toLocaleDateString('en-US', { month: 'short', day: 'numeric' })
    + ' ' + dt.toLocaleTimeString('en-US', { hour: 'numeric', minute: '2-digit' });
}

function respond(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
