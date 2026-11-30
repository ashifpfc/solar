/*************************************************************
 *  PC311_W_TY — SOLAR & GRID COMMAND CENTER
 *  Add-on file : Solax.gs   (inverter connector)
 *  Version     : 1.1.0
 *
 *  Reads one inverter directly from its own cloud account, so
 *  the dashboard can show that inverter's output on its own
 *  instead of only the combined figure the clamp measures.
 *
 *  SET UP ONCE
 *    Menu  ->  Solar Command Center  ->  Connect SolaX Inverter
 *    then  ->  Read SolaX Now
 *    then  ->  Start SolaX Auto Pull
 *
 *  The access token is kept in the script's own private
 *  property store, never written into this file, so this file
 *  stays safe to share or publish.
 *************************************************************/

const SOLAX_VERSION = '1.1.0';
const SOLAX_SHEET   = 'Inverter_SolaX';
const SX = {
  base:  'SOLAX_BASE',
  token: 'SOLAX_TOKEN',
  sn:    'SOLAX_SN',
  name:  'SOLAX_NAME'
};
const SOLAX_REGIONS = {
  '1': { name: 'India',        url: 'https://in.solaxcloud.com/proxyApp/proxy/api/getRealtimeInfo.do' },
  '2': { name: 'Global',       url: 'https://www.solaxcloud.com/proxyApp/proxy/api/getRealtimeInfo.do' },
  '3': { name: 'Europe',       url: 'https://eu.solaxcloud.com:9443/proxy/api/getRealtimeInfo.do' },
  '4': { name: 'Asia Pacific', url: 'https://www.nz.solaxcloud.com:9443/proxy/api/getRealtimeInfo.do' },
  '9': { name: 'Paste the exact address from the portal', url: '' }
};

const SOLAX_HEADERS = [
  'Last Updated', 'Date', 'Last Time', 'Inverter', 'Serial',
  'AC Power (W)', 'Yield Today (kWh)', 'Yield Total (kWh)',
  'String 1 (W)', 'String 2 (W)', 'Peak AC (W)', 'Readings',
  'Inverter Status', 'Uploaded At', 'Raw Payload'
];

function addSolaxMenuItems_(menu) {
  return menu
    .addSeparator()
    .addItem('Connect SolaX Inverter', 'connectSolax')
    .addItem('Read SolaX Now', 'readSolaxNow')
    .addItem('Start SolaX Auto Pull', 'startSolaxAutoPull')
    .addItem('Stop SolaX Auto Pull', 'stopSolaxAutoPull');
}

/* ============================================================
 *  SETUP
 * ========================================================== */

function connectSolax() {
  const ui = SpreadsheetApp.getUi();
  const p  = PropertiesService.getScriptProperties();

  let list = '';
  Object.keys(SOLAX_REGIONS).forEach(function (k) { list += k + ' = ' + SOLAX_REGIONS[k].name + '\n'; });
  const r1 = ui.prompt('Step 1 of 4 — Server',
    'Type the number of the server your inverter account uses:\n\n' + list, ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  const region = SOLAX_REGIONS[String(r1.getResponseText()).trim()];
  if (!region) { ui.alert('That was not one of the listed numbers.'); return; }

  /* The portal's API page prints the whole address it expects. Pasting
     that is surer than picking a server by name, so option 9 asks for it. */
  if (!region.url) {
    const rc = ui.prompt('Server address',
      'On the portal\u2019s API page there is a sample address next to the token. '
      + 'Paste it here. Everything from the question mark onwards is ignored.',
      ui.ButtonSet.OK_CANCEL);
    if (rc.getSelectedButton() !== ui.Button.OK) return;
    const typed = String(rc.getResponseText()).trim().split('?')[0];
    if (!/^https?:\/\/.+getRealtimeInfo/i.test(typed)) {
      ui.alert('That did not look like the address. It should start with https and end with getRealtimeInfo.do');
      return;
    }
    region.url = typed;
    region.name = 'Custom';
  }

  const r2 = ui.prompt('Step 2 of 4 — Access Token',
    'Sign in to the inverter portal, open Service then API, and paste the token shown there.',
    ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;

  const r3 = ui.prompt('Step 3 of 4 — Registration Number',
    'Paste the registration number printed on the communication dongle. '
    + 'This is the dongle’s number, not the inverter’s.', ui.ButtonSet.OK_CANCEL);
  if (r3.getSelectedButton() !== ui.Button.OK) return;

  const r4 = ui.prompt('Step 4 of 4 — Label',
    'What should this inverter be called on the dashboard?', ui.ButtonSet.OK_CANCEL);
  if (r4.getSelectedButton() !== ui.Button.OK) return;

  p.setProperties({
    'SOLAX_BASE':  region.url,
    'SOLAX_TOKEN': String(r2.getResponseText()).trim(),
    'SOLAX_SN':    String(r3.getResponseText()).trim().toUpperCase(),
    'SOLAX_NAME':  String(r4.getResponseText()).trim() || 'Inverter 1'
  });

  try {
    const r = solaxFetch_();
    ui.alert('Inverter connected',
      'Server: ' + region.name + '\n' +
      'Live output: ' + r.acPowerW + ' W\n' +
      'Today: ' + r.yieldToday + ' kWh\n' +
      'Lifetime: ' + r.yieldTotal + ' kWh\n\n' +
      'Run "Start SolaX Auto Pull" to keep it updating.', ui.ButtonSet.OK);
  } catch (err) {
    if (typeof isAuthError_ === 'function' && isAuthError_(err)) throw err;
    ui.alert('Could not reach the inverter', String(err && err.message || err), ui.ButtonSet.OK);
  }
}

function solaxConfig_() {
  const p = PropertiesService.getScriptProperties();
  const c = {
    base:  p.getProperty(SX.base),
    token: p.getProperty(SX.token),
    sn:    p.getProperty(SX.sn),
    name:  p.getProperty(SX.name) || 'Inverter 1'
  };
  if (!c.base || !c.token || !c.sn) {
    throw new Error('The inverter is not connected yet. Use the menu item "Connect SolaX Inverter" first.');
  }
  return c;
}

function solaxReady_() {
  const p = PropertiesService.getScriptProperties();
  return !!(p.getProperty(SX.base) && p.getProperty(SX.token) && p.getProperty(SX.sn));
}

/* ============================================================
 *  READ
 * ========================================================== */

function solaxNum_(v) {
  const x = Number(v);
  return isNaN(x) ? 0 : x;
}

function solaxFetch_() {
  const c = solaxConfig_();
  const url = c.base + '?tokenId=' + encodeURIComponent(c.token) + '&sn=' + encodeURIComponent(c.sn);
  const res = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true });
  let body = {};
  try { body = JSON.parse(res.getContentText() || '{}'); } catch (e) { body = {}; }

  if (!body.success) {
    const msg = String(body.exception || body.msg || ('HTTP ' + res.getResponseCode()));
    const hint = /token/i.test(msg) ? ' — check the token.'
               : /sn|serial|regist/i.test(msg) ? ' — check the registration number; it belongs to the dongle, not the inverter.'
               : /frequen|limit|often/i.test(msg) ? ' — the portal allows one reading every few minutes; the phone app sharing this token can use up that allowance.'
               : '';
    throw new Error('Inverter portal refused the request: ' + msg + hint);
  }

  const r = body.result || {};
  return {
    name:       c.name,
    sn:         String(r.sn || c.sn),
    acPowerW:   Math.round(solaxNum_(r.acpower)),
    yieldToday: Number(solaxNum_(r.yieldtoday).toFixed(3)),
    yieldTotal: Number(solaxNum_(r.yieldtotal).toFixed(2)),
    dc1W:       Math.round(solaxNum_(r.powerdc1)),
    dc2W:       Math.round(solaxNum_(r.powerdc2)),
    status:     String(r.inverterStatus === undefined ? '' : r.inverterStatus),
    uploadedAt: String(r.uploadTime || ''),
    raw:        r
  };
}

/* ============================================================
 *  STORE — one accumulating row per date, same as the meter
 * ========================================================== */

function ensureSolaxSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SOLAX_SHEET);
  if (!sh) sh = ss.insertSheet(SOLAX_SHEET);
  if (String(sh.getRange(1, 1).getDisplayValue()).trim() !== SOLAX_HEADERS[0]) {
    sh.getRange(1, 1, 1, SOLAX_HEADERS.length).setValues([SOLAX_HEADERS])
      .setFontWeight('bold').setBackground('#0f172a').setFontColor('#e2e8f0');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readSolaxNow() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
  const now = new Date();
  const dateStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const timeStr = Utilities.formatDate(now, tz, 'HH:mm:ss');

  const r  = solaxFetch_();
  const sh = ensureSolaxSheet_();

  let target = -1, peak = 0, count = 0;
  const lastRow = sh.getLastRow();
  if (lastRow >= 2) {
    const dates = sh.getRange(2, 2, lastRow - 1, 1).getDisplayValues();
    for (let i = 0; i < dates.length; i++) {
      if (String(dates[i][0]).trim() === dateStr) {
        target = i + 2;
        peak  = solaxNum_(sh.getRange(target, 11).getValue());
        count = solaxNum_(sh.getRange(target, 12).getValue());
        break;
      }
    }
  }

  const row = [
    now, dateStr, timeStr, r.name, r.sn,
    r.acPowerW, r.yieldToday, r.yieldTotal,
    r.dc1W, r.dc2W, Math.max(peak, r.acPowerW), count + 1,
    r.status, r.uploadedAt, JSON.stringify(r.raw)
  ];

  if (target === -1) sh.appendRow(row);
  else sh.getRange(target, 1, 1, SOLAX_HEADERS.length).setValues([row]);
  SpreadsheetApp.flush();

  return { status: 'success', date: dateStr, time: timeStr, reading: r };
}

function readSolaxQuiet_() {
  try { readSolaxNow(); } catch (e) { console.error('Inverter read failed: ' + (e && e.message || e)); }
}

/* What the dashboard asks for. Returns null when not set up. */
function getSolaxSnapshot() {
  if (!solaxReady_()) return null;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SOLAX_SHEET);
  if (!sh || sh.getLastRow() < 2) return null;
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';
  const last = sh.getRange(sh.getLastRow(), 1, 1, SOLAX_HEADERS.length).getValues()[0];
  return {
    name:       String(last[3] || ''),
    date:       (last[1] instanceof Date) ? Utilities.formatDate(last[1], tz, 'yyyy-MM-dd') : String(last[1] || ''),
    time:       String(last[2] || ''),
    acPowerW:   solaxNum_(last[5]),
    yieldToday: solaxNum_(last[6]),
    yieldTotal: solaxNum_(last[7]),
    dc1W:       solaxNum_(last[8]),
    dc2W:       solaxNum_(last[9]),
    peakW:      solaxNum_(last[10]),
    readings:   solaxNum_(last[11]),
    uploadedAt: String(last[13] || '')
  };
}

/* ============================================================
 *  SCHEDULE
 *  Ten minutes, not five: the portal limits how often it will
 *  answer, and the phone app draws on the same allowance.
 * ========================================================== */

function startSolaxAutoPull() {
  stopSolaxAutoPull();
  ScriptApp.newTrigger('readSolaxQuiet_').timeBased().everyMinutes(10).create();
  const ui = SpreadsheetApp.getUi();
  ui.alert('Inverter auto pull started',
    'A reading will be taken every 10 minutes.\n\n' +
    'The portal only answers so often, and the phone app shares the same allowance, ' +
    'so opening that app constantly can make readings go missing.', ui.ButtonSet.OK);
}

function stopSolaxAutoPull() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'readSolaxQuiet_') ScriptApp.deleteTrigger(t);
  });
}

function forgetSolax() {
  const p = PropertiesService.getScriptProperties();
  [SX.base, SX.token, SX.sn, SX.name].forEach(function (k) { p.deleteProperty(k); });
  stopSolaxAutoPull();
}
