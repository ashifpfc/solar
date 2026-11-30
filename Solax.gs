/*************************************************************
 *  PC311_W_TY — SOLAR & GRID COMMAND CENTER
 *  Add-on file : Solax.gs   (inverter connector)
 *  Version     : 2.0.0
 *
 *  Reads one inverter from its maker's developer platform, so
 *  the dashboard can show that inverter on its own instead of
 *  only the combined figure the clamp measures.
 *
 *  SET UP ONCE
 *    On the developer portal, create an application. It hands
 *    back a Client ID and a Client Secret.
 *    Then  Menu -> Solar Command Center -> Connect SolaX Inverter
 *    then  -> Read SolaX Now
 *    then  -> Start SolaX Auto Pull
 *
 *  The secret is kept in the script's own private property
 *  store, never written into this file, so this file stays
 *  safe to share or publish.
 *************************************************************/

const SOLAX_VERSION = '2.0.0';
const SOLAX_SHEET   = 'Inverter_SolaX';
const SX = {
  base:    'SOLAX_BASE',
  id:      'SOLAX_CLIENT_ID',
  secret:  'SOLAX_CLIENT_SECRET',
  plant:   'SOLAX_PLANT_ID',
  biz:     'SOLAX_BUSINESS_TYPE',
  name:    'SOLAX_NAME',
  device:  'SOLAX_DEVICE_SN'
};
const SOLAX_HOSTS = {
  '1': { name: 'India',  url: 'https://openapi-in.solaxcloud.com' },
  '2': { name: 'Europe', url: 'https://openapi-eu.solaxcloud.com' },
  '9': { name: 'Paste the address shown under My Account', url: '' }
};

const SOLAX_HEADERS = [
  'Last Updated', 'Date', 'Last Time', 'Inverter', 'Serial',
  'Yield Today (kWh)', 'Yield Total (kWh)',
  'Imported Today (kWh)', 'Exported Today (kWh)',
  'Rated Power (kW)', 'Online', 'Open Alarms', 'Plant Local Time', 'Readings', 'Raw Payload'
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
  Object.keys(SOLAX_HOSTS).forEach(function (k) { list += k + ' = ' + SOLAX_HOSTS[k].name + '\n'; });
  const r1 = ui.prompt('Step 1 of 3 — Server',
    'Type the number of your server.\n\n' + list +
    '\nThe portal prints the exact address under My Account.', ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  const host = SOLAX_HOSTS[String(r1.getResponseText()).trim()];
  if (!host) { ui.alert('That was not one of the listed numbers.'); return; }

  if (!host.url) {
    const rc = ui.prompt('Server address',
      'Paste the address shown under My Account, for example https://openapi-xx.solaxcloud.com',
      ui.ButtonSet.OK_CANCEL);
    if (rc.getSelectedButton() !== ui.Button.OK) return;
    const typed = String(rc.getResponseText()).trim().replace(/\/+$/, '');
    if (!/^https:\/\/\S+$/.test(typed)) { ui.alert('That did not look like an address.'); return; }
    host.url = typed;
  }

  const r2 = ui.prompt('Step 2 of 3 — Client ID',
    'On the developer portal open Application, create an application, and paste its Client ID here.',
    ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;

  const r3 = ui.prompt('Step 3 of 3 — Client Secret',
    'Paste the Client Secret from the same application.', ui.ButtonSet.OK_CANCEL);
  if (r3.getSelectedButton() !== ui.Button.OK) return;

  p.setProperties({
    'SOLAX_BASE':          host.url.replace(/\/+$/, ''),
    'SOLAX_CLIENT_ID':     String(r2.getResponseText()).trim(),
    'SOLAX_CLIENT_SECRET': String(r3.getResponseText()).trim(),
    'SOLAX_BUSINESS_TYPE': '1'
  });
  CacheService.getScriptCache().remove('SOLAX_TOKEN');
  p.deleteProperty(SX.plant);

  try {
    const found = discoverSolaxPlant_();
    ui.alert('Inverter connected',
      'Server: ' + host.url + '\n' +
      'Plant: ' + found.plantName + '\n' +
      'Inverter: ' + found.deviceSn + ' (' + found.ratedPower + ' kW)\n' +
      'Currently: ' + (found.online ? 'online' : 'offline') + '\n\n' +
      'Run "Read SolaX Now" to take the first reading.', ui.ButtonSet.OK);
  } catch (err) {
    if (typeof isAuthError_ === 'function' && isAuthError_(err)) throw err;
    ui.alert('Could not reach the inverter', String(err && err.message || err), ui.ButtonSet.OK);
  }
}

function solaxConfig_() {
  const p = PropertiesService.getScriptProperties();
  const c = {
    base:   p.getProperty(SX.base),
    id:     p.getProperty(SX.id),
    secret: p.getProperty(SX.secret),
    plant:  p.getProperty(SX.plant),
    biz:    p.getProperty(SX.biz) || '1',
    name:   p.getProperty(SX.name) || 'Inverter 1',
    device: p.getProperty(SX.device) || ''
  };
  if (!c.base || !c.id || !c.secret) {
    throw new Error('The inverter is not connected yet. Use the menu item "Connect SolaX Inverter" first.');
  }
  return c;
}

function solaxReady_() {
  const p = PropertiesService.getScriptProperties();
  return !!(p.getProperty(SX.base) && p.getProperty(SX.id) && p.getProperty(SX.secret));
}

/* ============================================================
 *  AUTHORISATION
 *  A token is issued against the application's credentials and
 *  stays valid for weeks, so it is cached rather than fetched
 *  on every reading.
 * ========================================================== */

function solaxToken_(force) {
  const cache = CacheService.getScriptCache();
  if (!force) {
    const hit = cache.get('SOLAX_TOKEN');
    if (hit) return hit;
  }
  const c = solaxConfig_();
  const res = UrlFetchApp.fetch(c.base + '/openapi/auth/oauth/token', {
    method: 'post',
    contentType: 'application/x-www-form-urlencoded',
    payload: { client_id: c.id, client_secret: c.secret, grant_type: 'client_credentials' },
    muteHttpExceptions: true
  });
  let body = {};
  try { body = JSON.parse(res.getContentText() || '{}'); } catch (e) { body = {}; }

  const token = body.result && body.result.access_token;
  if (!token) {
    throw new Error('Sign in refused (' + (body.code === undefined ? res.getResponseCode() : body.code) + '): ' +
      (body.message || body.msg || 'check the Client ID and Client Secret'));
  }
  const life = Number(body.result.expires_in) || 3600;
  cache.put('SOLAX_TOKEN', token, Math.max(60, Math.min(21600, life - 300)));
  return token;
}

function solaxCall_(method, path, params, bodyObj, retried) {
  const c = solaxConfig_();
  let url = c.base + path;
  if (params) {
    const q = Object.keys(params)
      .filter(function (k) { return params[k] !== undefined && params[k] !== null && params[k] !== ''; })
      .map(function (k) { return k + '=' + encodeURIComponent(params[k]); }).join('&');
    if (q) url += (url.indexOf('?') > -1 ? '&' : '?') + q;
  }

  const opts = {
    method: method,
    headers: { Authorization: 'bearer ' + solaxToken_(false), Accept: '*/*' },
    muteHttpExceptions: true
  };
  if (bodyObj) { opts.contentType = 'application/json'; opts.payload = JSON.stringify(bodyObj); }

  const res = UrlFetchApp.fetch(url, opts);
  let body = {};
  try { body = JSON.parse(res.getContentText() || '{}'); } catch (e) { body = {}; }

  /* an expired token reads as an authorisation failure; fetch one and retry once */
  if (!retried && (res.getResponseCode() === 401 || String(body.code) === '401' || /token/i.test(String(body.message || '')))) {
    solaxToken_(true);
    return solaxCall_(method, path, params, bodyObj, true);
  }
  if (String(body.code) !== '10000') {
    throw new Error('Request refused (' + (body.code === undefined ? res.getResponseCode() : body.code) + '): ' +
      (body.message || body.msg || 'no message'));
  }
  return body.result;
}

/* ============================================================
 *  DISCOVERY — find the plant and the inverter once
 * ========================================================== */

function discoverSolaxPlant_() {
  const p = PropertiesService.getScriptProperties();
  const c = solaxConfig_();

  const plants = solaxCall_('get', '/openapi/v2/plant/page_plant_info', { businessType: c.biz });
  const rows = (plants && plants.records) || [];
  if (!rows.length) throw new Error('The application can see no plants. Check that it is authorised for this account’s plants.');

  const plant = rows[0];
  const plantId = String(plant.plantId || plant.id || '');
  p.setProperty(SX.plant, plantId);

  let deviceSn = '', rated = 0, online = false;
  try {
    const devs = solaxCall_('get', '/openapi/v2/device/page_device_info',
      { plantId: plantId, deviceType: 1, businessType: c.biz });
    const d = ((devs && devs.records) || [])[0];
    if (d) {
      deviceSn = String(d.deviceSn || '');
      rated = Number(d.ratedPower) || 0;
      online = String(d.onlineStatus) === '1';
      p.setProperty(SX.device, deviceSn);
    }
  } catch (e) { /* the plant alone is enough to start */ }

  if (!p.getProperty(SX.name)) p.setProperty(SX.name, String(plant.plantName || 'Inverter 1'));

  return {
    plantId: plantId,
    plantName: String(plant.plantName || plantId),
    deviceSn: deviceSn || '(not listed)',
    ratedPower: rated,
    online: online
  };
}

/* ============================================================
 *  READ
 * ========================================================== */

function solaxNum_(v) { const x = Number(v); return isNaN(x) ? 0 : x; }

function solaxFetch_() {
  const p = PropertiesService.getScriptProperties();
  let c = solaxConfig_();
  if (!c.plant) { discoverSolaxPlant_(); c = solaxConfig_(); }

  const live = solaxCall_('get', '/openapi/v2/plant/realtime_data',
    { plantId: c.plant, businessType: c.biz }) || {};

  let rated = 0, online = false, sn = c.device;
  try {
    const devs = solaxCall_('get', '/openapi/v2/device/page_device_info',
      { plantId: c.plant, deviceType: 1, businessType: c.biz });
    const d = ((devs && devs.records) || [])[0];
    if (d) { rated = Number(d.ratedPower) || 0; online = String(d.onlineStatus) === '1'; sn = String(d.deviceSn || sn); }
  } catch (e) { /* not fatal */ }

  let alarms = 0;
  try {
    const al = solaxCall_('get', '/openapi/v2/alarm/page_alarm_info',
      { plantId: c.plant, businessType: c.biz, alarmState: 1 });
    alarms = Number(al && (al.total !== undefined ? al.total : ((al.records || []).length))) || 0;
  } catch (e) { /* not fatal */ }

  return {
    name:         c.name,
    sn:           sn,
    yieldToday:   Number(solaxNum_(live.dailyYield).toFixed(3)),
    yieldTotal:   Number(solaxNum_(live.totalYield).toFixed(2)),
    importedToday:Number(solaxNum_(live.dailyImported).toFixed(3)),
    exportedToday:Number(solaxNum_(live.dailyExported).toFixed(3)),
    ratedPowerKw: rated,
    online:       online,
    alarms:       alarms,
    plantTime:    String(live.plantLocalTime || ''),
    raw:          live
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
    sh.clear();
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

  let target = -1, count = 0;
  const lastRow = sh.getLastRow();
  if (lastRow >= 2) {
    const dates = sh.getRange(2, 2, lastRow - 1, 1).getDisplayValues();
    for (let i = 0; i < dates.length; i++) {
      if (String(dates[i][0]).trim() === dateStr) {
        target = i + 2;
        count = solaxNum_(sh.getRange(target, 14).getValue());
        break;
      }
    }
  }

  const row = [
    now, dateStr, timeStr, r.name, r.sn,
    r.yieldToday, r.yieldTotal, r.importedToday, r.exportedToday,
    r.ratedPowerKw, r.online ? 'Yes' : 'No', r.alarms, r.plantTime, count + 1,
    JSON.stringify(r.raw)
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
    name:         String(last[3] || ''),
    sn:           String(last[4] || ''),
    date:         (last[1] instanceof Date) ? Utilities.formatDate(last[1], tz, 'yyyy-MM-dd') : String(last[1] || ''),
    time:         String(last[2] || ''),
    acPowerW:     null,                      /* this platform reports energy, not instantaneous power */
    yieldToday:   solaxNum_(last[5]),
    yieldTotal:   solaxNum_(last[6]),
    importedToday:solaxNum_(last[7]),
    exportedToday:solaxNum_(last[8]),
    ratedPowerKw: solaxNum_(last[9]),
    online:       String(last[10] || '') === 'Yes',
    alarms:       solaxNum_(last[11]),
    readings:     solaxNum_(last[13])
  };
}

/* ============================================================
 *  SCHEDULE
 *  The allowance is generous, so every five minutes is safe.
 * ========================================================== */

function startSolaxAutoPull() {
  stopSolaxAutoPull();
  ScriptApp.newTrigger('readSolaxQuiet_').timeBased().everyMinutes(5).create();
  const ui = SpreadsheetApp.getUi();
  ui.alert('Inverter auto pull started',
    'A reading will be taken every 5 minutes.', ui.ButtonSet.OK);
}

function stopSolaxAutoPull() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'readSolaxQuiet_') ScriptApp.deleteTrigger(t);
  });
}

function forgetSolax() {
  const p = PropertiesService.getScriptProperties();
  [SX.base, SX.id, SX.secret, SX.plant, SX.biz, SX.name, SX.device].forEach(function (k) { p.deleteProperty(k); });
  CacheService.getScriptCache().remove('SOLAX_TOKEN');
  stopSolaxAutoPull();
}
