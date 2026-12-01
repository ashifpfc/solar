/*************************************************************
 *  PC311_W_TY — SOLAR & GRID COMMAND CENTER
 *  Add-on file : Uppcl.gs (supply company's own net meter)
 *  Version : 1.0.0
 *
 *  WHY THIS FILE EXISTS
 *  --------------------
 *  The distribution company's smart meter keeps its own count of
 *  every unit taken in and sent out, day by day. That count is
 *  what the bill is made from, so it is worth holding beside our
 *  own readings.
 *
 *  Its portal will only answer a request that carries a signed-in
 *  session, and that session cannot be created from here. So the
 *  arrangement is: sign in once in a browser, hand the session
 *  over to this workbook, and from then on the pull runs on its
 *  own until the session lapses. Nothing about the portal is
 *  written into this file — the address, the headers and the
 *  session all arrive from the browser and are kept in the
 *  script's own private properties, never in a sheet.
 *************************************************************/

const UPPCL_VERSION = '1.0.0';
const UP = {
  session: 'UPPCL_SESSION',     // url + headers + cookie, as sent from the browser
  okAt:    'UPPCL_LAST_OK',
  errAt:   'UPPCL_LAST_ERR',
  errMsg:  'UPPCL_LAST_ERR_MSG'
};

/* ============================================================
 *  LINKING
 * ========================================================== */

/* Called over the API by the small helper that runs on the
   portal page. It carries everything needed to repeat the
   portal's own request, and nothing else. */
function saveUppclSession(payload) {
  const p = payload || {};
  if (!p.url || !p.headers || !p.deviceId) {
    return { ok: false, error: 'The link details were incomplete.' };
  }
  const keep = {
    url: String(p.url),
    headers: p.headers,
    cookie: String(p.cookie || ''),
    deviceId: String(p.deviceId),
    linkedAt: new Date().toISOString()
  };
  PropertiesService.getScriptProperties().setProperty(UP.session, JSON.stringify(keep));
  PropertiesService.getScriptProperties().deleteProperty(UP.errMsg);

  /* prove it works straight away rather than failing quietly later */
  let check;
  try {
    check = pullUppclMonths_(1);
  } catch (err) {
    return { ok: false, error: 'Saved, but the first read failed: ' + ((err && err.message) || err) };
  }
  return { ok: true, linked: true, firstPull: check };
}

function uppclSession_() {
  const raw = PropertiesService.getScriptProperties().getProperty(UP.session);
  if (!raw) throw new Error('The supply meter is not linked yet. Sign in on the portal and use the sync helper once.');
  return JSON.parse(raw);
}

function forgetUppcl() {
  const p = PropertiesService.getScriptProperties();
  [UP.session, UP.okAt, UP.errAt, UP.errMsg].forEach(function (k) { p.deleteProperty(k); });
  SpreadsheetApp.getUi().alert('Supply meter unlinked',
    'The saved sign-in has been removed. Nothing else was touched.', SpreadsheetApp.getUi().ButtonSet.OK);
}

/* ============================================================
 *  READING
 * ========================================================== */

function uppclMonth_(s, year, month) {
  const headers = {};
  Object.keys(s.headers || {}).forEach(function (k) { headers[k] = s.headers[k]; });
  if (s.cookie) headers['Cookie'] = s.cookie;
  headers['Content-Type'] = headers['Content-Type'] || 'application/json';

  const res = UrlFetchApp.fetch(s.url, {
    method: 'post',
    contentType: 'application/json',
    headers: headers,
    payload: JSON.stringify({
      deviceId: s.deviceId, groupBy: 'month', uom: 'KWH',
      month: String(month).padStart(2, '0'), year: String(year)
    }),
    muteHttpExceptions: true,
    followRedirects: true
  });

  const code = res.getResponseCode();
  const text = res.getContentText();
  if (code === 401 || code === 400 || text.indexOf('Token is required') > -1) {
    throw new Error('The saved sign-in has lapsed. Sign in on the portal again and run the sync helper.');
  }
  if (code !== 200) throw new Error('The portal answered with ' + code + '.');

  let body;
  try { body = JSON.parse(text); } catch (e) { throw new Error('The portal sent something unreadable.'); }
  return (body && body.data) ? body.data : [];
}

/* Walks back over the last few months and writes every day it
   finds. A day already in the sheet is replaced, so running this
   twice changes nothing. */
function pullUppclMonths_(months) {
  const s = uppclSession_();
  const back = Math.max(1, Math.min(24, months || 2));
  const now = new Date();
  const lines = [];
  const num = function (v, d) { const n = Number(v); return isFinite(n) ? Number(n.toFixed(d || 2)) : 0; };

  for (let i = 0; i < back; i++) {
    const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
    const days = uppclMonth_(s, d.getFullYear(), d.getMonth() + 1);
    days.forEach(function (r) {
      const imp = r.energyImportKWH || {}, exp = r.energyExportKWH || {};
      const impV = r.energyImportKVAH || {}, expV = r.energyExportKVAH || {};
      const pw = r.power || {};
      const date = String(imp.measureTime || exp.measureTime || '').slice(0, 10);
      if (!date) return;
      lines.push([date, num(imp.value), num(exp.value), num(impV.value), num(expV.value), num(pw.value, 3)].join(','));
    });
  }

  const written = lines.length ? saveUtilityRows(lines.join('\n')) : { ok: true, updated: 0, added: 0 };
  const p = PropertiesService.getScriptProperties();
  p.setProperty(UP.okAt, new Date().toISOString());
  p.deleteProperty(UP.errMsg);
  return { ok: true, months: back, days: lines.length, written: written };
}

/* The button on the dashboard and the menu item both land here. */
function syncUppclNow(months) {
  try {
    return pullUppclMonths_(months || 2);
  } catch (err) {
    const msg = (err && err.message) || String(err);
    const p = PropertiesService.getScriptProperties();
    p.setProperty(UP.errAt, new Date().toISOString());
    p.setProperty(UP.errMsg, msg.slice(0, 220));
    return { ok: false, error: msg };
  }
}

function syncUppclQuiet_() { syncUppclNow(2); }

function getUppclStatus() {
  const p = PropertiesService.getScriptProperties();
  const linked = !!p.getProperty(UP.session);
  const okAt = p.getProperty(UP.okAt) || null;
  let ageMin = null;
  if (okAt) {
    const t = new Date(okAt).getTime();
    if (t) ageMin = Math.round((Date.now() - t) / 60000);
  }
  let polling = false;
  try {
    polling = ScriptApp.getProjectTriggers().some(function (t) {
      return t.getHandlerFunction() === 'syncUppclQuiet_';
    });
  } catch (e) { polling = false; }
  return {
    linked: linked, polling: polling, at: okAt, ageMin: ageMin,
    error: p.getProperty(UP.errMsg) || null,
    errorAt: p.getProperty(UP.errAt) || null
  };
}

/* ============================================================
 *  SCHEDULE AND MENU
 * ========================================================== */

function startUppclAutoSync() {
  stopUppclAutoSync();
  ScriptApp.newTrigger('syncUppclQuiet_').timeBased().everyHours(6).create();
  const ui = SpreadsheetApp.getUi();
  ui.alert('Automatic sync on',
    'The supply meter will be read every six hours. It keeps working until the saved sign-in lapses, ' +
    'and the dashboard says so when that happens.', ui.ButtonSet.OK);
}

function stopUppclAutoSync() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncUppclQuiet_') ScriptApp.deleteTrigger(t);
  });
}

function syncUppclFromMenu() {
  const ui = SpreadsheetApp.getUi();
  const out = syncUppclNow(3);
  if (out.ok) {
    ui.alert('Supply meter read',
      out.days + ' days were read and written into ' + SHEET_UTILITY + '.\n\n' +
      'Added: ' + out.written.added + '   Updated: ' + out.written.updated, ui.ButtonSet.OK);
  } else {
    ui.alert('Could not read the supply meter', out.error, ui.ButtonSet.OK);
  }
}

function addUppclMenuItems_(menu) {
  return menu
    .addSeparator()
    .addItem('Sync Supply Meter Now', 'syncUppclFromMenu')
    .addItem('Start Automatic Supply Meter Sync', 'startUppclAutoSync')
    .addItem('Stop Automatic Supply Meter Sync', 'stopUppclAutoSync')
    .addItem('Unlink Supply Meter', 'forgetUppcl');
}
