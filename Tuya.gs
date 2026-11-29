/*************************************************************
 *  PC311_W_TY — SOLAR & GRID COMMAND CENTER
 *  Add-on file : Tuya.gs   (energy meter connector)
 *  Version     : 4.2.0
 *
 *  Pulls live readings straight from the smart energy meter's
 *  cloud account and feeds them into the same daily row the
 *  dashboard already uses. Nothing to install anywhere.
 *
 *  SET UP ONCE
 *    Menu  →  Solar Command Center  →  Connect Energy Meter
 *    then  →  Show Meter Data Points   (check what it reports)
 *    then  →  Start Auto Pull
 *
 *  Credentials are kept in the script's own private property
 *  store, never written into this file, so this file stays
 *  safe to share or publish.
 *************************************************************/

const METER_VERSION = '4.2.0';
const MP = {                       // property keys
  base:   'TUYA_BASE',
  id:     'TUYA_ACCESS_ID',
  secret: 'TUYA_ACCESS_SECRET',
  device: 'TUYA_DEVICE_ID',
  map:    'TUYA_FIELD_MAP',
  last:   'TUYA_LAST_TOTALS'
};
const METER_REGIONS = {
  '1': { name: 'India (Mumbai)',       url: 'https://openapi.tuyain.com' },
  '2': { name: 'Central Europe',       url: 'https://openapi.tuyaeu.com' },
  '3': { name: 'Western America',      url: 'https://openapi.tuyaus.com' },
  '4': { name: 'China',                url: 'https://openapi.tuyacn.com' },
  '5': { name: 'Eastern America',      url: 'https://openapi-ueaz.tuyaus.com' },
  '6': { name: 'Western Europe',       url: 'https://openapi-weaz.tuyaeu.com' }
};

/* Which reported point feeds which figure. The first match wins.
   Anything the meter actually reports overrides this at setup. */
const FIELD_CANDIDATES = {
  powerW:     ['cur_power', 'active_power', 'power', 'power_a', 'total_power'],
  voltageV:   ['cur_voltage', 'voltage', 'voltage_a'],
  currentA:   ['cur_current', 'current', 'current_a'],
  powerFactor:['power_factor', 'powerfactor', 'power_factor_a'],
  importKwh:  ['forward_energy_total', 'total_forward_energy', 'add_ele', 'energy_forward', 'forward_energy'],
  exportKwh:  ['reverse_energy_total', 'total_reverse_energy', 'energy_reverse', 'reverse_energy'],
  solarKwh:   ['produced_energy_total', 'solar_energy_total', 'generate_energy_total']
};

function addMeterMenuItems_(menu) {
  return menu
    .addSeparator()
    .addItem('Connect Energy Meter', 'connectMeter')
    .addItem('Show Meter Data Points', 'showMeterDataPoints')
    .addItem('Pull Reading Now', 'pullMeterNow')
    .addItem('Start Auto Pull', 'startAutoPull')
    .addItem('Stop Auto Pull', 'stopAutoPull');
}

/* ============================================================
 *  SETUP
 * ========================================================== */

function connectMeter() {
  const ui = SpreadsheetApp.getUi();
  const p  = PropertiesService.getScriptProperties();

  let list = '';
  Object.keys(METER_REGIONS).forEach(function (k) { list += k + ' = ' + METER_REGIONS[k].name + '\n'; });
  const rRegion = ui.prompt('Step 1 of 4 — Data Centre',
    'Type the number of the region your meter account belongs to:\n\n' + list, ui.ButtonSet.OK_CANCEL);
  if (rRegion.getSelectedButton() !== ui.Button.OK) return;
  const region = METER_REGIONS[String(rRegion.getResponseText()).trim()];
  if (!region) { ui.alert('That was not one of the listed numbers.'); return; }

  const rId = ui.prompt('Step 2 of 4 — Access ID',
    'Paste the Access ID from your cloud project overview page.', ui.ButtonSet.OK_CANCEL);
  if (rId.getSelectedButton() !== ui.Button.OK) return;

  const rSecret = ui.prompt('Step 3 of 4 — Access Secret',
    'Paste the Access Secret from the same page.', ui.ButtonSet.OK_CANCEL);
  if (rSecret.getSelectedButton() !== ui.Button.OK) return;

  const rDev = ui.prompt('Step 4 of 4 — Device ID',
    'Paste the meter’s device identifier. In the phone app this is shown as Virtual ID under Device Information.',
    ui.ButtonSet.OK_CANCEL);
  if (rDev.getSelectedButton() !== ui.Button.OK) return;

  p.setProperties({
    'TUYA_BASE': region.url,
    'TUYA_ACCESS_ID': String(rId.getResponseText()).trim(),
    'TUYA_ACCESS_SECRET': String(rSecret.getResponseText()).trim(),
    'TUYA_DEVICE_ID': String(rDev.getResponseText()).trim()
  });
  p.deleteProperty(MP.map);
  p.deleteProperty(MP.last);

  /* prove it works and learn the meter's own scaling */
  try {
    const map = buildFieldMap_();
    const n = Object.keys(map.fields).length;
    ui.alert('Meter connected',
      'Region: ' + region.name + '\n' +
      'Points reported by the meter: ' + map.allCodes.length + '\n' +
      'Points recognised and mapped: ' + n + '\n\n' +
      (n ? 'Run "Pull Reading Now" to take the first reading, then "Start Auto Pull".'
         : 'None of the reported points were recognised. Run "Show Meter Data Points" and share that list so the mapping can be set by hand.'),
      ui.ButtonSet.OK);
  } catch (err) {
    ui.alert('Could not reach the meter', String(err && err.message || err), ui.ButtonSet.OK);
  }
}

function meterConfig_() {
  const p = PropertiesService.getScriptProperties();
  const c = {
    base:   p.getProperty(MP.base),
    id:     p.getProperty(MP.id),
    secret: p.getProperty(MP.secret),
    device: p.getProperty(MP.device)
  };
  if (!c.base || !c.id || !c.secret || !c.device) {
    throw new Error('The meter is not connected yet. Use the menu item "Connect Energy Meter" first.');
  }
  return c;
}

/* ============================================================
 *  SIGNED REQUESTS
 * ========================================================== */

function hex_(bytes, upper) {
  let s = '';
  for (let i = 0; i < bytes.length; i++) {
    s += ('0' + (bytes[i] & 0xFF).toString(16)).slice(-2);
  }
  return upper ? s.toUpperCase() : s;
}
function sha256_(text) {
  return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text || '', Utilities.Charset.UTF_8), false);
}
function hmac_(text, secret) {
  return hex_(Utilities.computeHmacSha256Signature(text, secret, Utilities.Charset.UTF_8), true);
}

function meterToken_(c) {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('TUYA_TOKEN');
  if (hit) return hit;

  const path = '/v1.0/token?grant_type=1';
  const t = String(Date.now());
  const stringToSign = 'GET\n' + sha256_('') + '\n\n' + path;
  const sign = hmac_(c.id + t + stringToSign, c.secret);

  const res = UrlFetchApp.fetch(c.base + path, {
    method: 'get', muteHttpExceptions: true,
    headers: { client_id: c.id, sign: sign, t: t, sign_method: 'HMAC-SHA256' }
  });
  const body = JSON.parse(res.getContentText() || '{}');
  if (!body.success) {
    throw new Error('Sign in refused (' + (body.code || res.getResponseCode()) + '): ' + (body.msg || 'no message'));
  }
  const token = body.result.access_token;
  cache.put('TUYA_TOKEN', token, Math.max(60, Math.min(5400, Number(body.result.expire_time || 7200) - 600)));
  return token;
}

function meterGet_(path) {
  const c = meterConfig_();
  const token = meterToken_(c);
  const t = String(Date.now());
  const stringToSign = 'GET\n' + sha256_('') + '\n\n' + path;
  const sign = hmac_(c.id + token + t + stringToSign, c.secret);

  const res = UrlFetchApp.fetch(c.base + path, {
    method: 'get', muteHttpExceptions: true,
    headers: {
      client_id: c.id, access_token: token, sign: sign, t: t, sign_method: 'HMAC-SHA256'
    }
  });
  const body = JSON.parse(res.getContentText() || '{}');
  if (!body.success) {
    if (String(body.code) === '1010' || String(body.code) === '1011') {
      CacheService.getScriptCache().remove('TUYA_TOKEN');
    }
    throw new Error('Request refused (' + (body.code || res.getResponseCode()) + '): ' + (body.msg || 'no message'));
  }
  return body.result;
}

/* ============================================================
 *  FIELD MAP — learned from the meter itself
 * ========================================================== */

function buildFieldMap_() {
  const c = meterConfig_();
  let scales = {};
  try {
    const spec = meterGet_('/v1.0/devices/' + c.device + '/specifications');
    (spec.status || []).forEach(function (s) {
      let sc = 0;
      try { sc = Number(JSON.parse(s.values || '{}').scale || 0); } catch (e) { sc = 0; }
      scales[s.code] = { divide: Math.pow(10, isNaN(sc) ? 0 : sc), type: s.type };
    });
  } catch (e) { scales = {}; }

  const status = meterGet_('/v1.0/devices/' + c.device + '/status') || [];
  const present = {};
  const allCodes = [];
  status.forEach(function (s) { present[s.code] = s.value; allCodes.push(s.code); });

  const fields = {};
  Object.keys(FIELD_CANDIDATES).forEach(function (field) {
    for (let i = 0; i < FIELD_CANDIDATES[field].length; i++) {
      const code = FIELD_CANDIDATES[field][i];
      if (Object.prototype.hasOwnProperty.call(present, code)) {
        fields[field] = { code: code, divide: (scales[code] && scales[code].divide) || 1 };
        break;
      }
    }
  });

  const map = { fields: fields, allCodes: allCodes, learnedOn: new Date().toISOString() };
  PropertiesService.getScriptProperties().setProperty(MP.map, JSON.stringify(map));
  return map;
}

function fieldMap_() {
  const raw = PropertiesService.getScriptProperties().getProperty(MP.map);
  if (raw) { try { return JSON.parse(raw); } catch (e) {} }
  return buildFieldMap_();
}

function showMeterDataPoints() {
  const ui = SpreadsheetApp.getUi();
  try {
    const c = meterConfig_();
    const status = meterGet_('/v1.0/devices/' + c.device + '/status') || [];
    const map = buildFieldMap_();

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName('Meter_Points');
    if (!sh) sh = ss.insertSheet('Meter_Points');
    sh.clear();
    sh.getRange(1, 1, 1, 4).setValues([['Reported Code', 'Raw Value', 'Used For', 'Divide By']])
      .setFontWeight('bold').setBackground('#0f172a').setFontColor('#e2e8f0');
    sh.setFrozenRows(1);

    const useFor = {};
    Object.keys(map.fields).forEach(function (f) { useFor[map.fields[f].code] = f; });

    const rows = status.map(function (s) {
      const f = useFor[s.code] || '';
      const d = f ? map.fields[f].divide : '';
      return [s.code, String(s.value), f, d];
    });
    if (rows.length) sh.getRange(2, 1, rows.length, 4).setValues(rows);
    sh.autoResizeColumns(1, 4);

    ui.alert('Meter data points',
      status.length + ' point(s) read from the meter and written to the Meter_Points sheet.\n\n' +
      'Recognised: ' + (Object.keys(map.fields).join(', ') || '(none)'), ui.ButtonSet.OK);
  } catch (err) {
    ui.alert('Could not read the meter', String(err && err.message || err), ui.ButtonSet.OK);
  }
}

/* ============================================================
 *  PULL A READING
 * ========================================================== */

function readMeter_() {
  const c = meterConfig_();
  const map = fieldMap_();
  const status = meterGet_('/v1.0/devices/' + c.device + '/status') || [];
  const raw = {};
  status.forEach(function (s) { raw[s.code] = s.value; });

  const val = function (field) {
    const f = map.fields[field];
    if (!f || !Object.prototype.hasOwnProperty.call(raw, f.code)) return null;
    const v = Number(raw[f.code]);
    if (isNaN(v)) return null;
    return v / (f.divide || 1);
  };

  return {
    powerW:      val('powerW'),
    voltageV:    val('voltageV'),
    currentA:    val('currentA'),
    powerFactor: val('powerFactor'),
    importKwh:   val('importKwh'),
    exportKwh:   val('exportKwh'),
    solarKwh:    val('solarKwh'),
    raw: raw
  };
}

/* Totals arrive as running lifetime counters; the dashboard wants
   the increase since the previous pull, so the difference is taken
   here and the counters are remembered. */
function pullMeterNow() {
  const p = PropertiesService.getScriptProperties();
  const m = readMeter_();
  const cfg = getConfig();

  let last = {};
  try { last = JSON.parse(p.getProperty(MP.last) || '{}'); } catch (e) { last = {}; }

  const diff = function (nowVal, key) {
    if (nowVal === null) return 0;
    const prev = Number(last[key]);
    if (isNaN(prev) || prev > nowVal) return 0;   // first run, or counter reset
    return Number((nowVal - prev).toFixed(4));
  };

  const addImp = diff(m.importKwh, 'importKwh');
  const addExp = diff(m.exportKwh, 'exportKwh');
  const addGen = diff(m.solarKwh,  'solarKwh');

  p.setProperty(MP.last, JSON.stringify({
    importKwh: m.importKwh, exportKwh: m.exportKwh, solarKwh: m.solarKwh, at: new Date().toISOString()
  }));

  /* A single meter on the grid side reports one signed power value:
     positive while drawing from the grid, negative while exporting. */
  const pw = m.powerW === null ? 0 : m.powerW;
  const loadW  = pw >= 0 ? Math.round(pw) : 0;
  const solarW = pw < 0 ? Math.round(-pw) : 0;

  const out = saveReading({
    device_id: cfg.deviceId,
    solar_power: solarW,
    consumption_power: loadW,
    voltage: m.voltageV,
    current: m.currentA,
    power_factor: m.powerFactor,
    forward_energy: addImp,
    reverse_energy: addExp,
    solar_kwh: addGen,
    sync_mode: 'Meter Pull'
  }, 'Energy Meter');

  return {
    status: 'success',
    pulled: { powerW: pw, voltage: m.voltageV, current: m.currentA },
    added:  { importKwh: addImp, exportKwh: addExp, solarKwh: addGen },
    stored: out
  };
}

function pullMeterQuiet_() {
  try { pullMeterNow(); } catch (e) { console.error('Meter pull failed: ' + (e && e.message || e)); }
}

/* ============================================================
 *  SCHEDULE
 * ========================================================== */

function startAutoPull() {
  stopAutoPull();
  ScriptApp.newTrigger('pullMeterQuiet_').timeBased().everyMinutes(5).create();
  const ui = SpreadsheetApp.getUi();
  ui.alert('Auto pull started',
    'A reading will be taken from the meter every 5 minutes, day and night.', ui.ButtonSet.OK);
}

function stopAutoPull() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'pullMeterQuiet_') ScriptApp.deleteTrigger(t);
  });
}

/* Removes only the meter's own saved values; everything else
   in the workbook is left untouched. */
function forgetMeter() {
  const p = PropertiesService.getScriptProperties();
  [MP.base, MP.id, MP.secret, MP.device, MP.map, MP.last].forEach(function (k) { p.deleteProperty(k); });
  CacheService.getScriptCache().remove('TUYA_TOKEN');
  stopAutoPull();
}
