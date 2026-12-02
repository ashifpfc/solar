/*************************************************************
 *  PC311_W_TY — SOLAR & GRID COMMAND CENTER
 *  Add-on file : Tuya.gs   (energy meter connector)
 *  Version     : 4.4.1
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

const METER_VERSION = '4.4.1';
const MP = {                       // property keys
  base:   'TUYA_BASE',
  id:     'TUYA_ACCESS_ID',
  secret: 'TUYA_ACCESS_SECRET',
  device: 'TUYA_DEVICE_ID',
  map:    'TUYA_FIELD_MAP',
  last:   'TUYA_LAST_TOTALS',
  swap:   'TUYA_SWAP_CIRCUITS',
  okAt:   'TUYA_LAST_OK',
  errAt:  'TUYA_LAST_ERR',
  errMsg: 'TUYA_LAST_ERR_MSG'
};
const METER_REGIONS = {
  '1': { name: 'India (Mumbai)',       url: 'https://openapi.tuyain.com' },
  '2': { name: 'Central Europe',       url: 'https://openapi.tuyaeu.com' },
  '3': { name: 'Western America',      url: 'https://openapi.tuyaus.com' },
  '4': { name: 'China',                url: 'https://openapi.tuyacn.com' },
  '5': { name: 'Eastern America',      url: 'https://openapi-ueaz.tuyaus.com' },
  '6': { name: 'Western Europe',       url: 'https://openapi-weaz.tuyaeu.com' }
};

/* ------------------------------------------------------------
 *  WHICH REPORTED POINT FEEDS WHICH FIGURE
 *
 *  This meter reports two separate measuring circuits. One sits
 *  on the grid connection and carries energy both ways; the other
 *  sits on the inverter and carries generation one way only.
 *
 *  Circuit 1 -> grid    (import and export)
 *  Circuit 2 -> solar   (generation)
 *
 *  If the clamps turn out to be the other way round, the menu item
 *  "Swap Solar / Grid Circuits" flips it without touching any code.
 *  Single circuit meters fall back to the plain totals.
 * ---------------------------------------------------------- */
const FIELD_CANDIDATES = {
  gridPowerW:  ['power_circuit_1', 'cur_power', 'active_power', 'power'],
  solarPowerW: ['power_circuit_2'],
  voltageV:    ['voltage', 'cur_voltage', 'voltage_a'],
  currentA:    ['current_total', 'cur_current', 'current', 'current_a'],
  powerFactor: ['pf_circuit_1', 'power_factor', 'powerfactor'],
  importKwh:   ['forward_energy_circuit_1', 'forward_energy_total', 'total_forward_energy', 'add_ele'],
  exportKwh:   ['reserve_energy_circuit_1', 'reverse_energy_circuit_1', 'reverse_energy_total', 'total_reverse_energy'],
  solarKwh:    ['forward_energy_circuit_2', 'produced_energy_total', 'solar_energy_total']
};

/* What the meter's raw numbers have to be divided by.
   These units are read back from the meter itself and checked
   against its own readings, so they win over whatever the device
   model declares — that model lists power with a scale the meter
   does not actually apply, which would turn 1300 W into 1.3 W.
   A code not listed here falls back to the model. */
function knownDivisor_(code) {
  const c = String(code).toLowerCase();
  if (c.indexOf('pf') === 0 || c.indexOf('power_factor') > -1) return 100;   // hundredths
  if (c.indexOf('power') > -1) return 1;                                     // already watts
  if (c.indexOf('energy') > -1) return 100;                                  // hundredths of a kWh
  if (c.indexOf('voltage') > -1) return 10;                                  // tenths of a volt
  if (c.indexOf('current') > -1) return 1000;                                // milliamps
  if (c.indexOf('frequency') > -1) return 1;
  return null;
}

/* Codes that move to the other circuit when the clamps are swapped. */
const SWAP_PAIRS = [
  ['power_circuit_1', 'power_circuit_2'],
  ['pf_circuit_1', 'pf_circuit_2'],
  ['forward_energy_circuit_1', 'forward_energy_circuit_2'],
  ['reserve_energy_circuit_1', 'reserve_energy_circuit_2'],
  ['reverse_energy_circuit_1', 'reverse_energy_circuit_2']
];

function circuitsSwapped_() {
  return PropertiesService.getScriptProperties().getProperty(MP.swap) === 'yes';
}

function swapMeterCircuits() {
  const p = PropertiesService.getScriptProperties();
  const now = !circuitsSwapped_();
  p.setProperty(MP.swap, now ? 'yes' : 'no');
  p.deleteProperty(MP.map);
  p.deleteProperty(MP.last);
  const ui = SpreadsheetApp.getUi();
  try {
    const map = buildFieldMap_();
    ui.alert('Circuits swapped',
      'Solar is now read from ' + ((map.fields.solarKwh && map.fields.solarKwh.code) || 'no point') +
      ' and the grid from ' + ((map.fields.importKwh && map.fields.importKwh.code) || 'no point') + '.\n\n' +
      'Run "Pull Reading Now" to take a fresh baseline.', ui.ButtonSet.OK);
  } catch (err) {
    if (isAuthError_(err)) throw err;   // let the permission prompt appear
    ui.alert('Could not re-read the meter', String(err && err.message || err), ui.ButtonSet.OK);
  }
}

/* ------------------------------------------------------------
 *  ONE TIME PERMISSION
 *  Reaching an outside service needs a permission that is only
 *  asked for the first time the script actually tries it. Run
 *  this function once from the script editor and approve the
 *  prompt; after that every menu item below works.
 * ---------------------------------------------------------- */
function authorizeMeterAccess() {
  const res = UrlFetchApp.fetch('https://openapi.tuyain.com/v1.0/token?grant_type=1',
    { muteHttpExceptions: true, method: 'get' });
  const msg = 'Permission granted. The meter service answered with code ' +
              res.getResponseCode() + '. You can go back to the sheet and use the menu.';
  console.log(msg);
  return msg;
}

/* An authorization problem must never be swallowed by a friendly
   message, because that hides the prompt the user needs to see. */
function isAuthError_(err) {
  const m = String((err && err.message) || err).toLowerCase();
  return m.indexOf('permission') > -1 || m.indexOf('authoriz') > -1 || m.indexOf('urlfetchapp') > -1;
}

function addMeterMenuItems_(menu) {
  return menu
    .addSeparator()
    .addItem('Connect Energy Meter', 'connectMeter')
    .addItem('Grant Outside Access (run once)', 'authorizeMeterAccess')
    .addItem('Show Meter Data Points', 'showMeterDataPoints')
    .addItem('Pull Reading Now', 'pullMeterNow')
    .addItem('Swap Solar / Grid Circuits', 'swapMeterCircuits')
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
  CacheService.getScriptCache().remove('TUYA_TOKEN');   // never reuse a sign-in from older credentials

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
    if (isAuthError_(err)) throw err;   // let the permission prompt appear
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

function meterGet_(path, isRetry) {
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

  /* A held sign-in can outlive the credentials it was made with, which
     looks exactly like a bad signature. Throw the sign-in away and try
     once more; if the credentials really are wrong, signing in again
     fails and says so plainly. */
  if (!body.success && !isRetry &&
      ['1004', '1010', '1011', '1100'].indexOf(String(body.code)) > -1) {
    CacheService.getScriptCache().remove('TUYA_TOKEN');
    return meterGet_(path, true);
  }

  if (!body.success) {
    const hint = {
      '1106': 'The project is not allowed to call this address, or the meter is not linked to it.',
      '1004': 'The signature was rejected. Re-enter the Access Secret with "Connect Energy Meter" \u2014 a missing or extra character is the usual cause.',
      '1010': 'The sign in token expired; try once more.',
      '2406': 'This meter does not belong to the linked app account.',
      '28841101': 'The cloud service subscription for this project has run out.'
    }[String(body.code)] || '';
    throw new Error('Request refused (' + (body.code || res.getResponseCode()) + '): ' +
                    (body.msg || 'no message') + (hint ? ' \u2014 ' + hint : ''));
  }
  return body.result;
}

/* ============================================================
 *  FIELD MAP — learned from the meter itself
 * ========================================================== */

function readProperties_(c) {
  const res = meterGet_('/v2.0/cloud/thing/' + c.device + '/shadow/properties');
  return (res && res.properties) || [];
}

function readScales_(c) {
  const scales = {};
  try {
    const res = meterGet_('/v2.0/cloud/thing/' + c.device + '/model');
    const model = JSON.parse((res && res.model) || '{}');
    (model.services || []).forEach(function (svc) {
      (svc.properties || []).forEach(function (pr) {
        let spec = {};
        try { spec = typeof pr.typeSpec === 'string' ? JSON.parse(pr.typeSpec) : (pr.typeSpec || {}); } catch (e) { spec = {}; }
        const sc = Number(spec.scale);
        scales[pr.code] = { divide: isNaN(sc) ? 1 : Math.pow(10, sc) };
      });
    });
  } catch (e) { /* the model is a convenience; the table below covers it */ }
  return scales;
}

function buildFieldMap_() {
  const c = meterConfig_();
  const scales = readScales_(c);
  const props = readProperties_(c);

  const present = {};
  const allCodes = [];
  props.forEach(function (p) { present[p.code] = p.value; allCodes.push(p.code); });

  const divisorFor = function (code) {
    const known = knownDivisor_(code);
    if (known !== null) return known;
    return (scales[code] && scales[code].divide) || 1;
  };

  const swapped = circuitsSwapped_();
  const flip = function (code) {
    if (!swapped) return code;
    for (let i = 0; i < SWAP_PAIRS.length; i++) {
      if (SWAP_PAIRS[i][0] === code) return SWAP_PAIRS[i][1];
      if (SWAP_PAIRS[i][1] === code) return SWAP_PAIRS[i][0];
    }
    return code;
  };

  const fields = {};
  Object.keys(FIELD_CANDIDATES).forEach(function (field) {
    for (let i = 0; i < FIELD_CANDIDATES[field].length; i++) {
      const code = flip(FIELD_CANDIDATES[field][i]);
      if (Object.prototype.hasOwnProperty.call(present, code)) {
        fields[field] = { code: code, divide: divisorFor(code) };
        break;
      }
    }
  });

  const map = { v: METER_VERSION, fields: fields, allCodes: allCodes, swapped: swapped,
                learnedOn: new Date().toISOString() };
  PropertiesService.getScriptProperties().setProperty(MP.map, JSON.stringify(map));
  return map;
}

/* A map saved by an older build may carry units that were since
   corrected, so it is rebuilt rather than trusted. */
function fieldMap_() {
  const raw = PropertiesService.getScriptProperties().getProperty(MP.map);
  if (raw) {
    try {
      const m = JSON.parse(raw);
      if (m && m.v === METER_VERSION && m.fields) return m;
    } catch (e) { /* fall through and rebuild */ }
  }
  return buildFieldMap_();
}

function showMeterDataPoints() {
  const ui = SpreadsheetApp.getUi();
  try {
    const c = meterConfig_();
    const props = readProperties_(c);
    const map = buildFieldMap_();

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName('Meter_Points');
    if (!sh) sh = ss.insertSheet('Meter_Points');
    sh.clear();
    sh.getRange(1, 1, 1, 5).setValues([['Reported Code', 'Raw Value', 'Scaled Value', 'Used For', 'Divide By']])
      .setFontWeight('bold').setBackground('#0f172a').setFontColor('#e2e8f0');
    sh.setFrozenRows(1);

    const useFor = {};
    Object.keys(map.fields).forEach(function (f) { useFor[map.fields[f].code] = f; });

    const rows = props.map(function (p) {
      const f = useFor[p.code] || '';
      const d = f ? map.fields[f].divide : '';
      const scaled = (f && !isNaN(Number(p.value))) ? Number(p.value) / (d || 1) : '';
      return [p.code, String(p.value), scaled, f, d];
    });
    if (rows.length) sh.getRange(2, 1, rows.length, 5).setValues(rows);
    sh.autoResizeColumns(1, 5);

    ui.alert('Meter data points',
      props.length + ' point(s) read from the meter and written to the Meter_Points sheet.\n\n' +
      'Recognised: ' + (Object.keys(map.fields).join(', ') || '(none)'), ui.ButtonSet.OK);
  } catch (err) {
    if (isAuthError_(err)) throw err;   // let the permission prompt appear
    ui.alert('Could not read the meter', String(err && err.message || err), ui.ButtonSet.OK);
  }
}

/* ============================================================
 *  PULL A READING
 * ========================================================== */

function readMeter_() {
  const c = meterConfig_();
  const map = fieldMap_();
  const props = readProperties_(c);
  const raw = {};
  props.forEach(function (p) { raw[p.code] = p.value; });

  const val = function (field) {
    const f = map.fields[field];
    if (!f || !Object.prototype.hasOwnProperty.call(raw, f.code)) return null;
    const v = Number(raw[f.code]);
    if (isNaN(v)) return null;
    return v / (f.divide || 1);
  };

  return {
    gridPowerW:  val('gridPowerW'),
    solarPowerW: val('solarPowerW'),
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

  /* The meter reports power as a size without a sign, so the
     direction of the grid flow is taken from which energy counter
     moved during this interval: more export than import means the
     surplus was going out. */
  const solarW = Math.max(0, Math.round(m.solarPowerW === null ? 0 : m.solarPowerW));
  const gridMag = Math.max(0, Math.round(m.gridPowerW === null ? 0 : m.gridPowerW));
  const exporting = addExp > addImp;
  const gridW = exporting ? -gridMag : gridMag;
  const loadW = Math.max(0, solarW + gridW);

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

  p.setProperty(MP.okAt, new Date().toISOString());
  p.deleteProperty(MP.errMsg);

  return {
    status: 'success',
    pulled: { solarW: solarW, gridW: gridW, loadW: loadW, voltage: m.voltageV, current: m.currentA },
    added:  { importKwh: addImp, exportKwh: addExp, solarKwh: addGen },
    stored: out
  };
}

function pullMeterQuiet_() {
  try {
    pullMeterNow();
  } catch (e) {
    const msg = (e && e.message) || String(e);
    console.error('Meter pull failed: ' + msg);
    const p = PropertiesService.getScriptProperties();
    p.setProperty(MP.errAt, new Date().toISOString());
    p.setProperty(MP.errMsg, msg.slice(0, 220));
  }
  /* Runs every 5 minutes, day and night, whether or not anyone has the
     dashboard open - so this is also where home power cut/restored
     events get noticed and logged in real time, not just when viewed. */
  if (typeof evaluatePowerStatus_ === 'function') {
    try { evaluatePowerStatus_(); } catch (ignore) { /* never block the meter pull on this */ }
  }
}

/* ============================================================
 *  STATUS FOR THE DASHBOARD
 *  Tells the page in one object whether the meter is wired up,
 *  when it last answered, and what went wrong if it did not.
 * ========================================================== */
function getMeterStatus() {
  const p = PropertiesService.getScriptProperties();
  const configured = !!(p.getProperty(MP.base) && p.getProperty(MP.id) &&
                        p.getProperty(MP.secret) && p.getProperty(MP.device));
  const okAt  = p.getProperty(MP.okAt) || null;
  const errAt = p.getProperty(MP.errAt) || null;
  let ageMin = null;
  if (okAt) {
    const t = new Date(okAt).getTime();
    if (t) ageMin = Math.round((Date.now() - t) / 60000);
  }
  const polling = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'pullMeterQuiet_';
  });
  return {
    configured: configured,
    polling: polling,
    at: okAt,
    ageMin: ageMin,
    connected: configured && ageMin !== null && ageMin <= 20,
    errorAt: errAt,
    error: p.getProperty(MP.errMsg) || null,
    swapped: circuitsSwapped_()
  };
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
