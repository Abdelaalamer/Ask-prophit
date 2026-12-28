/**
 * Attendance backend — Google Apps Script bound to a Google Sheet.
 * Sheets: Settings, Employees, Log, Daily
 * Run setup() once from the editor, then Deploy > Web app (Execute as: Me, Access: Anyone).
 */

const SS = SpreadsheetApp.getActive();
const TZ = () => SS.getSpreadsheetTimeZone();

const HEADERS = {
  Employees: ['Code', 'Name', 'PIN', 'DeviceID', 'Active', 'BoundAt', 'SelfRelinks', 'Email'],
  Log: ['Timestamp', 'Date', 'Time', 'Code', 'Name', 'Type', 'Result', 'Reason',
        'Lat', 'Lng', 'Accuracy_m', 'Distance_m', 'QR', 'DeviceID', 'UserAgent'],
  Daily: ['Date', 'Code', 'Name', 'CheckIn', 'CheckOut', 'Hours'],
};

const DEFAULT_SETTINGS = [
  ['OFFICE_LAT', '24.7136', 'Office latitude (from Google Maps)'],
  ['OFFICE_LNG', '46.6753', 'Office longitude'],
  ['RADIUS_M', '150', 'Allowed distance from office in meters'],
  ['MAX_ACCURACY_M', '100', 'Reject if GPS accuracy is worse than this'],
  ['REQUIRE_QR', 'FALSE', 'TRUE = employee must scan the rotating QR on the office screen'],
  ['QR_MAX_ACCURACY_M', '3000', 'When QR is on, accept coarse location up to this'],
  ['SELF_RELINK_LIMIT', '10', 'Max times an employee can move to a new phone by himself in 30 days (0 = admin only)'],
  ['WEEKLY_OFF', '5', 'Weekly day off: 0=Sun 1=Mon 2=Tue 3=Wed 4=Thu 5=Fri 6=Sat'],
  ['QR_WINDOW_SEC', '30', 'QR code changes every N seconds'],
  ['MIN_GAP_MIN', '2', 'Ignore repeated punches within N minutes'],
  ['ADMIN_EMAIL', '', 'Admin email (test reminder; report too if REPORT_EMAIL is empty)'],
  ['REPORT_EMAIL', '', 'Daily attendance/absence Excel report goes to this email (comma-separate for more)'],
  ['MONTHLY_EMAIL', '', 'Finished month sheet (Excel) is emailed here on the 1st of each month'],
  ['REPORT_TIME', '10:30', 'Time the daily report is sent (24h, e.g. 10:30). Empty = off'],
  ['REMIND_IN_HOUR', '8', 'Email employees who have not checked in by this hour (24h). Empty = off'],
  ['REMIND_OUT_HOUR', '17', 'Email employees who checked in but not out by this hour (24h). Empty = off'],
  ['APP_URL', '', 'Link to the app, included in reminder emails (optional)'],
  ['QR_SECRET', '', 'Auto-generated. Do not share'],
  ['KIOSK_KEY', '', 'Auto-generated. Put in the kiosk link'],
];

/* ---------------- setup ---------------- */

function setup() {
  Object.keys(HEADERS).forEach(name => {
    const sh = SS.getSheetByName(name) || SS.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS[name]);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, HEADERS[name].length).setFontWeight('bold').setBackground('#E6F4F1');
    }
  });
  let st = SS.getSheetByName('Settings');
  if (!st) {
    st = SS.insertSheet('Settings', 0);
    st.appendRow(['Key', 'Value', 'Notes']);
    st.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#E6F4F1');
    DEFAULT_SETTINGS.forEach(r => st.appendRow(r));
  }
  const s = getSettings_();
  if (!s.QR_SECRET) setSetting_('QR_SECRET', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
  if (!s.KIOSK_KEY) setSetting_('KIOSK_KEY', Utilities.getUuid().replace(/-/g, '').slice(0, 20));
  // Keep PIN / DeviceID as text
  SS.getSheetByName('Employees').getRange('A:D').setNumberFormat('@');
  const emp = SS.getSheetByName('Employees');
  if (emp.getLastRow() === 1) emp.appendRow(['1001', 'Sample Employee', '1234', '', 'TRUE', '']);
  SpreadsheetApp.flush();
}

/* ---------------- web entry ---------------- */

function doGet() {
  return json_({ ok: true, service: 'attendance' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, msg: 'Bad request' }); }
  try {
    switch (req.action) {
      case 'register': return json_(register_(req));
      case 'status':   return json_(status_(req));
      case 'punch':    return json_(punch_(req));
      case 'kiosk':    return json_(kiosk_(req));
      default:         return json_({ ok: false, msg: 'Unknown action' });
    }
  } catch (err) {
    return json_({ ok: false, msg: 'Server error: ' + err.message });
  }
}

/* ---------------- actions ---------------- */

// First-time device binding: employee code + PIN + new random deviceId
function register_(req) {
  const code = clean_(req.code), pin = clean_(req.pin), dev = clean_(req.deviceId);
  if (!code || !pin || dev.length < 20) return { ok: false, msg: 'Missing details' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const emp = findEmployee_(code);
    if (!emp || !emp.active) return { ok: false, msg: 'Employee ID not found or inactive' };
    if (emp.pin !== pin) { log_(emp, 'REGISTER', 'REJECTED', 'Wrong PIN', {}, req); return { ok: false, msg: 'Incorrect PIN' }; }
    // A phone can only ever belong to one employee (blocks punching for a colleague)
    const other = findByDevice_(dev);
    if (other && other.code !== code) {
      log_(emp, 'REGISTER', 'REJECTED', 'Phone already linked to employee ' + other.code, {}, req);
      return { ok: false, msg: 'This phone is linked to another employee.' };
    }
    const s = getSettings_();
    const sh = SS.getSheetByName('Employees');
    let note = 'Phone linked';

    if (emp.device && emp.device !== dev) {
      // Self-service move to a new phone / lost app data:
      // allowed only from inside the workplace, and a limited number of times.
      const limit = s.SELF_RELINK_LIMIT === undefined || s.SELF_RELINK_LIMIT === '' ? 10 : Number(s.SELF_RELINK_LIMIT);
      const recent = recentRelinks_(sh.getRange(emp.row, 7).getValue());
      if (limit <= 0 || recent.length >= limit) {
        log_(emp, 'RELINK', 'REJECTED', 'Self re-link limit reached', {}, req);
        return { ok: false, msg: 'Your account is linked to another phone and the monthly limit for moving it is reached. Contact admin.' };
      }
      const geo = { lat: Number(req.lat), lng: Number(req.lng), acc: Number(req.accuracy), qr: clean_(req.qr) };
      if (!isFinite(geo.lat) || !isFinite(geo.lng))
        return { ok: false, needLocation: true, requireQr: isTrue_(s.REQUIRE_QR),
                 msg: 'Your account was linked to another phone. Re-linking it to this phone — you must be at work.' };
      const err = presenceError_(geo, s);
      if (err) { log_(emp, 'RELINK', 'REJECTED', err, geo, req); return { ok: false, msg: 'To re-link your phone: ' + err }; }
      recent.push(Utilities.formatDate(new Date(), TZ(), 'yyyy-MM-dd'));
      sh.getRange(1, 7).setValue('SelfRelinks');
      sh.getRange(emp.row, 7).setNumberFormat('@').setValue(recent.join(','));
      note = 'Self re-link to new phone (' + recent.length + '/' + limit + ' in 30 days)';
      log_(emp, 'RELINK', 'OK', note, geo, req);
    } else {
      log_(emp, 'REGISTER', 'OK', note, {}, req);
    }
    sh.getRange(emp.row, 4).setValue(dev);
    sh.getRange(emp.row, 6).setValue(new Date());
    return { ok: true, name: emp.name, requireQr: isTrue_(s.REQUIRE_QR), msg: note };
  } finally { lock.releaseLock(); }
}

function status_(req) {
  const emp = auth_(req);
  if (!emp) return { ok: false, unbound: true, msg: 'This phone is no longer linked. Enter your ID and PIN again (you must be at work).' };
  const today = Utilities.formatDate(new Date(), TZ(), 'yyyy-MM-dd');
  ensureDayWithLock_(today);
  const d = findDaily_(today, emp.code);
  return {
    ok: true, name: emp.name, requireQr: isTrue_(getSettings_().REQUIRE_QR),
    checkIn: d ? fmtTime_(d.in) : '', checkOut: d ? fmtTime_(d.out) : '',
  };
}

function punch_(req) {
  const type = req.type === 'OUT' ? 'OUT' : 'IN';
  const s = getSettings_();
  const geo = {
    lat: Number(req.lat), lng: Number(req.lng), acc: Number(req.accuracy),
    qr: clean_(req.qr),
  };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const emp = auth_(req);
    if (!emp) {
      const e2 = findEmployee_(clean_(req.code));
      if (e2) log_(e2, type, 'REJECTED', 'Unlinked phone', geo, req);
      return { ok: false, unbound: true, msg: 'This phone is no longer linked. Enter your ID and PIN again (you must be at work).' };
    }
    const err = presenceError_(geo, s);
    if (err) return reject_(emp, type, err, geo, req);

    const now = new Date();
    const today = Utilities.formatDate(now, TZ(), 'yyyy-MM-dd');
    ensureDay_(today);
    const d = findDaily_(today, emp.code);
    const gap = Number(s.MIN_GAP_MIN) * 60000;
    const sh = SS.getSheetByName('Daily');
    let row;

    if (type === 'IN') {
      if (d && d.in) return { ok: true, already: true, msg: 'Already checked in at ' + fmtTime_(d.in), time: fmtTime_(d.in) };
      if (d) { row = d.row; sh.getRange(row, 4).setValue(now); }
      else { sh.appendRow([today, emp.code, emp.name, now, '', '']); row = sh.getLastRow(); }
      paintDailyRow_(sh, row, today, true, false);
    } else {
      if (!d || !d.in) return reject_(emp, type, 'No check-in recorded today', geo, req);
      if (d.out && now - d.out < gap) return { ok: true, already: true, msg: 'Check-out already recorded at ' + fmtTime_(d.out), time: fmtTime_(d.out) };
      const r = d.row;
      sh.getRange(r, 5).setValue(now);
      sh.getRange(r, 6).setValue(Math.round((now - d.in) / 36e5 * 100) / 100);
      paintDailyRow_(sh, r, today, true, true);
    }
    sh.getRange('D:E').setNumberFormat('hh:mm');
    log_(emp, type, 'OK', '', geo, req);
    return { ok: true, msg: (type === 'IN' ? 'Checked in at ' : 'Checked out at ') + fmtTime_(now), time: fmtTime_(now) };
  } finally { lock.releaseLock(); }
}

// Office screen asks for the current QR code
function kiosk_(req) {
  const s = getSettings_();
  if (!s.KIOSK_KEY || clean_(req.key) !== s.KIOSK_KEY) return { ok: false, msg: 'Invalid kiosk key' };
  const win = Number(s.QR_WINDOW_SEC) || 30;
  const slot = Math.floor(Date.now() / 1000 / win);
  const left = win - Math.floor(Date.now() / 1000) % win;
  return { ok: true, code: qrFor_(slot, s.QR_SECRET), secondsLeft: left, window: win };
}

/* ---------------- Daily sheet: all employees, colors, weekly-off line ---------------- */

// One colour per weekday: [light = day background, strong = done]
const DAY_COLORS = [
  ['#E3F2FD', '#64B5F6'], ['#E8F5E9', '#66BB6A'], ['#FFF3E0', '#FFA726'], ['#F3E5F5', '#BA68C8'],
  ['#E0F7FA', '#26C6DA'], ['#FFFDE7', '#FFEE58'], ['#FCE4EC', '#F06292'],
];
const OFF_LINE_COLOR = '#C62828';   // weekly-off separator line in Daily
const OFF_MARK = 'OFF-DAY';         // hidden marker in column C of the separator row
const WEEKDAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

function dayColors_(date) {
  const n = Math.round(Date.parse(date + 'T00:00:00Z') / 864e5);
  return DAY_COLORS[((n % 7) + 7) % 7];
}
function dateKey_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ(), 'yyyy-MM-dd') : String(v).trim(); }
function weekday_(date) { return new Date(date + 'T00:00:00Z').getUTCDay(); }
function addDays_(date, n) { return Utilities.formatDate(new Date(Date.parse(date + 'T12:00:00Z') + n * 864e5), 'UTC', 'yyyy-MM-dd'); }
// Weekly day off (0=Sun … 5=Fri, 6=Sat). Setting WEEKLY_OFF, default Friday.
function isOffDay_(date) {
  const v = getSettings_().WEEKLY_OFF;
  const off = v === undefined || v === '' ? 5 : Number(v);
  return weekday_(date) === off;
}
function isOffRow_(r) { return String(r[2]).trim() === OFF_MARK && !String(r[1]).trim(); }

// Row backgrounds: day colour for the row; strong colour on each check done;
// whole row strong when both check-in and check-out are done.
function rowColors_(date, hasIn, hasOut) {
  const c = dayColors_(date);
  if (hasIn && hasOut) return [c[1], c[1], c[1], c[1], c[1], c[1]];
  return [c[0], c[0], c[0], hasIn ? c[1] : c[0], hasOut ? c[1] : c[0], c[0]];
}
function paintDailyRow_(sh, row, date, hasIn, hasOut) {
  sh.getRange(row, 1, 1, 6).setBackgrounds([rowColors_(date, hasIn, hasOut)])
    .setFontWeight(hasIn && hasOut ? 'bold' : 'normal');
}
// The weekly-off day is a thin coloured line, no employee rows
function styleOffRow_(sh, row) {
  sh.getRange(row, 1, 1, 6).setBackground(OFF_LINE_COLOR).setFontColor(OFF_LINE_COLOR).setFontSize(2);
  sh.setRowHeight(row, 5);
}

function activeEmployees_() {
  return SS.getSheetByName('Employees').getDataRange().getValues().slice(1)
    .filter(e => String(e[0]).trim() && isTrue_(e[4]))
    .map(e => ({ code: String(e[0]).trim(), name: String(e[1]), email: String(e[7] || '').trim() }));
}

// Adds today's rows (every active employee) or, on the weekly-off day, the separator line.
// Also adds separator lines for off-days skipped since the last date in the sheet.
function ensureDay_(date) {
  const cache = CacheService.getScriptCache();
  if (cache.get('day:' + date)) return;
  const sh = SS.getSheetByName('Daily');
  const n = sh.getLastRow();
  const have = new Set();
  let lastDate = '';
  if (n >= 2) {
    const start = Math.max(2, n - 3000);
    sh.getRange(start, 1, n - start + 1, 3).getValues().forEach(r => {
      const k = dateKey_(r[0]);
      if (k > lastDate) lastDate = k;
      if (k === date) have.add(isOffRow_(r) ? OFF_MARK : String(r[1]).trim());
    });
  }
  // separator lines for off-days between the last recorded date and today
  if (lastDate && lastDate < date) {
    for (let d = addDays_(lastDate, 1), i = 0; d < date && i < 31; d = addDays_(d, 1), i++) {
      if (isOffDay_(d)) { sh.appendRow([d, '', OFF_MARK, '', '', '']); styleOffRow_(sh, sh.getLastRow()); }
    }
  }
  if (isOffDay_(date)) {
    if (!have.has(OFF_MARK)) { sh.appendRow([date, '', OFF_MARK, '', '', '']); styleOffRow_(sh, sh.getLastRow()); }
  } else {
    const add = activeEmployees_().filter(e => !have.has(e.code)).map(e => [date, e.code, e.name, '', '', '']);
    if (add.length) {
      const first = sh.getLastRow() + 1;
      sh.getRange(first, 1, add.length, 6).setValues(add)
        .setBackgrounds(add.map(() => rowColors_(date, false, false)));
    }
  }
  const ym = date.slice(0, 7);
  if (!SS.getSheetByName(monthSheetName_(ym))) { try { buildMonthlySheet(ym); } catch (e) { console.error(e); } }
  cache.put('day:' + date, '1', 3600);
}
function ensureDayWithLock_(date) {
  if (CacheService.getScriptCache().get('day:' + date)) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try { ensureDay_(date); } finally { lock.releaseLock(); }
}

// Menu: rebuild Daily (every employee every working day, off-day lines, sorted, coloured)
// and the current month's Monthly sheet.
function refreshDailySheet() {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = SS.getSheetByName('Daily');
    const today = Utilities.formatDate(new Date(), TZ(), 'yyyy-MM-dd');
    const n = sh.getLastRow();
    const emps = activeEmployees_();
    // keep real employee rows; drop old separators and empty rows on off-days
    let rows = (n >= 2 ? sh.getRange(2, 1, n - 1, 6).getValues() : [])
      .map(r => { r[0] = dateKey_(r[0]); return r; })
      .filter(r => r[0] && !isOffRow_(r) && !(isOffDay_(r[0]) && !r[3] && !r[4]));
    const byDate = {};
    rows.forEach(r => (byDate[r[0]] = byDate[r[0]] || new Set()).add(String(r[1]).trim()));
    const dates = Object.keys(byDate).concat([today]).sort();
    for (let d = dates[0], i = 0; d <= today && i < 400; d = addDays_(d, 1), i++) {
      if (isOffDay_(d)) { rows.push([d, '', OFF_MARK, '', '', '']); continue; }
      if (!byDate[d] && d !== today) continue;          // day nobody used the app: leave out
      const set = byDate[d] || new Set();
      emps.forEach(e => { if (!set.has(e.code)) rows.push([d, e.code, e.name, '', '', '']); });
    }
    rows.sort((a, b) => a[0] < b[0] ? -1 : a[0] > b[0] ? 1 :
      String(a[1]).localeCompare(String(b[1]), undefined, { numeric: true }));
    if (n >= 2) {
      const old = sh.getRange(2, 1, n - 1, 6);
      old.clearContent().setBackground(null).setFontWeight('normal').setFontColor(null).setFontSize(10);
      sh.setRowHeights(2, n - 1, 21);
    }
    if (rows.length) {
      const rg = sh.getRange(2, 1, rows.length, 6);
      rg.setValues(rows);
      rg.setBackgrounds(rows.map(r => isOffRow_(r) ? Array(6).fill(OFF_LINE_COLOR) : rowColors_(r[0], !!r[3], !!r[4])));
      rg.setFontWeights(rows.map(r => Array(6).fill(r[3] && r[4] ? 'bold' : 'normal')));
      rows.forEach((r, i) => { if (isOffRow_(r)) styleOffRow_(sh, i + 2); });
    }
    sh.getRange('A:A').setNumberFormat('yyyy-mm-dd');
    sh.getRange('D:E').setNumberFormat('hh:mm');
    CacheService.getScriptCache().put('day:' + today, '1', 3600);
  } finally { lock.releaseLock(); }
  buildMonthlySheet();
  if (!automationInstalled_()) installAutomation();
}

/* ---------------- Monthly sheet (one per month, for submitting to the company) ---------------- */

// Employees one under another (2 rows each: In / Out), days 1..31 across.
// Blocks alternate white / grey; a problem cell (absent, missed punch) gets the opposite colour.
function buildMonthlySheet(ym) {
  ym = ym || Utilities.formatDate(new Date(), TZ(), 'yyyy-MM');
  if (!/^\d{4}-\d{2}$/.test(ym)) throw new Error('Month must look like 2026-12');
  const s = getSettings_();
  const ABSENT = s.ABSENT_TEXT || 'Absent';
  const MISSED = s.MISSED_TEXT || 'No check out';
  const WHITE = '#FFFFFF', GREY = '#D9D9D9', OFF_BG = '#FFCDD2', PROBLEM_FONT = '#B71C1C';
  const Y = Number(ym.slice(0, 4)), M = Number(ym.slice(5, 7));
  const nDays = new Date(Date.UTC(Y, M, 0)).getUTCDate();
  const today = Utilities.formatDate(new Date(), TZ(), 'yyyy-MM-dd');
  const dates = []; for (let d = 1; d <= nDays; d++) dates.push(ym + '-' + ('0' + d).slice(-2));

  // records for this month from Daily
  const rec = {}, usedDays = new Set();   // usedDays: days the system ran (someone checked in)
  const dv = SS.getSheetByName('Daily').getDataRange().getValues().slice(1);
  dv.forEach(r => {
    const k = dateKey_(r[0]), code = String(r[1]).trim();
    if (!code || k.slice(0, 7) !== ym) return;
    if (r[3]) usedDays.add(k);
    (rec[code] = rec[code] || {})[k] = { in: r[3], out: r[4], hours: Number(r[5]) || 0 };
  });
  // employees in Employees-sheet order: active ones + anyone with records this month
  const emps = SS.getSheetByName('Employees').getDataRange().getValues().slice(1)
    .filter(e => String(e[0]).trim() && (isTrue_(e[4]) || rec[String(e[0]).trim()]))
    .map(e => ({ code: String(e[0]).trim(), name: String(e[1]) }));

  const W = 3 + nDays + 4;
  const head1 = ['Attendance — ' + Utilities.formatDate(new Date(Date.UTC(Y, M - 1, 15)), 'UTC', 'MMMM yyyy')].concat(Array(W - 1).fill(''));
  const head2 = ['Code', 'Name', ''].concat(dates.map((d, i) => i + 1), ['Present', 'Absent', 'No check out', 'Hours']);
  const head3 = ['', '', ''].concat(dates.map(d => WEEKDAYS[weekday_(d)]), ['', '', '', '']);
  const vals = [head1, head2, head3];
  const bgs = [Array(W).fill('#263238'), Array(W).fill('#37474F'), Array(W).fill('#37474F')];
  const fonts = [Array(W).fill('#FFFFFF'), Array(W).fill('#FFFFFF'), Array(W).fill('#FFFFFF')];
  dates.forEach((d, i) => { if (isOffDay_(d)) { bgs[1][3 + i] = bgs[2][3 + i] = OFF_LINE_COLOR; } });

  emps.forEach((e, idx) => {
    const base = idx % 2 ? GREY : WHITE, flip = idx % 2 ? WHITE : GREY;
    const rIn = [e.code, e.name, 'In'], rOut = ['', '', 'Out'];
    const bIn = [base, base, base], bOut = [base, base, base];
    const fIn = ['#000000', '#000000', '#000000'], fOut = ['#000000', '#000000', '#000000'];
    let present = 0, absent = 0, missed = 0, hours = 0;
    dates.forEach(d => {
      const r = (rec[e.code] || {})[d];
      const tin = r && r.in ? fmtTime_(r.in) : '', tout = r && r.out ? fmtTime_(r.out) : '';
      let vi = tin, vo = tout, bi = base, bo = base, fi = '#000000', fo = '#000000';
      if (isOffDay_(d) && !tin) { bi = bo = OFF_BG; }
      else if (d > today || (!tin && !usedDays.has(d))) { /* future, or holiday / before launch: blank */ }
      else if (!tin) {
        if (d < today) { vi = vo = ABSENT; bi = bo = flip; fi = fo = PROBLEM_FONT; absent++; }
      } else {
        present++; hours += r.hours;
        if (!tout && d < today) { vo = MISSED; bo = flip; fo = PROBLEM_FONT; missed++; }
      }
      rIn.push(vi); rOut.push(vo); bIn.push(bi); bOut.push(bo); fIn.push(fi); fOut.push(fo);
    });
    rIn.push(present, absent, missed, Math.round(hours * 100) / 100); rOut.push('', '', '', '');
    for (let k = 0; k < 4; k++) { bIn.push(base); bOut.push(base); fIn.push('#000000'); fOut.push('#000000'); }
    vals.push(rIn, rOut); bgs.push(bIn, bOut); fonts.push(fIn, fOut);
  });

  const name = monthSheetName_(ym);
  let sh = SS.getSheetByName(name);
  if (!sh && SS.getSheetByName('Monthly ' + ym)) sh = SS.getSheetByName('Monthly ' + ym).setName(name);
  if (!sh) {
    const after = SS.getSheetByName('Daily');
    sh = SS.insertSheet(name, after ? after.getIndex() : SS.getSheets().length);
  }
  sh.getDataRange().breakApart();
  sh.clear();
  if (sh.getMaxColumns() < W) sh.insertColumnsAfter(sh.getMaxColumns(), W - sh.getMaxColumns());
  const rg = sh.getRange(1, 1, vals.length, W);
  rg.setNumberFormat('@').setValues(vals).setBackgrounds(bgs).setFontColors(fonts)
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(9);
  sh.getRange(1, 1, 1, W).merge().setFontSize(13).setFontWeight('bold');
  sh.getRange(2, 1, 2, W).setFontWeight('bold');
  sh.getRange(2, 1, 2, 1).merge(); sh.getRange(2, 2, 2, 1).merge();
  for (let k = 0; k < 4; k++) sh.getRange(2, 3 + nDays + 1 + k, 2, 1).merge();
  for (let i = 0; i < emps.length; i++) {
    const r = 4 + i * 2;
    sh.getRange(r, 1, 2, 1).merge(); sh.getRange(r, 2, 2, 1).merge().setHorizontalAlignment('left');
    for (let k = 0; k < 4; k++) sh.getRange(r, 3 + nDays + 1 + k, 2, 1).merge();
    sh.getRange(r, 1, 2, W).setBorder(true, true, true, true, null, null, '#9E9E9E', SpreadsheetApp.BorderStyle.SOLID);
  }
  sh.setFrozenRows(3); sh.setFrozenColumns(3);
  sh.setColumnWidth(1, 55); sh.setColumnWidth(2, 150); sh.setColumnWidth(3, 35);
  sh.setColumnWidths(4, nDays, 44); sh.setColumnWidths(4 + nDays, 4, 70);
  SpreadsheetApp.flush();
  return sh;
}
function monthSheetName_(ym) {
  return Utilities.formatDate(new Date(Date.UTC(Number(ym.slice(0, 4)), Number(ym.slice(5, 7)) - 1, 15)), 'UTC', 'MMMM yyyy');
}
function prevMonth_(ym) {
  const Y = Number(ym.slice(0, 4)), M = Number(ym.slice(5, 7));
  return M === 1 ? (Y - 1) + '-12' : Y + '-' + ('0' + (M - 1)).slice(-2);
}

// Runs every hour: keeps this month's sheet up to date (created automatically on the 1st).
// In the first 2 days of a month it also finalises last month's sheet.
function hourlyJob() {
  const now = new Date();
  const ym = Utilities.formatDate(now, TZ(), 'yyyy-MM');
  const day = Number(Utilities.formatDate(now, TZ(), 'd'));
  if (day <= 2) buildMonthlySheet(prevMonth_(ym));
  buildMonthlySheet(ym);
  // on the 1st, from 9:00, email last month's finished sheet once
  const props = PropertiesService.getScriptProperties();
  const flag = 'monthly:' + prevMonth_(ym);
  if (day === 1 && Number(Utilities.formatDate(now, TZ(), 'H')) >= 9 && getSettings_().MONTHLY_EMAIL && !props.getProperty(flag)) {
    props.setProperty(flag, '1');
    try { emailMonthlySheet_(prevMonth_(ym)); } catch (e) { console.error(e); }
  }
}

// Emails one month sheet as an .xlsx file to MONTHLY_EMAIL
function emailMonthlySheet_(ym) {
  const to = getSettings_().MONTHLY_EMAIL;
  if (!to) throw new Error('Add MONTHLY_EMAIL in the Settings sheet first');
  const name = monthSheetName_(ym);
  let src = SS.getSheetByName(name);
  if (!src) { buildMonthlySheet(ym); src = SS.getSheetByName(name); }
  const tmp = SpreadsheetApp.create('Attendance ' + name);
  const copy = src.copyTo(tmp).setName(name);
  tmp.getSheets().filter(sh => sh.getSheetId() !== copy.getSheetId()).forEach(sh => tmp.deleteSheet(sh));
  SpreadsheetApp.flush();
  const url = 'https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx';
  const blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } })
    .getBlob().setName('Attendance-' + name.replace(/ /g, '-') + '.xlsx');
  try {
    MailApp.sendEmail(to, 'Monthly attendance ' + name, 'Attached is the attendance sheet for ' + name +
      '.\n\nThis is an automatic message.', { attachments: [blob], name: 'Attendance' });
    log_({ code: '', name: name }, 'MONTHLY_EMAIL', 'SENT', to, {}, {});
  } catch (err) {
    log_({ code: '', name: name }, 'MONTHLY_EMAIL', 'FAILED', String(err.message || err), {}, {});
    throw err;
  } finally { DriveApp.getFileById(tmp.getId()).setTrashed(true); }
}

// Menu: email the current month's sheet now (to test, or to send mid-month)
function emailMonthlySheetNow() {
  const ym = Utilities.formatDate(new Date(), TZ(), 'yyyy-MM');
  const ui = SpreadsheetApp.getUi();
  try {
    buildMonthlySheet(ym);
    emailMonthlySheet_(ym);
    ui.alert('Sent ' + monthSheetName_(ym) + ' to ' + getSettings_().MONTHLY_EMAIL +
      '\n\nIf it does not arrive in a few minutes, check Junk/Spam, then ask IT to allow emails from this Gmail address.');
  } catch (e) { ui.alert('Could not send: ' + (e.message || e)); }
}

// Installs the hourly month-sheet update and the 15-minute job (reminders + daily report).
function installAutomation() {
  ScriptApp.getProjectTriggers()
    .filter(t => ['hourlyJob', 'emailDailyReport', 'reminderJob'].indexOf(t.getHandlerFunction()) >= 0)
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('hourlyJob').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('reminderJob').timeBased().everyMinutes(15).create();
  const emp = SS.getSheetByName('Employees');
  if (!String(emp.getRange(1, 8).getValue()).trim()) emp.getRange(1, 8).setValue('Email').setFontWeight('bold').setBackground('#E6F4F1');
}
function automationInstalled_() {
  const h = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  return h.indexOf('hourlyJob') >= 0 && h.indexOf('reminderJob') >= 0;
}

/* ---------------- Email reminders ---------------- */

// Runs every 15 minutes. At REMIND_IN_HOUR (default 8:00) emails everyone with no check-in today;
// at REMIND_OUT_HOUR (default 17:00) emails everyone who checked in but not out. Once per day each,
// never on the weekly day off. Employee emails go in column H (Email) of the Employees sheet.
function reminderJob() {
  const s = getSettings_();
  const now = new Date();
  const today = Utilities.formatDate(now, TZ(), 'yyyy-MM-dd');
  dropOldReportTrigger_();
  tidySentMail_();
  if (isOffDay_(today)) return;
  const mins = Number(Utilities.formatDate(now, TZ(), 'H')) * 60 + Number(Utilities.formatDate(now, TZ(), 'm'));
  const props = PropertiesService.getScriptProperties();
  // daily report at REPORT_TIME (default 10:30), in the sheet's time zone
  const rt = String(s.REPORT_TIME === undefined ? '10:30' : s.REPORT_TIME).match(/^(\d{1,2})(?:[:.](\d{2}))?/);
  if (rt) {
    const start = Number(rt[1]) * 60 + Number(rt[2] || 0);
    const flag = 'report:' + today;
    if (mins >= start && mins <= start + 90 && !props.getProperty(flag)) {
      props.setProperty(flag, '1');
      try { emailDailyReport(); } catch (err) { console.error(err); }
    }
  }
  [['IN', s.REMIND_IN_HOUR === undefined ? '8' : s.REMIND_IN_HOUR],
   ['OUT', s.REMIND_OUT_HOUR === undefined ? '17' : s.REMIND_OUT_HOUR]].forEach(([type, hour]) => {
    if (hour === '' || !isFinite(Number(hour))) return;
    const start = Number(hour) * 60;
    if (mins < start || mins > start + 90) return;            // only in the 90 min after the set time
    const flag = 'remind:' + type + ':' + today;
    if (props.getProperty(flag)) return;
    props.setProperty(flag, '1');
    sendReminders_(type, today, s);
  });
}

// The old version emailed the report from a daily trigger in the script's own time zone
// (it arrived around noon). Remove that trigger so the report is only sent at REPORT_TIME.
function dropOldReportTrigger_() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'emailDailyReport')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

// Keeps the sender's Gmail tidy: reminder emails are moved to Trash (they never pile up in Sent),
// and daily/monthly report emails are filed under the Gmail label (folder) "Attendance Reports".
const REPORT_LABEL = 'Attendance Reports';
function tidySentMail_() {
  try {
    const me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
    GmailApp.search('in:sent subject:"Reminder: you have not" newer_than:7d', 0, 100).forEach(t =>
      t.getMessages().forEach(m => {
        if (!m.isInTrash() && /^Reminder: you have not/.test(m.getSubject()) &&
            (!me || m.getFrom().toLowerCase().indexOf(me) >= 0)) m.moveToTrash();
      }));
    const label = GmailApp.getUserLabelByName(REPORT_LABEL) || GmailApp.createLabel(REPORT_LABEL);
    const reports = GmailApp.search('in:sent (subject:"Attendance report" OR subject:"Monthly attendance") -label:"' +
      REPORT_LABEL + '" newer_than:40d', 0, 100);
    if (reports.length) label.addToThreads(reports);
  } catch (e) { console.error('tidySentMail_: ' + (e.message || e)); }
}

function sendReminders_(type, today, s) {
  ensureDayWithLock_(today);
  const sh = SS.getSheetByName('Daily');
  const n = sh.getLastRow();
  const day = {};
  if (n >= 2) {
    const start = Math.max(2, n - 3000);
    sh.getRange(start, 1, n - start + 1, 5).getValues().forEach(r => {
      if (dateKey_(r[0]) === today && String(r[1]).trim()) day[String(r[1]).trim()] = { in: r[3], out: r[4] };
    });
  }
  const link = s.APP_URL ? '\n\nOpen the app: ' + s.APP_URL : '';
  activeEmployees_().forEach(e => {
    if (!e.email || e.email.indexOf('@') < 0) return;
    const d = day[e.code] || {};
    const due = type === 'IN' ? !d.in : (d.in && !d.out);
    if (!due) return;
    const subject = type === 'IN' ? 'Reminder: you have not checked in today' : 'Reminder: you have not checked out today';
    const body = 'Hi ' + e.name + ',\n\n' +
      (type === 'IN' ? 'Our records show no check-in for you today (' + today + '). Please check in from the Attendance app when you arrive at work.'
                     : 'You checked in today at ' + fmtTime_(d.in) + ' but there is no check-out yet. Please remember to check out from the Attendance app before you leave work.') +
      link + '\n\nThis is an automatic message.';
    try {
      MailApp.sendEmail({ to: e.email, subject: subject, body: body, name: 'Attendance' });
      log_({ code: e.code, name: e.name }, 'REMIND_' + type, 'SENT', e.email, {}, {});
    } catch (err) {
      log_({ code: e.code, name: e.name }, 'REMIND_' + type, 'FAILED', String(err.message || err), {}, {});
    }
  });
}

// Menu: send a test reminder to the admin email to check it arrives
function testReminderEmail() {
  const to = getSettings_().ADMIN_EMAIL || Session.getActiveUser().getEmail();
  MailApp.sendEmail({ to: to, subject: 'Reminder: you have not checked in today (TEST)',
    body: 'This is a test of the attendance reminder email.', name: 'Attendance' });
  SpreadsheetApp.getUi().alert('Test reminder sent to ' + to);
}

function buildMonthlyPrompt() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Monthly sheet', 'Which month? (example: 2026-12)', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  buildMonthlySheet(r.getResponseText().trim());
}

/* ---------------- helpers ---------------- */

// Returns an error message if the location/QR does not prove presence at work, else ''.
// Fills geo.dist. With QR on, the scan proves presence, so iPhone's coarse
// "approximate" location (~1400 m) is tolerated up to QR_MAX_ACCURACY_M.
function presenceError_(geo, s) {
  if (!isFinite(geo.lat) || !isFinite(geo.lng)) return 'No location';
  geo.dist = Math.round(haversine_(geo.lat, geo.lng, Number(s.OFFICE_LAT), Number(s.OFFICE_LNG)));
  const useQr = isTrue_(s.REQUIRE_QR);
  if (useQr && !validQr_(geo.qr, s)) return 'Invalid or expired QR code. Scan the code on the office screen.';
  const maxAcc = useQr ? Number(s.QR_MAX_ACCURACY_M || 3000) : Number(s.MAX_ACCURACY_M);
  if (!isFinite(geo.acc) || geo.acc > maxAcc)
    return 'Location accuracy too low (' + Math.round(geo.acc) + ' m). ' +
      (geo.acc > 1000 ? 'Your phone is sending approximate location. iPhone: Settings > Privacy & Security > Location Services > Safari Websites > turn Precise Location OFF then ON, then restart the phone.'
                      : 'Turn on GPS and try near a window.');
  const allowed = Number(s.RADIUS_M) + (useQr ? Math.round(geo.acc) : 0);
  if (geo.dist > allowed) return 'You are outside the workplace area (' + geo.dist + ' m away)';
  return '';
}

// Dates (yyyy-MM-dd) of self re-links within the last 30 days
function recentRelinks_(cell) {
  const cutoff = Utilities.formatDate(new Date(Date.now() - 30 * 864e5), TZ(), 'yyyy-MM-dd');
  return String(cell || '').split(',').map(x => x.trim()).filter(x => x && x >= cutoff);
}

function auth_(req) {
  const emp = findEmployee_(clean_(req.code));
  const dev = clean_(req.deviceId);
  if (!emp || !emp.active || !emp.device || emp.device !== dev) return null;
  return emp;
}

function reject_(emp, type, reason, geo, req) {
  log_(emp, type, 'REJECTED', reason, geo, req);
  return { ok: false, msg: reason };
}

function qrFor_(slot, secret) {
  const sig = Utilities.computeHmacSha256Signature(String(slot), secret);
  return 'ATT-' + Utilities.base64EncodeWebSafe(sig).replace(/[^A-Za-z0-9]/g, '').slice(0, 12);
}

function validQr_(code, s) {
  if (!code) return false;
  const win = Number(s.QR_WINDOW_SEC) || 30;
  const slot = Math.floor(Date.now() / 1000 / win);
  // accept current + previous slot (covers scan delay / clock skew)
  return code === qrFor_(slot, s.QR_SECRET) || code === qrFor_(slot - 1, s.QR_SECRET);
}

function log_(emp, type, result, reason, geo, req) {
  const now = new Date();
  SS.getSheetByName('Log').appendRow([
    now, Utilities.formatDate(now, TZ(), 'yyyy-MM-dd'), Utilities.formatDate(now, TZ(), 'HH:mm:ss'),
    emp.code, emp.name, type, result, reason || '',
    geo.lat || '', geo.lng || '', isFinite(geo.acc) ? Math.round(geo.acc) : '', geo.dist != null ? geo.dist : '',
    geo.qr || '', clean_(req.deviceId).slice(0, 12), String(req.ua || '').slice(0, 120),
  ]);
}

function findEmployee_(code) {
  if (!code) return null;
  const v = SS.getSheetByName('Employees').getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]).trim() === code) {
      return { row: i + 1, code, name: String(v[i][1]), pin: String(v[i][2]).trim(),
               device: String(v[i][3]).trim(), active: isTrue_(v[i][4]) };
    }
  }
  return null;
}

function findByDevice_(dev) {
  const v = SS.getSheetByName('Employees').getDataRange().getValues();
  // inactive (old / left) employee rows do not block a phone
  for (let i = 1; i < v.length; i++)
    if (String(v[i][3]).trim() === dev && isTrue_(v[i][4])) return { code: String(v[i][0]).trim() };
  return null;
}

function findDaily_(date, code) {
  const sh = SS.getSheetByName('Daily');
  const n = sh.getLastRow();
  if (n < 2) return null;
  const start = Math.max(2, n - 3000); // only scan recent rows
  const v = sh.getRange(start, 1, n - start + 1, 5).getValues();
  for (let i = v.length - 1; i >= 0; i--) {
    const d = v[i][0] instanceof Date ? Utilities.formatDate(v[i][0], TZ(), 'yyyy-MM-dd') : String(v[i][0]);
    if (d === date && String(v[i][1]).trim() === code)
      return { row: start + i, in: v[i][3] || null, out: v[i][4] || null };
  }
  return null;
}

let SETTINGS_ = null;   // read once per request
function getSettings_() {
  if (SETTINGS_) return SETTINGS_;
  const rg = SS.getSheetByName('Settings').getDataRange();
  const v = rg.getValues();
  let dv = null;   // typed times like 10:30 become Date values: use the text shown in the cell
  const o = {};
  for (let i = 1; i < v.length; i++) {
    let val = v[i][1];
    if (val instanceof Date) val = (dv = dv || rg.getDisplayValues())[i][1];
    o[String(v[i][0]).trim()] = String(val).trim();
  }
  return (SETTINGS_ = o);
}

function setSetting_(key, val) {
  SETTINGS_ = null;
  const sh = SS.getSheetByName('Settings');
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]).trim() === key) { sh.getRange(i + 1, 2).setValue(val); return; }
  sh.appendRow([key, val, '']);
}

function haversine_(lat1, lon1, lat2, lon2) {
  const R = 6371000, rad = x => x * Math.PI / 180;
  const dLat = rad(lat2 - lat1), dLon = rad(lon2 - lon1);
  const a = Math.sin(dLat / 2) ** 2 + Math.cos(rad(lat1)) * Math.cos(rad(lat2)) * Math.sin(dLon / 2) ** 2;
  return 2 * R * Math.asin(Math.sqrt(a));
}

function fmtTime_(d) { return d instanceof Date ? Utilities.formatDate(d, TZ(), 'HH:mm') : (d ? String(d) : ''); }
function isTrue_(x) { return x === true || String(x).toUpperCase() === 'TRUE'; }
function clean_(x) { return String(x == null ? '' : x).trim().slice(0, 200); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------------- admin tools (run from editor / menu) ---------------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Attendance')
    .addItem('Refresh Daily + month sheet now', 'refreshDailySheet')
    .addItem('Build monthly sheet (choose month)…', 'buildMonthlyPrompt')
    .addItem('Reset phone for selected employee', 'unbindSelected')
    .addItem('Email today\'s report now', 'emailDailyReport')
    .addItem('Email this month\'s sheet now', 'emailMonthlySheetNow')
    .addItem('Turn on automatic updates (month sheet, reminders, daily report)', 'installAutomation')
    .addItem('Send a test reminder email to me', 'testReminderEmail')
    .addItem('Show QR screen link', 'showKioskKey')
    .addToUi();
}

// Select any cell in an employee's row on the Employees sheet, then run this
function unbindSelected() {
  const sh = SS.getActiveSheet();
  if (sh.getName() !== 'Employees') { SpreadsheetApp.getUi().alert('Open the Employees sheet and select the employee row'); return; }
  const r = sh.getActiveCell().getRow();
  if (r < 2) return;
  sh.getRange(r, 4).setValue('');
  sh.getRange(r, 6).setValue('');
  sh.getRange(r, 7).setValue('');   // also clears the self re-link counter
  SpreadsheetApp.getUi().alert('Phone reset for ' + sh.getRange(r, 2).getValue() +
    '. He can now open the app and enter his ID and PIN again (same ID, no new number needed).');
}

function showKioskKey() {
  SpreadsheetApp.getUi().alert('KIOSK_KEY = ' + getSettings_().KIOSK_KEY +
    '\nOpen on the office screen:\n.../kiosk.html?key=' + getSettings_().KIOSK_KEY);
}

// Emails today's Daily rows (so far) as an .xlsx file to REPORT_EMAIL (or ADMIN_EMAIL)
function emailDailyReport() {
  const s = getSettings_();
  const to = s.REPORT_EMAIL || s.ADMIN_EMAIL;
  if (!to) return;
  const today = Utilities.formatDate(new Date(), TZ(), 'yyyy-MM-dd');
  const asOf = Utilities.formatDate(new Date(), TZ(), 'HH:mm');
  ensureDayWithLock_(today);
  const src = SS.getSheetByName('Daily').getDataRange().getValues();
  const rows = [src[0]].concat(src.slice(1).filter(r => String(r[1]).trim() &&
    (r[0] instanceof Date ? Utilities.formatDate(r[0], TZ(), 'yyyy-MM-dd') : String(r[0])) === today));
  // add absent employees
  const present = new Set(rows.slice(1).map(r => String(r[1]).trim()));
  SS.getSheetByName('Employees').getDataRange().getValues().slice(1)
    .filter(e => isTrue_(e[4]) && !present.has(String(e[0]).trim()))
    .forEach(e => rows.push([today, e[0], e[1], 'Absent', '', '']));
  rows.forEach((r, i) => { if (i > 0 && !r[3]) r[3] = 'Absent'; });

  const tmp = SpreadsheetApp.create('Attendance ' + today);
  const sh = tmp.getSheets()[0];
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows.map(r => r.map((c, j) => c instanceof Date ? Utilities.formatDate(c, TZ(), j === 0 ? 'yyyy-MM-dd' : 'HH:mm') : c)));
  SpreadsheetApp.flush();
  const url = 'https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx';
  const blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } })
    .getBlob().setName('Attendance-' + today + '.xlsx');
  const absent = rows.slice(1).filter(r => r[3] === 'Absent').length;
  MailApp.sendEmail(to, 'Attendance report ' + today + ' (as of ' + asOf + ')',
    'Attached is today\'s attendance report as of ' + asOf + '.\n\nChecked in: ' + (rows.length - 1 - absent) +
    '\nAbsent / not checked in yet: ' + absent + '\n\nThis is an automatic message.',
    { attachments: [blob], name: 'Attendance' });
  log_({ code: '', name: '' }, 'DAILY_REPORT', 'SENT', to, {}, {});
  DriveApp.getFileById(tmp.getId()).setTrashed(true);
}

function installDailyEmail() { installAutomation(); }   // kept for older menu links
