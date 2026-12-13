/**
 * eFleet · DPWH Bureau of Equipment — monthly ESPMUR / EDAUR portal (Apps Script backend)
 * Database: the "eFleet Database" Google Sheet. Offices and officials come from the PGD (single source of truth).
 * Deploy: Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone.
 */
const DB_ID = '1wJA6q6uUjMgqiqsoIB4xGSracOskjad7Aj1apgZ-InY';
const TZ = 'Asia/Manila';
const BOE = 'Bureau of Equipment';
const REPORTING = ['District Engineering Office', 'Regional Office'];
const FLOW = ['Draft', 'Prepared', 'Reviewed', 'Approved', 'Validated', 'Received'];
const BHME_TYPES = ['H1M', 'H1', 'H2', 'H3L', 'H3H', 'F17', 'L2L', 'L2H', 'LX', 'N1', 'Z18', 'Z1S'];   // EDAUR Form 1 list, DO 134 s2016
const LOGO = 'https://raw.githubusercontent.com/tenrenti01/eFleetPortal/main/';
const EXTRA_COLS = { UnitOps: ['Outsourced Labor', 'Work Location', 'End User Office', 'Fuel Type'], Disposal: ['Appraised Value (PhP)'] };
let DB_ = null;

/* ------------------------------------------------------------------ web app */
function doGet() {
  const t = HtmlService.createTemplateFromFile('App');
  t.boot = JSON.stringify(ownerBoot_());
  return t.evaluate().setTitle('eFleet · DPWH Bureau of Equipment').setFaviconUrl(LOGO + 'favicon.png')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function ownerBoot_() {   // the sheet owner opening the app while signed in to Google skips the e-mail code
  try {
    const me = (Session.getActiveUser().getEmail() || '').toLowerCase();
    if (me && me === Session.getEffectiveUser().getEmail().toLowerCase()) return { token: newToken_(me) };
  } catch (e) {}
  return {};
}

/* ------------------------------------------------------------------ sheet helpers */
function db_() { return DB_ || (DB_ = SpreadsheetApp.openById(DB_ID)); }
function sh_(name) { const s = db_().getSheetByName(name); if (!s) throw new Error('Missing tab: ' + name); return s; }
function table_(name, display) {
  const s = sh_(name), r = s.getDataRange();
  const v = display ? r.getDisplayValues() : r.getValues();
  const h = v.shift().map(String);
  const ix = {}; h.forEach((k, i) => ix[k] = i);
  return { s, h, ix, rows: v };
}
function obj_(h, r) { const o = {}; h.forEach((k, i) => o[k] = r[i]); return o; }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function norm_(e) { return String(e || '').trim().toLowerCase(); }
function num_(v) { if (v === '' || v === null || v === undefined) return ''; const n = Number(String(v).replace(/,/g, '')); return isNaN(n) ? '' : n; }
function n0_(v) { const n = num_(v); return n === '' ? 0 : n; }
function flag_(v) { return v === true || /^(true|yes|y|1)$/i.test(String(v || '').trim()); }
function rid_(office, fleet, period) { return period + ' ' + office + (fleet ? ' (' + fleet + ')' : ''); }
function settings_() {
  const c = CacheService.getScriptCache(), hit = c.get('settings');
  if (hit) return JSON.parse(hit);
  const o = {}; sh_('Settings').getDataRange().getValues().slice(1).forEach(r => { if (r[0]) o[r[0]] = r[1]; });
  c.put('settings', JSON.stringify(o), 600);
  return o;
}
function rowsFor_(name, col, value) {          // exact matches in one column -> [{row, v}]
  const s = sh_(name), last = s.getLastRow();
  if (last < 2) return [];
  const hits = s.getRange(2, col, last - 1, 1).createTextFinder(String(value)).matchEntireCell(true).matchCase(true).findAll();
  if (!hits.length) return [];
  const nums = hits.map(h => h.getRow()).sort((a, b) => a - b), w = s.getLastColumn(), out = [];
  let i = 0;
  while (i < nums.length) {                      // read contiguous blocks in one call each
    let j = i; while (j + 1 < nums.length && nums[j + 1] === nums[j] + 1) j++;
    const vals = s.getRange(nums[i], 1, j - i + 1, w).getValues();
    vals.forEach((v, k) => out.push({ row: nums[i] + k, v }));
    i = j + 1;
  }
  return out;
}
function deleteFor_(name, value) {
  const s = sh_(name), rows = rowsFor_(name, 1, value).map(x => x.row).sort((a, b) => b - a);
  let i = 0;
  while (i < rows.length) { let j = i; while (j + 1 < rows.length && rows[j + 1] === rows[j] - 1) j++; s.deleteRows(rows[j], j - i + 1); i = j + 1; }
}
function append_(name, rows) {
  if (!rows.length) return;
  const s = sh_(name), last = s.getLastRow(), need = last + rows.length - s.getMaxRows();
  if (need > 0) s.insertRowsAfter(s.getMaxRows(), need);
  s.getRange(last + 1, 1, rows.length, rows[0].length).setValues(rows);
}
function ensureCols_() {   // columns the DO 134 forms need; added once, at the end of the tab
  const c = CacheService.getScriptCache(); if (c.get('cols-ok')) return;
  Object.keys(EXTRA_COLS).forEach(n => {
    const s = sh_(n), h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String);
    EXTRA_COLS[n].forEach(k => { if (h.indexOf(k) < 0) { if (s.getMaxColumns() <= h.length) s.insertColumnAfter(s.getMaxColumns()); s.getRange(1, h.length + 1).setValue(k); h.push(k); } });
  });
  const t = sh_('TypeMonth'), th = t.getRange(1, 1, 1, t.getLastColumn()).getValues()[0], i = th.indexOf('Units 10 y/o & Above');
  if (i >= 0) t.getRange(1, i + 1).setValue('Units 10 y/o & Below');   // DO 134: "No. of Units 10 y/o & below"
  c.put('cols-ok', '1', 21600);
}
function audit_(email, rid, action, details) { append_('AuditLog', [[now_(), email, rid, action, details || '']]); }

/* ------------------------------------------------------------------ PGD (offices and officials) */
function pgd_() {
  const c = CacheService.getScriptCache(), hit = c.get('pgd');
  if (hit) return JSON.parse(hit);
  const st = settings_();
  const v = SpreadsheetApp.openById(st['PGD Spreadsheet ID']).getSheetByName(st['PGD Offices Tab']).getDataRange().getDisplayValues();
  const hi = v.findIndex(r => r.indexOf('Office / Unit') >= 0), h = v[hi], ix = k => h.indexOf(k);
  const rows = v.slice(hi + 1).filter(r => r[ix('Office / Unit')]).map(r => ({
    cat: r[ix('Category')], office: r[ix('Office / Unit')], name: r[ix('Name')], pos: r[ix('Position')],
    email: norm_(r[ix('Email')]), region: r[ix('Region')], loc: r[ix('Location')], phone: r[ix('Phone')] }));
  c.put('pgd', JSON.stringify(rows), 21600);
  return rows;
}
function offices_() {
  const m = {};
  pgd_().forEach(p => {
    if (REPORTING.indexOf(p.cat) < 0 && p.office !== BOE) return;
    const o = m[p.office] || (m[p.office] = { office: p.office, cat: p.office === BOE ? 'Bureau' : p.cat, region: p.office === BOE ? 'CO' : p.region,
      loc: p.loc, tel: '', head: '', headPos: '', fleets: p.office === BOE ? ['CO', 'UPMO'] : [''] });
    if (!o.head && /District Engineer|Regional Director|^(OIC-)?Director/i.test(p.pos) && !/Assistant/i.test(p.pos)) { o.head = p.name; o.headPos = p.pos; if (p.phone) o.tel = p.phone; }
    if (!o.tel && p.phone) o.tel = p.phone;
    if (!o.loc && p.loc) o.loc = p.loc;
  });
  return m;
}

/* ------------------------------------------------------------------ sign-in */
function isAdmin_(email) {
  const list = String(settings_()['Admin Emails'] || '').split(/[,;\s]+/).map(norm_).filter(String);
  return email === norm_(Session.getEffectiveUser().getEmail()) || list.indexOf(email) >= 0;
}
function users_() {
  const t = table_('Users', true);
  return t.rows.filter(r => r[0]).map((r, i) => ({ row: i + 2, email: norm_(r[0]), office: r[1], role: r[2], active: r[3] === '' || flag_(r[3]), addedOn: r[4], addedBy: r[5] }));
}
function roleOf_(p) {
  if (p.office === BOE) return 'BOE';
  if (/Assistant/i.test(p.pos)) return 'Viewer';
  if (REPORTING.indexOf(p.cat) >= 0 && /District Engineer|Regional Director|Director/i.test(p.pos)) return 'Approver';
  return 'Viewer';
}
function memberships_(email) {
  const out = [];
  if (isAdmin_(email)) out.push({ office: BOE, role: 'Admin', name: 'eFleet administrator', pos: 'Sheet owner' });
  if (email === TRIAL_OFFICE_EMAIL) { if (trialOn_()) out.push({ office: trialOffice_(), role: 'Office', name: 'Trial office user', pos: 'Office account (testing)' }); return out; }
  pgd_().filter(p => p.email && p.email === email).forEach(p => out.push({ office: p.office, role: roleOf_(p), name: p.name, pos: p.pos }));
  users_().filter(u => u.email === email && u.active).forEach(u => {
    const reg = u.role === 'Office' ? regs_().find(r => r.email === email && r.office === u.office && r.status === 'Approved') : null;
    out.push({ office: u.office, role: u.role, name: reg ? reg.name : email, pos: reg ? reg.pos : u.role });
  });
  return out;
}
function mask_(e) { return String(e || '').replace(/^(.{2})[^@]*(@.*)$/, '$1•••$2'); }
function mail_(to, subject, html) {
  MailApp.sendEmail({ to, name: 'eFleet · DPWH Bureau of Equipment', subject,
    htmlBody: '<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.5">' + html + '<br><br>eFleet · DPWH Bureau of Equipment</div>' });
}
function mailCode_(email, what) {   // 6-digit code, 10 minutes, at most 5 codes per e-mail every 10 minutes
  const c = CacheService.getScriptCache(), k = 'otpn:' + email, n = +(c.get(k) || 0);
  if (n >= 5) throw new Error('Too many codes were sent to this e-mail. Please wait 10 minutes and try again.');
  c.put(k, String(n + 1), 600);
  const code = String(Math.floor(100000 + Math.random() * 900000));
  c.put('otp:' + email, JSON.stringify({ code, n: 0 }), 600);
  mail_(email, 'eFleet ' + (what || 'sign-in') + ' code: ' + code, 'Your eFleet ' + (what || 'sign-in') + ' code is<br><b style="font-size:30px;letter-spacing:4px;color:#E85A0C">' + code +
    '</b><br><br>It works for 10 minutes. If you did not ask for it, ignore this e-mail.');
  return mask_(email);
}
function checkCode_(email, code) {
  const c = CacheService.getScriptCache(), raw = c.get('otp:' + email);
  if (!raw) throw new Error('The code has expired. Ask for a new one.');
  const o = JSON.parse(raw);
  if (String(code).trim() !== o.code) {
    o.n++; if (o.n >= 5) c.remove('otp:' + email); else c.put('otp:' + email, JSON.stringify(o), 600);
    throw new Error('Wrong code. Please check the e-mail and try again.');
  }
  c.remove('otp:' + email);
}
function requestCode(email) {   // BOE and Secretariat: sign in by e-mail
  email = norm_(email);
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Please type a valid e-mail address.');
  if (!memberships_(email).length) throw new Error('This e-mail is not in the PGD or the eFleet Users list. Offices sign in by choosing their region and office.');
  return { to: mailCode_(email) };
}
function verifyCode(email, code) {
  email = norm_(email);
  checkCode_(email, code);
  return { token: newToken_(email) };
}
function newToken_(email) { const t = Utilities.getUuid(); CacheService.getScriptCache().put('tok:' + t, email, 21600); return t; }
/* trial phase: one shared administrator sign-in. Settings "Trial Login" = Off removes it;
   "Trial Username" / "Trial Password" in Settings replace the defaults (admin / admin). */
const TRIAL_OFFICE_USER = 'user', TRIAL_OFFICE_HASH = '04f8996da763b7a969b1028ee3007569eaf3a635486ddab211d512c85b9df8fb', TRIAL_OFFICE_EMAIL = 'trial.office@efleet.test';   // office account for testing (encodes and submits)
const TRIAL_USER = 'admin', TRIAL_HASH = '8c6976e5b5410415bde908bd4dee15dfb167a9c873fc4bb8a81f6f2ab448a918';
function trialOn_() { return !/^(off|no|false|0)$/i.test(String(settings_()['Trial Login'] === undefined ? 'On' : settings_()['Trial Login']).trim()); }
function sha_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
function trialSignIn(user, pass) {
  if (!trialOn_()) throw new Error('Trial sign-in is switched off.');
  const c = CacheService.getScriptCache(), n = +(c.get('trialfail') || 0);
  if (n >= 10) throw new Error('Too many wrong tries. Please wait 10 minutes and try again.');
  const st = settings_(), u = norm_(st['Trial Username'] || TRIAL_USER), h = st['Trial Password'] ? sha_(st['Trial Password']) : TRIAL_HASH;
  const u2 = norm_(st['Trial Office Username'] || TRIAL_OFFICE_USER), h2 = st['Trial Office Password'] ? sha_(st['Trial Office Password']) : TRIAL_OFFICE_HASH;
  const asAdmin = norm_(user) === u && sha_(pass || '') === h, asOffice = norm_(user) === u2 && sha_(pass || '') === h2;
  if (!asAdmin && !asOffice) { c.put('trialfail', String(n + 1), 600); throw new Error('Wrong username or password.'); }
  if (!('Trial Login' in st)) {   // show the switch in the Settings tab the first time
    const s = sh_('Settings'), w = Math.max(2, Math.min(3, s.getLastColumn()));
    append_('Settings', [['Trial Login', 'On', 'Trial phase admin sign-in. Change to Off before sending the link to offices.'].slice(0, w)]);
    c.remove('settings');
  }
  const t = newToken_(asAdmin ? norm_(Session.getEffectiveUser().getEmail()) : TRIAL_OFFICE_EMAIL);
  c.put('trial:' + t, '1', 21600);
  return { token: t };
}
function trialOffice_() {   // the office the "user" test account works for: Settings "Trial Office", else a District Office with recent unit lines
  const offs = offices_(), want = String(settings_()['Trial Office'] || '').trim();
  if (want && offs[want]) return want;
  const pr = PropertiesService.getScriptProperties(), kept = pr.getProperty('TRIAL_OFFICE');
  if (kept && offs[kept]) return kept;
  let best = null;
  try {
    const st = stats_();
    reportList_(() => true).forEach(r => { const o = offs[r['Office / Unit']], x = st[r['Report ID']];
      if (!o || o.cat !== 'District Engineering Office' || !x || !x[0]) return;
      if (!best || r['Period'] > best.p || (r['Period'] === best.p && x[0] > best.n)) best = { office: o.office, p: r['Period'], n: x[0] }; });
  } catch (e) {}
  const pick = best ? best.office : Object.keys(offs).find(k => offs[k].cat === 'District Engineering Office');
  if (pick) pr.setProperty('TRIAL_OFFICE', pick);
  return pick;
}
function signOut(token) { CacheService.getScriptCache().remove('tok:' + token); return true; }
function who_(token) {
  const email = token && CacheService.getScriptCache().get('tok:' + token);
  if (!email) throw new Error('SESSION');
  const m = memberships_(email);
  if (!m.length) throw new Error('SESSION');
  const roles = m.map(x => x.role);
  return { email, m, name: (m.find(x => x.role !== 'Admin' && x.name !== email) || m.find(x => x.name !== email) || {}).name || email,
    admin: roles.indexOf('Admin') >= 0, boe: roles.indexOf('Admin') >= 0 || roles.indexOf('BOE') >= 0,
    national: roles.some(r => ['Admin', 'BOE', 'Viewer'].indexOf(r) >= 0) };
}
function caps_(w, office, offs) {
  offs = offs || offices_();
  const o = offs[office] || { region: '', cat: '' };
  const has = r => w.admin || w.m.some(x => x.office === office && (x.role === r || (x.role === 'Office' && r === 'Preparer')));   // the office account encodes and submits
  const myRegions = w.m.filter(x => x.role === 'Validator' || x.role === 'Approver').map(x => (offs[x.office] || {}).region).filter(String);
  const validate = w.admin || (o.cat === 'District Engineering Office' && w.m.some(x => x.role === 'Validator' && (offs[x.office] || {}).region === o.region));
  const view = w.national || w.m.some(x => x.office === office) || myRegions.indexOf(o.region) >= 0;
  return { view, prepare: has('Preparer'), review: has('Reviewer'), approve: has('Approver'), validate, receive: w.boe,
    manage: w.boe || w.m.some(x => x.office === office && (x.role === 'Approver' || x.role === 'Office')) };
}
function signer_(w) { return w.name === w.email ? w.email : w.name + ' <' + w.email + '>'; }

/* ------------------------------------------------------------------ dates */
function workingDay_(period, n) {
  const st = settings_(), hol = String(st['Holidays'] || '').split(/[,;\s]+/).filter(String);
  const y = +period.slice(0, 4), m = +period.slice(5, 7);
  const d = new Date(y, m, 1); let c = 0;                  // month after the period
  while (true) {
    const wd = d.getDay(), key = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
    if (wd !== 0 && wd !== 6 && hol.indexOf(key) < 0 && ++c === n) return key;
    d.setDate(d.getDate() + 1);
  }
}
function dueDates_(period) {
  const st = settings_();
  return [{ what: 'District report to the RD, Attn: Chief, EMD', day: st['Deadline District (working day)'] || 5, ref: 'DO 134 s2016 Sec. II.5' },
          { what: 'EMD advance copy to BOE', day: st['Deadline EMD Advance Copy (working day)'] || 10, ref: 'Sec. II.8' },
          { what: 'Regional reports to BOE', day: st['Deadline RD (working day)'] || 15, ref: 'Sec. II.9' }]
    .map(x => Object.assign(x, { date: workingDay_(period, Number(x.day)) }));
}
function daysIn_(period) { return new Date(+period.slice(0, 4), +period.slice(5, 7), 0).getDate(); }

/* ------------------------------------------------------------------ bootstrap */
function getHome(token) {
  const w = who_(token), st = settings_(), offs = offices_();
  const period = String(st['Reporting Period'] || Utilities.formatDate(new Date(), TZ, 'yyyy-MM'));
  const codes = sh_('Codes').getDataRange().getValues().slice(1).map(r => ({ set: r[0], code: String(r[1]), meaning: r[2] }));
  const types = {}; sh_('EquipTypes').getDataRange().getValues().slice(1).forEach(r => { types[r[0]] = { name: r[1], uom: r[2], bench: r[3] }; });
  const list = Object.keys(offs).map(k => offs[k]).filter(o => caps_(w, o.office, offs).view)
    .map(o => ({ office: o.office, region: o.region, cat: o.cat, fleets: o.fleets }));
  return { me: { email: w.email, name: w.name, m: w.m, admin: w.admin, boe: w.boe, national: w.national }, period, due: dueDates_(period),
    offices: list, codes, types, app: st['App Name'] || 'eFleet', regPending: w.boe ? regs_().filter(r => r.status === 'Pending').length : 0,
    trial: !!CacheService.getScriptCache().get('trial:' + token) };
}

/* ------------------------------------------------------------------ office page */
function reportList_(filter) {
  const t = table_('Reports', true);
  return t.rows.map((r, i) => Object.assign(obj_(t.h, r), { _row: i + 2, Period: String(r[0]).slice(0, 7) })).filter(filter);
}
function getOffice(token, office, fleet) {
  const w = who_(token), offs = offices_(), cp = caps_(w, office, offs);
  if (!cp.view) throw new Error('You cannot open this office.');
  const o = offs[office] || { office, region: '', cat: '' };
  const reps = reportList_(r => r['Office / Unit'] === office && String(r['Fleet'] || '') === String(fleet || ''))
    .sort((a, b) => a['Period'] < b['Period'] ? 1 : -1);
  const officials = pgd_().filter(p => p.office === office).map(p => ({ name: p.name, pos: p.pos, email: p.email, phone: p.phone }));
  let last = null;
  const done = reps.find(r => r['Status'] !== 'Draft' && r['Status'] !== 'Returned');
  if (done) {
    const um = rowsFor_('UnitMonth', 1, done['Report ID']);
    const tot = { A: 0, B: 0, C: 0, D: 0 };
    um.forEach(x => { tot.A += n0_(x.v[2]); tot.B += n0_(x.v[3]); tot.C += n0_(x.v[4]); tot.D += n0_(x.v[5]); });
    last = { rid: done['Report ID'], period: done['Period'], status: done['Status'], units: um.length, days: tot };
  }
  const t = sh_('Equipment'), col = t.getRange(1, 1, 1, t.getLastColumn()).getValues()[0].indexOf('Office / Unit') + 1;
  const onRegister = t.getRange(2, col, t.getLastRow() - 1, 1).createTextFinder(office).matchEntireCell(true).findAll().length;
  return { office: o, caps: cp, officials, onRegister, last,
    reports: (() => { let st = {}; try { st = stats_(); } catch (e) {}
      return reps.slice(0, 48).map(r => ({ rid: r['Report ID'], period: r['Period'], status: r['Status'], prepared: r['Prepared At'], received: r['Received At'], src: r['Source Files'], s: st[r['Report ID']] || null })); })() };
}

/* ------------------------------------------------------------------ report editor */
function year_(v) { if (v instanceof Date) return v.getFullYear(); const m = String(v || '').match(/(19|20)\d{2}/); return m ? +m[0] : ''; }
function equipMap_(want) {   // DPCN -> unit details; also units on the office register
  const t = table_('Equipment'), I = t.ix, m = {}, reg = {};
  t.rows.forEach(r => {
    const d = String(r[I['DPCN']]);
    const u = () => ({ dpcn: d, type: String(r[I['Type Code']] || ''), desc: r[I['Description']] || '', make: r[I['Make and Model']] || '', plate: r[I['Plate No.']] || '',
      year: year_(r[I['Model Year']]) || year_(r[I['Date Acquired']]),
      cost: num_(r[I['Acquisition Cost']]), bhme: flag_(r[I['BHME']]), qre: flag_(r[I['QRE']]), status: r[I['Status']] || '', office: r[I['Office / Unit']] || '', endUser: r[I['End User']] || '',
      acqDate: r[I['Date Acquired']] instanceof Date ? Utilities.formatDate(r[I['Date Acquired']], TZ, 'yyyy-MM-dd') : String(r[I['Date Acquired']] || ''),
      seMe: String(r[I['SE/ME']] || ''), esn: String(r[I['Engine Serial No.']] || ''), usn: String(r[I['Unit Serial No.']] || ''), endUserPos: String(r[I['Position/Designation']] || '') });
    if (want.dpcn[d]) m[d] = u();
    if (want.office && r[I['Office / Unit']] === want.office) reg[d] = u();
  });
  return { m, reg };
}
function unitRows_(rid) {   // UnitMonth + UnitOps of one report, by DPCN
  const out = {};
  rowsFor_('UnitMonth', 1, rid).forEach(x => { const v = x.v; out[v[1]] = { A: v[2], B: v[3], C: v[4], D: v[5], F: v[6], H: v[7], K: v[8] }; });
  rowsFor_('UnitOps', 1, rid).forEach(x => {
    const v = x.v, u = out[v[1]] || (out[v[1]] = {});
    Object.assign(u, { Cn: v[2], Dn: v[3], eom: String(v[4] || ''), cond: String(v[5] || ''), reading: v[6], util: v[7], fuelL: v[8], fuelCost: v[9],
      cmQty: v[10], pmQty: v[11], cmCost: v[12], pmCost: v[13], pmStage: v[14], endUser: v[15], remarks: v[16],
      labOut: v[17] === undefined ? '' : v[17], workLoc: v[18] || '', euOffice: v[19] || '', fuelType: v[20] || '' });
  });
  rowsFor_('Disposal', 1, rid).forEach(x => {
    const v = x.v, u = out[v[1]] || (out[v[1]] = {});
    Object.assign(u, { disp: String(v[2] || ''), dispLoc: v[3] || '', appraised: v[6] === undefined ? '' : v[6] });
  });
  return out;
}
function getReport(token, office, fleet, period) {
  const w = who_(token), offs = offices_(), cp = caps_(w, office, offs);
  if (!cp.view) throw new Error('You cannot open this office.');
  fleet = fleet || '';
  const rid = rid_(office, fleet, period);
  const reps = reportList_(r => r['Office / Unit'] === office && String(r['Fleet'] || '') === fleet);
  const rep = reps.find(r => r['Report ID'] === rid) || null;
  const prev = reps.filter(r => r['Period'] < period && r['Status'] !== 'Draft').sort((a, b) => a['Period'] < b['Period'] ? 1 : -1)[0] || null;
  const cur = rep ? unitRows_(rid) : {}, old = prev ? unitRows_(prev['Report ID']) : {};
  const list = Object.keys(rep ? cur : old);
  const want = { dpcn: {}, office: fleet ? '' : office };
  list.forEach(d => want.dpcn[d] = 1);
  const E = equipMap_(want);
  const demand = {}, prevForm2 = {}, types = [];
  if (rep || prev) rowsFor_('TypeMonth', 1, rep ? rid : prev['Report ID']).forEach(x => {
    const v = x.v; if (String(v[1]) === '2') prevForm2[v[2]] = 1;
    if (rep) { demand[v[1] + '|' + v[2]] = { reg: v[12], quin: v[13], rie: v[14], lel: v[15] }; types.push(v.slice(1, 19)); }
  });
  const people = pgd_().filter(p => p.office === office).map(p => ({ name: p.name, pos: p.pos, email: p.email }));
  users_().filter(u => u.office === office).forEach(u => people.push({ name: '', pos: u.role, email: u.email }));
  const units = list.map(d => {
    const e = E.m[d] || { dpcn: d, type: d.split('-')[0], desc: '', make: '', plate: '', year: '', cost: '', bhme: false, qre: false };
    return Object.assign({}, e, { qre: e.qre || !!prevForm2[e.type], prev: old[d] || null, cur: cur[d] || null });
  });
  const extra = Object.keys(E.reg).filter(d => list.indexOf(d) < 0).map(d => E.reg[d]);
  const status = rep ? rep['Status'] : 'Not started';
  const editable = cp.prepare && (!rep || status === 'Draft' || status === 'Returned');
  const isDeo = (offs[office] || {}).cat === 'District Engineering Office';
  const acts = [];
  if (rep) {
    if (status === 'Prepared' && cp.review) acts.push('review');
    if ((status === 'Prepared' || status === 'Reviewed') && cp.approve) acts.push('approve');
    if (status === 'Approved' && isDeo && cp.validate) acts.push('validate');
    if (((status === 'Approved' && !isDeo) || status === 'Validated' || (w.admin && status === 'Approved')) && cp.receive) acts.push('receive');
    if (['Prepared', 'Reviewed', 'Approved', 'Validated'].indexOf(status) >= 0 && acts.length) acts.push('return');
  }
  return { rid, office: offs[office] || { office }, fleet, period, days: daysIn_(period), status, editable, actions: acts, caps: cp,
    report: rep ? { prepared: [rep['Prepared By'], rep['Prepared At']], reviewed: [rep['Reviewed By'], rep['Reviewed At']], approved: [rep['Approved By'], rep['Approved At']],
      validated: [rep['Validated By'], rep['Validated At']], received: [rep['Received By'], rep['Received At']], fuelPrice: rep['Fuel Price'], remarks: rep['Remarks'], src: rep['Source Files'] } : null,
    prevRid: prev ? prev['Report ID'] : '', prevPeriod: prev ? prev['Period'] : '', units, extra, demand, types, people, due: dueDates_(period) };
}
function addUnit(token, dpcn) {
  who_(token);
  const d = String(dpcn || '').trim().toUpperCase();
  const E = equipMap_({ dpcn: { [d]: 1 } });
  if (!E.m[d]) throw new Error('DPCN ' + d + ' is not in the Equipment register. Check the number or ask BOE to register it.');
  return E.m[d];
}
function saveReport(token, p, submit) {
  const w = who_(token), offs = offices_(), cp = caps_(w, p.office, offs);
  if (!cp.prepare) throw new Error('Only the preparer of this office can encode its report.');
  if (!/^\d{4}-\d{2}$/.test(p.period)) throw new Error('Bad period.');
  const fleet = p.fleet || '', rid = rid_(p.office, fleet, p.period), dim = daysIn_(p.period);
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const rt = table_('Reports', true), ri = rt.rows.findIndex(r => r[0] === rid);
    const st = ri >= 0 ? rt.rows[ri][rt.ix['Status']] : '';
    if (st && st !== 'Draft' && st !== 'Returned') throw new Error('This report is already ' + st + ' and can no longer be edited.');
    const E = equipMap_({ dpcn: p.units.reduce((a, u) => (a[u.dpcn] = 1, a), {}) }).m;
    ensureCols_();
    const um = [], ops = [], tm = {}, disp = [], errs = [];
    const yr = +p.period.slice(0, 4);
    p.units.forEach(u => {
      const B = n0_(u.B), Cn = n0_(u.Cn), Cj = n0_(u.Cj), Dn = n0_(u.Dn), Dj = n0_(u.Dj), A = dim - B - Cn - Cj - Dn - Dj;
      if (A < 0) errs.push(u.dpcn + ': days add up to more than ' + dim);
      const K = num_(u.K) === '' ? n0_(u.fuelCost) + n0_(u.cmCost) + n0_(u.pmCost) + n0_(u.H) + n0_(u.labOut) : num_(u.K);
      um.push([rid, u.dpcn, A, B, Cn + Cj, Dn + Dj, num_(u.F), num_(u.H), K]);
      ops.push([rid, u.dpcn, Cn, Dn, u.eom || '', u.cond || '', num_(u.reading), num_(u.util), num_(u.fuelL), num_(u.fuelCost), num_(u.cmQty), num_(u.pmQty),
        num_(u.cmCost), num_(u.pmCost), u.pmStage || '', u.endUser || '', u.remarks || '', num_(u.labOut), u.workLoc || '', u.euOffice || '', u.fuelType || '']);
      if (u.disp) disp.push([rid, u.dpcn, u.disp, u.workLoc || '', u.euOffice || '', u.remarks || '', num_(u.appraised)]);
      const e = E[u.dpcn] || { type: u.dpcn.split('-')[0], year: '', bhme: false };
      if (!u.qre && !e.bhme && BHME_TYPES.indexOf(e.type) < 0) return;   // EDAUR Forms 1 and 2 cover BHME and QRE only
      const form = u.qre ? 2 : 1, key = form + '|' + e.type;
      const t = tm[key] || (tm[key] = { form, type: e.type, A: 0, B: 0, C: 0, D: 0, f: { A: 0, B: 0, C: 0, D: 0, E: 0 }, util: 0, u10: 0, u20: 0 });
      t.A += A; t.B += B; t.C += Cn + Cj; t.D += Dn + Dj; t.util += n0_(u.util);
      const fs = u.disp ? 'E' : String(u.eom || '').charAt(0).toUpperCase(); if (t.f[fs] !== undefined) t.f[fs]++;
      if (e.year && !u.disp) { if (yr - e.year <= 10) t.u10++; if (yr - e.year >= 20) t.u20++; }
    });
    if (submit && errs.length) throw new Error(errs.slice(0, 5).join('\n'));
    const tmRows = Object.keys(tm).sort().map(k => {
      const t = tm[k], d = (p.demand || {})[k] || {};
      return [rid, t.form, t.type, t.A, t.B, t.C, t.D, t.f.A, t.f.B, t.f.C, t.f.D, t.f.E, num_(d.reg), num_(d.quin), num_(d.rie), num_(d.lel), t.util, t.u10, t.u20];
    });
    ['UnitMonth', 'UnitOps', 'TypeMonth', 'Disposal'].forEach(n => deleteFor_(n, rid));
    append_('UnitMonth', um); append_('UnitOps', ops); append_('TypeMonth', tmRows); append_('Disposal', disp);
    try { statUpsert_(rid, um); } catch (e) {}
    const status = submit ? 'Prepared' : 'Draft', ix = rt.ix;
    const row = ri >= 0 ? rt.rows[ri].slice() : rt.h.map(() => '');
    row[ix['Report ID']] = rid; row[ix['Office / Unit']] = p.office; row[ix['Fleet']] = fleet; row[ix['Period']] = p.period;
    row[ix['Status']] = status; row[ix['Source Files']] = 'eFleet portal'; row[ix['Fuel Price']] = num_(p.fuelPrice);
    row[ix['Remarks']] = p.remarks || row[ix['Remarks']] || '';
    if (submit) { row[ix['Prepared By']] = signer_(w); row[ix['Prepared At']] = now_(); }
    if (ri >= 0) rt.s.getRange(ri + 2, 1, 1, row.length).setValues([row]); else append_('Reports', [row]);
    audit_(w.email, rid, submit ? 'PREPARED' : 'SAVED DRAFT', p.units.length + ' units, ' + tmRows.length + ' type lines' + (errs.length ? '; ' + errs.length + ' day warnings' : ''));
    return { rid, status, warnings: errs };
  } finally { lock.releaseLock(); }
}
function act(token, rid, action, remarks) {
  const w = who_(token), offs = offices_();
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const rt = table_('Reports', true), ri = rt.rows.findIndex(r => r[0] === rid);
    if (ri < 0) throw new Error('Report not found.');
    const ix = rt.ix, row = rt.rows[ri].slice(), office = row[ix['Office / Unit']], st = row[ix['Status']];
    const cp = caps_(w, office, offs), isDeo = (offs[office] || {}).cat === 'District Engineering Office';
    const rule = {
      review: [['Prepared'], cp.review, 'Reviewed'], approve: [['Prepared', 'Reviewed'], cp.approve, 'Approved'],
      validate: [['Approved'], cp.validate && isDeo, 'Validated'], receive: [isDeo && !w.admin ? ['Validated'] : ['Approved', 'Validated'], cp.receive, 'Received'],
      return: [['Prepared', 'Reviewed', 'Approved', 'Validated'], cp.review || cp.approve || cp.validate || cp.receive, 'Returned'] }[action];
    if (!rule) throw new Error('Unknown action.');
    if (rule[0].indexOf(st) < 0) throw new Error('This report is ' + st + '; it cannot be ' + rule[2].toLowerCase() + ' now.');
    if (!rule[1]) throw new Error('You do not have the role for this step.');
    if (action === 'return' && !String(remarks || '').trim()) throw new Error('Please say what needs to be corrected.');
    const put = (k, v) => rt.s.getRange(ri + 2, ix[k] + 1).setValue(v);
    put('Status', rule[2]);
    const col = { review: 'Reviewed', approve: 'Approved', validate: 'Validated', receive: 'Received' }[action];
    if (col) { put(col + ' By', signer_(w)); put(col + ' At', now_()); }
    if (String(remarks || '').trim()) put('Remarks', (row[ix['Remarks']] ? row[ix['Remarks']] + '\n' : '') + '[' + now_() + ' · ' + rule[2] + ' · ' + w.name + '] ' + String(remarks).trim());
    audit_(w.email, rid, rule[2].toUpperCase(), remarks || '');
    return { rid, status: rule[2] };
  } finally { lock.releaseLock(); }
}

/* ------------------------------------------------------------------ inbox and national board */
function getInbox(token) {
  const w = who_(token), offs = offices_(), out = [];
  reportList_(r => r['Status'] !== 'Migrated' && r['Status'] !== 'Received').forEach(r => {
    const office = r['Office / Unit'], cp = caps_(w, office, offs), st = r['Status'], isDeo = (offs[office] || {}).cat === 'District Engineering Office';
    let why = '';
    if ((st === 'Draft' || st === 'Returned') && cp.prepare) why = st === 'Returned' ? 'Returned to you for correction' : 'Draft to finish';
    else if (st === 'Prepared' && (cp.review || cp.approve)) why = cp.review ? 'Waiting for your review' : 'Waiting for your approval';
    else if (st === 'Reviewed' && cp.approve) why = 'Waiting for your approval';
    else if (st === 'Approved' && isDeo && cp.validate) why = 'Waiting for EMD validation';
    else if (((st === 'Approved' && !isDeo) || st === 'Validated') && cp.receive) why = 'Ready for BOE to receive';
    if (why) out.push({ rid: r['Report ID'], office, fleet: r['Fleet'] || '', period: r['Period'], status: st, why, region: (offs[office] || {}).region || '' });
  });
  return out.sort((a, b) => a.period < b.period ? 1 : -1);
}
function getBoard(token, period) {
  const w = who_(token), offs = offices_();
  const reps = {}, lastP = {};
  reportList_(() => true).forEach(r => {
    const k = r['Office / Unit'] + '|' + (r['Fleet'] || '');
    if (r['Period'] === period) reps[k] = r['Status'];
    if (r['Status'] !== 'Draft' && (!lastP[k] || r['Period'] > lastP[k])) lastP[k] = r['Period'];
  });
  const t = sh_('Equipment'), col = t.getRange(1, 1, 1, t.getLastColumn()).getValues()[0].indexOf('Office / Unit') + 1, cnt = {};
  t.getRange(2, col, t.getLastRow() - 1, 1).getValues().forEach(r => { cnt[r[0]] = (cnt[r[0]] || 0) + 1; });
  const rows = [];
  Object.keys(offs).forEach(k => {
    const o = offs[k];
    if (!caps_(w, o.office, offs).view) return;
    o.fleets.forEach(f => rows.push({ office: o.office, fleet: f, region: o.region, cat: o.cat, head: o.head,
      status: reps[o.office + '|' + f] || 'Not started', last: lastP[o.office + '|' + f] || '', units: f ? '' : (cnt[o.office] || 0) }));
  });
  return { period, due: dueDates_(period), rows };
}


/* ------------------------------------------------------------------ dashboards and recommended actions
   ReportStats: one line per monthly report, totalled from UnitMonth. buildStats() fills it in one go (about 30 s);
   every saved report updates its own line, so charts follow new submissions. */
const STAT_HEAD = ['Report ID', 'Units', 'Days A', 'Days B', 'Days C', 'Days D', 'Idle Units', 'Down Units', 'Lines To Fix', 'Updated At'];
const OK_DAYS = '(C <= 31 or C is null) and (D <= 31 or D is null) and (E <= 31 or E is null) and (F <= 31 or F is null)';   // a month has at most 31 days
const DOWN_DAYS = 15;   // waiting for repair 15 days or more = down for that month
function statRow_(rid, lines) {   // lines: [Report ID, DPCN, A, B, C, D, ...] as in UnitMonth
  const r = [rid, 0, 0, 0, 0, 0, 0, 0, 0, now_()];
  lines.forEach(v => {
    const A = n0_(v[2]), B = n0_(v[3]), C = n0_(v[4]), D = n0_(v[5]);
    if (Math.max(A, B, C, D) > 31) { r[8]++; return; }   // impossible day count: left out of the totals, counted as a line to fix
    r[1]++; r[2] += A; r[3] += B; r[4] += C; r[5] += D;
    if (!B && D < DOWN_DAYS && A > 0) r[6]++;
    if (D >= DOWN_DAYS) r[7]++;
  });
  return r;
}
function buildStats() {
  const q = (cols, where) => gviz_('UnitMonth', 'select A, ' + cols + (where ? ' where ' + where : '') + ' group by A');
  const all = q('count(B), sum(C), sum(D), sum(E), sum(F)', OK_DAYS), idle = {}, down = {}, bad = {};
  q('count(B)', OK_DAYS + ' and (D = 0 or D is null) and (F < ' + DOWN_DAYS + ' or F is null) and C > 0').forEach(r => { idle[r[0]] = r[1]; });
  q('count(B)', OK_DAYS + ' and F >= ' + DOWN_DAYS).forEach(r => { down[r[0]] = r[1]; });
  q('count(B)', 'C > 31 or D > 31 or E > 31 or F > 31').forEach(r => { bad[r[0]] = r[1]; });
  const at = now_(), seen = {}, rows = all.filter(r => r[0]).map(r => { seen[r[0]] = 1; return [String(r[0]), r[1] || 0, r[2] || 0, r[3] || 0, r[4] || 0, r[5] || 0, idle[r[0]] || 0, down[r[0]] || 0, bad[r[0]] || 0, at]; });
  Object.keys(bad).forEach(k => { if (k && !seen[k]) rows.push([k, 0, 0, 0, 0, 0, 0, 0, bad[k], at]); });
  const s = db_().getSheetByName('ReportStats') || db_().insertSheet('ReportStats');
  s.clear();   // formats too: an older layout had a date column where the counts now go
  if (s.getMaxRows() < rows.length + 1) s.insertRowsAfter(s.getMaxRows(), rows.length + 1 - s.getMaxRows());
  s.getRange(1, 1, 1, STAT_HEAD.length).setValues([STAT_HEAD]).setFontWeight('bold'); s.setFrozenRows(1);
  s.getRange(2, 2, rows.length, 8).setNumberFormat('#,##0'); s.getRange(2, 10, rows.length, 1).setNumberFormat('@');   // counts stay counts, the time stays text
  for (let i = 0; i < rows.length; i += 5000) s.getRange(i + 2, 1, Math.min(5000, rows.length - i), STAT_HEAD.length).setValues(rows.slice(i, i + 5000));
  statsReset_();
  Logger.log(rows.length + ' monthly reports totalled into ReportStats');
  return rows.length;
}
function stats_() {   // Report ID -> [units, A, B, C, D, idle units, down units, lines to fix]
  const c = CacheService.getScriptCache(), n = +(c.get('stats:n') || 0);
  if (n) {
    const keys = Array.from({ length: n }, (_, i) => 'stats:' + i), got = c.getAll(keys);
    if (keys.every(k => got[k] != null)) return JSON.parse(keys.map(k => got[k]).join(''));
  }
  let s = db_().getSheetByName('ReportStats');
  if (!s || s.getLastRow() < 2) { buildStats(); s = db_().getSheetByName('ReportStats'); }
  const m = {};
  if (s.getRange(1, 9).getValue() !== 'Lines To Fix') { buildStats(); s = db_().getSheetByName('ReportStats'); }   // older layout
  s.getRange(2, 1, s.getLastRow() - 1, 9).getValues().forEach(r => { if (r[0]) m[r[0]] = r.slice(1, 9).map(x => x instanceof Date ? Math.round((x.getTime() - new Date(1899, 11, 30).getTime()) / 864e5) : Number(x) || 0); });
  const js = JSON.stringify(m), parts = {}; let k = 0;
  for (let i = 0; i < js.length; i += 90000) parts['stats:' + k++] = js.slice(i, i + 90000);
  parts['stats:n'] = String(k);
  try { c.putAll(parts, 1800); } catch (e) {}
  return m;
}
function statsReset_() { const c = CacheService.getScriptCache(); c.remove('stats:n'); c.put('dashv', String(Date.now()), 21600); }
function statUpsert_(rid, lines) {
  const s = db_().getSheetByName('ReportStats'); if (!s) return;
  const r = statRow_(rid, lines), hit = rowsFor_('ReportStats', 1, rid)[0];
  if (hit) s.getRange(hit.row, 1, 1, r.length).setValues([r]); else append_('ReportStats', [r]);
  statsReset_();
}
const MONTHS_ = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
function pName_(p) { p = String(p || ''); return /^\d{4}-\d{2}/.test(p) ? MONTHS_[+p.slice(5, 7) - 1] + ' ' + p.slice(0, 4) : p; }
function dName_(d) { d = String(d || ''); return /^\d{4}-\d{2}-\d{2}/.test(d) ? MONTHS_[+d.slice(5, 7) - 1].slice(0, 3) + ' ' + (+d.slice(8, 10)) + ', ' + d.slice(0, 4) : d; }
function pct_(a, b) { return b ? Math.round(a / b * 1000) / 10 : 0; }
function sum_(o, s) { o.units += s[0]; o.A += s[1]; o.B += s[2]; o.C += s[3]; o.D += s[4]; o.idle += s[5]; o.down += s[6]; o.n++; return o; }
function blank_(extra) { return Object.assign({ units: 0, A: 0, B: 0, C: 0, D: 0, idle: 0, down: 0, n: 0 }, extra || {}); }
function rates_(o) { const t = o.A + o.B + o.C + o.D; o.days = t; o.util = pct_(o.B, t); o.avail = pct_(o.A + o.B, t); return o; }
function md5_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(s)).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }

function getDashboard(token, scope) {
  const w = who_(token), offs = offices_();
  scope = scope || {}; const kind = scope.kind || 'office';
  if (kind === 'office' && !caps_(w, scope.office, offs).view) throw new Error('You cannot open this office.');
  const myRegions = w.m.filter(x => ['Approver', 'Validator'].indexOf(x.role) >= 0).map(x => (offs[x.office] || {}).region);
  if (kind === 'region' && !w.national && myRegions.indexOf(scope.region) < 0) throw new Error('You cannot open this region.');
  if (kind === 'nation' && !w.national) throw new Error('Only the Bureau of Equipment and national users can see every office.');
  const c = CacheService.getScriptCache(), key = 'dash:' + md5_([c.get('dashv') || '0', kind, scope.region || '', scope.office || '', scope.fleet || ''].join('|'));
  const hit = c.get(key); if (hit) return JSON.parse(hit);

  const st = stats_(), reps = reportList_(() => true);
  const inScope = r => kind === 'office' ? r['Office / Unit'] === scope.office && String(r['Fleet'] || '') === String(scope.fleet || '')
    : kind === 'region' ? (offs[r['Office / Unit']] || {}).region === scope.region : true;
  const list = [], byP = {}, fix = [];
  reps.forEach(r => {
    if (!inScope(r)) return;
    const s = st[r['Report ID']]; if (!s) return;
    if (s[7]) fix.push({ rid: r['Report ID'], office: r['Office / Unit'], fleet: String(r['Fleet'] || ''), region: (offs[r['Office / Unit']] || {}).region || '', period: r['Period'], bad: s[7] });
    if (!s[0]) return;
    const o = offs[r['Office / Unit']] || {};
    list.push({ rid: r['Report ID'], office: r['Office / Unit'], fleet: String(r['Fleet'] || ''), region: o.region || '', period: r['Period'], s });
    sum_(byP[r['Period']] || (byP[r['Period']] = blank_({ p: r['Period'] })), s);
  });
  const periods = Object.keys(byP).sort();
  if (!periods.length) { const empty = { kind, scope, none: true }; return empty; }
  let lp = periods[periods.length - 1];
  if (kind !== 'office') {   // latest month most offices have filed (a month still coming in would look like a drop)
    const recent = periods.slice(-12), top = Math.max.apply(null, recent.map(p => byP[p].n));
    lp = recent.filter(p => byP[p].n >= top * 0.6).pop() || lp;
  }
  const li = periods.indexOf(lp), L = rates_(byP[lp]), P = li > 0 ? rates_(byP[periods[li - 1]]) : null;
  const trend = periods.slice(Math.max(0, li - 23), li + 1).map(p => rates_(byP[p]));
  const kpi = { period: lp, units: L.units, reports: L.n, util: L.util, avail: L.avail, down: L.down, idle: L.idle, days: { A: L.A, B: L.B, C: L.C, D: L.D },
    prev: P ? { period: P.p, util: P.util, avail: P.avail, down: P.down, idle: P.idle, units: P.units } : null };

  // who is expected to report, and who did for the latest month
  const units = [];
  Object.keys(offs).forEach(k => { const o = offs[k]; o.fleets.forEach(f => units.push({ office: o.office, fleet: f, region: o.region, cat: o.cat })); });
  const exp = units.filter(u => kind === 'nation' || (kind === 'region' && u.region === scope.region) || (kind === 'office' && u.office === scope.office && u.fleet === String(scope.fleet || '')));
  const latest = list.filter(x => x.period === lp), filed = {};
  latest.forEach(x => { filed[x.office + '|' + x.fleet] = x; });
  const missing = exp.filter(u => !filed[u.office + '|' + u.fleet]).map(u => ({ office: u.office, fleet: u.fleet, region: u.region }));

  // breakdown: by region (nation) or by office (region)
  let breakdown = [];
  if (kind === 'nation') {
    const g = {};
    latest.forEach(x => sum_(g[x.region || '?'] || (g[x.region || '?'] = blank_({ key: x.region || '?' })), x.s));
    breakdown = Object.keys(g).map(k => { const o = rates_(g[k]); o.expected = exp.filter(u => u.region === k).length; return o; });
  } else if (kind === 'region') {
    breakdown = latest.map(x => { const o = rates_(sum_(blank_({ key: x.office + (x.fleet ? ' (' + x.fleet + ')' : ''), office: x.office, fleet: x.fleet }), x.s)); return o; });
  }
  breakdown.sort((a, b) => b.util - a.util);

  const actions = kind === 'office' ? officeActions_(w, scope, list, offs) : areaActions_(kind, scope, latest, missing, lp, P ? list.filter(x => x.period === P.p) : []);
  if (fix.length) {   // lines with impossible day counts (more than 31): left out of every figure until corrected
    const n = fix.reduce((t, x) => t + x.bad, 0); fix.sort((a, b) => b.bad - a.bad || (a.period < b.period ? 1 : -1));
    const a = { key: 'fix', tone: 'info', icon: 'database-exclamation', count: n, unit: 'line', title: 'Report lines to correct',
      why: n + ' unit line' + (n > 1 ? 's' : '') + ' in ' + fix.length + ' report' + (fix.length > 1 ? 's have' : ' has') + ' a day count above 31. They are left out of these figures.',
      todo: 'Check those reports against the source files and correct the days.',
      offices: fix.slice(0, 15).map(x => ({ office: x.office, fleet: x.fleet, region: x.region, name: pName_(x.period) + ' · ' + x.office + (x.fleet ? ' (' + x.fleet + ')' : ''), units: null, bad: x.bad })) };
    const ok = actions.findIndex(x => x.key === 'ok'); if (ok >= 0) actions.splice(ok, 1);
    actions.push(a);
  }
  const out = { kind, scope, kpi, trend, breakdown, missing: missing.slice(0, 60), missingCount: missing.length, expected: exp.length, actions, asOf: now_(), downDays: DOWN_DAYS };
  try { c.put(key, JSON.stringify(out), 600); } catch (e) {}
  return out;
}

function officeActions_(w, scope, list, offs) {   // unit by unit, from the last three monthly reports of one office
  const acts = [], mine = list.slice().sort((a, b) => a.period < b.period ? 1 : -1).slice(0, 3), rids = mine.map(x => x.rid);
  // the report for the current reporting period
  const st = settings_(), cur = String(st['Reporting Period'] || Utilities.formatDate(new Date(), TZ, 'yyyy-MM'));
  const r = reportList_(x => x['Office / Unit'] === scope.office && String(x['Fleet'] || '') === String(scope.fleet || '') && x['Period'] === cur)[0];
  const status = r ? r['Status'] : 'Not started';
  if (['Not started', 'Draft', 'Returned'].indexOf(status) >= 0) {
    const due = dueDates_(cur), today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), d = due[0];
    acts.push({ key: 'report', tone: d.date < today ? 'bad' : 'warn', icon: 'clipboard-text', count: 1, unit: 'report',
      title: (status === 'Returned' ? 'Fix and resubmit' : status === 'Draft' ? 'Finish and submit' : 'Start') + ' the ' + pName_(cur) + ' report',
      why: status === 'Returned' ? 'It was returned with remarks.' : (d.date < today ? 'The district deadline (' + dName_(d.date) + ') has passed.' : 'District reports are due ' + dName_(d.date) + '.'),
      todo: 'Encode the days of each unit and submit it for review.', go: { view: 'report', period: cur } });
  }
  if (!rids.length) return acts;
  let lines = [];
  try { lines = gviz_('UnitMonth', 'select A, B, C, D, E, F where ' + rids.map(x => "A = '" + String(x).replace(/'/g, "\\'") + "'").join(' or ')); }
  catch (e) { rids.forEach(x => rowsFor_('UnitMonth', 1, x).forEach(h => lines.push(h.v.slice(0, 6)))); }
  const by = {};
  lines.forEach(v => { if (Math.max(n0_(v[2]), n0_(v[3]), n0_(v[4]), n0_(v[5])) > 31) return; const d = String(v[1]); (by[d] = by[d] || {})[v[0]] = { A: n0_(v[2]), B: n0_(v[3]), C: n0_(v[4]), D: n0_(v[5]) }; });
  const per = mine.map(x => x.period), year = +Utilities.formatDate(new Date(), TZ, 'yyyy');
  const idle = [], down = [], low = [];
  Object.keys(by).forEach(d => {
    const m = rids.map(x => by[d][x]);
    if (rids.length >= 3 && m.every(x => x && !x.B && x.D < DOWN_DAYS && x.A > 0)) idle.push(d);
    else if (rids.length >= 2 && m[0] && m[1] && m[0].D >= DOWN_DAYS && m[1].D >= DOWN_DAYS) down.push(d);
    else if (rids.length >= 3 && m.every(x => x)) { const b = m.reduce((t, x) => t + x.B, 0); if (b > 0 && b <= 15) low.push(d); }
  });
  const want = {}; idle.concat(down, low).forEach(d => want[d] = 1);
  const eq = Object.keys(want).length ? equipMap_({ dpcn: want }).m : {};
  const row = d => { const u = eq[d] || {}; return { dpcn: d, desc: u.desc || '', make: u.make || '', plate: u.plate || '', year: u.year || '', age: u.year ? year - u.year : '',
    m: rids.map((x, i) => ({ p: per[i], B: (by[d][x] || {}).B || 0, D: (by[d][x] || {}).D || 0 })) }; };
  const old = down.filter(d => (eq[d] || {}).year && year - eq[d].year >= 15);
  if (down.length) acts.push({ key: 'down', tone: 'bad', icon: 'tool', count: down.length, unit: 'unit',
    title: 'Waiting for repair for 2 months or more', why: down.length + ' unit' + (down.length > 1 ? 's were' : ' was') + ' down ' + DOWN_DAYS + '+ days in each of the last 2 reports' + (old.length ? '; ' + old.length + ' of them are 15 years or older' : '') + '.',
    todo: 'Follow up the job orders and parts. Have units that cost too much to fix inspected for disposal.', units: down.map(row).sort((a, b) => (b.age || 0) - (a.age || 0)) });
  if (idle.length) acts.push({ key: 'idle', tone: 'warn', icon: 'player-pause', count: idle.length, unit: 'unit',
    title: 'Idle for the last 3 months', why: idle.length + ' working unit' + (idle.length > 1 ? 's were' : ' was') + ' not used at all in ' + per.slice().reverse().map(pName_).join(', ') + '.',
    todo: 'Assign them to projects, or offer them to offices that need equipment.', units: idle.map(row) });
  if (low.length) acts.push({ key: 'low', tone: 'info', icon: 'gauge', count: low.length, unit: 'unit',
    title: 'Rarely used', why: low.length + ' unit' + (low.length > 1 ? 's were' : ' was') + ' used 15 days or less in the last 3 months combined.',
    todo: 'Check if they are assigned where the work is.', units: low.map(row) });
  if (acts.length === (acts[0] && acts[0].key === 'report' ? 1 : 0)) acts.push({ key: 'ok', tone: 'good', icon: 'circle-check', count: 0, unit: '',
    title: 'No unit needs attention', why: 'No unit was idle for 3 months or down for 2 months in a row.', todo: 'Keep filing the monthly report on time.' });
  return acts;
}

function areaActions_(kind, scope, latest, missing, lp, prev) {   // office by office, for a region or the whole country
  const acts = [], name = x => x.office + (x.fleet ? ' (' + x.fleet + ')' : '');
  const pv = {}; prev.forEach(x => { pv[x.office + '|' + x.fleet] = x.s; });
  const row = x => { const t = x.s[1] + x.s[2] + x.s[3] + x.s[4]; return { office: x.office, fleet: x.fleet, region: x.region, name: name(x), units: x.s[0], util: pct_(x.s[2], t), down: x.s[6], idle: x.s[5] }; };
  if (missing.length) acts.push({ key: 'missing', tone: 'bad', icon: 'file-alert', count: missing.length, unit: 'office',
    title: 'No report for ' + pName_(lp), why: missing.length + ' office' + (missing.length > 1 ? 's have' : ' has') + ' no unit lines on file for ' + pName_(lp) + '.',
    todo: 'Follow up through the Regional EMD; the board shows who has filed.', offices: missing.slice(0, 40).map(m => ({ office: m.office, fleet: m.fleet, region: m.region, name: m.office + (m.fleet ? ' (' + m.fleet + ')' : '') })) });
  const down = latest.filter(x => x.s[6] >= 3).sort((a, b) => b.s[6] - a.s[6]);
  if (down.length) acts.push({ key: 'down', tone: 'bad', icon: 'tool', count: down.reduce((t, x) => t + x.s[6], 0), unit: 'unit',
    title: 'Units waiting for repair', why: down.length + ' office' + (down.length > 1 ? 's have' : ' has') + ' 3 or more units down ' + DOWN_DAYS + '+ days in ' + pName_(lp) + '.',
    todo: 'Ask these offices for repair plans; fund parts or inspect units for disposal.', offices: down.slice(0, 15).map(row) });
  const idle = latest.filter(x => x.s[5] >= 3).sort((a, b) => b.s[5] - a.s[5]);
  if (idle.length) acts.push({ key: 'idle', tone: 'warn', icon: 'player-pause', count: idle.reduce((t, x) => t + x.s[5], 0), unit: 'unit',
    title: 'Working units left idle', why: 'Serviceable units with zero days of use in ' + pName_(lp) + ', in ' + idle.length + ' office' + (idle.length > 1 ? 's' : '') + '.',
    todo: 'Lend them to offices short of equipment or assign them to projects.', offices: idle.slice(0, 15).map(row) });
  const low = latest.filter(x => x.s[0] >= 5).map(row).filter(r => r.util < 30).sort((a, b) => a.util - b.util);
  if (low.length) acts.push({ key: 'low', tone: 'info', icon: 'gauge', count: low.length, unit: 'office',
    title: 'Low use (under 30%)', why: low.length + ' office' + (low.length > 1 ? 's' : '') + ' with 5 or more units used them under 30% of the days in ' + pName_(lp) + '.',
    todo: 'Review where the units are deployed and the work program.', offices: low.slice(0, 15) });
  const drop = latest.map(x => { const p = pv[x.office + '|' + x.fleet]; if (!p || x.s[0] < 5) return null; const a = row(x), pt = p[1] + p[2] + p[3] + p[4], before = pct_(p[2], pt); return before - a.util >= 20 ? Object.assign(a, { before }) : null; })
    .filter(Boolean).sort((a, b) => (b.before - b.util) - (a.before - a.util));
  if (drop.length) acts.push({ key: 'drop', tone: 'info', icon: 'trending-down', count: drop.length, unit: 'office',
    title: 'Use dropped sharply', why: drop.length + ' office' + (drop.length > 1 ? 's' : '') + ' used their units at least 20 points less than the month before.',
    todo: 'Check if units broke down or projects stopped.', offices: drop.slice(0, 15) });
  if (!acts.length) acts.push({ key: 'ok', tone: 'good', icon: 'circle-check', count: 0, unit: '', title: 'Nothing needs attention', why: 'Every office filed and no office has 3+ units down or idle.', todo: 'Keep monitoring each month.' });
  return acts;
}


/* ------------------------------------------------------------------ fleet: every unit on the register, nationwide or by office */
function fleetSum_() {   // counts by office, type and status from the Equipment tab (cached 1 h)
  const c = CacheService.getScriptCache(), hit = c.get('fleetsum'); if (hit) return JSON.parse(hit);
  const s = sh_('Equipment'), h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String), n = s.getLastRow() - 1;
  const col = k => { const i = h.indexOf(k); return i < 0 ? null : s.getRange(2, i + 1, n, 1).getValues(); };
  const off = col('Office / Unit') || [], typ = col('Type Code') || [], sta = col('Status') || [];
  const byOffice = {}, byType = {}, byStatus = {};
  for (let i = 0; i < n; i++) {
    const o = String(off[i] ? off[i][0] : '') || '(no office)', t = String(typ[i] ? typ[i][0] : '').trim().toUpperCase() || '(no type)', z = String(sta[i] ? sta[i][0] : '').trim() || 'On the register';
    byOffice[o] = (byOffice[o] || 0) + 1; byType[t] = (byType[t] || 0) + 1; byStatus[z] = (byStatus[z] || 0) + 1;
  }
  const out = { total: n, byOffice, byType, byStatus };
  try { c.put('fleetsum', JSON.stringify(out), 3600); } catch (e) {}
  return out;
}
function getFleet(token, q) {
  const w = who_(token), offs = offices_(); q = q || {};
  if (q.office) {   // one office: every unit on its register, with its days in the office's latest monthly report
    if (!caps_(w, q.office, offs).view) throw new Error('You cannot open this office.');
    const t = table_('Equipment'), I = t.ix, units = [];
    t.rows.forEach(r => { if (r[I['Office / Unit']] !== q.office) return;
      units.push({ dpcn: String(r[I['DPCN']]), type: String(r[I['Type Code']] || ''), desc: r[I['Description']] || '', make: r[I['Make and Model']] || '', plate: r[I['Plate No.']] || '',
        year: year_(r[I['Model Year']]) || year_(r[I['Date Acquired']]) || '', status: r[I['Status']] || '', endUser: r[I['End User']] || '', bhme: flag_(r[I['BHME']]), qre: flag_(r[I['QRE']]) }); });
    const reps = reportList_(r => r['Office / Unit'] === q.office).sort((a, b) => a['Period'] < b['Period'] ? 1 : -1), st = (() => { try { return stats_(); } catch (e) { return {}; } })();
    const last = reps.find(r => (st[r['Report ID']] || [0])[0]), days = {};
    if (last) {
      let lines = [];
      try { lines = gviz_('UnitMonth', "select B, C, D, E, F where A = '" + String(last['Report ID']).replace(/'/g, "\\'") + "'"); }
      catch (e) { lines = rowsFor_('UnitMonth', 1, last['Report ID']).map(x => x.v.slice(1, 6)); }
      lines.forEach(v => { const A = n0_(v[1]), B = n0_(v[2]), C = n0_(v[3]), D = n0_(v[4]); if (Math.max(A, B, C, D) <= 31) days[String(v[0])] = { A, B, C, D }; });
    }
    units.forEach(u => { u.last = days[u.dpcn] || null; });
    units.sort((a, b) => (a.type + a.dpcn) < (b.type + b.dpcn) ? -1 : 1);
    const o = offs[q.office] || {};
    return { office: q.office, region: o.region || '', cat: o.cat || '', period: last ? last['Period'] : '', units };
  }
  if (!w.national) throw new Error('Only the Bureau of Equipment and national users can see every office.');
  const f = fleetSum_(), types = {}, regions = {};
  sh_('EquipTypes').getDataRange().getValues().slice(1).forEach(r => { types[String(r[0]).toUpperCase()] = r[1]; });
  Object.keys(f.byOffice).forEach(k => {
    const o = offs[k], rg = o ? o.region : 'Other';
    const g = regions[rg] || (regions[rg] = { code: rg, units: 0, offices: [] });
    g.units += f.byOffice[k]; g.offices.push({ office: k, units: f.byOffice[k], cat: o ? o.cat : 'Not a reporting office in the PGD' });
  });
  Object.keys(regions).forEach(k => regions[k].offices.sort((a, b) => b.units - a.units));
  return { total: f.total, offices: Object.keys(f.byOffice).length, regions: Object.keys(regions).map(k => regions[k]).sort((a, b) => b.units - a.units),
    types: Object.keys(f.byType).map(k => ({ code: k, name: types[k] || '', n: f.byType[k] })).sort((a, b) => b.n - a.n),
    statuses: Object.keys(f.byStatus).map(k => ({ status: k, n: f.byStatus[k] })).sort((a, b) => b.n - a.n) };
}


/* ------------------------------------------------------------------ water-based equipment (dredgers)
   Four tabs, one kind of record each, linked by Dredger ID:
     Dredgers              one dredger (identity and specifications)
     DredgerAssignments    one period a dredger was assigned to one office  (End Date 2100-12-31 = still assigned)
     DredgerLocations      one period a dredger stayed at one site          (End Date 2100-12-31 = still there)
     DredgerStatusChanges  one change of status at one moment (the status in force is the latest change on or before a date)
   Offices come from the PGD (Office / Unit) and places from the PGD barangay table (Correspondence Code). */
const OPEN_END = '2100-12-31';
const DR_TABS = {
  Dredgers: { key: ['Dredger ID'], link: ['DPCN'], date: ['Date Acquired'], head: ['Dredger ID', 'DPCN', 'Dredger Name', 'Dredger Type', 'Make and Model', 'Hull / Serial No.', 'Year Built', 'Date Acquired', 'Acquisition Cost (PhP)', 'Fund Source', 'Length Overall (m)', 'Breadth (m)', 'Draft (m)', 'Max Dredging Depth (m)', 'Discharge Pipe Diameter (mm)', 'Production Capacity (cu.m./hr)', 'Main Engine', 'Engine Power (hp)', 'Remarks', 'Recorded By', 'Recorded At'] },
  DredgerAssignments: { key: ['Assignment ID'], link: ['Dredger ID', 'Office / Unit'], date: ['Start Date', 'End Date'], head: ['Assignment ID', 'Dredger ID', 'Office / Unit', 'Start Date', 'End Date', 'Basis (Order / Memo No.)', 'Remarks', 'Recorded By', 'Recorded At'] },
  DredgerLocations: { key: ['Location ID'], link: ['Dredger ID', 'Correspondence Code'], date: ['Start Date', 'End Date'], head: ['Location ID', 'Dredger ID', 'Start Date', 'End Date', 'Waterway / Site', 'Correspondence Code', 'Latitude', 'Longitude', 'Remarks', 'Recorded By', 'Recorded At'] },
  DredgerStatusChanges: { key: ['Change ID'], link: ['Dredger ID'], time: ['Changed At'], head: ['Change ID', 'Dredger ID', 'Changed At', 'Status', 'Cause / Details', 'Reference (Report / Memo No.)', 'Recorded By', 'Recorded At'] }
};
const DR_STATUS = [['Operational', 'Working or dredging'], ['Idle', 'Serviceable but not working (no work, waiting for a site or weather)'], ['Breakdown', 'Broken down, waiting for repair'], ['Under Repair', 'Repair or maintenance work going on'],
  ['Dry-docked', 'Lifted out of the water for hull work or maintenance'], ['In Transit', 'Being moved to another site (mobilization or demobilization)'], ['Disposed', 'Removed from the fleet']];
const DR_TYPES = [['Cutter Suction', 'Cutter suction dredger'], ['Amphibious', 'Amphibious (multipurpose) dredger'], ['Backhoe', 'Backhoe dredger on pontoon'], ['Bucket', 'Bucket or bucket-wheel dredger'], ['Trailing Suction Hopper', 'Trailing suction hopper dredger'], ['Plain Suction', 'Plain (jet) suction dredger'], ['Other', 'Other water-based equipment']];
function setupDredgers() {   // creates the dredger tabs, allowed codes and README lines once; safe to run again
  const ss = db_(), made = [];
  let keyCell = null, plainCell = null;
  try { const e = sh_('Equipment'), h = e.getRange(1, 1, 1, e.getLastColumn()).getValues()[0]; keyCell = e.getRange(1, h.indexOf('DPCN') + 1); plainCell = e.getRange(1, (h.indexOf('Description') >= 0 ? h.indexOf('Description') : 1) + 1); } catch (e) {}
  Object.keys(DR_TABS).forEach(name => {
    const t = DR_TABS[name]; let s = ss.getSheetByName(name);
    if (!s) { s = ss.insertSheet(name, ss.getSheets().length); made.push(name); }
    if (String(s.getRange(1, 1).getValue()) !== t.head[0]) s.getRange(1, 1, 1, t.head.length).setValues([t.head]);
    s.setFrozenRows(1);
    if (s.getMaxColumns() > t.head.length) s.deleteColumns(t.head.length + 1, s.getMaxColumns() - t.head.length);
    t.head.forEach((h, i) => {
      const c = s.getRange(1, i + 1), keyish = t.key.indexOf(h) >= 0 || t.link.indexOf(h) >= 0;
      if (keyCell && plainCell) (keyish ? keyCell : plainCell).copyFormatToRange(s, i + 1, i + 1, 1, 1); else c.setFontWeight('bold');
      s.setColumnWidth(i + 1, Math.max(110, Math.min(260, h.length * 9)));
      const body = s.getRange(2, i + 1, Math.max(1, s.getMaxRows() - 1), 1);
      if ((t.date || []).indexOf(h) >= 0) body.setNumberFormat('yyyy-mm-dd').setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).setHelpText('A date, e.g. 2024-03-15. Use 2100-12-31 when it has no end yet.').build());
      if ((t.time || []).indexOf(h) >= 0) body.setNumberFormat('yyyy-mm-dd hh:mm').setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).setHelpText('Date and time of the change, e.g. 2024-03-15 08:00').build());
      if (h === 'Recorded At') body.setNumberFormat('yyyy-mm-dd hh:mm');
      if (h === 'Dredger ID' && name !== 'Dredgers') body.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(ss.getSheetByName('Dredgers').getRange('A2:A'), false).setAllowInvalid(false).setHelpText('A Dredger ID from the Dredgers tab').build());
      if (h === 'Status') body.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(DR_STATUS.map(x => x[0]), false).setAllowInvalid(false).build());
      if (h === 'Dredger Type') body.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(DR_TYPES.map(x => x[0]), false).setAllowInvalid(true).build());
      if (h === 'Latitude') body.setDataValidation(SpreadsheetApp.newDataValidation().requireNumberBetween(4, 22).setAllowInvalid(false).setHelpText('Decimal degrees, Philippines: 4 to 22').build());
      if (h === 'Longitude') body.setDataValidation(SpreadsheetApp.newDataValidation().requireNumberBetween(116, 128).setAllowInvalid(false).setHelpText('Decimal degrees, Philippines: 116 to 128').build());
      if (h === 'Correspondence Code' || h === 'DPCN' || h === 'Hull / Serial No.') body.setNumberFormat('@');
    });
  });
  // allowed codes
  const cs = sh_('Codes'), have = {};
  cs.getDataRange().getValues().slice(1).forEach(r => { have[r[0] + '|' + r[1]] = 1; });
  const add = [];
  DR_STATUS.forEach(x => { if (!have['Dredger Status|' + x[0]]) add.push(['Dredger Status', x[0], x[1], 'eFleet dredger status changes']); });
  DR_TYPES.forEach(x => { if (!have['Dredger Type|' + x[0]]) add.push(['Dredger Type', x[0], x[1], 'eFleet water-based equipment (edit as needed)']); });
  if (add.length) append_('Codes', add.map(r => r.slice(0, Math.max(3, Math.min(4, cs.getLastColumn())))));
  // README: one line per new tab and the meaning of the time columns
  try {
    const rd = sh_('README'), v = rd.getDataRange().getValues(), col0 = v.map(r => String(r[0]));
    if (col0.indexOf('Dredgers') < 0) {
      const after = col0.indexOf('ReviewNotes') + 1;
      const lines = [['Dredgers', 'One dredger (water-based equipment): identity and specifications', 'Dredger ID', 'DPCN → PropertyRecords when it has one', '=COUNTA(Dredgers!A2:A)'],
        ['DredgerAssignments', 'One period a dredger was assigned to one office', 'Assignment ID', 'Dredger ID → Dredgers; Office / Unit → PGD', '=COUNTA(DredgerAssignments!A2:A)'],
        ['DredgerLocations', 'One period a dredger stayed at one site', 'Location ID', 'Dredger ID → Dredgers; Correspondence Code → PGD barangays', '=COUNTA(DredgerLocations!A2:A)'],
        ['DredgerStatusChanges', 'One change of a dredger\'s status (broke down, restored, went idle, went operational …)', 'Change ID', 'Dredger ID → Dredgers', '=COUNTA(DredgerStatusChanges!A2:A)']];
      rd.insertRowsAfter(after, lines.length);
      rd.getRange(after, 1, 1, 5).copyFormatToRange(rd, 1, 5, after + 1, after + lines.length);
      rd.getRange(after + 1, 1, lines.length, 5).setValues(lines);
      const v2 = rd.getDataRange().getValues(), last = v2.map(r => String(r[0])).lastIndexOf('TypeMonth') + 1;
      const notes = [['DredgerAssignments', 'Start Date, End Date', 'Period the dredger was assigned to the office. End Date 2100-12-31 means it is still assigned. Periods of one dredger should not overlap'],
        ['DredgerLocations', 'Start Date, End Date', 'Period the dredger stayed at the site. End Date 2100-12-31 means it is still there'],
        ['DredgerLocations', 'Correspondence Code', 'Barangay code from the PGD (tab Philippine Geographic Database PGD); barangay, city/municipality, province and region names are read from there'],
        ['DredgerStatusChanges', 'Changed At, Status', 'When the dredger changed status, and the status it changed to (see Codes, Dredger Status). The status on any date is the latest change on or before it; events such as broke down, restored, went idle and went operational are worked out from the status before']];
      if (last > 0) { rd.insertRowsAfter(last, notes.length); rd.getRange(last, 1, 1, 3).copyFormatToRange(rd, 1, 3, last + 1, last + notes.length); rd.getRange(last + 1, 1, notes.length, 3).setValues(notes); }
    }
  } catch (e) { Logger.log('README not updated: ' + e.message); }
  CacheService.getScriptCache().remove('settings');
  Logger.log('Dredger tabs ready' + (made.length ? ' (new: ' + made.join(', ') + ')' : ''));
  return made;
}
function drRows_(name) {   // rows of a dredger tab as objects; dates as yyyy-MM-dd, times as yyyy-MM-dd HH:mm
  const s = db_().getSheetByName(name); if (!s || s.getLastRow() < 2) return [];
  const t = DR_TABS[name], v = s.getRange(1, 1, s.getLastRow(), s.getLastColumn()).getValues(), h = v.shift().map(String);
  return v.filter(r => String(r[0]).trim()).map(r => { const o = {}; h.forEach((k, i) => {
    let x = r[i];
    if (x instanceof Date) x = Utilities.formatDate(x, TZ, (t.time || []).indexOf(k) >= 0 || k === 'Recorded At' ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
    o[k] = typeof x === 'string' ? x.trim() : x; }); return o; });
}
function places_(codes) {   // PGD barangay names for Correspondence Codes (cached 6 h per code)
  const c = CacheService.getScriptCache(), out = {}, want = codes.filter(Boolean).map(String);
  if (!want.length) return out;
  const got = c.getAll(want.map(k => 'place:' + k)), miss = [];
  want.forEach(k => { const g = got['place:' + k]; if (g) out[k] = JSON.parse(g); else miss.push(k); });
  if (miss.length) {
    const st = settings_(), sh = SpreadsheetApp.openById(st['PGD Spreadsheet ID']).getSheetByName('Philippine Geographic Database PGD');
    const v = sh.getRange(1, 1, sh.getLastRow(), 8).getDisplayValues(), h = v.shift(), I = k => h.indexOf(k), need = {}, put = {};
    miss.forEach(k => need[k] = 1);
    v.forEach(r => { const k = String(r[I('Correspondence Code')]).trim(); if (!need[k]) return;
      out[k] = { region: r[I('Region Abbreviation')], province: r[I('Province')], city: r[I('City/Municipality')], barangay: r[I('Barangay')] }; put['place:' + k] = JSON.stringify(out[k]); });
    try { c.putAll(put, 21600); } catch (e) {}
  }
  return out;
}
const DR_EVENT = (from, to) => to === 'Breakdown' ? 'Broke down' : to === 'Under Repair' ? 'Repair started' : to === 'Idle' ? 'Went idle'
  : to === 'Operational' ? (['Breakdown', 'Under Repair', 'Dry-docked'].indexOf(from) >= 0 ? 'Restored' : from ? 'Went operational' : 'Operational')
  : to === 'Dry-docked' ? 'Dry-docked' : to === 'In Transit' ? 'Moving to another site' : to === 'Disposed' ? 'Disposed' : to;
function getDredgers(token) {
  const w = who_(token), offs = offices_(), today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
  const D = drRows_('Dredgers'), A = drRows_('DredgerAssignments'), L = drRows_('DredgerLocations'), S = drRows_('DredgerStatusChanges');
  const mine = {}; w.m.forEach(x => { mine[x.office] = 1; });
  const by = {}; D.forEach(d => { by[d['Dredger ID']] = { d, asg: [], loc: [], chg: [], issues: [] }; });
  const orphan = [];
  [[A, 'asg'], [L, 'loc'], [S, 'chg']].forEach(([rows, k]) => rows.forEach(r => { const x = by[r['Dredger ID']]; if (x) x[k].push(r); else orphan.push({ tab: k, id: r['Dredger ID'] }); }));
  const pl = places_(L.map(r => r['Correspondence Code']));
  const end = e => String(e || '') || OPEN_END;
  const list = Object.keys(by).map(id => {
    const x = by[id];
    x.asg.sort((a, b) => a['Start Date'] < b['Start Date'] ? -1 : 1); x.loc.sort((a, b) => a['Start Date'] < b['Start Date'] ? -1 : 1); x.chg.sort((a, b) => a['Changed At'] < b['Changed At'] ? -1 : 1);
    x.asg.forEach((a, i) => { if (!offs[a['Office / Unit']]) x.issues.push('Office not in the PGD: ' + a['Office / Unit']);
      if (end(a['End Date']) < a['Start Date']) x.issues.push('Assignment ' + a['Assignment ID'] + ' ends before it starts');
      const n = x.asg[i + 1]; if (n && n['Start Date'] <= end(a['End Date'])) x.issues.push('Assignments ' + a['Assignment ID'] + ' and ' + n['Assignment ID'] + ' overlap'); });
    x.loc.forEach((l, i) => { if (l['Correspondence Code'] && !pl[l['Correspondence Code']]) x.issues.push('Correspondence Code not in the PGD: ' + l['Correspondence Code']);
      const n = x.loc[i + 1]; if (n && n['Start Date'] <= end(l['End Date'])) x.issues.push('Locations ' + l['Location ID'] + ' and ' + n['Location ID'] + ' overlap'); });
    const asg = x.asg.map(a => ({ id: a['Assignment ID'], office: a['Office / Unit'], region: (offs[a['Office / Unit']] || {}).region || '', start: a['Start Date'], end: end(a['End Date']), basis: a['Basis (Order / Memo No.)'] || '', remarks: a['Remarks'] || '' }));
    const loc = x.loc.map(l => ({ id: l['Location ID'], site: l['Waterway / Site'] || '', code: String(l['Correspondence Code'] || ''), place: pl[l['Correspondence Code']] || null, lat: l['Latitude'] === '' ? null : +l['Latitude'], lng: l['Longitude'] === '' ? null : +l['Longitude'], start: l['Start Date'], end: end(l['End Date']), remarks: l['Remarks'] || '' }));
    let prev = ''; const chg = x.chg.map(c => { const e = { id: c['Change ID'], at: c['Changed At'], status: c['Status'], from: prev, event: DR_EVENT(prev, c['Status']), cause: c['Cause / Details'] || '', ref: c['Reference (Report / Memo No.)'] || '' }; prev = c['Status']; return e; });
    const curA = asg.filter(a => a.start <= today && today <= a.end).pop() || null, curL = loc.filter(l => l.start <= today && today <= l.end).pop() || null;
    const past = chg.filter(c => c.at <= now), cur = past[past.length - 1] || null;
    return { id, dpcn: x.d['DPCN'] || '', name: x.d['Dredger Name'] || '', type: x.d['Dredger Type'] || '', make: x.d['Make and Model'] || '', spec: x.d,
      office: curA ? curA.office : '', region: curA ? curA.region : '', site: curL ? curL.site : '', place: curL ? curL.place : null, lat: curL ? curL.lat : null, lng: curL ? curL.lng : null,
      status: cur ? cur.status : '', since: cur ? cur.at : '', asg, loc, chg, issues: x.issues };
  }).filter(r => w.national || r.asg.some(a => mine[a.office]));
  list.sort((a, b) => (a.name || a.id) < (b.name || b.id) ? -1 : 1);
  const count = {}; list.forEach(r => { const k = r.status || 'No status yet'; count[k] = (count[k] || 0) + 1; });
  return { today, openEnd: OPEN_END, statuses: DR_STATUS.map(x => ({ code: x[0], meaning: x[1] })), list, count, orphan: w.national ? orphan.slice(0, 50) : [], sheetUrl: w.boe ? 'https://docs.google.com/spreadsheets/d/' + DB_ID + '/edit' : '' };
}

/* ------------------------------------------------------------------ registry and unit profile */
function searchUnits(token, q) {
  who_(token);
  q = String(q || '').trim().toUpperCase();
  if (q.length < 2) return [];
  const t = table_('Equipment'), I = t.ix, out = [];
  for (const r of t.rows) {
    const hay = [r[I['DPCN']], r[I['Plate No.']], r[I['Description']], r[I['Make and Model']], r[I['Unit Serial No.']], r[I['Engine Serial No.']], r[I['Office / Unit']]].join(' ').toUpperCase();
    if (hay.indexOf(q) >= 0) out.push({ dpcn: r[I['DPCN']], type: r[I['Type Code']], desc: r[I['Description']], make: r[I['Make and Model']], plate: r[I['Plate No.']], office: r[I['Office / Unit']], status: r[I['Status']] });
    if (out.length >= 60) break;
  }
  return out;
}
function gviz_(tab, tq) {
  const url = 'https://docs.google.com/spreadsheets/d/' + DB_ID + '/gviz/tq?tqx=out:json&sheet=' + encodeURIComponent(tab) + '&tq=' + encodeURIComponent(tq);
  const res = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  const txt = res.getContentText(), j = JSON.parse(txt.slice(txt.indexOf('{'), txt.lastIndexOf('}') + 1));
  if (j.status === 'error') throw new Error(JSON.stringify(j.errors));
  return j.table.rows.map(r => r.c.map(c => c ? c.v : null));
}
function getUnit(token, dpcn) {
  who_(token);
  const t = table_('Equipment'), r = t.rows.find(x => String(x[0]) === String(dpcn));
  if (!r) throw new Error('Unit not found.');
  const unit = {}; t.h.forEach((k, i) => unit[k] = r[i] instanceof Date ? Utilities.formatDate(r[i], TZ, 'yyyy-MM-dd') : r[i]);
  const pr = rowsFor_('PropertyRecords', 1, dpcn)[0], ph = sh_('PropertyRecords').getRange(1, 1, 1, sh_('PropertyRecords').getLastColumn()).getValues()[0];
  const prop = {}; if (pr) ph.forEach((k, i) => { const v = pr.v[i]; if (v !== '' && v !== null && i) prop[k] = v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : v; });
  const q = "select A,C,D,E,F,G,H,I where B = '" + String(dpcn).replace(/'/g, "\\'") + "'";
  let hist;
  try { hist = gviz_('UnitMonth', q); }
  catch (e) { hist = rowsFor_('UnitMonth', 2, dpcn).map(x => [x.v[0], x.v[2], x.v[3], x.v[4], x.v[5], x.v[6], x.v[7], x.v[8]]); }
  hist = hist.map(h => ({ rid: h[0], period: String(h[0]).slice(0, 7), office: String(h[0]).slice(8), A: h[1], B: h[2], C: h[3], D: h[4], F: h[5], H: h[6], K: h[7] }))
    .sort((a, b) => a.period < b.period ? -1 : 1);
  return { unit, prop, hist };
}

/* ------------------------------------------------------------------ team (Users tab) */
function getTeam(token, office) {
  const w = who_(token), cp = caps_(w, office);
  if (!cp.view) throw new Error('You cannot open this office.');
  return { office, manage: cp.manage, officials: pgd_().filter(p => p.office === office).map(p => ({ name: p.name, pos: p.pos, email: p.email, role: roleOf_(p) })),
    users: users_().filter(u => u.office === office) };
}
function saveUser(token, u) {
  const w = who_(token), cp = caps_(w, u.office);
  if (!cp.manage) throw new Error('Only the head of office or BOE can add people to this office.');
  const roles = w.boe ? ['Office', 'Preparer', 'Reviewer', 'Approver', 'Validator', 'BOE', 'Viewer'] : ['Preparer', 'Reviewer', 'Validator', 'Viewer'];
  if (roles.indexOf(u.role) < 0) throw new Error('You cannot give the role ' + u.role + '.');
  const email = norm_(u.email);
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Please type a valid e-mail address.');
  const ex = users_().find(x => x.email === email && x.office === u.office && x.role === u.role), s = sh_('Users');
  if (ex) s.getRange(ex.row, 4).setValue(u.active === false ? 'FALSE' : 'TRUE');
  else append_('Users', [[email, u.office, u.role, u.active === false ? 'FALSE' : 'TRUE', now_(), w.email]]);
  audit_(w.email, '', 'USER ' + (u.active === false ? 'DISABLED' : 'SAVED'), email + ' · ' + u.office + ' · ' + u.role);
  return getTeam(token, u.office);
}

/* ------------------------------------------------------------------ office registration and sign-in by office (same steps as the OKB Portal) */
const REG_HEAD = ['Registration ID', 'Office / Unit', 'Fleet', 'Region', 'Official Email', 'Focal Person', 'Designation', 'Mobile', 'Memo File', 'Memo File ID',
  'Status', 'Submitted At', 'Decided By', 'Decided At', 'Remarks', 'Memo Date', 'Memo No.'];
const REGION_LIST = [['NCR', 'National Capital Region (NCR)'], ['CAR', 'Cordillera Administrative Region (CAR)'], ['I', 'Region I - Ilocos Region'], ['II', 'Region II - Cagayan Valley'],
  ['III', 'Region III - Central Luzon'], ['IV-A', 'Region IV-A - CALABARZON'], ['MIMAROPA', 'MIMAROPA Region'], ['V', 'Region V - Bicol Region'], ['VI', 'Region VI - Western Visayas'],
  ['VII', 'Region VII - Central Visayas'], ['NIR', 'Negros Island Region (NIR)'], ['VIII', 'Region VIII - Eastern Visayas'], ['IX', 'Region IX - Zamboanga Peninsula'],
  ['X', 'Region X - Northern Mindanao'], ['XI', 'Region XI - Davao Region'], ['XII', 'Region XII - SOCCSKSARGEN'], ['XIII', 'Region XIII - Caraga'], ['CO', 'Central Office (Bureau of Equipment)']];
const FLEET_NAME = { CO: 'Central Office motor pool', UPMO: 'UPMO motor pool' };
const PORTAL = 'https://tenrenti01.github.io/eFleetPortal/';
const DPWH_MAIL = /^[^@\s]+@dpwh\.gov\.ph$/i;

function regSheet_() {
  let s = db_().getSheetByName('Registrations');
  if (!s) { s = db_().insertSheet('Registrations'); s.getRange(1, 1, 1, REG_HEAD.length).setValues([REG_HEAD]).setFontWeight('bold'); s.setFrozenRows(1); }
  else if (s.getLastColumn() < REG_HEAD.length) s.getRange(1, 1, 1, REG_HEAD.length).setValues([REG_HEAD]).setFontWeight('bold');
  return s;
}
function regs_() {
  const c = CacheService.getScriptCache(), hit = c.get('regs');
  if (hit) return JSON.parse(hit);
  const v = regSheet_().getDataRange().getDisplayValues(); v.shift();
  const out = v.map((r, i) => ({ row: i + 2, id: r[0], office: r[1], fleet: r[2], region: r[3], email: norm_(r[4]), name: r[5], pos: r[6], mobile: r[7], fileId: r[9],
    status: r[10], at: r[11], by: r[12], decidedAt: r[13], remarks: r[14], memoDate: r[15] || '', memoNo: r[16] || '' })).filter(r => r.id);
  c.put('regs', JSON.stringify(out), 300);
  return out;
}
function regsReset_() { CacheService.getScriptCache().remove('regs'); }
function unitName_(o, f) {
  if (f) return FLEET_NAME[f] || f;
  if (o.cat === 'Regional Office') return 'Regional Office · ' + o.region;
  return String(o.office).replace(/ Sub-District Engineering Office$/, ' Sub-DEO').replace(/ District Engineering Office$/, ' DEO');
}
function unitState_(office, fleet, regs) {
  const mine = (regs || regs_()).filter(r => r.office === office && String(r.fleet || '') === String(fleet || ''));
  if (mine.some(r => r.status === 'Approved')) return 'Registered';
  if (mine.some(r => r.status === 'Pending')) return 'Pending';
  return 'Not registered';
}
function unitOk_(office, fleet) {
  const o = offices_()[office];
  if (!o || o.fleets.indexOf(fleet || '') < 0) throw new Error('Please pick your office from the list.');
  return o;
}
function getDirectory() {   // public: regions and offices for the sign-in and registration screens
  const offs = offices_(), regs = regs_(), units = [];
  Object.keys(offs).forEach(k => {
    const o = offs[k];
    o.fleets.forEach(f => {
      const ok = regs.filter(r => r.office === o.office && String(r.fleet || '') === f && r.status === 'Approved').pop();
      units.push({ office: o.office, fleet: f, region: o.region, cat: o.cat, name: unitName_(o, f), full: o.office, loc: o.loc || '', tel: o.tel || '',
        head: f ? '' : o.head, headPos: f ? '' : o.headPos, status: unitState_(o.office, f, regs), acct: ok ? mask_(ok.email) : '' });
    });
  });
  const boe = offs[BOE] || {};
  return { regions: REGION_LIST.map(r => ({ code: r[0], name: r[1] })), units,
    memoTo: { name: boe.head || 'Toribio Noel L. Ilao', title: String(boe.headPos || 'Director').replace(/^OIC-/, ''), office: BOE }, trial: trialOn_(), trialOffice: trialOn_() ? trialOffice_() : '' };
}
function accounts_(office) {   // who may sign in for an office: its office account and staff (Users tab), then its officials in the PGD
  const out = [], seen = {}, regs = regs_().filter(r => r.office === office && r.status === 'Approved');
  users_().filter(u => u.office === office && u.active).sort((a, b) => (a.role === 'Office' ? 0 : 1) - (b.role === 'Office' ? 0 : 1)).forEach(u => {
    if (seen[u.email]) return; seen[u.email] = 1;
    const reg = regs.find(r => r.email === u.email);
    out.push({ id: 'u' + u.row, email: u.email, name: reg ? reg.name : '', role: u.role === 'Office' ? 'Office account' : u.role });
  });
  pgd_().filter(p => p.office === office && p.email && !seen[p.email]).forEach(p => {
    seen[p.email] = 1;
    const id = 'p' + Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, p.email).slice(0, 6).map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
    out.push({ id, email: p.email, name: p.name, role: p.pos });
  });
  return out;
}
function accountFor_(office, fleet, id) {
  unitOk_(office, fleet);
  if (unitState_(office, fleet) !== 'Registered') throw new Error('This office is not registered in eFleet yet.');
  const a = accounts_(office).find(x => x.id === id);
  if (!a) throw new Error('Please pick who is signing in.');
  return a;
}
function getAccounts(office, fleet) {
  unitOk_(office, fleet);
  if (unitState_(office, fleet) !== 'Registered') throw new Error('This office is not registered in eFleet yet.');
  return accounts_(office).map(a => ({ id: a.id, name: a.name, role: a.role, to: mask_(a.email) }));
}
function requestOfficeCode(office, fleet, id) { return { to: mailCode_(accountFor_(office, fleet, id).email) }; }
function verifyOfficeCode(office, fleet, id, code) {
  const a = accountFor_(office, fleet, id);
  checkCode_(a.email, code);
  return { token: newToken_(a.email) };
}

/* registration: office, official e-mail (confirmed by code), focal person, signed memo addressed to the BOE Director */
function requestRegCode(office, fleet, email) {
  unitOk_(office, fleet); email = norm_(email);
  if (!DPWH_MAIL.test(email)) throw new Error('Use the official DPWH e-mail. It must end with @dpwh.gov.ph; a personal Gmail cannot be used.');
  return { to: mailCode_(email, 'confirmation') };
}
function verifyRegCode(office, fleet, email, code) {
  unitOk_(office, fleet); email = norm_(email);
  checkCode_(email, code);
  const t = Utilities.getUuid();
  CacheService.getScriptCache().put('reg:' + t, JSON.stringify({ office, fleet: fleet || '', email }), 3600);
  return { regToken: t };
}
function memoFolder_() {
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('MEMO_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('eFleet Registration Memos');
  p.setProperty('MEMO_FOLDER', f.getId());
  return f;
}
function boeMails_() {
  const list = String(settings_()['Admin Emails'] || '').split(/[,;\s]+/).map(norm_).filter(String);
  return [norm_(Session.getEffectiveUser().getEmail())].concat(list).filter((v, i, a) => v && a.indexOf(v) === i).join(',');
}
function submitRegistration(regToken, p) {
  const c = CacheService.getScriptCache(), raw = c.get('reg:' + regToken);
  if (!raw) throw new Error('Your e-mail confirmation has expired. Please go back and confirm the e-mail again.');
  const r = JSON.parse(raw), o = unitOk_(r.office, r.fleet), unit = unitName_(o, r.fleet);
  const name = String(p.name || '').trim(), pos = String(p.pos || '').trim(), mobile = String(p.mobile || '').trim(), m = p.memo || {};
  const memoDate = String(p.memoDate || '').trim(), memoNo = String(p.memoNo || '').trim(), ck = p.confirm || {};
  if (name.length < 3 || pos.length < 2) throw new Error('Please type the focal person\'s full name and designation.');
  if (mobile.replace(/\D/g, '').length < 7) throw new Error('Please type a valid mobile number.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(memoDate)) throw new Error('Please enter the date of the memorandum.');
  if (!ck.addressed || !ck.email || !ck.signed) throw new Error('Please tick all three checks for the memorandum.');
  if (!m.data) throw new Error('Please attach the signed memorandum (PDF or photo).');
  if (!/^(application\/pdf|image\/(jpeg|png|webp|heic|heif))$/i.test(m.type || '')) throw new Error('The memorandum must be a PDF or a photo (JPG or PNG).');
  const bytes = Utilities.base64Decode(m.data);
  if (bytes.length > 10 * 1024 * 1024) throw new Error('The file is larger than 10 MB. Please scan it at a lower resolution.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    regsReset_();
    const id = 'REG-' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmmss') + '-' + Math.floor(100 + Math.random() * 900);
    const ext = { 'application/pdf': '.pdf', 'image/jpeg': '.jpg', 'image/png': '.png', 'image/webp': '.webp' }[String(m.type).toLowerCase()] || '';
    const file = memoFolder_().createFile(Utilities.newBlob(bytes, m.type, id + ' ' + (r.fleet ? BOE + ' ' : '') + unit + ext));
    const rs = regSheet_();
    regs_().filter(x => x.office === r.office && String(x.fleet || '') === String(r.fleet || '') && x.status === 'Pending').forEach(x => {   // the newer one replaces it
      rs.getRange(x.row, 11).setValue('Replaced'); rs.getRange(x.row, 13, 1, 3).setValues([['', now_(), 'Replaced by ' + id]]);
    });
    append_('Registrations', [[id, r.office, r.fleet, o.region, r.email, name, pos, mobile, file.getUrl(), file.getId(), 'Pending', now_(), '', '', '', memoDate, memoNo]]);
    regsReset_(); c.remove('reg:' + regToken);
    audit_(r.email, id, 'REGISTRATION SUBMITTED', (r.fleet ? BOE + ' · ' : '') + unit + ' · ' + name);
    try {
      mail_(r.email, 'eFleet registration received: ' + unit, 'Good day!<br><br>We have received the eFleet registration of <b>' + unit + '</b> with <b>' + name + '</b> (' + pos + ') as focal person. ' +
        'The Bureau of Equipment will review the signed memorandum. You will get another e-mail once it is approved.<br><br>Reference: ' + id);
      mail_(boeMails_(), 'eFleet registration waiting for approval: ' + unit, 'A new eFleet office registration is waiting for BOE approval.<br><br><b>' + unit + '</b> (' + (o.region === 'CO' ? 'Central Office' : 'Region ' + o.region) + ')<br>' +
        'Focal person: ' + name + ', ' + pos + '<br>E-mail: ' + r.email + (mobile ? '<br>Mobile: ' + mobile : '') + '<br><br>Open eFleet > Registrations to approve or return it: ' + PORTAL);
    } catch (e) {}
    return { id, unit, to: mask_(r.email) };
  } finally { lock.releaseLock(); }
}
function getRegistrations(token) {
  const w = who_(token);
  if (!w.boe) throw new Error('Only the Bureau of Equipment can review registrations.');
  regsReset_();
  const offs = offices_();
  return regs_().map(r => Object.assign({}, r, { unit: unitName_(offs[r.office] || { office: r.office, cat: '', region: r.region }, r.fleet) }))
    .sort((a, b) => (a.status === 'Pending' ? 0 : 1) - (b.status === 'Pending' ? 0 : 1) || (a.at < b.at ? 1 : -1)).slice(0, 400);
}
function getMemo(token, id) {
  const w = who_(token);
  if (!w.boe) throw new Error('Only the Bureau of Equipment can open registration memos.');
  const r = regs_().find(x => x.id === id);
  if (!r || !r.fileId) throw new Error('Memo not found.');
  const f = DriveApp.getFileById(r.fileId), b = f.getBlob();
  if (f.getSize() > 9 * 1024 * 1024) return { name: f.getName(), url: f.getUrl() };
  return { name: f.getName(), type: b.getContentType(), data: Utilities.base64Encode(b.getBytes()), url: f.getUrl() };
}
function decideRegistration(token, id, decision, remarks) {
  const w = who_(token);
  if (!w.boe) throw new Error('Only the Bureau of Equipment can approve registrations.');
  remarks = String(remarks || '').trim();
  if (decision !== 'approve' && decision !== 'return') throw new Error('Unknown decision.');
  if (decision === 'return' && !remarks) throw new Error('Please say what the office needs to fix.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    regsReset_();
    const r = regs_().find(x => x.id === id);
    if (!r) throw new Error('Registration not found.');
    if (r.status !== 'Pending') throw new Error('This registration is already ' + r.status.toLowerCase() + '.');
    const status = decision === 'approve' ? 'Approved' : 'Returned', s = regSheet_(), offs = offices_();
    const unit = unitName_(offs[r.office] || { office: r.office, cat: '', region: r.region }, r.fleet);
    s.getRange(r.row, 11).setValue(status);
    s.getRange(r.row, 13, 1, 3).setValues([[signer_(w), now_(), remarks]]);
    if (status === 'Approved') {   // the older account of this office is replaced
      regs_().filter(x => x.id !== r.id && x.office === r.office && String(x.fleet || '') === String(r.fleet || '') && x.status === 'Approved').forEach(x => {
        s.getRange(x.row, 11).setValue('Replaced'); s.getRange(x.row, 15).setValue('Replaced by ' + r.id);
        const stillUsed = regs_().some(y => y.id !== x.id && y.id !== r.id && y.email === x.email && y.office === x.office && y.status === 'Approved');
        if (x.email !== r.email && !stillUsed) users_().filter(u => u.email === x.email && u.office === x.office && u.role === 'Office').forEach(u => sh_('Users').getRange(u.row, 4).setValue('FALSE'));
      });
      const ex = users_().find(u => u.email === r.email && u.office === r.office && u.role === 'Office');
      if (ex) sh_('Users').getRange(ex.row, 4).setValue('TRUE');
      else append_('Users', [[r.email, r.office, 'Office', 'TRUE', now_(), w.email]]);
    }
    regsReset_();
    audit_(w.email, id, 'REGISTRATION ' + status.toUpperCase(), unit + (remarks ? ' · ' + remarks : ''));
    try {
      if (status === 'Approved') mail_(r.email, 'eFleet registration approved: ' + unit, 'Good day!<br><br>The eFleet registration of <b>' + unit + '</b> is approved. ' +
        'You can now sign in: open ' + PORTAL + ', choose your region and office, then enter the code sent to this e-mail.<br><br>' +
        'You may add your preparers and reviewers in eFleet under Team and access.' + (remarks ? '<br><br>Remarks: ' + remarks : ''));
      else mail_(r.email, 'eFleet registration returned: ' + unit, 'Good day!<br><br>The eFleet registration of <b>' + unit + '</b> was returned by the Bureau of Equipment.<br><br>' +
        'Reason: ' + remarks + '<br><br>Please register again at ' + PORTAL + ' after fixing it.');
    } catch (e) {}
    return getRegistrations(token);
  } finally { lock.releaseLock(); }
}

/* Run once from the editor to warm the caches and check access to the PGD. */
function setup() {
  CacheService.getScriptCache().removeAll(['pgd', 'settings', 'cols-ok', 'regs']);
  ensureCols_();
  regSheet_();
  try { setupDredgers(); } catch (e) { Logger.log('Dredger tabs not set up: ' + e.message); }
  if (!db_().getSheetByName('ReportStats')) try { buildStats(); } catch (e) { Logger.log('ReportStats not built yet: ' + e.message); }
  Logger.log('Registration memos go to Drive folder: ' + memoFolder_().getName());
  Logger.log(Object.keys(offices_()).length + ' reporting offices from the PGD; ' + sh_('Equipment').getLastRow() + ' equipment rows');
}
