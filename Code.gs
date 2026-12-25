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
function doGet(e) {
  if (e && e.parameter && e.parameter.app === 'inspect')   // the inspectors' phone app
    return HtmlService.createHtmlOutputFromFile('Inspect').setTitle('eFleet Inspector · DPWH Bureau of Equipment').setFaviconUrl(LOGO + 'favicon.png')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  const t = HtmlService.createTemplateFromFile('App');
  t.boot = JSON.stringify(ownerBoot_());
  return t.evaluate().setTitle('eFleet · DPWH Bureau of Equipment').setFaviconUrl(LOGO + 'favicon.png')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function ownerBoot_() {   // the sheet owner opening the app while signed in to Google skips the e-mail code (App.html leaves it unused on a browser where the owner has signed out: see WHO there)
  try {
    const me = (Session.getActiveUser().getEmail() || '').toLowerCase();
    if (me && me === Session.getEffectiveUser().getEmail().toLowerCase()) return { token: newToken_(me), email: me };
  } catch (e) {}
  return {};
}
function ownerSignIn() {   // "Continue as ..." on the sign-in card: the way back in after the owner has signed out
  const b = ownerBoot_();
  if (!b.token) throw new Error('This browser is not signed in to the Google account that owns eFleet.');
  return b;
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
function fl_(r) { return r['Office / Unit'] === BOE ? '' : String(r['Fleet'] || ''); }   // reports filed earlier under the CO / UPMO motor pools count as the Bureau of Equipment's
function merge_(list) {   // one entry per office and month: the Bureau of Equipment's old CO and UPMO reports added together
  const m = {}; list.forEach(x => { const k = x.office + '|' + x.fleet + '|' + x.period; if (!m[k]) m[k] = Object.assign({}, x, { s: x.s.slice() }); else x.s.forEach((v, i) => { m[k].s[i] = (+m[k].s[i] || 0) + (+v || 0); }); });
  return Object.keys(m).map(k => m[k]);
}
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
      loc: p.loc, tel: '', head: '', headPos: '', fleets: [''] });   // the Central Office is one office, the Bureau of Equipment (no motor pool split)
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
  return { token: newToken_(email), own: email === norm_(Session.getEffectiveUser().getEmail()) };   // own: the account that owns eFleet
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
  return { token: t, own: asAdmin };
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
  const reps = reportList_(r => r['Office / Unit'] === office && fl_(r) === (office === BOE ? '' : String(fleet || '')))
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
      return reps.slice(0, 240).map(r => ({ rid: r['Report ID'], period: r['Period'], status: r['Status'], prepared: r['Prepared At'], by: r['Prepared By'], approved: r['Approved At'], received: r['Received At'], src: r['Source Files'], s: st[r['Report ID']] || null })); })() };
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
  fleet = office === BOE ? '' : (fleet || '');
  if (office === BOE) {   // a month filed earlier under the CO / UPMO motor pools still opens
    const mo = reportList_(r => r['Office / Unit'] === office && r['Period'] === period);
    if (mo.length && !mo.some(r => !String(r['Fleet'] || ''))) fleet = String((mo.find(r => r['Fleet'] === 'CO') || mo[0])['Fleet']);
  }
  const rid = rid_(office, fleet, period);
  const reps = reportList_(r => r['Office / Unit'] === office && (office === BOE || String(r['Fleet'] || '') === fleet));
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
    try { statUpsert_(rid, um, Object.keys(E).reduce((a, k) => { a[k] = E[k].year; return a; }, {})); } catch (e) {}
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
const STAT_HEAD = ['Report ID', 'Units', 'Days A', 'Days B', 'Days C', 'Days D', 'Idle Units', 'Down Units', 'Lines To Fix', 'Updated At', 'Benefits (PhP)', 'Disbenefit (PhP)', 'Net Cost (PhP)', 'Rated Units', 'By Age (JSON)'];
const OK_DAYS = '(C <= 31 or C is null) and (D <= 31 or D is null) and (E <= 31 or E is null) and (F <= 31 or F is null)';   // a month has at most 31 days
const DOWN_DAYS = 15;   // waiting for repair 15 days or more = down for that month
const AGE_BANDS = [[5, '5 and below'], [10, '6 to 10'], [15, '11 to 15'], [19, '16 to 19'], [999, '20 and above']];   // years old; DO 134 s2016 (EDAUR Forms 1 and 2) counts units 10 years old and below, and 20 and above
function ageBand_(age) { if (age === '' || age == null || isNaN(age) || age < 0 || age > 80) return '?'; for (let i = 0; i < AGE_BANDS.length; i++) if (age <= AGE_BANDS[i][0]) return String(AGE_BANDS[i][0]); return '?'; }
function equipYears_() {   // DPCN -> model year, or the year the unit was acquired when the model year is blank
  const s = sh_('Equipment'), n = s.getLastRow() - 1, out = {}; if (n < 1) return out;
  const h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String);
  const col = k => { const i = h.indexOf(k); return i < 0 ? null : s.getRange(2, i + 1, n, 1).getValues(); };
  const id = col('DPCN') || [], my = col('Model Year'), da = col('Date Acquired');
  for (let i = 0; i < id.length; i++) { const y = year_(my ? my[i][0] : '') || year_(da ? da[i][0] : ''); if (y) out[String(id[i][0])] = +y; }
  return out;
}
function statNew_(rid) { return { r: [rid, 0, 0, 0, 0, 0, 0, 0, 0, '', 0, 0, 0, 0, ''], ag: {}, py: +String(rid).slice(0, 4) }; }
function statAdd_(S, v, years) {   // v: one UnitMonth line [Report ID, DPCN, A, B, C, D, rental rate F, admin labor H, O&M cost K]
  const r = S.r, A = n0_(v[2]), B = n0_(v[3]), C = n0_(v[4]), D = n0_(v[5]);
  if (Math.max(A, B, C, D) > 31) { r[8]++; return; }   // impossible day count: left out of the totals, counted as a line to fix
  r[1]++; r[2] += A; r[3] += B; r[4] += C; r[5] += D;
  if (!B && D < DOWN_DAYS && A > 0) r[6]++;
  if (D >= DOWN_DAYS) r[7]++;
  // DO 134 s2016, EDAUR Form 3: benefits = rental rate x (A+B)/30 + admin. labor · disbenefit = rental rate x (C+D)/30 · cost = O&M - admin. labor. Only lines that carry a rental rate can be valued.
  const F = n0_(v[6]), H = n0_(v[7]), K = n0_(v[8]); let I = 0, J = 0, L = 0, rated = 0;
  if (F > 0) { rated = 1; I = F * (A + B) / 30 + H; J = F * (C + D) / 30; L = K - H; r[10] += I; r[11] += J; r[12] += L; r[13]++; }
  const y = years ? years[String(v[1])] : '', b = ageBand_(y ? S.py - y : ''), g = S.ag[b] || (S.ag[b] = [0, 0, 0, 0, 0, 0, 0, 0, 0]);
  g[0]++; g[1] += A; g[2] += B; g[3] += C; g[4] += D; g[5] += I; g[6] += J; g[7] += L; g[8] += rated;
}
function statDone_(S, at) {
  const r = S.r; r[9] = at; [10, 11, 12].forEach(i => { r[i] = Math.round(r[i]); });
  Object.keys(S.ag).forEach(k => { const g = S.ag[k]; [1, 2, 3, 4].forEach(i => { g[i] = Math.round(g[i] * 10) / 10; }); [5, 6, 7].forEach(i => { g[i] = Math.round(g[i]); }); });
  r[14] = JSON.stringify(S.ag);
  return r;
}
function statRow_(rid, lines, years) {   // lines as in UnitMonth; years: DPCN -> model year
  const S = statNew_(rid); lines.forEach(v => statAdd_(S, v, years)); return statDone_(S, now_());
}
function buildStats() {   // totals every monthly report into ReportStats: units, days, the DO 134 benefits and cost, and the same split by age of unit. Reads every UnitMonth line once; run it from the editor (about a minute).
  const um = sh_('UnitMonth'), n = um.getLastRow() - 1, years = equipYears_(), by = {}, order = [];
  for (let r0 = 0; r0 < n; r0 += 50000) {
    um.getRange(r0 + 2, 1, Math.min(50000, n - r0), 9).getValues().forEach(v => { const k = String(v[0]); if (!k) return; statAdd_(by[k] || (order.push(k), by[k] = statNew_(k)), v, years); });
  }
  const at = now_(), rows = order.map(k => statDone_(by[k], at));
  const s = db_().getSheetByName('ReportStats') || db_().insertSheet('ReportStats');
  s.clear();   // formats too: an older layout had a date column where the counts now go
  if (s.getMaxColumns() < STAT_HEAD.length) s.insertColumnsAfter(s.getMaxColumns(), STAT_HEAD.length - s.getMaxColumns());
  if (s.getMaxRows() < rows.length + 1) s.insertRowsAfter(s.getMaxRows(), rows.length + 1 - s.getMaxRows());
  s.getRange(1, 1, 1, STAT_HEAD.length).setValues([STAT_HEAD]).setFontWeight('bold'); s.setFrozenRows(1);
  if (rows.length) {
    s.getRange(2, 2, rows.length, 8).setNumberFormat('#,##0'); s.getRange(2, 11, rows.length, 4).setNumberFormat('#,##0');
    s.getRange(2, 10, rows.length, 1).setNumberFormat('@'); s.getRange(2, 15, rows.length, 1).setNumberFormat('@');   // counts stay counts; the time and the age split stay text
    for (let i = 0; i < rows.length; i += 4000) s.getRange(i + 2, 1, Math.min(4000, rows.length - i), STAT_HEAD.length).setValues(rows.slice(i, i + 4000));
  }
  statsReset_();
  Logger.log(rows.length + ' monthly reports totalled into ReportStats from ' + n + ' unit lines');
  return rows.length;
}
const MEM = 'v38:';   // before every name in the script's short-term memory that holds totals: change it when their columns change, so a page still open on an older version cannot leave its own shorter copy here
function stats_() {   // Report ID -> [units, A, B, C, D, idle units, down units, lines to fix, benefits, disbenefit, net cost, rated units]
  const c = CacheService.getScriptCache(), n = +(c.get(MEM + 'stats:n') || 0);
  if (n) {
    const keys = Array.from({ length: n }, (_, i) => MEM + 'stats:' + i), got = c.getAll(keys);
    if (keys.every(k => got[k] != null)) return JSON.parse(keys.map(k => got[k]).join(''));
  }
  let s = db_().getSheetByName('ReportStats');
  if (!s || s.getLastRow() < 2 || s.getRange(1, STAT_HEAD.length).getValue() !== STAT_HEAD[STAT_HEAD.length - 1]) { buildStats(); s = db_().getSheetByName('ReportStats'); }   // missing, or an older layout
  const m = {}, num = x => x instanceof Date ? Math.round((x.getTime() - new Date(1899, 11, 30).getTime()) / 864e5) : Number(x) || 0;
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 14).getValues().forEach(r => { if (r[0]) m[r[0]] = r.slice(1, 9).concat(r.slice(10, 14)).map(num); });
  const js = JSON.stringify(m), parts = {}; let k = 0;
  for (let i = 0; i < js.length; i += 90000) parts[MEM + 'stats:' + k++] = js.slice(i, i + 90000);
  parts[MEM + 'stats:n'] = String(k);
  try { c.putAll(parts, 1800); } catch (e) {}
  return m;
}
function ageStats_(want) {   // the By Age column of the wanted reports: { Report ID: { band: [units, A, B, C, D, benefits, disbenefit, net cost, rated units] } }
  const s = db_().getSheetByName('ReportStats'), out = {}; if (!s || s.getLastRow() < 2) return out;
  const n = s.getLastRow() - 1, ids = s.getRange(2, 1, n, 1).getValues(), js = s.getRange(2, STAT_HEAD.length, n, 1).getValues();
  for (let i = 0; i < n; i++) if (want[ids[i][0]]) { try { out[ids[i][0]] = JSON.parse(js[i][0] || '{}'); } catch (e) {} }
  return out;
}
function statsReset_() { const c = CacheService.getScriptCache(); c.remove(MEM + 'stats:n'); c.put('dashv', String(Date.now()), 21600); }
function statUpsert_(rid, lines, years) {
  const s = db_().getSheetByName('ReportStats'); if (!s) return;
  const r = statRow_(rid, lines, years || equipYears_()), hit = rowsFor_('ReportStats', 1, rid)[0];
  if (hit) s.getRange(hit.row, 1, 1, r.length).setValues([r]); else append_('ReportStats', [r]);
  statsReset_();
}
const MONTHS_ = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
function pName_(p) { p = String(p || ''); return /^\d{4}-\d{2}/.test(p) ? MONTHS_[+p.slice(5, 7) - 1] + ' ' + p.slice(0, 4) : p; }
function dName_(d) { d = String(d || ''); return /^\d{4}-\d{2}-\d{2}/.test(d) ? MONTHS_[+d.slice(5, 7) - 1].slice(0, 3) + ' ' + (+d.slice(8, 10)) + ', ' + d.slice(0, 4) : d; }
function pct_(a, b) { return b ? Math.round(a / b * 1000) / 10 : 0; }
function sum_(o, s) { o.units += s[0]; o.A += s[1]; o.B += s[2]; o.C += s[3]; o.D += s[4]; o.idle += s[5]; o.down += s[6]; o.I += s[8] || 0; o.J += s[9] || 0; o.L += s[10] || 0; o.rated += s[11] || 0; o.n++; return o; }
function blank_(extra) { return Object.assign({ units: 0, A: 0, B: 0, C: 0, D: 0, idle: 0, down: 0, I: 0, J: 0, L: 0, rated: 0, n: 0 }, extra || {}); }
function bc_(I, J, L, rated, units) { return rated > 0 && rated >= units * 0.5 && J + L > 0 ? Math.round(I / (J + L) * 100) / 100 : null; }   // DO 134 benefit/cost ratio = benefits / (disbenefit + cost); given only when at least half of the unit lines carry a rental rate
function rates_(o) { const t = o.A + o.B + o.C + o.D; o.days = t; o.util = pct_(o.B, t); o.avail = pct_(o.A + o.B, t); o.bc = bc_(o.I, o.J, o.L, o.rated, o.units); return o; }
function md5_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(s)).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }

function getDashboard(token, scope) {
  const w = who_(token), offs = offices_();
  scope = scope || {}; const kind = scope.kind || 'office';
  if (kind === 'office' && !caps_(w, scope.office, offs).view) throw new Error('You cannot open this office.');
  const myRegions = w.m.filter(x => ['Approver', 'Validator'].indexOf(x.role) >= 0).map(x => (offs[x.office] || {}).region);
  if (kind === 'region' && !w.national && myRegions.indexOf(scope.region) < 0) throw new Error('You cannot open this region.');
  if (kind === 'nation' && !w.national) throw new Error('Only the Bureau of Equipment and national users can see every office.');
  const c = CacheService.getScriptCache(), key = MEM + 'dash:' + md5_([c.get('dashv') || '0', kind, scope.region || '', scope.office || '', scope.fleet || ''].join('|'));
  const hit = c.get(key); if (hit) return JSON.parse(hit);

  const st = stats_(), reps = reportList_(() => true);
  const inScope = r => kind === 'office' ? r['Office / Unit'] === scope.office && fl_(r) === (scope.office === BOE ? '' : String(scope.fleet || ''))
    : kind === 'region' ? (offs[r['Office / Unit']] || {}).region === scope.region : true;
  const list = [], byP = {}, fix = [];
  reps.forEach(r => {
    if (!inScope(r)) return;
    const s = st[r['Report ID']]; if (!s) return;
    if (s[7]) fix.push({ rid: r['Report ID'], office: r['Office / Unit'], fleet: fl_(r), region: (offs[r['Office / Unit']] || {}).region || '', period: r['Period'], bad: s[7] });
    if (!s[0]) return;
    const o = offs[r['Office / Unit']] || {};
    list.push({ rid: r['Report ID'], office: r['Office / Unit'], fleet: fl_(r), region: o.region || '', period: r['Period'], s });
    sum_(byP[r['Period']] || (byP[r['Period']] = blank_({ p: r['Period'] })), s);
  });
  const periods = Object.keys(byP).sort();
  if (!periods.length) { const empty = { kind, scope, none: true }; return empty; }
  const lp = latestP_(byP, kind);
  const li = periods.indexOf(lp), L = rates_(byP[lp]), P = li > 0 ? rates_(byP[periods[li - 1]]) : null;
  const trend = periods.slice(Math.max(0, li - 23), li + 1).map(p => rates_(byP[p]));
  const kpi = { period: lp, units: L.units, reports: L.n, util: L.util, avail: L.avail, down: L.down, idle: L.idle, days: { A: L.A, B: L.B, C: L.C, D: L.D }, bc: L.bc, ben: L.I, dis: L.J, cost: L.L, rated: L.rated,
    prev: P ? { period: P.p, util: P.util, avail: P.avail, down: P.down, idle: P.idle, units: P.units, bc: P.bc } : null };

  // who is expected to report, and who did for the latest month
  const units = [];
  Object.keys(offs).forEach(k => { const o = offs[k]; o.fleets.forEach(f => units.push({ office: o.office, fleet: f, region: o.region, cat: o.cat })); });
  const exp = units.filter(u => kind === 'nation' || (kind === 'region' && u.region === scope.region) || (kind === 'office' && u.office === scope.office && u.fleet === String(scope.fleet || '')));
  const latest = merge_(list.filter(x => x.period === lp)), filed = {};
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

  const actions = kind === 'office' ? officeActions_(w, scope, list, offs) : areaActions_(kind, scope, latest, missing, lp, P ? merge_(list.filter(x => x.period === P.p)) : []);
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
  const months = [...new Set(list.map(x => x.period))].sort().reverse().slice(0, 3);
  const acts = [], mine = list.filter(x => months.indexOf(x.period) >= 0).sort((a, b) => a.period < b.period ? 1 : -1), rids = mine.map(x => x.rid);
  // the report for the current reporting period
  const st = settings_(), cur = String(st['Reporting Period'] || Utilities.formatDate(new Date(), TZ, 'yyyy-MM'));
  const r = reportList_(x => x['Office / Unit'] === scope.office && fl_(x) === (scope.office === BOE ? '' : String(scope.fleet || '')) && x['Period'] === cur)[0];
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
  const pOf = {}; mine.forEach(x => { pOf[x.rid] = x.period; });   // by month, so the Bureau of Equipment's old CO and UPMO reports of one month count as one
  lines.forEach(v => { if (Math.max(n0_(v[2]), n0_(v[3]), n0_(v[4]), n0_(v[5])) > 31) return; const d = String(v[1]); (by[d] = by[d] || {})[pOf[v[0]]] = { A: n0_(v[2]), B: n0_(v[3]), C: n0_(v[4]), D: n0_(v[5]) }; });
  const per = months, year = +Utilities.formatDate(new Date(), TZ, 'yyyy');
  const idle = [], down = [], low = [];
  Object.keys(by).forEach(d => {
    const m = months.map(x => by[d][x]);
    if (months.length >= 3 && m.every(x => x && !x.B && x.D < DOWN_DAYS && x.A > 0)) idle.push(d);
    else if (months.length >= 2 && m[0] && m[1] && m[0].D >= DOWN_DAYS && m[1].D >= DOWN_DAYS) down.push(d);
    else if (months.length >= 3 && m.every(x => x)) { const b = m.reduce((t, x) => t + x.B, 0); if (b > 0 && b <= 15) low.push(d); }
  });
  const want = {}; idle.concat(down, low).forEach(d => want[d] = 1);
  const eq = Object.keys(want).length ? equipMap_({ dpcn: want }).m : {};
  const row = d => { const u = eq[d] || {}; return { dpcn: d, desc: u.desc || '', make: u.make || '', plate: u.plate || '', year: u.year || '', age: u.year ? year - u.year : '',
    m: months.map(x => ({ p: x, B: (by[d][x] || {}).B || 0, D: (by[d][x] || {}).D || 0 })) }; };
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


/* ------------------------------------------------------------------ where each office is, for the Home map (PGD only) */
// Every reporting office gets one point on the map, all of it worked out from the PGD:
//   1. 'DPWH DEOs' tab, DEO Latitude and DEO Longitude, when they are filled in (the exact spot; it wins)
//   2. the centre of the district's own border in the 'DPWH DEOs Borders' tab (largest piece of land, outer ring)
//   3. an office with no border (regional offices, the Bureau of Equipment): beside the district or districts named in its PGD address
const GEO = { deos: 'DPWH DEOs', borders: 'DPWH DEOs Borders', places: 'Philippine Geographic Database PGD', name: 'District Engineering Office (DEO)' };
const GEO_SKIP = { north: 1, south: 1, east: 1, west: 1, northern: 1, southern: 1, eastern: 1, western: 1, metro: 1, city: 1, norte: 1, oriental: 1, occidental: 1, island: 1, province: 1 };
function okLL_(a, o) { return a === +a && o === +o && a >= 4 && a <= 22 && o >= 116 && o <= 128; }
function inRing_(lat, lng, R) {   // is the point inside the border ring? R: [[lat, lng], ...]
  let inside = false;
  for (let i = 0, j = R.length - 1; i < R.length; j = i++) {
    const a = R[i], b = R[j];
    if ((a[0] > lat) !== (b[0] > lat) && lng < (b[1] - a[1]) * (lat - a[0]) / (b[0] - a[0]) + a[1]) inside = !inside;
  }
  return inside;
}
function ringCentre_(R) {   // a point inside the ring: its centre of area, or the middle of its widest stretch at that latitude when the centre of area falls outside (hooked districts)
  const y0 = R[0][0], x0 = R[0][1]; let a = 0, cx = 0, cy = 0, sy = 0, sx = 0;
  for (let i = 0, n = R.length; i < n; i++) {
    const p = R[i], q = R[(i + 1) % n], px = p[1] - x0, py = p[0] - y0, qx = q[1] - x0, qy = q[0] - y0, f = px * qy - qx * py;
    a += f; cx += (px + qx) * f; cy += (py + qy) * f; sy += p[0]; sx += p[1];
  }
  let lat = a ? y0 + cy / (3 * a) : sy / R.length, lng = a ? x0 + cx / (3 * a) : sx / R.length;
  if (!inRing_(lat, lng, R)) {
    const xs = [];
    for (let i = 0, j = R.length - 1; i < R.length; j = i++) { const p = R[i], q = R[j]; if ((p[0] > lat) !== (q[0] > lat)) xs.push((q[1] - p[1]) * (lat - p[0]) / (q[0] - p[0]) + p[1]); }
    xs.sort((m, n) => m - n); let best = 0;
    for (let i = 0; i + 1 < xs.length; i += 2) if (xs[i + 1] - xs[i] > best) { best = xs[i + 1] - xs[i]; lng = (xs[i] + xs[i + 1]) / 2; }
  }
  return [Math.round(lat * 1e5) / 1e5, Math.round(lng * 1e5) / 1e5];
}
function plain_(s) { return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim(); }
function deoBase_(name) { return String(name || '').replace(/\s*(Sub-)?District Engineering Office\s*$/i, '').replace(/\s+\d+(st|nd|rd|th)$/i, '').trim(); }
function nearby_(address, region, deos) {   // the districts an address points to; deos: [{ name, region, base }]
  const S = ' ' + plain_(address) + ' ';
  const score = d => {
    const b = plain_(d.base); if (!b) return 0;
    if (S.indexOf(' ' + b + ' ') >= 0) return 100 + b.length;   // the whole name is in the address: "Iloilo City", "La Union"
    let best = 0;
    b.split(' ').forEach(t => { if (t.length >= 4 && !GEO_SKIP[t] && S.indexOf(' ' + t + ' ') >= 0) best = Math.max(best, t.length); });   // one word of it: "Manila" for North Manila
    return best;
  };
  const pick = list => { let top = 0, out = []; list.forEach(d => { const s = score(d); if (!s) return; if (s > top) { top = s; out = [d]; } else if (s === top) out.push(d); }); return { top, out }; };
  const own = pick(deos.filter(d => d.region === region)), all = pick(deos);
  return (all.top > 100 && all.top > own.top) || !own.top ? all.out : own.out;   // an office that sits in another region's city (MIMAROPA in Quezon City) follows its address
}
function borderCentres_() {   // { district: [lat, lng] } from the PGD border points; kept in the script's properties and read again only when the Borders tab changes
  const P = PropertiesService.getScriptProperties(), all = P.getProperties();
  const pgd = SpreadsheetApp.openById(settings_()['PGD Spreadsheet ID']), bs = pgd.getSheetByName(GEO.borders);
  const sig = bs ? String(bs.getLastRow()) : '0';
  if (all['geo:sig'] === sig && +all['geo:n']) {
    let js = ''; for (let i = 0; i < +all['geo:n']; i++) js += all['geo:' + i] || '';
    try { return JSON.parse(js); } catch (e) {}
  }
  const centre = {};
  if (bs && bs.getLastRow() > 1) {
    const n = bs.getLastRow() - 1, h = bs.getRange(1, 1, 1, bs.getLastColumn()).getDisplayValues()[0].map(x => String(x).trim()), I = k => h.indexOf(k);
    const cN = I(GEO.name), cP = I('Piece'), cR = I('Ring'), cA = I('Latitude'), cO = I('Longitude'), rings = {};
    if (cN < 0 || cA < 0 || cO < 0) throw new Error('The PGD tab "' + GEO.borders + '" needs the columns ' + GEO.name + ', Piece, Ring, Latitude and Longitude.');
    for (let r0 = 0; r0 < n; r0 += 40000) {
      bs.getRange(r0 + 2, 1, Math.min(40000, n - r0), h.length).getValues().forEach(r => {
        if ((cP >= 0 && +r[cP] !== 1) || (cR >= 0 && +r[cR] !== 1)) return;   // the largest piece of land, outer border only
        const a = +r[cA], o = +r[cO]; if (!okLL_(a, o)) return;
        const k = String(r[cN]).trim(); (rings[k] = rings[k] || []).push([a, o]);
      });
    }
    Object.keys(rings).forEach(k => { if (rings[k].length > 2) centre[k] = ringCentre_(rings[k]); });
  }
  const js = JSON.stringify(centre), put = { 'geo:sig': sig, 'geo:at': now_() }; let k = 0;
  for (let i = 0; i < js.length; i += 8000) put['geo:' + k++] = js.slice(i, i + 8000);
  put['geo:n'] = String(k);
  try { P.setProperties(put); } catch (e) {}
  return centre;
}
function buildOfficePoints() {   // run from the editor to read the PGD borders again right away
  PropertiesService.getScriptProperties().deleteProperty('geo:sig'); CacheService.getScriptCache().remove('geo:pts');
  const p = officePoints_(), n = Object.keys(p).length; Logger.log(n + ' offices placed on the map from the PGD'); return n;
}
function officePoints_() {   // { office: [lat, lng, how] }; how: pgd = the PGD's own latitude and longitude · area = centre of its district · near = beside the district in its address · region = middle of its region
  const c = CacheService.getScriptCache(), hit = c.get('geo:pts'); if (hit) return JSON.parse(hit);
  const out = {}, offs = offices_(), centre = borderCentres_();
  const pgd = SpreadsheetApp.openById(settings_()['PGD Spreadsheet ID']), ds = pgd.getSheetByName(GEO.deos), deos = [], addr = {};
  if (ds) {
    const v = ds.getDataRange().getDisplayValues(), hi = v.findIndex(r => r.indexOf(GEO.name) >= 0), h = v[hi] || [], I = k => h.indexOf(k);
    v.slice(hi + 1).forEach(r => {
      const name = String(r[I(GEO.name)] || '').trim(); if (!name) return;
      const a = parseFloat(r[I('DEO Latitude')]), o = parseFloat(r[I('DEO Longitude')]);
      addr[name] = r[I('DEO Address')] || '';
      if (okLL_(a, o)) out[name] = [a, o, 'pgd'];
      if (/District Engineering Office\s*$/i.test(name)) deos.push({ name, region: r[I('Region Abbreviation')], base: deoBase_(name) });
    });
  }
  deos.forEach(d => { if (!out[d.name] && centre[d.name]) out[d.name] = [centre[d.name][0], centre[d.name][1], 'area']; });
  const placed = deos.filter(d => out[d.name]), mean = (list, how) => { let a = 0, o = 0; list.forEach(d => { a += out[d.name][0]; o += out[d.name][1]; }); return [Math.round(a / list.length * 1e5) / 1e5, Math.round(o / list.length * 1e5) / 1e5, how]; };
  let places = null;
  Object.keys(offs).forEach(k => {
    if (out[k]) return;
    const o = offs[k], rg = o.region === 'CO' ? 'NCR' : o.region, where = (addr[k] || '') + ' ' + (o.loc || '');
    let near = nearby_(where, rg, placed);
    if (!near.length) {   // no district is named in the address: find its city in the PGD place list and use the districts of that province
      if (!places) { places = []; try { const ps = pgd.getSheetByName(GEO.places), pv = ps.getRange(1, 1, ps.getLastRow(), 8).getDisplayValues(), ph = pv.shift(), J = x => ph.indexOf(x), seen = {};
        pv.forEach(r => { const key = r[J('Region Abbreviation')] + '|' + r[J('Province')] + '|' + r[J('City/Municipality')]; if (!seen[key]) { seen[key] = 1; places.push({ region: r[J('Region Abbreviation')] === 'IV-B' ? 'MIMAROPA' : r[J('Region Abbreviation')], province: r[J('Province')], city: plain_(r[J('City/Municipality')]) }); } }); } catch (e) {} }
      const S = ' ' + plain_(where) + ' ', hitP = places.filter(p => p.region === rg && p.city.length >= 4 && S.indexOf(' ' + p.city + ' ') >= 0).sort((a, b) => b.city.length - a.city.length)[0];
      if (hitP) near = nearby_(hitP.province, rg, placed);
    }
    if (near.length) { out[k] = mean(near, 'near'); return; }
    const mine = placed.filter(d => d.region === rg);
    if (mine.length) out[k] = mean(mine, 'region');
  });
  try { c.put('geo:pts', JSON.stringify(out), 21600); } catch (e) {}
  return out;
}
function officeBorder_(office) {   // the outline of one district (largest piece), thinned to about 240 points, for the map of a single office
  const c = CacheService.getScriptCache(), key = 'geo:b:' + md5_(office), hit = c.get(key); if (hit) return JSON.parse(hit);
  let pts = [];
  try {
    const rows = gviz_(GEO.borders, "select C, D, F, G where B = '" + String(office).replace(/\\/g, '').replace(/'/g, "\\'") + "'", settings_()['PGD Spreadsheet ID'])
      .filter(r => +r[0] === 1 && +r[1] === 1 && okLL_(+r[2], +r[3]));   // the largest piece of land, outer border
    const step = Math.max(1, Math.ceil(rows.length / 240));
    pts = rows.filter((r, i) => i % step === 0).map(r => [Math.round(+r[2] * 1e4) / 1e4, Math.round(+r[3] * 1e4) / 1e4]);
  } catch (e) {}
  try { c.put(key, JSON.stringify(pts), 21600); } catch (e) {}
  return pts;
}

/* ------------------------------------------------------------------ Home: the fleet at a glance (map, age of units, offices) */
function addM_(p, n) { const d = new Date(+p.slice(0, 4), +p.slice(5, 7) - 1 + n, 1); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2); }
function latestP_(byP, kind) {   // the month the figures stand on: for one office its newest report; for an area the newest month most offices have filed (a month still coming in would look like a drop)
  const periods = Object.keys(byP).sort(); if (!periods.length) return '';
  let lp = periods[periods.length - 1];
  if (kind !== 'office') { const recent = periods.slice(-12), top = Math.max.apply(null, recent.map(p => byP[p].n)); lp = recent.filter(p => byP[p].n >= top * 0.6).pop() || lp; }
  return lp;
}
function corr_(xs, ys) {   // Pearson's r, two decimals; null under 8 pairs
  const n = xs.length; if (n < 8) return null;
  let sx = 0, sy = 0; for (let i = 0; i < n; i++) { sx += xs[i]; sy += ys[i]; }
  const mx = sx / n, my = sy / n; let a = 0, b = 0, c = 0;
  for (let i = 0; i < n; i++) { const dx = xs[i] - mx, dy = ys[i] - my; a += dx * dy; b += dx * dx; c += dy * dy; }
  return b && c ? Math.round(a / Math.sqrt(b * c) * 100) / 100 : null;
}
function typesOf_(reg) {   // the units on one office's register by equipment type, largest first
  const names = {}; try { sh_('EquipTypes').getDataRange().getValues().slice(1).forEach(r => { names[String(r[0]).toUpperCase()] = r[1]; }); } catch (e) {}
  const by = {}; Object.keys(reg).forEach(d => { const u = reg[d], k = String(u.type || '').trim().toUpperCase() || '(no type)'; const g = by[k] || (by[k] = { code: k, name: names[k] || u.desc || '', n: 0 }); g.n++; });
  return Object.keys(by).map(k => by[k]).sort((a, b) => b.n - a.n);
}
function getGlance(token, scope) {
  const w = who_(token), offs = offices_();
  scope = scope || {}; const kind = scope.kind || 'office';
  if (kind === 'office' && !caps_(w, scope.office, offs).view) throw new Error('You cannot open this office.');
  const myRegions = w.m.filter(x => ['Approver', 'Validator'].indexOf(x.role) >= 0).map(x => (offs[x.office] || {}).region);
  if (kind === 'region' && !w.national && myRegions.indexOf(scope.region) < 0) throw new Error('You cannot open this region.');
  if (kind === 'nation' && !w.national) throw new Error('Only the Bureau of Equipment and national users can see every office.');
  const c = CacheService.getScriptCache(), key = MEM + 'glance:' + md5_([c.get('dashv') || '0', kind, scope.region || '', scope.office || '', scope.fleet || ''].join('|'));
  const hit = c.get(key); if (hit) return JSON.parse(hit);

  const inScope = o => kind === 'office' ? o === scope.office : kind === 'region' ? (offs[o] || {}).region === scope.region : true;
  let st = {}; try { st = stats_(); } catch (e) {}
  const rows = [], byP = {}, filed = {};
  reportList_(r => inScope(r['Office / Unit'])).forEach(r => {
    const s = st[r['Report ID']]; if (!s || !s[0]) return;
    const x = { rid: r['Report ID'], office: r['Office / Unit'], period: r['Period'], s }; rows.push(x);
    sum_(byP[x.period] || (byP[x.period] = blank_({ p: x.period })), s);
    (filed[x.period] || (filed[x.period] = {}))[x.office] = 1;
  });
  const lp = latestP_(byP, kind), from = lp ? addM_(lp, -11) : '';

  // the map: every office in view, where it is (PGD), the units on its register and its newest figures of the last 12 months
  let pts = {}; try { pts = officePoints_(); } catch (e) {}
  const fs = fleetSum_(), newest = {}, ever = {}, win = {}, perOff = {}, SUMF = ['units', 'A', 'B', 'C', 'D', 'idle', 'down', 'I', 'J', 'L', 'rated'];
  rows.forEach(x => {
    if (!ever[x.office] || x.period > ever[x.office]) ever[x.office] = x.period;
    if (!lp || x.period < from) return;
    const po = perOff[x.office] || (perOff[x.office] = {});
    sum_(po[x.period] || (po[x.period] = blank_({ p: x.period })), x.s);   // the Bureau's old CO and UPMO reports of one month count together
  });
  Object.keys(perOff).forEach(o => {   // each office stands on its own last 12 monthly reports (an office that filed later months than the others is not left blank)
    const ps = Object.keys(perOff[o]).sort().slice(-12), W = blank_({ months: ps.length, from: ps[0], to: ps[ps.length - 1] });
    ps.forEach(p => { SUMF.forEach(f => { W[f] += perOff[o][p][f]; }); });
    win[o] = W; newest[o] = perOff[o][ps[ps.length - 1]];
  });
  const mine = Object.keys(offs).map(k => offs[k]).filter(o => inScope(o.office)); let placed = 0, onMap = 0;
  const offices = mine.map(o => {
    const pt = pts[o.office], L = newest[o.office] ? rates_(newest[o.office]) : null, W = win[o.office] ? rates_(win[o.office]) : null, n = fs.byOffice[o.office] || 0;
    placed += n; if (pt) onMap++;
    return { o: o.office, r: o.region, c: o.cat, ll: pt ? [pt[0], pt[1]] : null, how: pt ? pt[2] : '', n, last: ever[o.office] || '', cur: lp && ever[o.office] >= lp ? 1 : 0,
      f: L ? { p: L.p, units: L.units, util: L.util, avail: L.avail, down: L.down, idle: L.idle, bc: L.bc } : null,
      w: W ? { months: W.months, from: W.from, to: W.to, units: Math.round(W.units / W.months), util: W.util, avail: W.avail, bc: W.bc } : null };
  });
  const fleet = { total: kind === 'nation' ? fs.total : placed, placed, offices: mine.length, onMap, withUnits: offices.filter(x => x.n > 0).length };
  const regions = [];   // region by region from the same office figures: days are added up first, then the rates are taken
  if (kind !== 'office') {
    const rg = {};
    mine.forEach(o => { const k = o.region || '?', g = rg[k] || (rg[k] = blank_({ k, reg: 0, offices: 0, filed: 0, any: 0 }));
      g.reg += fs.byOffice[o.office] || 0; g.offices++; if (lp && ever[o.office] >= lp) g.filed++;
      const W = win[o.office]; if (W) { g.any++; SUMF.forEach(f => { g[f] += W[f]; }); } });
    Object.keys(rg).forEach(k => { const g = rates_(rg[k]); regions.push({ k, n: g.reg, offices: g.offices, filed: g.filed, any: g.any, util: g.any ? g.util : null, avail: g.any ? g.avail : null, bc: g.any ? g.bc : null }); });
  }

  // field positions logged by inspectors (newest per unit or dredger)
  const field = [];
  try {
    const seen = {};
    inspRows_(r => !r['Undone At'] && r['Latitude'] !== '' && r['Longitude'] !== '' && inScope(r['Office / Unit'])).sort((a, b) => a['Inspected At'] < b['Inspected At'] ? 1 : -1).forEach(r => {
      const k = r['Equipment Kind'] + '|' + r['Equipment ID']; if (seen[k] || field.length >= 400 || !okLL_(+r['Latitude'], +r['Longitude'])) return; seen[k] = 1;
      field.push({ id: r['Inspection ID'], k: r['Equipment Kind'], eq: r['Equipment ID'], ll: [+r['Latitude'], +r['Longitude']], site: r['Site / Location'], st: r['Status'], at: r['Inspected At'], o: r['Office / Unit'] });
    });
  } catch (e) {}

  // months on record: how many offices filed each month, and their units
  const months = Object.keys(byP).sort().map(p => { const g = rates_(byP[p]); return { p, n: Object.keys(filed[p]).length, units: g.units, util: g.util, avail: g.avail, bc: g.bc, down: g.down, idle: g.idle }; });
  const out = { kind, scope, period: lp, from, asOf: now_(), fleet, offices, regions, field, months, expected: mine.length, downDays: DOWN_DAYS };
  if (kind === 'office') { const o = offs[scope.office]; if (o && o.cat === 'District Engineering Office') { try { out.border = officeBorder_(scope.office); } catch (e) {} } }
  if (!lp) {
    if (kind === 'office') { try { out.types = typesOf_(equipMap_({ dpcn: {}, office: scope.office }).reg); } catch (e) {} }
    try { c.put(key, JSON.stringify(out), 600); } catch (e) {} return out;
  }

  // age of unit against repair time and return, over the same 12 months (DO 134 bands)
  const inWin = rows.filter(x => x.period >= from && x.period <= lp), want = {}, wantNow = {};
  inWin.forEach(x => { want[x.rid] = 1; if (x.period === lp) wantNow[x.rid] = 1; });
  const ag = ageStats_(want), sums = {}, now = {};
  Object.keys(ag).forEach(rid => { Object.keys(ag[rid]).forEach(b => {
    const g = sums[b] || (sums[b] = [0, 0, 0, 0, 0, 0, 0, 0, 0]); ag[rid][b].forEach((v, i) => { g[i] += +v || 0; });
    if (wantNow[rid]) now[b] = (now[b] || 0) + (+ag[rid][b][0] || 0);
  }); });
  const bands = AGE_BANDS.map(b => { const g = sums[String(b[0])] || [0, 0, 0, 0, 0, 0, 0, 0, 0], t = g[1] + g[2] + g[3] + g[4];
    return { k: String(b[0]), label: b[1], units: now[String(b[0])] || 0, lines: g[0], util: pct_(g[2], t), avail: pct_(g[1] + g[2], t), repair: pct_(g[3] + g[4], t), bc: bc_(g[5], g[6], g[7], g[8], g[0]) }; });
  out.age = { bands, unknown: now['?'] || 0, known: bands.reduce((t, b) => t + b.units, 0), r: null };

  // unit by unit: does repair time go with age? (one grouped query; for one office the units themselves come back for its chart)
  try {
    const q = s => String(s).replace(/\\/g, '').replace(/'/g, "\\'");
    const where = kind === 'office' ? '(' + inWin.map(x => "A = '" + q(x.rid) + "'").join(' or ') + ')'
      : "A >= '" + from + "' and A < '" + addM_(lp, 1) + "'" + (kind === 'region' ? ' and (' + mine.map(o => "A contains ' " + q(o.office) + "'").join(' or ') + ')' : '');
    const us = inWin.length ? gviz_('UnitMonth', 'select B, sum(C), sum(D), sum(E), sum(F), count(A) where ' + where + ' and ' + OK_DAYS + ' group by B') : [];
    const years = equipYears_(), py = +lp.slice(0, 4), xa = [], yr = [], yu = [], pick = [];
    us.forEach(v => { const A = +v[1] || 0, B = +v[2] || 0, C = +v[3] || 0, D = +v[4] || 0, t = A + B + C + D, y = years[String(v[0])], age = y ? py - y : null;
      if (!t) return;
      const u = { id: String(v[0]), age: age != null && age >= 0 && age <= 80 ? age : null, util: pct_(B, t), repair: pct_(C + D, t), months: +v[5] || 0 };
      if (u.age != null) { xa.push(u.age); yr.push(u.repair); yu.push(u.util); }
      pick.push(u); });
    out.age.r = { n: xa.length, repair: corr_(xa, yr), util: corr_(xa, yu) };
    if (kind === 'office') {
      const want2 = { dpcn: {}, office: scope.office }; pick.forEach(u => { want2.dpcn[u.id] = 1; }); const em = equipMap_(want2), eq = em.m;
      out.types = typesOf_(em.reg);
      out.units = pick.slice(0, 600).map(u => { const e = eq[u.id] || {}; return Object.assign(u, { type: e.type || '', desc: e.desc || '', year: e.year || '' }); });
    }
  } catch (e) { out.note = 'Unit by unit figures could not be read just now.'; }
  if (kind === 'office' && !out.types) { try { out.types = typesOf_(equipMap_({ dpcn: {}, office: scope.office }).reg); } catch (e) {} }

  try { c.put(key, JSON.stringify(out), 600); } catch (e) {}
  return out;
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

function getUnitList(token, q) {   // Equipment screen: the units of one type or one status on the register (nationwide, or one office)
  const w = who_(token), offs = offices_(); q = q || {};
  if (q.office) { if (!caps_(w, q.office, offs).view) throw new Error('You cannot open this office.'); }
  else if (!w.national) throw new Error('Only the Bureau of Equipment and national users can see every office.');
  const t = table_('Equipment'), I = t.ix, want = q.type !== undefined ? String(q.type).toUpperCase() : null, ws = q.status !== undefined ? String(q.status) : null;
  const text = String(q.text || '').trim().toLowerCase(), limit = Math.min(+q.limit || 300, 500), units = [], byRegion = {};
  let total = 0;
  t.rows.forEach(r => {
    const off = String(r[I['Office / Unit']] || '');
    if (q.office && off !== q.office) return;
    const ty = String(r[I['Type Code']] || '').trim().toUpperCase() || '(NO TYPE)', st = String(r[I['Status']] || '').trim() || 'On the register';
    if (want !== null && ty !== want) return;
    if (ws !== null && st !== ws) return;
    const u = { dpcn: String(r[I['DPCN']]), type: String(r[I['Type Code']] || ''), desc: r[I['Description']] || '', make: r[I['Make and Model']] || '', plate: r[I['Plate No.']] || '',
      year: year_(r[I['Model Year']]) || year_(r[I['Date Acquired']]) || '', status: r[I['Status']] || '', office: off };
    if (text && (u.dpcn + ' ' + u.desc + ' ' + u.make + ' ' + u.plate + ' ' + off).toLowerCase().indexOf(text) < 0) return;
    total++; const rg = (offs[off] || {}).region || 'Other'; byRegion[rg] = (byRegion[rg] || 0) + 1;
    if (units.length < limit) units.push(u);
  });
  return { total, units, byRegion, limit };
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
  const t = DR_TABS[name] || IN_TABS[name] || {}, v = s.getRange(1, 1, s.getLastRow(), s.getLastColumn()).getValues(), h = v.shift().map(String);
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

/* ------------------------------------------------------------------ dredging reports: the monthly forms a dredge submits to the BOE
   DO 7 s2016 Encl. 3 (Monthly Dredging Output and Operational Status Report, Daily Dredging Operations Log, Daily Safety and
   Maintenance Check, Dredge Fuel Delivery and Consumption, Fuel and Other Supplies Delivery Log), DO 27 s2022 Annex I (Monthly
   Maintenance Accomplishment Report) and DO 31 s2023 Annex G (CM Monthly Accomplishment Report). One row per dredge and month;
   the figures the BOE totals are columns, every form's entries are in the Data (JSON) column. */
const DREP_TAB = 'DredgeReports';
const DREP_HEAD = ['Report ID', 'Dredger ID', 'Dredge Name', 'Office / Unit', 'Period', 'Project', 'Status', 'Dredging Days', 'Dredging Hours', 'Volume Dredged (cu.m)', 'Advance (m)', 'Fuel Used (L)',
  'Prepared By', 'Updated At', 'Submitted By', 'Submitted At', 'Received By', 'Received At', 'Remarks', 'Data (JSON)'];
const DREP_KEEP = 50000;   // a sheet cell holds 50,000 characters
function drepTab_() {
  let s = db_().getSheetByName(DREP_TAB);
  if (s) return s;
  s = db_().insertSheet(DREP_TAB);
  s.getRange(1, 1, 1, DREP_HEAD.length).setValues([DREP_HEAD]).setFontWeight('bold');
  s.setFrozenRows(1); s.getRange('A:Z').setNumberFormat('@'); s.setColumnWidth(DREP_HEAD.length, 160);
  try {
    const rd = sh_('README'), v = rd.getDataRange().getValues(), col0 = v.map(r => String(r[0]));
    if (col0.indexOf(DREP_TAB) < 0) {
      const after = Math.max(col0.indexOf('DredgerStatusChanges'), 1) + 1;
      rd.insertRowsAfter(after, 1);
      rd.getRange(after, 1, 1, 5).copyFormatToRange(rd, 1, 5, after + 1, after + 1);
      rd.getRange(after + 1, 1, 1, 5).setValues([[DREP_TAB, 'One dredge\'s monthly dredging reports (DO 7 s2016 forms, DO 27 s2022 Annex I, DO 31 s2023 Annex G): key figures in columns, every entry in Data (JSON)', 'Report ID (Period + Dredger ID)', 'Dredger ID → Dredgers; Office / Unit → PGD', '=COUNTA(' + DREP_TAB + '!A2:A)']]);
    }
  } catch (e) { Logger.log('README not updated: ' + e.message); }
  return s;
}
function drepRows_() {
  const s = db_().getSheetByName(DREP_TAB);
  if (!s || s.getLastRow() < 2) return [];
  const v = s.getRange(1, 1, s.getLastRow(), s.getLastColumn()).getDisplayValues(), h = v[0];
  return v.slice(1).map((r, i) => Object.assign(obj_(h, r), { _row: i + 2 })).filter(r => r['Report ID']);
}
const drepKey_ = p => String(p.dredgerId || '').trim() || ('NAME:' + String(p.name || '').trim());
const drepId_ = (key, period) => period + ' ' + key;
function drepCaps_(w, office) {
  const c = caps_(w, office);
  return { view: c.view || w.boe, edit: w.boe || c.prepare || c.approve || c.manage, receive: w.boe };
}
function drepBrief_(r) {
  return { id: r['Report ID'], key: r['Dredger ID'] || ('NAME:' + r['Dredge Name']), name: r['Dredge Name'], office: r['Office / Unit'], period: r['Period'], project: r['Project'], status: r['Status'],
    days: n0_(r['Dredging Days']), hours: n0_(r['Dredging Hours']), volume: n0_(r['Volume Dredged (cu.m)']), advance: n0_(r['Advance (m)']), fuel: n0_(r['Fuel Used (L)']),
    preparedBy: r['Prepared By'], updatedAt: r['Updated At'], submittedBy: r['Submitted By'], submittedAt: r['Submitted At'], receivedBy: r['Received By'], receivedAt: r['Received At'], remarks: r['Remarks'] };
}
function getDredgeReports(token, office) {   // the list: one office's dredging reports (national users: every office when office is '')
  const w = who_(token), mine = {};
  w.m.forEach(x => { mine[x.office] = 1; });
  return drepRows_().filter(r => office ? r['Office / Unit'] === office : (w.national || mine[r['Office / Unit']]))
    .filter(r => w.national || mine[r['Office / Unit']] || caps_(w, r['Office / Unit']).view)
    .map(drepBrief_).sort((a, b) => a.period < b.period ? 1 : a.period > b.period ? -1 : (a.name < b.name ? -1 : 1));
}
function getDredgeReport(token, key, period, office) {
  const w = who_(token);
  if (!/^\d{4}-\d{2}$/.test(String(period || ''))) throw new Error('Choose a month');
  const all = drepRows_(), mine = all.filter(r => (r['Dredger ID'] || ('NAME:' + r['Dredge Name'])) === key);
  const row = mine.find(r => r['Period'] === period) || null;
  const off = row ? row['Office / Unit'] : office;
  const cp = drepCaps_(w, off);
  if (!cp.view) throw new Error('You cannot open the reports of ' + off);
  let data = null;
  if (row) { try { data = JSON.parse(row['Data (JSON)'] || '{}'); } catch (e) { data = {}; } }
  const proj = String(row ? row['Project'] : '').trim().toLowerCase();
  const earlier = mine.filter(r => r['Period'] < period).sort((a, b) => a['Period'] < b['Period'] ? -1 : 1);
  const last = earlier[earlier.length - 1] || null;
  let lastData = null; if (last) { try { lastData = JSON.parse(last['Data (JSON)'] || '{}'); } catch (e) { lastData = {}; } }
  const pj = proj || String(last ? last['Project'] : '').trim().toLowerCase();
  const prev = { days: 0, hours: 0, volume: 0, advance: 0, months: 0 };
  earlier.filter(r => pj && String(r['Project']).trim().toLowerCase() === pj).forEach(r => { prev.days += n0_(r['Dredging Days']); prev.hours += n0_(r['Dredging Hours']); prev.volume += n0_(r['Volume Dredged (cu.m)']); prev.advance += n0_(r['Advance (m)']); prev.months++; });
  const o = offices_()[off] || {};
  return { rep: row ? drepBrief_(row) : null, data, prev, prevProject: pj, last: last ? { period: last['Period'], project: last['Project'], data: lastData } : null,
    office: { office: off, region: o.region || '', cat: o.cat || '', loc: o.loc || '', head: o.head || '', headPos: o.headPos || '' },
    canEdit: cp.edit && (!row || ['Draft', 'Returned', 'Submitted'].indexOf(row['Status']) >= 0 && (row['Status'] !== 'Submitted' || w.boe)), canReceive: cp.receive, me: signer_(w) };
}
function saveDredgeReport(token, p, action, remarks) {   // action: save | submit | receive | return
  const w = who_(token);
  action = action || 'save';
  const key = drepKey_(p), period = String(p.period || '');
  if (!/^\d{4}-\d{2}$/.test(period)) throw new Error('Choose a month');
  if (key === 'NAME:') throw new Error('Choose a dredge or type its name');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const s = drepTab_(), all = drepRows_(), row = all.find(r => r['Report ID'] === drepId_(key, period));
    const office = row ? row['Office / Unit'] : String(p.office || '');
    if (!office) throw new Error('Choose the office of this dredge');
    const cp = drepCaps_(w, office), st = row ? row['Status'] : 'Draft', at = now_(), by = signer_(w);
    let status = st;
    if (action === 'receive' || action === 'return') {
      if (!cp.receive) throw new Error('Only the Bureau of Equipment receives dredging reports');
      if (!row || st !== 'Submitted') throw new Error('Only a submitted report can be ' + (action === 'receive' ? 'received' : 'returned'));
      if (action === 'return' && !String(remarks || '').trim()) throw new Error('Say what needs fixing');
      status = action === 'receive' ? 'Received' : 'Returned';
      const v = s.getRange(row._row, 1, 1, DREP_HEAD.length).getValues()[0];
      v[DREP_HEAD.indexOf('Status')] = status; v[DREP_HEAD.indexOf('Received By')] = action === 'receive' ? by : ''; v[DREP_HEAD.indexOf('Received At')] = action === 'receive' ? at : '';
      v[DREP_HEAD.indexOf('Remarks')] = action === 'return' ? String(remarks).trim() : v[DREP_HEAD.indexOf('Remarks')];
      s.getRange(row._row, 1, 1, DREP_HEAD.length).setValues([v]);
      audit_(w.email, drepId_(key, period), action === 'receive' ? 'Dredging report received' : 'Dredging report returned', remarks || '');
      return { status };
    }
    if (!cp.edit) throw new Error('You cannot edit the dredging reports of ' + office);
    if (row && st === 'Received') throw new Error('This report was received by the BOE; it can no longer be changed');
    if (row && st === 'Submitted' && !w.boe) throw new Error('This report was submitted; ask the BOE to return it if it needs changes');
    const json = JSON.stringify(p.data || {});
    if (json.length > DREP_KEEP) throw new Error('This report is too long to save (' + json.length + ' characters); shorten the activities and remarks');
    const f = p.figures || {}, r2 = x => Math.round(n0_(x) * 100) / 100;
    if (action === 'submit') status = 'Submitted'; else if (!row) status = 'Draft'; else if (st === 'Returned') status = 'Returned';
    const old = row ? obj_(DREP_HEAD, s.getRange(row._row, 1, 1, DREP_HEAD.length).getValues()[0]) : {};
    const v = [drepId_(key, period), String(p.dredgerId || ''), String(p.name || '').trim(), office, period, String(p.project || '').trim(), status,
      r2(f.days), r2(f.hours), r2(f.volume), r2(f.advance), r2(f.fuel), by, at,
      action === 'submit' ? by : (old['Submitted By'] || ''), action === 'submit' ? at : (old['Submitted At'] || ''), old['Received By'] || '', old['Received At'] || '', action === 'submit' ? '' : (old['Remarks'] || ''), json];
    if (row) s.getRange(row._row, 1, 1, v.length).setValues([v]); else append_(DREP_TAB, [v]);
    audit_(w.email, v[0], action === 'submit' ? 'Dredging report submitted' : 'Dredging report saved', '');
    if (action === 'submit') {
      try { const to = (settings_()['Admin Emails'] || '').split(/[,;\s]+/).filter(String);
        if (to.length) mail_(to.join(','), 'eFleet: dredging report submitted, ' + v[2] + ' (' + pName_(period) + ')', '<p>' + esc_(office) + ' submitted the monthly dredging reports of <b>' + esc_(v[2]) + '</b> for ' + pName_(period) + '.</p><p>Open eFleet, Reports, Dredging reports, to receive or return them.</p>');
      } catch (e) { Logger.log('mail: ' + e.message); }
    }
    return { status, updatedAt: at, id: v[0] };
  } finally { lock.releaseLock(); }
}
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]); }

/* ------------------------------------------------------------------ inspectors: field sub-users with a username and PIN, and their field updates */
const IN_TABS = {
  Inspectors: { key: ['Inspector ID'], link: ['Office / Unit'], time: ['PIN Set At', 'Added At', 'Last Sign-in'], head: ['Inspector ID', 'Username', 'Full Name', 'Position', 'Mobile', 'Office / Unit', 'PIN Hash', 'PIN Set At', 'Must Change PIN', 'Active', 'Added By', 'Added At', 'Last Sign-in'] },
  Inspections: { key: ['Inspection ID'], link: ['Equipment ID', 'Office / Unit', 'Inspector ID'], time: ['Inspected At', 'Undone At'], head: ['Inspection ID', 'Equipment Kind', 'Equipment ID', 'Office / Unit', 'Inspector ID', 'Inspected At', 'Latitude', 'Longitude', 'Accuracy (m)', 'Site / Location', 'Status', 'Physical Condition', 'Defects Found', 'Reading Type', 'Reading', 'Remarks', 'Photos', 'Changes Made', 'Recorded At', 'Undone At', 'Undone By', 'Undo Reason'] },
  InspectionChecks: { key: [], link: ['Inspection ID'], head: ['Inspection ID', 'Item', 'Result', 'Note'] },
  InspectionPhotos: { key: ['Photo ID'], link: ['Inspection ID', 'Equipment ID'], time: ['Taken At', 'Uploaded At'], head: ['Photo ID', 'Inspection ID', 'Equipment ID', 'Drive File ID', 'Caption', 'Taken At', 'Latitude', 'Longitude', 'Uploaded At'] },
  UnitLocations: { key: ['Location ID'], link: ['DPCN', 'Correspondence Code'], date: ['Start Date', 'End Date'], head: ['Location ID', 'DPCN', 'Start Date', 'End Date', 'Site / Location', 'Correspondence Code', 'Latitude', 'Longitude', 'Remarks', 'Recorded By', 'Recorded At'] },
  UnitStatusChanges: { key: ['Change ID'], link: ['DPCN'], time: ['Changed At'], head: ['Change ID', 'DPCN', 'Changed At', 'Status', 'Cause / Details', 'Reference (Report / Memo No.)', 'Recorded By', 'Recorded At'] }
};
const UNIT_STATUS = [['Operational', 'Working on a project or task'], ['Idle', 'Serviceable but not working'], ['Under Maintenance', 'Preventive maintenance or servicing'],
  ['Breakdown', 'Broken down, waiting for repair'], ['Under Repair', 'Repair work going on'], ['In Transit', 'Being moved to another site']];
const COND = [['VG', 'Very good'], ['G', 'Good'], ['F', 'Fair'], ['P', 'Poor'], ['S', 'Scrap / unserviceable']];
const CHECK_RESULTS = ['OK', 'Needs attention', 'Not working', 'Not checked'];
const CHECKS_DEFAULT = {
  Unit: ['Engine and oil level', 'Coolant and radiator', 'Hydraulic system (hoses, leaks)', 'Tires or tracks', 'Brakes', 'Lights, horn and alarms', 'Battery and wiring', 'Body, cab and glass', 'Attachments (bucket, blade, boom)', 'Fire extinguisher and safety gear', 'Documents (registration, logbook)'],
  Dredger: ['Main engine', 'Dredge pump', 'Cutter head and ladder', 'Hydraulic system (hoses, leaks)', 'Discharge pipeline and floaters', 'Hull and pontoons (leaks, corrosion)', 'Spuds, anchors and winches', 'Electrical and navigation lights', 'Life vests, fire extinguisher and safety gear', 'Logbook and documents']
};
const MOVE_M = 300;   // a position more than 300 m from the recorded site counts as a new site
const ymd_ = d => Utilities.formatDate(d || new Date(), TZ, 'yyyy-MM-dd');
const dAt_ = s => Utilities.parseDate(String(s).slice(0, 10), TZ, 'yyyy-MM-dd');
const tAt_ = s => Utilities.parseDate(String(s).slice(0, 16), TZ, 'yyyy-MM-dd HH:mm');
const stamp_ = p => p + '-' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + '-' + Utilities.getUuid().replace(/-/g, '').slice(0, 5).toUpperCase();
function meters_(a1, o1, a2, o2) { const R = 6371000, r = Math.PI / 180, dA = (a2 - a1) * r, dO = (o2 - o1) * r; const h = Math.sin(dA / 2) ** 2 + Math.cos(a1 * r) * Math.cos(a2 * r) * Math.sin(dO / 2) ** 2; return 2 * R * Math.asin(Math.sqrt(h)); }

function setupInspections() {   // creates the inspector and field-update tabs, codes and README lines once; safe to run again
  const ss = db_(), made = [];
  let keyCell = null, plainCell = null;
  try { const e = sh_('Equipment'), h = e.getRange(1, 1, 1, e.getLastColumn()).getValues()[0]; keyCell = e.getRange(1, h.indexOf('DPCN') + 1); plainCell = e.getRange(1, (h.indexOf('Description') >= 0 ? h.indexOf('Description') : 1) + 1); } catch (e) {}
  Object.keys(IN_TABS).forEach(name => {
    const t = IN_TABS[name]; let s = ss.getSheetByName(name);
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
      if ((t.time || []).indexOf(h) >= 0 || h === 'Recorded At') body.setNumberFormat('yyyy-mm-dd hh:mm');
      if (h === 'Status' && name === 'UnitStatusChanges') body.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(UNIT_STATUS.map(x => x[0]), false).setAllowInvalid(false).build());
      if (h === 'Latitude') body.setDataValidation(SpreadsheetApp.newDataValidation().requireNumberBetween(4, 22).setAllowInvalid(false).setHelpText('Decimal degrees, Philippines: 4 to 22').build());
      if (h === 'Longitude') body.setDataValidation(SpreadsheetApp.newDataValidation().requireNumberBetween(116, 128).setAllowInvalid(false).setHelpText('Decimal degrees, Philippines: 116 to 128').build());
      if (['DPCN', 'Equipment ID', 'Correspondence Code', 'Username', 'Mobile', 'Drive File ID', 'Reading'].indexOf(h) >= 0) body.setNumberFormat('@');
      if (h === 'Must Change PIN' || h === 'Active') body.insertCheckboxes();
    });
    if (name === 'Inspectors') s.hideColumns(t.head.indexOf('PIN Hash') + 1);
  });
  const cs = sh_('Codes'), have = {};
  cs.getDataRange().getValues().slice(1).forEach(r => { have[r[0] + '|' + r[1]] = 1; });
  const add = [];
  UNIT_STATUS.forEach(x => { if (!have['Unit Status|' + x[0]]) add.push(['Unit Status', x[0], x[1], 'eFleet land-based unit status changes']); });
  ['Unit', 'Dredger'].forEach(k => CHECKS_DEFAULT[k].forEach((x, i) => { if (!have['Inspection Item (' + k + ')|' + x]) add.push(['Inspection Item (' + k + ')', x, 'Checklist item ' + (i + 1), 'eFleet inspector checklist (edit, add or remove rows)']); }));
  if (add.length) append_('Codes', add.map(r => r.slice(0, Math.max(3, Math.min(4, cs.getLastColumn())))));
  try {
    const rd = sh_('README'), v = rd.getDataRange().getValues(), col0 = v.map(r => String(r[0]));
    if (col0.indexOf('Inspectors') < 0) {
      const after = Math.max(col0.indexOf('DredgerStatusChanges'), col0.indexOf('ReviewNotes')) + 1;
      const lines = [['Inspectors', 'One field inspector (sub-user) of an office: username, name, PIN (hashed, hidden column)', 'Inspector ID', 'Office / Unit → PGD', '=COUNTA(Inspectors!A2:A)'],
        ['Inspections', 'One field update of one unit or dredger by an inspector: position, status, condition, reading, defects', 'Inspection ID', 'Equipment ID → Equipment (DPCN) or Dredgers; Inspector ID → Inspectors', '=COUNTA(Inspections!A2:A)'],
        ['InspectionChecks', 'One checklist item of one field update', 'Inspection ID + Item', 'Inspection ID → Inspections', '=COUNTA(InspectionChecks!A2:A)'],
        ['InspectionPhotos', 'One photo taken during a field update (file in Drive)', 'Photo ID', 'Inspection ID → Inspections', '=COUNTA(InspectionPhotos!A2:A)'],
        ['UnitLocations', 'One period a land-based unit stayed at one site', 'Location ID', 'DPCN → Equipment; Correspondence Code → PGD barangays', '=COUNTA(UnitLocations!A2:A)'],
        ['UnitStatusChanges', 'One change of a land-based unit\'s status', 'Change ID', 'DPCN → Equipment', '=COUNTA(UnitStatusChanges!A2:A)']];
      rd.insertRowsAfter(after, lines.length);
      rd.getRange(after, 1, 1, 5).copyFormatToRange(rd, 1, 5, after + 1, after + lines.length);
      rd.getRange(after + 1, 1, lines.length, 5).setValues(lines);
    }
  } catch (e) { Logger.log('README not updated: ' + e.message); }
  if (!PropertiesService.getScriptProperties().getProperty('INSP_PEPPER')) PropertiesService.getScriptProperties().setProperty('INSP_PEPPER', Utilities.getUuid() + Utilities.getUuid());
  CacheService.getScriptCache().remove('settings');
  Logger.log('Inspector tabs ready' + (made.length ? ' (new: ' + made.join(', ') + ')' : ''));
  return made;
}

/* ---------- accounts */
function inTabs_() { if (!db_().getSheetByName('InspectionPhotos') || !db_().getSheetByName('UnitStatusChanges')) setupInspections(); }   // first use makes the tabs
function pepper_() {
  const p = PropertiesService.getScriptProperties(); let v = p.getProperty('INSP_PEPPER');
  if (!v) { v = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('INSP_PEPPER', v); }
  return v;
}
const pinHash_ = (id, pin) => sha_(pepper_() + '|' + id + '|' + String(pin));
function newPin_() { let p; do { p = String(Math.floor(Math.random() * 1e6)).padStart(6, '0'); } while (weakPin_(p)); return p; }
function weakPin_(p) { return !/^\d{6}$/.test(p) || /^(\d)\1+$/.test(p) || '0123456789012'.indexOf(p) >= 0 || '9876543210987'.indexOf(p) >= 0; }
function inspectors_() {
  const s = db_().getSheetByName('Inspectors'); if (!s || s.getLastRow() < 2) return [];
  const v = s.getRange(1, 1, s.getLastRow(), IN_TABS.Inspectors.head.length).getValues(), h = v.shift().map(String), I = k => h.indexOf(k);
  const f = x => x instanceof Date ? Utilities.formatDate(x, TZ, 'yyyy-MM-dd HH:mm') : String(x || '');
  return v.map((r, i) => ({ row: i + 2, id: String(r[I('Inspector ID')]).trim(), username: norm_(r[I('Username')]), name: String(r[I('Full Name')] || ''), pos: String(r[I('Position')] || ''), mobile: String(r[I('Mobile')] || ''),
    office: String(r[I('Office / Unit')] || ''), hash: String(r[I('PIN Hash')] || ''), mustChange: flag_(r[I('Must Change PIN')]), active: r[I('Active')] === '' || flag_(r[I('Active')]),
    addedBy: String(r[I('Added By')] || ''), addedAt: f(r[I('Added At')]), lastIn: f(r[I('Last Sign-in')]) })).filter(x => x.id);
}
function inspCol_(name) { return IN_TABS.Inspectors.head.indexOf(name) + 1; }
function inspWho_(token) {
  const id = token && CacheService.getScriptCache().get('itok:' + token);
  if (!id) throw new Error('SESSION');
  const me = inspectors_().find(x => x.id === id);
  if (!me || !me.active) throw new Error('SESSION');
  return me;
}
function inspSignIn(username, pin) {
  const u = norm_(username), c = CacheService.getScriptCache(), k = 'inspfail:' + u, n = +(c.get(k) || 0);
  if (!u || !pin) throw new Error('Type your username and PIN.');
  if (n >= 5) throw new Error('Too many wrong tries. Wait 15 minutes, or ask your office to reset your PIN.');
  const me = inspectors_().find(x => x.username === u);
  if (!me || !me.active || me.hash !== pinHash_(me.id, String(pin).trim())) { c.put(k, String(n + 1), 900); throw new Error('Wrong username or PIN.' + (n + 1 >= 3 ? ' ' + (5 - n - 1) + ' tries left.' : '')); }
  c.remove(k);
  sh_('Inspectors').getRange(me.row, inspCol_('Last Sign-in')).setValue(tAt_(now_()));
  const t = Utilities.getUuid(); c.put('itok:' + t, me.id, 21600);
  return { token: t, mustChange: me.mustChange, name: me.name };
}
function inspSignOut(token) { CacheService.getScriptCache().remove('itok:' + token); return true; }
function inspSetPin(token, oldPin, newPin) {
  const me = inspWho_(token);
  if (me.hash !== pinHash_(me.id, String(oldPin || '').trim())) throw new Error('Your current PIN is not right.');
  newPin = String(newPin || '').trim();
  if (weakPin_(newPin)) throw new Error('Choose 6 digits that are not all the same and not in order (like 123456).');
  const s = sh_('Inspectors');
  s.getRange(me.row, inspCol_('PIN Hash')).setValue(pinHash_(me.id, newPin));
  s.getRange(me.row, inspCol_('PIN Set At')).setValue(tAt_(now_()));
  s.getRange(me.row, inspCol_('Must Change PIN')).setValue(false);
  return true;
}
function getInspectors(token, office) {
  const w = who_(token), cp = caps_(w, office);
  if (!cp.view) throw new Error('You cannot open this office.');
  return { office, manage: cp.manage, list: inspectors_().filter(x => x.office === office).map(x => ({ id: x.id, username: x.username, name: x.name, pos: x.pos, mobile: x.mobile, active: x.active, mustChange: x.mustChange, addedBy: x.addedBy, addedAt: x.addedAt, lastIn: x.lastIn })) };
}
function saveInspector(token, p) {
  const w = who_(token), cp = caps_(w, p.office);
  if (!cp.manage) throw new Error('Only the office account, the head of office or BOE can manage inspectors.');
  if (!offices_()[p.office]) throw new Error('Office not in the PGD: ' + p.office);
  inTabs_();
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const all = inspectors_(), s = sh_('Inspectors');
    if (p.id) {
      const me = all.find(x => x.id === p.id && x.office === p.office); if (!me) throw new Error('Inspector not found.');
      if (p.name !== undefined) { if (!String(p.name).trim()) throw new Error('Type the full name.'); s.getRange(me.row, inspCol_('Full Name')).setValue(String(p.name).trim()); }
      if (p.pos !== undefined) s.getRange(me.row, inspCol_('Position')).setValue(String(p.pos || '').trim());
      if (p.mobile !== undefined) s.getRange(me.row, inspCol_('Mobile')).setValue(String(p.mobile || '').trim());
      if (p.active !== undefined) s.getRange(me.row, inspCol_('Active')).setValue(!!p.active);
      audit_(w.email, '', 'INSPECTOR ' + (p.active === false ? 'DISABLED' : p.active === true ? 'ENABLED' : 'EDITED'), me.username + ' · ' + p.office);
      return { list: getInspectors(token, p.office).list };
    }
    const name = String(p.name || '').trim(); if (!name) throw new Error('Type the inspector\'s full name.');
    let user = norm_(p.username || '').replace(/[^a-z0-9._]/g, '');
    if (!user) { const parts = name.toLowerCase().replace(/[^a-z\s]/g, ' ').split(/\s+/).filter(String); user = (parts.length > 1 ? parts[0][0] + parts.slice(1).join('') : parts[0] || 'inspector').slice(0, 20); }
    if (user.length < 3) throw new Error('The username needs at least 3 letters or numbers.');
    let u = user, k = 2; while (all.some(x => x.username === u)) { if (p.username) throw new Error('Username "' + user + '" is taken. Choose another.'); u = user + k++; }
    const id = 'INSP-' + String(all.length + 1).padStart(4, '0') + '-' + Math.floor(100 + Math.random() * 900), pin = newPin_();
    append_('Inspectors', [[id, u, name, String(p.pos || '').trim(), String(p.mobile || '').trim(), p.office, pinHash_(id, pin), tAt_(now_()), true, true, w.email, tAt_(now_()), '']]);
    audit_(w.email, '', 'INSPECTOR ADDED', u + ' · ' + name + ' · ' + p.office);
    return { list: getInspectors(token, p.office).list, made: { id, username: u, name, pin } };
  } finally { lock.releaseLock(); }
}
function resetInspectorPin(token, id) {
  const w = who_(token), me = inspectors_().find(x => x.id === id);
  if (!me) throw new Error('Inspector not found.');
  if (!caps_(w, me.office).manage) throw new Error('Only the office account, the head of office or BOE can reset a PIN.');
  const pin = newPin_(), s = sh_('Inspectors');
  s.getRange(me.row, inspCol_('PIN Hash')).setValue(pinHash_(me.id, pin));
  s.getRange(me.row, inspCol_('PIN Set At')).setValue(tAt_(now_()));
  s.getRange(me.row, inspCol_('Must Change PIN')).setValue(true);
  CacheService.getScriptCache().remove('inspfail:' + me.username);
  audit_(w.email, '', 'INSPECTOR PIN RESET', me.username + ' · ' + me.office);
  return { username: me.username, name: me.name, pin };
}

/* ---------- what an inspector works on */
function rowsOf_(name, col, id) {   // rows of one equipment in a history tab, as objects keyed by header (dates as text)
  const s = db_().getSheetByName(name); if (!s || s.getLastRow() < 2) return [];
  const h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String), t = DR_TABS[name] || IN_TABS[name] || {};
  return rowsFor_(name, col, id).map(x => { const o = { _row: x.row }; h.forEach((k, i) => { let v = x.v[i];
    if (v instanceof Date) v = Utilities.formatDate(v, TZ, (t.time || []).indexOf(k) >= 0 || k === 'Recorded At' ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
    o[k] = typeof v === 'string' ? v.trim() : v; }); return o; });
}
function groupBy_(rows, k) { const o = {}; rows.forEach(r => { (o[r[k]] = o[r[k]] || []).push(r); }); return o; }
function curLoc_(rows, day) { return rows.filter(r => r['Start Date'] && r['Start Date'] <= day && day <= (r['End Date'] || OPEN_END)).sort((a, b) => a['Start Date'] < b['Start Date'] ? -1 : 1).pop() || null; }
function curStat_(rows, at) { return rows.filter(r => r['Changed At'] && r['Changed At'] <= at).sort((a, b) => a['Changed At'] < b['Changed At'] ? -1 : 1).pop() || null; }
function checkItems_() {
  const out = { Unit: [], Dredger: [] };
  try { sh_('Codes').getDataRange().getValues().slice(1).forEach(r => { const m = String(r[0]).match(/^Inspection Item \((Unit|Dredger)\)$/); if (m && String(r[1]).trim()) out[m[1]].push(String(r[1]).trim()); }); } catch (e) {}
  ['Unit', 'Dredger'].forEach(k => { if (!out[k].length) out[k] = CHECKS_DEFAULT[k].slice(); });
  return out;
}
function inspRows_(filter) {   // Inspections tab as objects
  const s = db_().getSheetByName('Inspections'); if (!s || s.getLastRow() < 2) return [];
  const v = s.getRange(1, 1, s.getLastRow(), IN_TABS.Inspections.head.length).getValues(), h = v.shift().map(String), t = IN_TABS.Inspections;
  const out = [];
  v.forEach((r, i) => { if (!String(r[0]).trim()) return; const o = { _row: i + 2 }; h.forEach((k, j) => { let x = r[j];
    if (x instanceof Date) x = Utilities.formatDate(x, TZ, (t.time || []).indexOf(k) >= 0 || k === 'Recorded At' ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
    o[k] = typeof x === 'string' ? x.trim() : x; }); if (!filter || filter(o)) out.push(o); });
  return out;
}
function myAssets_(office) {   // land units on the office register and dredgers assigned to the office today, with their latest site and status
  const today = ymd_(), now = now_(), t = table_('Equipment'), I = t.ix;
  const rows = t.rows.filter(r => String(r[I['Office / Unit']]) === office && String(r[I['DPCN']]).trim());
  const ul = groupBy_(drRows_('UnitLocations'), 'DPCN'), us = groupBy_(drRows_('UnitStatusChanges'), 'DPCN');
  const last = {}; inspRows_(r => r['Office / Unit'] === office && !r['Undone At']).forEach(r => { const k = r['Equipment Kind'] + '|' + r['Equipment ID']; if (!last[k] || r['Inspected At'] > last[k].at) last[k] = { id: r['Inspection ID'], at: r['Inspected At'], status: r['Status'], cond: r['Physical Condition'] }; });
  const units = rows.map(r => { const id = String(r[I['DPCN']]).trim(), l = curLoc_(ul[id] || [], today), s = curStat_(us[id] || [], now);
    return { kind: 'Unit', id, type: String(r[I['Type Code']] || ''), desc: String(r[I['Description']] || ''), make: String(r[I['Make and Model']] || ''), plate: String(r[I['Plate No.']] || ''), year: year_(r[I['Model Year']]), reg: String(r[I['Status']] || ''),
      site: l ? l['Site / Location'] : String(r[I['Current Location']] || ''), lat: l && l['Latitude'] !== '' ? +l['Latitude'] : null, lng: l && l['Longitude'] !== '' ? +l['Longitude'] : null,
      status: s ? s['Status'] : '', since: s ? s['Changed At'] : '', last: last['Unit|' + id] || null }; });
  const A = drRows_('DredgerAssignments').filter(a => a['Office / Unit'] === office && a['Start Date'] <= today && today <= (a['End Date'] || OPEN_END)), want = {};
  A.forEach(a => { want[a['Dredger ID']] = 1; });
  const dl = groupBy_(drRows_('DredgerLocations'), 'Dredger ID'), ds = groupBy_(drRows_('DredgerStatusChanges'), 'Dredger ID');
  const dredgers = drRows_('Dredgers').filter(d => want[d['Dredger ID']]).map(d => { const id = d['Dredger ID'], l = curLoc_(dl[id] || [], today), s = curStat_(ds[id] || [], now);
    return { kind: 'Dredger', id, type: d['Dredger Type'] || '', desc: d['Dredger Name'] || id, make: d['Make and Model'] || '', plate: d['Hull / Serial No.'] || '', year: d['Year Built'] || '', reg: '',
      site: l ? l['Waterway / Site'] : '', lat: l && l['Latitude'] !== '' ? +l['Latitude'] : null, lng: l && l['Longitude'] !== '' ? +l['Longitude'] : null,
      status: s ? s['Status'] : '', since: s ? s['Changed At'] : '', last: last['Dredger|' + id] || null }; });
  return { units, dredgers };
}
function inspHome(token) {
  const me = inspWho_(token), a = myAssets_(me.office), o = offices_()[me.office] || {};
  const mine = inspRows_(r => r['Inspector ID'] === me.id).sort((x, y) => x['Inspected At'] < y['Inspected At'] ? 1 : -1).slice(0, 20)
    .map(r => ({ id: r['Inspection ID'], kind: r['Equipment Kind'], eq: r['Equipment ID'], at: r['Inspected At'], status: r['Status'], cond: r['Physical Condition'], site: r['Site / Location'], photos: +r['Photos'] || 0, undone: !!r['Undone At'] }));
  return { me: { name: me.name, pos: me.pos, username: me.username, office: me.office, region: o.region || '', mustChange: me.mustChange }, units: a.units, dredgers: a.dredgers,
    statusU: UNIT_STATUS.map(x => ({ code: x[0], meaning: x[1] })), statusD: DR_STATUS.filter(x => x[0] !== 'Disposed').map(x => ({ code: x[0], meaning: x[1] })),
    conds: COND.map(x => ({ code: x[0], meaning: x[1] })), checks: checkItems_(), results: CHECK_RESULTS, mine, today: ymd_() };
}

/* ---------- saving a field update: the inspection, its checklist, and the location and status it changes */
function inspSave(token, p) {
  const me = inspWho_(token), kind = p.kind === 'Dredger' ? 'Dredger' : 'Unit', id = String(p.id || '').trim();
  const T = kind === 'Unit' ? { loc: 'UnitLocations', chg: 'UnitStatusChanges', key: 'DPCN', site: 'Site / Location' } : { loc: 'DredgerLocations', chg: 'DredgerStatusChanges', key: 'Dredger ID', site: 'Waterway / Site' };
  const a = myAssets_(me.office), asset = (kind === 'Unit' ? a.units : a.dredgers).find(x => x.id === id);
  if (!asset) throw new Error(kind === 'Unit' ? 'This unit is not on ' + me.office + '\'s register.' : 'This dredger is not assigned to ' + me.office + ' today.');
  const okStatus = (kind === 'Unit' ? UNIT_STATUS : DR_STATUS.filter(x => x[0] !== 'Disposed')).map(x => x[0]);
  const status = String(p.status || '').trim(); if (status && okStatus.indexOf(status) < 0) throw new Error('Unknown status: ' + status);
  const cond = String(p.cond || '').trim(); if (cond && !COND.some(x => x[0] === cond)) throw new Error('Unknown condition: ' + cond);
  let lat = p.lat === '' || p.lat == null ? null : +p.lat, lng = p.lng === '' || p.lng == null ? null : +p.lng;
  if (lat !== null && (isNaN(lat) || isNaN(lng) || lat < 4 || lat > 22 || lng < 116 || lng > 128)) throw new Error('The position is outside the Philippines. Try getting the location again.');
  const site = String(p.site || '').trim().slice(0, 200), reading = num_(p.reading);
  if (!status && !cond && lat === null && !site && reading === '' && !String(p.defects || '').trim() && !String(p.remarks || '').trim() && !(p.checks || []).some(c => c.result && c.result !== 'Not checked') && !(+p.photos > 0))
    throw new Error('Nothing to save yet. Add the location, status, condition, a reading, the checklist or a photo.');
  inTabs_();
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const nowS = now_(), today = nowS.slice(0, 10), insId = stamp_('INS'), by = 'Inspector ' + me.username, ops = [], said = [];
    // location
    if (lat !== null || site) {
      const L = rowsOf_(T.loc, 2, id), cur = curLoc_(L, today), h = sh_(T.loc).getRange(1, 1, 1, sh_(T.loc).getLastColumn()).getValues()[0].map(String), C = k => h.indexOf(k) + 1;
      const curSite = cur ? String(cur[T.site] || '') : '', hasC = cur && cur['Latitude'] !== '' && cur['Longitude'] !== '';
      const moved = !cur || (site && norm_(site) !== norm_(curSite)) || (lat !== null && hasC && meters_(+cur['Latitude'], +cur['Longitude'], lat, lng) > MOVE_M);
      const setCell = (row, col, val, rowId) => { const r = sh_(T.loc).getRange(row, C(col)); ops.push({ op: 'set', tab: T.loc, id: rowId, col, old: r.getValue() instanceof Date ? ymd_(r.getValue()) : r.getValue() }); r.setValue(val); };
      if (moved && cur && cur['Start Date'] === today) {
        if (site) setCell(cur._row, T.site, site, cur[h[0]]);
        if (lat !== null) { setCell(cur._row, 'Latitude', lat, cur[h[0]]); setCell(cur._row, 'Longitude', lng, cur[h[0]]); }
        said.push('Today\'s site updated: ' + (site || curSite));
      } else if (moved) {
        if (cur) { setCell(cur._row, 'End Date', dAt_(Utilities.formatDate(new Date(dAt_(today).getTime() - 864e5), TZ, 'yyyy-MM-dd')), cur[h[0]]); }
        const lid = stamp_('LOC'), row = {}; h.forEach(k => row[k] = '');
        row[h[0]] = lid; row[T.key] = id; row['Start Date'] = dAt_(today); row['End Date'] = dAt_(OPEN_END); row[T.site] = site || (lat !== null ? 'Position from field update' : '');
        row['Latitude'] = lat === null ? '' : lat; row['Longitude'] = lng === null ? '' : lng; row['Remarks'] = 'From field update ' + insId; row['Recorded By'] = by; row['Recorded At'] = tAt_(nowS);
        append_(T.loc, [h.map(k => row[k])]); ops.push({ op: 'add', tab: T.loc, id: lid });
        said.push(cur ? 'Moved to a new site: ' + (site || 'position recorded') : 'Site recorded: ' + (site || 'position recorded'));
      } else {
        if (lat !== null && !hasC) { setCell(cur._row, 'Latitude', lat, cur[h[0]]); setCell(cur._row, 'Longitude', lng, cur[h[0]]); said.push('Position added to the current site'); }
        else said.push('Site confirmed: ' + curSite);
      }
    }
    // status
    if (status) {
      const cur = curStat_(rowsOf_(T.chg, 2, id), nowS);
      if (!cur || cur['Status'] !== status) {
        const h = sh_(T.chg).getRange(1, 1, 1, sh_(T.chg).getLastColumn()).getValues()[0].map(String), cid = stamp_('CHG'), row = {};
        h.forEach(k => row[k] = ''); row[h[0]] = cid; row[T.key] = id; row['Changed At'] = tAt_(nowS); row['Status'] = status;
        row['Cause / Details'] = String(p.defects || p.remarks || 'Field update').trim().slice(0, 250); row['Reference (Report / Memo No.)'] = insId; row['Recorded By'] = by; row['Recorded At'] = tAt_(nowS);
        append_(T.chg, [h.map(k => row[k])]); ops.push({ op: 'add', tab: T.chg, id: cid });
        said.push((cur ? cur['Status'] + ' → ' : 'Status set: ') + status);
      } else said.push('Status confirmed: ' + status);
    }
    const acc = num_(p.acc);
    append_('Inspections', [[insId, kind, id, me.office, me.id, tAt_(nowS), lat === null ? '' : lat, lng === null ? '' : lng, acc === '' ? '' : Math.round(acc), site, status, cond,
      String(p.defects || '').trim().slice(0, 1000), reading === '' ? '' : String(p.readType || 'Hour meter'), reading, String(p.remarks || '').trim().slice(0, 1000), 0, JSON.stringify(ops), tAt_(nowS), '', '', '']]);
    const checks = (p.checks || []).filter(c => c && c.item && CHECK_RESULTS.indexOf(c.result) >= 0 && c.result !== 'Not checked').map(c => [insId, String(c.item).slice(0, 120), c.result, String(c.note || '').slice(0, 300)]);
    if (checks.length) append_('InspectionChecks', checks);
    return { id: insId, said, at: nowS };
  } finally { lock.releaseLock(); }
}
function inspFolder_(office) {
  const p = PropertiesService.getScriptProperties(); let id = p.getProperty('INSP_FOLDER'), root = null;
  try { if (id) root = DriveApp.getFolderById(id); } catch (e) {}
  if (!root) { root = DriveApp.createFolder('eFleet Inspection Photos'); p.setProperty('INSP_FOLDER', root.getId()); }
  const it = root.getFoldersByName(office); return it.hasNext() ? it.next() : root.createFolder(office);
}
function inspPhoto(token, insId, dataUrl, caption, takenAt, lat, lng) {
  const me = inspWho_(token), r = inspRows_(x => x['Inspection ID'] === insId)[0];
  if (!r || r['Inspector ID'] !== me.id) throw new Error('Field update not found.');
  if (r['Undone At']) throw new Error('This field update was undone by the office.');
  const age = (new Date().getTime() - tAt_(r['Recorded At']).getTime()) / 36e5; if (age > 48) throw new Error('Photos can be added within 48 hours of the update.');
  const m = String(dataUrl || '').match(/^data:(image\/(jpeg|png|webp));base64,(.+)$/); if (!m) throw new Error('That file is not a photo.');
  const bytes = Utilities.base64Decode(m[3]); if (bytes.length > 8 * 1024 * 1024) throw new Error('The photo is too large (over 8 MB).');
  const n = (+r['Photos'] || 0) + 1, name = r['Equipment ID'] + ' ' + String(r['Inspected At']).replace(/[: ]/g, '') + ' ' + n + (m[2] === 'png' ? '.png' : '.jpg');
  const file = inspFolder_(r['Office / Unit']).createFile(Utilities.newBlob(bytes, m[1], name));
  file.setDescription('eFleet field update ' + insId + ' · ' + r['Equipment ID'] + ' · by ' + me.name + (caption ? ' · ' + caption : ''));
  const pid = stamp_('PHO'), la = num_(lat), lo = num_(lng);
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    append_('InspectionPhotos', [[pid, insId, r['Equipment ID'], file.getId(), String(caption || '').slice(0, 200), takenAt && /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}/.test(takenAt) ? tAt_(takenAt) : tAt_(now_()),
      la !== '' && la >= 4 && la <= 22 ? la : '', lo !== '' && lo >= 116 && lo <= 128 ? lo : '', tAt_(now_())]]);
    const fresh = inspRows_(x => x['Inspection ID'] === insId)[0];
    sh_('Inspections').getRange(fresh._row, IN_TABS.Inspections.head.indexOf('Photos') + 1).setValue((+fresh['Photos'] || 0) + 1);
  } finally { lock.releaseLock(); }
  return { photoId: pid, n };
}
function inspHistory(token, kind, id) {
  const me = inspWho_(token), names = {}; inspectors_().forEach(x => { names[x.id] = x.name; });
  return inspRows_(r => r['Equipment ID'] === id && r['Equipment Kind'] === kind && r['Office / Unit'] === me.office).sort((a, b) => a['Inspected At'] < b['Inspected At'] ? 1 : -1).slice(0, 15)
    .map(r => ({ id: r['Inspection ID'], at: r['Inspected At'], by: names[r['Inspector ID']] || r['Inspector ID'], status: r['Status'], cond: r['Physical Condition'], site: r['Site / Location'], reading: r['Reading'], readType: r['Reading Type'], defects: r['Defects Found'], photos: +r['Photos'] || 0, undone: !!r['Undone At'] }));
}

/* ---------- the office side: field updates, and undoing one */
function fieldScope_(w, office) {   // offices whose field updates this person may see
  if (office) { if (!caps_(w, office).view) throw new Error('You cannot open this office.'); return o => o === office; }
  if (w.national) return () => true;
  const mine = {}; w.m.forEach(x => { mine[x.office] = 1; }); return o => !!mine[o];
}
function lastChanger_(rows, r) {   // the latest field update of this equipment that changed something and is not undone
  return rows.filter(x => x['Equipment ID'] === r['Equipment ID'] && x['Equipment Kind'] === r['Equipment Kind'] && !x['Undone At'] && String(x['Changes Made'] || '[]') !== '[]')
    .sort((a, b) => a['Recorded At'] < b['Recorded At'] ? -1 : a['Recorded At'] > b['Recorded At'] ? 1 : a._row - b._row).pop() || null;   // same minute: the lower row was saved first
}
function getFieldUpdates(token, q) {
  q = q || {};
  const w = who_(token), inScope = fieldScope_(w, q.office), days = Math.min(365, Math.max(1, +q.days || 30));
  const since = Utilities.formatDate(new Date(new Date().getTime() - days * 864e5), TZ, 'yyyy-MM-dd');
  const all = inspRows_(r => inScope(r['Office / Unit'])), rows = all.filter(r => r['Inspected At'] >= since).sort((a, b) => a['Inspected At'] < b['Inspected At'] ? 1 : -1).slice(0, 400);
  const names = {}; inspectors_().forEach(x => { names[x.id] = x; });
  const want = { dpcn: {} }; rows.filter(r => r['Equipment Kind'] === 'Unit').forEach(r => { want.dpcn[r['Equipment ID']] = 1; }); const eq = equipMap_(want).m;
  const dn = {}; drRows_('Dredgers').forEach(d => { dn[d['Dredger ID']] = d['Dredger Name'] || ''; });
  const issues = {}; const ck = db_().getSheetByName('InspectionChecks');
  if (ck && ck.getLastRow() > 1) { const want = {}; rows.forEach(r => { want[r['Inspection ID']] = 1; });
    ck.getRange(2, 1, ck.getLastRow() - 1, 3).getValues().forEach(c => { if (want[c[0]] && c[2] !== 'OK') issues[c[0]] = (issues[c[0]] || 0) + 1; }); }
  const list = rows.map(r => { const u = eq[r['Equipment ID']] || {}, ins = names[r['Inspector ID']] || {}, lc = lastChanger_(all, r);
    return { id: r['Inspection ID'], kind: r['Equipment Kind'], eq: r['Equipment ID'], what: r['Equipment Kind'] === 'Dredger' ? dn[r['Equipment ID']] || 'Dredger' : (u.desc || u.type || ''), office: r['Office / Unit'],
      by: ins.name || r['Inspector ID'], at: r['Inspected At'], lat: r['Latitude'] === '' ? null : +r['Latitude'], lng: r['Longitude'] === '' ? null : +r['Longitude'], site: r['Site / Location'], status: r['Status'], cond: r['Physical Condition'],
      defects: r['Defects Found'], readType: r['Reading Type'], reading: r['Reading'], photos: +r['Photos'] || 0, issues: issues[r['Inspection ID']] || 0, undone: r['Undone At'] ? { at: r['Undone At'], by: r['Undone By'], why: r['Undo Reason'] } : null,
      canUndo: !r['Undone At'] && caps_(w, r['Office / Unit']).manage && (String(r['Changes Made'] || '[]') === '[]' || (lc && lc['Inspection ID'] === r['Inspection ID'])) }; });
  const offs = {}; list.forEach(x => { offs[x.office] = 1; });
  return { days, list, inspectors: inspectors_().filter(x => inScope(x.office) && x.active).length, offices: Object.keys(offs).length };
}
function getFieldUpdate(token, id) {
  const w = who_(token), r = inspRows_(x => x['Inspection ID'] === id)[0];
  if (!r || !fieldScope_(w)(r['Office / Unit']) && !caps_(w, r['Office / Unit']).view) throw new Error('Field update not found.');
  const checks = rowsOf_('InspectionChecks', 1, id).map(c => ({ item: c['Item'], result: c['Result'], note: c['Note'] }));
  const photos = rowsOf_('InspectionPhotos', 2, id).map(ph => { let src = '';
    try { const b = DriveApp.getFileById(ph['Drive File ID']).getBlob(); src = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()); } catch (e) {}
    return { id: ph['Photo ID'], caption: ph['Caption'], at: ph['Taken At'], src, url: 'https://drive.google.com/file/d/' + ph['Drive File ID'] + '/view' }; });
  const ins = inspectors_().find(x => x.id === r['Inspector ID']) || {};
  let ops = []; try { ops = JSON.parse(r['Changes Made'] || '[]'); } catch (e) {}
  const lc = ops.length ? lastChanger_(inspRows_(x => x['Equipment ID'] === r['Equipment ID']), r) : null;
  const canUndo = !r['Undone At'] && caps_(w, r['Office / Unit']).manage && (!ops.length || (lc && lc['Inspection ID'] === id));
  return { id, canUndo: !!canUndo, kind: r['Equipment Kind'], eq: r['Equipment ID'], office: r['Office / Unit'], by: ins.name || r['Inspector ID'], byPos: ins.pos || '', byUser: ins.username || '', at: r['Inspected At'],
    lat: r['Latitude'] === '' ? null : +r['Latitude'], lng: r['Longitude'] === '' ? null : +r['Longitude'], acc: r['Accuracy (m)'], site: r['Site / Location'], status: r['Status'], cond: r['Physical Condition'],
    defects: r['Defects Found'], readType: r['Reading Type'], reading: r['Reading'], remarks: r['Remarks'], checks, photos, changes: ops.length,
    undone: r['Undone At'] ? { at: r['Undone At'], by: r['Undone By'], why: r['Undo Reason'] } : null };
}
function undoFieldUpdate(token, id, reason) {
  const w = who_(token), lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const all = inspRows_(), r = all.find(x => x['Inspection ID'] === id);
    if (!r) throw new Error('Field update not found.');
    if (!caps_(w, r['Office / Unit']).manage) throw new Error('Only the office account, the head of office or BOE can undo a field update.');
    if (r['Undone At']) throw new Error('This field update was already undone.');
    let ops = []; try { ops = JSON.parse(r['Changes Made'] || '[]'); } catch (e) { throw new Error('The changes of this update cannot be read, so it cannot be undone here. Fix the rows in the sheet.'); }
    if (ops.length) { const lc = lastChanger_(all, r); if (!lc || lc['Inspection ID'] !== id) throw new Error('A later field update of this equipment changed its site or status. Undo that one first.'); }
    ops.slice().reverse().forEach(o => {
      const s = sh_(o.tab), found = rowsFor_(o.tab, 1, o.id)[0];
      if (!found) return;
      if (o.op === 'add') s.deleteRow(found.row);
      else if (o.op === 'set') { const h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String), c = h.indexOf(o.col) + 1;
        if (c) s.getRange(found.row, c).setValue(/^\d{4}-\d{2}-\d{2}$/.test(String(o.old)) ? dAt_(o.old) : o.old); }
    });
    const s = sh_('Inspections'), H = IN_TABS.Inspections.head;
    s.getRange(r._row, H.indexOf('Undone At') + 1, 1, 3).setValues([[tAt_(now_()), w.email, String(reason || '').trim().slice(0, 300)]]);
    audit_(w.email, '', 'FIELD UPDATE UNDONE', id + ' · ' + r['Equipment ID'] + (reason ? ' · ' + reason : ''));
    return { id, reverted: ops.length };
  } finally { lock.releaseLock(); }
}
function unitField_(dpcn) {   // latest field site and status of one land unit, for its profile
  try {
    const today = ymd_(), l = curLoc_(rowsOf_('UnitLocations', 2, dpcn), today), s = curStat_(rowsOf_('UnitStatusChanges', 2, dpcn), now_());
    const names = {}; inspectors_().forEach(x => { names[x.id] = x.name; });
    const ins = inspRows_(r => r['Equipment Kind'] === 'Unit' && r['Equipment ID'] === String(dpcn) && !r['Undone At']).sort((a, b) => a['Inspected At'] < b['Inspected At'] ? 1 : -1).slice(0, 5)
      .map(r => ({ id: r['Inspection ID'], at: r['Inspected At'], by: names[r['Inspector ID']] || '', status: r['Status'], cond: r['Physical Condition'], site: r['Site / Location'], reading: r['Reading'], readType: r['Reading Type'], photos: +r['Photos'] || 0 }));
    return { site: l ? l['Site / Location'] : '', since: l ? l['Start Date'] : '', lat: l && l['Latitude'] !== '' ? +l['Latitude'] : null, lng: l && l['Longitude'] !== '' ? +l['Longitude'] : null,
      status: s ? s['Status'] : '', statusAt: s ? s['Changed At'] : '', recent: ins };
  } catch (e) { return null; }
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
function searchAll(token, q) {   // the search bar at the top: units, dredgers and dredging sites, field locations, equipment types, offices
  const w = who_(token), offs = offices_(); q = String(q || '').trim();
  const lq = q.toLowerCase(), has = (...v) => v.join(' ').toLowerCase().indexOf(lq) >= 0;
  const out = { q, units: [], dredgers: [], places: [], types: [], offices: [] };
  if (q.length < 2) return out;
  out.units = searchUnits(token, q).slice(0, 8);
  try {
    out.dredgers = getDredgers(token).list.filter(d => has(d.id, d.dpcn, d.name, d.type, d.make, d.site, d.office, Object.values(d.place || {}).join(' '), (d.loc || []).map(l => l.site + ' ' + Object.values(l.place || {}).join(' ')).join(' ')))
      .slice(0, 8).map(d => { const past = (d.loc || []).find(l => has(l.site, Object.values(l.place || {}).join(' ')));
        return { id: d.id, name: d.name || d.id, type: d.type, site: d.site, office: d.office, status: d.status, matchSite: past && past.site !== d.site ? past.site : '' }; });
  } catch (e) {}
  try {
    const t = table_('UnitLocations'), I = t.ix, seen = {};
    t.rows.filter(r => has(r[I['Site / Location']])).reverse().forEach(r => { const k = r[I['DPCN']] + '|' + r[I['Site / Location']]; if (seen[k] || out.places.length >= 8) return; seen[k] = 1;
      out.places.push({ dpcn: String(r[I['DPCN']]), site: String(r[I['Site / Location']]), since: String(r[I['Start Date']] instanceof Date ? Utilities.formatDate(r[I['Start Date']], TZ, 'yyyy-MM-dd') : r[I['Start Date']] || ''),
        now: String(r[I['End Date']] instanceof Date ? Utilities.formatDate(r[I['End Date']], TZ, 'yyyy-MM-dd') : r[I['End Date']] || '') === OPEN_END }); });
  } catch (e) {}
  try {
    const f = fleetSum_();
    sh_('EquipTypes').getDataRange().getValues().slice(1).forEach(r => { const code = String(r[0]).toUpperCase(); if (code && has(code, r[1]) && out.types.length < 8) out.types.push({ code, name: String(r[1] || ''), n: f.byType[code] || 0 }); });
    out.types.sort((a, b) => b.n - a.n);
  } catch (e) {}
  out.offices = Object.keys(offs).map(k => offs[k]).filter(o => has(o.office, o.loc || '', o.region) && caps_(w, o.office, offs).view).slice(0, 8)
    .map(o => ({ office: o.office, region: o.region, cat: o.cat, loc: o.loc || '' }));
  return out;
}
function gviz_(tab, tq, ssId) {
  const url = 'https://docs.google.com/spreadsheets/d/' + (ssId || DB_ID) + '/gviz/tq?tqx=out:json&sheet=' + encodeURIComponent(tab) + '&tq=' + encodeURIComponent(tq);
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
  return { unit, prop, hist, field: unitField_(dpcn) };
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

/* ------------------------------------------------------------------ account verification and sign-in by office (same steps as the OKB Portal).
   Every office submits its signed letter once; it is kept in the tab "Registrations" (its name from before 25 Dec 2026). Approved = Verified on the page */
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
function getDirectory() {   // public: regions and offices for the sign-in page and its Account verification form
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
  if (unitState_(office, fleet) !== 'Registered') throw new Error('This office is not verified in eFleet yet. Its signed letter must be approved first.');
  const a = accounts_(office).find(x => x.id === id);
  if (!a) throw new Error('Please pick who is signing in.');
  return a;
}
function getAccounts(office, fleet) {
  unitOk_(office, fleet);
  if (unitState_(office, fleet) !== 'Registered') throw new Error('This office is not verified in eFleet yet. Its signed letter must be approved first.');
  return accounts_(office).map(a => ({ id: a.id, name: a.name, role: a.role, to: mask_(a.email) }));
}
function requestOfficeCode(office, fleet, id) { return { to: mailCode_(accountFor_(office, fleet, id).email) }; }
function verifyOfficeCode(office, fleet, id, code) {
  const a = accountFor_(office, fleet, id);
  checkCode_(a.email, code);
  return { token: newToken_(a.email) };
}

/* account verification: office, official e-mail (confirmed by code), focal person, signed memo addressed to the BOE Director */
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
    audit_(r.email, id, 'ACCOUNT VERIFICATION SUBMITTED', (r.fleet ? BOE + ' · ' : '') + unit + ' · ' + name);
    try {
      mail_(r.email, 'eFleet account verification received: ' + unit, 'Good day!<br><br>We have received the eFleet account verification of <b>' + unit + '</b> with <b>' + name + '</b> (' + pos + ') as focal person. ' +
        'The Bureau of Equipment will check the signed memorandum. You will get another e-mail once the account is verified.<br><br>Reference: ' + id);
      mail_(boeMails_(), 'eFleet account verification to check: ' + unit, 'An office has submitted its signed letter. It is waiting for BOE approval.<br><br><b>' + unit + '</b> (' + (o.region === 'CO' ? 'Central Office' : 'Region ' + o.region) + ')<br>' +
        'Focal person: ' + name + ', ' + pos + '<br>E-mail: ' + r.email + (mobile ? '<br>Mobile: ' + mobile : '') + '<br><br>Open eFleet > Account verification to approve or return it: ' + PORTAL);
    } catch (e) {}
    return { id, unit, to: mask_(r.email) };
  } finally { lock.releaseLock(); }
}
function getRegistrations(token) {
  const w = who_(token);
  if (!w.boe) throw new Error('Only the Bureau of Equipment can check the letters of the offices.');
  regsReset_();
  const offs = offices_();
  return regs_().map(r => Object.assign({}, r, { unit: unitName_(offs[r.office] || { office: r.office, cat: '', region: r.region }, r.fleet) }))
    .sort((a, b) => (a.status === 'Pending' ? 0 : 1) - (b.status === 'Pending' ? 0 : 1) || (a.at < b.at ? 1 : -1)).slice(0, 400);
}
function getMemo(token, id) {
  const w = who_(token);
  if (!w.boe) throw new Error('Only the Bureau of Equipment can open the signed letters.');
  const r = regs_().find(x => x.id === id);
  if (!r || !r.fileId) throw new Error('Memo not found.');
  const f = DriveApp.getFileById(r.fileId), b = f.getBlob();
  if (f.getSize() > 9 * 1024 * 1024) return { name: f.getName(), url: f.getUrl() };
  return { name: f.getName(), type: b.getContentType(), data: Utilities.base64Encode(b.getBytes()), url: f.getUrl() };
}
function decideRegistration(token, id, decision, remarks) {
  const w = who_(token);
  if (!w.boe) throw new Error('Only the Bureau of Equipment can verify an account.');
  remarks = String(remarks || '').trim();
  if (decision !== 'approve' && decision !== 'return') throw new Error('Unknown decision.');
  if (decision === 'return' && !remarks) throw new Error('Please say what the office needs to fix.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    regsReset_();
    const r = regs_().find(x => x.id === id);
    if (!r) throw new Error('That letter was not found.');
    if (r.status !== 'Pending') throw new Error('This letter is already ' + r.status.toLowerCase() + '.');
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
    audit_(w.email, id, 'ACCOUNT VERIFICATION ' + status.toUpperCase(), unit + (remarks ? ' · ' + remarks : ''));
    try {
      if (status === 'Approved') mail_(r.email, 'eFleet account verified: ' + unit, 'Good day!<br><br>The eFleet account of <b>' + unit + '</b> is verified. ' +
        'You can now sign in: open ' + PORTAL + ', type or choose your office, then enter the code sent to this e-mail.<br><br>' +
        'You may add your preparers and reviewers in eFleet under Team and access.' + (remarks ? '<br><br>Remarks: ' + remarks : ''));
      else mail_(r.email, 'eFleet account verification returned: ' + unit, 'Good day!<br><br>The signed letter of <b>' + unit + '</b> for its eFleet account was returned by the Bureau of Equipment.<br><br>' +
        'Reason: ' + remarks + '<br><br>After fixing it, please submit it again: open ' + PORTAL + ', type or choose your office, then press Submit under Account verification.');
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
  try { setupInspections(); } catch (e) { Logger.log('Inspector tabs not set up: ' + e.message); }
  if (!db_().getSheetByName('ReportStats')) try { buildStats(); } catch (e) { Logger.log('ReportStats not built yet: ' + e.message); }
  Logger.log('Registration memos go to Drive folder: ' + memoFolder_().getName());
  Logger.log(Object.keys(offices_()).length + ' reporting offices from the PGD; ' + sh_('Equipment').getLastRow() + ' equipment rows');
}
