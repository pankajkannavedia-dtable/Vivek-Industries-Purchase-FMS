// =====================================================================
// ======================  WEB APP (frontend API)  =====================
// =====================================================================
// Deploy > New deployment > Web app.
// Users, passwords and roles (ADMIN / STAFF) are managed ONLY in the Control Center (hub) sheets
// AUTH_USERS / AUTH_USER_ACCESS (SYSTEM_ID = PURCHASE_FMS). Set HUB_SS_ID below.
// The hub only decides WHO may enter. Inside this app (Users & Permissions) the Admin sets each person's
// role (ADMIN / STAFF / custom), Active/Inactive and menus – kept in the "Page_Access" tab:
//   EMAIL | ROLE | STATUS | ACCESS PAGES   (keys e.g.  DASH,F_INDENT,S1,S2). ADMIN sees every page.
// A role set here wins over the hub role (hub Admin set to Staff here = Staff in Purchase FMS).

const HUB_SS_ID = '1i6HBTqGBdfNYPJUTQdYXxwOYnpq-9rNzzTR-bSHo2Kk';   // spreadsheet that holds the AUTH_* sheets of the Control Center
const HUB_SYSTEM = 'PURCHASE_FMS';
const PAGE_ACC = 'Page_Access';
const NUM_KEYS = ['QTY', 'APPR_QTY', 'RATE', 'PO_QTY', 'RECD_QTY', 'PASS_QTY', 'REJ_QTY', 'BILL_AMT', 'CREDIT_DAYS',
  'DN_AMT', 'PAID_AMT', 'STOCKIN_QTY', 'SEL_RATE', 'DEL_DAYS', 'TRANSPORT', 'LU_CHG', 'LANDED', 'NEG_RATE', 'APR_RATE'];
const DISPLAY = {
  Indent: ['INDENT_NO', 'ITEM_CODE', 'ITEM_DESC', 'QTY', 'UOM', 'STOCK', 'REQ_BY', 'REQUESTER'],
  PO: ['PO_NO', 'VENDOR', 'INDENT_NO', 'ITEM_CODE', 'ITEM_DESC', 'PO_QTY', 'RATE', 'DELIVERY', 'PENDING', 'LINE_STATUS'],
  Receiving: ['REC_ID', 'PO_NO', 'VENDOR', 'ITEM_CODE', 'ITEM_DESC', 'INVOICE_NO', 'RECD_QTY', 'UOM'],
  Bill_Payment: ['INVOICE_NO', 'VENDOR', 'INVOICE_DATE', 'BILL_AMT', 'DN_TOTAL', 'NET_PAY', 'DUE_DT', 'PEND_LINES'],
};
const FORMS = {
  F_INDENT: { tab: 'Indent', title: 'Raise Indent', header: ['REQUESTER', 'REQ_BY'], lines: ['ITEM_CODE', 'QTY'] },
  F_PO: { tab: 'PO', title: 'Direct PO', header: ['PO_NO', 'PO_DATE', 'VENDOR', 'DELIVERY'], lines: ['ITEM_CODE', 'PO_QTY', 'RATE', 'INDENT_NO'], optional: { INDENT_NO: 1 } },
  F_QUOT: { tab: 'Quotation', title: 'Quotation Entry', header: ['INDENT_NO', 'INQ_NO', 'SUPPLIER', 'CONTACT', 'DEL_DAYS', 'PAY_TERMS'], lines: ['ITEM_CODE', 'RATE', 'REMARKS'] },
  F_REC: { tab: 'Receiving', title: 'Material Receipt', header: ['PO_NO', 'INVOICE_NO', 'INVOICE_DATE'], lines: ['ITEM_CODE', 'RECD_QTY'] },
  F_BILL: { tab: 'Bill_Payment', title: 'Bill Entry', header: ['INVOICE_NO', 'VENDOR', 'INVOICE_DATE', 'BILL_AMT', 'CREDIT_DAYS'], lines: [] },
};
const REQUIRED = { ITEM_CODE: 1, QTY: 1, PO_NO: 1, VENDOR: 1, SUPPLIER: 1, RATE: 1, PO_QTY: 1, RECD_QTY: 1, INVOICE_NO: 1, INDENT_NO: 1, BILL_AMT: 1 };

function doGet(e) {
  const t = HtmlService.createTemplateFromFile('Index');
  t.sso = String((e && e.parameter && e.parameter.sso) || '').replace(/[^A-Za-z0-9-]/g, '').slice(0, 64);   // one-time token from the Control Center
  return t.evaluate()
    .setTitle('Vivaan Purchase FMS')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------- auth ----------
// ---------- users / permissions ----------
const allPages_ = () => ['DASH', 'FLOW'].concat(MASTER_PAGES, Object.keys(FORMS), allSteps_().map(s => s.key));
const hashPwd_ = p => 'sha256:' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(p), Utilities.Charset.UTF_8));
const pwdOk_ = (stored, given) => { stored = String(stored || ''); if (!stored) return false; return stored.indexOf('sha256:') === 0 ? stored === hashPwd_(given) : stored === String(given); };
function pagesFor_(role, acc) {
  const all = allPages_();
  if (role === 'ADMIN') return all;                         // ADMIN: every page
  const p = String(acc || '').split(/[,;\s]+/).map(s => s.trim().toUpperCase()).filter(k => all.indexOf(k) >= 0);   // STAFF: ticked pages only
  if (p.indexOf('DASH') < 0) p.unshift('DASH');
  return p;
}
// ---------- Control Center (hub) access ----------
let HUB_SS_OBJ_ = null; const HUB_ROWS_ = {};   // opened / read once per run – the hub spreadsheet is slow to open
function hubRows_(name) {
  if (HUB_ROWS_[name]) return HUB_ROWS_[name];
  if (!HUB_SS_ID || HUB_SS_ID.indexOf('PASTE') === 0) throw new Error('HUB_SS_ID is not set in WebApp.js');
  if (!HUB_SS_OBJ_) HUB_SS_OBJ_ = SpreadsheetApp.openById(HUB_SS_ID);
  const sh = HUB_SS_OBJ_.getSheetByName(name);
  if (!sh) throw new Error('Hub sheet not found: ' + name);
  const v = sh.getDataRange().getValues();
  const h = (v[0] || []).map(x => String(x).trim());
  return HUB_ROWS_[name] = v.slice(1).filter(r => r.some(c => c !== '' && c !== null)).map(r => { const o = {}; h.forEach((k, i) => { o[k] = r[i]; }); return o; });
}
const lc_ = x => String(x == null ? '' : x).trim().toLowerCase();
const isTrue_ = x => x === true || ['true', 'yes', '1', 'y'].indexOf(lc_(x)) >= 0;
function accActive_(r) {
  if (lc_(r.STATUS) !== 'active') return false;
  const now = new Date();
  if (r.VALID_FROM instanceof Date && now < r.VALID_FROM) return false;
  if (r.VALID_TO instanceof Date) { const t = new Date(r.VALID_TO); t.setHours(23, 59, 59, 999); if (now > t) return false; }
  return true;
}
// Everyone who may use this system: [{ email, name, role: 'ADMIN' | 'STAFF', hasPwd }]  (from the hub sheets)
function hubTeam_() {
  const users = hubRows_('AUTH_USERS'), access = hubRows_('AUTH_USER_ACCESS'), roles = {};
  hubRows_('AUTH_ROLES').forEach(r => { if (lc_(r.STATUS) !== 'inactive') roles[String(r.ROLE_ID).trim()] = r; });
  const grant = {}; access.forEach(r => { if (String(r.SYSTEM_ID).trim() === HUB_SYSTEM && accActive_(r)) grant[lc_(r.EMAIL)] = String(r.ROLE_ID).trim(); });
  const out = [];
  users.forEach(u => {
    const email = lc_(u.EMAIL); if (!email || lc_(u.STATUS) !== 'active') return;
    const rid = grant[email], role = rid && roles[rid];
    if (role) out.push({ email, name: String(u.FULL_NAME || '').trim(), hasPwd: String(u.PASSWORD || '') !== '',
      role: (String(role.ROLE_CODE).trim().toUpperCase() === 'ADMIN' || isTrue_(role.IS_SYSTEM_ADMIN)) ? 'ADMIN' : 'STAFF' });   // the role given to this system decides
    else if (isTrue_(u.IS_SUPER_ADMIN)) out.push({ email, name: String(u.FULL_NAME || '').trim(), hasPwd: String(u.PASSWORD || '') !== '', role: 'ADMIN' });   // same rule as the hub
  });
  return out;
}
// { ok, role, name, acc } or { error }  — cached 60 s so every click does not re-read the hub
function hubAccess_(email, fresh) {
  email = lc_(email);
  const c = CacheService.getScriptCache(), hit = !fresh && c.get('H_' + email);
  if (hit) return JSON.parse(hit);
  const t = hubTeam_().filter(x => x.email === email)[0], rec = accRec_(email);
  let res;
  if (!t) res = { error: 'You do not have access to Purchase FMS. Contact the administrator.' };
  else if (rec && rec.status !== 'Active') res = { error: 'Your access to Purchase FMS is switched off. Contact the administrator.' };
  else res = { ok: true, role: (rec && rec.role) || t.role, name: t.name, acc: rec ? rec.acc : '' };   // role set in Purchase wins over the hub role
  c.put('H_' + email, JSON.stringify(res), 60);
  return res;
}

// ---------- role / status / menus of each person (set in Users & Permissions) ----------
const normRole_ = r => String(r || '').trim().replace(/\s+/g, ' ').toUpperCase().slice(0, 30);
function accSheet_() {
  const ss = getSS_();
  let sh = ss.getSheetByName(PAGE_ACC);
  if (!sh) { sh = ss.insertSheet(PAGE_ACC); sh.appendRow(['EMAIL', 'ROLE', 'STATUS', 'ACCESS PAGES']); sh.setFrozenRows(1); }
  if (String(sh.getRange(1, 2).getValue()).trim().toUpperCase() === 'ACCESS PAGES') {   // first (2-column) layout → add ROLE / STATUS
    sh.insertColumnsAfter(1, 2); sh.getRange(1, 2, 1, 2).setValues([['ROLE', 'STATUS']]);
    const n = sh.getLastRow() - 1; if (n > 0) sh.getRange(2, 2, n, 2).setValues(new Array(n).fill(['', 'Active']));
  }
  const v = sh.getDataRange().getValues();
  return { sh, v, ix: { E: 0, R: 1, S: 2, A: 3 } };
}
const recOf_ = r => ({ role: normRole_(r[1]), status: lc_(r[2]) === 'inactive' ? 'Inactive' : 'Active', acc: String(r[3] || '') });
function accRec_(email) {
  email = lc_(email);
  const c = CacheService.getScriptCache(), hit = c.get('R_' + email);
  if (hit !== null) return hit === '-' ? null : JSON.parse(hit);
  const { v } = accSheet_(); let rec = null;
  for (let r = 1; r < v.length; r++) if (lc_(v[r][0]) === email) rec = recOf_(v[r]);
  c.put('R_' + email, rec ? JSON.stringify(rec) : '-', 21600);
  return rec;
}
function rolesList_(users) {
  let saved = []; try { saved = JSON.parse(PropertiesService.getScriptProperties().getProperty('ROLES') || '[]'); } catch (e) {}
  const set = {}; ['ADMIN', 'STAFF'].concat(saved, (users || []).map(x => x.role)).forEach(r => { r = normRole_(r); if (r) set[r] = 1; });
  return ['ADMIN'].concat(Object.keys(set).filter(r => r !== 'ADMIN').sort());
}
function roleAdd_(p) {
  const r = normRole_(p.role);
  if (!r || !/^[A-Z0-9][A-Z0-9 &\/._-]*$/.test(r)) throw new Error('Role name: letters / numbers only');
  const pr = PropertiesService.getScriptProperties();
  let saved = []; try { saved = JSON.parse(pr.getProperty('ROLES') || '[]'); } catch (e) {}
  if (rolesList_(usersList_().users).indexOf(r) >= 0) throw new Error('Role "' + r + '" already exists');
  saved.push(r); pr.setProperty('ROLES', JSON.stringify(saved));
  return { roles: rolesList_(usersList_().users), key: r };
}

// ---------- sign in ----------
function newSession_(email, a) {
  const user = { email, role: a.role, name: a.name || '', pages: pagesFor_(a.role, a.acc) };
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('S_' + token, JSON.stringify(user), 21600);
  let boot = null; try { boot = { meta: meta_(user), dash: dash_(user) }; } catch (e) {}   // saves a 2nd round-trip
  return { token, user, boot };
}
// own link: email + password (same password as in the hub's AUTH_USERS sheet) — access still comes from the hub
function login(email, pwd) {
  email = lc_(email);
  const u = hubRows_('AUTH_USERS').filter(r => lc_(r.EMAIL) === email)[0];
  if (!u || !pwdOk_(u.PASSWORD, pwd)) throw new Error('Invalid email or password');
  if (lc_(u.STATUS) !== 'active') throw new Error('Account is not active');
  const a = hubAccess_(email, true);
  if (a.error) throw new Error(a.error);
  return newSession_(email, a);
}
// opened from the Control Center: one-time token → signed in, no login page
function ssoLogin(sso) {
  sso = String(sso || '').trim();
  if (!/^[A-Za-z0-9-]{20,64}$/.test(sso)) throw new Error('Invalid sign-in link. Please open Purchase FMS again from the Control Center.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  let email;
  try {
    const sh = SpreadsheetApp.openById(HUB_SS_ID).getSheetByName('AUTH_SSO_TOKENS');
    if (!sh) throw new Error('Sign-in service not ready');
    const v = sh.getDataRange().getValues(); let row = -1;
    for (let r = v.length - 1; r >= 1; r--) if (String(v[r][0]) === sso) { row = r; break; }
    if (row < 0) throw new Error('Sign-in link not recognised. Please open Purchase FMS again from the Control Center.');
    const x = v[row];
    if (String(x[2]).trim() !== HUB_SYSTEM) throw new Error('This sign-in link is for another system.');
    if (isTrue_(x[5])) throw new Error('This sign-in link was already used. Please open Purchase FMS again from the Control Center.');
    if (x[4] instanceof Date && new Date() > x[4]) throw new Error('Sign-in link expired. Please open Purchase FMS again from the Control Center.');
    sh.getRange(row + 1, 6).setValue(true);
    email = lc_(x[1]);
  } finally { lock.releaseLock(); }
  const a = hubAccess_(email, true);
  if (a.error) throw new Error(a.error);
  return newSession_(email, a);
}
function logout(token) { CacheService.getScriptCache().remove('S_' + token); return true; }
function session_(token) {
  const c = CacheService.getScriptCache();
  const s = token && c.get('S_' + token);
  if (!s) throw new Error('AUTH');
  c.put('S_' + token, s, 21600);
  const u = JSON.parse(s);
  // access changes made in the hub (removed / deactivated / role) and menu ticks apply immediately
  let a; try { a = hubAccess_(u.email); } catch (e) { a = { ok: true, role: u.role, name: u.name }; }   // hub unreachable → keep the current session
  if (a.error) { c.remove('S_' + token); throw new Error('AUTH'); }
  u.role = a.role; u.name = a.name || u.name; u.pages = pagesFor_(a.role, a.acc);
  return u;
}
function adminOnly_(u) { if (u.role !== 'ADMIN') throw new Error('Admin only'); }

function pageCatalog_() {
  const g = [{ name: 'General', pages: [{ k: 'DASH', t: 'Dashboard', fixed: true }, { k: 'FLOW', t: 'Process Flow' }] },
    { name: 'Masters', pages: [{ k: 'M_PROD', t: 'Products' }, { k: 'M_VEND', t: 'Vendors' }, { k: 'M_CLIENT', t: 'Clients' }] },
    { name: 'Entry', pages: Object.keys(FORMS).map(k => ({ k, t: FORMS[k].title })) }];
  const names = { Indent: 'Indent & Sourcing', PO: 'Purchase Order', Receiving: 'Receiving & QC', Bill_Payment: 'Bill & Payment' };
  Object.keys(names).forEach(tab => g.push({ name: names[tab], pages: allSteps_().filter(s => s.tab === tab).map(s => ({ k: s.key, t: 'Step ' + stepDisp_(s.step.no) + ' · ' + s.step.what })) }));
  return g;
}
// Users & Permissions (admin): people come from the hub – here role, status and menus of each person are set
function usersList_() {
  const rec = {}; const { v } = accSheet_();
  for (let r = 1; r < v.length; r++) rec[lc_(v[r][0])] = recOf_(v[r]);
  const users = hubTeam_().map(t => {
    const x = rec[t.email], role = (x && x.role) || t.role;
    return { email: t.email, name: t.name, role, status: x ? x.status : 'Active', hasPwd: t.hasPwd, pages: pagesFor_(role, x ? x.acc : '') };
  }).sort((a, b) => (a.role === 'ADMIN' ? 0 : 1) - (b.role === 'ADMIN' ? 0 : 1) || a.email.localeCompare(b.email));
  return { users, catalog: pageCatalog_(), roles: rolesList_(users) };
}
// save role / status / menus of many people in one go (permission matrix)
function usersBulk_(u, p) {
  const ch = p.changes || []; if (!ch.length) return usersList_();
  const all = allPages_(), team = {}; hubTeam_().forEach(t => { team[t.email] = t; });
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const { sh, v } = accSheet_(), at = {};
    for (let r = 1; r < v.length; r++) at[lc_(v[r][0])] = r;
    const put = {}, drop = [];
    ch.forEach(c => {
      const email = lc_(c.email);
      if (!team[email]) throw new Error('User not found (add access in the Control Center first): ' + email);
      const role = normRole_(c.role) || 'STAFF', status = c.status === 'Inactive' ? 'Inactive' : 'Active';
      if (email === u.email && (role !== 'ADMIN' || status !== 'Active')) throw new Error('You cannot remove your own admin access or deactivate yourself');
      const acc = role === 'ADMIN' ? '' : (c.pages || []).map(x => String(x).toUpperCase()).filter(x => all.indexOf(x) >= 0 && x !== 'DASH').join(',');
      const row = [email, role, status, acc];
      if (at[email]) sh.getRange(at[email] + 1, 1, 1, 4).setValues([row]);
      else { sh.appendRow(row); at[email] = sh.getLastRow() - 1; }
      put['R_' + email] = JSON.stringify({ role, status, acc }); drop.push('H_' + email);
    });
    const c = CacheService.getScriptCache();
    c.putAll(put, 21600); c.removeAll(drop);   // live effect for logged-in users
    SpreadsheetApp.flush();
    return usersList_();
  } finally { lock.releaseLock(); }
}

function allow_(u, key) { if (u.pages.indexOf(key) < 0) throw new Error('No access to this page'); }
function allowAny_(u, keys) { if (!keys.some(k => u.pages.indexOf(k) >= 0)) throw new Error('No access to this page'); }

// ---------- metadata ----------
function allSteps_() {
  const out = [];
  TABS.forEach(t => t.blocks.forEach(b => { if (b.type === 'step') out.push({ key: 'S' + b.no, tab: t.name, step: b }); }));
  return out;
}
function field_(tab, key) {
  const t = TABS.find(x => x.name === tab);
  for (const b of t.blocks) {
    const list = b.type === 'input' ? b.cols : (b.extras || []);
    const f = list.find(x => x.key === key);
    if (f) return f;
  }
  return { key, label: key };
}
function fmeta_(tab, key) {
  const f = field_(tab, key);
  let type = 'text';
  if (f.formula || f.auto) type = 'ro';
  else if (f.date) type = 'date';
  else if (f.options) type = 'select';
  else if (f.list === 'ITEMS' || key === 'ITEM_CODE') type = 'item';
  else if (f.list === 'VENDORS' || key === 'VENDOR' || key === 'SUPPLIER') type = 'vendor';
  else if (NUM_KEYS.indexOf(key) >= 0) type = 'num';
  return { key, label: f.label, type, options: f.options || null, req: !!REQUIRED[key] };
}

function api(token, action, p) {
  try {
    const u = session_(token);
    p = p || {};
    if (PropertiesService.getDocumentProperties().getProperty('FMS_LAYOUT') !== FMS_LAYOUT)   // sheet columns not upgraded yet → stop, so nothing is written in the wrong column
      throw new Error('Sheet layout update pending \u2013 Admin: open the sheet and run Purchase FMS \u203a Repair formats & formulas (keeps data)');
    switch (action) {
      case 'meta': return ok_(meta_(u));
      case 'boot': return ok_({ meta: meta_(u), dash: dash_(u) });
      case 'dash': return ok_(dash_(u));
      case 'rows': allow_(u, p.step); return ok_(rows_(p.step, p.mode, u));
      case 'undoStep': allow_(u, p.step); return ok_(undoStep_(u, p));
      case 'complete': allow_(u, p.step); return ok_(complete_(u, p));
      case 'completeBatch': allow_(u, p.step); return ok_(completeBatch_(u, p));
      case 'deleteIndent': allow_(u, p.step); return ok_(deleteIndent_(u, p));
      case 'submit': allow_(u, p.form); return ok_(submit_(u, p));
      case 'formList': allow_(u, p.form); return ok_(formList_(u, p.form));
      case 'entrySave': allow_(u, p.form); return ok_(entrySave_(u, p));
      case 'entryDelete': allow_(u, p.form); return ok_(entryDelete_(u, p));
      case 'indentLines': return ok_(indentLines_(p.indentNo));
      case 'rfqVendors': allow_(u, RFQ_STEP); return ok_(rfqVendors_());
      case 'rfqCreate': allow_(u, RFQ_STEP); return ok_(rfqCreate_(u, p));
      case 'rfqList': allow_(u, RFQ_STEP); return ok_(rfqList_(p.indentNo, p.inq));
      case 'rfqMark': allow_(u, RFQ_STEP); return ok_(rfqMark_(u, p));
      case 'rfqDone': allow_(u, RFQ_STEP); return ok_(rfqDone_(u, p));
      case 'rfqCancel': allow_(u, RFQ_STEP); return ok_(rfqCancel_(u, p));
      case 'cmpVendors': allow_(u, CMP_STEP); return ok_(rfqVendors_());
      case 'cmpLoad': allow_(u, CMP_STEP); return ok_(cmpLoad_(p.indentNo));
      case 'cmpSave': allow_(u, CMP_STEP); return ok_(cmpSave_(u, p));
      case 'aprLoad': allow_(u, APR_STEP); return ok_(cmpLoad_(p.indentNo, 4));
      case 'aprSave': allow_(u, APR_STEP); return ok_(aprSave_(u, p));
      case 'poQueue': allow_(u, PO_STEP); return ok_(poQueue_());
      case 'poPreview': allow_(u, PO_STEP); return ok_({ html: poPreview_(u, p) });
      case 'poCreate': allow_(u, PO_STEP); return ok_(poCreate_(u, p));
      case 'poInfo': allow_(u, PO_STEP); return ok_(poInfo_(p.poNo));
      case 'poPdf': allow_(u, PO_STEP); return ok_(poPdfMake_(u, p));
      case 'poMark': allow_(u, PO_STEP); return ok_(poMark_(u, p));
      case 'poCancel': allow_(u, PO_STEP); return ok_(poCancel_(u, p));
      case 'fupSave': allow_(u, FUP_STEP); return ok_(fupSave_(u, p));
      case 'fupShort': allow_(u, FUP_STEP); return ok_(fupShort_(u, p));
      case 'qcQueue': allow_(u, QC_STEP); return ok_(qcQueue_());
      case 'qcSave': allow_(u, QC_STEP); return ok_(qcSave_(u, p));
      case 'retQueue': allow_(u, RET_STEP); return ok_(retQueue_());
      case 'stkList': allow_(u, STK_STEP); return ok_(stkList_(p.mode));
      case 'stkPush': allow_(u, STK_STEP); return ok_(stkPush_(u, p));
      case 'dnPreview': allow_(u, RET_STEP); return ok_({ html: dnPreview_(u, p) });
      case 'retSave': allow_(u, RET_STEP); return ok_(retSave_(u, p));
      case 'dnInfo': allow_(u, RET_STEP); return ok_(dnInfo_(p.dnNo));
      case 'dnMark': allow_(u, RET_STEP); return ok_(dnMark_(u, p));
      case 'recvQueue': allowAny_(u, [REC_STEP, 'F_REC']); return ok_(recvQueue_());
      case 'recvSave': allowAny_(u, [REC_STEP, 'F_REC']); return ok_(recvSave_(u, p));
      case 'rfqInfo': allow_(u, 'F_QUOT'); return ok_(rfqInfo_(p.indentNo));
      case 'poCandidates': return ok_(poCandidates_());
      case 'poLines': return ok_(poLines_(p.poNo));
      case 'autoIndent': if (u.role !== 'ADMIN') throw new Error('Admin only'); return ok_(raiseIndentsCore_());
      case 'saveUi': adminOnly_(u); return ok_(uiSave_(u, p));
      case 'users': adminOnly_(u); return ok_(usersList_());
      case 'usersBulk': adminOnly_(u); return ok_(usersBulk_(u, p));
      case 'roleAdd': adminOnly_(u); return ok_(roleAdd_(p));
      case 'masterList': allow_(u, MASTER_PAGE[p.type]); return ok_(masterList_(p.type));
      case 'masterAdd': allow_(u, MASTER_PAGE[p.type]); return ok_(masterAdd_(u, p.type, p.rec || {}));
      default: throw new Error('Unknown action');
    }
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}
function ok_(data) { return { ok: true, data }; }

function meta_(u) {
  const steps = allSteps_().filter(s => u.pages.indexOf(s.key) >= 0).map(s => ({
    key: s.key, tab: s.tab, no: stepDisp_(s.step.no), what: s.step.what, who: s.step.who, status: s.step.status,
    tat: s.step.tatHrs,
    extras: (s.step.extras || []).map(x => fmeta_(s.tab, x.key)),
  }));
  const forms = Object.keys(FORMS).filter(k => u.pages.indexOf(k) >= 0).map(k => {
    const f = FORMS[k];
    const fm = x => { const o = fmeta_(f.tab, x); if ((f.optional || {})[x]) { o.req = false; o.label += ' (optional)'; } return o; };
    return { key: k, tab: f.tab, title: f.title, header: f.header.map(fm), lines: f.lines.map(fm), list: !!LIST_FIELDS[k] };
  });
  const ss = getSS_();
  const lists = ss.getSheetByName(LISTS), ln = lists ? lists.getLastRow() : 0;
  const vendors = ln > 1 ? lists.getRange(2, 1, ln - 1, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean) : [];
  return { user: u, steps, forms, items: itemsCached_(), vendors, ui: uiGet_(u.email), uiDefault: uiDefault_() };
}

// Item master for the web app (Inventory + last ledger rate). Cached 5 min so the app opens fast.
function itemsCached_() {
  const c = CacheService.getScriptCache(), n = Number(c.get('ITEMS_N') || 0);
  if (n) { const parts = c.getAll(Array.from({ length: n }, (_, i) => 'ITEMS_' + i)); const s = Array.from({ length: n }, (_, i) => parts['ITEMS_' + i]);
    if (s.every(x => x)) try { return JSON.parse(s.join('')); } catch (e) {} }
  const items = itemsBuild_(), js = JSON.stringify(items), size = 90000, put = {};
  for (let i = 0; i * size < js.length; i++) put['ITEMS_' + i] = js.substr(i * size, size);
  put.ITEMS_N = String(Object.keys(put).length);
  try { c.putAll(put, 300); } catch (e) {}
  return items;
}
function itemsBuild_() {
  const ss = getSS_();
  // last purchase rate per SKU from STOCK_LEDGER (latest DATE_IN wins)
  const led = {}, lsh = ss.getSheetByName(LEDGER), tz = Session.getScriptTimeZone();
  if (lsh && lsh.getLastRow() > 1) lsh.getRange(2, 1, lsh.getLastRow() - 1, 6).getValues().forEach(r => {
    const k = String(r[0]).trim(); if (!k || r[5] === '' || isNaN(Number(r[5]))) return;
    const t = r[3] instanceof Date ? r[3].getTime() : 0;
    if (!led[k] || t >= led[k].t) led[k] = { t, rate: Number(r[5]), vendor: String(r[2] || ''), date: r[3] instanceof Date ? Utilities.formatDate(r[3], tz, 'dd/MM/yyyy') : String(r[3] || '') };
  });
  const ish = ss.getSheetByName(INV), il = ish.getLastRow();
  if (il < 2) return [];
  return ish.getRange(2, 1, il - 1, 11).getValues()                // only SKU..reorder_point columns
    .filter(r => r[0] !== '').map(r => { const L = led[String(r[0]).trim()] || {};
      return [String(r[0]).trim(), String(r[1]), String(r[5]), String(r[2] || ''), typeof r[6] === 'number' ? Math.round(r[6] * 100) / 100 : r[6],
        typeof r[10] === 'number' ? Math.round(r[10] * 100) / 100 : r[10], L.rate === undefined ? '' : L.rate, L.vendor || '', L.date || '']; });   // code, name, uom, category, stock, reorder, lastRate, lastVendor, lastDate
}

// ---------- UI settings (per user + admin default for everyone) ----------
const UI_KEYS = ['font', 'size', 'density', 'accent', 'nav', 'th', 'zebra'];
function uiClean_(o) { const r = {}; o = o || {}; UI_KEYS.forEach(k => { if (o[k] !== undefined && o[k] !== null && o[k] !== '') r[k] = o[k]; }); return r; }
function uiDefault_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('UI_DEFAULT') || '{}'); } catch (e) { return {}; } }
function uiGet_(email) {
  let mine = {};
  try { mine = JSON.parse(PropertiesService.getScriptProperties().getProperty('UI_' + String(email).toLowerCase()) || '{}'); } catch (e) {}
  return Object.assign({}, uiDefault_(), mine);
}
function uiSave_(u, p) {
  const props = PropertiesService.getScriptProperties(), key = 'UI_' + String(u.email).toLowerCase();
  if (p.scope === 'all') {
    if (u.role !== 'ADMIN') throw new Error('Admin only');
    props.setProperty('UI_DEFAULT', JSON.stringify(uiClean_(p.ui)));
    props.deleteProperty(key);                                   // admin follows the new default too
  } else if (p.scope === 'reset') {
    props.deleteProperty(key);
  } else {
    props.setProperty(key, JSON.stringify(uiClean_(p.ui)));
  }
  return { ui: uiGet_(u.email), uiDefault: uiDefault_() };
}

// ---------- data helpers ----------
function lastDataRow_(sh, map) {
  const col = sh.getRange(DATA_ROW, map.TS, LAST_ROW - DATA_ROW + 1, 1).getValues();
  for (let i = col.length - 1; i >= 0; i--) if (col[i][0] !== '') return DATA_ROW + i;
  return DATA_ROW - 1;
}
function readTab_(tab, valuesOnly) {
  const sh = getSS_().getSheetByName(tab);
  const map = buildMaps_().maps[tab];
  const last = lastDataRow_(sh, map);
  if (last < DATA_ROW) return { sh, map, vals: [], disp: [] };
  const rg = sh.getRange(DATA_ROW, 1, last - DATA_ROW + 1, sh.getLastColumn());
  return { sh, map, vals: rg.getValues(), disp: valuesOnly ? [] : rg.getDisplayValues() };
}
function isoDate_(v) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : ''; }
function toCell_(key, v) {
  if (v === null || v === undefined) return '';
  v = String(v).trim();
  if (v === '') return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(v)) { const p = v.split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
  if (NUM_KEYS.indexOf(key) >= 0 && /^-?\d+(\.\d+)?$/.test(v)) return Number(v);
  return v;
}

// ---------- dashboard ----------
function dash_(u) {
  const now = new Date(), today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const cache = {};
  const out = allSteps_().filter(s => u.pages.indexOf(s.key) >= 0).map(s => {
    const d = cache[s.tab] || (cache[s.tab] = readTab_(s.tab, true));
    const P = d.map['S' + s.step.no + '_PLANNED'] - 1, A = d.map['S' + s.step.no + '_ACTUAL'] - 1;
    let pending = 0, overdue = 0, doneToday = 0, done = 0;
    d.vals.forEach(r => {
      if (r[P] === '' || r[P] === null) return;
      if (r[A] === '') { pending++; if (r[P] instanceof Date && r[P] < now) overdue++; }
      else { done++; if (r[A] instanceof Date && r[A] >= today) doneToday++; }
    });
    return { key: s.key, pending, overdue, doneToday, done };
  });
  return out;
}

// ---------- step rows ----------
function rows_(stepKey, mode, u) {
  const s = allSteps_().find(x => x.key === stepKey);
  const d = readTab_(s.tab), m = d.map, no = s.step.no;
  const P = m['S' + no + '_PLANNED'] - 1, A = m['S' + no + '_ACTUAL'] - 1, D = m['S' + no + '_DOER'] - 1,
        S = m['S' + no + '_STATUS'] - 1, DL = m['S' + no + '_DELAY'] - 1;
  const show = (stepKey === CMP_STEP || stepKey === APR_STEP ? ['INDENT_NO', 'INQ_NO', 'RFQ_VENDORS'].concat(DISPLAY[s.tab].slice(1)) : DISPLAY[s.tab]).concat((s.step.extras || []).filter(x => x.formula || x.auto).map(x => x.key));
  const VIRT = { STOCK: 'Current Stock' };              // not stored in the sheet – live from Inventory
  const cols = show.map(k => ({ key: k, label: VIRT[k] || field_(s.tab, k).label }));
  const extras = (s.step.extras || []).filter(x => !x.formula && !x.auto);
  let live = null;
  const liveStock = code => { if (!live) { live = {}; itemsCached_().forEach(it => live[String(it[0]).toUpperCase()] = it[4]); } const v = live[String(code).trim().toUpperCase()]; return v === undefined ? '' : String(v); };
  const now = new Date(), why = mode === 'done' ? undoCtx_(s) : null;
  const refOf = s.tab === 'Indent' ? null : refIndex_(s.tab);      // Indent No + Inquiry No for PO / Receiving / Bill rows
  if (refOf) cols.unshift({ key: 'REF', label: 'Indent No / Inquiry No' });
  let rows = [];
  d.vals.forEach((r, i) => {
    if (r[P] === '' || r[P] === null) return;
    const pend = r[A] === '';
    if ((mode === 'done') === pend) return;
    const ex = {};
    extras.forEach(x => { const c = m[x.key] - 1; ex[x.key] = x.date ? isoDate_(r[c]) : d.disp[i][c]; });
    rows.push({
      row: DATA_ROW + i,
      cells: (refOf ? [refOf(k => m[k] ? r[m[k] - 1] : '').map(x => x.i + (x.q ? ' / ' + x.q : '')).join(', ')] : []).concat(show.map(k => m[k] ? d.disp[i][m[k] - 1] : (k === 'STOCK' ? liveStock(r[m.ITEM_CODE - 1]) : ''))),
      ref: refOf ? refOf(k => m[k] ? r[m[k] - 1] : '') : null,
      planned: d.disp[i][P], actual: d.disp[i][A], doer: d.disp[i][D], status: d.disp[i][S], delay: d.disp[i][DL],
      overdue: pend && r[P] instanceof Date && r[P] < now,
      ts: r[A] instanceof Date ? r[A].getTime() : 0,
      extras: ex,
      // delete entry: Admin or the person who did it, and only while the next step is not done yet
      canDel: !pend && !!u && (u.role === 'ADMIN' || String(r[D]).trim().toLowerCase() === u.email),
      lock: !pend && why ? why(k => m[k] ? r[m[k] - 1] : '') : '',
    });
  });
  if (mode === 'done') { rows.sort((a, b) => b.ts - a.ts); rows = rows.slice(0, 300); }
  return { cols, rows };
}

// Indent No + Inquiry No for a row of the PO / Receiving / Bill tab → [{ i: 'IND-0003', q: 'INQ-0001' }, …]
function refIndex_(tab) {
  const ind = readTab_('Indent', true), im = ind.map, inq = {};
  ind.vals.forEach(r => { const n = String(r[im.INDENT_NO - 1] || '').trim(), q = String(r[im.INQ_NO - 1] || '').trim(); if (n && q && !inq[n]) inq[n] = q; });
  const po = readTab_('PO', true), pm = po.map, byPo = {};
  po.vals.forEach(r => { const p = String(r[pm.PO_NO - 1] || '').trim(), n = String(r[pm.INDENT_NO - 1] || '').trim(); if (!p) return; const a = byPo[p] || (byPo[p] = []); if (n && a.indexOf(n) < 0) a.push(n); });
  const out = list => list.filter((v, i, a) => v && a.indexOf(v) === i).map(n => ({ i: n, q: inq[n] || '' }));
  if (tab === 'PO') return g => out([String(g('INDENT_NO') || '').trim()]);
  if (tab === 'Receiving') return g => out(byPo[String(g('PO_NO') || '').trim()] || []);
  if (tab === 'Bill_Payment') {
    const rc = readTab_('Receiving', true), rm = rc.map, byInv = {};
    rc.vals.forEach(r => { const k = String(r[rm.INVOICE_NO - 1] || '').trim().toUpperCase(); if (!k) return; (byInv[k] = byInv[k] || []).push.apply(byInv[k], byPo[String(r[rm.PO_NO - 1] || '').trim()] || []); });
    return g => out(byInv[String(g('INVOICE_NO') || '').trim().toUpperCase()] || []);
  }
  return null;
}

// ---------- delete (undo) a completed step entry → line goes back to Pending ----------
// Blocked when anything after it already happened, otherwise the flow breaks.
function undoCtx_(s) {
  const no = s.step.no, nxt = allSteps_().filter(x => x.tab === s.tab && x.step.trigger === 'S' + no + '_ACTUAL');
  const KK = (a, b) => String(a).trim().toLowerCase() + '|' + String(b).trim().toLowerCase();
  let bill = null;
  if (s.tab === 'Receiving' && no === 10) {           // stock-in feeds the vendor bill
    bill = {}; const b = readTab_('Bill_Payment', true), bm = b.map;
    b.vals.forEach(r => { if (r[bm.S11_ACTUAL - 1] !== '') bill[KK(r[bm.INVOICE_NO - 1], r[bm.VENDOR - 1])] = 1; });
  }
  return g => {
    for (const x of nxt) if (g('S' + x.step.no + '_ACTUAL') !== '') return 'Step ' + stepDisp_(x.step.no) + ' (' + x.step.what + ') is already done';
    if (s.tab === 'Indent' && no === 4 && (Number(g('PO_QTY_RAISED')) || 0) > 0) return 'PO already raised for this item';
    if (s.tab === 'PO' && no === 7 && (Number(g('RECD_QTY')) || 0) > 0) return 'Material already received on this PO line';
    if (s.tab === 'Receiving' && no === 10) return 'Stock is already added to IMS \u2013 correct it in IMS';
    if (s.tab === 'Receiving' && no === 14) return 'Debit note ' + g('DN_NO') + ' is already made';
    if (bill && bill[KK(g('INVOICE_NO'), g('VENDOR'))]) return 'Bill for this invoice is already processed (Step 11)';
    return '';
  };
}
function undoStep_(u, p) {
  const s = allSteps_().find(x => x.key === p.step); if (!s) throw new Error('Unknown step');
  const rows = (p.rows || []).map(Number).filter(r => r >= DATA_ROW);
  if (!rows.length) throw new Error('Nothing selected');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const d = readTab_(s.tab, true), m = d.map, no = s.step.no, why = undoCtx_(s);
    const A = m['S' + no + '_ACTUAL'], ex = (s.step.extras || []).filter(x => !x.formula && !x.auto).map(x => m[x.key]);
    rows.forEach(r => {
      const v = d.vals[r - DATA_ROW]; if (!v) throw new Error('Data changed \u2013 refresh and try again');
      const g = k => m[k] ? v[m[k] - 1] : '', name = g('ITEM_CODE') || g('INVOICE_NO') || ('row ' + r);
      if (g('S' + no + '_ACTUAL') === '') throw new Error(name + ' is already pending \u2013 refresh and try again');
      if (u.role !== 'ADMIN' && String(g('S' + no + '_DOER')).trim().toLowerCase() !== u.email) throw new Error('Only the person who did this step or an Admin can delete the entry');
      const w = why(g); if (w) throw new Error(name + ': ' + w + ' \u2013 delete that entry first');
    });
    if (s.key === QC_STEP) (s.step.extras || []).forEach(x => ex.push(m[x.key]));      // QC fields are written by the app – clear them too
    rows.forEach(r => { d.sh.getRange(r, A, 1, 3).clearContent(); ex.forEach(c => d.sh.getRange(r, c).clearContent()); });   // Actual, Doer, Status + step fields
    if (s.key === RFQ_STEP && m.INQ_NO) {                  // rate request: clear Inquiry No, cancel the request if no line uses it anymore
      const gone = {}, undone = {}; rows.forEach(r => { undone[r] = 1; const q = d.vals[r - DATA_ROW][m.INQ_NO - 1]; if (q) gone[q] = 1; d.sh.getRange(r, m.INQ_NO).clearContent(); if (m.RFQ_VENDORS) d.sh.getRange(r, m.RFQ_VENDORS, 1, 3).clearContent(); });
      d.vals.forEach((v, i) => { if (!undone[DATA_ROW + i]) delete gone[v[m.INQ_NO - 1]]; });
      const rl = getSS_().getSheetByName(RFQ_SHEET);
      if (rl && rl.getLastRow() > 1 && Object.keys(gone).length) rl.getRange(2, 1, rl.getLastRow() - 1, 7).getValues().forEach((x, i) => { if (gone[x[0]]) rl.getRange(i + 2, 7).setValue('Cancelled'); });
    }
    SpreadsheetApp.flush(); recalc_(s.tab);
    return { undone: rows.length };
  } finally { lock.releaseLock(); }
}

function complete_(u, p) {
  const s = allSteps_().find(x => x.key === p.step);
  if (p.step === FUP_STEP) throw new Error('Dispatch follow-up closes on its own when material is received \u2013 or use Accept Shortfall');
  if ([QC_STEP, STK_STEP, RET_STEP].indexOf(p.step) >= 0) throw new Error('Use the ' + (p.step === QC_STEP ? 'Quality Check' : p.step === RET_STEP ? 'Goods Return' : 'Quality Check (stock-in is automatic)') + ' page for this step');
  if (s.step.status.indexOf(p.status) < 0) throw new Error('Choose a valid status');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = getSS_().getSheetByName(s.tab), m = buildMaps_().maps[s.tab], no = s.step.no, row = Number(p.row);
    if (row < DATA_ROW) throw new Error('Bad row');
    if (sh.getRange(row, m['S' + no + '_PLANNED']).getValue() === '') throw new Error('Previous step is not complete yet');
    if (sh.getRange(row, m['S' + no + '_ACTUAL']).getValue() !== '') throw new Error('This step is already done');
    (s.step.extras || []).filter(x => !x.formula && !x.auto).forEach(x => {
      if (p.extras && p.extras[x.key] !== undefined) sh.getRange(row, m[x.key]).setValue(toCell_(x.key, p.extras[x.key]));
    });
    sh.getRange(row, m['S' + no + '_STATUS']).setValue(p.status);
    sh.getRange(row, m['S' + no + '_ACTUAL']).setValue(new Date());
    sh.getRange(row, m['S' + no + '_DOER']).setValue(u.email);
    SpreadsheetApp.flush();
    recalc_(s.tab);
    return { row };
  } finally { lock.releaseLock(); }
}

function completeBatch_(u, p) {
  const s = allSteps_().find(x => x.key === p.step);
  if (p.step === FUP_STEP) throw new Error('Dispatch follow-up closes on its own when material is received \u2013 or use Accept Shortfall');
  if ([QC_STEP, STK_STEP, RET_STEP].indexOf(p.step) >= 0) throw new Error('Use the ' + (p.step === QC_STEP ? 'Quality Check' : p.step === RET_STEP ? 'Goods Return' : 'Quality Check (stock-in is automatic)') + ' page for this step');
  const items = (p.items || []).filter(it => it && it.status);
  const add = (p.add || []).filter(a => a && String(a.ITEM_CODE || '').trim());
  if (!items.length && !add.length) throw new Error('Nothing to submit');
  items.forEach(it => { if (s.step.status.indexOf(it.status) < 0) throw new Error('Choose a valid status'); });
  if (add.length) {
    if (s.tab !== 'Indent' || s.step.no !== 1) throw new Error('Items can only be added at Indent Approval');
    if (!p.indentNo) throw new Error('Indent No missing');
    add.forEach(a => { if (!(Number(a.QTY) > 0)) throw new Error('Enter qty for new item ' + a.ITEM_CODE); });
  }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = getSS_().getSheetByName(s.tab), m = buildMaps_().maps[s.tab], no = s.step.no, now = new Date(), done = [];
    // 1) append newly added lines to the same indent (one write per column)
    if (add.length) {
      const row = lastDataRow_(sh, m) + 1;
      if (row + add.length - 1 > LAST_ROW) throw new Error(s.tab + ' sheet is full – add rows');
      writeCols_(sh, m, row, add.map(a => ({ TS: now, INDENT_NO: p.indentNo, ITEM_CODE: String(a.ITEM_CODE).trim(), QTY: toCell_('QTY', a.QTY),
        REQ_BY: toCell_('REQ_BY', a.REQ_BY), REQUESTER: p.requester || u.email })), ['TS', 'INDENT_NO', 'ITEM_CODE', 'QTY', 'REQ_BY', 'REQUESTER']);
      add.forEach((a, i) => items.push({ row: row + i, status: 'Approved', extras: { APPR_QTY: a.APPR_QTY || a.QTY }, isNew: true }));
      SpreadsheetApp.flush();
    }
    // 2) mark every line – read the block once, change it in memory, write it back once
    const rows = items.map(it => Number(it.row)).filter(r => r >= DATA_ROW);
    if (!rows.length) return { rows: [], added: add.length };
    const r0 = Math.min.apply(null, rows), n = Math.max.apply(null, rows) - r0 + 1;
    const P = m['S' + no + '_PLANNED'], A = m['S' + no + '_ACTUAL'];
    const blk = sh.getRange(r0, P, n, 4).getValues();                 // Planned, Actual, Doer, Status
    const ex = (s.step.extras || []).filter(x => !x.formula && !x.auto).map(x => ({ key: x.key, vals: sh.getRange(r0, m[x.key], n, 1).getValues(), dirty: false }));
    items.forEach(it => {
      const i = Number(it.row) - r0; if (i < 0 || i >= n) return;
      if (!it.isNew && blk[i][0] === '') return;                       // step not planned yet
      if (blk[i][1] !== '') return;                                     // already done
      blk[i][1] = now; blk[i][2] = u.email; blk[i][3] = it.status;
      ex.forEach(e => { const v = it.extras && it.extras[e.key]; if (v !== undefined && v !== '') { e.vals[i][0] = toCell_(e.key, v); e.dirty = true; } });
      if (!it.isNew) done.push(Number(it.row));
    });
    sh.getRange(r0, A, n, 3).setValues(blk.map(b => [b[1], b[2], b[3]]));
    ex.forEach(e => { if (e.dirty) sh.getRange(r0, m[e.key], n, 1).setValues(e.vals); });
    SpreadsheetApp.flush();
    recalc_(s.tab);
    return { rows: done, added: add.length };
  } finally { lock.releaseLock(); }
}

// Delete an indent's pending lines (only at Indent Approval, only lines not yet approved)
function deleteIndent_(u, p) {
  const s = allSteps_().find(x => x.key === p.step);
  if (!s || s.tab !== 'Indent' || s.step.no !== 1) throw new Error('Delete is allowed only at Indent Approval');
  if (!p.indentNo) throw new Error('Indent No missing');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = getSS_().getSheetByName('Indent'), m = buildMaps_().maps.Indent;
    const rows = (p.rows || []).map(Number).filter(r => r >= DATA_ROW).sort((a, b) => b - a);
    if (!rows.length) return { deleted: 0 };
    const r0 = rows[rows.length - 1], n = rows[0] - r0 + 1;
    const ino = sh.getRange(r0, m.INDENT_NO, n, 1).getValues(), act = sh.getRange(r0, m.S1_ACTUAL, n, 1).getValues();
    rows.forEach(r => {
      if (String(ino[r - r0][0]) !== String(p.indentNo)) throw new Error('Data changed – please refresh and try again');
      if (act[r - r0][0] !== '') throw new Error('Some lines are already processed – refresh and try again');
    });
    // delete bottom-up in contiguous groups (one call per group)
    let i = 0;
    while (i < rows.length) { let j = i; while (j + 1 < rows.length && rows[j + 1] === rows[j] - 1) j++; sh.deleteRows(rows[j], j - i + 1); i = j + 1; }
    if (sh.getMaxRows() < LAST_ROW) sh.insertRowsAfter(sh.getMaxRows(), LAST_ROW - sh.getMaxRows());
    SpreadsheetApp.flush();
    recalc_('Indent');
    return { deleted: rows.length };
  } finally { lock.releaseLock(); }
}

/** Write many new rows column-by-column (skips formula columns). objs[i][key] → row start+i */
function writeCols_(sh, m, start, objs, keys) {
  keys.forEach(k => { if (!m[k] || !objs.length) return; sh.getRange(start, m[k], objs.length, 1).setValues(objs.map(o => [o[k] === undefined || o[k] === null ? '' : o[k]])); });
}

// ---------- forms ----------
function submit_(u, p) {
  const f = FORMS[p.form];
  const header = p.header || {};
  let lines = (p.lines || []).filter(l => Object.keys(l).some(k => String(l[k] || '').trim() !== ''));
  const qk = { F_INDENT: 'QTY', F_QUOT: 'RATE', F_PO: 'PO_QTY', F_REC: 'RECD_QTY' }[p.form];
  if (qk) lines = lines.filter(l => String(l[qk] || '').trim() !== '' && Number(l[qk]) !== 0);
  if (!f.lines.length) lines = [{}];
  if (!lines.length) throw new Error('Add at least one line');
  const check = (k, v) => { if (REQUIRED[k] && !(f.optional || {})[k] && String(v || '').trim() === '') throw new Error(field_(f.tab, k).label + ' is required'); };
  f.header.forEach(k => { if (!(p.form === 'F_INDENT')) check(k, header[k]); });
  lines.forEach(l => f.lines.forEach(k => check(k, l[k])));

  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = getSS_().getSheetByName(f.tab), m = buildMaps_().maps[f.tab];
    let row = lastDataRow_(sh, m) + 1;
    if (row + lines.length - 1 > LAST_ROW) throw new Error(f.tab + ' sheet is full – add rows');
    const now = new Date();
    let ref = '';
    if (p.form === 'F_INDENT') ref = nextIndentNo_();
    const objs = [], keys = { TS: 1 };
    lines.forEach(l => {
      const vals = Object.assign({}, header, l);
      if (p.form === 'F_INDENT') { vals.INDENT_NO = ref; if (!vals.REQUESTER) vals.REQUESTER = u.email; }
      if (m.ENTRY_BY) vals.ENTRY_BY = u.email;
      if (p.form === 'F_PO') vals.PO_TYPE = String(vals.INDENT_NO || '').trim() ? 'Against Indent' : 'Direct';
      const o = { TS: now };
      Object.keys(vals).forEach(k => { if (!m[k] || k === 'TS' || field_(f.tab, k).formula || field_(f.tab, k).auto) return; o[k] = toCell_(k, vals[k]); keys[k] = 1; });
      objs.push(o);
    });
    writeCols_(sh, m, row, objs, Object.keys(keys));
    ['ENTRY_BY', 'PO_TYPE'].forEach(k => { if (m[k]) { const c = sh.getRange(HDR_ROW, m[k]); const l = field_(f.tab, k).label; if (c.getValue() !== l) c.setValue(l); } });   // old 'Spare' header → real name
    SpreadsheetApp.flush();
    recalc_(f.tab);
    if (p.form === 'F_REC') { grnAuto_(u); recalc_('PO'); fupAutoClose_(); }
    return { count: lines.length, ref: ref || header.PO_NO || header.INVOICE_NO || header.INDENT_NO || '' };
  } finally { lock.releaseLock(); }
}

// ---------- submitted entries list (under Raise Indent / Direct PO), newest first ----------
const LIST_FIELDS = {
  F_INDENT: ['TS', 'INDENT_NO', 'ITEM_CODE', 'ITEM_DESC', 'QTY', 'UOM', 'REQ_BY', 'REQUESTER', 'ENTRY_BY', 'S1_STATUS', 'APPR_QTY', 'S4_STATUS', 'PO_QTY_RAISED', 'BAL_PO'],
  F_PO: ['TS', 'PO_NO', 'PO_DATE', 'PO_TYPE', 'INDENT_NO', 'VENDOR', 'ITEM_CODE', 'ITEM_DESC', 'PO_QTY', 'UOM', 'RATE', 'AMOUNT', 'DELIVERY', 'S5_STATUS', 'S6_STATUS', 'RECD_QTY', 'PENDING', 'LINE_STATUS', 'ENTRY_BY'],
};
function formList_(u, form) {
  const keys = LIST_FIELDS[form]; if (!keys) throw new Error('No list for this form');
  const d = readTab_(FORMS[form].tab, true), m = d.map, tz = Session.getScriptTimeZone();
  const fmt = (v, k) => v instanceof Date ? Utilities.formatDate(v, tz, k === 'TS' ? 'dd/MM/yyyy HH:mm' : 'dd/MM/yyyy') : (typeof v === 'number' ? Math.round(v * 100) / 100 : String(v));
  const rows = [];
  d.vals.forEach((r, i) => {
    const ts = m.TS ? r[m.TS - 1] : '';
    if (!(ts instanceof Date)) return;
    if (form === 'F_PO' && (String(r[m.PO_TYPE - 1]).trim() || (String(r[m.INDENT_NO - 1]).trim() ? 'Against Indent' : 'Direct')) !== 'Direct') return;   // Direct PO list: only Direct POs
    const o = { _t: ts.getTime(), _row: DATA_ROW + i };
    keys.forEach(k => { o[k] = m[k] ? fmt(r[m[k] - 1], k) : ''; });
    ['REQ_BY', 'PO_DATE', 'DELIVERY'].forEach(k => { if (m[k] && r[m[k] - 1] instanceof Date) o[k + '_i'] = Utilities.formatDate(r[m[k] - 1], tz, 'yyyy-MM-dd'); });
    if (form === 'F_PO' && !o.PO_TYPE) o.PO_TYPE = String(o.INDENT_NO).trim() ? 'Against Indent' : 'Direct';
    o._mine = entryOwn_(u, o.ENTRY_BY, o.REQUESTER);
    o._lock = form === 'F_INDENT' ? r[m.S1_ACTUAL - 1] !== '' : (Number(r[m.RECD_QTY - 1]) || 0) > 0;
    rows.push(o);
  });
  rows.sort((a, b) => b._t - a._t);
  return { rows, me: u.email };
}

// ---------- edit / delete a whole Indent or PO (from the list) ----------
const REF_KEY = { F_INDENT: 'INDENT_NO', F_PO: 'PO_NO' };
const entryOwn_ = (u, by, req) => { by = String(by || '').trim().toLowerCase(); return by ? by === u.email : String(req || '').trim().toLowerCase() === u.email; };
// rows of one Indent / PO + who may change them. Locked line = already processed (Indent: approval done · PO: material received)
function entryRows_(u, form, ref) {
  const f = FORMS[form], rk = REF_KEY[form]; if (!rk) throw new Error('This entry cannot be edited');
  ref = String(ref || '').trim(); if (!ref) throw new Error('Reference missing');
  const d = readTab_(f.tab, true), m = d.map, rows = [];
  d.vals.forEach((r, i) => { if (String(r[m[rk] - 1]).trim() === ref && r[m.TS - 1] !== '') rows.push({ row: DATA_ROW + i, v: r }); });
  if (!rows.length) throw new Error(ref + ' not found \u2013 refresh and try again');
  const g = (o, k) => m[k] ? o.v[m[k] - 1] : '';
  if (u.role !== 'ADMIN' && !rows.some(o => entryOwn_(u, g(o, 'ENTRY_BY'), g(o, 'REQUESTER')))) throw new Error('Only the person who entered ' + ref + ' or an Admin can change it');
  const locked = o => form === 'F_INDENT' ? g(o, 'S1_ACTUAL') !== '' : (Number(g(o, 'RECD_QTY')) || 0) > 0;
  return { f, sh: d.sh, m, rows, g, locked, rk, ref };
}
function delRows_(sh, rows) {
  rows = rows.slice().sort((a, b) => b - a); let i = 0;
  while (i < rows.length) { let j = i; while (j + 1 < rows.length && rows[j + 1] === rows[j] - 1) j++; sh.deleteRows(rows[j], j - i + 1); i = j + 1; }
  if (sh.getMaxRows() < LAST_ROW) sh.insertRowsAfter(sh.getMaxRows(), LAST_ROW - sh.getMaxRows());
}
function entryDelete_(u, p) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const E = entryRows_(u, p.form, p.ref), lk = E.rows.filter(E.locked);
    if (lk.length) throw new Error(E.ref + ' cannot be deleted \u2013 ' + lk.length + ' line(s) already ' + (p.form === 'F_INDENT' ? 'approved / processed' : 'received'));
    delRows_(E.sh, E.rows.map(o => o.row));
    SpreadsheetApp.flush(); recalc_(E.f.tab);
    return { deleted: E.rows.length, ref: E.ref };
  } finally { lock.releaseLock(); }
}
function entrySave_(u, p) {
  if (!p.ref) return submit_(u, p);                       // new entry
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const E = entryRows_(u, p.form, p.ref), { f, sh, m, rows, g, locked } = E, header = p.header || {};
    const qk = p.form === 'F_INDENT' ? 'QTY' : 'PO_QTY', isPO = p.form === 'F_PO';
    if (!isPO && rows.some(locked)) throw new Error(E.ref + ' is already approved \u2013 it cannot be modified');   // indent: locked once Step-1 action is taken
    const lines = (p.lines || []).filter(l => l._row || (String(l.ITEM_CODE || '').trim() && Number(l[qk])));
    if (!lines.length) throw new Error('Keep at least one item \u2013 use Delete to remove the whole ' + (isPO ? 'PO' : 'indent'));
    const chk = (k, v) => { if (REQUIRED[k] && !(f.optional || {})[k] && String(v || '').trim() === '') throw new Error(field_(f.tab, k).label + ' is required'); };
    if (isPO) f.header.forEach(k => chk(k, header[k]));
    const byRow = {}; rows.forEach(o => { byRow[o.row] = o; });
    lines.forEach(l => { if (l._row && !byRow[l._row]) throw new Error('Data changed \u2013 refresh and try again'); });
    const keep = {}; lines.forEach(l => { if (l._row) keep[l._row] = 1; });
    const del = rows.filter(o => !keep[o.row]), dl = del.filter(locked);
    if (dl.length) throw new Error(g(dl[0], 'ITEM_CODE') + ' is already ' + (isPO ? 'received' : 'processed') + ' \u2013 it cannot be removed');
    const K = x => String(x || '').trim().toLowerCase();
    if (isPO && rows.some(locked) && K(header.VENDOR) !== K(g(rows[0], 'VENDOR'))) throw new Error('Vendor cannot be changed \u2013 material is already received on this PO');
    const same = (a, b) => (a instanceof Date || b instanceof Date) ? (a instanceof Date && b instanceof Date && a.getTime() === b.getTime()) : (a !== '' && b !== '' && !isNaN(a) && !isNaN(b) ? Number(a) === Number(b) : String(a).trim() === String(b).trim());
    const writes = [], hdr = f.header.filter(k => k !== E.rk);
    lines.filter(l => l._row).forEach(l => {
      const o = byRow[l._row], L = locked(o);
      if (L && !isPO) return;                                 // approved indent line: read-only
      l.ITEM_CODE = String(l.ITEM_CODE || '').trim();
      if (!l.ITEM_CODE || !(Number(l[qk]) > 0)) throw new Error('Every line needs a product and a qty above 0');
      f.lines.forEach(k => chk(k, l[k]));
      if (L) {
        if (K(l.ITEM_CODE) !== K(g(o, 'ITEM_CODE')) || K(l.INDENT_NO) !== K(g(o, 'INDENT_NO'))) throw new Error(g(o, 'ITEM_CODE') + ' is already received \u2013 only qty, rate and dates can change');
        if (Number(l.PO_QTY) < Number(g(o, 'RECD_QTY'))) throw new Error(g(o, 'ITEM_CODE') + ': PO qty cannot be less than received qty (' + g(o, 'RECD_QTY') + ')');
      }
      const set = (k, v) => { if (!m[k]) return; const nv = toCell_(k, v); if (!same(g(o, k), nv)) writes.push([o.row, m[k], nv]); };
      hdr.forEach(k => set(k, header[k])); f.lines.forEach(k => set(k, l[k]));
      if (K(l.ITEM_CODE) !== K(g(o, 'ITEM_CODE'))) ['ITEM_DESC', 'UOM', 'LAST_RATE', 'LAST_VENDOR'].forEach(k => { if (m[k]) writes.push([o.row, m[k], '']); });   // re-snapshot for new product
      if (isPO) set('PO_TYPE', String(l.INDENT_NO || '').trim() ? 'Against Indent' : 'Direct');
    });
    writes.forEach(w => sh.getRange(w[0], w[1]).setValue(w[2]));
    // new lines → appended, same reference / time as the original entry
    const add = lines.filter(l => !l._row), ts = g(rows[0], 'TS');
    if (add.length) {
      const start = lastDataRow_(sh, m) + 1; if (start + add.length - 1 > LAST_ROW) throw new Error(f.tab + ' sheet is full \u2013 add rows');
      const keys = { TS: 1 }, objs = add.map(l => {
        f.lines.forEach(k => chk(k, l[k]));
        const vals = Object.assign({}, header, l); vals[E.rk] = E.ref; delete vals._row;
        if (m.ENTRY_BY) vals.ENTRY_BY = g(rows[0], 'ENTRY_BY') || u.email;
        if (!isPO && !vals.REQUESTER) vals.REQUESTER = g(rows[0], 'REQUESTER') || u.email;
        if (isPO) vals.PO_TYPE = String(vals.INDENT_NO || '').trim() ? 'Against Indent' : 'Direct';
        const o = { TS: ts };
        Object.keys(vals).forEach(k => { if (!m[k] || k === 'TS' || field_(f.tab, k).formula || field_(f.tab, k).auto) return; o[k] = toCell_(k, vals[k]); keys[k] = 1; });
        return o;
      });
      writeCols_(sh, m, start, objs, Object.keys(keys));
    }
    if (del.length) delRows_(sh, del.map(o => o.row));
    SpreadsheetApp.flush(); recalc_(f.tab);
    return { ref: E.ref, updated: writes.length, added: add.length, deleted: del.length };
  } finally { lock.releaseLock(); }
}

// Next indent number – never re-uses a number, even after an indent is deleted
function nextIndentNo_() {
  const d = readTab_('Indent'), props = PropertiesService.getScriptProperties();
  let maxNo = Number(props.getProperty('LAST_INDENT_NO') || 0);
  d.vals.forEach(r => { const mm = String(r[d.map.INDENT_NO - 1]).match(/(\d+)$/); if (mm) maxNo = Math.max(maxNo, Number(mm[1])); });
  props.setProperty('LAST_INDENT_NO', String(maxNo + 1));
  return 'IND-' + String(maxNo + 1).padStart(4, '0');
}

// ======================= VENDOR SELECTION & RFQ (shown as Step 2, key S13) =======================
const RFQ_STEP = 'S13';
// Select up to 3 vendors → Inquiry No auto → one PDF per vendor (Drive) → WhatsApp link per vendor → Step 2 Done.
// Every request is logged in the RFQ_Log tab. Run setupRfq() once from the editor to allow Drive access.
const RFQ_SHEET = 'RFQ_Log';
const RFQ_HDR = ['INQ_NO', 'INDENT_NO', 'VENDOR', 'PHONE', 'ITEMS', 'PDF_URL', 'STATUS', 'CREATED_AT', 'CREATED_BY', 'SENT_AT', 'SENT_BY'];
const RFQ_FOLDER_ID = '1I-gxIU5vuzq7YXS1FINmaNwRC-OBc44Y';   // Drive folder for rate request PDFs
const companyName_ = () => PropertiesService.getScriptProperties().getProperty('COMPANY_NAME') || 'Vivek Industries';
function rfqSheet_() {
  const ss = getSS_(); let sh = ss.getSheetByName(RFQ_SHEET);
  if (!sh) { sh = ss.insertSheet(RFQ_SHEET); sh.getRange(1, 1, 1, RFQ_HDR.length).setValues([RFQ_HDR]).setFontWeight('bold').setBackground('#0c1b33').setFontColor('#ffffff'); sh.setFrozenRows(1); sh.getRange('D:D').setNumberFormat('@'); }
  return sh;
}
function rfqFolder_() {
  const pr = PropertiesService.getScriptProperties(), id = pr.getProperty('RFQ_FOLDER') || RFQ_FOLDER_ID;
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('Purchase FMS - Rate Request PDFs'); pr.setProperty('RFQ_FOLDER', f.getId()); return f;
}
function setupRfq() { rfqSheet_(); const f = rfqFolder_(); Logger.log('RFQ PDFs folder: ' + f.getUrl()); return f.getUrl(); }
const phone_ = p => { let d = String(p || '').replace(/\D/g, ''); if (d.length === 11 && d[0] === '0') d = d.slice(1); if (d.length === 10) d = '91' + d; return d.length >= 11 && d.length <= 15 ? d : ''; };
function rfqVendors_() {
  const ss = getSS_(), out = {};
  const add = (n, ph, per) => { n = String(n || '').trim(); if (!n) return; const k = n.toLowerCase(); if (!out[k]) out[k] = { name: n, phone: '', person: '' };
    const p = phone_(ph); if (p) out[k].phone = p; if (per && !out[k].person) out[k].person = String(per).trim(); };
  const lists = ss.getSheetByName(LISTS); if (lists && lists.getLastRow() > 1) lists.getRange(2, 1, lists.getLastRow() - 1, 1).getValues().forEach(r => add(r[0]));
  const vm = ss.getSheetByName('Vendor_Master');
  if (vm && vm.getLastRow() > 1) { const v = vm.getDataRange().getValues(), h = v[0].map(x => String(x).trim().toUpperCase()), iN = h.indexOf('VENDOR_NAME'), iP = h.indexOf('CONTACT_NUMBER'), iC = h.indexOf('CONTACT_PERSON');
    if (iN >= 0) v.slice(1).forEach(r => add(r[iN], iP >= 0 ? r[iP] : '', iC >= 0 ? r[iC] : '')); }
  const rl = ss.getSheetByName(RFQ_SHEET); if (rl && rl.getLastRow() > 1) rl.getRange(2, 1, rl.getLastRow() - 1, 4).getValues().forEach(r => add(r[2], r[3]));   // numbers typed in earlier requests
  return { vendors: Object.keys(out).map(k => out[k]).sort((a, b) => a.name.localeCompare(b.name)), company: companyName_() };
}
function nextInqNo_(d, m) {
  const pr = PropertiesService.getScriptProperties(); let n = Number(pr.getProperty('LAST_INQ_NO') || 0);
  d.vals.forEach(r => { const mm = String(r[m.INQ_NO - 1]).match(/(\d+)$/); if (mm && /^INQ-/.test(String(r[m.INQ_NO - 1]))) n = Math.max(n, +mm[1]); });
  pr.setProperty('LAST_INQ_NO', String(n + 1)); return 'INQ-' + String(n + 1).padStart(4, '0');
}
function rfqPdf_(inq, indentNo, v, items, now) {
  const tz = Session.getScriptTimeZone(), co = companyName_(), e = x => String(x == null ? '' : x).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const dt = x => x instanceof Date ? Utilities.formatDate(x, tz, 'dd/MM/yyyy') : e(x);
  const html = '<!DOCTYPE html><html><head><style>body{font-family:Arial,sans-serif;color:#1d2433;font-size:11px;margin:28px}table{font-size:inherit}h1{font-size:20px;margin:0;color:#0c1b33}' +
    'table.top{width:100%;border-collapse:collapse;border-bottom:3px solid #e6007e;margin-bottom:14px}table.top td{padding:0 0 10px 0;vertical-align:bottom}.t{font-size:13px;font-weight:bold;letter-spacing:1px;color:#e6007e}' +
    'table.i{width:100%;border-collapse:collapse;margin-top:6px}table.i th{background:#0c1b33;color:#fff;text-align:left;padding:7px;font-size:10px}table.i td{border-bottom:1px solid #dde2ea;padding:7px}' +
    '.meta td{padding:3px 14px 3px 0}.meta b{color:#5b6475;font-weight:normal}.n{text-align:right}.blank{border-bottom:1px solid #9aa3b2;width:80px;display:inline-block}' +
    '.note{margin-top:18px;background:#f4f6fa;border-radius:6px;padding:10px 12px;line-height:1.6}.ft{margin-top:26px;color:#5b6475}</style></head><body>' +
    '<table class="top"><tr><td><h1>' + e(co) + '</h1><div style="color:#5b6475;margin-top:3px">Purchase Department</div></td><td style="text-align:right"><div class="t">REQUEST FOR QUOTATION</div><div style="margin-top:4px">' + e(inq) + '</div></td></tr></table>' +
    '<table class="meta"><tr><td><b>To</b></td><td><strong>' + e(v.name) + '</strong></td><td><b>Inquiry No</b></td><td><strong>' + e(inq) + '</strong></td></tr>' +
    '<tr><td><b>WhatsApp</b></td><td>+' + e(v.phone) + '</td><td><b>Date</b></td><td>' + Utilities.formatDate(now, tz, 'dd/MM/yyyy') + '</td></tr>' +
    '<tr><td></td><td></td><td><b>Our Ref</b></td><td>' + e(indentNo) + '</td></tr></table>' +
    '<p style="margin-top:14px">Dear Sir / Madam,<br>Please send your best rates for the items below.</p>' +
    '<table class="i"><tr><th style="width:24px">#</th><th>Item Description</th><th>Item Code</th><th class="n">Qty</th><th>UOM</th><th>Required By</th><th>Your Rate (&#8377;)</th></tr>' +
    items.map((it, i) => '<tr><td>' + (i + 1) + '</td><td>' + e(it.desc) + '</td><td>' + e(it.code) + '</td><td class="n"><strong>' + e(it.qty) + '</strong></td><td>' + e(it.uom) + '</td><td>' + dt(it.reqBy) + '</td><td><span class="blank">&nbsp;</span></td></tr>').join('') +
    '</table><div class="note"><strong>Please mention:</strong> rate per unit, GST %, freight, delivery days and payment terms.<br>Reply on WhatsApp quoting Inquiry No <strong>' + e(inq) + '</strong>.</div>' +
    '<div class="ft">Regards,<br><strong>Purchase Team</strong><br>' + e(co) + '</div></body></html>';
  return HtmlService.createHtmlOutput(html).getBlob().getAs('application/pdf').setName(inq + ' - ' + v.name.replace(/[\\/:*?"<>|]/g, ' ') + '.pdf');
}
function rfqCreate_(u, p) {
  const vend = [], seen = {};
  (p.vendors || []).forEach(v => { const n = String(v.name || '').trim(); if (!n || seen[n.toLowerCase()]) return; seen[n.toLowerCase()] = 1; vend.push({ name: n, phone: phone_(v.phone) }); });
  if (!vend.length) throw new Error('Select at least one vendor');
  if (vend.length > 3) throw new Error('Select maximum 3 vendors');
  vend.forEach(v => { if (!v.phone) throw new Error('Enter a valid WhatsApp number for ' + v.name); });
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const d = readTab_('Indent', true), m = d.map, rows = (p.rows || []).map(Number).filter(r => r >= DATA_ROW);
    if (!rows.length) throw new Error('Select at least one item');
    const items = rows.map(r => {
      const v = d.vals[r - DATA_ROW]; if (!v) throw new Error('Data changed \u2013 refresh and try again');
      const g = k => v[m[k] - 1];
      if (String(g('INDENT_NO')) !== String(p.indentNo)) throw new Error('Data changed \u2013 refresh and try again');
      if (g('S13_PLANNED') === '') throw new Error(g('ITEM_CODE') + ' is not approved yet');
      if (g('S13_ACTUAL') !== '' || g('INQ_NO') !== '') throw new Error(g('ITEM_CODE') + ': vendors already selected \u2013 refresh');
      return { row: r, code: g('ITEM_CODE'), desc: g('ITEM_DESC'), qty: g('APPR_QTY') !== '' ? g('APPR_QTY') : g('QTY'), uom: g('UOM'), reqBy: g('REQ_BY') };
    });
    const inq = nextInqNo_(d, m), now = new Date(), folder = rfqFolder_();
    const out = vend.map(v => {
      const f = folder.createFile(rfqPdf_(inq, p.indentNo, v, items, now)); let share = 'public';
      try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
      catch (e) { try { f.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); share = 'domain'; } catch (e2) { share = 'private'; } }
      return { name: v.name, phone: v.phone, url: f.getUrl(), share, status: 'Created' };
    });
    const sh = rfqSheet_(), r0 = sh.getLastRow() + 1;
    sh.getRange(r0, 1, out.length, RFQ_HDR.length).setValues(out.map(o => [inq, p.indentNo, o.name, o.phone, items.length, o.url, 'Created', now, u.email, '', '']));
    out.forEach((o, i) => { o.logRow = r0 + i; });
    items.forEach(it => d.sh.getRange(it.row, m.INQ_NO).setValue(inq));   // step stays pending until every vendor is sent
    SpreadsheetApp.flush(); rfqSync_(inq); recalc_('Indent');
    return { inq, indentNo: p.indentNo, company: companyName_(), vendors: out, items: items.map(it => ({ code: it.code, desc: it.desc, qty: it.qty, uom: it.uom })) };
  } finally { lock.releaseLock(); }
}
function rfqList_(indentNo, inqOnly) {
  const sh = getSS_().getSheetByName(RFQ_SHEET); if (!sh || sh.getLastRow() < 2) return { vendors: [], company: companyName_() };
  const tz = Session.getScriptTimeZone(), f = x => x instanceof Date ? Utilities.formatDate(x, tz, 'dd/MM/yyyy HH:mm') : String(x || '');
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, RFQ_HDR.length).getValues(), out = [];
  v.forEach((r, i) => { if (String(r[1]) === String(indentNo) && (!inqOnly || r[0] === inqOnly)) out.push({ logRow: i + 2, inq: r[0], name: r[2], phone: String(r[3]), items: r[4], url: r[5], status: r[6], created: f(r[7]), by: r[8], sentAt: f(r[9]) }); });
  const d = readTab_('Indent', true), m = d.map, items = [];
  d.vals.forEach(r => { if (String(r[m.INDENT_NO - 1]) === String(indentNo) && r[m.INQ_NO - 1] !== '') items.push({ inq: r[m.INQ_NO - 1], code: r[m.ITEM_CODE - 1], desc: r[m.ITEM_DESC - 1], qty: r[m.APPR_QTY - 1] !== '' ? r[m.APPR_QTY - 1] : r[m.QTY - 1], uom: r[m.UOM - 1] }); });
  return { vendors: out, items, company: companyName_() };
}
// user confirms "Yes, sent on WhatsApp" → RFQ_Log row = Sent (time + who) and Indent summary updated
function rfqMark_(u, p) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = rfqSheet_(), r = Number(p.logRow); if (!(r >= 2) || r > sh.getLastRow()) throw new Error('Request not found');
    const row = sh.getRange(r, 1, 1, RFQ_HDR.length).getValues()[0];
    if (row[6] === 'Cancelled') throw new Error('This request is cancelled');
    const now = new Date(); sh.getRange(r, 7).setValue('Sent'); sh.getRange(r, 10, 1, 2).setValues([[now, u.email]]);
    SpreadsheetApp.flush(); rfqSync_(row[0]);
    const live = sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues().filter(x => x[0] === row[0] && x[6] !== 'Cancelled');
    const all = live.length > 0 && live.every(x => x[6] === 'Sent'), done = all ? rfqStepDone_(u, row[0]) : 0;
    return { ok: true, sentAt: Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'), stepDone: done > 0, left: live.filter(x => x[6] !== 'Sent').length };
  } finally { lock.releaseLock(); }
}
// Indent tab, Vendor Selection step: Vendors / PDF Links / WhatsApp Sent – one column each, comma separated (copied from RFQ_Log)
function rfqSync_(inq) {
  if (!inq) return;
  const tz = Session.getScriptTimeZone(), rl = rfqSheet_();
  const list = rl.getLastRow() > 1 ? rl.getRange(2, 1, rl.getLastRow() - 1, RFQ_HDR.length).getValues().filter(x => x[0] === inq && x[6] !== 'Cancelled') : [];
  const vals = [list.map(x => x[2]).join(', '), list.map(x => x[5]).join(', '),
    list.map(x => x[2] + ': ' + (x[6] === 'Sent' ? 'Sent ' + (x[9] instanceof Date ? Utilities.formatDate(x[9], tz, 'dd/MM HH:mm') : '') : 'Not sent')).join(', ')];
  const d = readTab_('Indent', true), m = d.map; if (!m.RFQ_VENDORS) return;
  const c0 = m.RFQ_VENDORS;   // the 3 columns are side by side
  d.vals.forEach((r, i) => { if (r[m.INQ_NO - 1] !== inq) return;
    if (r.slice(c0 - 1, c0 + 2).some((v, j) => String(v) !== vals[j])) d.sh.getRange(DATA_ROW + i, c0, 1, 3).setValues([vals]); });
}
// mark the Vendor Selection step Done on every pending line of this inquiry
function rfqStepDone_(u, inq) {
  const d = readTab_('Indent', true), m = d.map, now = new Date(); let n = 0;
  d.vals.forEach((r, i) => { if (r[m.INQ_NO - 1] === inq && r[m.S13_PLANNED - 1] !== '' && r[m.S13_ACTUAL - 1] === '') { d.sh.getRange(DATA_ROW + i, m.S13_ACTUAL, 1, 3).setValues([[now, u.email, 'Done']]); n++; } });
  if (n) { SpreadsheetApp.flush(); recalc_('Indent'); }
  return n;
}
// "Mark step done" with at least one vendor sent (e.g. a vendor could not be reached)
function rfqDone_(u, p) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const rl = rfqSheet_(), live = rl.getLastRow() > 1 ? rl.getRange(2, 1, rl.getLastRow() - 1, 7).getValues().filter(x => x[0] === p.inq && x[6] !== 'Cancelled') : [];
    if (!live.some(x => x[6] === 'Sent')) throw new Error('Send the rate request to at least one vendor first');
    return { done: rfqStepDone_(u, p.inq) };
  } finally { lock.releaseLock(); }
}
// cancel the inquiry before the step is done → lines go back to vendor selection
function rfqCancel_(u, p) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const d = readTab_('Indent', true), m = d.map, rows = [];
    d.vals.forEach((r, i) => { if (r[m.INQ_NO - 1] === p.inq) rows.push({ i, done: r[m.S13_ACTUAL - 1] !== '' }); });
    if (!rows.length) throw new Error(p.inq + ' not found \u2013 refresh');
    if (rows.some(x => x.done)) throw new Error('Step already done \u2013 delete the step entry from Completed first');
    rows.forEach(x => { d.sh.getRange(DATA_ROW + x.i, m.INQ_NO).clearContent(); d.sh.getRange(DATA_ROW + x.i, m.RFQ_VENDORS, 1, 3).clearContent(); });
    const rl = rfqSheet_(); if (rl.getLastRow() > 1) rl.getRange(2, 1, rl.getLastRow() - 1, 7).getValues().forEach((x, i) => { if (x[0] === p.inq) rl.getRange(i + 2, 7).setValue('Cancelled'); });
    SpreadsheetApp.flush();
    return { cancelled: rows.length };
  } finally { lock.releaseLock(); }
}
function rfqResyncAll_() { const rl = getSS_().getSheetByName(RFQ_SHEET); if (!rl || rl.getLastRow() < 2) return; const seen = {};
  rl.getRange(2, 1, rl.getLastRow() - 1, 1).getValues().forEach(r => { if (r[0] && !seen[r[0]]) { seen[r[0]] = 1; rfqSync_(r[0]); } }); }
function rfqInfo_(indentNo) {   // Quotation Entry: Inquiry No + vendors the request went to
  const L = rfqList_(indentNo), live = L.vendors.filter(v => v.status !== 'Cancelled');
  return { inq: live.length ? live[live.length - 1].inq : '', vendors: live.map(v => v.name) };
}

// ---------- Step 3: Quotes Compared – vendor terms + item-wise rates for one indent ----------
const CMP_STEP = 'S3';
const cmpCode_ = c => String(c == null ? '' : c).trim().toUpperCase();
const cmpNum_ = v => { if (v === '' || v === null || v === undefined) return ''; const n = Number(String(v).replace(/,/g, '')); return isNaN(n) ? '' : Math.round(n * 100) / 100; };
function cmpLoad_(indentNo, stepNo) {
  const no = stepNo || 3, d = readTab_('Indent'), m = d.map, items = [];
  d.vals.forEach((r, i) => {
    if (String(r[m.INDENT_NO - 1]) !== String(indentNo) || r[m['S' + no + '_PLANNED'] - 1] === '') return;
    items.push({ row: DATA_ROW + i, code: String(r[m.ITEM_CODE - 1]), desc: d.disp[i][m.ITEM_DESC - 1], qty: Number(r[m.APPR_QTY - 1]) || Number(r[m.QTY - 1]) || 0,
      uom: d.disp[i][m.UOM - 1], inq: d.disp[i][m.INQ_NO - 1], last: d.disp[i][m.LAST_RATE - 1], lastV: d.disp[i][m.LAST_VENDOR - 1],
      sel: d.disp[i][m.SEL_VENDOR - 1], selRate: r[m.SEL_RATE - 1], done: r[m['S' + no + '_ACTUAL'] - 1] !== '', reqBy: d.disp[i][m.REQ_BY - 1], requester: d.disp[i][m.REQUESTER - 1],
      aprVendor: m.APR_VENDOR ? d.disp[i][m.APR_VENDOR - 1] : '', negRate: m.NEG_RATE ? r[m.NEG_RATE - 1] : '', aprRate: m.APR_RATE ? r[m.APR_RATE - 1] : '',
      aprRemark: m.APR_REMARK ? d.disp[i][m.APR_REMARK - 1] : '', s4: d.disp[i][m.S4_STATUS - 1] });
  });
  if (!items.length) throw new Error('No line of ' + indentNo + ' is at Step ' + stepDisp_(no) + ' yet');
  const q = readTab_('Quotation'), qm = q.map, ven = {}, vendors = [];
  q.vals.forEach(r => {
    const G = k => qm[k] ? r[qm[k] - 1] : '';
    if (String(G('INDENT_NO')) !== String(indentNo)) return;
    const n = String(G('SUPPLIER')).trim(); if (!n) return;
    let v = ven[n.toLowerCase()];
    if (!v) { v = ven[n.toLowerCase()] = { name: n, quotNo: '', transport: '', lu: '', credit: '', delivery: '', valid: '', rates: {} }; vendors.push(v); }
    if (G('QUOT_NO') !== '') v.quotNo = String(G('QUOT_NO'));
    if (G('TRANSPORT') !== '') v.transport = G('TRANSPORT');
    if (G('LU_CHG') !== '') v.lu = G('LU_CHG');
    if (G('PAY_TERMS') !== '') v.credit = String(G('PAY_TERMS'));
    if (G('DEL_DAYS') !== '') v.delivery = String(G('DEL_DAYS'));
    if (G('VALID_UNTIL') instanceof Date) v.valid = isoDate_(G('VALID_UNTIL'));
    if (G('RATE') !== '' && G('ITEM_CODE') !== '') v.rates[cmpCode_(G('ITEM_CODE'))] = G('RATE');
  });
  const rfq = rfqInfo_(indentNo);
  if (!vendors.length) rfq.vendors.forEach(n => vendors.push({ name: n, quotNo: '', transport: '', lu: '', credit: '', delivery: '', valid: '', rates: {} }));
  return { indentNo: String(indentNo), inq: items.map(x => x.inq).filter(Boolean)[0] || rfq.inq || '', items, vendors, saved: !!q.vals.length && vendors.some(v => Object.keys(v.rates).length) };
}
function cmpSave_(u, p) {
  const indentNo = String(p.indentNo || '').trim(); if (!indentNo) throw new Error('Indent No missing');
  const seen = {}, vendors = (p.vendors || []).map(v => {
    const name = String(v.name || '').trim(); if (!name) throw new Error('Vendor name missing');
    if (seen[name.toLowerCase()]) throw new Error(name + ' is added twice'); seen[name.toLowerCase()] = 1;
    const rates = {}; Object.keys(v.rates || {}).forEach(c => { const r = cmpNum_(v.rates[c]); if (r !== '') { if (r <= 0) throw new Error(name + ': rate must be more than 0'); rates[cmpCode_(c)] = r; } });
    return { name, quotNo: String(v.quotNo || '').trim(), transport: cmpNum_(v.transport), lu: cmpNum_(v.lu), credit: String(v.credit || '').trim(),
      delivery: cmpNum_(v.delivery), valid: String(v.valid || '').trim(), rates };
  });
  if (!vendors.length) throw new Error('Add at least one vendor');
  vendors.forEach(v => { if (Object.keys(v.rates).length && !v.quotNo) throw new Error('Quotation No is required for ' + v.name); });
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const d = readTab_('Indent', true), m = d.map, items = [];
    d.vals.forEach((r, i) => { if (String(r[m.INDENT_NO - 1]) === indentNo && r[m.S3_PLANNED - 1] !== '') items.push({ row: DATA_ROW + i, r, code: cmpCode_(r[m.ITEM_CODE - 1]), qty: Number(r[m.APPR_QTY - 1]) || Number(r[m.QTY - 1]) || 0, done: r[m.S3_ACTUAL - 1] !== '' }); });
    if (!items.length) throw new Error('No line of ' + indentNo + ' is at Quotes Compared');
    const pend = items.filter(x => !x.done);
    if (!pend.length) throw new Error('Step ' + stepDisp_(3) + ' is already done for ' + indentNo + ' \u2013 delete that entry first to change the quotes');
    const sel = p.sel || {}, now = new Date();
    if (p.done) pend.forEach(x => {
      const vn = String(sel[x.row] || '').trim(), v = vendors.find(o => o.name === vn);
      if (!v) throw new Error('Select a vendor for item ' + x.code);
      if (v.rates[x.code] === undefined) throw new Error(vn + ' has no rate for item ' + x.code);
    });
    const qtyOf = {}; items.forEach(x => { qtyOf[x.code] = (qtyOf[x.code] || 0) + x.qty; });
    vendors.forEach(v => { let t = 0; Object.keys(v.rates).forEach(c => { t += v.rates[c] * (qtyOf[c] || 0); }); v.landed = Object.keys(v.rates).length ? Math.round((t + (Number(v.transport) || 0) + (Number(v.lu) || 0)) * 100) / 100 : ''; });
    // replace this indent's quotation rows (other indents untouched)
    const q = readTab_('Quotation', true), qm = q.map, codes = {}; items.forEach(x => { codes[x.code] = 1; });
    const del = []; q.vals.forEach((r, i) => { if (String(r[qm.INDENT_NO - 1]) === indentNo && (codes[cmpCode_(r[qm.ITEM_CODE - 1])] || r[qm.ITEM_CODE - 1] === '')) del.push(DATA_ROW + i); });
    const inq = String(p.inq || '').trim(), objs = [];
    vendors.forEach(v => {
      const base = { TS: now, INQ_NO: inq, INDENT_NO: indentNo, SUPPLIER: v.name, QUOT_NO: v.quotNo, TRANSPORT: v.transport, LU_CHG: v.lu, LANDED: v.landed,
        PAY_TERMS: v.credit, DEL_DAYS: v.delivery, VALID_UNTIL: toCell_('VALID_UNTIL', v.valid), ENTRY_BY: u.email };
      const its = items.filter((x, i) => v.rates[x.code] !== undefined && items.findIndex(y => y.code === x.code) === i);
      if (!its.length) objs.push(Object.assign({}, base, { ITEM_CODE: '', RATE: '', REMARKS: 'Terms only \u2013 no rate yet' }));
      its.forEach(x => objs.push(Object.assign({}, base, { ITEM_CODE: x.r[m.ITEM_CODE - 1], RATE: v.rates[x.code], REMARKS: '' })));
    });
    if (del.length) delRows_(q.sh, del);
    const start = lastDataRow_(q.sh, qm) + 1;
    if (start + objs.length - 1 > LAST_ROW) throw new Error('Quotation sheet is full \u2013 add rows');
    writeCols_(q.sh, qm, start, objs, ['TS', 'INQ_NO', 'INDENT_NO', 'ITEM_CODE', 'SUPPLIER', 'QUOT_NO', 'RATE', 'TRANSPORT', 'LU_CHG', 'LANDED', 'PAY_TERMS', 'DEL_DAYS', 'VALID_UNTIL', 'REMARKS', 'ENTRY_BY']);
    // selected vendor / rate on the indent lines (+ mark the step done)
    pend.forEach(x => {
      const vn = String(sel[x.row] || '').trim(), v = vendors.find(o => o.name === vn), rate = v ? v.rates[x.code] : undefined;
      d.sh.getRange(x.row, m.SEL_VENDOR).setValue(v && rate !== undefined ? vn : '');
      d.sh.getRange(x.row, m.SEL_RATE).setValue(v && rate !== undefined ? rate : '');
      if (p.done) d.sh.getRange(x.row, m.S3_ACTUAL, 1, 3).setValues([[now, u.email, 'Done']]);
    });
    SpreadsheetApp.flush();
    recalc_(['Quotation', 'Indent']);
    return { done: !!p.done, lines: pend.length, rows: objs.length };
  } finally { lock.releaseLock(); }
}

// ---------- Step 4: Vendor & Rate Approval – vendor + negotiated rate per item, Approve / Hold / Re-quote ----------
const APR_STEP = 'S4';
function aprSave_(u, p) {
  const indentNo = String(p.indentNo || '').trim(); if (!indentNo) throw new Error('Indent No missing');
  const lines = (p.lines || []).filter(l => l && l.action); if (!lines.length) throw new Error('Nothing to submit');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const L = cmpLoad_(indentNo, 4), q = {};
    L.vendors.forEach(v => { q[v.name.toLowerCase()] = v; });
    const d = readTab_('Indent', true), m = d.map, now = new Date(), cnt = { approve: 0, hold: 0, requote: 0 }, W = [];
    lines.forEach(l => {
      const row = Number(l.row), r = d.vals[row - DATA_ROW];
      if (!r || String(r[m.INDENT_NO - 1]) !== indentNo) throw new Error('Data changed \u2013 refresh and try again');
      const code = String(r[m.ITEM_CODE - 1]), remark = String(l.remark || '').trim();
      if (r[m.S4_PLANNED - 1] === '') throw new Error(code + ' is not at Step ' + stepDisp_(4) + ' yet');
      if (r[m.S4_ACTUAL - 1] !== '') throw new Error(code + ' is already approved \u2013 refresh');
      const set = (k, v) => W.push([row, m[k], v]);
      if (l.action === 'requote') {
        if (!remark) throw new Error('Give a reason to send ' + code + ' back for re-quote');
        ['S3_ACTUAL', 'S3_DOER', 'S3_STATUS', 'SEL_VENDOR', 'SEL_RATE', 'S4_STATUS', 'APR_VENDOR', 'NEG_RATE', 'APR_RATE'].forEach(k => set(k, ''));
        set('APR_REMARK', 'Re-quote: ' + remark + ' (' + u.email + ', ' + Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd/MM HH:mm') + ')');
        cnt.requote++; return;
      }
      if (l.action !== 'approve' && l.action !== 'hold') throw new Error('Unknown action');
      const vn = String(l.vendor || '').trim(), v = vn ? q[vn.toLowerCase()] : null;
      if (l.action === 'approve' && !vn) throw new Error('Select a vendor for ' + code);
      const quoted = v ? v.rates[cmpCode_(code)] : undefined;
      if (vn && (quoted === undefined || quoted === '')) throw new Error(vn + ' has not quoted ' + code);
      const neg = cmpNum_(l.negRate); if (neg !== '' && neg <= 0) throw new Error(code + ': negotiated rate must be more than 0');
      if (l.action === 'hold' && !remark) throw new Error('Give a reason to hold ' + code);
      set('APR_VENDOR', vn ? v.name : ''); set('NEG_RATE', neg); set('APR_REMARK', remark);
      if (l.action === 'approve') {
        set('APR_RATE', neg !== '' ? neg : Number(quoted));
        set('S4_ACTUAL', now); set('S4_DOER', u.email); set('S4_STATUS', 'Approved'); cnt.approve++;
      } else { set('APR_RATE', ''); set('S4_STATUS', 'Hold'); cnt.hold++; }
    });
    W.forEach(w => d.sh.getRange(w[0], w[1]).setValue(w[2]));
    SpreadsheetApp.flush(); recalc_('Indent');
    return cnt;
  } finally { lock.releaseLock(); }
}

// ---------- Step 5: Create PO from approved vendor & rate → PDF → WhatsApp / Gmail ----------
const PO_STEP = 'S5';
const PO_LOG = 'PO_Log';
const PO_HDR = ['PO_NO', 'VENDOR', 'CONTACT', 'PHONE', 'EMAIL', 'PO_DATE', 'DELIVERY', 'PAY_TERMS', 'QUOT_REF', 'FREIGHT', 'LU', 'TERMS', 'SUBTOTAL', 'TOTAL',
  'PDF_URL', 'PDF_ID', 'WA_STATUS', 'WA_AT', 'WA_BY', 'MAIL_STATUS', 'MAIL_AT', 'MAIL_BY', 'MAIL_TO', 'STATUS', 'CREATED_AT', 'CREATED_BY'];
const PO_TERMS = ['GST extra as applicable.', 'Material must match the specification; rejected material will be returned at your cost.',
  'Please mention our PO No on your invoice, delivery challan and all correspondence.', 'Delivery to our factory; inform us before dispatch.'].join('\n');
function poLog_() {
  const ss = getSS_(); let sh = ss.getSheetByName(PO_LOG);
  if (!sh) { sh = ss.insertSheet(PO_LOG); sh.getRange(1, 1, 1, PO_HDR.length).setValues([PO_HDR]).setFontWeight('bold').setBackground('#0c1b33').setFontColor('#ffffff'); sh.setFrozenRows(1); }
  return sh;
}
function poLogGet_(poNo) {
  const sh = poLog_(); if (sh.getLastRow() < 2) return null;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, PO_HDR.length).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === String(poNo)) { const o = { _row: i + 2 }; PO_HDR.forEach((h, j) => o[h] = v[i][j]); return o; }
  return null;
}
function poLogSet_(o, vals) { const sh = poLog_(); Object.keys(vals).forEach(k => { const c = PO_HDR.indexOf(k); if (c >= 0) sh.getRange(o._row, c + 1).setValue(vals[k]); o[k] = vals[k]; }); }
const mailOk_ = e => /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(String(e || '').trim());
function vendorContacts_() {
  const ss = getSS_(), out = {};
  const vm = ss.getSheetByName('Vendor_Master');
  if (vm && vm.getLastRow() > 1) {
    const v = vm.getDataRange().getValues(), h = v[0].map(x => String(x).trim().toUpperCase().replace(/[\s-]+/g, '_'));
    const ix = n => { for (const k of n) { const i = h.indexOf(k); if (i >= 0) return i; } return -1; };
    const iN = ix(['VENDOR_NAME', 'NAME']), iP = ix(['CONTACT_NUMBER', 'PHONE', 'MOBILE', 'WHATSAPP']), iC = ix(['CONTACT_PERSON']), iE = ix(['EMAIL', 'EMAIL_ID', 'MAIL']), iA = ix(['ADDRESS']), iG = ix(['GSTIN', 'GST', 'GST_NO']);
    if (iN >= 0) v.slice(1).forEach(r => { const n = String(r[iN] || '').trim(); if (!n) return;
      out[n.toLowerCase()] = { phone: iP >= 0 ? phone_(r[iP]) : '', person: iC >= 0 ? String(r[iC] || '') : '', email: iE >= 0 ? String(r[iE] || '').trim() : '', address: iA >= 0 ? String(r[iA] || '') : '', gst: iG >= 0 ? String(r[iG] || '') : '' }; });
  }
  const rl = ss.getSheetByName(RFQ_SHEET);
  if (rl && rl.getLastRow() > 1) rl.getRange(2, 1, rl.getLastRow() - 1, 4).getValues().forEach(r => { const k = String(r[2] || '').trim().toLowerCase(); if (!k) return;
    const o = out[k] || (out[k] = { phone: '', person: '', email: '', address: '', gst: '' }); if (!o.phone) o.phone = phone_(r[3]); });
  const pl = ss.getSheetByName(PO_LOG);                 // numbers / mails typed on earlier POs
  if (pl && pl.getLastRow() > 1) pl.getRange(2, 1, pl.getLastRow() - 1, 5).getValues().forEach(r => { const k = String(r[1] || '').trim().toLowerCase(); if (!k) return;
    const o = out[k] || (out[k] = { phone: '', person: '', email: '', address: '', gst: '' }); if (r[3]) o.phone = phone_(r[3]) || o.phone; if (mailOk_(r[4])) o.email = String(r[4]).trim(); if (r[2] && !o.person) o.person = String(r[2]); });
  return out;
}
function vendorRemember_(name, phone, email) {      // keep vendor email / phone in Vendor_Master for next time
  try {
    const vm = getSS_().getSheetByName('Vendor_Master'); if (!vm || vm.getLastRow() < 2) return;
    let h = vm.getRange(1, 1, 1, vm.getLastColumn()).getValues()[0].map(x => String(x).trim().toUpperCase());
    let iE = h.indexOf('EMAIL'); if (iE < 0 && mailOk_(email)) { iE = h.length; vm.getRange(1, iE + 1).setValue('EMAIL').setFontWeight('bold'); }
    const iN = h.indexOf('VENDOR_NAME'), iP = h.indexOf('CONTACT_NUMBER'); if (iN < 0) return;
    const names = vm.getRange(2, iN + 1, vm.getLastRow() - 1, 1).getValues();
    const i = names.findIndex(r => String(r[0]).trim().toLowerCase() === String(name).trim().toLowerCase()); if (i < 0) return;
    if (mailOk_(email) && iE >= 0 && !String(vm.getRange(i + 2, iE + 1).getValue()).trim()) vm.getRange(i + 2, iE + 1).setValue(String(email).trim());
    if (phone && iP >= 0 && !String(vm.getRange(i + 2, iP + 1).getValue()).trim()) vm.getRange(i + 2, iP + 1).setValue(String(phone));
  } catch (e) {}
}
// approved indent lines still waiting for a PO, with the vendor's quotation terms
function poQueue_() {
  const d = readTab_('Indent'), m = d.map, lines = [];
  d.vals.forEach((r, i) => {
    if (r[m.S4_STATUS - 1] !== 'Approved' || !(Number(r[m.BAL_PO - 1]) > 0)) return;
    const vendor = String(r[m.APR_VENDOR - 1] || r[m.SEL_VENDOR - 1] || '').trim(), rate = Number(r[m.APR_RATE - 1] || r[m.SEL_RATE - 1]) || 0;
    lines.push({ row: DATA_ROW + i, indentNo: String(r[m.INDENT_NO - 1]), code: String(r[m.ITEM_CODE - 1]), desc: d.disp[i][m.ITEM_DESC - 1], uom: d.disp[i][m.UOM - 1],
      bal: Number(r[m.BAL_PO - 1]), vendor, rate, reqBy: d.disp[i][m.REQ_BY - 1], reqIso: isoDate_(r[m.REQ_BY - 1]), apprAt: d.disp[i][m.S4_ACTUAL - 1], inq: d.disp[i][m.INQ_NO - 1] });
  });
  const terms = {}, q = readTab_('Quotation', true), qm = q.map;
  q.vals.forEach(r => { const k = String(r[qm.SUPPLIER - 1]).trim().toLowerCase() + '|' + String(r[qm.INDENT_NO - 1]); if (!r[qm.SUPPLIER - 1]) return;
    const t = terms[k] || (terms[k] = {}); ['QUOT_NO', 'TRANSPORT', 'LU_CHG', 'PAY_TERMS', 'DEL_DAYS'].forEach(x => { const v = r[qm[x] - 1]; if (v !== '' && v != null && t[x] === undefined) t[x] = v; }); });
  const ct = vendorContacts_(), contacts = {};
  lines.forEach(l => { const k = l.vendor.toLowerCase(); if (ct[k]) contacts[k] = ct[k]; });
  return { lines, terms, contacts, company: companyName_() };
}
function nextPoNo_(peek) {
  const pr = PropertiesService.getScriptProperties(), pre = pr.getProperty('PO_PREFIX') || 'PO-';
  let n = Number(pr.getProperty('LAST_PO_NO') || 0);
  const d = readTab_('PO', true), m = d.map;
  d.vals.forEach(r => { const s = String(r[m.PO_NO - 1]); if (s.indexOf(pre) === 0) { const mm = s.slice(pre.length).match(/^(\d+)$/); if (mm) n = Math.max(n, +mm[1]); } });
  if (!peek) pr.setProperty('LAST_PO_NO', String(n + 1));
  return pre + String(n + 1).padStart(4, '0');
}
// validate the form → header + lines (rate always from the approval, never from the browser)
function poBuild_(u, p) {
  const vendor = String(p.vendor || '').trim(); if (!vendor) throw new Error('Vendor missing');
  const d = readTab_('Indent', true), m = d.map, seen = {}, lines = [];
  (p.lines || []).forEach(l => {
    const row = Number(l.row), r = d.vals[row - DATA_ROW]; if (!r || seen[row]) return; seen[row] = 1;
    const code = String(r[m.ITEM_CODE - 1]), v = String(r[m.APR_VENDOR - 1] || r[m.SEL_VENDOR - 1] || '').trim();
    if (r[m.S4_STATUS - 1] !== 'Approved') throw new Error(code + ' is not approved at Step ' + stepDisp_(4));
    if (v.toLowerCase() !== vendor.toLowerCase()) throw new Error(code + ' is approved for ' + v + ', not ' + vendor);
    const bal = Number(r[m.BAL_PO - 1]) || 0, qty = Math.round(Number(l.qty) * 1000) / 1000;
    if (!(qty > 0)) throw new Error('Enter PO qty for ' + code);
    if (qty > bal + 1e-9) throw new Error(code + ': PO qty ' + qty + ' is more than balance ' + bal);
    const rate = Number(r[m.APR_RATE - 1] || r[m.SEL_RATE - 1]) || 0; if (!(rate > 0)) throw new Error(code + ': approved rate missing');
    lines.push({ row, indentNo: String(r[m.INDENT_NO - 1]), code, desc: String(r[m.ITEM_DESC - 1] || ''), uom: String(r[m.UOM - 1] || ''), qty, rate, amount: Math.round(qty * rate * 100) / 100 });
  });
  if (!lines.length) throw new Error('Select at least one item');
  const num = v => { const n = Number(String(v == null ? '' : v).replace(/,/g, '')); return isNaN(n) || n < 0 ? 0 : Math.round(n * 100) / 100; };
  const sub = Math.round(lines.reduce((a, l) => a + l.amount, 0) * 100) / 100, freight = num(p.freight), lu = num(p.lu);
  const poDate = toCell_('PO_DATE', p.poDate) || new Date(), delivery = toCell_('DELIVERY', p.delivery);
  if (!(delivery instanceof Date)) throw new Error('Enter delivery date');
  const phone = phone_(p.phone), email = String(p.email || '').trim();
  if (email && !mailOk_(email)) throw new Error('Email is not valid');
  return { vendor: lines.length ? vendor : '', contact: String(p.contact || '').trim(), phone, email, poDate, delivery, payTerms: String(p.payTerms || '').trim(),
    quotRef: String(p.quotRef || '').trim(), freight, lu, terms: String(p.terms || '').trim(), lines, sub, total: Math.round((sub + freight + lu) * 100) / 100,
    address: String(p.address || '').trim(), gst: String(p.gst || '').trim() };
}
function poHtml_(po, poNo, u) {
  const tz = Session.getScriptTimeZone(), co = companyName_(), pr = PropertiesService.getScriptProperties();
  const coAddr = pr.getProperty('COMPANY_ADDRESS') || '', coGst = pr.getProperty('COMPANY_GSTIN') || '';
  const e = x => String(x == null ? '' : x).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const dt = x => x instanceof Date ? Utilities.formatDate(x, tz, 'dd/MM/yyyy') : e(x);
  const mn = n => Number(n || 0).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const ind = po.lines.map(l => l.indentNo).filter((v, i, a) => v && a.indexOf(v) === i).join(', ');
  const tr = (k, v) => v ? '<tr><td class="k">' + k + '</td><td>' + v + '</td></tr>' : '';
  return '<!DOCTYPE html><html><head><meta charset="utf-8"><style>body{font-family:Arial,sans-serif;color:#1d2433;font-size:10.5px;margin:26px}table{font-size:inherit;border-collapse:collapse}' +
    'h1{font-size:19px;margin:0;color:#0c1b33}.top{width:100%;border-bottom:3px solid #e6007e;margin-bottom:12px}.top td{padding:0 0 9px 0;vertical-align:bottom}.t{font-size:15px;font-weight:bold;letter-spacing:1.5px;color:#e6007e}' +
    '.box{width:100%;margin-bottom:12px}.box>tbody>tr>td{width:50%;vertical-align:top;border:1px solid #dde2ea;padding:9px 11px}.lb{font-size:9px;color:#6b7385;text-transform:uppercase;letter-spacing:.5px;margin-bottom:4px}' +
    '.kv td{padding:2px 10px 2px 0}.kv td.k{color:#6b7385;white-space:nowrap}' +
    'table.i{width:100%}table.i th{background:#0c1b33;color:#fff;text-align:left;padding:6px;font-size:9.5px}table.i td{border-bottom:1px solid #dde2ea;padding:6px}.n{text-align:right}' +
    '.tot{width:46%;margin-left:54%;margin-top:6px}.tot td{padding:4px 6px}.tot tr.g td{border-top:2px solid #0c1b33;font-weight:bold;font-size:12px;color:#0c1b33}' +
    '.tc{margin-top:14px;background:#f4f6fa;border-radius:5px;padding:9px 11px;line-height:1.55}.sg{width:100%;margin-top:34px}.sg td{vertical-align:bottom}.mut{color:#6b7385}</style></head><body>' +
    '<table class="top"><tr><td><h1>' + e(co) + '</h1><div class="mut" style="margin-top:3px">' + (coAddr ? e(coAddr) + '<br>' : '') + (coGst ? 'GSTIN: ' + e(coGst) : 'Purchase Department') + '</div></td>' +
    '<td style="text-align:right"><div class="t">PURCHASE ORDER</div><div style="margin-top:4px;font-size:12px"><strong>' + e(poNo) + '</strong></div></td></tr></table>' +
    '<table class="box"><tr><td><div class="lb">Vendor</div><strong style="font-size:12px">' + e(po.vendor) + '</strong><table class="kv" style="margin-top:4px">' +
    tr('Address', e(po.address)) + tr('GSTIN', e(po.gst)) + tr('Contact', e(po.contact)) + tr('Phone', po.phone ? '+' + e(po.phone) : '') + tr('Email', e(po.email)) + '</table></td>' +
    '<td><div class="lb">Order Details</div><table class="kv">' + tr('PO No', '<strong>' + e(poNo) + '</strong>') + tr('PO Date', dt(po.poDate)) + tr('Delivery Date', '<strong>' + dt(po.delivery) + '</strong>') +
    tr('Payment Terms', e(po.payTerms)) + tr('Quotation Ref', e(po.quotRef)) + tr('Indent Ref', e(ind)) + '</table></td></tr></table>' +
    '<table class="i"><tr><th style="width:22px">#</th><th>Item Description</th><th>Item Code</th><th>Indent No</th><th class="n">Qty</th><th>UOM</th><th class="n">Rate (&#8377;)</th><th class="n">Amount (&#8377;)</th></tr>' +
    po.lines.map((l, i) => '<tr><td>' + (i + 1) + '</td><td>' + e(l.desc) + '</td><td>' + e(l.code) + '</td><td>' + e(l.indentNo) + '</td><td class="n"><strong>' + e(l.qty) + '</strong></td><td>' + e(l.uom) + '</td><td class="n">' + mn(l.rate) + '</td><td class="n">' + mn(l.amount) + '</td></tr>').join('') +
    '</table><table class="tot"><tr><td>Sub Total</td><td class="n">' + mn(po.sub) + '</td></tr>' + (po.freight ? '<tr><td>Freight / Transport</td><td class="n">' + mn(po.freight) + '</td></tr>' : '') +
    (po.lu ? '<tr><td>Loading / Unloading</td><td class="n">' + mn(po.lu) + '</td></tr>' : '') + '<tr class="g"><td>Total (&#8377;)</td><td class="n">' + mn(po.total) + '</td></tr></table>' +
    (po.terms ? '<div class="tc"><strong>Terms &amp; Conditions</strong><br>' + po.terms.split('\n').filter(Boolean).map((t, i) => (i + 1) + '. ' + e(t)).join('<br>') + '</div>' : '') +
    '<table class="sg"><tr><td class="mut">Prepared by: ' + e(u ? u.email : '') + '</td><td style="text-align:right">For <strong>' + e(co) + '</strong><br><br><br>Authorised Signatory</td></tr></table></body></html>';
}
function poPreview_(u, p) { return poHtml_(poBuild_(u, p), p.poNo || nextPoNo_(true) + ' (draft)', u); }
function poSaveFile_(html, poNo, vendor) {
  const blob = HtmlService.createHtmlOutput(html).getBlob().getAs('application/pdf').setName(poNo + ' - ' + String(vendor).replace(/[\\/:*?"<>|]/g, ' ') + '.pdf');
  const f = rfqFolder_().createFile(blob);
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { try { f.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) {} }
  return f;
}
function poCreate_(u, p) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const po = poBuild_(u, p), poNo = nextPoNo_(false), now = new Date();
    const d = readTab_('PO', true), m = d.map, start = lastDataRow_(d.sh, m) + 1;
    if (start + po.lines.length - 1 > LAST_ROW) throw new Error('PO sheet is full \u2013 add rows');
    const f = poSaveFile_(poHtml_(po, poNo, u), poNo, po.vendor), url = f.getUrl();
    writeCols_(d.sh, m, start, po.lines.map(l => ({ TS: now, PO_NO: poNo, PO_DATE: po.poDate, INDENT_NO: l.indentNo, ITEM_CODE: l.code, VENDOR: po.vendor, PO_QTY: l.qty, RATE: l.rate,
      DELIVERY: po.delivery, PO_TYPE: 'Step 5 PO', ENTRY_BY: u.email, PO_PDF: url, PO_WA: 'Not sent', PO_MAIL: 'Not sent' })),
      ['TS', 'PO_NO', 'PO_DATE', 'INDENT_NO', 'ITEM_CODE', 'VENDOR', 'PO_QTY', 'RATE', 'DELIVERY', 'PO_TYPE', 'ENTRY_BY', 'PO_PDF', 'PO_WA', 'PO_MAIL']);
    const row = {}; PO_HDR.forEach(h => row[h] = '');
    Object.assign(row, { PO_NO: poNo, VENDOR: po.vendor, CONTACT: po.contact, PHONE: po.phone, EMAIL: po.email, PO_DATE: po.poDate, DELIVERY: po.delivery, PAY_TERMS: po.payTerms,
      QUOT_REF: po.quotRef, FREIGHT: po.freight, LU: po.lu, TERMS: po.terms, SUBTOTAL: po.sub, TOTAL: po.total, PDF_URL: url, PDF_ID: f.getId(), WA_STATUS: 'Not sent',
      MAIL_STATUS: 'Not sent', STATUS: 'Created', CREATED_AT: now, CREATED_BY: u.email });
    poLog_().appendRow(PO_HDR.map(h => row[h]));
    vendorRemember_(po.vendor, po.phone, po.email);
    SpreadsheetApp.flush(); recalc_(['PO', 'Indent']);
    return poInfo_(poNo);
  } finally { lock.releaseLock(); }
}
// PO rows + log for the send screen (also for Direct POs that have no PDF yet)
function poInfo_(poNo) {
  const d = readTab_('PO'), m = d.map, lines = [];
  d.vals.forEach((r, i) => { if (String(r[m.PO_NO - 1]) !== String(poNo)) return;
    lines.push({ row: DATA_ROW + i, indentNo: d.disp[i][m.INDENT_NO - 1], code: d.disp[i][m.ITEM_CODE - 1], desc: d.disp[i][m.ITEM_DESC - 1], qty: r[m.PO_QTY - 1], uom: d.disp[i][m.UOM - 1],
      rate: r[m.RATE - 1], amount: Number(r[m.PO_QTY - 1]) * Number(r[m.RATE - 1]) || 0, vendor: d.disp[i][m.VENDOR - 1], poDate: d.disp[i][m.PO_DATE - 1], delivery: d.disp[i][m.DELIVERY - 1],
      done: r[m.S5_ACTUAL - 1] !== '', recd: Number(r[m.RECD_QTY - 1]) || 0 }); });
  if (!lines.length) throw new Error('PO ' + poNo + ' not found');
  const L = poLogGet_(poNo), ct = vendorContacts_()[String(lines[0].vendor).toLowerCase()] || {};
  const tz = Session.getScriptTimeZone(), f = x => x instanceof Date ? Utilities.formatDate(x, tz, 'dd/MM/yyyy HH:mm') : String(x || '');
  return { poNo: String(poNo), vendor: lines[0].vendor, poDate: lines[0].poDate, delivery: lines[0].delivery, lines, company: companyName_(),
    total: L ? Number(L.TOTAL) : lines.reduce((a, l) => a + l.amount, 0), url: L ? L.PDF_URL : '', phone: (L && L.PHONE) || ct.phone || '', email: (L && L.EMAIL) || ct.email || '',
    contact: (L && L.CONTACT) || ct.person || '', wa: L ? String(L.WA_STATUS) + (L.WA_AT ? ' \u00b7 ' + f(L.WA_AT) : '') : 'Not sent', waSent: !!(L && L.WA_STATUS === 'Sent'),
    mail: L ? String(L.MAIL_STATUS) + (L.MAIL_AT ? ' \u00b7 ' + f(L.MAIL_AT) + (L.MAIL_TO ? ' \u00b7 ' + L.MAIL_TO : '') : '') : 'Not sent', mailSent: !!(L && L.MAIL_STATUS === 'Sent'),
    done: lines.every(l => l.done), hasLog: !!L, canCancel: !!L && L.WA_STATUS !== 'Sent' && L.MAIL_STATUS !== 'Sent' && lines.every(l => !l.done && !l.recd) };
}
// Direct PO (made from the entry form) → build its PDF from the sheet rows
function poPdfMake_(u, p) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const I = poInfo_(p.poNo); if (I.url) return I;
    const ct = vendorContacts_()[String(I.vendor).toLowerCase()] || {};
    const po = { vendor: I.vendor, contact: ct.person || '', phone: phone_(p.phone) || ct.phone || '', email: mailOk_(p.email) ? String(p.email).trim() : ct.email || '', address: ct.address || '', gst: ct.gst || '',
      poDate: I.poDate, delivery: I.delivery, payTerms: '', quotRef: '', freight: 0, lu: 0, terms: PO_TERMS,
      lines: I.lines.map(l => ({ indentNo: l.indentNo, code: l.code, desc: l.desc, uom: l.uom, qty: l.qty, rate: Number(l.rate) || 0, amount: Math.round(l.amount * 100) / 100 })) };
    po.sub = po.total = Math.round(po.lines.reduce((a, l) => a + l.amount, 0) * 100) / 100;
    const f = poSaveFile_(poHtml_(po, I.poNo, u), I.poNo, I.vendor), now = new Date(), row = {};
    PO_HDR.forEach(h => row[h] = '');
    Object.assign(row, { PO_NO: I.poNo, VENDOR: I.vendor, CONTACT: po.contact, PHONE: po.phone, EMAIL: po.email, PO_DATE: I.poDate, DELIVERY: I.delivery, TERMS: po.terms, SUBTOTAL: po.sub, TOTAL: po.total,
      PDF_URL: f.getUrl(), PDF_ID: f.getId(), WA_STATUS: 'Not sent', MAIL_STATUS: 'Not sent', STATUS: 'Created', CREATED_AT: now, CREATED_BY: u.email });
    poLog_().appendRow(PO_HDR.map(h => row[h]));
    poSync_(I.poNo, u);
    return poInfo_(I.poNo);
  } finally { lock.releaseLock(); }
}
function poMark_(u, p) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const L = poLogGet_(p.poNo); if (!L) throw new Error('Create the PO PDF first');
    if (L.STATUS === 'Cancelled') throw new Error(p.poNo + ' is cancelled');
    const now = new Date();
    if (p.ch === 'wa') {
      const ph = phone_(p.phone || L.PHONE); if (!ph) throw new Error('Enter a valid WhatsApp number');
      poLogSet_(L, { WA_STATUS: 'Sent', WA_AT: now, WA_BY: u.email, PHONE: ph });
      vendorRemember_(L.VENDOR, ph, '');
    } else if (p.ch === 'mail') {
      const to = String(p.to || '').split(/[,;\s]+/).filter(Boolean);
      if (!to.length || !to.every(mailOk_)) throw new Error('Enter a valid email address');
      const co = companyName_(), file = DriveApp.getFileById(String(L.PDF_ID));
      const subj = String(p.subject || ('Purchase Order ' + L.PO_NO + ' \u2013 ' + co)).slice(0, 200);
      const body = String(p.body || '').trim() || ('Dear ' + (L.CONTACT || 'Sir / Madam') + ',\n\nPlease find attached our Purchase Order ' + L.PO_NO + '.\nKindly confirm acceptance and the dispatch date.\n\nRegards,\nPurchase Team\n' + co);
      MailApp.sendEmail({ to: to.join(','), cc: String(p.cc || '').split(/[,;\s]+/).filter(mailOk_).join(','), subject: subj, body,
        htmlBody: body.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/\n/g, '<br>'), name: co + ' \u2013 Purchase', attachments: [file.getAs('application/pdf')] });
      poLogSet_(L, { MAIL_STATUS: 'Sent', MAIL_AT: now, MAIL_BY: u.email, MAIL_TO: to.join(', '), EMAIL: to[0] });
      vendorRemember_(L.VENDOR, '', to[0]);
    } else throw new Error('Unknown channel');
    poLogSet_(L, { STATUS: 'Sent' });
    poSync_(p.poNo, u);
    return poInfo_(p.poNo);
  } finally { lock.releaseLock(); }
}
// copy PDF link / WhatsApp / Gmail status to the PO rows; first send marks Step-5 done
function poSync_(poNo, u) {
  const L = poLogGet_(poNo); if (!L) return;
  const tz = Session.getScriptTimeZone(), f = x => x instanceof Date ? Utilities.formatDate(x, tz, 'dd/MM HH:mm') : '';
  const wa = L.WA_STATUS === 'Sent' ? 'Sent ' + f(L.WA_AT) + (L.PHONE ? ' \u00b7 +' + L.PHONE : '') : 'Not sent';
  const ml = L.MAIL_STATUS === 'Sent' ? 'Sent ' + f(L.MAIL_AT) + (L.MAIL_TO ? ' \u00b7 ' + L.MAIL_TO : '') : 'Not sent';
  const via = L.WA_STATUS === 'Sent' && L.MAIL_STATUS === 'Sent' ? 'Both' : L.WA_STATUS === 'Sent' ? 'WhatsApp' : L.MAIL_STATUS === 'Sent' ? 'Email' : '';
  const d = readTab_('PO', true), m = d.map, now = new Date();
  d.vals.forEach((r, i) => {
    if (String(r[m.PO_NO - 1]) !== String(poNo)) return; const row = DATA_ROW + i;
    d.sh.getRange(row, m.PO_PDF).setValue(L.PDF_URL); d.sh.getRange(row, m.PO_WA).setValue(wa); d.sh.getRange(row, m.PO_MAIL).setValue(ml);
    if (via) d.sh.getRange(row, m.SENT_VIA).setValue(via);
    if (via && r[m.S5_ACTUAL - 1] === '' && r[m.S5_PLANNED - 1] !== '') d.sh.getRange(row, m.S5_ACTUAL, 1, 3).setValues([[now, u ? u.email : '', 'Done']]);
  });
  SpreadsheetApp.flush(); recalc_('PO');
}
// cancel a PO that was not sent yet → its lines go back to "Create PO"
function poCancel_(u, p) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const I = poInfo_(p.poNo); if (!I.canCancel) throw new Error(p.poNo + ' cannot be cancelled \u2013 it was already sent / received');
    const L = poLogGet_(p.poNo);
    if (u.role !== 'ADMIN' && String(L.CREATED_BY).toLowerCase() !== u.email) throw new Error('Only the person who made this PO or an Admin can cancel it');
    const sh = getSS_().getSheetByName('PO'); delRows_(sh, I.lines.map(l => l.row));
    poLogSet_(L, { STATUS: 'Cancelled' });
    try { DriveApp.getFileById(String(L.PDF_ID)).setTrashed(true); } catch (e) {}
    SpreadsheetApp.flush(); recalc_(['PO', 'Indent']);
    return { cancelled: I.lines.length };
  } finally { lock.releaseLock(); }
}
/** Run once from the editor after this update: asks for the Gmail (send mail) permission. */
function authorizeMail() { MailApp.getRemainingDailyQuota(); DriveApp.getRootFolder(); Logger.log('Mail permission OK \u2013 daily quota: ' + MailApp.getRemainingDailyQuota()); }

// ---------- Step 7: Dispatch follow-up – keeps running (log) till the PO line is fully received ----------
const FUP_STEP = 'S7';
function fupSave_(u, p) {
  const poNo = String(p.poNo || '').trim(), remark = String(p.remark || '').trim();
  if (!poNo) throw new Error('PO No missing'); if (!remark) throw new Error('Enter follow-up remarks');
  const exp = toCell_('EXP_DISPATCH', p.expDispatch), nxt = toCell_('NEXT_FUP', p.nextFup);
  if (p.expDispatch && !(exp instanceof Date)) throw new Error('Expected dispatch date is not valid');
  if (p.nextFup && !(nxt instanceof Date)) throw new Error('Next follow-up date is not valid');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const d = readTab_('PO', true), m = d.map, now = new Date(), tz = Session.getScriptTimeZone();
    const f = x => Utilities.formatDate(x, tz, 'dd/MM');
    const line = Utilities.formatDate(now, tz, 'dd/MM HH:mm') + ' \u00b7 ' + (u.name || u.email) + ': ' + remark + (exp instanceof Date ? ' (exp. dispatch ' + f(exp) + ')' : '');
    let n = 0;
    d.vals.forEach((r, i) => {
      if (String(r[m.PO_NO - 1]) !== poNo || r[m.S7_PLANNED - 1] === '' || r[m.S7_ACTUAL - 1] !== '') return;
      const row = DATA_ROW + i, old = String(r[m.FOLLOW_RMK - 1] || '').trim();
      if (exp instanceof Date) d.sh.getRange(row, m.EXP_DISPATCH).setValue(exp);
      d.sh.getRange(row, m.NEXT_FUP).setValue(nxt instanceof Date ? nxt : '');
      d.sh.getRange(row, m.LAST_FUP).setValue(now);
      d.sh.getRange(row, m.FUP_CNT).setValue((Number(r[m.FUP_CNT - 1]) || 0) + 1);
      d.sh.getRange(row, m.FOLLOW_RMK).setValue(old ? old + '\n' + line : line);
      n++;
    });
    if (!n) throw new Error('No open follow-up on ' + poNo + ' \u2013 refresh');
    SpreadsheetApp.flush();
    return { lines: n };
  } finally { lock.releaseLock(); }
}
// a PO line that is fully received (or whose balance was accepted short) closes its follow-up step
function fupAutoClose_() {
  const d = readTab_('PO', true), m = d.map, now = new Date();
  d.vals.forEach((r, i) => {
    if (r[m.PO_NO - 1] === '' || r[m.S7_PLANNED - 1] === '' || r[m.S7_ACTUAL - 1] !== '') return;
    const sq = Number(r[m.SHORT_QTY - 1]) || 0;
    if (!(Number(r[m.RECD_QTY - 1]) > 0 || sq > 0) || Number(r[m.PENDING - 1]) > 0) return;
    d.sh.getRange(DATA_ROW + i, m.S7_ACTUAL, 1, 3).setValues([[now, sq > 0 ? 'Auto \u2013 shortfall accepted' : 'Auto \u2013 material received', 'Done']]);
  });
}
// Accept Shortfall: the buyer agrees not to receive the balance of chosen PO lines → pending 0, follow-up closes
function fupShort_(u, p) {
  const poNo = String(p.poNo || '').trim(), reason = String(p.reason || '').trim(), rows = (p.rows || []).map(Number).filter(Boolean);
  if (!poNo) throw new Error('PO No missing'); if (!reason) throw new Error('Enter the reason for accepting the shortfall');
  if (!rows.length) throw new Error('Select at least one item');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    recalc_('PO');
    const d = readTab_('PO', true), m = d.map, now = new Date(), tz = Session.getScriptTimeZone(), who = u.name || u.email;
    const stamp = Utilities.formatDate(now, tz, 'dd/MM HH:mm'), done = [];
    rows.forEach(row => {
      const i = row - DATA_ROW, r = d.vals[i];
      if (!r || String(r[m.PO_NO - 1]) !== poNo) throw new Error('Item not found on ' + poNo + ' \u2013 refresh');
      const pend = Number(r[m.PENDING - 1]) || 0, code = String(r[m.ITEM_CODE - 1]);
      if (!(pend > 0)) throw new Error(code + ' has nothing pending \u2013 refresh');
      const sq = (Number(r[m.SHORT_QTY - 1]) || 0) + pend, old = String(r[m.SHORT_RMK - 1] || '').trim(), hist = String(r[m.FOLLOW_RMK - 1] || '').trim();
      const line = stamp + ' \u00b7 ' + who + ': Shortfall accepted \u2013 ' + pend + ' ' + String(r[m.UOM - 1] || '') + ' not to be received (' + reason + ')';
      d.sh.getRange(row, m.SHORT_QTY).setValue(Math.round(sq * 100) / 100);
      d.sh.getRange(row, m.SHORT_RMK).setValue(old ? old + ' | ' + reason : reason);
      d.sh.getRange(row, m.FOLLOW_RMK).setValue(hist ? hist + '\n' + line : line);
      d.sh.getRange(row, m.LAST_FUP).setValue(now);
      if (r[m.S7_PLANNED - 1] !== '' && r[m.S7_ACTUAL - 1] === '') d.sh.getRange(row, m.S7_ACTUAL, 1, 3).setValues([[now, who + ' (shortfall accepted)', 'Done']]);
      done.push(code);
    });
    SpreadsheetApp.flush(); recalc_(['PO', 'Indent']); fupAutoClose_(); SpreadsheetApp.flush();
    return { items: done };
  } finally { lock.releaseLock(); }
}
// run by Repair (v8 → v9): a follow-up that was closed by hand while material is still pending is opened again
function fupReopenStale_() {
  const d = readTab_('PO', true), m = d.map, tz = Session.getScriptTimeZone(), stamp = Utilities.formatDate(new Date(), tz, 'dd/MM HH:mm');
  d.vals.forEach((r, i) => {
    if (r[m.PO_NO - 1] === '' || r[m.S7_ACTUAL - 1] === '' || !(Number(r[m.PENDING - 1]) > 0)) return;
    const row = DATA_ROW + i, hist = String(r[m.FOLLOW_RMK - 1] || '').trim(), line = stamp + ' \u00b7 System: follow-up reopened \u2013 ' + r[m.PENDING - 1] + ' still pending';
    d.sh.getRange(row, m.S7_ACTUAL, 1, 3).setValues([['', '', '']]);
    d.sh.getRange(row, m.FOLLOW_RMK).setValue(hist ? hist + '\n' + line : line);
  });
  SpreadsheetApp.flush();
}

// ---------- Material receiving – PO wise ----------
const REC_STEP = 'S8';
function recvQueue_() {
  const d = readTab_('PO'), m = d.map, lines = [], inqMap = {}, ix = readTab_('Indent', true);
  ix.vals.forEach(r => { const n = String(r[ix.map.INDENT_NO - 1] || '').trim(), q = String(r[ix.map.INQ_NO - 1] || '').trim(); if (n && q && !inqMap[n]) inqMap[n] = q; });
  d.vals.forEach((r, i) => {
    if (r[m.PO_NO - 1] === '' || !(Number(r[m.PENDING - 1]) > 0)) return;
    lines.push({ row: DATA_ROW + i, poNo: String(r[m.PO_NO - 1]), poDate: d.disp[i][m.PO_DATE - 1], vendor: d.disp[i][m.VENDOR - 1], indentNo: d.disp[i][m.INDENT_NO - 1], inq: (inqMap[String(r[m.INDENT_NO - 1]).trim()] || ''),
      code: d.disp[i][m.ITEM_CODE - 1], desc: d.disp[i][m.ITEM_DESC - 1], uom: d.disp[i][m.UOM - 1], poQty: Number(r[m.PO_QTY - 1]) || 0, recd: Number(r[m.RECD_QTY - 1]) || 0,
      rej: Number(r[m.REJ_QTY - 1]) || 0, pending: Number(r[m.PENDING - 1]) || 0, delivery: d.disp[i][m.DELIVERY - 1], delIso: isoDate_(r[m.DELIVERY - 1]),
      sent: r[m.S5_ACTUAL - 1] !== '', accepted: d.disp[i][m.S6_STATUS - 1], expDispatch: m.EXP_DISPATCH ? d.disp[i][m.EXP_DISPATCH - 1] : '', status: d.disp[i][m.LINE_STATUS - 1] });
  });
  const rd = readTab_('Receiving', true), rm = rd.map, used = {};
  rd.vals.forEach(r => { const v = String(r[rm.INVOICE_NO - 1] || '').trim(); if (v) used[v.toUpperCase()] = 1; });
  return { lines, nextInv: nextChlNo_(true), used: Object.keys(used) };
}
// auto Invoice / Challan No for a receipt: CHL-0001, CHL-0002 … (prefix: Script Property CHL_PREFIX)
function nextChlNo_(peek) {
  const pr = PropertiesService.getScriptProperties(), pre = pr.getProperty('CHL_PREFIX') || 'CHL-';
  let n = Number(pr.getProperty('LAST_CHL_NO') || 0);
  const d = readTab_('Receiving', true), m = d.map;
  d.vals.forEach(r => { const v = String(r[m.INVOICE_NO - 1] || '').trim(); if (v.indexOf(pre) === 0) { const mm = v.slice(pre.length).match(/^(\d+)$/); if (mm) n = Math.max(n, +mm[1]); } });
  if (!peek) pr.setProperty('LAST_CHL_NO', String(n + 1));
  return pre + String(n + 1).padStart(4, '0');
}
function chlExists_(no) {
  const d = readTab_('Receiving', true), m = d.map, k = String(no).trim().toUpperCase();
  return d.vals.some(r => String(r[m.INVOICE_NO - 1] || '').trim().toUpperCase() === k);
}
function recvSave_(u, p) {
  const poNo = String(p.poNo || '').trim();
  let inv = String(p.invoiceNo || '').trim();
  if (!poNo) throw new Error('PO No missing'); if (!inv && !p.autoInv) throw new Error('Invoice / Challan No is required');
  const invDate = toCell_('INVOICE_DATE', p.invoiceDate); if (!(invDate instanceof Date)) throw new Error('Invoice date is required');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    if (p.autoInv) inv = nextChlNo_(false);                           // auto number is given at save time, so two users never get the same one
    else if (chlExists_(inv)) throw new Error('Invoice / Challan No ' + inv + ' already exists');
    const d = readTab_('PO', true), m = d.map, seen = {}, objs = [], now = new Date();
    (p.lines || []).forEach(l => {
      const row = Number(l.row), r = d.vals[row - DATA_ROW], q = Math.round(Number(l.qty) * 1000) / 1000;
      if (!(q > 0) || seen[row]) return; seen[row] = 1;
      if (!r || String(r[m.PO_NO - 1]) !== poNo) throw new Error('Data changed \u2013 refresh and try again');
      const code = String(r[m.ITEM_CODE - 1]), pend = Number(r[m.PENDING - 1]) || 0;
      if (q > pend + 1e-9) throw new Error(code + ': received ' + q + ' is more than pending ' + pend);
      objs.push({ TS: now, PO_NO: poNo, ITEM_CODE: r[m.ITEM_CODE - 1], INVOICE_NO: inv, INVOICE_DATE: invDate, RECD_QTY: q });
    });
    if (!objs.length) throw new Error('Enter received qty for at least one item');
    const rs = getSS_().getSheetByName('Receiving'), rm = buildMaps_().maps.Receiving, start = lastDataRow_(rs, rm) + 1;
    if (start + objs.length - 1 > LAST_ROW) throw new Error('Receiving sheet is full \u2013 add rows');
    writeCols_(rs, rm, start, objs, ['TS', 'PO_NO', 'ITEM_CODE', 'INVOICE_NO', 'INVOICE_DATE', 'RECD_QTY']);
    SpreadsheetApp.flush();
    grnAuto_(u);                                                       // GRN No given now → goes straight to Quality Check
    recalc_(['Receiving', 'PO']);
    fupAutoClose_();
    SpreadsheetApp.flush();
    return { lines: objs.length, invoiceNo: inv };
  } finally { lock.releaseLock(); }
}

function indentLines_(indentNo) {
  const d = readTab_('Indent'), m = d.map;
  return d.vals.map((r, i) => ({ r, i })).filter(o => String(o.r[m.INDENT_NO - 1]) === String(indentNo))
    .map(o => ({ ITEM_CODE: o.r[m.ITEM_CODE - 1], ITEM_DESC: o.r[m.ITEM_DESC - 1], QTY: o.r[m.QTY - 1], S1: o.r[m.S1_STATUS - 1] }));
}
function poCandidates_() {
  const d = readTab_('Indent'), m = d.map;
  return d.vals.filter(r => r[m.S4_STATUS - 1] === 'Approved' && Number(r[m.BAL_PO - 1]) > 0)
    .map(r => ({ INDENT_NO: String(r[m.INDENT_NO - 1]), ITEM_CODE: r[m.ITEM_CODE - 1], ITEM_DESC: r[m.ITEM_DESC - 1],
      BAL: r[m.BAL_PO - 1], VENDOR: (m.APR_VENDOR && r[m.APR_VENDOR - 1]) || r[m.SEL_VENDOR - 1] || r[m.L1_VENDOR - 1],
      RATE: (m.APR_RATE && r[m.APR_RATE - 1]) || r[m.SEL_RATE - 1] || r[m.L1_RATE - 1] }));
}
function poLines_(poNo) {
  const d = readTab_('PO'), m = d.map;
  return d.vals.filter(r => String(r[m.PO_NO - 1]) === String(poNo))
    .map(r => ({ ITEM_CODE: r[m.ITEM_CODE - 1], ITEM_DESC: r[m.ITEM_DESC - 1], VENDOR: r[m.VENDOR - 1], PO_QTY: r[m.PO_QTY - 1], PENDING: r[m.PENDING - 1] }));
}


// =====================================================================
//  MASTERS – Products (INVENTORY_CURRENT_STOCK), Vendors, Clients
// =====================================================================
const MASTER_PAGE = { product: 'M_PROD', vendor: 'M_VEND', client: 'M_CLIENT' };
const MASTER_PAGES = ['M_PROD', 'M_VEND', 'M_CLIENT'];
const MSHEETS = {
  vendor: { sheet: 'Vendor_Master', heads: ['VENDOR_NAME', 'CONTACT_PERSON', 'CONTACT_NUMBER', 'CREATED_AT', 'CREATED_BY'] },
  client: { sheet: 'Client_Master', heads: ['CUSTOMER_NAME', 'CONTACT_NUMBER', 'PAYMENT_TERMS', 'TRANSPORT_TERMS', 'REMARKS', 'EMAIL', 'ADDRESS', 'CREATED_AT', 'CREATED_BY'] },
};
const PROD_EXTRA_HEADS = ['SO_DESCRIPTION', 'PO_DESCRIPTION', 'TALLY_ALIAS'];
const normName_ = s => String(s == null ? '' : s).trim().replace(/\s+/g, ' ').toUpperCase();
const fmtDT_ = d => d instanceof Date ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') : String(d || '');

function mSheet_(type) {
  const ss = getSS_(), def = MSHEETS[type];
  let sh = ss.getSheetByName(def.sheet);
  if (!sh) {
    sh = ss.insertSheet(def.sheet);
    sh.getRange(1, 1, 1, def.heads.length).setValues([def.heads]).setFontWeight('bold').setBackground('#0c1b33').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}
function invHeads_(sh) { return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim().toUpperCase()); }

function masterList_(type) {
  const ss = getSS_();
  if (type === 'product') {
    const sh = ss.getSheetByName(INV), n = sh.getLastRow(), H = invHeads_(sh);
    if (n < 2) return { rows: [] };
    const v = sh.getRange(2, 1, n - 1, H.length).getValues(), c = k => H.indexOf(k);
    const pick = ['SKU', 'PRODUCT_NAME', 'CATEGORY_MAIN', 'CATEGORY_SUB', 'VARIANT_TYPE', 'UOM_SALES', 'CURRENT_STOCK', 'REORDER_POINT', 'LEAD_TIME', 'PACKING'].map(c);
    return { rows: v.filter(r => r[0] !== '').map(r => pick.map(i => { const x = i < 0 ? '' : r[i]; return typeof x === 'number' ? Math.round(x * 100) / 100 : String(x); })) };
  }
  const sh = mSheet_(type), def = MSHEETS[type], n = sh.getLastRow();
  const rows = n > 1 ? sh.getRange(2, 1, n - 1, def.heads.length).getValues().filter(r => String(r[0]).trim() !== '')
    .map(r => r.map(x => x instanceof Date ? fmtDT_(x) : String(x))) : [];
  if (type === 'vendor') {                     // + vendors known only from purchase history (Vendor tab)
    const seen = {}; rows.forEach(r => { seen[normName_(r[0])] = 1; r.push('Master'); });
    const l = ss.getSheetByName(LISTS), ln = l ? l.getLastRow() : 0;
    if (ln > 1) l.getRange(2, 1, ln - 1, 1).getValues().forEach(x => { const s = String(x[0]).trim(); if (s && !seen[normName_(s)]) { seen[normName_(s)] = 1; rows.push([s, '', '', '', '', 'History']); } });
  }
  return { rows };
}

function masterAdd_(u, type, rec) {
  const clean = k => String(rec[k] == null ? '' : rec[k]).trim().replace(/\s+/g, ' ');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = getSS_();
    if (type === 'product') {
      const name = clean('name'), prefix = clean('prefix').toUpperCase();
      ['name', 'cat', 'uom'].forEach(k => { if (!clean(k)) throw new Error({ name: 'Product Name', cat: 'Category Main', uom: 'UOM' }[k] + ' is required'); });
      if (!prefix) throw new Error('Select SKU');
      const sh = ss.getSheetByName(INV); let H = invHeads_(sh);
      PROD_EXTRA_HEADS.forEach(h => { if (H.indexOf(h) < 0) { sh.getRange(1, H.length + 1).setValue(h).setFontWeight('bold'); H.push(h); } });
      const n = sh.getLastRow(), iSku = H.indexOf('SKU'), iName = H.indexOf('PRODUCT_NAME');
      const cur = n > 1 ? sh.getRange(2, 1, n - 1, H.length).getValues() : [];
      const dup = cur.find(r => normName_(r[iName]) === normName_(name));
      if (dup) throw new Error('Product "' + name + '" already exists (SKU ' + dup[iSku] + ')');
      let max = 0; cur.forEach(r => { const m = String(r[iSku]).trim().toUpperCase().match(/^(.*?)\s*(\d+)$/); if (m && m[1] === prefix) max = Math.max(max, Number(m[2])); });
      const sku = prefix + ' ' + (max + 1);
      const num = (k, whole) => { const v = clean(k); if (v === '') return ''; if (isNaN(Number(v))) throw new Error(k + ' must be a number'); if (whole && !/^\d+$/.test(v)) throw new Error('Whole number only'); return Number(v); };
      const val = { SKU: sku, PRODUCT_NAME: name, CATEGORY_MAIN: clean('cat').toUpperCase(), CATEGORY_SUB: clean('sub'), VARIANT_TYPE: clean('variant'),
        UOM_SALES: clean('uom').toUpperCase(), CURRENT_STOCK: num('open') || 0, LEAD_TIME: num('lead'), REORDER_POINT: num('rop') || 0, PACKING: clean('packing'),
        IDENTITY_NAME_1: clean('id1'), IDENTITY_NAME_2: clean('id2'), NUMBER_OF_COLORS: num('ncol', true), BASE_COLOR: clean('base').toUpperCase(),
        WEIGHT: num('weight', true), SO_DESCRIPTION: clean('so'), PO_DESCRIPTION: clean('po'), TALLY_ALIAS: clean('alias') };
      const row = n + 1, hdrF = sh.getRange(1, 1, 1, H.length).getFormulas()[0], r2F = n > 1 ? sh.getRange(2, 1, 1, H.length).getFormulas()[0] : [];
      const out = H.map(h => val[h] === undefined ? '' : val[h]);
      sh.getRange(row, 1, 1, H.length).setValues([out]);
      // keep per-row formulas of the IMS sheet (if any column is a formula in row 2, copy it down)
      H.forEach((h, i) => { if (!hdrF[i] && r2F[i] && val[h] === undefined) sh.getRange(2, i + 1).copyTo(sh.getRange(row, i + 1)); });
      CacheService.getScriptCache().remove('ITEMS_N');               // web-app item list refreshes
      SpreadsheetApp.flush();
      return { key: sku, list: masterList_('product'), items: itemsCached_() };
    }
    const def = MSHEETS[type]; if (!def) throw new Error('Unknown master');
    const name = clean('name'); if (!name) throw new Error((type === 'vendor' ? 'Vendor' : 'Customer') + ' Name is required');
    const email = clean('email'); if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Enter a valid email address');
    const phone = clean('phone'); if (phone && !/^[+\d][\d\s\-()]{6,}$/.test(phone)) throw new Error('Enter a valid contact number');
    const existing = masterList_(type).rows;
    const dup = existing.find(r => normName_(r[0]) === normName_(name));
    if (dup) throw new Error((type === 'vendor' ? 'Vendor' : 'Client') + ' "' + name + '" already exists');
    const sh = mSheet_(type), now = new Date();
    const vals = type === 'vendor' ? [name, clean('person'), phone, now, u.email]
      : [name, phone, clean('pay'), clean('transport'), clean('remarks'), email, clean('address'), now, u.email];
    sh.getRange(sh.getLastRow() + 1, 1, 1, vals.length).setValues([vals]);
    if (type === 'vendor') buildLists_();
    SpreadsheetApp.flush();
    const res = { key: name, list: masterList_(type) };
    if (type === 'vendor') { const l = getSS_().getSheetByName(LISTS), ln = l.getLastRow(); res.vendors = ln > 1 ? l.getRange(2, 1, ln - 1, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean) : []; }
    return res;
  } finally { lock.releaseLock(); }
}
// =====================================================================
//  GRN (auto) · Step 9 Quality Check · Goods Return & Debit Note · IMS stock-in
// =====================================================================
const QC_STEP = 'S9', STK_STEP = 'S10', RET_STEP = 'S14';
const QC_REASONS = ['Damaged / broken', 'Wrong item / size', 'Quality not as per specification', 'Short / less weight', 'Wet / dirty / contaminated', 'Printing / colour mismatch', 'Expired / old stock', 'Other'];
const r3_ = n => Math.round((Number(n) || 0) * 1000) / 1000, r2_ = n => Math.round((Number(n) || 0) * 100) / 100;

// GRN No – one per receipt (PO + invoice / challan + gate-in time); step 8 is done the moment material is received
function nextGrnNo_(peek) {
  const pr = PropertiesService.getScriptProperties(), pre = pr.getProperty('GRN_PREFIX') || 'GRN-';
  let n = Number(pr.getProperty('LAST_GRN_NO') || 0);
  const d = readTab_('Receiving', true), m = d.map;
  d.vals.forEach(r => { const v = String(r[m.GRN_NO - 1] || '').trim(); if (v.indexOf(pre) === 0) { const mm = v.slice(pre.length).match(/^(\d+)$/); if (mm) n = Math.max(n, +mm[1]); } });
  if (!peek) pr.setProperty('LAST_GRN_NO', String(n + 1));
  return pre + String(n + 1).padStart(4, '0');
}
function grnAuto_(u) {
  const d = readTab_('Receiving', true), m = d.map, now = new Date(), grp = {}, order = [];
  d.vals.forEach((r, i) => {
    if (r[m.TS - 1] === '' || r[m.S8_ACTUAL - 1] !== '' || r[m.PO_NO - 1] === '') return;
    const ts = r[m.TS - 1] instanceof Date ? r[m.TS - 1].getTime() : String(r[m.TS - 1]);
    const k = ts + '|' + String(r[m.PO_NO - 1]).trim() + '|' + String(r[m.INVOICE_NO - 1]).trim().toUpperCase();
    if (!grp[k]) { grp[k] = []; order.push(k); } grp[k].push(i);
  });
  order.forEach(k => {
    const ix = grp[k], given = ix.map(i => String(d.vals[i][m.GRN_NO - 1] || '').trim()).find(Boolean), no = given || nextGrnNo_(false);
    ix.forEach(i => { const row = DATA_ROW + i;
      if (!String(d.vals[i][m.GRN_NO - 1] || '').trim()) d.sh.getRange(row, m.GRN_NO).setValue(no);
      d.sh.getRange(row, m.S8_ACTUAL, 1, 3).setValues([[now, u ? u.email : 'Auto \u2013 on receipt', 'Done']]); });
  });
  if (order.length) SpreadsheetApp.flush();
  return order.length;
}
// give step S14 to every user who has QC (S9) ticked – run once by Repair
function pagesAddAfter_(had, add) {
  try {
    const { sh, v, ix } = accSheet_();
    for (let r = 1; r < v.length; r++) {
      const L = String(v[r][ix.A] || '').split(/[,;\s]+/).map(s => s.trim().toUpperCase()).filter(Boolean);
      if (L.indexOf(had) >= 0 && L.indexOf(add) < 0) { L.splice(L.indexOf(had) + 1, 0, add); sh.getRange(r + 1, ix.A + 1).setValue(L.join(',')); }
    }
  } catch (e) {}
}
function poRateMap_() {
  const d = readTab_('PO', true), m = d.map, out = {};
  d.vals.forEach(r => { const k = String(r[m.PO_NO - 1]).trim() + '|' + String(r[m.ITEM_CODE - 1]).trim().toUpperCase(); if (!out[k]) out[k] = { rate: Number(r[m.RATE - 1]) || 0, indent: String(r[m.INDENT_NO - 1] || '') }; });
  return out;
}
// one Receiving row → line for the QC / return pages
function recLine_(d, i, no, ref, rates, now) {
  const m = d.map, r = d.vals[i], ds = d.disp[i], g = k => m[k] ? r[m[k] - 1] : '', s = k => m[k] ? ds[m[k] - 1] : '';
  const pl = g('S' + no + '_PLANNED'), rt = rates[String(g('PO_NO')).trim() + '|' + String(g('ITEM_CODE')).trim().toUpperCase()] || { rate: 0 };
  return { row: DATA_ROW + i, recId: s('REC_ID'), grn: s('GRN_NO') || s('REC_ID'), grnAt: s('S8_ACTUAL'), poNo: s('PO_NO'), vendor: s('VENDOR'), inv: s('INVOICE_NO'), invDate: s('INVOICE_DATE'),
    code: s('ITEM_CODE'), desc: s('ITEM_DESC'), uom: s('UOM'), recd: Number(g('RECD_QTY')) || 0, pass: Number(g('PASS_QTY')) || 0, rej: Number(g('REJ_QTY')) || 0,
    reason: s('REJ_REASON'), photo: String(g('REJ_PHOTO') || ''), rate: rt.rate, planned: s('S' + no + '_PLANNED'), delay: s('S' + no + '_DELAY'),
    overdue: pl instanceof Date && pl < now, ref: ref ? ref(g) : [] };
}
function qcQueue_() {
  const d = readTab_('Receiving'), m = d.map, rates = poRateMap_(), ref = refIndex_('Receiving'), now = new Date(), lines = [];
  d.vals.forEach((r, i) => { if (r[m.S9_PLANNED - 1] === '' || r[m.S9_ACTUAL - 1] !== '') return; lines.push(recLine_(d, i, 9, ref, rates, now)); });
  return { lines, reasons: QC_REASONS };
}
// Stock-in to IMS: pending = QC passed, not yet pushed; done = pushed to IMS (newest first)
function stkList_(mode) {
  const d = readTab_('Receiving'), m = d.map, rates = poRateMap_(), ref = refIndex_('Receiving'), now = new Date(), lines = [], live = {};
  itemsCached_().forEach(it => live[String(it[0]).trim().toUpperCase()] = it[4]);
  d.vals.forEach((r, i) => {
    if (r[m.S10_PLANNED - 1] === '' || (mode === 'done') === (r[m.S10_ACTUAL - 1] === '')) return;
    const l = recLine_(d, i, 10, ref, rates, now), a = r[m.S10_ACTUAL - 1];
    l.qty = mode === 'done' ? Number(r[m.STOCKIN_QTY - 1]) || 0 : l.pass; l.at = d.disp[i][m.S10_ACTUAL - 1]; l.t = a instanceof Date ? a.getTime() : 0;
    l.ims = live[String(l.code).trim().toUpperCase()]; l.doer = d.disp[i][m.S10_DOER - 1];
    lines.push(l);
  });
  if (mode === 'done') lines.sort((a, b) => b.t - a.t);
  return { lines };
}
// push passed qty of chosen Receiving rows to IMS stock + stock ledger → step 10 done
function stkPush_(u, p) {
  const rows = (p.rows || []).map(Number).filter(Boolean); if (!rows.length) throw new Error('Select at least one line');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const d = readTab_('Receiving', true), m = d.map, rates = poRateMap_(), now = new Date(), today = new Date(now.getFullYear(), now.getMonth(), now.getDate()), list = [];
    rows.forEach(row => {
      const r = d.vals[row - DATA_ROW]; if (!r) throw new Error('Data changed \u2013 refresh');
      const g = k => r[m[k] - 1], code = String(g('ITEM_CODE')), q = Number(g('PASS_QTY')) || 0;
      if (g('S10_PLANNED') === '' || g('S10_ACTUAL') !== '') throw new Error(code + ' is already pushed \u2013 refresh');
      if (!(q > 0)) throw new Error(code + ': no passed qty');
      const rt = rates[String(g('PO_NO')).trim() + '|' + code.trim().toUpperCase()] || { rate: 0 };
      list.push({ code, desc: String(g('ITEM_DESC') || ''), vendor: String(g('VENDOR') || ''), qty: q, rate: rt.rate, poNo: String(g('PO_NO')), date: today, row });
    });
    const warn = imsStockIn_(list);
    list.forEach(x => { d.sh.getRange(x.row, m.STOCKIN_QTY).setValue(x.qty); d.sh.getRange(x.row, m.S10_ACTUAL, 1, 3).setValues([[now, u.email, 'Done']]); });
    SpreadsheetApp.flush(); recalc_(['Receiving', 'Bill_Payment']);
    return { lines: list.length, warn };
  } finally { lock.releaseLock(); }
}
function qcFolder_() {
  const pr = PropertiesService.getScriptProperties(), id = pr.getProperty('QC_FOLDER');
  if (id) try { return DriveApp.getFolderById(id); } catch (e) {}
  const f = rfqFolder_().createFolder('QC Rejection Photos'); pr.setProperty('QC_FOLDER', f.getId()); return f;
}
function qcUpload_(file, name) {
  if (!file || !file.data) return '';
  const bytes = Utilities.base64Decode(String(file.data));
  if (bytes.length > 8 * 1024 * 1024) throw new Error('File ' + (file.name || '') + ' is too large (max 8 MB)');
  const ext = (String(file.name || '').match(/\.[A-Za-z0-9]{1,5}$/) || [''])[0];
  const f = qcFolder_().createFile(Utilities.newBlob(bytes, String(file.type || 'application/octet-stream'), name.replace(/[\\/:*?"<>|]/g, ' ') + ext));
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { try { f.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) {} }
  return f.getUrl();
}
// passed qty → IMS current stock + a STOCK_LEDGER row (FIFO layer, also feeds "last purchase rate")
function imsStockIn_(list) {
  const ss = getSS_(), warn = []; if (!list.length) return warn;
  const ish = ss.getSheetByName(INV);
  if (ish && ish.getLastRow() > 1) {
    const H = invHeads_(ish), iS = H.indexOf('SKU'), iC = H.indexOf('CURRENT_STOCK');
    if (iS >= 0 && iC >= 0) {
      const v = ish.getRange(2, 1, ish.getLastRow() - 1, H.length).getValues();
      list.forEach(x => {
        const j = v.findIndex(r => String(r[iS]).trim().toUpperCase() === String(x.code).trim().toUpperCase());
        if (j < 0) { warn.push(x.code + ' is not in IMS \u2013 stock not added'); return; }
        const nv = r3_((Number(v[j][iC]) || 0) + x.qty); v[j][iC] = nv; ish.getRange(j + 2, iC + 1).setValue(nv);
      });
    }
  }
  const lsh = ss.getSheetByName(LEDGER);
  if (lsh) {
    const H = invHeads_(lsh), rows = list.map(x => { const o = { SKU: x.code, PRODUCT_NAME: x.desc, VENDOR: x.vendor, DATE_IN: x.date, QTY_IN: x.qty, RATE: x.rate, QTY_REMAINING: x.qty, PO_ID: x.poNo };
      return H.map(h => o[h] === undefined ? '' : o[h]); });
    lsh.getRange(lsh.getLastRow() + 1, 1, rows.length, H.length).setValues(rows);
  }
  try { CacheService.getScriptCache().remove('ITEMS_N'); } catch (e) {}
  return warn;
}
// QC save: item wise passed / rejected qty, reason + optional photo; passed qty goes to IMS automatically (step 10)
function qcSave_(u, p) {
  const list = (p.lines || []).filter(l => l && l.row);
  if (!list.length) throw new Error('Nothing to save');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const d = readTab_('Receiving', true), m = d.map, rates = poRateMap_(), now = new Date(), today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    const work = [];
    list.forEach(l => {
      const row = Number(l.row), r = d.vals[row - DATA_ROW];
      if (!r || r[m.S9_PLANNED - 1] === '') throw new Error('Data changed \u2013 refresh and try again');
      const code = String(r[m.ITEM_CODE - 1]);
      if (r[m.S9_ACTUAL - 1] !== '') throw new Error(code + ': QC is already done \u2013 refresh');
      const recd = Number(r[m.RECD_QTY - 1]) || 0, rej = r3_(l.rej);
      if (rej < 0 || rej > recd + 1e-9) throw new Error(code + ': rejected qty must be between 0 and ' + recd);
      const reason = String(l.reason || '').trim();
      if (rej > 0 && !reason) throw new Error(code + ': select the rejection reason');
      work.push({ row, r, code, recd, rej, pass: r3_(recd - rej), reason: rej > 0 ? reason : '', file: rej > 0 ? l.file : null });
    });
    const stock = [];
    work.forEach(w => {
      const r = w.r, g = k => r[m[k] - 1], url = w.file ? qcUpload_(w.file, String(g('GRN_NO') || g('REC_ID')) + ' - ' + w.code + ' - rejected') : '';
      const st = w.rej <= 0 ? 'Pass' : (w.pass <= 0 ? 'Fail' : 'Partial');
      d.sh.getRange(w.row, m.PASS_QTY).setValue(w.pass); d.sh.getRange(w.row, m.REJ_QTY).setValue(w.rej);
      d.sh.getRange(w.row, m.REJ_REASON).setValue(w.reason); d.sh.getRange(w.row, m.REJ_PHOTO).setValue(url);
      d.sh.getRange(w.row, m.S9_ACTUAL, 1, 3).setValues([[now, u.email, st]]);
      if (w.pass > 0) stock.push(w.code);                          // passed qty waits at Stock-in to IMS (step 10) until pushed
    });
    const warn = [];
    SpreadsheetApp.flush(); recalc_(['Receiving', 'PO', 'Bill_Payment']); SpreadsheetApp.flush();
    return { lines: work.length, passed: stock.length, rejected: work.filter(w => w.rej > 0).length, warn };
  } finally { lock.releaseLock(); }
}

// ---------- Goods Return & Debit Note (step S14) ----------
const DN_LOG = 'DN_Log';
const DN_HDR = ['DN_NO', 'DN_DATE', 'VENDOR', 'INVOICE_NO', 'GRN_NO', 'PO_NO', 'ITEMS', 'QTY', 'SUBTOTAL', 'GST_PCT', 'GST_AMT', 'TOTAL', 'REPLACE', 'RET_DATE', 'VEHICLE', 'REMARKS',
  'PDF_URL', 'PDF_ID', 'CONTACT', 'PHONE', 'EMAIL', 'WA_STATUS', 'WA_AT', 'WA_BY', 'MAIL_STATUS', 'MAIL_AT', 'MAIL_BY', 'MAIL_TO', 'CREATED_AT', 'CREATED_BY'];
function dnLog_() {
  const ss = getSS_(); let sh = ss.getSheetByName(DN_LOG);
  if (!sh) { sh = ss.insertSheet(DN_LOG); sh.getRange(1, 1, 1, DN_HDR.length).setValues([DN_HDR]).setFontWeight('bold').setBackground('#0c1b33').setFontColor('#ffffff'); sh.setFrozenRows(1); }
  return sh;
}
function dnLogGet_(no) {
  const sh = dnLog_(); if (sh.getLastRow() < 2) return null;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, DN_HDR.length).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === String(no)) { const o = { _row: i + 2 }; DN_HDR.forEach((h, j) => o[h] = v[i][j]); return o; }
  return null;
}
function dnLogSet_(o, vals) { const sh = dnLog_(); Object.keys(vals).forEach(k => { const c = DN_HDR.indexOf(k); if (c >= 0) sh.getRange(o._row, c + 1).setValue(vals[k]); o[k] = vals[k]; }); }
function nextDnNo_(peek) {
  const pr = PropertiesService.getScriptProperties(), pre = pr.getProperty('DN_PREFIX') || 'DN-';
  let n = Number(pr.getProperty('LAST_DN_NO') || 0);
  const d = readTab_('Receiving', true), m = d.map;
  d.vals.forEach(r => { const v = String(r[m.DN_NO - 1] || '').trim(); if (v.indexOf(pre) === 0) { const mm = v.slice(pre.length).match(/^(\d+)$/); if (mm) n = Math.max(n, +mm[1]); } });
  if (!peek) pr.setProperty('LAST_DN_NO', String(n + 1));
  return pre + String(n + 1).padStart(4, '0');
}
function retQueue_() {
  const d = readTab_('Receiving'), m = d.map, rates = poRateMap_(), ref = refIndex_('Receiving'), now = new Date(), lines = [];
  d.vals.forEach((r, i) => { if (r[m.S14_PLANNED - 1] === '' || r[m.S14_ACTUAL - 1] !== '' || !(Number(r[m.REJ_QTY - 1]) > 0)) return; lines.push(recLine_(d, i, 14, ref, rates, now)); });
  const ct = vendorContacts_(), contacts = {};
  lines.forEach(l => { const k = String(l.vendor).toLowerCase(); if (ct[k]) contacts[k] = ct[k]; });
  return { lines, contacts, nextDn: nextDnNo_(true), company: companyName_() };
}
function dnBuild_(u, p) {
  const d = readTab_('Receiving'), m = d.map, rates = poRateMap_(), seen = {}, lines = [];
  let vendor = '';
  (p.rows || []).forEach(x => {
    const row = Number(x), i = row - DATA_ROW, r = d.vals[i]; if (!r || seen[row]) return; seen[row] = 1;
    const g = k => r[m[k] - 1], code = String(g('ITEM_CODE'));
    if (g('S14_PLANNED') === '' || !(Number(g('REJ_QTY')) > 0)) throw new Error(code + ' has no rejected qty to return \u2013 refresh');
    if (g('S14_ACTUAL') !== '') throw new Error(code + ': goods return is already done \u2013 refresh');
    const v = String(g('VENDOR') || '').trim(); if (vendor && v.toLowerCase() !== vendor.toLowerCase()) throw new Error('All items of one debit note must be from the same vendor'); vendor = v;
    const qty = Number(g('REJ_QTY')), rate = (rates[String(g('PO_NO')).trim() + '|' + code.trim().toUpperCase()] || { rate: 0 }).rate;
    lines.push({ row, code, desc: d.disp[i][m.ITEM_DESC - 1], uom: d.disp[i][m.UOM - 1], qty, rate, amount: r2_(qty * rate), reason: String(g('REJ_REASON') || ''),
      photo: String(g('REJ_PHOTO') || ''), poNo: String(g('PO_NO')), inv: d.disp[i][m.INVOICE_NO - 1], grn: d.disp[i][m.GRN_NO - 1] || d.disp[i][m.REC_ID - 1], invDate: d.disp[i][m.INVOICE_DATE - 1] });
  });
  if (!lines.length) throw new Error('Select at least one rejected item');
  const gst = Number(String(p.gst == null ? '' : p.gst).replace(/[^\d.]/g, '')) || 0; if (gst > 40) throw new Error('GST % looks wrong');
  const replace = 'No', retDate = toCell_('RET_DATE', p.retDate);
  if (!(retDate instanceof Date)) throw new Error('Enter the return date');
  const sub = r2_(lines.reduce((a, l) => a + l.amount, 0)), gstAmt = r2_(sub * gst / 100), ct = vendorContacts_()[vendor.toLowerCase()] || {};
  const uniq = k => lines.map(l => l[k]).filter((v, i, a) => v && a.indexOf(v) === i).join(', ');
  const email = String(p.email || '').trim(); if (email && !mailOk_(email)) throw new Error('Email is not valid');
  return { vendor, lines, sub, gst, gstAmt, total: r2_(sub + gstAmt), replace, retDate, vehicle: String(p.vehicle || '').trim(), remarks: String(p.remarks || '').trim(),
    inv: uniq('inv'), grn: uniq('grn'), poNo: uniq('poNo'), invDate: uniq('invDate'), phone: phone_(p.phone) || ct.phone || '', email: email || ct.email || '', contact: ct.person || '', address: ct.address || '', gstin: ct.gst || '' };
}
function dnHtml_(dn, dnNo, u) {
  const tz = Session.getScriptTimeZone(), co = companyName_(), pr = PropertiesService.getScriptProperties();
  const coAddr = pr.getProperty('COMPANY_ADDRESS') || '', coGst = pr.getProperty('COMPANY_GSTIN') || '';
  const e = x => String(x == null ? '' : x).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const dt = x => x instanceof Date ? Utilities.formatDate(x, tz, 'dd/MM/yyyy') : e(x);
  const mn = n => Number(n || 0).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const tr = (k, v) => v ? '<tr><td class="k">' + k + '</td><td>' + v + '</td></tr>' : '';
  return '<!DOCTYPE html><html><head><meta charset="utf-8"><style>body{font-family:Arial,sans-serif;color:#1d2433;font-size:10.5px;margin:26px}table{font-size:inherit;border-collapse:collapse}' +
    'h1{font-size:19px;margin:0;color:#0c1b33}.top{width:100%;border-bottom:3px solid #c0392b;margin-bottom:12px}.top td{padding:0 0 9px 0;vertical-align:bottom}.t{font-size:15px;font-weight:bold;letter-spacing:1.5px;color:#c0392b}' +
    '.box{width:100%;margin-bottom:12px}.box>tbody>tr>td{width:50%;vertical-align:top;border:1px solid #dde2ea;padding:9px 11px}.lb{font-size:9px;color:#6b7385;text-transform:uppercase;letter-spacing:.5px;margin-bottom:4px}' +
    '.kv td{padding:2px 10px 2px 0}.kv td.k{color:#6b7385;white-space:nowrap}table.i{width:100%}table.i th{background:#0c1b33;color:#fff;text-align:left;padding:6px;font-size:9.5px}table.i td{border-bottom:1px solid #dde2ea;padding:6px;vertical-align:top}.n,table.i th.n{text-align:right}' +
    '.tot{width:46%;margin-left:54%;margin-top:6px}.tot td{padding:4px 6px}.tot tr.g td{border-top:2px solid #0c1b33;font-weight:bold;font-size:12px;color:#0c1b33}' +
    '.tc{margin-top:14px;background:#f4f6fa;border-radius:5px;padding:9px 11px;line-height:1.55}.sg{width:100%;margin-top:34px}.sg td{vertical-align:bottom}.mut{color:#6b7385}</style></head><body>' +
    '<table class="top"><tr><td><h1>' + e(co) + '</h1><div class="mut" style="margin-top:3px">' + (coAddr ? e(coAddr) + '<br>' : '') + (coGst ? 'GSTIN: ' + e(coGst) : 'Purchase Department') + '</div></td>' +
    '<td style="text-align:right"><div class="t">DEBIT NOTE</div><div style="margin-top:4px;font-size:12px"><strong>' + e(dnNo) + '</strong></div></td></tr></table>' +
    '<table class="box"><tr><td><div class="lb">To (Vendor)</div><strong style="font-size:12px">' + e(dn.vendor) + '</strong><table class="kv" style="margin-top:4px">' +
    tr('Address', e(dn.address)) + tr('GSTIN', e(dn.gstin)) + tr('Contact', e(dn.contact)) + tr('Phone', dn.phone ? '+' + e(dn.phone) : '') + tr('Email', e(dn.email)) + '</table></td>' +
    '<td><div class="lb">Debit Note Details</div><table class="kv">' + tr('Debit Note No', '<strong>' + e(dnNo) + '</strong>') + tr('Date', dt(new Date())) + tr('Against Invoice / Challan', e(dn.inv) + (dn.invDate ? ' dt. ' + e(dn.invDate) : '')) +
    tr('GRN No', e(dn.grn)) + tr('PO No', e(dn.poNo)) + tr('Goods Returned On', dt(dn.retDate)) + tr('Transport / Vehicle / LR', e(dn.vehicle)) + '</table></td></tr></table>' +
    '<div style="margin-bottom:8px">We have debited your account for the following material rejected at our quality check and returned to you:</div>' +
    '<table class="i"><tr><th style="width:22px">#</th><th>Item Description</th><th>Item Code</th><th>Reason for Rejection</th><th class="n">Qty</th><th>UOM</th><th class="n">Rate (&#8377;)</th><th class="n">Amount (&#8377;)</th></tr>' +
    dn.lines.map((l, i) => '<tr><td>' + (i + 1) + '</td><td>' + e(l.desc) + '</td><td>' + e(l.code) + '</td><td>' + e(l.reason) + '</td><td class="n"><strong>' + e(l.qty) + '</strong></td><td>' + e(l.uom) + '</td><td class="n">' + mn(l.rate) + '</td><td class="n">' + mn(l.amount) + '</td></tr>').join('') +
    '</table><table class="tot"><tr><td>Sub Total</td><td class="n">' + mn(dn.sub) + '</td></tr>' + (dn.gst ? '<tr><td>GST @ ' + e(dn.gst) + '%</td><td class="n">' + mn(dn.gstAmt) + '</td></tr>' : '') +
    '<tr class="g"><td>Total Debit (&#8377;)</td><td class="n">' + mn(dn.total) + '</td></tr></table>' +
    '<div class="tc"><strong>Note</strong><br>1. Please issue a credit note / adjust this amount against your bill.' + (dn.remarks ? '<br>2. ' + e(dn.remarks) : '') + '</div>' +
    '<table class="sg"><tr><td class="mut">Prepared by: ' + e(u ? u.email : '') + '</td><td style="text-align:right">For <strong>' + e(co) + '</strong><br><br><br>Authorised Signatory</td></tr></table></body></html>';
}
function dnPreview_(u, p) { return dnHtml_(dnBuild_(u, p), nextDnNo_(true) + ' (draft)', u); }
// a PO line that is open again (rejected qty to be replaced) restarts its dispatch follow-up
function fupReopenPo_(poNos, why) {
  const d = readTab_('PO', true), m = d.map, tz = Session.getScriptTimeZone(), stamp = Utilities.formatDate(new Date(), tz, 'dd/MM HH:mm');
  d.vals.forEach((r, i) => {
    if (poNos.indexOf(String(r[m.PO_NO - 1])) < 0 || r[m.S7_ACTUAL - 1] === '' || !(Number(r[m.PENDING - 1]) > 0)) return;
    const row = DATA_ROW + i, hist = String(r[m.FOLLOW_RMK - 1] || '').trim(), line = stamp + ' \u00b7 System: follow-up reopened \u2013 ' + why;
    d.sh.getRange(row, m.S7_ACTUAL, 1, 3).setValues([['', '', '']]);
    d.sh.getRange(row, m.FOLLOW_RMK).setValue(hist ? hist + '\n' + line : line);
  });
}
function retSave_(u, p) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const dn = dnBuild_(u, p), dnNo = nextDnNo_(false), now = new Date();
    const f = poSaveFile_(dnHtml_(dn, dnNo, u), dnNo, dn.vendor), url = f.getUrl();
    const d = readTab_('Receiving', true), m = d.map, k = 1 + dn.gst / 100;
    dn.lines.forEach(l => {
      d.sh.getRange(l.row, m.RET_DATE).setValue(dn.retDate); d.sh.getRange(l.row, m.RET_VEHICLE).setValue(dn.vehicle);
      d.sh.getRange(l.row, m.DN_NO).setValue(dnNo); d.sh.getRange(l.row, m.DN_AMT).setValue(r2_(l.amount * k)); d.sh.getRange(l.row, m.DN_PDF).setValue(url);
      d.sh.getRange(l.row, m.DN_SENT).setValue('Not sent'); d.sh.getRange(l.row, m.S14_ACTUAL, 1, 3).setValues([[now, u.email, 'Done']]);
    });
    const row = {}; DN_HDR.forEach(h => row[h] = '');
    Object.assign(row, { DN_NO: dnNo, DN_DATE: now, VENDOR: dn.vendor, INVOICE_NO: dn.inv, GRN_NO: dn.grn, PO_NO: dn.poNo, ITEMS: dn.lines.map(l => l.code + ' x ' + l.qty).join(', '),
      QTY: r3_(dn.lines.reduce((a, l) => a + l.qty, 0)), SUBTOTAL: dn.sub, GST_PCT: dn.gst, GST_AMT: dn.gstAmt, TOTAL: dn.total, REPLACE: dn.replace, RET_DATE: dn.retDate, VEHICLE: dn.vehicle,
      REMARKS: dn.remarks, PDF_URL: url, PDF_ID: f.getId(), CONTACT: dn.contact, PHONE: dn.phone, EMAIL: dn.email, WA_STATUS: 'Not sent', MAIL_STATUS: 'Not sent', CREATED_AT: now, CREATED_BY: u.email });
    dnLog_().appendRow(DN_HDR.map(h => row[h]));
    // no replacement → the rejected qty will not come again: close it on the PO line (shortfall); replacement → PO line stays open
    const po = readTab_('PO', true), pm = po.map, pos = [];
    dn.lines.forEach(l => { if (pos.indexOf(l.poNo) < 0) pos.push(l.poNo);
      if (dn.replace !== 'No') return;
      const i = po.vals.findIndex(r => String(r[pm.PO_NO - 1]) === l.poNo && String(r[pm.ITEM_CODE - 1]).trim().toUpperCase() === String(l.code).trim().toUpperCase()); if (i < 0) return;
      const r = po.vals[i], sq = r3_((Number(r[pm.SHORT_QTY - 1]) || 0) + l.qty), old = String(r[pm.SHORT_RMK - 1] || '').trim(), txt = 'Rejected ' + l.qty + ' \u2013 ' + dnNo + ', no replacement';
      r[pm.SHORT_QTY - 1] = sq; po.sh.getRange(DATA_ROW + i, pm.SHORT_QTY).setValue(sq); po.sh.getRange(DATA_ROW + i, pm.SHORT_RMK).setValue(old ? old + ' | ' + txt : txt);
    });
    vendorRemember_(dn.vendor, dn.phone, dn.email);
    SpreadsheetApp.flush(); recalc_(['Receiving', 'PO', 'Bill_Payment']); SpreadsheetApp.flush();
    if (dn.replace === 'Yes') { fupReopenPo_(pos, 'rejected qty to be replaced (' + dnNo + ')'); SpreadsheetApp.flush(); }
    else fupAutoClose_();
    return dnInfo_(dnNo);
  } finally { lock.releaseLock(); }
}
function dnInfo_(no) {
  const L = dnLogGet_(no); if (!L) throw new Error('Debit note ' + no + ' not found');
  const tz = Session.getScriptTimeZone(), f = x => x instanceof Date ? Utilities.formatDate(x, tz, 'dd/MM/yyyy HH:mm') : String(x || '');
  const d = readTab_('Receiving'), m = d.map, lines = [];
  d.vals.forEach((r, i) => { if (String(r[m.DN_NO - 1]) !== String(no)) return;
    lines.push({ code: d.disp[i][m.ITEM_CODE - 1], desc: d.disp[i][m.ITEM_DESC - 1], qty: r[m.REJ_QTY - 1], uom: d.disp[i][m.UOM - 1], reason: d.disp[i][m.REJ_REASON - 1], amount: r[m.DN_AMT - 1] }); });
  return { dnNo: String(no), vendor: L.VENDOR, date: f(L.DN_DATE).slice(0, 10), total: Number(L.TOTAL) || 0, url: L.PDF_URL, phone: L.PHONE || '', email: L.EMAIL || '', contact: L.CONTACT || '',
    inv: L.INVOICE_NO, grn: L.GRN_NO, poNo: L.PO_NO, replace: L.REPLACE, company: companyName_(), lines,
    wa: String(L.WA_STATUS) + (L.WA_AT ? ' \u00b7 ' + f(L.WA_AT) : ''), waSent: L.WA_STATUS === 'Sent',
    mail: String(L.MAIL_STATUS) + (L.MAIL_AT ? ' \u00b7 ' + f(L.MAIL_AT) + (L.MAIL_TO ? ' \u00b7 ' + L.MAIL_TO : '') : ''), mailSent: L.MAIL_STATUS === 'Sent' };
}
function dnMark_(u, p) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const L = dnLogGet_(p.dnNo); if (!L) throw new Error('Debit note not found');
    const now = new Date();
    if (p.ch === 'wa') {
      const ph = phone_(p.phone || L.PHONE); if (!ph) throw new Error('Enter a valid WhatsApp number');
      dnLogSet_(L, { WA_STATUS: 'Sent', WA_AT: now, WA_BY: u.email, PHONE: ph }); vendorRemember_(L.VENDOR, ph, '');
    } else if (p.ch === 'mail') {
      const to = String(p.to || '').split(/[,;\s]+/).filter(Boolean);
      if (!to.length || !to.every(mailOk_)) throw new Error('Enter a valid email address');
      const co = companyName_(), file = DriveApp.getFileById(String(L.PDF_ID));
      const subj = String(p.subject || ('Debit Note ' + L.DN_NO + ' \u2013 ' + co)).slice(0, 200);
      const body = String(p.body || '').trim() || ('Dear ' + (L.CONTACT || 'Sir / Madam') + ',\n\nPlease find attached our Debit Note ' + L.DN_NO + ' for the material rejected at our quality check.\n\nRegards,\nPurchase Team\n' + co);
      MailApp.sendEmail({ to: to.join(','), cc: String(p.cc || '').split(/[,;\s]+/).filter(mailOk_).join(','), subject: subj, body,
        htmlBody: body.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/\n/g, '<br>'), name: co + ' \u2013 Purchase', attachments: [file.getAs('application/pdf')] });
      dnLogSet_(L, { MAIL_STATUS: 'Sent', MAIL_AT: now, MAIL_BY: u.email, MAIL_TO: to.join(', '), EMAIL: to[0] }); vendorRemember_(L.VENDOR, '', to[0]);
    } else throw new Error('Unknown channel');
    const via = L.WA_STATUS === 'Sent' && L.MAIL_STATUS === 'Sent' ? 'Both' : L.WA_STATUS === 'Sent' ? 'WhatsApp' : 'Email';
    const d = readTab_('Receiving', true), m = d.map;
    d.vals.forEach((r, i) => { if (String(r[m.DN_NO - 1]) === String(p.dnNo)) d.sh.getRange(DATA_ROW + i, m.DN_SENT).setValue(via); });
    SpreadsheetApp.flush();
    return dnInfo_(p.dnNo);
  } finally { lock.releaseLock(); }
}
