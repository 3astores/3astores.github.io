/**
 * 3A Marketing Department – Google Apps Script backend (v4: projects, admin, social media workflow)
 * All data is saved in Google Drive: folder + spreadsheet "3A Marketing Department".
 *
 * ADMIN LOGIN (one time): Project Settings (gear) > Script properties > add
 *     ADMIN_USERNAME = your admin username
 *     ADMIN_PASSWORD = your admin password
 *   Sign in on the dashboard with them. The password is then stored hashed and ADMIN_PASSWORD is removed.
 *   To reset the admin password later, add ADMIN_PASSWORD again.
 *
 * Roles: admin (all projects, creates projects & users) · manager · boss (view) · sales · designer
 * Social posts: Brief → In Design → Waiting Approval → Changes Requested / Approved → Scheduled → Published
 * Facebook/Instagram auto-publishing uses each project's Page access token (entered by the Admin on the dashboard).
 */

const PROJECT_NAME = '3A Marketing Department';
const SESSION_DAYS = 7;
const GRAPH = 'https://graph.facebook.com/v21.0/';

const SCHEMAS = {
  'Projects':     ['ID','Name','Description','Facebook Page ID','Instagram Account ID','Active','Created'],
  'Users':        ['Username','Name','Email','Role','Projects','Salt','Hash','Active','Created','Last Login','Tabs'],
  'Sales Visits': ['ID','Project','Date','Time','Sales Rep','Visit Type','Customer','Location','Purpose','Status','Outcome','Order Value (MVR)','Next Follow-up','Notes','Updated At','Created By','Contact','Area / Road','Island','Lat','Lng','Place ID','Ordered','Order Details','Category','Import Batch'],
  'Social Posts': ['ID','Project','Post Date','Platform','Title','Content Type','Concept','Caption','Hashtags','Designer','Status','Design File ID','Design Type','Feedback','Scheduled Time','Published At','FB Post ID','IG Post ID','Publish Error','Reach','Engagements','Updated At','Created By','Import Batch'],
  'Promotions':   ['ID','Project','Promotion','Channel','Platform / Outlet','Start','End','Budget (MVR)','Reach','Impressions','Clicks','Engagements','Leads','Redemptions / Orders','Revenue (MVR)','Status','Updated At','Created By'],
  'Sales':        ['Project','Date','Outlet','Category','Product','Units','Unit Price (MVR)','Revenue (MVR)','Sales Rep','Promotion'],
  'Targets':      ['Project','Month','Target (MVR)'],
  'Activity Log': ['Time','Project','Who','Action','Sheet','Details'],
  'Notifications':['ID','Time','To','Project','Text','Ref','Read'],
  'Messages':     ['ID','Time','From','FromName','To','ToName','Project','Text','Read'],
  'Uploads':      ['ID','Project','File Name','Uploaded At','Uploaded By','Rows','Type']
};
const ROLES = ['admin','manager','boss','sales','designer'];
const EDITABLE = ['Sales Visits','Social Posts','Promotions'];
const POST_STATUSES = ['Brief','In Design','Waiting Approval','Changes Requested','Approved','Scheduled','Published','Publish Failed'];
const VIEW = {
  admin:    ['Sales Visits','Social Posts','Promotions','Targets','Activity Log'],
  manager:  ['Sales Visits','Social Posts','Promotions','Targets','Activity Log'],
  boss:     ['Sales Visits','Social Posts','Promotions','Targets','Activity Log'],
  sales:    ['Sales Visits'],
  designer: ['Social Posts']
};
const WRITE = {
  admin:    EDITABLE, manager: EDITABLE, boss: [],
  sales:    ['Sales Visits'], designer: ['Social Posts']
};
// ---- per-user tab access (Admin picks these when adding a user) ----
const ALL_TABS = ['overview','visits','design','sales','promos','messages'];
const DEFAULT_TABS = {
  manager: ['overview','visits','design','sales','promos','messages'],
  boss:    ['overview','visits','design','sales','promos','messages'],
  sales:   ['visits','messages'],
  designer:['design','messages']
};
const TAB_SHEETS = {
  overview: ['Sales Visits','Social Posts','Promotions','Targets','Activity Log'],
  visits:   ['Sales Visits'], design: ['Social Posts'], sales: ['Targets'], promos: ['Promotions'], messages: []
};
const SHEET_TAB = { 'Sales Visits':'visits', 'Social Posts':'design', 'Promotions':'promos' };
function tabsFor_(u) {
  if (u.Role === 'admin') return ALL_TABS.concat(['admin']);
  const t = String(u.Tabs || '').split(',').map(s => s.trim()).filter(x => ALL_TABS.indexOf(x) >= 0);
  return t.length ? t : (DEFAULT_TABS[u.Role] || ['messages']);
}
function hasTab_(u, tab) { return tabsFor_(u).indexOf(tab) >= 0; }
const DESIGNER_FIELDS = ['Title','Content Type','Platform','Post Date','Status','Reach','Engagements'];

/* ============================ setup ============================ */
function setup() {
  const props = PropertiesService.getScriptProperties();
  const folders = DriveApp.getFoldersByName(PROJECT_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(PROJECT_NAME);
  let ss = null; const id = props.getProperty('SHEET_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) { ss = SpreadsheetApp.create(PROJECT_NAME); DriveApp.getFileById(ss.getId()).moveTo(folder); }
  props.setProperty('SHEET_ID', ss.getId());
  props.setProperty('FOLDER_ID', folder.getId());
  props.setProperty('REPORT_FOLDER_ID', subFolder_(folder, 'Sales Reports').getId());
  props.setProperty('DESIGN_FOLDER_ID', subFolder_(folder, 'Social Media Designs').getId());
  Object.keys(SCHEMAS).forEach(n => ensureSheet_(ss, n));
  const def = ss.getSheetByName('Sheet1'); if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  ['SETUP_CODE','SETUP_FORCE','TEAM_KEY'].forEach(k => props.deleteProperty(k));

  // first project + migration of older rows
  let projects = readSheet_('Projects');
  if (!projects.length) { appendObj_(sheet_('Projects'), { ID: 'P' + shortId_(), Name: '3A Store', Description: '', Active: 'Yes', Created: new Date() }); projects = readSheet_('Projects'); }
  const first = projects[0].ID;
  ['Sales Visits','Social Posts','Promotions','Sales','Targets','Activity Log'].forEach(n => fillBlank_(sheet_(n), 'Project', first));
  const admin = String(props.getProperty('ADMIN_USERNAME') || '').toLowerCase();
  const us = sheet_('Users'); const h = header_(us);
  for (let r = 2; r <= us.getLastRow(); r++) {
    const row = rowObj_(us, r);
    if (row.Role === 'admin' && String(row.Username).toLowerCase() !== admin) setCells_(us, r, h, { Role: 'manager', Projects: row.Projects || first });
    else if (row.Role !== 'admin' && !row.Projects) setCells_(us, r, h, { Projects: first });
  }
  // publishing trigger
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'publishDue'))
    ScriptApp.newTrigger('publishDue').timeBased().everyMinutes(15).create();
  Logger.log(props.getProperty('ADMIN_USERNAME') ? 'Admin username is set.' :
    'NEXT STEP: Project Settings > Script properties > add ADMIN_USERNAME and ADMIN_PASSWORD, then sign in on the dashboard.');
  Logger.log('Sheet: ' + ss.getUrl());
}
function subFolder_(parent, name) { const it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
function ensureSheet_(ss, name) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.appendRow(SCHEMAS[name]);
  else { const have = header_(sh); SCHEMAS[name].filter(c => have.indexOf(c) < 0).forEach(c => sh.getRange(1, sh.getLastColumn() + 1).setValue(c)); }
  sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#1f4e79').setFontColor('#ffffff');
  sh.setFrozenRows(1);
}
function fillBlank_(sh, col, val) {
  if (!sh || sh.getLastRow() < 2) return;
  const c = header_(sh).indexOf(col) + 1; if (!c) return;
  const rng = sh.getRange(2, c, sh.getLastRow() - 1, 1); const v = rng.getValues();
  if (v.some(x => x[0] === '')) rng.setValues(v.map(x => [x[0] === '' ? val : x[0]]));
}

/* ============================ sheet helpers ============================ */
let __SS = null; const __SH = {};   // opened once per request (re-opening the spreadsheet for every read was the main slowdown)
function ss_() { if (__SS) return __SS; const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID'); if (!id) throw new Error('Run setup() first.'); return (__SS = SpreadsheetApp.openById(id)); }
function sheet_(n) { if (!__SH[n]) __SH[n] = ss_().getSheetByName(n); return __SH[n]; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function shortId_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 8); }
function fmt_(v, col) {
  if (v instanceof Date) {
    if (v.getFullYear() < 1901) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'HH:mm');
    if (col && /Time|At$|Login$/.test(col)) return v.toISOString();   // full timestamp – the browser shows it in local time
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return v;
}
function header_(sh) { return sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : []; }
function readSheet_(n) {
  const sh = sheet_(n); if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues(); const h = v.shift();
  return v.filter(r => r.join('') !== '').map(r => { const o = {}; h.forEach((k, i) => o[k] = fmt_(r[i], k)); return o; });
}
function rowObj_(sh, r) { const h = header_(sh); const v = sh.getRange(r, 1, 1, h.length).getValues()[0]; const o = {}; h.forEach((k, i) => o[k] = v[i]); return o; }
function appendObj_(sh, o) { sh.appendRow(header_(sh).map(k => o[k] !== undefined ? o[k] : '')); }
function setCells_(sh, r, h, o) { Object.keys(o).forEach(k => { const c = h.indexOf(k); if (c >= 0) sh.getRange(r, c + 1).setValue(o[k]); }); }
function findRowBy_(sh, col, val) {
  if (sh.getLastRow() < 2) return -1; const c = header_(sh).indexOf(col) + 1;
  const v = sh.getRange(2, c, sh.getLastRow() - 1, 1).getValues().map(x => String(x[0]).toLowerCase());
  const i = v.indexOf(String(val).toLowerCase()); return i < 0 ? -1 : i + 2;
}
function log_(project, who, action, sheetName, details) { appendObj_(sheet_('Activity Log'), { Time: new Date(), Project: project, Who: who, Action: action, Sheet: sheetName, Details: details }); }

/* ============================ users, sessions, access ============================ */
function hash_(salt, pw) { let h = salt + '|' + pw; for (let i = 0; i < 300; i++) h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt)); return h; }
function findUser_(username) { const sh = sheet_('Users'); const r = findRowBy_(sh, 'Username', String(username || '').trim()); if (r < 0) return null; const o = rowObj_(sh, r); o._row = r; return o; }
function userProjects_(u) { return u.Role === 'admin' ? readSheet_('Projects').map(p => p.ID) : String(u.Projects || '').split(',').map(s => s.trim()).filter(String); }
function canAccess_(u, project) { return !!project && userProjects_(u).indexOf(project) >= 0 && readSheet_('Projects').some(p => p.ID === project && String(p.Active).toLowerCase() !== 'no'); }
function publicUser_(u) { return { username: u.Username, name: u.Name, role: u.Role, tabs: tabsFor_(u) }; }
function newSession_(u) {
  const token = shortId_() + Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const props = PropertiesService.getScriptProperties();
  props.setProperty('sess_' + token, JSON.stringify({ u: String(u.Username).toLowerCase(), exp: Date.now() + SESSION_DAYS * 864e5 }));
  const all = props.getProperties();
  Object.keys(all).filter(k => k.indexOf('sess_') === 0).forEach(k => { try { if (JSON.parse(all[k]).exp < Date.now()) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); } });
  setCells_(sheet_('Users'), u._row, header_(sheet_('Users')), { 'Last Login': new Date() });
  return token;
}
function auth_(token) {
  if (!token) throw new Error('AUTH: Please sign in');
  const s = PropertiesService.getScriptProperties().getProperty('sess_' + token);
  if (!s) throw new Error('AUTH: Session expired – please sign in again');
  const sess = JSON.parse(s);
  if (sess.exp < Date.now()) { PropertiesService.getScriptProperties().deleteProperty('sess_' + token); throw new Error('AUTH: Session expired – please sign in again'); }
  const u = findUser_(sess.u);
  if (!u || String(u.Active).toLowerCase() === 'no') throw new Error('AUTH: Account disabled');
  return u;
}
function signOutUser_(username) {
  const props = PropertiesService.getScriptProperties(); const all = props.getProperties();
  Object.keys(all).filter(k => k.indexOf('sess_') === 0).forEach(k => { try { if (JSON.parse(all[k]).u === String(username).toLowerCase()) props.deleteProperty(k); } catch (e) {} });
}
function validPassword_(p) { if (!p || String(p).length < 6) throw new Error('Password must be at least 6 characters'); }

function login_(b) {
  const props = PropertiesService.getScriptProperties();
  const uname = String(b.username || '').trim().toLowerCase(); const pw = String(b.password || '');
  const cache = CacheService.getScriptCache(); const key = 'fail_' + uname;
  const fails = Number(cache.get(key) || 0);
  if (fails >= 5) throw new Error('Too many attempts – try again in 15 minutes');
  // Admin bootstrap / reset from Script Properties
  const adminU = String(props.getProperty('ADMIN_USERNAME') || '').trim().toLowerCase(); const adminP = props.getProperty('ADMIN_PASSWORD');
  if (adminU && adminP && uname === adminU && pw === adminP) {
    const sh = sheet_('Users'); const salt = Utilities.getUuid();
    let u = findUser_(uname);
    if (!u) appendObj_(sh, { Username: uname, Name: 'Admin', Email: '', Role: 'admin', Projects: '*', Salt: salt, Hash: hash_(salt, pw), Active: 'Yes', Created: new Date() });
    else setCells_(sh, u._row, header_(sh), { Role: 'admin', Salt: salt, Hash: hash_(salt, pw), Active: 'Yes' });
    props.deleteProperty('ADMIN_PASSWORD');
    u = findUser_(uname); cache.remove(key);
    return { ok: true, token: newSession_(u), user: publicUser_(u) };
  }
  const u = findUser_(uname);
  if (!u || String(u.Active).toLowerCase() === 'no' || !u.Hash || hash_(u.Salt, pw) !== u.Hash) { cache.put(key, String(fails + 1), 900); throw new Error('Wrong username or password'); }
  cache.remove(key);
  return { ok: true, token: newSession_(u), user: publicUser_(u) };
}

/* ============================ notifications ============================ */
function notify_(usernames, project, text, ref) {
  const sh = sheet_('Notifications');
  [...new Set(usernames.map(x => String(x).toLowerCase()))].forEach(to => appendObj_(sh, { ID: shortId_(), Time: new Date(), To: to, Project: project, Text: text, Ref: ref || '', Read: '' }));
}
function usersFor_(project, roles) {
  return readSheet_('Users').filter(x => String(x.Active).toLowerCase() !== 'no' && roles.indexOf(x.Role) >= 0 &&
    (x.Role === 'admin' || String(x.Projects).split(',').map(s => s.trim()).indexOf(project) >= 0)).map(x => x.Username);
}
function userByName_(name, project) { const x = readSheet_('Users').find(x => x.Name === name && (x.Role === 'admin' || String(x.Projects).split(',').map(s => s.trim()).indexOf(project) >= 0)); return x ? [x.Username] : []; }

/* ---------- member-to-member messaging ---------- */
function sheetC_(name) { const ss = ss_(); let sh = ss.getSheetByName(name); if (!sh) { sh = ss.insertSheet(name); sh.appendRow(SCHEMAS[name]); } else if (sh.getLastRow() === 0) { sh.appendRow(SCHEMAS[name]); } return sh; }
function projectMembers_(P) { return readSheet_('Users').filter(x => String(x.Active).toLowerCase() !== 'no' && (x.Role === 'admin' || String(x.Projects).split(',').map(s => s.trim()).indexOf(P) >= 0)); }
function sendMessage_(u, P, b) {
  const to = String(b.to || '').trim().toLowerCase();
  const text = String(b.text || '').trim();
  if (!to) throw new Error('Choose who to send the message to');
  if (!text) throw new Error('Type a message first');
  if (text.length > 2000) throw new Error('Message is too long (max 2000 characters)');
  if (to === String(u.Username).toLowerCase()) throw new Error('You cannot message yourself');
  const rec = projectMembers_(P).find(x => String(x.Username).toLowerCase() === to);
  if (!rec) throw new Error('That person is not a member of this project');
  const sh = sheetC_('Messages');
  const id = shortId_();
  appendObj_(sh, { ID: id, Time: new Date(), From: String(u.Username).toLowerCase(), FromName: u.Name, To: to, ToName: rec.Name, Project: P, Text: text, Read: '' });
  const preview = text.length > 90 ? text.slice(0, 90) + '…' : text;
  notify_([to], P, '💬 ' + u.Name + ': ' + preview, 'msg:' + String(u.Username).toLowerCase());
  log_(P, u.Name, 'Sent message', 'Messages', 'to ' + rec.Name);
  return { ok: true, id };
}
function messages_(u, P) {
  const me = String(u.Username).toLowerCase();
  const items = readSheet_('Messages')
    .filter(m => m.Project === P && (String(m.From).toLowerCase() === me || String(m.To).toLowerCase() === me))
    .map(m => ({ id: m.ID, time: m.Time, from: String(m.From).toLowerCase(), fromName: m.FromName, to: String(m.To).toLowerCase(), toName: m.ToName, text: m.Text, read: !!m.Read }));
  const members = projectMembers_(P).filter(x => String(x.Username).toLowerCase() !== me).map(x => ({ username: String(x.Username).toLowerCase(), name: x.Name, role: x.Role }));
  return { ok: true, me, meName: u.Name, items, members };
}
function readMessages_(u, P, b) {
  const me = String(u.Username).toLowerCase(), other = String(b.withUser || '').trim().toLowerCase();
  if (!other) return { ok: true };
  const sh = sheet_('Messages');
  if (sh && sh.getLastRow() >= 2) {
    const h = header_(sh), v = sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues();
    const iF = h.indexOf('From'), iT = h.indexOf('To'), iP = h.indexOf('Project'), iR = h.indexOf('Read');
    v.forEach((row, i) => { if (String(row[iT]).toLowerCase() === me && String(row[iF]).toLowerCase() === other && row[iP] === P && !row[iR]) sh.getRange(i + 2, iR + 1).setValue('Yes'); });
  }
  markNotifRef_(me, 'msg:' + other);
  return { ok: true };
}
function markNotifRef_(me, ref) {
  const sh = sheet_('Notifications');
  if (!sh || sh.getLastRow() < 2) return;
  const h = header_(sh), v = sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues();
  const iTo = h.indexOf('To'), iRef = h.indexOf('Ref'), iR = h.indexOf('Read');
  v.forEach((row, i) => { if (String(row[iTo]).toLowerCase() === me && String(row[iRef]) === ref && !row[iR]) sh.getRange(i + 2, iR + 1).setValue('Yes'); });
}

/* ============================ HTTP ============================ */
function doGet(e) { return json_({ ok: true, app: PROJECT_NAME }); }
function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const b = JSON.parse(e.postData.contents || '{}');
    if (b.action === 'status') return json_({ ok: true, adminConfigured: !!PropertiesService.getScriptProperties().getProperty('ADMIN_USERNAME') });
    if (b.action === 'login') return json_(login_(b));
    const u = auth_(b.token);
    switch (b.action) {
      case 'logout': PropertiesService.getScriptProperties().deleteProperty('sess_' + b.token); return json_({ ok: true });
      case 'changePassword': return json_(changePassword_(u, b));
      case 'notifications': return json_(notifications_(u));
      case 'markRead': return json_(markRead_(u, b));
      case 'projects': return json_({ ok: true, projects: projectsFor_(u) });
      case 'admin': requireAdmin_(u); return json_(adminData_());
      case 'saveProject': requireAdmin_(u); return json_(saveProject_(u, b));
      case 'saveUser': requireAdmin_(u); return json_(saveUser_(u, b));
      case 'metaApp':  requireAdmin_(u); return json_(metaApp_(u, b));
      case 'metaPages': requireAdmin_(u); return json_(metaPages_(u, b));
      case 'metaConnect': requireAdmin_(u); return json_(metaConnect_(u, b));
      case 'metaDisconnect': requireAdmin_(u); return json_(metaDisconnect_(u, b));
    }
    // everything below works inside one project
    const P = b.project;
    if (!canAccess_(u, P)) throw new Error('You do not have access to this project');
    switch (b.action) {
      case 'all':          return json_({ ok: true, data: readAll_(u, P) });
      case 'placeSearch':  return json_(placeSearch_(b));
      case 'importVisits': return json_(importVisits_(u, P, b.rows || [], b.fileName));
      case 'uploads':      return json_(uploads_(u, P, b.type));
      case 'deletePostUpload': return json_(deletePostUpload_(u, P, b.batch));
      case 'adoptPosts':   return json_(adoptPosts_(u));
      case 'uploadRows':   return json_(uploadRows_(u, P, b.batch));
      case 'deleteUpload': return json_(deleteUpload_(u, P, b.batch));
      case 'cleanVisits':  return json_(cleanVisits_(u));
      case 'sendMessage':  return json_(sendMessage_(u, P, b));
      case 'messages':     return json_(messages_(u, P));
      case 'readMessages': return json_(readMessages_(u, P, b));
      case 'add':          return json_(addRow_(u, P, b.sheet, b.row || {}));
      case 'update':       return json_(updateRow_(u, P, b.sheet, b.id, b.row || {}));
      case 'delete':       return json_(deleteRow_(u, P, b.sheet, b.id));
      case 'uploadDesign': return json_(uploadDesign_(u, P, b));
      case 'importBriefs': return json_(importBriefs_(u, P, b));
      case 'schedule':     return json_(schedule_(u, P, b));
      case 'publish':      requireLead_(u); return json_(publishPost_(P, b.id, u.Name));
      case 'uploadSales':  requireLead_(u); return json_(uploadSales_(u, P, b));
      case 'uploadSalesData': requireLead_(u); return json_(saveSalesData_(u, P, b));
      case 'salesData':    return salesData_(u, P, b.upload);
      case 'salesUploads': return json_({ ok: true, uploads: salesUploads_(u, P).map(x => ({ id: x.id, name: x.name, at: x.at, by: x.by, customers: x.customers, total: x.total })) });
      case 'deleteSalesUpload': requireLead_(u); return json_(deleteSalesUpload_(u, P, b.upload));
      case 'saveTargets':  requireLead_(u); return json_(saveTargets_(u, P, b));
      default:             return json_({ ok: false, error: 'Unknown action' });
    }
  } catch (err) { return json_({ ok: false, error: String(err.message || err) }); }
  finally { lock.releaseLock(); }
}
function requireAdmin_(u) { if (u.Role !== 'admin') throw new Error('Only the Admin can do this'); }
function requireLead_(u) { if (u.Role !== 'admin' && u.Role !== 'manager') throw new Error('Only the Admin or a Manager can do this'); }

function projectsFor_(u) {
  const mine = userProjects_(u);
  return readSheet_('Projects').filter(p => mine.indexOf(p.ID) >= 0 && String(p.Active).toLowerCase() !== 'no')
    .map(p => ({ id: p.ID, name: p.Name, fb: !!p['Facebook Page ID'], ig: !!p['Instagram Account ID'], token: !!PropertiesService.getScriptProperties().getProperty('TOKEN_' + p.ID) }));
}
function readAll_(u, P) {
  const out = { 'Sales Visits': [], 'Social Posts': [], 'Promotions': [], 'Sales': [], 'Targets': [], 'Activity Log': [] };
  const tabs = tabsFor_(u); const sheets = {};
  tabs.forEach(t => (TAB_SHEETS[t] || []).forEach(n => sheets[n] = 1));
  Object.keys(sheets).forEach(n => out[n] = readSheet_(n).filter(r => r.Project === P));
  if (u.Role === 'sales') out['Sales Visits'] = out['Sales Visits'].filter(r => r['Sales Rep'] === u.Name);
  out['Activity Log'] = out['Activity Log'].slice(-60).reverse();
  out.team = readSheet_('Users').filter(x => String(x.Active).toLowerCase() !== 'no' && (x.Role === 'admin' || String(x.Projects).split(',').map(s => s.trim()).indexOf(P) >= 0)).map(x => ({ username: x.Username, name: x.Name, role: x.Role }));
  out.me = publicUser_(u);
  out.projects = projectsFor_(u);
  out.unread = readSheet_('Notifications').filter(n => n.To === String(u.Username).toLowerCase() && !n.Read).length;
  return out;
}

/* ============================ rows ============================ */
function checkWrite_(u, name) { if (EDITABLE.indexOf(name) < 0 || WRITE[u.Role].indexOf(name) < 0 || (SHEET_TAB[name] && !hasTab_(u, SHEET_TAB[name]))) throw new Error('You do not have permission to change ' + name); }
function rowFor_(sh, P, id) { const r = findRowBy_(sh, 'ID', id); if (r < 0) throw new Error('Entry not found (it may have been deleted)'); const cur = rowObj_(sh, r); if (cur.Project !== P) throw new Error('Entry not in this project'); return { r, cur }; }

function applyRules_(u, name, row, cur) {
  ['ID','Project','Updated At','Created By','Design File ID','Design Type','Published At','FB Post ID','IG Post ID','Publish Error','Scheduled Time'].forEach(k => delete row[k]);
  if (u.Role === 'sales') { if (cur && cur['Sales Rep'] !== u.Name) throw new Error('You can only update your own visits'); row['Sales Rep'] = u.Name; }
  if (name === 'Social Posts') {
    const curSt = cur ? cur.Status : '';
    if (u.Role === 'designer') {
      Object.keys(row).forEach(k => { if (DESIGNER_FIELDS.indexOf(k) < 0) delete row[k]; });
      if (!cur) { row.Status = 'In Design'; row.Designer = u.Name; }
      else if (row.Status !== undefined && row.Status !== curSt) {
        const ok = (row.Status === 'In Design' && ['Brief','Changes Requested','In Design'].indexOf(curSt) >= 0) ||
                   (row.Status === 'Waiting Approval' && ['Brief','In Design','Changes Requested'].indexOf(curSt) >= 0 && cur['Design File ID']);
        if (!ok) throw new Error(row.Status === 'Waiting Approval' ? 'Upload the design first, then mark it done' : 'Only the Admin or a Manager can set status "' + row.Status + '"');
        if (!cur.Designer) row.Designer = u.Name;
      }
    } else {
      if (row.Status !== undefined && POST_STATUSES.indexOf(row.Status) < 0) throw new Error('Unknown status');
      if (row.Status === 'Scheduled' || row.Status === 'Published') { if (row.Status !== curSt) throw new Error('Use Schedule / Publish to do this'); }
      if (row.Status === 'Changes Requested' && row.Status !== curSt && !String(row.Feedback || (cur && cur.Feedback) || '').trim()) throw new Error('Write feedback for the designer first');
      if (!cur && !row.Status) row.Status = 'Brief';
    }
  }
  return row;
}
function ensureSchema_(sh, name) { const have = header_(sh); SCHEMAS[name].filter(c => have.indexOf(c) < 0).forEach(c => sh.getRange(1, sh.getLastColumn() + 1).setValue(c)); }
function addRow_(u, P, name, row) {
  checkWrite_(u, name); ensureSchema_(sheet_(name), name); row = applyRules_(u, name, row, null);
  row.ID = shortId_(); row.Project = P; row['Updated At'] = new Date(); row['Created By'] = u.Name;
  appendObj_(sheet_(name), row);
  log_(P, u.Name, 'Added', name, summary_(name, row));
  if (name === 'Social Posts' && row.Status === 'Brief') notify_(usersFor_(P, ['designer']), P, `New brief: ${row.Title || ''} (${row.Platform || ''})`, row.ID);
  return { ok: true, id: row.ID };
}
// ---- Excel import: a new upload REPLACES the previous upload; identical rows are kept only once ----
const VISIT_KEY_COLS = ['Date','Time','Sales Rep','Visit Type','Customer','Location','Purpose','Status','Outcome','Order Value (MVR)','Next Follow-up','Notes','Contact','Area / Road','Island','Ordered','Order Details','Category'];
function visitKey_(o) {
  return VISIT_KEY_COLS.map(k => {
    const v = o[k]; let t = v instanceof Date ? String(fmt_(v, k)) : String(v === undefined || v === null ? '' : v).trim();
    if (t !== '' && !isNaN(t)) t = String(Number(t));
    return t.toLowerCase();
  }).join('|');
}
// rows taken off the dashboard are kept in the "Visits Backup" tab (never loaded by the dashboard)
function archiveVisits_(h, rows, why) { archiveRows_('Visits Backup', h, rows, why); }
function archiveRows_(tab, h, rows, why) {
  if (!rows.length) return;
  const ss = ss_(); let a = ss.getSheetByName(tab);
  if (!a) { a = ss.insertSheet(tab); a.appendRow(['Backed Up At','Reason'].concat(h)); }
  const ah = header_(a); h.forEach(c => { if (ah.indexOf(c) < 0) { a.getRange(1, ah.length + 1).setValue(c); ah.push(c); } });
  const now = new Date();
  const out = rows.map(r => ah.map(c => c === 'Backed Up At' ? now : c === 'Reason' ? why : (h.indexOf(c) >= 0 ? r[h.indexOf(c)] : '')));
  a.getRange(a.getLastRow() + 1, 1, out.length, ah.length).setValues(out);
}
function importVisits_(u, P, rows, fileName) {
  checkWrite_(u, 'Sales Visits');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = sheet_('Sales Visits'); ensureSchema_(sh, 'Sales Visits'); const h = header_(sh); const now = new Date(); const batch = 'X' + shortId_();
    const seen = {}; const incoming = []; let dupInFile = 0;
    (rows || []).filter(r => r && (r.Customer || r.Date)).forEach(row => {
      const o = applyRules_(u, 'Sales Visits', row, null);
      const k = visitKey_(o); seen[k] = (seen[k] || 0) + 1;   // every row of the file is kept (two identical orders can both be real)
      o.ID = shortId_(); o.Project = P; o['Updated At'] = now; o['Created By'] = u.Name; o['Import Batch'] = batch;
      incoming.push(h.map(c => o[c] !== undefined && o[c] !== null ? o[c] : ''));
    });
    if (!incoming.length) throw new Error('No visits found in the file');
    const last = sh.getLastRow(); const kept = []; const removed = []; let replaced = 0;
    if (last >= 2) {
      // same data as ANY earlier upload (still listed)? then refuse – never store the same file twice
      const ups = readSheet_('Uploads').filter(x => x.Project === P && (x.Type || 'Sales Visits') === 'Sales Visits').sort((x, y) => String(y['Uploaded At']).localeCompare(String(x['Uploaded At'])));
      const upById = {}; ups.forEach(x => upById[x.ID] = x);
      const sets = {};
      const addKey = o => { const bt = String(o['Import Batch'] || ''); if (!bt || !upById[bt]) return; if (u.Role === 'sales' && o['Sales Rep'] !== u.Name) return; const st = (sets[bt] = sets[bt] || {}); const vk = visitKey_(o); st[vk] = (st[vk] || 0) + 1; };
      sh.getRange(2, 1, last - 1, h.length).getValues().forEach(r => { const o = {}; h.forEach((c, i) => o[c] = r[i]); if (o.Project === P) addKey(o); });
      const bk = ss_().getSheetByName('Visits Backup');
      if (bk && bk.getLastRow() >= 2) { const bh = header_(bk); bk.getRange(2, 1, bk.getLastRow() - 1, bh.length).getValues().forEach(r => { const o = {}; bh.forEach((c, i) => o[c] = r[i]); if (o.Project === P && o.Reason !== 'Upload deleted') addKey(o); }); }
      const nNew = Object.keys(seen).length;
      for (const bt in sets) { const ks = Object.keys(sets[bt]); if (ks.length === nNew && ks.every(k => seen[k] === sets[bt][k])) { const x = upById[bt]; return { ok: true, imported: 0, replaced: 0, unchanged: true, duplicateOf: x['File Name'], duplicateAt: x['Uploaded At'], isLatest: ups.length > 0 && ups[0].ID === bt }; } }
      const iP = h.indexOf('Project'), iB = h.indexOf('Import Batch'), iR = h.indexOf('Sales Rep');
      sh.getRange(2, 1, last - 1, h.length).getValues().forEach(r => {
        if (r[iP] === P && (u.Role !== 'sales' || r[iR] === u.Name)) {
          const o = {}; h.forEach((c, i) => o[c] = r[i]);
          if (String(r[iB] || '') !== '' || seen[visitKey_(o)]) { replaced++; removed.push(r); return; }   // previous upload, or same visit already there
        }
        kept.push(r);
      });
      archiveVisits_(h, removed, 'Replaced by new Excel upload');
      sh.getRange(2, 1, last - 1, h.length).clearContent();
    }
    const all = kept.concat(incoming);
    sh.getRange(2, 1, all.length, h.length).setValues(all);
    const upSh = sheetC_('Uploads'); ensureSchema_(upSh, 'Uploads');
    appendObj_(upSh, { ID: batch, Project: P, 'File Name': fileName || 'Excel upload', 'Uploaded At': now, 'Uploaded By': u.Name, Rows: incoming.length, Type: 'Sales Visits' });
    log_(P, u.Name, 'Imported', 'Sales Visits', incoming.length + ' visit(s) from Excel, replaced ' + replaced + ' from the previous upload');
    return { ok: true, imported: incoming.length, replaced: replaced, skippedDuplicates: dupInFile };
  } finally { lock.releaseLock(); }
}
function uploads_(u, P, type) {
  type = type || 'Sales Visits';
  if (!hasTab_(u, type === 'Social Posts' ? 'design' : 'visits')) throw new Error('You do not have access to this page');
  const list = readSheet_('Uploads').filter(x => x.Project === P && (x.Type || 'Sales Visits') === type).map(x => ({ id: x.ID, name: x['File Name'], at: x['Uploaded At'], by: x['Uploaded By'], rows: x.Rows }))
    .sort((a, b) => String(b.at).localeCompare(String(a.at)));
  return { ok: true, uploads: list, current: list.length ? list[0].id : '' };
}
function uploadRows_(u, P, batch) {
  if (!hasTab_(u, 'visits')) throw new Error('You do not have access to visits');
  if (!batch) throw new Error('Choose an upload');
  const seen = {};
  const pick = r => r.Project === P && r['Import Batch'] === batch && (u.Role !== 'sales' || r['Sales Rep'] === u.Name) && !seen[r.ID] && (seen[r.ID] = 1);
  let rows = readSheet_('Sales Visits').filter(pick);
  if (!rows.length) rows = readSheet_('Visits Backup').filter(pick).map(r => { delete r['Backed Up At']; delete r.Reason; return r; });
  return { ok: true, rows: rows };
}
// delete a whole Excel upload; if it was the latest, the previous upload is shown again
function deleteUpload_(u, P, batch) {
  requireLead_(u); if (!batch) throw new Error('Choose an upload');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const list = uploads_(u, P).uploads; const idx = list.findIndex(x => x.id === batch);
    if (idx < 0) throw new Error('Upload not found');
    const sh = sheet_('Sales Visits'); ensureSchema_(sh, 'Sales Visits'); const h = header_(sh); const last = sh.getLastRow();
    const iP = h.indexOf('Project'), iB = h.indexOf('Import Batch'), iID = h.indexOf('ID');
    let kept = [], removed = [];
    if (last >= 2) sh.getRange(2, 1, last - 1, h.length).getValues().forEach(r => (r[iP] === P && r[iB] === batch ? removed : kept).push(r));
    let restored = 0;
    if (idx === 0 && list[1]) {   // bring back the previous upload from Visits Backup
      const a = ss_().getSheetByName('Visits Backup');
      if (a && a.getLastRow() >= 2) {
        const ah = header_(a); const have = {}; kept.forEach(r => have[r[iID]] = 1);
        a.getRange(2, 1, a.getLastRow() - 1, ah.length).getValues().forEach(r => {
          const o = {}; ah.forEach((c, i) => o[c] = r[i]);
          if (o.Project === P && o['Import Batch'] === list[1].id && o.Reason !== 'Upload deleted' && !have[o.ID]) { have[o.ID] = 1; kept.push(h.map(c => o[c] !== undefined ? o[c] : '')); restored++; }
        });
      }
    }
    archiveVisits_(h, removed, 'Upload deleted');
    if (last >= 2) sh.getRange(2, 1, last - 1, h.length).clearContent();
    if (kept.length) sh.getRange(2, 1, kept.length, h.length).setValues(kept);
    const up = sheet_('Uploads'); const r = findRowBy_(up, 'ID', batch); if (r > 0) up.deleteRow(r);
    log_(P, u.Name, 'Deleted upload', 'Sales Visits', list[idx].name + ' (' + removed.length + ' visits)' + (restored ? ', restored ' + restored + ' from the previous upload' : ''));
    return { ok: true, removed: removed.length, restored: restored };
  } finally { lock.releaseLock(); }
}
// one-time cleanup (extra copies go to Visits Backup): keep one copy of identical visits, and mark earlier Excel uploads so the next upload replaces them
function cleanVisits_(u) {
  requireAdmin_(u);
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = sheet_('Sales Visits'); ensureSchema_(sh, 'Sales Visits'); const h = header_(sh); const last = sh.getLastRow();
    if (last < 2) return { ok: true, before: 0, after: 0 };
    const vals = sh.getRange(2, 1, last - 1, h.length).getValues();
    const iP = h.indexOf('Project'), iU = h.indexOf('Updated At'), iB = h.indexOf('Import Batch');
    const batchSize = {}; vals.forEach(r => { const k = r[iP] + '|' + (r[iU] instanceof Date ? r[iU].getTime() : r[iU]); batchSize[k] = (batchSize[k] || 0) + 1; });
    const seen = {}; const out = []; const dups = []; const per = {}; const legacy = {};
    vals.forEach(r => {
      const o = {}; h.forEach((c, i) => o[c] = r[i]);
      const k = r[iP] + '#' + visitKey_(o);
      per[r[iP]] = per[r[iP]] || { before: 0, after: 0 }; per[r[iP]].before++;
      if (seen[k]) { dups.push(r); return; } seen[k] = 1;
      const bk = r[iP] + '|' + (r[iU] instanceof Date ? r[iU].getTime() : r[iU]);
      if (!String(r[iB] || '') && batchSize[bk] >= 20) { r[iB] = 'L' + (r[iU] instanceof Date ? r[iU].getTime() : ''); legacy[r[iP] + '|' + r[iB]] = legacy[r[iP] + '|' + r[iB]] || { P: r[iP], id: r[iB], at: r[iU], by: r[h.indexOf('Created By')], n: 0 }; legacy[r[iP] + '|' + r[iB]].n++; }   // came from an Excel upload
      per[r[iP]].after++; out.push(r);
    });
    archiveVisits_(h, dups, 'Duplicate copy removed');
    const up = sheetC_('Uploads'); const have = readSheet_('Uploads').map(x => x.ID);
    Object.keys(legacy).forEach(k => { const L = legacy[k]; if (have.indexOf(L.id) < 0) appendObj_(up, { ID: L.id, Project: L.P, 'File Name': 'Daily Sales Visit Report (earlier upload)', 'Uploaded At': L.at, 'Uploaded By': L.by || '', Rows: L.n }); });
    sh.getRange(2, 1, last - 1, h.length).clearContent();
    if (out.length) sh.getRange(2, 1, out.length, h.length).setValues(out);
    log_('', u.Name, 'Cleaned duplicates', 'Sales Visits', (vals.length - out.length)  + ' duplicate row(s) moved to Visits Backup');
    return { ok: true, before: vals.length, after: out.length, perProject: per };
  } finally { lock.releaseLock(); }
}
function updateRow_(u, P, name, id, row) {
  checkWrite_(u, name); const sh = sheet_(name); ensureSchema_(sh, name); const { r, cur } = rowFor_(sh, P, id);
  row = applyRules_(u, name, row, cur); row['Updated At'] = new Date();
  const h = header_(sh); const next = h.map(k => row[k] !== undefined ? row[k] : cur[k]);
  sh.getRange(r, 1, 1, h.length).setValues([next]);
  const m = {}; h.forEach((k, i) => m[k] = next[i]);
  let action = 'Updated';
  if (name === 'Social Posts' && cur.Status !== m.Status) {
    action = { 'Approved': 'Approved', 'Changes Requested': 'Requested changes', 'In Design': 'Started design', 'Waiting Approval': 'Design done – sent for approval' }[m.Status] || 'Status → ' + m.Status;
    if (m.Status === 'Approved') notify_(userByName_(m.Designer, P), P, `Approved: ${m.Title}`, id);
    if (m.Status === 'Waiting Approval') notify_(usersFor_(P, ['admin','manager']), P, `${u.Name} finished "${m.Title}" – waiting for approval`, id);
    if (m.Status === 'Changes Requested') notify_(userByName_(m.Designer, P), P, `Changes requested on ${m.Title}: ${m.Feedback}`, id);
  }
  if (name === 'Sales Visits' && cur.Status !== m.Status && m.Status === 'Completed') {
    action = 'Submitted visit report';
    notify_(usersFor_(P, ['admin','manager']), P, `${m['Sales Rep']} submitted a visit report: ${m.Customer}`, id);
  }
  log_(P, u.Name, action, name, summary_(name, m));
  return { ok: true };
}
function deleteRow_(u, P, name, id) {
  requireLead_(u); checkWrite_(u, name); const sh = sheet_(name); const { r, cur } = rowFor_(sh, P, id);
  sh.deleteRow(r); log_(P, u.Name, 'Deleted', name, summary_(name, cur)); return { ok: true };
}
function summary_(name, r) {
  if (name === 'Sales Visits') return `${r['Sales Rep']} · ${r['Visit Type']} · ${r.Customer} · ${r.Status}`;
  if (name === 'Social Posts') return `${r.Title} (${r.Platform}) → ${r.Status}`;
  if (name === 'Promotions') return `${r.Promotion} (${r.Channel}) · ${r.Status}`;
  return '';
}

/* ============================ social media ============================ */
function uploadDesign_(u, P, b) {
  if (['admin','manager','designer'].indexOf(u.Role) < 0) throw new Error('You cannot upload designs');
  const sh = sheet_('Social Posts'); const { r, cur } = rowFor_(sh, P, b.id);
  if (['Scheduled','Published'].indexOf(cur.Status) >= 0) throw new Error('This post is already ' + cur.Status.toLowerCase());
  if (!b.base64) throw new Error('No file');
  const mime = String(b.mimeType || ''); const isVideo = mime.indexOf('video/') === 0;
  if (!isVideo && mime.indexOf('image/') !== 0) throw new Error('Upload an image (JPG/PNG) or a video (MP4)');
  let blob = Utilities.newBlob(Utilities.base64Decode(b.base64), mime, b.fileName || 'design');
  if (!isVideo && mime !== 'image/jpeg') blob = blob.getAs('image/jpeg').setName(String(b.fileName || 'design').replace(/\.\w+$/, '') + '.jpg');
  const projectName = (readSheet_('Projects').find(p => p.ID === P) || {}).Name || P;
  const folder = subFolder_(DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('DESIGN_FOLDER_ID')), projectName);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); // Facebook/Instagram must be able to fetch it
  const upd = { 'Design File ID': file.getId(), 'Design Type': isVideo ? 'video' : 'image', Status: 'Waiting Approval', 'Updated At': new Date(), 'Publish Error': '' };
  if (u.Role === 'designer') upd.Designer = u.Name;
  setCells_(sh, r, header_(sh), upd);
  log_(P, u.Name, 'Uploaded design – waiting approval', 'Social Posts', `${cur.Title} (${cur.Platform})`);
  notify_(usersFor_(P, ['admin','manager']), P, `${u.Name} uploaded "${cur.Title}" – waiting for approval`, b.id);
  return { ok: true, fileId: file.getId() };
}
// ---- content calendar import: every upload is listed (dropdown), the same file can't be uploaded twice ----
const POST_KEY_COLS = ['Post Date','Platform','Title','Content Type','Concept','Caption','Hashtags'];
function postKey_(o) { return POST_KEY_COLS.map(k => { const v = o[k]; return (v instanceof Date ? String(fmt_(v, k)) : String(v === undefined || v === null ? '' : v)).trim().toLowerCase(); }).join('|'); }
function importBriefs_(u, P, b) {
  requireLead_(u); const rows = b.rows || []; if (!rows.length) throw new Error('No posts found in the file');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = sheet_('Social Posts'); ensureSchema_(sh, 'Social Posts'); const h = header_(sh); const now = new Date(); const batch = 'S' + shortId_();
    const objs = rows.map(x => ({ ID: shortId_(), Project: P, 'Post Date': x['Post Date'] || '', Platform: x.Platform || 'Facebook + Instagram', Title: x.Title || '', 'Content Type': x['Content Type'] || 'Post', Concept: x.Concept || '', Caption: x.Caption || '', Hashtags: x.Hashtags || '', Designer: x.Designer || '', Status: 'Brief', 'Updated At': now, 'Created By': u.Name, 'Import Batch': batch }));
    const seen = {}; objs.forEach(o => { const k = postKey_(o); seen[k] = (seen[k] || 0) + 1; });
    const ups = readSheet_('Uploads').filter(x => x.Project === P && x.Type === 'Social Posts').sort((x, y) => String(y['Uploaded At']).localeCompare(String(x['Uploaded At'])));
    const upById = {}; ups.forEach(x => upById[x.ID] = x);
    const last = sh.getLastRow(); const vals = last >= 2 ? sh.getRange(2, 1, last - 1, h.length).getValues() : [];
    const iP = h.indexOf('Project'), iB = h.indexOf('Import Batch');
    const sets = {};
    vals.forEach(r => { if (r[iP] !== P || !upById[r[iB]]) return; const o = {}; h.forEach((c, i) => o[c] = r[i]); const st = (sets[r[iB]] = sets[r[iB]] || {}); const k = postKey_(o); st[k] = (st[k] || 0) + 1; });
    const nNew = Object.keys(seen).length;
    for (const bt in sets) { const ks = Object.keys(sets[bt]); if (ks.length === nNew && ks.every(k => seen[k] === sets[bt][k])) { const x = upById[bt]; return { ok: true, count: 0, unchanged: true, duplicateOf: x['File Name'], duplicateAt: x['Uploaded At'] }; } }
    let replaced = 0;
    if (b.replace && upById[b.replace]) {   // a revised calendar replaces the earlier upload (its posts go to "Posts Backup")
      const keep = [], gone = []; vals.forEach(r => (r[iP] === P && r[iB] === b.replace ? gone : keep).push(r));
      archiveRows_('Posts Backup', h, gone, 'Replaced by new calendar upload'); replaced = gone.length;
      if (last >= 2) sh.getRange(2, 1, last - 1, h.length).clearContent();
      if (keep.length) sh.getRange(2, 1, keep.length, h.length).setValues(keep);
      const up = sheet_('Uploads'); const rr = findRowBy_(up, 'ID', b.replace); if (rr > 0) up.deleteRow(rr);
    }
    const out = objs.map(o => h.map(c => o[c] !== undefined && o[c] !== null ? o[c] : ''));
    sh.getRange(sh.getLastRow() + 1, 1, out.length, h.length).setValues(out);
    const upSh = sheetC_('Uploads'); ensureSchema_(upSh, 'Uploads');
    appendObj_(upSh, { ID: batch, Project: P, 'File Name': (b.fileName || 'Content calendar') + (b.sheet ? ' › ' + b.sheet : ''), 'Uploaded At': now, 'Uploaded By': u.Name, Rows: out.length, Type: 'Social Posts' });
    log_(P, u.Name, 'Imported content calendar', 'Social Posts', out.length + ' briefs' + (replaced ? ', replaced ' + replaced : ''));
    notify_(usersFor_(P, ['designer']), P, `${out.length} new briefs added to the content calendar`, '');
    return { ok: true, count: out.length, replaced: replaced, batch: batch };
  } finally { lock.releaseLock(); }
}
// one-time: posts imported before upload tracking are grouped (same importer, same minute) into "earlier upload" entries
function adoptPosts_(u) {
  requireAdmin_(u);
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = sheet_('Social Posts'); ensureSchema_(sh, 'Social Posts'); const h = header_(sh); const last = sh.getLastRow(); if (last < 2) return { ok: true, groups: [] };
    const rng = sh.getRange(2, 1, last - 1, h.length); const vals = rng.getValues();
    const iP = h.indexOf('Project'), iB = h.indexOf('Import Batch'), iU = h.indexOf('Updated At'), iC = h.indexOf('Created By');
    const groups = {};
    vals.forEach((r, i) => { if (r[iB]) return; const t = r[iU] instanceof Date ? r[iU] : new Date(r[iU]); if (isNaN(t)) return;
      const k = r[iP] + '|' + r[iC] + '|' + Math.floor(t.getTime() / 60000); (groups[k] = groups[k] || { P: r[iP], by: r[iC], at: t, idx: [] }).idx.push(i); });
    const upSh = sheetC_('Uploads'); ensureSchema_(upSh, 'Uploads'); const out = [];
    Object.keys(groups).forEach(k => { const g = groups[k]; if (g.idx.length < 3) return; const batch = 'S' + shortId_();
      g.idx.forEach(i => vals[i][iB] = batch);
      appendObj_(upSh, { ID: batch, Project: g.P, 'File Name': 'Earlier calendar upload', 'Uploaded At': g.at, 'Uploaded By': g.by, Rows: g.idx.length, Type: 'Social Posts' });
      out.push({ project: g.P, rows: g.idx.length }); });
    rng.setValues(vals);
    return { ok: true, groups: out };
  } finally { lock.releaseLock(); }
}
// delete a whole calendar upload (its posts go to the "Posts Backup" tab)
function deletePostUpload_(u, P, batch) {
  requireLead_(u); if (!batch) throw new Error('Choose an upload');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = sheet_('Social Posts'); ensureSchema_(sh, 'Social Posts'); const h = header_(sh); const last = sh.getLastRow();
    const iP = h.indexOf('Project'), iB = h.indexOf('Import Batch'), iS = h.indexOf('Status');
    const keep = [], gone = []; if (last >= 2) sh.getRange(2, 1, last - 1, h.length).getValues().forEach(r => (r[iP] === P && r[iB] === batch ? gone : keep).push(r));
    archiveRows_('Posts Backup', h, gone, 'Calendar upload deleted');
    if (last >= 2) sh.getRange(2, 1, last - 1, h.length).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, h.length).setValues(keep);
    const up = sheet_('Uploads'); const rr = findRowBy_(up, 'ID', batch); let name = ''; if (rr > 0) { name = up.getRange(rr, header_(up).indexOf('File Name') + 1).getValue(); up.deleteRow(rr); }
    log_(P, u.Name, 'Deleted calendar upload', 'Social Posts', name + ' (' + gone.length + ' posts)');
    return { ok: true, removed: gone.length, live: gone.filter(r => ['Scheduled','Published'].indexOf(r[iS]) >= 0).length };
  } finally { lock.releaseLock(); }
}
function schedule_(u, P, b) {
  requireLead_(u); const sh = sheet_('Social Posts'); const { r, cur } = rowFor_(sh, P, b.id);
  if (['Approved','Scheduled','Publish Failed'].indexOf(cur.Status) < 0) throw new Error('Approve the design before scheduling');
  if (!cur['Design File ID']) throw new Error('No design uploaded');
  const when = new Date(b.time); if (isNaN(when)) throw new Error('Pick a date and time');
  if (when.getTime() < Date.now() - 60000) throw new Error('Pick a time in the future');
  const re = cur.Status === 'Scheduled';
  ensureCol_(sh, 'FB Scheduled');
  const h = header_(sh);
  // Facebook: hand the post to Facebook's own scheduler, so it shows in Meta Business Suite > Planner.
  let fbNote = '';
  const token = PropertiesService.getScriptProperties().getProperty('TOKEN_' + P);
  const proj = readSheet_('Projects').find(p => p.ID === P) || {};
  if (cur['FB Scheduled'] && cur['FB Post ID']) { try { graphDelete_(cur['FB Post ID'], token); } catch (e) {} setCells_(sh, r, h, { 'FB Scheduled': '', 'FB Post ID': '' }); }
  const mins = (when.getTime() - Date.now()) / 60000;
  if (/facebook/i.test(String(cur.Platform)) && token && proj['Facebook Page ID'] && mins >= 11 && mins <= 29 * 1440) {
    try {
      const caption = [cur.Caption, cur.Hashtags].filter(String).join('\n\n');
      const ts = Math.floor(when.getTime() / 1000);
      const j = cur['Design Type'] === 'video'
        ? graph_(proj['Facebook Page ID'] + '/videos', { file_url: 'https://drive.google.com/uc?export=download&id=' + cur['Design File ID'], description: caption, published: 'false', scheduled_publish_time: String(ts), access_token: token })
        : graph_(proj['Facebook Page ID'] + '/photos', { url: 'https://lh3.googleusercontent.com/d/' + cur['Design File ID'], caption: caption, published: 'false', scheduled_publish_time: String(ts), access_token: token });
      setCells_(sh, r, h, { 'FB Scheduled': 'Yes', 'FB Post ID': j.post_id || j.id });
      fbNote = 'facebook';
    } catch (e) { fbNote = 'Facebook scheduling failed: ' + e.message; }
  }
  setCells_(sh, r, h, { Status: 'Scheduled', 'Scheduled Time': when, 'Publish Error': fbNote.indexOf('failed') >= 0 ? fbNote : '', 'Updated At': new Date() });
  log_(P, u.Name, re ? 'Rescheduled' : 'Scheduled', 'Social Posts', `${cur.Title} → ${Utilities.formatDate(when, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')}${fbNote === 'facebook' ? ' (Facebook: in Business Suite planner)' : ''}`);
  return { ok: true, facebook: fbNote === 'facebook', note: fbNote };
}
function ensureCol_(sh, col) { if (header_(sh).indexOf(col) < 0) sh.getRange(1, sh.getLastColumn() + 1).setValue(col); }
function graphDelete_(id, token) {
  const res = UrlFetchApp.fetch(GRAPH + id + '?access_token=' + encodeURIComponent(token), { method: 'delete', muteHttpExceptions: true });
  const j = JSON.parse(res.getContentText() || '{}'); if (j.error) throw new Error(j.error.message); return j;
}
function graphGet_(path, params) {
  const q = Object.keys(params).map(k => k + '=' + encodeURIComponent(params[k])).join('&');
  const j = JSON.parse(UrlFetchApp.fetch(GRAPH + path + (path.indexOf('?') >= 0 ? '&' : '?') + q, { muteHttpExceptions: true }).getContentText() || '{}');
  if (j.error) throw new Error(j.error.message || 'Facebook error'); return j;
}

/* ============================ shop search (Google) ============================ */
const MV = { s: -0.8, w: 72.4, n: 7.2, e: 73.9 };   // Maldives
function inMv_(lat, lng) { return lat >= MV.s && lat <= MV.n && lng >= MV.w && lng <= MV.e; }
function placeSearch_(b) {
  const q = String(b.q || '').trim(); if (q.length < 2) return { ok: true, results: [] };
  const key = PropertiesService.getScriptProperties().getProperty('GOOGLE_PLACES_KEY');
  let out = [];
  if (key && !b.area) {   // Google Places (best for shop names) – optional API key
    try {
      const res = UrlFetchApp.fetch('https://places.googleapis.com/v1/places:searchText', { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { 'X-Goog-Api-Key': key, 'X-Goog-FieldMask': 'places.id,places.displayName,places.formattedAddress,places.location,places.nationalPhoneNumber' },
        payload: JSON.stringify({ textQuery: q, regionCode: 'MV', maxResultCount: 8, locationRestriction: { rectangle: { low: { latitude: MV.s, longitude: MV.w }, high: { latitude: MV.n, longitude: MV.e } } } }) });
      const j = JSON.parse(res.getContentText() || '{}');
      out = (j.places || []).map(p => ({ name: p.displayName ? p.displayName.text : q, address: p.formattedAddress || '', lat: p.location.latitude, lng: p.location.longitude, placeId: p.id, phone: p.nationalPhoneNumber || '', src: 'google' }));
    } catch (e) {}
  }
  if (!out.length) {   // Google geocoder built into Apps Script (no key needed): shops, buildings, roads, islands
    const g = Maps.newGeocoder().setRegion('mv').setLanguage('en').setBounds(MV.s, MV.w, MV.n, MV.e).geocode(/maldives/i.test(q) ? q : q + ', Maldives');
    out = (g.results || []).map(r => ({ name: (r.address_components && r.address_components[0] ? r.address_components[0].long_name : q), address: r.formatted_address, lat: r.geometry.location.lat, lng: r.geometry.location.lng, placeId: r.place_id || '',
      phone: '', src: 'google', kind: (r.types || []).indexOf('establishment') >= 0 || (r.types || []).indexOf('point_of_interest') >= 0 ? 'place' : 'area' }))
      .filter(r => inMv_(r.lat, r.lng) && !/^Maldives$/i.test(r.address)).slice(0, 8);
  }
  return { ok: true, results: out };
}

/* ============================ Meta (Facebook & Instagram) connection ============================ */
function metaApp_(u, b) {
  const props = PropertiesService.getScriptProperties();
  if (b.appId !== undefined) { const id = String(b.appId).trim(); if (id && !/^\d{6,20}$/.test(id)) throw new Error('The App ID is a number, e.g. 1234567890123456'); id ? props.setProperty('META_APP_ID', id) : props.deleteProperty('META_APP_ID'); }
  if (b.appSecret) props.setProperty('META_APP_SECRET', String(b.appSecret).trim());
  if (b.placesKey !== undefined) { b.placesKey ? props.setProperty('GOOGLE_PLACES_KEY', String(b.placesKey).trim()) : props.deleteProperty('GOOGLE_PLACES_KEY'); }
  log_('', u.Name, 'Updated Meta app settings', 'Projects', '');
  return { ok: true };
}
function metaPages_(u, b) {
  const props = PropertiesService.getScriptProperties();
  let tok = String(b.userToken || '').trim(); if (!tok) throw new Error('Facebook did not return a login token');
  const appId = props.getProperty('META_APP_ID'), secret = props.getProperty('META_APP_SECRET');
  let longLived = false;
  if (appId && secret) {   // swap the 1–2 hour login token for a 60-day one, so the Page tokens never expire
    try { const x = graphGet_('oauth/access_token', { grant_type: 'fb_exchange_token', client_id: appId, client_secret: secret, fb_exchange_token: tok }); if (x.access_token) { tok = x.access_token; longLived = true; } } catch (e) {}
  }
  const res = graphGet_('me/accounts', { fields: 'id,name,access_token,tasks,picture{url},instagram_business_account{id,username,profile_picture_url}', limit: 100, access_token: tok });
  const pages = (res.data || []).map(p => ({ id: p.id, name: p.name, token: p.access_token, pic: p.picture && p.picture.data ? p.picture.data.url : '',
    canPost: !p.tasks || p.tasks.indexOf('CREATE_CONTENT') >= 0 || p.tasks.indexOf('MANAGE') >= 0,
    ig: p.instagram_business_account ? { id: p.instagram_business_account.id, username: p.instagram_business_account.username || '', pic: p.instagram_business_account.profile_picture_url || '' } : null }));
  if (!pages.length) throw new Error('No Facebook Pages found. Make sure you tick your Page (and its Instagram account) when Facebook asks which ones to share.');
  CacheService.getScriptCache().put('mpages_' + String(u.Username).toLowerCase(), JSON.stringify({ pages: pages, longLived: longLived }), 1200);
  return { ok: true, longLived: longLived, pages: pages.map(p => ({ id: p.id, name: p.name, pic: p.pic, canPost: p.canPost, ig: p.ig })) };
}
function metaConnect_(u, b) {
  const P = b.projectId; const sh = sheet_('Projects'); const r = findRowBy_(sh, 'ID', P); if (r < 0) throw new Error('Project not found');
  const c = JSON.parse(CacheService.getScriptCache().get('mpages_' + String(u.Username).toLowerCase()) || 'null');
  if (!c) throw new Error('The Facebook login expired – click Continue with Facebook again');
  const pg = c.pages.find(x => x.id === String(b.pageId)); if (!pg) throw new Error('Page not found – log in again');
  const props = PropertiesService.getScriptProperties();
  props.setProperty('TOKEN_' + P, pg.token);
  setCells_(sh, r, header_(sh), { 'Facebook Page ID': pg.id, 'Instagram Account ID': pg.ig ? pg.ig.id : '' });
  const info = { pageId: pg.id, pageName: pg.name, pagePic: pg.pic, igId: pg.ig ? pg.ig.id : '', igUser: pg.ig ? pg.ig.username : '', igPic: pg.ig ? pg.ig.pic : '', longLived: c.longLived, by: u.Name, at: new Date().toISOString() };
  props.setProperty('META_' + P, JSON.stringify(info));
  log_(P, u.Name, 'Connected Facebook & Instagram', 'Projects', pg.name + (pg.ig ? ' / @' + pg.ig.username : ''));
  return { ok: true, conn: info };
}
function metaDisconnect_(u, b) {
  const P = b.projectId; const sh = sheet_('Projects'); const r = findRowBy_(sh, 'ID', P); if (r < 0) throw new Error('Project not found');
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('TOKEN_' + P); props.deleteProperty('META_' + P);
  setCells_(sh, r, header_(sh), { 'Facebook Page ID': '', 'Instagram Account ID': '' });
  log_(P, u.Name, 'Disconnected Facebook & Instagram', 'Projects', '');
  return { ok: true };
}

/** Time-driven trigger (every 15 min): publishes scheduled posts that are due. */
function publishDue() {
  const lock = LockService.getScriptLock(); if (!lock.tryLock(5000)) return;
  try {
    const sh = sheet_('Social Posts'); if (sh.getLastRow() < 2) return;
    const h = header_(sh); const v = sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues();
    const iS = h.indexOf('Status'), iT = h.indexOf('Scheduled Time'), iP = h.indexOf('Project'), iI = h.indexOf('ID');
    v.filter(x => x[iS] === 'Scheduled' && x[iT] instanceof Date && x[iT].getTime() <= Date.now())
      .forEach(x => { try { publishPost_(x[iP], x[iI], 'Scheduler'); } catch (e) {} });
  } finally { lock.releaseLock(); }
}
function graph_(path, payload) {
  const res = UrlFetchApp.fetch(GRAPH + path, { method: 'post', payload: payload, muteHttpExceptions: true });
  const j = JSON.parse(res.getContentText() || '{}');
  if (j.error) throw new Error(j.error.message || 'Facebook error');
  return j;
}
function publishPost_(P, id, who) {
  const sh = sheet_('Social Posts'); const { r, cur } = rowFor_(sh, P, id); const h = header_(sh);
  if (['Approved','Scheduled','Publish Failed'].indexOf(cur.Status) < 0) throw new Error('Only approved posts can be published');
  const proj = readSheet_('Projects').find(p => p.ID === P) || {};
  const token = PropertiesService.getScriptProperties().getProperty('TOKEN_' + P);
  const plat = String(cur.Platform || ''); const toFb = /facebook/i.test(plat); const toIg = /instagram/i.test(plat);
  const caption = [cur.Caption, cur.Hashtags].filter(String).join('\n\n');
  const url = 'https://lh3.googleusercontent.com/d/' + cur['Design File ID'];
  const videoUrl = 'https://drive.google.com/uc?export=download&id=' + cur['Design File ID'];
  const isVideo = cur['Design Type'] === 'video';
  const out = {}; const errs = [];
  try {
    if (!token) throw new Error('No Facebook Page access token saved for this project (Admin > Projects)');
    let fbDone = false;
    if (toFb && cur['FB Scheduled'] === 'Yes' && cur['FB Post ID']) {
      if (who === 'Scheduler') { out.fb = cur['FB Post ID']; fbDone = true; }          // Facebook publishes it itself
      else { try { graphDelete_(cur['FB Post ID'], token); } catch (e) {} }          // "Publish now": cancel the scheduled one
    }
    if (toFb && !fbDone) {
      if (!proj['Facebook Page ID']) throw new Error('Facebook Page ID missing (Admin > Projects)');
      try { out.fb = (isVideo ? graph_(proj['Facebook Page ID'] + '/videos', { file_url: videoUrl, description: caption, access_token: token })
                              : graph_(proj['Facebook Page ID'] + '/photos', { url: url, caption: caption, access_token: token })).id; }
      catch (e) { errs.push('Facebook: ' + e.message); }
    }
    if (toIg) {
      if (!proj['Instagram Account ID']) throw new Error('Instagram Account ID missing (Admin > Projects)');
      try {
        const ig = proj['Instagram Account ID'];
        const c = isVideo ? graph_(ig + '/media', { media_type: 'REELS', video_url: videoUrl, caption: caption, access_token: token })
                          : graph_(ig + '/media', { image_url: url, caption: caption, access_token: token });
        for (let i = 0; i < 24; i++) {   // wait until Instagram has processed the media
          const st = JSON.parse(UrlFetchApp.fetch(GRAPH + c.id + '?fields=status_code&access_token=' + encodeURIComponent(token), { muteHttpExceptions: true }).getContentText() || '{}');
          if (!st.status_code || st.status_code === 'FINISHED') break;
          if (st.status_code === 'ERROR') throw new Error('Instagram could not process the file');
          Utilities.sleep(5000);
        }
        out.ig = graph_(ig + '/media_publish', { creation_id: c.id, access_token: token }).id;
      } catch (e) { errs.push('Instagram: ' + e.message); }
    }
  } catch (e) { errs.push(e.message); }
  const ok = (out.fb || out.ig) && !errs.length;
  if (!(cur['FB Scheduled'] === 'Yes' && who === 'Scheduler')) setCells_(sh, r, h, { 'FB Scheduled': '' });
  setCells_(sh, r, h, { Status: ok ? 'Published' : 'Publish Failed', 'Published At': ok ? new Date() : '', 'FB Post ID': out.fb || cur['FB Post ID'], 'IG Post ID': out.ig || cur['IG Post ID'], 'Publish Error': errs.join(' | '), 'Updated At': new Date() });
  log_(P, who, ok ? 'Published' : 'Publish failed', 'Social Posts', `${cur.Title}${errs.length ? ' – ' + errs.join(' | ') : ''}`);
  notify_(usersFor_(P, ['admin','manager']).concat(userByName_(cur.Designer, P)), P, ok ? `Published: ${cur.Title}` : `Publishing failed: ${cur.Title} – ${errs.join(' | ')}`, id);
  if (!ok) throw new Error(errs.join(' | ') || 'Publishing failed');
  return { ok: true, fb: out.fb, ig: out.ig };
}

/* ============================ notifications API ============================ */
function notifications_(u) {
  const me = String(u.Username).toLowerCase(); const names = {}; readSheet_('Projects').forEach(p => names[p.ID] = p.Name);
  const list = readSheet_('Notifications').filter(n => n.To === me).reverse();
  return { ok: true, unread: list.filter(n => !n.Read).length, items: list.slice(0, 40).map(n => ({ id: n.ID, time: n.Time, project: n.Project, projectName: names[n.Project] || '', text: n.Text, ref: n.Ref, read: !!n.Read })) };
}
function markRead_(u, b) {
  const sh = sheet_('Notifications'); if (sh.getLastRow() < 2) return { ok: true };
  const h = header_(sh); const v = sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues();
  const iTo = h.indexOf('To'), iId = h.indexOf('ID'), iR = h.indexOf('Read'); const me = String(u.Username).toLowerCase();
  const ids = b.ids || null;
  v.forEach((row, i) => { if (row[iTo] === me && !row[iR] && (!ids || ids.indexOf(String(row[iId])) >= 0)) sh.getRange(i + 2, iR + 1).setValue('Yes'); });
  return { ok: true };
}

/* ============================ admin ============================ */
function adminData_() {
  const props = PropertiesService.getScriptProperties();
  return { ok: true,
    meta: { appId: props.getProperty('META_APP_ID') || '', hasSecret: !!props.getProperty('META_APP_SECRET'), hasPlacesKey: !!props.getProperty('GOOGLE_PLACES_KEY') },
    projects: readSheet_('Projects').map(p => ({ id: p.ID, name: p.Name, description: p.Description, fbPageId: p['Facebook Page ID'], igId: p['Instagram Account ID'], active: p.Active, hasToken: !!props.getProperty('TOKEN_' + p.ID), conn: JSON.parse(props.getProperty('META_' + p.ID) || 'null') })),
    users: readSheet_('Users').map(x => ({ username: x.Username, name: x.Name, email: x.Email, role: x.Role, projects: String(x.Projects || '').split(',').map(s => s.trim()).filter(String), active: x.Active, lastLogin: x['Last Login'], tabs: tabsFor_(x), customTabs: !!String(x.Tabs || '').trim() })) };
}
function saveProject_(u, b) {
  const sh = sheet_('Projects'); const h = header_(sh); if (!b.name) throw new Error('Project name is required');
  let id = b.id; const vals = { Name: b.name, Description: b.description || '', 'Facebook Page ID': String(b.fbPageId || '').trim(), 'Instagram Account ID': String(b.igId || '').trim(), Active: b.active === 'No' ? 'No' : 'Yes' };
  if (!id) { id = 'P' + shortId_(); appendObj_(sh, Object.assign({ ID: id, Created: new Date() }, vals)); }
  else { const r = findRowBy_(sh, 'ID', id); if (r < 0) throw new Error('Project not found'); setCells_(sh, r, h, vals); }
  if (b.pageToken) PropertiesService.getScriptProperties().setProperty('TOKEN_' + id, String(b.pageToken).trim());
  if (b.removeToken) PropertiesService.getScriptProperties().deleteProperty('TOKEN_' + id);
  log_(id, u.Name, b.id ? 'Updated project' : 'Created project', 'Projects', b.name);
  return { ok: true, id: id };
}
function saveUser_(admin, b) {
  const sh = sheet_('Users'); ensureSchema_(sh, 'Users'); const h = header_(sh);
  const projects = (b.projects || []).join(',');
  const tabs = Array.isArray(b.tabs) ? b.tabs.filter(t => ALL_TABS.indexOf(t) >= 0) : null;
  if (tabs && !tabs.length) throw new Error('Give access to at least one tab');
  if (b.role && ['manager','boss','sales','designer'].indexOf(b.role) < 0) throw new Error('Choose Manager, Boss, Sales Representative or Graphic Designer');
  const ex = findUser_(b.username);
  if (!ex) {
    const username = String(b.username || '').trim().toLowerCase();
    if (!/^[a-z0-9._-]{3,30}$/.test(username)) throw new Error('Username: 3–30 letters/numbers (no spaces)');
    if (!b.name) throw new Error('Name is required'); validPassword_(b.password);
    if (!b.projects || !b.projects.length) throw new Error('Give access to at least one project');
    const salt = Utilities.getUuid();
    appendObj_(sh, { Username: username, Name: b.name, Email: b.email || '', Role: b.role, Projects: projects, Salt: salt, Hash: hash_(salt, b.password), Active: 'Yes', Created: new Date(), Tabs: tabs ? tabs.join(',') : '' });
    log_('', admin.Name, 'Added user', 'Users', `${b.name} (${b.role})`);
    return { ok: true };
  }
  if (ex.Role === 'admin') throw new Error('The Admin account is managed in Apps Script');
  const upd = { Name: b.name || ex.Name, Email: b.email !== undefined ? b.email : ex.Email, Role: b.role || ex.Role, Projects: b.projects ? projects : ex.Projects, Active: b.active === 'No' ? 'No' : 'Yes' };
  if (tabs) upd.Tabs = tabs.join(',');
  if (b.password) { validPassword_(b.password); const salt = Utilities.getUuid(); upd.Salt = salt; upd.Hash = hash_(salt, b.password); }
  setCells_(sh, ex._row, h, upd);
  if (b.active === 'No' || b.password) signOutUser_(ex.Username);
  log_('', admin.Name, 'Updated user', 'Users', `${upd.Name} (${upd.Role}${b.active === 'No' ? ', disabled' : ''}${b.password ? ', password reset' : ''})`);
  return { ok: true };
}
function changePassword_(u, b) {
  if (hash_(u.Salt, String(b.oldPassword || '')) !== u.Hash) throw new Error('Current password is wrong');
  validPassword_(b.newPassword); const salt = Utilities.getUuid();
  setCells_(sheet_('Users'), u._row, header_(sheet_('Users')), { Salt: salt, Hash: hash_(salt, b.newPassword) });
  return { ok: true };
}

/* ============================ sales upload ============================ */
function uploadSales_(u, P, b) {
  const props = PropertiesService.getScriptProperties();
  if (b.fileBase64) DriveApp.getFolderById(props.getProperty('REPORT_FOLDER_ID')).createFile(Utilities.newBlob(Utilities.base64Decode(b.fileBase64), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', b.fileName || 'sales_report.xlsx'));
  const replace = (name, rows) => {
    if (!rows || !rows.length) return;
    const sh = sheet_(name); const h = header_(sh);
    if (name === 'Targets') sh.getRange(1, h.indexOf('Month') + 1, sh.getMaxRows(), 1).setNumberFormat('@');
    const keep = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues().filter(x => x[h.indexOf('Project')] !== P && x.join('') !== '') : [];
    const add = rows.map(o => h.map(k => k === 'Project' ? P : (o[k] !== undefined ? o[k] : '')));
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, h.length).clearContent();
    const all = keep.concat(add); if (all.length) sh.getRange(2, 1, all.length, h.length).setValues(all);
  };
  replace('Sales', b.sales); replace('Targets', b.targets);
  log_(P, u.Name, 'Uploaded sales report', 'Sales', `${b.fileName || ''} · ${(b.sales || []).length} rows`);
  return { ok: true, rows: (b.sales || []).length };
}

/* ============================ yearly sales data (customer × item × month) ============================ */
function salesHash_(d) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, JSON.stringify([d.year, d.customers, d.items, d.rec]), Utilities.Charset.UTF_8)); }
// list of sales uploads (newest first), kept in Script Properties; the current sales file becomes the first entry
function salesUploads_(u, P) {
  if (!hasTab_(u, 'sales') && !hasTab_(u, 'overview')) throw new Error('You do not have access to sales data');
  const props = PropertiesService.getScriptProperties();
  let list = JSON.parse(props.getProperty('SALESUP_' + P) || '[]');
  if (!list.length) {
    const id = props.getProperty('SALESDATA_' + P);
    if (id) { try {
      const f = DriveApp.getFileById(id); let d = {}; try { d = JSON.parse(f.getBlob().getDataAsString()); } catch (e) {}
      list = [{ id: id, name: d.source || 'Sales report (earlier upload)', at: d.uploadedAt || f.getLastUpdated().toISOString(), by: d.uploadedBy || '', hash: salesHash_(d), customers: (d.customers || []).length, total: Math.round((d.rec || []).reduce((s, r) => s + (Number(r[4]) || 0), 0)) }];
      props.setProperty('SALESUP_' + P, JSON.stringify(list));
    } catch (e) {} }
  }
  return list;
}
function deleteSalesUpload_(u, P, id) {
  const props = PropertiesService.getScriptProperties(); const list = salesUploads_(u, P);
  const idx = list.findIndex(x => x.id === id); if (idx < 0) throw new Error('Upload not found');
  const gone = list.splice(idx, 1)[0];
  try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {}   // goes to Drive trash (recoverable for 30 days)
  if (idx === 0) { if (list.length) props.setProperty('SALESDATA_' + P, list[0].id); else props.deleteProperty('SALESDATA_' + P); }
  props.setProperty('SALESUP_' + P, JSON.stringify(list));
  log_(P, u.Name, 'Deleted sales upload', 'Sales', gone.name);
  return { ok: true, restored: idx === 0 && list.length ? list[0].name : '' };
}
function salesData_(u, P, upload) {
  if (!hasTab_(u, 'sales') && !hasTab_(u, 'overview')) throw new Error('You do not have access to sales data');
  let id = PropertiesService.getScriptProperties().getProperty('SALESDATA_' + P);
  if (upload) { const x = salesUploads_(u, P).find(y => y.id === upload); if (!x) throw new Error('That upload no longer exists'); id = x.id; }
  if (!id) return json_({ ok: true, data: null });
  const f = DriveApp.getFileById(id);
  const raw = f.getBlob().getDataAsString();
  return ContentService.createTextOutput('{"ok":true,"upload":' + JSON.stringify(id) + ',"updated":' + JSON.stringify(f.getLastUpdated().toISOString()) + ',"data":' + raw + '}').setMimeType(ContentService.MimeType.JSON);
}
function saveSalesData_(u, P, b) {
  const d = b.data;
  if (!d || !Array.isArray(d.rec) || !Array.isArray(d.customers) || !Array.isArray(d.items) || !d.rec.length) throw new Error('No sales lines found in the file');
  const hash = salesHash_(d); const list = salesUploads_(u, P);
  const dup = list.find(x => x.hash === hash);
  if (dup) return { ok: true, unchanged: true, duplicateOf: dup.name, duplicateAt: dup.at, isLatest: list[0].id === dup.id };
  d.uploadedBy = u.Name; d.uploadedAt = new Date().toISOString(); d.source = b.fileName || d.source || '';
  const props = PropertiesService.getScriptProperties();
  const folder = DriveApp.getFolderById(props.getProperty('REPORT_FOLDER_ID'));
  const projectName = (readSheet_('Projects').find(p => p.ID === P) || {}).Name || P;
  const text = JSON.stringify(d);
  const file = folder.createFile(projectName + ' – sales data – ' + (b.fileName || 'upload') + ' – ' + d.uploadedAt.slice(0, 16).replace('T', ' ') + '.json', text, 'application/json');
  props.setProperty('SALESDATA_' + P, file.getId());
  list.unshift({ id: file.getId(), name: d.source || 'Sales report', at: d.uploadedAt, by: u.Name, hash: hash, customers: d.customers.length, total: Math.round(d.rec.reduce((s, r) => s + (Number(r[4]) || 0), 0)) });
  while (JSON.stringify(list).length > 8500) list.pop();   // Script Properties size limit – keeps the most recent uploads
  props.setProperty('SALESUP_' + P, JSON.stringify(list));
  if (b.fileBase64) folder.createFile(Utilities.newBlob(Utilities.base64Decode(b.fileBase64), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', (b.fileName || 'sales.xlsx')));
  const total = d.rec.reduce((s, r) => s + (Number(r[4]) || 0), 0);
  log_(P, u.Name, 'Uploaded sales report', 'Sales', `${b.fileName || ''} · ${d.customers.length} customers · MVR ${Math.round(total).toLocaleString()}`);
  notify_(usersFor_(P, ['admin','manager','boss']).filter(x => x !== String(u.Username).toLowerCase()), P, `${u.Name} uploaded a new sales report (${d.year || ''})`, '');
  return { ok: true, records: d.rec.length };
}
function saveTargets_(u, P, b) {
  const sh = sheet_('Targets'); const h = header_(sh);
  sh.getRange(1, h.indexOf('Month') + 1, sh.getMaxRows(), 1).setNumberFormat('@');
  const keep = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, h.length).getValues().filter(x => x[h.indexOf('Project')] !== P && x.join('') !== '') : [];
  const add = (b.targets || []).filter(t => t.Month && Number(t['Target (MVR)']) > 0).map(t => h.map(k => k === 'Project' ? P : k === 'Month' ? String(t.Month) : k === 'Target (MVR)' ? Number(t['Target (MVR)']) : ''));
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, h.length).clearContent();
  const all = keep.concat(add); if (all.length) sh.getRange(2, 1, all.length, h.length).setValues(all);
  log_(P, u.Name, 'Updated sales targets', 'Targets', add.length + ' months');
  return { ok: true };
}
