/**
 * YKVM प्रशिक्षण पोर्टल → Google Sheet
 * हर आवेदन और हर रसीद अपने-आप इस Google Sheet में दर्ज होती है।
 * सेटअप: README वाले चरण देखें। इस फ़ाइल में कोई पासवर्ड/कुंजी नहीं है;
 * पढ़ने की कुंजी setup() चलाने पर Script Properties में अपने-आप बनती है।
 */
const ALL = 'सभी आवेदन व रसीदें';
const SUM = 'ट्रेडवार सारांश';
const H = ['आवेदन संख्या','स्थिति','आवेदन तिथि','रसीद संख्या','भुगतान तिथि','नाम','पिता/पति का नाम','जन्म तिथि','लिंग','मोबाइल','ई-मेल','श्रेणी','शैक्षिक योग्यता','पता','ट्रेड','ट्रेड कोड','बैच','अवधि','प्रशिक्षण राशि (₹)','छूट (₹)','प्राप्त राशि (₹)','Razorpay Payment ID','अतिरिक्त जानकारी','दर्ज समय','आधार (अंतिम 4 अंक)','PAN','वोटर ID','राशन कार्ड','फोटो','दस्तावेज़ फ़ोल्डर'];
const K = ['appNo','status','appDate','rcptNo','payDate','name','father','dob','gender','mobile','email','cat','edu','address','trade','tradeId','batch','duration','fee','discount','amount','payId','extra','at','aadhaar','pan','voter','ration','photo','docsUrl'];
const KEEP = ['aadhaar', 'pan', 'voter', 'ration', 'photo', 'docsUrl'];   // बाद की रसीद वाली पंक्ति इन्हें खाली न करे
const DOC_ROOT = 'YKVM प्रशिक्षण - आवेदन दस्तावेज';
const PAID = 'भुगतान व रसीद', APPLIED = 'आवेदन';

/** एक बार चलाएँ: शीट बनाता है और "पढ़ने की कुंजी" Execution log में दिखाता है */
function setup() {
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty('READ_KEY');
  if (!k) { k = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40); p.setProperty('READ_KEY', k); }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  sheet_(ss, ALL); summary_(ss);
  Logger.log('पोर्टल के लिए पढ़ने की कुंजी: ' + k);
  return k;
}

function sheet_(ss, name) {
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, 1, H.length).setValues([H]).setFontWeight('bold').setBackground('#e6efe9');
    s.setFrozenRows(1);
  } else if (s.getLastColumn() < H.length) {
    s.getRange(1, 1, 1, H.length).setValues([H]).setFontWeight('bold').setBackground('#e6efe9');
  }
  return s;
}
function clean_(v) {
  v = v == null ? '' : String(v);
  if (/^[=+\-@]/.test(v)) v = "'" + v;   // formula injection से बचाव
  return v.slice(0, 500);
}
function upsert_(s, row) {
  const n = s.getLastRow();
  if (n > 1) {
    const ids = s.getRange(2, 1, n - 1, 2).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(row[0])) {
        if (ids[i][1] === PAID && row[1] !== PAID) return;   // रसीद वाली पंक्ति को आवेदन से न बदलें
        const old = s.getRange(i + 2, 1, 1, row.length).getValues()[0];
        KEEP.forEach(k => { const j = K.indexOf(k); if ((row[j] === '' || row[j] == null) && old[j] !== '') row[j] = old[j]; });
        s.getRange(i + 2, 1, 1, row.length).setValues([row]);
        return;
      }
    }
  }
  s.appendRow(row);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (typeof d.action === 'string' && d.action.indexOf('nilp_') === 0) return json_(nilp_(d));
    if (!d.appNo || !/^YKVM\/APP\//.test(d.appNo) || !d.name) return json_({ ok: false, error: 'invalid' });
    if (d.payId && !/^pay_[A-Za-z0-9]{6,}$/.test(d.payId)) return json_({ ok: false, error: 'payId' });
    d.status = d.payId ? PAID : APPLIED;
    const ad = String(d.aadhaar || '').replace(/\D/g, '');
    d.aadhaar = ad ? 'XXXX XXXX ' + ad.slice(-4) : '';   // पूरा आधार नंबर कभी दर्ज नहीं होता
    if (Array.isArray(d.files) && d.files.length) { const f = saveFiles_(d); d.photo = f.photo; d.docsUrl = f.folder; }
    const row = K.map(k => k === 'at' ? new Date() : (['fee', 'discount', 'amount'].indexOf(k) >= 0 ? (Number(d[k]) || 0) : clean_(d[k])));
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    upsert_(sheet_(ss, ALL), row);
    if (d.payId) upsert_(sheet_(ss, ('रसीद - ' + String(d.trade || 'अन्य')).replace(/[\[\]:*?\/\\]/g, ' ').slice(0, 90)), row);
    summary_(ss);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/** आवेदक की फोटो व पहचान पत्र संस्था के निजी Google Drive फ़ोल्डर में सहेजता है */
function saveFiles_(d) {
  const p = PropertiesService.getScriptProperties();
  let root = null;
  try { const id = p.getProperty('DOC_ROOT_ID'); if (id) root = DriveApp.getFolderById(id); } catch (e) { root = null; }
  if (!root) { root = DriveApp.createFolder(DOC_ROOT); p.setProperty('DOC_ROOT_ID', root.getId()); }
  const sub = root.createFolder(String(d.appNo).replace(/\//g, '-') + ' ' + String(d.name).slice(0, 60));
  const out = { photo: '', folder: sub.getUrl() };
  d.files.slice(0, 8).forEach(f => {
    const mime = f && f.mime === 'application/pdf' ? 'application/pdf' : 'image/jpeg';
    const bytes = Utilities.base64Decode(String((f && f.data) || ''));
    if (!bytes.length || bytes.length > 4 * 1024 * 1024) return;
    const label = String((f && f.label) || 'दस्तावेज़').replace(/[\\\/:*?"<>|]/g, ' ').slice(0, 40);
    const file = sub.createFile(Utilities.newBlob(bytes, mime, label + (mime === 'application/pdf' ? '.pdf' : '.jpg')));
    if (f.kind === 'photo') out.photo = file.getUrl();
  });
  return out;
}

/** केवल Admin: पोर्टल का "Google Sheet से रजिस्टर अपडेट करें" बटन यहीं से डेटा लेता है */
function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'nilp_verify') return json_(nilpVerify_(e.parameter.id));
  const key = PropertiesService.getScriptProperties().getProperty('READ_KEY');
  if (!key || !e || !e.parameter || e.parameter.key !== key) return json_({ ok: false, error: 'unauthorized' });
  const v = sheet_(SpreadsheetApp.getActiveSpreadsheet(), ALL).getDataRange().getValues();
  const rows = v.slice(1).map(r => {
    const o = {};
    K.forEach((k, i) => {
      let x = r[i];
      if (x instanceof Date) x = Utilities.formatDate(x, 'Asia/Kolkata', k === 'at' ? "yyyy-MM-dd'T'HH:mm:ss" : 'yyyy-MM-dd');
      if (typeof x === 'string' && x[0] === "'") x = x.slice(1);
      o[k] = x;
    });
    return o;
  });
  return json_({ ok: true, rows: rows });
}

function summary_(ss) {
  const a = sheet_(ss, ALL).getDataRange().getValues().slice(1), m = {};
  a.forEach(r => {
    const t = r[14] || 'अन्य';
    m[t] = m[t] || [0, 0, 0, 0, 0];
    m[t][0]++;
    if (r[1] === PAID) { m[t][1]++; m[t][2] += Number(r[18]) || 0; m[t][3] += Number(r[19]) || 0; m[t][4] += Number(r[20]) || 0; }
  });
  let s = ss.getSheetByName(SUM);
  if (!s) s = ss.insertSheet(SUM);
  s.clear();
  const rows = [['ट्रेड', 'कुल आवेदन', 'भुगतान व रसीद', 'कुल प्रशिक्षण राशि (₹)', 'कुल छूट (₹)', 'कुल प्राप्त राशि (₹)']];
  Object.keys(m).forEach(t => rows.push([t].concat(m[t])));
  const tot = ['कुल', 0, 0, 0, 0, 0];
  rows.slice(1).forEach(r => { for (let i = 1; i < 6; i++) tot[i] += r[i]; });
  rows.push(tot);
  s.getRange(1, 1, rows.length, 6).setValues(rows);
  s.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#e6efe9');
  s.getRange(rows.length, 1, 1, 6).setFontWeight('bold');
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* =====================================================================
 * CAI National Impact Leaders Program 2027
 * प्रायोजक: युवा कौशल विकास मण्डल (YKVM) · आयोजक: Collective Action India (CAI)
 * खाता (sign up / login), आवेदन, ID कार्ड, MOU ई-मेल, हस्ताक्षरित MOU अपलोड व सत्यापन।
 * पासवर्ड कभी सीधे नहीं रखा जाता — केवल नमक (salt) सहित हैश।
 * ===================================================================== */
const NILP = {
  users: 'CAI NILP - उपयोगकर्ता', apps: 'CAI NILP - आवेदन', folder: 'CAI NILP 2027 - प्रतिभागी दस्तावेज',
  prog: 'CAI National Impact Leaders Program 2027', from: '2027-01-01', to: '2027-12-31', fee: 120000, member: 1000,
  mailName: 'CAI NILP 2027 · Collective Action India'
};
/* ---- ई-मेल: सभी NILP ई-मेल कार्यक्रम के मेलबॉक्स से ----
 * Script Properties (Project Settings → Script properties):
 *   NILP_MAILBOX   = कार्यक्रम का ई-मेल (Reply-To व व्यवस्थापक सूचना), जैसे info@cai.ykvm.org
 *   NILP_RELAY_URL = yuvak22814@gmail.com खाते की "NILP Mail Relay" वेब ऐप URL
 *   NILP_RELAY_KEY = वही गुप्त कुंजी जो relay स्क्रिप्ट में KEY है
 * Relay सेट न हो तो ई-मेल इस स्क्रिप्ट के खाते से जाएगा (Reply-To फिर भी कार्यक्रम मेलबॉक्स)। */
function nilpMailbox_() { return PropertiesService.getScriptProperties().getProperty('NILP_MAILBOX') || 'yuvak22814@gmail.com'; }
function nilpSend_(m) {
  const p = PropertiesService.getScriptProperties();
  const url = p.getProperty('NILP_RELAY_URL'), key = p.getProperty('NILP_RELAY_KEY'), reply = nilpMailbox_();
  if (url && key) {
    const payload = { key: key, to: m.to, subject: m.subject, htmlBody: m.htmlBody, replyTo: reply, name: NILP.mailName,
      attachments: (m.attachments || []).map(b => ({ name: b.getName(), type: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) })) };
    const r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'text/plain', payload: JSON.stringify(payload), muteHttpExceptions: true, followRedirects: true });
    let j = {}; try { j = JSON.parse(r.getContentText()); } catch (e) {}
    if (!j.ok) throw new Error('mail relay: ' + (j.error || r.getResponseCode()));
    return;
  }
  MailApp.sendEmail({ to: m.to, subject: m.subject, htmlBody: m.htmlBody, attachments: m.attachments, name: NILP.mailName, replyTo: reply });
}
const NU_K = ['email','name','mobile','pwHash','salt','tokHash','tokExp','fails','lockUntil','resetHash','resetExp','createdAt'];
const NU_H = ['ई-मेल','नाम','मोबाइल','पासवर्ड हैश','सॉल्ट','टोकन हैश','टोकन समाप्ति','गलत प्रयास','लॉक समाप्ति','रीसेट कोड हैश','रीसेट समाप्ति','खाता बना'];
const NA_K = ['pid','status','email','name','designation','mobile','org','orgType','regNo','regDate','orgPan','darpan','address','district','state','pin','website','focus','payId','payDate','photoId','folder','idAt','mouSentAt','mouUrl','signedAt','signedUrl','certNo','certAt','createdAt','updatedAt'];
const NA_H = ['प्रतिभागी ID','स्थिति','ई-मेल','प्रतिनिधि का नाम','पद','मोबाइल','संस्था','संस्था का प्रकार','पंजीकरण संख्या','पंजीकरण तिथि','संस्था PAN','NGO दर्पण ID','पता','जिला','राज्य','पिन','वेबसाइट','कार्यक्षेत्र','Razorpay Payment ID (₹1,000)','भुगतान तिथि','फोटो फ़ाइल ID','दस्तावेज़ फ़ोल्डर','ID कार्ड जारी','MOU ई-मेल भेजा','MOU फ़ाइल','हस्ताक्षरित MOU अपलोड','हस्ताक्षरित MOU फ़ाइल','प्राधिकरण प्रमाण पत्र सं.','प्रमाण पत्र तिथि','आवेदन तिथि','अद्यतन'];
const NS = { id: 'आवेदन जमा · ID कार्ड जारी', mou: 'MOU ई-मेल पर भेजा गया', signed: 'हस्ताक्षरित MOU प्राप्त · प्रमाण पत्र जारी' };

function nilp_(d) {
  try {
    switch (d.action) {
      case 'nilp_signup': return nilpSignup_(d);
      case 'nilp_login': return nilpLogin_(d);
      case 'nilp_logout': { const a = nilpAuth_(d); if (a) { nilpSetU_(a, { tokHash: '', tokExp: '' }); } return { ok: true }; }
      case 'nilp_me': { const a = nilpAuth_(d); if (!a) return { ok: false, error: 'auth' }; return { ok: true, user: nilpPubU_(a.u), app: nilpPubA_(nilpFindA_(a.u.email), true) }; }
      case 'nilp_apply': return nilpApply_(d);
      case 'nilp_send_mou': return nilpSendMou_(d);
      case 'nilp_upload_signed': return nilpUploadSigned_(d);
      case 'nilp_forgot': return nilpForgot_(d);
      case 'nilp_reset': return nilpReset_(d);
    }
    return { ok: false, error: 'action' };
  } catch (err) { return { ok: false, error: 'server', detail: String(err).slice(0, 200) }; }
}

/* ---- sheets ---- */
function nilpSheet_(name, H) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.getRange(1, 1, 1, H.length).setValues([H]).setFontWeight('bold').setBackground('#e3edf7'); s.setFrozenRows(1); }
  return s;
}
function nilpRows_(s, K) {
  const n = s.getLastRow(); if (n < 2) return [];
  return s.getRange(2, 1, n - 1, K.length).getValues().map((r, i) => { const o = { _row: i + 2 }; K.forEach((k, j) => o[k] = r[j]); return o; });
}
function nilpWrite_(s, K, o) {
  const row = K.map(k => { const v = o[k]; return v instanceof Date ? v : (typeof v === 'number' ? v : clean_(v)); });
  if (o._row) s.getRange(o._row, 1, 1, K.length).setValues([row]); else { s.appendRow(row); o._row = s.getLastRow(); }
  return o;
}
function nilpUsers_() { return nilpSheet_(NILP.users, NU_H); }
function nilpAppsS_() { return nilpSheet_(NILP.apps, NA_H); }
function nilpFindU_(email) { email = String(email || '').trim().toLowerCase(); return nilpRows_(nilpUsers_(), NU_K).find(u => String(u.email).toLowerCase() === email) || null; }
function nilpFindA_(email) { email = String(email || '').trim().toLowerCase(); return nilpRows_(nilpAppsS_(), NA_K).find(a => String(a.email).toLowerCase() === email) || null; }
function nilpSetU_(a, patch) { Object.assign(a.u, patch); nilpWrite_(nilpUsers_(), NU_K, a.u); }

/* ---- crypto ---- */
function sha_(s) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8)); }
function pwHash_(pw, salt) { let h = sha_(salt + '|' + pw); for (let i = 0; i < 1500; i++) h = sha_(salt + h); return h; }
function rand_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); }
function now_() { return new Date().getTime(); }

/* ---- accounts ---- */
function nilpIssue_(u) { const t = rand_(); nilpWrite_(nilpUsers_(), NU_K, Object.assign(u, { tokHash: sha_(t), tokExp: now_() + 7 * 864e5 })); return t; }
function nilpPubU_(u) { return { email: u.email, name: u.name, mobile: String(u.mobile) }; }
function nilpAuth_(d) {
  const t = String(d.token || ''); if (t.length < 32) return null;
  const h = sha_(t), u = nilpRows_(nilpUsers_(), NU_K).find(x => x.tokHash && x.tokHash === h);
  if (!u || Number(u.tokExp) < now_()) return null;
  return { u: u };
}
function nilpSignup_(d) {
  const email = String(d.email || '').trim().toLowerCase(), name = String(d.name || '').trim(), mobile = String(d.mobile || '').trim(), pw = String(d.password || '');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, error: 'email' };
  if (!name) return { ok: false, error: 'name' };
  if (!/^[6-9]\d{9}$/.test(mobile)) return { ok: false, error: 'mobile' };
  if (pw.length < 8) return { ok: false, error: 'password' };
  if (nilpFindU_(email)) return { ok: false, error: 'exists' };
  const salt = rand_().slice(0, 24);
  const u = nilpWrite_(nilpUsers_(), NU_K, { email: email, name: name, mobile: mobile, pwHash: pwHash_(pw, salt), salt: salt, fails: 0, createdAt: new Date() });
  return { ok: true, token: nilpIssue_(u), user: nilpPubU_(u), app: null };
}
function nilpLogin_(d) {
  const u = nilpFindU_(d.email); const pw = String(d.password || '');
  if (!u) return { ok: false, error: 'login' };
  if (Number(u.lockUntil) > now_()) return { ok: false, error: 'locked', minutes: Math.ceil((Number(u.lockUntil) - now_()) / 60000) };
  if (pwHash_(pw, u.salt) !== u.pwHash) {
    const f = (Number(u.fails) || 0) + 1;
    nilpWrite_(nilpUsers_(), NU_K, Object.assign(u, f >= 5 ? { fails: 0, lockUntil: now_() + 15 * 60000 } : { fails: f }));
    return { ok: false, error: f >= 5 ? 'locked' : 'login', minutes: 15 };
  }
  u.fails = 0; u.lockUntil = '';
  const t = nilpIssue_(u);
  return { ok: true, token: t, user: nilpPubU_(u), app: nilpPubA_(nilpFindA_(u.email), true) };
}
function nilpForgot_(d) {
  const u = nilpFindU_(d.email);
  if (u && !(Number(u.resetExp) > now_() + 13 * 60000)) {   // हर 2 मिनट में एक से ज़्यादा कोड नहीं
    const code = String(Math.floor(100000 + Math.random() * 900000));
    nilpWrite_(nilpUsers_(), NU_K, Object.assign(u, { resetHash: sha_(u.salt + code), resetExp: now_() + 15 * 60000 }));
    nilpSend_({ to: u.email,
      subject: 'CAI NILP 2027 — पासवर्ड रीसेट कोड ' + code,
      htmlBody: 'नमस्ते ' + esc_(u.name) + ',<br><br>CAI National Impact Leaders Program पोर्टल का पासवर्ड बदलने का कोड: <b style="font-size:20px">' + code + '</b><br>यह कोड 15 मिनट तक मान्य है। अगर आपने यह नहीं माँगा था तो इस ई-मेल को अनदेखा करें।<br><br>Collective Action India · युवा कौशल विकास मण्डल' });
  }
  return { ok: true };
}
function nilpReset_(d) {
  const u = nilpFindU_(d.email), code = String(d.code || '').trim(), pw = String(d.password || '');
  if (!u || !u.resetHash || Number(u.resetExp) < now_() || sha_(u.salt + code) !== u.resetHash) return { ok: false, error: 'code' };
  if (pw.length < 8) return { ok: false, error: 'password' };
  const salt = rand_().slice(0, 24);
  Object.assign(u, { pwHash: pwHash_(pw, salt), salt: salt, resetHash: '', resetExp: '', fails: 0, lockUntil: '', tokHash: '', tokExp: '' });
  return { ok: true, token: nilpIssue_(u), user: nilpPubU_(u), app: nilpPubA_(nilpFindA_(u.email), true) };
}
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]); }

/* ---- application ---- */
function nilpDate_(v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Kolkata', 'yyyy-MM-dd') : String(v || ''); }
function nilpPubA_(a, withPhoto) {
  if (!a) return null;
  const o = {};
  NA_K.forEach(k => { if (['photoId', 'folder', 'mouUrl', 'signedUrl'].indexOf(k) < 0) o[k] = a[k] instanceof Date ? nilpDate_(a[k]) : (typeof a[k] === 'string' && a[k][0] === "'" ? a[k].slice(1) : a[k]); });
  o.stage = a.certNo ? 3 : (a.mouSentAt ? 2 : 1);
  o.program = { name: NILP.prog, from: NILP.from, to: NILP.to, fee: NILP.fee, member: NILP.member };
  if (withPhoto && a.photoId) { try { o.photo = Utilities.base64Encode(DriveApp.getFileById(a.photoId).getBlob().getBytes()); } catch (e) { o.photo = ''; } }
  return o;
}
function nilpFolder_(pid, org) {
  const p = PropertiesService.getScriptProperties();
  let root = null;
  try { const id = p.getProperty('NILP_ROOT_ID'); if (id) root = DriveApp.getFolderById(id); } catch (e) { root = null; }
  if (!root) { root = DriveApp.createFolder(NILP.folder); p.setProperty('NILP_ROOT_ID', root.getId()); }
  return root.createFolder(String(pid).replace(/\//g, '-') + ' ' + String(org).slice(0, 60));
}
function nilpApply_(d) {
  const a = nilpAuth_(d); if (!a) return { ok: false, error: 'auth' };
  if (nilpFindA_(a.u.email)) return { ok: false, error: 'exists' };
  const f = d.form || {}, req = ['name', 'designation', 'org', 'orgType', 'regNo', 'address', 'district', 'state', 'focus'];
  for (let i = 0; i < req.length; i++) if (!String(f[req[i]] || '').trim()) return { ok: false, error: 'field', field: req[i] };
  if (!/^[6-9]\d{9}$/.test(String(f.mobile || ''))) return { ok: false, error: 'mobile' };
  const payId = String(f.payId || '').trim();
  if (!/^pay_[A-Za-z0-9]{6,}$/.test(payId)) return { ok: false, error: 'payId' };
  const all = nilpRows_(nilpAppsS_(), NA_K);
  if (all.some(x => String(x.payId) === payId)) return { ok: false, error: 'payUsed' };
  if (f.orgPan && !/^[A-Z]{5}\d{4}[A-Z]$/.test(String(f.orgPan).toUpperCase())) return { ok: false, error: 'pan' };
  const photo = String(d.photo || ''); if (!photo || photo.length > 2.8e6) return { ok: false, error: 'photo' };
  const pid = 'CAI/NILP/2027/' + ('0000' + (all.length + 1)).slice(-4);
  const folder = nilpFolder_(pid, f.org);
  const pf = folder.createFile(Utilities.newBlob(Utilities.base64Decode(photo), 'image/jpeg', 'फोटो - ' + String(f.name).slice(0, 40) + '.jpg'));
  const o = { email: a.u.email, pid: pid, status: NS.id, photoId: pf.getId(), folder: folder.getUrl(), idAt: new Date(), createdAt: new Date(), updatedAt: new Date() };
  ['name', 'designation', 'mobile', 'org', 'orgType', 'regNo', 'regDate', 'orgPan', 'darpan', 'address', 'district', 'state', 'pin', 'website', 'focus', 'payId', 'payDate'].forEach(k => o[k] = String(f[k] || '').trim());
  o.orgPan = o.orgPan.toUpperCase(); o.payId = payId;
  nilpWrite_(nilpAppsS_(), NA_K, o);
  return { ok: true, app: nilpPubA_(o, true) };
}
function nilpPdf_(b64, max) {
  const bytes = Utilities.base64Decode(String(b64 || ''));
  if (bytes.length < 100 || bytes.length > max) return null;
  if (String.fromCharCode(bytes[0], bytes[1], bytes[2], bytes[3]) !== '%PDF') return null;
  return bytes;
}
function nilpSendMou_(d) {
  const a = nilpAuth_(d); if (!a) return { ok: false, error: 'auth' };
  const o = nilpFindA_(a.u.email); if (!o) return { ok: false, error: 'noapp' };
  const bytes = nilpPdf_(d.pdf, 8 * 1024 * 1024); if (!bytes) return { ok: false, error: 'pdf' };
  const folder = DriveApp.getFolderById(String(o.folder).split('/').pop().split('?')[0]);
  const name = 'MOU - ' + String(o.pid).replace(/\//g, '-') + '.pdf';
  const file = folder.createFile(Utilities.newBlob(bytes, 'application/pdf', name));
  nilpSend_({ to: o.email, subject: 'MOU — ' + NILP.prog + ' · ' + o.pid,
    htmlBody: 'नमस्ते ' + esc_(o.name) + ',<br><br><b>' + esc_(o.org) + '</b> के लिए ' + NILP.prog + ' (01 जनवरी 2027 – 31 दिसम्बर 2027) का भरा हुआ गैर-वित्तीय MOU संलग्न है।<br><br>' +
      '<b>आगे क्या करें:</b><ol><li>संलग्न PDF डाउनलोड करें।</li><li>प्रतिभागी संस्था के अधिकृत प्रतिनिधि अपने हस्ताक्षर एवं दिनांक दर्ज करें। MOU को प्रिंट करके हस्ताक्षर व स्कैन करें या स्वयं PDF पर सामान्य हस्ताक्षर करें। आधार OTP की आवश्यकता नहीं है।</li>' +
      '<li>हस्ताक्षरित PDF इसी ई-मेल का उत्तर देकर ' + esc_(nilpMailbox_()) + ' पर वापस भेजें।</li><li>वही हस्ताक्षरित PDF पोर्टल (training.ykvm.org → CAI NILP 2027 → लॉगिन) पर अपलोड करें — अपलोड होते ही आपका प्राधिकरण प्रमाण पत्र (Authorisation Certificate) डाउनलोड के लिए उपलब्ध हो जाएगा।</li><li>इसके बाद YKVM की ओर से प्रोग्राम डायरेक्टर दीपराज वर्मा (Deepraj Verma, Programme Director) और CAI की ओर से फाउन्डर एवं डायरेक्टर मनोज कुमार (Manoj Kumar, Founder &amp; Director) अपने-अपने स्थान पर सामान्य हस्ताक्षर एवं दिनांक दर्ज करेंगे और तीनों पक्षों द्वारा हस्ताक्षरित अंतिम MOU आपको ई-मेल से भेजा जाएगा।</li></ol>' +
      'प्रतिभागी ID: <b>' + esc_(o.pid) + '</b><br><br>Collective Action India (आयोजक) · युवा कौशल विकास मण्डल (प्रायोजक)',
    attachments: [Utilities.newBlob(bytes, 'application/pdf', name)] });
  Object.assign(o, { status: NS.mou, mouSentAt: new Date(), mouUrl: file.getUrl(), updatedAt: new Date() });
  nilpWrite_(nilpAppsS_(), NA_K, o);
  return { ok: true, app: nilpPubA_(o, false) };
}
function nilpUploadSigned_(d) {
  const a = nilpAuth_(d); if (!a) return { ok: false, error: 'auth' };
  const o = nilpFindA_(a.u.email); if (!o) return { ok: false, error: 'noapp' };
  if (!o.mouSentAt) return { ok: false, error: 'nomou' };
  const bytes = nilpPdf_(d.pdf, 10 * 1024 * 1024); if (!bytes) return { ok: false, error: 'pdf' };
  const folder = DriveApp.getFolderById(String(o.folder).split('/').pop().split('?')[0]);
  const file = folder.createFile(Utilities.newBlob(bytes, 'application/pdf', 'हस्ताक्षरित MOU - ' + String(o.pid).replace(/\//g, '-') + '.pdf'));
  if (!o.certNo) {
    const n = nilpRows_(nilpAppsS_(), NA_K).filter(x => x.certNo).length + 1;
    o.certNo = 'CAI/NILP/AUTH/2027/' + ('0000' + n).slice(-4); o.certAt = new Date();
  }
  Object.assign(o, { status: NS.signed, signedAt: new Date(), signedUrl: file.getUrl(), updatedAt: new Date() });
  nilpWrite_(nilpAppsS_(), NA_K, o);
  try { nilpSend_({ to: nilpMailbox_(), subject: 'CAI NILP: हस्ताक्षरित MOU प्राप्त — ' + o.pid + ' · ' + o.org, htmlBody: esc_(o.org) + ' (' + esc_(o.name) + ') ने हस्ताक्षरित MOU अपलोड किया। अब YKVM (दीपराज वर्मा, Programme Director) व CAI (मनोज कुमार, Founder &amp; Director) के सामान्य हस्ताक्षर एवं दिनांक दर्ज कर तीनों पक्षों द्वारा हस्ताक्षरित अंतिम MOU ' + esc_(o.email) + ' पर भेजें।<br>फ़ाइल: ' + file.getUrl() + '<br>प्रमाण पत्र सं.: ' + o.certNo }); } catch (e) {}
  return { ok: true, app: nilpPubA_(o, false) };
}
function nilpVerify_(id) {
  id = String(id || '').trim().toUpperCase(); if (id.length < 10) return { ok: false };
  const o = nilpRows_(nilpAppsS_(), NA_K).find(x => String(x.pid).toUpperCase() === id || String(x.certNo).toUpperCase() === id);
  if (!o) return { ok: false };
  return { ok: true, pid: o.pid, certNo: o.certNo || '', name: o.name, designation: o.designation, org: o.org, district: o.district, state: o.state,
    status: o.status, signed: !!o.certNo, certAt: nilpDate_(o.certAt), program: NILP.prog, from: NILP.from, to: NILP.to };
}
