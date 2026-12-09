/**
 * Edmonton Arts Space Finder: venue self-verification (approve-first).
 *
 * Flow: venue opens its invite link -> fills the Verify form on the site ->
 * this script logs it in the "Submissions" sheet and emails you Approve / Reject
 * buttons -> Approve writes the changes into data/venues.json on GitHub with a
 * dated "verified" stamp -> GitHub Pages updates the live map in about a minute.
 *
 * Setup is in apps-script/SETUP.md.
 */
const REPO = 'MATERIAAURELIA/edmonton-arts-space-finder';
const BRANCH = 'main';
const SITE_URL = 'https://materiaaurelia.github.io/edmonton-arts-space-finder/';
const TZ = 'America/Edmonton';
const THANK_VENUE = true;            // send the venue a short "received, we'll review" email
const SUB_HEAD = ['Received', 'Venue ID', 'Venue', 'Contact name', 'Role', 'Contact email', 'Phone', 'Changes', 'Anything else', 'Status', 'Decided', 'Payload'];
const LINK_HEAD = ['Venue ID', 'Venue', 'Email (public listing)', 'Invite link', 'Draft made'];

// ---------- menu & setup ----------
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Venue verify')
    .addItem('1. Set up (run once)', 'setup')
    .addItem('Make invite links', 'makeLinks')
    .addItem('Make Gmail drafts for invites (does not send)', 'makeDrafts')
    .addItem('Show admin key', 'showAdminKey')
    .addToUi();
}

function setup() {
  const ui = SpreadsheetApp.getUi(), P = PropertiesService.getScriptProperties();
  if (!P.getProperty('SECRET')) P.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  if (!P.getProperty('ADMIN_KEY')) P.setProperty('ADMIN_KEY', Utilities.getUuid().replace(/-/g, '').slice(0, 20));
  P.setProperty('ADMIN_EMAIL', Session.getEffectiveUser().getEmail());
  const r = ui.prompt('GitHub token', 'Paste the fine-grained GitHub token (Contents: read and write, this repo only). Leave blank to keep the current one.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() === ui.Button.OK && r.getResponseText().trim()) P.setProperty('GITHUB_TOKEN', r.getResponseText().trim());
  sheet_('Submissions', SUB_HEAD); sheet_('Links', LINK_HEAD);
  getFile_('data/venues.json'); // fails loudly if the token is wrong
  ui.alert('Set up done.\n\nApproval emails go to ' + P.getProperty('ADMIN_EMAIL') + '.\nNext: Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone), then send Claude the web app URL.');
}

function showAdminKey() {
  SpreadsheetApp.getUi().alert('Admin key (for "Save for everyone" in the Back end colour editor):\n\n' + PropertiesService.getScriptProperties().getProperty('ADMIN_KEY'));
}

// ---------- invites ----------
function tokenFor_(id) {
  const sig = Utilities.computeHmacSha256Signature('venue:' + id, PropertiesService.getScriptProperties().getProperty('SECRET'));
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '').slice(0, 22);
}
function sigFor_(what) {
  const sig = Utilities.computeHmacSha256Signature(what, PropertiesService.getScriptProperties().getProperty('SECRET'));
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '').slice(0, 22);
}
function inviteLink_(id) { return SITE_URL + '#verify/' + encodeURIComponent(id) + '/' + tokenFor_(id); }

function makeLinks() {
  const data = getFile_('data/venues.json').json, sh = sheet_('Links', LINK_HEAD);
  const have = {}; sh.getDataRange().getValues().slice(1).forEach(r => have[r[0]] = r[4]);
  const rows = data.venues.map(v => [v.id, v.name, v.contact_email || '', inviteLink_(v.id), have[v.id] || '']);
  sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), LINK_HEAD.length).clearContent();
  sh.getRange(2, 1, rows.length, LINK_HEAD.length).setValues(rows);
  SpreadsheetApp.getUi().alert(rows.length + ' invite links made. ' + rows.filter(r => r[2]).length + ' venues have a public email.');
}

// Creates DRAFTS only. You review and send them from Gmail.
function makeDrafts() {
  const sh = sheet_('Links', LINK_HEAD), vals = sh.getDataRange().getValues();
  let n = 0;
  for (let i = 1; i < vals.length; i++) {
    const [id, name, email, link, done] = vals[i];
    if (!email || done || !link) continue;
    GmailApp.createDraft(email, 'Is your listing on Edmonton Arts Space Finder correct?', '', { htmlBody: inviteHtml_(name, link) });
    sh.getRange(i + 1, 5).setValue(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'));
    if (++n >= 40) break; // keep each batch small; run again for more
  }
  SpreadsheetApp.getUi().alert(n + ' drafts created in Gmail. Nothing was sent.');
}

function inviteHtml_(name, link) {
  return '<p>Hello,</p>' +
    '<p><b>' + esc_(name) + '</b> is listed on <a href="' + SITE_URL + '">Edmonton Arts Space Finder</a>, a free public map that helps local artists find space to rent: rehearsal rooms, halls, studios and stages.</p>' +
    '<p>We gathered your details from public sources, so some may be out of date. Could you take two minutes to check them? Once you confirm, your listing gets a <b>✓ Verified by the venue</b> badge with the date.</p>' +
    '<p><a href="' + link + '" style="display:inline-block;background:#2F6F5E;color:#fff;padding:12px 18px;border-radius:10px;text-decoration:none;font-weight:bold">Check my listing</a></p>' +
    '<p>This link is just for your venue. There is no cost and no account to create. If you would rather not be listed, just reply and let us know.</p>' +
    '<p>Thank you!<br>Marcus</p>';
}

// ---------- receive ----------
function doPost(e) {
  let P;
  try { P = JSON.parse(e.postData.contents); } catch (x) { return out_('bad request'); }
  const props = PropertiesService.getScriptProperties();
  if (P.type === 'colours') {
    if (!P.key || P.key !== props.getProperty('ADMIN_KEY')) return out_('forbidden');
    const c = {}; Object.keys(P.colours || {}).slice(0, 40).forEach(k => { if (/^#[0-9a-f]{6}$/i.test(P.colours[k])) c[String(k).slice(0, 40)] = P.colours[k]; });
    const f = getFile_('data/colours.json');
    putFile_('data/colours.json', JSON.stringify(c, null, 1), f.sha, 'Update keyword colours from Back end');
    return out_('ok');
  }
  if (P.type !== 'verify' || !P.id || P.token !== tokenFor_(P.id)) return out_('invalid link');
  P = clean_(P);
  const live = getFile_('data/venues.json').json;
  const res = applySubmission(JSON.parse(JSON.stringify(live)), P, today_());
  if (!res.ok) return out_(res.error);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  const sh = sheet_('Submissions', SUB_HEAD);
  sh.appendRow([new Date(), P.id, res.venueName, P.contact.name, P.contact.role, P.contact.email, P.contact.phone, res.changes.join('\n') || 'No changes (confirmed as correct)', P.extra, 'Pending', '', JSON.stringify(P)]);
  const row = sh.getLastRow(); lock.releaseLock();
  const url = ScriptApp.getService().getUrl();
  const btn = (a, label, col) => '<a href="' + url + '?a=' + a + '&r=' + row + '&s=' + sigFor_(a + ':' + row) + '" style="display:inline-block;background:' + col + ';color:#fff;padding:10px 16px;border-radius:8px;text-decoration:none;font-weight:bold;margin-right:8px">' + label + '</a>';
  MailApp.sendEmail({
    to: props.getProperty('ADMIN_EMAIL'),
    subject: 'Venue verification to review: ' + res.venueName,
    htmlBody: '<p><b>' + esc_(res.venueName) + '</b> submitted their listing.</p>' +
      '<p>From: ' + esc_(P.contact.name) + ' (' + esc_(P.contact.role) + '), ' + esc_(P.contact.email) + (P.contact.phone ? ', ' + esc_(P.contact.phone) : '') + '</p>' +
      '<p><b>Changes</b></p><ul>' + (res.changes.length ? res.changes.map(c => '<li>' + esc_(c) + '</li>').join('') : '<li>None: they confirmed the listing as correct</li>') + '</ul>' +
      (P.extra ? '<p><b>Anything else:</b> ' + esc_(P.extra) + '<br><i>(not applied automatically; add by hand if wanted)</i></p>' : '') +
      '<p>' + btn('approve', 'Approve and publish', '#2F6F5E') + btn('reject', 'Reject', '#9B2C2C') + '</p>' +
      '<p style="color:#666;font-size:12px">Row ' + row + ' in the Submissions sheet. Check the email matches the venue before approving.</p>'
  });
  if (THANK_VENUE) MailApp.sendEmail(P.contact.email, 'Thanks for checking your listing: ' + res.venueName,
    'Thank you! We received the details for ' + res.venueName + '. Once a person has reviewed them, usually within a few days, your listing on ' + SITE_URL + ' will show the "Verified by the venue" badge.\n\nMarcus');
  return out_('ok');
}

// ---------- approve / reject ----------
function doGet(e) {
  const a = e.parameter.a, row = +e.parameter.r;
  if (!/^(approve|reject)$/.test(a || '') || !row || e.parameter.s !== sigFor_(a + ':' + row)) return page_('Link not valid', 'This approval link is not valid.');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = sheet_('Submissions', SUB_HEAD), r = sh.getRange(row, 1, 1, SUB_HEAD.length).getValues()[0];
    const status = r[9], P = JSON.parse(r[11] || '{}');
    if (status !== 'Pending') return page_('Already done', 'This submission is already marked <b>' + esc_(status) + '</b>.');
    if (a === 'reject') {
      sh.getRange(row, 10, 1, 2).setValues([['Rejected', new Date()]]);
      return page_('Rejected', esc_(r[2]) + ' was not published. If you want to follow up, their email is ' + esc_(r[5]) + '.');
    }
    const f = getFile_('data/venues.json');
    const res = applySubmission(f.json, P, today_());
    if (!res.ok) return page_('Could not apply', esc_(res.error));
    putFile_('data/venues.json', JSON.stringify(f.json), f.sha, 'Venue-verified: ' + res.venueName + ' (' + today_() + ')');
    sh.getRange(row, 10, 1, 2).setValues([['Approved', new Date()]]);
    return page_('Published', '<b>' + esc_(res.venueName) + '</b> is now marked <b>Verified by the venue · ' + today_() + '</b>. The live map updates in about a minute.<br><br><a href="' + SITE_URL + '">Open the map</a>');
  } finally { lock.releaseLock(); }
}

// ---------- pure logic (tested locally) ----------
function applySubmission(data, P, date) {
  const v = (data.venues || []).find(x => x.id === P.id);
  if (!v) return { ok: false, error: 'Venue ' + P.id + ' is no longer on the map.' };
  const changes = [], set = (obj, key, val, label) => {
    const old = obj[key] == null ? '' : (Array.isArray(obj[key]) ? obj[key].join(', ') : String(obj[key]));
    const nw = val == null ? '' : (Array.isArray(val) ? val.join(', ') : String(val));
    if (old !== nw) { changes.push(label + ': "' + (old || 'blank') + '" → "' + (nw || 'blank') + '"'); }
    obj[key] = (val === '' || (Array.isArray(val) && !val.length)) ? (Array.isArray(val) ? [] : null) : val;
  };
  const vn = P.venue || {};
  if (vn.name) set(v, 'name', vn.name, 'Venue name');
  if (vn.address) set(v, 'address', vn.address, 'Address');
  let booking = (vn.booking_url || '').trim();
  if (booking && /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(booking)) booking = 'mailto:' + booking;
  else if (booking && !/^https?:\/\//i.test(booking)) booking = /\./.test(booking) ? 'https://' + booking : '';
  const keep = [];
  v.spaces.forEach((s, i) => {
    const u = (P.spaces || []).find(x => x.i === i);
    if (!u) { keep.push(s); return; }
    const L = (s.space || 'Space ' + (i + 1)) + ' – ';
    if (u.removed) { changes.push(L + 'REMOVED (no longer available)'); return; }
    if (u.space) set(s, 'space', u.space, L + 'name');
    set(s, 'rate', u.rate, L + 'rate');
    set(s, 'capacity', u.capacity, L + 'fits');
    let acc = s.accessibility;
    if (u.access && u.access !== 'Not sure' && (u.access !== accPick_(acc) || u.access_notes)) acc = u.access + (u.access_notes ? ' – ' + u.access_notes : '');
    else if (u.access_notes) acc = u.access_notes;
    set(s, 'accessibility', acc, L + 'access');
    set(s, 'art_forms', Array.from(new Set(u.art_forms || [])), L + 'good for');
    if (!!s.drop_in !== !!u.drop_in) changes.push(L + 'drop-in: ' + (u.drop_in ? 'yes' : 'no'));
    s.drop_in = !!u.drop_in;
    set(s, 'notes', u.notes, L + 'notes');
    if (booking) set(s, 'booking_url', booking, L + 'booking link');
    s.status = 'verified'; s.verified_on = date; s.confidence = 'high';
    s.missing = ['rate', 'capacity', 'accessibility'].filter(k => !s[k]);
    keep.push(s);
  });
  if (!keep.length) return { ok: false, error: 'The venue marked every space as unavailable. Remove it by hand if that is right.' };
  v.spaces = keep; v.verified_on = date;
  return { ok: true, venueName: v.name, changes: changes };
}

// Mirrors accPick() in index.html, so an unchanged answer keeps the original wording.
function accPick_(a) {
  a = a || '';
  if (/^partly/i.test(a)) return 'Partly step-free';
  if (/stairs only|^not wheel|^stairs/i.test(a)) return 'Stairs only';
  if (/accessible|step-free/i.test(a) && !/^not |stairs only|^partly/i.test(a)) return 'Step-free';
  return 'Not sure';
}

function clean_(P) {
  const t = (x, n) => String(x == null ? '' : x).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n || 300);
  return {
    type: 'verify', id: t(P.id, 60), token: P.token,
    venue: { name: t((P.venue || {}).name, 120), address: t((P.venue || {}).address, 200), booking_url: t((P.venue || {}).booking_url, 300) },
    spaces: (P.spaces || []).slice(0, 30).map(s => ({ i: +s.i, space: t(s.space, 120), rate: t(s.rate, 200), capacity: t(s.capacity, 80), access: t(s.access, 40), access_notes: t(s.access_notes, 200), art_forms: (s.art_forms || []).slice(0, 12).map(x => t(x, 30)), drop_in: !!s.drop_in, notes: t(s.notes, 600), removed: !!s.removed })),
    extra: t(P.extra, 1500),
    contact: { name: t((P.contact || {}).name, 100), role: t((P.contact || {}).role, 100), email: t((P.contact || {}).email, 150), phone: t((P.contact || {}).phone, 40) },
    submitted_at: t(P.submitted_at, 40)
  };
}

// ---------- GitHub ----------
function gh_(path, opt) {
  const r = UrlFetchApp.fetch('https://api.github.com/repos/' + REPO + '/contents/' + path + (opt ? '' : '?ref=' + BRANCH), Object.assign({
    headers: { Authorization: 'Bearer ' + PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN'), Accept: 'application/vnd.github+json' },
    muteHttpExceptions: true
  }, opt || {}));
  return r;
}
function getFile_(path) {
  const r = gh_(path);
  if (r.getResponseCode() === 404) return { json: {}, sha: null };
  if (r.getResponseCode() !== 200) throw new Error('GitHub read failed (' + r.getResponseCode() + '): ' + r.getContentText().slice(0, 200));
  const j = JSON.parse(r.getContentText());
  const text = Utilities.newBlob(Utilities.base64Decode(j.content.replace(/\n/g, ''))).getDataAsString('UTF-8');
  return { json: JSON.parse(text), sha: j.sha };
}
function putFile_(path, text, sha, message) {
  const body = { message: message, branch: BRANCH, content: Utilities.base64Encode(Utilities.newBlob(text, 'application/json').getBytes()) };
  if (sha) body.sha = sha;
  const r = gh_(path, { method: 'put', contentType: 'application/json', payload: JSON.stringify(body) });
  if (r.getResponseCode() >= 300) throw new Error('GitHub write failed (' + r.getResponseCode() + '): ' + r.getContentText().slice(0, 200));
}

// ---------- helpers ----------
function sheet_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); sh.getRange(1, 1, 1, head.length).setFontWeight('bold'); }
  return sh;
}
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function esc_(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function out_(t) { return ContentService.createTextOutput(t); }
function page_(title, html) {
  return HtmlService.createHtmlOutput('<div style="font:16px system-ui;max-width:520px;margin:40px auto;padding:0 16px"><h2>' + esc_(title) + '</h2><p>' + html + '</p></div>').setTitle(title);
}
