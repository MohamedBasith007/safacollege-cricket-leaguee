/* College Union Cricket League - server. Paste as Code.gs. Names ending in _ are private. */
var HEADERS = ['Entry ID','Date','Team','Department','Manager','Phone','Email','Captain','Players','Payment ref (UTR)','Screenshot ID','Status','Manager class','Manager semester'];

function resetAdminPassword() {
  PropertiesService.getScriptProperties().setProperty('PASSWORD', 'basith');
  Logger.log('Admin password updated successfully.');
}

function setup() {
  var p = PropertiesService.getScriptProperties();
  if (p.getProperty('PASSWORD')) return; // Existing installations are not reset.
  var ss = SpreadsheetApp.create('Cricket League Entries');
  var sh = ss.getSheets()[0].setName('Teams');
  sh.appendRow(HEADERS);
  sh.setFrozenRows(1);
  var folder = DriveApp.createFolder('Cricket League Files');
  var password = Utilities.getUuid().slice(0, 8);
  p.setProperties({
    PASSWORD: password,
    SHEET_ID: ss.getId(),
    FOLDER_ID: folder.getId(),
    SETTINGS: JSON.stringify({
      title: 'College Union Cricket League',
      college: 'Your College Name',
      fee: '1200',
      matchDate: 'To be announced',
      lastDate: '',
      venue: 'College Ground',
      upiId: 'YOUR_UPI_ID',
      contact: '+91 95622 76422',
      maxTeams: '16',
      open: 'yes',
      rules: 'Register your team first. Pay the entry fee of Rs.1200 after registration. Send the payment screenshot to WhatsApp +91 95622 76422. Registration remains Pending until payment is verified.',
      logo: '',
      qr: '',
      gallery: []
    })
  });
  Logger.log('ADMIN PASSWORD: ' + password);
  Logger.log('Entries sheet: ' + ss.getUrl());
}

// Run this ONCE after replacing Code.gs in an already-created project.
function updateLeagueSettings() {
  update_(function (s) {
    s.title = 'College Union Cricket League';
    s.fee = '1200';
    s.upiId = 'YOUR_UPI_ID'; // Replace with your actual UPI ID.
    s.contact = '+91 95622 76422';
    s.maxTeams = '16';
    s.open = 'yes';
    s.rules = 'Register your team first. Pay the entry fee of Rs.1200 after registration. Send the payment screenshot to WhatsApp +91 95622 76422. Registration remains Pending until payment is verified.';
  });
  Logger.log('League settings updated successfully.');
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Cricket League Registration')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- public ---------- */
function getSite() {
  var s = settings_();
  s.teams = rows_().filter(function (r) { return r[11] !== 'Rejected'; })
    .map(function (r) { return { team: String(r[2]), department: String(r[3]), status: String(r[11]) }; });
  return s;
}

// Only website pictures can be fetched here, never payment screenshots.
function getImage(id) {
  var s = settings_();
  if (!id || [s.logo, s.qr].concat(s.gallery).indexOf(id) < 0) return '';
  return dataUrl_(id);
}

// Registration is submitted first. Payment is verified manually by the organisers.
function register(f) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    f = f || {};
    var s = settings_();
    if (s.open !== 'yes') fail_('Registration is closed.');
    if (s.lastDate && Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd') > s.lastDate) fail_('The last date is over.');

    var team = text_(f.team, 60);
    var dept = text_(f.department, 60);
    var manager = text_(f.manager, 60);
    var phone = text_(f.phone, 10);
    var email = text_(f.email, 80);
    var cls = text_(f.cls, 40);
    var sem = text_(f.sem, 2);

    if (!team || !dept || !manager || !cls || !sem) fail_('Fill in all required fields.');
    if (!/^[6-9]\d{9}$/.test(phone)) fail_('Enter a 10 digit mobile number.');

    var players = [];
    (f.players || []).slice(0, 16).forEach(function (p) {
      var n = text_(p.name, 60);
      var d = text_(p.dept, 40);
      var m = text_(p.sem, 2);
      if (!n && !d && !m) return;
      if (!n) fail_('A player has a department or semester but no name.');
      players.push((players.length + 1) + '. ' + n + (d ? ' - ' + d : '') + (m ? ' - Sem ' + m : ''));
    });

    var active = rows_().filter(function (r) { return r[11] !== 'Rejected'; });
    if (active.length >= Number(s.maxTeams)) fail_('All team slots are full.');
    active.forEach(function (r) {
      if (String(r[2]).toLowerCase() === team.toLowerCase()) fail_('This team name is already registered.');
    });

    var id = 'CL-' + Utilities.getUuid().slice(0, 6).toUpperCase();
    // Keep the old UTR and Screenshot columns blank for compatibility with existing sheets.
    sheet_().appendRow([
      id, new Date(), safe_(team), safe_(dept), safe_(manager), "'" + phone,
      safe_(email), '', players.join('\n'), '', '', 'Pending', safe_(cls), sem
    ]);
    sheet_().getRange(1, 13).setValue('Manager class');
    sheet_().getRange(1, 14).setValue('Manager semester');
    return id;
  } finally {
    lock.releaseLock();
  }
}

/* ---------- admin (every call checks the password) ---------- */
function adminData(pw) {
  check_(pw);
  return {
    sheetUrl: SpreadsheetApp.openById(prop_('SHEET_ID')).getUrl(),
    settings: settings_(),
    entries: rows_().map(function (r) {
      return {
        id: String(r[0]), team: String(r[2]), department: String(r[3]), manager: String(r[4]),
        phone: String(r[5]), email: String(r[6]), cls: String(r[12] || ''), sem: String(r[13] || ''),
        players: String(r[8]), utr: String(r[9]), shot: String(r[10]), status: String(r[11])
      };
    })
  };
}

function saveSettings(pw, changes) {
  check_(pw);
  return update_(function (s) {
    ['title','college','fee','matchDate','lastDate','venue','upiId','contact','maxTeams','open','rules']
      .forEach(function (k) { if (k in changes) s[k] = String(changes[k]).slice(0, 2000); });
  });
}

function uploadImage(pw, kind, data) {
  check_(pw);
  if (['logo','qr','gallery'].indexOf(kind) < 0) fail_('Unknown picture type.');
  if (kind === 'gallery' && settings_().gallery.length >= 12) fail_('Maximum 12 photos. Delete one first.');
  var id = saveImage_(data, kind);
  return update_(function (s) { if (kind === 'gallery') s.gallery.push(id); else s[kind] = id; });
}

function deletePhoto(pw, id) {
  check_(pw);
  return update_(function (s) { s.gallery = s.gallery.filter(function (x) { return x !== id; }); });
}

function setStatus(pw, entryId, status) {
  check_(pw);
  if (['Pending','Approved','Rejected'].indexOf(status) < 0) fail_('Unknown status.');
  var values = sheet_().getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (values[i][0] === entryId) {
      sheet_().getRange(i + 1, 12).setValue(status);
      return true;
    }
  }
  fail_('Entry not found.');
}

// Kept for older registrations that already have a screenshot.
function getScreenshot(pw, id) {
  check_(pw);
  if (!id || !rows_().some(function (r) { return r[10] === id; })) fail_('Not found.');
  return dataUrl_(id);
}

function changePassword(pw, next) {
  check_(pw);
  if (String(next).length < 8) fail_('Use at least 8 characters.');
  PropertiesService.getScriptProperties().setProperty('PASSWORD', String(next));
  return true;
}

/* ---------- private ---------- */
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function settings_() { return JSON.parse(prop_('SETTINGS')); }
function sheet_() { return SpreadsheetApp.openById(prop_('SHEET_ID')).getSheetByName('Teams'); }
function rows_() { return sheet_().getDataRange().getValues().slice(1); }
function fail_(m) { throw new Error(m); }
function text_(v, n) { return String(v || '').trim().slice(0, n); }
function safe_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; } // stop spreadsheet formulas

function update_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var s = settings_();
    fn(s);
    PropertiesService.getScriptProperties().setProperty('SETTINGS', JSON.stringify(s));
    return s;
  } finally {
    lock.releaseLock();
  }
}

function check_(pw) {
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('fails') || 0);
  if (fails >= 10) fail_('Too many wrong passwords. Wait 10 minutes.');
  if (!pw || pw !== prop_('PASSWORD')) {
    cache.put('fails', String(fails + 1), 600);
    fail_('Wrong password.');
  }
}

function saveImage_(data, name) {
  var m = /^data:(image\/(png|jpeg));base64,(.+)$/.exec(String(data || ''));
  if (!m || m[3].length > 3000000) fail_('Attach a PNG or JPG picture (under 2 MB).');
  var blob = Utilities.newBlob(Utilities.base64Decode(m[3]), m[1], name);
  return DriveApp.getFolderById(prop_('FOLDER_ID')).createFile(blob).getId();
}

function dataUrl_(id) {
  var b = DriveApp.getFileById(id).getBlob();
  return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
}
