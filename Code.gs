/* Google Apps Script for the Remembering David page.
   Setup steps are in README.md. The passcode is NOT in this file:
   it lives in Project Settings > Script properties, as PASSCODE. */

var TABS = {
  story: { name: 'Memorial Stories', head: ['id', 'date', 'name', 'relation', 'story', 'approved', 'file', 'family', 'order'] },
  photo: { name: 'Memorial Photos', head: ['id', 'caption', 'file'] },
  obit: { name: 'Memorial Obituary', head: ['field', 'value'] }
};
var OBIT = {
  name: 'David Anthony Tyler III', born: 'August 29, 1944', passed: '', line: '', service: '', photo: '',
  obit: 'David Anthony Tyler III was born on August 29, 1944.\n\nHe is survived by his loving wife, Barbara Tyler, and his two sons, David Tyler and Jesse Tyler.'
};
var LIMITS = { name: 120, born: 60, passed: 60, line: 200, obit: 20000, service: 3000 };
var MAX_WAITING = 300;

/* Run this once from the editor. It creates the sheet, its tabs and the photo folder. */
function setup() {
  tab_('story'); tab_('photo'); tab_('obit'); folder_();
  Logger.log('Your Sheet: ' + book_().getUrl());
  Logger.log('New stories will be emailed to ' + Session.getEffectiveUser().getEmail());
  if (!prop_('PASSCODE')) { throw new Error('Almost done: add PASSCODE under Project Settings > Script properties.'); }
}

function doGet(e) {
  return reply_(function () {
    var id = e && e.parameter && e.parameter.photo, row;
    if (id) {
      if (id === 'main') { return picture_(obit_().photo); }
      row = find_('photo', id) || find_('story', id);
      if (!row || (row.approved !== undefined && row.approved !== 'yes')) { throw new Error('Photo not found.'); }
      return picture_(row.file);
    }
    return {
      ok: true, obituary: obit_(), photos: photos_(),
      stories: rows_('story').filter(function (s) { return s.approved === 'yes'; }).reverse().map(function (s, i) { s.n = i; return s; }).sort(function (a, b) {
        return rank_(a) - rank_(b) || a.n - b.n;
      }).map(function (s) {
        return { id: s.id, name: s.name, relation: s.relation, story: s.story, date: s.date, photo: !!s.file, family: s.family === 'yes' };
      })
    };
  });
}

function doPost(e) {
  return reply_(function () {
    var b = JSON.parse(e.postData.contents), act, lock;
    if (b.action === 'submit') { act = submit_; }
    else {
      act = Object.prototype.hasOwnProperty.call(FAMILY, b.action) && FAMILY[b.action];
      if (!act) { throw new Error('Unknown request.'); }
      var no = refuse_(b.pass);
      if (no) { return { ok: false, auth: true, error: no }; }
    }
    if (b.action === 'list' || b.action === 'photo') { return act(b); }
    lock = LockService.getScriptLock();
    if (!lock.tryLock(25000)) { throw new Error('The page is busy. Please try again.'); }
    try { var r = act(b); SpreadsheetApp.flush(); return r; } finally { lock.releaseLock(); }
  });
}

/* ---- what visitors can do ---- */
function submit_(b) {
  if (b.website) { return { ok: true }; }
  var name = clean_(b.name, 80), story = clean_(b.story, 5000), id = id_(b.id);
  if (!name || !story) { throw new Error('Please add your name and your story.'); }
  if (find_('story', id)) { return { ok: true }; }
  if (rows_('story').filter(function (s) { return s.approved !== 'yes'; }).length >= MAX_WAITING) {
    throw new Error('Too many stories are waiting to be read. Please try again later.');
  }
  add_('story', {
    id: id, date: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMMM d, yyyy'),
    name: name, relation: clean_(b.relation, 100), story: story, approved: 'no', file: b.photo ? keep_(b.photo, 'story-' + id) : ''
  });
  try {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'New story about Dad from ' + name.replace(/\s+/g, ' '),
      name + ' wrote:\n\n' + story + (b.photo ? '\n\n(They added a photo.)' : '') +
      '\n\nIt is waiting for your approval. Press the cog at the top right of the page to read it there.');
  } catch (err) { console.error(err); }
  return { ok: true };
}

/* ---- what the family can do, once the passcode is right ---- */
var FAMILY = {
  list: function () {
    return {
      ok: true, obituary: obit_(), photos: photos_(),
      stories: rows_('story').reverse().map(function (s) {
        return { id: s.id, name: s.name, relation: s.relation, story: s.story, date: s.date, approved: s.approved === 'yes', photoId: s.file, family: s.family === 'yes', order: order_(s.order) };
      })
    };
  },
  photo: function (b) { return picture_(need_('story', b.id).file); },
  saveStory: function (b) {
    var s = need_('story', b.id), name = clean_(b.name, 80), story = clean_(b.story, 20000);
    if (!name || !story) { throw new Error('A story needs a name and some words.'); }
    s.name = name; s.relation = clean_(b.relation, 100); s.story = story; s.approved = b.approved === true ? 'yes' : 'no';
    /* An older copy of the page does not send these, so they are left alone. */
    if (b.family !== undefined) { s.family = b.family === true ? 'yes' : ''; s.order = b.family === true ? order_(b.order) : ''; }
    var old = s.file;
    if (b.photo) { s.file = keep_(b.photo, 'story-' + s.id); } else if (b.removePhoto) { s.file = ''; }
    tab_('story').getRange(1, 1, 1, TABS.story.head.length).setValues([TABS.story.head]);
    put_('story', s);
    if (old && old !== s.file) { trash_(old); }
    return { ok: true, photoId: s.file, family: s.family === 'yes', order: order_(s.order) };
  },
  deleteStory: function (b) { drop_('story', b.id); return { ok: true }; },
  addPhoto: function (b) {
    var id = id_(b.id);
    if (!find_('photo', id)) { add_('photo', { id: id, caption: clean_(b.caption, 200), file: keep_(b.photo, 'photo-' + id) }); }
    return { ok: true, photos: photos_() };
  },
  /* Saves order and captions. Photos the sender did not know about go last. */
  savePhotos: function (b) {
    var left = rows_('photo'), out = [], sheet;
    (b.photos || []).forEach(function (p) {
      for (var i = 0; i < left.length; i++) {
        if (left[i].id === p.id) { left[i].caption = clean_(p.caption, 200); out.push(left.splice(i, 1)[0]); return; }
      }
    });
    out = out.concat(left);
    if (out.length) {
      sheet = tab_('photo');
      sheet.getRange(2, 1, out.length, TABS.photo.head.length).setValues(out.map(function (o) { return line_('photo', o); }));
      SpreadsheetApp.flush();
    }
    return { ok: true, photos: photos_() };
  },
  deletePhoto: function (b) { drop_('photo', b.id); return { ok: true, photos: photos_() }; },
  saveObit: function (b) {
    var o = obit_(), n = b.obituary || {}, old = o.photo, k, sheet, keys;
    for (k in LIMITS) { o[k] = clean_(n[k], LIMITS[k]); }
    if (!o.name) { throw new Error('Please fill in his name.'); }
    if (b.photo) { o.photo = keep_(b.photo, 'portrait'); } else if (b.removePhoto) { o.photo = ''; }
    sheet = tab_('obit'); keys = Object.keys(OBIT);
    sheet.getRange(2, 1, keys.length, 2).setValues(keys.map(function (key) { return [key, text_(o[key])]; }));
    if (old && old !== o.photo) { trash_(old); }
    return { ok: true, obituary: o };
  }
};

/* ---- passcode ---- */
function refuse_(pass) {
  var right = prop_('PASSCODE'), cache = CacheService.getScriptCache(), misses = Number(cache.get('misses') || 0);
  if (!right) { return 'The passcode has not been set up yet.'; }
  if (misses >= 30) { return 'Too many wrong passcodes. Please wait ten minutes and try again.'; }
  if (typeof pass === 'string' && pass === right.trim()) { return ''; }
  cache.put('misses', String(misses + 1), 600);
  return 'That passcode is not right. Please try again.';
}

/* ---- photos, kept private in Drive and handed out by this script ---- */
function folder_() {
  var id = prop_('FOLDER'), f;
  if (id) { return DriveApp.getFolderById(id); }
  f = DriveApp.createFolder('Memorial page photos');
  PropertiesService.getScriptProperties().setProperty('FOLDER', f.getId());
  return f;
}
function keep_(data, name) {
  var m = /^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/.exec(String(data || ''));
  if (!m || m[1].length > 4000000) { throw new Error('That photo could not be saved. Please try a different one.'); }
  return folder_().createFile(Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/jpeg', name + '.jpg')).getId();
}
function picture_(file) {
  if (!file) { throw new Error('Photo not found.'); }
  return { ok: true, data: 'data:image/jpeg;base64,' + Utilities.base64Encode(DriveApp.getFileById(file).getBlob().getBytes()) };
}
function trash_(file) { try { DriveApp.getFileById(file).setTrashed(true); } catch (err) { console.error(err); } }

/* ---- the sheet ---- */
/* Uses the sheet this script belongs to. If it has none, setup makes one in Drive. */
function book_() {
  var b = SpreadsheetApp.getActiveSpreadsheet(), id = prop_('SHEET');
  if (b) { return b; }
  if (id) { return SpreadsheetApp.openById(id); }
  b = SpreadsheetApp.create('Memorial page');
  PropertiesService.getScriptProperties().setProperty('SHEET', b.getId());
  return b;
}
function tab_(kind) {
  var t = TABS[kind], book = book_(), s = book.getSheetByName(t.name);
  if (!s) { s = book.insertSheet(t.name); s.getRange(1, 1, 1, t.head.length).setValues([t.head]); s.setFrozenRows(1); }
  return s;
}
function rows_(kind) {
  var head = TABS[kind].head;
  return tab_(kind).getDataRange().getDisplayValues().slice(1).map(function (v, i) {
    var o = { row: i + 2 };
    head.forEach(function (h, j) { o[h] = v[j] || ''; });
    return o;
  }).filter(function (o) { return o[head[0]]; });
}
function find_(kind, id) { return rows_(kind).filter(function (o) { return o.id === id; })[0] || null; }
function need_(kind, id) {
  var o = find_(kind, id);
  if (!o) { throw new Error('That one is no longer here. Please close and sign in again.'); }
  return o;
}
function line_(kind, o) { return TABS[kind].head.map(function (h) { return text_(o[h]); }); }
function add_(kind, o) { tab_(kind).appendRow(line_(kind, o)); }
function put_(kind, o) { tab_(kind).getRange(o.row, 1, 1, TABS[kind].head.length).setValues([line_(kind, o)]); }
function drop_(kind, id) {
  var o = find_(kind, id);
  if (!o) { return; }
  tab_(kind).deleteRow(o.row);
  if (o.file) { trash_(o.file); }
}
function photos_() { return rows_('photo').map(function (p) { return { id: p.id, caption: p.caption }; }); }
function obit_() {
  var o = {}, k;
  for (k in OBIT) { o[k] = OBIT[k]; }
  rows_('obit').forEach(function (r) { if (OBIT.hasOwnProperty(r.field)) { o[r.field] = r.value; } });
  return o;
}

/* ---- small helpers ---- */
/* Family with a number come first (1, 2, 3...), then other family, then everyone else. */
function order_(v) { var n = parseInt(String(v || ''), 10); return n >= 1 && n <= 999 ? n : ''; }
function rank_(s) { return s.family !== 'yes' ? 2000 : (order_(s.order) || 1000); }
/* The leading ' makes Sheets keep words as words, never as a formula or a date. It is not shown. */
function text_(v) { v = String(v || ''); return v ? "'" + v : ''; }
function clean_(v, max) { return String(v === undefined || v === null ? '' : v).trim().slice(0, max); }
function id_(v) { if (!/^[a-z0-9]{20}$/.test(String(v))) { throw new Error('Please refresh the page and try again.'); } return String(v); }
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function reply_(work) {
  var r;
  try { r = work(); } catch (err) { console.error(err); r = { ok: false, error: err.message || 'Something went wrong. Please try again.' }; }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}
