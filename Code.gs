/**
 * ختمة — Google Apps Script backend
 * Web App API (JSON in/out) backed by Google Sheets.
 *
 * Sheet tabs (created automatically on first run):
 *   Khatmas  — one row per khatma
 *   Parts    — one row per juz' (30 per khatma)
 *   Settings — key/value rows (adminPinHash, feeEnabled, feeEgp)
 *
 * Deploy: Extensions → Apps Script → paste this file → Deploy → Web app
 * (Execute as: Me, Who has access: Anyone). Copy the Web App URL into
 * API_URL at the top of index.html.
 *
 * NOTE (future payments): to add Paymob later, add a `createPayment`
 * action here that calls Paymob's API with UrlFetchApp using keys stored
 * in Settings, plus a `paymentCallback` action that flips feePaid.
 */

// ---------------------------------------------------------------- helpers

function ss_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function sheet_(name, headers) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
  }
  return sh;
}

var KHATMA_HEADERS = ['id', 'code', 'type', 'title', 'deceasedName', 'gender',
  'photo', 'adminPinHash', 'feeEgp', 'feePaid', 'createdAt'];
var PART_HEADERS = ['khatmaId', 'juz', 'status', 'holderName',
  'bookmarkSurah', 'bookmarkAyah', 'updatedAt'];
var SETTING_HEADERS = ['key', 'value'];

function khatmasSheet_() { return sheet_('Khatmas', KHATMA_HEADERS); }
function partsSheet_() { return sheet_('Parts', PART_HEADERS); }
function settingsSheet_() { return sheet_('Settings', SETTING_HEADERS); }

function sha256_(text) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8);
  var out = '';
  for (var i = 0; i < bytes.length; i++) {
    var b = (bytes[i] + 256) % 256;
    out += (b < 16 ? '0' : '') + b.toString(16);
  }
  return out;
}

function rows_(sheet) {
  var values = sheet.getDataRange().getValues();
  var headers = values[0];
  var out = [];
  for (var r = 1; r < values.length; r++) {
    var obj = { _row: r + 1 };
    for (var c = 0; c < headers.length; c++) obj[headers[c]] = values[r][c];
    out.push(obj);
  }
  return out;
}

function setCell_(sheet, row, header, value) {
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var col = headers.indexOf(header) + 1;
  if (col > 0) sheet.getRange(row, col).setValue(value);
}

function getSetting_(key, fallback) {
  var rows = rows_(settingsSheet_());
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].key === key) return rows[i].value;
  }
  return fallback;
}

function setSetting_(key, value) {
  var sh = settingsSheet_();
  var rows = rows_(sh);
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].key === key) { setCell_(sh, rows[i]._row, 'value', value); return; }
  }
  sh.appendRow([key, value]);
}

function findKhatma_(idOrCode) {
  var rows = rows_(khatmasSheet_());
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].id === idOrCode || rows[i].code === idOrCode) return rows[i];
  }
  return null;
}

function partsOf_(khatmaId) {
  return rows_(partsSheet_()).filter(function (p) {
    return p.khatmaId === khatmaId;
  }).sort(function (a, b) { return Number(a.juz) - Number(b.juz); });
}

function publicKhatma_(k) {
  var parts = partsOf_(k.id).map(function (p) {
    return {
      juz: Number(p.juz),
      status: p.status,
      holderName: p.holderName || '',
      bookmarkSurah: p.bookmarkSurah === '' ? null : Number(p.bookmarkSurah),
      bookmarkAyah: p.bookmarkAyah === '' ? null : Number(p.bookmarkAyah)
    };
  });
  var done = parts.filter(function (p) { return p.status === 'done'; }).length;
  return {
    id: k.id,
    code: k.code,
    type: k.type,
    title: k.title || '',
    deceasedName: k.deceasedName || '',
    gender: k.gender || '',
    photo: k.photo || '',
    feeEgp: (k.feeEgp === '' || k.feeEgp === null) ? null : Number(k.feeEgp),
    feePaid: k.feePaid === true || k.feePaid === 'TRUE' || k.feePaid === 'true',
    createdAt: k.createdAt || '',
    parts: parts,
    doneCount: done,
    progress: Math.round(done / 30 * 100)
  };
}

function isAdmin_(pin) {
  if (!pin) return false;
  var hash = getSetting_('adminPinHash', '');
  return !!hash && sha256_(pin) === hash;
}

function khatmaPinOk_(k, pin) {
  // Owner-only administration (Mohamed's rule, 2026-11-27): a khatma's own
  // creator PIN no longer exists; only the site owner's global PIN counts.
  return isAdmin_(pin);
}

function genCode_() {
  var chars = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  var existing = {};
  rows_(khatmasSheet_()).forEach(function (k) { existing[k.code] = true; });
  for (var tries = 0; tries < 100; tries++) {
    var code = '';
    for (var i = 0; i < 8; i++) code += chars.charAt(Math.floor(Math.random() * chars.length));
    if (!existing[code]) return code;
  }
  return 'K' + new Date().getTime().toString(36).toUpperCase();
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function ok_(extra) {
  var out = { ok: true };
  for (var k in extra) out[k] = extra[k];
  return json_(out);
}

function err_(msg) { return json_({ ok: false, error: msg }); }

// ---------------------------------------------------------------- actions

var ACTIONS = {

  listKhatmas: function () {
    var list = rows_(khatmasSheet_()).map(publicKhatma_);
    return ok_({ khatmas: list });
  },

  getKhatma: function (p) {
    var k = findKhatma_(p.id || p.code);
    if (!k) return ok_({ found: false });
    return ok_({ found: true, khatma: publicKhatma_(k) });
  },

  createKhatma: function (p) {
    // No creator PIN (Mohamed's rule, 2026-11-27): anyone may create a
    // khatma; administration is owner-only via the global admin PIN.
    var type = p.type === 'memorial' ? 'memorial' : 'regular';
    var feeEnabled = getSetting_('feeEnabled', 'false') === 'true';
    var feeEgp = getSetting_('feeEgp', '50');
    var id = 'k' + new Date().getTime().toString(36) +
      Math.floor(Math.random() * 1e4).toString(36);
    var code = genCode_();
    var fee = (type === 'memorial' && feeEnabled) ? Number(feeEgp) : null;
    khatmasSheet_().appendRow([
      id, code, type,
      p.title || '',
      type === 'memorial' ? (p.deceasedName || '') : '',
      type === 'memorial' ? (p.gender || '') : '',
      p.photo || '',
      '',
      fee === null ? '' : fee,
      false,
      new Date().toISOString()
    ]);
    var ps = partsSheet_();
    var now = new Date().toISOString();
    var rows = [];
    for (var j = 1; j <= 30; j++) rows.push([id, j, 'available', '', '', '', now]);
    ps.getRange(ps.getLastRow() + 1, 1, 30, PART_HEADERS.length).setValues(rows);
    var k = findKhatma_(id);
    return ok_({ khatma: publicKhatma_(k) });
  },

  reservePart: function (p) {
    var k = findKhatma_(p.khatmaId);
    if (!k) return err_('الختمة غير موجودة');
    var part = findPart_(k.id, p.juz);
    if (!part) return err_('الجزء غير موجود');
    if (part.status !== 'available') return err_('الجزء ده اتحجز خلاص');
    if (!p.name) return err_('اكتب اسمك');
    var sh = partsSheet_();
    setCell_(sh, part._row, 'status', 'reserved');
    setCell_(sh, part._row, 'holderName', p.name);
    setCell_(sh, part._row, 'updatedAt', new Date().toISOString());
    return ok_({ khatma: publicKhatma_(findKhatma_(k.id)) });
  },

  completePart: function (p) {
    var k = findKhatma_(p.khatmaId);
    if (!k) return err_('الختمة غير موجودة');
    var part = findPart_(k.id, p.juz);
    if (!part) return err_('الجزء غير موجود');
    if (part.status === 'done') return err_('الجزء ده تمّت قراءته خلاص');
    var sh = partsSheet_();
    setCell_(sh, part._row, 'status', 'done');
    if (p.name && !part.holderName) setCell_(sh, part._row, 'holderName', p.name);
    setCell_(sh, part._row, 'updatedAt', new Date().toISOString());
    return ok_({ khatma: publicKhatma_(findKhatma_(k.id)) });
  },

  releasePart: function (p) {
    var k = findKhatma_(p.khatmaId);
    if (!k) return err_('الختمة غير موجودة');
    var part = findPart_(k.id, p.juz);
    if (!part) return err_('الجزء غير موجود');
    var sh = partsSheet_();
    setCell_(sh, part._row, 'status', 'available');
    setCell_(sh, part._row, 'holderName', '');
    setCell_(sh, part._row, 'bookmarkSurah', '');
    setCell_(sh, part._row, 'bookmarkAyah', '');
    setCell_(sh, part._row, 'updatedAt', new Date().toISOString());
    return ok_({ khatma: publicKhatma_(findKhatma_(k.id)) });
  },

  setBookmark: function (p) {
    var k = findKhatma_(p.khatmaId);
    if (!k) return err_('الختمة غير موجودة');
    var part = findPart_(k.id, p.juz);
    if (!part) return err_('الجزء غير موجود');
    var sh = partsSheet_();
    setCell_(sh, part._row, 'bookmarkSurah', Number(p.surah) || '');
    setCell_(sh, part._row, 'bookmarkAyah', Number(p.ayah) || '');
    setCell_(sh, part._row, 'updatedAt', new Date().toISOString());
    return ok_({});
  },

  deleteKhatma: function (p) {
    var k = findKhatma_(p.khatmaId);
    if (!k) return err_('الختمة غير موجودة');
    if (!khatmaPinOk_(k, p.pin)) return err_('الرقم السري غير صحيح');
    khatmasSheet_().deleteRow(k._row);
    var sh = partsSheet_();
    var rows = rows_(sh);
    for (var i = rows.length - 1; i >= 0; i--) {
      if (rows[i].khatmaId === k.id) sh.deleteRow(rows[i]._row);
    }
    return ok_({});
  },

  verifyKhatmaPin: function (p) {
    var k = findKhatma_(p.khatmaId);
    if (!k) return err_('الختمة غير موجودة');
    return ok_({ authorized: khatmaPinOk_(k, p.pin) });
  },

  // Settings — never returns PIN hashes.
  getSettings: function () {
    return ok_({
      adminPinSet: !!getSetting_('adminPinHash', ''),
      feeEnabled: getSetting_('feeEnabled', 'false') === 'true',
      feeEgp: Number(getSetting_('feeEgp', '50'))
    });
  },

  verifyAdminPin: function (p) {
    return ok_({ authorized: isAdmin_(p.pin) });
  },

  setAdminPin: function (p) {
    var existing = getSetting_('adminPinHash', '');
    if (existing && !isAdmin_(p.currentPin)) {
      return err_('الرقم السري الحالي غير صحيح');
    }
    if (!p.newPin || String(p.newPin).length < 4) {
      return err_('الرقم السري لازم يكون ٤ أرقام على الأقل');
    }
    setSetting_('adminPinHash', sha256_(p.newPin));
    return ok_({});
  },

  setMemorialFee: function (p) {
    if (!isAdmin_(p.pin)) return err_('الرقم السري غير صحيح');
    setSetting_('feeEnabled', p.enabled ? 'true' : 'false');
    if (p.feeEgp !== undefined && p.feeEgp !== '') {
      setSetting_('feeEgp', String(Math.max(0, Number(p.feeEgp) || 0)));
    }
    return ok_({});
  },

  setFeePaid: function (p) {
    var k = findKhatma_(p.khatmaId);
    if (!k) return err_('الختمة غير موجودة');
    if (!khatmaPinOk_(k, p.pin)) return err_('الرقم السري غير صحيح');
    setCell_(khatmasSheet_(), k._row, 'feePaid', !!p.paid);
    return ok_({ khatma: publicKhatma_(findKhatma_(k.id)) });
  }

  // Future (Paymob): createPayment / paymentCallback go here.
};

function findPart_(khatmaId, juz) {
  var rows = rows_(partsSheet_());
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].khatmaId === khatmaId && Number(rows[i].juz) === Number(juz)) {
      return rows[i];
    }
  }
  return null;
}

// ---------------------------------------------------------------- entry

function handle_(params) {
  try {
    var action = params.action;
    if (!action || !ACTIONS[action]) return err_('طلب غير معروف');
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      return ACTIONS[action](params);
    } finally {
      lock.releaseLock();
    }
  } catch (e) {
    return err_('حصلت مشكلة في السيرفر: ' + e.message);
  }
}

function doPost(e) {
  var params = {};
  try { params = JSON.parse(e.postData.contents || '{}'); } catch (err) {}
  return handle_(params);
}

function doGet(e) {
  return handle_(e.parameter || {});
}
