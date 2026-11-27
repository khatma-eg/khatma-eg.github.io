/**
 * ختمة — Google Apps Script backend
 * Web App API (JSON in/out) backed by Google Sheets.
 *
 * Sheet tabs (created automatically on first run):
 *   Khatmas  — one row per khatma
 *   Parts    — one row per juz' (30 per khatma)
 *   Settings — key/value rows (adminPinHash, feeEnabled, feeEgp)
 *   HifzPlans    — one row per personal memorization plan
 *   HifzCircles  — one row per group memorization circle
 *   HifzMembers  — one row per circle member
 *   HifzProgress — one row per memorized ayah (per plan or per member)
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

var HIFZ_PLAN_HEADERS = ['id', 'code', 'name', 'targetType', 'targetRef',
  'dailyAyahs', 'createdAt'];
var HIFZ_CIRCLE_HEADERS = ['id', 'code', 'title', 'targetType', 'targetRef',
  'dailyAyahs', 'createdAt'];
var HIFZ_MEMBER_HEADERS = ['id', 'circleId', 'name', 'createdAt'];
var HIFZ_PROGRESS_HEADERS = ['id', 'ownerType', 'ownerId', 'surah', 'ayah',
  'memorizedAt', 'reviewStage', 'nextReview'];

function hifzPlansSheet_() { return sheet_('HifzPlans', HIFZ_PLAN_HEADERS); }
function hifzCirclesSheet_() { return sheet_('HifzCircles', HIFZ_CIRCLE_HEADERS); }
function hifzMembersSheet_() { return sheet_('HifzMembers', HIFZ_MEMBER_HEADERS); }
function hifzProgressSheet_() { return sheet_('HifzProgress', HIFZ_PROGRESS_HEADERS); }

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

// ---------------------------------------------------------------- HIFZ
// Quran memorization (حفظ): personal plans and group circles. A plan's
// progress is owned by the plan itself (ownerType 'plan', ownerId = plan
// id); a circle member's progress is owned by the member (ownerType
// 'member', ownerId = member id). Progress dates (memorizedAt/nextReview)
// are yyyy-mm-dd strings in Africa/Cairo terms.

function todayCairo_() {
  return Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd');
}

function addDaysStr_(dateStr, days) {
  var parts = String(dateStr).split('-');
  var d = new Date(Date.UTC(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2])));
  d.setUTCDate(d.getUTCDate() + days);
  return Utilities.formatDate(d, 'Etc/UTC', 'yyyy-MM-dd');
}

// Sheets may hand a stored yyyy-mm-dd string back as a Date object;
// normalize either form to a yyyy-mm-dd string in Cairo terms.
function dateStr_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, 'Africa/Cairo', 'yyyy-MM-dd');
  }
  return String(v).slice(0, 10);
}

function genId_(prefix) {
  return prefix + new Date().getTime().toString(36) +
    Math.floor(Math.random() * 1e6).toString(36);
}

function genHifzCode_(existingRows) {
  var chars = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  var existing = {};
  existingRows.forEach(function (r) { existing[r.code] = true; });
  for (var tries = 0; tries < 100; tries++) {
    var code = '';
    for (var i = 0; i < 8; i++) code += chars.charAt(Math.floor(Math.random() * chars.length));
    if (!existing[code]) return code;
  }
  return 'H' + new Date().getTime().toString(36).toUpperCase();
}

function findHifzPlan_(idOrCode) {
  var rows = rows_(hifzPlansSheet_());
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].id === idOrCode || rows[i].code === idOrCode) return rows[i];
  }
  return null;
}

function findHifzCircle_(idOrCode) {
  var rows = rows_(hifzCirclesSheet_());
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].id === idOrCode || rows[i].code === idOrCode) return rows[i];
  }
  return null;
}

function findHifzMember_(id) {
  var rows = rows_(hifzMembersSheet_());
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].id === id) return rows[i];
  }
  return null;
}

function publicHifzPlan_(r) {
  return {
    id: r.id,
    code: r.code,
    name: r.name || '',
    targetType: r.targetType,
    targetRef: Number(r.targetRef),
    dailyAyahs: Number(r.dailyAyahs),
    createdAt: r.createdAt || ''
  };
}

function publicHifzCircle_(r) {
  return {
    id: r.id,
    code: r.code,
    title: r.title || '',
    targetType: r.targetType,
    targetRef: Number(r.targetRef),
    dailyAyahs: Number(r.dailyAyahs),
    createdAt: r.createdAt || ''
  };
}

function publicHifzProgress_(r) {
  return {
    surah: Number(r.surah),
    ayah: Number(r.ayah),
    memorizedAt: dateStr_(r.memorizedAt),
    reviewStage: Number(r.reviewStage) || 0,
    nextReview: dateStr_(r.nextReview)
  };
}

function progressOf_(ownerType, ownerId) {
  return rows_(hifzProgressSheet_()).filter(function (r) {
    return r.ownerType === ownerType && r.ownerId === ownerId;
  }).map(publicHifzProgress_).sort(function (a, b) {
    return (a.surah - b.surah) || (a.ayah - b.ayah);
  });
}

function progressRowOf_(ownerType, ownerId, surah, ayah) {
  var rows = rows_(hifzProgressSheet_());
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].ownerType === ownerType && rows[i].ownerId === ownerId &&
        Number(rows[i].surah) === Number(surah) &&
        Number(rows[i].ayah) === Number(ayah)) {
      return rows[i];
    }
  }
  return null;
}

// Resolves {ownerType, ownerId} params to the canonical owner id
// (a plan may be passed by id or code), or {error} with an Arabic message.
function resolveHifzOwner_(p) {
  if (p.ownerType === 'plan') {
    var plan = findHifzPlan_(p.ownerId);
    if (!plan) return { error: 'خطة الحفظ غير موجودة' };
    return { ownerType: 'plan', ownerId: plan.id };
  }
  if (p.ownerType === 'member') {
    var member = findHifzMember_(p.ownerId);
    if (!member) return { error: 'العضو غير موجود' };
    return { ownerType: 'member', ownerId: member.id };
  }
  return { error: 'نوع المالك غير صحيح' };
}

function hifzTargetError_(targetType, targetRef) {
  if (targetType !== 'surah' && targetType !== 'juz') {
    return 'نوع الهدف لازم يكون سورة أو جزء';
  }
  var ref = Number(targetRef);
  if (!ref || Math.floor(ref) !== ref) return 'رقم الهدف غير صحيح';
  if (targetType === 'surah' && (ref < 1 || ref > 114)) {
    return 'رقم السورة لازم يكون من ١ إلى ١١٤';
  }
  if (targetType === 'juz' && (ref < 1 || ref > 30)) {
    return 'رقم الجزء لازم يكون من ١ إلى ٣٠';
  }
  return '';
}

// dailyAyahs: default 5 when absent, -1 when present but out of 1–50.
function hifzDaily_(p) {
  if (p.dailyAyahs === undefined || p.dailyAyahs === null || p.dailyAyahs === '') {
    return 5;
  }
  var d = Number(p.dailyAyahs);
  if (!d || Math.floor(d) !== d || d < 1 || d > 50) return -1;
  return d;
}

var REVIEW_LADDER_ = [1, 3, 7, 16, 35];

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
  },

  // -------------------------------------------------------------- HIFZ

  createHifzPlan: function (p) {
    var name = String(p.name || '').trim();
    if (!name) return err_('اكتب الاسم');
    var tErr = hifzTargetError_(p.targetType, p.targetRef);
    if (tErr) return err_(tErr);
    var daily = hifzDaily_(p);
    if (daily < 0) return err_('عدد الآيات اليومي لازم يكون من ١ إلى ٥٠');
    var id = genId_('hp');
    var code = genHifzCode_(rows_(hifzPlansSheet_()));
    hifzPlansSheet_().appendRow([
      id, code, name, p.targetType, Number(p.targetRef), daily,
      new Date().toISOString()
    ]);
    return ok_({ plan: publicHifzPlan_(findHifzPlan_(id)) });
  },

  createHifzCircle: function (p) {
    var title = String(p.title || '').trim();
    if (!title) return err_('اكتب اسم الحلقة');
    var tErr = hifzTargetError_(p.targetType, p.targetRef);
    if (tErr) return err_(tErr);
    var daily = hifzDaily_(p);
    if (daily < 0) return err_('عدد الآيات اليومي لازم يكون من ١ إلى ٥٠');
    var id = genId_('hc');
    var code = genHifzCode_(rows_(hifzCirclesSheet_()));
    hifzCirclesSheet_().appendRow([
      id, code, title, p.targetType, Number(p.targetRef), daily,
      new Date().toISOString()
    ]);
    return ok_({ circle: publicHifzCircle_(findHifzCircle_(id)) });
  },

  joinHifzCircle: function (p) {
    var c = findHifzCircle_(p.circleId || p.code);
    if (!c) return err_('الحلقة غير موجودة');
    var name = String(p.name || '').trim();
    if (!name) return err_('اكتب اسمك');
    var members = rows_(hifzMembersSheet_());
    for (var i = 0; i < members.length; i++) {
      if (members[i].circleId === c.id &&
          String(members[i].name || '').trim() === name) {
        return err_('الاسم ده موجود في الحلقة خلاص');
      }
    }
    var id = genId_('hm');
    var createdAt = new Date().toISOString();
    hifzMembersSheet_().appendRow([id, c.id, name, createdAt]);
    return ok_({ member: { id: id, circleId: c.id, name: name, createdAt: createdAt } });
  },

  listHifz: function () {
    var progressCounts = {};
    rows_(hifzProgressSheet_()).forEach(function (r) {
      var key = r.ownerType + ':' + r.ownerId;
      progressCounts[key] = (progressCounts[key] || 0) + 1;
    });
    var memberCounts = {};
    rows_(hifzMembersSheet_()).forEach(function (m) {
      memberCounts[m.circleId] = (memberCounts[m.circleId] || 0) + 1;
    });
    var plans = rows_(hifzPlansSheet_()).map(function (r) {
      var out = publicHifzPlan_(r);
      out.memorizedCount = progressCounts['plan:' + r.id] || 0;
      return out;
    });
    var circles = rows_(hifzCirclesSheet_()).map(function (r) {
      var out = publicHifzCircle_(r);
      out.memberCount = memberCounts[r.id] || 0;
      return out;
    });
    return ok_({ plans: plans, circles: circles });
  },

  getHifz: function (p) {
    if (p.kind === 'circle') {
      var c = findHifzCircle_(p.id || p.code);
      if (!c) return ok_({ found: false });
      var counts = {};
      rows_(hifzProgressSheet_()).forEach(function (r) {
        if (r.ownerType === 'member') {
          counts[r.ownerId] = (counts[r.ownerId] || 0) + 1;
        }
      });
      var members = rows_(hifzMembersSheet_()).filter(function (m) {
        return m.circleId === c.id;
      }).map(function (m) {
        return { id: m.id, name: m.name || '', memorizedCount: counts[m.id] || 0 };
      });
      var out = { found: true, circle: publicHifzCircle_(c), members: members };
      if (p.memberId) out.progress = progressOf_('member', p.memberId);
      return ok_(out);
    }
    var plan = findHifzPlan_(p.id || p.code);
    if (!plan) return ok_({ found: false });
    return ok_({
      found: true,
      plan: publicHifzPlan_(plan),
      progress: progressOf_('plan', plan.id)
    });
  },

  markMemorized: function (p) {
    var owner = resolveHifzOwner_(p);
    if (owner.error) return err_(owner.error);
    var surah = Number(p.surah);
    var from = Number(p.fromAyah);
    var to = Number(p.toAyah);
    if (!surah || Math.floor(surah) !== surah || surah < 1 || surah > 114) {
      return err_('رقم السورة لازم يكون من ١ إلى ١١٤');
    }
    if (!from || !to || Math.floor(from) !== from || Math.floor(to) !== to ||
        from < 1 || to < from) {
      return err_('نطاق الآيات غير صحيح');
    }
    if (to - from > 999) return err_('نطاق الآيات كبير جداً');
    var sh = hifzProgressSheet_();
    var existing = {};
    rows_(sh).forEach(function (r) {
      if (r.ownerType === owner.ownerType && r.ownerId === owner.ownerId) {
        existing[Number(r.surah) + ':' + Number(r.ayah)] = true;
      }
    });
    var today = todayCairo_();
    var next = addDaysStr_(today, 1);
    var newRows = [];
    for (var a = from; a <= to; a++) {
      if (existing[surah + ':' + a]) continue; // re-marking leaves review state untouched
      newRows.push([genId_('hg') + a.toString(36), owner.ownerType,
        owner.ownerId, surah, a, today, 0, next]);
    }
    if (newRows.length) {
      sh.getRange(sh.getLastRow() + 1, 1, newRows.length,
        HIFZ_PROGRESS_HEADERS.length).setValues(newRows);
    }
    return ok_({
      marked: newRows.length,
      progress: progressOf_(owner.ownerType, owner.ownerId)
    });
  },

  markReviewed: function (p) {
    var owner = resolveHifzOwner_(p);
    if (owner.error) return err_(owner.error);
    var row = progressRowOf_(owner.ownerType, owner.ownerId, p.surah, p.ayah);
    if (!row) return err_('الآية دي مش متعلم عليها إنها اتحفظت');
    var stage = Number(row.reviewStage) || 0;
    var days = stage < REVIEW_LADDER_.length ? REVIEW_LADDER_[stage] : 60;
    var next = addDaysStr_(todayCairo_(), days);
    var sh = hifzProgressSheet_();
    setCell_(sh, row._row, 'reviewStage', stage + 1);
    setCell_(sh, row._row, 'nextReview', next);
    var updated = progressRowOf_(owner.ownerType, owner.ownerId, p.surah, p.ayah);
    return ok_({ progress: publicHifzProgress_(updated) });
  },

  unmarkMemorized: function (p) {
    var owner = resolveHifzOwner_(p);
    if (owner.error) return err_(owner.error);
    var row = progressRowOf_(owner.ownerType, owner.ownerId, p.surah, p.ayah);
    if (!row) return err_('الآية دي مش متعلم عليها إنها اتحفظت');
    hifzProgressSheet_().deleteRow(row._row);
    return ok_({ removed: true });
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
