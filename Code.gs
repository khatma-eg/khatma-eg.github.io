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
  'photo', 'adminPinHash', 'feeEgp', 'feePaid', 'createdAt', 'deadline'];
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

var RACE_HEADERS = ['id', 'code', 'title', 'days', 'createdAt'];
var RACE_MEMBER_HEADERS = ['id', 'raceId', 'name', 'done', 'createdAt',
  'finishedAt'];

function racesSheet_() { return sheet_('Races', RACE_HEADERS); }
function raceMembersSheet_() { return sheet_('RaceMembers', RACE_MEMBER_HEADERS); }

function findRace_(idOrCode) {
  var rows = rows_(racesSheet_());
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].id === idOrCode || rows[i].code === idOrCode) return rows[i];
  }
  return null;
}

function findRaceMember_(id) {
  var rows = rows_(raceMembersSheet_());
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].id === id) return rows[i];
  }
  return null;
}

function publicRace_(r) {
  return {
    id: r.id,
    code: r.code,
    title: r.title || '',
    days: Number(r.days) || 0,
    createdAt: r.createdAt || ''
  };
}

function raceDoneStr_(raw) {
  var s = String(raw === undefined || raw === null ? '' : raw).replace(/[^01]/g, '');
  while (s.length < 30) s += '0';
  return s.substring(0, 30);
}

function publicRaceMember_(r) {
  var done = raceDoneStr_(r.done);
  var count = 0;
  for (var i = 0; i < done.length; i++) if (done.charAt(i) === '1') count++;
  return {
    id: r.id,
    name: r.name || '',
    done: done,
    doneCount: count,
    createdAt: r.createdAt || '',
    finishedAt: r.finishedAt || ''
  };
}

function raceMembersOf_(raceId) {
  return rows_(raceMembersSheet_()).filter(function (r) {
    return r.raceId === raceId;
  }).map(publicRaceMember_).sort(function (a, b) {
    if (b.doneCount !== a.doneCount) return b.doneCount - a.doneCount;
    var af = a.finishedAt || '9999', bf = b.finishedAt || '9999';
    if (af !== bf) return af < bf ? -1 : 1;
    return String(a.createdAt) < String(b.createdAt) ? -1 : 1;
  });
}

function hifzPlansSheet_() { return sheet_('HifzPlans', HIFZ_PLAN_HEADERS); }
function hifzCirclesSheet_() { return sheet_('HifzCircles', HIFZ_CIRCLE_HEADERS); }
function hifzMembersSheet_() { return sheet_('HifzMembers', HIFZ_MEMBER_HEADERS); }
function hifzProgressSheet_() { return sheet_('HifzProgress', HIFZ_PROGRESS_HEADERS); }

var VISIT_HEADERS = ['deviceId', 'firstSeen', 'lastSeen', 'visits'];
function visitsSheet_() { return sheet_('Visits', VISIT_HEADERS); }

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

function dayStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Africa/Cairo', 'yyyy-MM-dd');
  return String(v == null ? '' : v).slice(0, 10);
}

function tsStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Africa/Cairo', 'yyyy-MM-dd HH:mm:ss');
  return String(v == null ? '' : v).slice(0, 19);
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
    deadline: k.deadline || '',
    parts: parts,
    doneCount: done,
    progress: Math.round(done / 30 * 100)
  };
}

/* Deadline sweep (Mohamed, 2026-11-30): once a khatma's deadline
   passes, parts that are still only reserved are released back to
   available so others can finish them. Runs lazily, when the
   khatma is opened. */
function sweepExpired_(k) {
  if (!k.deadline) return;
  var end = new Date(k.deadline).getTime();
  if (isNaN(end) || Date.now() <= end) return;
  var sh = partsSheet_();
  var now = new Date().toISOString();
  partsOf_(k.id).forEach(function (p) {
    if (p.status !== 'reserved') return;
    setCell_(sh, p._row, 'status', 'available');
    setCell_(sh, p._row, 'holderName', '');
    setCell_(sh, p._row, 'bookmarkSurah', '');
    setCell_(sh, p._row, 'bookmarkAyah', '');
    setCell_(sh, p._row, 'updatedAt', now);
  });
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
    targetRef: hifzRefs_(r.targetRef)[0] || Number(r.targetRef),
    targetRefs: hifzRefs_(r.targetRef),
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
  var parts = String(targetRef === undefined || targetRef === null ? '' : targetRef).split(',');
  if (!parts.length || parts.length > 114) return 'رقم الهدف غير صحيح';
  for (var i = 0; i < parts.length; i++) {
    var ref = Number(parts[i]);
    if (!ref || Math.floor(ref) !== ref) return 'رقم الهدف غير صحيح';
    if (targetType === 'surah' && (ref < 1 || ref > 114)) {
      return 'رقم السورة لازم يكون من ١ إلى ١١٤';
    }
    if (targetType === 'juz' && (ref < 1 || ref > 30)) {
      return 'رقم الجزء لازم يكون من ١ إلى ٣٠';
    }
  }
  return '';
}

function hifzRefs_(targetRef) {
  return String(targetRef === undefined || targetRef === null ? '' : targetRef)
    .split(',').map(function (x) { return Number(x); })
    .filter(function (x) { return !!x; });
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

  logVisit: function (p) {
    // Site analytics (Mohamed, 2026-11-28): one row per device; EVERY
    // open counts (visits = total opens). firstSeen/lastSeen keep the
    // full Cairo date+time so the admin dashboard shows real times.
    // (The IP experiment was dropped the same evening at his request.)
    var deviceId = String((p && p.deviceId) || '').slice(0, 64);
    if (!deviceId) return err_('معرف الجهاز مطلوب');
    var nowTs = Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd HH:mm:ss');
    var sh = visitsSheet_();
    var rows = rows_(sh);
    for (var i = 0; i < rows.length; i++) {
      if (rows[i].deviceId === deviceId) {
        setCell_(sh, rows[i]._row, 'lastSeen', nowTs);
        setCell_(sh, rows[i]._row, 'visits', (Number(rows[i].visits) || 0) + 1);
        return ok_({ logged: true });
      }
    }
    sh.appendRow([deviceId, nowTs, nowTs, 1]);
    return ok_({ logged: true });
  },

  // Admin-only dashboard numbers: opens, unique visitors, today's
  // visitors, the 20 most recent visitors, plus the public stats.
  adminStats: function (p) {
    if (!isAdmin_(p.pin)) return err_('الرقم السري غير صحيح');
    var today = todayCairo_();
    var vrows = rows_(visitsSheet_());
    var totalOpens = 0;
    var todayVisitors = 0;
    vrows.forEach(function (r) {
      totalOpens += Number(r.visits) || 0;
      if (dayStr_(r.lastSeen) === today) todayVisitors++;
    });
    var recent = vrows.slice().sort(function (a, b) {
      return tsStr_(b.lastSeen).localeCompare(tsStr_(a.lastSeen));
    }).slice(0, 20).map(function (r) {
      return { visits: Number(r.visits) || 0, firstSeen: tsStr_(r.firstSeen), lastSeen: tsStr_(r.lastSeen) };
    });
    var khatmas = rows_(khatmasSheet_());
    var parts = rows_(partsSheet_());
    var doneParts = 0;
    var people = {};
    var doneByKhatma = {};
    parts.forEach(function (pt) {
      if (pt.status === 'done') {
        doneParts++;
        doneByKhatma[pt.khatmaId] = (doneByKhatma[pt.khatmaId] || 0) + 1;
      }
      if (pt.status === 'done' || pt.status === 'reserved') {
        var n = String(pt.holderName || '').trim();
        if (n) people[n] = true;
      }
    });
    var completedKhatmas = 0;
    khatmas.forEach(function (k) {
      if ((doneByKhatma[k.id] || 0) >= 30) completedKhatmas++;
    });
    var planCount = rows_(hifzPlansSheet_()).length;
    var circleCount = rows_(hifzCirclesSheet_()).length;
    var memberCount = rows_(hifzMembersSheet_()).length;
    return ok_({
      totalOpens: totalOpens,
      uniqueVisitors: vrows.length,
      todayVisitors: todayVisitors,
      recentVisitors: recent,
      stats: {
        visitors: vrows.length,
        khatmas: khatmas.length,
        completedKhatmas: completedKhatmas,
        activeKhatmas: khatmas.length - completedKhatmas,
        participants: Object.keys(people).length,
        doneParts: doneParts,
        hifzPlans: planCount,
        hifzCircles: circleCount,
        memorizers: planCount + memberCount
      }
    });
  },

  getStats: function () {
    var khatmas = rows_(khatmasSheet_());
    var parts = rows_(partsSheet_());
    var doneParts = 0;
    var people = {};
    var doneByKhatma = {};
    parts.forEach(function (pt) {
      if (pt.status === 'done') {
        doneParts++;
        doneByKhatma[pt.khatmaId] = (doneByKhatma[pt.khatmaId] || 0) + 1;
      }
      if (pt.status === 'done' || pt.status === 'reserved') {
        var n = String(pt.holderName || '').trim();
        if (n) people[n] = true;
      }
    });
    var completedKhatmas = 0;
    khatmas.forEach(function (k) {
      if ((doneByKhatma[k.id] || 0) >= 30) completedKhatmas++;
    });
    var plans = rows_(hifzPlansSheet_()).length;
    var circles = rows_(hifzCirclesSheet_()).length;
    var members = rows_(hifzMembersSheet_()).length;
    var radioNow = 0;
    var pCutoff = tsStr_(new Date(Date.now() - 90000));
    var pRows = presenceSheet_().getDataRange().getValues();
    for (var pi = 1; pi < pRows.length; pi++) {
      if (String(pRows[pi][1]) === 'radio' && String(pRows[pi][2]) >= pCutoff) radioNow++;
    }
    return ok_({ stats: {
      visitors: rows_(visitsSheet_()).length,
      khatmas: khatmas.length,
      completedKhatmas: completedKhatmas,
      activeKhatmas: khatmas.length - completedKhatmas,
      participants: Object.keys(people).length,
      doneParts: doneParts,
      hifzPlans: plans,
      hifzCircles: circles,
      memorizers: plans + members,
      radioNow: radioNow
    } });
  },

  listKhatmas: function (p) {
    var list = rows_(khatmasSheet_()).map(publicKhatma_);
    // Privacy (Mohamed, 2026-11-27): the public home lists only the
    // caller's own khatmas (codes remembered on their device). The
    // full list is owner-only — a valid admin PIN returns everything
    // (that is what the admin page sends).
    if (p && isAdmin_(p.pin)) return ok_({ khatmas: list });
    var wanted = {};
    ((p && p.codes) || []).forEach(function (c) {
      wanted[String(c).toUpperCase()] = true;
    });
    return ok_({ khatmas: list.filter(function (k) {
      return !!wanted[String(k.code).toUpperCase()];
    }) });
  },

  getKhatma: function (p) {
    var k = findKhatma_(p.id || p.code);
    if (!k) return ok_({ found: false });
    sweepExpired_(k);
    return ok_({ found: true, khatma: publicKhatma_(findKhatma_(k.id)) });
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
    var days = Number(p.days) || 0;
    var deadline = days > 0 ? new Date(Date.now() + days * 86400000).toISOString() : '';
    khatmasSheet_().appendRow([
      id, code, type,
      p.title || '',
      type === 'memorial' ? (p.deceasedName || '') : '',
      type === 'memorial' ? (p.gender || '') : '',
      p.photo || '',
      '',
      fee === null ? '' : fee,
      false,
      new Date().toISOString(),
      deadline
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

  // Admin-only: delete a hifz plan (with its progress) or a hifz
  // circle (with its members and their progress).
  deleteHifz: function (p) {
    if (!isAdmin_(p.pin)) return err_('الرقم السري غير صحيح');
    var prog = hifzProgressSheet_();
    var progRows = rows_(prog);
    var i;
    if (p.kind === 'circle') {
      var c = findHifzCircle_(p.id || p.code);
      if (!c) return err_('الحلقة غير موجودة');
      var mem = rows_(hifzMembersSheet_());
      var memberIds = {};
      for (i = 0; i < mem.length; i++) {
        if (mem[i].circleId === c.id) memberIds[mem[i].id] = true;
      }
      for (i = progRows.length - 1; i >= 0; i--) {
        if (progRows[i].ownerType === 'member' && memberIds[progRows[i].ownerId]) {
          prog.deleteRow(progRows[i]._row);
        }
      }
      var msh = hifzMembersSheet_();
      for (i = mem.length - 1; i >= 0; i--) {
        if (mem[i].circleId === c.id) msh.deleteRow(mem[i]._row);
      }
      hifzCirclesSheet_().deleteRow(c._row);
      return ok_({});
    }
    var plan = findHifzPlan_(p.id || p.code);
    if (!plan) return err_('الخطة غير موجودة');
    for (i = progRows.length - 1; i >= 0; i--) {
      if (progRows[i].ownerType === 'plan' && progRows[i].ownerId === plan.id) {
        prog.deleteRow(progRows[i]._row);
      }
    }
    hifzPlansSheet_().deleteRow(plan._row);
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
      id, code, name, p.targetType, hifzRefs_(p.targetRef).join(','), daily,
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

  listHifz: function (p) {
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
    // Privacy (Mohamed, 2026-11-27): same rule as listKhatmas — the
    // home shows only this device's own plans/circles; the owner's
    // admin PIN returns everything.
    if (p && isAdmin_(p.pin)) return ok_({ plans: plans, circles: circles });
    var wantPlans = {};
    ((p && p.planCodes) || []).forEach(function (c) {
      wantPlans[String(c).toUpperCase()] = true;
    });
    var wantCircles = {};
    ((p && p.circleCodes) || []).forEach(function (c) {
      wantCircles[String(c).toUpperCase()] = true;
    });
    return ok_({
      plans: plans.filter(function (x) { return !!wantPlans[String(x.code).toUpperCase()]; }),
      circles: circles.filter(function (x) { return !!wantCircles[String(x.code).toUpperCase()]; })
    });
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

  addHifzPlanTarget: function (p) {
    var plan = findHifzPlan_(p.code || p.planId || p.id);
    if (!plan) return err_('خطة الحفظ غير موجودة');
    var tErr = hifzTargetError_(plan.targetType, p.targetRef);
    if (tErr) return err_(tErr);
    var refs = hifzRefs_(plan.targetRef);
    var ref = Number(p.targetRef);
    if (refs.indexOf(ref) !== -1) return err_('الهدف ده موجود في الخطة خلاص');
    refs.push(ref);
    setCell_(hifzPlansSheet_(), plan._row, 'targetRef', refs.join(','));
    return ok_({ plan: publicHifzPlan_(findHifzPlan_(plan.id)) });
  },

  // ------------------------------------------------------------ RACES
  createRace: function (p) {
    var title = String(p.title || '').trim();
    if (!title) return err_('اكتب اسم السباق');
    var days = Number(p.days) || 0;
    if ([0, 7, 14, 30, 60, 90].indexOf(days) === -1) days = 0;
    var id = genId_('rc');
    var code = genHifzCode_(rows_(racesSheet_()));
    racesSheet_().appendRow([id, code, title, days, new Date().toISOString()]);
    return ok_({ race: publicRace_(findRace_(id)) });
  },

  joinRace: function (p) {
    var race = findRace_(p.code || p.raceId);
    if (!race) return err_('السباق غير موجود');
    var name = String(p.name || '').trim();
    if (!name) return err_('اكتب اسمك');
    var members = rows_(raceMembersSheet_());
    for (var i = 0; i < members.length; i++) {
      if (members[i].raceId === race.id &&
          String(members[i].name || '').trim() === name) {
        return err_('الاسم ده مسجل في السباق خلاص');
      }
    }
    var id = genId_('rm');
    var done = 'j000000000000000000000000000000';
    raceMembersSheet_().appendRow([id, race.id, name, done,
      new Date().toISOString(), '']);
    return ok_({ member: publicRaceMember_(findRaceMember_(id)),
      race: publicRace_(race), members: raceMembersOf_(race.id) });
  },

  getRace: function (p) {
    var race = findRace_(p.code || p.id);
    if (!race) return ok_({ found: false });
    return ok_({ found: true, race: publicRace_(race),
      members: raceMembersOf_(race.id) });
  },

  getRacesByCodes: function (p) {
    var want = {};
    ((p && p.codes) || []).forEach(function (c) {
      want[String(c).toUpperCase()] = true;
    });
    var out = rows_(racesSheet_()).filter(function (r) {
      return !!want[String(r.code).toUpperCase()];
    }).map(function (r) {
      return { race: publicRace_(r), members: raceMembersOf_(r.id) };
    });
    return ok_({ races: out });
  },

  raceMark: function (p) {
    var member = findRaceMember_(p.memberId);
    if (!member) return err_('المشارك غير موجود');
    var juz = Number(p.juz);
    if (!juz || Math.floor(juz) !== juz || juz < 1 || juz > 30) {
      return err_('رقم الجزء غير صحيح');
    }
    var done = raceDoneStr_(member.done);
    done = done.substring(0, juz - 1) + (p.done ? '1' : '0') + done.substring(juz);
    setCell_(raceMembersSheet_(), member._row, 'done', 'j' + done);
    var count = 0;
    for (var i = 0; i < done.length; i++) if (done.charAt(i) === '1') count++;
    var finishedAt = member.finishedAt || '';
    if (count >= 30 && !finishedAt) {
      finishedAt = new Date().toISOString();
      setCell_(raceMembersSheet_(), member._row, 'finishedAt', finishedAt);
    }
    if (count < 30 && finishedAt) {
      finishedAt = '';
      setCell_(raceMembersSheet_(), member._row, 'finishedAt', '');
    }
    var race = findRace_(member.raceId);
    return ok_({ member: publicRaceMember_(findRaceMember_(member.id)),
      members: race ? raceMembersOf_(race.id) : [] });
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
    var WRITE_ACTIONS = { logVisit: 1, createKhatma: 1, reservePart: 1, completePart: 1, releasePart: 1, setBookmark: 1, deleteKhatma: 1, setAdminPin: 1, setMemorialFee: 1, setFeePaid: 1, createHifzPlan: 1, createHifzCircle: 1, joinHifzCircle: 1, addHifzPlanTarget: 1, createRace: 1, joinRace: 1, raceMark: 1, markMemorized: 1, markReviewed: 1, unmarkMemorized: 1, deleteHifz: 1, heartbeat: 1, logPlay: 1 };
    if (!WRITE_ACTIONS[action]) return ACTIONS[action](params);
    var lock = LockService.getScriptLock();
    lock.waitLock(15000);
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

var PRESENCE_HEADERS = ['deviceId', 'mode', 'lastSeen'];
function presenceSheet_() { return sheet_('Presence', PRESENCE_HEADERS); }
var PLAY_HEADERS = ['kind', 'day'];
function playsSheet_() { return sheet_('Plays', PLAY_HEADERS); }

// Live presence + play counters (Mohamed, 2026-11-29): the site pings
// a heartbeat while any audio plays (reader / listen / ruqyah /
// radio); adminPresence reports who is listening right now (a
// heartbeat seen within the last 90 seconds) plus all-time play
// counts per kind for the admin dashboard's new section.
ACTIONS.heartbeat = function (p) { var deviceId = String((p && p.deviceId) || '').slice(0, 64); var mode = String((p && p.mode) || '').slice(0, 16); if (!deviceId || !mode) return err_('بيانات ناقصة'); var sh = presenceSheet_(); var nowTs = tsStr_(new Date()); var rows = sh.getDataRange().getValues(); var found = -1; for (var i = 1; i < rows.length; i++) { if (String(rows[i][0]) === deviceId) { found = i; break; } } if (found >= 0) { sh.getRange(found + 1, 2, 1, 2).setValues([[mode, nowTs]]); } else { sh.appendRow([deviceId, mode, nowTs]); } var cutoff = tsStr_(new Date(Date.now() - 600000)); for (var j = rows.length - 1; j >= 1; j--) { if (j !== found && String(rows[j][2]) < cutoff) sh.deleteRow(j + 1); } return ok_({ beat: true }); };
ACTIONS.logPlay = function (p) { var kind = String((p && p.kind) || '').slice(0, 16); if (!kind) return err_('نوع التشغيل مطلوب'); playsSheet_().appendRow([kind, dayStr_(new Date())]); return ok_({ logged: true }); };
ACTIONS.adminPresence = function (p) { if (!isAdmin_(p && p.pin)) return err_('الرقم السري غير صحيح'); var cutoff = tsStr_(new Date(Date.now() - 90000)); var byMode = { reader: 0, listen: 0, radio: 0, ruqyah: 0 }; var nowCount = 0; var rows = presenceSheet_().getDataRange().getValues(); for (var i = 1; i < rows.length; i++) { if (String(rows[i][2]) >= cutoff) { nowCount++; var m = String(rows[i][1]); if (byMode[m] !== undefined) byMode[m]++; } } var plays = { reader: 0, listen: 0, radio: 0, ruqyah: 0 }; var pr = playsSheet_().getDataRange().getValues(); for (var k = 1; k < pr.length; k++) { var kind = String(pr[k][0]); if (plays[kind] !== undefined) plays[kind]++; } return ok_({ listeningNow: nowCount, byMode: byMode, plays: plays }); };
