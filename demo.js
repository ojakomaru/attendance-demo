(function () {
  'use strict';
  var PREFIX = 'demo_attendance';
  var SHEETS_KEY = PREFIX + '_sheets';
  var RealDate = window.Date;
  var HOUR = 3600000;
  var DAY = 24 * HOUR;

  function offsetFor(ms) {
    var jst = new RealDate(ms + 9 * HOUR);
    var day = jst.getUTCDay();
    if (day >= 1 && day <= 4) return 0;
    if (day === 5 && jst.getUTCHours() < 15) return 0;
    var midnight = RealDate.UTC(jst.getUTCFullYear(), jst.getUTCMonth(), jst.getUTCDate());
    var monday = midnight + ((8 - day) % 7) * DAY + 10 * HOUR - 9 * HOUR;
    return monday - ms;
  }
  var OFFSET = offsetFor(RealDate.now());
  var Date = class extends RealDate {
    constructor(...args) { if (args.length) super(...args); else super(RealDate.now() + OFFSET); }
    static now() { return RealDate.now() + OFFSET; }
  };

  var today = new Date(Date.now() + 9 * HOUR).toISOString().slice(0, 10);
  function addDays(date, n) { return new RealDate(RealDate.parse(date + 'T00:00:00Z') + n * DAY).toISOString().slice(0, 10); }
  var weekdayNow = new RealDate(today + 'T00:00:00Z').getUTCDay();
  var saturday = addDays(today, (6 - weekdayNow + 7) % 7);
  var monday = addDays(today, -((weekdayNow + 6) % 7));

  var store = null;
  try { store = JSON.parse(window.localStorage.getItem(SHEETS_KEY)); } catch (e) { store = null; }
  var SAMPLE = 2; // 下の見本の授業を変えたら、1つ増やす
  var fresh = !store || store.week !== monday || store.sample !== SAMPLE; // 週か見本が変わったら、架空の授業を作り直す
  if (fresh) store = { week: monday, sample: SAMPLE, books: {} };
  var books = store.books;
  function save() { try { window.localStorage.setItem(SHEETS_KEY, JSON.stringify(store)); } catch (e) { /* 残せなくても、開いている間は動く */ } }

  function sheetOf(name) {
    if (!books[name]) books[name] = [];
    var grid = books[name];
    return {
      getLastRow: function () { var n = grid.length; while (n && grid[n - 1].every(function (v) { return v === ''; })) n--; return n; },
      getRange: function (row, col, rows, cols) {
        return {
          setNumberFormat: function () { return this; },
          setValues: function (v) { v.forEach(function (r, i) { grid[row - 1 + i] = r.slice(0, cols); }); },
          getValues: function () { return grid.slice(row - 1, row - 1 + rows).map(function (r) { return r.slice(); }); }
        };
      }
    };
  }

  function text(type, v) { var o = { type: type }; o[type] = v ? [{ plain_text: v }] : []; return o; }
  function multi(names) { return { type: 'multi_select', multi_select: names.map(function (n) { return { name: n }; }) }; }
  function classPage(id, name, day) { return { id: 'p' + id, properties: { '✏️クラス名': text('title', name), '🔒ID': text('rich_text', id), '✏️曜日': multi([day]), '✏️閉講': { type: 'checkbox', checkbox: false } } }; }
  function staffPage(id, name, userId, kinds) { return { id: 'p' + id, properties: { '✏️呼び名': text('title', name), '🔒ID': text('rich_text', id), '✏️LINE userId': text('rich_text', userId), '✏️活動区分': multi(kinds) } }; }
  function studentPage(id, name) { return { id: 'p' + id, properties: { '✏️氏名': text('title', name), '🔒ID': text('rich_text', id), '✏️表記ゆれ': text('rich_text', ''), '✏️参加クラス': { type: 'relation', relation: [] } } }; }
  var db = {
    dbc: [classPage('C901', 'サンプル中級', '土'), classPage('C902', 'サンプル初級', '日'), classPage('C903', 'サンプルティーンズ', '土')],
    dbs: [studentPage('S901', 'テスト太郎'), studentPage('S902', 'テスト花子')],
    dbf: [staffPage('T901', 'サンプル先生', 'U-lecturer', ['講師'])]
  };
  var columns = { dbc: 'classes', dbs: 'students', dbf: 'staff' };
  var props = {
    ROSTER_NOTION_TOKEN: 'dummy', ROSTER_CLASSES_DB_ID: 'dbc', ROSTER_STUDENTS_DB_ID: 'dbs', ROSTER_STAFF_DB_ID: 'dbf',
    LOGIN_CHANNEL_ID: 'dummy', ANSWER_PAGE_URL: new URL('student/', document.currentScript.src).href
  };

  function reply(code, body) { return { getResponseCode: function () { return code; }, getContentText: function () { return JSON.stringify(body); } }; }
  var UrlFetchApp = {
    fetch: function (url, opt) {
      if (url.indexOf('/oauth2/') >= 0) { // LINE の確認の代わり
        var m = /^token:(.+)$/.exec(opt.payload.id_token);
        return reply(m ? 200 : 400, m ? { sub: m[1] } : {});
      }
      var hit = url.match(/databases\/([^/]+)(\/query)?$/);
      if (hit[2]) return reply(200, { results: db[hit[1]], has_more: false });
      var types = ROSTER_COLUMNS[columns[hit[1]]];
      return reply(200, { properties: Object.fromEntries(Object.entries(types).map(function (e) { return [e[0], { type: e[1] }]; })) });
    }
  };
  var Utilities = { sleep: function () {}, getUuid: function () { return window.crypto.randomUUID(); } };
  var PropertiesService = { getScriptProperties: function () { return { getProperty: function (k) { return props[k] || null; } }; } };
  var SpreadsheetApp = { getActive: function () { return { getSheetByName: sheetOf, insertSheet: sheetOf }; }, flush: function () {} };
  var LockService = { getScriptLock: function () { return { waitLock: function () {}, releaseLock: function () {} }; } };
  var ContentService = { createTextOutput: function (s) { return { setMimeType: function () { return this; }, getContent: function () { return s; } }; }, MimeType: { JSON: 'json' } };

  

var ATTEND = '出席';
var ABSENT = '欠席';

var PENDING_MARK = '（確認待ち）';
var WEEKDAY_NAMES_ = ['日', '月', '火', '水', '木', '金', '土'];

var NAME_BREAKERS_ = /[、,，・\/／。()（）※&＆]|(さん|くん|君|ちゃん|様|先生)と/;


function buildSchedule(input) {
  var warnings = [];
  var classById = indexById_(input.classes);
  var studentById = indexById_(input.students);
  var latest = {};
  var late = [];

  input.answers.forEach(function (a) {
    if (!studentById[a.studentId]) {
      warnings.push('名簿にない人の回答があるので数えていません（' + a.studentId + '）');
      return;
    }
    if (a.status !== ATTEND && a.status !== ABSENT) {
      warnings.push('出欠が「出席」「欠席」でない回答があるので数えていません（' + a.studentId + '）');
      return;
    }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(a.date)) {
      warnings.push('授業日が読めない回答があるので数えていません（' + studentById[a.studentId].name + '）');
      return;
    }
    if (!a.manual && input.deadline && Date.parse(a.at) > Date.parse(input.deadline)) {
      late.push(a);
      warnings.push('締め切りのあとの回答は数えていません（' + studentById[a.studentId].name + '・' + a.date + '・' + a.status + '）');
      return;
    }
    var key = [a.studentId, a.classId, a.date].join('|');
    if (!latest[key] || Date.parse(a.at) >= Date.parse(latest[key].at)) latest[key] = a;
  });

  var pendingLatest = {};
  (input.pending || []).forEach(function (a) {
    var name = pendingName_(a.name);
    if (!name || (a.status !== ATTEND && a.status !== ABSENT)) {
      warnings.push('確認待ちの回答に、名前か出欠が読めないものがあります（' + a.classId + '・' + a.date + '）');
      return;
    }
    if (input.deadline && Date.parse(a.at) > Date.parse(input.deadline)) {
      late.push(a);
      warnings.push('締め切りのあとの回答は数えていません（確認待ちの ' + name + '・' + a.date + '・' + a.status + '）');
      return;
    }
    var key = [a.key || '', nameKeyLite_(name), a.classId, a.date].join('|');
    if (!pendingLatest[key] || Date.parse(a.at) >= Date.parse(pendingLatest[key].at)) {
      pendingLatest[key] = { name: name, classId: a.classId, date: a.date, status: a.status, at: a.at };
    }
  });

  var lessons = [];
  input.lessons.forEach(function (l) {
    var c = classById[l.classId];
    if (!c) { warnings.push('クラスの一覧にない授業は入れていません（' + l.classId + '）'); return; }
    if (c.closed) { warnings.push('閉講のクラスは入れていません（' + c.name + '）'); return; }
    var picked = input.students.filter(function (s) {
      var a = latest[[s.id, c.id, l.date].join('|')];
      return !!a && a.status === ATTEND;
    }).sort(function (x, y) { return x.id < y.id ? -1 : x.id > y.id ? 1 : 0; });
    var waiting = Object.keys(pendingLatest).map(function (k) { return pendingLatest[k]; }).filter(function (a) {
      return a.classId === c.id && a.date === l.date && a.status === ATTEND;
    }).sort(function (x, y) { return Date.parse(x.at) - Date.parse(y.at); });
    lessons.push({
      classId: c.id, date: l.date, teacher: l.teacher,
      lecturers: (l.lecturers || []).slice(), assistants: (l.assistants || []).slice(),
      studentIds: picked.map(function (s) { return s.id; }),
      pendingNames: waiting.map(function (a) { return a.name; }),
    });
  });
  lessons.sort(function (x, y) { return (x.date + x.classId) < (y.date + y.classId) ? -1 : 1; });
  lessons.forEach(function (l) { if (l.teacher === undefined) l.teacher = ''; });

  var hasPeople = function (l) { return l.studentIds.length + l.pendingNames.length + l.lecturers.length + l.assistants.length > 0; };
  var withPeople = lessons.filter(hasPeople);
  lessons.forEach(function (l) {
    if (!hasPeople(l)) warnings.push('参加する人がいないので文に入れていません（' + classById[l.classId].name + ' ' + l.date + '）');
  });
  if (withPeople.length === 0) return { text: '', lessons: lessons, late: late, warnings: warnings };

  var dates = [];
  withPeople.forEach(function (l) { if (dates.indexOf(l.date) < 0) dates.push(l.date); });
  dates.sort();

  var lines = ['【' + dates.map(shortDate_).join('・') + '参加予定】'];
  withPeople.forEach(function (l) {
    var c = classById[l.classId];
    var day = WEEKDAY_NAMES_[weekdayOf_(l.date)];
    var days = (c.days || []).map(function (d) { return d.charAt(0); });
    if (days.length && days.indexOf(day) < 0) warnings.push(c.name + ' の授業日 ' + l.date + ' は、クラスの曜日と違います。記録アプリで授業日を確かめてください');
    if (days.length && dates.filter(function (d) { return days.indexOf(WEEKDAY_NAMES_[weekdayOf_(d)]) >= 0; }).length > 1) {
      warnings.push(c.name + ' の曜日に当たる日が見出しに2つ以上あり、記録アプリが授業日を決められません');
    }
    if (!days.length && dates.length > 1) warnings.push(c.name + ' の曜日が空なので、記録アプリが授業日を決められないことがあります');

    var teacher = staffNames_(l.lecturers.length ? l.lecturers : [l.teacher]);
    if (!teacher) warnings.push(c.name + ' ' + l.date + ' の講師の名前がありません。投稿の前に足してください');
    lines.push('◆' + c.name + '　講師：' + teacher);
    lines.push('スタッフ：' + staffNames_(l.assistants));
    l.studentIds.forEach(function (id) {
      lines.push(postName_(studentById[id], input.students, warnings));
    });
    l.pendingNames.forEach(function (name) {
      lines.push(name + PENDING_MARK);
      warnings.push('確認待ちの名前があります。確かめてから投稿してください（' + c.name + ' ' + l.date + '・' + name + '）');
    });
    lines.push('');
  });

  return { text: lines.join('\n').replace(/\n+$/, ''), lessons: lessons, late: late, warnings: warnings };
}


function postName_(student, all, warnings) {
  var names = [student.name].concat(student.aliases || [])
    .map(function (n) { return String(n || '').replace(/[\s　]+/g, ''); })
    .filter(function (n) { return n && !NAME_BREAKERS_.test(n); });
  if (!names.length) {
    warnings.push(student.id + ' の名前は記録アプリが読めない字を含みます。表記ゆれに区切りのない呼び方を足してください');
    return student.name;
  }
  var name = names[0];
  var same = all.filter(function (s) {
    return [s.name].concat(s.aliases || []).some(function (n) { return nameKeyLite_(n) === nameKeyLite_(name); });
  });
  if (same.length > 1) warnings.push('同じ名前の人が2人以上います（' + same.map(function (s) { return s.id; }).join('、') + '）。記録アプリで要確認になります');
  return name;
}

function staffNames_(names) {
  return names.map(lineText_).filter(Boolean).join('、');
}


function lineText_(s) {
  return String(s || '').replace(/[\u0000-\u001f\u007f\u2028\u2029\s　]+/g, '').replace(/[◆【】※（）()：:]/g, '');
}


function pendingName_(s) {
  return lineText_(s).replace(/[、,，・\/／。&＆]/g, '');
}


function nameKeyLite_(s) {
  return String(s || '').normalize('NFKC')
    .replace(/[ぁ-ゖ]/g, function (ch) { return String.fromCharCode(ch.charCodeAt(0) + 0x60); })
    .replace(/\s+/g, '')
    .toLowerCase();
}

function indexById_(list) {
  var out = {};
  list.forEach(function (x) { out[x.id] = x; });
  return out;
}

function shortDate_(ymd) {
  var p = ymd.split('-');
  return Number(p[1]) + '/' + Number(p[2]);
}

function weekdayOf_(ymd) {
  var p = ymd.split('-').map(Number);
  return new Date(Date.UTC(p[0], p[1] - 1, p[2])).getUTCDay();
}



var ANSWER_SHEET = '回答';
var ANSWER_COLUMNS = ['回答日時', '受講生ID', 'クラスID', '授業日', '出欠', '手入力', 'LINE userId'];

var SUNDAY_DONE_HOUR = 23;


function answerRow_(a, now) {
  var checks = [
    [/^S\d{3,}$/, a.studentId, '受講生ID'],
    [/^C\d{3,}$/, a.classId, 'クラスID'],
    [/^\d{4}-\d{2}-\d{2}$/, a.date, '授業日'],
    [/^(出席|欠席)$/, a.status, '出欠'],
    [/^(U[0-9a-f]{32})?$/, a.userId || '', 'LINE userId'],
  ];
  checks.forEach(function (c) {
    if (typeof c[1] !== 'string' || !c[0].test(c[1])) throw new Error(c[2] + 'の形が違います');
  });
  if (!isDate_(a.date)) throw new Error('授業日の形が違います');
  return [now.toISOString(), a.studentId, a.classId, a.date, a.status, a.manual ? '1' : '', a.userId || ''];
}


function answerFromRow_(row) {
  return { at: stampText_(row[0]), studentId: String(row[1]), classId: String(row[2]), date: dateText_(row[3]), status: String(row[4]), manual: String(row[5]) === '1', userId: String(row[6]) };
}


function isDate_(s) {
  var t = /^\d{4}-\d{2}-\d{2}$/.test(s) ? Date.parse(s + 'T00:00:00Z') : NaN;
  return !isNaN(t) && new Date(t).toISOString().slice(0, 10) === s;
}

function isDateValue_(v) {
  return Object.prototype.toString.call(v) === '[object Date]';
}


function dateText_(v) {
  return isDateValue_(v) ? new Date(v.getTime() + 9 * 3600000).toISOString().slice(0, 10) : String(v).trim();
}

function stampText_(v) {
  return isDateValue_(v) ? v.toISOString() : String(v);
}


function deleteUntil_(now) {
  var jst = new Date(now.getTime() + 9 * 3600000); // 日本時間を UTC の読み方で扱う
  var back = jst.getUTCDay(); // 日曜からの日数
  if (back === 0 && jst.getUTCHours() < SUNDAY_DONE_HOUR) back = 7;
  return new Date(jst.getTime() - back * 86400000).toISOString().slice(0, 10);
}


function keptRows_(rows, until) {
  return rows.filter(function (r) {
    if (r.every(function (v) { return v === ''; })) return false;
    var d = dateText_(r[3]);
    return !isDate_(d) || d > until;
  }).map(textRow_);
}


function textRow_(r) {
  return [stampText_(r[0]), String(r[1]), String(r[2]), dateText_(r[3]), String(r[4]), String(r[5]), String(r[6])];
}



function tableSheet_(name, columns) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) writeRows_(sh, 1, [columns]);
  return sh;
}

function answerSheet_() {
  return tableSheet_(ANSWER_SHEET, ANSWER_COLUMNS);
}


function writeRows_(sh, startRow, rows) {
  sh.getRange(startRow, 1, rows.length, rows[0].length).setNumberFormat('@').setValues(rows);
}

function appendRow_(sh, row) {
  writeRows_(sh, sh.getLastRow() + 1, [row]);
}


function replaceRows_(sh, rows, oldCount, width) {
  var next = rows.slice();
  while (next.length < oldCount) next.push(new Array(width).fill(''));
  if (next.length) writeRows_(sh, 2, next); // 1回の書き込みで置きかえる（途中で止まっても、残す行が消えないように）
}


function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

function saveAnswer_(a) {
  var row = answerRow_(a, new Date());
  withLock_(function () {
    appendRow_(answerSheet_(), row);
  });
}

function readRows_(sh, width) {
  var n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, width || ANSWER_COLUMNS.length).getValues() : [];
}

function readAnswers_() {
  return readRows_(answerSheet_()).map(answerFromRow_);
}


function deleteFinishedAnswers() {
  return withLock_(function () {
    var sh = answerSheet_();
    var rows = readRows_(sh);
    var until = deleteUntil_(new Date());
    if (typeof clearFinishedPending_ === 'function') clearFinishedPending_(until);
    if (typeof clearFinishedStaffAnswers_ === 'function') clearFinishedStaffAnswers_(until);
    var kept = keptRows_(rows, until);
    var removed = rows.length - kept.length;
    if (removed) {
      replaceRows_(sh, kept, rows.length, ANSWER_COLUMNS.length);
      console.log('回答を ' + removed + ' 件消しました');
    }
    if (typeof deleteStaleDevices_ === 'function') deleteStaleDevices_(new Date());
    var bad = kept.filter(function (r) { return !isDate_(r[3]); }).length;
    if (bad) console.warn('授業日が読めない行が ' + bad + ' 件あります。消していません');
    return rows.length - kept.length;
  });
}


function setUpWeeklyDelete() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'deleteFinishedAnswers') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('deleteFinishedAnswers').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY)
    .atHour(SUNDAY_DONE_HOUR).inTimezone('Asia/Tokyo').create();
}



var ROSTER_NOTION_VERSION = '2022-06-28';


var ROSTER_COLUMNS = {
  classes: { 'クラス名': 'title', 'ID': 'rich_text', '曜日': 'multi_select', '閉講': 'checkbox' },
  students: { '氏名': 'title', 'ID': 'rich_text', '表記ゆれ': 'rich_text', '参加クラス': 'relation' },
  staff: { '呼び名': 'title', 'ID': 'rich_text', 'LINE userId': 'rich_text', '活動区分': 'multi_select' },
};


var ROSTER_MARK_RE = /^(?:\u270F\uFE0F?|\uD83D\uDD12)+\s*/;


function rosterUnmark_(properties) {
  var out = {};
  Object.keys(properties).forEach(function (name) {
    var plain = name.replace(ROSTER_MARK_RE, '');
    if (plain === name || !(plain in properties)) out[plain] = properties[name];
  });
  return out;
}


function rosterFromPages_(classPages, studentPages) {
  var out = { classes: [], students: [], warnings: [], logWarnings: [] };
  var classIdByPage = {};

  out.classes = usableRows_(classPages, 'クラス', 'クラス名', /^C\d{3,}$/, out).map(function (row) {
    var p = row.props;
    classIdByPage[row.page.id] = row.id;
    return {
      id: row.id,
      name: row.name,
      closed: p['閉講'].checkbox === true,
      days: (p['曜日'].multi_select || []).map(function (o) { return o.name; }),
    };
  });

  out.students = usableRows_(studentPages, '受講生', '氏名', /^S\d{3,}$/, out).map(function (row) {
    var p = row.props;
    var joined = p['参加クラス'];
    if (joined.has_more) rosterWarn_(out, '参加クラスが多すぎて、一部を読めていません', row);
    var classIds = [];
    (joined.relation || []).forEach(function (r) {
      if (classIdByPage[r.id]) classIds.push(classIdByPage[r.id]);
      else rosterWarn_(out, '参加クラスに、使えないクラスがあります（一覧にないか、ID がない行）', row);
    });
    return {
      id: row.id,
      name: row.name,
      aliases: rosterText_(p['表記ゆれ']).split(/[、,，\n]/).map(function (v) { return v.trim(); }).filter(Boolean),
      classIds: classIds,
    };
  });

  return out;
}


function staffFromPages_(pages) {
  var out = { staff: [], warnings: [], logWarnings: [] };
  out.staff = usableRows_(pages, 'スタッフ', '呼び名', /^T\d{3,}$/, out).map(function (row) {
    var p = row.props;
    return {
      id: row.id,
      name: row.name,
      userId: rosterText_(p['LINE userId']),
      kinds: (p['活動区分'].multi_select || []).map(function (o) { return o.name; }),
    };
  });
  return out;
}


function usableRows_(pages, kind, titleColumn, idPattern, out) {
  var rows = pages.map(function (page) {
    var props = rosterUnmark_(page.properties);
    return { page: page, props: props, id: rosterText_(props['ID']).normalize('NFKC'), name: rosterText_(props[titleColumn]) };
  });
  var count = {};
  rows.forEach(function (row) { if (row.id) count[row.id] = (count[row.id] || 0) + 1; });
  return rows.filter(function (row) {
    if (!row.name) {
      if (row.id) rosterWarn_(out, titleColumn + 'が空の行は使っていません', row);
      return false;
    }
    var problem = !row.id ? 'ID が空の' : !idPattern.test(row.id) ? 'ID の形が違う' : count[row.id] > 1 ? 'ID が重なっている' : '';
    if (problem) rosterWarn_(out, problem + kind + 'は使っていません', row);
    return !problem;
  });
}

function rosterWarn_(out, message, row) {
  out.warnings.push(message + '（' + (row.id || 'ID なし') + '・' + (row.name || '名前なし') + '）');
  out.logWarnings.push(message + '（' + (row.id || 'ページ ' + row.page.id) + '）');
}

function rosterText_(prop) {
  var parts = prop ? prop.title || prop.rich_text || [] : [];
  return parts.map(function (t) { return t.plain_text; }).join('').trim();
}


function checkRosterColumns_(db, kind, label) {
  var want = ROSTER_COLUMNS[kind];
  var have = rosterUnmark_(db.properties);
  var bad = Object.keys(want).filter(function (name) {
    var col = have[name];
    return !col || col.type !== want[name];
  });
  if (bad.length) throw new Error(label + 'の列がないか、型が違います：' + bad.join('、'));
}


function rosterFetch_(method, path, payload) {
  var token = rosterProp_('ROSTER_NOTION_TOKEN');
  for (var i = 0; ; i++) {
    var res = UrlFetchApp.fetch('https://api.notion.com/v1/' + path, {
      method: method,
      contentType: 'application/json',
      headers: { Authorization: 'Bearer ' + token, 'Notion-Version': ROSTER_NOTION_VERSION },
      payload: payload ? JSON.stringify(payload) : undefined,
      muteHttpExceptions: true,
    });
    var code = res.getResponseCode();
    if (code === 200) return JSON.parse(res.getContentText());
    if (i >= 3 || !(code === 429 || code >= 500)) throw new Error('Notion ' + code);
    Utilities.sleep(1000 * (i + 1));
  }
}

function rosterProp_(key) {
  var v = PropertiesService.getScriptProperties().getProperty(key);
  if (!v) throw new Error('スクリプト プロパティ ' + key + ' がありません');
  return v;
}

function rosterQueryAll_(dbId) {
  var pages = [];
  var cursor;
  do {
    var res = rosterFetch_('post', 'databases/' + dbId + '/query', cursor ? { page_size: 100, start_cursor: cursor } : { page_size: 100 });
    Array.prototype.push.apply(pages, res.results);
    cursor = res.has_more ? res.next_cursor : null;
  } while (cursor);
  return pages;
}


function rosterExcludedIds_() {
  var v = PropertiesService.getScriptProperties().getProperty('EXCLUDED_CLASS_IDS') || '';
  return v.split(/[,、\s]+/).filter(Boolean);
}


function loadRoster_() {
  var classesId = rosterProp_('ROSTER_CLASSES_DB_ID');
  var studentsId = rosterProp_('ROSTER_STUDENTS_DB_ID');
  checkRosterColumns_(rosterFetch_('get', 'databases/' + classesId), 'classes', 'クラスの一覧');
  checkRosterColumns_(rosterFetch_('get', 'databases/' + studentsId), 'students', '受講生の一覧');
  var roster = rosterFromPages_(rosterQueryAll_(classesId), rosterQueryAll_(studentsId));
  var excluded = rosterExcludedIds_();
  roster.classes = roster.classes.filter(function (c) { return excluded.indexOf(c.id) < 0; });
  return roster;
}


function loadStaff_() {
  var staffId = rosterProp_('ROSTER_STAFF_DB_ID');
  checkRosterColumns_(rosterFetch_('get', 'databases/' + staffId), 'staff', 'スタッフの一覧');
  return staffFromPages_(rosterQueryAll_(staffId));
}


function checkRoster() {
  var r = loadRoster_();
  console.log('クラス ' + r.classes.length + ' 件（閉講 ' + r.classes.filter(function (c) { return c.closed; }).length + '）、受講生 ' + r.students.length + ' 件、知らせ ' + r.warnings.length + ' 件');
  var s = loadStaff_();
  console.log('スタッフ ' + s.staff.length + ' 件（講師 ' + s.staff.filter(function (x) { return x.kinds.indexOf('講師') >= 0; }).length +
    '・講師で LINE userId あり ' + s.staff.filter(function (x) { return x.kinds.indexOf('講師') >= 0 && x.userId; }).length + '）、知らせ ' + s.warnings.length + ' 件');
  r.logWarnings.concat(s.logWarnings).forEach(function (w) { console.warn(w); });
}



var ROUND_SHEET = '授業のURL';
var ROUND_COLUMNS = ['回の合言葉', 'クラスID', 'クラス名', '授業日', 'コメント', '作成者のスタッフID', '作成日時', '状態'];
var ROUND_ACTIVE = '有効';
var ROUND_CANCELLED = '取り消し';
var COMMENT_MAX = 200;
var LECTURER_KIND = '講師';
var PAUSED_KIND = '活動停止中';


function fail_(code) {
  var e = new Error(code);
  e.code = code;
  throw e;
}

function str_(v) {
  return typeof v === 'string' ? v : '';
}

function newSecret_() {
  return Utilities.getUuid().replace(/-/g, '');
}


function safeCell_(s) {
  return String(s).replace(/^[=+\-@]/, function (ch) { return String.fromCharCode(ch.charCodeAt(0) + 0xFEE0); });
}


function jstDay_(now) {
  return new Date(now.getTime() + 9 * 3600000).toISOString().slice(0, 10);
}


function deadlineFor_(date) {
  var t = Date.parse(date + 'T00:00:00Z');
  var back = (new Date(t).getUTCDay() + 2) % 7 || 7; // 金曜（5）からの日数。金曜の授業は7日
  return new Date(t - back * 86400000 + 7 * 3600000); // 16:00 JST = 07:00 UTC
}


function lastDeadline_(now) {
  var day = jstDay_(now);
  var t = Date.parse(day + 'T00:00:00Z');
  var back = (new Date(t).getUTCDay() + 2) % 7;
  var friday = t - back * 86400000 + 7 * 3600000;
  if (friday > now.getTime()) friday -= 7 * 86400000;
  return new Date(friday);
}


function lessonEnd_(date) {
  return new Date(Date.parse(date + 'T00:00:00+09:00') + 86400000);
}


function roundState_(round, now) {
  if (!round) return 'unknown';
  if (round.state !== ROUND_ACTIVE) return 'cancelled';
  if (!isDate_(round.date)) return 'unknown'; // シートを手で直して授業日が読めない行は、受け付けない
  if (now.getTime() >= lessonEnd_(round.date).getTime()) return 'ended';
  if (now.getTime() >= deadlineFor_(round.date).getTime()) return 'closed';
  return 'open';
}


function roundFromRow_(row, index) {
  return {
    index: index, token: String(row[0]), classId: String(row[1]), className: String(row[2]), date: dateText_(row[3]),
    comment: String(row[4]), staffId: String(row[5]), createdAt: stampText_(row[6]), state: String(row[7]),
  };
}

function roundRow_(r) {
  return [r.token, r.classId, r.className, r.date, r.comment, r.staffId, r.createdAt, r.state];
}

function roundSheet_() {
  return tableSheet_(ROUND_SHEET, ROUND_COLUMNS);
}

function readRounds_() {
  return readRows_(roundSheet_(), ROUND_COLUMNS.length).map(roundFromRow_).filter(function (r) { return r.token; });
}

function findRound_(token) {
  var t = str_(token);
  return t ? readRounds_().filter(function (r) { return r.token === t; })[0] || null : null;
}

function writeRound_(round) {
  writeRows_(roundSheet_(), round.index + 2, [roundRow_(round)]);
}



function verifyIdToken_(idToken) {
  if (!str_(idToken)) fail_('auth');
  var res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
    method: 'post',
    payload: { id_token: idToken, client_id: rosterProp_('LOGIN_CHANNEL_ID') },
    muteHttpExceptions: true,
  });
  var code = res.getResponseCode();
  if (code === 400) fail_('auth'); // 期限切れ・形の違うトークン
  if (code !== 200) throw new Error('LINE ' + code);
  var sub = str_(JSON.parse(res.getContentText()).sub);
  if (!sub) fail_('auth');
  return sub;
}


function isLecturer_(staff) {
  return staff.kinds.indexOf(LECTURER_KIND) >= 0 && staff.kinds.indexOf(PAUSED_KIND) < 0;
}


function adminStaffIds_() {
  var v = PropertiesService.getScriptProperties().getProperty('ADMIN_STAFF_IDS') || '';
  return v.split(/[,、\s]+/).filter(Boolean);
}


function teacher_(idToken) {
  var userId = verifyIdToken_(idToken);
  var all = loadStaff_().staff;
  var mine = all.filter(function (s) { return s.userId === userId; }).sort(function (x, y) { return x.id < y.id ? -1 : 1; });
  var ids = mine.map(function (s) { return s.id; });
  var lecturer = mine.filter(isLecturer_)[0] || null;
  var admins = adminStaffIds_();
  var admin = ids.some(function (id) { return admins.indexOf(id) >= 0; });
  var assistant = mine.filter(isAssistant_)[0] || null;
  if (!lecturer && !assistant && !admin) fail_('notLecturer');
  return { all: all, ids: ids, lecturer: lecturer, assistant: assistant, admin: admin };
}

function canManage_(me, round) {
  return me.admin || (!!me.lecturer && me.ids.indexOf(round.staffId) >= 0);
}



function callMessage_(round, url) {
  var day = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][weekdayOf_(round.date)];
  var friday = shortDate_(jstDay_(deadlineFor_(round.date)));
  var lines = [
    '【Attendance / しゅっけつ】',
    round.className + '　' + shortDate_(round.date) + ' (' + day + ')',
    'Please answer by Friday ' + friday + ', 4 PM.',
    'きんようび（' + friday + '）の ごご4じ までに こたえてください。',
  ];
  if (round.comment) lines.push(round.comment);
  lines.push(url);
  return lines.join('\n');
}

function roundResult_(round, me) {
  var url = rosterProp_('ANSWER_PAGE_URL') + '?k=' + round.token;
  return {
    k: round.token, classId: round.classId, className: round.className, date: round.date, comment: round.comment,
    url: url, message: callMessage_(round, url), canManage: canManage_(me, round),
  };
}


function teacherHome_(req, now) {
  var me = teacher_(req.idToken);
  var classes = loadRoster_().classes.filter(function (c) { return !c.closed; })
    .map(function (c) { return { id: c.id, name: c.name, days: c.days }; });
  var canAnswer = !!(me.lecturer || me.assistant);
  var canManage = !!(me.lecturer || me.admin);
  var today = jstDay_(now);
  var all = readRounds_();
  var rounds = all.filter(function (r) { return r.state === ROUND_ACTIVE && isDate_(r.date) && r.date >= today; })
    .sort(function (x, y) { return (x.date + x.classId) < (y.date + y.classId) ? -1 : 1; });
  return {
    canCreate: !!me.lecturer, canManage: canManage, canAnswer: canAnswer,
    lessons: canAnswer ? teacherLessons_(classes, me, now) : [],
    classes: canManage ? classes : [],
    rounds: canManage ? rounds.map(function (r) { return roundResult_(r, me); }) : [],
  };
}


function createRound_(req, now) {
  var me = teacher_(req.idToken);
  if (!me.lecturer) fail_('notLecturer');
  var cls = loadRoster_().classes.filter(function (c) { return c.id === req.classId && !c.closed; })[0];
  if (!cls) fail_('class');
  var date = str_(req.date);
  if (!isDate_(date)) fail_('date');
  if (date < jstDay_(now)) fail_('past');
  var comment = cleanComment_(req.comment);
  rosterProp_('ANSWER_PAGE_URL'); // 設定がないときは、行を足す前に止める

  return withLock_(function () {
    var same = readRounds_().filter(function (r) { return r.state === ROUND_ACTIVE && r.classId === cls.id && r.date === date; })[0];
    if (same) return { created: false, round: roundResult_(same, me) };
    if (now.getTime() >= deadlineFor_(date).getTime()) fail_('deadline');
    var round = {
      token: newSecret_(), classId: cls.id, className: cls.name, date: date, comment: comment,
      staffId: me.lecturer.id, createdAt: now.toISOString(), state: ROUND_ACTIVE,
    };
    appendRow_(roundSheet_(), roundRow_(round));
    return { created: true, round: roundResult_(round, me) };
  });
}

function cleanComment_(v) {
  var s = str_(v).replace(/\r\n?/g, '\n').trim();
  if (s.length > COMMENT_MAX) fail_('comment');
  return safeCell_(s);
}


function managedRound_(me, token) {
  if (!me.lecturer && !me.admin) fail_('notLecturer');
  var round = findRound_(token);
  if (!round) fail_('unknown');
  if (!canManage_(me, round)) fail_('forbidden');
  if (round.state !== ROUND_ACTIVE) fail_('cancelled');
  return round;
}


function editComment_(req, now) {
  var me = teacher_(req.idToken);
  var comment = cleanComment_(req.comment);
  return withLock_(function () {
    var round = managedRound_(me, req.k);
    round.comment = comment;
    writeRound_(round);
    return { round: roundResult_(round, me) };
  });
}


function cancelRound_(req, now) {
  var me = teacher_(req.idToken);
  return withLock_(function () {
    var round = managedRound_(me, req.k);
    round.state = ROUND_CANCELLED;
    writeRound_(round);

    var sh = answerSheet_();
    var rows = readRows_(sh);
    var kept = rows.filter(function (r) { return !(String(r[2]) === round.classId && dateText_(r[3]) === round.date); }).map(textRow_);
    if (kept.length !== rows.length) replaceRows_(sh, kept, rows.length, ANSWER_COLUMNS.length);
    clearPendingAnswers_(function (token) { return token === round.token; });
    return {};
  });
}



function roundInfo_(req, now) {
  var all = readRounds_();
  var opened = all.filter(function (r) { return r.token === str_(req.k); })[0] || null;
  var state = roundState_(opened, now);
  if (state !== 'open') return { state: state };
  var others = all.filter(function (r) { return r.token !== opened.token && roundState_(r, now) === 'open'; })
    .sort(function (x, y) { return (x.date + x.classId) < (y.date + y.classId) ? -1 : 1; });
  return {
    state: state,
    rounds: [opened].concat(others).map(function (r) { return { k: r.token, className: r.className, date: r.date, comment: r.comment }; }),
    people: deviceNames_(req.device),
  };
}



var DEVICE_SHEET = '端末';
var DEVICE_COLUMNS = ['端末の合言葉', '受講生ID', '状態', '登録日時', '最後に使った日時', '入力された名前'];
var DEVICE_OK = '登録済み';
var DEVICE_WAIT = '確認待ち';
var DEVICE_NG = '却下';

var PENDING_SHEET = '確認待ち';
var PENDING_COLUMNS = ['端末の合言葉', '入力された名前', '回の合言葉', '出欠', '回答日時', '状態', '受講生ID'];
var PENDING_WAIT = '待ち';
var PENDING_DONE = '承認';
var PENDING_NG = '却下';


var DEVICE_KEEP_YEARS = 1;

var NAME_MAX = 50;

var NAMES_PER_DEVICE = 10;
var PENDING_PER_ROUND = 100;



function matchKey_(s) {
  var k = nameKeyLite_(s).replace(/^[「『(【]+/, '').replace(/[」』)】、。,.!?]+$/, '');
  var honorifics = ['さん', '先生', 'くん', 'ちゃん', '様'].map(nameKeyLite_);
  var changed = true;
  while (changed) {
    changed = false;
    honorifics.forEach(function (h) {
      if (k.length > h.length && k.slice(-h.length) === h) {
        k = k.slice(0, -h.length);
        changed = true;
      }
    });
  }
  return k;
}


function findStudents_(students, name) {
  var key = matchKey_(name);
  if (!key) return [];
  return students.filter(function (s) {
    return [s.name].concat(s.aliases || []).some(function (n) { return matchKey_(n) === key; });
  });
}


function cleanName_(v) {
  var s = str_(v).trim();
  if (!s || s.length > NAME_MAX || /[\u0000-\u001f\u007f\u2028\u2029]/.test(s) || !matchKey_(pendingName_(s))) fail_('name');
  return safeCell_(s);
}


function deviceSheet_() {
  return tableSheet_(DEVICE_SHEET, DEVICE_COLUMNS);
}

function deviceFromRow_(row, index) {
  return {
    index: index, token: String(row[0]), studentId: String(row[1]), state: String(row[2]),
    createdAt: stampText_(row[3]), usedAt: stampText_(row[4]), name: String(row[5]),
  };
}

function deviceRow_(d) {
  return [d.token, d.studentId, d.state, d.createdAt, d.usedAt, d.name];
}

function readDevices_() {
  return readRows_(deviceSheet_(), DEVICE_COLUMNS.length).map(deviceFromRow_).filter(function (d) { return d.token; });
}

function writeDevice_(d) {
  writeRows_(deviceSheet_(), d.index + 2, [deviceRow_(d)]);
}

function findDevice_(devices, token, name) {
  var key = matchKey_(name);
  return devices.filter(function (d) { return d.token === token && matchKey_(d.name) === key; })[0] || null;
}


function deviceNames_(token) {
  var t = str_(token);
  if (!t) return [];
  return readDevices_().filter(function (d) { return d.token === t && d.state !== DEVICE_NG; }).map(function (d) { return d.name; });
}

function pendingSheet_() {
  return tableSheet_(PENDING_SHEET, PENDING_COLUMNS);
}

function pendingFromRow_(row, index) {
  return {
    index: index, token: String(row[0]), name: String(row[1]), roundToken: String(row[2]), status: String(row[3]),
    at: stampText_(row[4]), state: String(row[5]).trim(), studentId: String(row[6]).normalize('NFKC').trim(),
  };
}

function pendingRow_(p) {
  return [p.token, p.name, p.roundToken, p.status, p.at, p.state, p.studentId];
}

function readPending_() {
  return readRows_(pendingSheet_(), PENDING_COLUMNS.length).map(pendingFromRow_).filter(function (p) { return p.token; });
}

function writePending_(p) {
  writeRows_(pendingSheet_(), p.index + 2, [pendingRow_(p)]);
}


function clearPendingAnswers_(match) {
  readPending_().forEach(function (p) {
    if (!(p.status || p.at) || !match(p.roundToken)) return;
    p.status = '';
    p.at = '';
    writePending_(p);
  });
}


function clearFinishedPending_(until) {
  var dates = {};
  readRounds_().forEach(function (r) { dates[r.token] = r.date; });
  clearPendingAnswers_(function (token) { return !!dates[token] && dates[token] <= until; });
}


function deleteStaleDevices_(now) {
  var limit = new Date(now.getTime());
  limit.setUTCFullYear(limit.getUTCFullYear() - DEVICE_KEEP_YEARS);
  var filled = function (r) { return !r.every(function (v) { return v === ''; }); };
  var sh = deviceSheet_();
  var rows = readRows_(sh, DEVICE_COLUMNS.length);
  var remains = {};
  var kept = [];
  var removed = 0;
  var unreadable = 0;
  rows.filter(filled).forEach(function (r) {
    var d = deviceFromRow_(r, 0);
    var used = /^\d{4}-\d{2}-\d{2}T/.test(d.usedAt) ? Date.parse(d.usedAt) : NaN;
    if (isNaN(used)) unreadable++;
    if (used < limit.getTime()) {
      removed++;
    } else {
      remains[d.token + '\n' + matchKey_(d.name)] = true;
      kept.push(deviceRow_(d));
    }
  });
  if (unreadable) console.warn('最後に使った日時が読めない端末の行が ' + unreadable + ' 件あります。消していません');

  var psh = pendingSheet_();
  var prows = readRows_(psh, PENDING_COLUMNS.length);
  var pkept = prows.filter(filled).map(pendingFromRow_)
    .filter(function (p) { return remains[p.token + '\n' + matchKey_(p.name)] || p.status !== ''; }).map(pendingRow_);
  if (pkept.length !== prows.length) replaceRows_(psh, pkept, prows.length, PENDING_COLUMNS.length);
  if (!removed) return 0;
  replaceRows_(sh, kept, rows.length, DEVICE_COLUMNS.length);
  console.log('1年使われていない端末の行を ' + removed + ' 件消しました');
  return removed;
}


function pendingFor_(token, name, roundToken) {
  var key = matchKey_(name);
  var rows = readPending_();
  var found = rows.filter(function (p) { return p.token === token && p.roundToken === roundToken && matchKey_(p.name) === key; })[0];
  if (found) {
    if (found.state === PENDING_DONE) { // 承認した受講生が名簿から消え、また確認待ちになった
      found.state = PENDING_WAIT;
      writePending_(found);
    }
    return found;
  }
  var p = { index: readRows_(pendingSheet_(), PENDING_COLUMNS.length).length, token: token, name: name, roundToken: roundToken, status: '', at: '', state: PENDING_WAIT, studentId: '' };
  appendRow_(pendingSheet_(), pendingRow_(p));
  return p;
}



function applyApprovals_(students) {
  var known = {};
  students.forEach(function (s) { known[s.id] = true; });
  var pending = readPending_();
  var rounds = {};
  readRounds_().forEach(function (r) { rounds[r.token] = r; });
  var count = { approved: 0, rejected: 0, unknown: 0 };

  readDevices_().filter(function (d) { return d.state === DEVICE_WAIT; }).forEach(function (d) {
    var key = matchKey_(d.name);
    var rows = pending.filter(function (p) { return p.token === d.token && matchKey_(p.name) === key; });
    var rejected = rows.some(function (p) { return p.state === PENDING_NG; });
    var ids = rows.map(function (p) { return p.studentId; }).filter(Boolean);
    var id = ids.filter(function (x) { return known[x]; }).pop();
    if (!rejected && !id) {
      if (ids.length) count.unknown++;
      return;
    }
    d.state = rejected ? DEVICE_NG : DEVICE_OK;
    d.studentId = rejected ? '' : id;
    writeDevice_(d);
    rows.forEach(function (p) {
      var round = rounds[p.roundToken];
      if (!rejected && (p.status === ATTEND || p.status === ABSENT) && !isNaN(Date.parse(p.at)) &&
          round && round.state === ROUND_ACTIVE && isDate_(round.date) && /^C\d{3,}$/.test(round.classId)) {
        appendRow_(answerSheet_(), answerRow_({ studentId: id, classId: round.classId, date: round.date, status: p.status }, new Date(p.at)));
      }
      p.status = '';
      p.at = '';
      p.state = rejected ? PENDING_NG : PENDING_DONE;
      p.studentId = d.studentId;
      writePending_(p);
    });
    count[rejected ? 'rejected' : 'approved']++;
  });
  return count;
}


function 承認を反映する() {
  var students = loadRoster_().students;
  var c = withLock_(function () { return applyApprovals_(students); });
  console.log('承認 ' + c.approved + ' 件、却下 ' + c.rejected + ' 件、名簿にない受講生IDが入っているもの ' + c.unknown + ' 件');
}



function openRound_(token, now) {
  var round = findRound_(token);
  var state = roundState_(round, now);
  if (state !== 'open') fail_(state);
  return round;
}


function pendingFull_(roundToken) {
  return readPending_().filter(function (p) { return p.roundToken === roundToken && p.state === PENDING_WAIT; }).length >= PENDING_PER_ROUND;
}


function register_(req, now) {
  openRound_(req.k, now);
  var name = cleanName_(req.name);
  var students = loadRoster_().students;
  var hits = findStudents_(students, name);
  var studentId = hits.length === 1 ? hits[0].id : '';

  return withLock_(function () {
    var round = openRound_(req.k, now);
    applyApprovals_(students);
    var devices = readDevices_();
    var sent = str_(req.device);
    var token = sent && devices.some(function (d) { return d.token === sent; }) ? sent : newSecret_();
    var device = findDevice_(devices, token, name);
    if (device && device.state === DEVICE_NG) fail_('contact');

    if (!device) {
      if (devices.filter(function (d) { return d.token === token; }).length >= NAMES_PER_DEVICE || pendingFull_(round.token)) fail_('tooMany');
      if (!studentId) pendingFor_(token, name, round.token);
      device = { token: token, studentId: studentId, state: studentId ? DEVICE_OK : DEVICE_WAIT, createdAt: now.toISOString(), usedAt: now.toISOString(), name: name };
      appendRow_(deviceSheet_(), deviceRow_(device));
      return { device: token, who: name };
    }

    var known = students.some(function (s) { return s.id === device.studentId; });
    if (device.state === DEVICE_OK && !known) {
      device.state = DEVICE_WAIT;
      device.studentId = '';
    }
    device.usedAt = now.toISOString();
    writeDevice_(device);
    if (device.state === DEVICE_WAIT) {
      var row = pendingFor_(token, device.name, round.token);
      if (studentId) { // 名簿や表記ゆれが直って当たるようになった：承認と同じ扱いにする
        row.studentId = studentId;
        writePending_(row);
        applyApprovals_(students);
      }
    }
    return { device: token, who: device.name };
  });
}


function answer_(req, now) {
  openRound_(req.k, now);
  var status = str_(req.status);
  if (status !== ATTEND && status !== ABSENT) fail_('status');
  var students = loadRoster_().students;

  return withLock_(function () {
    var round = openRound_(req.k, now);
    applyApprovals_(students);
    var device = str_(req.device) ? findDevice_(readDevices_(), req.device, str_(req.who)) : null;
    if (!device) fail_('device'); // 覚えていない：画面は名前の入力を出す
    if (device.state === DEVICE_NG) fail_('contact');

    if (device.state === DEVICE_OK) {
      if (!students.some(function (s) { return s.id === device.studentId; })) fail_('contact'); // 名簿にいない（辞めた人）
      appendRow_(answerSheet_(), answerRow_({ studentId: device.studentId, classId: round.classId, date: round.date, status: status }, now));
    } else {
      var p = pendingFor_(device.token, device.name, round.token);
      p.status = status;
      p.at = now.toISOString();
      writePending_(p);
    }
    device.usedAt = now.toISOString();
    writeDevice_(device);
    return { status: status };
  });
}



var STAFF_ANSWER_SHEET = '先生の回答';
var STAFF_ANSWER_COLUMNS = ['回答日時', 'スタッフID', 'クラスID', '授業日', '出欠'];
var ASSISTANT_KIND = 'アシスタント';


function isAssistant_(staff) {
  return staff.kinds.indexOf(ASSISTANT_KIND) >= 0 && staff.kinds.indexOf(PAUSED_KIND) < 0;
}


function nextLessonDate_(days, now) {
  var wanted = (days || []).map(function (d) { return d.charAt(0); });
  var today = Date.parse(jstDay_(now) + 'T00:00:00Z');
  for (var i = 0; i < 7; i++) {
    var date = new Date(today + i * 86400000).toISOString().slice(0, 10);
    if (wanted.indexOf(WEEKDAY_NAMES_[weekdayOf_(date)]) >= 0) return date;
  }
  return '';
}


function lessonState_(date, now) {
  return now.getTime() >= deadlineFor_(date).getTime() ? 'closed' : 'open';
}


function lessonCancelled_(rounds, classId, date) {
  var same = rounds.filter(function (r) { return r.classId === classId && r.date === date; });
  return same.length > 0 && !same.some(function (r) { return r.state === ROUND_ACTIVE; });
}

function staffAnswerFromRow_(row, index) {
  return { index: index, at: stampText_(row[0]), staffId: String(row[1]), classId: String(row[2]), date: dateText_(row[3]), status: String(row[4]) };
}

function staffAnswerSheet_() {
  return tableSheet_(STAFF_ANSWER_SHEET, STAFF_ANSWER_COLUMNS);
}

function readStaffAnswers_() {
  return readRows_(staffAnswerSheet_(), STAFF_ANSWER_COLUMNS.length).map(staffAnswerFromRow_).filter(function (a) { return a.staffId; });
}


function teacherLessons_(classes, me, now) {
  var answers = readStaffAnswers_().filter(function (a) { return me.ids.indexOf(a.staffId) >= 0; });
  return classes.map(function (c) {
    var date = nextLessonDate_(c.days, now);
    if (!date) return null;
    var mine = answers.filter(function (a) { return a.classId === c.id && a.date === date; })[0];
    return {
      classId: c.id, className: c.name, date: date, state: lessonState_(date, now),
      until: jstDay_(deadlineFor_(date)), mine: mine ? mine.status : '',
    };
  }).filter(Boolean).sort(function (x, y) { return (x.date + x.classId) < (y.date + y.classId) ? -1 : 1; });
}

function teacherAnswer_(req, now) {
  var me = teacher_(req.idToken);
  var self = me.lecturer || me.assistant;
  if (!self) fail_('notLecturer');
  var status = str_(req.status);
  if (status !== ATTEND && status !== ABSENT) fail_('status');
  var cls = loadRoster_().classes.filter(function (c) { return c.id === req.classId && !c.closed; })[0];
  if (!cls) fail_('class');
  var date = str_(req.date);
  if (!date || date !== nextLessonDate_(cls.days, now)) fail_('date');

  return withLock_(function () {
    if (lessonState_(date, now) !== 'open') fail_('closed');
    var row = [now.toISOString(), self.id, cls.id, date, status];
    var found = readStaffAnswers_().filter(function (a) { return me.ids.indexOf(a.staffId) >= 0 && a.classId === cls.id && a.date === date; })[0];
    if (found) writeRows_(staffAnswerSheet_(), found.index + 2, [row]);
    else appendRow_(staffAnswerSheet_(), row);
    return { status: status };
  });
}


function addStaffAnswers_(lessonOf, staff, rounds, deadline) {
  var unknown = 0;
  var answers = readStaffAnswers_()
    .filter(function (a) { return isDate_(a.date) && deadlineFor_(a.date).getTime() === deadline.getTime(); })
    .sort(function (x, y) { return Date.parse(x.at) - Date.parse(y.at); });
  answers.forEach(function (a) {
    if (a.status === ABSENT) {
      var made = rounds.some(function (r) { return r.state === ROUND_ACTIVE && r.classId === a.classId && r.date === a.date && r.staffId === a.staffId; });
      if (made) lessonOf(a.classId, a.date).teacher = '';
      return;
    }
    if (a.status !== ATTEND) return;
    var who = staff.filter(function (s) { return s.id === a.staffId; })[0];
    if (who && isLecturer_(who)) lessonOf(a.classId, a.date).lecturers.push(who.name);
    else if (who && isAssistant_(who)) lessonOf(a.classId, a.date).assistants.push(who.name);
    else unknown++;
  });
  return unknown;
}


function clearFinishedStaffAnswers_(until) {
  var sh = staffAnswerSheet_();
  var rows = readRows_(sh, STAFF_ANSWER_COLUMNS.length);
  var kept = rows.filter(function (r) {
    if (r.every(function (v) { return v === ''; })) return false;
    var d = dateText_(r[3]);
    return !isDate_(d) || d > until;
  }).map(function (r) { return [stampText_(r[0]), String(r[1]), String(r[2]), dateText_(r[3]), String(r[4])]; });
  if (kept.length !== rows.length) replaceRows_(sh, kept, rows.length, STAFF_ANSWER_COLUMNS.length);
}



var REQUEST_MAX = 4000;

var ACTIONS = {
  teacherHome: function (req, now) { return teacherHome_(req, now); },
  createRound: function (req, now) { return createRound_(req, now); },
  editComment: function (req, now) { return editComment_(req, now); },
  cancelRound: function (req, now) { return cancelRound_(req, now); },
  teacherAnswer: function (req, now) { return teacherAnswer_(req, now); },
  roundInfo: function (req, now) { return roundInfo_(req, now); },
  register: function (req, now) { return register_(req, now); },
  answer: function (req, now) { return answer_(req, now); },
};

function doPost(e) {
  var out;
  try {
    var body = e && e.postData ? e.postData.contents : '';
    if (!body || body.length > REQUEST_MAX) fail_('request');
    var req;
    try { req = JSON.parse(body); } catch (x) { fail_('request'); }
    if (!req || !Object.prototype.hasOwnProperty.call(ACTIONS, req.action)) fail_('request');
    out = ACTIONS[req.action](req, new Date());
    out.ok = true;
  } catch (err) {
    if (!err.code) {
      var known = /^(Notion \d+|LINE \d+|スクリプト プロパティ |.*の列がないか)/.test(err.message);
      console.error('受け口のエラー：' + (known ? err.message : err.name));
    }
    out = { ok: false, code: err.code || 'error' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}


function collectSchedule_(now) {
  var roster = loadRoster_();
  var staff = loadStaff_().staff;
  return withLock_(function () {
    var approvals = applyApprovals_(roster.students);
    var deadline = lastDeadline_(now);
    var allRounds = readRounds_();
    var active = allRounds.filter(function (r) { return r.state === ROUND_ACTIVE; });
    var unreadable = active.filter(function (r) { return !isDate_(r.date); }).length;
    var rounds = active.filter(function (r) { return isDate_(r.date) && deadlineFor_(r.date).getTime() === deadline.getTime(); });
    var byToken = {};
    var byKey = {};
    var lessonOf = function (classId, date) {
      var key = classId + '|' + date;
      if (!byKey[key]) byKey[key] = { classId: classId, date: date, teacher: '', lecturers: [], assistants: [] };
      return byKey[key];
    };
    rounds.forEach(function (r) {
      byToken[r.token] = r;
      var creator = staff.filter(function (s) { return s.id === r.staffId; })[0];
      lessonOf(r.classId, r.date).teacher = creator ? creator.name : '';
    });
    var unknownStaff = addStaffAnswers_(lessonOf, staff, allRounds, deadline);
    var lessons = Object.keys(byKey).map(function (k) { return byKey[k]; });
    var cancelled = lessons.filter(function (l) { return lessonCancelled_(allRounds, l.classId, l.date); });
    var out = buildSchedule({
      classes: roster.classes,
      students: roster.students,
      lessons: lessons,
      answers: readAnswers_().filter(function (a) { return byKey[a.classId + '|' + a.date]; }),
      pending: readPending_().filter(function (p) { return p.state !== PENDING_NG && p.status && byToken[p.roundToken]; })
        .map(function (p) {
          var r = byToken[p.roundToken];
          return { key: p.token, name: p.name, classId: r.classId, date: r.date, status: p.status, at: p.at };
        }),
      deadline: deadline.toISOString(),
    });
    out.warnings = roster.warnings.concat(out.warnings);
    cancelled.forEach(function (l) {
      var c = roster.classes.filter(function (x) { return x.id === l.classId; })[0];
      out.warnings.push('URL を取り消した授業に、先生の出る答えがあります（' + (c ? c.name : l.classId) + ' ' + l.date + '）。休講なら、投稿の前に消してください');
    });
    if (unknownStaff) out.warnings.push('先生の回答に、今は講師でもアシスタントでもない人のものがあります（' + unknownStaff + ' 件）。文に入れていません');
    if (approvals.unknown) out.warnings.push('確認待ちのシートに、名簿にない受講生IDが入っています（' + approvals.unknown + ' 件）。ID を確かめてください');
    if (unreadable) out.warnings.push('授業のURLのシートに、授業日が読めない行があります（' + unreadable + ' 件）。その回は文に入れていません');
    return out;
  });
}


  if (fresh) {
    appendRow_(roundSheet_(), roundRow_({
      token: 'sample', classId: 'C901', className: 'サンプル中級', date: saturday,
      comment: 'きょうかしょを もってきてください。\nPlease bring your textbook.',
      staffId: 'T901', createdAt: new Date().toISOString(), state: ROUND_ACTIVE
    }));
    appendRow_(roundSheet_(), roundRow_({ // 掛け持ちの生徒が、1つの画面で2クラスを答える見本
      token: 'sample2', classId: 'C902', className: 'サンプル初級', date: addDays(saturday, 1), comment: '',
      staffId: 'T901', createdAt: new Date().toISOString(), state: ROUND_ACTIVE
    }));
    save();
  }

  window.ATTENDANCE_CONFIG = { apiUrl: 'demo:api', liffId: 'demo' };
  window.liff = {
    init: async function () {}, isLoggedIn: function () { return true; }, isInClient: function () { return true; },
    login: function () {}, logout: function () {}, getIDToken: function () { return 'token:U-lecturer'; },
    closeWindow: function () {
      var s = document.getElementById('status');
      s.className = '';
      s.textContent = '体験版では閉じません。LINE の中で使うときは、この画面が閉じます。';
    }
  };
  var realFetch = window.fetch.bind(window);
  window.fetch = async function (url, opt) {
    if (url !== 'demo:api') return realFetch(url, opt);
    var out = doPost({ postData: { contents: opt.body } }).getContent();
    save();
    return { json: async function () { return JSON.parse(out); } };
  };

  window.demoNow = function () { return Date.now(); };

  window.demoReset = function () {
    try {
      Object.keys(window.localStorage).forEach(function (k) { if (k.indexOf(PREFIX) === 0) window.localStorage.removeItem(k); });
    } catch (e) { /* 使えないブラウザでは、何も残っていない */ }
    try { indexedDB.deleteDatabase(PREFIX + '_device'); } catch (e) { /* 同じ */ }
  };
})();
