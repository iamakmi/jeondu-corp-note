/**
 * 전두 업무노트 — 구글 시트 + 구글 캘린더 동기화 웹 앱 (공용 버전)
 *
 * 쓰는 순서
 *  1. 구글 시트를 새로 만듭니다.
 *  2. 그 시트에서 [확장 프로그램] > [Apps Script] 를 엽니다.
 *  3. 이 코드를 통째로 붙여넣고 저장합니다.
 *  4. [배포] > [새 배포] > 유형: 웹 앱, 실행 계정: 나, 액세스: 모든 사용자 로 배포하고
 *     나온 웹 앱 URL(.../exec)을 업무노트 설정 > 구글 연동에 붙여넣습니다.
 *
 * 아래 두 값을 비워 두면 그대로 동작합니다.
 *  - SHEET_ID : 비우면 이 스크립트가 붙어 있는 시트를 씁니다.
 *  - SYNC_TOKEN : 비우면 토큰 없이 동작합니다. 원하면 아무 문자열이나 넣고,
 *                 업무노트 설정의 '보안 토큰' 칸에도 같은 값을 넣으세요.
 */

var SHEET_ID = '';
var SYNC_TOKEN = '';
var TZ = 'Asia/Seoul';
var KEYS = ['tasks', 'ddays', 'memos', 'oneliners', 'settings', 'updatedAt'];

function doGet(e) {
  var p = (e && e.parameter) || {};
  var action = p.action || 'load';
  var out;
  try {
    if (!checkToken(p.token)) {
      out = { ok: false, error: 'bad_token' };
    } else if (action === 'ping') {
      var ss = book();
      out = {
        ok: true,
        app: 'jeondu-note',
        sheetId: ss.getId(),
        sheetName: ss.getName(),
        calendar: defaultCal().getName(),
        hasToken: !!SYNC_TOKEN,
        time: stamp()
      };
    } else if (action === 'calendar') {
      out = listEvents(p);
    } else {
      out = loadState();
    }
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return reply(out, p.callback);
}

function doPost(e) {
  var p = {};
  try {
    if (e && e.postData && e.postData.contents) p = JSON.parse(e.postData.contents);
  } catch (err) {
    p = {};
  }
  if (e && e.parameter) {
    for (var k in e.parameter) if (p[k] === undefined) p[k] = e.parameter[k];
  }
  var out;
  try {
    if (!checkToken(p.token)) {
      out = { ok: false, error: 'bad_token' };
    } else if (p.action === 'calendar_add') {
      out = addEvent(p);
    } else if (p.action === 'calendar_delete') {
      out = deleteEvent(p);
    } else if (p.action === 'save') {
      out = saveState(p);
    } else {
      out = { ok: false, error: 'unknown_action' };
    }
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return reply(out, p.callback);
}

/* ---------------- helpers ---------------- */

function reply(obj, cb) {
  var body = JSON.stringify(obj);
  if (cb) {
    return ContentService.createTextOutput(cb + '(' + body + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}

function book() {
  if (SHEET_ID) return SpreadsheetApp.openById(SHEET_ID);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('시트를 찾을 수 없어요. 구글 시트에서 [확장 프로그램] > [Apps Script] 로 열어 주세요.');
  return ss;
}

function checkToken(t) {
  if (!SYNC_TOKEN) return true;
  return String(t || '') === SYNC_TOKEN;
}

function stamp() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

function defaultCal() {
  return CalendarApp.getDefaultCalendar();
}

function parseDay(s) {
  var m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 0, 0, 0);
}

function atTime(day, hhmm) {
  var m = String(hhmm || '').match(/^(\d{1,2}):(\d{2})$/);
  var d = new Date(day.getTime());
  d.setHours(m ? Number(m[1]) : 9, m ? Number(m[2]) : 0, 0, 0);
  return d;
}

function sheet(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function ensureSheetOrder(ss, name) {
  return sheet(ss, name);
}

function writeTable(sh, header, rows) {
  sh.clear();
  var data = [header].concat(rows);
  if (data.length) {
    sh.getRange(1, 1, data.length, header.length).setValues(data);
    var h = sh.getRange(1, 1, 1, header.length);
    h.setFontWeight('bold');
    h.setBackground('#F4F1E8');
    sh.setFrozenRows(1);
  }
}

/* ---------------- state ---------------- */

function loadState() {
  var ss = book();
  var sh = sheet(ss, 'State');
  var last = sh.getLastRow();
  var state = {};
  if (last >= 2) {
    var rows = sh.getRange(2, 1, last - 1, 3).getValues();
    for (var i = 0; i < rows.length; i++) {
      var key = String(rows[i][0] || '');
      if (!key) continue;
      try { state[key] = JSON.parse(String(rows[i][1] || 'null')); } catch (e) { state[key] = null; }
    }
  }
  return { ok: true, sheetId: ss.getId(), sheetName: ss.getName(), state: state, updatedAt: state.updatedAt || '', savedAt: stamp() };
}

function saveState(p) {
  var state = p.state || {};
  var ss = book();
  var sh = ensureSheetOrder(ss, 'State');
  var now = String(p.updatedAt || stamp());

  var rows = [];
  var keys = ['tasks', 'ddays', 'memos', 'oneliners', 'settings'];
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    if (state[k] === undefined) continue;
    rows.push([k, JSON.stringify(state[k]), now]);
  }
  rows.push(['updatedAt', JSON.stringify(now), now]);

  sh.clear();
  sh.getRange(1, 1, 1, 3).setValues([['Key', 'JSON', 'UpdatedAt']]).setFontWeight('bold').setBackground('#F4F1E8');
  sh.setFrozenRows(1);
  if (rows.length) sh.getRange(2, 1, rows.length, 3).setValues(rows);

  try { writeSummaries(ss, state, now); } catch (e) {}

  return { ok: true, sheetId: ss.getId(), updatedAt: now, savedAt: stamp(), rows: rows.length };
}

function writeSummaries(ss, state, now) {
  /* Tasks */
  var tasks = state.tasks && typeof state.tasks === 'object' ? state.tasks : {};
  var dates = Object.keys(tasks).sort();
  var trows = [];
  for (var i = 0; i < dates.length; i++) {
    var list = tasks[dates[i]] || [];
    for (var j = 0; j < list.length; j++) {
      trows.push([dates[i], list[j] && list[j].done ? '완료' : '남음', String((list[j] && list[j].text) || '')]);
    }
  }
  writeTable(ensureSheetOrder(ss, 'Tasks'), ['날짜', '상태', '할 일'], trows);

  /* Memos */
  var oneliners = state.oneliners && typeof state.oneliners === 'object' ? state.oneliners : {};
  var mrows = [['전체 메모', String(state.memos || '')]];
  Object.keys(oneliners).sort().forEach(function (d) {
    if (oneliners[d]) mrows.push([d, String(oneliners[d])]);
  });
  writeTable(ensureSheetOrder(ss, 'Memos'), ['날짜', '메모'], mrows);

  /* Ddays */
  var ddays = Array.isArray(state.ddays) ? state.ddays.slice() : [];
  var today = parseDay(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'));
  ddays.sort(function (a, b) { return String(a.date || '') < String(b.date || '') ? -1 : 1; });
  var drows = ddays.map(function (d) {
    var day = parseDay(d.date);
    var diff = day ? Math.round((day - today) / 86400000) : '';
    var label = diff === '' ? '' : (diff === 0 ? 'D-DAY' : (diff > 0 ? 'D-' + diff : 'D+' + (-diff)));
    return [String(d.title || ''), String(d.date || ''), diff, label];
  });
  writeTable(ensureSheetOrder(ss, 'Ddays'), ['이름', '날짜', '남은일수', '표시'], drows);

  /* Settings */
  var s = state.settings || {};
  var srows = [
    ['캐릭터', String(s.char || '')],
    ['출퇴근 사용', s.useWork ? '켜짐' : '꺼짐'],
    ['근무일', (Array.isArray(s.days) ? s.days.map(function (n) { return '일월화수목금토'.charAt(n); }).join(',') : '')],
    ['근무 시간', s.mode === 'per' ? '요일별' : (String(s.start || '') + ' ~ ' + String(s.end || ''))],
    ['마지막 동기화', now]
  ];
  writeTable(ensureSheetOrder(ss, 'Settings'), ['항목', '값'], srows);
}

/* ---------------- calendar ---------------- */

function listEvents(p) {
  var cal = defaultCal();
  var from = parseDay(p.from) || new Date(new Date().getFullYear(), new Date().getMonth(), 1);
  var to = parseDay(p.to);
  if (!to) to = new Date(from.getFullYear(), from.getMonth() + 2, 1);
  var events = cal.getEvents(from, to).map(fmt);
  return { ok: true, calendar: cal.getName(), from: Utilities.formatDate(from, TZ, 'yyyy-MM-dd'), to: Utilities.formatDate(to, TZ, 'yyyy-MM-dd'), events: events };
}

function fmt(ev) {
  var allDay = ev.isAllDayEvent();
  var o = {
    id: ev.getId(),
    title: ev.getTitle(),
    allDay: allDay,
    start: '',
    end: '',
    startTime: '',
    endTime: '',
    location: ev.getLocation() || ''
  };
  if (allDay) {
    o.start = Utilities.formatDate(ev.getAllDayStartDate(), TZ, 'yyyy-MM-dd');
    var e = new Date(ev.getAllDayEndDate().getTime() - 86400000);
    o.end = Utilities.formatDate(e, TZ, 'yyyy-MM-dd');
  } else {
    o.start = Utilities.formatDate(ev.getStartTime(), TZ, 'yyyy-MM-dd');
    o.end = Utilities.formatDate(ev.getEndTime(), TZ, 'yyyy-MM-dd');
    o.startTime = Utilities.formatDate(ev.getStartTime(), TZ, 'HH:mm');
    o.endTime = Utilities.formatDate(ev.getEndTime(), TZ, 'HH:mm');
  }
  return o;
}

function addEvent(p) {
  var cal = defaultCal();
  var day = parseDay(p.date);
  if (!day) return { ok: false, error: 'bad_date' };
  var title = String(p.title || '').trim() || '일정';
  var ev;
  var opts = { description: String(p.description || '') };
  if (p.allDay || !p.startTime) {
    ev = cal.createAllDayEvent(title, day, opts);
  } else {
    var s = atTime(day, p.startTime);
    var en = atTime(day, p.endTime || p.startTime);
    if (en.getTime() <= s.getTime()) en = new Date(s.getTime() + 3600000);
    ev = cal.createEvent(title, s, en, opts);
  }
  return { ok: true, event: fmt(ev) };
}

function deleteEvent(p) {
  var cal = defaultCal();
  var id = String(p.id || '');
  if (!id) return { ok: false, error: 'bad_id' };
  var ev = null;
  try { ev = cal.getEventById(id); } catch (e) { ev = null; }
  if (!ev) return { ok: false, error: 'not_found' };
  var title = ev.getTitle();
  ev.deleteEvent();
  return { ok: true, deleted: id, title: title };
}

/* ---------------- one-time setup ---------------- */

function setup() {
  var ss = book();
  ss.setSpreadsheetTimeZone(TZ);
  ensureSheetOrder(ss, 'State');
  ensureSheetOrder(ss, 'Tasks');
  ensureSheetOrder(ss, 'Memos');
  ensureSheetOrder(ss, 'Ddays');
  ensureSheetOrder(ss, 'Settings');
  var st = sheet(ss, 'State');
  if (st.getLastRow() === 0) {
    st.getRange(1, 1, 1, 3).setValues([['Key', 'JSON', 'UpdatedAt']]).setFontWeight('bold');
  }
  return 'setup done ' + stamp() + ' / ' + defaultCal().getName();
}
