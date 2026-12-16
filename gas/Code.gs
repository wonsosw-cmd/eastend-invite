/**
 * 이스트엔드 초청 회신 API (영업마케팅실)
 *  [THE PRIVATE EDIT 11.25 — ev 없음]
 *  - 초대장(GitHub Pages)  → doPost action=rsvp     : 참석/미참석 회신 저장
 *  - 초대장                → doGet  action=guest    : 개인 링크 코드로 이름·이전 회신 조회
 *  - 대시보드              → doGet  action=list     : 명단 + 회신 전체 (관리자 토큰)
 *  - 대시보드              → doPost action=set      : 담당자가 DM으로 받은 회신을 직접 표시 (관리자 토큰)
 *  - 이 PC 스크립트        → doPost action=import   : 명단 넣기/바꾸기 (관리자 토큰) + 마케팅팀 시트에 개인 링크 쓰기
 *  [브리즈 서울 12.23 — ev=bs]
 *  - 같은 action(guest · rsvp · list · import · purgeTest)에 ev=bs 를 붙인다.
 *  - 회신 = 참석/미참석 · 방문 시간(30분 단위) · 이름 · 연락처. 비공개 시트 「회신_BS1223」에 쌓고,
 *    마케팅팀 시트 「브리즈서울(12/23)」 탭의 같은 줄(URL로 찾음) 「초대장 링크」 오른쪽 네 칸
 *    (참석 여부 · 방문 시간 · 회신 이름 · 연락처)에 최신 회신을 적는다.
 *  - 연락처는 시트에만 적고 API 응답으로 돌려주지 않는다.
 * 데이터는 setup()이 만든 비공개 스프레드시트에 저장한다(시트 ID = 스크립트 속성 SPREADSHEET_ID).
 * 관리자 토큰 원문은 코드에 없다. SHA-256 해시만 둔다.
 */
var GUEST_SHEET = '명단';
var RSVP_SHEET = '회신';
var GUEST_HEAD = ['No', '인플루언서', '팔로워', '채널', '담당자', '코드', '비고'];
var RSVP_HEAD = ['회신시각', '코드', '이름', '인스타ID', '참석', '동반', '경로'];
var ADMIN_HASH = 'c078b98e4985c204ffca201ab126a2577476f3bf1b62744ae82b93421c8908f2';
var SHEET_TITLE = 'THE PRIVATE EDIT 11.25 초청 회신 (비공개)';
var MKT_ID = '1XoLURnQZmwYM-TuB8hJfuIjNiM9LWPI3J9-aaDPDMKM';   // 시티브리즈_마케팅팀
var MKT_GID = 2033474354;                                        // '인플루언서 초청' 탭
var MKT_TAB = '인플루언서 초청';

var BS = {
  guest: '명단_BS1223',
  rsvp: '회신_BS1223',
  rhead: ['회신시각', '코드', '명단 이름', '이름', '연락처', '참석', '방문시간', '경로', '콘텐츠 요청 확인'],
  tab: '브리즈서울(12/23)',
  gid: 539742302,
  gids: [539742302, 1969995294],   // 링크 · 회신을 적는 탭: 브리즈서울(12/23) · 한남 매장 방문용 인스타 후보(12/15 추가)
  out: ['참석 여부', '방문 시간', '회신 이름', '연락처'],
  times: ['15:00', '15:30', '16:00', '16:30', '17:00', '17:30']
};

/** 처음 한 번 실행: 비공개 시트 만들기(이미 있으면 탭만 점검) */
function setup() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SPREADSHEET_ID');
  var ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create(SHEET_TITLE);
  if (!id) props.setProperty('SPREADSHEET_ID', ss.getId());
  ensureSheets_(ss);
  Logger.log('회신 시트: ' + ss.getUrl());
}

function ensureSheets_(ss) {
  var g = ss.getSheetByName(GUEST_SHEET) || ss.insertSheet(GUEST_SHEET);
  if (g.getLastRow() === 0) { g.appendRow(GUEST_HEAD); g.setFrozenRows(1); }
  var r = ss.getSheetByName(RSVP_SHEET) || ss.insertSheet(RSVP_SHEET);
  if (r.getLastRow() === 0) { r.appendRow(RSVP_HEAD); r.setFrozenRows(1); }
  ['Sheet1', '시트1'].forEach(function (n) {
    var s = ss.getSheetByName(n);
    if (s && ss.getSheets().length > 2) ss.deleteSheet(s);
  });
}

/** 탭이 없으면 만들고 머리줄을 넣는다 */
function tabOf_(ss, name, head) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(head); sh.setFrozenRows(1);
  }
  return sh;
}

function book_() {
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('setup()을 먼저 실행하세요');
  return SpreadsheetApp.openById(id);
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function isAdmin_(token) {
  if (!token) return false;
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(token), Utilities.Charset.UTF_8);
  var hex = d.map(function (b) { var v = (b < 0 ? b + 256 : b).toString(16); return v.length === 1 ? '0' + v : v; }).join('');
  return hex === ADMIN_HASH;
}

/** 시트에 넣을 글자: 수식으로 해석되지 않게, 길이 제한 */
function clean_(s, max) {
  s = String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max || 60);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function handleOf_(url) {
  var m = String(url || '').match(/instagram\.com\/([A-Za-z0-9._]+)/i);
  return m ? m[1].toLowerCase() : '';
}

/** URL 비교용: 프로토콜 · www · m. · 끝의 / · 물음표 뒤를 뗀다 */
function normUrl_(u) {
  return String(u || '').trim().toLowerCase().replace(/^https?:\/\//, '').replace(/^(www\.|m\.)/, '').replace(/[?#].*$/, '').replace(/\/+$/, '');
}

function guests_(ss, sheetName) {
  var sh = ss.getSheetByName(sheetName || GUEST_SHEET);
  if (!sh) return [];
  var n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, GUEST_HEAD.length).getValues()
    .filter(function (r) { return String(r[1]).trim() !== ''; })
    .map(function (r) {
      return { no: r[0], name: String(r[1]), followers: String(r[2]), url: String(r[3]),
               manager: String(r[4]), code: String(r[5]).trim(), note: String(r[6]) };
    });
}

function rsvps_(ss) {
  var sh = ss.getSheetByName(RSVP_SHEET), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, RSVP_HEAD.length).getValues().map(function (r) {
    var t = r[0] instanceof Date ? r[0].toISOString() : String(r[0]);
    return { ts: t, code: String(r[1]).trim(), name: String(r[2]), insta: String(r[3]),
             attend: String(r[4]), companions: Number(r[5]) || 0, via: String(r[6]) };
  });
}

/** 브리즈 서울 회신(연락처는 빼고 돌려준다) */
function rsvpsBs_(ss) {
  var sh = ss.getSheetByName(BS.rsvp);
  if (!sh) return [];
  var n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, BS.rhead.length).getValues().map(function (r) {
    var t = r[0] instanceof Date ? r[0].toISOString() : String(r[0]);
    return { ts: t, code: String(r[1]).trim(), listed: String(r[2]), name: String(r[3]),
             hasPhone: String(r[4]).trim() !== '', attend: String(r[5]),
             time: r[6] instanceof Date ? Utilities.formatDate(r[6], 'Asia/Seoul', 'HH:mm') : String(r[6]), via: String(r[7]),
             agree: String(r[8]).trim() === 'Y' };
  });
}

/** 명단 URL로 채널: blog(네이버 블로그) · insta(인스타그램) · ''(모름) */
function chOf_(url) {
  var u = String(url || '').toLowerCase();
  if (/blog\.naver\.com/.test(u)) return 'blog';
  if (/instagram\.com/.test(u)) return 'insta';
  return '';
}

function latestFor_(list, code) {
  var last = null;
  list.forEach(function (x) { if (x.code === code) last = x; });
  return last;
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    var ss = book_();
    var bs = p.ev === 'bs';
    if (p.action === 'guest') {
      var code = String(p.g || '').trim();
      if (!code) return out_({ ok: false, msg: 'no code' });
      var g = guests_(ss, bs ? BS.guest : GUEST_SHEET).filter(function (x) { return x.code === code; })[0];
      if (!g) return out_({ ok: false, msg: 'not found' });
      if (bs) {
        var lb = latestFor_(rsvpsBs_(ss), code);
        return out_({ ok: true, name: g.name, no: g.no, ch: chOf_(g.url), rsvp: lb ? { attend: lb.attend, time: lb.time, agree: lb.agree } : null });
      }
      var last = latestFor_(rsvps_(ss), code);
      var has = last && last.attend !== 'CLEAR';
      return out_({ ok: true, name: g.name, no: g.no, rsvp: has ? { attend: last.attend, companions: last.companions } : null });
    }
    if (p.action === 'list') {
      if (!isAdmin_(p.token)) return out_({ ok: false, msg: 'auth' });
      if (bs) return out_({ ok: true, guests: guests_(ss, BS.guest), responses: rsvpsBs_(ss), now: new Date().toISOString() });
      return out_({ ok: true, guests: guests_(ss), responses: rsvps_(ss), now: new Date().toISOString() });
    }
    return out_({ ok: false, msg: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, msg: String(err && err.message || err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var ss = book_();
    var bs = b.ev === 'bs';
    if (b.action === 'rsvp') return out_(bs ? saveBs_(ss, b) : saveRsvp_(ss, b, false));
    if (b.action === 'set') {
      if (!isAdmin_(b.token)) return out_({ ok: false, msg: 'auth' });
      return out_(saveRsvp_(ss, b, true));
    }
    if (b.action === 'import') {
      if (!isAdmin_(b.token)) return out_({ ok: false, msg: 'auth' });
      lock.waitLock(20000);
      return out_(bs ? importBs_(ss, b.rows || [], String(b.base || '')) : importGuests_(ss, b.rows || [], String(b.base || '')));
    }
    if (b.action === 'purgeTest') {
      if (!isAdmin_(b.token)) return out_({ ok: false, msg: 'auth' });
      lock.waitLock(20000);
      return out_(bs ? purgeTestBs_(ss) : purgeTest_(ss));
    }
    return out_({ ok: false, msg: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, msg: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function saveRsvp_(ss, b, byStaff) {
  var attend = b.attend === 'Y' ? 'Y' : b.attend === 'N' ? 'N' : b.attend === 'CLEAR' && byStaff ? 'CLEAR' : '';
  if (!attend) return { ok: false, msg: '참석 여부를 골라 주세요.' };
  var comp = attend === 'Y' && Number(b.companions) === 1 ? 1 : 0;
  var guests = guests_(ss), code = String(b.g || '').trim(), name = '', insta = '', via = '';
  if (code) {
    var g = guests.filter(function (x) { return x.code === code; })[0];
    if (!g) return { ok: false, msg: '초대 링크를 다시 확인해 주세요.' };
    name = g.name; via = byStaff ? '담당자 입력' : '개인 링크';
  } else {
    name = clean_(b.name, 40);
    insta = clean_(String(b.insta || '').replace(/^@/, ''), 40).toLowerCase();
    if (!name) return { ok: false, msg: '이름을 적어 주세요.' };
    if (!/^[a-z0-9._]{2,30}$/.test(insta)) return { ok: false, msg: '인스타그램 ID를 확인해 주세요.' };
    var hit = guests.filter(function (x) { return handleOf_(x.url) === insta; })[0];
    if (hit) { code = hit.code; via = '직접 입력(명단 일치)'; } else via = '직접 입력';
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    ss.getSheetByName(RSVP_SHEET).appendRow([new Date(), code, name, insta, attend, comp, via]);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  var synced = false;
  if (code) { try { synced = syncMkt_(guests, code, attend, comp); } catch (x) { Logger.log('마케팅 시트 반영 실패: ' + x); } }
  return { ok: true, matched: !!code, synced: synced };
}

/** 배포 확인용 시험 회신(이름이 ZZTEST로 시작)만 지운다 */
function purgeTest_(ss) {
  var sh = ss.getSheetByName(RSVP_SHEET), n = sh.getLastRow(), del = 0;
  for (var r = n; r >= 2; r--) {
    if (/^'?ZZTEST/.test(String(sh.getRange(r, 3).getValue()))) { sh.deleteRow(r); del++; }
  }
  return { ok: true, deleted: del };
}

function importGuests_(ss, rows, base) {
  if (!rows.length) return { ok: false, msg: 'no rows' };
  var sh = ss.getSheetByName(GUEST_SHEET);
  var vals = rows.map(function (r) {
    return [r.no || '', clean_(r.name, 40), clean_(r.followers, 20), clean_(r.url, 200),
            clean_(r.manager, 20), clean_(r.code, 20), clean_(r.note, 100)];
  });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, GUEST_HEAD.length).clearContent();
  sh.getRange(2, 1, vals.length, GUEST_HEAD.length).setValues(vals);
  SpreadsheetApp.flush();
  var links = 0;
  if (base) links = writeLinks_(rows, base);
  return { ok: true, count: vals.length, links: links };
}

/* ---------- 마케팅팀 시트 '인플루언서 초청' 표 연동 ---------- */

/** 머리줄(「인플루언서」와 「초대장 링크」가 같이 있는 줄)을 찾아 열 위치를 돌려준다 */
function mkt_() {
  var ss = SpreadsheetApp.openById(MKT_ID);
  var sh = ss.getSheets().filter(function (x) { return x.getSheetId() === MKT_GID; })[0] || ss.getSheetByName(MKT_TAB);
  var nr = Math.min(sh.getLastRow(), 400), nc = Math.min(sh.getLastColumn(), 40);
  var vals = sh.getRange(1, 1, nr, nc).getDisplayValues();
  for (var r = 0; r < nr; r++) {
    var row = vals[r].map(function (v) { return String(v).replace(/\s+/g, ''); });
    var link = row.indexOf('초대장링크'), name = row.indexOf('인플루언서');
    if (link >= 0 && name >= 0) {
      var no = row.indexOf('No.'); if (no < 0) no = row.indexOf('No');
      return { sh: sh, vals: vals, head: r, col: { no: no, name: name, attend: row.indexOf('참석여부'), people: row.indexOf('참여인원'), link: link } };
    }
  }
  throw new Error('마케팅 시트에서 「초대장 링크」 머리줄을 못 찾음');
}

/** 명단 번호(No.)로 표의 줄(1부터)을 찾는다. 링크 칸에 코드가 있으면 그것을 먼저 본다 */
function mktRow_(m, no, code) {
  for (var r = m.head + 1; r < m.vals.length; r++) {
    if (code && String(m.vals[r][m.col.link]).indexOf('g=' + code) >= 0) return r + 1;
  }
  for (var r2 = m.head + 1; r2 < m.vals.length; r2++) {
    if (m.col.no >= 0 && String(m.vals[r2][m.col.no]).trim() === String(no) && String(m.vals[r2][m.col.name]).trim()) return r2 + 1;
  }
  return 0;
}

/** 칸에 목록형 입력 규칙이 있으면 그 목록 안의 값으로 맞춘다 */
function fitList_(cell, want, re) {
  var v = cell.getDataValidation();
  if (!v || v.getCriteriaType() !== SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) return want;
  var list = v.getCriteriaValues()[0] || [];
  if (list.indexOf(want) >= 0) return want;
  for (var i = 0; i < list.length; i++) if (re.test(String(list[i]))) return list[i];
  return want;
}

function writeLinks_(rows, base) {
  var m = mkt_(), n = 0;
  rows.forEach(function (g) {
    if (!g.code) return;
    var r = mktRow_(m, g.no, g.code);
    if (!r) return;
    m.sh.getRange(r, m.col.link + 1).setValue(base + (base.indexOf('?') >= 0 ? '&' : '?') + 'g=' + g.code);
    n++;
  });
  SpreadsheetApp.flush();
  return n;
}

function syncMkt_(guests, code, attend, comp) {
  var g = guests.filter(function (x) { return x.code === code; })[0];
  if (!g) return false;
  var m = mkt_(), r = mktRow_(m, g.no, code);
  if (!r) return false;
  if (m.col.attend >= 0) {
    var c = m.sh.getRange(r, m.col.attend + 1);
    if (attend === 'CLEAR') c.clearContent();
    else c.setValue(attend === 'Y' ? fitList_(c, '참석', /^(참석|O|○|Y|예)/i) : fitList_(c, '미참석', /^(미참석|불참|X|×|N|아니)/i));
  }
  if (m.col.people >= 0) {
    var p = m.sh.getRange(r, m.col.people + 1);
    if (attend === 'CLEAR') p.clearContent(); else p.setValue(attend === 'Y' ? 1 + comp : 0);
  }
  SpreadsheetApp.flush();
  return true;
}

/** 편집기에서 한 번 눌러 보는 점검용: 마케팅 시트 머리줄·열 위치를 로그로 */
function checkMkt() {
  var m = mkt_();
  Logger.log('머리줄 ' + (m.head + 1) + '행, 열(0부터) ' + JSON.stringify(m.col));
}

/* ---------- 브리즈 서울 12.23 (ev=bs) ---------- */

function saveBs_(ss, b) {
  var attend = b.attend === 'Y' ? 'Y' : b.attend === 'N' ? 'N' : '';
  if (!attend) return { ok: false, msg: '참석 여부를 골라 주세요.' };
  var time = '', name = clean_(b.name, 30), phone = '';
  if (attend === 'Y') {
    time = String(b.time || '');
    if (BS.times.indexOf(time) < 0) return { ok: false, msg: '방문 시간을 골라 주세요.' };
    if (!name) return { ok: false, msg: '이름을 적어 주세요.' };
    phone = String(b.phone || '').replace(/[^0-9]/g, '');
    if (!/^01[016789][0-9]{7,8}$/.test(phone)) return { ok: false, msg: '연락처를 확인해 주세요.' };
    phone = phone.replace(/^(\d{3})(\d{3,4})(\d{4})$/, '$1-$2-$3');
    // 12/16: 참석은 채널별 콘텐츠 요청(블로그 업로드 · 인스타 피드 + 스토리) 확인 체크가 있어야 받는다
    if (!(b.agree === true || b.agree === 'Y')) return { ok: false, msg: '콘텐츠 요청 확인 칸에 체크해 주세요. 칸이 안 보이면 새로고침해 주세요.' };
  }
  var guests = guests_(ss, BS.guest), code = String(b.g || '').trim(), listed = '', via = '';
  if (code) {
    var g = guests.filter(function (x) { return x.code === code; })[0];
    if (!g) return { ok: false, msg: '초대 링크를 다시 확인해 주세요.' };
    listed = g.name; via = '개인 링크';
  } else {
    if (!name) return { ok: false, msg: '이름을 적어 주세요.' };
    via = '링크 없이 입력';
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // 방문 시간은 글자로(시트가 16:30을 시각으로 바꾸지 않게). 연락처는 하이픈이 있어 그대로 글자
    var rs = tabOf_(ss, BS.rsvp, BS.rhead);
    var hc = rs.getRange(1, BS.rhead.length);
    if (String(hc.getValue()).trim() === '') hc.setValue(BS.rhead[BS.rhead.length - 1]);   // 옛 탭에 9번째 머리 글자
    rs.appendRow([new Date(), code, listed, name, phone, attend, time ? "'" + time : '', via, attend === 'Y' ? 'Y' : '']);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  var synced = false;
  if (code) { try { synced = syncBs_(guests, code, attend, time, name, phone); } catch (x) { Logger.log('브리즈서울 탭 반영 실패: ' + x); } }
  return { ok: true, matched: !!code, synced: synced };
}

/** 한 탭에서 「후보 여부」와 「초대장 링크」가 같이 있는 머리줄(여러 개)과 열 위치. 없으면 null */
function scanBs_(sh) {
  var nr = Math.min(sh.getLastRow(), 800), nc = Math.min(Math.max(sh.getLastColumn(), 1), 40);
  if (nr < 1) return null;
  var vals = sh.getRange(1, 1, nr, nc).getDisplayValues();
  var heads = [], col = null;
  for (var r = 0; r < nr; r++) {
    var row = vals[r].map(function (v) { return String(v).replace(/\s+/g, ''); });
    var link = row.indexOf('초대장링크'), cand = row.indexOf('후보여부');
    if (link >= 0 && cand >= 0) {
      heads.push(r);
      if (!col) col = { link: link, url: row.indexOf('URL'), cand: cand };
    }
  }
  if (!col || col.url < 0) return null;
  return { sh: sh, vals: vals, heads: heads, col: col };
}

/** 링크 · 회신을 적는 탭들(BS.gids) */
function bsTabs_() {
  var ss = SpreadsheetApp.openById(MKT_ID), sheets = ss.getSheets(), list = [];
  BS.gids.forEach(function (gid) {
    var sh = sheets.filter(function (x) { return x.getSheetId() === gid; })[0];
    if (!sh && gid === BS.gid) sh = ss.getSheetByName(BS.tab);
    if (!sh) { Logger.log('탭 없음 gid ' + gid); return; }
    var t = scanBs_(sh);
    if (t) list.push(t); else Logger.log('「' + sh.getName() + '」에서 「URL」 · 「후보 여부」 · 「초대장 링크」 머리줄을 못 찾음');
  });
  if (!list.length) throw new Error('링크를 적을 탭을 못 찾음');
  return list;
}

function isO_(v) { return String(v || '').replace(/\s+/g, '').toUpperCase() === 'O'; }

/** 회신을 적는 네 칸(초대장 링크 오른쪽)의 머리 글자: 비어 있을 때만 쓴다 */
function bsHeads_(t) {
  t.heads.forEach(function (r) {
    for (var i = 0; i < BS.out.length; i++) {
      var c = t.sh.getRange(r + 1, t.col.link + 2 + i);
      if (String(c.getDisplayValue()).trim() === '') c.setValue(BS.out[i]);
    }
  });
}

/** 그 탭에서 URL이 같은 줄들(0부터, 머리줄 빼고) */
function bsRows_(t, url) {
  var key = normUrl_(url), out = [];
  if (!key) return out;
  for (var r = 0; r < t.vals.length; r++) {
    if (t.heads.indexOf(r) >= 0) continue;
    if (normUrl_(t.vals[r][t.col.url]) === key) out.push(r);
  }
  return out;
}

function hasCode_(link, code) {
  return new RegExp('[?&]g=' + code + '(&|$)').test(String(link || '').trim());
}

function importBs_(ss, rows, base) {
  if (!rows.length) return { ok: false, msg: 'no rows' };
  var sh = tabOf_(ss, BS.guest, GUEST_HEAD);
  var vals = rows.map(function (r) {
    return [r.no || '', clean_(r.name, 40), clean_(r.followers, 20), clean_(r.url, 200),
            clean_(r.manager, 20), clean_(r.code, 20), clean_(r.note, 100)];
  });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, GUEST_HEAD.length).clearContent();
  sh.getRange(2, 1, vals.length, GUEST_HEAD.length).setValues(vals);
  tabOf_(ss, BS.rsvp, BS.rhead);
  SpreadsheetApp.flush();
  // 링크: 탭마다 URL이 같고 「후보 여부」가 O인 줄의 빈 「초대장 링크」 칸에만 쓴다(이미 있는 링크는 건드리지 않음)
  var links = 0, written = 0, missing = [], conflict = [], byTab = {};
  if (base) {
    var tabs = bsTabs_();
    tabs.forEach(bsHeads_);
    rows.forEach(function (g) {
      if (!g.code) return;
      var link = base + (base.indexOf('?') >= 0 ? '&' : '?') + 'g=' + g.code, hit = false;
      tabs.forEach(function (t) {
        var nm = t.sh.getName();
        bsRows_(t, g.url).forEach(function (r) {
          var cur = String(t.vals[r][t.col.link] || '').trim();
          if (hasCode_(cur, g.code)) { hit = true; return; }
          if (cur) { if (isO_(t.vals[r][t.col.cand])) conflict.push(nm + ' ' + (r + 1) + '행'); return; }
          if (!isO_(t.vals[r][t.col.cand])) return;
          t.sh.getRange(r + 1, t.col.link + 1).setValue(link);
          t.vals[r][t.col.link] = link;
          hit = true; written++;
          byTab[nm] = (byTab[nm] || 0) + 1;
        });
      });
      if (hit) links++; else missing.push(g.no);
    });
    SpreadsheetApp.flush();
  }
  return { ok: true, count: vals.length, links: links, written: written, byTab: byTab, missing: missing, conflict: conflict };
}

/** 회신을 그 사람 링크가 들어간 줄(탭 여러 개일 수 있음)의 링크 오른쪽 네 칸에 적는다 */
function syncBs_(guests, code, attend, time, name, phone) {
  var g = guests.filter(function (x) { return x.code === code; })[0];
  if (!g) return false;
  var n = 0;
  bsTabs_().forEach(function (t) {
    bsRows_(t, g.url).forEach(function (r) {
      if (!hasCode_(t.vals[r][t.col.link], code)) return;
      t.sh.getRange(r + 1, t.col.link + 2, 1, 4).setNumberFormat('@').setValues([[attend === 'Y' ? '참석' : '미참석', time, name, phone]]);
      n++;
    });
  });
  SpreadsheetApp.flush();
  return n > 0;
}

function purgeTestBs_(ss) {
  var sh = ss.getSheetByName(BS.rsvp);
  if (!sh) return { ok: true, deleted: 0 };
  var n = sh.getLastRow(), del = 0;
  for (var r = n; r >= 2; r--) {
    if (/^'?ZZTEST/.test(String(sh.getRange(r, 4).getValue()))) { sh.deleteRow(r); del++; }
  }
  return { ok: true, deleted: del };
}

/** 편집기에서 한 번 눌러 보는 점검용: 링크 탭들의 머리줄 · 열 위치 */
function checkBs() {
  bsTabs_().forEach(function (t) {
    Logger.log('「' + t.sh.getName() + '」 머리줄 ' + t.heads.map(function (r) { return r + 1; }).join(',') + '행, 열(0부터) ' + JSON.stringify(t.col));
  });
}
