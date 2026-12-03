/**
 * 나의 우주 탐사 — 선생님용 기록 수집 서버 (Google Apps Script)
 * ------------------------------------------------------------
 * 설치: 구글 시트 → 확장 프로그램 → Apps Script → 이 코드를 붙여넣기 → setup 실행
 *       → 배포 → 새 배포 → 웹 앱 (실행: 나 / 액세스: 모든 사용자) → 웹 앱 URL 복사
 *
 * 시트 구성
 *   명단   : 학번(5자리) | 이름(선택, 학생에게 전송되지 않음) | 개인코드 | 상태(비우면 사용, '정지'면 차단) | 등록일
 *   기록   : 학생 앱이 보낸 공부 기록 (자동)
 *   학생별 · 반별 · 오늘 : 요약 (자동 계산)
 */

const ROSTER = '명단';
const LOG = '기록';
const LOG_HEAD = ['받은 시각', '학번', '반', '날짜', '시작', '과목', '방식', '집중(분)', '뽀모도로', '자리비움(회)', '자리비움(분)', '평균소음(dB)', '기록ID', '확인 필요'];
const MAX_SESSION_SEC = 16 * 3600;  // 한 번에 16시간 초과 기록만 거부 (주말 장시간 공부는 정상으로 받음)
const DAILY_FLAG_MIN = 12 * 60;     // 하루 12시간 초과면 '확인 필요' 표시
const MAX_FAILS = 5;                // 코드 5번 틀리면
const LOCK_SEC = 600;               // 10분 잠금
const APP_URL = 'https://geminit0616.github.io/noise-meter/personal.html';
const CODE_CHARS = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789'; // 헷갈리는 글자(0,O,1,I,L) 제외

/* ---------------- 메뉴 ---------------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('우주 탐사')
    .addItem('처음 설정 (시트 만들기)', 'setup')
    .addItem('개인 코드 만들기', 'makeCodes')
    .addItem('코드 안내문 만들기 (인쇄용)', 'makeSlips')
    .addToUi();
}

/* ---------------- 처음 설정 ---------------- */
function setup() {
  const ss = SpreadsheetApp.getActive();
  let r = ss.getSheetByName(ROSTER);
  if (!r) {
    r = ss.insertSheet(ROSTER, 0);
    r.getRange(1, 1, 1, 5).setValues([['학번', '이름(선택)', '개인코드', '상태', '등록일']]).setFontWeight('bold');
    r.getRange('A2:A4').setValues([[20101], [20102], [20103]]);
    r.setFrozenRows(1);
    r.getRange('C:C').setNumberFormat('@');
    r.setColumnWidths(1, 5, 110);
  }
  let l = ss.getSheetByName(LOG);
  if (!l) {
    l = ss.insertSheet(LOG);
    l.getRange(1, 1, 1, LOG_HEAD.length).setValues([LOG_HEAD]).setFontWeight('bold');
    l.setFrozenRows(1);
    l.getRange('C:F').setNumberFormat('@'); // '2-3', '2026-12-03' 이 날짜로 바뀌지 않게
    l.getRange('M:M').setNumberFormat('@');
  }
  summary_(ss, '학생별',
    '=QUERY(기록!A2:N,"select B, sum(H), count(B), sum(J), max(D) where B is not null group by B order by sum(H) desc ' +
    'label B \'학번\', sum(H) \'총 집중(분)\', count(B) \'공부 횟수\', sum(J) \'자리비움(회)\', max(D) \'마지막 공부일\'",0)',
    '=ARRAYFORMULA(IF(A2:A="","",IFERROR(VLOOKUP(A2:A,명단!A:B,2,FALSE),"")))', '이름');
  summary_(ss, '반별',
    '=QUERY(기록!A2:N,"select C, sum(H), count(B) where C is not null group by C order by C ' +
    'label C \'반\', sum(H) \'총 집중(분)\', count(B) \'공부 횟수\'",0)', null, null);
  summary_(ss, '오늘',
    '=QUERY(기록!A2:N,"select B, C, sum(H), count(B) where D = \'"&TEXT(TODAY(),"yyyy-mm-dd")&"\' group by B, C order by sum(H) desc ' +
    'label B \'학번\', C \'반\', sum(H) \'오늘 집중(분)\', count(B) \'공부 횟수\'",0)',
    '=ARRAYFORMULA(IF(A2:A="","",IFERROR(VLOOKUP(A2:A,명단!A:B,2,FALSE),"")))', '이름');
  try { onOpen(); } catch (e) { /* 스크립트 편집기에서 실행하면 메뉴는 시트를 다시 열 때 생겨요 */ }
  SpreadsheetApp.getActive().toast('시트를 만들었어요. 명단에 학번을 적고 [우주 탐사 → 개인 코드 만들기]를 눌러 주세요.', '우주 탐사', 8);
}

function summary_(ss, name, q, extra, extraHead) {
  if (ss.getSheetByName(name)) return;
  const s = ss.insertSheet(name);
  s.getRange('A1').setFormula(q);
  if (extra) {
    const col = name === '학생별' ? 'G' : 'F';
    s.getRange(col + '1').setValue(extraHead).setFontWeight('bold');
    s.getRange(col + '2').setFormula(extra);
  }
  s.setFrozenRows(1);
}

/* ---------------- 개인 코드 ---------------- */
function makeCodes() {
  const sh = SpreadsheetApp.getActive().getSheetByName(ROSTER);
  const last = sh.getLastRow();
  if (last < 2) return;
  const vals = sh.getRange(2, 1, last - 1, 3).getValues();
  const used = new Set(vals.map(v => String(v[2])).filter(Boolean));
  let made = 0;
  const out = vals.map(v => {
    if (!v[0] || v[2]) return [v[2]];
    let c;
    do { c = randCode_(6); } while (used.has(c));
    used.add(c); made++;
    return [c];
  });
  sh.getRange(2, 3, out.length, 1).setNumberFormat('@').setValues(out);
  SpreadsheetApp.getActive().toast(`새 코드 ${made}개를 만들었어요. 이미 있던 코드는 그대로 두었어요.`, '우주 탐사', 6);
}

function randCode_(n) {
  let s = '';
  for (let i = 0; i < n; i++) s += CODE_CHARS.charAt(Math.floor(Math.random() * CODE_CHARS.length));
  return s;
}

function makeSlips() {
  const ss = SpreadsheetApp.getActive();
  const vals = ss.getSheetByName(ROSTER).getDataRange().getValues().slice(1).filter(v => v[0] && v[2]);
  let s = ss.getSheetByName('코드 안내문');
  if (s) s.clear(); else s = ss.insertSheet('코드 안내문');
  const rows = vals.map(v => [`학번 ${v[0]} ${v[1] || ''}`.trim(), `개인 코드: ${v[2]}`, `${APP_URL} → 설정 → 우리 반 연결에 입력 · 코드는 친구에게 알려 주지 마세요`]);
  if (rows.length) s.getRange(1, 1, rows.length, 3).setValues(rows);
  s.setColumnWidths(1, 2, 160); s.setColumnWidth(3, 520);
  ss.toast('[코드 안내문] 시트를 만들었어요. 인쇄해서 잘라 나눠 주세요.', '우주 탐사', 6);
}

/* ---------------- 웹 앱 ---------------- */
function doGet() {
  return out_({ ok: true, app: 'space-study', msg: '서버가 켜져 있어요' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad_request' }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const a = auth_(String(req.sid || ''), String(req.code || '').toUpperCase().trim());
    if (!a.ok) return out_(a);
    if (req.action === 'register') return out_({ ok: true, label: label_(a.sid) });
    if (req.action === 'submit') return out_(submit_(a.sid, Array.isArray(req.records) ? req.records.slice(0, 50) : []));
    return out_({ ok: false, error: 'bad_action' });
  } finally {
    lock.releaseLock();
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function label_(sid) {
  const s = String(sid);
  return `${s[0]}학년 ${Number(s.slice(1, 3))}반 ${Number(s.slice(3, 5))}번`;
}

function auth_(sid, code) {
  if (!/^\d{5}$/.test(sid)) return { ok: false, error: 'bad_sid' };
  const cache = CacheService.getScriptCache();
  const key = 'fail_' + sid;
  const fails = Number(cache.get(key) || 0);
  if (fails >= MAX_FAILS) return { ok: false, error: 'locked' };
  const rows = SpreadsheetApp.getActive().getSheetByName(ROSTER).getDataRange().getValues().slice(1);
  const row = rows.find(v => String(v[0]).trim() === sid);
  if (!row || !row[2] || String(row[2]).toUpperCase().trim() !== code) {
    cache.put(key, String(fails + 1), LOCK_SEC);
    return { ok: false, error: 'wrong_code', left: Math.max(0, MAX_FAILS - fails - 1) };
  }
  if (String(row[3]).trim() === '정지') return { ok: false, error: 'blocked' };
  cache.remove(key);
  return { ok: true, sid };
}

function validate_(r) {
  if (!r || typeof r !== 'object') return 'bad';
  if (!/^[A-Za-z0-9_-]{6,40}$/.test(String(r.id || ''))) return 'bad_id';
  const m = /^(\d{4}-\d{2}-\d{2}) (\d{2}:\d{2})$/.exec(String(r.t || ''));
  if (!m) return 'bad_time';
  const day = new Date(m[1] + 'T00:00:00+09:00');
  const now = new Date();
  if (isNaN(day) || day.getTime() > now.getTime() + 36 * 3600e3) return 'future';
  if (now.getTime() - day.getTime() > 45 * 86400e3) return 'too_old';
  const d = Number(r.d);
  if (!(d >= 60 && d <= MAX_SESSION_SEC)) return 'bad_duration';
  if (!['pomo', 'free'].includes(r.mode)) return 'bad_mode';
  const subj = String(r.subj || '').trim();
  if (!subj || subj.length > 20) return 'bad_subject';
  return null;
}

function submit_(sid, recs) {
  const sh = SpreadsheetApp.getActive().getSheetByName(LOG);
  const last = sh.getLastRow();
  const old = last > 1 ? sh.getRange(2, 1, last - 1, 14).getValues() : [];
  const ids = new Set(old.map(v => String(v[12])));
  const saved = [], rejected = [], rows = [];
  const dayTotals = {};
  old.forEach(v => { if (String(v[1]) === sid) dayTotals[v[3]] = (dayTotals[v[3]] || 0) + Number(v[7] || 0); });
  const cls = `${sid[0]}-${Number(sid.slice(1, 3))}`;
  recs.forEach(r => {
    const bad = validate_(r);
    if (bad) { rejected.push({ id: r && r.id, reason: bad }); return; }
    if (ids.has(String(r.id))) { saved.push(r.id); return; }   // 이미 받은 기록: 다시 저장하지 않고 받은 것으로 처리
    const [day, time] = r.t.split(' ');
    const min = Math.round(Number(r.d) / 60);
    dayTotals[day] = (dayTotals[day] || 0) + min;
    const clean = (x, lo, hi) => { const n = Number(x); return isFinite(n) ? Math.min(hi, Math.max(lo, Math.round(n))) : ''; };
    rows.push([new Date(), Number(sid), cls, day, time, String(r.subj).trim().slice(0, 20), r.mode === 'pomo' ? '뽀모도로' : '자유',
      min, clean(r.n, 0, 50), clean(r.aw, 0, 999), clean(Number(r.aws) / 60, 0, 999), r.nz == null ? '' : clean(r.nz, 0, 130),
      String(r.id), dayTotals[day] > DAILY_FLAG_MIN ? '하루 12시간 초과' : '']);
    ids.add(String(r.id));
    saved.push(r.id);
  });
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 14).setValues(rows);
  return { ok: true, saved, rejected };
}
