/**
 * 학생 활동 기록 앱 (생기부 AI 실습실 · 직접 만들기)
 *
 * 만드는 법 (자세한 안내는 실습실의 '우리 학교 앱 만들기' 페이지)
 *  1. 새 구글 시트 > 확장 프로그램 > Apps Script
 *  2. 이 파일(Code.gs)과 Student, Teacher 두 HTML 파일을 붙여 넣고 저장
 *  3. 시트를 새로고침 > '활동 기록 앱' 메뉴 > 1. 처음 준비하기, 2. 교사 비밀번호 정하기
 *  4. 배포 > 새 배포 > 웹 앱 (실행: 나 / 액세스: 모든 사용자)
 *  5. 학생 주소: 웹 앱 주소  /  교사 주소: 웹 앱 주소 끝에 ?page=teacher
 *
 * 저장 위치: 이 시트의 '설정', '명단', '기록', '계정'(숨김) 탭
 * 학생 비밀번호는 학생이 첫 접속 때 직접 만들고, 솔트 + SHA-256 해시로만 저장함
 */
const SH = { set: '설정', roster: '명단', rec: '기록', acc: '계정' };
const REC_HEAD = ['제출 시각', '학번', '이름', '구분', '세부', '활동명', '내 역할', '내가 한 일',
  '어려웠던 점과 해결 방법', '달라진 점', '더 해 보고 싶은 것', '결과물 링크', 'AI 사용', '교사 확인', '기록 ID'];
const KINDS = ['교과', '동아리', '행동'];
const SESSION_SEC = 6 * 60 * 60;   // 로그인 유지 6시간
const MAX_FAIL = 5;                // 비밀번호 5번 틀리면
const LOCK_SEC = 10 * 60;          // 10분 잠금

/* ================= 화면 ================= */

function doGet(e) {
  const teacher = !!(e && e.parameter && e.parameter.page === 'teacher');
  const title = settings_().title;
  return HtmlService.createHtmlOutputFromFile(teacher ? 'Teacher' : 'Student')
    .setTitle(teacher ? title + ' · 교사 화면' : title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('활동 기록 앱')
    .addItem('1. 처음 준비하기', 'setup')
    .addItem('2. 교사 비밀번호 정하기', 'setTeacherPassword')
    .addSeparator()
    .addItem('학생 비밀번호 초기화', 'resetStudentPrompt')
    .addToUi();
}

/* ================= 교사가 시트 메뉴에서 실행 ================= */

/** 처음 1회: 설정, 명단, 기록, 계정(숨김) 탭을 만든다. 이미 있으면 건드리지 않는다. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(SH.set)) {
    const s = ss.insertSheet(SH.set, 0);
    s.getRange(1, 1, 6, 3).setValues([
      ['항목', '값', '설명'],
      ['앱 이름', '활동 기록지', '학생 화면 맨 위에 보이는 이름'],
      ['교과', '국어, 수학, 사회, 역사, 도덕, 과학, 기술·가정, 정보, 영어, 체육, 음악, 미술', '학생이 고르는 교과 (쉼표로 구분)'],
      ['동아리', '과학탐구반, 방송반', '학생이 고르는 동아리 (쉼표로 구분)'],
      ['행동', '학급활동, 봉사·나눔, 생활·관계, 진로', '행동특성 참고용 기록 영역 (쉼표로 구분)'],
      ['기록 받기', '열림', "'닫힘'으로 바꾸면 학생이 제출할 수 없음"]
    ]);
    s.getRange(1, 1, 1, 3).setFontWeight('bold');
    s.setFrozenRows(1);
    s.setColumnWidth(1, 110); s.setColumnWidth(2, 520); s.setColumnWidth(3, 300);
  }
  if (!ss.getSheetByName(SH.roster)) {
    const r = ss.insertSheet(SH.roster, 1);
    r.getRange('A:A').setNumberFormat('@');   // 학번을 글자로 (앞자리 0 보존)
    r.getRange(1, 1, 3, 4).setValues([
      ['학번', '이름', '동아리', '교사 관찰 메모'],
      ['10101', '예시학생', '과학탐구반', ''],
      ['10102', '예시학생2', '방송반', '']
    ]);
    r.getRange(1, 1, 1, 4).setFontWeight('bold');
    r.setFrozenRows(1);
    r.setColumnWidth(4, 420);
  }
  recSheet_();
  accSheet_();
  const text = "준비 완료. '명단' 탭의 예시 두 줄을 지우고 학생 학번과 이름을 넣으세요. 그다음 메뉴에서 '2. 교사 비밀번호 정하기'를 실행하세요.";
  try { SpreadsheetApp.getUi().alert(text); } catch (err) { Logger.log(text); }
}

/** 교사 화면 비밀번호 (6자 이상). 시트에는 남지 않고 스크립트 속성에 해시로만 저장 */
function setTeacherPassword() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('교사 비밀번호 정하기', '교사 화면에 들어갈 비밀번호를 6자 이상 입력하세요.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const pw = r.getResponseText();
  if (pw.length < 6) { ui.alert('6자 이상이어야 해요. 다시 실행해 주세요.'); return; }
  const salt = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperties({ TEACHER_SALT: salt, TEACHER_HASH: hash_(salt, pw) });
  ui.alert('교사 비밀번호를 정했어요. 웹 앱 주소 끝에 ?page=teacher 를 붙여 들어가세요.');
}

function resetStudentPrompt() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('학생 비밀번호 초기화', '초기화할 학번을 입력하세요.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  ui.alert(resetStudent_(r.getResponseText()));
}

/* ================= 학생 ================= */

/** 로그인 또는 첫 접속 비밀번호 만들기. p = { id, name, pw, pw2 } */
function stLogin(p) {
  const id = String(p && p.id || '').trim();
  const name = norm_(p && p.name);
  const pw = String(p && p.pw || '');
  if (!id || !name || !pw) return { ok: false, msg: '학번, 이름, 비밀번호를 모두 입력해 주세요.' };

  const cache = CacheService.getScriptCache();
  const failKey = 'sfail_' + id;
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= MAX_FAIL) return { ok: false, msg: '여러 번 틀려서 10분 동안 들어갈 수 없어요. 잠시 후 다시 해 주세요.' };

  const me = roster_().find(s => s.id === id && norm_(s.name) === name);
  if (!me) { cache.put(failKey, String(fails + 1), LOCK_SEC); return { ok: false, msg: '학번과 이름이 명단과 맞지 않아요.' }; }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = accSheet_();
    const rows = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues();
    const idx = rows.findIndex(r => r[0].trim() === id);
    if (idx < 0) {
      if (pw.length < 4 || pw.length > 20) return { ok: false, first: true, msg: '처음 접속이에요. 비밀번호를 4~20자로 만들어 주세요.' };
      if (!p.pw2) return { ok: false, first: true, msg: '처음 접속이에요. 같은 비밀번호를 한 번 더 입력해 주세요.' };
      if (p.pw2 !== pw) return { ok: false, first: true, msg: '두 비밀번호가 달라요. 다시 입력해 주세요.' };
      const salt = Utilities.getUuid();
      sh.appendRow([id, salt, "'" + hash_(salt, pw), new Date(), new Date()]);
    } else {
      const salt = rows[idx][1], saved = rows[idx][2];
      if (hash_(salt, pw) !== saved) {
        cache.put(failKey, String(fails + 1), LOCK_SEC);
        const left = MAX_FAIL - fails - 1;
        return { ok: false, msg: left > 0 ? `비밀번호가 맞지 않아요. (${left}번 더 틀리면 10분 잠금)` : '여러 번 틀려서 10분 동안 들어갈 수 없어요.' };
      }
      sh.getRange(idx + 2, 5).setValue(new Date());
    }
  } finally {
    lock.releaseLock();
  }
  cache.remove(failKey);
  const token = Utilities.getUuid();
  cache.put('st_' + token, id, SESSION_SEC);
  return Object.assign({ ok: true, token: token }, profile_(me));
}

/** 새로고침했을 때 로그인 유지 */
function stResume(token) {
  const id = who_('st_', token, true);
  const me = id && roster_().find(s => s.id === id);
  if (!me) return { ok: false };
  return Object.assign({ ok: true, token: token }, profile_(me));
}

function stLogout(token) {
  if (token) CacheService.getScriptCache().remove('st_' + token);
  return { ok: true };
}

/** 제출: 서버에서 다시 확인하고 '기록' 탭에 한 줄 추가 */
function stSubmit(token, v) {
  const id = who_('st_', token);
  const st = settings_();
  if (!st.open) throw new Error('지금은 기록을 받지 않아요. 선생님께 여쭤 보세요.');
  const me = roster_().find(s => s.id === id);
  if (!me) throw new Error('명단에서 찾을 수 없어요. 선생님께 여쭤 보세요.');
  const kind = clean_(v.kind), detail = clean_(v.detail);
  const list = { '교과': st.subjects, '동아리': st.clubs, '행동': st.behs }[kind];
  if (!list) throw new Error('구분(교과·동아리·행동)을 다시 골라 주세요.');
  if (list.indexOf(detail) < 0) throw new Error(kind + ' 항목을 다시 골라 주세요.');
  if (!clean_(v.act)) throw new Error('활동명을 써 주세요.');
  if (!clean_(v.roles)) throw new Error('내 역할을 하나 이상 골라 주세요.');
  if (!clean_(v.did) || !clean_(v.hard) || !clean_(v.chg)) throw new Error('서술 세 칸을 모두 써 주세요.');
  if (!clean_(v.ai)) throw new Error('AI 사용 여부를 골라 주세요.');

  const val = {
    '제출 시각': new Date(), '학번': "'" + id, '이름': me.name, '구분': kind, '세부': detail,
    '활동명': clean_(v.act, 100), '내 역할': clean_(v.roles, 200), '내가 한 일': clean_(v.did),
    '어려웠던 점과 해결 방법': clean_(v.hard), '달라진 점': clean_(v.chg), '더 해 보고 싶은 것': clean_(v.more),
    '결과물 링크': clean_(v.link, 500), 'AI 사용': clean_(v.ai, 200), '교사 확인': false, '기록 ID': Utilities.getUuid().slice(0, 8)
  };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = recSheet_();
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(h => h.trim());
    sh.appendRow(head.map(h => (h in val ? safe_(val[h]) : '')));
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

/** 내 기록 (교사 확인 여부는 보내지 않음) */
function stMine(token) {
  const id = who_('st_', token);
  return records_().filter(r => r.id === id).map(r => ({
    time: r.time, kind: r.kind, detail: r.detail, act: r.act, did: r.did, hard: r.hard, chg: r.chg
  })).reverse();
}

/* ================= 교사 ================= */

function tcLogin(pw) {
  const props = PropertiesService.getScriptProperties();
  const salt = props.getProperty('TEACHER_SALT'), saved = props.getProperty('TEACHER_HASH');
  if (!salt || !saved) return { ok: false, msg: "아직 교사 비밀번호가 없어요. 시트 메뉴 '활동 기록 앱 > 2. 교사 비밀번호 정하기'를 먼저 실행하세요." };
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('tfail') || 0);
  if (fails >= MAX_FAIL) return { ok: false, msg: '여러 번 틀려서 10분 동안 들어갈 수 없어요.' };
  if (hash_(salt, String(pw || '')) !== saved) {
    cache.put('tfail', String(fails + 1), LOCK_SEC);
    return { ok: false, msg: '비밀번호가 맞지 않아요.' };
  }
  cache.remove('tfail');
  const token = Utilities.getUuid();
  cache.put('tc_' + token, 'teacher', SESSION_SEC);
  return { ok: true, token: token };
}

function tcResume(token) { return { ok: !!who_('tc_', token, true) }; }

function tcLogout(token) {
  if (token) CacheService.getScriptCache().remove('tc_' + token);
  return { ok: true };
}

/** 교사 화면에 필요한 모든 자료 */
function tcData(token) {
  who_('tc_', token);
  const st = settings_();
  const acc = accSheet_();
  const hasPw = {};
  if (acc.getLastRow() > 1) acc.getRange(2, 1, acc.getLastRow() - 1, 1).getDisplayValues().forEach(r => { hasPw[r[0].trim()] = true; });
  return {
    title: st.title, open: st.open, subjects: st.subjects,
    students: roster_().map(s => Object.assign({}, s, { hasPw: !!hasPw[s.id] })),
    records: records_()
  };
}

/** 기록 한 건의 '교사 확인' 표시 */
function tcCheck(token, rid, on) {
  who_('tc_', token);
  const sh = recSheet_();
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(h => h.trim());
  const cId = head.indexOf('기록 ID'), cOk = head.indexOf('교사 확인');
  if (cId < 0 || cOk < 0 || sh.getLastRow() < 2) throw new Error('기록 탭의 머리글을 확인해 주세요.');
  const ids = sh.getRange(2, cId + 1, sh.getLastRow() - 1, 1).getDisplayValues();
  const i = ids.findIndex(r => r[0] === rid);
  if (i < 0) throw new Error('기록을 찾을 수 없어요. 새로고침해 주세요.');
  sh.getRange(i + 2, cOk + 1).setValue(!!on);
  return { ok: true };
}

/** 학생별 교사 관찰 메모 ('명단' 탭 D열) */
function tcMemo(token, id, text) {
  who_('tc_', token);
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.roster);
  const ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getDisplayValues();
  const i = ids.findIndex(r => r[0].trim() === String(id).trim());
  if (i < 0) throw new Error('명단에서 찾을 수 없어요.');
  sh.getRange(i + 2, 4).setValue(safe_(clean_(text, 3000)));
  return { ok: true };
}

function tcResetPw(token, id) {
  who_('tc_', token);
  return { ok: true, msg: resetStudent_(id) };
}

/* ================= 내부 함수 ================= */

function settings_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.set);
  const map = {};
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(r => { map[r[0].trim()] = r[1]; });
  const list = k => String(map[k] || '').split(/[,，\n]/).map(x => x.trim()).filter(Boolean);
  return {
    title: String(map['앱 이름'] || '활동 기록지').trim(),
    subjects: list('교과'), clubs: list('동아리'), behs: list('행동'),
    open: String(map['기록 받기'] || '열림').trim() !== '닫힘'
  };
}

function roster_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.roster);
  if (!sh) throw new Error("'명단' 탭이 없어요. 선생님이 시트 메뉴에서 '처음 준비하기'를 실행해야 해요.");
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getDisplayValues()
    .filter(r => r[0].trim() && r[1].trim())
    .map(r => ({ id: r[0].trim(), name: r[1].trim(), club: r[2].trim(), memo: r[3] }));
}

function records_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.rec);
  if (!sh || sh.getLastRow() < 2) return [];
  const rng = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn());
  const shown = rng.getDisplayValues(), raw = rng.getValues();
  const head = shown[0].map(h => h.trim());
  const c = n => head.indexOf(n);
  const get = (r, n) => (c(n) < 0 ? '' : r[c(n)]);
  return shown.slice(1).map((r, i) => ({
    rid: get(r, '기록 ID'), time: get(r, '제출 시각'), id: String(get(r, '학번')).replace(/^'/, '').trim(),
    kind: get(r, '구분'), detail: get(r, '세부'), act: get(r, '활동명'), roles: get(r, '내 역할'),
    did: get(r, '내가 한 일'), hard: get(r, '어려웠던 점과 해결 방법'), chg: get(r, '달라진 점'),
    more: get(r, '더 해 보고 싶은 것'), link: get(r, '결과물 링크'), ai: get(r, 'AI 사용'),
    checked: c('교사 확인') >= 0 && raw[i + 1][c('교사 확인')] === true
  })).filter(r => r.id);
}

function profile_(me) {
  const st = settings_();
  return { id: me.id, name: me.name, club: me.club, title: st.title, open: st.open,
    subjects: st.subjects, clubs: st.clubs, behs: st.behs };
}

function resetStudent_(id) {
  id = String(id || '').trim();
  const sh = accSheet_();
  const rows = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues();
  const i = rows.findIndex(r => r[0].trim() === id);
  CacheService.getScriptCache().remove('sfail_' + id);
  if (i < 0) return id + ' 학생은 아직 비밀번호를 만들지 않았어요.';
  sh.deleteRow(i + 2);
  return id + ' 학생의 비밀번호를 지웠어요. 다음 접속 때 새로 만들면 됩니다.';
}

function who_(prefix, token, quiet) {
  const cache = CacheService.getScriptCache();
  const v = token ? cache.get(prefix + token) : null;
  if (!v) { if (quiet) return null; throw new Error('로그인이 만료됐어요. 다시 들어와 주세요.'); }
  cache.put(prefix + token, v, SESSION_SEC);   // 쓸 때마다 연장
  return v;
}

function recSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SH.rec);
  if (!sh) sh = ss.insertSheet(SH.rec);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, REC_HEAD.length).setValues([REC_HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    const col = REC_HEAD.indexOf('교사 확인') + 1;
    sh.getRange(2, col, sh.getMaxRows() - 1, 1)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
  }
  return sh;
}

function accSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SH.acc);
  if (!sh) {
    sh = ss.insertSheet(SH.acc);
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange(1, 1, 1, 5).setValues([['학번', '솔트', '비밀번호 해시', '만든 때', '최근 로그인']]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.hideSheet();
  }
  return sh;
}

function hash_(salt, pw) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}

function norm_(s) { return String(s || '').replace(/\s+/g, ''); }
function clean_(s, max) { return String(s == null ? '' : s).trim().slice(0, max || 2000); }
function safe_(x) { return (typeof x === 'string' && /^[=+\-@]/.test(x)) ? "'" + x : x; }   // 수식 주입 방지
