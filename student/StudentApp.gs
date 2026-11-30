/**
 * 학생 활동 기록 앱 (웹앱) v2: 학번 + 이름 + 비밀번호 로그인
 * - 시트 템플릿에 바인딩된 Apps Script 프로젝트에 새 스크립트 파일로 추가
 * - 배포: 웹 앱 / 실행 주체: 나 / 액세스: 모든 사용자 (학생에게 구글 계정이 없어도 됨)
 * - 비밀번호는 학생이 첫 접속 때 직접 만들고, 숨김 '계정' 탭에 솔트+SHA-256 해시로만 저장
 * - 기존 '생기부 도우미'(설문 생성) 스크립트와 이름이 겹치지 않게 APP_ / app 접두어 사용
 */
const APP_RESP = '응답';
const APP_SETTING = '설정';
const APP_ACCOUNT = '계정';
const APP_SESSION_SEC = 6 * 60 * 60;   // 로그인 유지 6시간
const APP_MAX_FAIL = 5;                // 비밀번호 5회 틀리면
const APP_LOCK_SEC = 10 * 60;          // 10분 잠금
const APP_HEADERS = ['타임스탬프', '이메일 주소', '학번', '영역', '활동명', '내 역할', '내가 한 일',
  '어려웠던 점과 해결 방법', '달라진 점', '더 해 보고 싶은 것', '결과물 링크', 'AI 사용', 'AI 사용 내용', '교사 확인', '교사 메모'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('student')
    .setTitle('활동 기록지')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ================= 로그인 ================= */

/**
 * 로그인 또는 첫 접속 비밀번호 만들기
 * p = { id, name, pw, pw2 }  (pw2는 첫 접속 확인용)
 */
function appLogin(p) {
  const id = String(p && p.id || '').trim();
  const name = appNorm_(p && p.name);
  const pw = String(p && p.pw || '');
  if (!id || !name || !pw) return { ok: false, msg: '학번, 이름, 비밀번호를 모두 입력해 주세요.' };

  const cache = CacheService.getScriptCache();
  const failKey = 'fail_' + id;
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= APP_MAX_FAIL) return { ok: false, msg: '여러 번 틀려서 10분 동안 로그인할 수 없어요. 잠시 후 다시 해 주세요.' };

  const st = appSettings_();
  const me = st.roster.find(r => r.id === id && appNorm_(r.name) === name);
  if (!me) { cache.put(failKey, String(fails + 1), APP_LOCK_SEC); return { ok: false, msg: '학번과 이름이 명단과 맞지 않아요.' }; }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = appAccountSheet_();
    const rows = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues();
    const idx = rows.findIndex(r => String(r[0]).replace(/^'/, '').trim() === id);

    if (idx < 0) {
      // 첫 접속: 비밀번호 만들기
      if (pw.length < 4 || pw.length > 20) return { ok: false, first: true, msg: '처음 접속이에요. 비밀번호를 4~20자로 만들어 주세요.' };
      if (!p.pw2) return { ok: false, first: true, msg: '처음 접속이에요. 같은 비밀번호를 한 번 더 입력해 주세요.' };
      if (p.pw2 !== pw) return { ok: false, first: true, msg: '두 비밀번호가 달라요. 다시 입력해 주세요.' };
      const salt = Utilities.getUuid();
      sh.appendRow(["'" + id, salt, "'" + appHash_(salt, pw), new Date(), new Date()]);   // 해시가 + 나 = 로 시작해도 글자로 저장
    } else {
      const [, salt, hash] = rows[idx];
      if (appHash_(salt, pw) !== hash) {
        cache.put(failKey, String(fails + 1), APP_LOCK_SEC);
        const left = APP_MAX_FAIL - fails - 1;
        return { ok: false, msg: left > 0 ? `비밀번호가 맞지 않아요. (${left}번 더 틀리면 10분 잠금)` : '여러 번 틀려서 10분 동안 로그인할 수 없어요.' };
      }
      sh.getRange(idx + 2, 5).setValue(new Date());   // 최근 로그인
    }
  } finally {
    lock.releaseLock();
  }

  cache.remove(failKey);
  const token = Utilities.getUuid();
  cache.put('tok_' + token, id, APP_SESSION_SEC);
  return Object.assign({ ok: true, token: token }, appProfile_(id, st));
}

/** 새로고침 등으로 다시 열었을 때 로그인 유지 확인 */
function appResume(token) {
  const id = appWho_(token, true);
  if (!id) return { ok: false };
  return Object.assign({ ok: true, token: token }, appProfile_(id, appSettings_()));
}

function appLogout(token) {
  if (token) CacheService.getScriptCache().remove('tok_' + token);
  return { ok: true };
}

/* ================= 기록 ================= */

/** 제출: 서버에서 다시 확인하고 '응답' 탭에 머리글 기준으로 한 줄 추가 */
function appSubmit(token, v) {
  const id = appWho_(token);
  const st = appSettings_();
  const clean = s => String(s || '').trim().slice(0, 2000);
  if (st.areas.indexOf(clean(v.area)) < 0) throw new Error('영역을 다시 골라 주세요.');
  if (st.acts.indexOf(clean(v.act)) < 0) throw new Error('활동명을 다시 골라 주세요.');
  if (!clean(v.roles)) throw new Error('내 역할을 하나 이상 골라 주세요.');
  if (!clean(v.did) || !clean(v.hard) || !clean(v.chg)) throw new Error('서술 세 칸을 모두 써 주세요.');
  if (!clean(v.ai)) throw new Error('AI 사용 여부를 골라 주세요.');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = appRespSheet_();
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(h => h.trim());
    const val = {
      '타임스탬프': new Date(), '학번': "'" + id,
      '영역': clean(v.area), '활동명': clean(v.act), '내 역할': clean(v.roles),
      '내가 한 일': clean(v.did), '어려웠던 점과 해결 방법': clean(v.hard), '달라진 점': clean(v.chg),
      '더 해 보고 싶은 것': clean(v.more), '결과물 링크': clean(v.link),
      'AI 사용': clean(v.ai), 'AI 사용 내용': clean(v.aiDetail)
    };
    const safe = x => (typeof x === 'string' && /^[=+\-@]/.test(x)) ? "'" + x : x;   // 수식 주입 방지
    sh.appendRow(head.map(h => h in val ? safe(val[h]) : ''));
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

/** 내 기록 (교사 확인·메모는 보내지 않음) */
function appMyEntries(token) {
  const id = appWho_(token);
  const sh = SpreadsheetApp.getActive().getSheetByName(APP_RESP);
  if (!sh || sh.getLastRow() < 2) return [];
  const data = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getDisplayValues();
  const head = data[0].map(h => h.trim());
  const c = n => head.indexOf(n);
  return data.slice(1)
    .filter(r => String(r[c('학번')]).replace(/^'/, '').trim() === id)
    .map(r => ({ date: r[c('타임스탬프')], area: r[c('영역')], act: r[c('활동명')],
      did: r[c('내가 한 일')], hard: r[c('어려웠던 점과 해결 방법')], chg: r[c('달라진 점')] }))
    .reverse();
}

/* ================= 교사용 (편집기에서 실행) ================= */

/** 처음 1회: '응답' 탭, 숨김 '계정' 탭, 모아보기·AI 입력용 수식 준비 */
function appSetup() {
  const sh = appRespSheet_();
  appAccountSheet_();
  if (typeof prepareResponseSheet_ === 'function') prepareResponseSheet_(sh);   // 생기부 도우미 스크립트가 있으면 서식·드롭다운 적용
  if (typeof writeFormulas_ === 'function') writeFormulas_(APP_RESP);          // 모아보기·AI 입력용 탭이 '응답'을 읽도록
  Logger.log("준비 완료. 배포 > 새 배포 > 웹 앱(실행: 나 / 액세스: 모든 사용자)으로 배포하세요.");
}

/** 비밀번호를 잊은 학생: 편집기에서 appResetPasswordPrompt 실행 또는 appResetPassword('10101') */
function appResetPassword(id) {
  id = String(id || '').trim();
  const sh = appAccountSheet_();
  if (sh.getLastRow() < 2) return Logger.log('등록된 계정이 없어요.');
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues();
  const i = rows.findIndex(r => String(r[0]).replace(/^'/, '').trim() === id);
  if (i < 0) return Logger.log(id + ': 등록된 비밀번호가 없어요.');
  sh.deleteRow(i + 2);
  CacheService.getScriptCache().remove('fail_' + id);
  Logger.log(id + ': 비밀번호를 지웠어요. 학생이 다음 접속 때 새로 만들면 됩니다.');
}

function appResetPasswordPrompt() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('비밀번호 초기화', '초기화할 학번을 입력하세요.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() === ui.Button.OK) { appResetPassword(r.getResponseText()); ui.alert(r.getResponseText().trim() + ' 학생의 비밀번호를 초기화했어요.'); }
}

/* ================= 내부 함수 ================= */

function appWho_(token, quiet) {
  const id = token ? CacheService.getScriptCache().get('tok_' + token) : null;
  if (!id && !quiet) throw new Error('로그인이 만료됐어요. 다시 로그인해 주세요.');
  if (id) CacheService.getScriptCache().put('tok_' + token, id, APP_SESSION_SEC);   // 사용할 때마다 연장
  return id;
}

function appSettings_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(APP_SETTING);
  const last = sh.getLastRow();
  const rows = last < 2 ? [] : sh.getRange(2, 1, last - 1, 5).getDisplayValues();   // A 학번, B 영역, C 활동명, D 가명코드, E 이름
  return {
    roster: rows.filter(r => String(r[0]).trim() && String(r[4]).trim()).map(r => ({ id: String(r[0]).trim(), name: String(r[4]).trim() })),
    areas: rows.map(r => String(r[1]).trim()).filter(Boolean),
    acts: rows.map(r => String(r[2]).trim()).filter(Boolean)
  };
}

function appProfile_(id, st) {
  const me = st.roster.find(r => r.id === id) || { name: '' };
  return { id: id, name: me.name, areas: st.areas, acts: st.acts };
}

function appNorm_(s) { return String(s || '').replace(/\s+/g, ''); }

function appHash_(salt, pw) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}

function appRespSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(APP_RESP);
  if (!sh) sh = ss.insertSheet(APP_RESP, 2);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, APP_HEADERS.length).setValues([APP_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function appAccountSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(APP_ACCOUNT);
  if (!sh) {
    sh = ss.insertSheet(APP_ACCOUNT);
    sh.getRange(1, 1, 1, 5).setValues([['학번', '솔트', '비밀번호 해시', '만든 때', '최근 로그인']]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.hideSheet();
  }
  return sh;
}
