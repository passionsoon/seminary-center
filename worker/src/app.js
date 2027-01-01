// 자동 생성 파일 — Code.gs를 고쳐 build.js로 다시 만드세요
export function makeApp({ SpreadsheetApp, PropertiesService, CacheService, LockService, ContentService, HtmlService, Utilities, UrlFetchApp, ScriptApp, DriveApp, Logger }) {
async function __forEach(a, f) { for (let i = 0; i < a.length; i++) await f(a[i], i, a); }
async function __map(a, f) { const o = []; for (let i = 0; i < a.length; i++) o.push(await f(a[i], i, a)); return o; }
async function __filter(a, f) { const o = []; for (let i = 0; i < a.length; i++) if (await f(a[i], i, a)) o.push(a[i]); return o; }
async function __find(a, f) { for (let i = 0; i < a.length; i++) if (await f(a[i], i, a)) return a[i]; }
async function __findIndex(a, f) { for (let i = 0; i < a.length; i++) if (await f(a[i], i, a)) return i; return -1; }
async function __some(a, f) { for (let i = 0; i < a.length; i++) if (await f(a[i], i, a)) return true; return false; }
async function __every(a, f) { for (let i = 0; i < a.length; i++) if (!(await f(a[i], i, a))) return false; return true; }
async function __flatMap(a, f) { return [].concat(...(await __map(a, f))); }
/**
 * ════════════════════════════════════════════════════════════════
 *  논산교회 신학부 데이터센터  —  운영 사이트용 API (Apps Script)
 * ════════════════════════════════════════════════════════════════
 *  설치 (한 번만)
 *   1) 「논산교회 신학부 데이터센터」 구글 시트 → 확장 프로그램 → Apps Script
 *   2) Code.gs 내용을 모두 지우고 이 파일 전체를 붙여넣기 → 저장
 *   3) 시트를 새로고침 → 상단 「🌐 운영 사이트」 메뉴 → 「비밀번호 설정」
 *   4) Apps Script 화면 → 배포 → 새 배포 → 유형: 웹 앱
 *        실행 사용자: 나 / 액세스 권한: 모든 사용자 → 배포 → 권한 허용
 *   5) 나오는 「웹 앱 URL」을 운영 사이트 첫 화면의 「API 주소」에 붙여넣기
 *
 *  코드를 고친 뒤에는: 배포 → 배포 관리 → 연필 → 버전 「새 버전」 → 배포
 *  (URL은 그대로 유지됩니다)
 * ════════════════════════════════════════════════════════════════
 */

const TABLES = {
  staff: {
    sheet: 'DB_사명자', key: ['고유번호'],   // 고유번호는 부서 자체 번호를 직접 입력
    inputs: ['고유번호', '이름', '직책', '직분', '생년월일', '상위자(고유번호)', '소속팀', '연락처', '상태', '시작일', '비고', '순서', '실제생년월일', '양음력', '사진', '성별', '센터', '입교일', '사명시작일', '기수이력'],   // 사진: 증명사진 JPEG(data URL, 240×300) · 시작일 = 부서 근무 시작일
    dates: ['생년월일', '시작일', '실제생년월일', '입교일', '사명시작일'], nums: ['순서']
  },
  orgchg: {   // 조직 변동 이력 (이동(+) · 센터 이동 · 면직 · 휴직 · 복직 · 이동(-))
    sheet: 'DB_조직변동', key: ['변동ID'], prefix: 'OC-', digits: 4,
    inputs: ['변동ID', '변동일', '구분', '센터', '고유번호', '이름', '변동직책', '사유', '상세사유', '기록자', '기록일시'],
    dates: ['변동일']
  },
  staffedu: {   // 사명자 교육 현황 (받은 교육 · 세미나 · 시험)
    sheet: 'DB_사명자교육', key: ['교육ID'], prefix: 'ED-', digits: 4,
    inputs: ['교육ID', '고유번호', '이름', '교육명', '구분', '시작일', '종료일', '기관', '결과', '비고', '기록자', '기록일시'],
    dates: ['시작일', '종료일']
  },
  absrep: {   // 결석보고서 (텔레그램 출석방 · 사이트)
    sheet: 'DB_결석보고', key: ['보고ID'],
    inputs: ['보고ID', '기수명', '날짜', '수강생ID', '이름', '담당전도사', '상태', '결석사유', '연락한사람', '선보강', '보강일정', '보강일시', '미정시계획', '돌봄계획', '작성자', '작성일시'],
    dates: ['날짜'], datetimes: ['보강일시', '작성일시']
  },
  prechk: {   // 수업 전날 참석 확인
    sheet: 'DB_참석확인', key: ['확인ID'],
    inputs: ['확인ID', '기수명', '날짜', '수강생ID', '이름', '담당전도사', '상태', '확인자', '확인일시', '사유'],
    dates: ['날짜'], datetimes: ['확인일시']
  },
  prop: {   // 부동산 현황: 센터·교실·숙소 등 (보증금·월세·관리비·계약 · 출입/와이파이/컴퓨터 비밀번호)
    sheet: 'DB_부동산', key: ['시설ID'], prefix: 'PR-', digits: 3,
    inputs: ['시설ID', '이름', '구분', '상태', '주소', '상세주소', '층', '평수', '용도', '대면교실', '영상교실', '수용인원',
             '계약형태', '보증금', '월세', '관리비', '납부일', '납부방법', '계약시작', '계약만기', '임대인', '임대인연락처', '관리실연락처',
             '현관비밀번호', '와이파이이름', '와이파이비밀번호', '사무실비밀번호', '컴퓨터비밀번호', '기타비밀번호', '메모', '순서',
             // 부동산 현황 보고서 양식 (지파 보고용)
             '공식명칭', '소속', '보고구분', '면적', '공사비', '비품비', '매입가', '보증금출자', '월세출자', '관리비출자', '공사비출자', '비품비출자', '계약기간',
             '임차인', '임차인직분', '임차인직책', '임차인연락처', '건물개요', '교통여건', '건물상태', '시세', '채무관계', '권리보호', '신설사유', '종합평가', '보고일', '보고자'],
    dates: ['계약시작', '계약만기', '보고일'], nums: ['평수', '대면교실', '영상교실', '수용인원', '보증금', '월세', '관리비', '순서', '면적', '공사비', '비품비', '매입가']
  },
  sfin: {   // 신학부 자체 재정: 회계 월 마감 보고 (텔레그램 보고방에서 자동 저장)
    sheet: 'DB_신학부재정', key: ['구분', '월'],
    inputs: ['구분', '월', '이월금', '월입금', '월출금', '월잔액', '회계잔금', '검산', '보고자', '보고일시', '원문', '증빙', '비고'],
    nums: ['이월금', '월입금', '월출금', '월잔액', '회계잔금'], datetimes: ['보고일시']
  },
  cohort: {
    sheet: 'DB_기수', key: ['기수명'],
    inputs: ['기수명', '상태', '개강일', '센터등록일', '중등진급일', '고등진급일', '종강일(입교)', '강사', '전도사1', '전도사2',
             '(수동)입고수', '(수동)등록수', '(수동)중등수', '(수동)고등수', '(수동)입교수', '(수동)수료수', '비고', '실제시작일', '통장은행', '통장계좌', '통장예금주', '(수동)최종인원', '과정구분', '분류', '(수동)전도_복음방', '(수동)전도_센터',
             '등록기준', '(수동)수강접수', '(수동)예상입교', '종강예정월', '수업요일'],   // 등록기준: 6회 출석(12월반~) / 개강 1개월(그 전)
    dates: ['개강일', '센터등록일', '중등진급일', '고등진급일', '종강일(입교)', '실제시작일'],   // 개강일 = 행정 개강일
    nums: ['(수동)입고수', '(수동)등록수', '(수동)중등수', '(수동)고등수', '(수동)입교수', '(수동)수료수', '(수동)최종인원', '(수동)전도_복음방', '(수동)전도_센터', '(수동)수강접수', '(수동)예상입교']
  },
  student: {
    sheet: 'DB_수강생', key: ['수강생ID'], prefix: 'ST-', digits: 5,
    inputs: ['수강생ID', '기수명', '이름', '성별', '생년월일', '연락처', '소속부서', '인도자', '담당전도사',
             '입고일', '센터등록일', '중등진급일', '고등진급일', '입교일', '수료', '탈락일', '탈락사유', '탈락사유 상세', '출석률', '비고',
             '사람ID', '보관일', '주소', '실제생년월일', '양음력', '인도자부서', '섬김이', '섬김이부서', '교사', '교사부서', '분반', '유급일', '유급기수', '이전기수', '수료일', '수료의지', '예배기준', '시험기준', '전도기준', '미수료탈락'],   // 유급: 다른 기수로 옮김 (원래 기수 분모 −1, 새 기수 분모 +1)
    dates: ['생년월일', '입고일', '센터등록일', '중등진급일', '고등진급일', '입교일', '탈락일', '보관일', '실제생년월일', '유급일', '수료일'],
    bools: ['수료'], nums: ['출석률']
  },
  session: {
    sheet: 'DB_진도', key: ['기수명', '회차'],
    inputs: ['기수명', '회차', '날짜', '과정', '진도내용', '강사', '상태', '비고', '구분'],   // 구분: 강의(기본) / 행사(회차 1001~, 출석 없음)
    dates: ['날짜'], nums: ['회차']
  },
  attend: {
    sheet: 'DB_출석부', key: ['기록ID'],
    inputs: ['기록ID', '기수명', '회차', '날짜', '수강생ID', '이름', '출석', '보강일', '기록일시', '비고',
             '수정자', '결석사유', '연락메모', '연락완료'],
    dates: ['날짜', '보강일'], datetimes: ['기록일시'], nums: ['회차'], bools: ['연락완료']
  },
  summary: {
    sheet: 'DB_출석', key: ['기수명', '회차'],
    inputs: ['기수명', '날짜', '회차', '과정', '재적인원', '실시간출석', '보강출석', '비고'],
    dates: ['날짜'], nums: ['회차', '재적인원', '실시간출석', '보강출석']
  },
  survey: {   // 수강생 상세정보(앙케이트 항목) — 수강생 1명당 1줄, 수강생 화면에서 직접 입력
    sheet: 'DB_앙케이트', key: ['수강생ID'],
    inputs: ['수강생ID', '기수명', '이름',
             '에니어', '도형', 'MBTI', '혈액형', '거주형태', '최종학력', '결혼·이성친구', '자녀', '섭외유형', '신앙여부', '신앙년수',
             '인도자직책', '인도자연락처', '인도자컨셉', '인도자친분', '인도자주관리', '섬김이직책', '섬김이연락처', '섬김이컨셉', '섬김이친분', '섬김이주관리',
             '교사직책', '교사연락처', '교사컨셉', '교사친분', '가장 신뢰하는 사람',
             '육적상담 도구', '상담 초점', '고민·관심사', '영적따기 방법', '수강목적', '종교거부감', '종교거부감 내용', '복음방 횟수', '복음방 과목',
             '입막음 방법', '8개월 모략', '가족 목회자·신앙', '침 맞을 요소', '신천지 인식', '신천지 경계심', '성경 교재 인지', '성경 부담', '센터 소개 방법', '8개월 염려',
             '재수강 여부', '이전 탈락 사유', '가정 심방', '기본 인성', '건강', '경제(채무·사기)', '직업 문제', '센터에 부탁', '수정일시'],
    datetimes: ['수정일시']
  },
  fin: {   // 기수 재정: 기수 통장(카카오뱅크 등) 입금·출금. 은행 거래내역 엑셀을 가져오거나 직접 입력
    sheet: 'DB_재정', key: ['거래ID'],
    inputs: ['거래ID', '기수명', '일시', '구분', '금액', '잔액', '분류', '내용', '메모', '거래구분', '입력', '수정일시'],
    nums: ['금액', '잔액'], datetimes: ['일시', '수정일시']
  }
};
// 계산 시트 (읽기 전용): 시트이름 → 머리글 행
const STAT_SHEETS = { cohortStats: ['기수현황', 1], instructorStats: ['강사분석', 3], evangelistStats: ['전도사분석', 3] };
const TEXT_GUARD = ['고유번호', '수강생ID', '기수명', '연락처', '상위자(고유번호)', '기록ID', '이름', '사람ID', '거래ID', '통장계좌', '월'];
const SCHEMA_VERSION = '23';

// ───────── 메뉴 ─────────
function onOpen() {
  SpreadsheetApp.getUi().createMenu('🌐 운영 사이트')
    .addItem('비밀번호 설정', 'setPasswordUi')
    .addItem('자동 작업 설치(매일 알림·백업)', 'setup')
    .addItem('지금 매일 작업 실행', 'dailyJob')
    .addToUi();
}
function setPasswordUi() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('운영 사이트 비밀번호', '사이트 로그인에 쓸 비밀번호를 입력하세요 (4자 이상).', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const pw = r.getResponseText().trim();
  if (pw.length < 4) { ui.alert('4자 이상으로 입력해 주세요.'); return; }
  PropertiesService.getScriptProperties().setProperty('ADMIN_PASSWORD', pwHash_(pw));
  ui.alert('비밀번호를 저장했습니다. 이미 로그인한 기기는 다시 로그인해야 합니다.');
}

/** 시트에서 직접 고치면 미리 만들어 둔 응답을 버림 (사이트에 바로 반영) */
function onEdit() { bumpCache_(); }

// ───────── 진입점 ─────────
function doGet() { return out_({ ok: true, service: '신학부 데이터센터 API' }); }

async function doPost(e) {
  SS_ = null; TZ_ = null; SH_ = {}; forget_(); LAYOUT_ = {}; T0_ = Date.now(); TM_ = [];   // 요청마다 새로
  if (e && e.parameter && e.parameter.tg) return (await tgHook_(e));   // 텔레그램 웹훅 (버튼을 누르면 바로 처리)
  if (PropertiesService.getScriptProperties().getProperty('CF_LIVE')) return out_({ ok: false, error: '서버를 새 곳(Cloudflare)으로 옮겼어요. 페이지를 새로고침해 주세요.' });   // 옛 주소로 저장되는 것 막기 (되돌리려면 CF_LIVE 삭제)
  let req = {};
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return out_({ ok: false, error: '잘못된 요청 형식' }); }
  const props = PropertiesService.getScriptProperties();
  if (req.action === 'absForm') { try { return out_((await absForm_(req))); } catch (err) { return out_({ ok: false, error: String(err && err.message || err) }); } }   // 결석보고서 폼 (로그인 없이 링크로)
  if (req.action === 'signup') { try { (await ensureSchema_()); return out_(Object.assign({ ok: true }, signup_(req))); } catch (err) { return out_({ ok: false, error: String(err && err.message || err) }); } }
  const hasUsers = Object.keys(users_()).length > 0;
  let pw = props.getProperty('ADMIN_PASSWORD');
  if (!pw && !hasUsers) {
    // 처음 로그인할 때 입력한 비밀번호를 관리자 비밀번호로 저장
    if (req.action !== 'login' || !req.key || String(req.key).length < 4)
      return out_({ ok: false, error: '처음 사용하는 비밀번호를 4자 이상으로 입력하세요. 입력한 값이 관리자 비밀번호로 저장됩니다.' });
    pw = pwHash_(String(req.key)); props.setProperty('ADMIN_PASSWORD', pw);
  }
  // 로그인 확인: 토큰(기기에 비밀번호를 남기지 않음) → 아이디·비밀번호(+텔레그램 인증번호) → (계정이 없을 때만) 예전 관리자 비밀번호 · 기수 링크 비밀번호
  let role = null, fresh = false;
  if (req.token) {
    role = tokenRole_(String(req.token));
    if (!role) return out_({ ok: false, error: '로그인 시간이 지났어요. 다시 로그인해 주세요.', auth: false });
    if (role.type === 'cohort' && req.cohort && String(req.cohort) !== role.cohort) {
      if ((role.cohorts || []).indexOf(String(req.cohort)) >= 0) role.cohort = String(req.cohort);
      else return out_({ ok: false, error: '담당하지 않는 기수예요. 다시 로그인해 주세요.', auth: false });
    }
  } else if (req.action === 'login' && req.ch) {
    const r = otpLogin_(req); if (!r.role) return out_(r); role = r.role; fresh = true;
  } else if (req.action === 'login' && req.uid) {
    const r = (await accountLogin_(req)); if (!r.role) return out_(r); role = r.role; fresh = true;
  } else {
    if (locked_()) return out_({ ok: false, error: '비밀번호를 여러 번 틀려서 10분 동안 잠갔어요. 잠시 후 다시 해 주세요.', auth: false });
    if (!hasUsers && pwOk_(pw, req.key)) {
      role = { type: 'admin' };
      if (String(pw).indexOf('h$') !== 0) props.setProperty('ADMIN_PASSWORD', pwHash_(String(req.key)));   // 예전 평문 저장 → 암호화(해시)로 바꿈
    } else if (req.cohort && secSettings_().linkLogin) {
      const keys = cohortKeys_();
      if (keys[req.cohort] && String(req.key) === String(keys[req.cohort])) role = { type: 'cohort', cohort: String(req.cohort), cohorts: [String(req.cohort)], link: true };
    }
    if (!role) { failed_(); audit_({ name: req.cohort ? '기수 링크(' + req.cohort + ')' : '' }, '로그인', hasUsers && !req.cohort ? '아이디 없이 시도' : '비밀번호 틀림', '실패'); return out_({ ok: false, error: hasUsers && !req.cohort ? '아이디와 비밀번호를 입력해 주세요.' : '비밀번호가 맞지 않습니다.', auth: false }); }
    clearFails_(); fresh = true;
  }
  req._editor = role.uid ? (role.name || role.uid) + (role.type === 'admin' ? '' : '(' + (ROLE_NAMES_[role.type] || '') + ')') : role.type === 'admin' ? '관리자' : '담당자(' + role.cohort + ')';
  try {
    (await ensureSchema_());
    const fn = actionFor_(role, req.action);
    if (!fn) return out_({ ok: false, error: role.type === 'cohort' ? '담당자 계정으로는 할 수 없는 작업입니다.' : role.type === 'viewer' ? '보기 전용 계정이라 바꿀 수 없어요.' : role.type === 'staff' ? '관리자만 할 수 있는 작업이에요.' : '알 수 없는 작업: ' + req.action });
    mark_('auth');
    try {
      const r = (await fn(req, role.cohort)); mark_('done');
      if (req.action === 'login' && fresh) {
        r.token = issueToken_(role);
        if (role.uid) { const U = users_(); if (U[role.uid]) { U[role.uid].last = fmt_(new Date(), 'yyyy-MM-dd HH:mm'); saveUsers_(U); } }
        audit_(role.uid ? role : { name: role.type === 'admin' ? '관리자(공용 비밀번호)' : '기수 링크(' + role.cohort + ')', type: role.type }, '로그인', role.uid ? (req.ch ? '아이디 + 텔레그램 인증' : '아이디') : '공용 비밀번호', '성공');
        r.needSetup = !role.uid && role.type === 'admin' && !Object.keys(users_()).length;
      }
      if (req.action === 'logout' && req.token) { dropToken_(String(req.token)); audit_(role, '로그아웃', '', '성공'); }
      if (!READ_ONLY_[req.action] && !SELF_ACTIONS[req.action] && !ADMIN_X[req.action]) audit_(role.uid ? role : { name: req._editor, type: role.type }, '데이터 변경', req.action + (req.table ? ' · ' + req.table : '') + (req.cohort ? ' · ' + req.cohort : '') + (req.rows ? ' · ' + req.rows.length + '건' : ''), '성공');
      const pr = { type: role.type, uid: role.uid || '', name: role.name || '', cohort: role.cohort || '', cohorts: role.cohorts || [] };
      return out_(Object.assign({ ok: true, role: pr, _t: TM_.join(' ') }, r));
    }
    finally { if (!READ_ONLY_[req.action]) bumpCache_(); }   // 무언가 바꿨으면 미리 만들어 둔 응답은 버림
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

// ───────── 보안: 비밀번호 해시 · 로그인 토큰 · 틀린 횟수 잠금 ─────────
function sha_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
function pwHash_(pw) { const salt = Utilities.getUuid().replace(/-/g, '').slice(0, 16); return 'h$' + salt + '$' + sha_(salt + '|' + pw); }
function pwOk_(stored, pw) {
  if (!stored || pw === undefined || pw === null || pw === '') return false;
  stored = String(stored); pw = String(pw);
  if (stored.indexOf('h$') === 0) { const p = stored.split('$'); return sha_(p[1] + '|' + pw) === p[2]; }
  return stored === pw;
}
/** 비밀번호가 바뀌면 그 전에 받은 로그인은 모두 끊김 */
function roleSig_(role) {
  const s = role.type === 'admin' ? PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD') : cohortKeys_()[role.cohort];
  return s ? sha_('sig|' + s).slice(0, 16) : 'x';
}
const TOKEN_KEEP_ = 30 * 864e5, TOKEN_SESSION_ = 12 * 3600e3;
function tokKey_(t) { return 'TOK_' + sha_('tok|' + t).slice(0, 40); }
function issueToken_(role, remember) {
  const P = PropertiesService.getScriptProperties(), now = Date.now();
  try { const all = P.getProperties(); Object.keys(all).forEach(k => { if (k.indexOf('TOK_') === 0) { try { if (JSON.parse(all[k]).e < now) P.deleteProperty(k); } catch (e) { P.deleteProperty(k); } } }); } catch (e) { }
  const t = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  const u = role.uid ? users_()[role.uid] : null;
  P.setProperty(tokKey_(t), JSON.stringify({ r: role.type, u: role.uid || '', c: role.cohort || '', s: u ? userSig_(u) : roleSig_(role), e: now + TOKEN_SESSION_ }));   // 로그인 유지 없음: 최대 12시간 (브라우저를 닫으면 사이트에서 먼저 끊김)
  return t;
}
function tokenRole_(t) {
  if (!/^[0-9a-f]{40,80}$/i.test(t)) return null;
  const P = PropertiesService.getScriptProperties(), k = tokKey_(t), raw = P.getProperty(k); if (!raw) return null;
  let o; try { o = JSON.parse(raw); } catch (e) { return null; }
  if (!(o.e > Date.now()) || o.e > Date.now() + TOKEN_SESSION_ + 6e4) { P.deleteProperty(k); return null; }   // 예전 30일 로그인도 끊김
  if (o.u) {   // 개인 계정: 비밀번호·역할·담당 기수가 바뀌거나 정지되면 바로 끊김
    const u = users_()[o.u]; if (!u || u.on === false || o.s !== userSig_(u)) { P.deleteProperty(k); return null; }
    return roleOfUser_(u);
  }
  const hasUsers = Object.keys(users_()).length > 0;
  const role = o.r === 'admin' ? { type: 'admin' } : { type: 'cohort', cohort: String(o.c), cohorts: [String(o.c)], link: true };
  if (o.s !== roleSig_(role) || (role.type === 'admin' && hasUsers) || (role.type === 'cohort' && !secSettings_().linkLogin)) { P.deleteProperty(k); return null; }   // 계정을 만들면 공용 비밀번호 로그인은 끊김
  return role;
}
function dropToken_(t) { try { if (/^[0-9a-f]{40,80}$/i.test(t)) PropertiesService.getScriptProperties().deleteProperty(tokKey_(t)); } catch (e) { } }
/** 비밀번호를 10번 틀리면 10분 잠금 */
function locked_() { try { return Number(CacheService.getScriptCache().get('AUTH_FAILS') || 0) >= 10; } catch (e) { return false; } }
function failed_() { try { const c = CacheService.getScriptCache(); c.put('AUTH_FAILS', String(Number(c.get('AUTH_FAILS') || 0) + 1), 600); } catch (e) { } }
function clearFails_() { try { if (CacheService.getScriptCache().get('AUTH_FAILS')) CacheService.getScriptCache().put('AUTH_FAILS', '0', 1); } catch (e) { } }

// ───────── 기수 담당자 링크 ─────────
function cohortKeys_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('COHORT_KEYS') || '{}'); } catch (e) { return {}; }
}
const STUDENT_CO_EXTRA = ['소속부서', '생년월일', '실제생년월일', '양음력', '인도자', '인도자부서', '섬김이', '섬김이부서', '교사', '교사부서', '비고'];   // 담당자 화면에서도 보고 고치는 자세한 정보 (연락처·주소는 제외)
const STUDENT_PUBLIC = ['수강생ID', '기수명', '이름', '성별', '담당전도사', '분반', '입고일', '센터등록일', '중등진급일', '고등진급일', '입교일', '탈락일', '유급일', '유급기수', '이전기수', '출석률'];
/** 재정 거래 여러 건 지우기 (담당자는 자기 기수만) */
function finRemove_(ids, c) {
  const want = {}; (ids || []).forEach(id => want[String(id)] = 1);
  const hits = findRows_('fin', o => want[String(o['거래ID'])] && (!c || String(o['기수명']) === c));
  deleteRows_('fin', hits); return { removed: hits.length };
}
const COHORT_ACTIONS = {
  finRemove: async (req, c) => (await withLock_(() => finRemove_(req.ids, c))),
  login: () => ({}),
  logout: () => ({}),
  all: (req, c) => cached_('call|' + c, req.fresh, () => { prefetch_();
    const same = r => String(r['기수명']) === c;
    const data = {
      staff: [],
      cohort: readTable_('cohort').filter(same),
      student: readTable_('student').filter(r => same(r) && !r['보관일']).map(r => { const o = {}; STUDENT_PUBLIC.concat(STUDENT_CO_EXTRA).forEach(k => o[k] = r[k]); return o; }),
      survey: (() => { const ids = {}; readTable_('student').forEach(r => { if (same(r)) ids[String(r['수강생ID'])] = 1; }); return readTable_('survey').filter(r => ids[String(r['수강생ID'])]); })(),
      session: readTable_('session').filter(same),
      attend: readTable_('attend').filter(same),
      summary: readTable_('summary').filter(same),
      fin: readTable_('fin').filter(same),
      cohortStats: [], instructorStats: [], evangelistStats: [],
      lists: readLists_(), settings: publicSettings_(),
      birthdays: cohortBirthdays_(c)
    };
    return { data: data, at: fmt_(new Date(), 'yyyy-MM-dd HH:mm:ss') };
  }),
  saveAttendance: async (req, c) => {
    if (String(req.cohort) !== c) throw new Error('다른 기수의 출석은 저장할 수 없습니다.');
    return (await withLock_(() => saveAttendance_(req)));
  },
  upsert: async (req, c) => {
    if (req.table === 'student') {   // 담당자: 자기 기수에 수강생 추가 · 기본 정보 · 센터 등록일 (이름은 추가할 때만)
      const ADD = ['이름', '성별', '연락처', '담당전도사', '분반', '입고일'].concat(STUDENT_CO_EXTRA), EDIT = ['성별', '담당전도사', '분반', '센터등록일', '보관일'].concat(STUDENT_CO_EXTRA);   // 보관일 = 삭제(휴지통) — 신학부에서 되살릴 수 있음   // 연락처는 담당자 화면에 보이지 않으므로 추가할 때만
      return (await withLock_(() => {
      const mine = {}; readTable_('student').forEach(r => { if (String(r['기수명']) === c) mine[String(r['수강생ID'])] = 1; });
      const rows = (req.rows || [req.row]).map(r => {
        if (!r) throw new Error('수강생 정보가 비었습니다.');
        const id = String(r['수강생ID'] || ''), o = id ? { '수강생ID': id } : { '기수명': c };
        if (!id && !String(r['이름'] || '').trim()) throw new Error('이름을 입력하세요.');
        if (id && !mine[id]) throw new Error('다른 기수의 수강생은 수정할 수 없습니다.');
        if (id && Object.keys(r).some(k => r[k] !== undefined && k !== '수강생ID' && k !== '기수명' && EDIT.indexOf(k) < 0)) throw new Error('이름·입고일·연락처 수정과 탈락 처리는 신학부에서만 할 수 있습니다.');
        (id ? EDIT : ADD).forEach(k => { if (r[k] !== undefined) o[k] = k === '이름' ? String(r[k]).trim() : r[k]; });
        return o;
      });
      return { rows: upsertMany_('student', assignPersonIds_(rows)).map(r => { const o = {}; STUDENT_PUBLIC.concat(STUDENT_CO_EXTRA, ['보관일']).forEach(k => o[k] = r[k]); return o; }) };
      }));
    }
    if (req.table === 'survey') {   // 담당자: 자기 기수 수강생의 상세정보(앙케이트)
      return (await withLock_(() => {
        const mine = {}; readTable_('student').forEach(r => { if (String(r['기수명']) === c) mine[String(r['수강생ID'])] = r; });
        const ok = TABLES.survey.inputs, rows = (req.rows || [req.row]).map(r => {
          const id = String((r || {})['수강생ID'] || ''); if (!mine[id]) throw new Error('다른 기수의 수강생은 수정할 수 없습니다.');
          const o = {}; Object.keys(r).forEach(k => { if (ok.indexOf(k) >= 0) o[k] = r[k]; }); o['수강생ID'] = id; o['기수명'] = c; o['이름'] = mine[id]['이름']; return o;
        });
        return { rows: upsertMany_('survey', rows) };
      }));
    }
    if (req.table === 'fin') {   // 담당자: 자기 기수 통장 거래만
      return (await withLock_(() => {
        const own = {}; readTable_('fin').forEach(r => own[String(r['거래ID'])] = String(r['기수명']));
        const rows = (req.rows || [req.row]).map(r => {
          const id = String(r['거래ID'] || ''); if (!id) throw new Error('거래 번호가 비었습니다.');
          if (own[id] && own[id] !== c) throw new Error('다른 기수의 거래는 수정할 수 없습니다.');
          return Object.assign({}, r, { '기수명': c, '수정일시': fmt_(new Date(), 'yyyy-MM-dd HH:mm'), '입력': r['입력'] || '담당자' });
        });
        return { rows: upsertMany_('fin', rows) };
      }));
    }
    if (req.table === 'cohort') {   // 담당자: 자기 기수 통장 정보만
      const r = (req.rows || [req.row])[0] || {}, o = { '기수명': c };
      ['통장은행', '통장계좌', '통장예금주'].forEach(k => { if (r[k] !== undefined) o[k] = r[k]; });
      if (String(r['기수명']) !== c || Object.keys(r).some(k => k !== '기수명' && ['통장은행', '통장계좌', '통장예금주'].indexOf(k) < 0)) throw new Error('담당자 링크에서는 통장 정보만 바꿀 수 있습니다.');
      return (await withLock_(() => ({ rows: upsertMany_('cohort', [o]) })));
    }
    if (req.table !== 'session') throw new Error('담당자 링크에서는 진도·수강생·센터 등록만 수정할 수 있습니다.');
    const rows = req.rows || [req.row];
    if (rows.some(r => String(r['기수명']) !== c)) throw new Error('다른 기수의 진도는 수정할 수 없습니다.');
    return (await withLock_(() => { const out = upsertMany_('session', rows); return { rows: out, renumbered: renumberSessions_(c) }; }));
  }
};

const ACTIONS = {
  healthCheck: async () => (await healthCheck_()),
  /** 유급: 다른 기수로 옮김 — 원래 기록은 그대로 두고(유급일·유급기수) 새 기수에 같은 사람을 새로 넣음(이전기수 · 센터 등록 유지) */
  transfer: async req => (await withLock_(async () => {
    const s = readTable_('student').find(x => String(x['수강생ID']) === String(req.id)); if (!s) throw new Error('수강생을 찾지 못했어요.');
    if (s['유급일']) throw new Error('이미 ' + s['유급기수'] + '(으)로 유급 처리된 수강생이에요.');
    const to = String(req.to || ''), co = readTable_('cohort').find(c => String(c['기수명']) === to); if (!co) throw new Error('옮길 기수를 골라 주세요.');
    if (to === String(s['기수명'])) throw new Error('같은 기수로는 옮길 수 없어요.');
    const d = /^\d{4}-\d{2}-\d{2}/.test(String(req.date || '')) ? String(req.date).slice(0, 10) : fmt_(new Date(), 'yyyy-MM-dd');
    const n = { '기수명': to, '입고일': d, '담당전도사': req.ev !== undefined ? String(req.ev || '') : (s['담당전도사'] || ''), '이전기수': s['기수명'], '비고': s['기수명'] + '에서 유급 (' + d + ')' };
    ['이름', '성별', '생년월일', '연락처', '소속부서', '인도자', '인도자부서', '섬김이', '섬김이부서', '교사', '교사부서', '주소', '실제생년월일', '양음력', '사람ID', '센터등록일'].forEach(k => { if (s[k] !== '' && s[k] !== undefined && s[k] !== null) n[k] = s[k]; });
    const nw = upsertMany_('student', assignPersonIds_([n]))[0];
    const old = upsertMany_('student', [{ '수강생ID': s['수강생ID'], '기수명': s['기수명'], '유급일': d, '유급기수': to }])[0];
    try { (await attReportsRefresh_(String(s['기수명']))); } catch (e) { }
    return { rows: [old, nw] };
  })),
  /** 결석보고서 면제: 결석은 맞지만 보고서를 쓰지 않아도 되는 경우 (사유만 남김) · on:false 면 다시 「미작성」 */
  absExempt: async req => (await withLock_(async () => {
    const id = String(req.id || ''), cur = readTable_('absrep').find(r => String(r['보고ID']) === id); if (!cur) throw new Error('결석보고서를 찾지 못했어요.');
    const on = req.on !== false, why = String(req.reason || '').trim(); if (on && !why) throw new Error('면제 사유를 골라 주세요.');
    const row = on ? { '보고ID': id, '상태': '면제', '결석사유': why, '작성자': String(req._editor || '사이트'), '작성일시': fmt_(new Date(), 'yyyy-MM-dd HH:mm') } : { '보고ID': id, '상태': '미작성', '결석사유': '', '작성자': '', '작성일시': '' };
    const out = upsertMany_('absrep', [row]);
    if (on) { try { const P = PropertiesService.getScriptProperties(), m = JSON.parse(P.getProperty('ABSMSG_' + id) || 'null'); if (m) { (await tgEdit_(m.chat, m.mid, '🆗 <b>' + cur['이름'] + '</b> 결석보고서 면제 · ' + md_(String(cur['날짜']).slice(0, 10)) + '\n사유 ' + why, [])); P.deleteProperty('ABSMSG_' + id); } } catch (e) { } }
    try { (await attReport_(String(cur['기수명']), String(cur['날짜']).slice(0, 10), '', '', true)); } catch (e) { }
    bumpCache_(); return { rows: out };
  })),
  /** 유급 취소: 새 기수에 넣은 기록은 휴지통으로, 원래 기록의 유급 표시는 지움 */
  transferUndo: async req => (await withLock_(async () => {
    const all = readTable_('student'), s = all.find(x => String(x['수강생ID']) === String(req.id)); if (!s || !s['유급일']) throw new Error('유급 기록이 없어요.');
    const nw = all.find(x => String(x['기수명']) === String(s['유급기수']) && String(x['이전기수']) === String(s['기수명']) && x['이름'] === s['이름'] && !x['보관일']);
    const rows = [{ '수강생ID': s['수강생ID'], '기수명': s['기수명'], '유급일': '', '유급기수': '' }];
    if (nw) rows.push({ '수강생ID': nw['수강생ID'], '기수명': nw['기수명'], '보관일': fmt_(new Date(), 'yyyy-MM-dd') });
    const out = upsertMany_('student', rows); try { (await attReportsRefresh_(String(s['기수명']))); } catch (e) { }
    return { rows: out };
  })),
  login: () => ({}),
  logout: () => ({}),
  finRemove: async req => (await withLock_(() => finRemove_(req.ids, ''))),
  all: req => cached_('all', req.fresh, () => {
    prefetch_(); const data = {};
    Object.keys(TABLES).forEach(t => data[t] = readTable_(t));
    Object.keys(STAT_SHEETS).forEach(k => data[k] = readSheet_(STAT_SHEETS[k][0], STAT_SHEETS[k][1]));
    data.lists = readLists_();
    data.settings = publicSettings_();
    data.statScope = statScope_();
    return { data: data, at: fmt_(new Date(), 'yyyy-MM-dd HH:mm:ss') };
  }),
  stats: () => {
    prefetch_(); const data = {};
    Object.keys(STAT_SHEETS).forEach(k => data[k] = readSheet_(STAT_SHEETS[k][0], STAT_SHEETS[k][1]));
    data.statScope = statScope_();
    return { data: data, at: fmt_(new Date(), 'yyyy-MM-dd HH:mm:ss') };
  },
  read: req => ({ rows: readTable_(req.table) }),
  upsert: async req => (await withLock_(async () => {
    let rows = req.rows || [req.row];
    if (req.table === 'student') rows = assignPersonIds_(rows);
    if (req.create) {   // 새로 만들기: 같은 번호가 이미 있으면 덮어쓰지 않음
      const def = TABLES[req.table], have = {};
      readTable_(req.table).forEach(r => have[keyOf_(def, r)] = 1);
      rows.forEach(r => { if (have[keyOf_(def, r)]) throw new Error('이미 있는 ' + def.key.join('·') + '입니다: ' + def.key.map(k => r[k]).join(' ')); });
    }
    const out = upsertMany_(req.table, rows);
    if (req.table === 'student' && rows.some(r => r['탈락일'] !== undefined)) {   // 탈락 처리·취소 → 최근 일일 보고서를 바로 고쳐 씀
      const cs = {}; out.forEach(r => cs[String(r['기수명'])] = 1); try { (await __forEach(Object.keys(cs), attReportsRefresh_)); } catch (e) { }
    }
    if (req.table === 'session') {   // 강의 회차는 늘 날짜 순서대로
      const cs = {}; rows.forEach(r => cs[String(r['기수명'])] = 1);
      return { rows: out, renumbered: Object.keys(cs).reduce((a, c) => a + renumberSessions_(c), 0) };
    }
    if (req.table === 'cohort') {   // 행정 개강일이 바뀌면 사전 수업·회차를 다시 나눔
      const n = rows.filter(r => r['개강일'] !== undefined).reduce((a, r) => { const k = renumberSessions_(String(r['기수명'])); if (k) recomputeRates_(String(r['기수명'])); return a + k; }, 0);
      return { rows: out, renumbered: n };
    }
    return { rows: out };
  })),
  renumberSessions: async req => (await withLock_(() => ({ renumbered: renumberSessions_(String(req.cohort)) }))),
  renameStaffId: async req => (await withLock_(() => renameStaffId_(String(req.from || '').trim(), String(req.to || '').trim()))),
  remove: async req => (await withLock_(() => {
    const r = removeRow_(req.table, req.keyValues);
    if (req.table === 'session') r.renumbered = renumberSessions_(String(req.keyValues['기수명']));
    return r;
  })),
  saveAttendance: async req => (await withLock_(() => saveAttendance_(req))),
  cohortKeys: () => ({ keys: cohortKeys_() }),
  setCohortKey: req => {
    const keys = cohortKeys_(), c = String(req.cohort2 || ''), k = String(req.cohortKey || '').trim();
    if (!c) throw new Error('기수명이 없습니다.');
    if (k && k.length < 4) throw new Error('담당자 비밀번호는 4자 이상으로 정해 주세요.');
    const admin = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
    if (k && pwOk_(admin, k)) throw new Error('관리자 비밀번호와 다르게 정해 주세요.');
    if (k) keys[c] = k; else delete keys[c];
    PropertiesService.getScriptProperties().setProperty('COHORT_KEYS', JSON.stringify(keys));
    return { keys: keys };
  },
  importAttendance: async req => (await withLock_(() => saveSessions_(String(req.cohort), req.sessions || [], req._editor))),
  renameCohort: async req => (await withLock_(() => renameCohort_(String(req.from || '').trim(), String(req.to || '').trim()))),
  getSettings: () => ({ settings: settings_() }),
  saveSettings: req => {
    const cur = settings_(), nx = req.settings || {};
    ['reg', 'risk', 'tg', 'backup', 'org', 'end', 'kpi', 'sec'].forEach(k => { if (nx[k]) cur[k] = Object.assign({}, cur[k], nx[k]); });
    PropertiesService.getScriptProperties().setProperty('SETTINGS', JSON.stringify(cur));
    return { settings: cur };
  },
  setStatScope: req => {
    const v = String(req.scope || '');
    ['강사분석', '전도사분석'].forEach(n => { const sh = sheetByName_(n); if (sh) sh.getRange('B1').setValue(v); });
    SpreadsheetApp.flush(); forget_();
    return ACTIONS.stats();
  },
  tgTest: async req => { const st = settings_(); (await tgSend_(st.tg.token, req.chat || st.tg.adminChat, '✅ 신학부 운영센터 알림 테스트입니다.')); return {}; },
  tgChats: async () => {
    const st = settings_(); if (!st.tg.token) throw new Error('봇 토큰을 먼저 저장하세요.');
    const r = JSON.parse((await UrlFetchApp.fetch('https://api.telegram.org/bot' + st.tg.token + '/getUpdates', { muteHttpExceptions: true })).getContentText());
    if (!r.ok) throw new Error('텔레그램 응답 오류: ' + (r.description || ''));
    const seen = {}, chats = [];
    (r.result || []).forEach(u => { const m = u.message || u.channel_post || u.my_chat_member; const c = m && m.chat; if (c && !seen[c.id]) { seen[c.id] = 1; chats.push({ id: String(c.id), name: c.title || [c.first_name, c.last_name].filter(Boolean).join(' ') || c.username || '' }); } });
    let kept = {}; try { kept = JSON.parse(PropertiesService.getScriptProperties().getProperty('TG_SEEN') || '{}'); } catch (e) { }
    Object.keys(kept).forEach(id => { if (!seen[id]) { seen[id] = 1; chats.push({ id: String(id), name: kept[id] || '' }); } });   // 봇이 이미 받아 처리한 채팅도
    return { chats: chats };
  },
  jobStatus: () => {
    let triggers = [];
    try { triggers = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'dailyJob').map(t => t.getUniqueId()); } catch (e) { return { installed: null, error: '권한 승인이 필요합니다', last: PropertiesService.getScriptProperties().getProperty('LAST_DAILY') || '' }; }
    return { installed: triggers.length > 0, bot: ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'tgPoll'), last: PropertiesService.getScriptProperties().getProperty('LAST_DAILY') || '' };
  },
  installJobs: async () => { (await setup()); return ACTIONS.jobStatus(); },
  dataDue: () => { const today = fmt_(new Date(), 'yyyy-MM-dd'); return { today: today, items: dataDue_(today), plan: DUE_PLAN_ }; },
  sendDue: async () => { const st = settings_(); if (!st.tg.token || !st.tg.adminChat) throw new Error('설정에서 텔레그램 봇 토큰과 관리자 채팅 ID를 먼저 넣어 주세요.'); return { sent: (await dueNotify_(st, true)) }; },
  report44: req => ({ report: report44_(Number(req.Y), Number(req.M)) }),
  sfinPhoto: req => {   // 증빙 사진 보기 (재정 표에 있는 파일만)
    const id = String(req.id || ''); if (!id || !readTable_('sfin').some(r => String(r['증빙']) === id)) throw new Error('증빙 사진을 찾지 못했어요.');
    const b = DriveApp.getFileById(id).getBlob(); return { type: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) };
  },
  attInfo: async () => { const cfg = attCfg_(); let bot = {}; try { bot = ((await tgApi_('getMe', {})) || {}).result || {}; } catch (e) { } return { att: cfg, bot: bot.username || '' }; },
  attSetup: async req => {   // 출석방 주제방 만들기 (봇이 관리자 · 주제 관리 권한 필요)
    const cfg = attCfg_(), chat = String(req.chat || cfg.chat || ''); if (!chat) throw new Error('출석방(단체방)을 먼저 골라 주세요.');
    const c = String(req.cohort || ''); if (!c) throw new Error('기수를 골라 주세요.');
    const r = (await tgApi_('createForumTopic', { chat_id: chat, name: c + ' 출석' }));
    if (!r || !r.ok) throw new Error('주제방을 만들지 못했어요' + (r && r.description ? ' (' + r.description + ')' : '') + '. 봇을 그 방의 관리자로 지정하고 「주제 관리」 권한을 켜 주세요. 또는 주제방을 직접 만들고 그 안에서 「/기수 ' + c + '」라고 보내 주세요.');
    cfg.chat = chat; cfg.topics = Object.assign({}, cfg.topics, { [c]: r.result.message_thread_id }); attCfgSave_(cfg);
    (await tgSayT_(chat, r.result.message_thread_id, attIntro_(c, cfg)));
    return { att: cfg };
  },
  attConfig: req => { const cfg = attCfg_(); if (req.chat !== undefined) cfg.chat = String(req.chat || ''); if (req.hour !== undefined) cfg.hour = Math.min(24, Math.max(0, Number(req.hour) || 0)); if (req.pre !== undefined) cfg.pre = Math.min(24, Math.max(0, Number(req.pre) || 0)); if (req.remind !== undefined) cfg.remind = Math.min(24, Math.max(0, Number(req.remind) || 0)); if (req.sum !== undefined) cfg.sum = Math.min(24, Math.max(0, Number(req.sum) || 0)); if (req.risk !== undefined) cfg.risk = Math.min(10, Math.max(1, Number(req.risk) || 2)); if (req.win !== undefined) cfg.win = Math.min(12, Math.max(2, Number(req.win) || 4)); if (cfg.risk > cfg.win) cfg.risk = cfg.win; if (req.week !== undefined) cfg.week = Math.min(24, Math.max(0, Number(req.week) || 0)); if (req.unlink) { cfg.topics = Object.assign({}, cfg.topics); delete cfg.topics[req.unlink]; } return { att: attCfgSave_(cfg) }; },
  attPost: async req => { const r = (await attPost_(String(req.cohort), String(req.date || fmt_(new Date(), 'yyyy-MM-dd')).slice(0, 10), req.kind === 'pre' ? 'pre' : 'att')); if (!r || !r.ok) throw new Error('보내지 못했어요' + (r && r.description ? ': ' + r.description : '')); return {}; },
  sfinChat: async req => {   // 재정 보고방 연결
    const st = settings_(); st.tg = Object.assign({}, st.tg, { finChat: String(req.chat || '') });
    PropertiesService.getScriptProperties().setProperty('SETTINGS', JSON.stringify(st));
    let bot = {}; try { bot = ((await tgApi_('getMe', {})) || {}).result || {}; } catch (e) { }
    return { finChat: st.tg.finChat, readAll: !!bot.can_read_all_group_messages, bot: bot.username || '' };
  },
  runDaily: async req => ({ report: (await dailyJob({ notify: !!req.notify, backup: !!req.backup })) })
};

/** 다시 써도 시트가 숫자·날짜로 바꾸지 않도록 (글자 그대로 유지) */
function keep_(v) { return (typeof v === 'string' && v !== '' && v.charAt(0) !== "'" && !isNaN(Number(v)) || typeof v === 'string' && /^[0-9+\-\/.\s]+$/.test(v) && v !== '') ? "'" + v : v; }
// ───────── 사명자 고유번호 바꾸기: 본인 번호 + 그 사람을 상위자로 둔 사람들 ─────────
function renameStaffId_(from, to) {
  if (!from || !to) throw new Error('고유번호를 입력하세요.');
  if (from === to) return { changed: 0 };
  const ids = readTable_('staff').map(r => String(r['고유번호']).replace(/^'/, ''));
  if (ids.indexOf(from) < 0) throw new Error('「' + from + '」 사명자를 찾을 수 없습니다.');
  if (ids.indexOf(to) >= 0) throw new Error('「' + to + '」 고유번호가 이미 있습니다.');
  const sh = sheetOf_('staff'), last = sh.getLastRow();
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const guard = v => /^[0-9+\-\/.\s]+$/.test(v) ? "'" + v : v;
  let n = 0;
  ['고유번호', '상위자(고유번호)'].forEach(h => {
    const c = head.indexOf(h) + 1; if (!c || last < 2) return;
    const rg = sh.getRange(2, c, last - 1, 1);
    rg.setValues(rg.getValues().map(r => { if (String(r[0]).replace(/^'/, '') === from) { n++; return [guard(to)]; } return [keep_(r[0])]; }));
  });
  SpreadsheetApp.flush();
  return { changed: n };
}

// ───────── 기수 생일 (담당자 링크용: 이름·월일·양음력만) ─────────
function birthMD_(p) {
  const b = String(p['실제생년월일'] || p['생년월일'] || '');
  const m = b.match(/^(\d{4})-(\d{2})-(\d{2})/); if (!m) return null;
  return { md: m[2] + '-' + m[3], lunar: String(p['양음력'] || '') === '음력' };
}
function cohortBirthdays_(c) {
  const co = readTable_('cohort').find(r => String(r['기수명']) === c) || {};
  const studs = readTable_('student').filter(r => String(r['기수명']) === c && !r['보관일'] && !r['탈락일']);
  const names = {};
  [co['강사'], co['전도사1'], co['전도사2']].concat(studs.map(r => r['담당전도사'])).forEach(v => String(v || '').split(/[,\/·]/).forEach(x => { x = x.trim(); if (x) names[x] = 1; }));
  const out = [];
  studs.forEach(r => { const b = birthMD_(r); if (b) out.push({ name: r['이름'], kind: '수강생', md: b.md, lunar: b.lunar }); });
  readTable_('staff').filter(r => names[String(r['이름'])] && r['상태'] !== '종료').forEach(r => { const b = birthMD_(r); if (b) out.push({ name: r['이름'], kind: '사명자', md: b.md, lunar: b.lunar }); });
  return out;
}

// ───────── 강의 회차 자동 정렬: 날짜 순서대로 1, 2, 3… (행사는 1001~ 그대로) ─────────
// 행정 개강일 전 수업은 「사전 수업」 2001, 2002… (회차·출석률·등록 판정에서 빠짐)
// 회차가 바뀌면 그 회차의 출석 기록(출석부·회차별 집계)도 함께 옮겨 붙음
const PRE_ = 2000;
let RENUM_ = {};
function renumberSessions_(c) {
  const isLec = r => String(r['구분'] || '') !== '행사' && ((Number(r['회차']) > 0 && Number(r['회차']) <= 1000) || Number(r['회차']) > PRE_);
  const co = readTable_('cohort').find(x => String(x['기수명']) === c) || {}, start = String(co['개강일'] || '');
  const lec = readTable_('session').filter(r => String(r['기수명']) === c && isLec(r));
  const sorted = lec.slice().sort((a, b) => {
    const da = String(a['날짜'] || ''), db = String(b['날짜'] || '');
    if (da && db && da !== db) return da < db ? -1 : 1;
    if (!da !== !db) return da ? -1 : 1;
    return Number(a['회차']) - Number(b['회차']);
  });
  const map = {}; let changed = 0, k = 0, p = 0;
  sorted.forEach(r => { const d = String(r['날짜'] || ''), nn = start && d && d < start ? PRE_ + (++p) : ++k; map[Number(r['회차'])] = nn; if (Number(r['회차']) !== nn) changed++; });
  RENUM_[c] = changed ? map : null;
  if (!changed) return 0;
  ['session', 'summary', 'attend'].forEach(t => {
    const sh = sheetOf_(t), last = sh.getLastRow(); if (last < 2) return;
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    const ci = head.indexOf('기수명') + 1, ni = head.indexOf('회차') + 1, ki = head.indexOf('기록ID') + 1, gi = head.indexOf('구분') + 1;
    if (!ci || !ni) return;
    const cv = sh.getRange(2, ci, last - 1, 1).getValues(), nr = sh.getRange(2, ni, last - 1, 1), nv = nr.getValues();
    const gv = gi ? sh.getRange(2, gi, last - 1, 1).getValues() : null;
    const kr = ki ? sh.getRange(2, ki, last - 1, 1) : null, kv = kr ? kr.getValues() : null;
    let n = 0;
    const out = nv.map((r, i) => {
      if (String(cv[i][0]).replace(/^'/, '') !== c || (gv && String(gv[i][0]) === '행사')) return [r[0]];
      const o = Number(r[0]); if (!(o in map) || map[o] === o) return [r[0]];
      n++; if (kv) kv[i][0] = c + '|' + map[o] + '|' + String(kv[i][0]).split('|').slice(2).join('|');
      return [map[o]];
    });
    if (!n) return;
    nr.setValues(out);
    if (kr) kr.setValues(kv.map(r => [keep_(r[0])]));
  });
  SpreadsheetApp.flush(); forget_();
  return changed;
}

// ───────── 기수 이름 바꾸기: 모든 DB 시트·담당자 비밀번호·알림방을 한 번에 ─────────
function renameCohort_(from, to) {
  if (!from || !to) throw new Error('바꿀 기수명을 입력하세요.');
  if (from === to) return { counts: {} };
  if (/[|]/.test(to)) throw new Error('기수명에는 | 기호를 쓸 수 없습니다.');
  if (to.length > 40) throw new Error('기수명은 40자 이내로 정해 주세요.');
  const names = readTable_('cohort').map(c => String(c['기수명']).replace(/^'/, ''));
  if (names.indexOf(from) < 0) throw new Error('「' + from + '」 기수를 찾을 수 없습니다.');
  if (names.indexOf(to) >= 0) throw new Error('「' + to + '」 기수가 이미 있습니다.');
  const guard = v => /^[0-9+\-\/.\s]+$/.test(v) ? "'" + v : v;
  const counts = {};
  ['cohort', 'student', 'session', 'attend', 'summary'].forEach(t => {
    const def = TABLES[t], sh = sheetOf_(t), last = sh.getLastRow();
    if (last < 2) return;
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    const ci = head.indexOf('기수명') + 1; if (!ci) return;
    const rg = sh.getRange(2, ci, last - 1, 1), v = rg.getValues();
    let n = 0;
    const out = v.map(r => { if (String(r[0]).replace(/^'/, '') === from) { n++; return [guard(to)]; } return [keep_(r[0])]; });
    if (!n) return;
    rg.setValues(out); counts[t] = n;
    if (t === 'attend') {
      const ki = head.indexOf('기록ID') + 1;
      if (ki) {
        const kr = sh.getRange(2, ki, last - 1, 1), kv = kr.getValues(), pre = from + '|';
        kr.setValues(kv.map(r => { const s = String(r[0]); return [s.indexOf(pre) === 0 ? to + '|' + s.slice(pre.length) : keep_(r[0])]; }));
      }
    }
  });
  const P = PropertiesService.getScriptProperties();
  const keys = cohortKeys_(); if (keys[from] !== undefined) { keys[to] = keys[from]; delete keys[from]; P.setProperty('COHORT_KEYS', JSON.stringify(keys)); }
  const st = settings_(); const cc = st.tg.cohortChats || {};
  if (cc[from] !== undefined) { cc[to] = cc[from]; delete cc[from]; st.tg.cohortChats = cc; P.setProperty('SETTINGS', JSON.stringify(st)); }
  SpreadsheetApp.flush();
  return { counts: counts, from: from, to: to };
}

// ───────── 설정 ─────────
const DEFAULT_SETTINGS = {
  reg: { n: 6, minReal: 5, maxMakeup: 1 },
  end: { minDays: 96 },   // 종강 요건: 행정 개강일부터 강의(행사·휴강·사전 수업 제외) 수업일수
  risk: { streak: 2, recent: 4, rate: 0.5 },
  tg: { token: '', adminChat: '', cohortChats: {}, hour: 21, unchecked: true, absent: true, register: true, makeup: true, weekly: true, due: true, allow: '' },
  backup: { on: true, keep: 14 },
  org: { groups: null },   // 조직도 그룹: [{id, name, parent, order}] (null이면 기본 그룹)
  sec: { idleMin: 30, linkLogin: true, otpRequired: false },   // 보안: 자동 로그아웃(분) · 기수 링크 로그인 허용 · 관리자·서무 2단계 인증 필수
  kpi: { endTarget: 0.6, regTarget: 0.765, years: {} }   // 성과 지표: 목표 · 연도별 외부 기준(재적 인원·지파 평균) · 명단 없는 해의 실적
};
function settings_() {
  let s = {}; try { s = JSON.parse(PropertiesService.getScriptProperties().getProperty('SETTINGS') || '{}'); } catch (e) { }
  const o = {}; Object.keys(DEFAULT_SETTINGS).forEach(k => o[k] = Object.assign({}, DEFAULT_SETTINGS[k], s[k] || {}));
  return o;
}
function statScope_() { const v = sheetVals_('강사분석'); return v && v[0] ? String(v[0][1] || '') : ''; }
function publicSettings_() { const s = settings_(), at = attCfg_(s); return { reg: s.reg, risk: s.risk, org: s.org, end: s.end, kpi: s.kpi, sec: { idleMin: (s.sec || {}).idleMin || 30 }, tg: { finChat: s.tg.finChat ? '연결됨' : '', att: { chat: at.chat ? '연결됨' : '', topics: at.topics || {}, hour: at.hour, pre: at.pre } } }; }

// ───────── 열 자동 추가 (기존 데이터·수식은 그대로) ─────────
async function ensureSchema_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SCHEMA_V') === SCHEMA_VERSION) return;
  (await withLock_(() => {
    Object.keys(TABLES).forEach(t => {
      const def = TABLES[t], sh = ss_().getSheetByName(def.sheet);
      if (!sh) {   // 새 표: 시트를 만들고 머리글만 넣음
        const nw = ss_().insertSheet(def.sheet);
        if (nw.getMaxColumns() < def.inputs.length) nw.insertColumnsAfter(nw.getMaxColumns(), def.inputs.length - nw.getMaxColumns());
        nw.getRange(1, 1, 1, def.inputs.length).setValues([def.inputs]); nw.getRange(1, 1, 1, def.inputs.length).setFontWeight('bold'); nw.setFrozenRows(1);
        return;
      }
      if (t === 'survey' && sh.getLastRow() <= 1 && sh.getLastColumn() > 0) {   // 상세정보 표가 아직 비어 있으면 머리글을 지금 정의대로 다시 씀
        const w = Math.max(sh.getLastColumn(), def.inputs.length), hv = def.inputs.concat(Array(w - def.inputs.length).fill(''));
        if (sh.getMaxColumns() < w) sh.insertColumnsAfter(sh.getMaxColumns(), w - sh.getMaxColumns());
        sh.getRange(1, 1, 1, w).setValues([hv]); return;
      }
      const head = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
      def.inputs.forEach(h => {
        if (head.indexOf(h) >= 0) return;
        // 새 열은 맨 뒤에 추가 (자동 계산 열과 QUERY 수식의 열 문자는 그대로 유지)
        const c = head.length + 1;
        if (sh.getMaxColumns() < c) sh.insertColumnsAfter(sh.getMaxColumns(), c - sh.getMaxColumns());
        sh.getRange(1, c).setValue(h).setFontWeight('bold');
        head.push(h);
      });
    });
    // 기존 수강생에게 사람ID 부여
    const st = readTable_('student').filter(r => !r['사람ID']);
    if (st.length) upsertMany_('student', assignPersonIds_(st.map(r => ({ '수강생ID': r['수강생ID'], '이름': r['이름'], '연락처': r['연락처'] }))).map(r => ({ '수강생ID': r['수강생ID'], '사람ID': r['사람ID'] })));
    props.setProperty('SCHEMA_V', SCHEMA_VERSION);
  }));
  LAYOUT_ = {};
}

// ───────── 열 위치 (머리글 기준). 입력 열이 떨어져 있으면 구간별로 읽고 씀 ─────────
let LAYOUT_ = {};
function layout_(t) {
  if (LAYOUT_[t]) return LAYOUT_[t];
  const def = TABLES[t], sh = sheetOf_(t);
  const head = (raw_(t)[0] || []).map(String);
  const cols = def.inputs.map((h, j) => { const i = head.indexOf(h); if (i < 0) throw new Error(def.sheet + ' 시트에 「' + h + '」 열이 없습니다.'); return i + 1; });
  const segs = [];
  cols.map((c, j) => [c, j]).sort((a, b) => a[0] - b[0]).forEach(([c, j]) => {
    const last = segs[segs.length - 1];
    if (last && c === last.start + last.idx.length) last.idx.push(j); else segs.push({ start: c, idx: [j] });
  });
  return (LAYOUT_[t] = { sh: sh, segs: segs, cols: cols });
}
/** 입력 열만 골라 2행~last행 (이미 읽어 둔 시트 값에서) */
function readBlock_(t, last) {
  const L = layout_(t), all = raw_(t), rows = [];
  for (let i = 1; i < last; i++) { const r = all[i] || []; rows.push(L.cols.map(c => r[c - 1] === undefined ? '' : r[c - 1])); }
  return rows;
}
/** 첫 열(키) 기준 마지막 데이터 행 번호 */
function lastKeyRow_(t) { const all = raw_(t); for (let i = all.length - 1; i >= 1; i--) if (all[i][0] !== '' && all[i][0] !== null) return i + 1; return 1; }
function writeRows_(t, startRow, rows) {
  const L = layout_(t); forgetT_(t);
  L.segs.forEach(sg => L.sh.getRange(startRow, sg.start, rows.length, sg.idx.length).setValues(rows.map(r => sg.idx.map(j => r[j]))));
}

// ───────── 재수강: 같은 사람 묶기 (이름+연락처) ─────────
/** 센터 등록 기준: 12월반(2026-12 개강)부터 「6회 출석」, 그 전 기수는 「개강 1개월」 */
const REG_SWITCH_ = '2026-12-01';
function regRule_(c) { const v = String(c['등록기준'] || ''); if (/1개월|month/.test(v)) return 'month'; if (/6회|six/.test(v)) return 'six'; const o = String(c['개강일'] || '').slice(0, 10); return o && o < REG_SWITCH_ ? 'month' : 'six'; }
function plusMonth_(d, k) { const t = new Date(d + 'T00:00:00'); t.setMonth(t.getMonth() + k); return fmt_(t, 'yyyy-MM-dd'); }
function personKey_(r) { const p = String(r['연락처'] || '').replace(/\D/g, ''); return p ? String(r['이름'] || '').trim() + '|' + p : ''; }
/** 같은 사람 찾기 열쇠: 이름+연락처, 이름+생년월일 (둘 중 하나만 맞아도 같은 사람) */
function personKeys_(r) {
  const nm = String(r['이름'] || '').trim(); if (!nm) return [];
  const p = String(r['연락처'] || '').replace(/\D/g, ''), b = String(r['실제생년월일'] || r['생년월일'] || '').slice(0, 10), out = [];
  if (p.length >= 8) out.push(nm + '|' + p); if (/^\d{4}-\d\d-\d\d$/.test(b)) out.push(nm + '|b' + b); return out;
}
function assignPersonIds_(rows) {
  const all = readTable_('student'), byKey = {}, byId = {};
  let max = 0;
  all.forEach(r => {
    const m = String(r['사람ID'] || '').match(/^P-(\d+)$/); if (m) max = Math.max(max, Number(m[1]));
    byId[String(r['수강생ID'])] = r;
  });
  // 먼저 들어온 기록의 사람ID가 우선 (재수강자는 처음 수강 때 번호를 이어받음)
  all.slice().sort((a, b) => String(a['사람ID']).localeCompare(String(b['사람ID']))).forEach(r => { if (r['사람ID']) personKeys_(r).forEach(k => { if (!byKey[k]) byKey[k] = r['사람ID']; }); });
  return rows.map(r => {
    r = Object.assign({}, r);
    const cur = byId[String(r['수강생ID'] || '')] || {};
    const touched = ['이름', '연락처', '생년월일', '실제생년월일'].some(k => r[k] !== undefined);
    if (r['사람ID'] || (cur['사람ID'] && !touched)) return r;
    const pick = k => r[k] !== undefined ? r[k] : cur[k];
    const ks = personKeys_({ '이름': pick('이름'), '연락처': pick('연락처'), '생년월일': pick('생년월일'), '실제생년월일': pick('실제생년월일') });
    const hit = ks.map(k => byKey[k]).filter(Boolean).sort()[0];
    if (hit) { if (hit !== cur['사람ID']) r['사람ID'] = hit; }
    else if (!cur['사람ID']) { max++; r['사람ID'] = 'P-' + String(max).padStart(5, '0'); }
    (r['사람ID'] || cur['사람ID']) && ks.forEach(k => { if (!byKey[k]) byKey[k] = r['사람ID'] || cur['사람ID']; });
    return r;
  });
}

// ───────── 읽기 ─────────
// 한 번의 요청 안에서는 스프레드시트·시간대·시트·표를 다시 부르지 않음 (Apps Script는 호출 한 번마다 느림)
let T0_ = Date.now(), TM_ = [];
function mark_(k) { TM_.push(k + ':' + (Date.now() - T0_)); }
let SS_ = null, TZ_ = null, SH_ = {}, READ_ = {}, VALS_ = {}, RAW_ = {};
function ss_() { return SS_ || (SS_ = SpreadsheetApp.getActive()); }
function tz_() { return TZ_ || (TZ_ = ss_().getSpreadsheetTimeZone() || 'Asia/Seoul'); }
function sheetByName_(n) { if (!(n in SH_)) SH_[n] = ss_().getSheetByName(n); return SH_[n]; }
function sheetVals_(n) { if (VALS_[n]) return VALS_[n]; const sh = sheetByName_(n); return (VALS_[n] = sh ? sh.getDataRange().getValues() : null); }
function forget_() { READ_ = {}; VALS_ = {}; RAW_ = {}; }
/** 한 표만 쓴 뒤: 그 표와 계산 시트만 다시 읽게 함 (다른 표의 입력 열은 그대로라 다시 읽지 않음) */
function forgetT_(t) { delete READ_[t]; delete RAW_[t]; VALS_ = {}; }
/** 표 시트 전체 값을 한 번만 읽음 (쓰기가 일어나면 forget_으로 비움) */
function raw_(t) {
  if (RAW_[t]) return RAW_[t];
  { const got = batchVals_([TABLES[t].sheet]); if (got && got[TABLES[t].sheet] && got[TABLES[t].sheet].length) { mark_('r.' + t); return (RAW_[t] = keyRows_(got[TABLES[t].sheet])); } }
  // 시트를 한 번에 읽고, 체크박스 등이 아래쪽 빈 행까지 채워져 있어도 첫 열(키)이 있는 행까지만 씀
  const v = keyRows_(sheetOf_(t).getDataRange().getValues()); mark_('r.' + t);
  return (RAW_[t] = v);
}
function fmt_(d, p) { return Utilities.formatDate(d, tz_(), p); }
/** 첫 열(키)이 있는 행까지만 */
function keyRows_(v) { let last = 1; for (let i = v.length - 1; i >= 1; i--) if (v[i][0] !== '' && v[i][0] !== null) { last = i + 1; break; } return v.slice(0, last); }
/** 여러 시트를 Sheets API로 한 번에 읽음 (시트마다 따로 읽는 것보다 훨씬 빠름). 안 되면 null → 예전 방식 */
const DATEISH_ = /\d{4}\s*[.\-\/년]\s*\d{1,2}|^\s*(오전|오후|AM|PM)?\s*\d{1,2}:\d{2}/;
let NOBATCH_ = false;
function batchVals_(names) { return null; }
function serialDate_(n) { const w = new Date(Math.round((n - 25569) * 864e5)); return Utilities.parseDate(Utilities.formatDate(w, 'UTC', 'yyyy-MM-dd HH:mm:ss'), tz_(), 'yyyy-MM-dd HH:mm:ss'); }
/** 화면 전체 데이터에 필요한 시트를 한 번에 읽어 둠 */
function prefetch_() {
  const tabs = Object.keys(TABLES), names = tabs.map(t => TABLES[t].sheet).concat(Object.keys(STAT_SHEETS).map(k => STAT_SHEETS[k][0]), ['목록']);
  const got = batchVals_(names); if (!got) return;
  tabs.forEach(t => { const v = got[TABLES[t].sheet]; if (v && v.length && !RAW_[t]) RAW_[t] = keyRows_(v); });
  names.forEach(n => { if (got[n] && got[n].length && !VALS_[n]) VALS_[n] = got[n]; });
  mark_('batch');
}

function sheetOf_(t) {
  const def = TABLES[t];
  if (!def) throw new Error('알 수 없는 표: ' + t);
  const sh = sheetByName_(def.sheet);
  if (!sh) throw new Error('시트가 없습니다: ' + def.sheet);
  return sh;
}

function lastRowOf_(sh, col) {
  const n = sh.getLastRow();
  if (n < 2) return 1;
  const v = sh.getRange(1, col, n, 1).getValues();
  for (let i = n - 1; i >= 1; i--) if (v[i][0] !== '' && v[i][0] !== null) return i + 1;
  return 1;
}

function cellOut_(v, h, def) {
  if (v instanceof Date) return fmt_(v, def && (def.datetimes || []).indexOf(h) >= 0 ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
  return v;
}

function readTable_(t) {
  if (READ_[t]) return READ_[t].map(r => Object.assign({}, r));
  const def = TABLES[t], all = raw_(t);   // 한 번에 읽기
  const head = (all[0] || []).map(String), k = head.indexOf(def.key[0]);
  const rows = [];
  if (k >= 0) for (let i = 1; i < all.length; i++) {
    const r = all[i];
    if (r[k] === '' || r[k] === null) continue;
    const o = {};
    head.forEach((h, j) => { if (h) o[h] = cellOut_(r[j], h, def); });
    rows.push(o);
  }
  READ_[t] = rows.map(r => Object.assign({}, r));
  return rows;
}

function readSheet_(name, headerRow) {
  const all = sheetVals_(name);
  if (!all || all.length <= headerRow) return [];
  const vals = all.slice(headerRow - 1);
  const head = vals[0].map(String), rows = [];
  for (let i = 1; i < vals.length; i++) {
    if (vals[i][0] === '' || vals[i][0] === null) continue;
    const o = {};
    head.forEach((h, j) => { if (h) o[h] = cellOut_(vals[i][j], h, null); });
    rows.push(o);
  }
  return rows;
}

function readLists_() {
  const v = sheetVals_('목록');
  if (!v || !v.length) return {};
  const o = {};
  for (let c = 0; c < 9; c++) {
    const h = String(v[0][c] === undefined ? '' : v[0][c]); if (!h) continue;
    o[h] = v.slice(1).map(r => r[c]).filter(x => x !== '' && x !== null && x !== undefined);
  }
  // 탈락사유 판별 기준 (M~O열)
  o['탈락판별'] = [];
  if (v[0].length >= 15) v.slice(1).forEach(r => { if (r[12]) o['탈락판별'].push({ '사유': r[12], '뜻': r[13], '판별': r[14] }); });
  return o;
}

// ───────── 쓰기 ─────────
async function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(28000); mark_('lock');
  forget_();   // 잠금을 얻은 뒤에는 시트를 새로 읽음 (기다리는 동안 다른 사람이 바꿨을 수 있음)
  try { return (await fn()); } finally { forget_(); lock.releaseLock(); }
}

function cellIn_(v, h, def) {
  if (v === undefined || v === null) return '';
  if ((def.bools || []).indexOf(h) >= 0) return v === true || v === 'TRUE' || v === 'true';
  if ((def.nums || []).indexOf(h) >= 0) return v === '' ? '' : Number(v);
  if (v === '') return '';
  if ((def.datetimes || []).indexOf(h) >= 0) return String(v).replace(/^(\d{4})[.\/-] ?(\d{1,2})[.\/-] ?(\d{1,2})\.?[ T]+(\d{1,2}):(\d{2})/, (m, y, mo, d, hh, mi) => y + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2) + ' ' + ('0' + hh).slice(-2) + ':' + mi);   // '2026-05-19 7:20' → '07:20' (글자 순 정렬이 시간 순과 같게)
  if ((def.dates || []).indexOf(h) >= 0) return String(v); // 시트가 날짜로 인식
  const s = String(v);
  if (TEXT_GUARD.indexOf(h) >= 0 && /^[0-9+\-\/.\s]+$/.test(s)) return "'" + s;
  return s;
}

function keyOf_(def, obj) { return def.key.map(k => String(obj[k] === undefined ? '' : obj[k]).replace(/^'/, '')).join('\u0001'); }

/** 여러 행 저장: 키가 같으면 넘어온 필드만 고치고, 없으면 새로 추가 */
function upsertMany_(t, rows) {
  const def = TABLES[t], sh = sheetOf_(t);
  const last = lastKeyRow_(t), block = readBlock_(t, last);
  const idx = {};
  block.forEach((r, i) => {
    const o = {}; def.inputs.forEach((h, j) => o[h] = r[j] instanceof Date ? fmt_(r[j], 'yyyy-MM-dd') : r[j]);
    idx[keyOf_(def, o)] = i;
  });
  // 자동 번호
  let maxNo = 0;
  const P = def.prefix ? PropertiesService.getScriptProperties() : null, seqKey = 'SEQ_' + t;
  if (def.prefix) { maxNo = Number(P.getProperty(seqKey) || 0); block.forEach(r => { const m = String(r[0]).match(/(\d+)$/); if (String(r[0]).indexOf(def.prefix) === 0 && m) maxNo = Math.max(maxNo, Number(m[1])); }); }
  const startNo = maxNo;

  const changed = {}, appended = [], saved = [];
  rows.forEach(obj => {
    obj = Object.assign({}, obj);
    if (def.prefix && !obj[def.key[0]]) { maxNo++; obj[def.key[0]] = def.prefix + String(maxNo).padStart(def.digits, '0'); }
    def.key.forEach(k => { if (obj[k] === undefined || obj[k] === '') throw new Error('필수 항목이 비었습니다: ' + k); });
    const k = keyOf_(def, obj);
    if (idx[k] !== undefined) {
      const i = idx[k], r = block[i];
      def.inputs.forEach((h, j) => { if (obj.hasOwnProperty(h)) r[j] = cellIn_(obj[h], h, def); });
      changed[i] = true;
    } else {
      const r = def.inputs.map(h => cellIn_(obj[h], h, def));
      idx[k] = block.length + appended.length;
      appended.push(r);
    }
    saved.push(obj);
  });
  // 바뀐 행만 덮어쓰기 (연속 구간으로 묶어서)
  const ch = Object.keys(changed).map(Number).sort((a, b) => a - b);
  let s = 0;
  while (s < ch.length) {
    let e = s; while (e + 1 < ch.length && ch[e + 1] === ch[e] + 1) e++;
    const part = block.slice(ch[s], ch[e] + 1).map(r => r.map((v, j) => {
      const h = def.inputs[j];
      if (v instanceof Date) return fmt_(v, (def.datetimes || []).indexOf(h) >= 0 ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
      if (typeof v === 'string' && v.charAt(0) !== "'" && TEXT_GUARD.indexOf(h) >= 0 && /^[0-9+\-\/.\s]+$/.test(v)) return "'" + v;
      return v;
    }));
    writeRows_(t, ch[s] + 2, part);
    s = e + 1;
  }
  if (appended.length) {
    const start = last + 1;
    if (sh.getMaxRows() < start + appended.length) sh.insertRowsAfter(sh.getMaxRows(), start + appended.length - sh.getMaxRows() + 100);
    writeRows_(t, start, appended);
  }
  if (def.prefix && maxNo > startNo) P.setProperty(seqKey, String(maxNo));   // 지운 번호는 다시 쓰지 않음
  mark_('w.' + t);
  return saved;
}

function findRows_(t, pred) {
  const def = TABLES[t], sh = sheetOf_(t);
  const last = lastKeyRow_(t);
  if (last < 2) return [];
  const block = readBlock_(t, last), hits = [];
  block.forEach((r, i) => {
    const o = {}; def.inputs.forEach((h, j) => o[h] = r[j] instanceof Date ? fmt_(r[j], 'yyyy-MM-dd') : r[j]);
    if (pred(o)) hits.push(i + 2);
  });
  return hits;
}

function deleteRows_(t, rowNums) {
  const sh = sheetOf_(t); forgetT_(t);
  rowNums.sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
  return rowNums.length;
}

function removeRow_(t, keyValues) {
  const def = TABLES[t];
  const want = def.key.map(k => String(keyValues[k])).join('\u0001');
  const hits = findRows_(t, o => keyOf_(def, o) === want);
  if (!hits.length) throw new Error('삭제할 기록을 찾지 못했습니다.');
  let cascade = 0;
  if (t === 'cohort') {
    const n = findRows_('student', o => String(o['기수명']) === String(keyValues['기수명'])).length;
    if (n) throw new Error('이 기수에 수강생이 ' + n + '명 있어 삭제할 수 없습니다. 수강생을 먼저 옮기거나 삭제하세요.');
  }
  if (t === 'student') {
    const sid = String(keyValues['수강생ID']);
    cascade = deleteRows_('attend', findRows_('attend', o => String(o['수강생ID']) === sid));
    deleteRows_('survey', findRows_('survey', o => String(o['수강생ID']) === sid));   // 상세 정보도 함께
  }
  if (t === 'session') {
    const c = String(keyValues['기수명']), s = Number(keyValues['회차']);
    cascade = deleteRows_('attend', findRows_('attend', o => String(o['기수명']) === c && Number(o['회차']) === s));
    deleteRows_('summary', findRows_('summary', o => String(o['기수명']) === c && Number(o['회차']) === s));
  }
  deleteRows_(t, hits);
  return { removed: hits.length, cascade: cascade };
}

/** 출석 저장: 출석부(개인) + 출석(회차 집계) + 진도(완료 표시) + 개인 출석률 */
function saveAttendance_(req) {
  const r = saveSessions_(String(req.cohort), [{ session: req.session, date: req.date, course: req.course, content: req.content, records: req.records }], req._editor);
  return { summary: r.summaries[0], rates: r.rates, renumbered: r.renumbered, moved: r.moved, late: r.late };
}

const MK48_FROM_ = '2026-12-11';   // 보강 48시간 규칙을 적용하는 첫 수업일
/** 여러 회차를 한 번에 저장 (과거 자료 가져오기에도 사용) */
function saveSessions_(c, sessions, editor) {
  if (!c) throw new Error('기수를 선택하세요.');
  const now = fmt_(new Date(), 'yyyy-MM-dd HH:mm'), recs = [];
  const OPT = { makeupDate: '보강일', note: '비고', reason: '결석사유', contact: '연락메모', contactDone: '연락완료' };
  sessions.forEach(ss => {
    const s = Number(ss.session); if (!s) throw new Error('회차가 비었습니다.');
    (ss.records || []).forEach(r => {
      const o = { '기록ID': c + '|' + s + '|' + r.studentId, '기수명': c, '회차': s, '날짜': String(ss.date || ''), '수강생ID': r.studentId, '이름': r.name || '', '출석': r.status, '기록일시': now, '수정자': editor || '' };
      Object.keys(OPT).forEach(k => { if (r[k] !== undefined) o[OPT[k]] = r[k]; });
      if (['실시간', '보강', '결석'].indexOf(o['출석']) < 0) throw new Error((o['이름'] || r.studentId) + ': 출석 구분이 비었습니다.');
      if (o['출석'] !== '보강' && r.makeupDate === undefined) o['보강일'] = '';
      recs.push(o);
    });
  });
  // 쓰기 전에 필요한 표를 모두 읽어 둠 (쓴 뒤에 읽으면 시트 재계산을 기다리느라 느림)
  const before = readTable_('attend').filter(r => String(r['기수명']) === c);
  // 보강은 결석한 수업 뒤 48시간(수업일 +2일) 안에 해야 인정 · 그 뒤에 보강하면 결석 그대로 (2026-12-11 수업부터)
  const late = [], prevBy = {}; before.forEach(r => prevBy[String(r['기록ID'])] = r);
  recs.forEach(o => {
    const d = String(o['날짜']).slice(0, 10); if (o['출석'] !== '보강' || !d || d < MK48_FROM_) return;
    const p = prevBy[o['기록ID']] || {}, mk = String(o['보강일'] || '').slice(0, 10) || (p['출석'] === '보강' ? String(p['보강일'] || '').slice(0, 10) : '') || now.slice(0, 10);
    o['보강일'] = mk;
    if (mk > addDays_(d, 2)) { late.push({ id: String(o['수강생ID']), name: o['이름'], mk: mk }); o['출석'] = '결석'; o['보강일'] = ''; o['비고'] = (String(o['비고'] !== undefined ? o['비고'] : p['비고'] || '').replace(/ ?· ?보강 \S+ \(48시간 지남 → 결석\)/g, '') + ' · 보강 ' + mk + ' (48시간 지남 → 결석)').replace(/^ · /, ''); }
  });
  const existingSess = {}; readTable_('session').filter(r => String(r['기수명']) === c).forEach(r => existingSess[Number(r['회차'])] = r);
  ['summary', 'student'].forEach(raw_);
  if (recs.length) upsertMany_('attend', recs);
  const byId = {}; before.forEach(r => byId[String(r['기록ID'])] = r);
  recs.forEach(o => { byId[o['기록ID']] = Object.assign({}, byId[o['기록ID']] || {}, o); });
  const all = Object.keys(byId).map(k => byId[k]);
  const sums = [], sessRows = [];
  sessions.forEach(ss => {
    const s = Number(ss.session), th = all.filter(r => Number(r['회차']) === s);
    const real = th.filter(r => r['출석'] === '실시간').length, mk = th.filter(r => r['출석'] === '보강').length;
    sums.push({ '기수명': c, '회차': s, '날짜': String(ss.date || ''), '과정': ss.course || '', '재적인원': th.length, '실시간출석': real, '보강출석': mk });
    const row = { '기수명': c, '회차': s, '상태': '완료' };
    if (!existingSess[s]) Object.assign(row, { '날짜': String(ss.date || ''), '과정': ss.course || '', '진도내용': ss.content || '' });
    else if (ss.content) row['진도내용'] = ss.content;
    sessRows.push(row);
  });
  upsertMany_('summary', sums);
  upsertMany_('session', sessRows);
  const rates = recomputeRates_(c, all);
  const isNew = sessions.some(ss => !existingSess[Number(ss.session)]);
  const renumbered = isNew ? renumberSessions_(c) : 0;   // 새 수업이 생기면 날짜 순(개강 전이면 사전 수업)으로 다시 매김
  return { late: late, renumbered: renumbered, moved: renumbered ? RENUM_[c] : null, summaries: sums.map(x => ({ roster: x['재적인원'], real: x['실시간출석'], makeup: x['보강출석'], absent: x['재적인원'] - x['실시간출석'] - x['보강출석'] })), rates: rates };
}

/** 개인 누적 출석률 (실시간+보강) / 기록된 회차 */
function recomputeRates_(c, attendRows) {
  const per = {};
  (attendRows || readTable_('attend').filter(r => String(r['기수명']) === c)).forEach(r => {
    if (Number(r['회차']) > PRE_) return;   // 사전 수업은 출석률에서 뺌
    const id = String(r['수강생ID']); per[id] = per[id] || { n: 0, ok: 0 };
    per[id].n++; if (r['출석'] !== '결석') per[id].ok++;
  });
  const existing = {}; readTable_('student').forEach(r => existing[String(r['수강생ID'])] = r['출석률']);
  const rates = {}, upd = [];
  Object.keys(per).forEach(id => {
    if (!(id in existing)) return;
    const v = Math.round(per[id].ok / per[id].n * 1000) / 1000; rates[id] = v;
    if (Number(existing[id]) !== v || existing[id] === '') upd.push({ '수강생ID': id, '출석률': v });
  });
  if (upd.length) upsertMany_('student', upd);
  return rates;
}

// ───────── 매일 자동 작업: 출석률 재계산 · 백업 · 알림 ─────────
async function setup() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'dailyJob').forEach(t => ScriptApp.deleteTrigger(t));
  const h = Number(settings_().tg.hour) || 21;
  ScriptApp.newTrigger('dailyJob').timeBased().everyDays(1).atHour(h).nearMinute(0).create();
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'tgPoll').forEach(t => ScriptApp.deleteTrigger(t));
  if (settings_().tg.token) {
    // 웹훅을 쓰는 중이면 웹훅은 그대로 두고 예약 게시(출석표·알림)만 5분마다 — 1분마다 돌리면 하루 트리거 시간 한도(90분)를 넘길 수 있음
    if (PropertiesService.getScriptProperties().getProperty('TG_HOOK')) ScriptApp.newTrigger('tgPoll').timeBased().everyMinutes(5).create();
    else { try { (await tgApi_('deleteWebhook', {})); } catch (e) { } ScriptApp.newTrigger('tgPoll').timeBased().everyMinutes(1).create(); }
  }
}

async function dailyJob(opt) {
  opt = (opt && typeof opt === 'object' && !opt.triggerUid) ? opt : { notify: true, backup: true };
  const st = settings_(), report = { rates: 0, backup: '', sent: 0 };
  (await ensureSchema_());
  (await withLock_(() => { readTable_('cohort').forEach(c => { report.rates += Object.keys(recomputeRates_(String(c['기수명']))).length; }); }));
  if (opt.backup && st.backup.on) { try { report.backup = backup_(st.backup.keep); } catch (e) { report.backup = '실패: ' + e.message; } }
  if (opt.notify && st.tg.token) { try { report.sent = (await notify_(st)); } catch (e) { report.notifyError = e.message; } }
  if (opt.notify && st.tg.token) { try { report.sent += (await dueNotify_(st)); } catch (e) { report.dueError = e.message; } }
  PropertiesService.getScriptProperties().setProperty('LAST_DAILY', fmt_(new Date(), 'yyyy-MM-dd HH:mm') + ' · 출석률 ' + report.rates + '명 · 백업 ' + (report.backup || '-') + ' · 알림 ' + report.sent + '건');
  return report;
}

function backup_(keep) { return '시트 야간 백업(Cloudflare→구글 시트)'; }

async function tgSend_(token, chat, text) {
  if (!token || !chat) return false;
  const r = (await UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', { method: 'post', payload: { chat_id: String(chat), text: text, parse_mode: 'HTML', disable_web_page_preview: 'true' }, muteHttpExceptions: true }));
  const j = JSON.parse(r.getContentText()); if (!j.ok) throw new Error('텔레그램 전송 실패: ' + (j.description || ''));
  return true;
}

/** 기수 하나의 상태 요약 (알림용) */
function cohortDigest_(c, st, today) {
  const stu = readTable_('student').filter(r => String(r['기수명']) === c && !r['보관일']);
  const att = readTable_('attend').filter(r => String(r['기수명']) === c && Number(r['회차']) <= PRE_);
  const sums = readTable_('summary').filter(r => String(r['기수명']) === c && Number(r['회차']) <= PRE_).sort((a, b) => a['회차'] - b['회차']);
  const sess = readTable_('session').filter(r => String(r['기수명']) === c);
  const nos = sums.map(r => Number(r['회차']));
  const am = {}; att.forEach(r => { (am[r['수강생ID']] = am[r['수강생ID']] || {})[Number(r['회차'])] = r; });
  const active = stu.filter(s => !s['탈락일'] && !s['입교일']);
  const todaySess = sess.filter(r => r['날짜'] === today && r['상태'] !== '휴강' && r['구분'] !== '행사')[0];
  const doneAll = readTable_('summary').filter(r => String(r['기수명']) === c).map(r => Number(r['회차']));
  const unchecked = todaySess && doneAll.indexOf(Number(todaySess['회차'])) < 0 ? Number(todaySess['회차']) : 0;
  const streak = [];
  active.forEach(s => { let k = 0; for (let i = nos.length - 1; i >= 0; i--) { const r = (am[s['수강생ID']] || {})[nos[i]]; if (r && r['출석'] === '결석') k++; else break; } if (k >= st.risk.streak) streak.push(s['이름'] + '(' + k + ')'); });
  const first = nos.slice(0, st.reg.n), reg = [];
  if (first.length === st.reg.n) active.filter(s => !s['센터등록일']).forEach(s => {
    let real = 0, mk = 0, ok = true; first.forEach(n => { const r = (am[s['수강생ID']] || {})[n]; if (!r || r['출석'] === '결석') ok = false; else if (r['출석'] === '실시간') real++; else mk++; });
    if (ok && real >= st.reg.minReal && mk <= st.reg.maxMakeup) reg.push(s['이름']);
  });
  const ids = {}; active.forEach(s => ids[s['수강생ID']] = s['이름']);
  const noMakeup = att.filter(r => r['출석'] === '결석' && ids[r['수강생ID']]);
  const noContact = noMakeup.filter(r => !(r['연락완료'] === true || r['연락완료'] === 'TRUE'));
  const last5 = sums.slice(-5); let a = 0, b = 0; last5.forEach(r => { a += Number(r['실시간출석']) + Number(r['보강출석']); b += Number(r['재적인원']); });
  return { roster: active.length, unchecked: unchecked, streak: streak, reg: reg, noMakeup: noMakeup.length, noContact: noContact.length, recent: b ? a / b : null };
}

/** 종강 요건: 행정 개강일부터 강의 수업일수 (행사·휴강·사전 수업 제외, 같은 날 여러 강의는 하루) */
function endDays_(c, st, today) {
  const n = String(c['기수명']), start = String(c['개강일'] || ''), end = String(c['종강일(입교)'] || ''), min = Number((st.end || {}).minDays || 96);
  const done = {}, planned = {};
  readTable_('session').filter(r => String(r['기수명']) === n && String(r['구분'] || '') !== '행사' && Number(r['회차']) <= 1000 && r['상태'] !== '휴강' && r['날짜'] && (!start || String(r['날짜']) >= start))
    .forEach(r => { const d = String(r['날짜']); if (d <= today) done[d] = 1; if (!end || d <= end) planned[d] = 1; });
  return { min: min, done: Object.keys(done).length, planned: Object.keys(planned).length, end: end };
}
async function notify_(st) {
  const today = fmt_(new Date(), 'yyyy-MM-dd'), monday = new Date().getDay() === 1;
  const site = 'https://passionsoon.github.io/seminary-center/';
  let sent = 0;
  (await __forEach(readTable_('cohort').filter(c => c['상태'] === '진행중'), async c => {
    const n = String(c['기수명']), d = cohortDigest_(n, st, today), lines = [];
    if (st.tg.unchecked && d.unchecked) lines.push('⏰ 오늘 ' + (d.unchecked > PRE_ ? '사전 ' + (d.unchecked - PRE_) : d.unchecked + '회차') + ' 출석이 아직 체크되지 않았어요.');
    if (st.tg.absent && d.streak.length) lines.push('🚨 연속 결석: ' + d.streak.join(', '));
    if (st.tg.register && d.reg.length) lines.push('🎫 센터 등록 가능 ' + d.reg.length + '명: ' + d.reg.join(', '));
    if (st.tg.makeup && d.noContact) lines.push('📞 연락하지 않은 결석 ' + d.noContact + '건 (보강 필요 ' + d.noMakeup + '건)');
    if (st.tg.weekly && monday) lines.push('📊 주간 요약: 재적 ' + d.roster + '명 · 최근 5회 출석률 ' + (d.recent === null ? '-' : Math.round(d.recent * 1000) / 10 + '%'));
    if (st.tg.weekly && monday) { const e = endDays_(c, st, today); lines.push('📚 수업일수 ' + e.done + '/' + e.min + '일' + (e.end ? ' · 종강일(' + e.end.slice(5).replace('-', '/') + ')까지 예정 ' + e.planned + '일' + (e.planned < e.min ? ' ⚠ ' + (e.min - e.planned) + '일 부족 — 종강 불가' : ' ✓') : '')); }
    if (!lines.length) return;
    const text = '<b>[' + n + ']</b>\n' + lines.join('\n') + '\n\n' + site + '?c=' + encodeURIComponent(n);
    const chats = [st.tg.adminChat, (st.tg.cohortChats || {})[n]].filter(Boolean).filter((x, i, a) => a.indexOf(x) === i);
    (await __forEach(chats, async ch => { if ((await tgSend_(st.tg.token, ch, text))) sent++; }));
  }));
  return sent;
}

// ───────── 입력 비서: 언제 무엇을 넣어야 하는지 점검 (공식 행정시스템 연동 대신 수기 입력을 챙김) ─────────
/** 지금 넣어야 할 것 목록. 데이터가 들어오면 자동으로 사라짐 */
function dataDue_(today) {
  const st = settings_(), K = Object.assign({ years: {} }, st.kpi), out = [];
  const add = (cat, when, title, detail, link, urgent, co) => out.push({ cat: cat, when: when, title: title, detail: detail || '', link: link || '', urgent: !!urgent, co: co || '' });
  const d0 = new Date(today + 'T00:00:00'), Y = d0.getFullYear(), M = d0.getMonth() + 1, D = d0.getDate();
  const plus = (s, n) => { const x = new Date(String(s).slice(0, 10) + 'T00:00:00'); x.setDate(x.getDate() + n); return fmt_(x, 'yyyy-MM-dd'); };
  const pm = new Date(Y, M - 2, 1), prevYM = fmt_(pm, 'yyyy-MM'), prevLabel = (pm.getMonth() + 1) + '월';
  const cos = readTable_('cohort'), sums = readTable_('summary'), sess = readTable_('session'), stu = readTable_('student').filter(s => !s['보관일']);
  const done = {}; sums.forEach(r => done[r['기수명'] + '|' + Number(r['회차'])] = 1);
  const back = plus(today, -21);
  // ① 매 수업: 지난 출석 미입력 (최근 3주)
  cos.filter(c => c['상태'] === '진행중').forEach(c => {
    const n = String(c['기수명']);
    const miss = sess.filter(r => String(r['기수명']) === n && r['날짜'] && r['날짜'] < today && r['날짜'] >= back && r['상태'] !== '휴강' && r['구분'] !== '행사' && Number(r['회차']) <= 1000 && !done[n + '|' + Number(r['회차'])]);
    if (miss.length) add('출석', '매 수업', '출석 ' + miss.length + '회 빠짐', miss.slice(0, 5).map(r => r['회차'] + '회차(' + String(r['날짜']).slice(5).replace('-', '/') + ')').join(', ') + (miss.length > 5 ? ' 외' : ''), 'attend/' + n, true, n);
  });
  // ② 기수 단계 (개강·등록·종강 때)
  cos.forEach(c => {
    const n = String(c['기수명']), open = String(c['개강일'] || ''), end = String(c['종강일(입교)'] || ''), s = c['상태'];
    const roster = stu.filter(x => String(x['기수명']) === n), link = 'cohort/' + n;
    if (s === '모집중' && open && open <= today) add('기수', '개강 때', n + ' 상태를 「진행중」으로', '행정 개강일(' + open.slice(5).replace('-', '/') + ')이 지났어요', link, true, n);
    const held = sums.filter(r => String(r['기수명']) === n && Number(r['회차']) <= 1000 && (!open || String(r['날짜']) >= open)).length, regN = Number(st.reg.n) || 6;
    if (regRule_(c) === 'month') { if (s === '진행중' && open && !c['센터등록일'] && plusMonth_(open, 1) <= today) add('기수', '개강 1개월 뒤', n + ' 센터 등록일', '개강 1개월이 지났는데 센터 등록일이 비어 있어요 (옛 기준: 개강 1개월 뒤 등록 · 개강등록률 계산에 필요)', link, plus(plusMonth_(open, 1), 7) <= today, n); }
    else if (s === '진행중' && open && !c['센터등록일'] && (held >= regN || (!held && plus(open, 14) <= today))) add('기수', '개강 2주 뒤', n + ' 센터 등록일', (held ? '개강 후 ' + held + '회 수업이' : '개강 2주가') + ' 지났는데 센터 등록일이 비어 있어요 (' + regN + '회 출석 후 등록 · 개강등록률 계산에 필요)', link, held >= regN + 2, n);
    if (s === '진행중' && end && end < today) add('기수', '종강 때', n + ' 상태를 「종강」으로', '종강일(' + end.slice(5).replace('-', '/') + ')이 지났어요', link, true, n);
    const blank = v => v === '' || v === null || v === undefined;
    if ((s !== '종강' || (end || open).slice(0, 4) === String(Y)) && !c['과정구분'] && !/^비/.test(n)) add('기수', '기수 만들 때', n + ' 과정 구분(정규/비정규)', '종합전도율의 추가실적 계산에 필요해요', link, false, n);
    if (s === '종강' && end && end.slice(0, 4) === String(Y)) {
      if (!roster.length && blank(c['(수동)입교수'])) add('기수', '종강 때', n + ' 입교(종강) 인원', '명단이 없는 기수라 직접 넣어야 종강률이 나와요', link, true, n);
      if (plus(end, 30) <= today && blank(c['(수동)전도_복음방']) && blank(c['(수동)전도_센터'])) add('기수', '종강 1달 뒤', n + ' 수강생 전도 인원', '종강한 수강생이 전도한 복음방·센터 인원 (없으면 0이라도 넣어 주세요)', link, false, n);
    }
  });
  // ③ 매월: 센터 재정 · 수료 현황 · 기수 통장
  if (!readTable_('sfin').some(r => String(r['월']).replace(/^'/, '').slice(0, 7) === prevYM)) add('재정', '매월 1~5일', '신학부 ' + prevLabel + ' 재정 마감', '회계님 텔레그램 마감 보고가 아직 안 들어왔어요', 'sfin', D > 7);
  const ce = K.cert || {};
  if (!ce.base || plus(ce.base, 31) <= today) add('수료', '매월 말', '수료 현황 업데이트', ce.base ? '마지막 입력 ' + ce.base + ' (한 달 지남)' : '아직 한 번도 안 넣었어요', 'admin/cert', !!ce.base && plus(ce.base, 45) <= today);
  const fin = readTable_('fin');
  cos.filter(c => c['상태'] === '진행중' && (c['통장계좌'] || fin.some(f => String(f['기수명']) === String(c['기수명'])))).forEach(c => {
    const n = String(c['기수명']), last = fin.filter(f => String(f['기수명']) === n).map(f => String(f['일시']).slice(0, 10)).sort().pop() || '';
    if (!last || plus(last, 35) <= today) add('재정', '매월', n + ' 통장 내역 올리기', last ? '마지막 거래 ' + last : '아직 거래 내역이 없어요', 'finance/' + n);
  });
  // ④ 매년: 전도재적
  const shin = Y - 1983, ky = (K.years || {})[shin] || {};
  if (!Number(ky.members)) add('기준', '매년 1월', '신 ' + shin + '년 전도재적', '종합전도율·재적 대비 지표의 분모예요', 'settings', M > 1);
  if (M === 1 || M === 2) { const py = (K.years || {})[shin - 1] || {}; if (!Number(py.tribeEnd)) add('기준', '매년 초', '신 ' + (shin - 1) + '년 지파 평균 종강률', '작년과 비교하는 기준값', 'settings'); }
  // ⑥ 수강생 정보 빈칸 (분석에 쓰는 칸) — 진행중 기수, 개강 1주 뒤부터
  const sv = {}; readTable_('survey').forEach(r => sv[String(r['수강생ID'])] = r);
  const INFO_ = [['성별', 0], ['생년월일', 0], ['소속부서', 0], ['인도자', 0], ['신앙여부', 1], ['섭외유형', 1], ['종교거부감', 1], ['신천지 경계심', 1]];
  const INFO_NM_ = { '생년월일': '생년월일', '소속부서': '편입부서', '신앙여부': '종교', '섭외유형': '섭외 유형', '종교거부감': '종교 거부감', '신천지 경계심': '경계심' };
  cos.filter(c => c['상태'] === '진행중' && c['개강일'] && plus(String(c['개강일']).slice(0, 10), 7) <= today).forEach(c => {
    const n = String(c['기수명']), roster = stu.filter(x => String(x['기수명']) === n && !x['탈락일']); if (roster.length < 2) return;
    const gaps = {}; let need = 0, filled = 0;
    roster.forEach(x => { let miss = 0; INFO_.forEach(([k, d]) => { const v = d ? (sv[String(x['수강생ID'])] || {})[k] : (k === '생년월일' ? x['생년월일'] || x['실제생년월일'] : x[k]); if (v === '' || v === null || v === undefined) { miss++; gaps[k] = (gaps[k] || 0) + 1; } else filled++; }); if (miss >= 3) need++; });
    const rate = filled / (roster.length * INFO_.length);
    if (need) add('정보', '입고 후 2주 안', n + ' 수강생 정보 ' + need + '명 덜 채움', '채운 비율 ' + Math.round(rate * 100) + '% · 많이 빈 칸: ' + Object.keys(gaps).sort((a, b) => gaps[b] - gaps[a]).slice(0, 3).map(k => (INFO_NM_[k] || k) + ' ' + gaps[k] + '명').join(', '), 'cohort/' + n, rate < .6 && plus(String(c['개강일']).slice(0, 10), 28) <= today, n);
  });
  // ⑤ 사명자
  const sf = readTable_('staff').filter(s => !/종료/.test(s['상태'] || ''));
  const noRole = sf.filter(s => !s['직책']);
  if (noRole.length) add('사명자', '바뀔 때', '직책 비어 있는 사명자 ' + noRole.length + '명', noRole.slice(0, 6).map(s => s['이름']).join(', '), 'staff');
  return out;
}
/** 언제 무엇을 넣는지 (입력 주기표) */
const DUE_PLAN_ = [
  ['매 수업 (당일)', '출석 체크', '담당 강사·전도사'],
  ['매주 월요일', '지난주 빠진 출석 · 결석자 연락 확인', '신학서무'],
  ['매월 1~5일', '지난달 신학부 재정 마감 (텔레그램 보고방에 올리면 자동 저장)', '신학부 회계'],
  ['매월', '기수 통장 거래내역 엑셀 올리기', '기수 담당'],
  ['매월 말', '수료 현황 (미수료 · 탈락 · 수료 대기)', '신학서무'],
  ['개강 때', '기수 만들기 · 과정 구분 · 상태 「진행중」', '신학부장'],
  ['입고 후 2주 안', '수강생 기본·상세정보 (성별·생년월일·편입부서·인도자·종교·섭외 유형 등)', '담당 전도사'],
  ['개강 2주 뒤 (6회 수업 후)', '센터 등록일 · 등록 인원', '신학서무'],
  ['종강 때', '상태 「종강」 · 입교 인원', '신학서무'],
  ['종강 1달 뒤', '수강생 전도 인원 (복음방 · 센터)', '담당 전도사'],
  ['매년 1월', '전도재적 · 작년 지파 평균', '신학부장']
];
function dueText_(items, today, full) {
  const site = 'https://passionsoon.github.io/seminary-center/';
  const list = full ? items : items.filter(i => i.urgent);
  if (!list.length) return '';
  const cats = {}; list.forEach(i => (cats[i.cat] = cats[i.cat] || []).push(i));
  const ic = { '출석': '📋', '기수': '🎓', '재정': '💰', '수료': '🎖', '기준': '📌', '정보': '🗂', '사명자': '👥' };
  let t = '<b>📝 입력 비서 · ' + today.slice(5).replace('-', '/') + '</b>\n' + (full ? '넣어야 할 것 ' + items.length + '가지' : '급한 것 ' + list.length + '가지') + '\n';
  const short = i => i.title.replace(i.co + ' ', '');
  Object.keys(cats).forEach(c => {
    const byCo = {}, rows = []; cats[c].forEach(i => { if (i.co && c !== '출석') { if (!byCo[i.co]) { byCo[i.co] = []; rows.push(byCo[i.co]); } byCo[i.co].push(i); } else rows.push(i); });
    t += '\n' + (ic[c] || '•') + ' <b>' + c + '</b>\n' + rows.map(r => Array.isArray(r) ? (r.some(i => i.urgent) ? '❗ ' : '· ') + r[0].co + ': ' + r.map(short).join(' · ') : (r.urgent ? '❗ ' : '· ') + (r.co && c === '출석' ? r.co + ' ' : '') + r.title + (r.detail ? ' — ' + r.detail : '')).join('\n') + '\n';
  });
  return t + '\n입력하면 다음 점검에서 자동으로 빠져요.\n' + site + '#admin/todo';
}
/** 월요일·1일·말일은 전체, 다른 날은 급한 것만 */
async function dueNotify_(st, force) {
  if (!st.tg.token || !st.tg.adminChat || st.tg.due === false) return 0;
  const now = new Date(), today = fmt_(now, 'yyyy-MM-dd'), last = new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate();
  const full = force || now.getDay() === 1 || now.getDate() === 1 || now.getDate() === last;
  let text = dueText_(dataDue_(today), today, full);
  const rd = now.getDate() === 1 ? new Date(now.getFullYear(), now.getMonth() - 1, 1) : now;   // 1일에는 지난달 마감 지표
  if (full) text = r44Text_(report44_(rd.getFullYear(), rd.getMonth() + 1)) + '\n\n' + (text || '✅ 지금 넣어야 할 데이터가 없어요.');
  if (!text) return 0;
  const r = (await tgApi_('sendMessage', { chat_id: String(st.tg.adminChat), text: text, parse_mode: 'HTML', disable_web_page_preview: true, reply_markup: { inline_keyboard: DUE_KB_ } }));
  if (!r.ok) throw new Error('텔레그램 전송 실패: ' + (r.description || ''));
  return 1;
}

// ───────── 신 44년 보고지표 ①~③ (신학부 관련) : 서버 계산 — 화면(admStat)과 같은 정의 ─────────
function report44_(Y, M) {
  const ym = Y + '-' + ('0' + M).slice(-2), today = fmt_(new Date(), 'yyyy-MM-dd'), K = settings_().kpi || {};
  const mem = Number(((K.years || {})[Y - 1983] || {}).members) || 0;
  const stu = readTable_('student').filter(s => !s['보관일']), sums = readTable_('summary');
  const blank = v => v === '' || v === null || v === undefined;
  const cos = readTable_('cohort').map(c => {
    const n = String(c['기수명']), r = stu.filter(s => String(s['기수명']) === n), auto = r.length > 0;
    const open = String(c['개강일'] || '').slice(0, 10), end = String(c['종강일(입교)'] || '').slice(0, 10);
    return { n: n, st: c['상태'] || '', open: open, end: end, regDate: String(c['센터등록일'] || '').slice(0, 10) || open,
      reg: auto ? r.filter(s => s['센터등록일']).length : (blank(c['(수동)등록수']) ? 0 : Number(c['(수동)등록수'])),
      fin: auto ? r.filter(s => s['입교일']).length : (blank(c['(수동)입교수']) ? 0 : Number(c['(수동)입교수'])) };
  });
  const inM = d => d && d.slice(0, 7) === ym, ytd = d => d && d.slice(0, 4) === String(Y) && d.slice(0, 7) <= ym, done = x => x.end && (x.end <= today || x.st === '종강');
  const S = (a, k) => a.reduce((s, x) => s + x[k], 0);
  const regM = cos.filter(x => inM(x.regDate)), regY = cos.filter(x => ytd(x.regDate)), endM = cos.filter(x => inM(x.end) && done(x)), endY = cos.filter(x => ytd(x.end) && done(x));
  let att = 0;
  cos.filter(x => x.regDate && x.regDate.slice(0, 4) === String(Y) && x.regDate.slice(0, 7) < ym && !(x.end && x.end < ym + '-01')).forEach(x => {
    const s = sums.filter(r => String(r['기수명']) === x.n && String(r['날짜']).slice(0, 7) === ym).sort((a, b) => String(a['날짜']).localeCompare(String(b['날짜']))).pop();
    if (s) att += Number(s['실시간출석']) || 0;
  });
  const o = { Y: Y, M: M, mem: mem, regM: S(regM, 'reg'), regY: S(regY, 'reg'), att: att, finM: S(endM, 'fin'), finY: S(endY, 'fin'), regEndM: S(endM, 'reg'), regEndY: S(endY, 'reg') };
  const r = (a, b) => b ? a / b : null;
  o.r1 = r(o.regM + o.att + o.finY, mem); o.r2M = r(o.regM, mem); o.r2Y = r(o.regY, mem); o.r3M = r(o.finM, o.regEndM); o.r3Y = r(o.finY, o.regEndY);
  return o;
}
function r44Text_(o) {
  const p = v => v === null ? '-' : (Math.round(v * 10000) / 100) + '%';
  return '<b>📊 신 ' + (o.Y - 1983) + '년 보고지표 · ' + o.M + '월</b>' + (o.mem ? '' : '\n⚠ 전도재적이 없어 ①②는 계산 못 해요 (「재적」으로 입력)') +
    '\n\n① <b>종합전도율 ' + p(o.r1) + '</b>\n   (당월 센터등록 ' + o.regM + ' + 올해 누적출석 ' + o.att + ' + 올해 누적종강 ' + o.finY + ') ÷ 전도재적 ' + (o.mem || '-') +
    '\n② <b>센터등록률</b> 당월 ' + p(o.r2M) + ' · 누적 ' + p(o.r2Y) + '\n   센터등록 당월 ' + o.regM + ' · 누적 ' + o.regY + ' ÷ 전도재적' +
    '\n③ <b>센터종강률</b> 누적 ' + p(o.r3Y) + (o.regEndM ? ' · 당월 ' + p(o.r3M) : '') + '\n   종강 ' + o.finY + ' ÷ 종강 기수 센터등록 ' + o.regEndY;
}

// ───────── 텔레그램 데이터 취합 봇: 1분마다 새 메시지를 확인하고, 묻고 · 받고 · 시트에 저장 ─────────
const SITE_ = 'https://passionsoon.github.io/seminary-center/';
async function tgApi_(method, payload) {
  const st = settings_(); if (!st.tg.token) return {};
  const r = (await UrlFetchApp.fetch('https://api.telegram.org/bot' + st.tg.token + '/' + method, { method: 'post', contentType: 'application/json', payload: JSON.stringify(payload || {}), muteHttpExceptions: true }));
  try { return JSON.parse(r.getContentText()); } catch (e) { return {}; }
}
async function tgSay_(chat, text, kb) { const p = { chat_id: String(chat), text: text, parse_mode: 'HTML', disable_web_page_preview: true }; if (kb) p.reply_markup = { inline_keyboard: kb }; return (await tgApi_('sendMessage', p)); }
const BOT_MENU_ = [[{ text: '📝 입력 점검', callback_data: 'm:due' }, { text: '📊 보고지표', callback_data: 'm:r44' }], [{ text: '🎖 수료 현황', callback_data: 'm:cert' }], [{ text: '🎓 수강생 전도', callback_data: 'm:ev' }, { text: '🎫 센터 등록일', callback_data: 'm:reg' }], [{ text: '📌 전도재적', callback_data: 'm:mem' }, { text: '🌐 사이트 열기', url: SITE_ }]];
function tgRole_(st, chat) {
  chat = String(chat);
  const allow = String(st.tg.allow || '').split(/[\s,]+/).filter(Boolean);
  if (String(st.tg.adminChat) === chat || allow.indexOf(chat) >= 0) return 'admin';
  const U = users_(), mine = Object.keys(U).map(k => U[k]).find(u => String(u.tg || '') === chat && u.on !== false);
  if (mine) return ['admin', 'staff'].indexOf(mine.role) >= 0 ? 'admin' : 'cohort';
  const cc = st.tg.cohortChats || {}; if (Object.keys(cc).some(k => String(cc[k]) === chat)) return 'cohort';
  return '';
}
/** 입력 흐름: 단계별로 묻고 마지막에 확인 후 저장 */
function botFlows_() {
  const st = settings_(), K = st.kpi || {}, today = fmt_(new Date(), 'yyyy-MM-dd'), d = new Date(), Y = d.getFullYear();
  const pm = new Date(d.getFullYear(), d.getMonth() - 1, 1), prevYM = fmt_(pm, 'yyyy-MM'), curYM = fmt_(d, 'yyyy-MM');
  const ce = K.cert || {}, cos = readTable_('cohort');
  const num = (k, q, cur) => ({ k: k, q: q, type: 'num', cur: cur });
  return {
    fin: { title: '센터 재정', steps: [
      { k: 'center', q: '어느 센터인가요?', type: 'choice', opts: () => (K.centers || []).map(c => c.name), empty: '등록된 센터가 없어요. 사이트 「종합 행정 → 센터 재정·시설」에서 먼저 센터를 추가해 주세요.' },
      { k: 'ym', q: '몇 월 재정인가요?', type: 'choice', opts: () => [prevYM, curYM], label: v => Number(v.slice(5)) + '월 (' + v + ')' },
      num('gift', '헌금은 얼마인가요? (원, 숫자만)'), num('sup', '후원·기타 입금은 얼마인가요? (원, 없으면 0)'), num('out', '월출금(지출)은 얼마인가요? (원)')],
      save: v => { const cs = (K.centers || []).map(c => Object.assign({}, c)); const c = cs.find(x => x.name === v.center); c.ledger = Object.assign({}, c.ledger); c.ledger[v.ym] = { gift: v.gift, sup: v.sup, out: v.out }; ACTIONS.saveSettings({ settings: { kpi: { centers: cs } } }); return v.center + ' ' + Number(v.ym.slice(5)) + '월 재정을 저장했어요.\n헌금 ' + v.gift.toLocaleString() + ' · 후원기타 ' + v.sup.toLocaleString() + ' · 출금 ' + v.out.toLocaleString() + '원'; } },
    cert: { title: '수료 현황', steps: [num('unf', '미수료자 수는? (종강했지만 아직 수료 전)', ce.unf), num('unfDrop', '미수료 탈락자 수는?', ce.unfDrop), num('no', '수료 불가자 수는? (의지 없음)', ce.no), num('under', '수료 기준 미달자 수는?', ce.under), num('goal', '수료 목표 수는?', ce.goal), num('done', '누적 수료자 수는?', ce.done), num('wait', '현재 수료 대기자 수는?', ce.wait), num('drop', '누적 탈락자 수는?', ce.drop)],
      save: v => { ACTIONS.saveSettings({ settings: { kpi: { cert: Object.assign({}, v, { base: today }) } } }); return '수료 현황을 저장했어요 (' + today + ' 기준).\n수료 가능자 ' + (v.unf - v.unfDrop - v.no - v.under) + '명 · 목표 ' + v.goal + '명'; } },
    ev: { title: '수강생 전도 인원', steps: [
      { k: 'co', q: '어느 기수인가요? (종강한 기수)', type: 'choice', opts: () => cos.filter(c => c['상태'] === '종강').sort((a, b) => String(b['종강일(입교)']).localeCompare(String(a['종강일(입교)']))).slice(0, 12).map(c => String(c['기수명'])), empty: '종강한 기수가 없어요.' },
      num('b', '종강한 수강생이 전도해서 복음방에 들어간 인원은? (없으면 0)'), num('c', '센터까지 들어간 인원은? (없으면 0)')],
      save: async v => { (await ACTIONS.upsert({ table: 'cohort', rows: [{ '기수명': v.co, '(수동)전도_복음방': v.b, '(수동)전도_센터': v.c }] })); return v.co + ' 수강생 전도: 복음방 ' + v.b + ' · 센터 ' + v.c + '명 저장했어요.'; } },
    reg: { title: '센터 등록일', steps: [
      { k: 'co', q: '어느 기수인가요?', type: 'choice', opts: () => cos.filter(c => c['상태'] === '진행중' || c['상태'] === '모집중').map(c => String(c['기수명'])), empty: '진행 중인 기수가 없어요.' },
      { k: 'date', q: '센터 등록일은 언제인가요?\n버튼을 누르거나 2026-11-25 처럼 보내 주세요.', type: 'date', opts: () => [today] , label: v => '오늘 (' + v + ')' }],
      save: async v => { (await ACTIONS.upsert({ table: 'cohort', rows: [{ '기수명': v.co, '센터등록일': v.date }] })); return v.co + ' 센터 등록일을 ' + v.date + '로 저장했어요.'; } },
    mem: { title: '전도재적', steps: [num('m', '신 ' + (Y - 1983) + '년 전도재적(교회 전도 재적 인원)은?', ((K.years || {})[Y - 1983] || {}).members)],
      save: v => { const ys = Object.assign({}, K.years); ys[Y - 1983] = Object.assign({}, ys[Y - 1983], { members: v.m }); ACTIONS.saveSettings({ settings: { kpi: { years: ys } } }); return '신 ' + (Y - 1983) + '년 전도재적을 ' + v.m + '명으로 저장했어요.'; } }
  };
}
function botState_(chat, v) {
  const P = PropertiesService.getScriptProperties(), k = 'TGS_' + chat;
  if (v === undefined) { try { const s = JSON.parse(P.getProperty(k) || 'null'); return s && Date.now() - s.t < 30 * 60e3 ? s : null; } catch (e) { return null; } }
  if (v === null) P.deleteProperty(k); else { v.t = Date.now(); P.setProperty(k, JSON.stringify(v)); }
}
async function botAsk_(chat, s) {
  const F = botFlows_()[s.f], step = F.steps[s.i];
  if (!step) {   // 확인
    botState_(chat, s);
    const lines = F.steps.map(x => '· ' + x.q.split('\n')[0].replace(/\?.*$/, '').replace(/(은|는)$/, '') + ': <b>' + (typeof s.v[x.k] === 'number' ? s.v[x.k].toLocaleString() : s.v[x.k]) + '</b>');
    return (await tgSay_(chat, '<b>' + F.title + '</b> 이렇게 저장할까요?\n' + lines.join('\n'), [[{ text: '✅ 저장', callback_data: 'ok' }, { text: '✖ 취소', callback_data: 'no' }]]));
  }
  let kb = [];
  if (step.type === 'choice' || step.type === 'date') {
    s.ch = step.opts(); if (step.type === 'choice' && !s.ch.length) { botState_(chat, null); return (await tgSay_(chat, step.empty || '고를 항목이 없어요.')); }
    kb = s.ch.map((o, i) => [{ text: step.label ? step.label(o) : o, callback_data: 'c:' + i }]);
  } else if (step.cur !== undefined && step.cur !== '' && step.cur !== null) { s.ch = [Number(step.cur)]; kb = [[{ text: '그대로 (' + Number(step.cur).toLocaleString() + ')', callback_data: 'c:0' }]]; }
  kb.push([{ text: '✖ 그만하기', callback_data: 'no' }]);
  botState_(chat, s);
  return (await tgSay_(chat, '<b>' + F.title + '</b> (' + (s.i + 1) + '/' + F.steps.length + ')\n' + step.q, kb));
}
async function botAnswer_(chat, s, raw, pick) {
  const F = botFlows_()[s.f], step = F.steps[s.i];
  let v = pick !== undefined ? (s.ch || [])[pick] : String(raw || '').trim();
  if (v === undefined || v === '') return (await botAsk_(chat, s));
  if (step.type === 'num' && pick === undefined) { const n = Number(String(v).replace(/[,\s원명]/g, '')); if (!isFinite(n) || n < 0 || String(v).replace(/[,\s원명]/g, '') === '') return (await tgSay_(chat, '숫자로만 보내 주세요. (예: 1250000)')); v = n; }
  if (step.type === 'date' && pick === undefined) { const m = String(v).match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})$/); if (!m) return (await tgSay_(chat, '날짜는 2026-11-25 처럼 보내 주세요.')); v = m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2); }
  if (step.type === 'choice' && pick === undefined) { const i = (s.ch || []).indexOf(v); if (i < 0) return (await tgSay_(chat, '아래 버튼에서 골라 주세요.')); }
  s.v[step.k] = v; s.i++; return (await botAsk_(chat, s));
}
async function botHandle_(u, st) {
  if (u.my_chat_member) { try { (await evBlockUpdate_(u.my_chat_member)); } catch (e) { } return; }
  if (u.edited_message) u = { update_id: u.update_id, message: u.edited_message, edited: true };
  const msg = u.message || (u.callback_query && u.callback_query.message), chat = msg && msg.chat && msg.chat.id; if (!chat) return;
  const isGroup = /group/.test(String(msg.chat.type || ''));
  const from = (u.message && u.message.from) || (u.callback_query && u.callback_query.from) || {}, name = [msg.chat.title, from.first_name, from.last_name].filter(Boolean).join(' ');
  const P = PropertiesService.getScriptProperties(); let seen = {}; try { seen = JSON.parse(P.getProperty('TG_SEEN') || '{}'); } catch (e) { } if (!seen[chat]) { seen[chat] = name; P.setProperty('TG_SEEN', JSON.stringify(seen)); }
  if (u.callback_query && !/^([apbrqefxlvg]:|n$)/.test(String(u.callback_query.data || ''))) (await tgApi_('answerCallbackQuery', { callback_query_id: u.callback_query.id }));
  const role = tgRole_(st, chat), text = u.message ? String(u.message.text || '').trim() : '', data = u.callback_query ? String(u.callback_query.data || '') : '';
  try { if ((await attHandle_(u, st, msg, chat, isGroup))) return; } catch (e) {
    if (u.callback_query) { try { (await tgApi_('answerCallbackQuery', { callback_query_id: u.callback_query.id, text: '⚠ 잠깐 몰렸어요. 2~3초 뒤 다시 눌러 주세요.', show_alert: true })); } catch (x) { } return; }   // 버튼 오류는 누른 사람에게만
    if (isGroup) { (await tgSayT_(chat, msg.message_thread_id, '⚠ 처리 중 문제가 생겼어요: ' + e.message)); return; } throw e; }
  // 신학부 재정: 회계 마감 보고 (보고방 또는 관리자 채팅으로 전달한 보고)
  const body = u.message ? String(u.message.text || u.message.caption || '') : '';
  if (u.message && SFIN_RE_.test(body) && (String(chat) === String(st.tg.finChat || '') || role === 'admin')) {
    let r; try { r = (await sfinSave_(u.message, body, st)); } catch (e) { r = { error: e.message }; }
    const w = v => Number(v || 0).toLocaleString() + '원';
    const msgT = r.error ? '⚠ 재정 보고를 자동으로 넣지 못했어요: ' + r.error + '\n형식을 확인해 다시 올려 주시거나, 신학부장님께 알려 주세요.'
      : '✅ <b>' + r.label + '</b> 재정 마감을 운영센터에 자동으로 ' + (u.edited ? '다시 ' : '') + '입력했어요' + (u.edited ? ' (수정한 내용으로)' : '') + '\n이월금 ' + w(r.row['이월금']) + ' · 입금 ' + w(r.row['월입금']) + ' · 출금 ' + w(r.row['월출금']) + '\n회계잔금 <b>' + w(r.row['회계잔금']) + '</b> · 검산 ' + (r.row['검산'] === '맞음' ? '✔ 맞음' : '⚠ ' + r.row['검산']) + (r.row['증빙'] ? ' · 📎 통장 사진 저장' : '') + (r.row['비고'] ? '\n' + r.row['비고'] : '');
    if (!isGroup) return (await tgSay_(chat, msgT));
    try { (await tgApi_('sendMessage', Object.assign({ chat_id: String(chat), parse_mode: 'HTML', text: msgT, reply_parameters: { message_id: u.message.message_id, allow_sending_without_reply: true } }, u.message.message_thread_id ? { message_thread_id: Number(u.message.message_thread_id) } : {}))); } catch (e) { }   // 보고방: 회계님 글에 답장
    return;
  }
  if (u.edited) return;
  if (isGroup && !data && text.charAt(0) !== '/' && !botState_(chat)) return;   // 단체방: 명령(/)이 아닌 대화에는 끼어들지 않음
  const lk = text.match(/^(?:연결|\/link)\s*(\d{6})$/);
  if (lk) {   // 내 정보 → 텔레그램 연결: 계정과 이 채팅을 묶음 (2단계 인증 · 입력 권한)
    const C = CacheService.getScriptCache(), uid = C.get('TGL_' + lk[1]); if (!uid) return (await tgSay_(chat, '연결 번호가 맞지 않거나 10분이 지났어요. 사이트 「내 정보」에서 새 번호를 받아 주세요.'));
    const U = users_(), u = U[uid]; if (!u) return (await tgSay_(chat, '계정을 찾지 못했어요.'));
    Object.keys(U).forEach(k => { if (String(U[k].tg || '') === String(chat) && k !== uid) delete U[k].tg; });
    u.tg = String(chat); u.otp = true; saveUsers_(U); C.remove('TGL_' + lk[1]); audit_(roleOfUser_(u), '텔레그램 연결', '2단계 인증 켜짐', '성공');
    return (await tgSay_(chat, '✅ <b>' + u.name + '</b>님 계정과 연결했어요.\n이제 로그인할 때 이 채팅으로 6자리 인증번호가 와요.', BOT_MENU_));
  }
  if (!role && isGroup && !/^\/(start|id)\b/.test(text)) return;
  if (!role) return (await tgSay_(chat, '안녕하세요, 논산 신학부 입력 비서예요.\n아직 등록되지 않은 채팅이에요. 관리자에게 아래 채팅 ID를 알려 주세요.\n\n채팅 ID: <code>' + chat + '</code>'));
  const today = fmt_(new Date(), 'yyyy-MM-dd'), d = new Date();
  const cmd = data.indexOf('m:') === 0 ? data.slice(2) : ({ '/start': 'menu', '메뉴': 'menu', '도움': 'menu', '/menu': 'menu', '/help': 'menu', '점검': 'due', '/due': 'due', '지표': 'r44', '/r44': 'r44', '보고지표': 'r44', '재정': 'fin', '수료': 'cert', '전도': 'ev', '등록': 'reg', '등록일': 'reg', '재적': 'mem', '취소': 'cancel', '/cancel': 'cancel' })[text.replace(/^\/(\w+)@\w+$/, '/$1')];
  if (data === 'no' || cmd === 'cancel') { botState_(chat, null); return (await tgSay_(chat, '그만했어요. 필요하면 「메뉴」라고 보내 주세요.', BOT_MENU_)); }
  if (cmd === 'menu') { botState_(chat, null); return (await tgSay_(chat, '<b>논산 신학부 입력 비서</b>\n무엇을 할까요? 버튼을 누르거나 「점검」 「지표」 「수료」 「전도」 「등록」 「재적」이라고 보내 주세요.', BOT_MENU_)); }
  if (cmd === 'due') { const t = dueText_(dataDue_(today), today, true); return (await tgSay_(chat, t || '✅ 지금 넣어야 할 데이터가 없어요.', DUE_KB_)); }
  if (cmd === 'r44') return (await tgSay_(chat, r44Text_(report44_(d.getFullYear(), d.getMonth() + 1)), [[{ text: '🌐 자세히 보기', url: SITE_ + '#admin/r44' }]]));
  if (cmd && botFlows_()[cmd]) { if (role !== 'admin') return (await tgSay_(chat, '입력은 관리자 채팅에서만 할 수 있어요. 「점검」 「지표」는 볼 수 있어요.')); return (await botAsk_(chat, { f: cmd, i: 0, v: {} })); }
  const s = botState_(chat);
  if (s && data === 'ok' && !botFlows_()[s.f].steps[s.i]) { botState_(chat, null); let r; try { r = (await botFlows_()[s.f].save(s.v)); } catch (e) { return (await tgSay_(chat, '저장하지 못했어요: ' + e.message)); } bumpCache_(); const left = dataDue_(today).length; return (await tgSay_(chat, '✅ ' + r + '\n\n남은 입력 ' + left + '가지', [[{ text: '📝 남은 것 보기', callback_data: 'm:due' }, { text: '📊 보고지표', callback_data: 'm:r44' }]])); }
  if (s && data.indexOf('c:') === 0) return (await botAnswer_(chat, s, '', Number(data.slice(2))));
  if (s && text) return (await botAnswer_(chat, s, text));
  return (await tgSay_(chat, '무엇을 할까요?', BOT_MENU_));
}
/* ── 신학부 재정 마감 보고 읽기: 「논산센터 11월 재정마감 / 이월금: … / 월입금 / 월출금 / 월잔액 / 회계잔금」 ── */
const SFIN_RE_ = /재정\s*마감/;
function sfinParse_(t) {
  t = String(t || '').replace(/\r/g, '');
  const n = k => { const m = t.match(new RegExp(k + '\\s*[:：]?\\s*(-?\\s*[\\d,]+)')); return m ? Number(m[1].replace(/[\s,]/g, '')) : null; };
  const h = t.match(/([^\n\d:：]*?)\s*(\d{1,2})\s*월\s*재정\s*마감/); if (!h) return null;
  const o = { center: String(h[1] || '').replace(/[^가-힣A-Za-z0-9 ]/g, '').trim() || '신학부', m: Number(h[2]), carry: n('이월금'), inn: n('월입금'), out: n('월출금'), net: n('월잔액'), bal: n('회계잔금') };
  if (!(o.m >= 1 && o.m <= 12) || o.bal === null) return null;
  return o;
}
async function sfinSave_(m, body, st) {
  const p = sfinParse_(body); if (!p) throw new Error('보고 형식을 읽지 못했어요 (○월 재정마감 · 이월금 · 월입금 · 월출금 · 월잔액 · 회계잔금).');
  const fo = m.forward_origin || {}, ts = Number(fo.date || m.forward_date || m.date || 0) * 1000 || Date.now(), d = new Date(ts);
  const Y = p.m > d.getMonth() + 2 ? d.getFullYear() - 1 : d.getFullYear(), ym = Y + '-' + ('0' + p.m).slice(-2);
  const z = v => v === null ? 0 : v, diff = z(p.carry) + z(p.inn) - z(p.out) - p.bal, diff2 = p.net === null ? 0 : z(p.inn) - z(p.out) - p.net;
  const from = m.forward_sender_name || (fo.sender_user && [fo.sender_user.first_name, fo.sender_user.last_name].filter(Boolean).join(' ')) || [((m.forward_from || m.from) || {}).first_name, ((m.forward_from || m.from) || {}).last_name].filter(Boolean).join(' ');
  const row = { '구분': p.center, '월': ym, '이월금': z(p.carry), '월입금': z(p.inn), '월출금': z(p.out), '월잔액': p.net === null ? z(p.inn) - z(p.out) : p.net, '회계잔금': p.bal,
    '검산': !diff && !diff2 ? '맞음' : '확인 필요 (차이 ' + (diff || diff2).toLocaleString() + '원)', '보고자': from, '보고일시': fmt_(d, 'yyyy-MM-dd HH:mm'), '원문': body.slice(0, 1000) };
  const ph = m.photo && m.photo.length ? m.photo[m.photo.length - 1] : (m.document && /image/.test(String(m.document.mime_type || '')) ? m.document : null);
  if (ph) { try { row['증빙'] = (await sfinPhotoSave_(ph.file_id, p.center + ' ' + ym, st)); } catch (e) { row['비고'] = '증빙 사진 저장 실패: ' + e.message; } }
  (await withLock_(() => upsertMany_('sfin', [row]))); bumpCache_();
  return { row: row, label: p.center + ' ' + Y + '년 ' + p.m + '월' };
}
function sfinFolder_() { const it = DriveApp.getFoldersByName('신학부 재정 증빙'); return it.hasNext() ? it.next() : DriveApp.createFolder('신학부 재정 증빙'); }
async function sfinPhotoSave_(fileId, name, st) {
  const f = (await tgApi_('getFile', { file_id: fileId })); if (!f || !f.ok) throw new Error('텔레그램 파일을 받지 못했어요');
  const blob = (await UrlFetchApp.fetch('https://api.telegram.org/file/bot' + st.tg.token + '/' + f.result.file_path)).getBlob().setName(name + ' 재정 증빙.jpg');
  return sfinFolder_().createFile(blob).getId();
}
/* ═════════ 텔레그램 출석방: 기수별 주제방에서 버튼으로 출석 · 결석보고서 · 전날 참석 확인 ═════════ */
const WD_ = ['일', '월', '화', '수', '목', '금', '토'];
function classDays_(c) { return String(c['수업요일'] || '').replace(/[^일월화수목금토]/g, '').split('').filter((x, i, a) => a.indexOf(x) === i); }
function attCfg_(st) { return Object.assign({ chat: '', topics: {}, hour: 9, pre: 22, remind: 18, sum: 21, risk: 2, win: 4, week: 8 }, (st || settings_()).tg.att || {}); }
function attCfgSave_(cfg) { const st = settings_(); st.tg = Object.assign({}, st.tg, { att: cfg }); PropertiesService.getScriptProperties().setProperty('SETTINGS', JSON.stringify(st)); return cfg; }
function attCohortOf_(cfg, thread) { const t = cfg.topics || {}; return Object.keys(t).find(c => String(t[c]) === String(thread)) || ''; }
const md_ = d => Number(String(d).slice(5, 7)) + '/' + Number(String(d).slice(8, 10)) + '(' + WD_[new Date(String(d).slice(0, 10) + 'T00:00:00').getDay()] + ')';
const addDays_ = (d, k) => { const t = new Date(String(d).slice(0, 10) + 'T00:00:00'); t.setDate(t.getDate() + k); return fmt_(t, 'yyyy-MM-dd'); };
const sidNum_ = sid => String(sid).replace(/^ST-0*/, '');
const sidOf_ = n => 'ST-' + String(n).padStart(5, '0');
function tgKey_(o) { const k = sha_(JSON.stringify(o)).slice(0, 8); PropertiesService.getScriptProperties().setProperty('TGK_' + k, JSON.stringify(o)); return k; }
function tgKeyGet_(k) { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('TGK_' + k) || 'null'); } catch (e) { return null; } }
async function tgSayT_(chat, thread, text, kb) { const p = { chat_id: String(chat), text: text, parse_mode: 'HTML', disable_web_page_preview: true }; if (thread) p.message_thread_id = Number(thread); if (kb) p.reply_markup = { inline_keyboard: kb }; return (await tgApi_('sendMessage', p)); }
async function tgEdit_(chat, mid, text, kb) { return (await tgApi_('editMessageText', { chat_id: String(chat), message_id: mid, text: text, parse_mode: 'HTML', disable_web_page_preview: true, reply_markup: { inline_keyboard: kb || [] } })); }
/** 탈락 처리된 수강생: 결석보고서·결석 위험 알림 대상에서 빠짐 (일일 보고서에는 「탈락」으로 계속 남고 분모에도 들어감) */
const dropped_ = s => !!(s && String(s['탈락일'] || '').trim());
function dropsOn_(c, d) {
  return readTable_('student').filter(s => String(s['기수명']) === c && !s['보관일'] && dropped_(s) && !(s['유급일'] && String(s['유급일']).slice(0, 10) <= d) && String(s['탈락일']).slice(0, 10) <= d && !(s['입고일'] && String(s['입고일']).slice(0, 10) > d))
    .sort((a, b) => String(a['탈락일']).localeCompare(String(b['탈락일'])) || String(a['이름']).localeCompare(String(b['이름'])));
}
const droppedIds_ = () => { const m = {}; readTable_('student').forEach(s => { if (dropped_(s)) m[String(s['수강생ID'])] = 1; }); return m; };
/** 그날 수업에 들어와 있는 수강생 (탈락·보관 제외, 입고 전 제외) · 담당 전도사 순 */
function rosterOn_(c, d) {
  return readTable_('student').filter(s => String(s['기수명']) === c && !s['보관일'] && !(s['탈락일'] && String(s['탈락일']).slice(0, 10) <= d) && !(s['유급일'] && String(s['유급일']).slice(0, 10) <= d) && !(s['입고일'] && String(s['입고일']).slice(0, 10) > d))
    .sort((a, b) => String(a['담당전도사'] || '힣').localeCompare(String(b['담당전도사'] || '힣')) || String(a['이름']).localeCompare(String(b['이름'])));
}
/** 그 날짜의 강의 회차 (없으면 새 회차 번호) */
function sessionFor_(c, d) {
  const ss = readTable_('session').filter(r => String(r['기수명']) === c && String(r['구분'] || '') !== '행사' && !(Number(r['회차']) > 1000 && Number(r['회차']) <= PRE_));
  const hit = ss.find(r => String(r['날짜']).slice(0, 10) === d); if (hit) return Number(hit['회차']);
  return ss.filter(r => Number(r['회차']) <= 1000).reduce((m, r) => Math.max(m, Number(r['회차'])), 0) + 1;
}
const ATT_IC_ = { '실시간': '✅', '보강': '🔁', '결석': '❌' }, PRE_ST_ = ['', '참석 예정', '불참 예정', '연락 안 됨'], PRE_IC_ = { '참석 예정': '🙆', '불참 예정': '🙅', '연락 안 됨': '📵' };
const ATT_NEXT_ = { '': '결석', '실시간': '결석', '결석': '보강', '보강': '실시간' };   // 이름을 누를 때마다 ❌결석 → 🔁보강 → ✅실시간 (한 바퀴 돌면 원래대로)) · 보강은 사이트에서
const banOf_ = s => s['담당전도사'] ? String(s['담당전도사']) + ' 전도사' : '담당 미정';   // 분반 = 담당 전도사 (따로 적지 않음)
async function botUser_() { const P = PropertiesService.getScriptProperties(); let u = P.getProperty('BOT_USERNAME'); if (!u) { try { u = (((await tgApi_('getMe', {})) || {}).result || {}).username || ''; if (u) P.setProperty('BOT_USERNAME', u); } catch (e) { } } return u || ''; }
const startUrl_ = async p => 'https://t.me/' + (await botUser_()) + '?start=' + p;
/** 분반별 머리줄 + 학생 버튼 2개씩 */
function groupedKb_(ros, btn) {
  const kb = [], bans = []; ros.forEach(s => { const b = banOf_(s); if (bans.indexOf(b) < 0) bans.push(b); });
  bans.forEach(b => { const xs = ros.filter(s => banOf_(s) === b); kb.push([{ text: '── ' + b + ' (' + xs.length + ') ──', callback_data: 'n' }]); for (let i = 0; i < xs.length; i += 2) kb.push(xs.slice(i, i + 2).map(btn)); });
  return kb;
}
/** 출석방 안내 (주제방 첫 메시지 · 고정용) */
function attIntro_(c, cfg) {
  return '✅ <b>' + c + '</b> 출석방이에요.\n· 수업 날 오전 ' + cfg.hour + '시에 출석표가 올라와요 — 결석한 사람만 누르고 「나머지 모두 실시간」\n· 다 체크하면 일일 출석 보고가 올라와요 (고칠 땐 보고서의 「출석 수정하기」)\n· 결석보고서는 담당 전도사님이 봇과 1:1로 써요 — 여기엔 「제출 완료」만 올라와요' +
    (Number(cfg.pre) < 24 ? '\n· 수업 전날 ' + cfg.pre + '시에 참석 확인표가 올라와요' : '') + '\n「/출석」 지금 출석표 · 「/결석보고」 안 쓴 보고서';
}
/** 출석표·참석 확인표의 지금 상태 — 캐시에 두고 버튼을 누르면 바로 바꿔 보여 준 뒤 시트에 저장 (빠른 응답) */
function shState_(o, k, fresh) {
  const C = CacheService.getScriptCache(), key = 'SHS_' + k; let old = null;
  try { old = JSON.parse(C.get(key) || 'null'); } catch (e) { }
  if (old && !fresh) return old;
  const ros = rosterOn_(o.c, o.d), m = {}, pre = {}, same = r => String(r['기수명']) === o.c && String(r['날짜']).slice(0, 10) === o.d;
  if (o.t === 'att') {
    readTable_('attend').filter(same).forEach(r => m[String(r['수강생ID'])] = r['출석']);
    readTable_('prechk').filter(same).forEach(r => pre[String(r['수강생ID'])] = r['상태']);
  } else readTable_('prechk').filter(same).forEach(r => { m[String(r['수강생ID'])] = r['상태']; pre[String(r['수강생ID'])] = r['사유'] || ''; });
  const S = { ros: ros.map(s => [String(s['수강생ID']), s['이름'], banOf_(s), s['담당전도사'] || '']), m: m, pre: pre, mode: (old && old.mode) || '결석' };
  shSave_(k, S); return S;
}
function shSave_(k, S) { try { CacheService.getScriptCache().put('SHS_' + k, JSON.stringify(S), 21600); } catch (e) { } }
/** 분반별 머리줄 + 학생 버튼 2개씩 */
function shKb_(S, btn) {
  const kb = [], bans = []; S.ros.forEach(r => { if (bans.indexOf(r[2]) < 0) bans.push(r[2]); });
  bans.forEach(b => { const xs = S.ros.filter(r => r[2] === b); kb.push([{ text: '── ' + b + ' (' + xs.length + ') ──', callback_data: 'n' }]); for (let i = 0; i < xs.length; i += 2) kb.push(xs.slice(i, i + 2).map(btn)); });
  return kb;
}
/* ═════════ 수업 과(진도) — 출석표에서 과정(초등·중등·고등)과 과 제목을 함께 받음 ═════════ */
const LESSONS_ = ['입문', '초등 1과 두 가지 신(하나님과 사단)', '초등 2과 성경 상식', '초등 3과 천국 비밀 비유', '초등 4과 비유한 씨 · 밭 · 나무 · 새', '초등 5과 비유한 양식과 누룩', '초등 6과 비유한 그릇 · 저울 · 지팡이', '초등 7과 비유한 불 · 향로 · 가마', '초등 8과 비유한 빛 · 등대와 소경 · 귀머거리, 예복', '초등 9과 비유한 보물 부자', '초등 10과 비유한 물 · 샘 · 강', '초등 11과 비유한 바다 · 어부 · 그물 · 고기 · 배', '초등 12과 비유한 짐승과 머리 뿔 꼬리', '초등 13과 비유한 어린 양의 피와 살', '초등 14과 비유한 새 포도주와 새 부대와 감람유', '초등 15과 비유한 산 · 돌 · 우상', '초등 16과 비유한 인(표) · 나팔 · 노래', '초등 17과 비유한 생물과 바람', '초등 18과 비유한 죽음과 부활', '초등 19과 비유한 신랑 · 신부 · 과부 · 고아', '초등 20과 비유한 예루살렘과 바벨론과의 전쟁', '초등 21과 비유한 하늘 · 땅, 해 · 달 · 별', '초등 22과 세 가지 이스라엘', '초등 23과 세 가지의 천국과 비유한 열쇠', '초등 24과 거듭나는 성장 과정과 인내의 믿음',
  '중등 1과 아담 세계와 노아 세계의 시작과 종말', '중등 2과 아브라함과의 언약과 출애굽', '중등 3과 하늘 영계대로 창조된 육계의 천국', '중등 4과 언약을 지킨 자와 지키지 않은 자의 결과', '중등 5과 선민의 배도, 멸망, 구원의 순리', '중등 6과 구약과 신약의 봉한 책과 계시', '중등 7과 약속의 목자의 사명', '중등 8과 새 일과 두 가지 씨와 새 언약', '중등 9과 바벨론 심판과 영원한 나라', '중등 10과 길 예비자와 약속의 목자', '중등 11과 구약과 신약의 약속의 목자', '중등 12과 계명과 주기도문의 참뜻', '중등 13과 나라의 본 자손과 천국에 앉은 자', '중등 14과 천국 비밀 두 가지 씨와 추수', '중등 15과 주 재림과 말세의 징조', '중등 16과 어린양의 혼인 잔치와 등과 기름', '중등 17과 피로 세운 예수님의 새 언약', '중등 18과 진리의 성령 보혜사', '중등 19과 생명나무와 선악나무의 실체', '중등 20과 일곱 번째 나팔과 부활', '중등 21과 핍박과 승리의 나라 신천지', '중등 22과 도의 초보와 완전한 곳', '중등 23과 배도자의 행동', '중등특강 1과 중등 개요', '중등특강 2과 하나님의 목적과 약속', '중등특강 3과 예배의 중요성',
  '고등 1-1과 계시록 전장의 요약과 결론', '고등 1-2과 계시록 사건의 시작과 일곱 별과 일곱 금 촛대의 비밀', '고등 2과 일곱 교회 사자에게 보낸 편지', '고등 3과 일곱 교회 사자에게 보낸 편지', '고등 4과 영계 하나님의 보좌와 계열', '고등 5과 일곱 인으로 봉한 책', '고등 6과 배도한 선천 해 · 달 · 별에 대한 심판', '고등 7과 새 창조된 영적 새 이스라엘 열두 지파', '고등 8과 마지막 인과 일곱 나팔', '고등 9과 무저갱의 황충과 범죄한 천사', '고등 10과 하늘에서 온 계시 책과 약속의 목자', '고등 11과 두 증인과 일곱째 나팔', '고등 12과 용과 하나님과의 전쟁', '고등 13과 짐승에게 표 받고 배도한 선민', '고등 14과 처음 익은 열매 시온산 십사만 사천', '고등 15과 만국이 와서 경배할 증거장막 성전', '고등 16과 진노의 일곱 대접', '고등 17과 마귀의 양식 음행의 포도주', '고등 18과 만국을 무너뜨린 사단과의 결혼', '고등 19과 영육 어린양의 혼인 잔치', '고등 20과 순교의 영과 산 자의 첫째 부활', '고등 21과 약속한 새 하늘 새 땅 신천지', '고등 22과 생명나무가 있는 거룩한 성', '특강', '새신자교육'];
const LES_CO_ = ['초등', '중등', '고등', '기타', '행사'];
const LES_FREE_ = [['특강', '특강'], ['기타', '기타'], ['행사', '행사']];   // 제목을 직접 쓰는 종류
const lesCo_ = t => /^초등/.test(t) ? '초등' : /^중등/.test(t) ? '중등' : /^고등/.test(t) ? '고등' : /^행사/.test(t) ? '행사' : '기타';
const lesReal_ = t => !!String(t || '').trim() && !/^\d+\s*강$/.test(String(t).trim());   // 「3강」 같은 자동 이름은 제목이 아님
function courseAt_(c, d) {
  const co = readTable_('cohort').find(x => String(x['기수명']) === c) || {}, D = v => String(v || '').slice(0, 10);
  if (co['고등진급일'] && d >= D(co['고등진급일'])) return '고등'; if (co['중등진급일'] && d >= D(co['중등진급일'])) return '중등'; if (co['센터등록일'] && d >= D(co['센터등록일'])) return '초등'; return '센터';
}
/** 그날 수업의 과정·과 제목 — 진도표(회차)에 있으면 그것, 아직 회차가 없으면 출석표에서 미리 고른 것 */
function lessonOf_(c, d) {
  const r = readTable_('session').find(x => String(x['기수명']) === c && String(x['날짜']).slice(0, 10) === d && String(x['구분'] || '') !== '행사');
  let pend = null; try { pend = JSON.parse(PropertiesService.getScriptProperties().getProperty('LES_' + c + '|' + d) || 'null'); } catch (e) { }
  const title = r && lesReal_(r['진도내용']) ? String(r['진도내용']) : (pend && pend.title) || '';
  const course = (r && r['과정'] && String(r['과정']) !== '센터' ? String(r['과정']) : '') || (pend && pend.course) || (title ? lesCo_(title) : '') || courseAt_(c, d);
  return { course: course === '기타' || course === '행사' ? courseAt_(c, d) : course, title: title };
}
/** 다음에 배울 과 추천: 그 날짜 전의 마지막 수업 제목 다음 과 */
function lessonNext_(c, d) {
  const ss = readTable_('session').filter(x => String(x['기수명']) === c && String(x['날짜']).slice(0, 10) < d && String(x['구분'] || '') !== '행사' && lesReal_(x['진도내용']) && ['초등', '중등', '고등'].indexOf(lesCo_(String(x['진도내용']))) >= 0).sort((a, b) => String(b['날짜']).localeCompare(String(a['날짜'])));
  for (const r of ss) { const t = String(r['진도내용']).replace(/\s*·\s*$/, '').trim(), i = LESSONS_.findIndex(x => t === x || t.indexOf(x) === 0 || x.indexOf(t) === 0); if (i >= 0) return i + 1 < LESSONS_.length ? i + 1 : -1; }
  return -1;
}
/** 과 고르면: 회차가 있으면 진도표에 바로 · 없으면 첫 출석 저장 때 같이 들어감 */
function lessonSet_(c, d, title) {
  const course = ['기타', '행사'].indexOf(lesCo_(title)) >= 0 ? courseAt_(c, d) : lesCo_(title), P = PropertiesService.getScriptProperties();
  P.setProperty('LES_' + c + '|' + d, JSON.stringify({ course: course, title: title }));
  const r = readTable_('session').find(x => String(x['기수명']) === c && String(x['날짜']).slice(0, 10) === d && String(x['구분'] || '') !== '행사');
  if (r) {
    upsertMany_('session', [{ '기수명': c, '회차': r['회차'], '과정': course, '진도내용': title }]);
    const sm = readTable_('summary').find(x => String(x['기수명']) === c && String(x['회차']) === String(r['회차']));
    if (sm) upsertMany_('summary', [{ '기수명': c, '회차': r['회차'], '과정': course }]);
  }
  bumpCache_(); return { course: course, title: title };
}
function lesRender_(o, k, co) {
  const L = lessonOf_(o.c, o.d), cur = co || (L.title ? lesCo_(L.title) : (LES_CO_.indexOf(L.course) >= 0 ? L.course : '초등')), nx = lessonNext_(o.c, o.d);
  const text = '📖 <b>' + o.c + '</b> ' + md_(o.d) + ' 수업 과 고르기\n지금: ' + (L.title ? '<b>' + L.title + '</b>' : '아직 안 골랐어요') + '\n\n① 초등·중등·고등·특강·행사 중 누르고 ② 오늘 배운 과를 누르세요' + (cur === '기타' || cur === '행사' ? '\n✏ 특강·기타·행사는 「제목 쓰기」를 누르고 제목을 답장으로 보내 주세요' : '');
  const kb = [LES_CO_.slice(0, 3).map((c, i) => ({ text: (c === cur ? '👉 ' : '') + c, callback_data: 'l:' + k + ':c' + i })), [3, 4].map(i => ({ text: (LES_CO_[i] === cur ? '👉 ' : '') + (LES_CO_[i] === '기타' ? '🎤 특강·기타' : '🎉 행사'), callback_data: 'l:' + k + ':c' + i }))];
  if (cur === '기타') kb.push([{ text: '✏ 특강 제목 쓰기', callback_data: 'l:' + k + ':w0' }, { text: '✏ 기타 제목 쓰기', callback_data: 'l:' + k + ':w1' }]);
  if (cur === '행사') kb.push([{ text: '✏ 행사 제목 쓰기 (예: 체육대회, 수료식 리허설)', callback_data: 'l:' + k + ':w2' }]);
  if (nx >= 0 && !co) kb.push([{ text: '⭐ 다음 과: ' + LESSONS_[nx].slice(0, 34), callback_data: 'l:' + k + ':i' + nx }]);
  LESSONS_.forEach((t, i) => { if (lesCo_(t) === cur && cur !== '행사') kb.push([{ text: (t === L.title ? '✔ ' : '') + t.replace(/^(초등|중등|고등)\s*/, '').slice(0, 38), callback_data: 'l:' + k + ':i' + i }]); });
  kb.push([{ text: '◀ 돌아가기', callback_data: 'l:' + k + ':x' }]);
  return { text: text, kb: kb };
}
/** 과를 고른 뒤: 출석표에서 눌렀으면 출석표로, 일일 보고서에서 눌렀으면 보고서로 돌아감 */
async function lesBack_(o, k, chat, mid, changed) {
  let rep0 = null; try { rep0 = JSON.parse(PropertiesService.getScriptProperties().getProperty('REPMSG_' + o.c + '|' + o.d) || 'null'); } catch (e) { }
  let rm = null; try { rm = JSON.parse(PropertiesService.getScriptProperties().getProperty('LESREM_' + mid) || 'null'); } catch (e) { }
  if (rm && rm.c === o.c) { const t = lesRemind_(rm.c, rm.ds); (await tgEdit_(chat, mid, t.text, t.kb)); if (changed && rep0) { try { (await attReport_(o.c, o.d, '', '', true)); } catch (e) { } } return; }   // 과 미입력 알림에서 고른 경우
  const isRep = !!(rep0 && Number(rep0.mid) === Number(mid)), editing = !!PropertiesService.getScriptProperties().getProperty('REPEDIT_' + o.c + '|' + o.d);
  if (isRep && !editing) { (await attReport_(o.c, o.d, '', '', true)); return; }
  const sh = attRender_(o, k, shState_(o, k), isRep); (await tgEdit_(chat, mid, sh.text, sh.kb));
  if (changed && rep0 && !isRep) { try { (await attReport_(o.c, o.d, '', '', true)); } catch (e) { } }
}
function attRender_(o, k, S, back) {
  if (!S.ros.length) return { text: '📋 <b>' + o.c + '</b> ' + md_(o.d) + ' — 등록된 수강생이 없어요.', kb: [] };
  const cnt = st => S.ros.filter(r => S.m[r[0]] === st).length, none = S.ros.filter(r => !S.m[r[0]]).length, bo = S.mode === '보강';
  const L = lessonOf_(o.c, o.d);
  const text = '📋 <b>' + o.c + '</b> ' + md_(o.d) + ' 출석\n📖 ' + (L.title ? '<b>' + L.title + '</b>' : L.course + ' · <b>수업 과를 아직 안 골랐어요</b> (아래 📖 버튼)') + '\n✅ ' + cnt('실시간') + ' · 🔁 ' + cnt('보강') + ' · ❌ ' + cnt('결석') + (none ? ' · ⬜ 미체크 ' + none : ' · <b>체크 완료</b>') +
    '\n\n① 이름을 누를 때마다 ❌ 결석 → 🔁 보강 → ✅ 실시간으로 바뀌어요\n② 결석·보강만 누르고 「나머지 모두 실시간」 → 일일 보고서가 올라가요' +
    (S.ros.some(r => S.pre[r[0]] === '불참 예정') ? '\n🙅 = 어제 불참 예정' : '') + '';
  const kb = [[{ text: L.title ? '📖 수업 과 바꾸기' : '📖 오늘 수업 과 고르기 (초등·중등·고등)', callback_data: 'l:' + k + ':m' }], ].concat(
    shKb_(S, r => ({ text: (ATT_IC_[S.m[r[0]]] || '⬜') + ' ' + r[1] + (S.pre[r[0]] === '불참 예정' && !S.m[r[0]] ? ' 🙅' : ''), callback_data: 'a:' + k + ':' + sidNum_(r[0]) })));
  kb.push(none ? [{ text: '✅ 나머지 ' + none + '명 모두 실시간', callback_data: 'a:' + k + ':all' }] : back ? [] : [{ text: '🔄 새로고침', callback_data: 'a:' + k + ':0' }]);
  if (back) kb.push([{ text: '✅ 수정 끝 — 보고서로', callback_data: 'f:' + k }]);
  return { text: text, kb: kb.filter(r => r.length) };
}
function preRender_(o, k, S) {
  if (!S.ros.length) return { text: '🔔 내일 ' + md_(o.d) + ' ' + o.c + ' 수업 — 등록된 수강생이 없어요.', kb: [] };
  const cnt = st => S.ros.filter(r => S.m[r[0]] === st).length, none = S.ros.filter(r => !S.m[r[0]]).length;
  const text = '🔔 <b>내일 ' + md_(o.d) + ' ' + o.c + ' 수업</b> 참석 확인\n🙆 ' + cnt('참석 예정') + ' · 🙅 ' + cnt('불참 예정') + ' · 📵 ' + cnt('연락 안 됨') + (none ? ' · ⬜ 미확인 ' + none : ' · <b>확인 완료</b>') +
    '\n\n담당 전도사님, 연락해 보고 이름을 누르세요 (누를 때마다 🙆참석 → 🙅불참 → 📵연락 안 됨)\n불참이면 봇과 1:1 채팅이 열려 사유를 받아요 — 내일 결석보고서에 그대로 들어가요.';
  const kb = shKb_(S, r => ({ text: (PRE_IC_[S.m[r[0]]] || '⬜') + ' ' + r[1] + (S.pre[r[0]] ? ' · ' + String(S.pre[r[0]]).slice(0, 6) : ''), callback_data: 'p:' + k + ':' + sidNum_(r[0]) }));
  if (none) kb.push([{ text: '🙆 나머지 ' + none + '명 모두 참석', callback_data: 'p:' + k + ':all' }]);
  return { text: text, kb: kb };
}
function attSheet_(c, d) { const o = { t: 'att', c: c, d: d }, k = tgKey_(o); return attRender_(o, k, shState_(o, k, true)); }
function preSheet_(c, d) { const o = { t: 'pre', c: c, d: d }, k = tgKey_(o); return preRender_(o, k, shState_(o, k, true)); }
/** 버튼으로 바뀐 사람만 시트에 저장 (화면은 이미 바뀐 뒤) · 다 체크되면 일일 보고서 */
async function shPersist_(o, k, ids, by, from, chat, thread) {
  let done = false;
  (await withLock_(async () => {
    const S = shState_(o, k), ros = rosterOn_(o.c, o.d), stu = id => ros.find(x => String(x['수강생ID']) === id);
    if (o.t === 'att') {
      const recs = ids.map(id => { const s = stu(id); return s && S.m[id] ? { studentId: id, name: s['이름'], status: S.m[id] } : null; }).filter(Boolean);
      if (recs.length) {
        const L = lessonOf_(o.c, o.d);
        const sv = saveSessions_(o.c, [{ session: sessionFor_(o.c, o.d), date: o.d, course: L.course, content: L.title, records: recs }], by + ' (텔레그램)');
        if (sv.late && sv.late.length) { sv.late.forEach(x => { S.m[x.id] = '결석'; const rc = recs.find(q => q.studentId === x.id); if (rc) rc.status = '결석'; }); shSave_(k, S); try { (await tgSayT_(chat, thread, '⏰ ' + sv.late.map(x => '<b>' + x.name + '</b>').join(' · ') + ' — 결석한 ' + md_(o.d) + ' 수업 뒤 48시간이 지나 보강으로 인정되지 않아요 (결석 유지)')); } catch (e) { } }
        (await __forEach(recs, async rc => { const s0 = stu(rc.studentId), p = (await absMark_(o.c, o.d, s0, rc.status)); if (p) { (await absPrompt_(chat, thread, o.c, o.d, s0, p)); try { (await absRiskDM_(o.c, s0)); } catch (e) { } } }));
      }
      done = !S.ros.some(r => !S.m[r[0]]);
    } else {
      const now = fmt_(new Date(), 'yyyy-MM-dd HH:mm'), xs = ids.map(stu).filter(x => x && S.m[String(x['수강생ID'])]);
      if (xs.length) upsertMany_('prechk', xs.map(x => ({ '확인ID': o.c + '|' + o.d + '|' + x['수강생ID'], '기수명': o.c, '날짜': o.d, '수강생ID': x['수강생ID'], '이름': x['이름'], '담당전도사': x['담당전도사'] || '', '상태': S.m[String(x['수강생ID'])], '확인자': by, '확인일시': now })));
      if (xs.length === 1) tgPeopleLearn_(xs[0]['담당전도사'], from);
    }
    bumpCache_();
  }));
  const P9 = PropertiesService.getScriptProperties();
  if (o.t === 'att' && !P9.getProperty('REPEDIT_' + o.c + '|' + o.d) && (done || P9.getProperty('REPMSG_' + o.c + '|' + o.d))) { (await attReport_(o.c, o.d, chat, thread)); if (done) { try { (await attNagClear_(o.c, o.d)); } catch (e) { } } }
}
/** 기수별 일일 출석 보고서 — 다 체크되면 올라오고, 이후 수정·결석보고서 작성 때마다 같은 메시지가 고쳐짐 */
async function attReport_(c, d, chat, thread, editOnly) {
  const o = { t: 'att', c: c, d: d }, k = tgKey_(o), S = shState_(o, k), P = PropertiesService.getScriptProperties(), rk = 'REPMSG_' + c + '|' + d;
  let old = null; try { old = JSON.parse(P.getProperty(rk) || 'null'); } catch (e) { }
  if (!S.ros.length) return null;
  const same = r => String(r['기수명']) === c && String(r['날짜']).slice(0, 10) === d, ab = {}, pc = {};
  readTable_('absrep').filter(same).forEach(r => ab[String(r['수강생ID'])] = r); readTable_('prechk').filter(same).forEach(r => pc[String(r['수강생ID'])] = r);
  const drp = dropsOn_(c, d), dropAll = droppedIds_(), n0 = S.ros.length, n = n0 + drp.length, cnt = st => S.ros.filter(r => S.m[r[0]] === st).length, live = cnt('실시간'), mk = cnt('보강'), ab0 = cnt('결석'), none = n0 - live - mk - ab0;
  const bans = []; S.ros.forEach(r => { if (bans.indexOf(r[2]) < 0) bans.push(r[2]); }); drp.forEach(s => { const b = banOf_(s); if (bans.indexOf(b) < 0) bans.push(b); });   // 모두 탈락한 분반도 0%로 보이게
  // 모양을 한 가지 규칙으로: 숫자 줄 → 분반(굵게) 아래 상태별 이름 → 결석보고서 제출 현황 (0인 항목은 안 보임)
  const IC = { '실시간': '✅', '보강': '🔁', '결석': '❌', '': '⬜' }, ORD = ['실시간', '보강', '결석', ''];
  const sum = [['✅ 실시간', live], ['🔁 보강', mk], ['❌ 결석', ab0], ['⬜ 미체크', none], ['🚫 탈락', drp.length]].filter(x => x[1]).map(x => x[0] + ' ' + x[1]).join(' · ');
  const banTxt = bans.map(b => { const xs = S.ros.filter(r => r[2] === b);
    // 분반(담당 전도사)별 출석률: 실시간+보강 / (분반 인원 + 그 분반 탈락자 — 분모는 탈락해도 그대로)
    const den = xs.length + drp.filter(s => banOf_(s) === b).length, ok = xs.filter(r => S.m[r[0]] === '실시간' || S.m[r[0]] === '보강').length;
    return '<b>' + b + '</b> · 출석 ' + ok + '/' + den + '명' + (den ? ' <b>' + Math.round(ok / den * 100) + '%</b>' : '') + '\n' + ORD.map(st => { const ys = xs.filter(r => (S.m[r[0]] || '') === st); return ys.length ? IC[st] + ' ' + ys.map(r => r[1]).join(' · ') : ''; }).filter(Boolean).join('\n'); }).join('\n┈┈┈┈┈┈┈┈┈┈┈┈\n');
  const dropTxt = drp.length ? '\n\n<b>🚫 탈락</b> (' + drp.length + ') — 결석보고서 없이 누적\n' + drp.map(s => s['이름'] + ' ' + md_(String(s['탈락일']).slice(0, 10))).join(' · ') : '';
  const abDone = a => a && (a['상태'] === '작성 완료' || a['상태'] === '면제');   // 면제 = 결석보고서를 쓰지 않아도 되는 결석 (사유만 남김)
  const absR = S.ros.filter(r => S.m[r[0]] === '결석' && !dropAll[r[0]]), okN = absR.filter(r => abDone(ab[r[0]])).length;
  const absTxt = absR.map(r => { const a = ab[r[0]] || {}; if (a['상태'] === '면제') return '🆗 ' + r[1] + ' — 보고서 면제' + (a['결석사유'] ? ' (' + a['결석사유'] + ')' : ''); const ok = a['상태'] === '작성 완료', why = a['결석사유'] || (pc[r[0]] || {})['사유'] || '';
    return (ok ? '✅ ' : '✍ ') + r[1] + ' — ' + (ok ? (why || '사유 없음') + (a['선보강'] === '진행함' ? ' · 선보강 완료' : a['보강일시'] ? ' · 보강 ' + String(a['보강일시']).slice(5, 16).replace('-', '/') : ' · 보강 미정') : '미제출' + (why ? ' (' + why + ')' : '') + ' · 담당 ' + (r[3] || '미정')); }).join('\n');
  const bar = attBar_([[live + mk, '🟩'], [ab0, '🟥'], [none, '⬜'], [drp.length, '⬛']], n);
  const LS = lessonOf_(c, d);
  const text = '📊 <b>' + c + ' · ' + md_(d) + ' 출석 보고</b>\n📖 ' + (LS.title ? LS.title : LS.course + ' · 수업 과 미입력') + '\n' + bar + '\n재적 ' + n + '명' + (drp.length ? '(탈락 ' + drp.length + ' 포함)' : '') + ' · 출석 ' + (live + mk) + '명 (' + Math.round((live + mk) / n * 100) + '%)\n' + sum +
    '\n\n' + banTxt + dropTxt + (absR.length ? '\n\n<b>결석보고서</b> ' + okN + '/' + absR.length + ' 제출 · 📨 담당 전도사님께 1:1로 요청했어요\n' + absTxt : '') + '\n\n🕘 ' + fmt_(new Date(), 'HH:mm') + ' 기준';
  const pend = absR.filter(r => !abDone(ab[r[0]])), dmOk = r => !!(r[3] && tgPersonId_(r[3]));
  const kb = pend.filter(r => !dmOk(r)).map(r => [{ text: '✍ ' + r[1] + ' 결석보고서 쓰기 · ' + (r[3] || '담당 미정'), url: absFormUrl_(c, d, r[0]) }]);
  const offEv = []; pend.forEach(r => { if (r[3] && !dmOk(r) && offEv.indexOf(r[3]) < 0) offEv.push(r[3]); });
  (await __forEach(offEv, async e => { const b = (await evLinkBtn_(e)); if (b) kb.push([b]); }));
  kb.push([{ text: LS.title ? '📖 수업 과 바꾸기' : '📖 수업 과 고르기', callback_data: 'l:' + k + ':m' }]);
  kb.push([{ text: '✏ 출석 수정', callback_data: 'e:' + k }, { text: '📂 결석보고서 전체', url: SITE_ + '#absrep' }]);
  if (old) { const r = (await tgEdit_(old.chat, old.mid, text, kb)); if (r && (r.ok || /not modified/.test(r.description || ''))) return r; }
  if (editOnly) return null;
  const cfg = attCfg_(); chat = chat || cfg.chat; thread = thread || (cfg.topics || {})[c]; if (!chat) return null;
  const r = (await tgSayT_(chat, thread, text, kb)); if (r && r.ok) P.setProperty(rk, JSON.stringify({ chat: String(chat), mid: r.result.message_id })); return r;
}
/** 최근 2주 일일 출석 보고 메시지를 지금 명단으로 다시 그림 (이미 올라간 것만 고침 · 새로 올리지 않음) */
async function attReportsRefresh_(c) {
  const P = PropertiesService.getScriptProperties(), from = addDays_(fmt_(new Date(), 'yyyy-MM-dd'), -14), pre = 'REPMSG_' + c + '|';
  (await __forEach(P.getKeys().filter(k => k.indexOf(pre) === 0 && k.slice(pre.length) >= from), async k => { const d = k.slice(pre.length);
    try { const o = { t: 'att', c: c, d: d }; shState_(o, tgKey_(o), true); (await attReport_(c, d, '', '', true)); } catch (e) { } }));
}
/** 한눈에 보는 출석 막대 (10칸 · 출석🟩 결석🟥 미체크⬜ 탈락⬛) */
function attBar_(parts, n) {
  if (!n) return ''; const W = 10, raw = parts.map(p => p[0] / n * W), k = raw.map(Math.floor); let left = W - k.reduce((a, b) => a + b, 0);
  raw.map((x, i) => [x - k[i], i]).sort((a, b) => b[0] - a[0]).forEach(x => { if (left > 0 && parts[x[1]][0] > 0) { k[x[1]]++; left--; } });
  parts.forEach((p, i) => { if (p[0] > 0 && !k[i]) { const j = k.indexOf(Math.max(...k)); if (k[j] > 1) { k[j]--; k[i] = 1; } } });
  return parts.map((p, i) => p[1].repeat(k[i])).join('');
}
/** 수업 전날 저녁 알림: 담당 전도사님들께 「내일 수업 — 연락 돌려 주세요」 + 지금 확인표 열기 버튼 */
async function preRemind_(chat, thread, c, d, pre) {
  const ros = rosterOn_(c, d); if (!ros.length) return null;
  const evs = []; ros.forEach(s => { const e = s['담당전도사'] || ''; if (e && evs.indexOf(e) < 0) evs.push(e); });
  const k = tgKey_({ t: 'preq', c: c, d: d });
  return (await tgSayT_(chat, thread, '📞 <b>내일 ' + md_(d) + ' ' + c + ' 수업</b>이 있어요\n' + (evs.length ? evs.map(tgMention_).join(' · ') + ' 전도사님, ' : '') + '담당 수강생 ' + ros.length + '명에게 참석 여부 연락 부탁드려요.\n' + (pre < 24 ? pre + '시에 참석 확인표가 올라와요. 먼저 끝났으면 아래 버튼으로 지금 열어서 바로 눌러도 돼요.' : '아래 버튼으로 확인표를 열어 결과를 눌러 주세요.'),
    [[{ text: '📋 참석 확인표 지금 열기', callback_data: 'q:' + k }]]));
}
/** 참석 확인표를 미리 올렸으면 그날 밤 자동 게시는 건너뜀 */
function preMarkPosted_(c, d) { const P = PropertiesService.getScriptProperties(); let done = {}; try { done = JSON.parse(P.getProperty('ATT_DONE') || '{}'); } catch (e) { } done['p|' + c] = addDays_(d, -1); P.setProperty('ATT_DONE', JSON.stringify(done)); }
async function attPost_(c, d, kind) {
  const cfg = attCfg_(), th = (cfg.topics || {})[c]; if (!cfg.chat || !th) throw new Error(c + ' 출석 주제방이 연결되지 않았어요.');
  const s = kind === 'pre' ? preSheet_(c, d) : attSheet_(c, d); return (await tgSayT_(cfg.chat, th, s.text, s.kb));
}
/** 결석보고서 */
const ABS_REASONS_ = ['몸이 아파서', '일·직장', '가정 일', '개인 일정', '연락 안 됨'], ABS_WHO_ = ['담당 전도사', '교사', '인도자', '섬김이'];
/** 결석보고서 한 화면 입력폼 — 텔레그램 버튼을 누르면 폼이 열리고 제출하면 끝 (로그인 없이 보고서마다 따로 만든 링크로만) */
function absFormSalt_() { const P = PropertiesService.getScriptProperties(); let x = P.getProperty('ABSFORM_SALT'); if (!x) { x = Utilities.getUuid().replace(/-/g, ''); P.setProperty('ABSFORM_SALT', x); } return x; }
function absFormUrl_(c, d, sid) { return SITE_ + 'absform.html?k=' + tgKey_({ t: 'af', c: String(c), d: String(d).slice(0, 10), sid: String(sid), x: absFormSalt_() }); }
const ABS_CARE_ = ['주 1회 안부 연락', '다음 수업 전 연락', '심방', '담당 교사와 같이 챙김'];
async function absForm_(req) {
  const o = tgKeyGet_(String(req.k || '')); if (!o || o.t !== 'af' || o.x !== absFormSalt_()) return { ok: false, error: '링크가 맞지 않아요. 출석방에서 다시 눌러 주세요.' };
  (await ensureSchema_());
  const id = o.c + '|' + o.d + '|' + o.sid, s0 = readTable_('student').find(x => String(x['수강생ID']) === o.sid); if (!s0) return { ok: false, error: '수강생을 찾지 못했어요.' };
  const at = readTable_('attend').find(r => String(r['기수명']) === o.c && String(r['날짜']).slice(0, 10) === o.d && String(r['수강생ID']) === o.sid);
  const ab = readTable_('absrep').find(r => String(r['보고ID']) === id) || {}, pc = readTable_('prechk').find(r => String(r['확인ID']) === id) || {};
  if (!req.save) {
    const v = { reason: ab['결석사유'] || pc['사유'] || '', who: ab['연락한사람'] || pc['확인자'] || '', pre: ab['선보강'] || '', sch: ab['보강일정'] || '', when: String(ab['보강일시'] || '').slice(0, 16), plan: ab['미정시계획'] || '', care: ab['돌봄계획'] || '' };
    return { ok: true, name: s0['이름'], c: o.c, d: o.d, ev: s0['담당전도사'] || '', ban: banOf_(s0), status: dropped_(s0) ? '탈락' : ab['상태'] || '', absent: !at || at['출석'] === '결석', att: at ? at['출석'] : '', by: ab['작성자'] || '', at: ab['작성일시'] || '', v: v, opts: { reason: ABS_REASONS_.filter(x => x !== '연락 안 됨'), who: ABS_WHO_, care: ABS_CARE_ } };
  }
  if (dropped_(s0)) return { ok: false, error: '탈락 처리된 수강생이라 결석보고서를 쓰지 않아도 돼요.' };
  if (at && at['출석'] !== '결석') return { ok: false, error: '이 수강생은 지금 「' + at['출석'] + '」(으)로 체크되어 있어 결석보고서가 필요 없어요.' };
  const v = req.v || {}, t = k => String(v[k] || '').trim().slice(0, 300);
  const w = { reason: t('reason'), who: t('who'), pre: t('pre') === '진행함' ? '진행함' : '미진행', sch: '', when: '', plan: '', care: t('care') };
  if (!w.reason) return { ok: false, error: '결석 사유를 골라 주세요.' };
  if (!t('pre')) return { ok: false, error: '선보강을 했는지 골라 주세요.' };
  if (w.pre === '미진행') {
    if (/^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}/.test(t('when'))) { w.sch = '잡혔어요'; w.when = t('when').replace('T', ' ').slice(0, 16); }
    else { w.sch = '아직 안 잡혔어요'; w.plan = t('plan'); if (!w.plan) return { ok: false, error: '보강 날짜를 고르거나, 아직 미정이면 계획을 적어 주세요.' }; }
  }
  if (!w.care) return { ok: false, error: '이후 돌봄 계획을 골라 주세요.' };
  if (!w.who) w.who = '담당 전도사';
  (await absSave_({ c: o.c, d: o.d, sid: o.sid, name: s0['이름'], ev: s0['담당전도사'] || '', by: t('by') || s0['담당전도사'] || '작성자', v: w }));
  return { ok: true, saved: true };
}
/** 결석 → 담당 전도사님께 1:1로 결석보고서 요청 (단체방에는 올리지 않음) · 텔레그램을 아직 모르면 일일 보고서의 버튼으로 */
function tgPersonId_(ev) { if (!ev) return ''; let m = {}; try { m = JSON.parse(PropertiesService.getScriptProperties().getProperty('TG_PEOPLE') || '{}'); } catch (e) { } const x = m[ev] || {}; return Object.keys(x).sort((a, b) => x[b] - x[a])[0] || ''; }
/** 전도사님 ↔ 텔레그램 1:1 연결: 링크를 누르고 「시작」만 누르면 연결 (이름을 맞출 필요 없음) */
function tgPeopleSet_(ev, uid) { const P = PropertiesService.getScriptProperties(); let m = {}; try { m = JSON.parse(P.getProperty('TG_PEOPLE') || '{}'); } catch (e) { } Object.keys(m).forEach(e => { if (e !== ev && m[e] && m[e][uid]) { delete m[e][uid]; if (!Object.keys(m[e]).length) delete m[e]; } }); m[ev] = { [uid]: 1000 }; P.setProperty('TG_PEOPLE', JSON.stringify(m)); }
function tgPeopleDrop_(ev) { const P = PropertiesService.getScriptProperties(); let m = {}; try { m = JSON.parse(P.getProperty('TG_PEOPLE') || '{}'); } catch (e) { } delete m[ev]; P.setProperty('TG_PEOPLE', JSON.stringify(m)); }
/** 전도사님께 1:1로 보냄 — 봇을 차단했거나 대화를 지웠으면 연결을 풀고 신학부장님께 알림 */
async function evSay_(ev, text, kb) {
  const uid = tgPersonId_(ev); if (!uid) return null;
  const r = (await tgSayT_(uid, '', text, kb));
  if (r && r.ok) return r;
  if (r && /403|blocked|chat not found|deactivated|kicked/i.test(String(r.description || ''))) (await evBlocked_(ev));
  return null;
}
async function evBlocked_(ev) {
  tgPeopleDrop_(ev);
  const st = settings_(), P = PropertiesService.getScriptProperties(), k = 'BLK_' + ev, today = fmt_(new Date(), 'yyyy-MM-dd');
  if (P.getProperty(k) === today) return; P.setProperty(k, today);
  if (st.tg && st.tg.adminChat) (await tgSay_(st.tg.adminChat, '🚫 <b>' + ev + '</b> 전도사님이 봇을 차단했거나 1:1 대화를 지웠어요.\n결석보고서 요청을 1:1로 보낼 수 없어서 연결을 풀었어요. 이제 출석방 일일 보고서에 그분 보고서 쓰기 버튼이 보여요.\n다시 받으려면 그분이 봇 1:1에서 「시작」(/start)만 누르면 돼요.'));
}
/** 텔레그램이 알려 주는 1:1 차단 (my_chat_member) */
async function evBlockUpdate_(m) {
  if (!m || !m.chat || m.chat.type !== 'private' || !m.from) return;
  const uid = String(m.from.id), stt = (m.new_chat_member || {}).status; let map = {}; try { map = JSON.parse(PropertiesService.getScriptProperties().getProperty('TG_PEOPLE') || '{}'); } catch (e) { }
  const evs = Object.keys(map).filter(e => tgPersonId_(e) === uid);
  if (stt === 'kicked') { (await __forEach(evs, async e => { (await evBlocked_(e)); })); }
}
async function evLinkBtn_(ev) { if (!(await botUser_())) return null; return { text: '🔗 ' + ev + ' 전도사님 1:1 연결', url: (await startUrl_('e_' + tgKey_({ t: 'ev', ev: ev }))) }; }
/** 진행 중인 기수의 담당 전도사님 목록 */
function liveEvs_() {
  const live = {}; readTable_('cohort').forEach(c => { if (String(c['상태'] || '') !== '종강' && String(c['상태'] || '') !== '수료') live[String(c['기수명'])] = 1; });
  const evs = []; readTable_('student').forEach(s => { const e = String(s['담당전도사'] || '').trim(); if (e && live[String(s['기수명'])] && !s['탈락일'] && !s['보관일'] && evs.indexOf(e) < 0) evs.push(e); });
  // 조직도의 전도사님(후보생 포함)은 맡은 수강생이 아직 없어도(개강 전 기수 등) 연결 대상
  readTable_('staff').forEach(x => { const e = String(x['이름'] || '').trim(); if (e && String(x['상태'] || '활동') !== '종료' && /전도사/.test(String(x['직책'] || '')) && evs.indexOf(e) < 0) evs.push(e); });
  return evs.sort();
}
async function evLinkBoard_(chat, thread) {
  const evs = liveEvs_(), off = evs.filter(e => !tgPersonId_(e)), kb = [];
  (await __forEach(off, async e => { const b = (await evLinkBtn_(e)); if (b) kb.push([b]); }));
  return (await tgSayT_(chat, thread, '📨 <b>결석보고서는 담당 전도사님께 1:1로 보내요</b>\n' + evs.map(e => (tgPersonId_(e) ? '✅ ' : '⬜ ') + e).join('\n') + (off.length ? '\n\n⬜ 표시된 전도사님은 아래 본인 이름 버튼 → 봇 화면에서 「시작」 한 번만 누르면 연결돼요.' : '\n\n모두 연결돼 있어요 👍'), kb));
}
async function absPrompt_(chat, thread, c, d, s, pre) {
  const uid = tgPersonId_(s['담당전도사']); if (!uid || !(await botUser_())) return null;
  const k = tgKey_({ t: 'abs', c: c, d: d }), r = (await evSay_(s['담당전도사'], '❌ <b>' + s['이름'] + '</b> 결석 · ' + c + ' ' + md_(d) + (pre && pre['사유'] ? '\n(어제 확인: ' + pre['사유'] + ')' : '') + '\n→ 결석보고서를 써 주세요', [[{ text: '✍ 결석보고서 쓰기', url: absFormUrl_(c, d, s['수강생ID']) }]]));
  try { if (r) PropertiesService.getScriptProperties().setProperty('ABSMSG_' + c + '|' + d + '|' + s['수강생ID'], JSON.stringify({ chat: String(uid), mid: r.result.message_id })); } catch (e) { }
  return r;
}
/** 🩺 시스템 점검 — 데이터 · 기수 설정 · 텔레그램 · 자동 작업을 한 번에 확인 (읽기만 함 · 아무것도 바꾸지 않음) */
async function healthCheck_() {
  const out = [], add = (lv, area, title, detail, list, fix) => out.push({ lv: lv, area: area, title: title, detail: detail || '', list: (list || []).slice(0, 30), n: (list || []).length, fix: fix || '' });
  const D10 = v => String(v || '').slice(0, 10), today = fmt_(new Date(), 'yyyy-MM-dd'), P = PropertiesService.getScriptProperties(), st = settings_(), cfg = attCfg_(st);
  const cos = readTable_('cohort'), stu = readTable_('student').filter(s => !s['보관일']), att = readTable_('attend'), ses = readTable_('session'), ab = readTable_('absrep');
  const S = {}; readTable_('student').forEach(s => S[String(s['수강생ID'])] = s);
  const live = cos.filter(c => c['상태'] !== '종강'), liveN = live.map(c => String(c['기수명']));
  const nm = s => s ? s['이름'] + '(' + s['기수명'] + ')' : '';
  // ── 출석부
  const seen = {}, dup = [], orphan = [], wrongCo = [], badVal = [], after = [];
  att.forEach(r => { const d = D10(r['날짜']), k = r['기수명'] + '|' + d + '|' + r['수강생ID'], s = S[String(r['수강생ID'])];
    if (seen[k]) dup.push(r['이름'] + ' ' + r['기수명'] + ' ' + d); seen[k] = 1;
    if (!s) orphan.push((r['이름'] || r['수강생ID']) + ' ' + r['기수명'] + ' ' + d);
    else { if (String(s['기수명']) !== String(r['기수명'])) wrongCo.push(r['이름'] + ' — 출석은 ' + r['기수명'] + ', 명단은 ' + s['기수명']);
      if (s['탈락일'] && d > D10(s['탈락일'])) after.push(nm(s) + ' 탈락(' + D10(s['탈락일']) + ') 뒤 ' + d + ' ' + r['출석']);
      if (s['유급일'] && d >= D10(s['유급일'])) after.push(nm(s) + ' 유급(' + D10(s['유급일']) + ') 뒤 ' + d + ' ' + r['출석']); }
    if (['실시간', '보강', '결석'].indexOf(r['출석']) < 0) badVal.push(r['이름'] + ' ' + d + ' 「' + r['출석'] + '」'); });
  dup.length ? add('bad', '출석부', '같은 날 출석이 두 번 기록된 사람', '출석률이 틀어져요.', dup, '출석부에서 그 날짜를 열어 한 번만 남기세요') : add('ok', '출석부', '출석 중복 없음');
  orphan.length ? add('bad', '출석부', '명단에 없는 사람의 출석 기록', '수강생을 지웠는데 출석만 남은 경우예요.', orphan, '휴지통에서 되살리거나 출석 기록을 지우세요') : add('ok', '출석부', '출석 기록이 모두 명단과 맞음');
  if (wrongCo.length) add('bad', '출석부', '다른 기수 이름으로 들어간 출석', '', wrongCo, '수강생의 기수명을 확인하세요');
  if (badVal.length) add('bad', '출석부', '출석 값이 실시간·보강·결석이 아님', '', badVal, '시트에서 직접 고친 값인지 확인하세요');
  if (after.length) add('warn', '출석부', '탈락·유급한 뒤에도 출석이 있는 사람', '탈락일·유급일이 실제보다 빠르게 적혔을 수 있어요.', after, '수강생 화면에서 날짜를 확인하세요');
  const sd = {}, sdup = []; ses.forEach(r => { if (String(r['구분'] || '') === '행사' || Number(r['회차']) > 1000) return; const k = r['기수명'] + '|' + D10(r['날짜']); if (sd[k]) sdup.push(r['기수명'] + ' ' + D10(r['날짜']) + ' (' + sd[k] + '회차·' + r['회차'] + '회차)'); sd[k] = r['회차']; });
  if (sdup.length) add('warn', '진도', '같은 날짜에 회차가 두 개', '', sdup, '진도표에서 하나를 지우거나 날짜를 고치세요');
  const noSes = {}; Object.keys(seen).forEach(k => { const p = k.split('|'); if (Number(p[1].slice(0, 4)) && !sd[p[0] + '|' + p[1]] && !att.some(r => r['기수명'] === p[0] && D10(r['날짜']) === p[1] && Number(r['회차']) > 1000)) noSes[p[0] + ' ' + p[1]] = 1; });
  if (Object.keys(noSes).length) add('warn', '진도', '출석은 있는데 회차(진도)가 없는 날', '', Object.keys(noSes), '출석부에서 그 날을 다시 저장하면 회차가 생겨요');
  // ── 지난 수업 출석 미입력 (최근 14일 · 개강 후 · 수업 요일)
  const miss = []; live.forEach(c => { const n = String(c['기수명']), st0 = D10(c['개강일']), days = classDays_(c); if (!st0 || !days.length) return;
    for (let i = 1; i <= 14; i++) { const d = addDays_(today, -i); if (d < st0) break; if (days.indexOf(WD_[new Date(d + 'T00:00:00').getDay()]) < 0) continue;
      const hol = ses.some(r => String(r['기수명']) === n && D10(r['날짜']) === d && /휴강/.test(String(r['상태'] || '') + String(r['구분'] || '') + String(r['진도내용'] || '')));
      if (!hol && !att.some(r => String(r['기수명']) === n && D10(r['날짜']) === d)) miss.push(n + ' ' + d + '(' + WD_[new Date(d + 'T00:00:00').getDay()] + ')'); } });
  miss.length ? add('warn', '출석부', '최근 2주 수업 날인데 출석이 비어 있음', '휴강이었다면 진도표에 「휴강」으로 적어 두면 여기서 빠져요.', miss, '출석부·텔레그램 출석방에서 체크하세요') : add('ok', '출석부', '최근 2주 수업 출석 모두 입력됨');
  // ── 결석보고서
  const am = {}; att.forEach(r => am[r['기수명'] + '|' + D10(r['날짜']) + '|' + r['수강생ID']] = r['출석']);
  const abBad = [], abOld = [];
  ab.forEach(r => { const k = r['기수명'] + '|' + D10(r['날짜']) + '|' + r['수강생ID'], s = S[String(r['수강생ID'])];
    if ((r['상태'] === '미작성' || r['상태'] === '작성 완료') && am[k] && am[k] !== '결석') abBad.push(r['이름'] + ' ' + D10(r['날짜']) + ' — 지금 「' + am[k] + '」');
    if (r['상태'] === '미작성' && !(s && (s['탈락일'] || s['유급일'])) && liveN.indexOf(String(r['기수명'])) >= 0 && D10(r['날짜']) <= addDays_(today, -3)) abOld.push(r['이름'] + ' ' + D10(r['날짜']) + ' · ' + (r['담당전도사'] || '담당 미정')); });
  if (abBad.length) add('warn', '결석보고서', '출석으로 바뀌었는데 결석보고서가 남아 있음', '', abBad, '결석 보고서 화면에서 확인하세요');
  abOld.length ? add('warn', '결석보고서', '3일 넘게 안 쓴 결석보고서', '', abOld, '담당 전도사님께 한 번 더 말씀해 주세요') : add('ok', '결석보고서', '오래 밀린 결석보고서 없음');
  // ── 수강생
  const noEv = [], noRsn = [], order = [], dupNm = [], mv = [], nmSeen = {};
  stu.forEach(s => { const on = liveN.indexOf(String(s['기수명'])) >= 0;
    if (on && !s['담당전도사'] && !s['탈락일'] && !s['유급일']) noEv.push(nm(s));
    if (s['탈락일'] && !s['탈락사유']) noRsn.push(nm(s));
    const seq = [['입고일', '입고'], ['센터등록일', '등록'], ['중등진급일', '중등'], ['고등진급일', '고등'], ['입교일', '입교']].filter(x => s[x[0]]);
    for (let i = 1; i < seq.length; i++) if (D10(s[seq[i][0]]) < D10(s[seq[i - 1][0]])) { order.push(nm(s) + ' ' + seq[i][1] + '이 ' + seq[i - 1][1] + '보다 빠름'); break; }
    const k = s['기수명'] + '|' + s['이름']; if (nmSeen[k]) dupNm.push(nm(s)); nmSeen[k] = 1;
    if (s['유급일'] && !stu.some(x => String(x['기수명']) === String(s['유급기수']) && String(x['이전기수']) === String(s['기수명']) && x['이름'] === s['이름'])) mv.push(nm(s) + ' → ' + s['유급기수']); });
  noEv.length ? add('warn', '수강생', '담당 전도사가 비어 있는 수강생', '출석방·결석보고서가 「담당 미정」으로 가요.', noEv, '수강생 화면에서 담당 전도사를 적어 주세요') : add('ok', '수강생', '진행 중 기수 수강생 모두 담당 전도사 있음');
  if (noRsn.length) add('warn', '수강생', '탈락 사유가 비어 있는 탈락자', '탈락 분석에 「미입력」으로 잡혀요.', noRsn, '수강생 화면에서 사유를 골라 주세요');
  if (order.length) add('warn', '수강생', '단계 날짜 순서가 거꾸로', '', order, '수강생 화면에서 날짜를 확인하세요');
  if (dupNm.length) add('warn', '수강생', '같은 기수에 같은 이름이 두 명', '동명이인이 아니라면 중복 등록이에요.', dupNm, '하나를 휴지통으로 옮기세요');
  if (mv.length) add('bad', '수강생', '유급했는데 새 기수에 기록이 없음', '분모가 한쪽에서만 빠져요.', mv, '수강생 화면에서 「유급 취소」 후 다시 유급하세요');
  // ── 기수 설정
  const coBad = [], noTopic = [];
  live.forEach(c => { const n = String(c['기수명']); if (!c['개강일']) coBad.push(n + ' 개강일 없음'); if (!classDays_(c).length) coBad.push(n + ' 수업 요일 없음');
    if (cfg.chat && (cfg.topics || {})[n] === undefined) noTopic.push(n);
    const own = stu.filter(s => String(s['기수명']) === n && !s['이전기수']).length, inN = Number(c['(수동)입고수']) || 0; if (inN && own > inN) coBad.push(n + ' 명단 ' + own + '명 > 입고수 ' + inN + '명'); });
  coBad.length ? add('warn', '기수', '기수 정보가 빠지거나 맞지 않음', '', coBad, '기수 관리 · 결석 보고서 ⚙에서 채워 주세요') : add('ok', '기수', '진행 중 기수 정보 정상');
  if (noTopic.length) add('warn', '텔레그램', '출석방 주제방이 없는 진행 중 기수', '', noTopic, '결석 보고서 ⚙ → 「주제방 만들기」');
  // ── 텔레그램 · 자동 작업
  const T = st.tg || {};
  if (!T.token) add('bad', '텔레그램', '봇 토큰이 없음', '텔레그램 알림이 모두 멈춰요.', [], '설정 → 텔레그램 알림');
  else {
    if (!T.adminChat) add('warn', '텔레그램', '신학부장 1:1 채팅이 연결되지 않음', '밤·주간 요약이 갈 곳이 없어요.', [], '봇에게 /start 를 보내고 설정에 관리자 채팅 ID를 넣으세요');
    let w = null; try { w = ((await tgApi_('getWebhookInfo', {})) || {}).result; } catch (e) { }
    if (!w) add('warn', '텔레그램', '봇 상태를 확인하지 못함', '', [], '잠시 뒤 다시 점검하세요');
    else { const errAt = w.last_error_date ? new Date(w.last_error_date * 1000) : null, recent = errAt && (Date.now() - errAt.getTime()) < 864e5;
      if (P.getProperty('TG_HOOK') && !w.url) add('bad', '텔레그램', '웹훅이 꺼져 있음', '버튼 응답이 5분씩 늦어질 수 있어요.', [], '저에게 말씀해 주세요 (웹훅 다시 켜기)');
      else if (Number(w.pending_update_count) > 5) add('warn', '텔레그램', '처리 못 한 텔레그램 메시지 ' + w.pending_update_count + '건', '', [], '잠시 뒤 다시 점검하세요');
      else if (recent) add('warn', '텔레그램', '최근 24시간 안에 웹훅 오류', String(w.last_error_message || ''), [fmt_(errAt, 'MM/dd HH:mm')], '계속 나오면 저에게 말씀해 주세요');
      else add('ok', '텔레그램', '봇·웹훅 정상'); }
  }
  const evs = []; stu.forEach(s => { if (liveN.indexOf(String(s['기수명'])) >= 0 && s['담당전도사'] && !s['탈락일'] && !s['유급일'] && evs.indexOf(s['담당전도사']) < 0) evs.push(String(s['담당전도사'])); });
  const noDm = evs.filter(e => !tgPersonId_(e));
  noDm.length ? add('warn', '텔레그램', '1:1 알림이 안 가는 전도사님 ' + noDm.length + '명', '결석보고서 요청·결석 위험 알림이 1:1로 못 가요. 출석방에 「/연결」을 보내면 이름 버튼이 나와요 — 본인이 누르고 「시작」만 누르면 연결돼요.', noDm, '') : add('ok', '텔레그램', '담당 전도사님 모두 1:1 연결됨');
  let trg = []; try { trg = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction()); } catch (e) { trg = ['dailyJob', 'tgPoll']; }
  const needT = ['dailyJob', 'tgPoll'].filter(f => trg.indexOf(f) < 0);
  needT.length ? add('bad', '자동 작업', '자동 작업(트리거)이 빠져 있음', '매일 보고·출석표 자동 게시가 멈춰요.', needT, '저에게 말씀해 주세요 (setup 다시 실행)') : add('ok', '자동 작업', '자동 작업 정상 (' + trg.join(', ') + ')');
  let bytes = 0; const props = P.getProperties(); Object.keys(props).forEach(k => bytes += k.length + String(props[k]).length);
  bytes > 350000 ? add('warn', '자동 작업', '설정 저장 공간 ' + Math.round(bytes / 5000) + '% 사용', '꽉 차면 설정 저장이 안 돼요.', [], '저에게 말씀해 주세요 (오래된 기록 정리)') : add('ok', '자동 작업', '설정 저장 공간 여유 (' + Math.round(bytes / 5000) + '%)');
  if (P.getProperty('SCHEMA_V') !== SCHEMA_VERSION) add('warn', '자동 작업', '시트 구조가 최신이 아님', '', [], '사이트를 새로고침하면 자동으로 맞춰져요');
  const rank = { bad: 0, warn: 1, ok: 2 }; out.sort((a, b) => rank[a.lv] - rank[b.lv]);
  return { items: out, at: fmt_(new Date(), 'yyyy-MM-dd HH:mm'), bad: out.filter(x => x.lv === 'bad').length, warn: out.filter(x => x.lv === 'warn').length };
}
/** 텔레그램에서 바로 탈락 처리 (밤·주간 요약의 버튼 → 사유 고르기) · 신학부장(관리자)만 */
async function dropFlow_(st, cq, chat, msg, from, o) {
  if (tgRole_(st, from.id) !== 'admin') { (await cbAnswer_(cq, { text: '탈락 처리는 신학부장(관리자)만 할 수 있어요.', show_alert: true })); return true; }
  if (o.t === 'xc') { (await cbAnswer_(cq)); (await tgEdit_(chat, msg.message_id, '탈락 처리를 취소했어요.')); return true; }
  const s = readTable_('student').find(x => String(x['수강생ID']) === String(o.sid)), today = fmt_(new Date(), 'yyyy-MM-dd');
  if (!s) { (await cbAnswer_(cq, { text: '수강생을 찾지 못했어요.', show_alert: true })); return true; }
  if (o.t === 'xd') {
    (await cbAnswer_(cq));
    if (dropped_(s)) { (await tgSay_(chat, s['이름'] + ' 님은 이미 ' + md_(String(s['탈락일']).slice(0, 10)) + '에 탈락 처리되어 있어요.')); return true; }
    const rk = absRecs_(s['기수명'], o.sid), ab = rk.filter(r => r['출석'] === '결석').length;
    const rs0 = (readLists_()['탈락사유'] || []).map(String).filter(Boolean), kb = (rs0.length ? rs0 : ['수강 의지 없음', '수강 환경 어려움', '기타']).map(r => [{ text: r, callback_data: 'x:' + tgKey_({ t: 'xr', sid: String(o.sid), r: r }) }]);
    kb.push([{ text: '취소', callback_data: 'x:' + tgKey_({ t: 'xc' }) }]);
    (await tgSay_(chat, '🚫 <b>' + s['이름'] + '</b> 탈락 처리\n' + s['기수명'] + ' · 담당 ' + (s['담당전도사'] || '미정') + ' · 결석 ' + ab + '회 / 수업 ' + rk.length + '회\n\n사유를 고르면 오늘(' + md_(today) + ') 날짜로 탈락 처리돼요.\n출석 보고의 분모에는 그대로 남고, 결석보고서는 더 받지 않아요.', kb));
    return true;
  }
  if (o.t === 'xr') {
    (await cbAnswer_(cq, { text: '탈락 처리했어요' }));
    if (!dropped_(s)) { (await ACTIONS.upsert({ table: 'student', rows: [{ '수강생ID': String(o.sid), '기수명': s['기수명'], '탈락일': today, '탈락사유': o.r }] })); bumpCache_(); }
    (await tgEdit_(chat, msg.message_id, '🚫 <b>' + s['이름'] + '</b> 탈락 처리했어요\n' + s['기수명'] + ' · ' + o.r + ' · ' + md_(today) + '\n되돌리려면 운영센터 수강생 화면에서 탈락일을 지우면 돼요.', [[{ text: '🌐 수강생 화면', url: SITE_ + '#students' }]]));
    return true;
  }
  (await cbAnswer_(cq)); return true;
}
const riskKb_ = risk => risk.slice(0, 8).map(x => [{ text: '🚫 ' + x.name + ' 탈락 처리', callback_data: 'x:' + tgKey_({ t: 'xd', sid: String(x.sid) }) }]);
/** 결석 위험에 새로 들어가면 담당 전도사님께 1:1로 한 번 알림 (위험이 풀렸다가 다시 들어가면 또 알림) */
async function absRiskDM_(c, s) {
  if (!s || dropped_(s) || s['입교일']) return;
  const cfg = attCfg_(), recs = absRecs_(c, s['수강생ID']); if (!recs.length) return;
  const now = absRiskOf_(recs, cfg), before = absRiskOf_(recs.slice(0, -1), cfg); if (!now || before) return;
  const P = PropertiesService.getScriptProperties(), k = 'RISK_' + c + '|' + s['수강생ID'], d = String(recs[recs.length - 1]['날짜']).slice(0, 10); if (P.getProperty(k) === d) return;
  P.setProperty(k, d); if (!tgPersonId_(s['담당전도사'])) return;
  (await evSay_(s['담당전도사'], '⚠ <b>' + s['이름'] + '</b> 결석 위험 · ' + now.why + ' · ' + c + '\n이번 주 안에 꼭 연락이나 심방으로 챙겨 주세요. 결석이 이어지면 수강을 놓치기 쉬워요.'));
}
/** 결석을 취소하면 출석방의 「결석보고서를 써 주세요」 메시지를 지움 */
async function absPromptDrop_(id) {
  try { const P = PropertiesService.getScriptProperties(), m = JSON.parse(P.getProperty('ABSMSG_' + id) || 'null');
    if (m) { const r = (await tgApi_('deleteMessage', { chat_id: m.chat, message_id: m.mid })); if (!r || !r.ok) (await tgEdit_(m.chat, m.mid, '↩ 결석 취소됨', [])); P.deleteProperty('ABSMSG_' + id); } } catch (e) { }
}
async function absMark_(c, d, s, status) {
  const id = c + '|' + d + '|' + s['수강생ID'], cur = readTable_('absrep').find(r => String(r['보고ID']) === id);
  if (status === '결석') {
    if (cur && cur['상태'] !== '출석으로 바뀜') return null;
    const p = readTable_('prechk').find(r => String(r['확인ID']) === id) || {};
    const row = { '보고ID': id, '기수명': c, '날짜': d, '수강생ID': s['수강생ID'], '이름': s['이름'], '담당전도사': s['담당전도사'] || '', '상태': '미작성' };
    if (p['사유']) { row['결석사유'] = p['사유']; row['연락한사람'] = p['확인자'] || ''; }
    upsertMany_('absrep', [row]); return p;
  }
  if (cur && (cur['상태'] === '미작성' || cur['상태'] === '면제')) removeRow_('absrep', { '보고ID': id });
  else if (cur && cur['상태'] === '작성 완료') upsertMany_('absrep', [{ '보고ID': id, '상태': '출석으로 바뀜' }]);
  (await absPromptDrop_(id));
  return null;
}
function absSteps_(v) {
  const st = [{ k: 'reason', q: '결석 사유는?\n(버튼을 누르거나 직접 써서 보내 주세요)', opts: ABS_REASONS_ }, { k: 'who', q: '연락한 사람은?\n(버튼을 누르거나 이름을 써 주세요)', opts: ABS_WHO_ }, { k: 'pre', q: '선보강을 했나요?', opts: ['진행함', '미진행'], only: true }];
  if (v.pre === '미진행') { st.push({ k: 'sch', q: '보강 일정이 잡혔나요?', opts: ['잡혔어요', '아직 안 잡혔어요'], only: true });
    if (v.sch === '잡혔어요') st.push({ k: 'when', q: '보강은 언제인가요? 날짜와 시간을 써 주세요.\n예: 12/10 19:30 · 12월 10일 오후 7시', when: true });
    if (v.sch === '아직 안 잡혔어요') st.push({ k: 'plan', q: '보강 일정이 안 잡혔다면 어떻게 할 건가요?' }); }
  st.push({ k: 'care', q: '이후 돌봄 계획은?' });
  return st;
}
function parseWhen_(t, d) {
  const m = String(t).match(/(\d{1,2})\s*[\/.\-월]\s*(\d{1,2})\s*일?[^\d]*?(오전|오후|저녁|밤|아침)?\s*(\d{1,2})\s*(?:[:시]\s*(\d{1,2})?)?\s*(분|반)?/); if (!m) return '';
  let h = Number(m[4]), mi = m[6] === '반' ? 30 : Number(m[5] || 0); if (/오후|저녁|밤/.test(m[3] || '') && h < 12) h += 12; if (h > 23 || mi > 59) return '';
  let Y = Number(String(d).slice(0, 4)); if (Number(m[1]) < Number(String(d).slice(5, 7)) - 6) Y++;
  return Y + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2) + ' ' + ('0' + h).slice(-2) + ':' + ('0' + mi).slice(-2);
}
async function absAsk_(chat, thread, uk, s) {
  const P = PropertiesService.getScriptProperties();
  if (s.mode === 'pre') {   // 전날 불참 사유 한 가지만
    P.setProperty(uk, JSON.stringify(Object.assign(s, { t: Date.now() })));
    return (await tgSayT_(chat, thread, '🙅 <b>' + s.name + '</b> 내일(' + md_(s.d) + ') 불참 사유는?\n(버튼을 누르거나 직접 써서 보내 주세요)', ABS_REASONS_.map((o, i) => [{ text: o, callback_data: 'b:' + i }]).concat([[{ text: '✖ 그만', callback_data: 'b:no' }]])));
  }
  const steps = absSteps_(s.v); while (steps[s.i] && s.v[steps[s.i].k]) s.i++;   // 이미 채워진 칸(어제 받은 사유 등)은 건너뜀
  const step = steps[s.i];
  if (!step) {
    P.setProperty(uk, JSON.stringify(Object.assign(s, { t: Date.now() })));
    const v = s.v, L = ['· 결석 사유: <b>' + v.reason + '</b>', '· 연락한 사람: <b>' + v.who + '</b>', '· 선보강: <b>' + v.pre + '</b>'];
    if (v.pre === '미진행') L.push('· 보강 일정: <b>' + (v.sch === '잡혔어요' ? v.when : '미정 — ' + (v.plan || '')) + '</b>');
    L.push('· 돌봄 계획: <b>' + v.care + '</b>');
    return (await tgSayT_(chat, thread, '📝 <b>' + s.name + '</b> 결석보고서 (' + s.c + ' ' + md_(s.d) + ')\n' + L.join('\n') + '\n\n이렇게 저장할까요?', [[{ text: '✅ 저장', callback_data: 'b:ok' }, { text: '↩ 처음부터', callback_data: 'b:re' }, { text: '✖ 그만', callback_data: 'b:no' }]]));
  }
  P.setProperty(uk, JSON.stringify(Object.assign(s, { t: Date.now() })));
  const kb = (step.opts || []).map((o, i) => [{ text: o, callback_data: 'b:' + i }]); kb.push([{ text: '✖ 그만', callback_data: 'b:no' }]);
  return (await tgSayT_(chat, thread, '✍ <b>' + s.name + '</b> 결석보고서 (' + (s.i + 1) + '/' + steps.length + ')\n' + step.q, kb));
}
async function absAnswer_(chat, thread, uk, s, raw, pick) {
  if (s.mode === 'pre') {
    const v = pick !== undefined ? ABS_REASONS_[pick] : String(raw || '').trim(); if (!v) return;
    upsertMany_('prechk', [{ '확인ID': s.c + '|' + s.d + '|' + s.sid, '사유': v }]); bumpCache_();
    PropertiesService.getScriptProperties().deleteProperty(uk);
    return (await tgSayT_(chat, thread, '✅ 저장했어요: <b>' + s.name + '</b> 불참 — ' + v + '\n내일 결석으로 체크되면 결석보고서에 이 사유가 먼저 들어가요.'));
  }
  const steps = absSteps_(s.v), step = steps[s.i]; if (!step) return;
  let v = pick !== undefined ? (step.opts || [])[pick] : String(raw || '').trim();
  if (!v) return (await absAsk_(chat, thread, uk, s));
  if (step.only && step.opts.indexOf(v) < 0) return (await tgSayT_(chat, thread, '아래 버튼에서 골라 주세요.'));
  if (step.when) { const w = parseWhen_(v, s.d); if (!w) return (await tgSayT_(chat, thread, '날짜와 시간을 같이 써 주세요. 예: 12/10 19:30')); v = w; }
  if (step.k === 'who' && v === '담당 전도사') v = '담당 전도사 (' + (s.ev || s.by) + ')';
  s.v[step.k] = v; if (step.k === 'pre' && v === '진행함') { delete s.v.sch; delete s.v.when; delete s.v.plan; } if (step.k === 'sch') { delete s.v.when; delete s.v.plan; }
  s.i++; return (await absAsk_(chat, thread, uk, s));
}
async function absSave_(s) {
  const v = s.v, id = s.c + '|' + s.d + '|' + s.sid, now = fmt_(new Date(), 'yyyy-MM-dd HH:mm');
  (await withLock_(() => {
    upsertMany_('absrep', [{ '보고ID': id, '기수명': s.c, '날짜': s.d, '수강생ID': s.sid, '이름': s.name, '담당전도사': s.ev || '', '결석사유': v.reason, '연락한사람': v.who, '선보강': v.pre, '보강일정': v.pre === '미진행' ? v.sch : '', '보강일시': v.when || '', '미정시계획': v.plan || '', '돌봄계획': v.care, '작성자': s.by, '작성일시': now, '상태': '작성 완료' }]);
    const a = readTable_('attend').find(r => String(r['기수명']) === s.c && String(r['날짜']).slice(0, 10) === s.d && String(r['수강생ID']) === s.sid);
    if (a) upsertMany_('attend', [{ '기록ID': a['기록ID'], '결석사유': v.reason, '연락완료': true, '연락메모': '연락: ' + v.who + ' · 돌봄: ' + v.care + (v.plan ? ' · 보강 계획: ' + v.plan : ''), '보강일': v.when ? v.when.slice(0, 10) : (a['보강일'] || '') }]);
  }));
  bumpCache_();
  // 출석방의 「결석보고서를 써 주세요」 메시지를 「작성 완료」로 바꿈 (방에 새 글을 늘리지 않음)
  try { const P = PropertiesService.getScriptProperties(), m = JSON.parse(P.getProperty('ABSMSG_' + id) || 'null');
    if (P.getProperty('REPMSG_' + s.c + '|' + s.d) && !P.getProperty('REPEDIT_' + s.c + '|' + s.d)) (await attReport_(s.c, s.d));
    const cfg = attCfg_(), th = (cfg.topics || {})[s.c]; if (cfg.chat && th) (await tgSayT_(cfg.chat, th, '✅ ' + s.name + ' 결석보고서 제출 완료 · ' + md_(s.d) + ' · ' + s.by));
    if (m) { (await tgEdit_(m.chat, m.mid, '✅ <b>' + s.name + '</b> 결석보고서 작성 완료 · ' + md_(s.d) + '\n사유 ' + v.reason + ' · ' + (v.pre === '진행함' ? '선보강 완료' : v.when ? '보강 ' + v.when.slice(5).replace('-', '/') : '보강 미정') + ' · 작성 ' + s.by, [])); P.deleteProperty('ABSMSG_' + id); } } catch (e) { }
}
/** 전도사 이름 ↔ 텔레그램 사용자 (보고서·참석 확인을 누른 사람으로 익힘) */
function tgPeopleLearn_(ev, from) { if (!ev || !from || !from.id || !sameName_([from.first_name, from.last_name].filter(Boolean).join(' '), ev)) return; const P = PropertiesService.getScriptProperties(); let m = {}; try { m = JSON.parse(P.getProperty('TG_PEOPLE') || '{}'); } catch (e) { } m[ev] = m[ev] || {}; m[ev][from.id] = (m[ev][from.id] || 0) + 1; P.setProperty('TG_PEOPLE', JSON.stringify(m)); }
function tgMention_(ev) { let m = {}; try { m = JSON.parse(PropertiesService.getScriptProperties().getProperty('TG_PEOPLE') || '{}'); } catch (e) { } const x = m[ev] || {}, id = Object.keys(x).sort((a, b) => x[b] - x[a])[0]; return id ? '<a href="tg://user?id=' + id + '">' + ev + '</a>' : ev; }
const sameName_ = (a, b) => { const n = x => String(x || '').replace(/\s|전도사|님/g, '').split('').sort().join(''); return !!n(a) && n(a) === n(b); };
async function inAttGroup_(cfg, uid) { try { const r = (await tgApi_('getChatMember', { chat_id: cfg.chat, user_id: uid })); return !!(r && r.ok && ['creator', 'administrator', 'member', 'restricted'].indexOf(r.result.status) >= 0); } catch (e) { return false; } }
async function cbAnswer_(cq, o) { (await tgApi_('answerCallbackQuery', Object.assign({ callback_query_id: cq.id }, o || {}))); }
/** 단체방 출석 주제방 · 1:1 결석보고서 처리. 처리했으면 true */
async function attHandle_(u, st, msg, chat, isGroup) {
  const cfg = attCfg_(st), cq = u.callback_query, from = (u.message && u.message.from) || (cq && cq.from) || {}, by = [from.first_name, from.last_name].filter(Boolean).join(' ') || '이름 없음';
  const thread = msg.message_thread_id || '', text = u.message ? String(u.message.text || '').trim().replace(/^(\/\S+?)@\w+/, '$1') : '', data = cq ? String(cq.data || '') : '';
  const inAtt = isGroup && String(chat) === String(cfg.chat), mine = /^([apbrqef]:|n$)/.test(data);
  if (cq && mine && !inAtt && !/^b:/.test(data)) { (await cbAnswer_(cq)); return true; }
  if (data === 'n') { (await cbAnswer_(cq)); return true; }
  if (u.message && !u.edited && text && text.charAt(0) !== '/' && from.id) {   // 특강·기타·행사 제목 답장
    let pin = null; try { pin = JSON.parse(CacheService.getScriptCache().get('LESIN_' + chat + '_' + from.id) || 'null'); } catch (e) { }
    const rt = u.message.reply_to_message, rid = rt ? Number(rt.message_id) : 0;
    if (pin && (rid === Number(pin.q) || (!isGroup && !rid) || (isGroup && !pin.q && String(thread) === String(pin.th || '')))) {
      const o = tgKeyGet_(pin.k); CacheService.getScriptCache().remove('LESIN_' + chat + '_' + from.id);
      if (o && o.t === 'att') {
        const t = String(text).replace(/\s+/g, ' ').trim().slice(0, 60), title = pin.kind + ' · ' + t;
        (await withLock_(() => lessonSet_(o.c, o.d, title)));
        (await lesBack_(o, pin.k, chat, pin.mid, true));
        for (const id of [pin.q, u.message.message_id]) { if (id) { try { (await tgApi_('deleteMessage', { chat_id: String(chat), message_id: id })); } catch (e) { } } }   // 단체방 조용히: 묻고 답한 메시지는 지움
        return true;
      }
    }
  }
  if (cq && /^x:/.test(data)) return (await dropFlow_(st, cq, chat, msg, from, tgKeyGet_(data.slice(2)) || {}));
  // 주제방 연결: 「/기수 26-2기」 (관리자만)
  const lk = text.match(/^\/기수(?:연결)?\s+(.+)$/);
  if (isGroup && lk && thread) {
    if (tgRole_(st, from.id) !== 'admin') { (await tgSayT_(chat, thread, '주제방 연결은 관리자만 할 수 있어요. (봇과 1:1 채팅을 관리자 계정에 연결해 주세요)')); return true; }
    const c = readTable_('cohort').map(r => String(r['기수명'])).find(n => n === lk[1].trim()); if (!c) { (await tgSayT_(chat, thread, '「' + lk[1].trim() + '」 기수를 찾지 못했어요. 운영센터의 기수명과 똑같이 써 주세요.')); return true; }
    cfg.chat = String(chat); cfg.topics = Object.assign({}, cfg.topics, { [c]: Number(thread) }); attCfgSave_(cfg);
    const co = readTable_('cohort').find(r => String(r['기수명']) === c), days = classDays_(co);
    (await tgSayT_(chat, thread, '✅ 이 주제방을 <b>' + c + '</b> 출석방으로 연결했어요.\n수업 요일: ' + (days.length ? days.join('·') : '<b>아직 없음</b> — 운영센터 「결석 보고서」에서 정해 주세요') + '\n· 수업 날 ' + cfg.hour + '시 출석표 · 전날 ' + (cfg.remind < 24 ? cfg.remind + '시 연락 알림 · ' : '') + cfg.pre + '시 참석 확인\n· /출석 · /내일 · /결석보고'));
    return true;
  }
  // 1:1 채팅: 전도사님 연결 — 링크(e_) · 그냥 /start(이름이 같으면 바로, 아니면 이름 고르기)
  const evDone = async ev => {
    tgPeopleSet_(ev, from.id);
    const P1 = PropertiesService.getScriptProperties(); if (P1.getProperty('BLK_' + ev)) { P1.deleteProperty('BLK_' + ev); const st1 = settings_(); if (st1.tg && st1.tg.adminChat) { try { (await tgSay_(st1.tg.adminChat, '✅ <b>' + ev + '</b> 전도사님이 봇 1:1을 다시 연결했어요.')); } catch (e) { } } }
    const dI = droppedIds_(), mine = readTable_('absrep').filter(r => r['상태'] === '미작성' && String(r['담당전도사'] || '') === ev && !dI[String(r['수강생ID'])]);
    (await tgSay_(chat, '✅ <b>' + ev + '</b> 전도사님으로 연결됐어요.\n이제 담당 수강생이 결석하면 결석보고서 요청이 여기 1:1로 와요.' + (mine.length ? '\n\n아직 안 쓴 결석보고서 ' + mine.length + '건 👇' : '')));
    if (mine.length) (await tgSayT_(chat, '', mine.slice(0, 20).map(r => r['이름'] + ' · ' + r['기수명'] + ' ' + md_(String(r['날짜']).slice(0, 10))).join('\n'), mine.slice(0, 20).map(r => [{ text: '✍ ' + r['이름'] + ' ' + md_(String(r['날짜']).slice(0, 10)), url: absFormUrl_(String(r['기수명']), String(r['날짜']).slice(0, 10), r['수강생ID']) }])));
  };
  const em = !isGroup && text.match(/^\/start\s+e_([0-9a-f]{8})$/);
  if (em) {
    const o = tgKeyGet_(em[1]); if (!o || o.t !== 'ev') { (await tgSay_(chat, '링크가 오래됐어요. 출석방에서 「/연결」을 다시 보내 주세요.')); return true; }
    if (!(await inAttGroup_(cfg, from.id))) { (await tgSay_(chat, '신학부 출석방에 있는 분만 연결할 수 있어요.')); return true; }
    (await evDone(o.ev)); return true;
  }
  if (!isGroup && u.message && /^\/(start|연결)$/.test(text) && !tgRole_(st, chat) && cfg.chat && (await inAttGroup_(cfg, from.id))) {
    const evs = liveEvs_(), hit = evs.filter(e => sameName_(by, e));
    if (hit.length === 1) { (await evDone(hit[0])); return true; }
    const kb = evs.map(e => [{ text: (tgPersonId_(e) ? '✅ ' : '') + e + ' 전도사님', callback_data: 'v:' + tgKey_({ t: 'ev', ev: e }) }]);
    (await tgSayT_(chat, '', '👋 신학부 출석방 봇이에요.\n<b>본인 이름</b>을 눌러 주세요 — 담당 수강생 결석보고서 요청이 여기 1:1로 와요.', kb)); return true;
  }
  if (cq && /^g:/.test(data)) {   // 보강 확인 답
    const pr = data.split(':'), o = tgKeyGet_(pr[1]), v = pr[2], P = PropertiesService.getScriptProperties(); if (!o || o.t !== 'mk') { (await cbAnswer_(cq, { text: '오래된 버튼이에요' })); return true; }
    const ak = 'MKA_' + o.c + '|' + o.d + '|' + o.sid, today = fmt_(new Date(), 'yyyy-MM-dd');
    let mm = null; try { mm = JSON.parse(P.getProperty('MKM_' + chat + '_' + msg.message_id) || 'null'); } catch (e) { }
    if (v === 'w') { P.setProperty(ak, 'wait' + ((mm && mm.stage) || 1)); (await cbAnswer_(cq, { text: '알겠어요. 다음 확인 때 한 번 더 여쭐게요' })); }
    else if (v === 'x') { P.setProperty(ak, 'no'); (await cbAnswer_(cq, { text: '결석으로 둘게요' })); }
    else { const mk = v === 'y' ? (today <= addDays_(o.d, 2) ? today : addDays_(o.d, 2)) : addDays_(o.d, Number(v)); if (mk > today) { (await cbAnswer_(cq, { text: '아직 오지 않은 날이에요' })); return true; }
      const err = (await mkApply_(o, mk, by)); if (err) { (await cbAnswer_(cq, { text: err, show_alert: true })); return true; }
      P.setProperty(ak, 'yes:' + mk); (await cbAnswer_(cq, { text: '보강으로 바꿨어요 ✅' })); }
    if (mm) { const sh = mkRender_(mm.L, mm.stage, today, mm.admin); (await tgEdit_(chat, msg.message_id, sh.text, sh.kb)); }
    return true;
  }
  if (cq && !isGroup && /^v:/.test(data)) {
    const o = tgKeyGet_(data.slice(2)); if (!o || o.t !== 'ev') { (await cbAnswer_(cq, { text: '오래된 버튼이에요. /start 를 다시 보내 주세요.' })); return true; }
    if (!(await inAttGroup_(cfg, from.id))) { (await cbAnswer_(cq, { text: '신학부 출석방에 있는 분만 연결할 수 있어요.' })); return true; }
    (await cbAnswer_(cq, { text: o.ev + ' 전도사님으로 연결' })); (await tgEdit_(chat, msg.message_id, '👋 ' + o.ev + ' 전도사님으로 연결해요', []));
    (await evDone(o.ev)); return true;
  }
  // 1:1 채팅: t.me 링크로 들어온 결석보고서(r_) · 불참 사유(p_)
  const sm = !isGroup && text.match(/^\/start\s+([rp])_([0-9a-f]{8})_(\d+)$/);
  const P = PropertiesService.getScriptProperties(), uk = 'TGA_' + chat + '_' + from.id;
  if (sm) {
    const o = tgKeyGet_(sm[2]), s0 = o && readTable_('student').find(x => String(x['수강생ID']) === sidOf_(sm[3]));
    if (!o || !s0) { (await tgSay_(chat, '링크가 오래됐어요. 출석방에서 다시 눌러 주세요.')); return true; }
    if (!(await inAttGroup_(cfg, from.id))) { (await tgSay_(chat, '신학부 출석방에 있는 분만 쓸 수 있어요.')); return true; }
    if (sm[1] === 'p') { (await absAsk_(chat, '', uk, { mode: 'pre', c: o.c, d: o.d, sid: s0['수강생ID'], name: s0['이름'], by: by })); return true; }
    const r0 = readTable_('absrep').find(r => String(r['보고ID']) === o.c + '|' + o.d + '|' + s0['수강생ID']) || {};
    const v = {}; if (r0['결석사유']) v.reason = r0['결석사유']; if (r0['연락한사람']) v.who = r0['연락한사람'];
    if (r0['상태'] === '작성 완료') { ['결석사유:reason', '연락한사람:who', '선보강:pre', '보강일정:sch', '보강일시:when', '미정시계획:plan', '돌봄계획:care'].forEach(x => { const [a, b] = x.split(':'); if (r0[a]) v[b] = String(r0[a]); }); }
    if (sameName_(by, s0['담당전도사'])) tgPeopleLearn_(s0['담당전도사'], from);   // 이름이 같으면 이 분이 담당 전도사님 → 다음부터 1:1로 바로 알림
    (await tgSay_(chat, '✍ <b>' + s0['이름'] + '</b> 결석보고서 · ' + o.c + ' ' + md_(o.d) + (v.reason ? '\n(어제 받은 사유: ' + v.reason + ' — 그대로 넣었어요)' : '')));
    (await absAsk_(chat, '', uk, { c: o.c, d: o.d, sid: s0['수강생ID'], name: s0['이름'], ev: s0['담당전도사'] || '', by: by, i: 0, v: r0['상태'] === '작성 완료' ? {} : v }));
    return true;
  }
  const c0 = inAtt ? attCohortOf_(cfg, thread) : '';
  if (inAtt && u.message && /^\/연결/.test(text)) { (await evLinkBoard_(chat, thread)); return true; }
  if (inAtt && u.message && c0 && /^\/(출석|내일|결석보고)/.test(text)) {
    const today = fmt_(new Date(), 'yyyy-MM-dd'), m = text.match(/(\d{1,2})[\/.\-](\d{1,2})/), d0 = m ? today.slice(0, 4) + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2) : today, d = d0 > addDays_(today, 60) ? (Number(d0.slice(0, 4)) - 1) + d0.slice(4) : d0;   // 1월에 「/출석 12/29」 → 작년 12월
    if (/^\/출석/.test(text)) { const s = attSheet_(c0, d); (await tgSayT_(chat, thread, s.text, s.kb)); }
    else if (/^\/내일/.test(text)) { const co = readTable_('cohort').find(r => String(r['기수명']) === c0), days = classDays_(co); let n = addDays_(today, 1); for (let i = 0; i < 7 && days.length && days.indexOf(WD_[new Date(n + 'T00:00:00').getDay()]) < 0; i++) n = addDays_(n, 1); const s = preSheet_(c0, n); (await tgSayT_(chat, thread, s.text, s.kb)); if (n === addDays_(today, 1)) preMarkPosted_(c0, n); }
    else (await absPending_(chat, thread, c0, true));
    return true;
  }
  if (cq && /^q:/.test(data)) {
    const o = tgKeyGet_(data.slice(2)); if (!o) { (await cbAnswer_(cq, { text: '오래된 알림이에요. /내일 로 확인표를 받아 주세요.' })); return true; }
    const P0 = PropertiesService.getScriptProperties(); let done = {}; try { done = JSON.parse(P0.getProperty('ATT_DONE') || '{}'); } catch (e) { }
    if (done['p|' + o.c] === addDays_(o.d, -1)) { (await cbAnswer_(cq, { text: '확인표가 이미 올라와 있어요. 위로 올려서 찾아 주세요.' })); return true; }
    (await cbAnswer_(cq, { text: '확인표를 올렸어요' })); const s1 = preSheet_(o.c, o.d); (await tgSayT_(chat, thread, s1.text, s1.kb)); preMarkPosted_(o.c, o.d);
    try { (await tgEdit_(chat, msg.message_id, String(msg.text || '📞 내일 ' + o.c + ' 수업').split('\n')[0] + '\n📋 ' + by + ' 님이 참석 확인표를 열었어요 ↓', [])); } catch (e) { }
    return true;
  }
  if (cq && /^e:/.test(data)) {   // 보고서의 「출석 수정하기」 → 지금 출석표를 바로 아래에
    const o = tgKeyGet_(data.slice(2)); if (!o) { (await cbAnswer_(cq, { text: '오래된 보고서예요. /출석 으로 출석표를 받아 주세요.' })); return true; }
    (await cbAnswer_(cq, { text: '이름을 눌러 고치고, 끝나면 「✅ 수정 끝」을 누르세요.' }));
    PropertiesService.getScriptProperties().setProperty('REPEDIT_' + o.c + '|' + o.d, '1');   // 보고서 메시지를 그 자리에서 출석표로 바꿈 (새 메시지 없음)
    const s1 = attRender_(o, data.slice(2), shState_(o, data.slice(2)), true); (await tgEdit_(chat, msg.message_id, s1.text, s1.kb)); return true;
  }
  if (cq && /^f:/.test(data)) {   // 수정 끝 → 다시 일일 보고서로
    const o = tgKeyGet_(data.slice(2)); if (!o) { (await cbAnswer_(cq)); return true; }
    (await cbAnswer_(cq, { text: '보고서를 고쳤어요' })); PropertiesService.getScriptProperties().deleteProperty('REPEDIT_' + o.c + '|' + o.d); (await attReport_(o.c, o.d, chat, thread)); try { if (!attOpen_(o.c, o.d)) (await attNagClear_(o.c, o.d)); } catch (e) { } return true;
  }
  if (cq && /^l:/.test(data)) {   // 수업 과 고르기
    const [, k, v] = data.split(':'), o = tgKeyGet_(k); if (!o || o.t !== 'att') { (await cbAnswer_(cq, { text: '오래된 표예요. /출석 으로 새 표를 받아 주세요.' })); return true; }
    if (v === 'm' || /^c\d$/.test(v)) { (await cbAnswer_(cq)); const sh = lesRender_(o, k, v === 'm' ? '' : LES_CO_[Number(v.slice(1))]); (await tgEdit_(chat, msg.message_id, sh.text, sh.kb)); return true; }
    if (/^w\d$/.test(v)) {   // 제목 직접 쓰기: 답장으로 받음 (10분)
      const kind = LES_FREE_[Number(v.slice(1))] || LES_FREE_[1]; (await cbAnswer_(cq, { text: '✏ ' + kind[0] + ' 제목을 답장으로 보내 주세요' }));
      const who = '<a href="tg://user?id=' + from.id + '">' + (from.first_name || '') + '</a>';
      const q = (await tgApi_('sendMessage', Object.assign({ chat_id: String(chat), parse_mode: 'HTML', text: '✏ ' + who + ' <b>' + o.c + ' ' + md_(o.d) + '</b> ' + kind[0] + ' 제목을 <b>이 메시지에 답장</b>으로 보내 주세요', reply_markup: { force_reply: true, selective: true, input_field_placeholder: kind[0] + ' 제목' } }, thread ? { message_thread_id: Number(thread) } : {})));
      try { CacheService.getScriptCache().put('LESIN_' + chat + '_' + from.id, JSON.stringify({ k: k, kind: kind[1], mid: msg.message_id, th: thread, q: q && q.ok ? q.result.message_id : 0 }), 600); } catch (e) { }
      return true;
    }
    let toast = '';
    if (/^i\d+$/.test(v)) { const t = LESSONS_[Number(v.slice(1))]; if (t) { (await withLock_(() => lessonSet_(o.c, o.d, t))); toast = '📖 ' + t.slice(0, 40); } }
    (await cbAnswer_(cq, toast ? { text: toast } : {}));
    (await lesBack_(o, k, chat, msg.message_id, !!toast)); return true;
  }
  if (cq && /^[ap]:/.test(data)) {
    const [, k, num] = data.split(':'), o = tgKeyGet_(k); if (!o) { (await cbAnswer_(cq, { text: '오래된 표예요. /출석 으로 새 표를 받아 주세요.' })); return true; }
    let toast = '', url = '', ids = [], S = null;
    const DL = LockService.getDocumentLock(); DL.waitLock(15000);
    try {
      S = shState_(o, k, num === '0');
      if (num === 'mx' || num === 'mb') { S.mode = num === 'mb' ? '보강' : '결석'; toast = S.mode === '보강' ? '🔁 이제 이름을 누르면 보강으로 표시돼요' : '❌ 이제 이름을 누르면 결석으로 표시돼요'; }
      else if (num === 'all') { ids = S.ros.filter(r => !S.m[r[0]]).map(r => r[0]); ids.forEach(id => S.m[id] = o.t === 'att' ? '실시간' : '참석 예정'); toast = ids.length + '명 ' + (o.t === 'att' ? '실시간' : '참석 예정'); }
      else if (num !== '0') {
        const sid = sidOf_(num), r = S.ros.find(x => x[0] === sid);
        if (r) {
          const cur = S.m[sid] || '', nx = o.t === 'att' ? ATT_NEXT_[cur] : ({ '': '참석 예정', '참석 예정': '불참 예정', '불참 예정': '연락 안 됨', '연락 안 됨': '참석 예정' })[cur];
          S.m[sid] = nx; ids = [sid]; toast = r[1] + ' ' + ((o.t === 'att' ? ATT_IC_ : PRE_IC_)[nx] || '') + ' ' + nx;
          if (o.t === 'pre' && nx === '불참 예정' && (await botUser_())) url = (await startUrl_('p_' + k + '_' + num));
        }
      } else toast = '새로 불러왔어요';
      shSave_(k, S);
    } finally { DL.releaseLock(); }
    (await cbAnswer_(cq, url ? { url: url } : { text: toast }));
    let rep0 = null; try { rep0 = JSON.parse(PropertiesService.getScriptProperties().getProperty('REPMSG_' + o.c + '|' + o.d) || 'null'); } catch (e) { }
    const sh = o.t === 'att' ? attRender_(o, k, S, !!(rep0 && Number(rep0.mid) === Number(msg.message_id))) : preRender_(o, k, S); (await tgEdit_(chat, msg.message_id, sh.text, sh.kb));
    if (ids.length) (await shPersist_(o, k, ids, by, from, chat, thread));
    return true;
  }
  if (cq && /^r:/.test(data)) {
    const [, k, num] = data.split(':'); if (!(await botUser_())) { (await cbAnswer_(cq, { text: '봇 정보를 못 읽었어요. 잠시 뒤 다시 눌러 주세요.' })); return true; }
    (await cbAnswer_(cq, { url: (await startUrl_('r_' + k + '_' + num)) })); return true;
  }
  let s = null; try { s = JSON.parse(P.getProperty(uk) || 'null'); if (s && Date.now() - s.t > 48 * 3600e3) s = null; } catch (e) { }   // 쓰다 말아도 이틀 안에는 이어서
  if (cq && /^b:/.test(data)) {
    (await cbAnswer_(cq));
    if (!s) { (await tgSayT_(chat, thread, '시간이 지나 처음부터 다시 써야 해요. 출석방 일일 보고서의 「✍ 결석보고서 쓰기」를 다시 눌러 주세요.')); return true; }
    const b = data.slice(2);
    if (b === 'no') { P.deleteProperty(uk); (await tgSayT_(chat, thread, '그만했어요.')); return true; }
    if (b === 're') { s.i = 0; s.v = {}; (await absAsk_(chat, thread, uk, s)); return true; }
    if (b === 'ok') { P.deleteProperty(uk); try { (await absSave_(s)); tgPeopleLearn_(s.ev, from); (await tgSayT_(chat, thread, '✅ <b>' + s.name + '</b> 결석보고서를 저장했어요. 고맙습니다!')); } catch (e) { (await tgSayT_(chat, thread, '저장하지 못했어요: ' + e.message)); } return true; }
    (await absAnswer_(chat, thread, uk, s, '', Number(b))); return true;
  }
  if (s && u.message && text && text.charAt(0) !== '/') { (await absAnswer_(chat, thread, uk, s, text)); return true; }
  if (!isGroup && u.message && !u.edited && text && text.charAt(0) !== '/' && !tgRole_(st, chat) && cfg.chat && (await inAttGroup_(cfg, from.id))) {   // 출석방 사람이 1:1에 글을 보냈는데 쓰는 중인 보고서가 없을 때
    const dI2 = droppedIds_(), mine2 = readTable_('absrep').filter(r => r['상태'] === '미작성' && !dI2[String(r['수강생ID'])] && (sameName_(by, r['담당전도사']) || String(tgPersonId_(r['담당전도사'])) === String(from.id)));
    (await tgSay_(chat, mine2.length ? '✍ 아직 안 쓴 결석보고서예요. 아래에서 고르면 바로 시작해요.' : '지금 쓰고 있는 결석보고서가 없어요.\n출석방 일일 보고서의 「✍ ○○ 결석보고서 쓰기」 버튼을 눌러 주세요.',
      mine2.length ? mine2.slice(0, 20).map(r => [{ text: '✍ ' + r['이름'] + ' ' + md_(String(r['날짜']).slice(0, 10)) + ' (' + r['기수명'] + ')', url: absFormUrl_(String(r['기수명']), String(r['날짜']).slice(0, 10), r['수강생ID']) }]) : undefined));
    return true;
  }
  return false;
}
async function absPending_(chat, thread, c, always, nudge) {
  const today = fmt_(new Date(), 'yyyy-MM-dd'), dI = droppedIds_(); let list = readTable_('absrep').filter(r => String(r['기수명']) === c && r['상태'] === '미작성' && !dI[String(r['수강생ID'])] && (!nudge || String(r['날짜']).slice(0, 10) < today)).sort((a, b) => String(a['날짜']).localeCompare(String(b['날짜'])));
  if (!list.length) { if (always) (await tgSayT_(chat, thread, '✅ ' + c + ' — 안 쓴 결석보고서가 없어요.')); return 0; }
  const evOf = r => r['담당전도사'] || '담당 미정', dt = r => String(r['날짜']).slice(0, 10);
  const btn = r => [{ text: '✍ ' + r['이름'] + ' ' + md_(dt(r)), url: absFormUrl_(c, dt(r), r['수강생ID']) }];
  if (nudge) {   // 낮 12시 재촉은 전도사님께 1:1로만 (단체방에는 안 올림)
    const evs0 = []; list.forEach(r => { if (evs0.indexOf(evOf(r)) < 0) evs0.push(evOf(r)); });
    const left = (await __filter(evs0, async e => { const uid = e !== '담당 미정' && tgPersonId_(e), xs = list.filter(r => evOf(r) === e); if (!uid) return true;
      const r = (await evSay_(e, '⏰ <b>' + c + '</b> 아직 안 쓴 결석보고서 ' + xs.length + '건이에요\n' + xs.map(r => r['이름'] + '(' + md_(dt(r)) + ')').join(', '), xs.slice(0, 20).map(btn))); return !r; }));
    list = list.filter(r => left.indexOf(evOf(r)) >= 0); if (!list.length) return 1;
    // 단체방에는 올리지 않음 — 1:1로 못 보낸 분(연결 안 됨·담당 미정)은 신학부장님께만 1:1로 알림
    const st9 = settings_(); if (st9.tg && st9.tg.adminChat) { try { (await tgSay_(st9.tg.adminChat, '📵 <b>' + c + '</b> 결석보고서 재촉을 1:1로 못 보낸 분\n' + left.map(e => e + ': ' + list.filter(r => evOf(r) === e).map(r => r['이름'] + '(' + md_(dt(r)) + ')').join(', ')).join('\n') + '\n\n봇과 1:1 연결이 안 됐어요 — 출석방에서 /연결 로 연결하면 다음부터 직접 받아요.', list.slice(0, 20).map(btn))); } catch (e) { } }
    return list.length;
  }
  const evs = []; list.forEach(r => { if (evs.indexOf(evOf(r)) < 0) evs.push(evOf(r)); });
  (await tgSayT_(chat, thread, (nudge ? '⏰ ' : '✍ ') + '<b>' + c + '</b> 아직 안 쓴 결석보고서 ' + list.length + '건\n' + evs.map(e => (e === '담당 미정' ? e : tgMention_(e)) + ': ' + list.filter(r => evOf(r) === e).map(r => r['이름'] + '(' + md_(dt(r)) + ')').join(', ')).join('\n'), list.slice(0, 20).map(btn)));
  return list.length;
}
/** 저녁 재촉: 어제·그제 결석 보고서가 아직이면 담당 전도사님께 1:1로 한 번 더 (연결 안 된 분은 단체방에 다시 올리지 않음 — 낮 12시 알림·밤 요약에 이미 나옴) */
async function absNudge2_(c, today) {
  const dI = droppedIds_(), y = addDays_(today, -2), list = readTable_('absrep').filter(r => String(r['기수명']) === c && r['상태'] === '미작성' && !dI[String(r['수강생ID'])] && String(r['날짜']).slice(0, 10) < today && String(r['날짜']).slice(0, 10) >= y);
  const evs = []; list.forEach(r => { const e = r['담당전도사'] || ''; if (e && tgPersonId_(e) && evs.indexOf(e) < 0) evs.push(e); }); let n = 0;
  (await __forEach(evs, async e => { const xs = list.filter(r => r['담당전도사'] === e), dt = r => String(r['날짜']).slice(0, 10);
    if ((await evSay_(e, '🔔 <b>' + c + '</b> 결석보고서가 아직이에요 — 오늘 안에 부탁드려요\n' + xs.map(r => r['이름'] + '(' + md_(dt(r)) + ')').join(', '), xs.slice(0, 20).map(r => [{ text: '✍ ' + r['이름'] + ' ' + md_(dt(r)), url: absFormUrl_(c, dt(r), r['수강생ID']) }])))) n++; }));
  return n;
}
/** 과 미입력 알림: 최근 3일 수업 중 출석은 했는데 수업 과를 안 고른 날 */
function lesMissing_(c, today, days) {
  const att = readTable_('attend'), out = [];
  for (let i = 1; i <= 3; i++) { const d = addDays_(today, -i); if (days.indexOf(WD_[new Date(d + 'T00:00:00').getDay()]) < 0) continue;
    if (!att.some(r => String(r['기수명']) === c && String(r['날짜']).slice(0, 10) === d)) continue;
    if (!lessonOf_(c, d).title) out.push(d); }
  return out.sort();
}
function lesRemind_(c, ds) {
  const rows = ds.map(d => ({ d: d, t: lessonOf_(c, d).title })), left = rows.filter(x => !x.t);
  const text = (left.length ? '📖 <b>' + c + '</b> 수업 과를 아직 안 고른 날이 있어요' : '✅ <b>' + c + '</b> 수업 과를 모두 골랐어요') + '\n' + rows.map(x => (x.t ? '✅ ' : '⬜ ') + md_(x.d) + (x.t ? ' · ' + x.t : ' · 미입력')).join('\n') + (left.length ? '\n\n아래 날짜를 눌러 골라 주세요' : '');
  return { text: text, kb: left.map(x => [{ text: '📖 ' + md_(x.d) + ' 수업 과 고르기', callback_data: 'l:' + tgKey_({ t: 'att', c: c, d: x.d }) + ':m' }]) };
}
/** 그날 출석 보고서가 아직 확정 안 됨? — 미체크가 남았거나, 「출석 수정」을 누른 채 「수정 끝」을 안 누름. 휴강·명단 없음은 제외 */
function attOpen_(c, d) {
  if (readTable_('session').some(r => String(r['기수명']) === c && String(r['날짜']).slice(0, 10) === d && /휴강/.test(String(r['상태'] || '') + String(r['구분'] || '')))) return null;
  const P = PropertiesService.getScriptProperties(), o = { t: 'att', c: c, d: d }, k = tgKey_(o), S = shState_(o, k); if (!S.ros.length) return null;
  const none = S.ros.filter(r => !S.m[r[0]]).map(r => r[1]), editing = !!P.getProperty('REPEDIT_' + c + '|' + d), rep = !!P.getProperty('REPMSG_' + c + '|' + d);
  if (!none.length && !editing) return null;   // 다 체크됨 = 확정 (보고서는 그때 자동으로 올라감)
  return { none: none, editing: editing, n: S.ros.length, rep: rep };
}
/** 확정 독촉 — 22시 알림 · 자정 넘으면 독촉(+신학부장님 1:1) · 아침에 한 번 더. 새 알림을 올리면 앞 알림은 지움 · 확정되면 알림도 지움 */
async function attNag_(cfg, st, c, d, co, lv) {
  const x = attOpen_(c, d); if (!x) { (await attNagClear_(c, d)); return 0; }
  const P = PropertiesService.getScriptProperties(), th = cfg.topics[c], sh = P.getProperty('ATTSH_' + c + '|' + d), cid = String(cfg.chat).replace(/^-100/, '');
  const who = [co['강사'], co['전도사1'], co['전도사2']].filter(Boolean).filter((v, i, a) => a.indexOf(v) === i).map(nm => { const u = tgPersonId_(nm); return u ? '<a href="tg://user?id=' + u + '">' + nm + '</a>' : nm; }).join(' · ');
  const what = x.editing ? '✏ 「출석 수정」을 누른 뒤 <b>「수정 끝」</b>을 안 눌렀어요' : '⬜ 미체크 <b>' + x.none.length + '명</b>: ' + x.none.slice(0, 15).join(' · ') + (x.none.length > 15 ? ' 외 ' + (x.none.length - 15) + '명' : '');
  const head = lv === 1 ? '⏰ <b>' + c + '</b> 오늘(' + md_(d) + ') 출석 보고서가 아직 확정되지 않았어요' : lv === 2 ? '🚨 <b>' + c + '</b> ' + md_(d) + ' 출석 보고서가 자정이 지나도록 확정되지 않았어요' : '🚨 <b>' + c + '</b> ' + md_(d) + ' 출석 보고서 — 아직 미확정이에요 (다시 알려요)';
  const tail = lv === 1 ? '자정 전까지 마저 체크해 주세요. 다 체크하면 일일 보고서가 자동으로 확정돼요.' : '지금 바로 체크해서 확정해 주세요.';
  const kb = sh ? [[{ text: '📋 그날 출석표로 가기', url: 'https://t.me/c/' + cid + '/' + (th ? th + '/' : '') + sh }]] : undefined;
  (await attNagClear_(c, d));
  const r = (await tgSayT_(cfg.chat, th, head + '\n' + what + (who ? '\n👤 ' + who : '') + '\n' + tail, kb));
  if (r && r.ok) P.setProperty('ATTNAG_' + c + '|' + d, JSON.stringify({ chat: String(cfg.chat), mid: r.result.message_id }));
  if (lv === 2 && st.tg && st.tg.adminChat) { try { (await tgSay_(st.tg.adminChat, '🚨 <b>' + c + '</b> ' + md_(d) + ' 출석 보고서가 자정이 지나도록 미확정이에요\n' + what.replace(/<\/?b>/g, '') + (who ? '\n👤 ' + who.replace(/<[^>]+>/g, '') : ''))); } catch (e) { } }
  return 1;
}
async function attNagClear_(c, d) {
  const P = PropertiesService.getScriptProperties(), k = 'ATTNAG_' + c + '|' + d; let m = null; try { m = JSON.parse(P.getProperty(k) || 'null'); } catch (e) { }
  if (!m) return; P.deleteProperty(k); try { (await tgApi_('deleteMessage', { chat_id: m.chat, message_id: m.mid })); } catch (e) { }
}
/** 보강 확인 — 결석한 분의 담당 전도사님께 1:1로 「보강했나요?」 → ✅ 했어요 / ❌ 안 했어요 (했어요 = 출석부가 「보강」으로)
 *  1차: 수업 다음 날 21시 · 2차: 이틀 뒤 21시(48시간 마지막 날) · 최종: 사흘 뒤 10시 (「안 했어요」 = 결석 확정)
 *  1:1 연결이 안 된 전도사님(또는 담당 미정) 몫은 신학부장님께 1:1로 같은 버튼을 보냄 */
const mkAns_ = (c, d, sid) => PropertiesService.getScriptProperties().getProperty('MKA_' + c + '|' + d + '|' + sid) || '';
async function mkAsk_(cfg, today, stage) {
  const d = addDays_(today, -stage), live = {}; readTable_('cohort').forEach(r => { if (r['상태'] !== '종강' && cfg.topics[String(r['기수명'])] !== undefined) live[String(r['기수명'])] = 1; });
  const stu = {}; readTable_('student').forEach(x => stu[String(x['수강생ID'])] = x);
  const rows = readTable_('attend').filter(r => live[String(r['기수명'])] && String(r['날짜']).slice(0, 10) === d && r['출석'] === '결석' && !(Number(r['회차']) > 1000)).filter(r => { const x = stu[String(r['수강생ID'])]; if (!x || dropped_(x) || x['유급일'] || x['보관일']) return false; const a = mkAns_(String(r['기수명']), d, String(r['수강생ID'])); return stage === 3 ? !/^(yes|no)/.test(a) : (!a || (/^wait/.test(a) && a !== 'wait' + stage)); });
  const by = {}, orphan = []; rows.forEach(r => { const x = stu[String(r['수강생ID'])], ev = x['담당전도사'] || '', it = { c: String(r['기수명']), d: d, sid: String(r['수강생ID']), name: x['이름'], ev: ev || '담당 미정' }; if (ev && tgPersonId_(ev)) (by[ev] = by[ev] || []).push(it); else orphan.push(it); });
  const P = PropertiesService.getScriptProperties(); let n = 0;
  const keep = (r, L, adm) => { if (r && r.result) { P.setProperty('MKM_' + r.result.chat.id + '_' + r.result.message_id, JSON.stringify({ L: L, stage: stage, admin: !!adm })); n++; } };
  (await __forEach(Object.keys(by), async ev => { const sh = mkRender_(by[ev], stage, today), r = (await evSay_(ev, sh.text, sh.kb)); if (r) keep(r, by[ev]); else orphan.push.apply(orphan, by[ev]); }));
  const st = settings_(); if (orphan.length && st.tg && st.tg.adminChat) { const sh = mkRender_(orphan, stage, today, true); try { keep((await tgSay_(st.tg.adminChat, sh.text, sh.kb)), orphan, true); } catch (e) { } }
  return n;
}
function mkRender_(L, stage, today, admin) {
  const last = stage === 3, dl = x => md_(addDays_(x.d, 2));
  let text = (last ? '🔁 <b>보강 최종 확인</b> · 48시간이 지났어요' : stage === 2 ? '🔁 <b>보강 확인</b> · 오늘이 보강 마지막 날이에요' : '🔁 <b>보강 확인</b>') + (admin ? '\n<i>담당 전도사님이 봇과 1:1 연결이 안 돼서 신학부장님께 보내요</i>' : '') + '\n결석한 분이 보강했나요? 했으면 <b>✅ 했어요</b>를 눌러 주세요. 출석부가 「보강」으로 바뀌어요.\n';
  const kb = [];
  L.forEach(x => { const a0 = mkAns_(x.c, x.d, x.sid), ok = /^yes/.test(a0), a = /^wait/.test(a0) ? 'wait' : a0;
    text += '\n' + (ok ? '✅' : a === 'no' ? '❌' : a === 'wait' ? '⏳' : '⬜') + ' <b>' + x.name + '</b> · ' + x.c + ' ' + md_(x.d) + ' 결석' + (admin ? ' · 담당 ' + (x.ev || '-') : '') + (ok ? ' → 보강으로 바꿨어요' : a === 'no' ? ' → 보강 안 함 (결석)' : a === 'wait' ? ' → 아직 안 함' + (last ? '' : ' (' + dl(x) + '까지 하면 보강 인정)') : '');
    if (ok || a === 'no' || a0 === 'wait' + stage) return;   // 이 메시지에서 「아직」을 누른 분은 다음 확인 때 다시 물어요
    const k = tgKey_({ t: 'mk', c: x.c, d: x.d, sid: x.sid });
    kb.push([{ text: '👤 ' + x.name + ' (' + md_(x.d) + ' 결석)', callback_data: 'n' }]);
    kb.push([{ text: '✅ 했어요', callback_data: 'g:' + k + ':y' }].concat(last ? [{ text: '❌ 안 했어요', callback_data: 'g:' + k + ':x' }] : [{ text: '⏳ 아직', callback_data: 'g:' + k + ':w' }, { text: '❌ 안 할 거예요', callback_data: 'g:' + k + ':x' }]));
  });
  if (!kb.length) text += '\n\n모두 확인했어요. 고맙습니다 🙏';
  return { text: text, kb: kb };
}
/** 보강한 날로 출석 바꾸기 (출석부·회차 집계·출석표·일일 보고서까지) */
async function mkApply_(o, mk, by) {
  const s = readTable_('student').find(x => String(x['수강생ID']) === o.sid); if (!s) return '수강생을 찾지 못했어요';
  const L = lessonOf_(o.c, o.d);
  const sv = (await withLock_(() => saveSessions_(o.c, [{ session: sessionFor_(o.c, o.d), date: o.d, course: L.course, content: L.title, records: [{ studentId: o.sid, name: s['이름'], status: '보강', makeupDate: mk }] }], by + ' (보강 확인)')));
  if (sv && sv.late && sv.late.length) return '48시간이 지난 날짜라 보강으로 인정되지 않아요';
  const id = o.c + '|' + o.d + '|' + o.sid, cur = readTable_('absrep').find(r => String(r['보고ID']) === id);
  if (cur && (cur['상태'] === '미작성' || cur['상태'] === '면제')) { removeRow_('absrep', { '보고ID': id }); try { (await absPromptDrop_(id)); } catch (e) { } }   // 쓴 결석보고서는 그대로 둠
  const so = { t: 'att', c: o.c, d: o.d }, sk = tgKey_(so); shSave_(sk, shState_(so, sk, true)); bumpCache_();
  try { if (PropertiesService.getScriptProperties().getProperty('REPMSG_' + o.c + '|' + o.d)) (await attReport_(o.c, o.d, '', '', true)); } catch (e) { }
  return '';
}
/** 매분: 수업 날 출석표 · 수업 전날 참석 확인표 · 결석 다음 날 낮 12시 안 쓴 보고서 알림 (하루 한 번씩) */
async function attTick_(st, now) {
  const cfg = attCfg_(st); if (!cfg.chat || !Object.keys(cfg.topics || {}).length) return 0;
  now = now || new Date(); const today = fmt_(now, 'yyyy-MM-dd'), h = Number(fmt_(now, 'HH'));
  const P = PropertiesService.getScriptProperties(); let done = {}; try { done = JSON.parse(P.getProperty('ATT_DONE') || '{}'); } catch (e) { }
  if (!P.getProperty('TG_AU2')) { try { const w = ((await tgApi_('getWebhookInfo', {})) || {}).result; if (w && w.url) { const au = w.allowed_updates || []; if (au.indexOf('my_chat_member') < 0) { const r = (await tgApi_('setWebhook', { url: w.url, allowed_updates: ['message', 'edited_message', 'callback_query', 'my_chat_member'], max_connections: 8 })); if (r && r.ok) P.setProperty('TG_AU2', '1'); } else P.setProperty('TG_AU2', '1'); } } catch (e) { } }   // 1:1 차단 알림을 받도록 한 번만
  let n = 0; const cos = readTable_('cohort');
  (await __forEach(Object.keys(cfg.topics), async c => {
    const co = cos.find(r => String(r['기수명']) === c); if (!co || co['상태'] === '종강') return;
    const st0 = String(co['개강일'] || '').slice(0, 10); if (st0 && today < st0 && addDays_(today, 1) < st0) return;   // 개강 전에는 출석표·알림을 올리지 않음
    const days = classDays_(co), th = cfg.topics[c], wd = d => WD_[new Date(d + 'T00:00:00').getDay()];
    if (h >= Number(cfg.hour) && days.indexOf(wd(today)) >= 0 && done['a|' + c] !== today && !(st0 && today < st0)) { done['a|' + c] = today; const s = attSheet_(c, today), r0 = (await tgSayT_(cfg.chat, th, s.text, s.kb)); if (r0 && r0.ok) P.setProperty('ATTSH_' + c + '|' + today, String(r0.result.message_id)); n++; }
    const tom = addDays_(today, 1);
    const rm = cfg.remind === undefined ? 18 : Number(cfg.remind);
    if (rm < 24 && h >= rm && h < Number(cfg.pre) && days.indexOf(wd(tom)) >= 0 && done['m|' + c] !== today && done['p|' + c] !== today) { done['m|' + c] = today; if ((await preRemind_(cfg.chat, th, c, tom, Number(cfg.pre)))) n++; }
    if (h >= Number(cfg.pre) && days.indexOf(wd(tom)) >= 0 && done['p|' + c] !== today) { done['p|' + c] = today; const s = preSheet_(c, tom); (await tgSayT_(cfg.chat, th, s.text, s.kb)); n++; }
    if (h >= 12 && done['r|' + c] !== today) { done['r|' + c] = today; if ((await absPending_(cfg.chat, th, c, false, true))) n++; }
    const yd = addDays_(today, -1), posted = d => !!P.getProperty('ATTSH_' + c + '|' + d) || done['a|' + c] === d;
    if (h >= 22 && days.indexOf(wd(today)) >= 0 && posted(today) && done['u1|' + c] !== today) { done['u1|' + c] = today; try { n += (await attNag_(cfg, st, c, today, co, 1)); } catch (e) { } }
    if (h < Number(cfg.hour) && days.indexOf(wd(yd)) >= 0 && posted(yd) && done['u2|' + c] !== yd) { done['u2|' + c] = yd; try { n += (await attNag_(cfg, st, c, yd, co, 2)); } catch (e) { } }
    if (h >= Number(cfg.hour) && days.indexOf(wd(yd)) >= 0 && posted(yd) && done['u3|' + c] !== yd) { done['u3|' + c] = yd; try { n += (await attNag_(cfg, st, c, yd, co, 3)); } catch (e) { } }
    if (h >= 20 && done['r2|' + c] !== today) { done['r2|' + c] = today; try { n += (await absNudge2_(c, today)); } catch (e) { } }
    if (h >= Number(cfg.hour) && done['L|' + c] !== today) { done['L|' + c] = today; try { const ds = lesMissing_(c, today, days); if (ds.length) { const t = lesRemind_(c, ds), r = (await tgSayT_(cfg.chat, th, t.text, t.kb)); if (r && r.ok) { P.setProperty('LESREM_' + r.result.message_id, JSON.stringify({ c: c, ds: ds })); n++; } } } catch (e) { } }
  }));
  if (h >= 21 && done['mk1'] !== today) { done['mk1'] = today; try { n += (await mkAsk_(cfg, today, 1)); } catch (e) { } try { n += (await mkAsk_(cfg, today, 2)); } catch (e) { } }
  if (h >= 10 && done['mk3'] !== today) { done['mk3'] = today; try { n += (await mkAsk_(cfg, today, 3)); } catch (e) { } }
  const sh = cfg.sum === undefined ? 21 : Number(cfg.sum);
  if (sh < 24 && h >= sh && done['s'] !== today && st.tg && st.tg.adminChat) { done['s'] = today; try { const t = attSummary_(cfg, today, cos); if (t) { (await tgSay_(st.tg.adminChat, t.text, t.kb)); n++; } } catch (e) { } }
  const wk = cfg.week === undefined ? 8 : Number(cfg.week);
  if (wk < 24 && h >= wk && WD_[now.getDay()] === '월' && done['w'] !== today && st.tg && st.tg.adminChat) { done['w'] = today; try { const t = (await attWeekly_(cfg, today, cos)); if (t) { (await tgSay_(st.tg.adminChat, t.text, t.kb)); n++; } } catch (e) { } }
  P.setProperty('ATT_DONE', JSON.stringify(done));
  return n;
}
/** 결석 위험: 최근 N회(기본 4회) 수업 중 결석이 기준(기본 2회) 이상 — 연속 결석 2회도 여기에 들어감. 오래전 결석은 세지 않음 */
function absRecs_(c, sid, att) { return (att || readTable_('attend')).filter(r => String(r['기수명']) === String(c) && String(r['수강생ID']) === String(sid) && !(Number(r['회차']) > 1000)).sort((a, b) => String(a['날짜']).localeCompare(String(b['날짜']))); }
function absRiskOf_(recs, cfg) {
  const win = Number(cfg.win || 4), th = Number(cfg.risk || 2), rc = recs.slice(-win), n = rc.filter(r => r['출석'] === '결석').length;
  let st = 0; for (let i = recs.length - 1; i >= 0 && recs[i]['출석'] === '결석'; i--) st++;
  if (n < th) return null;
  return { n: n, st: st, why: st >= 2 ? '연속 결석 ' + st + '회' : '최근 ' + rc.length + '회 중 결석 ' + n + '회', last: String((rc.filter(r => r['출석'] === '결석').pop() || {})['날짜'] || '').slice(0, 10) };
}
function absRiskList_(cfg, cos) {
  const live = {}; (cos || readTable_('cohort')).forEach(r => { if (r['상태'] !== '종강') live[String(r['기수명'])] = 1; });
  const att = readTable_('attend').filter(r => live[String(r['기수명'])]), by = {}; att.forEach(r => { const k = r['기수명'] + '|' + r['수강생ID']; (by[k] = by[k] || []).push(r); });
  const stu = {}, out = []; readTable_('student').forEach(s => stu[String(s['수강생ID'])] = s);
  Object.keys(by).forEach(k => { const [c, sid] = k.split('|'), s = stu[sid]; if (!s || dropped_(s) || s['입교일'] || s['보관일']) return;
    if (s['유급일']) return;
    const r = absRiskOf_(absRecs_(c, sid, by[k]), cfg); if (r) out.push({ c: c, sid: sid, name: s['이름'] || sid, ev: s['담당전도사'] || '', n: r.n, st: r.st, why: r.why, last: r.last }); });
  return out.sort((a, b) => b.st - a.st || b.n - a.n || String(b.last).localeCompare(String(a.last)));
}
/** 월요일 아침 신학부장님께만 1:1 주간 요약 — 지난주 기수별 출석률(분모는 탈락자 포함) · 결석 · 안 낸 보고서 · 이번 주 보강 · 결석 위험 */
async function attWeekly_(cfg, today, cos) {
  const live = Object.keys(cfg.topics || {}).map(c => cos.find(r => String(r['기수명']) === c)).filter(co => co && co['상태'] !== '종강' && !(String(co['개강일'] || '').slice(0, 10) > today));
  const att = readTable_('attend').filter(r => !(Number(r['회차']) > 1000)), from = addDays_(today, -7), to = addDays_(today, -1), pf = addDays_(today, -14), pt = addDays_(today, -8);
  const rate = (c, a, b) => { const ds = {}; att.forEach(r => { const d = String(r['날짜']).slice(0, 10); if (String(r['기수명']) === c && d >= a && d <= b) ds[d] = 1; });
    let den = 0, ok = 0; Object.keys(ds).forEach(d => { den += rosterOn_(c, d).length + dropsOn_(c, d).length; ok += att.filter(r => String(r['기수명']) === c && String(r['날짜']).slice(0, 10) === d && (r['출석'] === '실시간' || r['출석'] === '보강')).length; });
    return { n: Object.keys(ds).length, r: den ? ok / den : null }; };
  const out = [], P = x => Math.round(x * 100);
  const rows = live.map(co => { const c = String(co['기수명']), w = rate(c, from, to), pv = rate(c, pf, pt); if (!w.n) return '· <b>' + c + '</b> 지난주 수업 기록 없음';
    const ab = {}; att.filter(r => String(r['기수명']) === c && r['출석'] === '결석' && String(r['날짜']).slice(0, 10) >= from && String(r['날짜']).slice(0, 10) <= to).forEach(r => ab[r['이름']] = (ab[r['이름']] || 0) + 1);
    const dl = pv.r === null ? '' : P(w.r) - P(pv.r), arrow = dl === '' ? '' : dl > 0 ? ' ▲' + dl + '%p' : dl < 0 ? ' ▼' + (-dl) + '%p' : ' ─';
    return '· <b>' + c + '</b> 출석 ' + P(w.r) + '%' + arrow + ' · 수업 ' + w.n + '회' + (Object.keys(ab).length ? '\n   ❌ ' + Object.keys(ab).map(n => n + (ab[n] > 1 ? ' ' + ab[n] : '')).join(', ') : ''); });
  if (rows.length) out.push('<b>📊 지난주 ' + md_(from) + '~' + md_(to) + '</b>\n' + rows.join('\n'));
  const dI = droppedIds_(), liveN = live.map(co => String(co['기수명'])), ab = readTable_('absrep').filter(r => liveN.indexOf(String(r['기수명'])) >= 0);
  const pend = ab.filter(r => r['상태'] === '미작성' && !dI[String(r['수강생ID'])]);
  if (pend.length) { const ev = {}; pend.forEach(r => { const e = r['담당전도사'] || '담당 미정'; (ev[e] = ev[e] || []).push(r['이름'] + '(' + md_(String(r['날짜']).slice(0, 10)) + ')'); });
    out.push('<b>✍ 안 낸 결석보고서 ' + pend.length + '건</b>\n' + Object.keys(ev).map(e => '· ' + e + ': ' + ev[e].join(', ')).join('\n')); }
  const end = addDays_(today, 6), mk = ab.filter(r => r['상태'] === '작성 완료' && !dI[String(r['수강생ID'])] && String(r['보강일시'] || '').slice(0, 10) >= today && String(r['보강일시'] || '').slice(0, 10) <= end).sort((a, b) => String(a['보강일시']).localeCompare(String(b['보강일시'])));
  if (mk.length) out.push('<b>🔁 이번 주 보강 ' + mk.length + '건</b>\n' + mk.map(r => '· ' + md_(String(r['보강일시']).slice(0, 10)) + ' ' + String(r['보강일시']).slice(11, 16) + ' ' + r['이름'] + ' (' + (r['담당전도사'] || '담당 미정') + ')').join('\n'));
  const risk = absRiskList_(cfg, cos);
  if (risk.length) out.push('<b>⚠ 결석 위험 ' + risk.length + '명</b>\n' + risk.slice(0, 15).map(x => '· ' + x.name + ' — ' + x.why + ' · ' + x.c + (x.ev ? ' · ' + x.ev : '')).join('\n'));
  try { const hc = (await healthCheck_()); if (hc.bad || hc.warn) out.push('<b>🩺 시스템 점검</b> ' + (hc.bad ? '❌ ' + hc.bad + '건 · ' : '') + '⚠ ' + hc.warn + '건\n' + hc.items.filter(x => x.lv !== 'ok').slice(0, 6).map(x => '· ' + x.title + (x.n ? ' ' + x.n + '건' : '')).join('\n')); } catch (e) { }
  if (!out.length) return null;
  return { text: '🗓 <b>' + md_(today) + ' 신학부 주간 요약</b>\n\n' + out.join('\n\n'), kb: riskKb_(risk).concat([[{ text: '📊 주간 현황', url: SITE_ + '#weekly' }, { text: '📂 결석 보고서', url: SITE_ + '#absrep' }], [{ text: '🩺 시스템 점검 열기', url: SITE_ + '#settings' }]]) };
}
/** 매일 밤 신학부장님께만 1:1 요약 — 오늘 출석 · 안 낸 결석보고서 · 결석 위험 · 내일 수업 (단체방에는 안 올림) */
function attSummary_(cfg, today, cos) {
  const WD = d => WD_[new Date(d + 'T00:00:00').getDay()], tom = addDays_(today, 1), out = [];
  const live = Object.keys(cfg.topics || {}).map(c => cos.find(r => String(r['기수명']) === c)).filter(co => co && co['상태'] !== '종강' && !(String(co['개강일'] || '').slice(0, 10) > today));
  const att = readTable_('attend').filter(r => String(r['날짜']).slice(0, 10) === today);
  const todays = live.filter(co => classDays_(co).indexOf(WD(today)) >= 0).map(co => { const c = String(co['기수명']), ros = rosterOn_(c, today), drp = dropsOn_(c, today), N = ros.length + drp.length, a = att.filter(r => String(r['기수명']) === c), st = sid => (a.find(r => String(r['수강생ID']) === String(sid['수강생ID'])) || {})['출석'] || '';
    const ab = ros.filter(s => st(s) === '결석').map(s => s['이름']), ok = ros.filter(s => st(s) === '실시간' || st(s) === '보강').length, none = ros.filter(s => !st(s)).length;
    return '· ' + c + ' 출석 ' + ok + '/' + N + (N ? ' (' + Math.round(ok / N * 100) + '%)' : '') + (ab.length ? ' · ❌ ' + ab.join(', ') : '') + (none ? ' · ⬜ 미체크 ' + none + '명' : '') + (drp.length ? ' · 🚫 탈락 ' + drp.length + '명' : ''); });
  if (todays.length) out.push('<b>오늘 수업</b>\n' + todays.join('\n'));
  const dI = droppedIds_(), pend = readTable_('absrep').filter(r => r['상태'] === '미작성' && !dI[String(r['수강생ID'])] && live.some(co => String(co['기수명']) === String(r['기수명'])));
  if (pend.length) { const ev = {}; pend.forEach(r => { const e = r['담당전도사'] || '담당 미정'; (ev[e] = ev[e] || []).push((String(r['날짜']).slice(0, 10) <= addDays_(today, -3) ? '‼' : '') + r['이름'] + '(' + md_(String(r['날짜']).slice(0, 10)) + ')'); });
    out.push('<b>✍ 안 낸 결석보고서 ' + pend.length + '건</b>' + (pend.some(r => String(r['날짜']).slice(0, 10) <= addDays_(today, -3)) ? ' (‼ = 3일 넘음)' : '') + '\n' + Object.keys(ev).map(e => '· ' + e + ': ' + ev[e].join(', ')).join('\n')); }
  const risk = absRiskList_(cfg, cos);
  if (risk.length) out.push('<b>⚠ 결석 위험</b> (최근 ' + (cfg.win || 4) + '회 중 ' + (cfg.risk || 2) + '회 이상 결석)\n' + risk.slice(0, 15).map(x => '· ' + x.name + ' — ' + x.why + ' · ' + x.c + (x.ev ? ' · ' + x.ev : '') + ' · 마지막 결석 ' + md_(x.last)).join('\n'));
  const tm = live.filter(co => classDays_(co).indexOf(WD(tom)) >= 0).map(co => co['기수명']);
  if (!out.length && !tm.length) return null;
  return { text: '🌙 <b>' + md_(today) + ' 신학부 출석 요약</b>\n\n' + (out.length ? out.join('\n\n') : '오늘은 따로 챙길 게 없어요.') + (tm.length ? '\n\n📅 내일 수업: ' + tm.join(' · ') : ''), kb: riskKb_(risk).concat([[{ text: '🌐 결석 보고서 전체', url: SITE_ + '#absrep' }]]) };
}

const DUE_KB_ = [[{ text: '🎖 수료 입력', callback_data: 'm:cert' }], [{ text: '🎓 전도 인원', callback_data: 'm:ev' }, { text: '🎫 등록일', callback_data: 'm:reg' }], [{ text: '📊 보고지표', callback_data: 'm:r44' }, { text: '🌐 사이트', url: SITE_ + '#admin/todo' }]];
/** 1분마다: 새 메시지 처리 */
/** 텔레그램 웹훅: 업데이트가 오는 즉시 처리 (1분 기다리지 않음) · 같은 업데이트가 다시 와도 한 번만 */
async function tgHook_(e) {
  const P = PropertiesService.getScriptProperties(), sec = P.getProperty('TG_HOOK');
  if (!sec || String(e.parameter.tg) !== sec) return ContentService.createTextOutput('no');
  let u = null; try { u = JSON.parse((e.postData && e.postData.contents) || 'null'); } catch (x) { }
  if (!u || u.update_id === undefined) return ContentService.createTextOutput('ok');
  const C = CacheService.getScriptCache(), key = 'TGU_' + u.update_id, L = LockService.getDocumentLock(); let dup = false;
  L.waitLock(10000); try { dup = !!C.get(key); if (!dup) C.put(key, '1', 21600); } finally { L.releaseLock(); }
  if (!dup) { const st = settings_(); try { (await botHandle_(u, st)); } catch (err) { try { const ch = (u.message || (u.callback_query || {}).message || {}).chat; if (ch) (await tgSay_(ch.id, '⚠ 처리 중 문제가 생겼어요: ' + err.message)); } catch (x) { } } }
  return typeof HtmlService !== 'undefined' ? HtmlService.createHtmlOutput('ok') : ContentService.createTextOutput('ok');   // HtmlService는 302 없이 바로 200 → 텔레그램이 다시 보내지 않음
}
/** 웹훅 켜기/끄기 (켜면 1분마다 확인하던 방식 대신 바로 처리) */
async function tgHookSet_(on, url) {
  const P = PropertiesService.getScriptProperties();
  if (!on) { P.deleteProperty('TG_HOOK'); return (await tgApi_('deleteWebhook', {})); }
  const sec = Utilities.getUuid().replace(/-/g, ''); url = url || ScriptApp.getService().getUrl();
  const r = (await tgApi_('setWebhook', { url: url + '?tg=' + sec, allowed_updates: ['message', 'edited_message', 'callback_query', 'my_chat_member'], max_connections: 8 }));
  if (r && r.ok) P.setProperty('TG_HOOK', sec); return r;
}
async function tgPoll() {
  const st = settings_(); if (!st.tg.token) return 0;
  const L = LockService.getUserLock(); if (!L.tryLock(500)) return 0;   // 겹쳐 돌지 않게 (한 번에 하나만 · 같은 버튼을 두 번 처리하지 않음)
  const C = CacheService.getScriptCache(); C.put('TG_POLLING', '1', 330);
  try {
    const P = PropertiesService.getScriptProperties(), off = Number(P.getProperty('TG_OFFSET') || 0);
    if (P.getProperty('TG_HOOK')) { try { (await attTick_(st)); } catch (e) { } return 0; }   // 웹훅이면 메시지는 바로 처리됨 · 여기선 예약 게시만
    const r = (await tgApi_('getUpdates', { offset: off, timeout: 0, allowed_updates: ['message', 'edited_message', 'callback_query', 'my_chat_member'] }));
    const ups = (r && r.result) || []; let n = 0;
    (await __forEach(ups, async u => { if (u.update_id < Number(P.getProperty('TG_OFFSET') || 0)) return; P.setProperty('TG_OFFSET', String(u.update_id + 1)); try { (await botHandle_(u, st)); n++; } catch (e) { try { const ch = (u.message || (u.callback_query || {}).message || {}).chat; if (ch) (await tgSay_(ch.id, '⚠ 처리 중 문제가 생겼어요: ' + e.message)); } catch (x) { } } }));
    try { (await attTick_(st)); } catch (e) { }
    return n;
  } finally { C.remove('TG_POLLING'); L.releaseLock(); }
}

// ───────── 계정 · 권한 · 2단계 인증 · 접속 기록 (총회 행정 시스템처럼: 개인 아이디 · 초대 코드 가입 · 역할별 권한) ─────────
const ROLE_NAMES_ = { admin: '관리자', staff: '서무', cohort: '기수 담당', viewer: '보기 전용' };
function users_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('USERS') || '{}'); } catch (e) { return {}; } }
function saveUsers_(u) { PropertiesService.getScriptProperties().setProperty('USERS', JSON.stringify(u)); }
function invites_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('INVITES') || '{}'); } catch (e) { return {}; } }
function saveInvites_(v) { PropertiesService.getScriptProperties().setProperty('INVITES', JSON.stringify(v)); }
function userSig_(u) { return sha_('usig|' + u.pw + '|' + u.role + '|' + (u.cohorts || []).join(',') + '|' + (u.on !== false)).slice(0, 16); }
function roleOfUser_(u) { const cs = (u.cohorts || []).map(String); return { type: u.role, uid: u.id, name: u.name, cohorts: cs, cohort: u.role === 'cohort' ? (cs[0] || '') : '' }; }
function pubUser_(u) { return { id: u.id, name: u.name, role: u.role, roleName: ROLE_NAMES_[u.role] || u.role, cohorts: u.cohorts || [], on: u.on !== false, tg: !!u.tg, otp: !!u.tg && u.otp !== false, created: u.created || '', last: u.last || '', consent: u.consent || '', pwAt: u.pwAt || '' }; }
function pwPolicy_(pw) { pw = String(pw || ''); if (pw.length < 8 || !/[A-Za-z]/.test(pw) || !/[0-9]/.test(pw)) throw new Error('비밀번호는 영문과 숫자를 섞어 8자 이상으로 해 주세요.'); return pw; }
function uidOk_(id) { id = String(id || '').trim().toLowerCase(); if (!/^[a-z0-9_.]{4,20}$/.test(id)) throw new Error('아이디는 영문 소문자·숫자 4~20자로 해 주세요.'); return id; }
function userLocked_(id) { try { return Number(CacheService.getScriptCache().get('AF_' + id) || 0) >= 5; } catch (e) { return false; } }
function userFailed_(id) { try { const c = CacheService.getScriptCache(); c.put('AF_' + id, String(Number(c.get('AF_' + id) || 0) + 1), 600); } catch (e) { } }
function userClear_(id) { try { CacheService.getScriptCache().remove('AF_' + id); } catch (e) { } }
function secSettings_() { return Object.assign({ idleMin: 30, linkLogin: true, otpRequired: false }, settings_().sec || {}); }
const rand6_ = () => String(parseInt(sha_(Utilities.getUuid()).slice(0, 10), 16) % 1000000).padStart(6, '0');

/** 접속 기록: '접속기록' 시트에 한 줄씩 (최근 3,000줄만 보관) */
function audit_(who, act, detail, result) {
  try {
    const ss = ss_(); let sh = ss.getSheetByName('접속기록');
    if (!sh) { sh = ss.insertSheet('접속기록'); sh.appendRow(['시각', '아이디', '이름', '역할', '동작', '내용', '결과']); sh.setFrozenRows(1); }
    sh.appendRow([fmt_(new Date(), 'yyyy-MM-dd HH:mm:ss'), who.uid || who.id || '', who.name || '', ROLE_NAMES_[who.type || who.role] || who.type || '', act, String(detail || '').slice(0, 200), result || '성공']);
    const n = sh.getLastRow(); if (n > 3200) sh.deleteRows(2, n - 3000);
  } catch (e) { }
}
function auditRead_(limit) {
  const sh = ss_().getSheetByName('접속기록'); if (!sh || sh.getLastRow() < 2) return [];
  const n = sh.getLastRow(), k = Math.min(Number(limit) || 200, n - 1);
  return sh.getRange(n - k + 1, 1, k, 7).getDisplayValues().reverse().map(r => ({ at: r[0], uid: r[1], name: r[2], role: r[3], act: r[4], detail: r[5], result: r[6] }));
}

/** 아이디 로그인 (+ 텔레그램 2단계 인증) */
async function accountLogin_(req) {
  const id = String(req.uid || '').trim().toLowerCase(), U = users_(), u = U[id];
  if (userLocked_(id)) { audit_({ uid: id }, '로그인', '잠금 중 시도', '차단'); return { ok: false, error: '비밀번호를 5번 틀려서 이 아이디를 10분 동안 잠갔어요.', auth: false }; }
  if (!u || !pwOk_(u.pw, req.key)) { userFailed_(id); failed_(); audit_({ uid: id, name: u ? u.name : '' }, '로그인', u ? '비밀번호 틀림' : '없는 아이디', '실패'); return { ok: false, error: '아이디 또는 비밀번호가 맞지 않아요.', auth: false }; }
  if (u.on === false) { audit_(roleOfUser_(u), '로그인', '정지된 계정', '차단'); return { ok: false, error: '사용이 정지된 계정이에요. 관리자에게 문의해 주세요.', auth: false }; }
  userClear_(id);
  if (u.tg && u.otp !== false) {   // 2단계 인증: 텔레그램으로 6자리 번호
    const code = rand6_(), ch = Utilities.getUuid().replace(/-/g, '');
    CacheService.getScriptCache().put('OTP_' + ch, JSON.stringify({ u: id, h: sha_('otp|' + code), n: 0 }), 300);
    const r = (await tgApi_('sendMessage', { chat_id: String(u.tg), text: '🔐 <b>논산 신학부 운영센터 로그인 인증번호</b>\n\n<code>' + code + '</code>\n\n5분 안에 입력해 주세요. 본인이 로그인한 게 아니면 바로 관리자에게 알려 주세요.', parse_mode: 'HTML' }));
    if (!r || !r.ok) { audit_(roleOfUser_(u), '2단계 인증', '텔레그램 전송 실패', '실패'); return { ok: false, error: '텔레그램으로 인증번호를 보내지 못했어요. 관리자에게 문의해 주세요.' }; }
    audit_(roleOfUser_(u), '2단계 인증', '인증번호 보냄', '대기');
    return { ok: true, otp: true, ch: ch, to: '텔레그램' };
  }
  return { role: roleOfUser_(u) };
}
function otpLogin_(req) {
  const C = CacheService.getScriptCache(), k = 'OTP_' + String(req.ch || '').replace(/[^0-9a-f]/gi, ''), raw = C.get(k);
  if (!raw) return { ok: false, error: '인증 시간이 지났어요. 처음부터 다시 로그인해 주세요.', auth: false };
  const o = JSON.parse(raw), u = users_()[o.u];
  if (!u || u.on === false) { C.remove(k); return { ok: false, error: '로그인할 수 없는 계정이에요.', auth: false }; }
  if (sha_('otp|' + String(req.code || '').trim()) !== o.h) {
    o.n++; if (o.n >= 5) { C.remove(k); audit_(roleOfUser_(u), '2단계 인증', '5번 틀림', '차단'); return { ok: false, error: '인증번호를 5번 틀렸어요. 처음부터 다시 로그인해 주세요.', auth: false }; }
    C.put(k, JSON.stringify(o), 300); audit_(roleOfUser_(u), '2단계 인증', '번호 틀림', '실패'); return { ok: false, error: '인증번호가 맞지 않아요. (' + (5 - o.n) + '번 남음)' };
  }
  C.remove(k); return { role: roleOfUser_(u) };
}
/** 초대 코드로 가입 */
function signup_(req) {
  const code = String(req.code || '').trim().toUpperCase(), I = invites_(), key = sha_('inv|' + code), inv = I[key];
  if (!inv || inv.exp < Date.now()) { audit_({ uid: String(req.uid || '') }, '가입', '잘못된 초대 코드', '실패'); throw new Error('초대 코드가 맞지 않거나 기간이 지났어요.'); }
  if (!req.consent) throw new Error('개인정보 수집·이용에 동의해야 가입할 수 있어요.');
  const id = uidOk_(req.uid), name = String(req.name || '').trim(); if (!name) throw new Error('이름을 입력해 주세요.');
  const U = users_(); if (U[id]) throw new Error('이미 있는 아이디예요. 다른 아이디로 해 주세요.');
  const now = fmt_(new Date(), 'yyyy-MM-dd HH:mm');
  U[id] = { id: id, name: name, pw: pwHash_(pwPolicy_(req.key)), role: inv.role, cohorts: inv.cohorts || [], on: true, created: now, consent: now, pwAt: now, by: inv.by || '' };
  saveUsers_(U); delete I[key]; saveInvites_(I);
  audit_(roleOfUser_(U[id]), '가입', '초대 코드 (' + (ROLE_NAMES_[inv.role] || inv.role) + ')', '성공');
  return { user: pubUser_(U[id]) };
}
/** 처음 한 번: 예전 관리자 비밀번호로 들어온 뒤 관리자 계정 만들기 */
function setupFirst_(req, role) {
  if (role.uid || Object.keys(users_()).length) throw new Error('이미 계정이 있어요.');
  const id = uidOk_(req.uid), name = String(req.name || '').trim() || '관리자', now = fmt_(new Date(), 'yyyy-MM-dd HH:mm');
  const U = {}; U[id] = { id: id, name: name, pw: pwHash_(pwPolicy_(req.key)), role: 'admin', cohorts: [], on: true, created: now, consent: now, pwAt: now };
  saveUsers_(U); audit_(roleOfUser_(U[id]), '관리자 계정 만들기', '첫 관리자', '성공');
  return { user: pubUser_(U[id]), token: issueToken_(roleOfUser_(U[id])) };
}
/** 보기 전용 계정에는 연락처·주소·생년월일을 가려서 보냄 */
const MASK_KEYS_ = ['연락처', '주소', '생년월일', '실제생년월일', '인도자연락처', '섬김이연락처', '교사연락처'];
const PROP_SECRET_ = ['현관비밀번호', '와이파이비밀번호', '사무실비밀번호', '컴퓨터비밀번호', '기타비밀번호'];
function maskProp_(rows) { return (rows || []).map(r => { const o = Object.assign({}, r); PROP_SECRET_.concat(['임대인연락처', '임차인연락처']).forEach(k => { if (o[k] !== '' && o[k] !== undefined) o[k] = '●●●'; }); return o; }); }
function maskPII_(rows) { return (rows || []).map(r => { const o = Object.assign({}, r); MASK_KEYS_.forEach(k => { if (o[k]) o[k] = '●●●'; }); return o; }); }
function stripSettings_(s) { s = JSON.parse(JSON.stringify(s)); if (s.tg) s.tg = { hour: s.tg.hour, due: s.tg.due, unchecked: s.tg.unchecked, absent: s.tg.absent, register: s.tg.register, makeup: s.tg.makeup, weekly: s.tg.weekly, token: s.tg.token ? '(설정됨)' : '', adminChat: s.tg.adminChat ? '(설정됨)' : '', cohortChats: {}, allow: '' }; return s; }

/** 로그인한 사람 누구나: 내 정보 · 비밀번호 바꾸기 · 텔레그램 연결 */
const SELF_ACTIONS = {
  me: (req, role) => { if (!role.uid) return { legacy: true, needSetup: role.type === 'admin' && !Object.keys(users_()).length, sec: secSettings_() }; const u = users_()[role.uid]; return { user: pubUser_(u), sec: secSettings_(), needOtp: secSettings_().otpRequired && ['admin', 'staff'].indexOf(u.role) >= 0 && !u.tg }; },
  changePw: (req, role) => {
    if (!role.uid) throw new Error('계정으로 로그인했을 때만 바꿀 수 있어요.');
    const U = users_(), u = U[role.uid]; if (!pwOk_(u.pw, req.old)) { audit_(role, '비밀번호 변경', '현재 비밀번호 틀림', '실패'); throw new Error('현재 비밀번호가 맞지 않아요.'); }
    if (String(req.old) === String(req.key)) throw new Error('새 비밀번호를 지금과 다르게 해 주세요.');
    u.pw = pwHash_(pwPolicy_(req.key)); u.pwAt = fmt_(new Date(), 'yyyy-MM-dd HH:mm'); saveUsers_(U); audit_(role, '비밀번호 변경', '', '성공');
    return { token: issueToken_(roleOfUser_(u)) };   // 다른 기기의 로그인은 모두 끊김
  },
  tgLinkCode: (req, role) => { if (!role.uid) throw new Error('계정으로 로그인했을 때만 연결할 수 있어요.'); const code = rand6_(); CacheService.getScriptCache().put('TGL_' + code, role.uid, 600); return { code: code }; },
  otpSet: (req, role) => { const U = users_(), u = U[role.uid]; if (!u) throw new Error('계정이 없어요.'); if (!req.on && secSettings_().otpRequired && ['admin', 'staff'].indexOf(u.role) >= 0) throw new Error('관리자 설정으로 2단계 인증을 끌 수 없어요.'); u.otp = !!req.on; if (!req.on) delete u.tg; saveUsers_(U); audit_(role, '2단계 인증', req.on ? '켬' : '끔(텔레그램 연결 해제)', '성공'); return { user: pubUser_(u) }; }
};
/** 관리자만: 계정 · 초대 · 접속 기록 · 보안 설정 */
const ADMIN_X = {
  users: () => ({ users: Object.keys(users_()).map(k => pubUser_(users_()[k])).sort((a, b) => a.name.localeCompare(b.name)), invites: (() => { const I = invites_(), now = Date.now(); return Object.keys(I).filter(k => I[k].exp > now).map(k => Object.assign({ key: k }, I[k])); })(), sec: secSettings_() }),
  userSave: (req, role) => {
    const U = users_(), u = U[String(req.id)]; if (!u) throw new Error('없는 계정이에요.');
    if (u.id === role.uid && (req.role && req.role !== 'admin' || req.on === false)) throw new Error('내 계정의 관리자 권한은 내가 바꿀 수 없어요.');
    const ch = [];
    if (req.role && ROLE_NAMES_[req.role] && req.role !== u.role) { ch.push('역할 ' + ROLE_NAMES_[u.role] + '→' + ROLE_NAMES_[req.role]); u.role = req.role; }
    if (req.cohorts) { u.cohorts = req.cohorts.map(String); ch.push('담당 기수 ' + u.cohorts.join('·')); }
    if (req.name) u.name = String(req.name).trim();
    if (req.on !== undefined) { u.on = !!req.on; ch.push(u.on ? '사용' : '정지'); }
    let temp = '';
    if (req.resetPw) { temp = 'nsk' + rand6_() + String.fromCharCode(97 + Math.floor(Math.random() * 26)); u.pw = pwHash_(temp); u.pwAt = ''; ch.push('비밀번호 초기화'); }
    if (req.otpOff) { delete u.tg; u.otp = false; ch.push('2단계 인증 해제'); }
    saveUsers_(U); audit_(role, '계정 관리', u.id + ': ' + ch.join(', '), '성공');
    return { user: pubUser_(u), temp: temp };
  },
  userDel: (req, role) => { const U = users_(); if (String(req.id) === role.uid) throw new Error('내 계정은 지울 수 없어요.'); if (!U[req.id]) throw new Error('없는 계정이에요.'); delete U[req.id]; saveUsers_(U); audit_(role, '계정 삭제', String(req.id), '성공'); return {}; },
  inviteMake: (req, role) => {
    if (!ROLE_NAMES_[req.role]) throw new Error('역할을 골라 주세요.');
    if (req.role === 'cohort' && !(req.cohorts || []).length) throw new Error('기수 담당은 담당 기수를 하나 이상 골라 주세요.');
    const A = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'; let code = ''; const h = sha_(Utilities.getUuid()); for (let i = 0; i < 8; i++) code += A[parseInt(h.substr(i * 2, 2), 16) % A.length];
    const I = invites_(), days = Math.min(30, Math.max(1, Number(req.days) || 7));
    I[sha_('inv|' + code)] = { role: req.role, cohorts: (req.cohorts || []).map(String), note: String(req.note || '').slice(0, 40), exp: Date.now() + days * 864e5, by: role.name || role.uid || '관리자', made: fmt_(new Date(), 'yyyy-MM-dd HH:mm'), hint: code.slice(0, 2) };
    saveInvites_(I); audit_(role, '초대 코드 만들기', ROLE_NAMES_[req.role] + (req.note ? ' · ' + req.note : '') + ' · ' + days + '일', '성공');
    return { code: code, days: days };
  },
  inviteDel: (req, role) => { const I = invites_(); delete I[String(req.key)]; saveInvites_(I); audit_(role, '초대 코드 취소', '', '성공'); return {}; },
  audit: req => ({ rows: auditRead_(req.limit) }),
  secSave: (req, role) => { const s = Object.assign(secSettings_(), req.sec || {}); s.idleMin = Math.min(240, Math.max(5, Number(s.idleMin) || 30)); ACTIONS.saveSettings({ settings: { sec: s } }); audit_(role, '보안 설정', JSON.stringify(s), '성공'); return { sec: s }; },
  setupFirst: (req, role) => setupFirst_(req, role)
};
const VIEWER_OK_ = { login: 1, logout: 1, all: 1, stats: 1, read: 1, dataDue: 1, report44: 1, getSettings: 1, jobStatus: 1 };
const STAFF_DENY_ = { cohortKeys: 1, setCohortKey: 1, tgTest: 1, tgChats: 1, installJobs: 1, runDaily: 1 };
/** 역할마다 할 수 있는 일 */
function actionFor_(role, action) {
  if (SELF_ACTIONS[action]) return async (req) => (await SELF_ACTIONS[action](req, role));
  if (role.type === 'cohort') return COHORT_ACTIONS[action] ? async (req) => (await COHORT_ACTIONS[action](req, role.cohort)) : null;
  if (role.type === 'admin') { if (ADMIN_X[action]) return async (req) => (await ADMIN_X[action](req, role)); return ACTIONS[action] || null; }
  if (role.type === 'staff') {
    if (STAFF_DENY_[action] || ADMIN_X[action]) return null;
    if (action === 'saveSettings') return req => { const s = Object.assign({}, req.settings || {}); delete s.tg; delete s.sec; return { settings: stripSettings_(ACTIONS.saveSettings({ settings: s }).settings) }; };
    if (action === 'getSettings') return () => ({ settings: stripSettings_(settings_()) });
    return ACTIONS[action] || null;
  }
  if (role.type === 'viewer') {
    if (!VIEWER_OK_[action]) return null;
    if (action === 'all') return req => { const r = ACTIONS.all(req), d = Object.assign({}, r.data); d.student = maskPII_(d.student); d.staff = maskPII_(d.staff); d.survey = maskPII_(d.survey); d.prop = maskProp_(d.prop); return Object.assign({}, r, { data: d }); };
    if (action === 'read') return req => ({ rows: req.table === 'prop' ? maskProp_(readTable_('prop')) : ['student', 'staff', 'survey'].indexOf(req.table) >= 0 ? maskPII_(readTable_(req.table)) : readTable_(req.table) });
    if (action === 'getSettings') return () => ({ settings: stripSettings_(settings_()) });
    return ACTIONS[action];
  }
  return null;
}

// ───────── 응답 캐시: 전체 불러오기(all)를 2분 동안 저장. 쓰기가 일어나면 즉시 무효 ─────────
const READ_ONLY_ = { healthCheck: 1, login: 1, logout: 1, all: 1, stats: 1, read: 1, dataDue: 1, sendDue: 1, report44: 1, getSettings: 1, jobStatus: 1, me: 1, users: 1, audit: 1, tgLinkCode: 1 };
function cacheGen_() { const c = CacheService.getScriptCache(); let g = c.get('GEN'); if (!g) { g = String(Date.now()); c.put('GEN', g, 21600); } return g; }
function bumpCache_() { try { CacheService.getScriptCache().put('GEN', String(Date.now()) + Math.random(), 21600); } catch (e) { } }
function cached_(name, fresh, build) {
  let c, key;
  try { c = CacheService.getScriptCache(); key = name + '|' + cacheGen_(); } catch (e) { return build(); }
  if (!fresh) {
    try {
      const head = c.get(key);
      if (head) {
        const n = Number(head), parts = [];
        const got = c.getAll(Array.from({ length: n }, (_, i) => key + '#' + i));
        for (let i = 0; i < n; i++) { if (got[key + '#' + i] === undefined) { parts.length = 0; break; } parts.push(got[key + '#' + i]); }
        if (parts.length === n) return JSON.parse(parts.join(''));
      }
    } catch (e) { }
  }
  const res = build();
  try {
    const s = JSON.stringify(res), size = 25000, n = Math.ceil(s.length / size);   // 한글 3바이트 × 25000 < 100KB 칸 제한
    if (n <= 40) { const m = {}; for (let i = 0; i < n; i++) m[key + '#' + i] = s.slice(i * size, (i + 1) * size); m[key] = String(n); c.putAll(m, 1800); }
  } catch (e) { }
  return res;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ═════════ Cloudflare 이전 (1회용) ═════════ */
const CF_URL_ = 'https://seminary-center.promisingchoi.workers.dev/';
function cfDump_(extraProps) {
  const ss = ss_(), sheets = ss.getSheets().map(sh => {
    const r = sh.getLastRow(), c = sh.getLastColumn();
    const values = r && c ? sh.getRange(1, 1, r, c).getValues().map(row => row.map(v => (v instanceof Date ? { $d: v.getTime() } : v))) : [];
    return { name: sh.getName(), nrows: sh.getMaxRows(), ncols: sh.getMaxColumns(), values: values };
  });
  const props = Object.assign(PropertiesService.getScriptProperties().getProperties(), extraProps || {});
  const ids = {}; try { readTable_('sfin').forEach(r => { const id = String(r['증빙'] || ''); if (id) ids[id] = 1; }); } catch (e) { }
  const files = Object.keys(ids).map(id => { try { const f = DriveApp.getFileById(id), b = f.getBlob(); return { id: id, name: f.getName(), type: b.getContentType(), folder: '신학부 재정 증빙', created: f.getDateCreated().getTime(), data: Utilities.base64Encode(b.getBytes()) }; } catch (e) { return null; } }).filter(Boolean);
  return { sheets: sheets, props: props, files: files };
}
async function cfMigrate() {
  const P = PropertiesService.getScriptProperties();
  const sec = Utilities.getUuid().replace(/-/g, ''), key = P.getProperty('CF_BACKUP_KEY') || Utilities.getUuid().replace(/-/g, '');
  P.setProperty('CF_BACKUP_KEY', key);
  const today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  const dump = cfDump_({ TG_HOOK: sec, CF_BACKUP_KEY: key, CF_DAILY: today, LAST_DAILY: P.getProperty('LAST_DAILY') || today });
  const res = (await UrlFetchApp.fetch(CF_URL_ + '__import', { method: 'post', contentType: 'application/json', payload: JSON.stringify(dump), muteHttpExceptions: true }));
  const out = res.getContentText(); Logger.log('import: ' + res.getResponseCode() + ' ' + out + ' sheets=' + dump.sheets.length + ' files=' + dump.files.length);
  if (out.indexOf('"ok":true') < 0) throw new Error('import 실패: ' + out);
  ScriptApp.getProjectTriggers().filter(t => ['dailyJob', 'tgPoll'].indexOf(t.getHandlerFunction()) >= 0).forEach(t => ScriptApp.deleteTrigger(t));
  const w = (await tgApi_('setWebhook', { url: CF_URL_ + '?tg=' + sec, allowed_updates: ['message', 'edited_message', 'callback_query', 'my_chat_member'], max_connections: 8 }));
  Logger.log('webhook: ' + JSON.stringify(w));
  P.setProperty('CF_LIVE', '1');
  return 'done';
}
/** 매일 새벽: Cloudflare 데이터를 구글 시트에 백업 (수식 있는 시트는 건드리지 않음) */
async function cfBackupPull() {
  const key = PropertiesService.getScriptProperties().getProperty('CF_BACKUP_KEY'); if (!key) return;
  const res = (await UrlFetchApp.fetch(CF_URL_ + '__export?key=' + key, { muteHttpExceptions: true }));
  if (res.getResponseCode() !== 200) throw new Error('백업 실패 ' + res.getResponseCode());
  const dump = JSON.parse(res.getContentText()), ss = ss_(); let n = 0;
  dump.sheets.forEach(s => {
    if (!s.values.length) return;
    let sh = ss.getSheetByName(s.name); if (!sh) sh = ss.insertSheet(s.name);
    const r = sh.getLastRow(), c = sh.getLastColumn();
    if (r && c && sh.getRange(1, 1, r, c).getFormulas().some(row => row.some(f => f))) return;   // 수식 시트는 그대로
    const w = s.values.reduce((m, row) => Math.max(m, row.length), 1);
    const vals = s.values.map(row => { const o = row.map(v => (v && typeof v === 'object' && '$d' in v ? new Date(v.$d) : v)); while (o.length < w) o.push(''); return o; });
    if (sh.getMaxRows() < vals.length) sh.insertRowsAfter(sh.getMaxRows(), vals.length - sh.getMaxRows());
    if (sh.getMaxColumns() < w) sh.insertColumnsAfter(sh.getMaxColumns(), w - sh.getMaxColumns());
    sh.getRange(1, 1, Math.max(r, vals.length), Math.max(c, w)).clearContent();
    sh.getRange(1, 1, vals.length, w).setValues(vals); n++;
  });
  PropertiesService.getScriptProperties().setProperty('CF_LAST_BACKUP', new Date().toISOString() + ' ' + n);
  return n;
}
function cfBackupInstall() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'cfBackupPull').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('cfBackupPull').timeBased().everyDays(1).atHour(3).nearMinute(17).create();
  return 'ok';
}
/** 미리 시험: 같은 데이터를 시험용(staging)에 넣어 봄 (실제 운영엔 영향 없음) */
async function cfStage() {
  const dump = cfDump_({ CF_DAILY: '9999-12-31' });
  delete dump.props.TG_HOOK;
  const res = (await UrlFetchApp.fetch(CF_URL_ + '__import?db=staging&force=1', { method: 'post', contentType: 'application/json', payload: JSON.stringify(dump), muteHttpExceptions: true }));
  Logger.log('stage: ' + res.getResponseCode() + ' ' + res.getContentText() + ' bytes=' + JSON.stringify(dump).length);
}

return { doPost, doGet, dailyJob, tgPoll, setup, settings_, bumpCache_, cacheGen_, healthCheck_ };
}
