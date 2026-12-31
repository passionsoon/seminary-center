// 🔗 갓플릭스 명단 연동 (데이터센터 → 갓플릭스)
//  · 진행중·모집중 기수와 그 수강생 명단을 갓플릭스로 보냄 (10분마다, 바뀐 게 있을 때만 · 6시간마다 확인차 한 번)
//  · 예전에는 구글 시트(Apps Script)에서 보냈는데, 데이터가 Cloudflare로 옮겨 와서 여기서 보냄
const GODFLIX_API = 'https://unagmymwgmyrfnpjelyj.supabase.co/functions/v1/api';
const STATES = ['진행중', '모집중'];
const EVERY = 10 * 60e3, RECHECK = 6 * 3600e3;

export function godflixSnapshot(G) {
  const ss = G.SpreadsheetApp.getActive();
  const kSh = ss.getSheetByName('DB_기수'), sSh = ss.getSheetByName('DB_수강생');
  if (!kSh || !sSh) throw new Error('DB_기수 / DB_수강생 시트가 없어요');
  const kv = kSh.getDataRange().getValues(), kh = kv[0].map(String);
  const kName = kh.indexOf('기수명'), kState = kh.indexOf('상태');
  const live = [];
  kv.slice(1).forEach(r => {
    const n = String(r[kName] || '').trim();
    if (n && STATES.indexOf(String(r[kState] || '').trim()) >= 0 && live.indexOf(n) < 0) live.push(n);
  });
  const sv = sSh.getDataRange().getValues(), sh = sv[0].map(String);
  const col = n => sh.indexOf(n);
  const cId = col('수강생ID'), cK = col('기수명'), cN = col('이름'), cDrop = col('탈락일'), cStage = col('현재단계(자동)'), cPid = col('사람ID'), cArc = col('보관일');
  const by = {}; live.forEach(n => { by[n] = []; });
  sv.slice(1).forEach(r => {
    const k = String(r[cK] || '').trim();
    if (!by[k]) return;
    const name = String(r[cN] || '').replace(/\s+/g, ' ').trim();
    if (!name) return;
    if (cArc >= 0 && String(r[cArc] || '').trim()) return;          // 보관(삭제)된 행
    const pid = String((cPid >= 0 && r[cPid]) || r[cId] || '').trim();
    if (!pid) return;
    const out = (cDrop >= 0 && String(r[cDrop] || '').trim() !== '') || (cStage >= 0 && String(r[cStage] || '').trim() === '탈락');
    by[k].push({ pid, name, out });
  });
  return live.map(n => ({ name: n, students: by[n] }));
}

async function post_(G, obj) {
  const res = await G.UrlFetchApp.fetch(GODFLIX_API, { method: 'post', contentType: 'text/plain;charset=utf-8', payload: JSON.stringify(obj), muteHttpExceptions: true });
  try { return JSON.parse(res.getContentText()); } catch (e) { return { success: false, error: '응답 오류 ' + res.getResponseCode() }; }
}
// 연결 열쇠: 없으면 새로 만들어 연결 (갓플릭스가 아직 연결 전일 때만 받아 줌)
async function pair_(G, P) {
  let key = P.getProperty('GODFLIX_KEY');
  if (!key) { key = (G.Utilities.getUuid() + G.Utilities.getUuid()).replace(/-/g, ''); P.setProperty('GODFLIX_KEY', key); }
  const r = await post_(G, { action: 'g_dc_pair', key });
  return r && r.success ? key : null;
}

export async function godflixTick(G, force) {
  const P = G.PropertiesService.getScriptProperties();
  const now = Date.now(), lastTry = Number(P.getProperty('GODFLIX_TRY') || 0);
  if (!force && now - lastTry < EVERY - 30e3) return '';
  P.setProperty('GODFLIX_TRY', String(now));
  let key = P.getProperty('GODFLIX_KEY');
  if (!key && !(key = await pair_(G, P))) return 'gf: 연결 대기';
  const snap = godflixSnapshot(G);
  const body = JSON.stringify(snap);
  const hash = G.Utilities.base64Encode(G.Utilities.computeDigest(G.Utilities.DigestAlgorithm.SHA_256, body, G.Utilities.Charset.UTF_8).map(b => b & 255));
  const lastAt = Number(P.getProperty('GODFLIX_AT') || 0);
  if (!force && hash === P.getProperty('GODFLIX_HASH') && now - lastAt < RECHECK) return 'gf: 그대로';
  let r = await post_(G, { action: 'g_dc_sync', src: 'cf', key, cohorts: snap });
  if (r && !r.success && /열쇠/.test(String(r.error || '')) && (key = await pair_(G, P))) r = await post_(G, { action: 'g_dc_sync', src: 'cf', key, cohorts: snap });
  if (r && r.success) {
    P.setProperty('GODFLIX_HASH', hash); P.setProperty('GODFLIX_AT', String(now));
    return 'gf: 보냄 +' + (r.added || []).length + ' -' + (r.removed || []).length;
  }
  P.deleteProperty('GODFLIX_HASH');
  return 'gf! ' + (r ? r.error : '');
}
