// 논산 신학부 운영센터 API — Cloudflare Worker + Durable Object(SQLite)
import { DurableObject } from 'cloudflare:workers';
import { Store, makeGas } from './gas.js';
import { makeApp } from './app.js';
import { godflixTick } from './godflix.js';

const CORS = { 'Access-Control-Allow-Origin': '*', 'Access-Control-Allow-Methods': 'GET, POST, OPTIONS', 'Access-Control-Allow-Headers': 'Content-Type' };
const DBS = new Set(['main', 'staging']);
const kstNow = () => new Date(Date.now() + 9 * 3600e3);

export class Core extends DurableObject {
  constructor(state, env) {
    super(state, env);
    this.store = new Store(state.storage.sql); this.cache = new Map(); this.q = Promise.resolve(); this.resp = new Map();
  }
  /** 요청을 하나씩 차례로 처리 (Apps Script 잠금 대신) */
  run(fn) { const p = this.q.then(fn, fn); this.q = p.catch(() => { }); return p; }
  async call(url, body) {
    const ctx = { cache: this.cache, url, sub: 0 }, G = makeGas(this.store, ctx), app = makeApp(G);
    try { return await body(app, G); } finally { this.store.flush(); }
  }
  async fetch(req) {
    const u = new URL(req.url), base = u.origin + '/' + (u.searchParams.get('db') && u.searchParams.get('db') !== 'main' ? '?db=' + u.searchParams.get('db') : '');
    if (u.pathname === '/__import') {   // 처음 한 번만: 비어 있을 때 구글 시트 전체를 넣음
      const dump = await req.json();
      return this.run(async () => {
        if (this.store.sheetNames().length && !(u.searchParams.get('force') && u.searchParams.get('db') === 'staging')) return new Response(JSON.stringify({ ok: false, error: '이미 데이터가 있어요' }), { headers: CORS });
        this.store.importAll(dump); this.cache.clear(); this.resp.clear();
        return new Response(JSON.stringify({ ok: true, sheets: this.store.sheetNames().length }), { headers: CORS });
      });
    }
    if (u.pathname === '/__export') {   // 밤마다 Apps Script가 가져가 시트에 백업
      return this.run(async () => {
        const key = this.store.loadProps().get('CF_BACKUP_KEY');
        if (!key || u.searchParams.get('key') !== key) return new Response('no', { status: 403 });
        return new Response(JSON.stringify(this.store.exportAll()), { headers: { 'Content-Type': 'application/json' } });
      });
    }
    if (u.pathname === '/__tick') return this.run(() => this.tick(base));
    if (u.pathname === '/__gf') return this.run(() => this.call(base, async (app, G) => { const P = G.PropertiesService.getScriptProperties(); return new Response(JSON.stringify({ log: P.getProperty('GODFLIX_LOG') || '', key: !!P.getProperty('GODFLIX_KEY'), at: P.getProperty('GODFLIX_AT') || '' }), { headers: CORS }); }));   // 🔗 갓플릭스 연동 상태 (비밀값 없음)
    if (req.method === 'POST') {
      const text = await req.text(), param = Object.fromEntries(u.searchParams);
      return this.run(async () => {
        // 같은 사람이 바뀐 것 없이 다시 연 전체 화면은 만들어 둔 응답을 그대로 (계산 없이)
        let rk = null;
        if (!param.tg) { try { const j = JSON.parse(text); if (j.action === 'all' && !j.fresh && j.token) rk = (this.cache.get('GEN') || {}).v + '|' + j.token + '|' + (j.cohort || ''); } catch (e) { } }
        if (rk && this.resp.has(rk)) return new Response(this.resp.get(rk), { headers: Object.assign({ 'Content-Type': 'application/json' }, CORS) });
        const out = await this.call(base, app => app.doPost({ postData: { contents: text }, parameter: param }));
        if (rk) { const gen = (this.cache.get('GEN') || {}).v; if (gen && rk.indexOf(gen + '|') === 0 && out.text.indexOf('"ok":true') >= 0) { if (this.resp.size > 30) this.resp.clear(); this.resp.set(rk, out.text); } }
        return new Response(out.text, { headers: Object.assign({ 'Content-Type': out.html ? 'text/html; charset=utf-8' : 'application/json' }, CORS) });
      });
    }
    return this.run(async () => {
      const out = await this.call(base, app => app.doGet({ parameter: Object.fromEntries(u.searchParams) }));
      return new Response(out.text, { headers: Object.assign({ 'Content-Type': out.html ? 'text/html; charset=utf-8' : 'application/json' }, CORS) });
    });
  }
  /** 5분마다: 출석방 자동 작업 · 하루 한 번(설정한 시각) 매일 작업 */
  async tick(base) {
    if (!this.store.sheetNames().length) return new Response('empty');
    const log = [];
    await this.call(base, async (app, G) => {
      try { await app.tgPoll(); log.push('poll'); } catch (e) { log.push('poll! ' + e.message); }
      const P = G.PropertiesService.getScriptProperties(), k = kstNow(), today = k.toISOString().slice(0, 10);
      let h = 21; try { h = Number(app.settings_().tg.hour) || 21; } catch (e) { }
      if (k.getUTCHours() >= h && P.getProperty('CF_DAILY') !== today) { P.setProperty('CF_DAILY', today); try { await app.dailyJob(); log.push('daily'); } catch (e) { log.push('daily! ' + e.message); } }
      try { const g = await godflixTick(G); if (g) { log.push(g); P.setProperty('GODFLIX_LOG', k.toISOString().slice(0, 16) + ' ' + g); } } catch (e) { log.push('gf! ' + e.message); P.setProperty('GODFLIX_LOG', k.toISOString().slice(0, 16) + ' gf! ' + e.message); }   // 🔗 갓플릭스 명단 연동
    });
    return new Response(log.join(' '));
  }
}

export default {
  async fetch(req, env) {
    if (req.method === 'OPTIONS') return new Response(null, { status: 204, headers: CORS });
    const u = new URL(req.url), db = u.searchParams.get('db') || 'main';
    if (!DBS.has(db)) return new Response('no db', { status: 400 });
    if (u.pathname === '/__tick') return new Response('no', { status: 403 });   // 자동 작업은 안에서만
    return env.CORE.get(env.CORE.idFromName(db)).fetch(req);
  },
  async scheduled(ev, env, ctx) {
    const stub = env.CORE.get(env.CORE.idFromName('main'));
    ctx.waitUntil(stub.fetch('https://seminary/__tick'));
  }
};
