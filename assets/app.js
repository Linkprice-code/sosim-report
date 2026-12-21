/* 소심한호랑이 광고 리포트
 * - 네이버 SA / GFA / ADVoost : 네이버에서 내려받은 CSV 원본을 data/YYYY-MM/ 에 올리면 브라우저에서 바로 집계
 * - META : data/YYYY-MM/meta.json (Meta 광고 계정 연동으로 생성, 광고 × 일자 단위 rows)
 * - 상단 "파일 업로드"로 CSV/ZIP/JSON을 선택하면 저장 없이 즉시 미리보기 (같은 날짜는 덮어쓰고 새 날짜는 이어붙임)
 * - 기간 선택: 시작일~종료일, 하루 단위 이동, 직전 같은 길이 기간과 비교
 */
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const num = v => { const n = parseFloat(String(v ?? '').replace(/,/g, '')); return isNaN(n) ? 0 : n; };
const int = v => Math.round(v || 0).toLocaleString('ko-KR');
const won = v => int(v) + '원';
const pct = v => (isFinite(v) ? v : 0).toFixed(2) + '%';
const roasF = v => (isFinite(v) ? Math.round(v) : 0).toLocaleString('ko-KR') + '%';
const shortN = v => v >= 1e8 ? +(v / 1e8).toFixed(1) + '억' : v >= 1e4 ? +(v / 1e4).toFixed(v >= 1e5 ? 0 : 1) + '만' : int(v);
const h = (tag, cls, html) => { const e = document.createElement(tag); if (cls) e.className = cls; if (html != null) e.innerHTML = html; return e; };

/* 날짜 */
const dotDate = s => { const m = String(s || '').match(/(\d{4})\s*[.\-\/]\s*(\d{1,2})\s*[.\-\/]\s*(\d{1,2})/); return m ? `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}` : ''; };
const toD = s => new Date(s + 'T00:00:00Z');
const iso = d => d.toISOString().slice(0, 10);
const addDays = (s, n) => { const d = toD(s); d.setUTCDate(d.getUTCDate() + n); return iso(d); };
const spanDays = (s, e) => Math.round((toD(e) - toD(s)) / 864e5) + 1;
const WD = '일월화수목금토';
const dLabel = s => `${s.replace(/-/g, '.')} (${WD[toD(s).getUTCDay()]})`;
const md = s => s.slice(5).replace('-', '.');

// sa.csv = 검색어 없는 보고서(합계 기준), sa_keyword.csv = 검색어 포함 보고서(검색어 분석용)
// coupang.csv = 쿠팡 광고 보고서(일자 × 캠페인 × 상품 × 지면 × 키워드), data/coupang_sales.csv = 쿠팡 전체매출(일·주·월 단위 수기 입력)
const FILES = { sa: 'sa.csv', saKw: 'sa_keyword.csv', gfaC: 'gfa_campaign.csv', gfaA: 'gfa_adgroup.csv', adv: 'advoost.csv', cp: 'coupang.csv' };
const LABEL = { sa: '네이버 SA', saKw: '네이버 SA', gfaC: 'GFA 캠페인', gfaA: 'GFA 광고그룹', adv: 'ADVoost 상품', cp: '쿠팡', cpSales: '쿠팡 전체매출', metaRows: 'META', notes: '코멘트' };
// 엑셀이 숫자를 지수 표기로 내보낸 경우: "2.0261214E7" → "20261214", "8.6274416716E10" → "86274416716", "853.0" → "853"
const sciInt = s => { const t = String(s ?? '').trim(); return /^\d+(\.\d+)?E\+?\d+$/i.test(t) || /^\d+\.0+$/.test(t) ? Number(t).toFixed(0) : t; };
// 20261207 / 46363(엑셀 일련번호) / 2.0261207E7 / 2026.12.07. / 2026-12-07 모두 허용
const anyDate = s => {
  const t = sciInt(s);
  if (/^\d{8}$/.test(t)) return `${t.slice(0, 4)}-${t.slice(4, 6)}-${t.slice(6, 8)}`;
  if (/^\d{5}(\.0+)?$/.test(t)) return new Date(Date.UTC(1899, 11, 30) + parseInt(t, 10) * 864e5).toISOString().slice(0, 10);
  return dotDate(t);
};
// 쿠팡 상품명 줄이기: "소심한호랑이 고양이 버터링 터널,중형,중형,1개,1개" → "고양이 버터링 터널 · 중형 · 1개"
const cpName = s => {
  const p = String(s || '').replace(/^소심한\s?호랑이\s*/, '').split(',').map(x => x.trim()).filter(Boolean);
  return p.filter((x, i) => i === 0 || x !== p[i - 1]).join(' · ');
};
let D = {};
let B = { mn: null, mx: null };
let RANGE = { s: null, e: null };
let MONTHS = [];

/* ---------- 파싱 ---------- */
function parseCSV(t) {
  const rows = []; let r = [], f = '', q = false;
  for (let i = 0; i < t.length; i++) {
    const c = t[i];
    if (q) { if (c === '"') { if (t[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += c; }
    else if (c === '"') q = true;
    else if (c === ',') { r.push(f); f = ''; }
    else if (c === '\n') { r.push(f.replace(/\r$/, '')); rows.push(r); r = []; f = ''; }
    else f += c;
  }
  if (f || r.length) { r.push(f.replace(/\r$/, '')); rows.push(r); }
  return rows;
}
function decode(buf) {
  const u8 = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
  let t = new TextDecoder('utf-8').decode(u8);
  if ((t.match(/�/g) || []).length > 5) { try { t = new TextDecoder('euc-kr').decode(u8); } catch (e) {} }
  return t.replace(/^﻿/, '');
}
function splitAge(s) {
  const m = String(s || '').trim().match(/^(.*?)\s*(여성|남성)$/);
  return m ? { age: m[1] || '알 수 없음', gender: m[2] } : { age: s || '알 수 없음', gender: '알 수 없음' };
}
// 같은 날짜는 새 파일로 교체, 다른 날짜는 이어붙임 (하루치 파일을 매일 올려도 누적됨)
let BASE = null;   // 저장된 업로드를 다시 반영할 때: data 폴더에 이미 있는 날짜(종류별)는 건드리지 않음
let REC = null;    // 파일 하나가 어떤 종류·날짜를 담고 있는지 기록 (공유 업로드 정리용)
let READN = -1;    // 마지막 파일에서 읽은 행 수. 0이면 "인식 못 함"으로 처리해 기존 데이터를 지우지 않음
function setRows(type, rows) {
  READN = rows.length;
  if (!rows.length) return;   // 빈 결과로 기존 데이터를 덮어쓰지 않음
  if (REC) { const s = REC[type] || (REC[type] = new Set()); rows.forEach(r => s.add(r.date || '*')); }
  if (BASE && BASE[type]) rows = rows.filter(r => !r.date || !BASE[type].has(r.date));
  const old = D[type], dated = rows.length && rows.every(r => r.date);
  if (old && dated && old.every(r => r.date)) {
    const ds = new Set(rows.map(r => r.date));
    D[type] = old.filter(r => !ds.has(r.date)).concat(rows);
  } else D[type] = rows;
}
// 헤더로 파일 종류를 자동 판별
function ingest(text) { return ingestRows(parseCSV(text)); }
function ingestRows(rows) {
  // 쿠팡 전체매출 (시작일, 종료일, 전체매출)
  const si = rows.slice(0, 6).findIndex(r => r.includes('전체매출') && r.includes('시작일'));
  if (si >= 0) {
    const H = rows[si], g = (r, n) => r[H.indexOf(n)];
    const list = rows.slice(si + 1).map(r => ({ s: anyDate(g(r, '시작일')), e: anyDate(g(r, '종료일')), v: num(g(r, '전체매출')) })).filter(x => x.s && x.e);
    if (!list.length) return null;   // 날짜를 못 읽으면 기존 값 유지
    if (REC) REC.cpSales = new Set(['*']);
    D.cpSales = list;
    return 'cpSales';
  }
  const hi = rows.slice(0, 6).findIndex(r => r.includes('총비용') || r.includes('광고비'));
  if (hi < 0) return null;
  const H = rows[hi], ix = n => H.indexOf(n);
  const body = rows.slice(hi + 1).filter(r => r.length >= H.length - 1);
  const g = (r, n) => ix(n) < 0 ? undefined : r[ix(n)];
  let type;
  if (H.includes('광고비') && (H.includes('광고 노출 지면') || H.includes('광고집행 옵션ID'))) type = 'cp';
  else if (H.includes('캠페인유형')) type = H.includes('검색어') ? 'saKw' : 'sa';
  else if (H.includes('쇼핑몰 상품 ID')) type = 'adv';
  else if (H.includes('광고 그룹 이름')) type = 'gfaA';
  else if (H.includes('캠페인 이름')) type = 'gfaC';
  else return null;

  if (type === 'cp') {
    // 주문·매출은 쿠팡 보고서 기본인 14일 기준
    // XLSX는 끝쪽 빈 칸이 잘려 열 수가 짧을 수 있어 날짜로만 거름
    setRows('cp', rows.slice(hi + 1).map(r => ({
      date: anyDate(g(r, '날짜')), type: g(r, '광고유형') || '', camp: g(r, '캠페인명') || '', grp: g(r, '광고그룹') || '',
      pid: sciInt(g(r, '광고집행 옵션ID')), prod: g(r, '상품간략') || cpName(g(r, '광고집행 상품명')),
      place: g(r, '광고 노출 지면') || '', kw: g(r, '키워드') || '-',
      imp: num(g(r, '노출수')), clk: num(g(r, '클릭수')), cost: num(g(r, '광고비')),
      cv: num(g(r, '총 주문수(14일)')), rev: num(g(r, '총 전환매출액(14일)')), qty: num(g(r, '총 판매수량(14일)')), cart: 0
    })).filter(r => r.date));
  } else if (type === 'sa' || type === 'saKw') {
    const pm = (rows[0][0] || '').match(/(\d{4}\.\d{2}\.\d{2})\.?\s*~\s*(\d{4}\.\d{2}\.\d{2})/);
    const per = pm ? [dotDate(pm[1]), dotDate(pm[2])] : null;
    const dc = ['일별', '일자', '날짜', '기간', '일'].find(n => H.includes(n));
    const fixed = !dc && per && per[0] === per[1] ? per[0] : '';   // 하루치 보고서는 그 날짜로
    const list = body.map(r => ({
      date: dc ? dotDate(g(r, dc)) : fixed,
      type: g(r, '캠페인유형'), camp: g(r, '캠페인'), grp: g(r, '광고그룹'), media: g(r, '매체이름'),
      sc: g(r, '검색/콘텐츠 매체'), dev: g(r, 'PC/모바일 매체'), kw: g(r, '검색어'),
      imp: num(g(r, '노출수')), clk: num(g(r, '클릭수')), cost: num(g(r, '총비용')),
      cv: num(g(r, '구매완료 전환수')), rev: num(g(r, '구매완료 전환매출액(원)')), cart: 0
    }));
    setRows(type, list);
    const S = saAll();
    D.saPeriod = !S || S.every(r => r.date) ? null : per;
  } else {
    const nocv = !H.includes('구매완료 수');   // 전환 항목 없이 받은 보고서
    const base = r => ({
      camp: g(r, '캠페인 이름'), date: dotDate(g(r, '기간')), nocv,
      cost: num(g(r, '총비용')), imp: num(g(r, '노출수')), clk: num(g(r, '클릭수')),
      cv: num(g(r, '구매완료 수')), rev: num(g(r, '구매완료 전환매출액')), cart: num(g(r, '장바구니 담기 수'))
    });
    if (type === 'adv') setRows('adv', body.map(r => ({ ...base(r), name: g(r, '상품명'), pid: g(r, '쇼핑몰 상품 ID'), nid: g(r, '네이버쇼핑 상품 ID') })));
    else setRows(type, body.map(r => ({ ...base(r), ...splitAge(g(r, '연령 및 성별')), place: (g(r, '게재 위치') || '').replace(/^네이버\+\s*>\s*/, ''), obj: g(r, '캠페인 목적') || '', grp: g(r, '광고 그룹 이름') || '' })));
  }
  return READN === 0 ? null : type;   // 한 줄도 못 읽은 파일은 "인식 못 함" → 기존 데이터 유지
}
function setMeta(j) {
  D.meta = j;
  if (Array.isArray(j.rows)) setRows('metaRows', j.rows.map(x => ({
    date: dotDate(x.date), camp: x.campaign || '', adset: x.adset || '', ad: x.ad || '', thumb: x.thumb || '',
    cost: num(x.spend), imp: num(x.impressions), clk: num(x.clicks), cart: num(x.cart), cv: num(x.purchases), rev: num(x.revenue)
  })));
}

/* ---------- ZIP (네이버 GFA 다운로드 파일) ---------- */
async function unzip(buf) {
  const dv = new DataView(buf); let e = buf.byteLength - 22;
  while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new Error('zip');
  const n = dv.getUint16(e + 10, true); let p = dv.getUint32(e + 16, true); const out = [];
  for (let i = 0; i < n; i++) {
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
    const nl = dv.getUint16(p + 28, true), el = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
    const name = new TextDecoder().decode(new Uint8Array(buf, p + 46, nl)); p += 46 + nl + el + cl;
    const data = new Uint8Array(buf, off + 30 + dv.getUint16(off + 26, true) + dv.getUint16(off + 28, true), csize);
    const bytes = method === 0 ? data : new Uint8Array(await new Response(new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer());
    out.push({ name, bytes });
  }
  return out;
}

// XLSX(쿠팡 광고 보고서) → 시트별 2차원 배열 (숨김 포함, 통합문서 순서)
async function xlsxSheets(buf) {
  const files = {}; for (const e of await unzip(buf)) files[e.name.replace(/\\/g, '/')] = e.bytes;
  const txt = n => files[n] ? new TextDecoder().decode(files[n]) : '';
  const un = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, n) => String.fromCharCode(+n)).replace(/&amp;/g, '&');
  const ss = [...txt('xl/sharedStrings.xml').matchAll(/<si>([\s\S]*?)<\/si>/g)].map(m => un([...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(t => t[1]).join('')));
  const rels = {}; for (const m of txt('xl/_rels/workbook.xml.rels').matchAll(/<Relationship\b[^>]*>/g)) { const id = (m[0].match(/Id="([^"]+)"/) || [])[1], t = (m[0].match(/Target="([^"]+)"/) || [])[1]; if (id && t) rels[id] = 'xl/' + t.replace(/^\/?xl\//, ''); }
  const order = [...txt('xl/workbook.xml').matchAll(/<sheet\b[^>]*r:id="([^"]+)"/g)].map(m => rels[m[1]]).filter(Boolean);
  const colN = s => { let n = 0; for (const c of s) n = n * 26 + c.charCodeAt(0) - 64; return n - 1; };
  return order.map(f => [...txt(f).matchAll(/<row\b[^>]*>([\s\S]*?)<\/row>/g)].map(m => {
    const r = [];
    for (const c of m[1].matchAll(/<c r="([A-Z]+)\d+"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const t = (c[2].match(/t="(\w+)"/) || [])[1], inner = c[3] || '';
      let v = (inner.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
      if (t === 's') v = ss[+v]; else if (t === 'inlineStr') v = un([...inner.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(x => x[1]).join('')); else if (v != null) v = un(v);
      r[colN(c[1])] = v ?? '';
    }
    return Array.from(r, x => x ?? '');
  }));
}

/* ---------- 집계 · 기간 ---------- */
function met(o) {
  o.ctr = o.imp ? o.clk / o.imp * 100 : 0; o.cpc = o.clk ? o.cost / o.clk : 0;
  o.roas = o.cost ? o.rev / o.cost * 100 : 0; o.cpa = o.cv ? o.cost / o.cv : 0; o.cvr = o.clk ? o.cv / o.clk * 100 : 0;
  return o;
}
function agg(rows, key) {
  const m = new Map();
  for (const r of rows) {
    const k = typeof key === 'function' ? key(r) : r[key];
    let o = m.get(k);
    if (!o) { o = { key: k, r, cost: 0, imp: 0, clk: 0, cv: 0, rev: 0, cart: 0 }; m.set(k, o); }
    o.cost += r.cost; o.imp += r.imp; o.clk += r.clk; o.cv += r.cv; o.rev += r.rev; o.cart += r.cart || 0;
  }
  return [...m.values()].map(met);
}
const total = rows => agg(rows || [], () => 'all')[0] || met({ cost: 0, imp: 0, clk: 0, cv: 0, rev: 0, cart: 0 });
const saAll = () => D.sa || D.saKw || null;   // 합계는 검색어 없는 보고서 우선
const isAdv = r => /ADVoost/i.test(r.obj) || /애드부스트/.test(r.camp);
// GFA 합계는 캠페인 보고서 기준. 단, 캠페인 보고서가 전환 항목 없이 받아진 날짜는 광고그룹 보고서로 대체
const gfaNoCvDays = () => D.gfaC && D.gfaA ? [...new Set(D.gfaC.filter(r => r.nocv).map(r => r.date))].filter(d => D.gfaA.some(r => r.date === d && !r.nocv)).sort() : [];
const gfaAll = () => {
  if (!D.gfaC) return D.gfaA || null;
  const bad = new Set(gfaNoCvDays());
  // 캠페인 보고서에 아예 없는 날짜도 광고그룹 보고서로 채움
  if (D.gfaA) { const cd = new Set(D.gfaC.map(r => r.date)); for (const r of D.gfaA) if (!cd.has(r.date)) bad.add(r.date); }
  if (!bad.size) return D.gfaC.filter(r => !isAdv(r));
  return D.gfaC.filter(r => !isAdv(r) && !bad.has(r.date)).concat(D.gfaA.filter(r => !isAdv(r) && bad.has(r.date)));
};
const advAll = () => D.adv || (D.gfaC && D.gfaC.some(isAdv) ? D.gfaC.filter(isAdv) : null);

function bounds() {
  let mn = null, mx = null;
  for (const k of ['sa', 'saKw', 'cp', 'gfaC', 'gfaA', 'adv', 'metaRows']) for (const r of D[k] || []) if (r.date) {
    if (!mn || r.date < mn) mn = r.date; if (!mx || r.date > mx) mx = r.date;
  }
  if (!mn && D.saPeriod) [mn, mx] = D.saPeriod;
  return { mn, mx };
}
const span = () => RANGE.s ? spanDays(RANGE.s, RANGE.e) : 0;
const isFull = () => !B.mn || (RANGE.s === B.mn && RANGE.e === B.mx);
const inR = r => !r.date || !RANGE.s || (r.date >= RANGE.s && r.date <= RANGE.e);
const F = rows => rows ? rows.filter(inR) : null;
const dated = rows => !!rows && rows.length > 0 && rows.every(r => r.date);
// 직전 같은 길이 기간 (데이터가 있는 구간일 때만)
// 채널마다 데이터 마지막 날이 달라서, 선택 기간 중 그 채널에 데이터가 있는 날까지만 같은 길이로 비교
function prevOf(rows) {
  if (!dated(rows) || !RANGE.s) return null;
  const last = rows.reduce((m, r) => r.date > m ? r.date : m, '');
  const e = RANGE.e < last ? RANGE.e : last;
  if (e < RANGE.s) return null;
  const n = spanDays(RANGE.s, e), ps = addDays(RANGE.s, -n), pe = addDays(RANGE.s, -1);
  if (ps < B.mn) return null;
  const P = total(rows.filter(r => r.date >= ps && r.date <= pe)); P.n = n;
  return P;
}
const cmpLabel = n => (n || span()) === 1 ? '전일 대비' : `직전 ${n || span()}일 대비`;

/* ---------- UI 조각 ---------- */
const COL = {
  cost: { k: 'cost', t: '비용', f: int, bar: true }, imp: { k: 'imp', t: '노출', f: int }, clk: { k: 'clk', t: '클릭', f: int },
  ctr: { k: 'ctr', t: 'CTR', f: pct }, cpc: { k: 'cpc', t: 'CPC', f: int }, cv: { k: 'cv', t: '구매', f: int },
  rev: { k: 'rev', t: '구매 매출', f: int }, roas: { k: 'roas', t: 'ROAS', f: roasF, roas: true }, cpa: { k: 'cpa', t: 'CPA', f: int },
  cart: { k: 'cart', t: '장바구니', f: int }, cvr: { k: 'cvr', t: '전환율', f: pct }
};
const cols = s => s.split(' ').map(k => COL[k]);
const STD = cols('cost imp clk ctr cpc cv rev roas cpa');
const SHORT = cols('cost clk cv rev roas');
const txt = (k, t, extra = {}) => ({ k, t, l: 1, s: 1, ...extra });

// [라벨, 값, 포맷, 방향(1: 오를수록 좋음, -1: 내릴수록 좋음, 0: 중립)]
const KDEF = {
  cost: ['총비용', t => t.cost, won, 0], imp: ['노출', t => t.imp, int, 0], cpm: ['CPM', t => t.imp ? t.cost / t.imp * 1000 : 0, won, -1],
  clk: ['클릭', t => t.clk, int, 0], ctr: ['CTR', t => t.ctr, pct, 1], cpc: ['CPC', t => t.cpc, won, -1],
  cart: ['장바구니', t => t.cart, v => int(v) + '건', 1], cv: ['구매', t => t.cv, v => int(v) + '건', 1], cvr: ['전환율', t => t.cvr, pct, 1],
  rev: ['구매 매출', t => t.rev, won, 1], roas: ['ROAS', t => t.roas, roasF, 1], cpa: ['CPA', t => t.cpa, won, -1],
  aov: ['객단가', t => t.cv ? t.rev / t.cv : 0, won, 1],
  // 쿠팡 전체매출(광고 + 자연) — 값이 없으면 null
  tsales: ['전체 매출', t => t.tsales ?? null, won, 1], troas: ['전체 ROAS', t => t.tsales == null || !t.cost ? null : t.tsales / t.cost * 100, roasF, 1]
};
const K10 = 'cost imp clk ctr cpc cv cvr rev roas cpa';
const K12 = 'cost imp cpm clk ctr cpc cart cv cvr rev roas cpa';
function kpis(host, T, keys, P, names = {}) {
  const ks = keys.split(' '), el = h('div', 'kpis');
  el.style.setProperty('--cols', Math.ceil(ks.length / 2));   // 항상 2줄로 균등 배치
  el.innerHTML = ks.map(k => {
    const [lb0, get, f, dir] = KDEF[k], v = get(T), lb = names[k] || lb0;
    if (v == null) return `<div class="kpi"><div class="k">${lb}</div><div class="v na">–</div><div class="d">일·주·월 단위로 선택하면 표시</div></div>`;
    let d = '';
    if (P) {
      const pv = get(P);
      if (pv != null && pv > 0) {
        const ch = (v - pv) / pv * 100, flat = Math.abs(ch) < 0.05;
        const cls = dir === 0 || flat ? '' : (ch > 0) === (dir > 0) ? 'up' : 'down';
        d = `<div class="d ${cls}">${flat ? '–' : ch > 0 ? '▲' : '▼'} ${Math.abs(ch).toFixed(1)}% · ${cmpLabel(P.n)}</div>`;
      } else d = `<div class="d">비교 데이터 없음</div>`;
    }
    return `<div class="kpi${k === 'roas' ? ' hl' : ''}"><div class="k">${lb}</div><div class="v" title="${f(v)}">${f(v)}</div>${d}</div>`;
  }).join('');
  host.appendChild(el);
}
function sec(host, title, desc) {
  const s = h('div', 'sec', `<h2>${title}</h2>${desc ? `<p class="desc">${desc}</p>` : ''}`);
  host.appendChild(s); return s;
}
function grid(host, n = 2) { const g = h('div', n === 3 ? 'grid3' : 'grid2'); host.appendChild(g); return g; }
function notes(host, key) {
  // 월간 코멘트는 기간이 딱 그 달 전체일 때만 (업로드한 코멘트는 전체 기간일 때)
  const cm = curMonth(), src = cm && D.notesBy && D.notesBy[cm] ? D.notesBy[cm] : (isFull() ? D.notes : null);
  const list = src && src[key];
  if (!list || !list.length) return;
  host.appendChild(h('div', 'notes', `<h3>이번 달 코멘트</h3><ul>${list.map(x => `<li>${esc(x)}</li>`).join('')}</ul>`));
}
function empty(host, title, msg) { host.innerHTML = `<div class="empty"><h3>${title}</h3><p>${msg}</p></div>`; }

function table(host, columns, rows, o = {}) {
  const st = { key: o.sort || 'cost', asc: !!o.asc, all: false }, limit = o.limit || 15;
  const card = h('div', 'card'); host.appendChild(card);
  if (o.title) card.appendChild(h('p', 'chart-title', o.title));
  const box = h('div'); card.appendChild(box);
  if (!rows.length) { box.innerHTML = '<p class="desc">선택한 기간에 데이터가 없어요.</p>'; return; }
  const maxBar = Math.max(1, ...rows.map(r => r.cost || 0));
  const val = (c, r) => c.get ? c.get(r) : r[c.k];
  const cell = (c, r) => {
    const v = val(c, r);
    if (c.s) return `<td class="l name" title="${esc(v)}">${c.html ? c.html(r) : esc(v)}</td>`;
    if (c.bar) return `<td><span class="barw"><span class="bar" style="width:${Math.max(1, (v || 0) / maxBar * 70)}px"></span>${c.f(v)}</span></td>`;
    let cls = '';
    if (c.roas && o.avg && r.cost > 0) cls = v >= o.avg * 1.3 ? 'roas-hi' : v < o.avg * 0.7 ? 'roas-lo' : '';
    return `<td class="${cls}">${c.f(v)}</td>`;
  };
  function draw() {
    const sc = columns.find(c => c.k === st.key) || columns[0];
    const sorted = [...rows].sort((a, b) => {
      const x = val(sc, a), y = val(sc, b);
      const d = typeof x === 'string' ? String(x).localeCompare(String(y), 'ko') : (x || 0) - (y || 0);
      return st.asc ? d : -d;
    });
    const shown = st.all ? sorted : sorted.slice(0, limit);
    let s = '<div class="tbl-wrap"><table><thead><tr>' + columns.map(c =>
      `<th data-k="${c.k}" class="${c.l ? 'l' : ''} ${st.key === c.k ? 'sorted' + (st.asc ? ' asc' : '') : ''}">${c.t}</th>`).join('') + '</tr></thead><tbody>';
    s += shown.map(r => '<tr>' + columns.map(c => cell(c, r)).join('') + '</tr>').join('') + '</tbody>';
    if (o.foot) s += '<tfoot><tr>' + columns.map((c, i) => i === 0 ? '<td>합계</td>' : c.l ? '<td></td>' : `<td>${c.f(o.foot[c.k])}</td>`).join('') + '</tr></tfoot>';
    s += '</table></div>';
    if (rows.length > limit) s += `<button class="more">${st.all ? '접기' : `전체 ${rows.length}개 보기`}</button>`;
    box.innerHTML = s;
    box.querySelectorAll('th').forEach(th => th.onclick = () => {
      const k = th.dataset.k; if (st.key === k) st.asc = !st.asc; else { st.key = k; st.asc = !!columns.find(c => c.k === k).l; } draw();
    });
    const b = box.querySelector('.more'); if (b) b.onclick = () => { st.all = !st.all; draw(); };
  }
  draw();
}

/* ---------- 차트 (단일 축, 호버 툴팁) ---------- */
const tip = $('#tip');
function showTip(e, html) {
  tip.innerHTML = html; tip.hidden = false;
  const w = tip.offsetWidth, x = e.clientX + 14 + w > innerWidth ? e.clientX - w - 14 : e.clientX + 14;
  tip.style.left = x + 'px'; tip.style.top = (e.clientY + 14) + 'px';
}
const hideTip = () => { tip.hidden = true; };
function niceMax(v) { if (v <= 0) return 1; const p = Math.pow(10, Math.floor(Math.log10(v))); for (const m of [1, 1.2, 1.5, 2, 2.5, 3, 4, 5, 6, 8, 10]) if (m * p >= v) return m * p; return 10 * p; }
function chart(host, title, pts, o = {}) {
  const type = o.type || 'bar', color = o.color || 'var(--s1)', f = o.f || won, tick = o.tick || shortN;
  const card = h('div', 'card', `<p class="chart-title">${title}</p><div class="chart"></div>`); host.appendChild(card);
  const el = card.querySelector('.chart'); const n = pts.length; if (!n) return;
  const W = 560, H = 210, L = 46, R = 10, T = 10, Bm = 26, iw = W - L - R, ih = H - T - Bm, bw = iw / n;
  const max = niceMax(Math.max(0, ...pts.map(p => p.y)));
  const y = v => T + ih - (v / max) * ih, xc = i => L + bw * i + bw / 2;
  let s = `<svg viewBox="0 0 ${W} ${H}" role="img" aria-label="${esc(title)}">`;
  for (let g = 0; g <= 4; g++) { const v = max * g / 4, yy = y(v); s += `<line x1="${L}" x2="${W - R}" y1="${yy}" y2="${yy}" stroke="${g ? '#e7e7e7' : '#c2c2c2'}"/><text x="${L - 6}" y="${yy + 4}" text-anchor="end">${tick(v)}</text>`; }
  const step = Math.ceil(n / 8);
  pts.forEach((p, i) => { if (i % step === 0) s += `<text x="${xc(i)}" y="${H - 6}" text-anchor="middle">${p.x}</text>`; });
  if (type === 'bar') {
    const w = Math.max(2, Math.min(18, bw - 4));
    pts.forEach((p, i) => {
      const yy = y(p.y), hh = T + ih - yy, r = Math.min(4, w / 2, hh), x = xc(i) - w / 2;
      if (hh > 0.5) s += `<path d="M${x},${T + ih}V${yy + r}Q${x},${yy} ${x + r},${yy}H${x + w - r}Q${x + w},${yy} ${x + w},${yy + r}V${T + ih}Z" fill="${color}"/>`;
    });
  } else {
    s += `<path d="${pts.map((p, i) => `${i ? 'L' : 'M'}${xc(i)},${y(p.y)}`).join('')}" fill="none" stroke="${color}" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>`;
    if (n <= 14) pts.forEach((p, i) => s += `<circle cx="${xc(i)}" cy="${y(p.y)}" r="3" fill="${color}"/>`);
    if (o.ref) s += `<line x1="${L}" x2="${W - R}" y1="${y(o.ref)}" y2="${y(o.ref)}" stroke="#8d8d8d" stroke-dasharray="4 4"/><text x="${L + 4}" y="${T + 10}">점선 = 기간 평균 ${tick(o.ref)}</text>`;
    s += `<line class="xh" y1="${T}" y2="${T + ih}" stroke="#8d8d8d" stroke-dasharray="3 3" visibility="hidden"/><circle class="dot" r="5" fill="${color}" stroke="#fff" stroke-width="2" visibility="hidden"/>`;
  }
  pts.forEach((p, i) => s += `<rect class="hit" data-i="${i}" x="${L + bw * i}" y="${T}" width="${bw}" height="${ih}" fill="transparent"/>`);
  el.innerHTML = s + '</svg>';
  const xh = el.querySelector('.xh'), dot = el.querySelector('.dot');
  el.querySelectorAll('.hit').forEach(rc => {
    const i = +rc.dataset.i, p = pts[i];
    rc.onmousemove = e => {
      showTip(e, `${p.label || p.x}<br><b>${f(p.y)}</b>${p.tip ? '<br>' + p.tip : ''}`);
      if (xh) { xh.setAttribute('x1', xc(i)); xh.setAttribute('x2', xc(i)); xh.setAttribute('visibility', 'visible'); dot.setAttribute('cx', xc(i)); dot.setAttribute('cy', y(p.y)); dot.setAttribute('visibility', 'visible'); }
      else rc.setAttribute('fill', 'rgba(0,0,0,.04)');
    };
    rc.onmouseleave = () => { hideTip(); if (xh) { xh.setAttribute('visibility', 'hidden'); dot.setAttribute('visibility', 'hidden'); } else rc.setAttribute('fill', 'transparent'); };
  });
  card.addEventListener('click', e => { const rc = e.target.closest('.hit'); if (rc && o.onPick) o.onPick(pts[+rc.dataset.i]); });
  if (o.onPick) el.style.cursor = 'pointer';
}
const pickDay = p => setRange(p.key, p.key);
// 일별 차트 2개 + 일별 성과 표
function daily(host, rows, label, color = 'var(--s1)', o = {}) {
  if (!dated(rows)) return;
  const days = agg(rows, 'date').sort((a, b) => a.key.localeCompare(b.key));
  const s = sec(host, '일별 성과', days.length > 1 ? '막대를 누르면 그날 하루만 볼 수 있어요.' : '');
  if (days.length > 1) {
    const T = total(rows), g = grid(s);
    chart(g, `${label} 일별 비용`, days.map(d => ({ key: d.key, x: md(d.key), label: dLabel(d.key), y: d.cost, tip: `구매 ${int(d.cv)}건 · 매출 ${won(d.rev)} · ROAS ${roasF(d.roas)}` })), { color, onPick: pickDay });
    chart(g, `${label} 일별 ROAS`, days.map(d => ({ key: d.key, x: md(d.key), label: dLabel(d.key), y: d.roas, tip: `비용 ${won(d.cost)} · 매출 ${won(d.rev)}` })),
      { type: 'line', color: 'var(--s2)', f: roasF, tick: v => Math.round(v) + '%', ref: T.roas, onPick: pickDay });
  }
  const foot = days.length > 1 ? total(rows) : null;
  if (foot && o.footExtra) o.footExtra(foot);
  table(s, [txt('key', '날짜', { get: r => r.key, html: r => dLabel(r.key) }), ...cols(o.cols || 'cost imp clk ctr cpc cart cv cvr rev roas cpa'), ...(o.extra || [])],
    days, { sort: 'key', limit: 31, foot, avg: total(rows).roas });
}

/* ---------- 쿠팡 전체매출: 일·주·월 단위 입력값을 겹치지 않게 이어 붙여 기간 합계를 구함 ---------- */
function salesFor(s, e) {
  const L = D.cpSales; if (!L || !L.length || !s) return null;
  const memo = new Map();
  const go = cur => {
    if (cur > e) return 0;
    if (memo.has(cur)) return memo.get(cur);
    let res = null;
    for (const x of L.filter(x => x.s === cur && x.e <= e).sort((a, b) => b.e.localeCompare(a.e))) {
      const rest = go(addDays(x.e, 1)); if (rest != null) { res = x.v + rest; break; }
    }
    memo.set(cur, res); return res;
  };
  return go(s);
}
// 월요일 시작 주차
const weekOf = d => addDays(d, -((toD(d).getUTCDay() + 6) % 7));

/* ---------- 상단 요약 ---------- */
function renderOverview() {
  const S = saAll(), saUndated = S && !dated(S);
  const tot = rows => { const r = rows && F(rows); return r && r.length ? total(r) : null; };   // 기간 안에 데이터가 없으면 '데이터 없음'
  const parts = [
    ['네이버 SA', tot(S), saUndated && !isFull()],
    ['네이버 GFA', tot(gfaAll())],
    ['ADVoost 쇼핑', tot(advAll())],
    ['쿠팡', tot(D.cp)],
    ['META 네이버 협력', tot(D.metaRows)]
  ];
  const T = met(parts.reduce((a, [, t, x]) => { if (t && !x) { a.cost += t.cost; a.rev += t.rev; a.cv += t.cv; } return a; }, { cost: 0, rev: 0, cv: 0, imp: 0, clk: 0 }));
  const excl = parts.some(p => p[2]);
  $('#overview').innerHTML =
    `<div class="ov total"><div class="k">전체 광고비${excl ? ' (SA 제외)' : ''}</div><div class="v">${won(T.cost)}</div><div class="m">매출 ${won(T.rev)} · ROAS ${roasF(T.roas)}</div></div>` +
    parts.map(([k, t, x]) => t
      ? `<div class="ov"><div class="k">${k}${x ? '<span class="pill">월 전체</span>' : ''}</div><div class="v">${won(t.cost)}</div><div class="m">ROAS ${roasF(t.roas)} · 구매 ${int(t.cv)}건</div></div>`
      : `<div class="ov empty"><div class="k">${k}</div><div class="v">${k.startsWith('META') ? '연동 대기' : '데이터 없음'}</div></div>`).join('');
}

/* ---------- 네이버 SA ---------- */
function renderSA() {
  const host = $('#tab-sa'); host.innerHTML = '';
  const all = saAll();
  if (!all) return empty(host, '네이버 SA 데이터가 없어요', '검색광고 › 보고서에서 내려받은 CSV를 data/YYYY-MM/sa.csv 로 올리거나 상단 “파일 업로드”로 선택하세요.');
  const R = F(all), T = total(R), avg = T.roas;
  if (dated(all) && !R.length) {
    const last = all.reduce((m, r) => r.date > m ? r.date : m, '');
    return empty(host, '선택한 기간에는 SA 데이터가 없어요', `지금 들어 있는 SA 데이터는 ${last.replace(/-/g, '.')}까지예요. 이 기간 ‘데일리 확인’ 보고서를 sa.csv로 넣거나 “파일 업로드”로 올려 주세요.`);
  }
  if (!dated(all) && !isFull())
    host.appendChild(h('div', 'warn', `이 SA 보고서에는 날짜 정보가 없어서 기간 선택이 적용되지 않아요. 아래는 <b>${D.saPeriod ? D.saPeriod.map(x => x.replace(/-/g, '.')).join(' ~ ') : '월 전체'}</b> 수치예요. 일별로 보려면 하루 단위 보고서나 ‘일별’ 항목을 넣은 보고서를 올려 주세요.`));
  kpis(host, T, K10, prevOf(all)); notes(host, 'sa');
  daily(host, R, 'SA');

  const g = grid(sec(host, '유형 · 디바이스별 성과', 'ROAS ▲는 평균보다 30% 이상 높은 항목, ▼는 30% 이상 낮은 항목이에요.'));
  table(g, [txt('key', '캠페인 유형'), ...SHORT], agg(R, 'type'), { foot: T, avg, title: '캠페인 유형' });
  table(g, [txt('key', '디바이스'), ...SHORT], agg(R, 'dev'), { foot: T, avg, title: 'PC / 모바일' });

  table(sec(host, '캠페인별 성과', '열 제목을 누르면 정렬돼요.'), [txt('key', '캠페인'), ...STD], agg(R, 'camp'), { foot: T, avg, limit: 30 });
  const grp = agg(R, r => r.camp + '\u0001' + r.grp);
  table(sec(host, '광고그룹별 성과', `비용 상위 순 · 총 ${grp.length}개 광고그룹`),
    [txt('g', '광고그룹', { get: r => r.r.grp }), txt('c', '캠페인', { get: r => r.r.camp }), ...STD], grp, { avg, limit: 15 });
  const media = agg(R, r => r.media + '\u0001' + r.dev);
  table(sec(host, '매체별 성과', '노출 매체 × 디바이스 기준. 전환 없이 비용만 쓰는 매체는 제외 매체 후보예요.'),
    [txt('m', '매체', { get: r => r.r.media }), txt('d', '기기', { get: r => r.r.dev }), txt('s', '구분', { get: r => r.r.sc }), ...STD], media, { avg, limit: 15 });

  const KR = D.saKw ? F(D.saKw) : [];
  if (KR.some(r => r.kw)) {
    const kws = agg(KR.filter(r => r.kw && r.kw !== '-'), 'kw');
    const g2 = grid(sec(host, '검색어 분석', '실제 유입된 검색어 기준이에요.'));
    table(g2, [txt('key', '검색어'), ...SHORT], kws.filter(k => k.rev > 0), { avg, sort: 'rev', limit: 20, title: '매출 상위 검색어' });
    table(g2, [txt('key', '검색어'), ...cols('cost clk cpc')], kws.filter(k => k.cv === 0 && k.cost > 0), { limit: 20, title: '구매 0건 · 비용 상위 검색어 (제외 키워드 후보)' });
  }
}

/* ---------- 네이버 GFA (+ADVoost) ---------- */
function renderGFA() {
  const host = $('#tab-gfa'); host.innerHTML = '';
  const Gall = gfaAll(), Aall = advAll();
  if (!Gall && !Aall) return empty(host, '네이버 GFA 데이터가 없어요', '성과형 디스플레이 › 보고서에서 내려받은 ZIP/CSV(캠페인·광고그룹·ADVoost)를 업로드하세요.');
  if (!F(Gall || []).length && !F(Aall || []).length) {
    const last = [...(Gall || []), ...(Aall || [])].reduce((m, r) => r.date > m ? r.date : m, '');
    return empty(host, '선택한 기간에는 GFA 데이터가 없어요', `${last ? `지금 들어 있는 GFA 데이터는 ${last.replace(/-/g, '.')}까지예요. ` : ''}이 기간 GFA·ADVoost 보고서를 data 폴더에 넣거나 “파일 업로드”로 올려 주세요.`);
  }
  if (Gall) {
    const G = F(Gall), T = total(G), avg = T.roas;
    const nd = gfaNoCvDays().filter(d => d >= RANGE.s && d <= RANGE.e);
    if (nd.length) host.appendChild(h('div', 'warn', `${nd.map(md).join(', ')} 캠페인 보고서에 <b>전환 항목(구매완료 수·전환매출액)이 빠져</b> 있어서, 이 날짜는 광고그룹 보고서 수치로 대신 보여드려요. 캠페인 보고서를 전환 항목 포함으로 다시 받으면 원래대로 계산돼요.`));
    kpis(host, T, K12, prevOf(Gall)); notes(host, 'gfa');
    daily(host, G, 'GFA');
    table(sec(host, '캠페인별 성과', 'ADVoost 쇼핑은 아래 별도 섹션에서 다뤄요. ROAS ▲▼는 GFA 평균 대비 ±30%.'),
      [txt('key', '캠페인'), txt('o', '목적', { get: r => r.r.obj || '-' }), ...STD, COL.cart], agg(G, 'camp'), { foot: T, avg });
    const g = grid(sec(host, '게재 위치 · 타겟별 성과'));
    table(g, [txt('key', '게재 위치'), ...SHORT], agg(G, 'place'), { avg, title: '게재 위치' });
    table(g, [txt('key', '성별'), ...SHORT], agg(G, 'gender'), { avg, title: '성별' });
    table(sec(host, '연령대별 성과'), [txt('key', '연령대'), ...STD], agg(G, 'age'), { avg, limit: 12 });
    if (D.gfaA) {
      const ga = agg(F(D.gfaA.filter(r => !isAdv(r))), r => r.camp + '\u0001' + r.grp);
      table(sec(host, '광고그룹별 성과'), [txt('g', '광고그룹', { get: r => r.r.grp }), txt('c', '캠페인', { get: r => r.r.camp }), ...STD], ga, { avg, limit: 20 });
    }
  }
  if (Aall) {
    const A = F(Aall), T = total(A), avg = T.roas;
    const s = sec(host, 'ADVoost 쇼핑', '상품별 성과. 상품번호(쇼핑몰 상품 ID)로 세팅 화면에서 바로 찾을 수 있어요.');
    kpis(s, T, K12, prevOf(Aall));
    notes(s, 'advoost');
    const g = grid(s);
    table(g, [txt('key', '캠페인'), ...SHORT], agg(A, 'camp'), { foot: T, avg, title: '캠페인' });
    if (dated(A) && new Set(A.map(r => r.date)).size > 1)
      chart(g, 'ADVoost 일별 비용', agg(A, 'date').sort((a, b) => a.key.localeCompare(b.key))
        .map(d => ({ key: d.key, x: md(d.key), label: dLabel(d.key), y: d.cost, tip: `구매 ${int(d.cv)}건 · ROAS ${roasF(d.roas)}` })), { color: 'var(--s3)', onPick: pickDay });
    if (A.length && A[0].name != null)
      table(s, [txt('key', '상품명', { get: r => r.r.name }), { k: 'pid', t: '쇼핑몰 상품 ID', l: 1, get: r => r.r.pid, f: x => x }, ...STD],
        agg(A, r => r.pid || r.name), { avg, limit: 30, title: '상품별 성과' });
  }
}

/* ---------- 쿠팡 ---------- */
const CPN = { cost: '광고비', cv: '주문', rev: '광고 매출' };
const cpCol = (k, t) => ({ ...COL[k], t });
const CPSTD = [cpCol('cost', '광고비'), COL.imp, COL.clk, COL.ctr, COL.cpc, cpCol('cv', '주문'), cpCol('rev', '광고 매출'), COL.roas, COL.cpa];
const AOV = { k: 'aov', t: '객단가', f: int, get: r => r.cv ? r.rev / r.cv : 0 };
function renderCoupang() {
  const host = $('#tab-cp'); host.innerHTML = '';
  const all = D.cp;
  if (!all) return empty(host, '쿠팡 데이터가 없어요', '쿠팡 광고센터 › 보고서에서 내려받은 광고 보고서를 data/YYYY-MM/coupang.csv 로 올리거나 상단 “파일 업로드”로 선택하세요.');
  const R = F(all);
  if (!R.length) {
    const last = all.reduce((m, r) => r.date > m ? r.date : m, '');
    return empty(host, '선택한 기간에는 쿠팡 데이터가 없어요', `지금 들어 있는 쿠팡 데이터는 ${last.replace(/-/g, '.')}까지예요.`);
  }
  const T = total(R), avg = T.roas;
  T.aov = T.cv ? T.rev / T.cv : 0;
  T.tsales = salesFor(RANGE.s, RANGE.e);
  const P = prevOf(all);
  if (P) P.tsales = salesFor(addDays(RANGE.s, -P.n), addDays(RANGE.s, -1));
  host.appendChild(h('p', 'desc cp-note', '주문·광고 매출은 쿠팡 보고서 기본인 <b>14일 기준</b>이에요. 전체 매출은 광고 외 자연 판매까지 포함한 스토어 매출(수기 입력)이에요.'));
  kpis(host, T, 'cost imp clk ctr cpc cv cvr cpa rev roas tsales troas', P, CPN); notes(host, 'coupang');

  daily(host, R, '쿠팡', 'var(--s1)', {
    cols: 'cost imp clk ctr cpc cv cvr rev roas cpa',
    extra: [{ k: 'ts', t: '전체 매출', f: v => v == null ? '–' : int(v), get: r => salesFor(r.key, r.key) }],
    footExtra: f => { f.ts = T.tsales; }
  });

  // 주차별 (월~일)
  if (span() > 7) {
    const wk = agg(R, r => weekOf(r.date)).sort((a, b) => a.key.localeCompare(b.key));
    wk.forEach(w => {
      const s = w.key < RANGE.s ? RANGE.s : w.key, e = addDays(w.key, 6) > RANGE.e ? RANGE.e : addDays(w.key, 6);
      w.s = s; w.e = e; w.ts = salesFor(s, e); w.troas = w.ts != null && w.cost ? w.ts / w.cost * 100 : null;
    });
    table(sec(host, '주차별 성과', '월요일~일요일 기준. 기간 처음·끝 주는 선택한 날짜만 집계해요.'),
      [txt('key', '주차', { get: r => r.key, html: r => `${md(r.s)} ~ ${md(r.e)}` }), ...CPSTD, AOV,
        { k: 'ts', t: '전체 매출', f: v => v == null ? '–' : int(v) }, { k: 'troas', t: '전체 ROAS', f: v => v == null ? '–' : roasF(v) }],
      wk, { sort: 'key', asc: true, limit: 20, avg, foot: { ...T, ts: T.tsales, troas: T.tsales != null && T.cost ? T.tsales / T.cost * 100 : null, aov: T.cv ? T.rev / T.cv : 0 } });
  }

  const g = grid(sec(host, '광고유형 · 노출 지면별 성과', 'ROAS ▲는 평균보다 30% 이상 높은 항목, ▼는 30% 이상 낮은 항목이에요.'));
  table(g, [txt('key', '광고유형'), ...cols('cost clk cv rev roas')], agg(R, 'type'), { foot: T, avg, title: '광고유형' });
  table(g, [txt('key', '노출 지면'), ...cols('cost clk cv rev roas')], agg(R, 'place'), { foot: T, avg, title: '노출 지면' });

  table(sec(host, '캠페인별 성과', '열 제목을 누르면 정렬돼요.'), [txt('key', '캠페인'), ...CPSTD, AOV], agg(R, 'camp'), { foot: T, avg, limit: 20 });
  const pr = agg(R, r => r.pid || r.prod);
  table(sec(host, '상품별 성과', `광고집행 옵션 기준 · 총 ${pr.length}개`),
    [txt('p', '상품', { get: r => r.r.prod }), txt('i', '옵션ID', { get: r => r.r.pid }), ...CPSTD], pr, { avg, limit: 20 });

  const KW = R.filter(r => r.kw && r.kw !== '-');
  if (KW.length) {
    const kws = agg(KW, 'kw');
    const g2 = grid(sec(host, '키워드 분석', '검색 영역에서 실제 유입된 키워드 기준이에요. 비검색 영역은 키워드가 없어 제외돼요.'));
    table(g2, [txt('key', '키워드'), ...cols('cost clk cv rev roas')], kws.filter(k => k.rev > 0), { avg, sort: 'rev', limit: 20, title: '매출 상위 키워드' });
    table(g2, [txt('key', '키워드'), ...cols('cost clk cpc')], kws.filter(k => k.cv === 0 && k.cost > 0), { limit: 20, title: '주문 0건 · 비용 상위 키워드 (제외 키워드 후보)' });
  }
}

/* ---------- META (네이버 협력) ---------- */
function renderMeta() {
  const host = $('#tab-meta'); host.innerHTML = '';
  const all = D.metaRows;
  if (!all) {
    host.innerHTML = `<div class="empty"><h3>META 광고 계정 연동 대기 중</h3>
      <p>소심한호랑이 Meta(네이버 협력) 광고 계정이 연결되면 일별 성과를 자동으로 가져와 이 탭에 채워요.</p>
      <p>표시 항목: 지출 · 노출 · 클릭 · 장바구니 · 구매 · 매출 · ROAS / 일별 추이 / 캠페인 · 광고세트 · 소재별 성과</p></div>`;
    return;
  }
  const R = F(all), T = total(R), avg = T.roas, M = D.meta || {};
  if (M.account) host.appendChild(h('p', 'desc', `<span class="pill">${esc(M.account.name)}</span> 업데이트 ${esc(M.updated || '')} · 구매/매출은 ${esc(M.attribution || 'Meta 기본 기여 설정')} 기준`));
  kpis(host, T, K12, prevOf(all)); notes(host, 'meta');
  daily(host, R, 'META');
  table(sec(host, '캠페인별 성과'), [txt('key', '캠페인'), ...STD], agg(R, 'camp'), { foot: T, avg });
  table(sec(host, '광고세트별 성과'), [txt('a', '광고세트', { get: r => r.r.adset }), txt('c', '캠페인', { get: r => r.r.camp }), ...STD], agg(R, r => r.camp + '\u0001' + r.adset), { avg, limit: 15 });
  table(sec(host, '소재별 성과'),
    [txt('a', '소재', { get: r => r.r.ad, html: r => `${r.r.thumb ? `<img class="thumb" src="${esc(r.r.thumb)}" alt="" loading="lazy" referrerpolicy="no-referrer">` : ''}${esc(r.r.ad)}` }),
      txt('s', '광고세트', { get: r => r.r.adset }), ...STD], agg(R, r => r.camp + '\u0001' + r.adset + '\u0001' + r.ad), { avg, limit: 15 });
}

/* ---------- 기간 컨트롤 ---------- */
function setRange(s, e, silent) {
  if (!B.mn) { RANGE = { s: null, e: null }; }
  else {
    if (s < B.mn) s = B.mn; if (e > B.mx) e = B.mx; if (s > e) [s, e] = [e, s];
    RANGE = { s, e };
  }
  syncCtrl(); if (!silent) render();
}
function syncCtrl() {
  const ds = $('#ds'), de = $('#de'), on = !!B.mn;
  [ds, de, $('#prev'), $('#next'), ...document.querySelectorAll('.presets button')].forEach(x => x.disabled = !on);
  if (!on) { ds.value = de.value = ''; return; }
  ds.min = de.min = B.mn; ds.max = de.max = B.mx; ds.value = RANGE.s; de.value = RANGE.e;
  $('#prev').disabled = RANGE.s <= B.mn; $('#next').disabled = RANGE.e >= B.mx;
  const n = span(), cm = curMonth(), sel = $('#month');
  if (sel) sel.value = cm && sel.querySelector(`option[value="${cm}"]`) ? cm : isFull() ? 'all' : 'custom';
  document.querySelectorAll('.presets button').forEach(b => {
    const p = b.dataset.p;
    b.classList.toggle('on', p === 'all' ? isFull() : p === '1' ? n === 1 && !isFull() : (+p === n && RANGE.e === B.mx && !isFull()));
  });
}
function shift(dir) {
  const n = span(); let s = addDays(RANGE.s, dir * n), e = addDays(RANGE.e, dir * n);
  if (s < B.mn) { s = B.mn; e = addDays(B.mn, n - 1); }
  if (e > B.mx) { e = B.mx; s = addDays(B.mx, -(n - 1)); }
  setRange(s, e);
}

/* ---------- 전체 렌더 ---------- */
function render() {
  if (RANGE.s) {
    const n = span();
    $('#period').textContent = n === 1 ? `${dLabel(RANGE.s)} 하루` : `${RANGE.s.replace(/-/g, '.')} ~ ${RANGE.e.replace(/-/g, '.')} · ${n}일`;
  } else $('#period').textContent = '데이터를 업로드해 주세요';
  $('#srcinfo').textContent = '데이터: ' + (Object.keys(LABEL).filter(k => D[k]).map(k => LABEL[k]).join(' · ') || '없음');
  renderOverview(); renderSA(); renderGFA(); renderCoupang(); renderMeta();
}
function resetRange() { B = bounds(); setRange(B.mn, B.mx); }

/* ---------- 데이터 로드 ---------- */
async function fetchBuf(u) { try { const r = await fetch(u, { cache: 'no-cache' }); return r.ok ? await r.arrayBuffer() : null; } catch (e) { return null; } }
async function fetchJSON(u) { const b = await fetchBuf(u); if (!b) return null; try { return JSON.parse(decode(b)); } catch (e) { return null; } }
// 모든 월을 한 번에 불러와 이어붙임 → 11/1~12/7처럼 월을 넘는 기간도 볼 수 있음
async function loadAll(months) {
  D = { notesBy: {} };
  const got = await Promise.all(months.map(async m => ({
    m,
    bufs: await Promise.all(Object.values(FILES).map(f => fetchBuf(`data/${m}/${f}`))),
    meta: await fetchJSON(`data/${m}/meta.json`),
    notes: await fetchJSON(`data/${m}/notes.json`)
  })));
  for (const g of got) {
    g.bufs.forEach(b => { if (b) ingest(decode(b)); });
    if (g.meta) setMeta(g.meta);
    if (g.notes) D.notesBy[g.m] = g.notes;
  }
  const sales = await fetchBuf('data/coupang_sales.csv'); if (sales) ingest(decode(sales));
}
// 데이터가 있는 월을 메뉴에 반영하고, 가장 최근 달로 이동
function toLatestMonth() {
  B = bounds();
  if (B.mn) {
    const set = new Set(MONTHS);
    for (let m = B.mn.slice(0, 7); m <= B.mx.slice(0, 7);) { set.add(m); const [y, mo] = m.split('-').map(Number); m = mo === 12 ? `${y + 1}-01` : `${y}-${String(mo + 1).padStart(2, '0')}`; }
    MONTHS = [...set].sort(); buildMonthSel();
  }
  const last = MONTHS.filter(m => B.mn && m >= B.mn.slice(0, 7) && m <= B.mx.slice(0, 7)).pop();
  if (last) setRange(...monthRange(last)); else resetRange();
}
function buildMonthSel() {
  const sel = $('#month'); sel.innerHTML = '';
  sel.appendChild(new Option('기간 직접 선택', 'custom'));
  sel.appendChild(new Option('전체 기간', 'all'));
  MONTHS.slice().reverse().forEach(m => sel.appendChild(new Option(m.replace('-', '년 ') + '월', m)));
}

/* ---------- 업로드 파일을 이 브라우저에 저장 (IndexedDB) → 새로고침·재접속해도 유지 ---------- */
const IDB = {
  db: null,
  open() {
    if (this.db) return Promise.resolve(this.db);
    return new Promise((ok, no) => {
      const r = indexedDB.open('sosim-report', 1);
      r.onupgradeneeded = () => r.result.createObjectStore('uploads', { keyPath: 'id', autoIncrement: true });
      r.onsuccess = () => ok(this.db = r.result); r.onerror = () => no(r.error);
    });
  },
  async tx(mode, fn) {
    const db = await this.open();
    return new Promise((ok, no) => { const t = db.transaction('uploads', mode), s = t.objectStore('uploads'); const r = fn(s); t.oncomplete = () => ok(r && r.result); t.onerror = () => no(t.error); });
  },
  // gh: GitHub에 올린 파일 경로(페이지 갱신 전까지 임시 보관용). 없으면 이 브라우저에만 있는 파일
  add(name, buf, gh) { return this.tx('readwrite', s => s.add({ name, buf, at: new Date().toISOString(), ...(gh ? { gh } : {}) })); },
  all() { return this.tx('readonly', s => s.getAll()); },
  del(id) { return this.tx('readwrite', s => s.delete(id)); },
  clear() { return this.tx('readwrite', s => s.clear()); }
};
async function savedInfo() {
  let all = []; try { all = await IDB.all() || []; } catch (e) {}
  const list = all.filter(x => !x.gh);
  const el = $('#saved'); if (!el) return list;
  el.hidden = !list.length;
  el.innerHTML = `이 브라우저에만 저장된 업로드 ${list.length}개 · ${GH.token ? '<button type="button" id="pushSaved">GitHub에 올리기</button> · ' : ''}<button type="button" id="clearSaved">지우기</button>`;
  if ($('#pushSaved')) $('#pushSaved').onclick = pushSaved;
  $('#clearSaved').onclick = async () => {
    if (!confirm(`이 브라우저에만 저장된 업로드 파일 ${list.length}개를 지울까요?\n(GitHub에 올라간 데이터는 그대로 남아요)`)) return;
    for (const x of list) await IDB.del(x.id);
    location.reload();
  };
  return list;
}
// 해당 월에서 데이터가 있는 범위
function monthRange(m) {
  const [y, mo] = m.split('-').map(Number);
  const end = `${m}-${String(new Date(y, mo, 0).getDate()).padStart(2, '0')}`;
  return [`${m}-01` < B.mn ? B.mn : `${m}-01`, end > B.mx ? B.mx : end];
}
// 지금 기간이 딱 한 달이면 그 월
function curMonth() {
  if (!RANGE.s) return null;
  const m = RANGE.s.slice(0, 7);
  if (RANGE.e.slice(0, 7) !== m || !MONTHS.includes(m)) return null;
  const [s, e] = monthRange(m);
  return RANGE.s === s && RANGE.e === e ? m : null;
}
function toast(msg) { const t = h('div', 'toast', msg); document.body.appendChild(t); setTimeout(() => t.remove(), 3200); }
// 파일 하나 반영 → 인식한 보고서 이름 목록
async function applyFile(name, buf) {
  const got = [];
  if (/\.xlsx$/i.test(name)) {
    for (const rows of await xlsxSheets(buf)) { const t = ingestRows(rows); if (t) { got.push(LABEL[t]); break; } }
  } else if (/\.zip$/i.test(name)) {
    for (const e of await unzip(buf)) if (/\.csv$/i.test(e.name)) { const t = ingest(decode(e.bytes)); if (t) got.push(LABEL[t]); }
  } else if (/\.json$/i.test(name)) {
    const j = JSON.parse(decode(buf));
    if (j.rows) { setMeta(j); got.push('META'); } else if (j.sa || j.gfa || j.meta) { D.notes = j; if (REC) REC.notes = new Set(['*']); got.push('코멘트'); }
  } else { const t = ingest(decode(buf)); if (t) got.push(LABEL[t]); }
  return got;
}
// 파일 반영 + 그 파일이 담은 종류·날짜 기록
async function applyRec(name, buf) {
  REC = {};
  try { const got = await applyFile(name, buf); const cov = {}; for (const k in REC) cov[k] = [...REC[k]].sort(); return { got, cov }; }
  finally { REC = null; }
}

/* ---------- GitHub 저장소에 업로드 저장 → 링크로 여는 모든 사람에게 반영 ----------
 * data/uploads/ 에 원본 파일을 그대로 올리고 data/uploads.json(목록)에 순서대로 기록.
 * 페이지를 열면 data 폴더 → uploads.json 순서대로 반영(나중 파일이 같은 날짜를 덮어씀).
 * 새 파일이 예전 업로드의 종류·날짜를 모두 포함하면 예전 파일은 목록과 저장소에서 지워 정리.
 * 토큰은 이 브라우저(localStorage)에만 저장. 토큰이 없는 사람은 보기만 가능. */
const GH = {
  KEY: 'sosim-gh-token',
  repo() {
    const host = location.hostname.match(/^([^.]+)\.github\.io$/);
    const seg = location.pathname.split('/').filter(Boolean)[0];
    return host && seg ? { o: host[1], r: seg } : { o: 'linkprice-code', r: 'sosim-report' };
  },
  get token() { try { return localStorage.getItem(this.KEY) || ''; } catch (e) { return ''; } },
  set token(v) { try { v ? localStorage.setItem(this.KEY, v) : localStorage.removeItem(this.KEY); } catch (e) {} },
  async api(path, opt = {}, tok = this.token) {
    const { o, r } = this.repo();
    const res = await fetch(`https://api.github.com/repos/${o}/${r}${path}`, {
      ...opt, cache: 'no-store',
      headers: { Accept: 'application/vnd.github+json', Authorization: `Bearer ${tok}`, 'X-GitHub-Api-Version': '2022-11-28', ...(opt.body ? { 'Content-Type': 'application/json' } : {}) }
    });
    if (!res.ok) { const t = await res.text().catch(() => ''); const e = new Error(`GitHub ${res.status}: ${t.slice(0, 200)}`); e.status = res.status; throw e; }
    return res.status === 204 ? null : res.json();
  },
  async check(tok) {
    const repo = await this.api('', {}, tok);
    if (repo.permissions && !repo.permissions.push) throw new Error('이 저장소에 쓰기 권한이 없는 토큰이에요');
    return repo;
  },
  b64(buf) {
    const u8 = new Uint8Array(buf); let s = '';
    for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000));
    return btoa(s);
  },
  safe(name) { return name.replace(/[^\w가-힣.()\- ]+/g, '_').replace(/\s+/g, '_'); },
  stamp() { const d = new Date(Date.now() + 9 * 36e5); return d.toISOString().slice(0, 19).replace(/[-:]/g, '').replace('T', '-'); },
  // 예전 업로드(old)의 종류·날짜를 새 업로드(nw)가 모두 포함하면 true
  covers(nw, old) {
    const ks = Object.keys(old.cov || {}); if (!ks.length) return false;
    return ks.every(k => { const n = nw.cov[k]; if (!n) return false; if (n.includes('*')) return true; const s = new Set(n); return old.cov[k].every(d => s.has(d)); });
  },
  // items: [{name, buf, cov}] → 커밋 하나로 저장. 돌려주는 값: 저장된 경로 목록
  async push(items, retry = 1) {
    const repo = await this.api('');
    const br = repo.default_branch;
    const ref = await this.api(`/git/ref/heads/${br}`);
    const head = await this.api(`/git/commits/${ref.object.sha}`);
    let index = [];
    try {
      const f = await this.api(`/contents/data/uploads.json?ref=${br}`);
      index = JSON.parse(new TextDecoder().decode(Uint8Array.from(atob(f.content.replace(/\s/g, '')), c => c.charCodeAt(0))));
    } catch (e) { if (e.status !== 404) throw e; }
    const tree = [], paths = [], removed = new Set(), st = this.stamp();
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      const path = `data/uploads/${st}-${String(i + 1).padStart(2, '0')}_${this.safe(it.name)}`;
      const blob = await this.api('/git/blobs', { method: 'POST', body: JSON.stringify({ content: this.b64(it.buf), encoding: 'base64' }) });
      const entry = { path, name: it.name, at: new Date().toISOString(), cov: it.cov };
      index = index.filter(x => { if (this.covers(entry, x)) { removed.add(x.path); return false; } return true; });
      index.push(entry); paths.push(path);
      tree.push({ path, mode: '100644', type: 'blob', sha: blob.sha });
    }
    // 같은 묶음 안에서 뒤 파일에 포함된 앞 파일은 아예 올리지 않음, 예전 파일은 저장소에서 삭제
    for (let i = tree.length - 1; i >= 0; i--) if (removed.has(tree[i].path)) tree.splice(i, 1);
    for (const p of removed) if (!paths.includes(p)) tree.push({ path: p, mode: '100644', type: 'blob', sha: null });
    tree.push({ path: 'data/uploads.json', mode: '100644', type: 'blob', content: JSON.stringify(index, null, 1) + '\n' });
    const t = await this.api('/git/trees', { method: 'POST', body: JSON.stringify({ base_tree: head.tree.sha, tree }) });
    const msg = `리포트 업로드: ${items.map(x => x.name).join(', ')}`.slice(0, 200);
    const c = await this.api('/git/commits', { method: 'POST', body: JSON.stringify({ message: msg, tree: t.sha, parents: [ref.object.sha] }) });
    try { await this.api(`/git/refs/heads/${br}`, { method: 'PATCH', body: JSON.stringify({ sha: c.sha }) }); }
    catch (e) { if (e.status === 422 && retry > 0) return this.push(items, retry - 1); throw e; }
    // 이 브라우저에 임시 보관 중인, 이번에 대체된 파일도 정리
    try { for (const x of (await IDB.all()) || []) if (x.gh && removed.has(x.gh)) await IDB.del(x.id); } catch (e) {}
    return paths.map(p => removed.has(p) ? null : p);
  }
};
function ghInfo() {
  const el = $('#gh'); if (!el) return;
  if (GH.token) {
    el.innerHTML = `<b>● GitHub 연결됨</b> · 올린 파일은 링크로 여는 모두에게 보여요 · <button type="button" id="ghOff">연결 해제</button>`;
    $('#ghOff').onclick = () => { if (confirm('이 브라우저에서 GitHub 연결을 해제할까요?\n(이미 올린 데이터는 그대로 남아요)')) { GH.token = ''; ghInfo(); savedInfo(); } };
  } else {
    el.innerHTML = `<button type="button" id="ghOn">GitHub 연결</button>`;
    $('#ghOn').onclick = ghDialog;
  }
}
function ghDialog() {
  const { o, r } = GH.repo();
  const d = h('div', 'ghdlg', `<form>
    <h3>GitHub 연결</h3>
    <p>연결하면 업로드한 파일이 저장소(${esc(o)}/${esc(r)})에 저장돼서, 링크로 여는 모든 사람에게 1~2분 안에 보여요.</p>
    <ol>
      <li><a href="https://github.com/settings/personal-access-tokens/new" target="_blank" rel="noopener">GitHub 토큰 만들기</a> 페이지를 열어요</li>
      <li>Resource owner: <b>${esc(o)}</b> · Repository access: <b>Only select repositories → ${esc(r)}</b></li>
      <li>Permissions → Repository permissions → <b>Contents: Read and write</b></li>
      <li>Generate token → 나온 토큰을 아래에 붙여 넣어요</li>
    </ol>
    <input type="password" id="ghTok" placeholder="github_pat_…" autocomplete="off">
    <p class="err" id="ghErr"></p>
    <div class="row"><button type="button" class="btn ghost" id="ghCancel">취소</button><button class="btn" id="ghOk">연결</button></div>
  </form>`);
  document.body.appendChild(d);
  $('#ghTok').focus();
  $('#ghCancel').onclick = () => d.remove();
  d.querySelector('form').onsubmit = async e => {
    e.preventDefault();
    const tok = $('#ghTok').value.trim(); if (!tok) return;
    $('#ghOk').disabled = true; $('#ghErr').textContent = '확인하는 중…';
    try { await GH.check(tok); GH.token = tok; d.remove(); ghInfo(); savedInfo(); toast('GitHub에 연결했어요. 이제 올리는 파일은 모두에게 보여요'); }
    catch (err) { $('#ghErr').textContent = err.status === 401 ? '토큰이 맞지 않아요' : err.status === 404 ? `이 토큰으로는 ${r} 저장소에 접근할 수 없어요` : String(err.message || err); $('#ghOk').disabled = false; }
  };
}
async function handleFiles(files) {
  const items = [], got = [];
  for (const file of files) {
    try {
      const buf = await file.arrayBuffer();
      const x = await applyRec(file.name, buf);
      if (x.got.length) { got.push(...x.got); items.push({ name: file.name, buf, cov: x.cov }); }
    } catch (e) { console.error(e); }
  }
  toLatestMonth();
  if (!items.length) { toast('인식할 수 있는 보고서가 없어요'); return; }
  if (GH.token) {
    toast(`반영됨: ${got.join(', ')} · GitHub에 저장하는 중…`);
    try {
      const paths = await GH.push(items);
      // GitHub 페이지가 갱신되기 전(1~2분)에 새로고침해도 보이도록 이 브라우저에도 임시 보관
      for (let i = 0; i < items.length; i++) if (paths[i]) await IDB.add(items[i].name, items[i].buf, paths[i]).catch(console.error);
      toast('GitHub에 저장했어요 · 1~2분 뒤 링크로 여는 모든 사람에게 보여요');
    } catch (e) {
      console.error(e);
      for (const it of items) await IDB.add(it.name, it.buf).catch(console.error);
      toast(`GitHub 저장 실패 → 이 브라우저에만 저장했어요 (${e.status === 401 ? '토큰 만료' : e.message || e})`);
    }
  } else {
    for (const it of items) await IDB.add(it.name, it.buf).catch(console.error);
    toast(`반영됨: ${got.join(', ')} · 이 브라우저에만 저장했어요 (모두에게 보이려면 GitHub 연결)`);
  }
  await savedInfo();
}
// 이 브라우저에만 있던 업로드를 GitHub에 올림
async function pushSaved() {
  const all = (await IDB.all()) || [], local = all.filter(x => !x.gh);
  if (!local.length) return;
  if (!confirm(`이 브라우저에만 저장된 업로드 ${local.length}개를 GitHub에 올릴까요?\n올리면 링크로 여는 모든 사람에게 보여요.`)) return;
  toast('GitHub에 올리는 중…');
  try {
    const items = [];
    for (const x of local) { const r = await applyRec(x.name, x.buf); if (r.got.length) items.push({ name: x.name, buf: x.buf, cov: r.cov }); }
    const paths = await GH.push(items);
    for (const x of local) await IDB.del(x.id);
    for (let i = 0; i < items.length; i++) if (paths[i]) await IDB.add(items[i].name, items[i].buf, paths[i]);
    toast('GitHub에 올렸어요 · 1~2분 뒤 모두에게 보여요');
    setTimeout(() => location.reload(), 1800);
  } catch (e) { console.error(e); toast(`GitHub 저장 실패: ${e.status === 401 ? '토큰이 만료됐어요' : e.message || e}`); }
}

async function init() {
  document.querySelectorAll('.tabs button').forEach(b => b.onclick = () => {
    document.querySelectorAll('.tabs button').forEach(x => x.classList.toggle('on', x === b));
    document.querySelectorAll('.tab').forEach(t => t.classList.toggle('on', t.id === 'tab-' + b.dataset.tab));
    history.replaceState(null, '', '#' + b.dataset.tab);
  });
  const tb = document.querySelector(`.tabs button[data-tab="${location.hash.slice(1)}"]`); if (tb) tb.click();

  $('#ds').onchange = e => { if (e.target.value) setRange(e.target.value, RANGE.e < e.target.value ? e.target.value : RANGE.e); };
  $('#de').onchange = e => { if (e.target.value) setRange(RANGE.s > e.target.value ? e.target.value : RANGE.s, e.target.value); };
  $('#prev').onclick = () => shift(-1);
  $('#next').onclick = () => shift(1);
  document.querySelectorAll('.presets button').forEach(b => b.onclick = () => {
    const p = b.dataset.p;
    if (p === 'all') setRange(B.mn, B.mx);
    else setRange(addDays(B.mx, -(+p - 1)), B.mx);
  });

  $('#upload').onchange = e => { handleFiles([...e.target.files]); e.target.value = ''; };
  const drop = $('#drop'); let dc = 0;
  addEventListener('dragenter', e => { e.preventDefault(); dc++; drop.hidden = false; });
  addEventListener('dragleave', () => { if (--dc <= 0) { dc = 0; drop.hidden = true; } });
  addEventListener('dragover', e => e.preventDefault());
  addEventListener('drop', e => { e.preventDefault(); dc = 0; drop.hidden = true; handleFiles([...e.dataTransfer.files]); });

  MONTHS = ((await fetchJSON('data/months.json')) || []).slice().sort();
  buildMonthSel();
  const sel = $('#month');
  sel.onchange = () => {
    if (!B.mn) return;
    if (sel.value === 'all') setRange(B.mn, B.mx);
    else if (sel.value !== 'custom') setRange(...monthRange(sel.value));
  };
  ghInfo();
  D = { notesBy: {} };
  if (MONTHS.length) await loadAll(MONTHS);
  // ① GitHub에 공유된 업로드(data/uploads.json)를 올린 순서대로 반영 → 링크로 여는 모든 사람에게 같은 화면
  const shared = (await fetchJSON('data/uploads.json')) || [];
  const bufs = await Promise.all(shared.map(x => fetchBuf(x.path.split('/').map(encodeURIComponent).join('/'))));
  for (let i = 0; i < shared.length; i++) if (bufs[i]) { try { await applyFile(shared[i].name, bufs[i]); } catch (e) { console.error(e); } }
  // ② 이 브라우저 보관분
  //  - GitHub에 올렸지만 아직 페이지에 반영 전인 파일: 그대로 반영 (반영됐거나 하루 지나면 정리)
  //  - 이 브라우저에만 있는 파일: 이미 있는 날짜는 건드리지 않고 빈 날짜만 채움
  const sharedPaths = new Set(shared.map(x => x.path));
  let all = []; try { all = (await IDB.all()) || []; } catch (e) {}
  for (const x of all) {
    if (x.gh && (sharedPaths.has(x.gh) || Date.now() - new Date(x.at) > 864e5)) { await IDB.del(x.id).catch(() => {}); continue; }
    if (x.gh) { try { await applyFile(x.name, x.buf); } catch (e) { console.error(e); } }
  }
  BASE = {}; for (const k of ['sa', 'saKw', 'gfaC', 'gfaA', 'adv', 'cp', 'metaRows']) if (D[k]) BASE[k] = new Set(D[k].map(r => r.date).filter(Boolean));
  for (const x of all) if (!x.gh) { try { await applyFile(x.name, x.buf); } catch (e) { console.error(e); } }
  BASE = null;
  await savedInfo();
  toLatestMonth();
}
init();
