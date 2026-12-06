/* 釣り情報 — 都道府県別の釣りポイント検索・潮汐・月齢・風・降水量・海底地形図
 * データ取得元
 *   釣りポイント／漁港 : OpenStreetMap（Overpass API）
 *   風・降水量         : Open-Meteo Forecast API
 *   潮位               : Open-Meteo Marine API（取れないときは月と太陽の位置からの簡易推算）
 *   月齢               : 端末内で天文計算
 *   地図               : Google Maps JavaScript API（キー未設定時は Leaflet + OpenStreetMap）
 *   海底地形           : GEBCO WMS、Esri World Ocean Base
 */
(() => {
'use strict';

/* ---------- 定数 ---------- */
const PREFS = ['北海道','青森県','岩手県','宮城県','秋田県','山形県','福島県','茨城県','栃木県','群馬県',
  '埼玉県','千葉県','東京都','神奈川県','新潟県','富山県','石川県','福井県','山梨県','長野県','岐阜県',
  '静岡県','愛知県','三重県','滋賀県','京都府','大阪府','兵庫県','奈良県','和歌山県','鳥取県','島根県',
  '岡山県','広島県','山口県','徳島県','香川県','愛媛県','高知県','福岡県','佐賀県','長崎県','熊本県',
  '大分県','宮崎県','鹿児島県','沖縄県'];
const INLAND = new Set(['栃木県','群馬県','埼玉県','山梨県','長野県','岐阜県','滋賀県','奈良県']);

// 施設種別（地図上の点の色。散布図なので3色＋灰色まで）
const TYPES = [
  { id: 'port',  label: '漁港',        color: '#257de0' },
  { id: 'spot',  label: '釣り場',      color: '#f47230' },
  { id: 'beach', label: '海水浴場',    color: '#00a383' },
  { id: 'other', label: '港・堤防ほか', color: '#8a98a3' },
];
const TYPE = Object.fromEntries(TYPES.map(t => [t.id, t]));

/** @typedef {{id:string,pref:string,name:string,lat:number,lon:number,type:string,kind:string}} LocationData */
/** @typedef {{t:number,windDir:number|null,windSpeed:number|null,gust:number|null,precip:number|null,tide:number|null,moonAge:number}} WeatherData */
/** @typedef {{id:string,name:string,kind:'terrain'|'contour',tile:(x:number,y:number,z:number)=>string|null,maxZ:number,on:boolean}} MapLayer */

/** @type {MapLayer[]} */
const LAYERS = [
  { id: 'gebco', name: '海底地形（GEBCO）', kind: 'terrain', maxZ: 20, on: true,
    tile: (x, y, z) => {
      const b = tileBBox(x, y, z);
      return 'https://wms.gebco.net/mapserv?SERVICE=WMS&VERSION=1.1.1&REQUEST=GetMap&LAYERS=GEBCO_LATEST&STYLES=' +
        '&SRS=EPSG:3857&BBOX=' + b.join(',') + '&WIDTH=256&HEIGHT=256&FORMAT=image/png&TRANSPARENT=TRUE';
    } },
  { id: 'ocean', name: '海底等深線・海洋図（Esri）', kind: 'contour', maxZ: 13, on: false,
    tile: (x, y, z) => z > 13 ? null :
      `https://server.arcgisonline.com/ArcGIS/rest/services/Ocean/World_Ocean_Base/MapServer/tile/${z}/${y}/${x}` },
];

const OVERPASS = [
  'https://overpass-api.de/api/interpreter',
  'https://overpass.kumi.systems/api/interpreter',
  'https://overpass.private.coffee/api/interpreter',
];
const JST = 9 * 3600e3, HOUR = 3600e3, DAY = 864e5, D2R = Math.PI / 180;
const DIRS = ['北','北北東','北東','東北東','東','東南東','南東','南南東','南','南南西','南西','西南西','西','西北西','北西','北北西'];
const STRONG = 8; // m/s 以上を強風として目立たせる

/* ---------- 小道具 ---------- */
const $ = id => document.getElementById(id);
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const pad = n => String(n).padStart(2, '0');
const store = {
  get(k, d) { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch { /* 保存できない環境でも動かす */ } },
  del(k) { try { localStorage.removeItem(k); } catch { /* noop */ } },
};
const parseLocal = s => { // Open-Meteo の "2026-12-06T13:00"（日本時間）→ ms
  const [d, t = '0:0'] = s.split('T'); const [y, m, dd] = d.split('-').map(Number); const [h, mi] = t.split(':').map(Number);
  return Date.UTC(y, m - 1, dd, h, mi) - JST;
};
const jd = d => new Date(d + JST);
const hm = ms => { const d = jd(ms); return pad(d.getUTCHours()) + ':' + pad(d.getUTCMinutes()); };
const md = ms => { const d = jd(ms); return `${d.getUTCMonth() + 1}/${d.getUTCDate()}（${'日月火水木金土'[d.getUTCDay()]}）`; };
const jstMidnight = ms => Math.floor((ms + JST) / DAY) * DAY - JST;
const dirName = deg => deg == null ? '—' : DIRS[Math.round(((deg % 360) + 360) % 360 / 22.5) % 16];
const fmt1 = v => v == null || isNaN(v) ? '—' : (Math.round(v * 10) / 10).toFixed(1);
function distKm(a, b, c, d) {
  const x = (d - b) * D2R * Math.cos((a + c) / 2 * D2R), y = (c - a) * D2R; return Math.hypot(x, y) * 6371;
}
function tileBBox(x, y, z) { // Webメルカトル（EPSG:3857）のタイル範囲
  const R = 20037508.342789244, s = 2 * R / 2 ** z;
  return [-R + x * s, R - (y + 1) * s, -R + (x + 1) * s, R - y * s].map(v => v.toFixed(2));
}
async function fetchJSON(url, opt = {}, ms = 30000) {
  const ac = new AbortController(); const tm = setTimeout(() => ac.abort(), ms);
  try {
    const r = await fetch(url, { ...opt, signal: ac.signal });
    if (!r.ok) throw new Error('HTTP ' + r.status);
    return await r.json();
  } finally { clearTimeout(tm); }
}

/* ---------- 天文計算（月齢・簡易潮汐） ---------- */
const julian = ms => ms / DAY + 2440587.5;
function elongation(J) { // 月と太陽の黄経差（度）
  const T = (J - 2451545) / 36525, s = x => Math.sin(x * D2R);
  const M = 357.52911 + 35999.05029 * T;
  const sun = 280.46646 + 36000.76983 * T + 1.914602 * s(M) + 0.019993 * s(2 * M);
  const L = 218.3164477 + 481267.88123421 * T, D = 297.8501921 + 445267.1114034 * T;
  const Mp = 134.9633964 + 477198.8675055 * T, F = 93.272095 + 483202.0175233 * T;
  const moon = L + 6.288774 * s(Mp) + 1.274027 * s(2 * D - Mp) + 0.658314 * s(2 * D) + 0.213618 * s(2 * Mp)
    - 0.185116 * s(M) - 0.114332 * s(2 * F) + 0.058793 * s(2 * D - 2 * Mp) + 0.057066 * s(2 * D - M - Mp)
    + 0.053322 * s(2 * D + Mp) + 0.045758 * s(2 * D - M);
  return (((moon - sun) % 360) + 360) % 360;
}
function moonAge(ms) { // 直前の新月からの経過日数
  const J = julian(ms); let t = J - elongation(J) / 12.1907;
  for (let i = 0; i < 5; i++) { let e = elongation(t); if (e > 180) e -= 360; t -= e / 12.1907; }
  let age = J - t; if (age < 0) age += 29.530588853; return age;
}
function tideName(age) { // 旧暦日による潮回り
  const d = Math.min(30, Math.floor(age) + 1);
  if (d <= 3 || d >= 30) return '大潮'; if (d <= 6) return '中潮'; if (d <= 9) return '小潮';
  if (d === 10) return '長潮'; if (d === 11) return '若潮'; if (d <= 13) return '中潮';
  if (d <= 17) return '大潮'; if (d <= 21) return '中潮'; if (d <= 24) return '小潮';
  if (d === 25) return '長潮'; if (d === 26) return '若潮'; return '中潮';
}
function modelTide(ms, lon) { // 主太陰半日周潮 M2 + 主太陽半日周潮 S2 による簡易推算（cm）
  const e = elongation(julian(ms)) * D2R;
  const ut = (((ms / HOUR) % 24) + 24) % 24;
  const Hs = (ut * 15 + lon - 180) * D2R, Hm = Hs - e;
  return 50 * Math.cos(2 * Hm - 150 * D2R) + 23 * Math.cos(2 * Hs - Math.PI);
}

/* ---------- 状態 ---------- */
const S = {
  pref: store.get('pref', ''), points: /** @type {LocationData[]} */ ([]), filter: new Set(TYPES.map(t => t.id)),
  q: '', sort: 'name', here: null, sel: /** @type {LocationData|null} */ (null), day: 0,
  wx: /** @type {WeatherData[]} */ ([]), tide: [], tideSrc: '', daily: null, start: jstMidnight(Date.now()),
  favs: /** @type {LocationData[]} */ (store.get('favs', [])), loadSeq: 0,
};

/* ---------- 釣りポイント（LocationData） ---------- */
function overpassQuery(code) {
  return `[out:json][timeout:60];
area["ISO3166-2"="JP-${pad(code)}"]["admin_level"="4"]->.a;
(
 nwr["name"~"漁港$"](area.a);
 nwr["leisure"="fishing"](area.a);
 nwr["name"~"(海水浴場|釣り公園|釣公園|海づり公園|海釣り施設)$"](area.a);
 nwr["leisure"="beach_resort"]["name"](area.a);
 nwr["leisure"="marina"]["name"](area.a);
 nwr["harbour"="yes"]["name"](area.a);
 nwr["seamark:type"="harbour"]["name"](area.a);
 nwr["man_made"~"^(pier|breakwater)$"]["name"](area.a);
);
out center tags;`;
}
function classify(tags) {
  const n = tags.name || '';
  if (/漁港$/.test(n) || tags['seamark:harbour:category'] === 'fishing') return ['port', '漁港'];
  if (/海水浴場$/.test(n) || tags.leisure === 'beach_resort') return ['beach', '海水浴場'];
  if (/(釣り?公園|海づり|海釣り)/.test(n)) return ['spot', '海釣り公園'];
  if (tags.leisure === 'fishing') return ['spot', '釣り場'];
  if (tags.leisure === 'marina') return ['other', 'マリーナ'];
  if (tags.man_made === 'pier') return ['other', '桟橋'];
  if (tags.man_made === 'breakwater') return ['other', '防波堤'];
  return ['other', '港'];
}
/** @returns {LocationData[]} */
function parseOverpass(json, pref) {
  const out = [];
  for (const el of json.elements || []) {
    const tags = el.tags || {}; const name = tags['name:ja'] || tags.name;
    const lat = el.lat ?? el.center?.lat, lon = el.lon ?? el.center?.lon;
    if (!name || lat == null || lon == null) continue;
    const [type, kind] = classify({ ...tags, name });
    const dup = out.find(p => p.name === name && distKm(p.lat, p.lon, lat, lon) < 3);
    if (dup) { if (TYPES.findIndex(t => t.id === type) < TYPES.findIndex(t => t.id === dup.type)) Object.assign(dup, { type, kind }); continue; }
    out.push({ id: el.type[0] + el.id, pref, name: String(name), lat: +lat, lon: +lon, type, kind });
  }
  const order = Object.fromEntries(TYPES.map((t, i) => [t.id, i]));
  return out.sort((a, b) => order[a.type] - order[b.type] || a.name.localeCompare(b.name, 'ja'));
}
async function loadPoints(pref) {
  const seq = ++S.loadSeq;
  S.points = []; renderList();
  if (!pref) return setStatus('都道府県を選ぶと、釣りポイントと漁港の一覧が出ます。');
  const key = 'pts:' + pref, cached = store.get(key, null);
  if (cached && Date.now() - cached.at < 7 * DAY) { S.points = cached.data; renderList(); return; }
  setStatus(`${pref}の釣りポイントを OpenStreetMap から読み込んでいます…（20秒ほどかかることがあります）`);
  const body = 'data=' + encodeURIComponent(overpassQuery(PREFS.indexOf(pref) + 1));
  let lastErr;
  for (const ep of OVERPASS) {
    try {
      const json = await fetchJSON(ep, { method: 'POST', body, headers: { 'Content-Type': 'application/x-www-form-urlencoded' } }, 70000);
      if (seq !== S.loadSeq) return;
      S.points = parseOverpass(json, pref);
      store.set(key, { at: Date.now(), data: S.points });
      renderList(); if (S.sel) refreshMarkers();
      return;
    } catch (e) { lastErr = e; }
  }
  if (seq !== S.loadSeq) return;
  setStatus(`読み込めませんでした（${lastErr?.message || '通信エラー'}）。電波の良い所で、もう一度都道府県を選び直してください。`, true);
}
function setStatus(msg, err = false) { const el = $('list-status'); el.textContent = msg; el.classList.toggle('err', err); }

function renderChips() {
  $('chips').innerHTML = TYPES.map(t =>
    `<button type="button" class="chip" data-type="${t.id}" aria-pressed="${S.filter.has(t.id)}"><span class="dot" style="background:${t.color}"></span>${t.label}</button>`
  ).join('') +
  `<button type="button" class="chip" id="sort" aria-pressed="${S.sort === 'near'}">現在地から近い順</button>`;
}
function itemHTML(p, star) {
  const t = TYPE[p.type]; const d = S.sort === 'near' && S.here ? ` ・ ${distKm(S.here[0], S.here[1], p.lat, p.lon).toFixed(1)} km` : '';
  return `<li><button type="button" data-id="${esc(p.id)}" data-fav="${star ? 1 : 0}"><span class="dot" style="background:${t.color}"></span>` +
    `<span class="nm">${star ? '<span class="star">★ </span>' : ''}${esc(p.name)}</span><span class="ty">${esc(p.kind)}${esc(d)}</span></button></li>`;
}
function renderList() {
  const q = S.q.trim();
  let rows = S.points.filter(p => S.filter.has(p.type) && (!q || p.name.includes(q)));
  if (S.sort === 'near' && S.here) rows = rows.slice().sort((a, b) =>
    distKm(S.here[0], S.here[1], a.lat, a.lon) - distKm(S.here[0], S.here[1], b.lat, b.lon));
  const favs = S.favs.filter(p => !q || p.name.includes(q));
  let html = '';
  if (favs.length) html += `<li class="sec">お気に入り</li>` + favs.map(p => itemHTML(p, true)).join('');
  if (rows.length) html += `<li class="sec">${esc(S.pref)}（${rows.length}件）</li>` + rows.slice(0, 400).map(p => itemHTML(p, false)).join('');
  $('list').innerHTML = html;
  if (!S.pref) return;
  if (S.points.length && !rows.length) setStatus('条件に合う地点がありません。種別や名前の絞り込みを変えてみてください。');
  else if (S.points.length) setStatus(rows.length > 400 ? '先頭の400件を表示しています。名前で絞り込めます。' : '地点を選ぶと、潮汐・風・雨・海底地形図を表示します。');
  else if (S.loadSeq && !$('list-status').classList.contains('err') && !/読み込んで/.test($('list-status').textContent))
    setStatus(INLAND.has(S.pref) ? `${S.pref}は海に面していないため、登録されている釣り場が少ないか、ありません。` : '地点が見つかりませんでした。');
}

/* ---------- 気象・潮汐（WeatherData） ---------- */
async function loadWeather(p) {
  const ll = `latitude=${p.lat.toFixed(4)}&longitude=${p.lon.toFixed(4)}`;
  const fcURL = `https://api.open-meteo.com/v1/forecast?${ll}&hourly=wind_speed_10m,wind_direction_10m,wind_gusts_10m,precipitation` +
    `&daily=sunrise,sunset&wind_speed_unit=ms&timezone=Asia%2FTokyo&forecast_days=3`;
  const mrURL = `https://marine-api.open-meteo.com/v1/marine?${ll}&hourly=sea_level_height_msl&timezone=Asia%2FTokyo&forecast_days=3&cell_selection=sea`;
  const [fc, mr] = await Promise.allSettled([fetchJSON(fcURL), fetchJSON(mrURL)]);
  return buildWeather(fc.status === 'fulfilled' ? fc.value : null, mr.status === 'fulfilled' ? mr.value : null, p);
}
function buildWeather(fc, mr, p) {
  const start = fc?.hourly?.time?.length ? parseLocal(fc.hourly.time[0]) : jstMidnight(Date.now());
  const n = 72, idx = new Map();
  const H = fc?.hourly || {};
  (H.time || []).forEach((s, i) => idx.set(parseLocal(s), i));
  const sea = new Map();
  (mr?.hourly?.time || []).forEach((s, i) => sea.set(parseLocal(s), mr.hourly.sea_level_height_msl?.[i]));
  /** @type {WeatherData[]} */
  const wx = [];
  for (let k = 0; k < n; k++) {
    const t = start + k * HOUR, i = idx.get(t);
    const v = sea.get(t);
    wx.push({ t, windDir: i == null ? null : H.wind_direction_10m?.[i] ?? null, windSpeed: i == null ? null : H.wind_speed_10m?.[i] ?? null,
      gust: i == null ? null : H.wind_gusts_10m?.[i] ?? null, precip: i == null ? null : H.precipitation?.[i] ?? null,
      tide: v == null ? null : v * 100, moonAge: moonAge(t) });
  }
  // 潮位：海況モデルの値が9割以上そろっていれば採用、そうでなければ簡易推算
  const ok = wx.filter(w => w.tide != null).length >= n * 0.9;
  let tide;
  if (ok) {
    fillGaps(wx);
    tide = densify(wx.map(w => w.tide), start);
  } else {
    tide = []; for (let m = 0; m <= n * 6; m++) { const t = start + m * 600e3; tide.push({ t, v: modelTide(t, p.lon) }); }
    for (const w of wx) w.tide = modelTide(w.t, p.lon);
  }
  const daily = fc?.daily ? fc.daily.time.map((d, i) => ({ d: parseLocal(d), rise: fc.daily.sunrise?.[i], set: fc.daily.sunset?.[i] })) : [];
  return { wx, start, tide, tideSrc: ok ? 'Open-Meteo 海況モデル（平均海面基準）' : '月と太陽の位置からの簡易推算', daily, wxOk: !!fc };
}
function fillGaps(wx) {
  for (let i = 0; i < wx.length; i++) {
    if (wx[i].tide != null) continue;
    let a = i - 1; while (a >= 0 && wx[a].tide == null) a--;
    let b = i + 1; while (b < wx.length && wx[b].tide == null) b++;
    wx[i].tide = a < 0 ? wx[b]?.tide ?? 0 : b >= wx.length ? wx[a].tide : wx[a].tide + (wx[b].tide - wx[a].tide) * (i - a) / (b - a);
  }
}
function densify(vals, start) { // 1時間値を10分刻みに（Catmull-Rom）
  const out = [];
  for (let i = 0; i < vals.length - 1; i++) {
    const p0 = vals[Math.max(0, i - 1)], p1 = vals[i], p2 = vals[i + 1], p3 = vals[Math.min(vals.length - 1, i + 2)];
    for (let s = 0; s < 6; s++) {
      const u = s / 6, u2 = u * u, u3 = u2 * u;
      out.push({ t: start + (i + u) * HOUR, v: 0.5 * (2 * p1 + (-p0 + p2) * u + (2 * p0 - 5 * p1 + 4 * p2 - p3) * u2 + (-p0 + 3 * p1 - 3 * p2 + p3) * u3) });
    }
  }
  out.push({ t: start + (vals.length - 1) * HOUR, v: vals[vals.length - 1] });
  return out;
}
function extremes(series) {
  const ev = [];
  for (let i = 1; i < series.length - 1; i++) {
    const a = series[i - 1].v, b = series[i].v, c = series[i + 1].v;
    const hi = b > a && b >= c, lo = b < a && b <= c;
    if (!hi && !lo) continue;
    const prev = ev[ev.length - 1];
    if (prev && Math.abs(prev.v - b) < 3) { if (prev.hi === hi) continue; ev.pop(); continue; }
    ev.push({ t: series[i].t, v: b, hi });
  }
  return ev;
}

/* ---------- グラフ描画 ---------- */
const svgNS = 'http://www.w3.org/2000/svg';
const charts = new Map();
function chart(id, draw) {
  const s = $(id); charts.set(id, draw);
  if (!s._ro) { s._ro = new ResizeObserver(() => charts.get(id)?.()); s._ro.observe(s); }
  draw();
}
function niceStep(range, n) { const r = range / n, p = 10 ** Math.floor(Math.log10(r)), m = r / p; return (m < 1.5 ? 1 : m < 3 ? 2 : m < 7 ? 5 : 10) * p; }
function dayRange() { const a = S.start + S.day * DAY; return [a, a + DAY]; }

function drawTide() {
  const s = $('tide-chart'), W = s.clientWidth, H = s.clientHeight; if (!W) return;
  const [a, b] = dayRange();
  const pts = S.tide.filter(p => p.t >= a && p.t <= b);
  if (pts.length < 2) { s.innerHTML = `<text x="${W / 2}" y="${H / 2}" text-anchor="middle" class="ax">データがありません</text>`; return; }
  const m = { l: 34, r: 10, t: 26, b: 22 }, iw = W - m.l - m.r, ih = H - m.t - m.b;
  let lo = Math.min(...pts.map(p => p.v)), hi = Math.max(...pts.map(p => p.v));
  const st = niceStep(Math.max(hi - lo, 20), 4); lo = Math.floor((lo - 14) / st) * st; hi = Math.ceil((hi + 12) / st) * st;
  const x = t => m.l + (t - a) / DAY * iw, y = v => m.t + (hi - v) / (hi - lo) * ih;
  let g = '';
  for (let v = lo; v <= hi + 1e-6; v += st) g += `<line class="gl" x1="${m.l}" x2="${W - m.r}" y1="${y(v)}" y2="${y(v)}"/><text class="ax" x="${m.l - 6}" y="${y(v) + 4}" text-anchor="end">${Math.round(v)}</text>`;
  const every = W < 420 ? 6 : 3;
  for (let h = 0; h <= 24; h += every) g += `<text class="ax" x="${x(a + h * HOUR)}" y="${H - 4}" text-anchor="middle">${h}時</text>`;
  const line = pts.map((p, i) => (i ? 'L' : 'M') + x(p.t).toFixed(1) + ' ' + y(p.v).toFixed(1)).join('');
  const area = line + `L${x(pts[pts.length - 1].t)} ${m.t + ih}L${x(pts[0].t)} ${m.t + ih}Z`;
  g += `<path d="${area}" fill="var(--tide-fill)"/><path d="${line}" fill="none" stroke="var(--tide)" stroke-width="2" stroke-linejoin="round"/>`;
  const now = Date.now();
  if (now >= a && now <= b) g += `<line x1="${x(now)}" x2="${x(now)}" y1="${m.t - 6}" y2="${m.t + ih}" stroke="var(--accent)" stroke-width="1.5" stroke-dasharray="3 3"/><text x="${x(now)}" y="${m.t - 10}" text-anchor="middle" font-size="11" fill="var(--accent)" font-weight="700">いま</text>`;
  for (const e of extremes(S.tide).filter(e => e.t >= a && e.t < b)) {
    const ex = x(e.t), ey = y(e.v), ty = e.hi ? ey - 9 : ey + 17;
    const anchor = ex < m.l + 30 ? 'start' : ex > W - m.r - 30 ? 'end' : 'middle';
    g += `<circle cx="${ex}" cy="${ey}" r="4.5" fill="${e.hi ? 'var(--accent)' : 'var(--tide)'}" stroke="var(--card)" stroke-width="2"/>` +
      `<text x="${ex}" y="${Math.max(11, Math.min(H - 24, ty))}" text-anchor="${anchor}" font-size="11" font-weight="700" fill="var(--ink)">${hm(e.t)}</text>`;
  }
  g += `<g id="tide-x" visibility="hidden"><line y1="${m.t}" y2="${m.t + ih}" stroke="var(--sub)" stroke-width="1"/><circle r="5" fill="var(--tide)" stroke="var(--card)" stroke-width="2"/></g>` +
    `<rect x="${m.l}" y="0" width="${iw}" height="${H}" fill="transparent" id="tide-hit"/>`;
  s.innerHTML = g;
  const hit = s.querySelector('#tide-hit'), xg = s.querySelector('#tide-x');
  const move = ev => {
    const r = s.getBoundingClientRect(), t = a + (ev.clientX - r.left - m.l) / iw * DAY;
    const p = pts.reduce((q, c) => Math.abs(c.t - t) < Math.abs(q.t - t) ? c : q);
    xg.setAttribute('visibility', 'visible');
    xg.firstChild.setAttribute('x1', x(p.t)); xg.firstChild.setAttribute('x2', x(p.t));
    xg.lastChild.setAttribute('cx', x(p.t)); xg.lastChild.setAttribute('cy', y(p.v));
    showTip(ev, `${hm(p.t)}　潮位 ${Math.round(p.v)} cm`);
  };
  hit.addEventListener('pointermove', move); hit.addEventListener('pointerdown', move);
  hit.addEventListener('pointerleave', () => { xg.setAttribute('visibility', 'hidden'); hideTip(); });
}

function dayWx() { const [a, b] = dayRange(); return S.wx.filter(w => w.t >= a && w.t < b); }
function hourCols(s, W, m) { const n = 24, cw = (W - m.l - m.r) / n; return { n, cw, cx: i => m.l + cw * (i + 0.5) }; }
function bindHourHover(s, m, cols, rows, fmt) {
  const hl = s.querySelector('.hl');
  const move = ev => {
    const r = s.getBoundingClientRect(), i = Math.max(0, Math.min(cols.n - 1, Math.floor((ev.clientX - r.left - m.l) / cols.cw)));
    const w = rows[i]; if (!w) return;
    hl.setAttribute('x', m.l + cols.cw * i); hl.setAttribute('visibility', 'visible');
    showTip(ev, fmt(w));
  };
  const hit = s.querySelector('.hit');
  hit.addEventListener('pointermove', move); hit.addEventListener('pointerdown', move);
  hit.addEventListener('pointerleave', () => { hl.setAttribute('visibility', 'hidden'); hideTip(); });
}
const wxTip = w => `${hm(w.t)}　${dirName(w.windDir)}の風 ${fmt1(w.windSpeed)} m/s（最大瞬間 ${fmt1(w.gust)}）　雨 ${fmt1(w.precip)} mm`;

function drawWind() {
  const s = $('wind-chart'), W = s.clientWidth, H = s.clientHeight; if (!W) return;
  const rows = dayWx();
  if (!rows.some(w => w.windSpeed != null)) { s.innerHTML = `<text x="${W / 2}" y="${H / 2}" text-anchor="middle" class="ax">風の予報を取得できませんでした</text>`; return; }
  const m = { l: 30, r: 8, t: 40, b: 22 }, ih = H - m.t - m.b, cols = hourCols(s, W, m);
  const top = Math.max(10, Math.ceil(Math.max(...rows.map(w => Math.max(w.windSpeed ?? 0, w.gust ?? 0))) / 5) * 5);
  const y = v => m.t + (1 - v / top) * ih;
  let g = `<rect class="hl" y="0" width="${cols.cw}" height="${H - m.b}" fill="var(--grid)" visibility="hidden"/>`;
  for (let v = 0; v <= top; v += 5) g += `<line class="gl" x1="${m.l}" x2="${W - m.r}" y1="${y(v)}" y2="${y(v)}"/><text class="ax" x="${m.l - 6}" y="${y(v) + 4}" text-anchor="end">${v}</text>`;
  const bw = Math.max(4, Math.min(16, cols.cw - 4));
  let maxI = 0; rows.forEach((w, i) => { if ((w.windSpeed ?? 0) > (rows[maxI].windSpeed ?? 0)) maxI = i; });
  rows.forEach((w, i) => {
    const cx = cols.cx(i), strong = (w.windSpeed ?? 0) >= STRONG, col = strong ? 'var(--warn)' : 'var(--s1)';
    if (w.windSpeed != null) {
      const y0 = y(w.windSpeed), h = Math.max(0, m.t + ih - y0), r = Math.min(4, bw / 2, h);
      g += `<path d="M${cx - bw / 2} ${m.t + ih}V${y0 + r}Q${cx - bw / 2} ${y0} ${cx - bw / 2 + r} ${y0}H${cx + bw / 2 - r}Q${cx + bw / 2} ${y0} ${cx + bw / 2} ${y0 + r}V${m.t + ih}Z" fill="${col}"/>`;
    }
    if (w.gust != null) g += `<line x1="${cx - bw / 2 - 2}" x2="${cx + bw / 2 + 2}" y1="${y(w.gust)}" y2="${y(w.gust)}" stroke="var(--ink)" stroke-width="2" stroke-linecap="round"/>`;
    if (w.windDir != null && (cols.cw >= 18 || i % 2 === 0)) g += `<g transform="translate(${cx} 16) rotate(${w.windDir + 180})"><path d="M0 -9V8M-4.5 3.5L0 9L4.5 3.5" fill="none" stroke="${col}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></g>`;
    if (i % (cols.cw < 18 ? 6 : 3) === 0) g += `<text class="ax" x="${cx}" y="${H - 4}" text-anchor="middle">${jd(w.t).getUTCHours()}時</text>`;
  });
  const mw = rows[maxI];
  if (mw?.windSpeed != null) g += `<text x="${cols.cx(maxI)}" y="${Math.max(m.t - 4, y(Math.max(mw.windSpeed, mw.gust ?? 0)) - 6)}" text-anchor="middle" font-size="11" font-weight="700" fill="var(--ink)">${fmt1(mw.windSpeed)}</text>`;
  g += `<rect class="hit" x="${m.l}" y="0" width="${W - m.l - m.r}" height="${H}" fill="transparent"/>`;
  s.innerHTML = g; bindHourHover(s, m, cols, rows, wxTip);
}

function drawRain() {
  const s = $('rain-chart'), W = s.clientWidth, H = s.clientHeight; if (!W) return;
  const rows = dayWx();
  if (!rows.some(w => w.precip != null)) { s.innerHTML = `<text x="${W / 2}" y="${H / 2}" text-anchor="middle" class="ax">降水量の予報を取得できませんでした</text>`; return; }
  const m = { l: 30, r: 8, t: 14, b: 22 }, ih = H - m.t - m.b, cols = hourCols(s, W, m);
  const mx = Math.max(...rows.map(w => w.precip ?? 0)), top = mx <= 2 ? 2 : mx <= 5 ? 5 : Math.ceil(mx / 10) * 10;
  const y = v => m.t + (1 - v / top) * ih, bw = Math.max(4, Math.min(16, cols.cw - 4));
  let g = `<rect class="hl" y="0" width="${cols.cw}" height="${H - m.b}" fill="var(--grid)" visibility="hidden"/>`;
  for (const v of [0, top / 2, top]) g += `<line class="gl" x1="${m.l}" x2="${W - m.r}" y1="${y(v)}" y2="${y(v)}"/><text class="ax" x="${m.l - 6}" y="${y(v) + 4}" text-anchor="end">${v}</text>`;
  let maxI = -1;
  rows.forEach((w, i) => {
    const cx = cols.cx(i);
    if (w.precip > 0) {
      if (maxI < 0 || w.precip > rows[maxI].precip) maxI = i;
      const y0 = y(w.precip), h = m.t + ih - y0, r = Math.min(4, bw / 2, h);
      g += `<path d="M${cx - bw / 2} ${m.t + ih}V${y0 + r}Q${cx - bw / 2} ${y0} ${cx - bw / 2 + r} ${y0}H${cx + bw / 2 - r}Q${cx + bw / 2} ${y0} ${cx + bw / 2} ${y0 + r}V${m.t + ih}Z" fill="var(--s1)"/>`;
    }
    if (i % (cols.cw < 18 ? 6 : 3) === 0) g += `<text class="ax" x="${cx}" y="${H - 4}" text-anchor="middle">${jd(w.t).getUTCHours()}時</text>`;
  });
  if (maxI >= 0) g += `<text x="${cols.cx(maxI)}" y="${Math.max(11, y(rows[maxI].precip) - 5)}" text-anchor="middle" font-size="11" font-weight="700" fill="var(--ink)">${fmt1(rows[maxI].precip)}</text>`;
  else g += `<text x="${(W + m.l) / 2}" y="${m.t + ih / 2}" text-anchor="middle" font-size="13" fill="var(--sub)">この日は降水の予報がありません</text>`;
  g += `<rect class="hit" x="${m.l}" y="0" width="${W - m.l - m.r}" height="${H}" fill="transparent"/>`;
  s.innerHTML = g; bindHourHover(s, m, cols, rows, wxTip);
}

function drawMoon(age) {
  const e = age / 29.530588853 * 360, r = 40, rx = Math.abs(Math.cos(e * D2R)) * r;
  let d;
  if (e <= 180) d = `M50 10A${r} ${r} 0 0 1 50 90A${rx} ${r} 0 0 ${e > 90 ? 1 : 0} 50 10Z`;
  else d = `M50 10A${r} ${r} 0 0 0 50 90A${rx} ${r} 0 0 ${e < 270 ? 0 : 1} 50 10Z`;
  $('moon').innerHTML = `<circle cx="50" cy="50" r="${r}" fill="var(--moon-bg)"/><path d="${d}" fill="#f4d35e"/>` +
    `<circle cx="50" cy="50" r="${r}" fill="none" stroke="var(--line)" stroke-width="1"/>`;
  $('moon').setAttribute('aria-label', `月齢 ${age.toFixed(1)} の月`);
}

function renderTideSummary() {
  const [a, b] = dayRange(), noon = a + 12 * HOUR, age = moonAge(noon);
  drawMoon(age);
  const day = S.daily?.find(d => d.d === a);
  const sun = day?.rise ? `${day.rise.slice(11, 16)} / ${day.set.slice(11, 16)}` : '—';
  $('tide-sum').innerHTML = `<dt>${esc(md(a))}</dt><dd class="big">${tideName(age)}</dd><dt>月齢</dt><dd>${age.toFixed(1)}（正午）</dd><dt>日の出／日の入</dt><dd>${esc(sun)}</dd>`;
  const ev = extremes(S.tide).filter(e => e.t >= a && e.t < b);
  $('tide-events').innerHTML = ev.length ? ev.map(e => `<li class="${e.hi ? 'hi' : 'lo'}">${e.hi ? '満潮' : '干潮'}<b>${hm(e.t)}</b>${Math.round(e.v)} cm</li>`).join('')
    : '<li>この日の満潮・干潮は見つかりませんでした</li>';
  $('tide-src').textContent = '潮位 cm ・ ' + S.tideSrc;
}
function renderTable() {
  const rows = dayWx();
  $('hourly').innerHTML = '<thead><tr><th>時刻</th><th>風向</th><th>風速</th><th>最大瞬間</th><th>降水</th><th>潮位</th><th>月齢</th></tr></thead><tbody>' +
    rows.map(w => `<tr><td>${hm(w.t)}</td><td>${dirName(w.windDir)}</td><td class="${(w.windSpeed ?? 0) >= STRONG ? 'w' : ''}">${fmt1(w.windSpeed)}</td>` +
      `<td>${fmt1(w.gust)}</td><td>${fmt1(w.precip)}</td><td>${w.tide == null ? '—' : Math.round(w.tide)}</td><td>${w.moonAge.toFixed(1)}</td></tr>`).join('') + '</tbody>';
}
function renderDay() {
  document.querySelectorAll('.days button').forEach(b => b.setAttribute('aria-selected', String(+b.dataset.day === S.day)));
  renderTideSummary(); chart('tide-chart', drawTide); chart('wind-chart', drawWind); chart('rain-chart', drawRain); renderTable();
}

const tip = $('tip');
function showTip(ev, text) {
  tip.textContent = text; tip.hidden = false;
  const w = tip.offsetWidth, x = Math.min(window.innerWidth - w - 8, Math.max(8, ev.clientX - w / 2));
  tip.style.left = x + 'px'; tip.style.top = Math.max(8, ev.clientY - 52) + 'px';
}
function hideTip() { tip.hidden = true; }
document.addEventListener('scroll', hideTip, { passive: true });

/* ---------- 地図（MapLayer の重ね合わせ） ---------- */
const MAP = { engine: '', map: null, markers: [], overlays: {}, opacity: +store.get('opacity', 0.65) };
LAYERS.forEach(l => { l.on = store.get('layer:' + l.id, l.on); });

function loadScript(src) {
  return new Promise((res, rej) => { const s = document.createElement('script'); s.src = src; s.async = true; s.onload = res; s.onerror = () => rej(new Error('読み込み失敗')); document.head.appendChild(s); });
}
function loadCSS(href) { const l = document.createElement('link'); l.rel = 'stylesheet'; l.href = href; document.head.appendChild(l); }

async function ensureMap() {
  if (MAP.map) return;
  const key = store.get('gkey', '');
  if (key) {
    try { await loadGoogle(key); initGoogle(); return; }
    catch (e) { $('map-note').textContent = 'Google マップを読み込めなかったため、OpenStreetMap で表示しています（API キーを確認してください）。'; }
  }
  try {
    loadCSS('https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css');
    if (!window.L) await loadScript('https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js');
    initLeaflet();
  } catch {
    $('map').innerHTML = '<div class="msg">地図を読み込めませんでした。通信状況を確認してください。</div>';
  }
}
function loadGoogle(key) {
  if (window.google?.maps?.Map) return Promise.resolve();
  return new Promise((res, rej) => {
    const tm = setTimeout(() => rej(new Error('timeout')), 15000);
    window.__gmReady = () => { clearTimeout(tm); res(); };
    window.gm_authFailure = () => { // キーが無効だと後から呼ばれる
      MAP.map = null; MAP.engine = ''; $('map').innerHTML = '';
      $('map-note').textContent = 'Google Maps API キーが使えませんでした。OpenStreetMap に切り替えます。';
      store.set('gkey-failed', true); ensureMap().then(() => S.sel && focusMap(S.sel));
    };
    loadScript(`https://maps.googleapis.com/maps/api/js?key=${encodeURIComponent(key)}&v=weekly&language=ja&region=JP&callback=__gmReady`).catch(e => { clearTimeout(tm); rej(e); });
  });
}
function initGoogle() {
  const g = window.google.maps;
  MAP.engine = 'google';
  MAP.map = new g.Map($('map'), { center: { lat: 35, lng: 137 }, zoom: 12, mapTypeId: 'hybrid', gestureHandling: 'cooperative',
    streetViewControl: false, fullscreenControl: false, mapTypeControlOptions: { mapTypeIds: ['hybrid', 'roadmap', 'terrain'] } });
  for (const l of LAYERS) {
    MAP.overlays[l.id] = new g.ImageMapType({ name: l.name, tileSize: new g.Size(256, 256), opacity: MAP.opacity, maxZoom: 21,
      getTileUrl: (c, z) => { const n = 2 ** z, x = ((c.x % n) + n) % n; return c.y < 0 || c.y >= n ? null : l.tile(x, c.y, z); } });
  }
  applyLayers();
  $('map-engine').textContent = 'Google Maps';
}
function initLeaflet() {
  const L = window.L;
  MAP.engine = 'leaflet';
  MAP.map = L.map($('map'), { zoomControl: true, attributionControl: true, tap: true }).setView([35, 137], 12);
  L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', { maxZoom: 19, attribution: '© OpenStreetMap contributors' }).addTo(MAP.map);
  MAP.overlays.gebco = L.tileLayer.wms('https://wms.gebco.net/mapserv', { layers: 'GEBCO_LATEST', format: 'image/png', transparent: true, version: '1.1.1', opacity: MAP.opacity, attribution: 'GEBCO' });
  MAP.overlays.ocean = L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/Ocean/World_Ocean_Base/MapServer/tile/{z}/{y}/{x}', { maxNativeZoom: 13, maxZoom: 19, opacity: MAP.opacity, attribution: 'Esri, GEBCO, NOAA' });
  applyLayers();
  $('map-engine').textContent = 'OpenStreetMap（Google キー未設定）';
  if (!$('map-note').textContent) $('map-note').textContent = '設定で Google Maps API キーを入れると Google マップ（航空写真）で表示します。';
}
function applyLayers() {
  if (!MAP.map) return;
  if (MAP.engine === 'google') {
    const ov = MAP.map.overlayMapTypes; ov.clear();
    for (const l of LAYERS) if (l.on) { MAP.overlays[l.id].setOpacity(MAP.opacity); ov.push(MAP.overlays[l.id]); }
  } else {
    // 等深線の海洋図を下、GEBCO を上に重ねる
    for (const id of ['ocean', 'gebco']) {
      const o = MAP.overlays[id], l = LAYERS.find(x => x.id === id);
      if (l.on) { o.setOpacity(MAP.opacity); if (!MAP.map.hasLayer(o)) o.addTo(MAP.map); o.bringToFront(); } else MAP.map.removeLayer(o);
    }
  }
}
function renderLayerCtl() {
  $('layer-ctl').innerHTML = LAYERS.map(l => `<button type="button" class="chip" data-layer="${l.id}" aria-pressed="${l.on}">${esc(l.name)}</button>`).join('') +
    `<div class="legend">${TYPES.map(t => `<span><i class="dot" style="background:${t.color}"></i>${t.label}</span>`).join('')}</div>`;
}
function refreshMarkers() {
  if (!MAP.map) return;
  MAP.markers.forEach(mk => MAP.engine === 'google' ? mk.setMap(null) : mk.remove()); MAP.markers = [];
  const list = S.points.some(p => p.id === S.sel?.id) ? S.points : [...S.points, S.sel].filter(Boolean);
  for (const p of list) {
    const sel = p.id === S.sel?.id, color = TYPE[p.type].color;
    let mk;
    if (MAP.engine === 'google') {
      const g = window.google.maps;
      mk = new g.Marker({ position: { lat: p.lat, lng: p.lon }, map: MAP.map, title: p.name, zIndex: sel ? 999 : 1,
        icon: { path: g.SymbolPath.CIRCLE, scale: sel ? 10 : 6, fillColor: color, fillOpacity: 1, strokeColor: '#fff', strokeWeight: 2 } });
      mk.addListener('click', () => selectPoint(p));
    } else {
      mk = window.L.circleMarker([p.lat, p.lon], { radius: sel ? 10 : 6, color: '#fff', weight: 2, fillColor: color, fillOpacity: 1 })
        .bindTooltip(p.name).on('click', () => selectPoint(p)).addTo(MAP.map);
      if (sel) mk.bringToFront();
    }
    MAP.markers.push(mk);
  }
}
async function focusMap(p) {
  await ensureMap(); if (!MAP.map) return;
  if (MAP.engine === 'google') { MAP.map.setCenter({ lat: p.lat, lng: p.lon }); MAP.map.setZoom(13); }
  else { MAP.map.invalidateSize(); MAP.map.setView([p.lat, p.lon], 13); }
  refreshMarkers();
}

/* ---------- 画面の切り替え ---------- */
function showDetail(on) {
  $('list-view').hidden = on; $('detail-view').hidden = !on; $('back').hidden = !on;
  $('title').textContent = on && S.sel ? S.sel.name : '釣り情報';
  if (on && MAP.engine === 'leaflet') setTimeout(() => MAP.map.invalidateSize(), 50);
}
async function selectPoint(p) {
  S.sel = p; store.set('sel', p);
  $('d-name').textContent = p.name;
  $('d-type').textContent = p.kind; $('d-type').style.background = TYPE[p.type].color + '33';
  $('d-meta').textContent = `${p.pref} ・ 北緯 ${p.lat.toFixed(4)}° 東経 ${p.lon.toFixed(4)}°`;
  updateFav();
  if (location.hash !== '#spot') { S.pushed = true; location.hash = 'spot'; } else showDetail(true);
  window.scrollTo(0, 0);
  $('tide-src').textContent = '読み込み中…'; $('tide-events').innerHTML = '';
  focusMap(p);
  const r = await loadWeather(p);
  if (S.sel !== p) return;
  Object.assign(S, { wx: r.wx, start: r.start, tide: r.tide, tideSrc: r.tideSrc, daily: r.daily });
  if (!r.wxOk) $('map-note').textContent = '気象予報を取得できませんでした。電波状況を確認してください。';
  renderDay();
}
function updateFav() {
  const on = S.favs.some(f => f.id === S.sel?.id);
  $('fav').setAttribute('aria-pressed', String(on)); $('fav').textContent = on ? '★ お気に入り登録済み' : '☆ お気に入りに追加';
}
function route() {
  if (location.hash !== '#spot') S.pushed = false;
  if (location.hash === '#spot' && S.sel) showDetail(true);
  else { showDetail(false); renderList(); }
}

/* ---------- イベント ---------- */
$('pref').innerHTML = '<option value="">選んでください</option>' + PREFS.map(p => `<option${p === S.pref ? ' selected' : ''}>${p}</option>`).join('');
$('pref').addEventListener('change', e => { S.pref = e.target.value; store.set('pref', S.pref); loadPoints(S.pref); });
$('q').addEventListener('input', e => { S.q = e.target.value; renderList(); });
$('chips').addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b) return;
  if (b.id === 'sort') {
    if (S.sort === 'near') { S.sort = 'name'; renderChips(); renderList(); return; }
    if (!navigator.geolocation) return setStatus('この端末では現在地を使えません。', true);
    setStatus('現在地を確認しています…');
    navigator.geolocation.getCurrentPosition(pos => {
      S.here = [pos.coords.latitude, pos.coords.longitude]; S.sort = 'near'; renderChips(); renderList();
    }, () => setStatus('現在地を取得できませんでした。iPhone の「設定 → プライバシー → 位置情報サービス」で Safari を許可してください。', true),
    { enableHighAccuracy: false, timeout: 10000, maximumAge: 600000 });
    return;
  }
  const t = b.dataset.type;
  if (S.filter.has(t)) S.filter.delete(t); else S.filter.add(t);
  if (!S.filter.size) S.filter.add(t);
  renderChips(); renderList();
});
$('list').addEventListener('click', e => {
  const b = e.target.closest('button[data-id]'); if (!b) return;
  const src = b.dataset.fav === '1' ? S.favs : S.points;
  const p = src.find(x => x.id === b.dataset.id); if (p) selectPoint(p);
});
$('back').addEventListener('click', () => { if (S.pushed) { S.pushed = false; history.back(); } else location.hash = ''; });
window.addEventListener('hashchange', route);
document.querySelector('.days').addEventListener('click', e => {
  const b = e.target.closest('button[data-day]'); if (!b) return; S.day = +b.dataset.day; hideTip(); renderDay();
});
$('fav').addEventListener('click', () => {
  if (!S.sel) return;
  const i = S.favs.findIndex(f => f.id === S.sel.id);
  if (i >= 0) S.favs.splice(i, 1); else S.favs.unshift(S.sel);
  store.set('favs', S.favs); updateFav();
});
$('layer-ctl').addEventListener('click', e => {
  const b = e.target.closest('button[data-layer]'); if (!b) return;
  const l = LAYERS.find(x => x.id === b.dataset.layer); l.on = !l.on; store.set('layer:' + l.id, l.on);
  renderLayerCtl(); applyLayers();
});
$('opacity').value = MAP.opacity;
$('opacity').addEventListener('input', e => { MAP.opacity = +e.target.value; store.set('opacity', MAP.opacity); applyLayers(); });

const dlg = $('settings');
$('open-settings').addEventListener('click', () => { $('gkey').value = store.get('gkey', ''); dlg.showModal ? dlg.showModal() : dlg.setAttribute('open', ''); });
$('settings-form').addEventListener('submit', e => {
  e.preventDefault();
  const v = $('gkey').value.trim(), old = store.get('gkey', '');
  if (v) store.set('gkey', v); else store.del('gkey');
  dlg.close ? dlg.close() : dlg.removeAttribute('open');
  if (v !== old) location.reload(); // 地図エンジンを切り替えるため読み直す
});
$('clear-cache').addEventListener('click', () => {
  try { Object.keys(localStorage).filter(k => k.startsWith('pts:')).forEach(k => localStorage.removeItem(k)); } catch { /* noop */ }
  $('clear-cache').textContent = '消しました';
  if (S.pref) loadPoints(S.pref);
});

/* ---------- 起動 ---------- */
renderChips(); renderLayerCtl();
if (S.pref) loadPoints(S.pref);
const last = store.get('sel', null);
if (location.hash === '#spot' && last) selectPoint(last); else route();
})();
