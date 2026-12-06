/* 釣り情報 — 潮汐・気象・海図（iPhone 向け Web アプリ）
 * データ取得元
 *   釣りポイント／漁港 : OpenStreetMap（Overpass API）
 *   天気・気温・雨・風 : Open-Meteo Forecast API
 *   潮位・波高・周期・水温 : Open-Meteo Marine API（潮位が取れない地点は月と太陽の位置から簡易推算）
 *   月齢・旧暦・月や太陽の出入り : 端末内で天文計算
 *   地図 : Google Maps JavaScript API（キー未設定時は Leaflet）
 *   水深・等深線・等高線 : 標高タイル（AWS Terrain Tiles, Terrarium 形式）から端末で描画
 *   底質 : 国土地理院 沿岸海域土地条件図（整備済み海域）、OpenStreetMap の seabed_area
 */
(() => {
'use strict';

/* ================= 定数 ================= */
const PREFS = ['北海道','青森県','岩手県','宮城県','秋田県','山形県','福島県','茨城県','栃木県','群馬県',
  '埼玉県','千葉県','東京都','神奈川県','新潟県','富山県','石川県','福井県','山梨県','長野県','岐阜県',
  '静岡県','愛知県','三重県','滋賀県','京都府','大阪府','兵庫県','奈良県','和歌山県','鳥取県','島根県',
  '岡山県','広島県','山口県','徳島県','香川県','愛媛県','高知県','福岡県','佐賀県','長崎県','熊本県',
  '大分県','宮崎県','鹿児島県','沖縄県'];
const INLAND = new Set(['栃木県','群馬県','埼玉県','山梨県','長野県','岐阜県','滋賀県','奈良県']);
const TYPES = [
  { id: 'port',  label: '漁港',        color: '#4d9cf0' },
  { id: 'spot',  label: '釣り場',      color: '#f47230' },
  { id: 'beach', label: '海水浴場',    color: '#00b894' },
  { id: 'other', label: '港・堤防ほか', color: '#a0aab4' },
];
const TYPE = Object.fromEntries(TYPES.map(t => [t.id, t]));
const OVERPASS = ['https://overpass-api.de/api/interpreter', 'https://overpass.kumi.systems/api/interpreter', 'https://overpass.private.coffee/api/interpreter'];
const JST = 9 * 3600e3, MIN = 60e3, HOUR = 3600e3, DAY = 864e5, D2R = Math.PI / 180, SYN = 29.530588853;
const DIRS = ['北','北北東','北東','東北東','東','東南東','南東','南南東','南','南南西','南西','西南西','西','西北西','北西','北北西'];
const WD = '日月火水木金土';
const STRONG = 8;
// 旧暦日 → 潮回り（1〜30日）
const SIO = ['', '大潮','大潮','大潮','中潮','中潮','中潮','中潮','小潮','小潮','長潮','若潮','中潮','中潮','大潮','大潮',
  '大潮','大潮','中潮','中潮','中潮','中潮','小潮','小潮','小潮','長潮','若潮','中潮','中潮','大潮','大潮'];

/** @typedef {{id:string,pref:string,name:string,lat:number,lon:number,type:string,kind:string}} LocationData */
/** @typedef {{t:number,windDir:?number,windSpeed:?number,gust:?number,precip:?number,temp:?number,code:?number,waveH:?number,waveP:?number,sst:?number,tide:?number,moonAge:number}} WeatherData */
/** @typedef {{id:string,name:string,kind:'terrain'|'contour'|'seabed'|'chart',type:'dem'|'xyz'|'vector'|'wms',url?:string,minZ?:number,maxZ?:number,on:boolean}} MapLayer */

/* ================= 小道具 ================= */
const $ = id => document.getElementById(id);
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const pad = n => String(n).padStart(2, '0');
const store = {
  get(k, d) { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch { /* 保存できなくても動かす */ } },
  del(k) { try { localStorage.removeItem(k); } catch { /* noop */ } },
};
const parseLocal = s => { const [d, t = '0:0'] = s.split('T'); const [y, m, dd] = d.split('-').map(Number); const [h, mi] = t.split(':').map(Number); return Date.UTC(y, m - 1, dd, h, mi) - JST; };
const J = ms => new Date(ms + JST); // getUTC* で日本時間の値が取れる
const hm = ms => { const d = J(ms); return pad(d.getUTCHours()) + ':' + pad(d.getUTCMinutes()); };
const jstMidnight = ms => Math.floor((ms + JST) / DAY) * DAY - JST;
const dirName = deg => deg == null ? '—' : DIRS[Math.round((((deg % 360) + 360) % 360) / 22.5) % 16];
const f1 = v => v == null || isNaN(v) ? '—' : (Math.round(v * 10) / 10).toFixed(1);
const distKm = (a, b, c, d) => Math.hypot((d - b) * D2R * Math.cos((a + c) / 2 * D2R), (c - a) * D2R) * 6371;
async function fetchJSON(url, opt = {}, ms = 30000) {
  const ac = new AbortController(), tm = setTimeout(() => ac.abort(), ms);
  try { const r = await fetch(url, { ...opt, signal: ac.signal }); if (!r.ok) throw new Error('HTTP ' + r.status); return await r.json(); }
  finally { clearTimeout(tm); }
}

/* ================= 天文計算 ================= */
const julian = ms => ms / DAY + 2440587.5;
const norm = x => ((x % 360) + 360) % 360;
function ephem(jd) { // 太陽・月の黄経黄緯（度）— 低精度式
  const T = (jd - 2451545) / 36525, s = x => Math.sin(x * D2R);
  const M = 357.52911 + 35999.05029 * T;
  const sun = norm(280.46646 + 36000.76983 * T + 1.914602 * s(M) + 0.019993 * s(2 * M));
  const L = 218.3164477 + 481267.88123421 * T, D = 297.8501921 + 445267.1114034 * T;
  const Mp = 134.9633964 + 477198.8675055 * T, F = 93.272095 + 483202.0175233 * T;
  const mlon = norm(L + 6.288774 * s(Mp) + 1.274027 * s(2 * D - Mp) + 0.658314 * s(2 * D) + 0.213618 * s(2 * Mp)
    - 0.185116 * s(M) - 0.114332 * s(2 * F) + 0.058793 * s(2 * D - 2 * Mp) + 0.057066 * s(2 * D - M - Mp)
    + 0.053322 * s(2 * D + Mp) + 0.045758 * s(2 * D - M));
  const mlat = 5.128122 * s(F) + 0.280602 * s(Mp + F) + 0.277693 * s(Mp - F) + 0.173237 * s(2 * D - F);
  return { sun, mlon, mlat };
}
const elong = jd => { const e = ephem(jd); return norm(e.mlon - e.sun); };
function newMoonBefore(ms) {
  const jd = julian(ms); let t = jd - elong(jd) / 12.1907;
  for (let i = 0; i < 6; i++) { let e = elong(t); if (e > 180) e -= 360; t -= e / 12.1907; }
  let r = (t - 2440587.5) * DAY; if (r > ms) r -= SYN * DAY; return r;
}
const moonAge = ms => (ms - newMoonBefore(ms)) / DAY;
const sunLonAt = ms => ephem(julian(ms)).sun;
function lunarDate(dayStart) { // 旧暦（月・日・閏）
  const nm1 = newMoonBefore(dayStart + DAY - 1), d1 = jstMidnight(nm1);
  const day = Math.round((dayStart - d1) / DAY) + 1;
  const monthOf = (a, b) => { // [a,b) の日付に中気があればその月
    const l1 = sunLonAt(a); let l2 = sunLonAt(b); if (l2 < l1) l2 += 360;
    const k = Math.ceil((l1 + 1e-9) / 30) * 30; if (k > l2) return null;
    return ((Math.round(norm(k) / 30) + 1) % 12) + 1;
  };
  const d2 = jstMidnight(newMoonBefore(nm1 + 31 * DAY));
  let m = monthOf(d1, d2), leap = false;
  if (m == null) { const d0 = jstMidnight(newMoonBefore(nm1 - DAY)); m = monthOf(d0, d1) ?? 0; leap = true; }
  return { month: m, day, leap };
}
function equToHorizon(lonEcl, latEcl, jd, lat, lon) {
  const eps = 23.4393 * D2R, l = lonEcl * D2R, b = latEcl * D2R;
  const ra = Math.atan2(Math.sin(l) * Math.cos(eps) - Math.tan(b) * Math.sin(eps), Math.cos(l));
  const dec = Math.asin(Math.sin(b) * Math.cos(eps) + Math.cos(b) * Math.sin(eps) * Math.sin(l));
  const gmst = norm(280.46061837 + 360.98564736629 * (jd - 2451545));
  const H = (gmst + lon) * D2R - ra, p = lat * D2R;
  return Math.asin(Math.sin(p) * Math.sin(dec) + Math.cos(p) * Math.cos(dec) * Math.cos(H)) / D2R;
}
function riseSet(dayStart, lat, lon, body) { // 日本時間のその日の出・入り（ms or null）
  const h0 = body === 'sun' ? -0.833 : 0.125;
  const alt = ms => { const jd = julian(ms), e = ephem(jd); return (body === 'sun' ? equToHorizon(e.sun, 0, jd, lat, lon) : equToHorizon(e.mlon, e.mlat, jd, lat, lon)) - h0; };
  let rise = null, set = null, prev = alt(dayStart);
  for (let t = dayStart + 10 * MIN; t <= dayStart + DAY; t += 10 * MIN) {
    const a = alt(t);
    if (prev < 0 && a >= 0 && rise == null) rise = t - 10 * MIN * a / (a - prev);
    if (prev >= 0 && a < 0 && set == null) set = t - 10 * MIN * a / (a - prev);
    prev = a;
  }
  return { rise, set };
}
function modelTide(ms, lon) { // M2 + S2 による簡易推算（平均海面基準 cm）
  const e = elong(julian(ms)) * D2R, ut = (((ms / HOUR) % 24) + 24) % 24;
  const Hs = (ut * 15 + lon - 180) * D2R, Hm = Hs - e;
  return 50 * Math.cos(2 * Hm - 150 * D2R) + 23 * Math.cos(2 * Hs - Math.PI);
}

/* ================= 状態 ================= */
const S = {
  pref: store.get('pref', ''), points: /** @type {LocationData[]} */ ([]), filter: new Set(TYPES.map(t => t.id)),
  q: '', sort: 'name', here: null, sel: /** @type {LocationData|null} */ (store.get('sel', null)),
  day: jstMidnight(Date.now()), wx: /** @type {WeatherData[]} */ ([]), tide: [], tideSrc: '', z0: 0, daily: [],
  favs: /** @type {LocationData[]} */ (store.get('favs', [])), datum: store.get('datum', 'cdl'), loadSeq: 0, wxSeq: 0,
};

/* ================= 釣りポイント（LocationData） ================= */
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
function parseOverpass(json, pref) {
  const out = [], order = Object.fromEntries(TYPES.map((t, i) => [t.id, i]));
  for (const el of json.elements || []) {
    const tags = el.tags || {}, name = tags['name:ja'] || tags.name;
    const lat = el.lat ?? el.center?.lat, lon = el.lon ?? el.center?.lon;
    if (!name || lat == null || lon == null) continue;
    const [type, kind] = classify({ ...tags, name });
    const dup = out.find(p => p.name === name && distKm(p.lat, p.lon, lat, lon) < 3);
    if (dup) { if (order[type] < order[dup.type]) Object.assign(dup, { type, kind }); continue; }
    out.push({ id: el.type[0] + el.id, pref, name: String(name), lat: +lat, lon: +lon, type, kind });
  }
  return out.sort((a, b) => order[a.type] - order[b.type] || a.name.localeCompare(b.name, 'ja'));
}
async function loadPoints(pref) {
  const seq = ++S.loadSeq; S.points = []; renderList();
  if (!pref) return setStatus('都道府県を選ぶと、釣りポイントと漁港の一覧が出ます。');
  const key = 'pts:' + pref, cached = store.get(key, null);
  if (cached && Date.now() - cached.at < 7 * DAY) { S.points = cached.data; renderList(); refreshMarkers(); return; }
  setStatus(`${pref}の釣りポイントを読み込んでいます…（20秒ほどかかることがあります）`);
  const body = 'data=' + encodeURIComponent(overpassQuery(PREFS.indexOf(pref) + 1));
  let err;
  for (const ep of OVERPASS) {
    try {
      const json = await fetchJSON(ep, { method: 'POST', body, headers: { 'Content-Type': 'application/x-www-form-urlencoded' } }, 70000);
      if (seq !== S.loadSeq) return;
      S.points = parseOverpass(json, pref); store.set(key, { at: Date.now(), data: S.points });
      renderList(); refreshMarkers(); return;
    } catch (e) { err = e; }
  }
  if (seq === S.loadSeq) setStatus(`読み込めませんでした（${err?.message || '通信エラー'}）。電波の良い所で、もう一度都道府県を選び直してください。`, true);
}
function setStatus(msg, bad = false) { const el = $('list-status'); el.textContent = msg; el.classList.toggle('err', bad); }
function renderChips() {
  $('chips').innerHTML = TYPES.map(t => `<button type="button" class="chip" data-type="${t.id}" aria-pressed="${S.filter.has(t.id)}"><span class="dot" style="background:${t.color}"></span>${t.label}</button>`).join('') +
    `<button type="button" class="chip" id="sort" aria-pressed="${S.sort === 'near'}">現在地から近い順</button>`;
}
function itemHTML(p, fav) {
  const d = S.sort === 'near' && S.here ? ` ・ ${distKm(S.here[0], S.here[1], p.lat, p.lon).toFixed(1)} km` : '';
  return `<li><button type="button" data-id="${esc(p.id)}" data-fav="${fav ? 1 : 0}"><span class="dot" style="background:${(TYPE[p.type] || TYPE.other).color}"></span>` +
    `<span class="nm">${fav ? '<span class="star">♥ </span>' : ''}${esc(p.name)}</span><span class="ty">${esc(p.kind)}${esc(d)}</span></button></li>`;
}
function renderList() {
  const q = S.q.trim();
  let rows = S.points.filter(p => S.filter.has(p.type) && (!q || p.name.includes(q)));
  if (S.sort === 'near' && S.here) rows = rows.slice().sort((a, b) => distKm(S.here[0], S.here[1], a.lat, a.lon) - distKm(S.here[0], S.here[1], b.lat, b.lon));
  const favs = S.favs.filter(p => !q || p.name.includes(q));
  let html = '';
  if (favs.length) html += '<li class="sec">マイポイント</li>' + favs.map(p => itemHTML(p, true)).join('');
  if (rows.length) html += `<li class="sec">${esc(S.pref)}（${rows.length}件）</li>` + rows.slice(0, 400).map(p => itemHTML(p, false)).join('');
  $('list').innerHTML = html;
  if (!S.pref) return;
  const st = $('list-status');
  if (S.points.length && !rows.length) setStatus('条件に合う地点がありません。種別や名前の絞り込みを変えてみてください。');
  else if (S.points.length) setStatus(rows.length > 400 ? '先頭の400件を表示しています。名前で絞り込めます。' : '地点を選ぶと、潮汐・天気を表示します。');
  else if (!st.classList.contains('err') && !/読み込んで/.test(st.textContent))
    setStatus(INLAND.has(S.pref) ? `${S.pref}は海に面していないため、登録されている釣り場が少ないか、ありません。` : '地点が見つかりませんでした。');
}

/* ================= 気象・潮汐（WeatherData） ================= */
async function loadWeather(p) {
  const ll = `latitude=${p.lat.toFixed(4)}&longitude=${p.lon.toFixed(4)}&timezone=Asia%2FTokyo&past_days=1&forecast_days=7`;
  const fcURL = `https://api.open-meteo.com/v1/forecast?${ll}&hourly=temperature_2m,weather_code,precipitation,wind_speed_10m,wind_direction_10m,wind_gusts_10m` +
    `&daily=weather_code,wind_speed_10m_max&wind_speed_unit=ms`;
  const mrURL = `https://marine-api.open-meteo.com/v1/marine?${ll}&hourly=sea_level_height_msl,wave_height,wave_period,sea_surface_temperature&cell_selection=sea`;
  const [fc, mr] = await Promise.allSettled([fetchJSON(fcURL), fetchJSON(mrURL)]);
  return buildWeather(fc.status === 'fulfilled' ? fc.value : null, mr.status === 'fulfilled' ? mr.value : null, p);
}
function buildWeather(fc, mr, p) {
  const start = fc?.hourly?.time?.length ? parseLocal(fc.hourly.time[0]) : jstMidnight(Date.now()) - DAY;
  const n = 8 * 24, H = fc?.hourly || {}, M = mr?.hourly || {}, fi = new Map(), mi = new Map();
  (H.time || []).forEach((s, i) => fi.set(parseLocal(s), i));
  (M.time || []).forEach((s, i) => mi.set(parseLocal(s), i));
  const g = (o, k, i) => i == null ? null : o[k]?.[i] ?? null;
  /** @type {WeatherData[]} */ const wx = [];
  for (let k = 0; k < n; k++) {
    const t = start + k * HOUR, i = fi.get(t), j = mi.get(t), sl = g(M, 'sea_level_height_msl', j);
    wx.push({ t, temp: g(H, 'temperature_2m', i), code: g(H, 'weather_code', i), precip: g(H, 'precipitation', i),
      windSpeed: g(H, 'wind_speed_10m', i), windDir: g(H, 'wind_direction_10m', i), gust: g(H, 'wind_gusts_10m', i),
      waveH: g(M, 'wave_height', j), waveP: g(M, 'wave_period', j), sst: g(M, 'sea_surface_temperature', j),
      tide: sl == null ? null : sl * 100, moonAge: moonAge(t) });
  }
  const ok = wx.filter(w => w.tide != null).length >= n * 0.9;
  let tide;
  if (ok) { fillGaps(wx); tide = densify(wx.map(w => w.tide), start); }
  else { tide = modelSeries(start, start + n * HOUR, p.lon); wx.forEach(w => { w.tide = modelTide(w.t, p.lon); }); }
  const vs = tide.map(x => x.v), z0 = Math.round((Math.max(...vs) - Math.min(...vs)) / 2 / 5) * 5;
  const daily = fc?.daily ? fc.daily.time.map((d, i) => ({ d: parseLocal(d), code: fc.daily.weather_code?.[i], wmax: fc.daily.wind_speed_10m_max?.[i] })) : [];
  return { wx, tide, z0, daily, ok, wxOk: !!fc, tideSrc: ok ? 'Open-Meteo 海況モデル' : '月と太陽の位置からの簡易推算' };
}
function fillGaps(wx) {
  for (let i = 0; i < wx.length; i++) {
    if (wx[i].tide != null) continue;
    let a = i - 1; while (a >= 0 && wx[a].tide == null) a--;
    let b = i + 1; while (b < wx.length && wx[b].tide == null) b++;
    wx[i].tide = a < 0 ? wx[b]?.tide ?? 0 : b >= wx.length ? wx[a].tide : wx[a].tide + (wx[b].tide - wx[a].tide) * (i - a) / (b - a);
  }
}
function densify(vals, start) { // 1時間値 → 10分刻み（Catmull-Rom）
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
function modelSeries(a, b, lon) { const o = []; for (let t = a; t <= b; t += 10 * MIN) o.push({ t, v: modelTide(t, lon) }); return o; }
function extremes(series) {
  const ev = [];
  for (let i = 1; i < series.length - 1; i++) {
    const a = series[i - 1].v, b = series[i].v, c = series[i + 1].v, hi = b > a && b >= c, lo = b < a && b <= c;
    if (!hi && !lo) continue;
    const prev = ev[ev.length - 1];
    if (prev && Math.abs(prev.v - b) < 3) { if (prev.hi !== hi) ev.pop(); continue; }
    // 10分刻みの点を放物線で補間して、時刻と高さを細かく出す
    const den = a - 2 * b + c, off = den ? Math.max(-0.5, Math.min(0.5, 0.5 * (a - c) / den)) : 0;
    ev.push({ t: series[i].t + off * (series[i + 1].t - series[i].t), v: b - 0.25 * (a - c) * off, hi });
  }
  return ev;
}
// 表示用の潮位（基準面の切り替え）
const lv = v => v + (S.datum === 'cdl' ? S.z0 : 0);
function tideFor(a, b) { // [a,b] を含む系列（範囲外の日は簡易推算）
  const t0 = S.tide[0]?.t, t1 = S.tide[S.tide.length - 1]?.t;
  if (S.tide.length && a >= t0 && b <= t1) return { pts: S.tide.filter(p => p.t >= a && p.t <= b), model: S.tideSrc.includes('推算') };
  return { pts: S.sel ? modelSeries(a, b, S.sel.lon) : [], model: true };
}

/* ================= 天気アイコン ================= */
function wxIcon(code, night) {
  const sun = '<g><circle cx="13" cy="13" r="5.5" fill="#ffc83d"/><g stroke="#ffc83d" stroke-width="2" stroke-linecap="round"><path d="M13 2.5v3M13 20.5v3M2.5 13h3M20.5 13h3M5.6 5.6l2 2M18.4 18.4l2 2M5.6 20.4l2-2M18.4 7.6l2-2"/></g></g>';
  const moon = '<path d="M17 4a9 9 0 1 0 8 13A9 9 0 0 1 17 4z" fill="#ffe27a"/>';
  const cloud = (x = 0, y = 0, c = '#e6ebf2') => `<path transform="translate(${x} ${y})" d="M8 26h16a5 5 0 0 0 .5-10A7 7 0 0 0 11 14.5 5.8 5.8 0 0 0 8 26z" fill="${c}"/>`;
  if (code == null) return '<svg viewBox="0 0 32 32"></svg>';
  if (code === 0) return `<svg viewBox="0 0 32 32">${night ? moon : `<g transform="translate(3 3)">${sun}</g>`}</svg>`;
  if (code <= 2) return `<svg viewBox="0 0 32 32">${night ? `<g transform="translate(-3 -2) scale(.8)">${moon}</g>` : `<g transform="translate(-1 -1) scale(.85)">${sun}</g>`}${cloud(2, 2)}</svg>`;
  if (code === 3) return `<svg viewBox="0 0 32 32">${cloud(0, 0)}</svg>`;
  if (code === 45 || code === 48) return '<svg viewBox="0 0 32 32"><g stroke="#cfd7e3" stroke-width="2.5" stroke-linecap="round"><path d="M5 11h22M3 16h22M7 21h20"/></g></svg>';
  if (code >= 95) return `<svg viewBox="0 0 32 32">${cloud(0, -4, '#b9c3d2')}<path d="M17 20l-4 6h4l-2 5 6-8h-4l2-3z" fill="#ffd43b"/></svg>`;
  if ((code >= 71 && code <= 77) || code === 85 || code === 86) return '<svg viewBox="0 0 32 32"><g stroke="#e8f4ff" stroke-width="2.4" stroke-linecap="round"><path d="M16 4v24M5.6 10l20.8 12M5.6 22l20.8-12"/></g></svg>';
  // 雨：青い傘
  return '<svg viewBox="0 0 32 32"><path d="M3 15A13 12 0 0 1 29 15c-2-2-4.5-2-6.5 0-2-2-4.5-2-6.5 0-2-2-4.5-2-6.5 0-2-2-4.5-2-6.5 0z" fill="#2f7cf6"/><path d="M16 15v11a3 3 0 0 1-6 0" fill="none" stroke="#2f7cf6" stroke-width="2.4" stroke-linecap="round"/><path d="M16 3v2" stroke="#2f7cf6" stroke-width="2.4"/></svg>';
}
const arrow = deg => deg == null ? '' : `<svg viewBox="0 0 24 24"><g transform="rotate(${deg + 180} 12 12)"><path d="M12 2l6 18-6-4-6 4z" fill="#fff"/></g></svg>`;

/* ================= ホーム画面 ================= */
const dayLabel = ms => { const d = J(ms); return `${d.getUTCMonth() + 1}月${d.getUTCDate()}日(${WD[d.getUTCDay()]})`; };
function renderHome() {
  const has = !!S.sel;
  $('p-name').textContent = has ? S.sel.name : '地点を選んでください';
  $('fav').hidden = !has; updateFav();
  const a = S.day, ld = lunarDate(a), today = jstMidnight(Date.now());
  $('d-date').textContent = dayLabel(a); $('d-sio').textContent = SIO[ld.day] || '';
  $('d-prev').textContent = J(a - DAY).getUTCDate() + '日'; $('d-next').textContent = J(a + DAY).getUTCDate() + '日';
  $('d-pick').value = new Date(a + JST).toISOString().slice(0, 10);
  if (!has) {
    $('tide-chart').innerHTML = ''; $('wx-table').innerHTML = '<div class="empty" style="grid-column:1/-1">「マイポイント」から都道府県と地点を選んでください。<br><br><a class="primary" href="#points" style="display:inline-block;text-decoration:none">地点を探す</a></div>';
    $('now-box').hidden = true; $('countdown').textContent = ''; renderMoonPanel(); renderDays(); return;
  }
  drawChart(); renderWxTable(); renderMoonPanel(); renderDays(); renderHourly(); tick();
  const off = a < today - DAY || a >= today + 7 * DAY;
  $('tide-src').textContent = ` 潮位：${tideFor(a, a + DAY).model ? '月と太陽の位置からの簡易推算' : S.tideSrc}` +
    `（${S.datum === 'cdl' ? `平均海面−${S.z0} cm を 0 とした推定基準面` : '平均海面基準'}）。${off ? 'この日は予報期間外のため、天気は表示できません。' : ''}`;
}

const charts = new Map();
function chart(svg, draw) { charts.set(svg.id, draw); if (!svg._ro) { svg._ro = new ResizeObserver(() => charts.get(svg.id)?.()); svg._ro.observe(svg); } draw(); }
function drawChart() { chart($('tide-chart'), drawTide); }
function niceStep(range, n) { const r = range / n, p = 10 ** Math.floor(Math.log10(r)), m = r / p; return (m < 1.5 ? 1 : m < 3 ? 2 : m < 7 ? 5 : 10) * p; }

function drawTide() {
  const s = $('tide-chart'), W = s.clientWidth, H = s.clientHeight; if (!W || !S.sel) return;
  const a = S.day, b = a + DAY, { pts: wide } = tideFor(a - 6 * HOUR, b + 6 * HOUR), pts = wide.filter(p => p.t >= a && p.t <= b);
  if (pts.length < 2) { s.innerHTML = `<text x="${W / 2}" y="${H / 2}" text-anchor="middle" fill="#fff">潮位データを読み込み中…</text>`; return; }
  const L = 52, R = 8, top = 72, bot = 6, ih = H - top - bot, iw = W - L - R;
  const vals = pts.map(p => lv(p.v)); let lo = Math.min(...vals), hi = Math.max(...vals);
  const span = Math.max(hi - lo, 30), padPx = 58, k = span / Math.max(40, ih - 2 * padPx);
  const vTop = hi + padPx * k, vBot = lo - padPx * k;
  const x = t => L + (t - a) / DAY * iw, y = v => top + (vTop - v) / (vTop - vBot) * ih;
  const st = niceStep(vTop - vBot, 6);
  let g = '';
  const boxOn = Date.now() >= a && Date.now() < b;
  for (let v = Math.ceil(vBot / st) * st; v <= vTop; v += st) {
    const lab = !(boxOn && y(v) < 138);
    g += `<line x1="${L}" x2="${W - R}" y1="${y(v)}" y2="${y(v)}" stroke="${v === 0 ? 'rgba(255,255,255,.75)' : 'rgba(255,255,255,.35)'}" stroke-width="${v === 0 ? 1.5 : 1}" ${v === 0 ? '' : 'stroke-dasharray="5 4"'}/>` +
      (lab ? `<text x="${L - 4}" y="${y(v) + 6}" text-anchor="end" fill="#fff" font-size="16" font-weight="600">${Math.round(v)}</text>` : '');
  }
  g += `<text x="${L - 4}" y="${Math.min(H - 6, y(Math.ceil(vBot / st) * st) + 26)}" text-anchor="end" fill="#fff" font-size="13">(cm)</text>`;
  for (let h = 0; h <= 24; h += 3) g += `<line x1="${x(a + h * HOUR)}" x2="${x(a + h * HOUR)}" y1="6" y2="${H}" stroke="rgba(255,255,255,${h % 24 ? .35 : .6})" stroke-dasharray="${h % 24 ? '5 4' : ''}"/>`;
  // 月と太陽の出ている時間の帯
  const bar = (yy, r, col1, col2, icon) => {
    const segs = [];
    if (r.rise != null && r.set != null) { if (r.rise < r.set) segs.push([r.rise, r.set, 1, 1]); else { segs.push([a, r.set, 0, 1]); segs.push([r.rise, b, 1, 0]); } }
    else if (r.rise != null) segs.push([r.rise, b, 1, 0]); else if (r.set != null) segs.push([a, r.set, 0, 1]);
    let o = '';
    for (const [p, q, sl, sr] of segs) {
      const x1 = x(p), x2 = x(q), w = x2 - x1; if (w < 2) continue;
      o += `<rect x="${x1}" y="${yy}" width="${w}" height="24" fill="url(#${col1})"/>`;
      if (sl && w > 46) o += `<text x="${x1 + 4}" y="${yy + 18}" fill="#fff" font-size="15">${hm(p)}</text>`;
      if (sr && w > 46) o += `<text x="${x2 - 4}" y="${yy + 18}" fill="#fff" font-size="15" text-anchor="end">${hm(q)}</text>`;
      if (w > 130 || (segs.length === 1 && w > 30)) o += `<g transform="translate(${(x1 + x2) / 2 - 11} ${yy + 1})">${icon}</g>`;
    }
    return o;
  };
  const moonR = riseSet(a, S.sel.lat, S.sel.lon, 'moon'), sunR = riseSet(a, S.sel.lat, S.sel.lon, 'sun');
  g += `<defs><linearGradient id="gm" x1="0" x2="1"><stop offset="0" stop-color="#2b8fb0"/><stop offset=".5" stop-color="#5fc3d8"/><stop offset="1" stop-color="#2b8fb0"/></linearGradient>` +
    `<linearGradient id="gs" x1="0" x2="1"><stop offset="0" stop-color="#e8701d"/><stop offset=".5" stop-color="#f6a640"/><stop offset="1" stop-color="#e8701d"/></linearGradient></defs>`;
  g += bar(10, moonR, 'gm', '', '<path d="M13 2a10 10 0 1 0 9 14A10 10 0 0 1 13 2z" fill="#fff6c4" transform="scale(.95)"/>');
  g += bar(40, sunR, 'gs', '', '<g transform="translate(-2 -1) scale(.9)"><circle cx="13" cy="13" r="5.5" fill="#fff"/><g stroke="#fff" stroke-width="2" stroke-linecap="round"><path d="M13 2.5v3M13 20.5v3M2.5 13h3M20.5 13h3M5.6 5.6l2 2M18.4 18.4l2 2M5.6 20.4l2-2M18.4 7.6l2-2"/></g></g>');
  // 潮位カーブ
  const line = pts.map((p, i) => (i ? 'L' : 'M') + x(p.t).toFixed(1) + ' ' + y(lv(p.v)).toFixed(1)).join('');
  g += `<path d="${line}" fill="none" stroke="#f4e04d" stroke-width="3.5" stroke-linejoin="round" stroke-linecap="round"/>`;
  // 満潮・干潮の吹き出し
  const bw = 68, bh = 46;
  for (const e of extremes(wide).filter(e => e.t >= a && e.t < b)) {
    const ex = x(e.t), ey = y(lv(e.v)), bx = Math.max(L + 1, Math.min(W - R - bw - 1, ex - bw / 2));
    let up = e.hi, by = up ? ey - 12 - bh : ey + 12;
    if (up && by < top - 8) { up = false; by = ey + 12; }
    if (!up && by + bh > H - 2) { up = true; by = ey - 12 - bh; }
    const tx = Math.max(bx + 8, Math.min(bx + bw - 8, ex));
    g += `<path d="${up ? `M${tx - 7} ${by + bh}L${tx} ${by + bh + 9}L${tx + 7} ${by + bh}` : `M${tx - 7} ${by}L${tx} ${by - 9}L${tx + 7} ${by}`}" fill="#f4e04d"/>` +
      `<rect x="${bx}" y="${by}" width="${bw}" height="${bh}" rx="2" fill="#fff" stroke="#f4e04d" stroke-width="3"/>` +
      `<text x="${bx + bw / 2}" y="${by + 20}" text-anchor="middle" font-size="17" font-weight="800" fill="#000">${hm(e.t)}</text>` +
      `<text x="${bx + bw / 2}" y="${by + 39}" text-anchor="middle" font-size="16" font-weight="800" fill="#000">${Math.round(lv(e.v))}cm</text>`;
  }
  // 現在位置
  const now = Date.now();
  if (now >= a && now < b) {
    const p = pts.reduce((q, c) => Math.abs(c.t - now) < Math.abs(q.t - now) ? c : q);
    g += `<circle cx="${x(now)}" cy="${y(lv(p.v))}" r="9" fill="#ef4b3f" stroke="#fff" stroke-width="3"/>`;
  }
  g += `<g id="cx" visibility="hidden"><line y1="${top}" y2="${H}" stroke="#fff" stroke-width="1.5"/><circle r="6" fill="#f4e04d" stroke="#000" stroke-width="1.5"/></g>`;
  g += `<rect id="hit" x="${L}" y="0" width="${iw}" height="${H}" fill="transparent"/>`;
  s.innerHTML = g;
  const cx = s.querySelector('#cx'), hit = s.querySelector('#hit');
  const move = ev => {
    const r = s.getBoundingClientRect(), t = a + (ev.clientX - r.left - L) / iw * DAY;
    const p = pts.reduce((q, c) => Math.abs(c.t - t) < Math.abs(q.t - t) ? c : q);
    cx.setAttribute('visibility', 'visible');
    cx.firstChild.setAttribute('x1', x(p.t)); cx.firstChild.setAttribute('x2', x(p.t));
    cx.lastChild.setAttribute('cx', x(p.t)); cx.lastChild.setAttribute('cy', y(lv(p.v)));
    const w = S.wx.find(q => q.t === Math.floor((p.t - S.wx[0]?.t) / HOUR) * HOUR + S.wx[0]?.t);
    showTip(ev, `${hm(p.t)}　潮位 ${Math.round(lv(p.v))}cm${w && w.windSpeed != null ? `　${dirName(w.windDir)} ${f1(w.windSpeed)}m/s` : ''}`);
  };
  hit.addEventListener('pointermove', move); hit.addEventListener('pointerdown', move);
  hit.addEventListener('pointerleave', () => { cx.setAttribute('visibility', 'hidden'); hideTip(); });
}

function renderWxTable() {
  const a = S.day, cols = [0, 3, 6, 9, 12, 15, 18, 21].map(h => a + h * HOUR);
  const at = t => S.wx.find(w => w.t === t);
  const rows = cols.map(at), any = rows.some(w => w && (w.temp != null || w.windSpeed != null));
  const cell = (cls, html) => `<div class="${cls}">${html}</div>`;
  let h = cell('ax rh', '時刻') + [0, 3, 6, 9, 12, 15, 18, 21].map(v => cell('ax', v)).join('');
  if (!any) { $('wx-table').innerHTML = h + cell('rh', '天気') + cell('na', S.wx.length ? 'この日は予報期間外です（潮汐・月齢のみ表示）' : '天気予報を読み込み中…'); return; }
  const rain3 = t => { let s = 0, n = 0; for (let k = 0; k < 3; k++) { const w = at(t + k * HOUR); if (w?.precip != null) { s += w.precip; n++; } } return n ? s : null; };
  const R = [
    ['天気', w => wxIcon(w?.code, w && (J(w.t).getUTCHours() < 6 || J(w.t).getUTCHours() >= 18))],
    ['気温', w => w?.temp == null ? '—' : `<span class="tp">${Math.round(w.temp)}<small>℃</small></span>`],
    ['雨量', (w, i) => { const r = rain3(cols[i]); return r == null ? '—' : r === 0 ? '0' : f1(r); }],
    ['風向', w => w?.windDir == null ? '—' : arrow(w.windDir) + `<span>${dirName(w.windDir)}</span>`, 'dir'],
    ['風速', w => w?.windSpeed == null ? '—' : `<span class="${w.windSpeed >= STRONG ? 'w' : ''}">${f1(w.windSpeed)}</span>`],
    ['波高', w => w?.waveH == null ? '—' : f1(w.waveH) + 'm'],
    ['周期', w => w?.waveP == null ? '—' : `<span>${Math.round(w.waveP)}<small>秒</small></span>`],
  ];
  R.forEach(([name, fn, cls], ri) => {
    const odd = ri % 2 ? ' odd' : '';
    h += cell('rh' + odd, name) + rows.map((w, i) => cell((cls || '') + odd, fn(w, i))).join('');
  });
  $('wx-table').innerHTML = h;
}

function renderMoonPanel() {
  const a = S.day, noon = a + 12 * HOUR, age = moonAge(noon), ld = lunarDate(a);
  drawMoon(age);
  $('m-age').textContent = age.toFixed(1);
  $('m-kyu').textContent = `旧暦：${ld.leap ? '閏' : ''}${ld.month}月${ld.day}日`;
  if (S.sel) {
    const r = riseSet(a, S.sel.lat, S.sel.lon, 'moon');
    $('m-rise').textContent = '月出 ' + (r.rise ? hm(r.rise) : '--:--'); $('m-set').textContent = '月入 ' + (r.set ? hm(r.set) : '--:--');
  } else { $('m-rise').textContent = ''; $('m-set').textContent = ''; }
}
function drawMoon(age) {
  const e = age / SYN * 360, r = 46, rx = Math.abs(Math.cos(e * D2R)) * r;
  const d = e <= 180 ? `M50 4A${r} ${r} 0 0 1 50 96A${rx} ${r} 0 0 ${e > 90 ? 1 : 0} 50 4Z` : `M50 4A${r} ${r} 0 0 0 50 96A${rx} ${r} 0 0 ${e < 270 ? 0 : 1} 50 4Z`;
  $('moon').innerHTML = `<defs><radialGradient id="mg" cx=".45" cy=".4" r=".7"><stop offset="0" stop-color="#fff7d6"/><stop offset=".7" stop-color="#e8d9a0"/><stop offset="1" stop-color="#b8a66a"/></radialGradient></defs>` +
    `<circle cx="50" cy="50" r="${r}" fill="#26324a"/><path d="${d}" fill="url(#mg)"/>` +
    '<g fill="#000" opacity=".12"><circle cx="38" cy="34" r="8"/><circle cx="62" cy="58" r="11"/><circle cx="44" cy="68" r="5"/><circle cx="66" cy="30" r="5"/></g>';
}
function renderDays() {
  const today = jstMidnight(Date.now());
  $('days').innerHTML = [0, 1, 2, 3, 4, 5, 6].map(k => {
    const d = today + k * DAY, dt = J(d), ld = lunarDate(d), wd = dt.getUTCDay();
    const dy = S.daily.find(x => x.d === d);
    return `<button type="button" class="day" data-d="${d}" aria-current="${d === S.day}"><span class="s">${SIO[ld.day]}${k === 0 ? '<small>(今日)</small>' : ''}</span>` +
      `<span class="dt">${dt.getUTCDate()}日<i class="${wd === 0 ? 'sun' : wd === 6 ? 'sat' : ''}">(${WD[wd]})</i></span>` +
      `${dy ? wxIcon(dy.code, false) : '<svg viewBox="0 0 32 32"></svg>'}<span class="mx">${dy?.wmax != null ? `風 <b>${f1(dy.wmax)}</b>m` : '　'}</span></button>`;
  }).join('');
}
function renderHourly() {
  const a = S.day, rows = S.wx.filter(w => w.t >= a && w.t < a + DAY);
  $('hourly').innerHTML = '<thead><tr><th>時刻</th><th>天気</th><th>気温</th><th>雨量</th><th>風向</th><th>風速</th><th>突風</th><th>波高</th><th>周期</th><th>水温</th><th>潮位</th></tr></thead><tbody>' +
    (rows.length ? rows.map(w => `<tr><td>${hm(w.t)}</td><td>${wxName(w.code)}</td><td>${w.temp == null ? '—' : f1(w.temp)}</td><td>${f1(w.precip)}</td><td>${dirName(w.windDir)}</td>` +
      `<td>${f1(w.windSpeed)}</td><td>${f1(w.gust)}</td><td>${f1(w.waveH)}</td><td>${w.waveP == null ? '—' : Math.round(w.waveP)}</td><td>${f1(w.sst)}</td><td>${w.tide == null ? '—' : Math.round(lv(w.tide))}</td></tr>`).join('')
      : '<tr><td colspan="11">この日は予報期間外です</td></tr>') + '</tbody>';
}
const wxName = c => c == null ? '—' : c === 0 ? '快晴' : c <= 2 ? '晴れ' : c === 3 ? 'くもり' : c <= 48 ? '霧' : c <= 67 ? '雨' : c <= 77 ? '雪' : c <= 82 ? 'にわか雨' : c <= 86 ? 'にわか雪' : '雷雨';

// 現在潮位・上げ下げ・次の満潮干潮までのカウントダウン
function tick() {
  if (!S.sel || !S.tide.length) { $('now-box').hidden = true; $('countdown').textContent = ''; return; }
  const now = Date.now(), { pts } = tideFor(now - 14 * HOUR, now + 14 * HOUR);
  const ev = extremes(pts), prev = [...ev].reverse().find(e => e.t <= now), next = ev.find(e => e.t > now);
  const cur = pts.reduce((q, c) => Math.abs(c.t - now) < Math.abs(q.t - now) ? c : q, pts[0]);
  const showBox = S.day === jstMidnight(now) && cur;
  $('now-box').hidden = !showBox;
  if (cur) $('now-lv').textContent = Math.round(lv(cur.v)) + 'cm';
  if (prev && next) { $('now-dir').textContent = prev.hi ? '下げ' : '上げ'; $('now-bu').textContent = ((now - prev.t) / (next.t - prev.t) * 10).toFixed(1) + '分'; }
  else { $('now-dir').textContent = '—'; $('now-bu').textContent = '—'; }
  const w = S.wx.find(q => q.t === Math.floor((now - S.wx[0]?.t) / HOUR) * HOUR + S.wx[0]?.t);
  const sstNow = w?.sst ?? S.wx.find(q => q.sst != null)?.sst;
  $('sst-v').textContent = '水温 ' + (sstNow == null ? '—' : f1(sstNow) + '℃');
  if (next) {
    let r = Math.max(0, Math.floor((next.t - now) / 1000)); const hh = Math.floor(r / 3600), mm = Math.floor(r % 3600 / 60), ss = r % 60;
    $('countdown').textContent = `次の${next.hi ? '満潮' : '干潮'}まで、${hh ? hh + '時間' : ''}${mm}分${pad(ss)}秒`;
  } else $('countdown').textContent = '';
}
setInterval(() => { if (!$('v-home').hidden) tick(); }, 1000);

const tip = $('tip');
function showTip(ev, text) {
  tip.textContent = text; tip.hidden = false;
  const w = tip.offsetWidth; tip.style.left = Math.min(innerWidth - w - 8, Math.max(8, ev.clientX - w / 2)) + 'px'; tip.style.top = Math.max(8, ev.clientY - 56) + 'px';
}
function hideTip() { tip.hidden = true; }
addEventListener('scroll', hideTip, { passive: true });

/* ================= 地点の選択 ================= */
async function selectPoint(p, go = true) {
  S.sel = p; store.set('sel', p);
  S.wx = []; S.tide = []; S.daily = [];
  if (go) { S.day = jstMidnight(Date.now()); location.hash = 'home'; }
  renderHome(); if (MAP.map) focusMap(p, false);
  const seq = ++S.wxSeq, r = await loadWeather(p);
  if (seq !== S.wxSeq) return;
  Object.assign(S, { wx: r.wx, tide: r.tide, tideSrc: r.tideSrc, z0: r.z0, daily: r.daily });
  renderHome();
}
function updateFav() {
  const on = !!S.sel && S.favs.some(f => f.id === S.sel.id);
  $('fav').setAttribute('aria-pressed', String(on)); $('fav').setAttribute('aria-label', on ? 'マイポイントから外す' : 'マイポイントに登録');
}

/* ================= 海図（MapLayer） ================= */
/** @type {MapLayer[]} */
const LAYERS = [
  { id: 'depth',   name: '水深（色分け）', kind: 'terrain', type: 'dem', on: true },
  { id: 'contour', name: '等深線',         kind: 'contour', type: 'dem', on: true },
  { id: 'land',    name: '陸の等高線',     kind: 'contour', type: 'dem', on: true },
  { id: 'ccm',     name: '底質・海底地形（国土地理院）', kind: 'seabed', type: 'xyz', url: 'https://cyberjapandata.gsi.go.jp/xyz/ccm1/{z}/{x}/{y}.png', minZ: 14, maxZ: 16, on: true },
  { id: 'osmsea',  name: '暗岩・沈船・魚礁・底質（OSM）', kind: 'seabed', type: 'vector', on: true },
  { id: 'seamark', name: '航路標識', kind: 'chart', type: 'xyz', url: 'https://tiles.openseamap.org/seamark/{z}/{x}/{y}.png', minZ: 9, maxZ: 18, on: false },
  { id: 'gebco',   name: 'GEBCO 海底地形', kind: 'terrain', type: 'wms', on: false },
];
LAYERS.forEach(l => { l.on = store.get('layer:' + l.id, l.on); });
const LY = Object.fromEntries(LAYERS.map(l => [l.id, l]));
const MAP = { engine: '', map: null, markers: [], overlays: [], bed: [], opacity: +store.get('opacity', 0.75), base: store.get('base', 'photo'), popup: null };

// 水深の色（m）
const DEPTH_STOPS = [[0, [214, 243, 252]], [5, [178, 230, 248]], [10, [140, 212, 240]], [20, [98, 186, 228]], [50, [58, 150, 210]], [100, [34, 112, 186]], [200, [22, 82, 156]], [500, [14, 56, 122]], [1000, [9, 38, 92]], [3000, [5, 22, 62]]];
function depthColor(d) {
  for (let i = 1; i < DEPTH_STOPS.length; i++) {
    const [d1, c1] = DEPTH_STOPS[i]; if (d > d1) continue;
    const [d0, c0] = DEPTH_STOPS[i - 1], k = (d - d0) / (d1 - d0);
    return [0, 1, 2].map(j => Math.round(c0[j] + (c1[j] - c0[j]) * k));
  }
  return DEPTH_STOPS[DEPTH_STOPS.length - 1][1];
}
// 標高タイル（Terrarium 形式：標高 = R*256 + G + B/256 - 32768）
const DEM = new Map();
function loadDem(z, x, y) {
  const key = z + '/' + x + '/' + y; if (DEM.has(key)) return DEM.get(key);
  const p = new Promise(res => {
    const im = new Image(); im.crossOrigin = 'anonymous';
    im.onload = () => {
      try {
        const c = document.createElement('canvas'); c.width = c.height = 256;
        const g = c.getContext('2d', { willReadFrequently: true }); g.drawImage(im, 0, 0);
        const d = g.getImageData(0, 0, 256, 256).data, f = new Float32Array(65536);
        for (let i = 0; i < 65536; i++) f[i] = d[i * 4] * 256 + d[i * 4 + 1] + d[i * 4 + 2] / 256 - 32768;
        res(f);
      } catch { res(null); }
    };
    im.onerror = () => res(null);
    im.src = `https://s3.amazonaws.com/elevation-tiles-prod/terrarium/${z}/${x}/${y}.png`;
  });
  DEM.set(key, p); if (DEM.size > 400) DEM.delete(DEM.keys().next().value);
  return p;
}
async function demGrid(x, y, z) {
  if (z <= 15) return loadDem(z, x, y);
  const d = z - 15, n = 1 << d, sx = x >> d, sy = y >> d, f = await loadDem(15, sx, sy); if (!f) return null;
  const ox = (x - (sx << d)) * 256 / n, oy = (y - (sy << d)) * 256 / n, out = new Float32Array(65536);
  for (let j = 0; j < 256; j++) for (let i = 0; i < 256; i++) {
    const fx = Math.max(0, Math.min(254.999, ox + (i + 0.5) / n - 0.5)), fy = Math.max(0, Math.min(254.999, oy + (j + 0.5) / n - 0.5));
    const x0 = fx | 0, y0 = fy | 0, u = fx - x0, v = fy - y0, k = y0 * 256 + x0;
    out[j * 256 + i] = (f[k] * (1 - u) + f[k + 1] * u) * (1 - v) + (f[k + 256] * (1 - u) + f[k + 257] * u) * v;
  }
  return out;
}
const contourStep = z => z >= 17 ? 2 : z >= 16 ? 5 : z >= 15 ? 5 : z >= 13 ? 10 : z >= 12 ? 20 : z >= 10 ? 50 : z >= 9 ? 100 : 200;
async function renderDemTile(cv, x, y, z) {
  const e = await demGrid(x, y, z); if (!e) return;
  const g = cv.getContext('2d');
  if (LY.depth.on) {
    const img = g.createImageData(256, 256), px = img.data;
    for (let i = 0; i < 65536; i++) { const v = e[i]; if (v < 0) { const c = depthColor(-v); px[i * 4] = c[0]; px[i * 4 + 1] = c[1]; px[i * 4 + 2] = c[2]; px[i * 4 + 3] = 255; } }
    g.putImageData(img, 0, 0);
  }
  if (!LY.contour.on && !LY.land.on) return;
  // 2px 間隔の格子でマーチングスクエア
  const N = 128, s = new Float32Array(N * N);
  for (let j = 0; j < N; j++) for (let i = 0; i < N; i++) { const k = j * 2 * 256 + i * 2; s[j * N + i] = (e[k] + e[k + 1] + e[k + 256] + e[k + 257]) / 4; }
  let mn = Infinity, mx = -Infinity; for (const v of s) { if (v < mn) mn = v; if (v > mx) mx = v; }
  const iv = contourStep(z), labels = [];
  const levels = [];
  if (LY.contour.on) for (let d = iv; d <= -mn; d += iv) levels.push({ L: -d, sea: true, major: d % (iv * 5) === 0, txt: d + 'm' });
  if (LY.land.on) for (let h = iv * 2; h <= mx; h += iv * 2) levels.push({ L: h, sea: false, major: h % (iv * 10) === 0, txt: h + 'm' });
  const few = levels.filter(l => l.sea).length <= 3;
  for (const lvl of levels) {
    const L = lvl.L, segs = [];
    for (let j = 0; j < N - 1; j++) for (let i = 0; i < N - 1; i++) {
      const a = s[j * N + i], b = s[j * N + i + 1], c = s[(j + 1) * N + i + 1], d = s[(j + 1) * N + i];
      const idx = (a > L ? 8 : 0) | (b > L ? 4 : 0) | (c > L ? 2 : 0) | (d > L ? 1 : 0);
      if (idx === 0 || idx === 15) continue;
      const X = i * 2 + 1, Y = j * 2 + 1, t = (p, q) => (L - p) / (q - p) * 2;
      const T = [X + t(a, b), Y], Rr = [X + 2, Y + t(b, c)], B = [X + t(d, c), Y + 2], Lf = [X, Y + t(a, d)];
      const P = { 1: [[Lf, B]], 2: [[B, Rr]], 3: [[Lf, Rr]], 4: [[T, Rr]], 5: [[Lf, T], [B, Rr]], 6: [[T, B]], 7: [[Lf, T]], 8: [[Lf, T]], 9: [[T, B]], 10: [[T, Rr], [Lf, B]], 11: [[T, Rr]], 12: [[Lf, Rr]], 13: [[B, Rr]], 14: [[Lf, B]] }[idx];
      for (const sg of P) segs.push(sg);
    }
    if (!segs.length) continue;
    g.beginPath(); for (const [p, q] of segs) { g.moveTo(p[0], p[1]); g.lineTo(q[0], q[1]); }
    g.strokeStyle = lvl.sea ? (lvl.major ? 'rgba(6,40,100,.95)' : 'rgba(10,60,130,.6)') : (lvl.major ? 'rgba(120,70,20,.9)' : 'rgba(140,90,40,.55)');
    g.lineWidth = lvl.major ? 1.6 : 0.9; g.stroke();
    if (lvl.major || (lvl.sea && few)) {
      const m = segs.find((sg, k) => k >= segs.length >> 1 && sg[0][0] > 18 && sg[0][0] < 238 && sg[0][1] > 12 && sg[0][1] < 244);
      if (m && !labels.some(q => Math.hypot(q[0] - m[0][0], q[1] - m[0][1]) < 40)) labels.push([m[0][0], m[0][1], lvl]);
    }
  }
  g.font = '700 11px -apple-system,sans-serif'; g.textAlign = 'center'; g.textBaseline = 'middle'; g.lineJoin = 'round';
  for (const [lx, ly, lvl] of labels) {
    g.lineWidth = 3; g.strokeStyle = 'rgba(255,255,255,.9)'; g.strokeText(lvl.txt, lx, ly);
    g.fillStyle = lvl.sea ? '#062864' : '#6a3c10'; g.fillText(lvl.txt, lx, ly);
  }
}
function tileUrl(l, x, y, z) {
  if (l.type === 'wms') {
    const R = 20037508.342789244, s = 2 * R / 2 ** z, b = [-R + x * s, R - (y + 1) * s, -R + (x + 1) * s, R - y * s].map(v => v.toFixed(2));
    return `https://wms.gebco.net/mapserv?SERVICE=WMS&VERSION=1.1.1&REQUEST=GetMap&LAYERS=GEBCO_LATEST&STYLES=&SRS=EPSG:3857&BBOX=${b.join(',')}&WIDTH=256&HEIGHT=256&FORMAT=image/png&TRANSPARENT=TRUE`;
  }
  if ((l.minZ && z < l.minZ) || (l.maxZ && z > l.maxZ)) return null;
  return l.url.replace('{z}', z).replace('{x}', x).replace('{y}', y);
}

function loadScript(src) { return new Promise((res, rej) => { const s = document.createElement('script'); s.src = src; s.async = true; s.onload = res; s.onerror = () => rej(new Error('load')); document.head.appendChild(s); }); }
async function ensureMap() {
  if (MAP.map || MAP.loading) return MAP.loading;
  MAP.loading = (async () => {
    const key = store.get('gkey', '');
    if (key) { try { await loadGoogle(key); initGoogle(); return; } catch { $('map-note').textContent = 'Google マップを読み込めなかったため、別の地図で表示しています（API キーを確認してください）。'; } }
    try {
      const l = document.createElement('link'); l.rel = 'stylesheet'; l.href = 'https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css'; document.head.appendChild(l);
      if (!window.L) await loadScript('https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js');
      initLeaflet();
    } catch { $('map').innerHTML = '<div class="msg">地図を読み込めませんでした。通信状況を確認してください。</div>'; }
  })();
  await MAP.loading; MAP.loading = null;
}
function loadGoogle(key) {
  if (window.google?.maps?.Map) return Promise.resolve();
  return new Promise((res, rej) => {
    const tm = setTimeout(() => rej(new Error('timeout')), 15000);
    window.__gmReady = () => { clearTimeout(tm); res(); };
    window.gm_authFailure = () => { $('map-note').textContent = 'Google Maps API キーが使えませんでした。設定でキーを確認するか、空欄にして保存してください。'; };
    loadScript(`https://maps.googleapis.com/maps/api/js?key=${encodeURIComponent(key)}&v=weekly&language=ja&region=JP&callback=__gmReady`).catch(e => { clearTimeout(tm); rej(e); });
  });
}
function initGoogle() {
  const g = google.maps; MAP.engine = 'google';
  MAP.map = new g.Map($('map'), { center: { lat: 35, lng: 137 }, zoom: 13, mapTypeId: MAP.base === 'photo' ? 'hybrid' : 'roadmap', gestureHandling: 'greedy',
    streetViewControl: false, fullscreenControl: false, mapTypeControl: true, mapTypeControlOptions: { mapTypeIds: ['hybrid', 'roadmap', 'terrain'] } });
  MAP.map.addListener('click', ev => showDepthPopup(ev.latLng.lat(), ev.latLng.lng()));
  MAP.map.addListener('idle', () => drawUdLabels());
  applyLayers(); drawUserData();
}
function initLeaflet() {
  const L = window.L; MAP.engine = 'leaflet';
  MAP.map = L.map($('map'), { zoomControl: true }).setView([35, 137], 13);
  MAP.bases = {
    '航空写真': L.tileLayer('https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}', { maxZoom: 19, maxNativeZoom: 18, attribution: 'Esri, Maxar' }),
    '地図': L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', { maxZoom: 19, attribution: '© OpenStreetMap contributors' }),
  };
  (MAP.base === 'photo' ? MAP.bases['航空写真'] : MAP.bases['地図']).addTo(MAP.map);
  L.control.layers(MAP.bases, null, { position: 'topright' }).addTo(MAP.map);
  MAP.map.on('baselayerchange', e => { MAP.base = e.name === '航空写真' ? 'photo' : 'map'; store.set('base', MAP.base); });
  MAP.map.on('click', e => showDepthPopup(e.latlng.lat, e.latlng.lng));
  MAP.map.attributionControl.addAttribution('水深: AWS Terrain Tiles / 底質: 国土地理院, OSM');
  MAP.map.on('moveend', () => drawUdLabels());
  applyLayers(); drawUserData();
}
function applyLayers() {
  if (!MAP.map) return;
  const op = MAP.opacity, dem = LY.depth.on || LY.contour.on || LY.land.on;
  if (MAP.engine === 'google') {
    const g = google.maps, ov = MAP.map.overlayMapTypes; ov.clear();
    if (dem) ov.push({ tileSize: new g.Size(256, 256), maxZoom: 21,
      getTile(c, z, doc) { const cv = doc.createElement('canvas'); cv.width = cv.height = 256; cv.style.cssText = `width:256px;height:256px;opacity:${op}`; const n = 2 ** z; if (c.y >= 0 && c.y < n) renderDemTile(cv, ((c.x % n) + n) % n, c.y, z); return cv; },
      releaseTile() {} });
    for (const l of LAYERS) if (l.on && (l.type === 'xyz' || l.type === 'wms'))
      ov.push(new g.ImageMapType({ tileSize: new g.Size(256, 256), opacity: l.kind === 'chart' ? 1 : op, maxZoom: 21,
        getTileUrl: (c, z) => { const n = 2 ** z; return c.y < 0 || c.y >= n ? null : tileUrl(l, ((c.x % n) + n) % n, c.y, z); } }));
  } else {
    const L = window.L;
    MAP.overlays.forEach(o => MAP.map.removeLayer(o)); MAP.overlays = [];
    if (dem) {
      const Dem = L.GridLayer.extend({ createTile(c, done) { const cv = document.createElement('canvas'); cv.width = cv.height = 256; renderDemTile(cv, c.x, c.y, c.z).then(() => done(null, cv), () => done(null, cv)); return cv; } });
      MAP.overlays.push(new Dem({ opacity: op, maxZoom: 20, zIndex: 2 }));
    }
    for (const l of LAYERS) {
      if (!l.on) continue;
      if (l.type === 'wms') MAP.overlays.push(L.tileLayer.wms('https://wms.gebco.net/mapserv', { layers: 'GEBCO_LATEST', format: 'image/png', transparent: true, version: '1.1.1', opacity: op, zIndex: 1, attribution: 'GEBCO' }));
      if (l.type === 'xyz') MAP.overlays.push(L.tileLayer(l.url, { minZoom: l.minZ - (l.id === 'ccm' ? 1 : 0), minNativeZoom: l.minZ, maxNativeZoom: l.maxZ, maxZoom: 20, opacity: l.kind === 'chart' ? 1 : op, zIndex: l.kind === 'chart' ? 5 : 3,
        attribution: l.id === 'ccm' ? '国土地理院 沿岸海域土地条件図' : 'OpenSeaMap' }));
    }
    MAP.overlays.forEach(o => o.addTo(MAP.map));
  }
  drawSeabed();
}
function renderLayerCtl() {
  $('symleg').innerHTML = ['rock', 'awash', 'wreck', 'reef', 'obst'].map(k => `<span>${SYM[k].svg}${SYM[k].label}</span>`).join('') + '<span><b class="snd" style="background:#dfe9f5;padding:3px 4px;border-radius:4px">12</b>水深点・等深線の数字（m）</span>';
  $('layer-ctl').innerHTML = LAYERS.map(l => `<button type="button" class="chip" data-layer="${l.id}" aria-pressed="${l.on}">${esc(l.name)}</button>`).join('');
  const st = [0, 5, 10, 20, 50, 100, 200, 500, 1000];
  $('legend-depth').innerHTML = `<span>水深</span><span style="flex:1;display:grid;gap:2px;min-width:200px"><span class="bar">${st.map(d => `<span style="background:rgb(${depthColor(d + 0.1).join(',')})"></span>`).join('')}</span>` +
    `<span class="lab">${st.map(d => `<span>${d}</span>`).join('')}</span></span><span>m</span>`;
}

// ---------- 海図記号 ----------
const SVGNS = 'xmlns="http://www.w3.org/2000/svg"';
const HALO = (d, w = 2) => `<path d="${d}" fill="none" stroke="#fff" stroke-width="${w + 2.5}" stroke-linecap="round"/><path d="${d}" fill="none" stroke="#0a2a5a" stroke-width="${w}" stroke-linecap="round"/>`;
const SYM = {
  rock:  { label: '暗岩', svg: `<svg ${SVGNS} viewBox="0 0 24 24">${HALO('M12 4v16M4 12h16')}<g fill="#0a2a5a" stroke="#fff" stroke-width="1"><circle cx="6.5" cy="6.5" r="2"/><circle cx="17.5" cy="6.5" r="2"/><circle cx="6.5" cy="17.5" r="2"/><circle cx="17.5" cy="17.5" r="2"/></g></svg>` },
  awash: { label: '洗岩・干出岩', svg: `<svg ${SVGNS} viewBox="0 0 24 24">${HALO('M12 4v16M4 12h16M6.5 6.5l11 11M17.5 6.5l-11 11')}</svg>` },
  wreck: { label: '沈船', svg: `<svg ${SVGNS} viewBox="0 0 24 24">${HALO('M2.5 12h19M8 7v10M12 5.5v13M16 7v10')}</svg>` },
  reef:  { label: '魚礁', svg: `<svg ${SVGNS} viewBox="0 0 24 24"><circle cx="12" cy="12" r="10" fill="rgba(255,255,255,.75)" stroke="#a0208c" stroke-width="2" stroke-dasharray="3 2"/><path d="M6 12c3-4 8-4 10 0-2 4-7 4-10 0zM16 12l3-3v6z" fill="#a0208c"/></svg>` },
  obst:  { label: '障害物', svg: `<svg ${SVGNS} viewBox="0 0 24 24"><circle cx="12" cy="12" r="9.5" fill="rgba(255,255,255,.7)" stroke="#0a2a5a" stroke-width="2" stroke-dasharray="1.5 2.5" stroke-linecap="round"/><text x="12" y="15.5" font-size="8" font-family="sans-serif" font-weight="700" text-anchor="middle" fill="#0a2a5a">Obstn</text></svg>` },
  mark:  { label: '地点', svg: `<svg ${SVGNS} viewBox="0 0 24 24"><circle cx="12" cy="12" r="6" fill="#ffd43b" stroke="#0a2a5a" stroke-width="2"/></svg>` },
};
function addMark(list, lat, lon, kind, text, pop) {
  const sym = SYM[kind];
  if (MAP.engine === 'google') {
    const g = google.maps, icon = sym ? { url: 'data:image/svg+xml;charset=UTF-8,' + encodeURIComponent(sym.svg), scaledSize: new g.Size(24, 24), anchor: new g.Point(12, 12), labelOrigin: new g.Point(12, 31) }
      : { path: g.SymbolPath.CIRCLE, scale: 0, labelOrigin: new g.Point(0, 0) };
    const m = new g.Marker({ map: MAP.map, position: { lat, lng: lon }, icon, zIndex: 5, clickable: !!pop,
      label: text ? { text: String(text), color: sym ? '#0a2a5a' : '#06245a', fontSize: sym ? '11px' : '12px', fontWeight: '700' } : null });
    if (pop) m.addListener('click', () => openPopup(lat, lon, pop));
    list.push(m);
  } else {
    const L = window.L;
    const html = sym ? `${sym.svg}${text ? `<span>${esc(text)}</span>` : ''}` : `<b class="snd">${esc(text)}</b>`;
    const m = L.marker([lat, lon], { interactive: !!pop, keyboard: false, icon: L.divIcon({ className: sym ? 'sym' : 'sym t', html, iconSize: sym ? [24, 24] : [30, 14], iconAnchor: sym ? [12, 12] : [15, 7] }) });
    if (pop) m.on('click', e => { L.DomEvent.stopPropagation(e); openPopup(lat, lon, pop); });
    m.addTo(MAP.map); list.push(m);
  }
}
function clearList(list) { if (MAP.map) list.forEach(o => MAP.engine === 'google' ? o.setMap(null) : MAP.map.removeLayer(o)); list.length = 0; }
const popHTML = (title, rows) => `<div class="pop"><b style="font-size:16px">${esc(title)}</b>${rows.filter(Boolean).map(r => `<br>${esc(r)}`).join('')}</div>`;

// ---------- OpenStreetMap の暗岩・沈船・魚礁・障害物・底質 ----------
const BED = { sand: '砂', mud: '泥', clay: '粘土', silt: 'シルト', stone: '石', gravel: '礫', pebbles: '小石', cobbles: '玉石', rock: '岩', boulder: '巨礫', lava: '溶岩', coral: 'サンゴ', shells: '貝殻', weed: '海藻', sandwaves: '砂紋', ground: '地盤' };
const ROCK_WL = { submerged: ['rock', '暗岩'], awash: ['awash', '洗岩'], covers: ['awash', '干出岩'], dry: ['rock', '岩'], always_dry: ['rock', '岩'] };
const seaCache = new Map();
async function loadSeaFeatures(p) {
  const k = p.lat.toFixed(1) + ',' + p.lon.toFixed(1); if (seaCache.has(k)) return seaCache.get(k);
  const bb = [p.lat - 0.15, p.lon - 0.2, p.lat + 0.15, p.lon + 0.2].map(v => v.toFixed(4)).join(',');
  const q = `[out:json][timeout:25];(nwr["seamark:type"="seabed_area"](${bb});nwr["seamark:type"~"^(rock|wreck|obstruction)$"](${bb}););out geom tags;`;
  const pr = (async () => {
    for (const ep of OVERPASS) { try { return (await fetchJSON(ep, { method: 'POST', body: 'data=' + encodeURIComponent(q), headers: { 'Content-Type': 'application/x-www-form-urlencoded' } }, 30000)).elements || []; } catch { /* 次へ */ } }
    seaCache.delete(k); return [];
  })();
  seaCache.set(k, pr); return pr;
}
function osmDepth(t) { for (const [k, v] of Object.entries(t)) if (/(^|:)(depth|valsou)$/i.test(k)) { const n = parseFloat(v); if (!isNaN(n)) return Math.abs(n); } return null; }
async function drawSeabed() {
  if (!MAP.map) return;
  clearList(MAP.bed);
  if (!LY.osmsea.on || !S.sel) return;
  const els = await loadSeaFeatures(S.sel); if (!LY.osmsea.on) return;
  clearList(MAP.bed);
  for (const el of els) {
    const t = el.tags || {}, type = t['seamark:type'];
    const geom = el.geometry?.map(g => [g.lat, g.lon]) || (el.lat != null ? [[el.lat, el.lon]] : el.center ? [[el.center.lat, el.center.lon]] : null);
    if (!geom?.length) continue;
    const c = geom.reduce((s, g) => [s[0] + g[0] / geom.length, s[1] + g[1] / geom.length], [0, 0]);
    if (type === 'seabed_area') {
      const surf = (t['seamark:seabed_area:surface'] || '').split(';').map(v => BED[v.trim()] || v.trim()).filter(Boolean).join('・');
      if (!surf) continue;
      if (MAP.engine === 'google') {
        if (geom.length > 2) MAP.bed.push(new google.maps.Polygon({ map: MAP.map, paths: geom.map(q => ({ lat: q[0], lng: q[1] })), strokeColor: '#b07a3a', strokeWeight: 1, fillColor: '#e0b070', fillOpacity: .18, clickable: false }));
        MAP.bed.push(new google.maps.Marker({ map: MAP.map, position: { lat: c[0], lng: c[1] }, icon: { path: google.maps.SymbolPath.CIRCLE, scale: 0 }, label: { text: surf, color: '#6a3c10', fontSize: '12px', fontWeight: '700' }, clickable: false }));
      } else {
        const L = window.L;
        if (geom.length > 2) MAP.bed.push(L.polygon(geom, { color: '#b07a3a', weight: 1, fillColor: '#e0b070', fillOpacity: .18, interactive: false }).addTo(MAP.map));
        MAP.bed.push(L.marker(c, { interactive: false, icon: L.divIcon({ className: '', html: `<span class="bed-lab">${esc(surf)}</span>`, iconSize: null }) }).addTo(MAP.map));
      }
      continue;
    }
    let kind = 'obst', label = '障害物';
    if (type === 'rock') [kind, label] = ROCK_WL[t['seamark:rock:water_level']] || ['rock', '岩'];
    else if (type === 'wreck') { kind = 'wreck'; label = t['seamark:wreck:category'] === 'dangerous' ? '沈船（危険）' : '沈船'; }
    else if (t['seamark:obstruction:category'] === 'fish_haven') { kind = 'reef'; label = '魚礁'; }
    const d = osmDepth(t);
    addMark(MAP.bed, c[0], c[1], kind, d != null ? f1(d).replace(/\.0$/, '') : '',
      popHTML(t.name || label, [t.name ? label : '', d != null ? `水深 ${f1(d)} m` : '', '出典：OpenStreetMap（OpenSeaMap）']));
  }
}

// ---------- 手持ちの海図データ（端末内だけに保存） ----------
const UD = { sets: [], drawn: [], labels: [], snd: [], clab: [], iv: +store.get('ud-iv', 0) };
const idb = (() => {
  let dbp = null;
  const open = () => dbp || (dbp = new Promise((res, rej) => {
    if (!window.indexedDB) return rej(new Error('IndexedDB なし'));
    const r = indexedDB.open('fishing-charts', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('sets', { keyPath: 'id' });
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
  }));
  const tx = async (mode, fn) => { const db = await open(); return new Promise((res, rej) => { const t = db.transaction('sets', mode), st = t.objectStore('sets'), r = fn(st); t.oncomplete = () => res(r?.result); t.onerror = () => rej(t.error); }); };
  return { all: () => tx('readonly', st => st.getAll()), put: v => tx('readwrite', st => st.put(v)), del: id => tx('readwrite', st => st.delete(id)) };
})();
const DEPTH_KEYS = ['depth', 'DEPTH', 'Depth', 'VALDCO', 'VALSOU', 'DRVAL1', '水深', '深さ', '深度', 'z', 'Z', 'ele', 'elevation', 'ELEV', 'contour', 'CONTOUR', 'level', 'LEVEL', 'value'];
function depthOf(p, alt) {
  for (const k of DEPTH_KEYS) if (p[k] != null && p[k] !== '') { const n = parseFloat(String(p[k]).replace(/[^\d.\-]/g, '')); if (!isNaN(n)) return Math.abs(n); }
  const m = String(p.name ?? p.Name ?? '').match(/^\s*-?(\d+(?:\.\d+)?)\s*(m|ｍ|メートル)?\s*$/); if (m) return +m[1];
  return alt != null && alt < 0 ? -alt : null;
}
function kindOf(p, gt, d) {
  const txt = ['name', 'Name', 'description', 'desc', 'type', 'category', 'kind', 'class', 'OBJL', '種別', '区分', '名称'].map(k => p[k] ?? '').join(' ');
  if (/魚礁|漁礁|人工礁|fish.?haven|artificial.?reef|reef/i.test(txt)) return 'reef';
  if (/洗岩|干出岩|awash/i.test(txt)) return 'awash';
  if (/暗岩|岩礁|根|rock|UWTROC/i.test(txt)) return 'rock';
  if (/沈船|wreck/i.test(txt)) return 'wreck';
  if (/障害|obstruct|OBSTRN/i.test(txt)) return 'obst';
  if (/Point/.test(gt)) return d != null ? 'sounding' : 'mark';
  if (/Line/.test(gt)) return d != null ? 'contour' : 'line';
  return 'area';
}
const numsXY = s => s.trim().split(/\s+/).map(c => c.split(',').map(Number));
function parseKML(text) {
  const doc = new DOMParser().parseFromString(text, 'text/xml'), feats = [];
  const tagText = (el, n) => el.getElementsByTagName(n)[0]?.textContent?.trim() ?? '';
  for (const pm of doc.getElementsByTagName('Placemark')) {
    const props = { name: tagText(pm, 'name'), description: tagText(pm, 'description') };
    for (const d of pm.getElementsByTagName('Data')) props[d.getAttribute('name')] = tagText(d, 'value');
    for (const d of pm.getElementsByTagName('SimpleData')) props[d.getAttribute('name')] = d.textContent.trim();
    for (const pt of pm.getElementsByTagName('Point')) { const c = numsXY(tagText(pt, 'coordinates'))[0]; feats.push({ type: 'Feature', properties: { ...props, _alt: c[2] }, geometry: { type: 'Point', coordinates: c.slice(0, 2) } }); }
    for (const ls of pm.getElementsByTagName('LineString')) { const c = numsXY(tagText(ls, 'coordinates')); feats.push({ type: 'Feature', properties: { ...props, _alt: c[0]?.[2] }, geometry: { type: 'LineString', coordinates: c.map(q => q.slice(0, 2)) } }); }
    for (const pg of pm.getElementsByTagName('Polygon')) { const c = numsXY(tagText(pg.getElementsByTagName('outerBoundaryIs')[0] || pg, 'coordinates')); feats.push({ type: 'Feature', properties: props, geometry: { type: 'Polygon', coordinates: [c.map(q => q.slice(0, 2))] } }); }
  }
  return { type: 'FeatureCollection', features: feats };
}
function parseGPX(text) {
  const doc = new DOMParser().parseFromString(text, 'text/xml'), feats = [];
  const tt = (el, n) => el.getElementsByTagName(n)[0]?.textContent?.trim();
  for (const w of doc.getElementsByTagName('wpt')) feats.push({ type: 'Feature', properties: { name: tt(w, 'name') || '', description: tt(w, 'desc') || '', type: tt(w, 'type') || '', _alt: tt(w, 'ele') != null ? +tt(w, 'ele') : null }, geometry: { type: 'Point', coordinates: [+w.getAttribute('lon'), +w.getAttribute('lat')] } });
  for (const tag of ['trkseg', 'rte']) for (const seg of doc.getElementsByTagName(tag)) {
    const pts = [...seg.getElementsByTagName(tag === 'rte' ? 'rtept' : 'trkpt')].map(q => [+q.getAttribute('lon'), +q.getAttribute('lat')]);
    if (pts.length > 1) feats.push({ type: 'Feature', properties: { name: tt(seg.parentNode, 'name') || '' }, geometry: { type: 'LineString', coordinates: pts } });
  }
  return { type: 'FeatureCollection', features: feats };
}
function parseCSV(text) {
  const lines = text.replace(/^﻿/, '').split(/\r?\n/).filter(l => l.trim() && !/^\s*#/.test(l));
  const sep = lines[0].includes('\t') ? '\t' : lines[0].includes(',') ? ',' : /\s+/;
  const rows = lines.map(l => l.split(sep).map(c => c.trim().replace(/^"|"$/g, '')));
  const head = rows[0].some(c => c && isNaN(+c)) ? rows.shift().map(h => h.toLowerCase()) : null;
  const find = re => head ? head.findIndex(h => re.test(h)) : -1;
  let la = find(/^(lat|latitude|緯度|y)$/), lo = find(/^(lon|lng|long|longitude|経度|x)$/), de = find(/(depth|水深|深|^z$|valsou|ele)/), nm = find(/(name|名称|種別|kind|type|区分)/);
  if (la < 0 || lo < 0) { const r = rows.find(r => r.length >= 2 && !isNaN(+r[0]) && !isNaN(+r[1])); if (!r) throw new Error('緯度・経度の列が見つかりません'); if (Math.abs(+r[0]) <= 90 && Math.abs(+r[1]) > 90) { la = 0; lo = 1; } else { lo = 0; la = 1; } if (de < 0 && r.length >= 3 && !isNaN(+r[2])) de = 2; }
  const feats = [];
  for (const r of rows) {
    const lat = +r[la], lon = +r[lo]; if (isNaN(lat) || isNaN(lon)) continue;
    const props = { name: nm >= 0 ? r[nm] : '' }; if (de >= 0 && r[de] !== '' && !isNaN(+r[de])) props.depth = Math.abs(+r[de]);
    if (head) head.forEach((h, i) => { if (![la, lo, de, nm].includes(i) && h) props[h] = r[i]; });
    feats.push({ type: 'Feature', properties: props, geometry: { type: 'Point', coordinates: [lon, lat] } });
  }
  return { type: 'FeatureCollection', features: feats };
}
// 水深点から等深線を作る（逆距離加重で格子化 → マーチングスクエア、1m 刻み）
function contoursFromSoundings(pts) {
  let w = Infinity, e = -Infinity, s = Infinity, n = -Infinity;
  for (const p of pts) { w = Math.min(w, p[0]); e = Math.max(e, p[0]); s = Math.min(s, p[1]); n = Math.max(n, p[1]); }
  const kx = Math.cos((s + n) / 2 * D2R), spanX = (e - w) * kx, spanY = n - s; if (!(spanX > 0 && spanY > 0)) return [];
  const cell = Math.max(spanX, spanY) / 220, NX = Math.max(2, Math.ceil(spanX / cell) + 1), NY = Math.max(2, Math.ceil(spanY / cell) + 1);
  const bucket = new Map(), bk = (i, j) => i + ',' + j;
  for (const p of pts) { const i = Math.floor((p[0] - w) * kx / cell / 4), j = Math.floor((p[1] - s) / cell / 4); const key = bk(i, j); (bucket.get(key) || bucket.set(key, []).get(key)).push(p); }
  const grid = new Float32Array(NX * NY), R = cell * 6;
  for (let j = 0; j < NY; j++) for (let i = 0; i < NX; i++) {
    const x = i * cell, y = j * cell, bi = Math.floor(x / cell / 4), bj = Math.floor(y / cell / 4); let sw = 0, sv = 0, hit = false;
    for (let dj = -2; dj <= 2 && !hit; dj++) for (let di = -2; di <= 2; di++) for (const p of bucket.get(bk(bi + di, bj + dj)) || []) {
      const dx = (p[0] - w) * kx - x, dy = (p[1] - s) - y, d2 = dx * dx + dy * dy; if (d2 > R * R) continue;
      if (d2 < 1e-14) { sv = p[2]; sw = 1; hit = true; break; } const q = 1 / d2; sw += q; sv += q * p[2];
    }
    grid[j * NX + i] = sw ? sv / sw : NaN;
  }
  let mn = Infinity, mx = -Infinity; for (const v of grid) if (!isNaN(v)) { mn = Math.min(mn, v); mx = Math.max(mx, v); }
  const toLL = (gx, gy) => [w + gx * cell / kx, s + gy * cell], feats = [];
  for (let L = Math.ceil(mn); L <= mx; L++) {
    const segs = [];
    for (let j = 0; j < NY - 1; j++) for (let i = 0; i < NX - 1; i++) {
      const a = grid[j * NX + i], b = grid[j * NX + i + 1], c = grid[(j + 1) * NX + i + 1], d = grid[(j + 1) * NX + i];
      if (isNaN(a) || isNaN(b) || isNaN(c) || isNaN(d)) continue;
      const idx = (a > L ? 8 : 0) | (b > L ? 4 : 0) | (c > L ? 2 : 0) | (d > L ? 1 : 0); if (idx === 0 || idx === 15) continue;
      const t = (p, q) => (L - p) / (q - p);
      const T = toLL(i + t(a, b), j), Rr = toLL(i + 1, j + t(b, c)), B = toLL(i + t(d, c), j + 1), Lf = toLL(i, j + t(a, d));
      const P = { 1: [[Lf, B]], 2: [[B, Rr]], 3: [[Lf, Rr]], 4: [[T, Rr]], 5: [[Lf, T], [B, Rr]], 6: [[T, B]], 7: [[Lf, T]], 8: [[Lf, T]], 9: [[T, B]], 10: [[T, Rr], [Lf, B]], 11: [[T, Rr]], 12: [[Lf, Rr]], 13: [[B, Rr]], 14: [[Lf, B]] }[idx];
      segs.push(...P);
    }
    if (segs.length) feats.push({ type: 'Feature', properties: { _d: L, _k: 'contour', _gen: 1 }, geometry: { type: 'MultiLineString', coordinates: joinSegs(segs) } });
  }
  return feats;
}
function joinSegs(segs) { // 線分をつないで折れ線にする
  const key = p => p[0].toFixed(7) + ',' + p[1].toFixed(7), ends = new Map(), used = new Uint8Array(segs.length), out = [];
  segs.forEach((sg, i) => { for (const p of sg) { const k = key(p); (ends.get(k) || ends.set(k, []).get(k)).push(i); } });
  for (let i = 0; i < segs.length; i++) {
    if (used[i]) continue; used[i] = 1; const line = [segs[i][0], segs[i][1]];
    for (const dir of [1, 0]) for (;;) {
      const tip = dir ? line[line.length - 1] : line[0], nx = (ends.get(key(tip)) || []).find(k => !used[k]); if (nx == null) break;
      used[nx] = 1; const [p, q] = segs[nx], other = key(p) === key(tip) ? q : p; dir ? line.push(other) : line.unshift(other);
    }
    out.push(line);
  }
  return out;
}
function normalizeFC(fc) {
  if (fc.type === 'Feature') fc = { type: 'FeatureCollection', features: [fc] };
  if (!Array.isArray(fc.features)) throw new Error('対応していない形式です');
  const out = [];
  const explode = f => { const g = f.geometry; if (!g) return; if (g.type === 'GeometryCollection') g.geometries.forEach(gg => explode({ ...f, geometry: gg })); else if (g.type === 'MultiPoint') g.coordinates.forEach(c => out.push({ ...f, geometry: { type: 'Point', coordinates: c } })); else out.push(f); };
  fc.features.forEach(explode);
  let bad = 0;
  for (const f of out) {
    const p = f.properties = f.properties || {}, first = JSON.stringify(f.geometry.coordinates).match(/-?\d+(\.\d+)?/g)?.slice(0, 2).map(Number);
    if (!first || Math.abs(first[0]) > 180 || Math.abs(first[1]) > 90) bad++;
    if (p._d == null) p._d = depthOf(p, p._alt ?? (f.geometry.type === 'Point' ? f.geometry.coordinates[2] : null));
    if (!p._k) p._k = kindOf(p, f.geometry.type, p._d);
  }
  if (bad > out.length / 2) throw new Error('座標が緯度経度（度）ではありません。平面直角座標などは、緯度経度（WGS84／JGD2011）に変換してから読み込んでください');
  return { type: 'FeatureCollection', features: out };
}
async function importFiles(files) {
  const msg = $('ud-msg');
  for (const file of files) {
    msg.textContent = `${file.name} を読み込んでいます…`;
    try {
      const ext = file.name.split('.').pop().toLowerCase(); let fc;
      if (ext === 'zip') {
        if (!window.shp) await loadScript('https://cdn.jsdelivr.net/npm/shpjs@4.0.4/dist/shp.min.js');
        const r = await window.shp(await file.arrayBuffer()); fc = Array.isArray(r) ? { type: 'FeatureCollection', features: r.flatMap(x => x.features) } : r;
      } else {
        const text = await file.text();
        fc = ext === 'kml' ? parseKML(text) : ext === 'gpx' ? parseGPX(text) : /^(csv|txt|xyz|tsv)$/.test(ext) ? parseCSV(text) : JSON.parse(text);
      }
      fc = normalizeFC(fc);
      const snd = fc.features.filter(f => f.properties._k === 'sounding').map(f => [...f.geometry.coordinates.slice(0, 2), f.properties._d]);
      const hasLines = fc.features.some(f => f.properties._k === 'contour');
      let gen = 0;
      if (snd.length >= 20 && !hasLines) { const cs = contoursFromSoundings(snd); gen = cs.length; fc.features.push(...cs); }
      const set = { id: 'u' + Date.now() + Math.random().toString(36).slice(2, 6), name: file.name, added: Date.now(), on: true, fc };
      await idb.put(set); UD.sets.push(set);
      msg.textContent = `${file.name}：${fc.features.length - gen}件を読み込みました${gen ? `（水深点から等深線を ${gen} 本作成）` : ''}。`;
      renderUdList(); await ensureMap(); drawUserData(); fitSet(set);
    } catch (e) { msg.textContent = `${file.name} を読み込めませんでした：${e.message}`; }
  }
}
function setBounds(set) {
  let w = 180, e = -180, s = 90, n = -90;
  const walk = c => { if (typeof c[0] === 'number') { w = Math.min(w, c[0]); e = Math.max(e, c[0]); s = Math.min(s, c[1]); n = Math.max(n, c[1]); } else c.forEach(walk); };
  set.fc.features.forEach(f => walk(f.geometry.coordinates)); return [[s, w], [n, e]];
}
function fitSet(set) {
  if (!MAP.map) return; const b = setBounds(set);
  if (MAP.engine === 'google') MAP.map.fitBounds(new google.maps.LatLngBounds({ lat: b[0][0], lng: b[0][1] }, { lat: b[1][0], lng: b[1][1] }));
  else MAP.map.fitBounds(b, { maxZoom: 16 });
}
const ivOK = d => !UD.iv || Math.abs(d / UD.iv - Math.round(d / UD.iv)) < 1e-6;
const isMajor = d => Math.abs(d / 5 - Math.round(d / 5)) < 1e-6;
function lineStyle(p) {
  if (p._k === 'contour') { const sh = p._d <= 5; return { color: sh ? '#0a6fc2' : '#0a2a5a', weight: isMajor(p._d) ? 2 : 1, opacity: .95 }; }
  if (p._k === 'area') return { color: '#7a3db8', weight: 1.5, fillColor: '#b98be0', fillOpacity: .12 };
  if (p._k === 'reef') return { color: '#a0208c', weight: 2, dashArray: '5 4', fillColor: '#a0208c', fillOpacity: .1 };
  if (p._k === 'rock' || p._k === 'awash') return { color: '#0a2a5a', weight: 2, dashArray: '2 4', fillColor: '#0a2a5a', fillOpacity: .08 };
  return { color: '#6a3c10', weight: 1.5 };
}
function featurePop(p) {
  const kind = SYM[p._k]?.label || (p._k === 'contour' ? '等深線' : p._k === 'sounding' ? '水深点' : '');
  const extra = Object.entries(p).filter(([k, v]) => !k.startsWith('_') && v !== '' && v != null && typeof v !== 'object' && !/^(name|description)$/i.test(k)).slice(0, 6).map(([k, v]) => `${k}: ${v}`);
  return popHTML(p.name || p.Name || kind || '読み込んだデータ', [p.name ? kind : '', p._d != null ? `水深 ${f1(p._d)} m` : '', p.description ? String(p.description).replace(/<[^>]*>/g, ' ').slice(0, 200) : '', ...extra]);
}
function drawUserData() {
  if (!MAP.map) return;
  UD.drawn.forEach(o => { if (MAP.engine === 'google') o.setMap(null); else MAP.map.removeLayer(o); }); UD.drawn = [];
  const marks = []; UD.snd = []; UD.clab = [];
  for (const set of UD.sets.filter(x => x.on)) {
    const shapes = set.fc.features.filter(f => !/Point/.test(f.geometry.type) && (f.properties._k !== 'contour' || ivOK(f.properties._d)));
    const points = set.fc.features.filter(f => /Point/.test(f.geometry.type));
    const snd = points.filter(f => f.properties._k === 'sounding'), sym = points.filter(f => f.properties._k !== 'sounding');
    if (MAP.engine === 'google') {
      const data = new google.maps.Data({ map: MAP.map }); data.addGeoJson({ type: 'FeatureCollection', features: shapes });
      data.setStyle(f => { const p = {}; f.forEachProperty((v, k) => { p[k] = v; }); const st = lineStyle(p); return { strokeColor: st.color, strokeWeight: st.weight, strokeOpacity: st.opacity ?? 1, fillColor: st.fillColor, fillOpacity: st.fillOpacity ?? 0, zIndex: 4 }; });
      data.addListener('click', ev => { const p = {}; ev.feature.forEachProperty((v, k) => { p[k] = v; }); openPopup(ev.latLng.lat(), ev.latLng.lng(), featurePop(p)); });
      UD.drawn.push(data);
    } else {
      const L = window.L, rend = MAP.canvas || (MAP.canvas = L.canvas({ padding: 0.3 }));
      const gl = L.geoJSON({ type: 'FeatureCollection', features: shapes }, { renderer: rend, style: f => lineStyle(f.properties),
        onEachFeature: (f, l) => { if (f.properties._d != null) l.bindTooltip(`水深 ${f1(f.properties._d)} m`, { sticky: true }); l.on('click', ev => { L.DomEvent.stopPropagation(ev); openPopup(ev.latlng.lat, ev.latlng.lng, featurePop(f.properties)); }); } });
      gl.addTo(MAP.map); UD.drawn.push(gl);
    }
    // 等深線の数字の候補（各線の 1/4・3/4 の位置）と水深点は、縮尺に合わせて間引いて描く
    for (const f of shapes) {
      const p = f.properties; if (p._k !== 'contour') continue;
      const lines = f.geometry.type === 'MultiLineString' ? f.geometry.coordinates : [f.geometry.coordinates];
      for (const ln of lines) if (ln.length >= 4) for (const k of [ln.length >> 2, (ln.length * 3) >> 2]) UD.clab.push([ln[k][1], ln[k][0], p._d]);
    }
    for (const f of snd) { const c = f.geometry.coordinates; UD.snd.push([c[1], c[0], f.properties._d]); }
    for (const f of sym) { const c = f.geometry.coordinates; addMark(marks, c[1], c[0], SYM[f.properties._k] ? f.properties._k : 'mark', f.properties._d != null ? f1(f.properties._d).replace(/\.0$/, '') : '', featurePop(f.properties)); }
  }
  UD.drawn.push(...marks);
  drawUdLabels();
}
// 画面上で重ならないよう、格子ごとに1つだけ数字を出す（水深点は浅い方を優先＝海図の慣例）
function drawUdLabels() {
  if (!MAP.map) return;
  clearList(UD.labels);
  const z = MAP.map.getZoom(), sc = 256 * 2 ** z, b = MAP.map.getBounds();
  const inView = MAP.engine === 'google' ? (la, lo) => b.contains({ lat: la, lng: lo }) : (la, lo) => b.contains([la, lo]);
  const px = (la, lo) => [(lo + 180) / 360 * sc, (1 - Math.log(Math.tan(la * D2R) + 1 / Math.cos(la * D2R)) / Math.PI) / 2 * sc];
  const pick = (list, cell, better, max) => {
    const g = new Map();
    for (const it of list) { if (!inView(it[0], it[1])) continue; const [x, y] = px(it[0], it[1]), k = Math.floor(x / cell) + ',' + Math.floor(y / cell), cur = g.get(k); if (!cur || better(it, cur)) g.set(k, it); }
    return [...g.values()].slice(0, max);
  };
  const lab = d => f1(d).replace(/\.0$/, '');
  for (const it of pick(UD.clab.filter(c => isMajor(c[2]) || UD.iv >= 5 || z >= 17), 110, (a, c) => isMajor(a[2]) && !isMajor(c[2]), 300)) addMark(UD.labels, it[0], it[1], null, lab(it[2]), null);
  if (z >= 13) for (const it of pick(UD.snd, 34, (a, c) => a[2] < c[2], 600)) addMark(UD.labels, it[0], it[1], null, lab(it[2]), null);
}
function renderUdList() {
  $('ud-list').innerHTML = UD.sets.length ? UD.sets.map(s => {
    const c = {}; s.fc.features.forEach(f => { c[f.properties._k] = (c[f.properties._k] || 0) + 1; });
    const sum = [['contour', '等深線'], ['sounding', '水深点'], ['reef', '魚礁'], ['rock', '暗岩・根'], ['awash', '洗岩'], ['wreck', '沈船'], ['obst', '障害物'], ['area', '区域'], ['line', '線'], ['mark', '地点']].filter(([k]) => c[k]).map(([k, n]) => `${n}${c[k]}`).join('・');
    return `<li><label><input type="checkbox" data-ud-on="${s.id}" ${s.on ? 'checked' : ''}> <b>${esc(s.name)}</b></label><span>${esc(sum)}</span>` +
      `<span class="ud-btns"><button type="button" class="ghost" data-ud-fit="${s.id}">表示</button><button type="button" class="ghost" data-ud-del="${s.id}">削除</button></span></li>`;
  }).join('') : '<li class="none">まだ読み込んだデータはありません。</li>';
}
async function loadUserSets() { try { UD.sets = (await idb.all()) || []; } catch { UD.sets = []; } renderUdList(); if (MAP.map) drawUserData(); }

function refreshMarkers() {
  if (!MAP.map) return;
  MAP.markers.forEach(m => MAP.engine === 'google' ? m.setMap(null) : MAP.map.removeLayer(m)); MAP.markers = [];
  const list = [...S.points]; if (S.sel && !list.some(p => p.id === S.sel.id)) list.push(S.sel);
  for (const p of list) {
    const sel = p.id === S.sel?.id, color = (TYPE[p.type] || TYPE.other).color;
    if (MAP.engine === 'google') {
      const g = google.maps, m = new g.Marker({ position: { lat: p.lat, lng: p.lon }, map: MAP.map, title: p.name, zIndex: sel ? 999 : 1,
        icon: { path: g.SymbolPath.CIRCLE, scale: sel ? 10 : 6, fillColor: sel ? '#ef4b3f' : color, fillOpacity: 1, strokeColor: '#fff', strokeWeight: 2 } });
      m.addListener('click', () => pointPopup(p)); MAP.markers.push(m);
    } else {
      const m = window.L.circleMarker([p.lat, p.lon], { radius: sel ? 10 : 6, color: '#fff', weight: 2, fillColor: sel ? '#ef4b3f' : color, fillOpacity: 1 })
        .on('click', ev => { window.L.DomEvent.stopPropagation(ev); pointPopup(p); }).addTo(MAP.map);
      MAP.markers.push(m);
    }
  }
}
async function focusMap(p, zoom = true) {
  await ensureMap(); if (!MAP.map) return;
  if (MAP.engine === 'google') { MAP.map.setCenter({ lat: p.lat, lng: p.lon }); if (zoom) MAP.map.setZoom(14); }
  else { MAP.map.invalidateSize(); MAP.map.setView([p.lat, p.lon], zoom ? 14 : MAP.map.getZoom()); }
  refreshMarkers(); drawSeabed();
}
async function depthAt(lat, lon) {
  const z = 15, n = 2 ** z, xf = (lon + 180) / 360 * n, yf = (1 - Math.log(Math.tan(lat * D2R) + 1 / Math.cos(lat * D2R)) / Math.PI) / 2 * n;
  const x = Math.floor(xf), y = Math.floor(yf), f = await loadDem(z, x, y); if (!f) return null;
  return f[Math.min(255, Math.floor((yf - y) * 256)) * 256 + Math.min(255, Math.floor((xf - x) * 256))];
}
function openPopup(lat, lon, html) {
  if (MAP.engine === 'google') { MAP.popup?.close(); MAP.popup = new google.maps.InfoWindow({ content: html, position: { lat, lng: lon } }); MAP.popup.open({ map: MAP.map }); }
  else MAP.popup = window.L.popup().setLatLng([lat, lon]).setContent(html).openOn(MAP.map);
}
async function showDepthPopup(lat, lon) {
  openPopup(lat, lon, '<div class="pop">水深を調べています…</div>');
  const v = await depthAt(lat, lon);
  const txt = v == null ? '水深データを取得できませんでした' : v < 0 ? `水深 約 <b>${Math.round(-v)}</b> m` : `陸地（標高 約 ${Math.round(v)} m）`;
  openPopup(lat, lon, `<div class="pop">${txt}<br><small>北緯 ${lat.toFixed(4)}° 東経 ${lon.toFixed(4)}°</small>` +
    `<button type="button" class="use-here" data-lat="${lat.toFixed(5)}" data-lon="${lon.toFixed(5)}">この場所の潮汐・天気を見る</button></div>`);
}
async function pointPopup(p) {
  const v = await depthAt(p.lat, p.lon);
  openPopup(p.lat, p.lon, `<div class="pop"><b style="font-size:16px">${esc(p.name)}</b><br>${esc(p.kind)}${v != null && v < 0 ? `・水深 約 ${Math.round(-v)} m` : ''}` +
    `<button type="button" class="use-pt" data-id="${esc(p.id)}">この地点の潮汐・天気を見る</button></div>`);
}

/* ================= 画面切り替え ================= */
function route() {
  const tab = (location.hash || '').slice(1) || (S.sel ? 'home' : 'points');
  const v = ['home', 'points', 'map'].includes(tab) ? tab : 'home';
  for (const id of ['home', 'points', 'map']) $('v-' + id).hidden = id !== v;
  document.querySelectorAll('.tabs [data-tab]').forEach(a => a.setAttribute('aria-current', a.dataset.tab === v ? 'page' : 'false'));
  hideTip();
  if (v === 'home') renderHome();
  if (v === 'points') renderList();
  if (v === 'map') { ensureMap().then(() => { if (MAP.engine === 'leaflet') MAP.map.invalidateSize(); if (S.sel && !MAP.focused) { MAP.focused = true; focusMap(S.sel); } else refreshMarkers(); }); }
  scrollTo(0, 0);
}

/* ================= イベント ================= */
$('pref').innerHTML = '<option value="">選んでください</option>' + PREFS.map(p => `<option${p === S.pref ? ' selected' : ''}>${p}</option>`).join('');
$('pref').addEventListener('change', e => { S.pref = e.target.value; store.set('pref', S.pref); loadPoints(S.pref); });
$('q').addEventListener('input', e => { S.q = e.target.value; renderList(); });
$('chips').addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b) return;
  if (b.id === 'sort') {
    if (S.sort === 'near') { S.sort = 'name'; renderChips(); renderList(); return; }
    if (!navigator.geolocation) return setStatus('この端末では現在地を使えません。', true);
    setStatus('現在地を確認しています…');
    navigator.geolocation.getCurrentPosition(pos => { S.here = [pos.coords.latitude, pos.coords.longitude]; S.sort = 'near'; renderChips(); renderList(); },
      () => setStatus('現在地を取得できませんでした。iPhone の「設定 → プライバシーとセキュリティ → 位置情報サービス」で Safari を許可してください。', true),
      { timeout: 10000, maximumAge: 600000 });
    return;
  }
  const t = b.dataset.type; if (S.filter.has(t)) S.filter.delete(t); else S.filter.add(t); if (!S.filter.size) S.filter.add(t);
  renderChips(); renderList();
});
$('list').addEventListener('click', e => {
  const b = e.target.closest('button[data-id]'); if (!b) return;
  const p = (b.dataset.fav === '1' ? S.favs : S.points).find(x => x.id === b.dataset.id); if (p) selectPoint(p);
});
$('fav').addEventListener('click', () => {
  if (!S.sel) return; const i = S.favs.findIndex(f => f.id === S.sel.id);
  if (i >= 0) S.favs.splice(i, 1); else S.favs.unshift(S.sel); store.set('favs', S.favs); updateFav();
});
const setDay = d => { S.day = d; hideTip(); renderHome(); };
$('d-prev').addEventListener('click', () => setDay(S.day - DAY));
$('d-next').addEventListener('click', () => setDay(S.day + DAY));
$('d-pick').addEventListener('change', e => { if (e.target.value) setDay(parseLocal(e.target.value)); });
$('days').addEventListener('click', e => { const b = e.target.closest('[data-d]'); if (b) setDay(+b.dataset.d); });
$('layer-ctl').addEventListener('click', e => {
  const b = e.target.closest('[data-layer]'); if (!b) return;
  const l = LY[b.dataset.layer]; l.on = !l.on; store.set('layer:' + l.id, l.on); renderLayerCtl(); applyLayers();
});
$('opacity').value = MAP.opacity;
$('opacity').addEventListener('change', e => { MAP.opacity = +e.target.value; store.set('opacity', MAP.opacity); applyLayers(); });
document.addEventListener('click', e => {
  const h = e.target.closest('.use-here');
  if (h) { const lat = +h.dataset.lat, lon = +h.dataset.lon; selectPoint({ id: `x${lat},${lon}`, pref: '', name: `地図で選んだ地点`, lat, lon, type: 'other', kind: '地図で選んだ地点' }); return; }
  const u = e.target.closest('.use-pt');
  if (u) { const p = [...S.points, ...S.favs, S.sel].find(x => x && x.id === u.dataset.id); if (p) selectPoint(p); }
});
addEventListener('hashchange', route);
$('ud-file').addEventListener('change', e => { const f = [...e.target.files]; e.target.value = ''; if (f.length) importFiles(f); });
$('ud-iv').value = String(UD.iv);
$('ud-iv').addEventListener('change', e => { UD.iv = +e.target.value; store.set('ud-iv', UD.iv); drawUserData(); });
$('ud-list').addEventListener('click', async e => {
  const t = e.target, on = t.dataset.udOn, fit = t.dataset.udFit, del = t.dataset.udDel;
  if (on) { const s = UD.sets.find(x => x.id === on); s.on = t.checked; idb.put(s).catch(() => {}); drawUserData(); }
  if (fit) { const s = UD.sets.find(x => x.id === fit); await ensureMap(); fitSet(s); }
  if (del) { const s = UD.sets.find(x => x.id === del); if (t.dataset.sure !== '1') { t.dataset.sure = '1'; t.textContent = 'もう一度押すと削除'; return; }
    await idb.del(del).catch(() => {}); UD.sets = UD.sets.filter(x => x !== s); renderUdList(); drawUserData(); }
});

const dlg = $('settings');
$('open-settings').addEventListener('click', () => { $('gkey').value = store.get('gkey', ''); $('datum').value = S.datum; dlg.showModal ? dlg.showModal() : dlg.setAttribute('open', ''); });
$('settings-form').addEventListener('submit', e => {
  e.preventDefault();
  const v = $('gkey').value.trim(), old = store.get('gkey', '');
  if (v) store.set('gkey', v); else store.del('gkey');
  S.datum = $('datum').value; store.set('datum', S.datum);
  dlg.close ? dlg.close() : dlg.removeAttribute('open');
  if (v !== old) location.reload(); else renderHome();
});
$('clear-cache').addEventListener('click', () => {
  try { Object.keys(localStorage).filter(k => k.startsWith('pts:')).forEach(k => localStorage.removeItem(k)); } catch { /* noop */ }
  $('clear-cache').textContent = '消しました'; if (S.pref) loadPoints(S.pref);
});

/* ================= 起動 ================= */
renderChips(); renderLayerCtl(); loadUserSets();
if (S.pref) loadPoints(S.pref);
route();
if (S.sel) selectPoint(S.sel, false);
})();
