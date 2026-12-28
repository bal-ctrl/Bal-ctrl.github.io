(() => {
'use strict';

/* ---------- utilitaires ---------- */
const $ = (s, r = document) => r.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const nf = d => new Intl.NumberFormat('fr-BE', {minimumFractionDigits: d, maximumFractionDigits: d});
const F0 = nf(0), F1 = nf(1), F2 = nf(2), F3 = nf(3);
const eur = v => F2.format(v) + '\u00a0€';
const MOIS = ['Janvier','Février','Mars','Avril','Mai','Juin','Juillet','Août','Septembre','Octobre','Novembre','Décembre'];
const MOIS3 = ['janv.','févr.','mars','avr.','mai','juin','juil.','août','sept.','oct.','nov.','déc.'];
const JOURS = ['Dim','Lun','Mar','Mer','Jeu','Ven','Sam'];
const dayNum = s => { const [y, m, d] = s.split('-').map(Number); return Date.UTC(y, m - 1, d) / 864e5; };
const wd = s => JOURS[new Date(dayNum(s) * 864e5).getUTCDay()];
const fdate = s => s.slice(8) + '/' + s.slice(5, 7);
const fdateL = s => wd(s) + ' ' + s.slice(8) + '/' + s.slice(5, 7) + '/' + s.slice(0, 4);
const monthLabel = k => MOIS[+k.slice(5) - 1] + ' ' + k.slice(0, 4);
const nowTime = () => { const d = new Date(); return String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0'); };
const okTime = t => /^([01]\d|2[0-3]):[0-5]\d$/.test(t || '');
const todayStr = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
const num = v => { if (v === '' || v == null) return NaN; return parseFloat(String(v).replace(/\s/g, '').replace(',', '.')); };
const raw = v => String(v).replace('.', ',');
const sum = a => a.reduce((x, y) => x + y, 0);
const clone = o => JSON.parse(JSON.stringify(o));
const nextMonth = k => { let y = +k.slice(0, 4), m = +k.slice(5); m++; if (m > 12) { m = 1; y++; } return y + '-' + String(m).padStart(2, '0'); };

const FIXE_E = ['Redevance fixe ENGIE', 'Activité de mesure SIBELGA', 'Puissance mise à disposition', 'Droit OSP Bruxelles'];
const FIXE_G = ['Redevance fixe ENGIE', 'Distribution SIBELGA', 'Activité de mesure SIBELGA', 'Droit OSP Bruxelles'];

/* ---------- état ---------- */
const state = {
  tab: 'accueil', month: null, draft: {date: todayStr(), hp: '', hc: '', gaz: '', note: ''},
  readings: [], tariffs: {}, params: {}, seed: null,
  meta: {rev: 0, exp: 0, expAt: 0}, statements: [], stmtDel: [], mode: 'loading',        // loading | db | memory
  synced: false, edit: null, delArmed: false, busy: '', pie: {s: 'all', f: 'all'}
};
const store = {db: null, uid: null, profileRef: null, readingsRef: null};

/* ---------- calculs (mêmes formules que le fichier Excel) ---------- */
function tariffFor(month, T) {
  const keys = Object.keys(T).sort();
  if (T[month]) return {t: T[month], exact: true, month};
  let pick = null;
  for (const k of keys) if (k <= month) pick = k;
  if (!pick) pick = keys[0];
  return {t: T[pick] || {hp: 0, hc: 0, gaz: 0}, exact: false, month: pick};
}
function deriveRaw(readings, T, P) {
  if (!P.fixeElec) return [];
  const sorted = [...readings].sort((a, b) => a.date.localeCompare(b.date) || (a.time || '').localeCompare(b.time || '') || a.hp - b.hp || a.hc - b.hc || a.gaz - b.gaz);
  const sup = {
    hp: (P.verte + P.distJour + P.transport + P.cotis + P.accise) / 100,
    hc: (P.verte + P.distNuit + P.transport + P.cotis + P.accise) / 100,
    gaz: (P.distGaz + P.transGaz + P.cotisGaz + P.acciseGaz) / 100
  };
  const fixE = sum(P.fixeElec), fixG = sum(P.fixeGaz);
  return sorted.map((r, i) => {
    const prev = sorted[i - 1];
    const o = {...r, month: r.date.slice(0, 7), first: !prev, days: 0, eJ: 0, eN: 0, m3: 0, gKwh: 0, cE: 0, cG: 0, tf: null};
    if (prev) {
      o.days = dayNum(r.date) - dayNum(prev.date);
      o.eJ = r.hp - prev.hp; o.eN = r.hc - prev.hc; o.m3 = r.gaz - prev.gaz; o.gKwh = o.m3 * P.coefGaz;
      o.tf = tariffFor(o.month, T);
      const t = o.tf.t;
      o.cE = o.eJ * (t.hp / 100 + sup.hp) + o.eN * (t.hc / 100 + sup.hc) + o.days / 365 * fixE;
      o.cG = o.gKwh * (t.gaz / 100 + sup.gaz) + o.days / 365 * fixG;
    }
    o.eKwh = o.eJ + o.eN; o.cT = o.cE + o.cG;
    o.eKwhJ = o.days > 0 ? o.eKwh / o.days : 0;
    o.gKwhJ = o.days > 0 ? o.gKwh / o.days : 0;
    o.prevDate = prev ? prev.date : null;
    return o;
  });
}
const median = a => { if (!a.length) return 0; const t = [...a].sort((x, y) => x - y), m = t.length >> 1; return t.length % 2 ? t[m] : (t[m - 1] + t[m]) / 2; };
function derive(readings, T, P) {
  const rows = deriveRaw(readings, T, P);
  const v = rows.filter(r => !r.first && r.days > 0);
  const mE = median(v.map(r => r.eKwhJ)), mG = median(v.map(r => r.gKwhJ));
  for (const r of rows) {
    r.flag = ''; r.medE = mE; r.medG = mG;
    if (r.first || r.days <= 0 || v.length < 5) continue;
    if (r.gKwhJ > 25 && r.gKwhJ > 3 * mG) r.flag = 'Pic gaz';
    else if (r.eKwhJ > 3 && r.eKwhJ > 3 * mE) r.flag = 'Pic élec.';
  }
  return rows;
}
function monthly(rows) {
  const M = {};
  for (const r of rows) {
    if (r.first) continue;
    const m = M[r.month] || (M[r.month] = {key: r.month, n: 0, days: 0, eJ: 0, eN: 0, eKwh: 0, m3: 0, gKwh: 0, cE: 0, cG: 0, cT: 0, approx: false});
    m.n++; m.days += r.days; m.eJ += r.eJ; m.eN += r.eN; m.eKwh += r.eKwh; m.m3 += r.m3; m.gKwh += r.gKwh;
    m.cE += r.cE; m.cG += r.cG; m.cT += r.cT;
    if (r.tf && (!r.tf.exact || /reconduit/i.test(r.tf.t.src || ''))) m.approx = true;
  }
  return M;
}
const sumKeyOfMonth = M => Object.keys(M).sort();

/* ---------- stockage ---------- */
let chain = Promise.resolve();
const queue = fn => { const p = chain.then(fn); chain = p.catch(() => {}); return p; };
const sleep = ms => new Promise(r => setTimeout(r, ms));
async function retry(fn) {
  try { return await fn(); }
  catch (e) {
    if (e && (e.code === 'unavailable' || e.code === 'resource_exhausted')) { await sleep(700 + Math.random() * 500); return fn(); }
    throw e;
  }
}
const makeId = r => ('r_' + r.date + '_' + r.hp + '_' + r.hc + '_' + r.gaz).replace(/[^A-Za-z0-9_.-]/g, '-');
const errMsg = () => 'Enregistrement impossible : le stockage du navigateur est plein ou bloqué.';

const KEY = 'suivie-conso-v1';
const HAS_CRYPTO = !!(window.crypto && window.crypto.subtle);
const ITER = 200000, TE = new TextEncoder(), TD = new TextDecoder();
let CK = null, CSALT = null, hiddenAt = 0;
const b64 = u => { let t = ''; for (let i = 0; i < u.length; i += 8192) t += String.fromCharCode.apply(null, u.subarray(i, i + 8192)); return btoa(t); };
const unb64 = x => Uint8Array.from(atob(x), c => c.charCodeAt(0));
async function deriveKey(pw, salt, it) {
  const km = await crypto.subtle.importKey('raw', TE.encode(pw), 'PBKDF2', false, ['deriveKey']);
  return crypto.subtle.deriveKey({name: 'PBKDF2', salt, iterations: it, hash: 'SHA-256'}, km, {name: 'AES-GCM', length: 256}, false, ['encrypt', 'decrypt']);
}
async function encStr(key, str) {
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const c = await crypto.subtle.encrypt({name: 'AES-GCM', iv}, key, TE.encode(str));
  return {i: b64(iv), c: b64(new Uint8Array(c))};
}
async function decStr(key, o) {
  return TD.decode(await crypto.subtle.decrypt({name: 'AES-GCM', iv: unb64(o.i)}, key, unb64(o.c)));
}
let wq = Promise.resolve();
function persist() {
  const snap = JSON.stringify({v: 1, readings: state.readings, tariffs: state.tariffs, params: state.params, statements: state.statements, stmtDel: state.stmtDel, meta: state.meta});
  const key = CK, salt = CSALT;
  wq = wq.then(async () => {
    try {
      if (key) { const e = await encStr(key, snap); localStorage.setItem(KEY, JSON.stringify({v: 1, enc: 1, s: b64(salt), it: ITER, i: e.i, c: e.c})); }
      else localStorage.setItem(KEY, snap);
    } catch (e) { toast(errMsg()); }
  });
  return wq;
}
async function writeReading(rec, id) {
  const body = {date: rec.date, time: rec.time || '', hp: rec.hp, hc: rec.hc, gaz: rec.gaz, note: rec.note || '', ts: Date.now()};
  const key = id || makeId(body);
  const i = state.readings.findIndex(r => r.id === key);
  if (i >= 0) state.readings[i] = {id: key, ...body}; else state.readings.push({id: key, ...body});
  touch();
}
async function removeReading(id) { state.readings = state.readings.filter(r => r.id !== id); touch(); }
async function writeProfile() { touch(); }
function touch() { state.meta.rev++; persist(); }
let stPersist = null, bnrOff = false;

function mergeSeedStmts() {
  if (!state.seed || !Array.isArray(state.seed.statements)) return;
  for (const s of state.seed.statements) if (!state.statements.some(x => x.id === s.id) && !state.stmtDel.includes(s.id)) state.statements.push(clone(s));
}
function loadFrom(saved) {
  if (!saved) { mergeSeedStmts(); return; }
  state.readings = saved.readings || [];
  state.statements = Array.isArray(saved.statements) ? saved.statements : [];
  state.stmtDel = Array.isArray(saved.stmtDel) ? saved.stmtDel : [];
  mergeSeedStmts();
  if (saved.meta) state.meta = {rev: saved.meta.rev || 0, exp: saved.meta.exp || 0, expAt: saved.meta.expAt || 0};
  if (saved.tariffs && Object.keys(saved.tariffs).length) state.tariffs = saved.tariffs;
  if (saved.params && saved.params.fixeElec) state.params = saved.params;
}
function showLock() { state.mode = 'locked'; $('#lock').hidden = false; $('#lockerr').textContent = ''; $('#lockpw').value = ''; render(); setTimeout(() => $('#lockpw').focus(), 60); }
async function unlock(pw) {
  const err = $('#lockerr'); err.textContent = 'Vérification…';
  try {
    const blob = JSON.parse(localStorage.getItem(KEY));
    const key = await deriveKey(pw, unb64(blob.s), blob.it || ITER);
    const plain = JSON.parse(await decStr(key, blob));
    loadFrom(plain); CK = key; CSALT = unb64(blob.s);
    state.mode = 'local'; $('#lock').hidden = true; err.textContent = ''; render();
  } catch (e) { err.textContent = 'Code incorrect.'; $('#lockpw').select(); }
}
async function lockNow() {
  if (!CK) return;
  await wq; closeSheet(); state.readings = []; CK = null; CSALT = null; showLock();
}
async function initStore() {
  let seed = null;
  try { seed = await (await fetch('seed.json')).json(); } catch (e) { seed = null; }
  state.seed = seed;
  state.tariffs = seed ? clone(seed.tariffs) : {};
  state.params = seed ? clone(seed.params) : {};
  let saved = null;
  try { saved = JSON.parse(localStorage.getItem(KEY) || 'null'); } catch (e) {}
  try { if (navigator.storage && navigator.storage.persist) navigator.storage.persist().then(g => { stPersist = !!g; paintInfo(); }); } catch (e) {}
  if (saved && saved.enc) { showLock(); return; }
  loadFrom(saved);
  state.mode = 'local'; state.synced = true;
  render();
}

/* ---------- messages ---------- */
function banner(msg, info) {
  const b = $('#banner');
  if (!msg) { b.hidden = true; return; }
  b.textContent = msg; b.className = 'banner' + (info ? ' info' : ''); b.hidden = false;
}
let toastT;
const REDUCED = () => matchMedia('(prefers-reduced-motion: reduce)').matches;
function buzz(p) { try { if (!REDUCED() && navigator.vibrate) navigator.vibrate(p || 25); } catch (e) { /* ignoré */ } }
function toast(msg, label, fn) {
  const t = $('#toast'); t.textContent = msg; t.hidden = false;
  if (label) {
    const b = document.createElement('button'); b.type = 'button'; b.className = 'toast-act'; b.textContent = label;
    b.addEventListener('click', () => { t.hidden = true; clearTimeout(toastT); fn(); });
    t.append(b);
  }
  clearTimeout(toastT); toastT = setTimeout(() => { t.hidden = true; }, label ? 7000 : 2600);
}

/* ---------- graphiques SVG ---------- */
function niceMax(v) {
  if (v <= 0) return 1;
  const p = Math.pow(10, Math.floor(Math.log10(v)));
  for (const m of [1, 2, 2.5, 5, 10]) if (v <= m * p) return m * p;
  return 10 * p;
}
function rtop(x, y, w, h, r) {
  r = Math.max(0, Math.min(r, h, w / 2));
  return `M${x} ${y + h}V${y + r}Q${x} ${y} ${x + r} ${y}H${x + w - r}Q${x + w} ${y} ${x + w} ${y + r}V${y + h}Z`;
}
function stackedBars(items, o = {}) {
  const W = 340, H = o.h || 180, L = 30, R = 6, T = 22, B = 24, iw = W - L - R, ih = H - T - B;
  const max = niceMax(Math.max(1e-9, ...items.map(i => i.a + i.b), o.ref ? o.ref.v * 1.15 : 0));
  const step = iw / items.length, bw = Math.min(o.slim ? 11 : 30, step * 0.6);
  const ax = v => (max >= 10 ? F0 : F1).format(v);
  const Y = v => T + ih - ih * v / max;
  let g = '';
  for (const f of [0, 0.5, 1]) {
    const y = Y(max * f);
    g += `<line class="grid${f === 0 ? ' base' : ''}" x1="${L}" x2="${W - R}" y1="${y}" y2="${y}"/><text class="ax" x="${L - 5}" y="${y + 3}" text-anchor="end">${ax(max * f)}</text>`;
  }
  items.forEach((it, i) => {
    const x = L + step * i + (step - bw) / 2, hb = ih * it.b / max, ha = ih * it.a / max, yb = T + ih - hb, ya = yb - ha;
    g += `<g class="bar${it.sel ? ' sel' : ''}"${it.key ? ` data-act="pick-month" data-month="${it.key}"` : ` data-act="tip" data-tip="${esc(it.label)} : ${F2.format(it.a + it.b)} €"`}><rect class="hit" x="${L + step * i}" y="${T - 12}" width="${step}" height="${ih + B + 12}"/>`
      + (it.b > 0 ? (it.a > 0 ? `<rect class="b-g" x="${x}" y="${yb}" width="${bw}" height="${Math.max(hb, 0)}"/>` : `<path class="b-g" d="${rtop(x, yb, bw, hb, 4)}"/>`) : '')
      + (it.a > 0 ? `<path class="b-e" d="${rtop(x, ya, bw, ha, 4)}"/>` : '')
      + (o.totals ? `<text class="tot" x="${x + bw / 2}" y="${ya - 5}" text-anchor="middle">${F0.format(it.a + it.b)}</text>` : '')
      + ((i % (o.every || 1)) === 0 ? `<text class="ax xl" x="${x + bw / 2}" y="${H - 7}" text-anchor="middle">${esc(it.label)}</text>` : '')
      + '</g>';
  });
  if (o.ref) { const y = Y(o.ref.v); g += `<line class="ref" x1="${L}" x2="${W - R}" y1="${y}" y2="${y}"/><text class="reft" x="${L + 3}" y="${y - 4}">${esc(o.ref.label)}</text>`; }
  return `<svg class="chart${items.some(i => i.sel) ? ' has-sel' : ''}" viewBox="0 0 ${W} ${H}" role="img" aria-label="${esc(o.label || '')}">${g}</svg>`;
}

/* ---------- vues ---------- */
const views = {};

function derived() {
  const rows = derive(state.readings, state.tariffs, state.params);
  return {rows, M: monthly(rows)};
}
function legendHTML() { return '<div class="legend"><span><i class="dot e"></i>Électricité</span><span><i class="dot g"></i>Gaz</span></div>'; }

const agoDays = n => n <= 0 ? 'aujourd\u2019hui' : n === 1 ? 'hier' : 'il y a ' + n + ' jours';
const cmpHTML = (a, b, name) => {
  if (!isFinite(a) || !isFinite(b) || b <= 0) return '';
  const p = (a - b) / b * 100;
  if (Math.abs(p) < 1) return `<div class="cmp">= stable vs ${name}</div>`;
  return `<div class="cmp ${p > 0 ? 'up' : 'down'}"><b>${p > 0 ? '▲' : '▼'} ${F0.format(Math.abs(p))} %</b> vs ${name}</div>`;
};

views.accueil = () => {
  const {rows, M} = derived();
  const keys = sumKeyOfMonth(M);
  const empty = !state.readings.length;
  let html = '', warns = '';
  if (state.mode === 'local' && empty) {
    html += `<section class="card welcome"><h2>Bienvenue</h2><p>Votre carnet est vide. Si vous avez une sauvegarde de l'ancienne version, restaurez-la dans Réglages. Sinon, commencez avec un premier relevé.</p><div class="btns"><a class="btn" href="#reglages">Restaurer une sauvegarde</a><a class="btn ghost" href="#releve">Saisir un premier relevé</a></div></section>`;
  }
  if (!keys.length) {
    if (!empty) html += '<section class="card"><h2>Un relevé de plus</h2><p class="hint" style="margin-top:6px">Un seul relevé enregistré : il sert de point de départ. Ajoutez le suivant pour voir consommation et coût.</p></section>';
    return backupBanner() + html;
  }
  const mk = (state.month && M[state.month]) ? state.month : keys[keys.length - 1];
  const m = M[mk], idx = keys.indexOf(mk);
  const last = rows[rows.length - 1];
  const sinceLast = Math.round(dayNum(todayStr()) - dayNum(last.date));
  const acompte = (state.params.acompteTrim || 0) / 3;
  const pct = acompte > 0 ? m.cT / acompte * 100 : 0;
  const share = m.cT > 0 ? m.cE / m.cT * 100 : 50;
  const monthRows = rows.filter(r => !r.first && r.month === mk);
  const L = monthRows.length ? monthRows[monthRows.length - 1].date : null;
  const [yy, mm] = mk.split('-').map(Number), dim = new Date(yy, mm, 0).getDate();
  const remaining = L ? dim - Number(L.slice(8)) : 0;
  const rate = m.days > 0 ? m.cT / m.days : 0;
  const proj = (mk === todayStr().slice(0, 7) && remaining > 0 && m.days > 0) ? m.cT + rate * remaining : null;
  const pm = idx > 0 ? M[keys[idx - 1]] : null, pname = pm ? MOIS[+keys[idx - 1].slice(5) - 1].toLowerCase() : '';
  const pd = (x, k) => x && x.days > 0 ? x[k] / x.days : NaN;
  const pabb = pm ? MOIS3[+keys[idx - 1].slice(5) - 1] : '';
  if (sinceLast >= 7) warns += `<div class="notice"><i class="aico">i</i><span><b>Pensez à relever vos compteurs.</b> Dernier relevé ${agoDays(sinceLast)}. <a href="#releve">Nouveau relevé</a></span></div>`;
  if (acompte > 0 && idx === keys.length - 1) {
    let al = null;
    if (pct >= 100) al = ['bad', `Acompte dépassé de ${eur(m.cT - acompte)}`, `Ce mois-ci : ${eur(m.cT)} pour un acompte de ${eur(acompte)}.`];
    else if (pct >= 80) al = ['warn', `${F0.format(pct)} % de l\u2019acompte déjà utilisé`, `Il reste ${eur(acompte - m.cT)} avant d\u2019atteindre ${eur(acompte)}.`];
    else if (proj && proj > acompte) al = ['warn', 'Dépassement probable en fin de mois', `Au rythme actuel : environ ${eur(proj)}, soit ${eur(proj - acompte)} de plus que l\u2019acompte.`];
    if (al) warns += `<div class="alert ${al[0]}" role="alert"><i class="aico">!</i><div><b>${esc(al[1])}</b><span class="num">${esc(al[2])}</span></div></div>`;
  }
  const stA = acompte > 0 ? `<div class="hs"><span class="k">Acompte mensuel</span><b class="num">${F0.format(pct)} %</b><div class="meter lv${pct > 100 ? 3 : pct >= 90 ? 2 : pct >= 70 ? 1 : 0}${pct > 100 ? ' over' : ''}"><i style="width:${Math.min(100, pct)}%"></i></div><span class="s num">${m.cT <= acompte ? 'reste ' + eur(acompte - m.cT) : 'dépassé de ' + eur(m.cT - acompte)} sur ${eur(acompte)}</span></div>` : '';
  const stB = proj ? `<div class="hs"><span class="k">Prévision fin de mois</span><b class="num">≈ ${eur(proj)}</b><span class="s num">${eur(rate)} par jour · ${remaining} j restant${remaining > 1 ? 's' : ''}</span></div>` : '';
  html += `<section class="card hero">
    <div class="month-nav">
      <button class="icon-btn" data-act="prev-month" aria-label="Mois précédent" ${idx <= 0 ? 'disabled' : ''}><svg viewBox="0 0 24 24"><path d="M15 5l-7 7 7 7"/></svg></button>
      <h2>${esc(monthLabel(mk))}</h2>
      <button class="icon-btn" data-act="next-month" aria-label="Mois suivant" ${idx >= keys.length - 1 ? 'disabled' : ''}><svg viewBox="0 0 24 24"><path d="M9 5l7 7-7 7"/></svg></button>
    </div>
    <div class="hero-eyebrow">Dépenses du mois, TTC</div>
    <div class="hero-total num" data-v="${m.cT}">${eur(m.cT)}</div>
    <div class="hero-sub">${m.n} relevé${m.n > 1 ? 's' : ''} · ${F0.format(m.days)} jour${m.days > 1 ? 's' : ''} couverts</div>
    <div class="splitbar" aria-hidden="true"><i class="e" style="width:${share}%"></i><i class="g" style="width:${100 - share}%"></i></div>
    <div class="legend num"><span><i class="dot e"></i>Élec. ${eur(m.cE)}</span><span><i class="dot g"></i>Gaz ${eur(m.cG)}</span></div>
    ${stA || stB ? `<div class="hero-stats${stA && stB ? ' two' : ''}">${stA}${stB}</div>` : ''}
  </section>`;
  html += backupBanner() + warns;
  if (m.approx) warns += `<div class="notice"><i class="aico">i</i><span>Le tarif de ${esc(MOIS[+mk.slice(5) - 1].toLowerCase())} est reconduit du dernier mois connu. <a href="#reglages">Mettre à jour les prix</a></span></div>`;
  html += `<div class="tiles">
    <div class="tile"><div class="k"><i class="dot e"></i>Électricité</div><div class="v num">${F1.format(m.eKwh)}<small>kWh</small></div><div class="s num">jour ${F1.format(m.eJ)} · nuit ${F1.format(m.eN)}</div>${cmpHTML(pd(m, 'eKwh'), pd(pm, 'eKwh'), pabb)}</div>
    <div class="tile"><div class="k"><i class="dot g"></i>Gaz</div><div class="v num">${F0.format(m.gKwh)}<small>kWh</small></div><div class="s num">${F2.format(m.m3)} m³</div>${cmpHTML(pd(m, 'gKwh'), pd(pm, 'gKwh'), pabb)}</div>
    <div class="tile"><div class="k">Coût par jour</div><div class="v num">${m.days > 0 ? eur(m.cT / m.days) : '–'}</div><div class="s num">${m.days > 0 ? 'élec. ' + eur(m.cE / m.days) + ' · gaz ' + eur(m.cG / m.days) : ''}</div>${cmpHTML(pd(m, 'cT'), pd(pm, 'cT'), pabb)}</div>
    <div class="tile"><div class="k">Dernier relevé</div><div class="v num">${esc(fdate(last.date))}</div><div class="s">${esc(wd(last.date))} · ${agoDays(sinceLast)}</div></div>
  </div>${pm ? '<p class="hint tnote">Les variations comparent la consommation par jour avec le mois précédent.</p>' : ''}`;
  const shown = keys.slice(-8).map(k => ({label: MOIS3[+k.slice(5) - 1], a: M[k].cE, b: M[k].cG, key: k, sel: k === mk}));
  html += `<section class="card"><div class="card-head"><h2>Coût par mois</h2>${legendHTML()}</div>${stackedBars(shown, {totals: true, ref: acompte > 0 ? {v: acompte, label: 'acompte ' + F0.format(acompte) + ' €'} : null, label: 'Coût mensuel en euros'})}<p class="hint" style="margin-top:6px">€ TTC. Touchez une barre pour changer de mois.</p></section>`;
  const per = rows.filter(r => !r.first && r.days > 0).slice(-14).map(r => ({label: fdate(r.date), a: r.cE / r.days, b: r.cG / r.days}));
  if (per.length) html += `<section class="card"><div class="card-head"><h2>Coût par jour</h2>${legendHTML()}</div>${stackedBars(per, {every: 2, h: 165, slim: false, label: 'Coût par jour en euros pour les derniers relevés'})}<p class="readout" id="rd">Touchez une barre pour voir son montant par jour.</p></section>`;
  return html;
};

const hh = r => r && r.time ? ' · ' + r.time : '';
const dbadge = date => `<span class="dd"><small>${esc(wd(date))}</small><b>${esc(date.slice(8))}</b></span>`;
const longDate = date => Number(date.slice(8)) + ' ' + MOIS[+date.slice(5, 7) - 1].toLowerCase();
function dayCard(d) {
  const it = d.items, r0 = it[0];
  if (it.length === 1 && r0.first) {
    return `<button class="day base" data-act="day" data-date="${esc(r0.date)}">${dbadge(r0.date)}<div class="dc"><div class="day-h"><span class="d">${esc(longDate(r0.date))}${esc(hh(r0))}</span><span class="tag">Point de départ</span></div><div class="day-s num"><span>jour ${F1.format(r0.hp)} · nuit ${F1.format(r0.hc)} · gaz ${F3.format(r0.gaz)} m³</span></div>${r0.note ? `<div class="n">${esc(r0.note)}</div>` : ''}</div></button>`;
  }
  const t = {cT: 0, cE: 0, cG: 0, eKwh: 0, m3: 0};
  for (const r of it) { t.cT += r.cT; t.cE += r.cE; t.cG += r.cG; t.eKwh += r.eKwh; t.m3 += r.m3; }
  const head = `<div class="day-h"><span class="d">${esc(longDate(d.date))}${d.items.length === 1 ? esc(hh(d.items[0])) : ''}</span><span class="c num">${eur(t.cT)}</span></div><div class="day-s num"><span>${F1.format(t.eKwh)} kWh · ${F2.format(t.m3)} m³</span><span class="split"><i class="dot e"></i>${eur(t.cE)}<i class="dot g"></i>${eur(t.cG)}</span></div>`;
  if (it.length === 1) {
    const r = it[0];
    return `<button class="day" data-act="day" data-date="${esc(d.date)}">${dbadge(d.date)}<div class="dc">${head}<div class="day-f num"><span>${r.days} j depuis le ${esc(fdate(r.prevDate))}</span>${r.flag ? `<span class="flag">${esc(r.flag)}</span>` : ''}</div>${r.note ? `<div class="n">${esc(r.note)}</div>` : ''}</div></button>`;
  }
  return `<button class="day multi" data-act="day" data-date="${esc(d.date)}">${dbadge(d.date)}<div class="dc">${head}<div class="day-sub">${it.map((r, i) => `<div class="dsub"><span>Relevé ${i + 1}${esc(hh(r))}${r.note ? ' · ' + esc(r.note) : ''}${r.flag ? ` <span class="flag">${esc(r.flag)}</span>` : ''}</span><span class="num">${r.first ? 'départ' : eur(r.cT)}</span></div>`).join('')}</div></div></button>`;
}
const dmy = d => d.slice(8, 10) + '/' + d.slice(5, 7) + '/' + d.slice(0, 4);
const stmTot = s => { const total = (s.elecTTC || 0) + (s.gasTTC || 0) + (s.estTTC || 0) + (s.feesTTC || 0); return {total, solde: total - (s.acomptes || 0)}; };
const F4 = new Intl.NumberFormat('fr-BE', {minimumFractionDigits: 4, maximumFractionDigits: 4});
const p4 = v => v == null || v === '' || !(v > 0) ? '\u2013' : F4.format(v) + '\u00a0\u20ac';
const p4t = v => v > 0 ? F4.format(v * 1.06) + '\u00a0\u20ac' : '\u2013';
function pricesCard() {
  const tiers = [];
  state.statements.forEach(s => (s.prices || []).forEach(p => tiers.push(p)));
  tiers.sort((a, b) => b.from.localeCompare(a.from));
  const yp = (state.seed && state.seed.yearPrices) || [];
  if (!tiers.length && !yp.length) return '';
  const rows = tiers.map(p => `<div class="pq"><div class="pkd">${dmy(p.from)} \u2192 ${dmy(p.to)}</div><div class="pkv num"><span>Jour <b>${p4(p.hp)}</b></span><span>Nuit <b>${p4(p.hc)}</b></span><span>Gaz <b>${p4(p.gas)}</b></span></div></div>`).join('');
  const yrs = yp.length ? `<div class="sec">Par année, tout compris</div>` + [...yp].sort((a, b) => b.y - a.y).map(y => `<div class="pq"><div class="pkd">${y.y}${y.part ? ' <small>(' + esc(y.part) + ')</small>' : ''}</div><div class="pkv num"><span>Élec. <b>${F2.format(y.e)}\u00a0\u20ac</b></span><span>Gaz <b>${F2.format(y.g)}\u00a0\u20ac</b></span></div></div>`).join('') + '<p class="hint" style="margin-top:6px">Prix moyen par kWh avec réseau et redevances, hors TVA, tel qu\u2019indiqué sur vos décomptes.</p>' : '';
  return `<section class="card"><div class="card-head"><h2>Prix du kWh</h2></div><p class="hint" style="margin:-4px 0 8px">Prix de l\u2019énergie hors TVA (TVA en plus : 6 %, ou 21 % avant avril 2022), tels qu\u2019écrits sur vos décomptes.</p>${rows || '<p class="hint">Aucun prix enregistré.</p>'}${yrs}</section>`;
}
function stmtCard() {
  const list = [...state.statements].sort((a, b) => b.from.localeCompare(a.from));
  const shown = state.stmAll ? list : list.slice(0, 3);
  const items = shown.map(s => { const t = stmTot(s); return `<button class="stm" data-act="stm" data-id="${esc(s.id)}"><div class="stm-h"><span class="d">${dmy(s.from)} \u2192 ${dmy(s.to)}</span><b class="num">${eur(t.total)}</b></div><div class="stm-s num"><span>${F0.format(s.hpKwh + s.hcKwh)} kWh élec. · ${F0.format(s.gasKwh || 0)} kWh gaz</span><span>${t.solde >= 0 ? 'À payer' : 'Remboursé'} ${eur(Math.abs(t.solde))}</span></div></button>`; }).join('');
  return `<section class="card"><div class="card-head"><h2>Décomptes annuels</h2><span class="hint">${list.length}</span></div>${items || '<p class="hint">Aucun décompte pour l\u2019instant.</p>'}${list.length > 3 ? `<button class="btn ghost small" type="button" data-act="stm-more" style="margin-top:10px;margin-right:8px">${state.stmAll ? 'Voir moins' : 'Voir les ' + (list.length - 3) + ' autres'}</button>` : ''}<button class="btn ghost small" type="button" data-act="stm-add" style="margin-top:10px">Ajouter un décompte</button></section>`;
}
function openStm(id) {
  const s = state.statements.find(x => x.id === id); if (!s) return;
  state.edit = null; state.delArmed = false;
  const t = stmTot(s), d = s.days || (dayNum(s.to) - dayNum(s.from) + 1), ek = s.hpKwh + s.hcKwh, ix = s.idx;
  const kv = (a, b) => `<div class="kvr"><span>${a}</span><b class="num">${b}</b></div>`;
  const lines = (s.lines || []).map(g => `<div class="stm-g"><div class="sec">${esc(g.g)}</div>${g.rows.map(r => kv(esc(r[0]), eur(r[1]))).join('')}</div>`).join('');
  $('#sheet-body').innerHTML = `<h2 id="sheet-title">${dmy(s.from)} \u2192 ${dmy(s.to)}</h2><p class="hint" style="margin:-6px 0 12px">${d} jours${s.ref ? ' · décompte n° ' + esc(s.ref) : ''}${s.invoiceDate ? ' · facture du ' + dmy(s.invoiceDate) : ''}${s.contract ? '<br>' + esc(s.contract) : ''}</p>
  <div class="daysum num"><div><small>Total TVA comprise</small><b>${eur(t.total)}</b></div><div class="daysum-r"><span class="split"><i class="dot e"></i>${eur(s.elecTTC)}<i class="dot g"></i>${eur(s.gasTTC)}</span>${s.estTTC ? `<span>${s.estTTC < 0 ? 'dont ' + eur(s.estTTC) + ' de correction' : '+ ' + eur(s.estTTC) + ' estimés'}</span>` : ''}</div></div>
  <div class="rcard">${s.feesTTC ? kv('Frais de mise en demeure (sans TVA)', eur(s.feesTTC)) : ''}${kv('Total', eur(t.total))}${kv('Acomptes déjà payés', '\u2212 ' + eur(s.acomptes || 0))}${s.acomptesTxt ? `<div class="rc-s">${esc(s.acomptesTxt)}</div>` : ''}<div class="kvr strong"><span>${t.solde >= 0 ? 'Solde à payer' : 'Remboursement'}</span><b class="num">${eur(Math.abs(t.solde))}</b></div></div>
  ${(s.prices || []).length ? `<div class="rcard"><div class="sec" style="margin:0">Prix du kWh, hors TVA</div>${s.prices.map(p => `<div class="rc-s num" style="margin-top:8px"><b>${dmy(p.from)} \u2192 ${dmy(p.to)}</b></div>${kv('Électricité jour', p4(p.hp))}${kv('Électricité nuit', p4(p.hc))}${kv('Gaz', p4(p.gas))}`).join('')}<div class="rc-s">Prix de l\u2019énergie écrits sur le décompte. Ajoutez la TVA (6 % ou 21 % selon la période).</div></div>` : ''}
  <div class="rcard"><div class="sec" style="margin:0">Consommation</div>${kv('Électricité', F0.format(ek) + ' kWh')}<div class="rc-s num">jour ${F0.format(s.hpKwh)} · nuit ${F0.format(s.hcKwh)}${ix ? ` · index ${F0.format(ix.hpFrom)} \u2192 ${F0.format(ix.hpTo)} / ${F0.format(ix.hcFrom)} \u2192 ${F0.format(ix.hcTo)}` : ''}</div>${kv('Gaz', (s.gasKwh ? F0.format(s.gasKwh) + ' kWh · ' : '') + F0.format(s.gasM3 || 0) + ' m³')}${ix && ix.gFrom != null ? `<div class="rc-s num">index ${F0.format(ix.gFrom)} \u2192 ${F0.format(ix.gTo)}</div>` : ''}
  <div class="sec">Par jour</div>${kv('Électricité', F1.format(ek / d) + ' kWh')}${kv('Gaz', F1.format((s.gasKwh || 0) / (s.gasDays || d)) + ' kWh')}${kv('Coût moyen', eur((s.elecTTC || 0) / d + (s.gasTTC || 0) / (s.gasDays || d)))}</div>
  ${lines ? `<div class="rcard">${lines}</div>` : ''}
  ${s.nextQuarter ? `<div class="rcard"><div class="sec" style="margin:0">Nouvel acompte</div>${kv('Par trimestre', eur(s.nextQuarter))}<div class="rc-s num">environ ${eur(s.nextQuarter / 3)} par mois${s.nextFrom ? ' depuis le ' + dmy(s.nextFrom) : ''}</div></div>` : s.nextMonth ? `<div class="rcard"><div class="sec" style="margin:0">Nouvel acompte</div>${kv('Par mois', eur(s.nextMonth))}${s.nextFrom ? `<div class="rc-s num">depuis le ${dmy(s.nextFrom)}</div>` : ''}</div>` : ''}
  ${s.note ? `<div class="n" style="margin-bottom:10px">${esc(s.note)}</div>` : ''}
  <div class="btns"><button class="btn ghost" type="button" data-act="stm-edit" data-id="${esc(s.id)}">Modifier</button><button class="btn danger" type="button" id="stm-del" data-act="stm-del" data-id="${esc(s.id)}">Supprimer</button><button class="btn ghost" type="button" data-act="close-sheet">Fermer</button></div>`;
  showSheet();
}
function openStmForm(id) {
  const s0 = id ? state.statements.find(x => x.id === id) : null; state.edit = null; state.sid = id || null;
  const p1 = s0 && s0.prices && s0.prices.length === 1 ? s0.prices[0] : null, s = s0 && {...s0, pHp: p1 && p1.hp, pHc: p1 && p1.hc, pGas: p1 && p1.gas};
  const v = (k, dflt) => s && s[k] != null && s[k] !== '' ? esc(String(s[k]).replace('.', ',')) : (dflt || '');
  const f = (i, l, k, ex, t) => `<div class="field"><label for="sf-${i}">${l}</label><input id="sf-${i}" ${t === 'date' ? 'type="date" value="' + (s ? esc(s[k] || '') : '') + '"' : 'inputmode="decimal" autocomplete="off" placeholder="' + (ex || '') + '" value="' + v(k) + '"'}></div>`;
  $('#sheet-body').innerHTML = `<h2 id="sheet-title">${s ? 'Modifier le décompte' : 'Ajouter un décompte'}</h2><form id="sf" novalidate>
  <div class="grid2">${f('from', 'Début de période', 'from', '', 'date')}${f('to', 'Fin de période', 'to', '', 'date')}</div>
  <fieldset class="grp e"><legend><i class="dot e"></i>Électricité</legend><div class="grid2">${f('hp', 'Jour (kWh)', 'hpKwh', '138')}${f('hc', 'Nuit (kWh)', 'hcKwh', '191')}</div>${f('ee', 'Montant TVA comprise (€)', 'elecTTC', '164,28')}</fieldset>
  <fieldset class="grp g"><legend><i class="dot g"></i>Gaz</legend><div class="grid2">${f('gm', 'Volume (m³)', 'gasM3', '186')}${f('gk', 'kWh (facultatif)', 'gasKwh', 'auto')}</div>${f('ge', 'Montant TVA comprise (€)', 'gasTTC', '212,85')}</fieldset>
  <fieldset class="grp"><legend>Prix du kWh hors TVA (facultatif)</legend><div class="grid2">${f('ph', 'Élec. jour (€)', 'pHp', '0,1565')}${f('pc', 'Élec. nuit (€)', 'pHc', '0,1232')}</div>${f('pg', 'Gaz (€)', 'pGas', '0,0500')}</fieldset>
  ${f('es', 'Estimation entre le relevé et la facture, TVA comprise (€, facultatif)', 'estTTC', '0')}
  ${f('ac', 'Acomptes déjà payés (€)', 'acomptes', '194,94')}
  <div class="field"><label for="sf-note">Remarque (facultatif)</label><textarea id="sf-note" rows="2">${s ? esc(s.note || '') : ''}</textarea></div>
  <p id="sf-err" class="cerr" role="alert"></p><div class="btns"><button class="btn" type="submit">Enregistrer</button><button class="btn ghost" type="button" data-act="close-sheet">Annuler</button></div></form>`;
  showSheet();
}
async function saveStm() {
  const g = i => $('#sf-' + i).value.trim(), n = i => { const x = g(i); return x === '' ? 0 : num(x); }, err = $('#sf-err');
  const from = g('from'), to = g('to');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to)) { err.textContent = 'Indiquez les deux dates.'; return; }
  if (to < from) { err.textContent = 'La fin doit être après le début.'; return; }
  const pp = {hp: n('ph'), hc: n('pc'), gas: n('pg')};
  const v = {hpKwh: n('hp'), hcKwh: n('hc'), gasM3: n('gm'), gasKwh: n('gk'), elecTTC: n('ee'), gasTTC: n('ge'), estTTC: n('es'), acomptes: n('ac')};
  if (Object.values({...v, ...pp}).some(x => !Number.isFinite(x) || x < 0)) { err.textContent = 'Vérifiez les montants : des nombres positifs, avec une virgule.'; return; }
  if (!v.gasKwh && v.gasM3) v.gasKwh = Math.round(v.gasM3 * 11.414);
  const old = state.sid ? state.statements.find(x => x.id === state.sid) : null;
  const rec = {...(old || {}), id: old ? old.id : 's' + Date.now(), from, to, days: dayNum(to) - dayNum(from) + 1, ...v, note: g('note')};
  if (pp.hp || pp.hc || pp.gas) rec.prices = [{from, to, ...pp}];
  if (old) Object.assign(old, rec); else state.statements.push(rec);
  touch(); closeSheet(); render(); toast(old ? 'Décompte modifié' : 'Décompte ajouté');
}
function deleteStm(id) {
  const btn = $('#stm-del');
  if (!state.delArmed) { state.delArmed = true; if (btn) btn.textContent = 'Confirmer la suppression'; return; }
  const old = state.statements.find(x => x.id === id); if (!old) return;
  state.statements = state.statements.filter(x => x.id !== id); if (!state.stmtDel.includes(id)) state.stmtDel.push(id);
  touch(); closeSheet(); render();
  toast('Décompte supprimé', 'Annuler', () => { state.statements.push(old); state.stmtDel = state.stmtDel.filter(x => x !== id); touch(); render(); toast('Décompte rétabli'); });
}
const norm = t => (t || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
const isOut = t => /\bsorti/.test(norm(t));
const isBack = t => /\b(retour|rentre|rentree)/.test(norm(t));
function trips(rows) {
  const out = []; let st = -1;
  rows.forEach((r, i) => {
    const out1 = isOut(r.note), back = isBack(r.note);
    if (back && st >= 0) {
      const seg = rows.slice(st + 1, i + 1);
      const sum = k => seg.reduce((a, x) => a + x[k], 0);
      out.push({from: rows[st], to: r, days: dayNum(r.date) - dayNum(rows[st].date), e: sum('eKwh'), m3: sum('m3'), cE: sum('cE'), cG: sum('cG'), cT: sum('cT')});
      st = -1;
    } else if (out1 && !back) st = i;
  });
  return out;
}
const tripDate = r => longDate(r.date) + (r.time ? ' ' + r.time : '');
function tripsCard() {
  const t = trips(derived().rows);
  if (!t.length) return '';
  const tot = k => t.reduce((a, x) => a + x[k], 0);
  const rowsHtml = [...t].reverse().map(x => `<div class="trip"><div class="trip-h"><span class="d">${esc(tripDate(x.from))} \u2192 ${esc(tripDate(x.to))}</span><b class="num">${eur(x.cT)}</b></div><div class="trip-s num"><span>${x.days > 0 ? x.days + ' j' : 'même jour'} · ${F1.format(x.e)} kWh · ${F2.format(x.m3)} m³</span><span class="split"><i class="dot e"></i>${eur(x.cE)}<i class="dot g"></i>${eur(x.cG)}</span></div></div>`).join('');
  return `<section class="card trips"><div class="card-head"><h2>Sorties et retours</h2><span class="hint">${t.length} période${t.length > 1 ? 's' : ''}</span></div>${rowsHtml}<div class="trip-tot"><span>Total des sorties</span><div class="num"><b>${eur(tot('cT'))}</b><small>${F1.format(tot('e'))} kWh · ${F2.format(tot('m3'))} m³</small></div></div><p class="hint" style="margin-top:8px">Calculé entre un relevé dont la remarque contient « sortie » et le relevé suivant avec « retour » ou « rentré ».</p></section>`;
}
views.historique = () => {
  const {rows} = derived();
  if (!rows.length) return stmtCard() + '<section class="card"><h2>Relevés</h2><p class="hint" style="margin-top:6px">Aucun relevé enregistré.</p></section>';
  const days = [];
  for (const r of rows) { const d = days[days.length - 1]; if (d && d.date === r.date) d.items.push(r); else days.push({date: r.date, month: r.month, items: [r]}); }
  const {M} = derived();
  const order = [], by = {};
  for (const d of [...days].reverse()) { if (!by[d.month]) { by[d.month] = []; order.push(d.month); } by[d.month].push(d); }
  const html = order.map((k, i) => { const m = M[k], f = mFolded('m-' + k, i); return `<div class="group fold-g${f ? ' collapsed' : ''}" role="button" tabindex="0" aria-expanded="${!f}" data-act="mfold" data-k="m-${k}"><span>${esc(monthLabel(k))}</span>${m ? `<b class="num">${eur(m.cT)}</b>` : ''}</div><div class="mcard${f ? ' mc-collapsed' : ''}">${by[k].map(dayCard).join('')}</div>`; }).join('');
  const mfoldBar = order.length > 1 ? `<div class="jump"><button type="button" class="chip alt" data-act="mfold-all">${order.some((k, i) => !mFolded('m-' + k, i)) ? 'Tout replier' : 'Tout déplier'}</button></div>` : '';
  return `<div class="list">${tripsCard()}${mfoldBar}${html}</div>`;
};

const VAT_CUT = '2022-03-01';
const vatOf = d => d >= VAT_CUT ? 1.06 : 1.21;
function priceSegs() {
  const segs = [];
  state.statements.forEach(s => (s.prices || []).forEach(p => {
    const cut = d => { const day = new Date(dayNum(d) * 864e5 - 864e5).toISOString().slice(0, 10); return day; };
    const parts = p.from < VAT_CUT && p.to >= VAT_CUT ? [[p.from, cut(VAT_CUT)], [VAT_CUT, p.to]] : [[p.from, p.to]];
    parts.forEach(([f, t]) => { const k = vatOf(f); segs.push({from: f, to: t, vat: k, hp: p.hp ? p.hp * k : null, hc: p.hc ? p.hc * k : null, gas: p.gas ? p.gas * k : null}); });
  }));
  return segs.sort((x, y) => x.from.localeCompare(y.from));
}
function priceChartCard() {
  const segs = priceSegs(); if (!segs.length) return '';
  const W = 340, H = 200, L = 38, R = 8, T = 10, B = 24;
  const d0 = dayNum(segs[0].from), d1 = dayNum(segs[segs.length - 1].to) + 1;
  const vmax = Math.max(...segs.map(s => Math.max(s.hp || 0, s.hc || 0, s.gas || 0)));
  const top = Math.ceil(vmax * 10) / 10 || 0.1;
  const X = d => L + (dayNum(d) - d0) / (d1 - d0) * (W - L - R), Y = v => T + (1 - v / top) * (H - T - B);
  const ser = [['hp', 'e'], ['hc', 'n'], ['gas', 'g']];
  let paths = '';
  ser.forEach(([k, c]) => {
    let dd = '', prev = null;
    segs.forEach(s => {
      if (s[k] == null) { prev = null; return; }
      const x0 = X(s.from), x1 = L + (dayNum(s.to) + 1 - d0) / (d1 - d0) * (W - L - R), y = Y(s[k]);
      dd += prev && Math.abs(dayNum(s.from) - prev) <= 3 ? `L${x0.toFixed(1)} ${y.toFixed(1)}` : `M${x0.toFixed(1)} ${y.toFixed(1)}`;
      dd += `H${x1.toFixed(1)}`; prev = dayNum(s.to) + 1;
    });
    paths += `<path class="pl ${c}" d="${dd}" fill="none"/>`;
  });
  let grid = '';
  for (let v = 0; v <= top + 1e-9; v += 0.1) grid += `<line class="gl" x1="${L}" x2="${W - R}" y1="${Y(v).toFixed(1)}" y2="${Y(v).toFixed(1)}"/><text class="ax" x="${L - 4}" y="${(Y(v) + 3.5).toFixed(1)}" text-anchor="end">${F2.format(v)}</text>`;
  const y0 = +segs[0].from.slice(0, 4), y1 = +segs[segs.length - 1].to.slice(0, 4);
  for (let y = y0 + 1; y <= y1; y++) { const x = X(y + '-01-01'); grid += `<line class="gl v" x1="${x.toFixed(1)}" x2="${x.toFixed(1)}" y1="${T}" y2="${H - B}"/><text class="ax" x="${x.toFixed(1)}" y="${H - 8}" text-anchor="middle">${y}</text>`; }
  const hits = segs.map(s => { const x0 = X(s.from), x1 = L + (dayNum(s.to) + 1 - d0) / (d1 - d0) * (W - L - R); const tip = `${dmy(s.from)} \u2192 ${dmy(s.to)} (TVA ${s.vat > 1.1 ? '21' : '6'} %) : jour ${p4(s.hp)}, nuit ${p4(s.hc)}, gaz ${p4(s.gas)}`; return `<rect class="hit" data-act="ptip" data-tip="${esc(tip)}" x="${x0.toFixed(1)}" y="${T}" width="${Math.max(2, x1 - x0).toFixed(1)}" height="${H - T - B}"/>`; }).join('');
  const sw = c => `<svg class="sw" viewBox="0 0 22 8" width="22" height="8" aria-hidden="true"><path class="pl ${c}" d="M0 4H22" fill="none"/></svg>`;
  return `<section class="card"><div class="card-head"><h2>Évolution du prix du kWh</h2></div><div class="plegend">${sw('e')}Élec. jour ${sw('n')}Élec. nuit ${sw('g')}Gaz</div><svg class="pchart" viewBox="0 0 ${W} ${H}" role="img" aria-label="Évolution du prix du kWh, TVA comprise, de ${y0} à ${y1}">${grid}${paths}${hits}</svg><p class="readout" id="prd">Touchez le graphique pour lire les prix d\u2019une période.</p><p class="hint" style="margin-top:6px">Prix de l\u2019énergie par kWh, <b>TVA comprise</b> (21 % avant le 1er mars 2022, 6 % ensuite), en euros. Sans réseau ni redevances.</p></section>`;
}
const PIE_KEYS = [['f', 'Énergie (fourniture)'], ['v', 'Énergie verte'], ['r', 'Réseau'], ['d', 'Redevances et taxes'], ['t', 'TVA']];
function pieData() {
  const {s: sid, f} = state.pie, sl = state.statements.filter(x => (x.lines || []).length && (sid === 'all' || x.id === sid));
  const acc = {f: 0, v: 0, r: 0, d: 0, t: 0}, kwh = {hp: 0, hc: 0, g: 0};
  sl.forEach(s => {
    [['e', 'Électricité', s.elecTTC], ['g', 'Gaz', s.gasTTC]].forEach(([fu, name, ttc]) => {
      if (f !== 'all' && f !== fu) return;
      let ht = 0;
      s.lines.filter(g => g.g.indexOf(name) === 0).forEach(g => g.rows.forEach(([lab, v]) => { ht += v; acc[/^Fourniture/.test(lab) ? 'f' : /Certificats/.test(lab) ? 'v' : /^Réseau/.test(lab) ? 'r' : 'd'] += v; }));
      acc.t += Math.max(0, (ttc || 0) - ht);
    });
    if (f !== 'g') { kwh.hp += s.hpKwh || 0; kwh.hc += s.hcKwh || 0; }
    if (f !== 'e') kwh.g += s.gasKwh || 0;
  });
  return {acc, kwh, n: sl.length};
}
function pieInner() {
  const {acc, kwh, n} = pieData(), tot = PIE_KEYS.reduce((t, [k]) => t + acc[k], 0);
  if (!n || tot <= 0) return '<p class="hint">Aucun détail disponible pour cette sélection.</p>';
  const R0 = 70, r0 = 42, C = 80; let ang = -Math.PI / 2, arcs = '';
  PIE_KEYS.forEach(([k], i) => {
    const frac = acc[k] / tot; if (frac <= 0) return;
    const a1 = ang + frac * 2 * Math.PI - (frac > 0.9999 ? 0.0001 : 0), big = frac > 0.5 ? 1 : 0, P = (r, a) => `${(C + r * Math.cos(a)).toFixed(2)} ${(C + r * Math.sin(a)).toFixed(2)}`;
    arcs += `<path class="sl s${i}" d="M${P(R0, ang)}A${R0} ${R0} 0 ${big} 1 ${P(R0, a1)}L${P(r0, a1)}A${r0} ${r0} 0 ${big} 0 ${P(r0, ang)}Z"/>`; ang += frac * 2 * Math.PI;
  });
  const leg = PIE_KEYS.map(([k, lab], i) => `<div class="pie-l"><i class="sq s${i}"></i><span>${lab}</span><b class="num">${eur(acc[k])}</b><em class="num">${F1.format(acc[k] / tot * 100)} %</em></div>`).join('');
  const kt = kwh.hp + kwh.hc + kwh.g;
  const kb = kt > 0 ? `<div class="sec">Consommation de la sélection</div><div class="kbar">${[['hp', 'Élec. jour', 'e'], ['hc', 'Élec. nuit', 'n'], ['g', 'Gaz', 'g']].filter(x => kwh[x[0]] > 0).map(x => `<i class="kb ${x[2]}" style="flex:${kwh[x[0]]}"></i>`).join('')}</div><div class="kleg num">${[['hp', 'Élec. jour', 'e'], ['hc', 'Élec. nuit', 'n'], ['g', 'Gaz', 'g']].filter(x => kwh[x[0]] > 0).map(x => `<span><i class="kb ${x[2]}"></i>${x[1]} ${F0.format(kwh[x[0]])} kWh (${F1.format(kwh[x[0]] / kt * 100)} %)</span>`).join('')}</div>` : '';
  return `<div class="pie-w"><svg viewBox="0 0 160 160" class="pie" role="img" aria-label="Répartition du coût">${arcs}<text x="80" y="76" text-anchor="middle" class="pc1">Total</text><text x="80" y="94" text-anchor="middle" class="pc2">${eur(tot)}</text></svg><div class="pie-leg">${leg}</div></div>${kb}<p class="hint" style="margin-top:8px">Coût de l\u2019électricité et du gaz, TVA comprise, sans les corrections d\u2019estimation ni les frais de rappel.</p>`;
}
function pieCard() {
  const sl = state.statements.filter(x => (x.lines || []).length).sort((x, y) => y.from.localeCompare(x.from)); if (!sl.length) return '';
  if (state.pie.s !== 'all' && !sl.some(x => x.id === state.pie.s)) state.pie.s = 'all';
  return `<section class="card"><div class="card-head"><h2>Où va l\u2019argent</h2></div><div class="pie-ctl"><select id="pie-s" aria-label="Décompte">${'<option value="all">Tous les décomptes</option>' + sl.map(x => `<option value="${esc(x.id)}"${state.pie.s === x.id ? ' selected' : ''}>${dmy(x.from)} \u2192 ${dmy(x.to)}</option>`).join('')}</select><div class="chips">${[['all', 'Tout'], ['e', 'Électricité'], ['g', 'Gaz']].map(([v, l]) => `<button type="button" class="chip${state.pie.f === v ? ' on' : ''}" data-act="pie-f" data-f="${v}">${l}</button>`).join('')}</div></div><div id="pie-body">${pieInner()}</div></section>`;
}
const decompteBlock = () => stmtCard() + pricesCard() + priceChartCard() + pieCard();
views.analyse = () => {
  const {rows, M} = derived();
  const valid = rows.filter(r => !r.first && r.days > 0);
  if (!valid.length) return '<div class="list">' + decompteBlock() + '<section class="card"><h2>Analyse</h2><p class="hint" style="margin-top:6px">Ajoutez au moins deux relevés pour voir l\u2019analyse des relevés.</p></section></div>';
  const order = ['Lun', 'Mar', 'Mer', 'Jeu', 'Ven', 'Sam', 'Dim'];
  const avg = (a, k) => a.length ? sum(a.map(x => x[k])) / a.length : 0;
  const stats = order.map(n => { const r = valid.filter(x => wd(x.date) === n); return {n, e: avg(r, 'eKwhJ'), g: avg(r, 'gKwhJ')}; });
  const mE = Math.max(...stats.map(s => s.e), 0.01), mG = Math.max(...stats.map(s => s.g), 0.01);
  let html = decompteBlock() + `<section class="card"><div class="card-head"><h2>Par jour de relevé</h2>${legendHTML()}</div>`
    + stats.map(s => `<div class="hrow"><span class="l">${s.n}</span><div class="hbars"><div class="hb e"><i style="width:calc((100% - 52px) * ${(s.e / mE).toFixed(3)})"></i><span class="num">${F1.format(s.e)}</span></div><div class="hb g"><i style="width:calc((100% - 52px) * ${(s.g / mG).toFixed(3)})"></i><span class="num">${F1.format(s.g)}</span></div></div></div>`).join('')
    + '<p class="hint" style="margin-top:8px">kWh par jour, en moyenne, sur les périodes qui se terminent ce jour-là. Les barres élec. et gaz ont chacune leur échelle.</p></section>';
  const pics = [...valid].sort((a, b) => (b.eKwhJ + b.gKwhJ) - (a.eKwhJ + a.gKwhJ)).slice(0, 5);
  html += `<section class="card"><div class="card-head"><h2>Plus fortes consommations</h2></div>${pics.map((r, i) => `<div class="pic"><span class="rk">${i + 1}</span><div class="pc"><div class="t">${esc(fdate(r.prevDate))} → ${esc(fdate(r.date))}</div><div class="sub num">${F1.format(r.eKwhJ)} kWh/j élec. · ${F1.format(r.gKwhJ)} kWh/j gaz${r.note ? ' · ' + esc(r.note) : ''}</div></div><div class="pr num"><b>${eur(r.cT / r.days)}</b><small>par jour</small></div></div>`).join('')}</section>`;
  const keys = sumKeyOfMonth(M);
  const tot = keys.reduce((t, k) => { const m = M[k]; t.e += m.eKwh; t.g += m.gKwh; t.cE += m.cE; t.cG += m.cG; t.cT += m.cT; return t; }, {e: 0, g: 0, cE: 0, cG: 0, cT: 0});
  html += `<section class="card"><div class="card-head"><h2>Synthèse mensuelle</h2></div><table class="num"><thead><tr><th>Mois</th><th>Électricité</th><th>Gaz</th><th>Total</th></tr></thead><tbody>${keys.map(k => { const m = M[k]; return `<tr><td>${esc(MOIS3[+k.slice(5) - 1])} ${k.slice(2, 4)}</td><td>${F1.format(m.eKwh)} kWh<small>${eur(m.cE)}</small></td><td>${F0.format(m.gKwh)} kWh<small>${eur(m.cG)}</small></td><td><b>${eur(m.cT)}</b></td></tr>`; }).join('')}</tbody><tfoot><tr><td>Total</td><td>${F1.format(tot.e)} kWh<small>${eur(tot.cE)}</small></td><td>${F0.format(tot.g)} kWh<small>${eur(tot.cG)}</small></td><td>${eur(tot.cT)}</td></tr></tfoot></table></section>`;
  return html;
};

/* formulaire de relevé (nouveau et modification) */
function lastReading(exclude) {
  const list = state.readings.filter(r => r.id !== exclude);
  return derive(list, state.tariffs, state.params).slice(-1)[0] || null;
}
function formHTML(p, d, excludeId) {
  const l = lastReading(excludeId);
  const ph = k => l ? raw(l[k]) : '';
  return `<div class="field"><div class="lrow"><label for="${p}-date">Date du relevé</label><button type="button" class="link" data-act="today" data-p="${p}">Maintenant</button></div><div class="grid2 dt"><input id="${p}-date" type="date" value="${esc(d.date)}" required aria-label="Date du relevé"><input id="${p}-time" type="time" value="${esc(d.time === undefined ? nowTime() : d.time)}" aria-label="Heure du relevé"></div><p class="hint last">${p === 'e' ? 'Heure facultative. Les anciens relevés n\u2019en ont pas.' : 'L\u2019heure est celle de maintenant. Changez-la si vous encodez plus tard.'}</p></div>
  <fieldset class="grp e"><legend><i class="dot e"></i>Électricité</legend><div class="grid2">
    <div class="field"><label for="${p}-hp">Index jour (kWh)</label><input id="${p}-hp" inputmode="decimal" autocomplete="off" value="${esc(d.hp)}" placeholder="${esc(ph('hp'))}"></div>
    <div class="field"><label for="${p}-hc">Index nuit (kWh)</label><input id="${p}-hc" inputmode="decimal" autocomplete="off" value="${esc(d.hc)}" placeholder="${esc(ph('hc'))}"></div>
  </div></fieldset>
  <fieldset class="grp g"><legend><i class="dot g"></i>Gaz</legend>
    <div class="field"><label for="${p}-gaz">Index gaz (m³)</label><input id="${p}-gaz" inputmode="decimal" autocomplete="off" value="${esc(d.gaz)}" placeholder="${esc(ph('gaz'))}"></div>
  </fieldset>
  <div class="field"><label for="${p}-note">Remarque (facultatif)</label><textarea id="${p}-note" placeholder="Ex. : retour de week-end, cuisson…">${esc(d.note)}</textarea></div>
  ${l ? `<p class="hint last num">Dernier relevé (${esc(fdate(l.date))}) : jour ${raw(l.hp)} · nuit ${raw(l.hc)} · gaz ${raw(l.gaz)}</p>` : ''}
  <div id="${p}-preview" class="preview"></div>`;
}
function readForm(p) {
  return {date: $('#' + p + '-date').value, time: ($('#' + p + '-time') || {}).value || '', hp: $('#' + p + '-hp').value, hc: $('#' + p + '-hc').value, gaz: $('#' + p + '-gaz').value, note: $('#' + p + '-note').value};
}
function analyse(d, excludeId) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d.date)) return {msg: 'Choisissez la date du relevé.'};
  if (d.date > todayStr()) return {err: true, msg: 'La date du relevé est dans le futur. Vérifiez la date.'};
  if (d.time && !okTime(d.time)) return {msg: 'Vérifiez l\u2019heure du relevé.'};
  if (d.date === todayStr() && d.time && d.time > nowTime() && !state.edit) return {err: true, msg: 'L\u2019heure du relevé est dans le futur. Vérifiez l\u2019heure.'};
  const rec = {date: d.date, time: d.time || '', hp: num(d.hp), hc: num(d.hc), gaz: num(d.gaz)};
  if ([rec.hp, rec.hc, rec.gaz].some(Number.isNaN)) return {msg: 'Saisissez les trois index du compteur pour voir le calcul.'};
  const list = state.readings.filter(r => r.id !== excludeId).map(r => ({...r}));
  list.push({id: '__draft__', ...rec, note: ''});
  const rows = derive(list, state.tariffs, state.params);
  const i = rows.findIndex(r => r.id === '__draft__');
  const prev = rows[i - 1], next = rows[i + 1], eps = 1e-9;
  const names = {hp: 'Index jour', hc: 'Index nuit', gaz: 'Index gaz'};
  for (const k of ['hp', 'hc', 'gaz']) {
    if (prev && rec[k] < prev[k] - eps) return {err: true, msg: `${names[k]} (${raw(rec[k])}) inférieur au relevé du ${fdate(prev.date)} (${raw(prev[k])}). Vérifiez la saisie.`};
    if (next && rec[k] > next[k] + eps) return {err: true, msg: `${names[k]} (${raw(rec[k])}) supérieur au relevé du ${fdate(next.date)} (${raw(next[k])}). Vérifiez la saisie.`};
  }
  const row = rows[i];
  let warn = '';
  if (row.flag === 'Pic gaz') warn = `Consommation inhabituelle : ${F1.format(row.gKwhJ)} kWh de gaz par jour, soit ${F0.format(row.gKwhJ / Math.max(row.medG, 0.1))} fois la normale. Vérifiez l\u2019index gaz avant d\u2019enregistrer.`;
  else if (row.flag === 'Pic élec.') warn = `Consommation inhabituelle : ${F1.format(row.eKwhJ)} kWh d\u2019électricité par jour, soit ${F0.format(row.eKwhJ / Math.max(row.medE, 0.1))} fois la normale. Vérifiez les index avant d\u2019enregistrer.`;
  return {row, rec, ok: true, warn};
}
function previewHTML(a) {
  if (!a.ok) return a.msg;
  const r = a.row;
  if (r.first) return 'Premier relevé : il sert de point de départ. Le calcul commencera au suivant.';
  const approx = r.tf && (!r.tf.exact || /reconduit/i.test(r.tf.t.src || ''));
  return `<div class="hint">Depuis le ${esc(fdate(r.prevDate))} · ${r.days} jour${r.days > 1 ? 's' : ''}</div>
  <div class="big num">${eur(r.cT)}</div>
  <div class="kv num"><span><i class="dot e"></i>Électricité</span><span>${F1.format(r.eKwh)} kWh · ${eur(r.cE)}</span></div>
  <div class="kv num"><span>jour / nuit</span><span>${F1.format(r.eJ)} / ${F1.format(r.eN)} kWh</span></div>
  <div class="kv num"><span><i class="dot g"></i>Gaz</span><span>${F2.format(r.m3)} m³ · ${F1.format(r.gKwh)} kWh · ${eur(r.cG)}</span></div>
  ${approx ? '<div class="hint" style="margin-top:6px">Prix du mois reconduits du dernier tarif connu.</div>' : ''}
  ${a.warn ? `<div class="pwarn">${esc(a.warn)}</div>` : ''}`;
}
function updatePreview(p) {
  const d = readForm(p), a = analyse(d, p === 'e' && state.edit ? state.edit.id : null);
  const box = $('#' + p + '-preview'); if (!box) return;
  box.className = 'preview' + (a.err ? ' err' : '');
  box.innerHTML = previewHTML(a);
  const btn = $('#' + p + '-save'); if (btn) btn.disabled = !a.ok || !!state.busy;
  if (p === 'f') state.draft = d;
}

views.releve = () => `<section class="card"><h2 class="sec-title" style="margin-bottom:12px">Nouveau relevé</h2><form id="f" novalidate>${formHTML('f', state.draft, null)}<button class="btn" id="f-save" type="submit" disabled>Enregistrer le relevé</button></form></section>`;

views.reglages = () => {
  const T = state.tariffs, P = state.params;
  if (!P.fixeElec) return '<p class="loading">Chargement…</p>';
  const mkeys = Object.keys(T).sort().reverse();
  const tcards = mkeys.map(k => { const t = T[k], rec = /reconduit/i.test(t.src || '');
    return `<div class="tcard"><div class="th"><span>${esc(monthLabel(k))}</span>${rec ? '<span class="chip">À mettre à jour</span>' : ''}</div><div class="grid3">
      ${[['hp', 'Élec. jour'], ['hc', 'Élec. nuit'], ['gaz', 'Gaz']].map(([f, l]) => `<div class="field"><label for="t-${k}-${f}">${l}</label><input id="t-${k}-${f}" data-t="${k}" data-k="${f}" inputmode="decimal" value="${esc(raw(t[f]))}"></div>`).join('')}</div><div class="hint">c€/kWh, TVA 6 % incluse${t.src ? ' · ' + esc(t.src) : ''}</div></div>`; }).join('');
  const prow = (label, id, attrs, val, unit) => `<div class="prow"><label for="${id}">${esc(label)}${unit ? `<small>${esc(unit)}</small>` : ''}</label><input id="${id}" ${attrs} inputmode="decimal" value="${esc(raw(val))}"></div>`;
  const simple = [['verte', 'Énergie verte (Bruxelles)', 'c€/kWh'], ['distJour', 'Réseau distribution jour', 'c€/kWh'], ['distNuit', 'Réseau distribution nuit', 'c€/kWh'], ['transport', 'Réseau transport', 'c€/kWh'], ['cotis', 'Cotisation sur l\u2019énergie', 'c€/kWh'], ['accise', 'Accise fédérale', 'c€/kWh']];
  const simpleG = [['coefGaz', 'Conversion m³ → kWh', 'kWh/m³'], ['distGaz', 'Réseau distribution gaz', 'c€/kWh'], ['transGaz', 'Réseau transport gaz', 'c€/kWh'], ['cotisGaz', 'Cotisation sur l\u2019énergie', 'c€/kWh'], ['acciseGaz', 'Accise fédérale gaz', 'c€/kWh']];
  return `<section class="card"><div class="card-head"><h2>Prix ENGIE par mois</h2></div><p class="hint" style="margin-bottom:10px">Prix du fournisseur en c€/kWh. Chaque relevé utilise le prix du mois où il est fait.</p>${tcards}<button class="btn ghost small" data-act="add-month">Ajouter le mois suivant</button></section>
  <section class="card"><div class="card-head"><h2>Électricité : réseau et taxes</h2></div>${simple.map(([k, l, u]) => prow(l, 'p-' + k, `data-p="${k}"`, P[k], u)).join('')}<div class="sec" style="margin-top:12px">Frais fixes annuels (€/an)</div>${FIXE_E.map((l, i) => prow(l, 'pe-' + i, `data-pa="fixeElec" data-i="${i}"`, P.fixeElec[i], '')).join('')}</section>
  <section class="card"><div class="card-head"><h2>Gaz : réseau et taxes</h2></div>${simpleG.map(([k, l, u]) => prow(l, 'p-' + k, `data-p="${k}"`, P[k], u)).join('')}<div class="sec" style="margin-top:12px">Frais fixes annuels (€/an)</div>${FIXE_G.map((l, i) => prow(l, 'pg-' + i, `data-pa="fixeGaz" data-i="${i}"`, P.fixeGaz[i], '')).join('')}</section>
  <section class="card"><div class="card-head"><h2>Acompte</h2></div>${prow('Acompte trimestriel actuel', 'p-acompteTrim', 'data-p="acompteTrim"', P.acompteTrim, '€ par trimestre, comparé chaque mois')}</section>
  <section class="card"><div class="card-head"><h2>Code secret</h2></div>${!HAS_CRYPTO ? '<p class="hint">Non disponible dans ce navigateur.</p>' : CK ? '<p class="hint" style="margin-bottom:12px">Vos relevés sont chiffrés sur ce téléphone. L\u2019application se verrouille quand vous la quittez plus de 2 minutes.</p><div class="btns"><button class="btn ghost" data-act="lock-now">Verrouiller maintenant</button><button class="btn ghost" data-act="code-change">Changer le code</button><button class="btn ghost" data-act="code-remove">Retirer le code</button></div>' : '<p class="hint" style="margin-bottom:12px">Facultatif : protégez vos relevés par un code. Les sauvegardes seront chiffrées aussi.</p><button class="btn ghost" data-act="code-set">Activer un code secret</button>'}</section>
  ${exportCard()}
  <section class="card"><div class="card-head"><h2>Vos données</h2></div><div class="btns">
    <button class="btn" data-act="export">Sauvegarder dans un fichier</button>
    ${canShareFile() ? '<button class="btn ghost" data-act="share">Envoyer la sauvegarde (Drive, WhatsApp…)</button>' : ''}
    <button class="btn ghost" data-act="pick-file">Ouvrir une sauvegarde</button>
    ${state.seed ? '<button class="btn ghost" data-act="import-seed">Importer mes relevés ENGIE (Excel)</button>' : ''}
    <input id="file" type="file" accept=".json,application/json" hidden></div>
    <p class="hint" style="margin-top:10px">Vos relevés sont enregistrés sur ce téléphone. Le fichier de sauvegarde les protège si le téléphone est perdu ou le navigateur vidé.</p><p class="hint" id="minfo" style="margin-top:6px">${esc(infoText())}</p></section>`;
};

/* ---------- rendu ---------- */
const TABS = ['accueil', 'historique', 'releve', 'analyse', 'reglages'];
let builtTab = null, lastTabShown = null, lastMonthShown;
function render() {
  const main = $('#main');
  document.querySelectorAll('.tabs a').forEach(a => a.classList.toggle('on', a.dataset.tab === state.tab));
  if (state.mode === 'locked') { main.innerHTML = ''; return; }
  if (state.mode === 'loading') { main.innerHTML = '<p class="loading">Chargement de vos relevés…</p>'; return; }
  if (state.tab === 'releve') {
    if (builtTab !== 'releve') { main.innerHTML = views.releve(); builtTab = 'releve'; }
    updatePreview('f');
  } else if (state.tab === 'reglages' && builtTab === 'reglages' && main.contains(document.activeElement) && document.activeElement.tagName === 'INPUT') {
    /* ne pas reconstruire pendant la saisie */
  } else {
    main.innerHTML = (views[state.tab] || views.accueil)(); builtTab = state.tab;
  }
  if (lastTabShown !== state.tab) { if (lastTabShown !== null && !REDUCED()) { main.classList.remove('tabin'); void main.offsetWidth; main.classList.add('tabin'); } lastTabShown = state.tab; }
  if (state.tab === 'accueil' && lastMonthShown !== (state.month || '')) { if (lastMonthShown !== undefined && !REDUCED()) { main.classList.remove('mchg'); void main.offsetWidth; main.classList.add('mchg'); } lastMonthShown = state.month || ''; }
  if (state.edit) { const h = $('#e-preview'); if (h) updatePreview('e'); }
  if (state.tab === 'analyse' || state.tab === 'historique') enhanceFold();
  countUp();
}
const FOLD_DEF = ['sorties-et-retours', 'prix-du-kwh', 'plus-fortes-consommations', 'synthese-mensuelle'];
let foldSt = null;
const foldLoad = () => { if (foldSt) return foldSt; try { foldSt = JSON.parse(localStorage.getItem('suivie-fold') || '{}') || {}; } catch (e) { foldSt = {}; } return foldSt; };
const foldSave = () => { try { localStorage.setItem('suivie-fold', JSON.stringify(foldSt)); } catch (e) { /* ignoré */ } };
const slug = t => t.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
const isFolded = k => { const f = foldLoad(); return k in f ? f[k] : FOLD_DEF.includes(k); };
function enhanceFold() {
  const main = $('#main'), st = foldLoad(); let nav = '';
  main.querySelectorAll('section.card').forEach(c => {
    const h = c.querySelector('.card-head h2'); if (!h) return;
    const k = slug(h.textContent); c.dataset.k = k; c.classList.add('fold');
    const hd = c.querySelector('.card-head'); hd.setAttribute('role', 'button'); hd.tabIndex = 0;
    const f = isFolded(k); c.classList.toggle('collapsed', f); hd.setAttribute('aria-expanded', String(!f));
  });
  const jumps = [['decomptes-annuels', 'Décomptes'], ['prix-du-kwh', 'Prix'], ['evolution-du-prix-du-kwh', 'Évolution'], ['ou-va-l-argent', 'Répartition'], ['par-jour-de-releve', 'Jours'], ['synthese-mensuelle', 'Mois']].filter(j => main.querySelector('section.card[data-k="' + j[0] + '"]'));
  if (jumps.length && state.tab === 'analyse') {
    const all = [...main.querySelectorAll('section.card.fold')], anyOpen = all.some(c => !c.classList.contains('collapsed'));
    nav = `<div class="jump">${jumps.map(j => `<button type="button" class="chip" data-act="jump" data-k="${j[0]}">${j[1]}</button>`).join('')}<button type="button" class="chip alt" data-act="fold-all">${anyOpen ? 'Tout replier' : 'Tout déplier'}</button></div>`;
    main.insertAdjacentHTML('afterbegin', nav);
  }
}
function unfoldFx(el) { if (REDUCED()) return; el.classList.remove('unfold'); void el.offsetWidth; el.classList.add('unfold'); setTimeout(() => el.classList.remove('unfold'), 320); }
function toggleFold(card, force) {
  const k = card.dataset.k, f = force == null ? !card.classList.contains('collapsed') : force;
  if (!f) unfoldFx(card);
  foldLoad()[k] = f; foldSave(); card.classList.toggle('collapsed', f);
  const hd = card.querySelector('.card-head'); if (hd) hd.setAttribute('aria-expanded', String(!f));
}
const mFolded = (k, i) => { const f = foldLoad(); return k in f ? f[k] : i > 0; };
let lastCount = '';
function countUp() {
  const el = $('.hero-total[data-v]'); if (!el) { lastCount = ''; return; }
  const v = +el.dataset.v, key = state.month + '|' + v;
  if (key === lastCount) return; lastCount = key;
  if (matchMedia('(prefers-reduced-motion: reduce)').matches) return;
  const t0 = performance.now();
  const step = t => { const k = Math.min(1, (t - t0) / 600), e = 1 - Math.pow(1 - k, 3); el.textContent = eur(v * e); if (k < 1) requestAnimationFrame(step); };
  requestAnimationFrame(step);
}
function route() {
  const h = location.hash.replace('#', '');
  const t = TABS.includes(h) ? h : 'accueil';
  if (t !== state.tab || builtTab !== t) { state.tab = t; builtTab = null; window.scrollTo(0, 0); }
  render();
}

/* ---------- feuille de modification ---------- */
function openDay(date) {
  const rs = derived().rows.filter(r => r.date === date); if (!rs.length) return;
  state.edit = null; state.delArmed = false;
  const real = rs.filter(r => !r.first), tot = k => real.reduce((a, r) => a + r[k], 0);
  const sum = real.length ? `<div class="daysum num"><div><small>Total du jour</small><b>${eur(tot('cT'))}</b></div><div class="daysum-r"><span>${F1.format(tot('eKwh'))} kWh · ${F2.format(tot('m3'))} m³</span><span class="split"><i class="dot e"></i>${eur(tot('cE'))}<i class="dot g"></i>${eur(tot('cG'))}</span></div></div>` : '';
  const cards = rs.map((r, i) => `<div class="rcard"><div class="rc-h"><b>Relevé ${i + 1}${esc(hh(r))}</b><span class="num">${r.first ? 'Point de départ' : eur(r.cT)}</span></div>
    <div class="rc-s num">Compteurs : jour ${F1.format(r.hp)} · nuit ${F1.format(r.hc)} · gaz ${F3.format(r.gaz)}</div>
    ${r.first ? '' : `<div class="rc-s num">Depuis le ${esc(fdate(r.prevDate))} (${r.days} j) : ${F1.format(r.eKwh)} kWh · ${F2.format(r.m3)} m³</div><div class="rc-s num split"><i class="dot e"></i>${eur(r.cE)}<i class="dot g"></i>${eur(r.cG)}</div>`}
    ${r.flag ? `<div><span class="flag">${esc(r.flag)}</span></div>` : ''}${r.note ? `<div class="n">${esc(r.note)}</div>` : ''}
    <button class="btn ghost small" type="button" data-act="edit" data-id="${esc(r.id)}">Modifier ce relevé</button></div>`).join('');
  $('#sheet-body').innerHTML = `<h2 id="sheet-title">${esc(longDate(date))} ${esc(date.slice(0, 4))}</h2><p class="hint" style="margin:-6px 0 12px">${rs.length} relevé${rs.length > 1 ? 's' : ''} ce jour-là</p>${sum}${cards}<div class="btns"><button class="btn ghost" type="button" data-act="close-sheet">Fermer</button></div>`;
  showSheet();
}
function openSheet(id) {
  const r = state.readings.find(x => x.id === id); if (!r) return;
  state.edit = {id}; state.delArmed = false;
  const d = {date: r.date, time: r.time || '', hp: raw(r.hp), hc: raw(r.hc), gaz: raw(r.gaz), note: r.note || ''};
  $('#sheet-body').innerHTML = `<h2 id="sheet-title">Modifier le relevé</h2><form id="e" novalidate>${formHTML('e', d, id)}<div class="btns"><button class="btn" id="e-save" type="submit">Enregistrer</button><button class="btn danger" type="button" data-act="del-edit" id="e-del">Supprimer ce relevé</button><button class="btn ghost" type="button" data-act="close-sheet">Annuler</button></div></form>`;
  showSheet(); updatePreview('e');
}
let sheetPushed = false;
function showSheet() {
  $('#sheet').hidden = false; document.documentElement.classList.add('sheet-open');
  if (!sheetPushed) { try { history.pushState({sheet: 1}, ''); sheetPushed = true; } catch (e) {} }
  const sc = $('.sheet-card'); if (sc) sc.scrollTop = 0;
}
window.addEventListener('popstate', () => { if (!$('#sheet').hidden) { sheetPushed = false; closeSheet(true); } });
function closeSheet(fromPop) {
  $('#sheet').hidden = true; document.documentElement.classList.remove('sheet-open'); state.edit = null; $('#sheet-body').innerHTML = '';
  if (sheetPushed && !fromPop) { sheetPushed = false; try { history.back(); } catch (e) {} }
  if (state.code && state.code.res) state.code.res(null);
  state.code = null;
}
function codeSheet(kind) {
  state.edit = null; state.code = {kind};
  const t = {set: 'Activer un code secret', change: 'Changer le code secret', remove: 'Retirer le code secret'}[kind];
  const body = kind === 'remove'
    ? '<p class="hint" style="margin-bottom:12px">Vos relevés ne seront plus protégés par un code et les prochaines sauvegardes ne seront plus chiffrées.</p>'
    : '<p class="hint" style="margin-bottom:12px">Choisissez un code d\u2019au moins 4 caractères. <b>Il n\u2019existe aucun moyen de le retrouver</b> : si vous l\u2019oubliez, vos relevés sont perdus. Notez-le à un endroit sûr.</p><div class="field"><label for="c-pw">Nouveau code</label><input id="c-pw" type="password" autocomplete="new-password"></div><div class="field"><label for="c-pw2">Confirmer le code</label><input id="c-pw2" type="password" autocomplete="new-password"></div>';
  $('#sheet-body').innerHTML = `<h2 id="sheet-title">${t}</h2><form id="cf" novalidate>${body}<p id="c-err" class="cerr" role="alert"></p><div class="btns"><button class="btn${kind === 'remove' ? ' danger' : ''}" type="submit">${kind === 'remove' ? 'Retirer le code' : 'Enregistrer le code'}</button><button class="btn ghost" type="button" data-act="close-sheet">Annuler</button></div></form>`;
  showSheet();
  setTimeout(() => { const i = $('#c-pw'); if (i) i.focus(); }, 60);
}
function askCode(title) {
  return new Promise(res => {
    state.edit = null; state.code = {kind: 'ask', res};
    $('#sheet-body').innerHTML = `<h2 id="sheet-title">${esc(title)}</h2><form id="cf" novalidate><div class="field"><label for="c-pw">Code secret de cette sauvegarde</label><input id="c-pw" type="password" autocomplete="off"></div><p id="c-err" class="cerr" role="alert"></p><div class="btns"><button class="btn" type="submit">Ouvrir</button><button class="btn ghost" type="button" data-act="close-sheet">Annuler</button></div></form>`;
    showSheet();
    setTimeout(() => { const i = $('#c-pw'); if (i) i.focus(); }, 60);
  });
}
async function applyCode() {
  const kind = state.code.kind, err = $('#c-err');
  if (kind === 'ask') { const v = $('#c-pw').value, r = state.code.res; state.code.res = null; closeSheet(); r(v); return; }
  try {
    if (kind === 'remove') { CK = null; CSALT = null; await persist(); closeSheet(); render(); toast('Code retiré'); return; }
    const a = $('#c-pw').value, b = $('#c-pw2').value;
    if (a.length < 4) { err.textContent = 'Le code doit faire au moins 4 caractères.'; return; }
    if (a !== b) { err.textContent = 'Les deux codes sont différents.'; return; }
    err.textContent = 'Un instant…';
    const salt = crypto.getRandomValues(new Uint8Array(16));
    CK = await deriveKey(a, salt, ITER); CSALT = salt;
    await persist(); closeSheet(); render(); toast(kind === 'set' ? 'Code activé' : 'Code modifié');
  } catch (e) { err.textContent = 'Impossible dans ce navigateur.'; }
}

/* ---------- actions ---------- */
async function submitForm(p) {
  const d = readForm(p), excl = p === 'e' ? state.edit.id : null, a = analyse(d, excl);
  if (!a.ok || state.busy) return;
  state.busy = 'save'; const btn = $('#' + p + '-save'); if (btn) btn.disabled = true;
  try {
    const rec = {...a.rec, note: d.note.trim()};
    if (p === 'e') {
      await writeReading(rec, excl);
      closeSheet(); buzz(25); toast('Relevé modifié');
    } else {
      await writeReading(rec, null);
      state.draft = {date: todayStr(), hp: '', hc: '', gaz: '', note: ''};
      state.month = rec.date.slice(0, 7);
      buzz([20, 40, 20]); toast('Relevé enregistré');
      builtTab = null; location.hash = '#accueil';
    }
  } catch (e) { toast(errMsg(e)); }
  state.busy = ''; render();
}
async function deleteEdit() {
  if (!state.delArmed) { state.delArmed = true; const b = $('#e-del'); b.textContent = 'Confirmer la suppression'; return; }
  const id = state.edit.id, old = state.readings.find(r => r.id === id);
  try {
    await removeReading(id); closeSheet();
    buzz(60); toast('Relevé supprimé', 'Annuler', async () => { try { await writeReading(old, old.id); render(); toast('Relevé rétabli'); } catch (e) { toast(errMsg(e)); } });
  } catch (e) { toast(errMsg(e)); }
  render();
}
async function importSeed() {
  if (!state.seed || state.busy) return;
  state.busy = 'import';
  try {
    const list = state.seed.readings;
    for (let i = 0; i < list.length; i++) {
      banner(`Import en cours : ${i + 1} / ${list.length}`, true);
      const r = list[i];
      await writeReading({date: r.date, time: r.time, hp: r.hp, hc: r.hc, gaz: r.gaz, note: r.note}, null);
    }
    if (!Object.keys(state.tariffs).length) { state.tariffs = clone(state.seed.tariffs); state.params = clone(state.seed.params); }
    await writeProfile();
    banner(''); toast(`${list.length} relevés importés`);
  } catch (e) { banner(''); toast(errMsg(e)); }
  state.busy = ''; render();
}

/* ---------- export : Excel (.xlsx) et PDF (impression) ---------- */
const xe = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c])).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
const xcol = n => { let s = ''; for (n++; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
const xdate = d => Math.round((Date.UTC(+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10)) - Date.UTC(1899, 11, 30)) / 864e5);
const XS = {head: 1, title: 2, date: 3, eur: 4, n1: 5, price: 6, pct: 7, int: 8, eurB: 9, intB: 10, bold: 12, n1B: 13, note: 14};
function sheetXML(rows, cols, freeze) {
  const body = rows.map((r, i) => `<row r="${i + 1}">${(r || []).map((c, j) => {
    if (c == null || c === '') return ''; const ref = xcol(j) + (i + 1);
    if (typeof c === 'string') return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${xe(c)}</t></is></c>`;
    if (typeof c === 'number') return `<c r="${ref}"><v>${c}</v></c>`;
    const s = c.s ? ` s="${c.s}"` : '';
    if (c.f) return `<c r="${ref}"${s}><f>${xe(c.f)}</f><v>${c.v == null ? 0 : Number(c.v.toFixed(6))}</v></c>`;
    if (typeof c.v === 'string') return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${xe(c.v)}</t></is></c>`;
    return `<c r="${ref}"${s}><v>${typeof c.v === 'number' ? Number(c.v.toFixed(6)) : c.v}</v></c>`;
  }).join('')}</row>`).join('');
  const pane = freeze ? `<sheetViews><sheetView workbookViewId="0"><pane ySplit="${freeze}" topLeftCell="A${freeze + 1}" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>` : '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${pane}<cols>${cols.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${body}</sheetData></worksheet>`;
}
const XSTYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="5"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/><numFmt numFmtId="165" formatCode="#,##0.00\\ &quot;€&quot;"/><numFmt numFmtId="166" formatCode="0.0000"/><numFmt numFmtId="167" formatCode="#,##0.0"/><numFmt numFmtId="168" formatCode="#,##0"/></numFmts><fonts count="4"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="15"/><color rgb="FF1F4D3A"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F4D3A"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="15"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="167" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="168" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="3" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/><xf numFmtId="168" fontId="3" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="167" fontId="3" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
let crcT = null;
function crc32(u) { if (!crcT) { crcT = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; crcT[n] = c >>> 0; } } let c = 0xFFFFFFFF; for (let i = 0; i < u.length; i++) c = crcT[(c ^ u[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
function zipStore(files, mime) {
  const enc = new TextEncoder(), parts = [], cen = []; let off = 0;
  const u16 = n => [n & 255, (n >> 8) & 255], u32 = n => [n & 255, (n >> 8) & 255, (n >> 16) & 255, (n >>> 24) & 255];
  files.forEach(f => {
    const nm = enc.encode(f.name), d = enc.encode(f.data), crc = crc32(d);
    const lh = new Uint8Array([0x50, 0x4b, 3, 4, 20, 0, 0, 8, 0, 0, 0, 0, 0x21, 0, ...u32(crc), ...u32(d.length), ...u32(d.length), ...u16(nm.length), 0, 0]);
    parts.push(lh, nm, d);
    cen.push(new Uint8Array([0x50, 0x4b, 1, 2, 20, 0, 20, 0, 0, 8, 0, 0, 0, 0, 0x21, 0, ...u32(crc), ...u32(d.length), ...u32(d.length), ...u16(nm.length), 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, ...u32(off)]), nm);
    off += lh.length + nm.length + d.length;
  });
  const cs = cen.reduce((t, x) => t + x.length, 0);
  parts.push(...cen, new Uint8Array([0x50, 0x4b, 5, 6, 0, 0, 0, 0, ...u16(files.length), ...u16(files.length), ...u32(cs), ...u32(off), 0, 0]));
  return new Blob(parts, {type: mime});
}
function expYears() {
  const ys = new Set(); derived().rows.forEach(r => ys.add(r.date.slice(0, 4)));
  state.statements.forEach(s => { ys.add(s.from.slice(0, 4)); ys.add(s.to.slice(0, 4)); });
  return [...ys].sort().reverse();
}
function expData(y) {
  const {rows, M} = derived(), keys = sumKeyOfMonth(M).filter(k => y === 'all' || k.startsWith(y));
  const months = keys.map(k => M[k]);
  const tot = months.reduce((t, m) => { ['eJ', 'eN', 'eKwh', 'm3', 'gKwh', 'cE', 'cG', 'cT', 'days'].forEach(f => t[f] += m[f] || 0); return t; }, {eJ: 0, eN: 0, eKwh: 0, m3: 0, gKwh: 0, cE: 0, cG: 0, cT: 0, days: 0});
  const sts = [...state.statements].sort((p, q) => p.from.localeCompare(q.from));
  const stY = y === 'all' ? sts : sts.filter(s => s.from.slice(0, 4) <= y && s.to.slice(0, 4) >= y);
  const segs = priceSegs();
  return {rows, months, tot, sts, stY, segs};
}
function buildXlsx(y) {
  const D = expData(y), lab = y === 'all' ? 'Toute la période' : y, H = a => a.map(t => ({v: t, s: XS.head}));
  const r2 = n => Math.round(n * 100) / 100;
  // feuille 1 : résumé
  const s1 = [[{v: 'Suivie consommation \u2013 Résumé ' + lab, s: XS.title}], ['Édité le ' + dmy(todayStr()) + '. Montants TVA comprise, calculés avec vos relevés et les tarifs ENGIE.'], []];
  s1.push(H(['Mois', 'Élec. jour (kWh)', 'Élec. nuit (kWh)', 'Élec. total (kWh)', 'Gaz (m³)', 'Gaz (kWh)', 'Coût électricité', 'Coût gaz', 'Coût total']));
  const f0 = s1.length + 1;
  D.months.forEach(m => s1.push([monthLabel(m.key), {v: m.eJ, s: XS.n1}, {v: m.eN, s: XS.n1}, {v: m.eKwh, s: XS.n1}, {v: m.m3, s: XS.n1}, {v: m.gKwh, s: XS.n1}, {v: r2(m.cE), s: XS.eur}, {v: r2(m.cG), s: XS.eur}, {v: r2(m.cT), s: XS.eur}]));
  const l0 = s1.length, tr = s1.length + 1, sf = c => ({f: `SUM(${c}${f0}:${c}${l0})`});
  if (D.months.length) s1.push([{v: 'Total', s: XS.bold}, ...['B', 'C', 'D', 'E', 'F'].map((c, i) => ({...sf(c), v: [D.tot.eJ, D.tot.eN, D.tot.eKwh, D.tot.m3, D.tot.gKwh][i], s: XS.n1B})), ...['G', 'H', 'I'].map((c, i) => ({...sf(c), v: r2([D.tot.cE, D.tot.cG, D.tot.cT][i]), s: XS.eurB}))]);
  else s1.push(['Aucun relevé pour cette période.']);
  s1.push([], [{v: 'Les mois partiels (début ou fin de série) sont comptés au prorata des jours.', s: XS.note}]);
  // feuille 2 : relevés
  const s2 = [H(['Date', 'Heure', 'Index jour', 'Index nuit', 'Index gaz (m³)', 'Jours', 'Élec. (kWh)', 'Gaz (m³)', 'Gaz (kWh)', 'Coût électricité', 'Coût gaz', 'Coût total', 'Remarque'])];
  D.rows.forEach(r => s2.push([{v: xdate(r.date), s: XS.date}, r.time || '', {v: r.hp}, {v: r.hc}, {v: r.gaz}, r.first ? '' : {v: r.days, s: XS.int}, r.first ? '' : {v: r.eKwh, s: XS.n1}, r.first ? '' : {v: r.m3, s: XS.n1}, r.first ? '' : {v: r.gKwh, s: XS.n1}, r.first ? '' : {v: r2(r.cE), s: XS.eur}, r.first ? '' : {v: r2(r.cG), s: XS.eur}, r.first ? '' : {v: r2(r.cT), s: XS.eur}, r.first ? 'Point de départ' : [r.note, r.flag].filter(Boolean).join(' \u2013 ')]));
  // feuille 3 : décomptes
  const s3 = [H(['Du', 'Au', 'Jours', 'N° de décompte', 'Élec. jour (kWh)', 'Élec. nuit (kWh)', 'Élec. total (kWh)', 'Gaz (m³)', 'Gaz (kWh)', 'Électricité TVAC', 'Gaz TVAC', 'Correction ou estimation', 'Autres frais', 'Total TVAC', 'Acomptes payés', 'Solde (+ à payer, \u2212 remboursé)', 'Remarque'])];
  D.sts.forEach((s, i) => { const n = i + 2, t = stmTot(s); s3.push([{v: xdate(s.from), s: XS.date}, {v: xdate(s.to), s: XS.date}, {v: s.days || (dayNum(s.to) - dayNum(s.from) + 1), s: XS.int}, s.ref || '', {v: s.hpKwh, s: XS.int}, {v: s.hcKwh, s: XS.int}, {f: `E${n}+F${n}`, v: s.hpKwh + s.hcKwh, s: XS.int}, {v: s.gasM3 || 0, s: XS.int}, {v: s.gasKwh || 0, s: XS.int}, {v: s.elecTTC || 0, s: XS.eur}, {v: s.gasTTC || 0, s: XS.eur}, {v: s.estTTC || 0, s: XS.eur}, {v: s.feesTTC || 0, s: XS.eur}, {f: `J${n}+K${n}+L${n}+M${n}`, v: r2(t.total), s: XS.eurB}, {v: s.acomptes || 0, s: XS.eur}, {f: `N${n}-O${n}`, v: r2(t.solde), s: XS.eurB}, s.note || '']); });
  // feuille 4 : prix
  const s4 = [H(['Du', 'Au', 'TVA', 'Élec. jour HT (€/kWh)', 'Élec. nuit HT (€/kWh)', 'Gaz HT (€/kWh)', 'Élec. jour TVAC', 'Élec. nuit TVAC', 'Gaz TVAC'])];
  D.segs.forEach((g, i) => { const n = i + 2, hp = g.hp == null ? null : g.hp / g.vat, hc = g.hc == null ? null : g.hc / g.vat, gs = g.gas == null ? null : g.gas / g.vat, c = (v, col) => v == null ? '' : {f: `${col}${n}*(1+C${n})`, v: v * g.vat, s: XS.price}; s4.push([{v: xdate(g.from), s: XS.date}, {v: xdate(g.to), s: XS.date}, {v: Math.round((g.vat - 1) * 100) / 100, s: XS.pct}, hp == null ? '' : {v: hp, s: XS.price}, hc == null ? '' : {v: hc, s: XS.price}, gs == null ? '' : {v: gs, s: XS.price}, c(hp, 'D'), c(hc, 'E'), c(gs, 'F')]); });
  s4.push([], [{v: 'Prix de l\u2019énergie seule, écrits sur les décomptes ENGIE (sans réseau ni redevances). TVA : 21 % avant le 1er mars 2022, 6 % ensuite.', s: XS.note}]);
  const names = ['Résumé ' + (y === 'all' ? 'total' : y), 'Relevés', 'Décomptes', 'Prix du kWh'];
  const sheets = [sheetXML(s1, [16, 15, 15, 15, 11, 12, 16, 12, 12], 4), sheetXML(s2, [12, 8, 11, 11, 12, 7, 11, 10, 11, 14, 11, 12, 34], 1), sheetXML(s3, [12, 12, 7, 17, 12, 12, 12, 9, 10, 14, 12, 14, 11, 13, 14, 18, 40], 1), sheetXML(s4, [12, 12, 8, 14, 14, 12, 12, 12, 12], 1)];
  const files = [
    {name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`},
    {name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'},
    {name: 'xl/workbook.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${names.map((n, i) => `<sheet name="${xe(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets><calcPr fullCalcOnLoad="1"/></workbook>`},
    {name: 'xl/_rels/workbook.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`},
    {name: 'xl/styles.xml', data: XSTYLES},
    ...sheets.map((x, i) => ({name: `xl/worksheets/sheet${i + 1}.xml`, data: x}))];
  return zipStore(files, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
}
function expTable(head, body, right) { return `<table><thead><tr>${head.map((h, i) => `<th${right && i ? ' class="r"' : ''}>${h}</th>`).join('')}</tr></thead><tbody>${body.map(r => `<tr>${r.map((c, i) => `<td${right && i ? ' class="r"' : ''}>${c}</td>`).join('')}</tr>`).join('')}</tbody></table>`; }
function buildPrint(y) {
  const D = expData(y), lab = y === 'all' ? 'toute la période' : y, t = D.tot, e = x => eur(x);
  const stT = D.stY.map(s => { const q = stmTot(s); return [dmy(s.from) + ' \u2192 ' + dmy(s.to), F0.format(s.hpKwh + s.hcKwh), F0.format(s.gasKwh || 0), e(q.total), e(s.acomptes || 0), (q.solde >= 0 ? '+ ' : '\u2212 ') + e(Math.abs(q.solde))]; });
  const pr = D.segs.filter(g => y === 'all' || (g.from.slice(0, 4) <= y && g.to.slice(0, 4) >= y)).map(g => [dmy(g.from) + ' \u2192 ' + dmy(g.to), g.vat > 1.1 ? '21 %' : '6 %', p4(g.hp), p4(g.hc), p4(g.gas)]);
  const days = t.days ? ` sur ${F0.format(t.days)} jours` : '';
  return `<h1>Suivie consommation \u2013 Résumé ${esc(lab)}</h1><p class="sub">Édité le ${dmy(todayStr())}. Montants TVA comprise.</p>
  <div class="kp"><div><small>Coût total${days}</small><b>${e(t.cT)}</b></div><div><small>Électricité</small><b>${e(t.cE)}</b><span>${F0.format(t.eKwh)} kWh</span></div><div><small>Gaz</small><b>${e(t.cG)}</b><span>${F0.format(t.gKwh)} kWh \u00b7 ${F0.format(t.m3)} m³</span></div>${t.days ? `<div><small>Coût moyen par jour</small><b>${e(t.cT / t.days)}</b></div>` : ''}</div>
  <h2>Mois par mois</h2>${D.months.length ? expTable(['Mois', 'Élec. kWh', 'Gaz kWh', 'Électricité', 'Gaz', 'Total'], [...D.months.map(m => [esc(monthLabel(m.key)), F0.format(m.eKwh), F0.format(m.gKwh), e(m.cE), e(m.cG), e(m.cT)]), ['<b>Total</b>', '<b>' + F0.format(t.eKwh) + '</b>', '<b>' + F0.format(t.gKwh) + '</b>', '<b>' + e(t.cE) + '</b>', '<b>' + e(t.cG) + '</b>', '<b>' + e(t.cT) + '</b>']], true) : '<p>Aucun relevé pour cette période.</p>'}
  ${stT.length ? '<h2>Décomptes annuels ENGIE</h2>' + expTable(['Période', 'Élec. kWh', 'Gaz kWh', 'Total', 'Acomptes', 'Solde'], stT, true) + '<p class="n">Solde : + à payer, \u2212 remboursé.</p>' : ''}
  ${pr.length ? '<h2>Prix du kWh, TVA comprise</h2>' + expTable(['Période', 'TVA', 'Élec. jour', 'Élec. nuit', 'Gaz'], pr.map(r => [r[0], r[1], r[2] + '/kWh', r[3] + '/kWh', r[4] + '/kWh']), true) + '<p class="n">Prix de l\u2019énergie seule (sans réseau ni redevances).</p>' : ''}`;
}
function printExport(y) {
  let pa = $('#printarea'); if (!pa) { pa = document.createElement('div'); pa.id = 'printarea'; document.body.appendChild(pa); }
  pa.innerHTML = buildPrint(y);
  const t0 = document.title; document.title = 'Suivie-consommation-resume-' + (y === 'all' ? 'total' : y);
  const done = () => { document.title = t0; pa.innerHTML = ''; window.removeEventListener('afterprint', done); };
  window.addEventListener('afterprint', done);
  setTimeout(() => window.print(), 60);
}
function downloadBlob(blob, name) {
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
}
function exportCard() {
  const ys = expYears(); if (!state.expY || (state.expY !== 'all' && !ys.includes(state.expY))) state.expY = ys[0] || 'all';
  return `<section class="card"><div class="card-head"><h2>Exporter un résumé</h2></div><p class="hint" style="margin-bottom:10px">Un résumé de l\u2019année à garder ou à envoyer : les mois, les relevés, les décomptes et les prix du kWh.</p>
  <div class="field"><label for="exp-y">Année</label><select id="exp-y"><option value="all"${state.expY === 'all' ? ' selected' : ''}>Toute la période</option>${ys.map(y => `<option value="${y}"${state.expY === y ? ' selected' : ''}>${y}</option>`).join('')}</select></div>
  <div class="btns" style="margin-top:10px"><button class="btn" data-act="exp-xlsx">Excel (.xlsx)</button><button class="btn ghost" data-act="exp-pdf">PDF (imprimer)</button></div>
  <p class="hint" style="margin-top:10px">PDF : dans la fenêtre d\u2019impression, choisissez « Enregistrer au format PDF ». Le fichier Excel arrive dans vos téléchargements.</p></section>`;
}
async function makeBackup() {
  state.meta.exp = state.meta.rev; state.meta.expAt = Date.now(); persist();
  const inner = {readings: state.readings.map(({id, ...r}) => r), tariffs: state.tariffs, params: state.params, statements: state.statements, stmtDel: state.stmtDel};
  let payload;
  if (CK) { const e = await encStr(CK, JSON.stringify(inner)); payload = {app: 'suivie-consommation', version: 2, enc: 1, s: b64(CSALT), it: ITER, i: e.i, c: e.c, exportedAt: new Date().toISOString()}; }
  else payload = {app: 'suivie-consommation', version: 1, exportedAt: new Date().toISOString(), ...inner};
  return {blob: new Blob([JSON.stringify(payload, null, 1)], {type: 'application/json'}), name: 'suivie-consommation-sauvegarde-' + todayStr() + '.json'};
}
async function exportData() {
  const k = await makeBackup(), a = document.createElement('a');
  a.href = URL.createObjectURL(k.blob); a.download = k.name;
  document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
  render(); toast(CK ? 'Sauvegarde chiffrée enregistrée dans vos téléchargements' : 'Sauvegarde enregistrée dans vos téléchargements');
}
function canShareFile() {
  try { return !!(navigator.share && navigator.canShare && navigator.canShare({files: [new File(['{}'], 'a.json', {type: 'application/json'})]})); } catch (e) { return false; }
}
async function shareData() {
  const m0 = {...state.meta};
  try {
    const k = await makeBackup(), f = new File([k.blob], k.name, {type: 'application/json'});
    await navigator.share({files: [f], title: 'Sauvegarde Suivie consommation'});
    render(); toast('Sauvegarde envoyée');
  } catch (e) { state.meta = m0; persist(); if (e && e.name !== 'AbortError') toast('Partage impossible : utilisez « Sauvegarder »'); }
}
const ago = ts => { const d = Math.floor((Date.now() - ts) / 864e5); return d < 1 ? 'aujourd\u2019hui' : d === 1 ? 'hier' : 'il y a ' + d + ' jours'; };
function infoText() {
  const m = state.meta;
  let t = m.expAt ? 'Dernière sauvegarde : ' + ago(m.expAt) : 'Aucune sauvegarde pour l\u2019instant';
  if (m.rev !== m.exp) t += ' · changements non sauvegardés';
  if (CK) t += ' · chiffré';
  return t + (stPersist === true ? ' · stockage protégé' : stPersist === false ? ' · stockage non protégé, sauvegardez régulièrement' : '');
}
function paintInfo() { const el = $('#minfo'); if (el) el.textContent = infoText(); }
function backupBanner() {
  const m = state.meta;
  if (bnrOff || !state.readings.length || m.rev === m.exp) return '';
  if (m.expAt && Date.now() - m.expAt < 864e5) return '';
  return `<div class="bk" role="alert"><div><b>Pensez à sauvegarder</b><small>${m.expAt ? 'Dernière sauvegarde : ' + ago(m.expAt) + '.' : 'Vous n\u2019avez encore jamais sauvegardé.'} Le fichier vous protège si le téléphone est perdu ou le navigateur vidé.</small></div><div class="bkb"><button class="btn small" data-act="export">Sauvegarder</button><button class="btn ghost small" data-act="later">Plus tard</button></div></div>`;
}
async function importFile(file) {
  try {
    let j = JSON.parse(await file.text());
    if (j && j.enc) {
      if (!HAS_CRYPTO) { toast('Ce navigateur ne peut pas lire une sauvegarde chiffrée.'); return; }
      const pw = await askCode('Sauvegarde chiffrée');
      if (pw == null) return;
      try { j = JSON.parse(await decStr(await deriveKey(pw, unb64(j.s), j.it || ITER), j)); } catch (e) { toast('Code incorrect.'); return; }
    }
    if (!j || !Array.isArray(j.readings)) throw new Error('format');
    const ok = j.readings.filter(r => /^\d{4}-\d{2}-\d{2}$/.test(r.date) && [r.hp, r.hc, r.gaz].every(Number.isFinite));
    if (!ok.length) throw new Error('vide');
    state.busy = 'import';
    for (let i = 0; i < ok.length; i++) { banner(`Import en cours : ${i + 1} / ${ok.length}`, true); await writeReading({date: ok[i].date, time: ok[i].time, hp: ok[i].hp, hc: ok[i].hc, gaz: ok[i].gaz, note: ok[i].note}, null); }
    if (j.tariffs && j.params && j.params.fixeElec) { state.tariffs = j.tariffs; state.params = j.params; await writeProfile(); }
    if (Array.isArray(j.statements)) { state.statements = j.statements.filter(s => s && s.id && s.from && s.to); state.stmtDel = Array.isArray(j.stmtDel) ? j.stmtDel : []; mergeSeedStmts(); await writeProfile(); }
    state.meta.exp = state.meta.rev; state.meta.expAt = Date.now(); persist();
    banner(''); toast(`${ok.length} relevés importés`);
  } catch (e) { banner(''); toast('Fichier non reconnu.'); }
  state.busy = ''; render();
}

/* ---------- événements ---------- */
document.addEventListener('click', ev => {
  const hd = ev.target.closest('#main .card.fold > .card-head');
  if (hd && !ev.target.closest('button, a, input, select')) { toggleFold(hd.parentElement); const lab = $('#main [data-act="fold-all"]'); if (lab) lab.textContent = [...document.querySelectorAll('#main section.card.fold')].some(c => !c.classList.contains('collapsed')) ? 'Tout replier' : 'Tout déplier'; return; }
  const el = ev.target.closest('[data-act]'); if (!el) return;
  const act = el.dataset.act, {rows, M} = derived(), keys = sumKeyOfMonth(M);
  const cur = (state.month && M[state.month]) ? state.month : keys[keys.length - 1];
  if (act === 'prev-month') { state.month = keys[Math.max(0, keys.indexOf(cur) - 1)]; render(); }
  else if (act === 'next-month') { state.month = keys[Math.min(keys.length - 1, keys.indexOf(cur) + 1)]; render(); }
  else if (act === 'pick-month') { state.month = el.dataset.month; render(); }
  else if (act === 'tip') { const rd = $('#rd'); if (rd) rd.textContent = el.dataset.tip + ' par jour'; document.querySelectorAll('.chart .bar').forEach(b => b.classList.toggle('sel', b === el)); const sv = el.closest('svg'); if (sv) sv.classList.add('has-sel'); }
  else if (act === 'exp-xlsx') { try { downloadBlob(buildXlsx(state.expY), 'suivie-consommation-resume-' + (state.expY === 'all' ? 'total' : state.expY) + '.xlsx'); toast('Fichier Excel enregistré dans vos téléchargements'); } catch (e) { toast('Export impossible : ' + e.message); } }
  else if (act === 'exp-pdf') printExport(state.expY);
  else if (act === 'mfold') { const f = !el.classList.contains('collapsed'); foldLoad()[el.dataset.k] = f; foldSave(); el.classList.toggle('collapsed', f); el.setAttribute('aria-expanded', String(!f)); const mc = el.nextElementSibling; if (mc) { mc.classList.toggle('mc-collapsed', f); if (!f) unfoldFx(mc); } const b = $('#main [data-act="mfold-all"]'); if (b) b.textContent = [...document.querySelectorAll('#main .fold-g')].some(g => !g.classList.contains('collapsed')) ? 'Tout replier' : 'Tout déplier'; }
  else if (act === 'mfold-all') { const gs = [...document.querySelectorAll('#main .fold-g')], open = gs.some(g => !g.classList.contains('collapsed')); gs.forEach(g => { foldLoad()[g.dataset.k] = open; g.classList.toggle('collapsed', open); g.setAttribute('aria-expanded', String(!open)); const mc = g.nextElementSibling; if (mc) mc.classList.toggle('mc-collapsed', open); }); foldSave(); el.textContent = open ? 'Tout déplier' : 'Tout replier'; }
  else if (act === 'stm-more') { state.stmAll = !state.stmAll; render(); }
  else if (act === 'jump') { const c = $('#main section.card[data-k="' + el.dataset.k + '"]'); if (c) { toggleFold(c, false); const lab = $('#main [data-act="fold-all"]'); if (lab) lab.textContent = 'Tout replier'; c.scrollIntoView({behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth', block: 'start'}); } }
  else if (act === 'fold-all') { const cs = [...document.querySelectorAll('#main section.card.fold')], open = cs.some(c => !c.classList.contains('collapsed')); cs.forEach(c => toggleFold(c, open)); el.textContent = open ? 'Tout déplier' : 'Tout replier'; }
  else if (act === 'ptip') { const rd = $('#prd'); if (rd) rd.textContent = el.dataset.tip; document.querySelectorAll('.pchart .hit').forEach(h => h.classList.toggle('sel', h === el)); }
  else if (act === 'pie-f') { state.pie.f = el.dataset.f; document.querySelectorAll('[data-act="pie-f"]').forEach(b => b.classList.toggle('on', b === el)); const pb = $('#pie-body'); if (pb) pb.innerHTML = pieInner(); }
  else if (act === 'style') {
    const order = ['a', 'b', 'c'], names = {a: 'Carnet et cuir', b: 'Liseuse et touches', c: 'Forêt'}, tcs = {a: '#2a1c12', b: '#1d1d1f', c: '#1f4d3a'};
    const cur = document.documentElement.getAttribute('data-style'), nx = order[(Math.max(0, order.indexOf(cur)) + 1) % 3];
    document.documentElement.setAttribute('data-style', nx);
    try { localStorage.setItem('suivie-style', nx); } catch (e) {}
    const tc = document.querySelector('meta[name="theme-color"]'); if (tc) tc.setAttribute('content', tcs[nx]);
    toast('Style : ' + names[nx]);
  }
  else if (act === 'day') openDay(el.dataset.date);
  else if (act === 'stm') openStm(el.dataset.id);
  else if (act === 'stm-add') openStmForm(null);
  else if (act === 'stm-edit') openStmForm(el.dataset.id);
  else if (act === 'stm-del') deleteStm(el.dataset.id);
  else if (act === 'edit') openSheet(el.dataset.id);
  else if (act === 'today') { const f = $('#' + el.dataset.p + '-date'); if (f) { f.value = todayStr(); const tf = $('#' + el.dataset.p + '-time'); if (tf) tf.value = nowTime(); updatePreview(el.dataset.p); } }
  else if (act === 'close-sheet') closeSheet();
  else if (act === 'del-edit') deleteEdit();
  else if (act === 'import-seed') importSeed();
  else if (act === 'export') exportData();
  else if (act === 'share') shareData();
  else if (act === 'later') { bnrOff = true; render(); }
  else if (act === 'lock-now') lockNow();
  else if (act === 'code-set') codeSheet('set');
  else if (act === 'code-change') codeSheet('change');
  else if (act === 'code-remove') codeSheet('remove');
  else if (act === 'pick-file') $('#file').click();
  else if (act === 'add-month') {
    const ks = Object.keys(state.tariffs).sort(), last = state.tariffs[ks[ks.length - 1]];
    state.tariffs[nextMonth(ks[ks.length - 1])] = {hp: last.hp, hc: last.hc, gaz: last.gaz, src: 'Reconduit dernier tarif connu (à mettre à jour)'};
    builtTab = null; render(); writeProfile().catch(e => toast(errMsg(e)));
  }
  void rows;
});
document.addEventListener('keydown', ev => {
  if ((ev.key === 'Enter' || ev.key === ' ') && ev.target.matches && ev.target.matches('#main .card.fold > .card-head, #main .fold-g')) { ev.preventDefault(); ev.target.click(); }
});
document.addEventListener('input', ev => {
  const id = ev.target.id || '';
  if (id.startsWith('f-')) updatePreview('f');
  else if (id.startsWith('e-')) { state.delArmed = false; const b = $('#e-del'); if (b) b.textContent = 'Supprimer ce relevé'; updatePreview('e'); }
});
document.addEventListener('submit', ev => {
  ev.preventDefault();
  if (ev.target.id === 'lockform') { unlock($('#lockpw').value); return; }
  if (ev.target.id === 'cf') { applyCode(); return; }
  if (ev.target.id === 'sf') { saveStm(); return; }
  if (ev.target.id === 'f') submitForm('f'); else if (ev.target.id === 'e') submitForm('e');
});
document.addEventListener('change', ev => {
  const el = ev.target;
  if (el.id === 'exp-y') { state.expY = el.value; return; }
  if (el.id === 'pie-s') { state.pie.s = el.value; const pb = $('#pie-body'); if (pb) pb.innerHTML = pieInner(); return; }
  if (el.id === 'file') { if (el.files[0]) importFile(el.files[0]); el.value = ''; return; }
  if (el.dataset.t || el.dataset.p || el.dataset.pa) {
    const v = num(el.value);
    if (Number.isNaN(v)) { toast('Valeur non valide.'); builtTab = null; render(); return; }
    if (el.dataset.t) { const t = state.tariffs[el.dataset.t]; t[el.dataset.k] = v; if (/reconduit/i.test(t.src || '')) t.src = 'Saisi manuellement'; }
    else if (el.dataset.pa) state.params[el.dataset.pa][+el.dataset.i] = v;
    else state.params[el.dataset.p] = v;
    el.value = raw(v);
    writeProfile().then(() => toast('Réglage enregistré')).catch(e => toast(errMsg(e)));
  }
});
addEventListener('hashchange', route);
if ('serviceWorker' in navigator) addEventListener('load', () => navigator.serviceWorker.register('/sw.js').catch(() => {}));
document.addEventListener('visibilitychange', () => {
  if (document.hidden) hiddenAt = Date.now();
  else if (CK && hiddenAt && Date.now() - hiddenAt > 120000) lockNow();
});
document.addEventListener('keydown', ev => { if (ev.key === 'Escape' && !$('#sheet').hidden) closeSheet(); });

/* ---------- démarrage ---------- */
const hot = window.claude && window.claude.hot;
if (hot && hot.snapshot) hot.snapshot(() => ({draft: state.draft, tab: state.tab, month: state.month}));
const start = d => {
  if (d && d.draft) state.draft = d.draft;
  if (d && d.month) state.month = d.month;
  if (d && d.tab && !location.hash) location.hash = '#' + d.tab;
  route();
  initStore();
};
if (hot && hot.ready) hot.ready(start); else start({});
})();
